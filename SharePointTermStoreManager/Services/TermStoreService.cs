using System.Collections.Concurrent;
using System.Runtime.ExceptionServices;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Taxonomy;
using SharePointTermStoreManager.Models;

namespace SharePointTermStoreManager.Services;

/// <summary>The default term store of a profile's site, with its term groups.</summary>
public sealed record TermStoreInfo(Guid Id, string Name, int DefaultLanguage, IReadOnlyList<TermNode> Groups);

/// <summary>What a profile's search index is doing (see <see cref="TermStoreService.GetSearchIndexStatus"/>).</summary>
public enum SearchIndexState
{
    /// <summary>Nothing read yet for this profile.</summary>
    NotStarted,

    /// <summary>Reading term sets that have never been read; whole-term-store searches wait for them.</summary>
    Building,

    /// <summary>Reading term sets again; searches use what was read before meanwhile.</summary>
    Updating,

    /// <summary>Every term set read, and the last read of each succeeded.</summary>
    Ready,

    /// <summary>Idle, but some reads failed (see <see cref="SearchIndexStatus.Problems"/>).</summary>
    Incomplete,
}

/// <summary>
/// A snapshot of a profile's search index: the term sets a whole-term-store search covers, how many of them
/// have been read and are being read, the terms they hold, when the oldest data was read (local time), and
/// what went wrong in the last reads.
/// </summary>
public sealed record SearchIndexStatus(
    SearchIndexState State, int TermSetCount, int TermSetsRead, int TermSetsReading, int TermCount,
    DateTime? OldestRead, IReadOnlyList<string> Problems);

/// <summary>Thrown when an item changed in SharePoint after it was opened, so saving would overwrite those changes.</summary>
public sealed class ConcurrentChangeException(string message) : Exception(message);

/// <summary>
/// Reads and changes the SharePoint Online term store through CSOM (<c>Microsoft.SharePoint.Client.Taxonomy</c>),
/// the only supported API that covers CRUD, merge, reuse and deprecate without an app registration. Requests
/// carry the same SharePoint access token <see cref="AuthService"/> gets for the profile's host.
///
/// A <see cref="ClientContext"/> isn't thread-safe, so every operation creates its own and disposes it. Changes
/// are sent in one batch ending in <see cref="TermStore.CommitAll"/>, so an operation either applies or fails as
/// a whole.
///
/// Terms are always addressed through their term set (<see cref="TermStore.GetTermInTermSet"/>): a reused term
/// has one ID but an instance in each term set, and changes must go to the instance shown in the tree.
/// </summary>
public sealed class TermStoreService(AuthService auth)
{
    /// <summary>Default language of each profile's term store, by profile ID. Search index reads use it from background threads.</summary>
    private readonly ConcurrentDictionary<string, int> _languages = new();

    // ---- Reading -------------------------------------------------------------------------------------------

    /// <summary>Loads the default term store for the profile's site and its term groups.</summary>
    public async Task<TermStoreInfo> GetTermStoreAsync(ConnectionProfile profile, CancellationToken ct = default)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        ctx.Load(store,
            s => s.Id,
            s => s.Name,
            s => s.DefaultLanguage,
            s => s.Groups.Include(
                g => g.Id,
                g => g.Name,
                g => g.Description,
                g => g.IsSystemGroup,
                g => g.IsSiteCollectionGroup));
        await ctx.ExecuteQueryAsync();
        _languages[profile.Id] = store.DefaultLanguage;

        var groups = store.Groups.AsEnumerable()
            .Select(g => new TermNode
            {
                Kind = TermNodeKind.Group,
                Id = g.Id,
                Name = g.Name,
                Description = g.Description ?? "",
                IsSystemGroup = g.IsSystemGroup,
                IsSiteCollectionGroup = g.IsSiteCollectionGroup,
                HasUnrealizedChildren = true,
            })
            // System groups (e.g. "People", "Search Dictionaries") last, as the term store admin page shows them.
            .OrderBy(g => g.IsSystemGroup)
            .ThenBy(g => g.Name, StringComparer.CurrentCultureIgnoreCase)
            .ToList();

        return new TermStoreInfo(store.Id, store.Name, store.DefaultLanguage, groups);
    }

    /// <summary>Loads the direct children of a node: a group's term sets, or a term set's / term's terms.</summary>
    public Task<IReadOnlyList<TermNode>> GetChildrenAsync(ConnectionProfile profile, TermNode parent, CancellationToken ct = default) =>
        parent.Kind == TermNodeKind.Group
            ? GetTermSetsAsync(profile, parent, ct)
            : GetTermsAsync(profile, parent, ct);

    private async Task<IReadOnlyList<TermNode>> GetTermSetsAsync(ConnectionProfile profile, TermNode group, CancellationToken ct)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var termSets = GetStore(ctx).GetGroup(group.Id).TermSets;
        ctx.Load(termSets, c => c.Include(t => t.Id, t => t.Name, t => t.Description));
        await ctx.ExecuteQueryAsync();

        return termSets.AsEnumerable()
            .Select(t => new TermNode
            {
                Kind = TermNodeKind.TermSet,
                Id = t.Id,
                Name = t.Name,
                Description = t.Description ?? "",
                Parent = group,
                // Term sets don't report a term count, so assume children; expanding an empty one clears the chevron.
                HasUnrealizedChildren = true,
            })
            .OrderBy(t => t.Name, StringComparer.CurrentCultureIgnoreCase)
            .ToList();
    }

    private async Task<IReadOnlyList<TermNode>> GetTermsAsync(ConnectionProfile profile, TermNode parent, CancellationToken ct)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);

        TermSetItem item = parent.Kind == TermNodeKind.TermSet ? store.GetTermSet(parent.Id) : GetTerm(store, parent);
        ctx.Load(item, t => t.CustomSortOrder);
        ctx.Load(item.Terms, TermFields);
        await ctx.ExecuteQueryAsync();

        parent.HasCustomSortOrder = !string.IsNullOrWhiteSpace(item.CustomSortOrder);
        return ToNodes(item.Terms, parent, item.CustomSortOrder);
    }

    private static readonly System.Linq.Expressions.Expression<Func<TermCollection, object>>[] TermFields =
    [
        c => c.Include(
            t => t.Id,
            t => t.Name,
            t => t.Description,
            t => t.IsDeprecated,
            t => t.IsReused,
            t => t.IsPinned,
            t => t.IsSourceTerm,
            t => t.TermsCount),
    ];

    /// <summary>
    /// Term nodes in the order the term store admin page shows them: the parent's custom sort order when it has
    /// one (a colon-separated list of term IDs), otherwise alphabetical.
    /// </summary>
    private static IReadOnlyList<TermNode> ToNodes(TermCollection terms, TermNode parent, string? customSortOrder)
    {
        var order = (customSortOrder ?? "")
            .Split(':', StringSplitOptions.RemoveEmptyEntries)
            .Select((id, index) => (ok: Guid.TryParse(id, out var guid), guid, index))
            .Where(x => x.ok)
            .GroupBy(x => x.guid)
            .ToDictionary(g => g.Key, g => g.First().index);

        return terms.AsEnumerable()
            .Select(t => new TermNode
            {
                Kind = TermNodeKind.Term,
                Id = t.Id,
                Name = t.Name,
                Description = t.Description ?? "",
                Parent = parent,
                IsDeprecated = t.IsDeprecated,
                IsReused = t.IsReused,
                IsPinned = t.IsPinned,
                IsSourceTerm = t.IsSourceTerm,
                ChildTermCount = t.TermsCount,
                HasUnrealizedChildren = t.TermsCount > 0,
            })
            .OrderBy(n => order.TryGetValue(n.Id, out var i) ? i : int.MaxValue)
            .ThenBy(n => n.Name, StringComparer.CurrentCultureIgnoreCase)
            .ToList();
    }

    /// <summary>Reads the editable properties of a node, in the term store's default language.</summary>
    public async Task<NodeDetails> GetDetailsAsync(ConnectionProfile profile, TermNode node, CancellationToken ct = default)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        int lcid = await GetLanguageAsync(profile, ctx, store);

        switch (node.Kind)
        {
            case TermNodeKind.Group:
            {
                var group = store.GetGroup(node.Id);
                ctx.Load(group,
                    g => g.Id, g => g.Name, g => g.Description, g => g.IsSystemGroup,
                    g => g.CreatedDate, g => g.LastModifiedDate);
                await ctx.ExecuteQueryAsync();
                return new NodeDetails
                {
                    Kind = node.Kind,
                    Id = group.Id,
                    Language = lcid,
                    Name = group.Name,
                    Description = group.Description ?? "",
                    IsSystemGroup = group.IsSystemGroup,
                    Created = group.CreatedDate,
                    LastModified = group.LastModifiedDate,
                };
            }

            case TermNodeKind.TermSet:
            {
                var termSet = store.GetTermSet(node.Id);
                ctx.Load(termSet,
                    t => t.Id, t => t.Name, t => t.Description, t => t.Owner, t => t.Contact,
                    t => t.IsAvailableForTagging, t => t.IsOpenForTermCreation, t => t.CustomProperties,
                    t => t.CustomSortOrder, t => t.CreatedDate, t => t.LastModifiedDate);
                await ctx.ExecuteQueryAsync();
                return new NodeDetails
                {
                    Kind = node.Kind,
                    Id = termSet.Id,
                    Language = lcid,
                    Name = termSet.Name,
                    Description = termSet.Description ?? "",
                    Owner = termSet.Owner ?? "",
                    Contact = termSet.Contact ?? "",
                    IsAvailableForTagging = termSet.IsAvailableForTagging,
                    IsOpenForTermCreation = termSet.IsOpenForTermCreation,
                    HasCustomSortOrder = !string.IsNullOrWhiteSpace(termSet.CustomSortOrder),
                    CustomProperties = ToEntries(termSet.CustomProperties),
                    Created = termSet.CreatedDate,
                    LastModified = termSet.LastModifiedDate,
                };
            }

            default:
            {
                var term = GetTerm(store, node);
                ctx.Load(term,
                    t => t.Id, t => t.Name, t => t.IsAvailableForTagging,
                    t => t.CustomProperties, t => t.LocalCustomProperties,
                    t => t.IsDeprecated, t => t.IsReused, t => t.IsPinned, t => t.IsSourceTerm, t => t.TermsCount,
                    t => t.CreatedDate, t => t.LastModifiedDate, t => t.CustomSortOrder,
                    t => t.Labels.Include(l => l.Value, l => l.Language, l => l.IsDefaultForLanguage),
                    t => t.TermSets.Include(s => s.Id, s => s.Name, s => s.Description));
                var description = term.GetDescription(lcid);
                await ctx.ExecuteQueryAsync();

                var labels = term.Labels.AsEnumerable().Where(l => l.Language == lcid).ToList();
                return new NodeDetails
                {
                    Kind = node.Kind,
                    Id = term.Id,
                    Language = lcid,
                    Name = labels.FirstOrDefault(l => l.IsDefaultForLanguage)?.Value ?? term.Name,
                    Description = description.Value ?? "",
                    Synonyms = labels.Where(l => !l.IsDefaultForLanguage).Select(l => l.Value).ToList(),
                    OtherLanguages = OtherLanguageLabels(term.Labels, lcid),
                    MemberOf = await GetMembershipAsync(ctx, store, term, node),
                    HasCustomSortOrder = !string.IsNullOrWhiteSpace(term.CustomSortOrder),
                    IsAvailableForTagging = term.IsAvailableForTagging,
                    CustomProperties = ToEntries(term.CustomProperties),
                    LocalCustomProperties = ToEntries(term.LocalCustomProperties),
                    IsDeprecated = term.IsDeprecated,
                    IsReused = term.IsReused,
                    IsPinned = term.IsPinned,
                    IsSourceTerm = term.IsSourceTerm,
                    TermsCount = term.TermsCount,
                    Created = term.CreatedDate,
                    LastModified = term.LastModifiedDate,
                };
            }
        }
    }

    /// <summary>
    /// The term sets a term is in, as the term store's "Member of" list: the one it's selected in first, then the
    /// others alphabetically, each with whether that copy is the source, a reused copy or a pinned copy. A term
    /// that isn't reused is in one term set, as its source; otherwise each copy is read in one more request.
    /// </summary>
    private static async Task<IReadOnlyList<TermSetMembership>> GetMembershipAsync(ClientContext ctx, TermStore store, Term term, TermNode node)
    {
        var termSets = term.TermSets.AsEnumerable()
            .OrderBy(s => s.Id == node.TermSet?.Id ? 0 : 1)
            .ThenBy(s => s.Name, StringComparer.CurrentCultureIgnoreCase)
            .ToList();
        if (!term.IsReused)
            return termSets.Select(s => new TermSetMembership(s.Name, s.Description ?? "", "Source")).ToList();

        var copies = termSets.Select(s =>
        {
            var copy = store.GetTermInTermSet(s.Id, term.Id);
            ctx.Load(copy, t => t.IsSourceTerm, t => t.IsPinned);
            return (termSet: s, copy);
        }).ToList();
        await ctx.ExecuteQueryAsync();

        return copies
            .Select(c => new TermSetMembership(
                c.termSet.Name,
                c.termSet.Description ?? "",
                c.copy.IsSourceTerm ? "Source" : c.copy.IsPinned ? "Pinned" : "Reused"))
            .ToList();
    }

    /// <summary>The default label and synonyms in each language other than <paramref name="lcid"/>.</summary>
    private static List<LanguageLabels> OtherLanguageLabels(LabelCollection labels, int lcid) =>
        labels.AsEnumerable()
            .Where(l => l.Language != lcid)
            .GroupBy(l => l.Language)
            .Select(g => new LanguageLabels(
                g.Key,
                LanguageName(g.Key),
                g.FirstOrDefault(l => l.IsDefaultForLanguage)?.Value ?? "",
                string.Join("; ", g.Where(l => !l.IsDefaultForLanguage).Select(l => l.Value))))
            .OrderBy(l => l.Language, StringComparer.CurrentCultureIgnoreCase)
            .ToList();

    /// <summary>"English (United States)" for 1033.</summary>
    public static string LanguageName(int lcid)
    {
        try { return System.Globalization.CultureInfo.GetCultureInfo(lcid).DisplayName; }
        catch (System.Globalization.CultureNotFoundException) { return $"LCID {lcid}"; }
    }

    private static List<PropertyEntry> ToEntries(IDictionary<string, string>? properties) =>
        (properties ?? new Dictionary<string, string>())
        .Select(p => new PropertyEntry(p.Key, p.Value ?? ""))
        .OrderBy(p => p.Key, StringComparer.CurrentCultureIgnoreCase)
        .ToList();

    // ---- Exporting -----------------------------------------------------------------------------------------

    /// <summary>
    /// Reads the term store for an export: the term groups (all, or those in <paramref name="groupIds"/>), their
    /// term sets and every term with its details, ordered as the tree shows them. One request reads the groups and
    /// term sets, then one per term set reads all its terms (<see cref="TermSet.GetAllTerms"/>); the hierarchy is
    /// rebuilt from each term's path. With <paramref name="includeDeprecated"/> false, deprecated terms and the
    /// terms below them are left out.
    /// </summary>
    public async Task<ExportStore> ReadForExportAsync(
        ConnectionProfile profile, IReadOnlySet<Guid>? groupIds, bool includeDeprecated,
        IProgress<ExportProgress>? progress, CancellationToken ct = default)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        progress?.Report(new ExportProgress(0, 0, "Reading term groups and term sets…"));
        ctx.Load(store,
            s => s.Id, s => s.Name, s => s.DefaultLanguage,
            s => s.Groups.Include(
                g => g.Id, g => g.Name, g => g.Description, g => g.IsSystemGroup, g => g.IsSiteCollectionGroup,
                g => g.CreatedDate, g => g.LastModifiedDate,
                g => g.TermSets.Include(
                    t => t.Id, t => t.Name, t => t.Description, t => t.Owner, t => t.Contact,
                    t => t.IsOpenForTermCreation, t => t.IsAvailableForTagging, t => t.CustomProperties,
                    t => t.CustomSortOrder, t => t.CreatedDate, t => t.LastModifiedDate)));
        await ctx.ExecuteQueryAsync();
        ct.ThrowIfCancellationRequested();
        int lcid = store.DefaultLanguage;

        var groups = store.Groups.AsEnumerable()
            .Where(g => groupIds == null || groupIds.Contains(g.Id))
            .OrderBy(g => g.IsSystemGroup)
            .ThenBy(g => g.Name, StringComparer.CurrentCultureIgnoreCase)
            .ToList();
        int total = groups.Sum(g => g.TermSets.Count), done = 0;

        var result = new ExportStore
        {
            Id = store.Id,
            Name = store.Name,
            Site = profile.SiteUrl,
            Exported = DateTimeOffset.Now,
            DefaultLanguage = lcid,
        };
        foreach (var group in groups)
        {
            var exportGroup = new ExportGroup
            {
                Id = group.Id,
                Name = group.Name,
                Description = group.Description ?? "",
                IsSystemGroup = group.IsSystemGroup,
                IsSiteCollectionGroup = group.IsSiteCollectionGroup,
                Created = group.CreatedDate,
                LastModified = group.LastModifiedDate,
            };
            result.Groups.Add(exportGroup);

            foreach (var termSet in group.TermSets.AsEnumerable().OrderBy(t => t.Name, StringComparer.CurrentCultureIgnoreCase))
            {
                ct.ThrowIfCancellationRequested();
                progress?.Report(new ExportProgress(done, total, $"Reading {group.Name} › {termSet.Name}…"));

                var terms = termSet.GetAllTerms();
                ctx.Load(terms, c => c.Include(
                    t => t.Id, t => t.Name, t => t.Description, t => t.PathOfTerm,
                    t => t.IsDeprecated, t => t.IsAvailableForTagging, t => t.IsReused, t => t.IsPinned, t => t.IsSourceTerm,
                    t => t.CustomSortOrder, t => t.CustomProperties, t => t.LocalCustomProperties,
                    t => t.CreatedDate, t => t.LastModifiedDate,
                    t => t.Labels.Include(l => l.Value, l => l.Language, l => l.IsDefaultForLanguage)));
                await ctx.ExecuteQueryAsync();
                ct.ThrowIfCancellationRequested();

                exportGroup.TermSets.Add(new ExportTermSet
                {
                    Id = termSet.Id,
                    Name = termSet.Name,
                    Description = termSet.Description ?? "",
                    Owner = termSet.Owner ?? "",
                    Contact = termSet.Contact ?? "",
                    IsOpenForTermCreation = termSet.IsOpenForTermCreation,
                    IsAvailableForTagging = termSet.IsAvailableForTagging,
                    HasCustomSortOrder = !string.IsNullOrWhiteSpace(termSet.CustomSortOrder),
                    CustomProperties = ToDictionary(termSet.CustomProperties),
                    Created = termSet.CreatedDate,
                    LastModified = termSet.LastModifiedDate,
                    Terms = BuildTermTree(terms, termSet.CustomSortOrder, lcid, includeDeprecated),
                });
                done++;
            }
        }
        progress?.Report(new ExportProgress(done, total, "Read the term store."));
        return result;
    }

    /// <summary>
    /// Nests a term set's terms (all levels, as <see cref="TermSet.GetAllTerms"/> returns them) by their paths:
    /// <see cref="Term.PathOfTerm"/> is the default labels from the top down, ";"-separated, and sibling labels are
    /// unique, so it identifies the parent. Each level is sorted as the tree sorts it.
    /// </summary>
    private static List<ExportTerm> BuildTermTree(TermCollection terms, string? termSetSortOrder, int lcid, bool includeDeprecated)
    {
        var nodes = terms.AsEnumerable().Select(t => (path: t.PathOfTerm ?? t.Name, node: ToExportTerm(t, lcid))).ToList();
        var byPath = new Dictionary<string, ExportTerm>(StringComparer.Ordinal);
        foreach (var (path, node) in nodes) byPath.TryAdd(path, node);

        var roots = new List<ExportTerm>();
        foreach (var (path, node) in nodes)
        {
            int cut = path.LastIndexOf(';');
            if (cut > 0 && byPath.TryGetValue(path[..cut], out var parent) && parent != node) parent.Terms.Add(node);
            else roots.Add(node);
        }

        List<ExportTerm> Arrange(List<ExportTerm> level, string? sortOrder)
        {
            var order = SortIndex(sortOrder);
            var arranged = level
                .Where(t => includeDeprecated || !t.IsDeprecated)
                .OrderBy(t => order.TryGetValue(t.Id, out var i) ? i : int.MaxValue)
                .ThenBy(t => t.Name, StringComparer.CurrentCultureIgnoreCase)
                .ToList();
            foreach (var term in arranged) term.Terms = Arrange(term.Terms, term.CustomSortOrder);
            return arranged;
        }
        return Arrange(roots, termSetSortOrder);
    }

    private static ExportTerm ToExportTerm(Term t, int lcid)
    {
        var labels = t.Labels.AsEnumerable().ToList();
        var own = labels.Where(l => l.Language == lcid).ToList();
        var others = OtherLanguageLabels(t.Labels, lcid)
            .Select(l => new ExportLanguageLabels(
                l.Lcid, l.Language, l.Label,
                l.Synonyms.Split("; ", StringSplitOptions.RemoveEmptyEntries).ToList()))
            .ToList();
        return new ExportTerm
        {
            Id = t.Id,
            Name = t.Name,
            Description = t.Description ?? "",
            Synonyms = own.Where(l => !l.IsDefaultForLanguage).Select(l => l.Value).ToList(),
            OtherLanguages = others.Count > 0 ? others : null,
            IsDeprecated = t.IsDeprecated,
            IsAvailableForTagging = t.IsAvailableForTagging,
            IsReused = t.IsReused,
            IsPinned = t.IsPinned,
            IsSourceTerm = t.IsSourceTerm,
            HasCustomSortOrder = !string.IsNullOrWhiteSpace(t.CustomSortOrder),
            CustomSortOrder = t.CustomSortOrder,
            CustomProperties = ToDictionary(t.CustomProperties),
            LocalCustomProperties = ToDictionary(t.LocalCustomProperties),
            Created = t.CreatedDate,
            LastModified = t.LastModifiedDate,
        };
    }

    private static Dictionary<string, string> ToDictionary(IDictionary<string, string>? properties) =>
        ToEntries(properties).ToDictionary(p => p.Key, p => p.Value);

    /// <summary>Positions of term IDs in a custom sort order (a colon-separated list of IDs).</summary>
    private static Dictionary<Guid, int> SortIndex(string? customSortOrder) =>
        (customSortOrder ?? "")
        .Split(':', StringSplitOptions.RemoveEmptyEntries)
        .Select((id, index) => (ok: Guid.TryParse(id, out var guid), guid, index))
        .Where(x => x.ok)
        .GroupBy(x => x.guid)
        .ToDictionary(g => g.Key, g => g.First().index);

    // ---- Changing ------------------------------------------------------------------------------------------

    /// <summary>
    /// Creates a term group (<paramref name="parent"/> null), a term set in a group, or a term in a term set or
    /// under a term. <paramref name="name"/> must already be normalized (<see cref="Helpers.TermNames"/>).
    /// Returns the new node, not yet added to the tree.
    /// </summary>
    public async Task<TermNode> CreateAsync(
        ConnectionProfile profile, TermNode? parent, TermNodeKind kind, string name, string description, CancellationToken ct = default)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        int lcid = await GetLanguageAsync(profile, ctx, store);
        var id = Guid.NewGuid();

        TaxonomyItem created;
        switch (kind)
        {
            case TermNodeKind.Group:
            {
                var group = store.CreateGroup(name, id);
                if (description.Length > 0) group.Description = description;
                created = group;
                break;
            }
            case TermNodeKind.TermSet:
            {
                if (parent is not { Kind: TermNodeKind.Group }) throw new ArgumentException("A term set must be created in a term group.");
                var termSet = store.GetGroup(parent.Id).CreateTermSet(name, id, lcid);
                if (description.Length > 0) termSet.Description = description;
                created = termSet;
                break;
            }
            default:
            {
                if (parent is null or { Kind: TermNodeKind.Group }) throw new ArgumentException("A term must be created in a term set or under a term.");
                TermSetItem container = parent.Kind == TermNodeKind.TermSet ? store.GetTermSet(parent.Id) : GetTerm(store, parent);
                var term = container.CreateTerm(name, lcid, id);
                if (description.Length > 0) term.SetDescription(description, lcid);
                created = term;
                break;
            }
        }

        store.CommitAll();
        ctx.Load(created, c => c.Name); // as SharePoint stored it
        await ctx.ExecuteQueryAsync();
        // A new term group is empty, so only new term sets and terms change the search index.
        if (kind == TermNodeKind.TermSet) Reindex(profile, termSetsChanged: true);
        else if (kind == TermNodeKind.Term)
            Reindex(profile, termSetIds: [parent!.TermSet?.Id], termIds: parent.Kind == TermNodeKind.Term ? [parent.Id] : null);

        return new TermNode
        {
            Kind = kind,
            Id = id,
            Name = created.Name,
            Description = description,
            Parent = parent,
            HasUnrealizedChildren = false, // brand new, so known to be empty
        };
    }

    /// <summary>
    /// Saves the differences between <paramref name="original"/> (as read by <see cref="GetDetailsAsync"/>) and
    /// <paramref name="edited"/>. Fails with <see cref="ConcurrentChangeException"/> when the item changed in
    /// SharePoint since <paramref name="original"/> was read.
    /// </summary>
    public async Task UpdateAsync(
        ConnectionProfile profile, TermNode node, NodeDetails original, NodeDetails edited, CancellationToken ct = default)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        int lcid = original.Language;

        switch (node.Kind)
        {
            case TermNodeKind.Group:
            {
                var group = store.GetGroup(node.Id);
                ctx.Load(group, g => g.LastModifiedDate);
                await ctx.ExecuteQueryAsync();
                EnsureUnchanged(node, original, group.LastModifiedDate);

                if (edited.Name != original.Name) group.Name = edited.Name;
                if (edited.Description != original.Description) group.Description = edited.Description;
                break;
            }

            case TermNodeKind.TermSet:
            {
                var termSet = store.GetTermSet(node.Id);
                ctx.Load(termSet, t => t.LastModifiedDate);
                await ctx.ExecuteQueryAsync();
                EnsureUnchanged(node, original, termSet.LastModifiedDate);

                if (edited.Name != original.Name) termSet.Name = edited.Name;
                if (edited.Description != original.Description) termSet.Description = edited.Description;
                if (edited.Owner != original.Owner) termSet.Owner = edited.Owner;
                if (edited.Contact != original.Contact) termSet.Contact = edited.Contact;
                if (edited.IsAvailableForTagging != original.IsAvailableForTagging) termSet.IsAvailableForTagging = edited.IsAvailableForTagging;
                if (edited.IsOpenForTermCreation != original.IsOpenForTermCreation) termSet.IsOpenForTermCreation = edited.IsOpenForTermCreation;
                ApplyProperties(original.CustomProperties, edited.CustomProperties, termSet.DeleteCustomProperty, termSet.SetCustomProperty);
                break;
            }

            default:
            {
                var term = GetTerm(store, node);
                ctx.Load(term, t => t.LastModifiedDate);
                ctx.Load(term.Labels, c => c.Include(l => l.Value, l => l.Language, l => l.IsDefaultForLanguage));
                await ctx.ExecuteQueryAsync();
                EnsureUnchanged(node, original, term.LastModifiedDate);

                ApplyLabels(term, lcid, edited.Name, edited.Synonyms);
                if (edited.Description != original.Description) term.SetDescription(edited.Description, lcid);
                if (edited.IsAvailableForTagging != original.IsAvailableForTagging) term.IsAvailableForTagging = edited.IsAvailableForTagging;
                ApplyProperties(original.CustomProperties, edited.CustomProperties, term.DeleteCustomProperty, term.SetCustomProperty);
                ApplyProperties(original.LocalCustomProperties, edited.LocalCustomProperties, term.DeleteLocalCustomProperty, term.SetLocalCustomProperty);
                break;
            }
        }

        store.CommitAll();
        await ctx.ExecuteQueryAsync();

        // The search index only holds names and synonyms (a group's or term set's name is in its terms' paths),
        // so other edits leave it as it is.
        bool renamed = edited.Name != original.Name;
        switch (node.Kind)
        {
            case TermNodeKind.Group when renamed:
                Reindex(profile, groupId: node.Id);
                break;
            case TermNodeKind.TermSet when renamed:
                Reindex(profile, termSetIds: [node.Id]);
                break;
            case TermNodeKind.Term when renamed || !edited.Synonyms.SequenceEqual(original.Synonyms):
                Reindex(profile, termSetIds: [node.TermSet?.Id], termIds: [node.Id]);
                break;
        }
    }

    /// <summary>
    /// Deletes a term group (which must be empty), a term set with all its terms, or a term with all the terms
    /// below it. A term is deleted only from the term set shown in the tree.
    /// </summary>
    public async Task DeleteAsync(ConnectionProfile profile, TermNode node, CancellationToken ct = default)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);

        switch (node.Kind)
        {
            case TermNodeKind.Group:
            {
                var group = store.GetGroup(node.Id);
                ctx.Load(group.TermSets, c => c.Include(t => t.Id));
                await ctx.ExecuteQueryAsync();
                if (group.TermSets.Count > 0)
                    throw new InvalidOperationException(
                        $"“{node.Name}” still contains {group.TermSets.Count} term set(s). Delete or move them first; SharePoint only deletes empty term groups.");
                group.DeleteObject();
                break;
            }
            case TermNodeKind.TermSet:
                store.GetTermSet(node.Id).DeleteObject();
                break;
            default:
                GetTerm(store, node).DeleteObject();
                break;
        }

        store.CommitAll();
        await ctx.ExecuteQueryAsync();

        // Only an empty term group can be deleted, so that leaves the search index as it is.
        if (node.Kind == TermNodeKind.TermSet) Reindex(profile, removedTermSetId: node.Id);
        else if (node.Kind == TermNodeKind.Term) Reindex(profile, termSetIds: [node.TermSet?.Id], termIds: [node.Id]);
    }

    private static void EnsureUnchanged(TermNode node, NodeDetails original, DateTime lastModified)
    {
        if (lastModified != original.LastModified)
            throw new ConcurrentChangeException(
                $"“{node.Name}” was changed in SharePoint after you opened it. Nothing was saved. Discard your changes (or copy them), then select the item again to load the current version.");
    }

    /// <summary>
    /// Updates a term's labels in one language: the default label becomes <paramref name="name"/> and the other
    /// labels become <paramref name="synonyms"/>. Labels in other languages aren't touched. Renaming to an existing
    /// synonym promotes that label, so the old name becomes a synonym unless it's also removed.
    /// </summary>
    private static void ApplyLabels(Term term, int lcid, string name, IReadOnlyList<string> synonyms)
    {
        var labels = term.Labels.AsEnumerable().Where(l => l.Language == lcid).ToList();
        var defaultLabel = labels.FirstOrDefault(l => l.IsDefaultForLanguage);
        var others = labels.Where(l => !l.IsDefaultForLanguage).ToList();

        if (defaultLabel == null)
        {
            term.Name = name;
        }
        else if (defaultLabel.Value != name)
        {
            var promoted = others.FirstOrDefault(l => string.Equals(l.Value, name, StringComparison.OrdinalIgnoreCase));
            if (promoted != null)
            {
                promoted.SetAsDefaultForLanguage();
                if (promoted.Value != name) promoted.Value = name;
                others.Remove(promoted);
                others.Add(defaultLabel); // the old default label is now an ordinary label
            }
            else
            {
                term.Name = name;
            }
        }

        // Remove labels that are no longer wanted first, then change case or add, so a label that only changes
        // case is never briefly duplicated.
        var wanted = synonyms.ToList();
        var kept = new List<(Label label, string value)>();
        foreach (var label in others)
        {
            var match = wanted.FirstOrDefault(w => string.Equals(w, label.Value, StringComparison.OrdinalIgnoreCase));
            if (match == null)
            {
                label.DeleteObject();
                continue;
            }
            wanted.Remove(match);
            kept.Add((label, match));
        }
        foreach (var (label, value) in kept)
        {
            if (label.Value != value) label.Value = value;
        }
        foreach (var synonym in wanted) term.CreateLabel(synonym, lcid, false);
    }

    private static void ApplyProperties(
        IReadOnlyList<PropertyEntry> before, IReadOnlyList<PropertyEntry> after, Action<string> delete, Action<string, string> set)
    {
        var old = before.ToDictionary(p => p.Key, p => p.Value, StringComparer.Ordinal);
        var keys = after.Select(p => p.Key).ToHashSet(StringComparer.Ordinal);

        foreach (var key in old.Keys.Where(k => !keys.Contains(k))) delete(key);
        foreach (var (key, value) in after)
        {
            if (!old.TryGetValue(key, out var oldValue) || oldValue != value) set(key, value);
        }
    }

    // ---- Searching -----------------------------------------------------------------------------------------

    /// <summary>
    /// Terms whose name (default label) or a synonym starts with <paramref name="text"/>, in one term set or the
    /// whole term store. A term found only by a synonym has <see cref="ItemRef.MatchedSynonym"/> set.
    ///
    /// SharePoint's label search is limited: the term store's search does "starts with" on names only (asking for
    /// synonyms too fails with "labelMatchInformation.DefaultLabelOnly"), and a term set's search rejects "starts
    /// with" altogether, with the same error. So:
    /// <list type="bullet">
    /// <item>In one term set, names and synonyms are both matched in the search index (see "Search index" below).</item>
    /// <item>In the whole term store, names come from SharePoint's search, always current, and synonyms from the
    /// search index.</item>
    /// </list>
    /// Matching and sorting run on a background thread, so a large term store doesn't hold up the window.
    /// </summary>
    public async Task<IReadOnlyList<ItemRef>> SearchTermsAsync(
        ConnectionProfile profile, string text, Guid? termSetId, int maxResults = 100, CancellationToken ct = default)
    {
        if (termSetId is { } id)
        {
            var termSetIndex = await GetIndexesAsync(profile, id, ct);
            return await Task.Run(() => Rank(MatchIndex(termSetIndex, text, matchNames: true), maxResults), ct);
        }

        // SharePoint's name search starts first, from the caller's thread, since it may have to show sign-in.
        var namesTask = SearchStoreNamesAsync(profile, text, maxResults, ct);
        var indexTask = GetIndexesAsync(profile, null, ct);
        await Task.WhenAll(namesTask, indexTask);
        ct.ThrowIfCancellationRequested();

        var byName = namesTask.Result;
        var storeIndex = indexTask.Result;
        return await Task.Run(() =>
        {
            var found = byName.Select(r => (r.Id, r.TermSetId)).ToHashSet();
            var bySynonym = MatchIndex(storeIndex, text, matchNames: false).Where(r => found.Add((r.Id, r.TermSetId)));
            return Rank(byName.Concat(bySynonym), maxResults);
        }, ct);
    }

    private static List<ItemRef> Rank(IEnumerable<ItemRef> results, int maxResults) =>
        results
            .OrderBy(r => r.MatchedSynonym ?? r.Name, StringComparer.CurrentCultureIgnoreCase)
            .ThenBy(r => r.Path, StringComparer.CurrentCultureIgnoreCase)
            .Take(maxResults)
            .ToList();

    /// <summary>
    /// The terms in the indexes whose synonym (or, with <paramref name="matchNames"/>, name) starts with
    /// <paramref name="text"/>. A name match wins over a synonym match, so the synonym is only shown when it's
    /// why the term was found. Ordinal comparison: it runs over every label in the term store on each search, and
    /// culture-aware comparison is many times slower.
    /// </summary>
    private static IEnumerable<ItemRef> MatchIndex(IEnumerable<IReadOnlyList<TermIndexEntry>> indexes, string text, bool matchNames)
    {
        foreach (var index in indexes)
        {
            foreach (var entry in index)
            {
                if (matchNames && entry.Term.Name.StartsWith(text, StringComparison.OrdinalIgnoreCase))
                {
                    yield return entry.Term;
                    continue;
                }
                foreach (var synonym in entry.Synonyms)
                {
                    if (!synonym.StartsWith(text, StringComparison.OrdinalIgnoreCase)) continue;
                    yield return entry.Term with { MatchedSynonym = synonym };
                    break;
                }
            }
        }
    }

    /// <summary>Terms anywhere in the term store whose name (default label) starts with <paramref name="text"/>, from SharePoint's search.</summary>
    private async Task<IReadOnlyList<ItemRef>> SearchStoreNamesAsync(
        ConnectionProfile profile, string text, int maxResults, CancellationToken ct)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        int lcid = await GetLanguageAsync(profile, ctx, store);

        var match = new LabelMatchInformation(ctx)
        {
            TermLabel = text,
            StringMatchOption = StringMatchOption.StartsWith,
            ResultCollectionSize = maxResults,
            Lcid = lcid,
            DefaultLabelOnly = true, // SharePoint requires this for "starts with"
            TrimDeprecated = false,
            TrimUnavailable = false,
            ExcludeKeyword = false,
        };
        var terms = store.GetTerms(match);
        ctx.Load(terms, c => c.Include(TermRefFields));
        await ctx.ExecuteQueryAsync();
        ct.ThrowIfCancellationRequested();
        return terms.AsEnumerable().Select(TermRef).ToList();
    }

    // ---- Search index --------------------------------------------------------------------------------------
    //
    // SharePoint can't search synonyms by "starts with", so the app keeps its own index: every term in every
    // term set outside the system groups (which hold keywords and hashtags), with its name and synonyms, read one
    // term set per request (TermSet.GetAllTerms). So that searching never feels stuck:
    //  - Reads run on background threads, and so does matching.
    //  - A search only waits for term sets that have never been read. Anything read before is used as it is,
    //    even while it's being read again; the new read replaces it once it's complete.
    //  - After a change made in this app, only the term sets the change affects are read again.
    //  - Connecting or refreshing the term store reads everything again in the background, and so does a search
    //    that finds data older than SearchIndexLifetime, to pick up changes made outside this app.

    /// <summary>A term and its synonyms, for searching names and synonyms by "starts with".</summary>
    private sealed record TermIndexEntry(ItemRef Term, string[] Synonyms);

    /// <summary>One read of a term set: its terms, their IDs (to find the term sets a change affects) and its group.</summary>
    private sealed record TermSetData(string Name, Guid GroupId, IReadOnlyList<TermIndexEntry> Entries, HashSet<Guid> TermIds);

    /// <summary>A term set in the index. Only changed under <see cref="_indexLock"/>.</summary>
    private sealed class TermSetIndex
    {
        /// <summary>The term set's name, from the list of term sets, for status messages before it's been read.</summary>
        public string Name = "";

        /// <summary>The last complete read; null until the first one.</summary>
        public TermSetData? Data;

        /// <summary>When the read that gave <see cref="Data"/> started (UTC).</summary>
        public DateTime ReadAt;

        /// <summary>The read in progress, if any. It never fails: a failure is recorded in <see cref="Error"/>.</summary>
        public Task? Reading;

        /// <summary>A change came in while <see cref="Reading"/>, so read again once it's done.</summary>
        public bool ReadAgain;

        /// <summary>Why the last read failed; null once a read succeeds.</summary>
        public Exception? Error;
    }

    /// <summary>A profile's index. Only changed under <see cref="_indexLock"/>.</summary>
    private sealed class ProfileIndex(string siteUrl)
    {
        /// <summary>The site the index was read from: editing a profile can point it at another site.</summary>
        public readonly string SiteUrl = siteUrl;

        /// <summary>Every term set read for this profile, by ID.</summary>
        public readonly Dictionary<Guid, TermSetIndex> TermSets = new();

        /// <summary>The term sets a whole-term-store search covers (outside system groups); null until first read.</summary>
        public IReadOnlyList<Guid>? TermSetIds;
        public DateTime TermSetIdsReadAt;
        public Task? ReadingTermSetIds;
        public bool ReadTermSetIdsAgain;
        public Exception? TermSetIdsError;
    }

    /// <summary>
    /// How old indexed data can get before a search reads it again (in the background), to pick up changes made
    /// outside this app. Changes made in this app are read again straight away.
    /// </summary>
    public static readonly TimeSpan SearchIndexLifetime = TimeSpan.FromMinutes(10);

    private readonly object _indexLock = new();

    /// <summary>By profile ID.</summary>
    private readonly Dictionary<string, ProfileIndex> _indexes = new();

    /// <summary>Limits how many term sets are read at once, so building the index doesn't flood SharePoint.</summary>
    private readonly SemaphoreSlim _indexReads = new(4);

    /// <summary>
    /// Raised with the profile's ID when its search index starts or finishes reading something. Raised on
    /// background threads; <see cref="GetSearchIndexStatus"/> gives the details.
    /// </summary>
    public event EventHandler<string>? SearchIndexChanged;

    private void RaiseSearchIndexChanged(ConnectionProfile profile) => SearchIndexChanged?.Invoke(this, profile.Id);

    private static bool IsOld(DateTime readAt) => DateTime.UtcNow - readAt >= SearchIndexLifetime;

    /// <summary>The profile's index, started afresh when there's none yet or it was read from another site.</summary>
    private ProfileIndex GetIndex(ConnectionProfile profile)
    {
        if (!_indexes.TryGetValue(profile.Id, out var index)
            || !string.Equals(index.SiteUrl, profile.SiteUrl, StringComparison.OrdinalIgnoreCase))
        {
            _indexes[profile.Id] = index = new ProfileIndex(profile.SiteUrl);
        }
        return index;
    }

    private static TermSetIndex GetTermSet(ProfileIndex index, Guid termSetId)
    {
        if (!index.TermSets.TryGetValue(termSetId, out var termSet)) index.TermSets[termSetId] = termSet = new TermSetIndex();
        return termSet;
    }

    /// <summary>
    /// The index of one term set, or (<paramref name="termSetId"/> null) of every term set a whole-term-store
    /// search covers. Only waits for term sets that have never been read; old data is read again in the background
    /// and used meanwhile. Fails only when none of the term sets could be read.
    /// </summary>
    private async Task<IReadOnlyList<IReadOnlyList<TermIndexEntry>>> GetIndexesAsync(
        ConnectionProfile profile, Guid? termSetId, CancellationToken ct)
    {
        // Background reads can't show sign-in. When this search has to wait for a first read, make sure of the
        // sign-in here, on the caller's thread, so an expired sign-in prompts rather than failing the reads.
        if (NeedsFirstRead(profile, termSetId)) await auth.GetAccessTokenAsync(profile, allowInteractive: true, ct: ct);

        bool started = false;
        IReadOnlyList<Guid> ids;
        if (termSetId is { } id)
        {
            ids = [id];
        }
        else
        {
            Task? listRead;
            lock (_indexLock)
            {
                var index = GetIndex(profile);
                if (index.ReadingTermSetIds == null && (index.TermSetIds == null || IsOld(index.TermSetIdsReadAt)))
                    started |= StartTermSetIdsRead(profile, index);
                listRead = index.TermSetIds == null ? index.ReadingTermSetIds : null;
            }
            if (started) RaiseSearchIndexChanged(profile);
            if (listRead != null) await listRead.WaitAsync(ct);

            lock (_indexLock)
            {
                var index = GetIndex(profile);
                if (index.TermSetIds == null)
                {
                    ExceptionDispatchInfo.Throw(index.TermSetIdsError
                        ?? new InvalidOperationException("The term store's list of term sets couldn't be read."));
                }
                ids = index.TermSetIds;
            }
        }

        var firstReads = new List<Task>();
        started = false;
        lock (_indexLock)
        {
            var index = GetIndex(profile);
            foreach (var tsId in ids)
            {
                var termSet = GetTermSet(index, tsId);
                if (termSet.Reading == null && (termSet.Data == null || IsOld(termSet.ReadAt)))
                    started |= StartRead(profile, tsId, termSet);
                if (termSet.Data == null && termSet.Reading != null) firstReads.Add(termSet.Reading);
            }
        }
        if (started) RaiseSearchIndexChanged(profile);
        if (firstReads.Count > 0) await Task.WhenAll(firstReads).WaitAsync(ct);

        var result = new List<IReadOnlyList<TermIndexEntry>>(ids.Count);
        Exception? failure = null;
        lock (_indexLock)
        {
            var index = GetIndex(profile);
            foreach (var tsId in ids)
            {
                if (!index.TermSets.TryGetValue(tsId, out var termSet)) continue; // removed meanwhile
                if (termSet.Data != null) result.Add(termSet.Data.Entries);
                else failure ??= termSet.Error;
            }
        }
        // A term set that can't be read is left out (the index status reports it), unless nothing could be read.
        if (failure != null && result.Count == 0) ExceptionDispatchInfo.Throw(failure);
        return result;
    }

    /// <summary>True when searching would have to wait for a term set (or the list of term sets) never read before.</summary>
    private bool NeedsFirstRead(ConnectionProfile profile, Guid? termSetId)
    {
        lock (_indexLock)
        {
            if (!_indexes.TryGetValue(profile.Id, out var index)
                || !string.Equals(index.SiteUrl, profile.SiteUrl, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
            bool Unread(Guid id) => !index.TermSets.TryGetValue(id, out var termSet) || termSet.Data == null;
            if (termSetId is { } single) return Unread(single);
            return index.TermSetIds == null || index.TermSetIds.Any(Unread);
        }
    }

    /// <summary>
    /// Starts reading a term set in the background; if it's being read already, it's read again after that read
    /// (whose data may predate a change). True when a read started. Call under <see cref="_indexLock"/>.
    /// </summary>
    private bool StartRead(ConnectionProfile profile, Guid termSetId, TermSetIndex termSet)
    {
        if (termSet.Reading != null)
        {
            termSet.ReadAgain = true;
            return false;
        }
        // Task.Run: off the caller's (often the UI) thread, so neither the request nor building the entries
        // holds up the window. The task can't finish before Reading is set, since it needs the lock held here.
        termSet.Reading = Task.Run(() => ReadTermSetLoopAsync(profile, termSetId, termSet));
        return true;
    }

    private async Task ReadTermSetLoopAsync(ConnectionProfile profile, Guid termSetId, TermSetIndex termSet)
    {
        while (true)
        {
            var started = DateTime.UtcNow;
            TermSetData? data = null;
            Exception? error = null;
            try
            {
                data = await ReadTermSetAsync(profile, termSetId).ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                error = ex;
            }

            bool again;
            lock (_indexLock)
            {
                if (data != null)
                {
                    termSet.Data = data;
                    termSet.Name = data.Name;
                    termSet.ReadAt = started;
                    termSet.Error = null;
                }
                else
                {
                    termSet.Error = error; // keep the last good data for searching
                }
                again = termSet.ReadAgain;
                termSet.ReadAgain = false;
                if (!again) termSet.Reading = null;
            }
            RaiseSearchIndexChanged(profile);
            if (!again) return;
        }
    }

    /// <summary>Every term in a term set, with its synonyms, in one request (all levels, <see cref="TermSet.GetAllTerms"/>).</summary>
    private async Task<TermSetData> ReadTermSetAsync(ConnectionProfile profile, Guid termSetId)
    {
        await _indexReads.WaitAsync().ConfigureAwait(false);
        try
        {
            using var ctx = await CreateContextAsync(profile, CancellationToken.None, allowInteractive: false).ConfigureAwait(false);
            var store = GetStore(ctx);
            int lcid = await GetLanguageAsync(profile, ctx, store).ConfigureAwait(false);
            var termSet = store.GetTermSet(termSetId);
            ctx.Load(termSet, t => t.Id, t => t.Name, t => t.Group.Id, t => t.Group.Name);
            var terms = termSet.GetAllTerms();
            ctx.Load(terms, c => c.Include(
                t => t.Id, t => t.Name, t => t.PathOfTerm,
                t => t.IsDeprecated, t => t.IsReused, t => t.IsPinned, t => t.IsSourceTerm, t => t.TermsCount,
                t => t.Labels.Include(l => l.Value, l => l.Language, l => l.IsDefaultForLanguage)));
            await ctx.ExecuteQueryAsync().ConfigureAwait(false);

            var entries = new List<TermIndexEntry>();
            var termIds = new HashSet<Guid>();
            foreach (var term in terms)
            {
                var synonyms = term.Labels
                    .Where(l => l.Language == lcid && !l.IsDefaultForLanguage)
                    .Select(l => l.Value)
                    .ToArray();
                entries.Add(new TermIndexEntry(
                    TermRef(term, termSet.Id, termSet.Name, termSet.Group.Id, termSet.Group.Name), synonyms));
                termIds.Add(term.Id);
            }
            return new TermSetData(termSet.Name, termSet.Group.Id, entries, termIds);
        }
        finally
        {
            _indexReads.Release();
        }
    }

    /// <summary>Starts reading the list of term sets in the background, as <see cref="StartRead"/> does for a term set.</summary>
    private bool StartTermSetIdsRead(ConnectionProfile profile, ProfileIndex index)
    {
        if (index.ReadingTermSetIds != null)
        {
            index.ReadTermSetIdsAgain = true;
            return false;
        }
        index.ReadingTermSetIds = Task.Run(() => ReadTermSetIdsLoopAsync(profile, index));
        return true;
    }

    private async Task ReadTermSetIdsLoopAsync(ConnectionProfile profile, ProfileIndex index)
    {
        while (true)
        {
            var started = DateTime.UtcNow;
            IReadOnlyList<(Guid Id, string Name)>? termSets = null;
            Exception? error = null;
            try
            {
                termSets = await ReadSearchableTermSetsAsync(profile).ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                error = ex;
            }

            bool again;
            lock (_indexLock)
            {
                if (termSets != null)
                {
                    index.TermSetIds = termSets.Select(t => t.Id).ToList();
                    index.TermSetIdsReadAt = started;
                    index.TermSetIdsError = null;

                    // Forget term sets that are gone, and start on new ones (and any whose first read failed).
                    var listed = index.TermSetIds.ToHashSet();
                    foreach (var gone in index.TermSets.Keys.Where(k => !listed.Contains(k)).ToList()) index.TermSets.Remove(gone);
                    foreach (var (id, name) in termSets)
                    {
                        var termSet = GetTermSet(index, id);
                        termSet.Name = name;
                        if (termSet.Data == null && termSet.Reading == null) StartRead(profile, id, termSet);
                    }
                }
                else
                {
                    index.TermSetIdsError = error;
                }
                again = index.ReadTermSetIdsAgain;
                index.ReadTermSetIdsAgain = false;
                if (!again) index.ReadingTermSetIds = null;
            }
            RaiseSearchIndexChanged(profile);
            if (!again) return;
        }
    }

    /// <summary>The term sets outside system groups, which a whole-term-store synonym search looks in.</summary>
    private async Task<IReadOnlyList<(Guid Id, string Name)>> ReadSearchableTermSetsAsync(ConnectionProfile profile)
    {
        using var ctx = await CreateContextAsync(profile, CancellationToken.None, allowInteractive: false).ConfigureAwait(false);
        var groups = GetStore(ctx).Groups;
        ctx.Load(groups, c => c.Include(g => g.IsSystemGroup, g => g.TermSets.Include(t => t.Id, t => t.Name)));
        await ctx.ExecuteQueryAsync().ConfigureAwait(false);
        return groups.AsEnumerable()
            .Where(g => !g.IsSystemGroup)
            .SelectMany(g => g.TermSets.AsEnumerable().Select(t => (t.Id, t.Name)))
            .ToList();
    }

    /// <summary>
    /// Reads the whole search index again in the background: on connecting to or refreshing the term store (to
    /// pick up changes made outside this app), or when asked from the index's status. Searches keep using what
    /// was read before until each term set's new read is complete.
    /// </summary>
    public void RefreshSearchIndex(ConnectionProfile profile)
    {
        lock (_indexLock)
        {
            var index = GetIndex(profile);
            StartTermSetIdsRead(profile, index);
            foreach (var (id, termSet) in index.TermSets) StartRead(profile, id, termSet);
        }
        RaiseSearchIndexChanged(profile);
    }

    /// <summary>
    /// After a change made in this app, reads again (in the background) the term sets it affects: those in
    /// <paramref name="termSetIds"/>; those holding any of <paramref name="termIds"/> (a reused term is in several
    /// term sets and shares its labels and flags); and those in <paramref name="groupId"/> (a group's name is
    /// part of its terms' paths). <paramref name="removedTermSetId"/> leaves the index at once.
    /// <paramref name="termSetsChanged"/> reads the list of term sets again, for one added.
    /// </summary>
    private void Reindex(
        ConnectionProfile profile, Guid?[]? termSetIds = null, Guid[]? termIds = null, Guid? groupId = null,
        Guid? removedTermSetId = null, bool termSetsChanged = false)
    {
        lock (_indexLock)
        {
            if (!_indexes.TryGetValue(profile.Id, out var index)) return; // nothing read yet

            if (removedTermSetId is { } removed)
            {
                index.TermSets.Remove(removed);
                index.TermSetIds = index.TermSetIds?.Where(id => id != removed).ToList();
            }

            foreach (var (id, termSet) in index.TermSets)
            {
                bool affected = (termSetIds != null && termSetIds.Contains(id))
                    || (groupId is { } group && termSet.Data?.GroupId == group)
                    || (termIds != null && termSet.Data != null && termIds.Any(termSet.Data.TermIds.Contains));
                if (affected) StartRead(profile, id, termSet);
            }
            if (termSetsChanged) StartTermSetIdsRead(profile, index);
        }
        RaiseSearchIndexChanged(profile);
    }

    /// <summary>The term set a term set or term reference is in.</summary>
    private static Guid? TermSetOf(ItemRef item) => item.Kind == TermNodeKind.TermSet ? item.Id : item.TermSetId;

    /// <summary>What the profile's search index holds and is doing, for its status indicator.</summary>
    public SearchIndexStatus GetSearchIndexStatus(ConnectionProfile profile)
    {
        lock (_indexLock)
        {
            if (!_indexes.TryGetValue(profile.Id, out var index)
                || !string.Equals(index.SiteUrl, profile.SiteUrl, StringComparison.OrdinalIgnoreCase))
            {
                return new SearchIndexStatus(SearchIndexState.NotStarted, 0, 0, 0, 0, null, []);
            }

            var listed = (index.TermSetIds ?? [])
                .Select(id => index.TermSets.GetValueOrDefault(id))
                .OfType<TermSetIndex>()
                .ToList();
            int read = listed.Count(t => t.Data != null);
            int reading = listed.Count(t => t.Reading != null);
            int terms = listed.Sum(t => t.Data?.Entries.Count ?? 0);
            var oldest = listed.Where(t => t.Data != null).Select(t => (DateTime?)t.ReadAt).Min();

            var problems = new List<string>();
            if (index.TermSetIdsError is { } listError) problems.Add($"List of term sets: {listError.Message}");
            foreach (var termSet in listed.Where(t => t.Error != null))
                problems.Add($"{(termSet.Name.Length > 0 ? termSet.Name : "A term set")}: {termSet.Error!.Message}");

            bool busy = index.ReadingTermSetIds != null || reading > 0;
            var state = busy
                ? index.TermSetIds == null || read < listed.Count ? SearchIndexState.Building : SearchIndexState.Updating
                : index.TermSetIds == null || problems.Count > 0 ? SearchIndexState.Incomplete : SearchIndexState.Ready;

            return new SearchIndexStatus(state, listed.Count, read, reading, terms, oldest?.ToLocalTime(), problems);
        }
    }

    /// <summary>
    /// The term group, term set or term with this ID (unique identifier). A reused term has the same ID in every
    /// term set it's in, so it can give several results, one per term set.
    /// </summary>
    public async Task<IReadOnlyList<ItemRef>> FindByIdAsync(ConnectionProfile profile, Guid id, CancellationToken ct = default)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        var results = new List<ItemRef>();

        // One request per kind: an ID that isn't a group (say) can fail its request without hiding the others.
        var group = store.GetGroup(id);
        ctx.Load(group, g => g.Id, g => g.Name, g => g.IsSystemGroup);
        if (await TryExecuteAsync(ctx, group, ct))
            results.Add(new ItemRef(TermNodeKind.Group, group.Id, null, group.Name, group.Name) { IsSystemGroup = group.IsSystemGroup });

        var termSet = store.GetTermSet(id);
        ctx.Load(termSet, t => t.Id, t => t.Name, t => t.Group.Id, t => t.Group.Name);
        if (await TryExecuteAsync(ctx, termSet, ct))
            results.Add(new ItemRef(TermNodeKind.TermSet, termSet.Id, termSet.Id, termSet.Name, $"{termSet.Group.Name} › {termSet.Name}")
            {
                GroupId = termSet.Group.Id,
            });

        var term = store.GetTerm(id);
        ctx.Load(term, TermRefFields);
        ctx.Load(term.ReusedTerms, c => c.Include(TermRefFields));
        if (await TryExecuteAsync(ctx, term, ct))
        {
            results.AddRange(new[] { term }.Concat(term.ReusedTerms)
                .Select(TermRef)
                .GroupBy(r => r.TermSetId).Select(g => g.First())
                .OrderBy(r => r.Path, StringComparer.CurrentCultureIgnoreCase));
        }
        return results;
    }

    /// <summary>Runs the pending request; false when the object it loads doesn't exist.</summary>
    private static async Task<bool> TryExecuteAsync(ClientContext ctx, ClientObject loaded, CancellationToken ct)
    {
        try
        {
            await ctx.ExecuteQueryAsync();
        }
        catch (ServerException)
        {
            return false;
        }
        ct.ThrowIfCancellationRequested();
        return loaded.ServerObjectIsNull != true;
    }

    /// <summary>The term properties <see cref="TermRef"/> reads.</summary>
    private static readonly System.Linq.Expressions.Expression<Func<Term, object>>[] TermRefFields =
    [
        t => t.Id, t => t.Name, t => t.PathOfTerm,
        t => t.IsDeprecated, t => t.IsReused, t => t.IsPinned, t => t.IsSourceTerm, t => t.TermsCount,
        t => t.TermSet.Id, t => t.TermSet.Name, t => t.TermSet.Group.Id, t => t.TermSet.Group.Name,
    ];

    /// <summary>A search result for a term loaded with <see cref="TermRefFields"/>.</summary>
    private static ItemRef TermRef(Term t) =>
        TermRef(t, t.TermSet.Id, t.TermSet.Name, t.TermSet.Group.Id, t.TermSet.Group.Name);

    /// <summary>
    /// A search result for a term in a known term set: the term needs <see cref="TermRefFields"/> other than its
    /// term set and group.
    /// </summary>
    private static ItemRef TermRef(Term t, Guid termSetId, string termSetName, Guid groupId, string groupName)
    {
        // PathOfTerm is the default labels from the top of the term set down to the term, ";"-separated.
        var labels = (t.PathOfTerm ?? t.Name).Split(';', StringSplitOptions.RemoveEmptyEntries);
        return new ItemRef(
            TermNodeKind.Term, t.Id, termSetId, t.Name,
            string.Join(" › ", new[] { groupName, termSetName }.Concat(labels)))
        {
            IsDeprecated = t.IsDeprecated,
            IsReused = t.IsReused,
            IsPinned = t.IsPinned,
            IsSourceTerm = t.IsSourceTerm,
            ChildTermCount = t.TermsCount,
            GroupId = groupId,
            ParentLabels = labels.Length > 1 ? labels[..^1] : [],
        };
    }

    /// <summary>Term sets named exactly <paramref name="name"/> (CSOM can't search term set names by prefix).</summary>
    public async Task<IReadOnlyList<ItemRef>> FindTermSetsByNameAsync(ConnectionProfile profile, string name, CancellationToken ct = default)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        int lcid = await GetLanguageAsync(profile, ctx, store);
        var termSets = store.GetTermSetsByName(name, lcid);
        ctx.Load(termSets, c => c.Include(t => t.Id, t => t.Name, t => t.Group.Id, t => t.Group.Name));
        await ctx.ExecuteQueryAsync();
        ct.ThrowIfCancellationRequested();

        return termSets.AsEnumerable()
            .Select(t => new ItemRef(TermNodeKind.TermSet, t.Id, t.Id, t.Name, $"{t.Group.Name} › {t.Name}") { GroupId = t.Group.Id })
            .ToList();
    }

    // ---- Term operations -----------------------------------------------------------------------------------

    /// <summary>Deprecates or un-deprecates a term. Returns whether it's now deprecated.</summary>
    public async Task<bool> SetDeprecatedAsync(ConnectionProfile profile, ItemRef term, bool deprecate, CancellationToken ct = default)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        var t = GetTerm(store, term);
        t.Deprecate(deprecate);
        store.CommitAll();
        ctx.Load(t, x => x.IsDeprecated);
        await ctx.ExecuteQueryAsync();
        Reindex(profile, termSetIds: [term.TermSetId], termIds: [term.Id]);
        return t.IsDeprecated;
    }

    /// <summary>
    /// Merges <paramref name="source"/> into <paramref name="target"/>: the source's labels become labels of the
    /// target, its ID is recorded on the target as a merged term ID, and the source is removed. Terms with child
    /// terms aren't merged; their children have to be moved or merged first.
    /// </summary>
    public async Task MergeAsync(ConnectionProfile profile, ItemRef source, ItemRef target, CancellationToken ct = default)
    {
        if (source.Id == target.Id) throw new InvalidOperationException("A term can't be merged into itself.");

        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        var from = GetTerm(store, source);
        var into = GetTerm(store, target);
        ctx.Load(from, t => t.TermsCount, t => t.Name);
        ctx.Load(into, t => t.IsPinned, t => t.IsSourceTerm, t => t.Name);
        var intoIsBelow = into.GetIsDescendantOf(from);
        await ctx.ExecuteQueryAsync();

        if (from.TermsCount > 0)
            throw new InvalidOperationException(
                $"“{from.Name}” has {from.TermsCount} child term(s). Move or merge them first, so it's clear where they end up.");
        if (intoIsBelow.Value)
            throw new InvalidOperationException($"“{into.Name}” is below “{from.Name}”, so it can't be the merge target.");
        if (into.IsPinned && !into.IsSourceTerm)
            throw new InvalidOperationException($"“{into.Name}” is a pinned copy. Pick the term in its source term set instead.");

        from.Merge(into);
        store.CommitAll();
        await ctx.ExecuteQueryAsync();
        Reindex(profile, termSetIds: [source.TermSetId, target.TermSetId], termIds: [source.Id, target.Id]);
    }

    /// <summary>Moves a term (with everything below it) into a term set or under another term.</summary>
    public async Task MoveTermAsync(ConnectionProfile profile, ItemRef term, ItemRef newParent, CancellationToken ct = default)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        var t = GetTerm(store, term);

        TermSetItem destination;
        if (newParent.Kind == TermNodeKind.Term)
        {
            if (newParent.Id == term.Id) throw new InvalidOperationException("A term can't be moved under itself.");
            var parentTerm = GetTerm(store, newParent);
            var isBelow = parentTerm.GetIsDescendantOf(t);
            await ctx.ExecuteQueryAsync();
            if (isBelow.Value) throw new InvalidOperationException($"“{newParent.Name}” is below “{term.Name}”, so “{term.Name}” can't be moved there.");
            destination = parentTerm;
        }
        else if (newParent.Kind == TermNodeKind.TermSet)
        {
            destination = store.GetTermSet(newParent.Id);
        }
        else
        {
            throw new ArgumentException("A term can only be moved into a term set or under a term.");
        }

        t.Move(destination);
        store.CommitAll();
        await ctx.ExecuteQueryAsync();
        Reindex(profile, termSetIds: [term.TermSetId, TermSetOf(newParent)], termIds: [term.Id]);
    }

    /// <summary>Moves a term set, with all its terms, to another term group.</summary>
    public async Task MoveTermSetAsync(ConnectionProfile profile, ItemRef termSet, ItemRef group, CancellationToken ct = default)
    {
        if (group.Kind != TermNodeKind.Group) throw new ArgumentException("A term set can only be moved to a term group.");
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        store.GetTermSet(termSet.Id).Move(store.GetGroup(group.Id));
        store.CommitAll();
        await ctx.ExecuteQueryAsync();
        Reindex(profile, termSetIds: [termSet.Id]); // its group's name is in its terms' paths
    }

    /// <summary>
    /// Copies a term next to itself (SharePoint names the copy), optionally with its child terms. Returns the copy,
    /// as a node under <paramref name="parent"/>.
    /// </summary>
    public async Task<TermNode> CopyTermAsync(
        ConnectionProfile profile, ItemRef term, TermNode parent, bool includeChildren, CancellationToken ct = default)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        var copy = GetTerm(store, term).Copy(includeChildren);
        store.CommitAll();
        ctx.Load(copy, t => t.Id, t => t.Name, t => t.Description, t => t.IsDeprecated, t => t.IsReused,
            t => t.IsPinned, t => t.IsSourceTerm, t => t.TermsCount);
        await ctx.ExecuteQueryAsync();
        Reindex(profile, termSetIds: [term.TermSetId]);

        return new TermNode
        {
            Kind = TermNodeKind.Term,
            Id = copy.Id,
            Name = copy.Name,
            Description = copy.Description ?? "",
            Parent = parent,
            IsDeprecated = copy.IsDeprecated,
            IsReused = copy.IsReused,
            IsPinned = copy.IsPinned,
            IsSourceTerm = copy.IsSourceTerm,
            ChildTermCount = copy.TermsCount,
            HasUnrealizedChildren = copy.TermsCount > 0,
        };
    }

    /// <summary>
    /// Reuses <paramref name="source"/> in a term set or under a term. With <paramref name="pin"/>, the reused
    /// copy (and its children) is pinned: it can only be changed at the source. Otherwise
    /// <paramref name="includeChildren"/> reuses the whole branch.
    /// </summary>
    public async Task ReuseAsync(
        ConnectionProfile profile, ItemRef source, ItemRef destination, bool pin, bool includeChildren, CancellationToken ct = default)
    {
        using var ctx = await CreateContextAsync(profile, ct);
        var store = GetStore(ctx);
        var term = GetTerm(store, source);

        TermSetItem target = destination.Kind switch
        {
            TermNodeKind.TermSet => store.GetTermSet(destination.Id),
            TermNodeKind.Term => GetTerm(store, destination),
            _ => throw new ArgumentException("A term can only be reused in a term set or under a term."),
        };

        if (pin) target.ReuseTermWithPinning(term);
        else target.ReuseTerm(term, includeChildren);
        store.CommitAll();
        await ctx.ExecuteQueryAsync();
        Reindex(profile, termSetIds: [TermSetOf(destination)], termIds: [source.Id]);
    }

    // ---- Plumbing ------------------------------------------------------------------------------------------

    /// <summary>The instance of a term in the term set it's shown under in the tree.</summary>
    private static Term GetTerm(TermStore store, TermNode node) => GetTerm(store, node.ToRef());

    /// <summary>The instance of a term in the term set the reference names.</summary>
    private static Term GetTerm(TermStore store, ItemRef item)
    {
        if (item.Kind != TermNodeKind.Term || item.TermSetId is not { } termSetId)
            throw new InvalidOperationException($"“{item.Name}” isn't a term in a term set.");
        return store.GetTermInTermSet(termSetId, item.Id);
    }

    private async Task<int> GetLanguageAsync(ConnectionProfile profile, ClientContext ctx, TermStore store)
    {
        if (_languages.TryGetValue(profile.Id, out var lcid)) return lcid;
        ctx.Load(store, s => s.DefaultLanguage);
        await ctx.ExecuteQueryAsync();
        return _languages[profile.Id] = store.DefaultLanguage;
    }

    private static TermStore GetStore(ClientContext ctx) =>
        TaxonomySession.GetTaxonomySession(ctx).GetDefaultSiteCollectionTermStore();

    /// <summary>
    /// A context for one operation. <paramref name="allowInteractive"/> false for background work, which can't
    /// show sign-in (it fails with <see cref="SignInRequiredException"/> instead).
    /// </summary>
    private async Task<ClientContext> CreateContextAsync(ConnectionProfile profile, CancellationToken ct, bool allowInteractive = true)
    {
        var token = await auth.GetAccessTokenAsync(profile, allowInteractive, ct: ct);
        var ctx = new ClientContext(profile.SiteUrl);
        ctx.ExecutingWebRequest += (_, e) => e.WebRequestExecutor.RequestHeaders["Authorization"] = "Bearer " + token;
        return ctx;
    }
}

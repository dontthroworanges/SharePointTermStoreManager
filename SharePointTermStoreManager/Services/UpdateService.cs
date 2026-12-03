using System.Diagnostics;
using System.IO.Compression;
using System.Net.Http.Headers;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace SharePointTermStoreManager.Services;

/// <summary>A newer release on GitHub, downloaded, extracted and ready to install.</summary>
/// <param name="PackageFolder">The extracted release: the launcher, with app\ beside it.</param>
public sealed record UpdateInfo(Version Version, string TagName, string ReleaseUrl, string? Notes, string PackageFolder);

/// <summary>
/// Checks the project's GitHub releases for a newer version (by the release's tag, e.g. "v0.2.0"), downloads and
/// extracts its .zip in the background, and installs it with the launcher.
/// </summary>
/// <remarks>
/// <para>A release is a folder, zipped:</para>
/// <code>
/// SharePointTermStoreManager.exe   the launcher (SharePointTermStoreManager.Launcher)
/// app\                             this app and all its runtime files
/// </code>
/// <para>
/// A running app can't replace its own files, so installing starts the launcher from the extracted release with
/// <c>--apply-update</c> and closes. The launcher waits for the app to exit, swaps the install folder's app\ for the
/// new one (asking for admin rights itself if the folder needs them), and starts the new version.
/// </para>
/// </remarks>
public static class UpdateService
{
    public const string Owner = "dontthroworanges";
    public const string Repo = "SharePointTermStoreManager";
    public const string RepoUrl = $"https://github.com/{Owner}/{Repo}";
    public const string ReleasesUrl = $"{RepoUrl}/releases";
    private const string LatestReleaseApi = $"https://api.github.com/repos/{Owner}/{Repo}/releases/latest";

    /// <summary>The app's own folder inside a release folder; must match the launcher.</summary>
    private const string AppFolderName = "app";

    /// <summary>The app's .exe, and the launcher's (they share the name).</summary>
    private const string ExeName = "SharePointTermStoreManager.exe";

    /// <summary>Downloads are kept here until installed (and cleared on the next start).</summary>
    public static string DownloadFolder { get; } = Path.Combine(SettingsStore.DataFolder, "Updates");

    /// <summary>This app's version (the csproj &lt;Version&gt;), as compared with release tags.</summary>
    public static Version CurrentVersion { get; } = Normalize(Assembly.GetExecutingAssembly().GetName().Version ?? new Version(0, 0, 0));

    /// <summary>The running .exe (app\SharePointTermStoreManager.exe in a release folder).</summary>
    public static string? ExecutablePath => Environment.ProcessPath;

    /// <summary>
    /// The release folder this copy runs from (the one holding the launcher and app\), or null when it isn't laid out
    /// that way, e.g. a build from bin\. Only a copy in a release folder can update itself.
    /// </summary>
    public static string? InstallFolder { get; } = FindInstallFolder();

    private static string? FindInstallFolder()
    {
        var appFolder = Path.GetDirectoryName(ExecutablePath);
        if (appFolder == null || !string.Equals(Path.GetFileName(appFolder), AppFolderName, StringComparison.OrdinalIgnoreCase))
            return null;
        var installFolder = Path.GetDirectoryName(appFolder);
        return installFolder != null && File.Exists(Path.Combine(installFolder, ExeName)) ? installFolder : null;
    }

    private static readonly HttpClient s_http = CreateClient();

    private static readonly JsonSerializerOptions s_json = new() { PropertyNameCaseInsensitive = true };

    private static readonly object s_lock = new();
    private static Task<UpdateInfo?>? s_inFlight;

    /// <summary>
    /// Raised when <see cref="State"/>, <see cref="AvailableVersion"/> or <see cref="DownloadPercent"/> changes.
    /// May be raised on a background thread.
    /// </summary>
    public static event EventHandler? StateChanged;

    public static UpdateState State { get; private set; } = UpdateState.Idle;

    /// <summary>The newer version found by the last check, while it downloads and once it's ready.</summary>
    public static Version? AvailableVersion { get; private set; }

    /// <summary>0–100 while downloading.</summary>
    public static int DownloadPercent { get; private set; }

    /// <summary>The downloaded update, ready to install (kept for the rest of the session).</summary>
    public static UpdateInfo? ReadyUpdate { get; private set; }

    /// <summary>Why the last check failed, when <see cref="State"/> is <see cref="UpdateState.Failed"/>.</summary>
    public static string? LastError { get; private set; }

    private static HttpClient CreateClient()
    {
        var client = new HttpClient { Timeout = Timeout.InfiniteTimeSpan }; // downloads are large; requests set their own timeouts
        // GitHub's API requires a User-Agent.
        client.DefaultRequestHeaders.UserAgent.Add(new ProductInfoHeaderValue(Repo, CurrentVersion.ToString(3)));
        return client;
    }

    private static void SetState(UpdateState state)
    {
        State = state;
        StateChanged?.Invoke(null, EventArgs.Empty);
    }

    /// <summary>
    /// Finds the latest release. Returns null when this version is current (or newer). When there's a newer one,
    /// downloads its .zip in the background, verifies it against the digest GitHub publishes, extracts it, and
    /// returns it.
    /// A call while a check is already running joins that check rather than starting another download.
    /// </summary>
    /// <exception cref="UpdateException">The release couldn't be read or downloaded.</exception>
    public static Task<UpdateInfo?> CheckAndDownloadAsync()
    {
        lock (s_lock)
        {
            if (s_inFlight is { IsCompleted: false } running) return running;
            return s_inFlight = Task.Run(CheckAndDownloadCoreAsync);
        }
    }

    private static async Task<UpdateInfo?> CheckAndDownloadCoreAsync()
    {
        LastError = null;
        DownloadPercent = 0;
        SetState(UpdateState.Checking);
        try
        {
            var release = await GetLatestReleaseAsync(CancellationToken.None);
            if (release == null || !TryParseTag(release.TagName, out var latest) || latest <= CurrentVersion)
            {
                SetState(UpdateState.UpToDate);
                return null;
            }

            AvailableVersion = latest;
            if (ReadyUpdate is { } done && done.Version == latest && Directory.Exists(done.PackageFolder))
            {
                SetState(UpdateState.Ready);
                return done;
            }

            if (InstallFolder == null)
                throw new UpdateException($"Version {latest.ToString(3)} is available. This copy isn't running from a release folder, so it can't update itself: get the new version from GitHub.");

            var asset = PickAsset(release.Assets)
                ?? throw new UpdateException($"Version {latest.ToString(3)} is available, but its release has no .zip to download. Get it from GitHub instead.");

            SetState(UpdateState.Downloading);
            Action<double> progress = fraction =>
            {
                int percent = (int)(fraction * 100);
                if (percent == DownloadPercent) return;
                DownloadPercent = percent;
                StateChanged?.Invoke(null, EventArgs.Empty);
            };
            var package = await DownloadAsync(asset, latest, progress, CancellationToken.None);
            ReadyUpdate = new UpdateInfo(latest, release.TagName, release.HtmlUrl ?? ReleasesUrl, release.Body, package);
            SetState(UpdateState.Ready);
            return ReadyUpdate;
        }
        catch (Exception ex)
        {
            LastError = ex is UpdateException ? ex.Message : $"Couldn't check for updates: {ex.Message}";
            SetState(UpdateState.Failed);
            throw ex as UpdateException ?? new UpdateException(LastError, ex);
        }
    }

    private static async Task<GitHubRelease?> GetLatestReleaseAsync(CancellationToken cancel)
    {
        using var request = new HttpRequestMessage(HttpMethod.Get, LatestReleaseApi);
        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.github+json"));
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancel);
        timeout.CancelAfter(TimeSpan.FromSeconds(30));
        try
        {
            using var response = await s_http.SendAsync(request, timeout.Token);
            // 404: no published releases yet.
            if (response.StatusCode == System.Net.HttpStatusCode.NotFound) return null;
            if (response.StatusCode == System.Net.HttpStatusCode.Forbidden)
                throw new UpdateException("GitHub is limiting requests from this network. Try again later.");
            response.EnsureSuccessStatusCode();
            await using var stream = await response.Content.ReadAsStreamAsync(timeout.Token);
            return await JsonSerializer.DeserializeAsync<GitHubRelease>(stream, s_json, timeout.Token);
        }
        catch (OperationCanceledException) when (!cancel.IsCancellationRequested)
        {
            throw new UpdateException("GitHub didn't respond. Check your internet connection and try again.");
        }
        catch (HttpRequestException ex)
        {
            throw new UpdateException($"Couldn't reach GitHub: {ex.Message}", ex);
        }
        catch (JsonException ex)
        {
            throw new UpdateException("GitHub's response couldn't be read.", ex);
        }
    }

    /// <summary>
    /// The release's .zip for this machine: the one named for this architecture ("…-win-x64.zip", "…-win-arm64.zip")
    /// if there is one, otherwise the only .zip named like the app.
    /// </summary>
    private static GitHubAsset? PickAsset(List<GitHubAsset>? assets)
    {
        var zips = (assets ?? [])
            .Where(a => a.Name.EndsWith(".zip", StringComparison.OrdinalIgnoreCase)
                        && a.Name.StartsWith(Repo, StringComparison.OrdinalIgnoreCase)
                        && a.BrowserDownloadUrl != null)
            .ToList();
        if (zips.Count == 0) return null;

        string rid = "win-" + RuntimeInformation.ProcessArchitecture.ToString(); // win-X64, win-X86, win-Arm64
        return zips.FirstOrDefault(a => Path.GetFileNameWithoutExtension(a.Name).EndsWith(rid, StringComparison.OrdinalIgnoreCase))
            ?? (zips.Count == 1 ? zips[0] : null);
    }

    /// <summary>Downloads the release's .zip, checks it, and extracts it. Returns the extracted folder.</summary>
    private static async Task<string> DownloadAsync(GitHubAsset asset, Version version, Action<double>? progress, CancellationToken cancel)
    {
        var folder = Path.Combine(DownloadFolder, version.ToString(3));
        Directory.CreateDirectory(folder);
        var target = Path.Combine(folder, asset.Name);
        var partial = target + ".download";
        var package = Path.Combine(folder, "package");

        try
        {
            using var response = await s_http.GetAsync(asset.BrowserDownloadUrl, HttpCompletionOption.ResponseHeadersRead, cancel);
            response.EnsureSuccessStatusCode();
            long? total = response.Content.Headers.ContentLength ?? (asset.Size > 0 ? asset.Size : null);

            using var sha = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
            await using (var source = await response.Content.ReadAsStreamAsync(cancel))
            await using (var output = new FileStream(partial, FileMode.Create, FileAccess.Write, FileShare.None, 81920, useAsync: true))
            {
                var buffer = new byte[81920];
                long read = 0;
                int n;
                while ((n = await source.ReadAsync(buffer, cancel)) > 0)
                {
                    await output.WriteAsync(buffer.AsMemory(0, n), cancel);
                    sha.AppendData(buffer, 0, n);
                    read += n;
                    if (total > 0) progress?.Invoke((double)read / total.Value);
                }
            }

            // GitHub publishes "sha256:<hex>" for each asset; refuse a download that doesn't match.
            var expected = asset.Digest is { } d && d.StartsWith("sha256:", StringComparison.OrdinalIgnoreCase) ? d[7..] : null;
            var actual = Convert.ToHexString(sha.GetHashAndReset());
            if (expected != null && !string.Equals(expected, actual, StringComparison.OrdinalIgnoreCase))
                throw new UpdateException("The downloaded update didn't match the release's checksum, so it wasn't kept. Try again later.");

            // Extract it now rather than at install time, so a broken download is reported here, not after the
            // user has agreed to restart.
            if (Directory.Exists(package)) Directory.Delete(package, recursive: true);
            try
            {
                ZipFile.ExtractToDirectory(partial, package);
            }
            catch (InvalidDataException ex)
            {
                throw new UpdateException("The downloaded update isn't a valid .zip, so it wasn't kept. Try again later.", ex);
            }
            if (!File.Exists(Path.Combine(package, ExeName)) || !File.Exists(Path.Combine(package, AppFolderName, ExeName)))
            {
                Directory.Delete(package, recursive: true);
                throw new UpdateException($"The downloaded update doesn't contain {ExeName} and {AppFolderName}\\{ExeName}. Get it from GitHub instead.");
            }
            return package;
        }
        catch (HttpRequestException ex)
        {
            throw new UpdateException($"Couldn't download the update: {ex.Message}", ex);
        }
        catch (IOException ex)
        {
            throw new UpdateException($"Couldn't save the update: {ex.Message}", ex);
        }
        finally
        {
            TryDelete(partial);
        }
    }

    /// <summary>
    /// Starts the downloaded release's launcher to install it into <see cref="InstallFolder"/>. The caller then closes
    /// this instance at once: the launcher waits for it to exit, replaces app\, and starts the new version. If the
    /// folder needs admin rights, the launcher asks for them, and reports it if the user declines.
    /// </summary>
    /// <exception cref="UpdateException">The launcher couldn't be started.</exception>
    public static void Install(UpdateInfo update)
    {
        var target = InstallFolder
            ?? throw new UpdateException("This copy isn't running from a release folder, so it can't update itself. Get the new version from GitHub.");
        var launcher = Path.Combine(update.PackageFolder, ExeName);
        if (!File.Exists(launcher) || !File.Exists(Path.Combine(update.PackageFolder, AppFolderName, ExeName)))
            throw new UpdateException("The downloaded update is missing. Check for updates again.");

        try
        {
            var start = new ProcessStartInfo(launcher)
            {
                UseShellExecute = false,
                WorkingDirectory = update.PackageFolder,
            };
            foreach (var arg in new[] { "--apply-update", "--target", target, "--wait", Environment.ProcessId.ToString() })
                start.ArgumentList.Add(arg);
            using var process = Process.Start(start) ?? throw new UpdateException("Couldn't start the installer.");
        }
        catch (System.ComponentModel.Win32Exception ex)
        {
            throw new UpdateException($"Couldn't start the installer: {ex.Message}", ex);
        }
    }

    /// <summary>At startup: removes the previous version left by an update, and downloads no longer needed.</summary>
    public static void CleanUpAfterUpdate() => _ = Task.Run(async () =>
    {
        // The launcher normally removes app.old itself; this catches one it couldn't.
        if (InstallFolder != null)
        {
            var old = Path.Combine(InstallFolder, AppFolderName + ".old");
            try
            {
                if (Directory.Exists(old)) Directory.Delete(old, recursive: true);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Could not remove the previous version: {ex.Message}");
            }
        }

        // Right after an update the launcher that installed it, which runs from the download, may still be closing.
        for (int attempt = 0; attempt < 5 && Directory.Exists(DownloadFolder); attempt++)
        {
            if (attempt > 0) await Task.Delay(TimeSpan.FromSeconds(2));
            try
            {
                foreach (var dir in Directory.GetDirectories(DownloadFolder))
                {
                    // Keep a download for a version newer than this one (not installed yet).
                    if (Version.TryParse(Path.GetFileName(dir), out var v) && Normalize(v) > CurrentVersion) continue;
                    Directory.Delete(dir, recursive: true);
                }
                break;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Could not clean up old updates: {ex.Message}");
            }
        }
    });

    /// <summary>"v1.2.3", "1.2", "V1.2.3-beta" → 1.2.3 (anything after a '-' or '+' is ignored).</summary>
    public static bool TryParseTag(string? tag, out Version version)
    {
        version = new Version(0, 0, 0);
        if (string.IsNullOrWhiteSpace(tag)) return false;
        var text = tag.Trim().TrimStart('v', 'V');
        int cut = text.IndexOfAny(['-', '+', ' ']);
        if (cut >= 0) text = text[..cut];
        if (!text.Contains('.')) text += ".0";
        if (!Version.TryParse(text, out var parsed)) return false;
        version = Normalize(parsed);
        return true;
    }

    /// <summary>Major.Minor.Build, so 1.2 == 1.2.0 and the assembly's 1.2.0.0 == tag 1.2.0.</summary>
    private static Version Normalize(Version v) => new(v.Major, Math.Max(v.Minor, 0), Math.Max(v.Build, 0));

    private static void TryDelete(string path)
    {
        try
        {
            if (File.Exists(path)) File.Delete(path);
        }
        catch (Exception ex)
        {
            Debug.WriteLine($"Could not delete {path}: {ex.Message}");
        }
    }

    private sealed class GitHubRelease
    {
        [JsonPropertyName("tag_name")] public string TagName { get; set; } = "";
        [JsonPropertyName("html_url")] public string? HtmlUrl { get; set; }
        [JsonPropertyName("body")] public string? Body { get; set; }
        [JsonPropertyName("assets")] public List<GitHubAsset>? Assets { get; set; }
    }

    private sealed class GitHubAsset
    {
        [JsonPropertyName("name")] public string Name { get; set; } = "";
        [JsonPropertyName("browser_download_url")] public string? BrowserDownloadUrl { get; set; }
        [JsonPropertyName("size")] public long Size { get; set; }
        [JsonPropertyName("digest")] public string? Digest { get; set; }
    }
}

public enum UpdateState
{
    /// <summary>Not checked this session.</summary>
    Idle,
    Checking,
    UpToDate,
    Downloading,
    /// <summary>Downloaded and waiting to be installed (<see cref="UpdateService.ReadyUpdate"/>).</summary>
    Ready,
    Failed,
}

/// <summary>An update check or install failed; the message is shown to the user.</summary>
public sealed class UpdateException(string message, Exception? inner = null) : Exception(message, inner);

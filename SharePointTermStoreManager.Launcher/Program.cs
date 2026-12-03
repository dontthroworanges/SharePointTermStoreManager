using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Threading;

namespace SharePointTermStoreManager.Launcher;

/// <summary>
/// Starts app\SharePointTermStoreManager.exe from the folder this .exe is in, and installs updates.
/// </summary>
/// <remarks>
/// <para>Normal start: passes its command line on to the app and exits.</para>
/// <para>
/// <c>--apply-update --target &lt;install folder&gt; [--wait &lt;pid&gt;] [--no-start]</c>: run by the app from a
/// downloaded, extracted release (never from the install folder itself). Waits for the app to close, replaces the
/// install folder's app\ with the release's (keeping the old one as app.old until the new one is in place), copies
/// the release's top-level files (this launcher) over the installed ones, and starts the app again. If the install
/// folder needs admin rights, it runs a second, elevated copy of itself just for the file changes (with
/// --no-start), so the app is still started as the user, not as admin.
/// </para>
/// </remarks>
internal static class Program
{
    private const string AppFolderName = "app";
    private const string ExeName = "SharePointTermStoreManager.exe";
    private const string Title = "SharePoint Term Store Manager";
    private const int ErrorCancelled = 1223; // the user said no to the UAC prompt

    private static string Here => AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\');

    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
            if (args.Length > 0 && args[0] == "--apply-update") return ApplyUpdate(args);
            return Launch(Here, ArgumentsAfterExe());
        }
        catch (Exception ex)
        {
            ShowMessage($"Something went wrong: {ex.Message}", MB_ICONERROR);
            return 1;
        }
    }

    // ---- Start the app ------------------------------------------------------------------------------------------

    private static int Launch(string installFolder, string arguments)
    {
        RecoverInterruptedUpdate(installFolder);
        var appFolder = Path.Combine(installFolder, AppFolderName);
        var exe = Path.Combine(appFolder, ExeName);
        if (!File.Exists(exe))
        {
            ShowMessage($"Couldn't find {AppFolderName}\\{ExeName} in {installFolder}.\n\n" +
                        "Keep the app folder next to this file, or download the app again from GitHub.", MB_ICONERROR);
            return 2;
        }
        Process.Start(new ProcessStartInfo(exe, arguments) { UseShellExecute = false, WorkingDirectory = appFolder })?.Dispose();
        return 0;
    }

    /// <summary>
    /// If an update stopped between moving app\ aside and putting the new one in place, puts the old one back.
    /// </summary>
    private static void RecoverInterruptedUpdate(string installFolder)
    {
        var app = Path.Combine(installFolder, AppFolderName);
        var old = app + ".old";
        if (Directory.Exists(app) || !Directory.Exists(old)) return;
        try
        {
            Directory.Move(old, app);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // Launch reports the missing app.
        }
    }

    /// <summary>This process's command line without its own path, to pass on unchanged.</summary>
    private static string ArgumentsAfterExe()
    {
        var line = Environment.CommandLine.TrimStart();
        int end = line.StartsWith("\"") ? line.IndexOf('"', 1) : line.IndexOf(' ');
        return end < 0 ? "" : line.Substring(end + 1).TrimStart();
    }

    // ---- Install an update --------------------------------------------------------------------------------------

    private static int ApplyUpdate(string[] args)
    {
        string? target = null;
        int waitFor = 0;
        bool start = true;
        for (int i = 1; i < args.Length; i++)
        {
            switch (args[i])
            {
                case "--target" when i + 1 < args.Length: target = args[++i].TrimEnd('\\'); break;
                case "--wait" when i + 1 < args.Length: int.TryParse(args[++i], out waitFor); break;
                case "--no-start": start = false; break;
            }
        }
        if (string.IsNullOrEmpty(target) || !Directory.Exists(target))
        {
            ShowMessage("The update wasn't installed: the app's folder wasn't given or doesn't exist.", MB_ICONERROR);
            return 1;
        }
        if (string.Equals(Path.GetFullPath(target), Path.GetFullPath(Here), StringComparison.OrdinalIgnoreCase))
        {
            ShowMessage("The update wasn't installed: it has to run from the downloaded release, not the app's own folder.", MB_ICONERROR);
            return 1;
        }

        if (waitFor > 0 && !WaitForExit(waitFor, TimeSpan.FromMinutes(2)))
        {
            ShowMessage("The update wasn't installed because the app didn't close. Close it and try again.", MB_ICONWARNING);
            return 1;
        }

        bool installed = false;
        string? problem = null;
        if (CanWriteTo(target!))
        {
            try
            {
                Install(Here, target!);
                installed = true;
            }
            catch (Exception ex)
            {
                problem = $"The update wasn't installed: {ex.Message}";
            }
        }
        else if (IsElevated())
        {
            problem = $"The update wasn't installed: {target} can't be written to, even as administrator.";
        }
        else
        {
            // Only the file changes run as admin; this copy stays as the user, to start the app afterwards.
            try
            {
                using var elevated = Process.Start(new ProcessStartInfo(Path.Combine(Here, ExeName),
                    $"--apply-update --target \"{target}\" --no-start")
                {
                    UseShellExecute = true,
                    Verb = "runas",
                    WorkingDirectory = Here,
                });
                elevated!.WaitForExit();
                installed = elevated.ExitCode == 0; // if not, the elevated copy has already said why
            }
            catch (Win32Exception ex) when (ex.NativeErrorCode == ErrorCancelled)
            {
                problem = "The update wasn't installed: Windows needs administrator permission to replace the app in its folder.";
            }
        }

        if (problem != null)
            ShowMessage(start ? problem + "\n\nThe current version will start again." : problem, MB_ICONWARNING);
        if (start) Launch(target!, "");
        return installed ? 0 : 1;
    }

    /// <summary>
    /// Replaces target\app with source\app, and copies source's top-level files (the launcher) into target.
    /// If the new app\ can't be put in place, the old one is put back.
    /// </summary>
    private static void Install(string source, string target)
    {
        var sourceApp = Path.Combine(source, AppFolderName);
        if (!File.Exists(Path.Combine(sourceApp, ExeName)))
            throw new InvalidOperationException("the downloaded release is incomplete. Check for updates again.");

        var app = Path.Combine(target, AppFolderName);
        var staged = app + ".new";
        var old = app + ".old";

        // Copy first, while the current version is still whole: a failure here changes nothing.
        DeleteDirectory(staged);
        CopyDirectory(sourceApp, staged);

        DeleteDirectory(old);
        // The app has just exited; Windows can take a moment to let go of its files.
        if (Directory.Exists(app)) Retry(() => Directory.Move(app, old));
        try
        {
            Retry(() => Directory.Move(staged, app));
        }
        catch
        {
            if (!Directory.Exists(app) && Directory.Exists(old)) Directory.Move(old, app);
            throw;
        }

        // The launcher (and anything else a release puts beside app\). The app itself is already updated, so a
        // failure here (e.g. someone has the old launcher open) is left for the next update to fix.
        foreach (var file in Directory.GetFiles(source))
        {
            try
            {
                Retry(() => File.Copy(file, Path.Combine(target, Path.GetFileName(file)), overwrite: true));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
            }
        }

        // Best effort: the app also removes app.old on its next start.
        try
        {
            DeleteDirectory(old);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
        }
    }

    private static void CopyDirectory(string from, string to)
    {
        Directory.CreateDirectory(to);
        foreach (var file in Directory.GetFiles(from))
            File.Copy(file, Path.Combine(to, Path.GetFileName(file)), overwrite: true);
        foreach (var dir in Directory.GetDirectories(from))
            CopyDirectory(dir, Path.Combine(to, Path.GetFileName(dir)));
    }

    private static void DeleteDirectory(string path)
    {
        if (Directory.Exists(path)) Retry(() => Directory.Delete(path, recursive: true));
    }

    /// <summary>Retries a file operation for up to ~10 seconds while something still has the files open.</summary>
    private static void Retry(Action action)
    {
        for (int attempt = 1; ; attempt++)
        {
            try
            {
                action();
                return;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException && attempt < 20)
            {
                Thread.Sleep(500);
            }
        }
    }

    private static bool WaitForExit(int processId, TimeSpan timeout)
    {
        try
        {
            using var process = Process.GetProcessById(processId);
            return process.WaitForExit((int)timeout.TotalMilliseconds);
        }
        catch (ArgumentException)
        {
            return true; // already gone
        }
    }

    private static bool CanWriteTo(string folder)
    {
        try
        {
            var probe = Path.Combine(folder, $".write-test-{Guid.NewGuid():N}");
            using (new FileStream(probe, FileMode.CreateNew, FileAccess.Write, FileShare.None, 1, FileOptions.DeleteOnClose)) { }
            return true;
        }
        catch (UnauthorizedAccessException)
        {
            return false;
        }
        catch (IOException)
        {
            return false;
        }
    }

    private static bool IsElevated()
    {
        using var identity = WindowsIdentity.GetCurrent();
        return new WindowsPrincipal(identity).IsInRole(WindowsBuiltInRole.Administrator);
    }

    // ---- Messages -----------------------------------------------------------------------------------------------

    private const uint MB_ICONERROR = 0x10;
    private const uint MB_ICONWARNING = 0x30;
    private const uint MB_SETFOREGROUND = 0x10000;

    private static void ShowMessage(string text, uint icon) => MessageBoxW(IntPtr.Zero, text, Title, icon | MB_SETFOREGROUND);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int MessageBoxW(IntPtr owner, string text, string caption, uint type);
}

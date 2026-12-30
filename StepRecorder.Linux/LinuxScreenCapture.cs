using System.ComponentModel;
using System.Diagnostics;

namespace StepRecorder.Linux;

internal static class LinuxScreenCapture
{
    public static async Task CaptureAsync(string outputPath)
    {
        var candidates = OperatingSystem.IsLinux() && !string.IsNullOrEmpty(Environment.GetEnvironmentVariable("WAYLAND_DISPLAY"))
            ? new[]
            {
                new CaptureCommand("grim", outputPath),
                new CaptureCommand("spectacle", "-b", "-n", "-o", outputPath),
                new CaptureCommand("gnome-screenshot", "--file", outputPath)
            }
            : new[]
            {
                new CaptureCommand("import", "-window", "root", outputPath),
                new CaptureCommand("scrot", outputPath),
                new CaptureCommand("gnome-screenshot", "--file", outputPath),
                new CaptureCommand("spectacle", "-b", "-n", "-o", outputPath)
            };

        var errors = new List<string>();
        foreach (var candidate in candidates)
        {
            var executable = FindExecutable(candidate.Name);
            if (executable is null)
                continue;

            try
            {
                using var process = new Process
                {
                    StartInfo = new ProcessStartInfo(executable)
                    {
                        UseShellExecute = false,
                        RedirectStandardError = true
                    }
                };

                foreach (var argument in candidate.Arguments)
                    process.StartInfo.ArgumentList.Add(argument);

                process.Start();
                var standardErrorTask = process.StandardError.ReadToEndAsync();
                using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(20));
                try
                {
                    await process.WaitForExitAsync(timeout.Token);
                }
                catch (OperationCanceledException)
                {
                    process.Kill(entireProcessTree: true);
                    await process.WaitForExitAsync();
                    var timeoutError = await standardErrorTask;
                    errors.Add($"{candidate.Name}: timed out {timeoutError.Trim()}");
                    if (File.Exists(outputPath))
                        File.Delete(outputPath);
                    continue;
                }

                if (process.ExitCode == 0 && File.Exists(outputPath) && new FileInfo(outputPath).Length > 0)
                {
                    await standardErrorTask;
                    return;
                }

                var standardError = await standardErrorTask;
                errors.Add($"{candidate.Name}: {standardError.Trim()}");
                if (File.Exists(outputPath))
                    File.Delete(outputPath);
            }
            catch (Win32Exception ex)
            {
                errors.Add($"{candidate.Name}: {ex.Message}");
                if (File.Exists(outputPath))
                    File.Delete(outputPath);
            }
            catch (InvalidOperationException ex)
            {
                errors.Add($"{candidate.Name}: {ex.Message}");
                if (File.Exists(outputPath))
                    File.Delete(outputPath);
            }
        }

        throw new InvalidOperationException(string.Join(" | ", errors));
    }

    private static string? FindExecutable(string name)
    {
        var path = Environment.GetEnvironmentVariable("PATH");
        if (string.IsNullOrWhiteSpace(path))
            return null;

        foreach (var directory in path.Split(Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries))
        {
            var candidate = Path.Combine(directory, name);
            if (File.Exists(candidate))
                return candidate;
        }

        return null;
    }

    private sealed record CaptureCommand(string Name, params string[] Arguments);
}

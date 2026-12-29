using System;
using System.Diagnostics;
using System.IO;

class Launcher
{
    static void Main()
    {
        string baseDir = AppDomain.CurrentDomain.BaseDirectory;
        var psi = new ProcessStartInfo
        {
            FileName = Path.Combine(baseDir, ".venv\\Scripts\\pythonw.exe"),
            Arguments = "\"" + Path.Combine(baseDir, "gui.py") + "\"",
            WorkingDirectory = baseDir,
            UseShellExecute = false,
            CreateNoWindow = true
        };
        psi.EnvironmentVariables["PADDLE_PDX_CACHE_HOME"] = Path.Combine(baseDir, "models");
        Process.Start(psi);
    }
}

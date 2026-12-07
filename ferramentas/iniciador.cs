// Iniciador do PC Maintenance / Manutencao do PC.
// Abre o ManutencaoPC.ps1 (na mesma pasta) sem mostrar nenhuma janela de console.
// Compilado por ferramentas\gerar-iniciador.ps1 com o csc do .NET Framework.
using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

[assembly: AssemblyTitle("PC Maintenance")]
[assembly: AssemblyProduct("PC Maintenance")]
[assembly: AssemblyDescription("Launcher for ManutencaoPC.ps1 (open source, MIT)")]
[assembly: AssemblyCompany("Samuel Ribeiro")]
[assembly: AssemblyCopyright("MIT License")]
[assembly: AssemblyVersion("2.1.0.0")]
[assembly: AssemblyFileVersion("2.1.0.0")]

static class Iniciador
{
    [STAThread]
    static int Main(string[] args)
    {
        string pasta = AppDomain.CurrentDomain.BaseDirectory;
        string script = Path.Combine(pasta, "ManutencaoPC.ps1");
        if (!File.Exists(script))
        {
            MessageBox.Show("ManutencaoPC.ps1 not found in:\n" + pasta + "\n\nExtract all files from the .zip into the same folder.",
                "PC Maintenance", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
        string extra = "";
        foreach (string a in args) extra += " \"" + a.Replace("\"", "") + "\"";

        string ps = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe");
        var psi = new ProcessStartInfo(ps,
            "-NoProfile -ExecutionPolicy Bypass -STA -File \"" + script + "\"" + extra);
        psi.UseShellExecute = false;
        psi.CreateNoWindow = true;
        psi.WorkingDirectory = pasta;
        try { Process.Start(psi); }
        catch (Exception e)
        {
            MessageBox.Show(e.Message, "PC Maintenance", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
        return 0;
    }
}

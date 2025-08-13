using System;
using System.Diagnostics;
using System.IO;
using Microsoft.Win32;

namespace OfficeUpdater
{
    internal static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            // Lance la mise à jour d'Office que l'on fournisse l'argument ou non
            UpdateOffice();
        }

        public static void UpdateOffice()
        {
            string officeUpdaterPath = GetOfficeUpdaterPath();

            if (!string.IsNullOrEmpty(officeUpdaterPath) && File.Exists(officeUpdaterPath))
            {
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo
                    {
                        FileName = officeUpdaterPath,
                        Arguments = "/update user",
                        UseShellExecute = false,      // Important pour masquer la fenêtre
                        CreateNoWindow = true,        // Pas de fenêtre de console
                        WindowStyle = ProcessWindowStyle.Hidden
                    };

                    Process process = Process.Start(psi);
                    process.WaitForExit();
                }
                catch (Exception ex)
                {
                    File.AppendAllText("update_log.txt", $"Erreur : {ex.Message}\n");
                }
            }
            else
            {
                File.AppendAllText("update_log.txt", "Impossible de trouver l'outil de mise à jour d'Office.\n");
            }
        }

        private static string GetOfficeUpdaterPath()
        {
            // Vérifie le registre pour trouver l'emplacement de Click-to-Run
            string[] registryKeys =
            {
                @"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
                @"HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun\Configuration"
            };

            foreach (var key in registryKeys)
            {
                var path = Registry.GetValue(key, "ClientExecutable", null) as string;
                if (!string.IsNullOrEmpty(path))
                {
                    return path;
                }
            }

            // Chemin par défaut si registre introuvable
            return @"C:\Program Files\Common Files\Microsoft Shared\ClickToRun\OfficeC2RClient.exe";
        }
    }
}

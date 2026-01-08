using System;
using System.Diagnostics;
using System.Linq;
using System.Windows.Forms;

namespace DocumentToPdfConverter
{
    /// <summary>
    /// Uygulamanın ana giriş noktası
    /// </summary>
    internal static class Program
    {
        /// <summary>
        /// Uygulamanın başlangıç metodu
        /// </summary>
        [STAThread]
        static void Main()
        {
            // Uygulama kapandığında tüm Office process'lerini temizle
            AppDomain.CurrentDomain.ProcessExit += OnProcessExit;
            Application.ApplicationExit += OnApplicationExit;
            
            // Beklenmeyen kapanmalarda da temizlik yap
            AppDomain.CurrentDomain.UnhandledException += OnUnhandledException;
            
            // Windows Forms uygulaması için görsel stilleri etkinleştir
            Application.EnableVisualStyles();
            
            // Metin render ayarlarını varsayılan olarak ayarla
            Application.SetCompatibleTextRenderingDefault(false);
            
            // Ana formu başlat ve uygulamayı çalıştır
            Application.Run(new MainForm());
        }

        /// <summary>
        /// Uygulama kapanırken çağrılır - Tüm Office process'lerini temizler
        /// </summary>
        private static void OnApplicationExit(object? sender, EventArgs e)
        {
            CleanupAllOfficeProcesses();
        }

        /// <summary>
        /// Process sonlanırken çağrılır - Tüm Office process'lerini temizler
        /// </summary>
        private static void OnProcessExit(object? sender, EventArgs e)
        {
            CleanupAllOfficeProcesses();
        }

        /// <summary>
        /// Beklenmeyen hata durumunda çağrılır - Tüm Office process'lerini temizler
        /// </summary>
        private static void OnUnhandledException(object sender, UnhandledExceptionEventArgs e)
        {
            CleanupAllOfficeProcesses();
        }

        /// <summary>
        /// Tüm Word ve Excel process'lerini zorla temizler
        /// </summary>
        private static void CleanupAllOfficeProcesses()
        {
            try
            {
                // Tüm Word process'lerini kapat
                var wordProcesses = Process.GetProcessesByName("WINWORD");
                foreach (var process in wordProcesses)
                {
                    try
                    {
                        if (!process.HasExited)
                        {
                            process.Kill();
                            process.WaitForExit(1000);
                        }
                    }
                    catch { }
                }

                // Tüm Excel process'lerini kapat
                var excelProcesses = Process.GetProcessesByName("EXCEL");
                foreach (var process in excelProcesses)
                {
                    try
                    {
                        if (!process.HasExited)
                        {
                            process.Kill();
                            process.WaitForExit(1000);
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }
    }
}

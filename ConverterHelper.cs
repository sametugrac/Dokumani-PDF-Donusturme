using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;
using Excel = Microsoft.Office.Interop.Excel;

namespace DocumentToPdfConverter
{
    /// <summary>
    /// Word ve Excel dosyalarını PDF'ye dönüştürmek için yardımcı sınıf
    /// Microsoft Office Interop kütüphanelerini kullanır
    /// </summary>
    public class ConverterHelper : IDisposable
    {
        // Uygulamanın açtığı Word ve Excel process ID'lerini takip et
        private HashSet<int> wordProcessIds = new HashSet<int>();
        private HashSet<int> excelProcessIds = new HashSet<int>();
        private bool disposed = false;
        
        // PERFORMANS: Tek bir Word ve Excel instance'ı kullan (tüm dosyalar için)
        private Word.Application? sharedWordApp = null;
        private Excel.Application? sharedExcelApp = null;
        private int conversionCount = 0;
        /// <summary>
        /// PDF dosyasının zaten var olup olmadığını kontrol eder
        /// </summary>
        /// <param name="pdfPath">Kontrol edilecek PDF dosyasının yolu</param>
        /// <returns>Dosya varsa true, yoksa false</returns>
        public bool PdfAlreadyExists(string pdfPath)
        {
            return File.Exists(pdfPath);
        }

        /// <summary>
        /// Dosya boyutunu MB cinsinden döndürür
        /// </summary>
        /// <param name="filePath">Dosya yolu</param>
        /// <returns>Dosya boyutu (MB)</returns>
        public double GetFileSizeInMB(string filePath)
        {
            if (!File.Exists(filePath))
                return 0;

            FileInfo fileInfo = new FileInfo(filePath);
            return Math.Round(fileInfo.Length / (1024.0 * 1024.0), 2);
        }
        /// <summary>
        /// Sadece uygulamanın açtığı Office process'lerini temizler
        /// </summary>
        private void CleanupTrackedProcesses()
        {
            try
            {
                // Takip edilen Word process'lerini temizle
                foreach (int processId in wordProcessIds.ToList())
                {
                    try
                    {
                        var process = Process.GetProcessById(processId);
                        if (!process.HasExited)
                        {
                            process.Kill();
                            process.WaitForExit(2000);
                        }
                        wordProcessIds.Remove(processId);
                    }
                    catch
                    {
                        // Process zaten kapanmış olabilir
                        wordProcessIds.Remove(processId);
                    }
                }

                // Takip edilen Excel process'lerini temizle
                foreach (int processId in excelProcessIds.ToList())
                {
                    try
                    {
                        var process = Process.GetProcessById(processId);
                        if (!process.HasExited)
                        {
                            process.Kill();
                            process.WaitForExit(2000);
                        }
                        excelProcessIds.Remove(processId);
                    }
                    catch
                    {
                        // Process zaten kapanmış olabilir
                        excelProcessIds.Remove(processId);
                    }
                }
            }
            catch (Exception)
            {
                // Temizlik işlemi başarısız olsa bile devam et
            }
        }

        /// <summary>
        /// Tüm kaynakları temizler (IDisposable pattern)
        /// </summary>
        public void Dispose()
        {
            Dispose(true);
            GC.SuppressFinalize(this);
        }

        /// <summary>
        /// Kaynakları temizler
        /// </summary>
        protected virtual void Dispose(bool disposing)
        {
            if (!disposed)
            {
                if (disposing)
                {
                    // Paylaşılan Word instance'ını kapat
                    if (sharedWordApp != null)
                    {
                        try
                        {
                            sharedWordApp.Quit(SaveChanges: false);
                            Marshal.FinalReleaseComObject(sharedWordApp);
                        }
                        catch { }
                        sharedWordApp = null;
                    }
                    
                    // Paylaşılan Excel instance'ını kapat
                    if (sharedExcelApp != null)
                    {
                        try
                        {
                            sharedExcelApp.Quit();
                            Marshal.FinalReleaseComObject(sharedExcelApp);
                        }
                        catch { }
                        sharedExcelApp = null;
                    }
                    
                    // Yönetilen kaynakları temizle
                    CleanupTrackedProcesses();
                }
                disposed = true;
            }
        }

        /// <summary>
        /// Destructor - Nesne yok edilirken çağrılır
        /// </summary>
        ~ConverterHelper()
        {
            Dispose(false);
        }
        /// <summary>
        /// Word dosyasını PDF formatına dönüştürür (OPTIMIZE EDİLMİŞ - Paylaşılan instance kullanır)
        /// </summary>
        /// <param name="inputPath">Dönüştürülecek Word dosyasının tam yolu</param>
        /// <param name="outputPath">Oluşturulacak PDF dosyasının tam yolu</param>
        public void ConvertWordToPdf(string inputPath, string outputPath)
        {
            Word.Document? wordDoc = null;
            bool needsCleanup = false;

            try
            {
                // PERFORMANS: Paylaşılan Word instance'ı kullan (ilk çağrıda oluştur)
                if (sharedWordApp == null)
                {
                    sharedWordApp = new Word.Application();
                    
                    // Process ID'yi al ve takip et
                    var wordProcesses = Process.GetProcessesByName("WINWORD");
                    if (wordProcesses.Length > 0)
                    {
                        int wordProcessId = wordProcesses.Max(p => p.Id);
                        wordProcessIds.Add(wordProcessId);
                    }
                    
                    // Word uygulamasını hızlı modda çalıştır
                    sharedWordApp.Visible = false;
                    sharedWordApp.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;
                    sharedWordApp.ScreenUpdating = false;
                    sharedWordApp.Options.UpdateLinksAtOpen = false;
                    sharedWordApp.Options.WarnBeforeSavingPrintingSendingMarkup = false;
                }

                // Word dosyasını aç
                wordDoc = sharedWordApp.Documents.Open(
                    FileName: inputPath,
                    ReadOnly: true,
                    ConfirmConversions: false,
                    AddToRecentFiles: false
                );

                // PERFORMANS: Her zaman ekran kalitesi kullan (en hızlı)
                wordDoc.ExportAsFixedFormat(
                    OutputFileName: outputPath,
                    ExportFormat: Word.WdExportFormat.wdExportFormatPDF,
                    OpenAfterExport: false,
                    OptimizeFor: Word.WdExportOptimizeFor.wdExportOptimizeForOnScreen, // EN HIZLI
                    CreateBookmarks: Word.WdExportCreateBookmarks.wdExportCreateNoBookmarks
                );
                
                conversionCount++;
            }
            catch (Exception ex)
            {
                needsCleanup = true;
                throw new Exception($"Word dosyası dönüştürülürken hata oluştu: {ex.Message}", ex);
            }
            finally
            {
                // Sadece dökümanı kapat (Word instance'ı açık kalsın)
                if (wordDoc != null)
                {
                    try
                    {
                        wordDoc.Close(SaveChanges: false);
                        Marshal.FinalReleaseComObject(wordDoc);
                    }
                    catch { }
                }
                
                // Hata durumunda Word'ü yeniden başlat
                if (needsCleanup && sharedWordApp != null)
                {
                    try
                    {
                        sharedWordApp.Quit(SaveChanges: false);
                        Marshal.FinalReleaseComObject(sharedWordApp);
                    }
                    catch { }
                    sharedWordApp = null;
                }
            }
        }

        /// <summary>
        /// Excel dosyasını PDF formatına dönüştürür (Her seferinde yeni instance - Daha stabil)
        /// </summary>
        /// <param name="inputPath">Dönüştürülecek Excel dosyasının tam yolu</param>
        /// <param name="outputPath">Oluşturulacak PDF dosyasının tam yolu</param>
        public void ConvertExcelToPdf(string inputPath, string outputPath)
        {
            Excel.Application? excelApp = null;
            Excel.Workbook? excelWorkbook = null;
            int excelProcessId = 0;

            try
            {
                // Her seferinde yeni Excel instance aç (daha stabil)
                excelApp = new Excel.Application();
                
                // Process ID'yi al ve takip et
                var excelProcesses = Process.GetProcessesByName("EXCEL");
                if (excelProcesses.Length > 0)
                {
                    excelProcessId = excelProcesses.Max(p => p.Id);
                    excelProcessIds.Add(excelProcessId);
                }
                
                // Excel uygulamasını tamamen arka planda çalıştır
                excelApp.Visible = false;
                excelApp.DisplayAlerts = false;
                excelApp.ScreenUpdating = false;  // Ekran güncellemelerini kapat
                
                // Excel dosyasını aç
                excelWorkbook = excelApp.Workbooks.Open(inputPath);

                // PDF'e dönüştür (OpenAfterPublish = false ile dialog'u engelle)
                excelWorkbook.ExportAsFixedFormat(
                    Type: Excel.XlFixedFormatType.xlTypePDF,
                    Filename: outputPath,
                    Quality: Excel.XlFixedFormatQuality.xlQualityStandard,
                    IncludeDocProperties: false,
                    IgnorePrintAreas: false,
                    OpenAfterPublish: false  // Bu dialog'u engellemeli
                );
                
                conversionCount++;
            }
            catch (Exception ex)
            {
                throw new Exception($"Excel dosyası dönüştürülürken hata oluştu: {ex.Message}", ex);
            }
            finally
            {
                // Workbook'u kapat
                if (excelWorkbook != null)
                {
                    try
                    {
                        excelWorkbook.Close(SaveChanges: false);
                        Marshal.FinalReleaseComObject(excelWorkbook);
                    }
                    catch { }
                    excelWorkbook = null;
                }
                
                // Excel uygulamasını kapat
                if (excelApp != null)
                {
                    try
                    {
                        excelApp.Quit();
                        Marshal.FinalReleaseComObject(excelApp);
                    }
                    catch { }
                    excelApp = null;
                }
                
                // Process'i temizle
                if (excelProcessId > 0)
                {
                    try
                    {
                        var process = Process.GetProcessById(excelProcessId);
                        if (!process.HasExited)
                        {
                            process.WaitForExit(1000);
                            if (!process.HasExited)
                            {
                                process.Kill();
                            }
                        }
                        excelProcessIds.Remove(excelProcessId);
                    }
                    catch
                    {
                        excelProcessIds.Remove(excelProcessId);
                    }
                }
            }
        }
    }
}

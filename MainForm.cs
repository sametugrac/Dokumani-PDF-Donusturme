using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace DocumentToPdfConverter
{
    /// <summary>
    /// Ana form sınıfı - Kullanıcı arayüzü ve toplu dönüştürme işlemlerini yönetir
    /// </summary>
    public partial class MainForm : Form
    {
        // Seçilen dosyaların listesi
        private List<string> selectedFiles = new List<string>();
        
        // Dönüştürme yardımcı sınıfı
        private ConverterHelper converter;

        /// <summary>
        /// Form yapıcı metodu - Form başlatıldığında çalışır
        /// </summary>
        public MainForm()
        {
            // Form bileşenlerini başlat
            InitializeComponent();
            
            // Dönüştürücü yardımcı sınıfını oluştur
            converter = new ConverterHelper();
            
            // İlerleme çubuğunu başlangıç durumuna getir
            progressBar.Value = 0;
            progressBar.Maximum = 100;
            
            // Form kapanırken kaynakları temizle
            this.FormClosing += MainForm_FormClosing;
        }

        /// <summary>
        /// Form kapanırken çalışır - Tüm kaynakları temizler
        /// </summary>
        private void MainForm_FormClosing(object? sender, FormClosingEventArgs e)
        {
            try
            {
                // Converter'ı dispose et (tüm Office process'lerini temizle)
                if (converter != null)
                {
                    converter.Dispose();
                }
            }
            catch (Exception ex)
            {
                // Hata olsa bile form kapansın
                System.Diagnostics.Debug.WriteLine($"Form kapatılırken hata: {ex.Message}");
            }
        }

        /// <summary>
        /// Dosya Ekle butonuna tıklandığında çalışır
        /// Kullanıcının birden fazla Word veya Excel dosyası seçmesini sağlar
        /// </summary>
        private void btnBrowse_Click(object sender, EventArgs e)
        {
            // Dosya seçme dialogunu oluştur
            using (OpenFileDialog openFileDialog = new OpenFileDialog())
            {
                // Dialog başlığını ayarla
                openFileDialog.Title = "Dönüştürülecek Dosyaları Seçin (Çoklu Seçim Yapabilirsiniz)";
                
                // Sadece Word ve Excel dosyalarını göster
                openFileDialog.Filter = "Office Dosyaları|*.doc;*.docx;*.xls;*.xlsx|" +
                                       "Word Dosyaları (*.doc;*.docx)|*.doc;*.docx|" +
                                       "Excel Dosyaları (*.xls;*.xlsx)|*.xls;*.xlsx|" +
                                       "Tüm Dosyalar (*.*)|*.*";
                
                // Varsayılan filtre indeksini ayarla (Office Dosyaları)
                openFileDialog.FilterIndex = 1;
                
                // Dosya var olmalı kontrolü
                openFileDialog.CheckFileExists = true;
                openFileDialog.CheckPathExists = true;
                
                // ÇOK ÖNEMLİ: Çoklu dosya seçimini aktif et
                openFileDialog.Multiselect = true;

                // Dialog açıldığında ve kullanıcı dosya seçtiyse
                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    // Seçilen dosyaları listeye ekle
                    foreach (string file in openFileDialog.FileNames)
                    {
                        // Dosya zaten listede yoksa ekle (tekrar eklemeyi önle)
                        if (!selectedFiles.Contains(file))
                        {
                            selectedFiles.Add(file);
                            lstFiles.Items.Add(Path.GetFileName(file)); // Sadece dosya adını göster
                        }
                    }
                    
                    // Dosya sayısını güncelle
                    UpdateFileCount();
                    
                    // Dönüştür butonunu aktif et (en az 1 dosya varsa)
                    btnConvert.Enabled = selectedFiles.Count > 0;
                    
                    // Durum mesajını güncelle
                    lblStatus.Text = $"{selectedFiles.Count} dosya seçildi. Dönüştürmeye hazır.";
                    lblStatus.ForeColor = System.Drawing.Color.DarkGreen;
                    
                    // İlerleme çubuğunu sıfırla
                    progressBar.Value = 0;
                    lblProgress.Text = "İlerleme: 0 / 0";
                }
            }
        }

        /// <summary>
        /// Listeyi Temizle butonuna tıklandığında çalışır
        /// Seçilen tüm dosyaları listeden kaldırır
        /// </summary>
        private void btnClearList_Click(object sender, EventArgs e)
        {
            // Kullanıcıya onay sor
            DialogResult result = MessageBox.Show(
                "Listedeki tüm dosyalar temizlenecek. Emin misiniz?",
                "Listeyi Temizle",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question
            );

            if (result == DialogResult.Yes)
            {
                // Dosya listesini ve ListBox'ı temizle
                selectedFiles.Clear();
                lstFiles.Items.Clear();
                
                // Dosya sayısını güncelle
                UpdateFileCount();
                
                // Dönüştür butonunu devre dışı bırak
                btnConvert.Enabled = false;
                
                // Durum mesajlarını sıfırla
                lblStatus.Text = "Liste temizlendi. Yeni dosyalar ekleyebilirsiniz.";
                lblStatus.ForeColor = System.Drawing.Color.DarkGreen;
                progressBar.Value = 0;
                lblProgress.Text = "İlerleme: 0 / 0";
            }
        }

        /// <summary>
        /// Dosya sayısı etiketini günceller
        /// </summary>
        private void UpdateFileCount()
        {
            lblFileCount.Text = $"Seçilen dosya sayısı: {selectedFiles.Count}";
        }

        /// <summary>
        /// Tümünü Dönüştür butonuna tıklandığında çalışır
        /// Seçilen tüm dosyaları sırayla PDF formatına dönüştürür
        /// </summary>
        private void btnConvert_Click(object sender, EventArgs e)
        {
            // Dosya seçilmemişse uyarı ver
            if (selectedFiles.Count == 0)
            {
                MessageBox.Show("Lütfen önce en az bir dosya seçin!", 
                              "Uyarı", 
                              MessageBoxButtons.OK, 
                              MessageBoxIcon.Warning);
                return;
            }

            // Kullanıcıya kayıt klasörü seçtir
            using (FolderBrowserDialog folderDialog = new FolderBrowserDialog())
            {
                folderDialog.Description = "PDF dosyalarının kaydedileceği klasörü seçin";
                folderDialog.ShowNewFolderButton = true;

                if (folderDialog.ShowDialog() == DialogResult.OK)
                {
                    // Butonları devre dışı bırak (işlem sırasında)
                    btnConvert.Enabled = false;
                    btnBrowse.Enabled = false;
                    btnClearList.Enabled = false;

                    // Başarılı, başarısız ve atlanan dönüştürmeleri takip et
                    int successCount = 0;
                    int failCount = 0;
                    int skippedCount = 0;
                    List<string> failedFiles = new List<string>();
                    List<string> skippedFiles = new List<string>();

                    try
                    {
                        // İlerleme çubuğunu ayarla
                        progressBar.Maximum = selectedFiles.Count;
                        progressBar.Value = 0;

                        // Her dosyayı sırayla dönüştür
                        for (int i = 0; i < selectedFiles.Count; i++)
                        {
                            string inputFile = selectedFiles[i];
                            string fileName = Path.GetFileNameWithoutExtension(inputFile);
                            string outputFile = Path.Combine(folderDialog.SelectedPath, fileName + ".pdf");

                            try
                            {
                                // ÖNEMLİ: PDF zaten varsa atla
                                if (converter.PdfAlreadyExists(outputFile))
                                {
                                    skippedCount++;
                                    skippedFiles.Add(Path.GetFileName(inputFile) + " (PDF zaten mevcut)");
                                    
                                    // ListBox'ta atlanan dosyayı işaretle (⊘ ekle)
                                    lstFiles.Items[i] = "⊘ " + Path.GetFileName(inputFile);
                                    
                                    // Durum mesajını güncelle
                                    lblStatus.Text = $"Atlandı: {Path.GetFileName(inputFile)} (PDF zaten mevcut)";
                                    lblStatus.ForeColor = System.Drawing.Color.DarkOrange;
                                    lblProgress.Text = $"İlerleme: {i + 1} / {selectedFiles.Count}";
                                    Application.DoEvents();
                                    
                                    // İlerleme çubuğunu güncelle
                                    progressBar.Value = i + 1;
                                    continue; // Bir sonraki dosyaya geç
                                }

                                // Dosya boyutunu al ve göster
                                double fileSizeMB = converter.GetFileSizeInMB(inputFile);
                                
                                // Durum mesajını güncelle (dosya boyutu ile birlikte)
                                lblStatus.Text = $"Dönüştürülüyor: {Path.GetFileName(inputFile)} ({fileSizeMB} MB)";
                                lblStatus.ForeColor = System.Drawing.Color.DarkOrange;
                                lblProgress.Text = $"İlerleme: {i + 1} / {selectedFiles.Count}";
                                Application.DoEvents(); // Ekranı güncelle

                                // Dosya uzantısını al
                                string fileExtension = Path.GetExtension(inputFile).ToLower();

                                // Dosya türüne göre dönüştür
                                if (fileExtension == ".doc" || fileExtension == ".docx")
                                {
                                    // Word dosyasını PDF'ye dönüştür
                                    converter.ConvertWordToPdf(inputFile, outputFile);
                                }
                                else if (fileExtension == ".xls" || fileExtension == ".xlsx")
                                {
                                    // Excel dosyasını PDF'ye dönüştür
                                    converter.ConvertExcelToPdf(inputFile, outputFile);
                                }
                                else
                                {
                                    throw new Exception("Desteklenmeyen dosya türü!");
                                }

                                // Başarılı dönüştürme
                                successCount++;
                                
                                // ListBox'ta dönüştürülen dosyayı işaretle (✓ ekle)
                                lstFiles.Items[i] = "✓ " + Path.GetFileName(inputFile);
                            }
                            catch (Exception ex)
                            {
                                // Başarısız dönüştürme
                                failCount++;
                                failedFiles.Add(Path.GetFileName(inputFile) + " - " + ex.Message);
                                
                                // ListBox'ta başarısız dosyayı işaretle (✗ ekle)
                                lstFiles.Items[i] = "✗ " + Path.GetFileName(inputFile);
                            }

                            // İlerleme çubuğunu güncelle
                            progressBar.Value = i + 1;
                            Application.DoEvents();
                        }

                        // İşlem tamamlandı - Sonuç mesajını göster
                        lblProgress.Text = $"İlerleme: {selectedFiles.Count} / {selectedFiles.Count}";
                        progressBar.Value = selectedFiles.Count;

                        // Sonuç mesajını hazırla
                        string resultMessage = $"Toplu dönüştürme tamamlandı!\n\n";
                        resultMessage += $"✓ Başarılı: {successCount} dosya\n";
                        resultMessage += $"⊘ Atlanan: {skippedCount} dosya (PDF zaten mevcut)\n";
                        resultMessage += $"✗ Başarısız: {failCount} dosya\n\n";
                        resultMessage += $"PDF dosyaları: {folderDialog.SelectedPath}";

                        // Atlanan dosyalar varsa listele
                        if (skippedFiles.Count > 0)
                        {
                            resultMessage += "\n\nAtlanan Dosyalar:\n";
                            foreach (string skippedFile in skippedFiles)
                            {
                                resultMessage += "• " + skippedFile + "\n";
                            }
                        }

                        // Başarısız dosyalar varsa listele
                        if (failedFiles.Count > 0)
                        {
                            resultMessage += "\n\nBaşarısız Dosyalar:\n";
                            foreach (string failedFile in failedFiles)
                            {
                                resultMessage += "• " + failedFile + "\n";
                            }
                        }

                        // Durum mesajını güncelle
                        if (failCount == 0 && skippedCount == 0)
                        {
                            lblStatus.Text = $"Tüm dosyalar başarıyla dönüştürüldü! ({successCount} dosya)";
                            lblStatus.ForeColor = System.Drawing.Color.Green;
                        }
                        else if (failCount == 0)
                        {
                            lblStatus.Text = $"Dönüştürme tamamlandı. Başarılı: {successCount}, Atlanan: {skippedCount}";
                            lblStatus.ForeColor = System.Drawing.Color.DarkGreen;
                        }
                        else
                        {
                            lblStatus.Text = $"Dönüştürme tamamlandı. Başarılı: {successCount}, Atlanan: {skippedCount}, Başarısız: {failCount}";
                            lblStatus.ForeColor = System.Drawing.Color.DarkOrange;
                        }

                        // Kullanıcıya sonuç mesajını göster
                        MessageBox.Show(resultMessage, 
                                      "Toplu Dönüştürme Tamamlandı", 
                                      MessageBoxButtons.OK, 
                                      failCount == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);

                        // Klasörü açmak isteyip istemediğini sor
                        DialogResult openFolder = MessageBox.Show(
                            "PDF dosyalarının bulunduğu klasörü açmak ister misiniz?",
                            "Klasörü Aç",
                            MessageBoxButtons.YesNo,
                            MessageBoxIcon.Question
                        );

                        if (openFolder == DialogResult.Yes)
                        {
                            // Klasörü aç
                            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                            {
                                FileName = folderDialog.SelectedPath,
                                UseShellExecute = true
                            });
                        }
                    }
                    catch (Exception ex)
                    {
                        // Genel hata durumu
                        lblStatus.Text = "Toplu dönüştürme sırasında hata oluştu!";
                        lblStatus.ForeColor = System.Drawing.Color.Red;

                        MessageBox.Show($"Toplu dönüştürme sırasında bir hata oluştu:\n\n{ex.Message}",
                                      "Hata",
                                      MessageBoxButtons.OK,
                                      MessageBoxIcon.Error);
                    }
                    finally
                    {
                        // Her durumda butonları tekrar aktif et
                        btnConvert.Enabled = selectedFiles.Count > 0;
                        btnBrowse.Enabled = true;
                        btnClearList.Enabled = true;
                    }
                }
            }
        }
    }
}

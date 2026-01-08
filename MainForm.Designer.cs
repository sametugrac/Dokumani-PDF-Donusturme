namespace DocumentToPdfConverter
{
    partial class MainForm
    {
        /// <summary>
        /// Gerekli tasarımcı değişkeni
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Kullanılan tüm kaynakları temizle
        /// </summary>
        /// <param name="disposing">yönetilen kaynaklar dispose edilmeliyse doğru; aksi halde yanlış.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer üretilen kod

        /// <summary>
        /// Tasarımcı desteği için gerekli metot - bu metodun 
        /// içeriğini kod düzenleyici ile değiştirmeyin.
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(MainForm));
            lblTitle = new Label();
            grpFileSelection = new GroupBox();
            lblFileCount = new Label();
            btnClearList = new Button();
            btnBrowse = new Button();
            lstFiles = new ListBox();
            lblFilePath = new Label();
            grpConversion = new GroupBox();
            lblProgress = new Label();
            lblStatus = new Label();
            progressBar = new ProgressBar();
            btnConvert = new Button();
            lblInfo = new Label();
            grpFileSelection.SuspendLayout();
            grpConversion.SuspendLayout();
            SuspendLayout();
            // 
            // lblTitle
            // 
            lblTitle.Anchor = AnchorStyles.Top;
            lblTitle.BackColor = Color.WhiteSmoke;
            lblTitle.Font = new Font("Segoe UI", 16F, FontStyle.Bold);
            lblTitle.ForeColor = Color.DarkBlue;
            lblTitle.Location = new Point(0, 20);
            lblTitle.Name = "lblTitle";
            lblTitle.Size = new Size(800, 40);
            lblTitle.TabIndex = 0;
            lblTitle.Text = "Word yada Excel'den PDF'e Dönüştür";
            lblTitle.TextAlign = ContentAlignment.MiddleCenter;
            // 
            // grpFileSelection
            // 
            grpFileSelection.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            grpFileSelection.Controls.Add(lblFileCount);
            grpFileSelection.Controls.Add(btnClearList);
            grpFileSelection.Controls.Add(btnBrowse);
            grpFileSelection.Controls.Add(lstFiles);
            grpFileSelection.Controls.Add(lblFilePath);
            grpFileSelection.Font = new Font("Segoe UI", 10F);
            grpFileSelection.Location = new Point(20, 70);
            grpFileSelection.Name = "grpFileSelection";
            grpFileSelection.Size = new Size(760, 220);
            grpFileSelection.TabIndex = 1;
            grpFileSelection.TabStop = false;
            grpFileSelection.Text = "Dosya Seçimi (Çoklu Seçim Desteklenir)";
            // 
            // lblFileCount
            // 
            lblFileCount.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            lblFileCount.AutoSize = true;
            lblFileCount.Font = new Font("Segoe UI", 9F, FontStyle.Bold);
            lblFileCount.ForeColor = Color.DarkBlue;
            lblFileCount.Location = new Point(20, 185);
            lblFileCount.Name = "lblFileCount";
            lblFileCount.Size = new Size(198, 25);
            lblFileCount.TabIndex = 4;
            lblFileCount.Text = "Seçilen dosya sayısı: 0";
            // 
            // btnClearList
            // 
            btnClearList.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnClearList.BackColor = Color.LightCoral;
            btnClearList.Cursor = Cursors.Hand;
            btnClearList.FlatStyle = FlatStyle.Flat;
            btnClearList.Location = new Point(650, 105);
            btnClearList.Name = "btnClearList";
            btnClearList.Size = new Size(90, 35);
            btnClearList.TabIndex = 3;
            btnClearList.Text = "Temizle";
            btnClearList.UseVisualStyleBackColor = false;
            btnClearList.Click += btnClearList_Click;
            // 
            // btnBrowse
            // 
            btnBrowse.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnBrowse.BackColor = Color.LightSteelBlue;
            btnBrowse.Cursor = Cursors.Hand;
            btnBrowse.FlatStyle = FlatStyle.Flat;
            btnBrowse.Location = new Point(650, 60);
            btnBrowse.Name = "btnBrowse";
            btnBrowse.Size = new Size(90, 35);
            btnBrowse.TabIndex = 2;
            btnBrowse.Text = "Dosya Ekle";
            btnBrowse.UseVisualStyleBackColor = false;
            btnBrowse.Click += btnBrowse_Click;
            // 
            // lstFiles
            // 
            lstFiles.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            lstFiles.FormattingEnabled = true;
            lstFiles.ItemHeight = 28;
            lstFiles.Location = new Point(20, 60);
            lstFiles.Name = "lstFiles";
            lstFiles.SelectionMode = SelectionMode.MultiExtended;
            lstFiles.Size = new Size(620, 116);
            lstFiles.TabIndex = 1;
            // 
            // lblFilePath
            // 
            lblFilePath.AutoSize = true;
            lblFilePath.Location = new Point(20, 35);
            lblFilePath.Name = "lblFilePath";
            lblFilePath.Size = new Size(284, 28);
            lblFilePath.TabIndex = 0;
            lblFilePath.Text = "Dönüştürülecek dosyaları seçin:";
            // 
            // grpConversion
            // 
            grpConversion.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            grpConversion.Controls.Add(lblProgress);
            grpConversion.Controls.Add(lblStatus);
            grpConversion.Controls.Add(progressBar);
            grpConversion.Controls.Add(btnConvert);
            grpConversion.Font = new Font("Segoe UI", 10F);
            grpConversion.Location = new Point(20, 310);
            grpConversion.Name = "grpConversion";
            grpConversion.Size = new Size(760, 170);
            grpConversion.TabIndex = 2;
            grpConversion.TabStop = false;
            grpConversion.Text = "Toplu Dönüştürme İşlemi";
            // 
            // lblProgress
            // 
            lblProgress.AutoSize = true;
            lblProgress.Font = new Font("Segoe UI", 9F, FontStyle.Bold);
            lblProgress.ForeColor = Color.DarkBlue;
            lblProgress.Location = new Point(20, 120);
            lblProgress.Name = "lblProgress";
            lblProgress.Size = new Size(129, 25);
            lblProgress.TabIndex = 2;
            lblProgress.Text = "İlerleme: 0 / 0";
            // 
            // lblStatus
            // 
            lblStatus.AutoSize = true;
            lblStatus.ForeColor = Color.DarkGreen;
            lblStatus.Location = new Point(20, 140);
            lblStatus.Name = "lblStatus";
            lblStatus.Size = new Size(229, 28);
            lblStatus.TabIndex = 3;
            lblStatus.Text = "Dönüştürme bekleniyor...";
            // 
            // progressBar
            // 
            progressBar.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            progressBar.Location = new Point(20, 90);
            progressBar.Name = "progressBar";
            progressBar.Size = new Size(720, 25);
            progressBar.TabIndex = 1;
            // 
            // btnConvert
            // 
            btnConvert.Anchor = AnchorStyles.Top;
            btnConvert.BackColor = Color.MediumSeaGreen;
            btnConvert.Cursor = Cursors.Hand;
            btnConvert.Enabled = false;
            btnConvert.FlatStyle = FlatStyle.Flat;
            btnConvert.Font = new Font("Segoe UI", 11F, FontStyle.Bold);
            btnConvert.ForeColor = Color.White;
            btnConvert.Location = new Point(280, 35);
            btnConvert.Name = "btnConvert";
            btnConvert.Size = new Size(200, 40);
            btnConvert.TabIndex = 0;
            btnConvert.Text = "Tümünü PDF'ye Dönüştür";
            btnConvert.UseVisualStyleBackColor = false;
            btnConvert.Click += btnConvert_Click;
            // 
            // lblInfo
            // 
            lblInfo.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            lblInfo.Font = new Font("Segoe UI", 9F, FontStyle.Italic);
            lblInfo.ForeColor = Color.Gray;
            lblInfo.Location = new Point(20, 478);
            lblInfo.Name = "lblInfo";
            lblInfo.Size = new Size(760, 20);
            lblInfo.TabIndex = 3;
            lblInfo.Text = "Not: Bu uygulama Microsoft Office'in bilgisayarınızda yüklü olmasını gerektirir. Toplu dönüştürme desteklenir.";
            lblInfo.TextAlign = ContentAlignment.MiddleCenter;
            // 
            // MainForm
            // 
            AutoScaleMode = AutoScaleMode.None;
            BackColor = Color.WhiteSmoke;
            ClientSize = new Size(794, 513);
            Controls.Add(lblInfo);
            Controls.Add(grpConversion);
            Controls.Add(grpFileSelection);
            Controls.Add(lblTitle);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            Icon = (Icon)resources.GetObject("$this.Icon");
            MaximizeBox = false;
            MaximumSize = new Size(816, 569);
            MinimumSize = new Size(816, 569);
            Name = "MainForm";
            StartPosition = FormStartPosition.CenterScreen;
            Text = "Doküman PDF Dönüştürücü - Samet UĞRAÇ";
            grpFileSelection.ResumeLayout(false);
            grpFileSelection.PerformLayout();
            grpConversion.ResumeLayout(false);
            grpConversion.PerformLayout();
            ResumeLayout(false);
        }

        #endregion

        private System.Windows.Forms.Label lblTitle;
        private System.Windows.Forms.GroupBox grpFileSelection;
        private System.Windows.Forms.Label lblFilePath;
        private System.Windows.Forms.ListBox lstFiles;
        private System.Windows.Forms.Button btnBrowse;
        private System.Windows.Forms.Button btnClearList;
        private System.Windows.Forms.Label lblFileCount;
        private System.Windows.Forms.GroupBox grpConversion;
        private System.Windows.Forms.Button btnConvert;
        private System.Windows.Forms.ProgressBar progressBar;
        private System.Windows.Forms.Label lblProgress;
        private System.Windows.Forms.Label lblStatus;
        private System.Windows.Forms.Label lblInfo;
    }
}

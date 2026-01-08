#  Kurulum ve Çalıştırma Kılavuzu

##  Başarılı Kurulum - Tebrikler!

Uygulamanız başarıyla çalışıyor! Bu dosya, uygulamayı farklı bilgisayarlarda çalıştırmak için gerekli adımları içerir.

---

##  Sistem Gereksinimleri

### Zorunlu:
-  **Windows 10/11** (64-bit)
-  **.NET 8.0 Runtime** veya SDK
-  **Microsoft Office** (Word ve/veya Excel)
  - Office 2013 veya üzeri
  - Office 365 desteklenir
  - Office 2016/2019 önerilir

### Önerilen:
-  4 GB RAM
-  500 MB boş disk alanı

---

##  Kurulum Adımları

### 1. .NET 8.0 Kurulumu

Eğer bilgisayarda .NET 8.0 yoksa:

1. [Microsoft .NET İndirme](https://dotnet.microsoft.com/download/dotnet/8.0) sayfasına gidin
2. **".NET Desktop Runtime 8.0"** sürümünü indirin
3. İndirilen dosyayı çalıştırıp kurulumu tamamlayın

**Kontrol için:**
```powershell
dotnet --version
```

### 2. Microsoft Office Kurulumu

- Office'in bilgisayarda yüklü olduğundan emin olun
- Word ve Excel uygulamalarını en az bir kez açıp lisans aktivasyonunu yapın

---

##  Uygulamayı Çalıştırma

### Yöntem 1: Geliştirme Ortamında (Kaynak Koddan)

```powershell
# Proje klasörüne gidin
cd C:\Users\[KullaniciAdi]\Desktop\DocumentToPdfConverter

# Projeyi derleyin
dotnet build

# Uygulamayı çalıştırın
dotnet run
```

### Yöntem 2: Derlenmiş EXE Dosyası

```powershell
# EXE dosyasını çalıştırın
.\bin\Debug\net8.0-windows\DocumentToPdfConverter.exe
```

### Yöntem 3: Yayınlama (Dağıtım için)

Uygulamayı başka bilgisayarlara dağıtmak için:

```powershell
# Tek dosya olarak yayınla
dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true

# Çıktı klasörü:
# bin\Release\net8.0-windows\win-x64\publish\
```

Bu komut, .NET Runtime'ı içeren tek bir EXE dosyası oluşturur.

---

##  Sorun Giderme

###  "Office.dll bulunamadı" Hatası

**Çözüm:**

Office.dll dosyası otomatik olarak kopyalanmalı, ancak sorun yaşarsanız:

```powershell
# Office.dll'i manuel kopyalayın
Copy-Item "C:\Windows\assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\OFFICE.DLL" `
          ".\bin\Debug\net8.0-windows\" -Force
```

###  "Word/Excel başlatılamadı" Hatası

**Çözüm:**

1. Word ve Excel'i manuel olarak açıp kapatın
2. Office'i onarın:
   - Denetim Masası > Programlar > Microsoft Office
   - Sağ tık > Değiştir > Onar

3. Görev Yöneticisi'nde WINWORD.EXE ve EXCEL.EXE süreçlerini sonlandırın

###  ".NET 8.0 bulunamadı" Hatası

**Çözüm:**

.NET 8.0 Runtime'ı yükleyin (yukarıdaki kurulum adımlarına bakın)

---

##  Proje Yapısı

```
DocumentToPdfConverter/
│
├── DocumentToPdfConverter.csproj    # Proje yapılandırması
├── Program.cs                        # Uygulama giriş noktası
├── MainForm.cs                       # Ana form mantığı
├── MainForm.Designer.cs              # Form tasarımı
├── ConverterHelper.cs                # Dönüştürme işlemleri
├── App.config                        # Uygulama yapılandırması
│
├── README.md                         # Genel bilgiler
├── KULLANIM_KILAVUZU.md             # Kullanım kılavuzu
├── TOPLU_DONUSTURME_KILAVUZU.md     # Toplu dönüştürme rehberi
├── SORUN_GIDERME.md                 # Sorun giderme rehberi
└── KURULUM_VE_CALISTIRMA.md         # Bu dosya
```

---

##  Özellikler

###  Mevcut Özellikler:

-  **Çoklu Dosya Seçimi**: Ctrl+A ile 100+ dosya seçebilirsiniz
-  **İlerleme Takibi**: Her dosya için ayrı ilerleme göstergesi
-  **Başarı/Hata İşaretleri**: Hangi dosyaların dönüştüğünü görün
-  **Detaylı Rapor**: Başarılı ve başarısız dosyaların listesi
-  **Klasör Açma**: Dönüştürülen PDF'leri hemen görüntüleyin
-  **Otomatik Temizlik**: COM nesneleri otomatik temizlenir
-  **Hata Yönetimi**: Her dosya için ayrı hata yakalama

###  Desteklenen Formatlar:

- **Word**: .doc, .docx
- **Excel**: .xls, .xlsx

---

##  Kullanım İpuçları

### Toplu Dönüştürme:

1. **Dosya Seçimi**: 
   - Ctrl+A ile tüm dosyaları seçin
   - Ctrl+Click ile seçici olun
   - Shift+Click ile aralık seçin

2. **Performans**:
   - 100+ dosya için 5-10 dakika sürebilir
   - Büyük Excel dosyaları daha uzun sürer
   - İşlem sırasında bilgisayarı kullanmaya devam edebilirsiniz

3. **Hata Durumunda**:
   - Başarısız dosyalar listede ✗ ile işaretlenir
   - Hata mesajını görmek için listeye tıklayın
   - Başarısız dosyaları tekrar deneyebilirsiniz

---

##  Güvenlik Notları

- Uygulama, Office uygulamalarını arka planda çalıştırır
- Dosyalarınız sadece okunur modda açılır
- Orijinal dosyalar değiştirilmez
- PDF'ler ayrı bir klasöre kaydedilir

---

##  Destek

### Sorun mu yaşıyorsunuz?

1. **SORUN_GIDERME.md** dosyasına bakın
2. **KULLANIM_KILAVUZU.md** dosyasını okuyun
3. Office'i onarın
4. Uygulamayı yönetici olarak çalıştırın

---

##  Başarılı Kurulum!

Uygulamanız kullanıma hazır! 

**İyi dönüştürmeler! **

---

##  Sürüm Notları

### v1.0.0 (Ocak 2026)
-  İlk sürüm
-  Word ve Excel desteği
-  Toplu dönüştürme
-  İlerleme takibi
- Detaylı hata raporlama
- Office.dll otomatik kopyalama

---

**Geliştirici Notu:** Bu uygulama, Microsoft Office Interop kullanarak Word ve Excel dosyalarını PDF'ye dönüştürür. Office'in bilgisayarda yüklü olması zorunludur.

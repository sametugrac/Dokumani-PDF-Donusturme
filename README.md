# Word/Excel'den PDF'ye Dönüştürücü

Bu uygulama, Microsoft Word (.doc, .docx) ve Excel (.xls, .xlsx) dosyalarını PDF formatına dönüştüren bir Windows Forms uygulamasıdır.

## Gereksinimler

- **.NET 8.0 veya üzeri**: Uygulamanın çalışması için gereklidir
- **Microsoft Office**: Word ve Excel dosyalarını dönüştürmek için bilgisayarınızda Microsoft Office yüklü olmalıdır
  - Microsoft Word (Word dosyaları için)
  - Microsoft Excel (Excel dosyaları için)

## Kurulum ve Çalıştırma

### 1. Projeyi Derleyin

Komut satırında proje klasörüne gidin ve aşağıdaki komutu çalıştırın:

```bash
dotnet build
```

### 2. Uygulamayı Çalıştırın

```bash
dotnet run
```

Veya Visual Studio'da projeyi açıp F5 tuşuna basarak çalıştırabilirsiniz.

## Kullanım

1. **Dosya Seçimi**: 
   - "Gözat..." butonuna tıklayın
   - Dönüştürmek istediğiniz Word veya Excel dosyasını seçin

2. **Dönüştürme**:
   - "PDF'ye Dönüştür" butonuna tıklayın
   - PDF dosyasının kaydedileceği konumu seçin
   - Dönüştürme işlemi otomatik olarak başlayacaktır

3. **Sonuç**:
   - İşlem tamamlandığında başarı mesajı görüntülenecektir
   - PDF dosyasını hemen açmak isterseniz "Evet" seçeneğini seçin

## Desteklenen Dosya Formatları

- **Word Dosyaları**: .doc, .docx
- **Excel Dosyaları**: .xls, .xlsx

## Özellikler

 Kullanıcı dostu arayüz
 İlerleme çubuğu ile işlem takibi
 Detaylı hata mesajları
 Dönüştürülen PDF'i otomatik açma seçeneği
Tüm Word ve Excel formatlarını destekler

## Teknik Detaylar

### Kullanılan Teknolojiler

- **C# .NET 8.0**: Ana programlama dili ve framework
- **Windows Forms**: Kullanıcı arayüzü
- **Microsoft.Office.Interop.Word**: Word dosyalarını işlemek için
- **Microsoft.Office.Interop.Excel**: Excel dosyalarını işlemek için

### Proje Yapısı

```
DocumentToPdfConverter/
│
├── DocumentToPdfConverter.csproj  # Proje yapılandırma dosyası
├── Program.cs                      # Uygulama giriş noktası
├── MainForm.cs                     # Ana form mantığı
├── MainForm.Designer.cs            # Form tasarım kodu
├── ConverterHelper.cs              # Dönüştürme işlemleri
└── README.md                       # Bu dosya
```

## Sorun Giderme

### "Microsoft Office yüklü değil" Hatası

**Çözüm**: Bilgisayarınıza Microsoft Office yükleyin. Office 2010 veya daha yeni bir sürüm gereklidir.

### "Dosya dönüştürülemiyor" Hatası

**Olası Nedenler**:
- Dosya bozuk veya şifreli olabilir
- Dosya başka bir program tarafından kullanılıyor olabilir
- Yeterli disk alanı olmayabilir

**Çözüm**: 
- Dosyanın açılabilir olduğundan emin olun
- Dosyayı kullanan diğer programları kapatın
- Disk alanını kontrol edin

### COM Nesnesi Hataları

**Çözüm**: 
- Uygulamayı yönetici olarak çalıştırın
- Office uygulamalarını kapatıp tekrar deneyin
- Bilgisayarı yeniden başlatın

## Lisans

Bu proje eğitim amaçlı oluşturulmuştur.

## İletişim

Sorularınız veya önerileriniz için lütfen iletişime geçin.

---

**Not**: Bu uygulama Microsoft Office Interop kullandığı için, Office'in bilgisayarınızda yüklü olması zorunludur. Office olmadan çalışmaz.

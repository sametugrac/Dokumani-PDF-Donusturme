#  Word/Excel'den PDF'ye Dönüştürücü - Kullanım Kılavuzu

##  Genel Bakış

Bu uygulama, Microsoft Word ve Excel dosyalarınızı kolayca PDF formatına dönüştürmenizi sağlar.

---

##  Sistem Gereksinimleri

### Zorunlu Gereksinimler:
-  **Windows İşletim Sistemi** (Windows 10 veya üzeri önerilir)
-  **.NET 8.0 Runtime** veya SDK
-  **Microsoft Office** (Word ve/veya Excel yüklü olmalı)
  - Office 2010 veya daha yeni sürüm
  - Office 365 de desteklenir

### Önerilen:
-  En az 4 GB RAM
- En az 500 MB boş disk alanı

---

##  Kurulum

### Adım 1: .NET 8.0 Kurulumu
Eğer bilgisayarınızda .NET 8.0 yoksa:
1. [Microsoft .NET İndirme Sayfası](https://dotnet.microsoft.com/download/dotnet/8.0) adresine gidin
2. ".NET Desktop Runtime 8.0" sürümünü indirin ve kurun

### Adım 2: Uygulamayı Derleme
1. Komut satırını (CMD) açın
2. Proje klasörüne gidin:
   ```cmd
   cd C:\Users\[KullaniciAdi]\Desktop\DocumentToPdfConverter
   ```
3. Projeyi derleyin:
   ```cmd
   dotnet build
   ```

### Adım 3: Uygulamayı Çalıştırma
```cmd
dotnet run
```

Veya derlenen .exe dosyasını çalıştırın:
```
bin\Debug\net8.0-windows\DocumentToPdfConverter.exe
```

---

##  Kullanım Adımları

###  Dosya Seçimi
![Dosya Seçimi](https://via.placeholder.com/600x150/4CAF50/FFFFFF?text=Dosya+Se%C3%A7imi)

- **"Gözat..."** butonuna tıklayın
- Açılan pencereden dönüştürmek istediğiniz dosyayı seçin
- Desteklenen formatlar:
  -  Word: `.doc`, `.docx`
  -  Excel: `.xls`, `.xlsx`

###  PDF'ye Dönüştürme
![Dönüştürme](https://via.placeholder.com/600x150/2196F3/FFFFFF?text=D%C3%B6n%C3%BC%C5%9Ft%C3%BCrme)

- **"PDF'ye Dönüştür"** butonuna tıklayın
- PDF dosyasının kaydedileceği konumu ve adını belirleyin
- **"Kaydet"** butonuna tıklayın

###  İşlem Takibi
![İlerleme](https://via.placeholder.com/600x150/FF9800/FFFFFF?text=%C4%B0lerleme)

- İlerleme çubuğu dönüştürme sürecini gösterir
- Durum mesajları işlemin hangi aşamada olduğunu bildirir
- İşlem tamamlandığında başarı mesajı görüntülenir

###  Sonuç
![Sonuç](https://via.placeholder.com/600x150/4CAF50/FFFFFF?text=Sonu%C3%A7)

- Dönüştürme başarılı olduğunda bildirim alırsınız
- PDF dosyasını hemen açmak isterseniz **"Evet"** seçeneğini seçin
- Dosya belirttiğiniz konuma kaydedilmiştir

---

##  Arayüz Açıklaması

### Ana Pencere Bileşenleri:

```
┌─────────────────────────────────────────────────────┐
│  Word/Excel'den PDF'ye Dönüştürücü                  │
├─────────────────────────────────────────────────────┤
│                                                     │
│  ┌─ Dosya Seçimi ─────────────────────────────┐   │
│  │                                             │   │
│  │  Dönüştürülecek dosyayı seçin:             │   │
│  │  [Dosya yolu...]              [Gözat...]   │   │
│  │                                             │   │
│  └─────────────────────────────────────────────┘   │
│                                                     │
│  ┌─ Dönüştürme İşlemi ────────────────────────┐   │
│  │                                             │   │
│  │         [PDF'ye Dönüştür]                   │   │
│  │                                             │   │
│  │  [████████████████░░░░░░░░░░] 60%          │   │
│  │  Durum: Dönüştürülüyor...                   │   │
│  │                                             │   │
│  └─────────────────────────────────────────────┘   │
│                                                     │
│  Not: Microsoft Office yüklü olmalıdır             │
└─────────────────────────────────────────────────────┘
```

---

##  Sık Karşılaşılan Sorunlar ve Çözümleri

###  Sorun 1: "Microsoft Office yüklü değil" Hatası

**Neden:** Bilgisayarınızda Microsoft Office kurulu değil.

**Çözüm:**
1. Microsoft Office'i satın alın ve kurun
2. Veya Office 365 aboneliği edinin
3. Kurulumdan sonra uygulamayı yeniden başlatın

---

###  Sorun 2: "Dosya dönüştürülemiyor" Hatası

**Olası Nedenler:**
-  Dosya bozuk veya şifreli
- Dosya başka bir program tarafından kullanılıyor
-  Yetersiz disk alanı
-  Dosya izinleri sorunu

**Çözümler:**
1. Dosyanın Word/Excel'de açılabildiğinden emin olun
2. Dosyayı kullanan tüm programları kapatın
3. Disk alanını kontrol edin (en az 100 MB boş alan)
4. Dosyayı farklı bir konuma kopyalayıp tekrar deneyin
5. Dosya şifreliyse, şifreyi kaldırın

---

###  Sorun 3: "COM Nesnesi Hatası"

**Neden:** Office uygulamaları düzgün kapanmamış olabilir.

**Çözüm:**
1. Görev Yöneticisi'ni açın (Ctrl + Shift + Esc)
2. "WINWORD.EXE" ve "EXCEL.EXE" süreçlerini sonlandırın
3. Uygulamayı yeniden başlatın
4. Gerekirse bilgisayarı yeniden başlatın

---

###  Sorun 4: Uygulama Açılmıyor

**Çözüm:**
1. .NET 8.0 Runtime'ın kurulu olduğundan emin olun
2. Komut satırından çalıştırıp hata mesajını kontrol edin:
   ```cmd
   dotnet run
   ```
3. Antivirüs programını geçici olarak devre dışı bırakın
4. Uygulamayı yönetici olarak çalıştırın

---

##  İpuçları ve Püf Noktaları

###  Performans İpuçları:
1. **Büyük Dosyalar:** 
   - Büyük Excel dosyaları için dönüştürme süresi uzun olabilir
   - Sabırlı olun ve işlemi kesmeyin

2. **Toplu Dönüştürme:**
   - Birden fazla dosya için uygulamayı her seferinde yeniden kullanabilirsiniz
   - Her dosya için ayrı ayrı dönüştürme yapın

3. **Kalite Ayarları:**
   - Uygulama otomatik olarak yüksek kalitede PDF oluşturur
   - Yazdırma için optimize edilmiştir

###  En İyi Uygulamalar:
-  Dosyaları dönüştürmeden önce kaydedin
-  Karmaşık formüller içeren Excel dosyalarını kontrol edin
-  Özel fontlar kullanıyorsanız, fontların sisteminizde yüklü olduğundan emin olun
-  Dönüştürme sonrası PDF'i kontrol edin

---

##  Teknik Detaylar

### Dönüştürme Süreci:

```
1. Dosya Seçimi
   ↓
2. Office Uygulaması Başlatma (Arka planda)
   ↓
3. Dosyayı Açma (Salt okunur mod)
   ↓
4. PDF'ye Aktarma (ExportAsFixedFormat)
   ↓
5. Kaynakları Temizleme (COM nesneleri)
   ↓
6. Sonuç Bildirimi
```

### Kullanılan Teknolojiler:
- **C# .NET 8.0:** Ana programlama dili
- **Windows Forms:** Kullanıcı arayüzü
- **Microsoft.Office.Interop.Word:** Word işlemleri
- **Microsoft.Office.Interop.Excel:** Excel işlemleri

---

##  Destek ve İletişim

### Yardım Kaynakları:
-  README.md dosyasını okuyun
-  Kod yorumlarını inceleyin
-  Hata mesajlarını Google'da aratın

### Sorun Bildirimi:
Bir hata bulduysanız veya öneriniz varsa:
1. Hata mesajının ekran görüntüsünü alın
2. Hangi dosya türünü dönüştürmeye çalıştığınızı belirtin
3. İşletim sistemi ve Office sürümünüzü bildirin

---

##  Sürüm Notları

### Versiyon 1.0.0
-  Word (.doc, .docx) desteği
-  Excel (.xls, .xlsx) desteği
-  Kullanıcı dostu arayüz
-  İlerleme göstergesi
-  Detaylı hata mesajları
-  PDF'i otomatik açma özelliği

---


##  Teşekkürler

Bu uygulamayı kullandığınız için teşekkür ederiz!



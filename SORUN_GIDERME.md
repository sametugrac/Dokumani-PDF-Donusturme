#  Sorun Giderme Rehberi

##  "Could not load file or assembly 'office'" Hatası

### Sorun:
Uygulama çalıştırıldığında veya dönüştürme yapılırken bu hata alınıyor.

### Neden:
Microsoft Office Interop kütüphaneleri düzgün yüklenmemiş veya Office bilgisayarda yüklü değil.

### Çözüm Adımları:

#### 1. Microsoft Office Kontrolü
```
✓ Bilgisayarınızda Microsoft Office yüklü mü?
✓ Word ve Excel uygulamaları açılıyor mu?
✓ Office sürümü 2010 veya daha yeni mi?
```

**Office yoksa:**
- Microsoft Office satın alın ve kurun
- Veya Office 365 aboneliği edinin

#### 2. Projeyi Temizle ve Yeniden Derle
```bash
cd DocumentToPdfConverter
dotnet clean
dotnet restore
dotnet build
```

#### 3. NuGet Paketlerini Kontrol Et
Proje dosyasında (DocumentToPdfConverter.csproj) şu satırlar olmalı:

```xml
<PackageReference Include="Microsoft.Office.Interop.Word" Version="15.0.4797.1004">
  <EmbedInteropTypes>false</EmbedInteropTypes>
</PackageReference>

<PackageReference Include="Microsoft.Office.Interop.Excel" Version="15.0.4795.1001">
  <EmbedInteropTypes>false</EmbedInteropTypes>
</PackageReference>
```

**Önemli:** `<EmbedInteropTypes>false</EmbedInteropTypes>` satırı mutlaka olmalı!

#### 4. Bin ve Obj Klasörlerini Sil
```bash
# Windows PowerShell veya CMD
cd DocumentToPdfConverter
rmdir /s /q bin
rmdir /s /q obj
dotnet restore
dotnet build
```

#### 5. Visual Studio Kullanıyorsanız
- Solution'ı temizleyin (Clean Solution)
- NuGet paketlerini geri yükleyin (Restore NuGet Packages)
- Projeyi yeniden derleyin (Rebuild)

---

##  Dosya Dönüştürülemiyor Hatası

### Sorun 1: "Dosya başka bir program tarafından kullanılıyor"

**Çözüm:**
1. Word ve Excel uygulamalarını kapatın
2. Görev Yöneticisi'ni açın (Ctrl + Shift + Esc)
3. "WINWORD.EXE" ve "EXCEL.EXE" süreçlerini sonlandırın
4. Tekrar deneyin

### Sorun 2: "Dosya şifreli"

**Çözüm:**
1. Dosyayı Word/Excel'de açın
2. Dosya > Bilgi > Belgeyi Koru > Şifreyi Kaldır
3. Dosyayı kaydedin
4. Tekrar dönüştürmeyi deneyin

### Sorun 3: "Dosya bozuk"

**Çözüm:**
1. Dosyayı Word/Excel'de açmayı deneyin
2. Açılıyorsa "Farklı Kaydet" ile yeni bir dosya oluşturun
3. Yeni dosyayı dönüştürmeyi deneyin
4. Açılmıyorsa dosya gerçekten bozuk, onarılamaz

---

## Uygulama Açılmıyor

### Sorun: Uygulama başlatılamıyor

**Çözüm 1: .NET Runtime Kontrolü**
```bash
dotnet --version
```
- Çıktı: 8.0.x veya üzeri olmalı
- Yoksa: [.NET 8.0 SDK](https://dotnet.microsoft.com/download/dotnet/8.0) indirin

**Çözüm 2: Yönetici Olarak Çalıştır**
- Uygulamaya sağ tıklayın
- "Yönetici olarak çalıştır" seçin

**Çözüm 3: Antivirüs Kontrolü**
- Antivirüs programını geçici olarak devre dışı bırakın
- Uygulamayı çalıştırmayı deneyin
- Çalışıyorsa, uygulamayı antivirüs istisna listesine ekleyin

---

##  Toplu Dönüştürme Sorunları

### Sorun: Bazı dosyalar dönüştürülemiyor

**Normal Durum:**
- %100 başarı oranı beklemeyin
- Bazı dosyalar bozuk, şifreli veya uyumsuz olabilir
- Sonuç raporunda başarısız dosyaları kontrol edin

**Çözüm:**
1. Başarısız dosyaları not alın
2. Bu dosyaları Word/Excel'de açıp kontrol edin
3. Sorunları düzeltin (şifre kaldır, onar, vb.)
4. Sadece bu dosyaları tekrar dönüştürün

### Sorun: Dönüştürme çok yavaş

**Çözüm:**
1. Dosya sayısını azaltın (50-100'lük gruplar)
2. Diğer programları kapatın
3. Bilgisayarı yeniden başlatın
4. SSD kullanıyorsanız daha hızlı olur

### Sorun: "Bellek yetersiz" hatası

**Çözüm:**
1. Daha az dosya seçin (örn: 50 yerine 25)
2. Diğer programları kapatın
3. Bilgisayarı yeniden başlatın
4. RAM yükseltmeyi düşünün (en az 8 GB önerilir)

---
##  COM Nesnesi Hataları

### Sorun: "COM object that has been separated from its underlying RCW"

**Çözüm:**
1. Tüm Office uygulamalarını kapatın
2. Görev Yöneticisi'nden Office süreçlerini sonlandırın
3. Bilgisayarı yeniden başlatın
4. Uygulamayı tekrar çalıştırın

### Sorun: "Retrieving the COM class factory failed"

**Çözüm:**
1. Office'i onarın:
   - Denetim Masası > Programlar > Microsoft Office
   - Sağ tık > Değiştir > Onar
2. Bilgisayarı yeniden başlatın
3. Uygulamayı tekrar çalıştırın

---

##  PDF Kalite Sorunları

### Sorun: PDF'ler düzgün görünmüyor

**Çözüm:**
1. Orijinal dosyayı Word/Excel'de açın
2. Dosya > Yazdır > PDF olarak kaydet (Office'in kendi özelliği)
3. Sonucu karşılaştırın
4. Sorun devam ediyorsa, orijinal dosyada biçimlendirme sorunu var

### Sorun: Fontlar eksik veya yanlış

**Çözüm:**
1. Kullanılan fontların sisteminizde yüklü olduğundan emin olun
2. Orijinal dosyada standart fontlar kullanın (Arial, Times New Roman, vb.)
3. Özel fontlar varsa, sisteme yükleyin

---

## 🔍 Hata Ayıklama İpuçları

### Detaylı Hata Mesajları İçin:

1. **Komut satırından çalıştırın:**
```bash
cd DocumentToPdfConverter
dotnet run
```
Hata mesajları terminalde görünecektir.

2. **Log dosyası oluşturun:**
Hata mesajlarını bir dosyaya kaydedin:
```bash
dotnet run > log.txt 2>&1
```

3. **Tek dosya ile test edin:**
Önce tek bir basit dosya ile test yapın, sonra toplu dönüştürmeye geçin.

---

##  Yardım Alma

### Hata Raporu Hazırlama:

Bir sorun bildirirken şu bilgileri ekleyin:

1. **Sistem Bilgileri:**
   - Windows sürümü
   - Office sürümü
   - .NET sürümü (`dotnet --version`)

2. **Hata Detayları:**
   - Tam hata mesajı
   - Hata ekran görüntüsü
   - Ne yapmaya çalıştığınız

3. **Dosya Bilgileri:**
   - Dosya türü (.doc, .docx, .xls, .xlsx)
   - Dosya boyutu
   - Dosya sayısı (toplu dönüştürme için)

4. **Denenen Çözümler:**
   - Hangi çözümleri denediniz?
   - Sonuçları neydi?

---

##  Önleyici Tedbirler

### Sorunları Önlemek İçin:

1. **Düzenli Bakım:**
   - Office'i güncel tutun
   - Windows güncellemelerini yükleyin
   - Antivirüs tanımlarını güncelleyin

2. **Dosya Kontrolü:**
   - Dönüştürmeden önce dosyaları Word/Excel'de açıp kontrol edin
   - Şifreli dosyaları önceden açın
   - Bozuk dosyaları onarın

3. **Sistem Optimizasyonu:**
   - Yeterli disk alanı bırakın (en az 10 GB)
   - RAM'i optimize edin (gereksiz programları kapatın)
   - Temp klasörünü temizleyin

4. **Yedekleme:**
   - Önemli dosyaları dönüştürmeden önce yedekleyin
   - PDF çıktılarını kontrol edin
   - Orijinal dosyaları sakla

---

##  Sık Sorulan Sorular

**S: Neden bazı dosyalar dönüştürülemiyor?**
C: Dosya bozuk, şifreli veya uyumsuz olabilir. Sonuç raporunu kontrol edin.

**S: Dönüştürme ne kadar sürer?**
C: Dosya başına 10-30 saniye. 100 dosya için yaklaşık 15-20 dakika.

**S: Office olmadan çalışır mı?**
C: Hayır, Microsoft Office yüklü olmalıdır.

**S: Hangi Office sürümleri desteklenir?**
C: Office 2010 ve üzeri tüm sürümler (Office 365 dahil).

**S: Maksimum dosya sayısı var mı?**
C: Teorik olarak sınır yok, ancak 200-500 dosya grupları önerilir.

---

**Sorun çözülmedi mi? Yukarıdaki adımları sırayla deneyin ve hata mesajlarını not alın.**

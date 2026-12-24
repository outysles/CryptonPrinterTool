<p align="center">
  <img src="docs/readme-hero.png" alt="Crypton Printer Tool" width="100%">
</p>

# Crypton Printer Tool

> Klasördeki Excel ve Word dosyalarını sırayla yazdırır

Crypton Printer Tool, bir klasördeki tüm Excel ve Word dosyalarını Office'i arka planda görünmez çalıştırarak seçilen yazıcıya ad sırasıyla gönderir. Bir güvenlik aracı değil, çevrimdışı çalışan bir ofis verimlilik aracıdır.

## Öne çıkanlar

- **Dosyalar:** `.xlsx/.xlsm/.xls` ve `.docx/.docm/.doc`, ada göre sıralı; geçici `~$` dosyaları atlanır
- **Görünmez Office otomasyonu** (COM), uyarılar kapalı
- **Sayfa seçenekleri:** tüm sayfalar / yalnızca 1. sayfa / aralık; "Excel'i tek A4'e sığdır"; kopya sayısı 1–5
- **Yazıcı listesi:** sanal (`nul:`) yazıcılar atlanır, son kullanılan seçilir; Excel ActivePrinter eşleştirme
- **Hata toleransı:** hatalı dosyada Office yeniden başlatılıp tekrar denenir; "Hatalıları tekrar yazdır"
- **İş günlüğü** (TAMAM / UYARI / HATA), güvenli durdurma ve varsayılan yazıcıyı iş sonunda geri yükleme

## Güvenlik ve sınırlar

- Ağ bağlantısı ve telemetri yok; yalnızca seçilen klasörü okur ve yazdırma işi gönderir
- Bilgisayarda Excel ve/veya Word kurulu olmalıdır
- Günlük dosyaları dosya adlarını ve hata mesajlarını düz metin içerir

## Hızlı başlangıç

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
# → dist\CryptonPrinterTool.exe
```

Derleme için .NET 10 SDK gerekir. Ayrıntılı kullanım: [docs/KULLANIM.md](docs/KULLANIM.md)

## Not

Kişisel ve kurumsal kullanım içindir. Verileriniz bilgisayarınızda kalır.

---

<sub>.NET 10 · WPF · tek EXE · Crypton araç ailesinin bir parçasıdır.</sub>

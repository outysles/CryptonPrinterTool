# Crypton Printer Tool

Bir klasördeki Excel ve Word dosyalarını seçilen yazıcıya sırayla gönderen toplu yazdırma aracı (C#, WPF, .NET 10 LTS, tek EXE).
Tema ve renkler Crypton Password Manager ve Crypton Remote Access ile aynıdır. Kullanım: [docs/KULLANIM.md](docs/KULLANIM.md).

```
src/Crypton.PrinterTool.Core/    Ayarlar, dosya toplama, sayfa seçenekleri, yazıcı listesi,
                                 Excel ActivePrinter eşleştirme, OfficeSession (Excel/Word COM), toplu yazdırma döngüsü
src/CryptonPrinterTool/          WPF uygulaması (MVVM); yazdırma ayrı bir STA iş parçacığında çalışır
tests/Crypton.PrinterTool.Tests  xUnit testleri (yalnızca saf mantık; gerçek yazdırma yapılmaz, Office gerekmez)
assets/                          logo.svg, app.ico, make-icon.ps1
```

Derleme (yalnızca geliştirme makinesinde .NET 10 SDK gerekir):

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

Çıktı: `dist/CryptonPrinterTool.exe`. Yeni sürüm: `.\release.ps1 "Değişiklik notu"`.

Veri konumları:

- Ayarlar: `%APPDATA%\CryptonPrinterTool\ayar.json`
- Günlükler: `%LOCALAPPDATA%\CryptonPrinterTool\logs\gunluk-yyyyMMdd-HHmmss.txt`

Uygulama ağ bağlantısı kurmaz ve telemetri göndermez. Bilgisayarda Microsoft Excel ve/veya Word kurulu olmalıdır.

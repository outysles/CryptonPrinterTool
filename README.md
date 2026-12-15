# Crypton Printer Tool

> Klasördeki Excel / Word dosyalarını seçilen yazıcıya sırayla gönderen toplu yazdırma aracı.

![Crypton Printer Tool](docs/hero.jpg)

C#, WPF, .NET 10 LTS, tek EXE. Tema Crypton Password Manager / Remote Access ile uyumlu. Ağ bağlantısı ve telemetri yok; bilgisayarda Excel ve/veya Word gerekir.

## Öne çıkanlar

- Toplu Excel / Word yazdırma
- Sayfa seçenekleri, yazıcı listesi, ActivePrinter eşleştirme
- STA iş parçacığında güvenli yazdırma döngüsü
- Ayarlar: `%APPDATA%\CryptonPrinterTool\ayar.json`

## Hızlı başlangıç

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
# → dist\CryptonPrinterTool.exe
```

Kullanım: [docs/KULLANIM.md](docs/KULLANIM.md)

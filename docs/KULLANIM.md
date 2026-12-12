# Crypton Printer Tool — Kullanım Kılavuzu

Crypton Printer Tool, bir klasördeki tüm Excel (`.xlsx`, `.xlsm`, `.xls`) ve Word (`.docx`, `.docm`, `.doc`) dosyalarını
seçtiğiniz yazıcıya ad sırasıyla gönderir. Dosyalar ekranda açılmaz; Excel ve Word arka planda görünmez çalışır.

## Gereksinimler

- Windows 10 veya 11 (64 bit)
- Microsoft Excel (Excel dosyaları için) ve/veya Microsoft Word (Word dosyaları için)
- Kurulum gerekmez: `CryptonPrinterTool.exe` dosyasını çalıştırmanız yeterlidir.

## Adım adım

1. **Klasör:** Yoldaki kutuya klasörü yazın veya **Gözat** ile seçin. Altında kaç dosya bulunduğu görünür
   (ör. "92 dosya (92 Excel, 0 Word)"). Adı `~$` ile başlayan Office geçici dosyaları atlanır.
2. **Yazıcı ve kopya:** Listeden yazıcıyı seçin. Windows varsayılan yazıcısının yanında "(varsayılan)" yazar.
   Son kullanılan yazıcı bir sonraki açılışta otomatik seçilir. Kopya sayısı 1 ile 5 arasındadır.
3. **Sayfalar:**
   - **Tüm Sayfalar** — dosyanın tamamı.
   - **Yalnızca 1. Sayfa** — her dosyanın yalnızca ilk sayfası.
   - **Aralık** — Başlangıç ve Bitiş sayfası (1 - 500).
   - **Excel sayfalarını tek A4 sayfaya sığdır** — yalnızca "Tüm Sayfalar" seçiliyken kullanılabilir; her Excel
     sayfasını tek kâğıda sığacak şekilde küçültür.
4. **İlk Dosyayı Dene:** Önce yalnızca ilk dosyayı yazdırıp sonucu kontrol etmeniz önerilir.
5. **Tümünü Yazdır:** Onay penceresinde dosya sayısı, yazıcı, kopya ve sayfa seçimini kontrol edip **Yazdır**'a basın.

İlerleme çubuğu ve durum satırı hangi dosyada olunduğunu gösterir. Kartlı (güvenli) yazıcılarda çıktı, kart
okutulunca alınır.

## Hatalar ve yeniden deneme

- Bir dosya yazdırılamazsa Excel/Word yeniden başlatılıp dosya **bir kez daha** denenir.
- İkinci denemede de olmazsa dosya "hatalı" olarak işaretlenir ve sıradaki dosyaya geçilir.
- İş bitince **Hatalıları Tekrar Yazdır** ile yalnızca hatalı dosyaları yeniden gönderebilirsiniz.
- **Durdur**, o an yazdırılan dosya bitince işi durdurur. İş sürerken pencereyi kapatırsanız da aynı şekilde
  mevcut dosya bitince durur ve uygulama kapanır.
- İş bittiğinde Windows varsayılan yazıcısı eski haline getirilir.

## Günlük ve ayarlar

- Her iş için bir günlük dosyası yazılır: `%LOCALAPPDATA%\CryptonPrinterTool\logs\gunluk-yyyyMMdd-HHmmss.txt`
  (dosya adları ve hata mesajları içerir; paylaşmadan önce kontrol edin).
- Klasör, yazıcı, sayfa ve kopya seçimleri yazdırma başlarken kaydedilir: `%APPDATA%\CryptonPrinterTool\ayar.json`.

## Gizlilik

Uygulama internete veya başka bir sunucuya bağlanmaz, telemetri göndermez. Yalnızca seçtiğiniz klasörü okur ve
yazıcıya iş gönderir.

## Sorun giderme

| Belirti | Çözüm |
| --- | --- |
| "Bu bilgisayarda Microsoft Excel yüklü değil." | Excel'i kurun veya yalnızca Word dosyalarını yazdırın. |
| "Excel bu yazıcıyı kabul etmedi" | Yazıcının Windows'ta kurulu ve çevrimiçi olduğunu kontrol edin; Excel'den bir kez elle yazdırmayı deneyin. |
| "Klasör bulunamadı" | Yolu ve ağ paylaşımına erişiminizi kontrol edin. |
| Yazıcı listede yok | "nul:" portlu sanal yazıcılar listelenmez; yazıcıyı Windows Ayarlar > Yazıcılar'dan ekleyin. |

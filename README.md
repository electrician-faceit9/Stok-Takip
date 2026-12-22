# Stok-Takip

Elektronik atölyesi için Python ile yazılmış masaüstü stok takip uygulaması. Aradığın malzemeyi yazarsın, uygulama hangi çekmecede olduğunu ve kaç adet kaldığını gösterir.

**[Tarayıcıda dene](https://electrician-faceit9.github.io/Stok-Takip/)** (kurulum gerekmez, telefonda da açılır)

![Arama sonucu](ekran/arama.png)

## Neden yapıldı?

Stajda ürün takibi Excel'de satır satır yapılıyordu. Bir malzemenin olup olmadığını ve nerede durduğunu bulmak zaman alıyordu. Bu uygulamada her malzemenin bir çekmece etiketi (A-1, B-7 gibi) var. Dolaptaki çekmecelere aynı etiketler yapıştırıldığında aranan parça doğrudan bulunuyor.

## Özellikler

- **Malzeme arama:** Çekmece etiketi büyük yazıyla gösterilir.
- **Farklı yazımları tanıma:** `4k7`, `4,7K` ve `4.7 kohm` aynı sonucu verir. `0805` ile `805`, `direnc` ile `direnç` de öyle.
- **Tersten arama:** `A-1` yazınca o çekmecede ne olduğu görünür.
- **Stok hareketleri:** Giriş, çıkış ve sayım düzeltmesi tarihiyle kaydedilir. Stoktan fazla çıkışa izin verilmez.
- **Stok uyarısı:** Kritik seviyedeki ürünler sarı, tükenenler kırmızı görünür.
- **Excel desteği:** Var olan liste içeri alınabilir, güncel liste ve hareket geçmişi dışarı aktarılabilir.

![Ürün listesi](ekran/liste.png)

## Web denemesi

[![Web denemesi](ekran/web.png)](https://electrician-faceit9.github.io/Stok-Takip/)

Uygulamaya göz atmak isteyenler için hazırlanan sürümdür. Aynı malzeme listesini ve arama kurallarını kullanır, stok hareketi de denenebilir. Değişiklikler yalnızca ziyaretçinin kendi tarayıcısında saklanır. Ürün ekleme, düzenleme ve Excel aktarımı masaüstü sürümündedir.

## Masaüstü sürümünün kurulumu

Python 3.9 veya üzeri gerekir.

```
git clone https://github.com/electrician-faceit9/Stok-Takip.git
cd Stok-Takip
pip install -r requirements.txt
python urun_takip.py
```

`openpyxl` yalnızca Excel işlemleri için kullanılır. Linux'ta Tkinter ayrıca kurulmalıdır: `sudo apt install python3-tk`

## Çekmece düzeni

| Çekmece | Bölüm |
|---|---|
| A-1 … A-20 | SMD direnç |
| B-1 … B-20 | SMD kondansatör |
| C-1 … C-20 | SMD bobin |
| D-1 … D-25 | Sensör (IMU, barometre, pusula, akım, hava hızı) |
| E-1 … E-20 | Kristal |
| F-1 … F-4 | Geliştirme kartı |

> İlk açılışta gelen stok adetleri rastgele örnek verilerdir. Gerçek kullanımdan önce **Sayım düzeltme** ile doğru adetler girilmelidir.

## Geliştirme aşamaları

1. **Temel uygulama:** Ürün kaydı, stok giriş/çıkışı, hareket geçmişi ve Excel aktarımı yapıldı. Veriler SQLite veritabanında tutuldu.
2. **Çekmece sistemi:** Malzemeler bölümlere ayrıldı ve her birine gerçek dolaptaki çekmecenin etiketi verildi. İlk malzeme listesi direnc.net ve ozdisan.com ürün sayfalarından hazırlandı.
3. **Akıllı arama:** Elektronik değerlerin farklı yazımları tek biçime çevrildi. `1R` aranınca `0.1R` gibi yanlış eşleşmelerin gelmesi önlendi.
4. **Malzeme listesinin düzenlenmesi:** Dirençler sık kullanılan değerlerle değiştirildi. Sensör bölümü, otopilot ve İHA güç dağıtım kartlarında kullanılan parçalarla dolduruldu. Örnek stoklar eklendi.
5. **Yeni parçalar:** MPU-6050, ADXL375, ESP32-C3 SuperMini ve benzerleri eklendi. Eski veritabanları, kayıtlar silinmeden güncellenir hale getirildi.
6. **Web denemesi:** Uygulamanın kurulum yapmadan görülebilmesi için tarayıcıda çalışan bir sürüm hazırlandı ve GitHub Pages ile yayınlandı.

## Kullanılan teknolojiler

- **Python**
- **Tkinter:** arayüz
- **SQLite:** veritabanı
- **openpyxl:** Excel okuma ve yazma
- **HTML, CSS, JavaScript:** web denemesi (`docs/` klasörü)

## Veriler ve yedekleme

Kayıtlar, uygulamayla aynı klasörde oluşan `urun_takip.db` dosyasında tutulur. Yedek almak için uygulama kapalıyken bu dosyayı kopyalamak yeterlidir. Dosya `.gitignore` içinde olduğundan GitHub'a yüklenmez.

Uygulama tek bilgisayarda kullanım içindir, ağ üzerinden aynı anda birden fazla kişi kullanamaz.

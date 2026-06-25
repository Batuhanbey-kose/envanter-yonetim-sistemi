# EYS Pro - Envanter Yönetim Sistemi

EYS Pro, kurum içi donanım, yazılım, personel, sistem ve fiziksel mekan envanterini takip etmek için hazırlanmış masaüstü bir Python uygulamasıdır. Arayüz Tkinter ile geliştirilmiştir ve veriler SQLite üzerinde tutulur.

## Özellikler

- Donanım, yazılım, personel, sistem ve fiziksel mekan envanteri
- Kayıt ekleme, silme, güncelleme, arama ve listeleme
- CSV ve Excel içe/dışa aktarma
- Risk analizi paneli ve uyumluluk skoru
- HTML rapor çıktısı
- Veritabanı yedekleme
- Kullanıcı yönetimi ve rol bazlı yetkilendirme
- Audit log / işlem kayıtları
- PBKDF2-HMAC-SHA256 ile salt'lı şifre hashleme
- Hatalı giriş sayacı ve geçici hesap kilitleme

## Kurulum

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

Linux/macOS için:

```bash
source .venv/bin/activate
pip install -r requirements.txt
```

## Çalıştırma

```bash
python envanter_yonetim_sistemi.py
```

Uygulama ilk açılışta aynı klasörde SQLite veritabanını otomatik oluşturur.

## Varsayılan Giriş

İlk kullanım için demo giriş bilgileri:

```text
Kullanıcı adı: admin
Şifre: 1234
```

İlk girişten sonra `Güvenlik Merkezi` ekranından şifreyi değiştirmeniz önerilir.

## Dosya Yapısı

```text
envanter_yonetim_sistemi.py
assets/
README.md
requirements.txt
.gitignore
```

## Notlar

- `envanter_yonetim_pro.db` GitHub'a eklenmez. Program ilk çalıştırmada veritabanını yeniden oluşturabilir.
- `Pillow` yüklü değilse bazı görsel özellikler sınırlı çalışabilir.
- `openpyxl` yüklü değilse Excel içe/dışa aktarma özellikleri sınırlı çalışabilir.

## Görsel Kaynaklar

Uygulamadaki yerel görseller `assets/` klasöründedir. Görsellerle ilgili kaynak notları `assets/GORSEL_KAYNAKLAR.txt` dosyasında tutulmuştur.

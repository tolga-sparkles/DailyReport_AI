# Gün Sonu Raporu

Bu proje, kullanıcının günlük yaptığı işi doğal dille anlatmasını, metnin Google
Gemini ile kurumsal rapor alanlarına dönüştürülmesini ve aynı tarayıcı oturumuna
ait Excel çalışma kitabına otomatik kaydedilmesini sağlar. Yeni kayıt alt bölümdeki
canlı Excel tablosunda hemen gösterilir.

## İncelenen Excel dosyası

Uygulama geliştirilmeden önce sağlanan `Gun_Sonu_Raporu_Calisma.xlsx` dosyası
programatik olarak incelendi:

- Çalışma sayfası: `Sayfa1`
- Kullanılan alan: `A1:O5`
- Başlık satırı: `2`
- Birleştirilmiş alan: `A1:O1`
- Excel tablosu: `Tablo1`, aralık `A2:O4`
- Mevcut veri satırları: `3` ve `4`
- İlk boş kayıt satırı: `5` (yalnız `I5` hücresinde tarih biçimi tanımlı)
- Formül: yok
- Tarih hücreleri: gerçek Excel tarihleri, mevcut sayı biçimi `mm-dd-yy`
- Başlıklar: `ID`, `Kategori`, `İş Alanı`, `İş Adı`, `Açıklama`, `Talep Eden`,
  `Sorumlu`, `Stajyer/İUP`, `Başlama Tarihi`, `Bitiş Tarihi`, `Süre (Gün)`,
  `Etkilenen Kullanıcılar`, `Öncelik`, `Statü`, `Notlar / Link`

Kod sütun numaralarını sabitlemez. İlk 25 satırda gerçek başlıkları arar, Türkçe
karakterleri ve boşluk/noktalama farklılıklarını normalize eder ve alanları başlık
adlarıyla eşleştirir. Başlıkların tamamı bulunamazsa dosyaya yazmaz.

Mevcut dosya proje içindeki
`data/Gun_Sonu_Raporu_Calisma.xlsx` konumuna kopyalanmıştır. Üst dizindeki kaynak
dosya uygulama tarafından değiştirilmez.

## Mimari

```text
gun-sonu-raporu/
├── app/
│   ├── main.py
│   ├── config.py
│   ├── models.py
│   ├── services/
│   │   ├── gemini_service.py
│   │   ├── mail_service.py
│   │   └── excel_service.py
│   ├── utils/
│   │   ├── security.py
│   │   └── date_utils.py
│   ├── templates/
│   │   ├── index.html
│   │   └── preview.html
│   └── static/
│       ├── app.js
│       └── style.css
├── data/
│   └── Gun_Sonu_Raporu_Calisma.xlsx
├── backups/
├── tests/
├── .env.example
├── .gitignore
├── requirements.txt
├── README.md
└── run.py
```

FastAPI API ve HTML sunumunu, `openpyxl` Excel işlemlerini, `google-genai`
structured output çağrısını ve Pydantic veri doğrulamasını tek, sade Python
projesinde birleştirir. React/Vue veya ayrı bir frontend derleme adımı yoktur.

## Gereksinimler

- Python 3.11 veya üzeri
- Google AI Studio Gemini API anahtarı
- Desteklenen `.xlsx` biçiminde çalışma kitabı
- Kurulum sırasında internet bağlantısı

## Kurulum

Proje klasörüne girin:

```bash
cd gun-sonu-raporu
python -m venv .venv
```

Linux/macOS:

```bash
source .venv/bin/activate
```

Windows PowerShell:

```powershell
.venv\Scripts\activate
```

Bağımlılıkları yükleyin:

```bash
pip install -r requirements.txt
```

## Google AI Studio ve `.env`

1. [Google AI Studio](https://aistudio.google.com/) sayfasında oturum açın.
2. API anahtarı oluşturun.
3. `.env.example` dosyasını `.env` adıyla kopyalayın.
4. Anahtarı yalnız `.env` içindeki `GEMINI_API_KEY` değerine yazın.
5. AI Studio'da hesabınız için kullanılabilir güncel bir Gemini model kimliğini
   `GEMINI_MODEL` alanına yazın. Model kod içine sabitlenmemiştir.

Linux/macOS:

```bash
cp .env.example .env
```

Windows PowerShell:

```powershell
Copy-Item .env.example .env
```

Örnek yapı:

```env
GEMINI_API_KEY=buraya_google_ai_studio_api_anahtari
GEMINI_MODEL=ai_studio_hesabinizda_kullanilabilen_model_kimligi
EXCEL_FILE_PATH=./data/Gun_Sonu_Raporu_Calisma.xlsx
SELECTABLE_RESPONSIBLES=Example Manager,Second Manager
SELECTABLE_PARTICIPANTS=Example Intern,Second Intern
MAIL_SENDER=gonderen@gmail.com
MAIL_ALLOWED_RECIPIENTS=alici@example.com
MAIL_SMTP_HOST=smtp.gmail.com
MAIL_SMTP_PORT=587
MAIL_SMTP_USERNAME=gonderen@gmail.com
MAIL_SMTP_APP_PASSWORD=buraya_16_haneli_gmail_uygulama_sifresi
```

Sorumlu ve katılımcı seçimleri virgülle ayrılmış olarak yalnızca sunucudaki
`.env` dosyasında tutulur. Bu iki ayar boş bırakılırsa uygulama Excel'de daha
önce kullanılan kişi adlarını yedek seçenek olarak kullanır.

Mail gönderimi Gmail SMTP üzerinden TLS ile yapılır. Gönderen Google hesabında
2 Adımlı Doğrulama etkinleştirildikten sonra oluşturulan uygulama şifresi
`MAIL_SMTP_APP_PASSWORD` alanına yazılmalıdır; normal Gmail şifresi kullanılmaz.
Birden fazla güvenli alıcı virgülle ayrılır:

```text
MAIL_ALLOWED_RECIPIENTS=alici@example.com,ikinci.adres@example.com
```

Arayüz yalnız bu listedeki adresleri seçilebilir gösterir. Her gönderimde mevcut
tarayıcı oturumunun güncel Excel kopyası eklenir ve geçici dosya gönderimden sonra
silinir.

`.env` Git tarafından yok sayılır. API anahtarını HTML/JavaScript dosyalarına,
ekran görüntülerine, loglara veya kaynak kontrolüne eklemeyin.

## Excel dosyasını yerleştirme

Varsayılan dosya yolu:

```text
./data/Gun_Sonu_Raporu_Calisma.xlsx
```

Başka bir güvenilir yer kullanılacaksa yalnız sunucudaki `.env` dosyasında
`EXCEL_FILE_PATH` değiştirin. İstemci isteğiyle dosya yolu veya dosya yükleme
alınmaz. Çalışma kitabının zorunlu başlıkları bulunamazsa uygulama mevcut veriyi
değiştirmeden anlaşılır hata döndürür.

## Çalıştırma

```bash
uvicorn app.main:app --reload
```

Alternatif:

```bash
python run.py
```

Tarayıcıdan şu adresi açın:

```text
http://127.0.0.1:8000
```

API dokümantasyonu geliştirme sırasında `http://127.0.0.1:8000/docs` adresindedir.

## Kullanım akışı

1. `Bugün ne yaptınız?` alanına tek bir işi yazın.
2. Sorumlu ve katılımcı bilgisi varsa aynı doğal dil açıklamasında belirtin.
3. `Yapay Zekâ ile Hazırla` düğmesine basın.
4. Gemini'nin ürettiği kayıt doğrulanarak oturum Excel'ine otomatik yazılır.
5. Alt bölümdeki güncel Excel tablosu yeni satırı hemen gösterir.
6. Tablodaki metin, tarih, öncelik ve statü alanları doğrudan düzenlenebilir.
7. Değiştirilen satır, kullanıcı yazmayı bıraktıktan kısa süre sonra otomatik
   olarak Excel'e kaydedilir.
8. ID ve süre kullanıcı tarafından değiştirilemez; otomatik yönetilir.

Öncelik renkleri canlı tabloda ve Excel hücresinde birlikte uygulanır: `Düşük`
yeşil, `Orta` sarı, `Yüksek` turuncu ve `Kritik` kırmızıdır.

Birden fazla bağımsız işi numaralı/maddeli biçimde girerseniz veya Gemini metinde
birden fazla iş belirlerse her işi ayrı kaydetmeniz istenir.

## API uçları

- `GET /`: Türkçe kullanıcı arayüzü
- `GET /api/options`: Excel'deki benzersiz kategori, iş alanı, kişi ve benzeri
  seçenekler
- `GET /api/download`: Ana dosyayı değiştirmeden güncel Excel'in geçici indirme
  kopyasını sunar
- `GET /api/records`: Tarayıcı oturumuna ait güncel Excel satırlarını canlı tablo
  için döndürür
- `PUT /api/records/{record_id}`: Seçilen satırı ID'yi koruyarak doğrular ve
  günceller
- `DELETE /api/records/{record_id}`: Kullanıcı onayı sonrasında seçilen oturum
  kaydını yedek alarak siler
- `POST /api/analyze`: Doğal dil metnini Gemini ile Pydantic şemasına dönüştürür
- `POST /api/analyze-and-save`: Metni analiz eder, doğrular ve sonucu aynı oturumun
  Excel dosyasına tek işlem akışında kaydeder
- `POST /api/save`: Kullanıcının onayladığı veriyi tekrar doğrular ve Excel'e yazar

## Excel yazma güvenliği

Her kayıt sırasında uygulama:

1. Dosyaya özel kilidi alır.
2. Gerçek başlık satırını ve sütunları yeniden doğrular.
3. En büyük sayısal ID'nin bir fazlasını üretir.
4. İlk tamamen boş kayıt satırını bulur.
5. `backups/` altında zaman damgalı tam yedek oluşturur.
6. Önceki veri satırının yazı tipi, dolgu, kenarlık, hizalama, koruma, tarih
   biçimi ve satır yüksekliğini yeni satıra kopyalar.
7. Tarihleri metin değil gerçek Excel tarih değeri olarak yazar.
8. Excel tablo aralığını yeni satırı kapsayacak biçimde genişletir.
9. Çalışma kitabını aynı klasörde geçici dosyaya yazar ve yeniden açarak doğrular.
10. Başarılı doğrulama sonrasında geçici dosyayı atomik olarak asıl dosyanın
    yerine geçirir.

Mevcut sayfalar, satırlar, formüller ve birleştirilmiş hücreler değiştirilmez.
Metin `=`, `+`, `-` veya `@` ile başlıyorsa merkezi yardımcı fonksiyon başına tek
tırnak ekleyerek Excel formül enjeksiyonunu engeller. Sayı ve tarih alanları doğru
hücre tipinde kalır.

Her yeni tarayıcı oturumunda `data/sessions/` altında rastgele oturum kimliğine
sahip ayrı bir çalışma kitabı oluşturulur. Şablonun başlıkları, tablo yapısı ve
hücre biçimleri korunur; şablondaki eski veri satırları yeni oturum dosyasına
aktarılmaz. Kayıt, canlı görünüm ve indirme işlemleri yalnız aynı oturum dosyasını
kullanır. Ana şablon dosyası salt okunur kaynak olarak kalır.

Tarih kuralları:

- Başlangıç yoksa güncel tarih kullanılır.
- Statü `Tamamlandı` ve bitiş yoksa güncel tarih kullanılır.
- Devam eden, planlanan veya bekleyen işte bitiş boş kalabilir.
- Başlangıç ve bitiş aynı günse süre `1` gündür.
- Bitiş yoksa süre boş kalır.
- Bitiş başlangıçtan önceyse kayıt reddedilir.

## Testler

Gemini gerçek testlerde çağrılmaz; servis taklit edilir.

```bash
pytest -q
```

Test paketi şunları kapsar:

- Gerçek başlık keşfi ve ilk boş satır
- Sonraki sayısal ID
- Tarih ve süre kuralları
- Formül enjeksiyonu koruması
- Öncelik/statü enum doğrulaması
- Gemini JSON şeması doğrulaması
- Eksik Excel dosyası hatası
- Yeni satır biçimlerinin ve tablo aralığının korunması
- Kayıt öncesi yedek
- Taklit Gemini ile analiz API'si ve onaylı kayıt API'si

## Sık karşılaşılan hatalar

### “Gemini API anahtarı yapılandırılmamış”

`.env` dosyasının proje kökünde olduğunu ve `GEMINI_API_KEY` değerinin dolu
olduğunu kontrol edin. Sunucuyu yeniden başlatın.

### “Gemini model adı yapılandırılmamış”

AI Studio hesabınızda kullanılabilen model kimliğini `GEMINI_MODEL` alanına yazın.
Model kullanılabilirliği hesaba ve bölgeye göre değişebileceği için kod içinde
zorunlu bir model adı yoktur.

### “Yapay zekâ servisine ulaşılamıyor”

İnternet bağlantısını, API anahtarı kotasını ve model erişimini kontrol edin.
Teknik servis ayrıntıları ve API anahtarı kullanıcıya döndürülmez.

### “Excel dosyası bulunamadı”

`EXCEL_FILE_PATH` değerini ve dosya adını kontrol edin. Bağıl yollar proje köküne
göre çözülür.

### “Excel sütunları beklenen yapıyla eşleşmedi”

Başlık satırındaki zorunlu alanların silinmediğini doğrulayın. Uygulama sütunların
yerini başlıktan bulur; sütun sırası değişebilir, ancak zorunlu başlıklar bulunmalıdır.

### “Excel dosyasına yazılamadı” veya kilit hatası

Dosyayı masaüstü Excel uygulamasında kapatın, klasör yazma izinlerini kontrol edin
ve yeniden deneyin. Aynı anda gelen uygulama kayıtları dosya kilidiyle sıraya alınır.

### Geçersiz JSON veya şema hatası

Gemini bazen servis/model uyumsuzluğu nedeniyle beklenen structured output'u
üretemeyebilir. Güncel ve structured output destekleyen bir model seçip yeniden
deneyin.

## Güvenlik notları

- Uygulamayı doğrudan herkese açık internete açmadan önce kimlik doğrulama,
  HTTPS, ters proxy, erişim logu politikası ve hız sınırlama ekleyin.
- İlk sürüm yerel/kurum içi kullanım içindir; CORS açılmamıştır.
- API, 64 KiB üzerindeki istekleri reddeder; metin ve tüm alanlarda ayrıca Pydantic
  uzunluk sınırları vardır.
- Yedekler Excel içeriğinin tamamını taşır. `backups/` dizininin erişim ve saklama
  politikasını kurum kurallarına göre yönetin.
- `.env`, yedek dosyaları, kilit dosyaları ve sanal ortam `.gitignore` içindedir.

# TCDD Puantaj Defteri (4011) & Manevra Cetveli (M.2062 / M.5513)

Tarayıcı üzerinden çalışan, kurulum gerektirmeyen aylık puantaj ve Excel (`.xlsx`) oluşturma uygulamasıdır.

## Özellikler
- **Günlük Giriş (Gerçek Çalışma):** Gündüz (`08:00–19:00` → `10:00` fiili), Ambar (`08:00–18:00` → `09:00` fiili), Gece (`18:00–08:00` → 4011 modeline göre `23:00–07:00` + artan `4.30` saatlerin otomatik dağıtımı) ve İş Treni (`+0:30` mola yok kuralı).
- **Arka Sayfa Otomasyonu:**
  - *Ambar* seçilen günlerde aynı tarihe otomatik **Akımtek (2 saat)** manevra işlenir.
  - *Gündüz (Gar)* günlerine **ADF**, **Anaikmal**, **Raykaynak** manevra kayıtları bağlanır.
  - *İş Treni* günleri sağ tabloya (**M.5513**) otomatik eklenir.
- **Kural Kontrolleri:**
  - **6 günde 1 Dinlenme** kuralı otomatik kontrol edilir.
  - Arka sayfa manevra tarihlerinin ön sayfada uyumlu çalışma gününe denk gelmesi denetlenir.
  - Aylık zorunlu çalışma saati `(Aydaki gün - Pazar sayısı - Resmi tatil) × 7.5` ve **Fazla Mesai** otomatik hesaplanır.
- **Gerçek Excel (`.xlsx`) Çıktısı:** Formüllü, kenarlıklı ve A4 yatay baskıya uygun 2 sayfalı Excel dosyası (`Puantaj (4011)` ve `Manevra & İş Treni`) indirilir.
- **Kişisel ve Güvenli:** Veriler yalnızca kullanıcının kendi tarayıcısında (`localStorage`) saklanır; sunucuya gönderilmez.

## GitHub Pages ile Yayınlama (Ücretsiz Canlı Link)
1. GitHub'da yeni bir repository (ör. `tcdd-puantaj-4011`) oluşturun.
2. Bu klasördeki dosyaları (`index.html`, `css/`, `js/`, `vendor/`) repository'ye yükleyin (`git push`).
3. Repository içinde **Settings → Pages** bölümüne girin.
4. **Source** olarak `Deploy from a branch`, **Branch** olarak `main` ve klasör olarak `/ (root)` seçip **Save** butonuna basın.
5. 1–2 dakika içinde çıkan `https://kullaniciadiniz.github.io/tcdd-puantaj-4011/` linkini ekibinizle paylaşabilirsiniz.

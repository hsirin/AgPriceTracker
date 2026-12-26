# AgPriceTracker — Anlık Gümüş Fiyat Takip Paneli

50g, 100g, 250g ve 500g Nadir Metal gümüş külçe fiyatlarını **NadirGold**, **Harem Altın** ve **Rima Gold** üzerinden takip eden FastAPI ve GitHub Pages fiyat paneli.

## Canlı Arayüz (GitHub Pages)

- **Canlı Panel:** <https://hsirin.github.io/AgPriceTracker/>
- **Otomatik Güncelleme:** `.github/workflows/pages.yml` iş akışı her `main` push işleminde, **her 2 saatte bir** (`0 */2 * * *` UTC) ve manuel olarak tetiklendiğinde fiyatları çekip statik paneli (`index.html`, `data/kayitlar.json`, `data/export.csv`) yeniden yayınlar.
- **Manuel Yenileme:** [GitHub Actions → Deploy GitHub Pages](https://github.com/hsirin/AgPriceTracker/actions/workflows/pages.yml) sayfasından **Run workflow** seçeneğiyle anlık güncelleme başlatabilirsiniz.
- **Bulut IP Notu:** Rima Gold (`rimagold.com.tr`) bulut/veri merkezi IP'lerini Cloudflare ile engelleyebilir. Engel durumunda hızlı çıkış yapılır ve ilgili kayıt `HATA` (`Cloudflare engeli (bulut IP)`) olarak raporlanır; kendi bilgisayarınızdan yerel çalıştırıldığında normal şekilde çekilebilir.

## Özellikler

- **Gramaj filtreleri:** `Tümü`, `50g`, `100g`, `250g`, `500g`.
- **Varsayılan özet görünümü:** Havale/EFT ve Rima Gold `Gel-Al` / `Mağazadan Teslim` teklifleri hariç tutularak her gramaj için en düşük fiyatı tek satırda gösterir; hover ve tıklama detayında diğer iki sitenin fiyatını ve farkını listeler.
- **SQL CTE sorgusu:** `/kayitlar` özet uç noktası `LIMIT 400` penceresine takılmadan `ROW_NUMBER() OVER (PARTITION BY gram, kaynak_id ORDER BY id DESC)` ile her `(gram, kaynak_id)` çiftinin en güncel kaydını getirir.
- **Özel kaynak seçicileri:**
  - **NadirGold:** `.product-price-box` / `Tek çekim fiyatı`
  - **Harem Altın:** `#credit-card-price`
  - **Rima Gold:** `Sigortalı Kargo` tablosu ve `Satış Fiyatı` + `.price` (engelli terim/üst kapsayıcı korumalı)
- **Dayanıklı Playwright çekimi:** Zaman aşımı, tekrar deneme (`max_retries=3`), sayfa kapanma kontrolü, Cloudflare hızlı çıkış ve `finally` bloğunda güvenli kaynak temizliği; FastAPI `lifespan` ile veritabanı ve indeks başlatma.
- **Güvenli arayüz (XSS koruması):** `innerHTML` kullanılmadan DOM API (`textContent` / `replaceChildren`) ile güvenli çizim.
- **Dışa aktarım ve bekleme kilidi:** Yerel FastAPI modunda `/export.xlsx` Excel çıktısı ve `/kontrol` üzerinde yapılandırılabilir bekleme kilidi (`bekleme_kilidi_sn`); GitHub Pages modunda `./data/export.csv`.

## Yerel Kurulum ve Çalıştırma

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
playwright install chromium
uvicorn app:app --reload
```

Tarayıcıda `http://127.0.0.1:8000` adresini açın.

## Statik Siteyi Yerelde Üretme

```bash
python build_pages.py --output site --skip-fetch
```

Canlı fiyat çekerek üretmek için `--skip-fetch` bayrağını kaldırın.

## Testler

```bash
pytest -v
```

`fiyatlar.db` ve `site/` git deposuna eklenmez; testler veritabanı dosyası mevcut değilse örnek verilerle geçici SQLite veritabanı oluşturarak çalışır.

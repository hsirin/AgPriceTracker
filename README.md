# AgPriceTracker — Anlık Gümüş Fiyat Takip Paneli

50g, 100g, 250g ve 500g Nadir Metal gümüş külçe fiyatlarını **NadirGold**, **Harem Altın** ve **Rima Gold** üzerinden takip eden FastAPI web paneli.

## Özellikler

- **Gramaj filtreleri:** `Tümü`, `50g`, `100g`, `250g`, `500g`.
- **Varsayılan özet görünümü:** Havale/EFT ve Rima Gold `Gel-Al` / `Mağazadan Teslim` teklifleri hariç tutularak her gramaj için en düşük fiyatı tek satırda gösterir; hover ve tıklama detayında diğer iki sitenin fiyatını ve farkını listeler.
- **SQL CTE sorgusu:** `/kayitlar` özet uç noktası `LIMIT 400` penceresine takılmadan `ROW_NUMBER() OVER (PARTITION BY gram, kaynak_id ORDER BY id DESC)` ile her `(gram, kaynak_id)` çiftinin en güncel kaydını getirir.
- **Özel kaynak seçicileri:**
  - **NadirGold:** `.product-price-box` / `Tek çekim fiyatı`
  - **Harem Altın:** `#credit-card-price`
  - **Rima Gold:** `Sigortalı Kargo` tablosu ve `Satış Fiyatı` + `.price` (engelli terim/üst kapsayıcı korumalı)
- **Dayanıklı Playwright çekimi:** Zaman aşımı, tekrar deneme (`max_retries=3`), sayfa kapanma kontrolü ve `finally` bloğunda güvenli kaynak temizliği; FastAPI `lifespan` ile veritabanı ve indeks başlatma.
- **Güvenli arayüz (XSS koruması):** `innerHTML` kullanılmadan DOM API (`textContent` / `replaceChildren`) ile güvenli çizim.
- **Dışa aktarım ve bekleme kilidi:** `/export.xlsx` Excel çıktısı ve `/kontrol` üzerinde yapılandırılabilir bekleme kilidi (`bekleme_kilidi_sn`).

## Kurulum

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
playwright install chromium
```

## Çalıştırma

```bash
uvicorn app:app --reload
```

Tarayıcıda `http://127.0.0.1:8000` adresini açın.

## Testler

```bash
pytest -v
```

`fiyatlar.db` dosyası git deposuna eklenmez; testler veritabanı dosyası mevcut değilse örnek verilerle geçici SQLite veritabanı oluşturarak çalışır.

import argparse
import csv
import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable

import requests

import app as panel

DEFAULT_REPO_URL = "https://github.com/hsirin/AgPriceTracker"
DEFAULT_WORKFLOW_URL = "https://github.com/hsirin/AgPriceTracker/actions/workflows/pages.yml"
DEFAULT_PREV_URL = "https://hsirin.github.io/AgPriceTracker/data/kayitlar.json"


def load_previous_records(prev_url: str, timeout: int = 10) -> list[dict]:
    """Fetch previously published records from GitHub Pages JSON (safe on first deploy)."""
    if not prev_url:
        return []
    try:
        r = requests.get(
            prev_url,
            timeout=timeout,
            headers={"User-Agent": "AgPriceTracker-PagesBuilder/1.0"},
        )
        if r.status_code != 200:
            return []
        payload = r.json()
        if isinstance(payload, dict) and isinstance(payload.get("kayitlar"), list):
            return [row for row in payload["kayitlar"] if isinstance(row, dict)]
        if isinstance(payload, list):
            return [row for row in payload if isinstance(row, dict)]
    except Exception as exc:
        print(f"[build_pages] Önceki veri alınamadı ({prev_url}): {exc}")
    return []


def collect_live_records(cfg: dict, start_id: int = 1) -> list[dict]:
    """Fetch latest prices for all active sources; per-source errors never abort the build."""
    ts = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    next_id = start_id
    out: list[dict] = []

    with panel._LazyPlaywrightBrowser() as pw_pool:
        for k in cfg.get("kaynaklar", []):
            if not k.get("aktif"):
                continue
            kid = str(k.get("id", ""))
            ad = str(k.get("ad", kid))
            marka = panel._infer_marka(kid, ad, k.get("marka", ""))
            gram = float(k.get("gram") or 0)
            try:
                price, reason = panel.check_source(k, browser_provider=pw_pool)
            except Exception as exc:
                price, reason = None, f"Beklenmeyen hata: {exc}"

            if price is None or gram <= 0:
                out.append(
                    {
                        "id": next_id,
                        "ts": ts,
                        "kaynak_id": kid,
                        "ad": ad,
                        "marka": marka,
                        "gram": gram,
                        "fiyat_tl": None,
                        "gram_tl": None,
                        "durum": "HATA",
                        "not_msg": str(reason or "Fiyat alınamadı"),
                    }
                )
                print(f"[build_pages] {kid}: HATA — {reason}")
            else:
                fiyat_tl = round(float(price), 2)
                gram_tl = round(fiyat_tl / gram, 4)
                out.append(
                    {
                        "id": next_id,
                        "ts": ts,
                        "kaynak_id": kid,
                        "ad": ad,
                        "marka": marka,
                        "gram": gram,
                        "fiyat_tl": fiyat_tl,
                        "gram_tl": gram_tl,
                        "durum": "OK",
                        "not_msg": str(reason or "OK"),
                    }
                )
                print(f"[build_pages] {kid}: OK — {fiyat_tl:.2f} TL ({reason})")
            next_id += 1
    return out


def trim_records(records: Iterable[dict], max_history: int = 400) -> list[dict]:
    """Keep newest max_history rows PLUS guarantee the latest row per (gram, kaynak_id)."""
    sorted_rows = sorted(records, key=lambda r: int(r.get("id") or 0), reverse=True)
    if max_history <= 0:
        return sorted_rows

    kept_ids: set[int] = set()
    kept_rows: list[dict] = []
    seen_pairs: set[tuple[float, str]] = set()

    for idx, row in enumerate(sorted_rows):
        row_id = int(row.get("id") or 0)
        pair = (float(row.get("gram") or 0), str(row.get("kaynak_id") or ""))
        need_for_latest = pair not in seen_pairs
        if need_for_latest:
            seen_pairs.add(pair)
        if idx < max_history or need_for_latest:
            if row_id not in kept_ids or row_id == 0:
                kept_ids.add(row_id)
                kept_rows.append(row)

    return sorted(kept_rows, key=lambda r: int(r.get("id") or 0), reverse=True)


def write_csv(records: list[dict], csv_path: Path) -> None:
    """Write UTF-8 with BOM CSV so Excel opens Turkish characters properly."""
    fieldnames = [
        "id",
        "ts",
        "kaynak_id",
        "ad",
        "marka",
        "gram",
        "fiyat_tl",
        "gram_tl",
        "durum",
        "not_msg",
    ]
    with csv_path.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=fieldnames)
        writer.writeheader()
        for row in records:
            out_row = {k: row.get(k, "") for k in fieldnames}
            out_row["marka"] = panel._infer_marka(
                str(row.get("kaynak_id") or ""),
                str(row.get("ad") or ""),
                str(row.get("marka") or ""),
            )
            writer.writerow(out_row)


def render_static_html(
    repo_url: str = DEFAULT_REPO_URL,
    workflow_url: str = DEFAULT_WORKFLOW_URL,
) -> str:
    template = r"""<!DOCTYPE html>
<html lang="tr">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Gümüş Fiyat Paneli</title>
  <style>
    :root {
      color-scheme: light;
      --bg: #f6f8fa;
      --card: #ffffff;
      --border: #d0d7de;
      --text: #1f2328;
      --muted: #59636e;
      --accent: #0969da;
      --ok: #1a7f37;
      --err: #cf222e;
      --warn: #9a6700;
    }
    * { box-sizing: border-box; }
    body {
      font-family: system-ui, -apple-system, "Segoe UI", Roboto, sans-serif;
      background: var(--bg);
      color: var(--text);
      max-width: 1180px;
      margin: 0 auto;
      padding: 1.5rem 1rem 3rem;
    }
    h2 { margin: 0 0 0.5rem; }
    .meta {
      color: var(--muted);
      font-size: 0.92rem;
      margin-bottom: 1rem;
    }
    .toolbar {
      display: flex;
      gap: 0.85rem;
      align-items: center;
      flex-wrap: wrap;
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 0.75rem 1rem;
      margin-bottom: 1rem;
    }
    .toolbar label {
      display: inline-flex;
      align-items: center;
      gap: 0.35rem;
      font-size: 0.92rem;
    }
    select, button, .btn-link {
      font: inherit;
      font-size: 0.9rem;
      padding: 0.35rem 0.65rem;
      border-radius: 6px;
      border: 1px solid var(--border);
      background: #fff;
      color: var(--text);
      text-decoration: none;
      cursor: pointer;
    }
    button:hover, .btn-link:hover { background: #f3f4f6; }
    .btn-primary {
      background: var(--accent);
      color: #fff;
      border-color: var(--accent);
    }
    .btn-primary:hover { background: #0759b8; }
    button:disabled, .btn-primary:disabled {
      opacity: 0.6;
      cursor: not-allowed;
      background: #6e7781;
      border-color: #6e7781;
      color: #fff;
    }
    #tokenAyarlar {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 0.55rem 0.9rem;
      margin-bottom: 0.85rem;
      font-size: 0.88rem;
    }
    #tokenAyarlar summary {
      cursor: pointer;
      color: var(--muted);
      font-weight: 600;
    }
    .token-row {
      display: flex;
      gap: 0.5rem;
      align-items: center;
      flex-wrap: wrap;
      margin-top: 0.6rem;
    }
    .token-row input[type="password"] {
      font: inherit;
      font-size: 0.88rem;
      padding: 0.35rem 0.55rem;
      border: 1px solid var(--border);
      border-radius: 6px;
      min-width: 240px;
      flex: 1 1 240px;
    }
    #detayKutu {
      display: none;
      border: 1px solid #888;
      border-radius: 8px;
      padding: 12px 16px;
      margin-bottom: 12px;
      background: #fff;
    }
    .table-wrap {
      overflow-x: auto;
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 8px;
    }
    table {
      width: 100%;
      border-collapse: collapse;
      min-width: 780px;
    }
    th, td {
      padding: 9px 10px;
      border-bottom: 1px solid var(--border);
      text-align: left;
      font-size: 0.92rem;
    }
    th {
      background: #f0f3f6;
      font-weight: 600;
    }
    tbody tr:hover { background: #f0f7ff; }
    tbody tr:last-child td { border-bottom: none; }
    .st-ok { color: var(--ok); font-weight: 600; }
    .st-err { color: var(--err); font-weight: 600; }
    .st-haric { color: var(--warn); font-weight: 600; }
    .note {
      margin-top: 1rem;
      font-size: 0.85rem;
      color: var(--muted);
    }
  </style>
</head>
<body>
  <h2>Gümüş Fiyat Paneli</h2>
  <p id="guncellemeBilgi" class="meta">Yükleniyor...</p>

  <div class="toolbar">
    <button id="btnYenile" class="btn-primary" type="button">Veriyi Yenile</button>
    <label>Gramaj:
      <select id="gramFiltre">
        <option value="tumu">Tümü</option>
        <option value="10">10g</option>
        <option value="20">20g</option>
        <option value="50">50g</option>
        <option value="100">100g</option>
        <option value="250">250g</option>
        <option value="500">500g</option>
      </select>
    </label>
    <label>Referans:
      <select id="refSecici">
        <option value="en_dusuk" selected>En Düşük (Gramaj Başına)</option>
        <option value="nadirgold">NadirGold</option>
        <option value="harem">Harem Altın</option>
        <option value="rima">Rima Gold</option>
        <option value="ahlatci">Ahlatcı Store</option>
      </select>
    </label>
    <label>Görünüm:
      <select id="gorunumModu">
        <option value="ozet" selected>Gramaj Başına En Düşük (Özet)</option>
        <option value="tum">Tüm Kayıtlar</option>
      </select>
    </label>
    <a class="btn-link" href="./data/export.csv" download="gumus_fiyatlar.csv">CSV İndir</a>
    <a class="btn-link" href="__WORKFLOW_URL__" target="_blank" rel="noopener noreferrer">GitHub Actions ile Güncelle</a>
  </div>

  <details id="tokenAyarlar">
    <summary>Canlı Yenileme Ayarı (isteğe bağlı GitHub Token)</summary>
    <p style="margin:0.45rem 0 0;color:var(--muted)">
      GitHub Pages statik bir sayfa olduğu için <b>Veriyi Yenile</b> butonunun doğrudan canlı fiyat çekmesini
      (GitHub Actions <code>workflow_dispatch</code> tetikleyerek) isterseniz, yalnızca <code>hsirin/AgPriceTracker</code>
      deposu için <b>Actions: Read and write</b> yetkili bir fine-grained GitHub Token girin. Token sadece bu tarayıcının
      <code>localStorage</code> alanında saklanır; hiçbir sunucuya gönderilmez.
    </p>
    <div class="token-row">
      <input id="ghTokenInput" type="password" placeholder="github_pat_..." autocomplete="off">
      <button id="btnTokenKaydet" type="button">Token Kaydet</button>
      <button id="btnTokenSil" type="button">Token Sil</button>
      <span id="tokenDurum" class="meta" style="margin:0"></span>
    </div>
  </details>

  <p id="durum" class="meta"></p>
  <div id="detayKutu"></div>

  <div class="table-wrap">
    <table>
      <thead>
        <tr>
          <th>Gram</th>
          <th>En Düşük Kaynak</th>
          <th>Marka</th>
          <th>Fiyat (TL)</th>
          <th>Gram TL</th>
          <th>Diğer Siteler (Özet)</th>
          <th>Ref. Fark</th>
          <th>Saat (UTC)</th>
          <th>Durum</th>
        </tr>
      </thead>
      <tbody id="govde"></tbody>
    </table>
  </div>

  <p class="note">
    Not: GitHub Pages statik bir yayındır; fiyatlar GitHub Actions tarafından her saat başı ve manuel tetiklendiğinde güncellenir.
    Rima Gold bulut/veri merkezi IP'lerini Cloudflare ile engelleyebilir; engelli olduğunda kayıt durumu HATA olarak raporlanır.
    Kaynak kodu: <a href="__REPO_URL__" target="_blank" rel="noopener noreferrer">hsirin/AgPriceTracker</a>.
  </p>

  <script>
    const DEFAULT_EXCLUDE_TERMS = ['havale', 'eft'];
    const RIMA_EXCLUDE_TERMS = [
      'gel-al',
      'gel al',
      'gel al noktasi',
      'magazadan teslim',
      'teslim noktasi',
      'magaza teslim'
    ];
    const NEGATION_PATTERNS = [
      /(?:gel[\s-]*al(?:\s*noktasi)?|magazadan\s*teslim|magaza\s*teslim|teslim\s*noktasi|havale(?:\s*\/\s*eft)?|eft)\s*haric(?:tir)?/g
    ];

    let TUM_KAYITLAR = [];
    let SON_VERI = [];

    function _normTr(text) {
      if (!text) return '';
      return String(text)
        .replace(/\u0130/g, 'i')
        .replace(/\u0131/g, 'i')
        .replace(/I/g, 'i')
        .toLowerCase()
        .replace(/\u0307/g, '')
        .replace(/ğ/g, 'g')
        .replace(/ü/g, 'u')
        .replace(/ş/g, 's')
        .replace(/ö/g, 'o')
        .replace(/ç/g, 'c')
        .replace(/\s+/g, ' ')
        .trim();
    }

    function isRimaSource(kaynakId, ad) {
      return _normTr(kaynakId).includes('rima') || _normTr(ad).includes('rima');
    }

    function isExcludedRecord(row) {
      const ad = row && row.ad ? row.ad : '';
      const notMsg = row && row.not_msg ? row.not_msg : '';
      let combined = _normTr(ad + ' ' + notMsg);
      if (!combined) return false;
      NEGATION_PATTERNS.forEach(pat => {
        combined = combined.replace(pat, ' ');
      });
      combined = combined.replace(/\s+/g, ' ').trim();

      const terms = [...DEFAULT_EXCLUDE_TERMS];
      if (isRimaSource(row && row.kaynak_id, ad)) {
        terms.push(...RIMA_EXCLUDE_TERMS);
      }
      return terms.some(t => t && combined.includes(t));
    }

    function siteEtiket(kid) {
      if (!kid) return '-';
      const low = String(kid).toLowerCase();
      if (low.includes('nadirgold')) return 'NadirGold';
      if (low.includes('harem')) return 'Harem Altın';
      if (low.includes('rima')) return 'Rima Gold';
      if (low.includes('ahlatci')) return 'Ahlatcı Store';
      return String(kid);
    }

    function markaEtiket(row) {
      if (row && row.marka) return String(row.marka);
      const low = String((row && row.kaynak_id) || '').toLowerCase();
      if (low.includes('ahlatci')) return 'Ahlatcı';
      return 'Nadir Metal Rafineri';
    }

    function formatFiyat(val) {
      if (val === null || val === undefined || val === '') return 'HATA';
      const num = Number(val);
      return Number.isFinite(num) ? num.toFixed(2) + ' TL' : 'HATA';
    }

    function formatFark(val) {
      if (val === null || val === undefined || val === '') return '';
      const num = Number(val);
      if (!Number.isFinite(num)) return '';
      return `(${num >= 0 ? '+' : ''}${num.toFixed(2)} TL)`;
    }

    function formatDigerOzetItem(d) {
      const etiket = siteEtiket(d.kaynak_id);
      if (d.durum === 'HARIC') return `${etiket}: HARİÇ`;
      if (d.fiyat_tl === null || d.fiyat_tl === undefined || !Number.isFinite(Number(d.fiyat_tl))) {
        return `${etiket}: HATA`;
      }
      const fark = formatFark(d.fark_tl);
      return fark ? `${etiket}: ${formatFiyat(d.fiyat_tl)} ${fark}` : `${etiket}: ${formatFiyat(d.fiyat_tl)}`;
    }

    function formatIstanbulTs(isoStr) {
      if (!isoStr) return '-';
      try {
        const dt = new Date(isoStr);
        if (Number.isNaN(dt.getTime())) return String(isoStr);
        const tr = new Intl.DateTimeFormat('tr-TR', {
          timeZone: 'Europe/Istanbul',
          dateStyle: 'medium',
          timeStyle: 'medium'
        }).format(dt);
        return `${tr} (TSİ) • ${dt.toISOString().replace('T', ' ').slice(0, 19)} UTC`;
      } catch (_err) {
        return String(isoStr);
      }
    }

    function hesaplaSatirlar(allRows, gram, refId, mod) {
      let rows = Array.isArray(allRows) ? allRows.slice() : [];
      rows.sort((a, b) => Number(b.id || 0) - Number(a.id || 0));

      if (gram && gram !== 'tumu') {
        const gval = Number(gram);
        if (Number.isFinite(gval)) {
          rows = rows.filter(r => Number(r.gram) === gval);
        }
      }

      if (mod === 'tum') {
        return rows.slice(0, 400).map(r => Object.assign({}, r, { digerleri: [], ref_fark: '-' }));
      }

      const sonKayit = new Map();
      rows.forEach(r => {
        const key = `${Number(r.gram)}|${r.kaynak_id || ''}`;
        if (!sonKayit.has(key)) {
          sonKayit.set(key, r);
        }
      });

      const gruplar = new Map();
      sonKayit.forEach(r => {
        const g = Number(r.gram);
        if (!gruplar.has(g)) gruplar.set(g, []);
        gruplar.get(g).push(r);
      });

      const gramlar = Array.from(gruplar.keys()).sort((a, b) => a - b);
      const ozetRows = [];

      gramlar.forEach(g => {
        const grup = gruplar.get(g);
        const gecerli = grup.filter(v =>
          v.durum === 'OK' &&
          v.fiyat_tl !== null &&
          v.fiyat_tl !== undefined &&
          Number.isFinite(Number(v.fiyat_tl)) &&
          !isExcludedRecord(v)
        );

        if (gecerli.length > 0) {
          const enDusuk = gecerli.reduce((min, cur) => Number(cur.fiyat_tl) < Number(min.fiyat_tl) ? cur : min);
          let secili = enDusuk;
          if (refId === 'nadirgold' || refId === 'harem' || refId === 'rima' || refId === 'ahlatci') {
            const match = gecerli.find(v => _normTr(v.kaynak_id || '').includes(refId));
            if (match) secili = match;
          }

          const digerleri = grup
            .slice()
            .sort((a, b) => {
              const aInvalid = a.durum !== 'OK' || a.fiyat_tl === null || a.fiyat_tl === undefined || isExcludedRecord(a);
              const bInvalid = b.durum !== 'OK' || b.fiyat_tl === null || b.fiyat_tl === undefined || isExcludedRecord(b);
              if (aInvalid !== bInvalid) return aInvalid ? 1 : -1;
              return (a.fiyat_tl !== null && a.fiyat_tl !== undefined ? Number(a.fiyat_tl) : Infinity) -
                     (b.fiyat_tl !== null && b.fiyat_tl !== undefined ? Number(b.fiyat_tl) : Infinity);
            })
            .filter(v => v.kaynak_id !== secili.kaynak_id)
            .map(v => {
              if (isExcludedRecord(v)) {
                return {
                  kaynak_id: v.kaynak_id,
                  ad: v.ad,
                  marka: markaEtiket(v),
                  fiyat_tl: null,
                  durum: 'HARIC',
                  not_msg: v.not_msg,
                  fark_tl: null
                };
              }
              const valid = v.durum === 'OK' && v.fiyat_tl !== null && v.fiyat_tl !== undefined && Number.isFinite(Number(v.fiyat_tl));
              return {
                kaynak_id: v.kaynak_id,
                ad: v.ad,
                marka: markaEtiket(v),
                fiyat_tl: valid ? Number(v.fiyat_tl) : null,
                durum: v.durum,
                not_msg: v.not_msg,
                fark_tl: valid ? Number((Number(v.fiyat_tl) - Number(secili.fiyat_tl)).toFixed(2)) : null
              };
            });

          const refFark = secili.kaynak_id === enDusuk.kaynak_id
            ? 'En düşük'
            : `+${(Number(secili.fiyat_tl) - Number(enDusuk.fiyat_tl)).toFixed(2)} TL`;

          ozetRows.push(Object.assign({}, secili, { marka: markaEtiket(secili), digerleri, ref_fark: refFark }));
        } else if (grup.length > 0) {
          const first = grup[0];
          const digerleri = grup.slice(1).map(v => ({
            kaynak_id: v.kaynak_id,
            ad: v.ad,
            marka: markaEtiket(v),
            fiyat_tl: null,
            durum: isExcludedRecord(v) ? 'HARIC' : v.durum,
            not_msg: v.not_msg,
            fark_tl: null
          }));
          ozetRows.push(Object.assign({}, first, { marka: markaEtiket(first), digerleri, ref_fark: '-' }));
        }
      });

      return ozetRows;
    }

    function detayGoster(idx) {
      const item = SON_VERI[idx];
      const box = document.getElementById('detayKutu');
      if (!item || !Array.isArray(item.digerleri) || item.digerleri.length === 0) {
        box.style.display = 'none';
        box.replaceChildren();
        return;
      }

      const nodes = [];
      const baslik = document.createElement('b');
      baslik.textContent = `${item.gram}g Detay`;
      nodes.push(baslik);

      nodes.push(document.createTextNode(' (Seçili: '));
      const seciliEl = document.createElement('b');
      seciliEl.textContent = item.ad || siteEtiket(item.kaynak_id);
      nodes.push(seciliEl);
      const seciliFiyat = (item.fiyat_tl !== null && item.fiyat_tl !== undefined)
        ? formatFiyat(item.fiyat_tl)
        : '-';
      nodes.push(document.createTextNode(` [${markaEtiket(item)}] — ${seciliFiyat})`));

      const ul = document.createElement('ul');
      ul.style.margin = '8px 0 0 18px';
      item.digerleri.forEach(d => {
        const li = document.createElement('li');
        const siteB = document.createElement('b');
        siteB.textContent = siteEtiket(d.kaynak_id);
        li.appendChild(siteB);

        const adTxt = d.ad ? ` (${d.ad})` : '';
        const markaTxt = ` [${markaEtiket(d)}]`;
        const farkTxt = formatFark(d.fark_tl);
        const fiyatTxt = d.durum === 'HARIC' ? 'HARİÇ' : formatFiyat(d.fiyat_tl);
        li.appendChild(document.createTextNode(`${adTxt}${markaTxt}: ${fiyatTxt}${farkTxt ? ' ' + farkTxt : ''} — `));

        const notEl = document.createElement('i');
        notEl.textContent = d.not_msg || '';
        li.appendChild(notEl);
        ul.appendChild(li);
      });
      nodes.push(ul);

      box.replaceChildren(...nodes);
      box.style.display = 'block';
    }

    function cizTablo() {
      const gram = document.getElementById('gramFiltre').value;
      const refId = document.getElementById('refSecici').value;
      const mod = document.getElementById('gorunumModu').value;
      const box = document.getElementById('detayKutu');
      box.style.display = 'none';
      box.replaceChildren();

      SON_VERI = hesaplaSatirlar(TUM_KAYITLAR, gram, refId, mod);

      const tb = document.getElementById('govde');
      if (SON_VERI.length === 0) {
        const tr = document.createElement('tr');
        const td = document.createElement('td');
        td.colSpan = 9;
        td.textContent = 'Kayıt bulunamadı.';
        tr.appendChild(td);
        tb.replaceChildren(tr);
        return;
      }

      const trList = SON_VERI.map((x, i) => {
        const digerList = Array.isArray(x.digerleri) ? x.digerleri : [];
        const digerOzet = digerList.length > 0
          ? digerList.map(formatDigerOzetItem).join(' | ')
          : '-';
        const titleTxt = digerList.map(formatDigerOzetItem).join(' • ');
        const kaynakAd = x.ad || siteEtiket(x.kaynak_id);

        const tr = document.createElement('tr');
        tr.title = titleTxt;
        tr.style.cursor = 'pointer';
        tr.addEventListener('click', () => detayGoster(i));

        const tdGram = document.createElement('td');
        tdGram.textContent = `${x.gram}g`;

        const tdKaynak = document.createElement('td');
        tdKaynak.textContent = kaynakAd;

        const tdMarka = document.createElement('td');
        tdMarka.textContent = markaEtiket(x);

        const tdFiyat = document.createElement('td');
        const bFiyat = document.createElement('b');
        bFiyat.textContent = (x.fiyat_tl !== null && x.fiyat_tl !== undefined)
          ? Number(x.fiyat_tl).toFixed(2)
          : '-';
        tdFiyat.appendChild(bFiyat);

        const tdGramTl = document.createElement('td');
        tdGramTl.textContent = (x.gram_tl !== null && x.gram_tl !== undefined)
          ? String(x.gram_tl)
          : '-';

        const tdDiger = document.createElement('td');
        tdDiger.textContent = digerOzet;

        const tdRef = document.createElement('td');
        tdRef.textContent = x.ref_fark ?? '-';

        const tdTs = document.createElement('td');
        tdTs.textContent = x.ts ?? '-';

        const tdDurum = document.createElement('td');
        tdDurum.textContent = x.durum ?? '-';
        if (x.durum === 'OK') tdDurum.className = 'st-ok';
        else if (x.durum === 'HARIC') tdDurum.className = 'st-haric';
        else tdDurum.className = 'st-err';

        tr.append(tdGram, tdKaynak, tdMarka, tdFiyat, tdGramTl, tdDiger, tdRef, tdTs, tdDurum);
        return tr;
      });
      tb.replaceChildren(...trList);
    }

    const REFRESH_COOLDOWN_MS = 60000;
    const COOLDOWN_KEY = 'ag_refresh_until';
    const TOKEN_KEY = 'ag_gh_pat';
    const REPO_API_BASE = 'https://api.github.com/repos/hsirin/AgPriceTracker';
    const WORKFLOW_FILE = 'pages.yml';
    const POLL_INTERVAL_MS = 15000;
    const MAX_POLL_ATTEMPTS = 16;

    let SON_GUNCELLEME = '';
    let kilitTimer = null;
    let pollTimer = null;

    function storageGet(key) {
      try {
        return typeof localStorage !== 'undefined' ? localStorage.getItem(key) : null;
      } catch (_err) {
        return null;
      }
    }

    function storageSet(key, val) {
      try {
        if (typeof localStorage !== 'undefined') localStorage.setItem(key, val);
      } catch (_err) {}
    }

    function storageRemove(key) {
      try {
        if (typeof localStorage !== 'undefined') localStorage.removeItem(key);
      } catch (_err) {}
    }

    function kalanKilitSn() {
      const raw = storageGet(COOLDOWN_KEY);
      const until = Number(raw || 0);
      if (!Number.isFinite(until) || until <= 0) return 0;
      return Math.max(0, Math.ceil((until - Date.now()) / 1000));
    }

    function guncelleKilitButonu() {
      const btn = document.getElementById('btnYenile');
      if (!btn) return;
      const kalan = kalanKilitSn();
      if (kalan > 0) {
        btn.disabled = true;
        btn.textContent = `Veriyi Yenile (${kalan} sn)`;
        if (kilitTimer === null) {
          kilitTimer = setInterval(() => {
            if (kalanKilitSn() <= 0) {
              if (kilitTimer !== null) {
                clearInterval(kilitTimer);
                kilitTimer = null;
              }
              btn.disabled = false;
              btn.textContent = 'Veriyi Yenile';
            } else {
              btn.disabled = true;
              btn.textContent = `Veriyi Yenile (${kalanKilitSn()} sn)`;
            }
          }, 1000);
        }
      } else {
        if (kilitTimer !== null) {
          clearInterval(kilitTimer);
          kilitTimer = null;
        }
        btn.disabled = false;
        btn.textContent = 'Veriyi Yenile';
      }
    }

    function baslatKilit() {
      storageSet(COOLDOWN_KEY, String(Date.now() + REFRESH_COOLDOWN_MS));
      guncelleKilitButonu();
    }

    function guncelleTokenDurum() {
      const el = document.getElementById('tokenDurum');
      const input = document.getElementById('ghTokenInput');
      const token = (storageGet(TOKEN_KEY) || '').trim();
      if (el) {
        el.textContent = token
          ? 'Token kayıtlı (canlı GitHub Actions yenileme aktif).'
          : 'Token kayıtlı değil (yalnızca mevcut anlık veri yeniden okunur).';
      }
      if (input && !token) {
        input.value = '';
      }
    }

    function durdurPoll() {
      if (pollTimer !== null) {
        clearTimeout(pollTimer);
        pollTimer = null;
      }
    }

    function izleWorkflowSonucu(token, triggerMs, attempt) {
      durdurPoll();
      if (attempt > MAX_POLL_ATTEMPTS) {
        const durumEl = document.getElementById('durum');
        if (durumEl) {
          durumEl.textContent = 'GitHub Actions hâlâ çalışıyor olabilir. Biraz sonra tekrar kontrol edin.';
        }
        return;
      }
      pollTimer = setTimeout(async () => {
        const durumEl = document.getElementById('durum');
        try {
          const r = await fetch(`${REPO_API_BASE}/actions/workflows/${WORKFLOW_FILE}/runs?per_page=1`, {
            headers: {
              Accept: 'application/vnd.github+json',
              Authorization: `Bearer ${token}`,
              'X-GitHub-Api-Version': '2022-11-28'
            },
            cache: 'no-store'
          });
          if (!r.ok) {
            if (durumEl) durumEl.textContent = `Çalışma durumu okunamadı (HTTP ${r.status}).`;
            return;
          }
          const data = await r.json();
          const run = Array.isArray(data.workflow_runs) ? data.workflow_runs[0] : null;
          if (run) {
            const createdMs = Date.parse(run.created_at || '');
            const isNew = Number.isFinite(createdMs) && createdMs >= triggerMs - 5000;
            if (isNew && run.status === 'completed') {
              if (run.conclusion === 'success') {
                await yukleVeri(false);
                if (durumEl) {
                  durumEl.textContent = 'Canlı GitHub Actions güncellemesi tamamlandı ve yeni veri yüklendi.';
                }
              } else if (durumEl) {
                durumEl.textContent = `GitHub Actions çalışması başarısız bitti: ${run.conclusion || 'bilinmiyor'}.`;
              }
              return;
            }
            if (durumEl) {
              durumEl.textContent = `Canlı güncelleme çalışıyor (${attempt}/${MAX_POLL_ATTEMPTS})...`;
            }
          }
        } catch (_err) {
          if (durumEl) {
            durumEl.textContent = `Durum kontrolünde ağ hatası, yeniden deneniyor (${attempt}/${MAX_POLL_ATTEMPTS})...`;
          }
        }
        izleWorkflowSonucu(token, triggerMs, attempt + 1);
      }, POLL_INTERVAL_MS);
    }

    async function yukleVeri(manuelMi) {
      const durumEl = document.getElementById('durum');
      const bilgiEl = document.getElementById('guncellemeBilgi');
      const oncekiTs = SON_GUNCELLEME;
      if (durumEl) durumEl.textContent = 'Veri yükleniyor...';
      try {
        const r = await fetch(`./data/kayitlar.json?t=${Date.now()}`, { cache: 'no-store' });
        if (!r.ok) throw new Error(`HTTP ${r.status}`);
        const payload = await r.json();
        TUM_KAYITLAR = Array.isArray(payload.kayitlar) ? payload.kayitlar : [];
        SON_GUNCELLEME = payload.updated_at_utc || '';
        if (bilgiEl) {
          bilgiEl.textContent = `Son güncelleme: ${formatIstanbulTs(SON_GUNCELLEME)} • Toplam kayıt: ${TUM_KAYITLAR.length}`;
        }
        if (durumEl) {
          if (manuelMi) {
            if (oncekiTs && SON_GUNCELLEME === oncekiTs) {
              durumEl.textContent = 'Son yayınlanan anlık veri hâlâ aynı (60 sn kilidi aktif). Tek tıkla canlı çekim için yukarıdan GitHub Token kaydedin veya "GitHub Actions ile Güncelle" bağlantısını kullanın.';
            } else {
              durumEl.textContent = 'Yeni yayınlanan veri yüklendi (60 sn kilidi aktif).';
            }
          } else {
            durumEl.textContent = 'Detay için herhangi bir satıra tıklayın veya üzerine gelin.';
          }
        }
        cizTablo();
      } catch (err) {
        if (durumEl) {
          durumEl.textContent = 'Veri yüklenemedi: ' + (err && err.message ? err.message : String(err));
        }
      }
    }

    async function veriyiYenile() {
      const durumEl = document.getElementById('durum');
      const kalan = kalanKilitSn();
      if (kalan > 0) {
        if (durumEl) durumEl.textContent = `Bekleme kilidi aktif: ${kalan} sn`;
        guncelleKilitButonu();
        return;
      }

      baslatKilit();
      const token = (storageGet(TOKEN_KEY) || '').trim();
      if (!token) {
        await yukleVeri(true);
        return;
      }

      const triggerMs = Date.now();
      if (durumEl) durumEl.textContent = 'Canlı GitHub Actions yenilemesi tetikleniyor (60 sn kilidi aktif)...';
      try {
        const resp = await fetch(`${REPO_API_BASE}/actions/workflows/${WORKFLOW_FILE}/dispatches`, {
          method: 'POST',
          headers: {
            Accept: 'application/vnd.github+json',
            Authorization: `Bearer ${token}`,
            'Content-Type': 'application/json',
            'X-GitHub-Api-Version': '2022-11-28'
          },
          body: JSON.stringify({ ref: 'main' })
        });
        if (resp.ok) {
          if (durumEl) {
            durumEl.textContent = 'GitHub Actions canlı çekimi başlatıldı (60 sn kilidi aktif). Tamamlanınca tablo otomatik güncellenecek...';
          }
          izleWorkflowSonucu(token, triggerMs, 1);
          return;
        }
        if (durumEl) {
          durumEl.textContent = `GitHub Actions tetiklenemedi (HTTP ${resp.status}). Token yetkisini (Actions: Read and write) kontrol edin.`;
        }
        await yukleVeri(false);
      } catch (err) {
        if (durumEl) {
          durumEl.textContent = 'GitHub Actions isteğinde ağ hatası: ' + (err && err.message ? err.message : String(err));
        }
        await yukleVeri(false);
      }
    }

    function tokenKaydet() {
      const input = document.getElementById('ghTokenInput');
      const val = input ? String(input.value || '').trim() : '';
      if (!val) return;
      storageSet(TOKEN_KEY, val);
      input.value = '';
      guncelleTokenDurum();
    }

    function tokenSil() {
      storageRemove(TOKEN_KEY);
      durdurPoll();
      guncelleTokenDurum();
    }

    document.getElementById('gramFiltre').addEventListener('change', cizTablo);
    document.getElementById('refSecici').addEventListener('change', cizTablo);
    document.getElementById('gorunumModu').addEventListener('change', cizTablo);
    document.getElementById('btnYenile').addEventListener('click', veriyiYenile);
    document.getElementById('btnTokenKaydet').addEventListener('click', tokenKaydet);
    document.getElementById('btnTokenSil').addEventListener('click', tokenSil);

    guncelleTokenDurum();
    guncelleKilitButonu();
    yukleVeri(false);
  </script>
</body>
</html>
"""
    return template.replace("__REPO_URL__", repo_url).replace("__WORKFLOW_URL__", workflow_url)


def build_site(
    output_dir: Path,
    prev_url: str = DEFAULT_PREV_URL,
    skip_fetch: bool = False,
    max_history: int = 400,
    initial_records: list[dict] | None = None,
    repo_url: str = DEFAULT_REPO_URL,
    workflow_url: str = DEFAULT_WORKFLOW_URL,
) -> dict:
    output_dir = Path(output_dir)
    data_dir = output_dir / "data"
    data_dir.mkdir(parents=True, exist_ok=True)

    if initial_records is not None:
        prev_records = list(initial_records)
    elif skip_fetch:
        prev_records = []
    else:
        prev_records = load_previous_records(prev_url)

    max_id = max((int(r.get("id") or 0) for r in prev_records), default=0)

    if skip_fetch:
        new_records: list[dict] = []
    else:
        cfg = json.loads(Path(panel.KAYNAK_PATH).read_text(encoding="utf-8"))
        new_records = collect_live_records(cfg, start_id=max_id + 1)

    merged = trim_records(prev_records + new_records, max_history=max_history)
    updated_at_utc = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    payload = {
        "updated_at_utc": updated_at_utc,
        "source_count": len(new_records),
        "record_count": len(merged),
        "kayitlar": merged,
    }

    (output_dir / ".nojekyll").write_text("", encoding="utf-8")
    (output_dir / "index.html").write_text(
        render_static_html(repo_url=repo_url, workflow_url=workflow_url),
        encoding="utf-8",
    )
    (data_dir / "kayitlar.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    write_csv(merged, data_dir / "export.csv")
    return payload


def main() -> None:
    parser = argparse.ArgumentParser(description="AgPriceTracker statik GitHub Pages üreticisi")
    parser.add_argument("--output", default="site", help="Çıktı klasörü (varsayılan: site)")
    parser.add_argument(
        "--prev-url",
        default=DEFAULT_PREV_URL,
        help="Önceki kayitlar.json URL'si (geçmişi korumak için)",
    )
    parser.add_argument(
        "--skip-fetch",
        action="store_true",
        help="Canlı fiyat çekimi yapmadan statik dosyaları üret",
    )
    parser.add_argument(
        "--max-history",
        type=int,
        default=400,
        help="Saklanacak en fazla geçmiş kayıt sayısı (varsayılan: 400)",
    )
    args = parser.parse_args()

    payload = build_site(
        output_dir=Path(args.output),
        prev_url=args.prev_url,
        skip_fetch=args.skip_fetch,
        max_history=args.max_history,
    )
    print(
        f"[build_pages] Tamamlandı: {payload['record_count']} kayıt, "
        f"{payload['source_count']} yeni çekim -> {args.output}"
    )


if __name__ == "__main__":
    main()

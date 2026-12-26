import json, os, re, sqlite3, time
from contextlib import asynccontextmanager
from datetime import datetime, timezone
from pathlib import Path
from bs4 import BeautifulSoup
from fastapi import FastAPI, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
import openpyxl
import requests

BASE_DIR = Path(__file__).parent
DB_PATH = BASE_DIR / "fiyatlar.db"
KAYNAK_PATH = BASE_DIR / "kaynaklar.json"
SON_KONTROL = 0.0

DEFAULT_EXCLUDE_TERMS = ("havale", "eft")
RIMA_EXCLUDE_TERMS = (
    "gel-al",
    "gel al",
    "gel al noktası",
    "mağazadan teslim",
    "teslim noktası",
    "mağaza teslim",
)
NEGATION_PATTERNS = (
    r"(?:gel[\s-]*al(?:\s*noktasi)?|magazadan\s*teslim|magaza\s*teslim|teslim\s*noktasi|havale(?:\s*/\s*eft)?|eft)\s*haric(?:tir)?",
)
PLAYWRIGHT_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)


def _norm_tr(text: str) -> str:
    """Whitespace-collapsed lowercase normalization handling Turkish İ/I/ı reliably."""
    if not text:
        return ""
    s = str(text)
    s = s.replace("\u0130", "i").replace("\u0131", "i").replace("I", "i")
    s = s.lower().replace("\u0307", "")
    s = (
        s.replace("ğ", "g")
        .replace("ü", "u")
        .replace("ş", "s")
        .replace("ö", "o")
        .replace("ç", "c")
    )
    return " ".join(s.split())


def _is_rima_source(kaynak_id: str = "", url: str = "", ad: str = "") -> bool:
    return (
        "rima" in _norm_tr(kaynak_id)
        or "rima" in _norm_tr(url)
        or "rima" in _norm_tr(ad)
    )


def _is_nadir_source(kaynak_id: str = "", url: str = "", ad: str = "") -> bool:
    return (
        "nadirgold" in _norm_tr(kaynak_id)
        or "nadirgold" in _norm_tr(url)
        or "nadirgold" in _norm_tr(ad)
    )


def _is_ahlatci_source(kaynak_id: str = "", url: str = "", ad: str = "") -> bool:
    return (
        "ahlatci" in _norm_tr(kaynak_id)
        or "ahlatci" in _norm_tr(url)
        or "ahlatci" in _norm_tr(ad)
    )


def _infer_marka(kaynak_id: str = "", ad: str = "", marka: str = "") -> str:
    clean = str(marka or "").strip()
    if clean:
        return clean
    if _is_ahlatci_source(kaynak_id, "", ad):
        return "Ahlatcı"
    return "Nadir Metal Rafineri"


def _is_cloudflare_block(html: str) -> bool:
    if not html:
        return False
    norm = _norm_tr(html)
    if "attention required! | cloudflare" in norm:
        return True
    if "sorry, you have been blocked" in norm:
        return True
    return "cloudflare" in norm and "unable to access" in norm


def _is_cloudflare_challenge(html: str) -> bool:
    if not html:
        return False
    norm = _norm_tr(html)
    return any(
        marker in norm
        for marker in (
            "just a moment",
            "cf-browser-verification",
            "verify you are human",
        )
    )


def _resolve_playwright_headless(headless: bool | None = None) -> bool:
    if headless is not None:
        return bool(headless)
    raw = os.getenv("PLAYWRIGHT_HEADLESS", "1").strip().lower()
    if raw in ("0", "false", "no", "off"):
        return False
    return True


def _is_excluded_record(row: dict) -> bool:
    """Defense-in-depth exclusion check for /kayitlar summary rows."""
    ad = row.get("ad") or ""
    not_msg = row.get("not_msg") or ""
    combined = _norm_tr(f"{ad} {not_msg}")
    if not combined:
        return False
    for pat in NEGATION_PATTERNS:
        combined = re.sub(pat, " ", combined)
    combined = " ".join(combined.split())

    terms = [_norm_tr(t) for t in DEFAULT_EXCLUDE_TERMS]
    if _is_rima_source(row.get("kaynak_id", ""), "", ad):
        terms.extend(_norm_tr(t) for t in RIMA_EXCLUDE_TERMS)
    return any(term and term in combined for term in terms)


def init_db():
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS kayitlar (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ts TEXT, kaynak_id TEXT, ad TEXT, marka TEXT, gram REAL,
                fiyat_tl REAL, gram_tl REAL, durum TEXT, not_msg TEXT
            )
        """)
        cols = {row[1] for row in conn.execute("PRAGMA table_info(kayitlar)").fetchall()}
        if "marka" not in cols:
            conn.execute("ALTER TABLE kayitlar ADD COLUMN marka TEXT")
        conn.execute("""
            CREATE INDEX IF NOT EXISTS idx_kayitlar_gram_kaynak_id
            ON kayitlar (gram, kaynak_id, id DESC)
        """)


@asynccontextmanager
async def lifespan(app: FastAPI):
    init_db()
    yield


app = FastAPI(title="Gümüş Fiyat Paneli", lifespan=lifespan)


def load_config():
    if not KAYNAK_PATH.exists():
        raise HTTPException(status_code=400, detail="kaynaklar.json bulunamadı")
    raw = KAYNAK_PATH.read_text(encoding="utf-8").strip()
    if not raw:
        raise HTTPException(status_code=400, detail="kaynaklar.json boş")
    try:
        return json.loads(raw)
    except json.JSONDecodeError as exc:
        raise HTTPException(status_code=400, detail=f"kaynaklar.json bozuk: {exc}")


def parse_price_tl(text: str):
    m = re.search(r"(\d[\d\.\s]*,\d{2}|\d[\d\.]*)\s*(?:TL|₺)?", text.strip(), re.I)
    if not m:
        return None
    raw = m.group(1).replace(" ", "")
    if "," in raw:
        raw = raw.replace(".", "").replace(",", ".")
    else:
        if raw.count(".") > 1 or (len(raw.split(".")[-1]) == 3):
            raw = raw.replace(".", "")
    try:
        val = float(raw)
        return val if val > 0 else None
    except ValueError:
        return None


def extract_price_from_html(html: str, kaynak: dict):
    if _is_cloudflare_challenge(html):
        return None, "Cloudflare doğrulaması gerekli (yerel/headless=0 dene)"
    if _is_cloudflare_block(html):
        return None, "Cloudflare engeli (bulut IP)"

    exclude_terms = []
    for raw_term in list(kaynak.get("haric_tut", [])) + list(DEFAULT_EXCLUDE_TERMS):
        norm_term = _norm_tr(raw_term)
        if norm_term and norm_term not in exclude_terms:
            exclude_terms.append(norm_term)

    is_rima = _is_rima_source(
        kaynak.get("id", ""),
        kaynak.get("url", ""),
        kaynak.get("ad", ""),
    )
    is_nadir = _is_nadir_source(
        kaynak.get("id", ""),
        kaynak.get("url", ""),
        kaynak.get("ad", ""),
    )
    is_ahlatci = _is_ahlatci_source(
        kaynak.get("id", ""),
        kaynak.get("url", ""),
        kaynak.get("ad", ""),
    )
    if is_rima:
        for raw_term in RIMA_EXCLUDE_TERMS:
            norm_term = _norm_tr(raw_term)
            if norm_term and norm_term not in exclude_terms:
                exclude_terms.append(norm_term)

    def _blocked(text: str) -> bool:
        t = _norm_tr(text)
        return any(bad in t for bad in exclude_terms)

    m = re.search(r'id=["\']credit-card-price["\'][^>]*>(.*?)</', html, re.S | re.I)
    if m:
        txt = " ".join(re.sub(r"<[^>]+>", " ", m.group(1)).split())
        if txt and not _blocked(txt):
            val = parse_price_tl(txt)
            if val:
                return val, "OK (#credit-card-price)"

    soup = BeautifulSoup(html, "html.parser")
    ahlatci_ld_price = None
    if is_ahlatci:
        for sc in soup.find_all("script", attrs={"type": re.compile(r"ld\+json", re.I)}):
            raw_ld = (sc.string or sc.get_text() or "").strip()
            if not raw_ld:
                continue
            try:
                ld_data = json.loads(raw_ld)
            except Exception:
                continue
            items = ld_data if isinstance(ld_data, list) else [ld_data]
            for item in items:
                if not isinstance(item, dict):
                    continue
                if item.get("@type") != "Product":
                    continue
                offers = item.get("offers")
                offer_list = offers if isinstance(offers, list) else [offers]
                for offer in offer_list:
                    if not isinstance(offer, dict):
                        continue
                    curr = str(offer.get("priceCurrency") or "").upper()
                    if curr and curr != "TRY":
                        continue
                    try:
                        cand_val = float(str(offer.get("price")).replace(",", "."))
                        if cand_val > 0:
                            ahlatci_ld_price = cand_val
                            break
                    except (TypeError, ValueError):
                        pass
                if ahlatci_ld_price is not None:
                    break
            if ahlatci_ld_price is not None:
                break

    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()

    cc_el = soup.select_one("#credit-card-price, .credit-card-box .price-value")
    if cc_el:
        txt = " ".join(cc_el.get_text(" ", strip=True).split())
        if txt and not _blocked(txt):
            val = parse_price_tl(txt)
            if val:
                return val, "OK (css selector)"

    if is_ahlatci:
        grid_candidates = []
        for div in soup.find_all("div"):
            div_txt = " ".join(div.get_text(" ", strip=True).split())
            if not div_txt or len(div_txt) > 500:
                continue
            if "tek cekim fiyati" in _norm_tr(div_txt):
                direct_children = [c for c in div.find_all("div", recursive=False)]
                if len(direct_children) >= 3:
                    grid_candidates.append((len(div_txt), direct_children))
        grid_candidates.sort(key=lambda x: x[0])

        for _, children in grid_candidates:
            saw_label = False
            for ch in children:
                if str(ch.get("role") or "").lower() == "separator":
                    continue
                ch_txt = " ".join(ch.get_text(" ", strip=True).split())
                ch_norm = _norm_tr(ch_txt)
                if not saw_label:
                    if "tek cekim fiyati" in ch_norm and not _blocked(ch_txt):
                        saw_label = True
                    continue
                if not ch_txt:
                    continue
                if "indirim" in ch_norm or _blocked(ch_txt):
                    continue
                val = parse_price_tl(ch_txt)
                if val:
                    return val, "OK (Ahlatcı Tek çekim fiyatı)"

        if ahlatci_ld_price is not None:
            return ahlatci_ld_price, "OK (Ahlatcı JSON-LD)"

    if is_nadir:
        for box in soup.select(".product-price-box"):
            box_txt = " ".join(box.get_text(" ", strip=True).split())
            if not box_txt or _blocked(box_txt):
                continue
            if "tek cekim" in _norm_tr(box_txt):
                val = parse_price_tl(box_txt)
                if val:
                    return val, "OK (NadirGold Tek çekim fiyatı)"

        for lbl in soup.find_all(["div", "span", "p", "label", "h1", "h2", "h3", "h4", "h5", "h6"]):
            lbl_txt = " ".join(lbl.get_text(" ", strip=True).split())
            lbl_norm = _norm_tr(lbl_txt)
            if not lbl_norm or len(lbl_norm) > 40:
                continue
            if lbl_norm == "tek cekim fiyati" or "tek cekim fiyati" in lbl_norm:
                if _blocked(lbl_txt):
                    continue
                sib = lbl.find_next_sibling()
                if sib is not None:
                    sib_txt = " ".join(sib.get_text(" ", strip=True).split())
                    if sib_txt and not _blocked(sib_txt):
                        val = parse_price_tl(sib_txt)
                        if val:
                            return val, "OK (NadirGold Tek çekim fiyatı)"

    if is_rima:
        for tr in soup.find_all("tr"):
            cells = [" ".join(c.get_text(" ", strip=True).split()) for c in tr.find_all(["th", "td"])]
            if not cells:
                continue
            row_norm = _norm_tr(" ".join(cells))
            if "sigortali kargo" in row_norm and not _blocked(row_norm):
                blocked_cols = set()
                table = tr.find_parent("table")
                if table is not None:
                    header_tr = None
                    thead = table.find("thead")
                    if thead is not None:
                        header_tr = thead.find("tr")
                    if header_tr is None:
                        for cand_tr in table.find_all("tr"):
                            if cand_tr is tr:
                                break
                            if cand_tr.find("th"):
                                header_tr = cand_tr
                                break
                    if header_tr is not None:
                        header_cells = [
                            " ".join(c.get_text(" ", strip=True).split())
                            for c in header_tr.find_all(["th", "td"])
                        ]
                        for idx, htxt in enumerate(header_cells):
                            if _blocked(htxt):
                                blocked_cols.add(idx)

                for col_idx, cell in enumerate(cells[1:], start=1):
                    if col_idx in blocked_cols:
                        continue
                    cell_norm = _norm_tr(cell)
                    if "havale" in cell_norm or "eft" in cell_norm or _blocked(cell):
                        continue
                    val = parse_price_tl(cell)
                    if val:
                        return val, "OK (Rima Sigortalı Kargo - K.Kartı)"

        for container in soup.find_all(["div", "section", "article", "p", "li"]):
            price_el = container.select_one(".price")
            if price_el is None:
                continue
            container_txt = " ".join(container.get_text(" ", strip=True).split())
            if not container_txt or len(container_txt) > 250:
                continue
            if "satis fiyati" not in _norm_tr(container_txt) or _blocked(container_txt):
                continue
            parent = container.parent
            if parent is not None and parent.name not in ("html", "body", "[document]"):
                parent_txt = " ".join(parent.get_text(" ", strip=True).split())
                if len(parent_txt) <= 300 and _blocked(parent_txt):
                    continue
            price_txt = " ".join(price_el.get_text(" ", strip=True).split())
            if price_txt and not _blocked(price_txt):
                val = parse_price_tl(price_txt)
                if val:
                    return val, "OK (Rima Satış Fiyatı - .price)"

        for lbl in soup.find_all(["span", "div", "p", "label", "strong", "b"]):
            lbl_txt = " ".join(lbl.get_text(" ", strip=True).split())
            if _norm_tr(lbl_txt) != "satis fiyati":
                continue
            ancestors_blocked = False
            anc = lbl.parent
            for _ in range(2):
                if anc is None or anc.name in ("html", "body", "[document]"):
                    break
                anc_txt = " ".join(anc.get_text(" ", strip=True).split())
                if len(anc_txt) <= 300 and _blocked(anc_txt):
                    ancestors_blocked = True
                    break
                anc = anc.parent
            if ancestors_blocked:
                continue
            sib = lbl.find_next_sibling(class_=re.compile(r"\bprice\b")) or lbl.find_next_sibling()
            if sib is not None:
                sib_txt = " ".join(sib.get_text(" ", strip=True).split())
                if sib_txt and not _blocked(sib_txt):
                    val = parse_price_tl(sib_txt)
                    if val:
                        return val, "OK (Rima Satış Fiyatı - .price)"

        m_cart = re.search(
            r"window\.trackAddToCart\s*\(\s*\{(?P<body>.*?)\}\s*\)",
            html,
            re.S | re.I,
        )
        if m_cart:
            body = m_cart.group("body")
            if not _blocked(body):
                m_price = re.search(
                    r"""['"]?price['"]?\s*:\s*['"]?(\d+(?:\.\d+)?)['"]?""",
                    body,
                    re.I,
                )
                if m_price:
                    try:
                        val = float(m_price.group(1))
                        if val > 0:
                            return val, "OK (Rima trackAddToCart)"
                    except ValueError:
                        pass

    cc_keywords = ("kredi karti", "tek cekim", "k.karti", "k. karti", "kartla")
    candidates = []
    for el in soup.find_all(["div", "section", "article", "tr", "li"]):
        txt = " ".join(el.get_text(" ", strip=True).split())
        if not txt or len(txt) > 500:
            continue
        norm = _norm_tr(txt)
        if not any(k in norm for k in cc_keywords):
            continue
        if "havale" in norm or "eft" in norm or _blocked(txt):
            continue
        price = parse_price_tl(txt)
        if price:
            candidates.append((len(txt), price, txt))

    if candidates:
        candidates.sort(key=lambda x: x[0])
        return candidates[0][1], "OK"

    for tag in soup.find_all(string=re.compile(r"kredi\s*kart[ıi]|tek\s*[çc]ekim|k\.\s*kart[ıi]", re.I)):
        base = tag.find_parent(["div", "section", "article", "li", "td"]) or tag.parent
        scopes = [tag.parent, base, base.parent if base else None]
        if any(_blocked(sc.get_text(" ", strip=True)) for sc in scopes if sc is not None):
            continue
        for scope in scopes:
            if not scope:
                continue
            scope_txt = " ".join(scope.get_text(" ", strip=True).split())
            if not scope_txt or len(scope_txt) > 600 or _blocked(scope_txt):
                continue
            val = parse_price_tl(scope_txt)
            if val:
                return val, "OK (Etiket-fiyat yakınlığı)"

    return None, "Kredi kartı/tek çekim (ve Rima için sigortalı kargo) seçeneği bulunamadı"


def _browser_is_connected(browser) -> bool:
    if browser is None:
        return False
    check = getattr(browser, "is_connected", None)
    if callable(check):
        try:
            return bool(check())
        except Exception:
            return False
    return True


class _LazyPlaywrightBrowser:
    """Lazily launches and reuses a single Chromium browser across a batch."""

    def __init__(self, headless: bool | None = None):
        self._cm = None
        self._pw = None
        self._browser = None
        self._headless = headless

    def __enter__(self):
        return self

    def get_browser(self):
        if _browser_is_connected(self._browser):
            return self._browser
        self._close_browser()
        if self._pw is None:
            from playwright.sync_api import sync_playwright

            self._cm = sync_playwright()
            self._pw = self._cm.__enter__()
        self._browser = self._pw.chromium.launch(
            headless=_resolve_playwright_headless(self._headless)
        )
        return self._browser

    def _close_browser(self):
        if self._browser is not None:
            try:
                self._browser.close()
            except Exception:
                pass
            self._browser = None

    def __exit__(self, exc_type, exc, tb):
        self._close_browser()
        if self._cm is not None:
            try:
                self._cm.__exit__(exc_type, exc, tb)
            except Exception:
                pass
            self._cm = None
            self._pw = None
        return False


def _run_playwright_page(
    browser,
    url: str,
    wait_js: str,
    nav_timeout_ms: int,
    wait_timeout_ms: int,
) -> str:
    context = None
    page = None
    try:
        context = browser.new_context(
            user_agent=PLAYWRIGHT_USER_AGENT,
            locale="tr-TR",
        )
        page = context.new_page()
        page.set_default_timeout(wait_timeout_ms)
        page.set_default_navigation_timeout(nav_timeout_ms)

        page.goto(url, wait_until="domcontentloaded", timeout=nav_timeout_ms)
        if page.is_closed():
            raise RuntimeError("Sayfa navigasyon sırasında kapandı")

        try:
            page.wait_for_function(wait_js, timeout=wait_timeout_ms)
        except Exception:
            if page.is_closed():
                raise RuntimeError("Sayfa fiyat beklenirken kapandı")
            try:
                page.wait_for_load_state("networkidle", timeout=5000)
            except Exception:
                pass
            if not page.is_closed():
                page.wait_for_timeout(1500)

        if page.is_closed():
            raise RuntimeError("Sayfa içerik alınmadan kapandı")
        return page.content()
    finally:
        if page is not None:
            try:
                if not page.is_closed():
                    page.close()
            except Exception:
                pass
        if context is not None:
            try:
                context.close()
            except Exception:
                pass


def fetch_html_playwright(
    url: str,
    kaynak: dict | None = None,
    max_retries: int = 3,
    nav_timeout_ms: int = 35000,
    wait_timeout_ms: int = 15000,
    retry_delay_sec: float = 1.5,
    browser=None,
    headless: bool | None = None,
) -> str:
    k = kaynak or {}
    max_retries = max(1, int(k.get("playwright_retry", max_retries) or max_retries))
    nav_timeout_ms = int(k.get("playwright_timeout_ms", nav_timeout_ms) or nav_timeout_ms)
    wait_timeout_ms = int(k.get("playwright_wait_ms", wait_timeout_ms) or wait_timeout_ms)
    use_headless = _resolve_playwright_headless(headless)

    kid_norm = _norm_tr(k.get("id", ""))
    url_norm = _norm_tr(url)
    is_harem = "harem" in kid_norm or "harem" in url_norm
    is_rima = _is_rima_source(k.get("id", ""), url, k.get("ad", ""))

    if is_harem:
        wait_js = """() => {
            const el = document.querySelector('#credit-card-price, .credit-card-box .price-value');
            return !!(el && /\\d/.test(el.textContent || ''));
        }"""
    elif is_rima:
        wait_js = """() => {
            const docHtml = document.documentElement ? document.documentElement.innerHTML : '';
            if (/trackAddToCart\\s*\\([\\s\\S]*?price['"]?\\s*:\\s*['"]?\\d+(?:\\.\\d+)?/i.test(docHtml)) {
                return true;
            }
            const priceEl = document.querySelector('.price');
            const priceOk = !!(priceEl && /\\d+[.,]\\d{2}/.test(priceEl.textContent || ''));
            const raw = (document.body && document.body.innerText) ? document.body.innerText : '';
            const norm = raw.toLocaleLowerCase('tr-TR');
            const hasLabel = norm.includes('sigortalı kargo') || norm.includes('sigortali kargo')
                || norm.includes('satış fiyatı') || norm.includes('satis fiyati')
                || norm.includes('kredi kartı') || norm.includes('kredi karti');
            return (priceOk && hasLabel) || (hasLabel && /\\d+[.,]\\d{2}/.test(raw));
        }"""
    else:
        wait_js = """() => {
            const el = document.querySelector('#credit-card-price');
            if (el && /\\d/.test(el.textContent || '')) return true;
            const boxes = Array.from(document.querySelectorAll('.product-price-box'));
            if (boxes.some(b => {
                const t = (b.textContent || '').toLocaleLowerCase('tr-TR');
                return (t.includes('tek çekim') || t.includes('tek cekim')) && /\\d+[.,]\\d{2}/.test(b.textContent || '');
            })) return true;
            const raw = (document.body && document.body.innerText) ? document.body.innerText : '';
            const norm = raw.toLocaleLowerCase('tr-TR');
            return (norm.includes('kredi kartı') || norm.includes('tek çekim') || norm.includes('tek çekim fiyatı')) && /\\d+[.,]\\d{2}/.test(raw);
        }"""

    last_err = None
    last_html = None

    for attempt in range(1, max_retries + 1):
        html = None
        try:
            if _browser_is_connected(browser):
                html = _run_playwright_page(
                    browser=browser,
                    url=url,
                    wait_js=wait_js,
                    nav_timeout_ms=nav_timeout_ms,
                    wait_timeout_ms=wait_timeout_ms,
                )
            else:
                from playwright.sync_api import sync_playwright

                local_browser = None
                with sync_playwright() as p:
                    try:
                        local_browser = p.chromium.launch(headless=use_headless)
                        html = _run_playwright_page(
                            browser=local_browser,
                            url=url,
                            wait_js=wait_js,
                            nav_timeout_ms=nav_timeout_ms,
                            wait_timeout_ms=wait_timeout_ms,
                        )
                    finally:
                        if local_browser is not None:
                            try:
                                local_browser.close()
                            except Exception:
                                pass

            if html and html.strip():
                if _is_cloudflare_challenge(html) or _is_cloudflare_block(html):
                    return html
                if kaynak is None:
                    return html
                price, reason = extract_price_from_html(html, kaynak)
                if price is not None:
                    return html
                last_html = html
                last_err = RuntimeError(reason)
            else:
                last_err = RuntimeError("Playwright boş HTML döndürdü")
        except Exception as exc:
            last_err = exc

        if attempt < max_retries and retry_delay_sec > 0:
            time.sleep(retry_delay_sec * attempt)

    if last_html is not None:
        return last_html
    raise RuntimeError(f"{max_retries} deneme sonunda Playwright başarısız: {last_err}")


def check_source(kaynak: dict, browser=None, browser_provider=None):
    url = kaynak.get("url", "")
    method = kaynak.get("cekme_yontemi", "auto")
    ek_maliyet = float(kaynak.get("ek_maliyet_tl", 0) or 0)
    html = None
    err_reason = None

    if method in ("auto", "requests"):
        try:
            r = requests.get(
                url,
                timeout=15,
                headers={"User-Agent": PLAYWRIGHT_USER_AGENT},
            )
            if (
                r.status_code == 200
                and r.text.strip()
                and not _is_cloudflare_block(r.text)
                and not _is_cloudflare_challenge(r.text)
            ):
                price, reason = extract_price_from_html(r.text, kaynak)
                if price is not None:
                    return price + ek_maliyet, reason
                err_reason = reason
                if method == "requests":
                    return None, reason
            elif r.status_code == 404 and not _is_cloudflare_block(r.text) and not _is_cloudflare_challenge(r.text):
                return None, "HTTP 404"
            elif _is_cloudflare_challenge(r.text):
                err_reason = "Cloudflare doğrulaması gerekli (yerel/headless=0 dene)"
            elif _is_cloudflare_block(r.text):
                err_reason = "Cloudflare engeli (HTTP)"
            else:
                err_reason = f"HTTP {r.status_code}"
        except Exception as exc:
            err_reason = f"requests hatası: {exc}"

    if method != "requests":
        try:
            active_browser = browser
            if active_browser is None and browser_provider is not None:
                active_browser = browser_provider.get_browser()
            html = fetch_html_playwright(url, kaynak=kaynak, browser=active_browser)
        except Exception as exc:
            return None, f"Playwright yedeği başarısız ({err_reason or 'zorunlu'}): {exc}"

    if not html:
        return None, err_reason or "HTML alınamadı"

    price, reason = extract_price_from_html(html, kaynak)
    if price is None:
        return None, reason
    return price + ek_maliyet, reason


@app.get("/", response_class=HTMLResponse)
def index():
    return """
    <html><body style="font-family:sans-serif;max-width:1180px;margin:2rem auto">
    <h2>Gümüş Fiyat Paneli</h2>
    <div style="display:flex;gap:1rem;align-items:center;flex-wrap:wrap;margin-bottom:1rem">
      <button id="btnKontrol" onclick="kontrolEt()">Şimdi Kontrol Et</button>
      <label>Gramaj:
        <select id="gramFiltre" onchange="yukleGecmis()">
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
        <select id="refSecici" onchange="yukleGecmis()">
          <option value="en_dusuk" selected>En Düşük (Gramaj Başına)</option>
          <option value="nadirgold">NadirGold</option>
          <option value="harem">Harem Altın</option>
          <option value="rima">Rima Gold</option>
          <option value="ahlatci">Ahlatcı Store</option>
        </select>
      </label>
      <label>Görünüm:
        <select id="gorunumModu" onchange="yukleGecmis()">
          <option value="ozet" selected>Gramaj Başına En Düşük (Özet)</option>
          <option value="tum">Tüm Kayıtlar</option>
        </select>
      </label>
      <a href="/export.xlsx">XLSX İndir</a>
    </div>
    <p id="durum"></p>
    <div id="detayKutu" style="display:none;border:1px solid #888;padding:10px 14px;margin-bottom:12px;background:#f8f9fa"></div>
    <table border="1" cellpadding="6" cellspacing="0" style="width:100%;border-collapse:collapse">
      <thead>
        <tr>
          <th>Gram</th><th>En Düşük Kaynak</th><th>Marka</th><th>Fiyat (TL)</th><th>Gram TL</th>
          <th>Diğer Siteler (Özet)</th><th>Ref. Fark</th><th>Saat</th><th>Durum</th>
        </tr>
      </thead>
      <tbody id="govde"></tbody>
    </table>
    <script>
    let SON_VERI = [];

    function escapeHtml(val) {
      return String(val ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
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
      nodes.push(document.createTextNode(` [${markaEtiket(item)}] — ${item.fiyat_tl !== null && item.fiyat_tl !== undefined ? formatFiyat(item.fiyat_tl) : '-'})`));

      const ul = document.createElement('ul');
      ul.style.margin = '6px 0 0 18px';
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

    async function yukleGecmis() {
      const gram = document.getElementById('gramFiltre').value;
      const refId = document.getElementById('refSecici').value;
      const mod = document.getElementById('gorunumModu').value;
      const box = document.getElementById('detayKutu');
      box.style.display = 'none';
      box.replaceChildren();

      const r = await fetch(`/kayitlar?gram=${encodeURIComponent(gram)}&ref_id=${encodeURIComponent(refId)}&mod=${encodeURIComponent(mod)}`);
      const rows = await r.json();
      SON_VERI = Array.isArray(rows) ? rows : [];

      const tb = document.getElementById('govde');
      const trList = SON_VERI.map((x, i) => {
        const digerList = Array.isArray(x.digerleri) ? x.digerleri : [];
        const digerOzet = digerList.length > 0
          ? digerList.map(formatDigerOzetItem).join(' | ')
          : (x.onceki_fark ?? '-');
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
        bFiyat.textContent = x.fiyat_tl !== null && x.fiyat_tl !== undefined ? Number(x.fiyat_tl).toFixed(2) : '-';
        tdFiyat.appendChild(bFiyat);

        const tdGramTl = document.createElement('td');
        tdGramTl.textContent = x.gram_tl !== null && x.gram_tl !== undefined ? String(x.gram_tl) : '-';

        const tdDiger = document.createElement('td');
        tdDiger.textContent = digerOzet;

        const tdRef = document.createElement('td');
        tdRef.textContent = x.ref_fark ?? '-';

        const tdTs = document.createElement('td');
        tdTs.textContent = x.ts ?? '-';

        const tdDurum = document.createElement('td');
        tdDurum.textContent = x.durum ?? '-';

        tr.append(tdGram, tdKaynak, tdMarka, tdFiyat, tdGramTl, tdDiger, tdRef, tdTs, tdDurum);
        return tr;
      });
      tb.replaceChildren(...trList);
    }

    async function kontrolEt() {
      const btn = document.getElementById('btnKontrol');
      const durumEl = document.getElementById('durum');
      btn.disabled = true;
      durumEl.textContent = 'Kontrol ediliyor...';
      try {
        const r = await fetch('/kontrol', {method:'POST'});
        const d = await r.json();
        if (!r.ok) {
          durumEl.textContent = d.detail || 'Hata';
          btn.disabled = false;
          return;
        }
        durumEl.textContent = 'Tamamlandı (60 sn kilidi aktif). Detay için satıra tıkla.';
        await yukleGecmis();
        setTimeout(() => { btn.disabled = false; }, 60000);
      } catch (err) {
        durumEl.textContent = 'Ağ hatası: ' + (err && err.message ? err.message : String(err));
        btn.disabled = false;
      }
    }

    yukleGecmis();
    </script></body></html>
    """


@app.get("/kayitlar")
def kayitlar(gram: str = "tumu", ref_id: str = "en_dusuk", mod: str = "ozet"):
    gval = None
    if gram != "tumu":
        try:
            gval = float(gram)
        except ValueError:
            gval = None

    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        if mod == "tum":
            if gval is not None:
                rows = [
                    dict(r)
                    for r in conn.execute(
                        "SELECT id, ts, kaynak_id, ad, marka, gram, fiyat_tl, gram_tl, durum, not_msg "
                        "FROM kayitlar WHERE gram = ? ORDER BY id DESC LIMIT 400",
                        (gval,),
                    ).fetchall()
                ]
            else:
                rows = [
                    dict(r)
                    for r in conn.execute(
                        "SELECT id, ts, kaynak_id, ad, marka, gram, fiyat_tl, gram_tl, durum, not_msg "
                        "FROM kayitlar ORDER BY id DESC LIMIT 400"
                    ).fetchall()
                ]
            for r in rows:
                r["marka"] = _infer_marka(r.get("kaynak_id", ""), r.get("ad", ""), r.get("marka", ""))
                r["digerleri"] = []
                r["ref_fark"] = "-"
            return rows

        where_clause = "WHERE gram = ?" if gval is not None else ""
        params = (gval,) if gval is not None else ()
        sql = f"""
            WITH son_kayitlar AS (
                SELECT
                    id, ts, kaynak_id, ad, marka, gram, fiyat_tl, gram_tl, durum, not_msg,
                    ROW_NUMBER() OVER (
                        PARTITION BY gram, kaynak_id
                        ORDER BY id DESC
                    ) AS rn
                FROM kayitlar
                {where_clause}
            )
            SELECT id, ts, kaynak_id, ad, marka, gram, fiyat_tl, gram_tl, durum, not_msg
            FROM son_kayitlar
            WHERE rn = 1
            ORDER BY gram ASC, id DESC
        """
        rows = [dict(r) for r in conn.execute(sql, params).fetchall()]
        for r in rows:
            r["marka"] = _infer_marka(r.get("kaynak_id", ""), r.get("ad", ""), r.get("marka", ""))

    gruplar = {}
    for r in rows:
        gruplar.setdefault(r["gram"], []).append(r)

    gramlar = sorted(gruplar.keys(), key=lambda x: float(x))
    ozet_rows = []
    for g in gramlar:
        grup = gruplar[g]
        gecerli = [
            v
            for v in grup
            if v["durum"] == "OK"
            and v["fiyat_tl"] is not None
            and not _is_excluded_record(v)
        ]
        if gecerli:
            en_dusuk = min(gecerli, key=lambda x: x["fiyat_tl"])
            if ref_id in ("nadirgold", "harem", "rima", "ahlatci"):
                secili = next(
                    (v for v in gecerli if ref_id in _norm_tr(v["kaynak_id"] or "")),
                    en_dusuk,
                )
            else:
                secili = en_dusuk

            digerleri = []
            for v in sorted(
                grup,
                key=lambda x: (
                    x["durum"] != "OK"
                    or x["fiyat_tl"] is None
                    or _is_excluded_record(x),
                    x["fiyat_tl"] if x["fiyat_tl"] is not None else float("inf"),
                ),
            ):
                if v["kaynak_id"] == secili["kaynak_id"]:
                    continue
                if _is_excluded_record(v):
                    digerleri.append(
                        {
                            "kaynak_id": v["kaynak_id"],
                            "ad": v["ad"],
                            "marka": v["marka"],
                            "fiyat_tl": None,
                            "durum": "HARIC",
                            "not_msg": v["not_msg"],
                            "fark_tl": None,
                        }
                    )
                    continue
                fark_tl = (
                    round(v["fiyat_tl"] - secili["fiyat_tl"], 2)
                    if v["durum"] == "OK" and v["fiyat_tl"] is not None
                    else None
                )
                digerleri.append(
                    {
                        "kaynak_id": v["kaynak_id"],
                        "ad": v["ad"],
                        "marka": v["marka"],
                        "fiyat_tl": v["fiyat_tl"],
                        "durum": v["durum"],
                        "not_msg": v["not_msg"],
                        "fark_tl": fark_tl,
                    }
                )

            ref_fark = (
                "En düşük"
                if secili["kaynak_id"] == en_dusuk["kaynak_id"]
                else f"+{(secili['fiyat_tl'] - en_dusuk['fiyat_tl']):.2f} TL"
            )
            row = dict(secili)
            row["digerleri"] = digerleri
            row["ref_fark"] = ref_fark
            ozet_rows.append(row)
        elif grup:
            row = dict(grup[0])
            row["digerleri"] = [
                {
                    "kaynak_id": v["kaynak_id"],
                    "ad": v["ad"],
                    "marka": v["marka"],
                    "fiyat_tl": None,
                    "durum": "HARIC" if _is_excluded_record(v) else v["durum"],
                    "not_msg": v["not_msg"],
                    "fark_tl": None,
                }
                for v in grup[1:]
            ]
            row["ref_fark"] = "-"
            ozet_rows.append(row)
    return ozet_rows


@app.post("/kontrol")
def kontrol():
    global SON_KONTROL
    cfg = load_config()
    cooldown = cfg.get("ayarlar", {}).get("bekleme_kilidi_sn", 60)
    kalan = int(cooldown - (time.time() - SON_KONTROL))
    if kalan > 0:
        raise HTTPException(status_code=429, detail=f"Bekleme kilidi aktif: {kalan} sn")
    SON_KONTROL = time.time()
    ts = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    sonuclar = []
    with sqlite3.connect(DB_PATH) as conn, _LazyPlaywrightBrowser() as pw_pool:
        for k in cfg.get("kaynaklar", []):
            if not k.get("aktif"):
                continue
            price, reason = check_source(k, browser_provider=pw_pool)
            gram = float(k.get("gram") or 0)
            marka = _infer_marka(k["id"], k["ad"], k.get("marka", ""))
            if price is None or gram <= 0:
                conn.execute(
                    "INSERT INTO kayitlar (ts, kaynak_id, ad, marka, gram, fiyat_tl, gram_tl, durum, not_msg) VALUES (?,?,?,?,?,NULL,NULL,?,?)",
                    (ts, k["id"], k["ad"], marka, gram, "HATA", reason),
                )
                sonuclar.append({"kaynak_id": k["id"], "marka": marka, "durum": "HATA", "not_msg": reason})
            else:
                gram_tl = round(price / gram, 4)
                conn.execute(
                    "INSERT INTO kayitlar (ts, kaynak_id, ad, marka, gram, fiyat_tl, gram_tl, durum, not_msg) VALUES (?,?,?,?,?,?,?,?,?)",
                    (ts, k["id"], k["ad"], marka, gram, price, gram_tl, "OK", reason),
                )
                sonuclar.append({"kaynak_id": k["id"], "marka": marka, "durum": "OK", "fiyat_tl": price})
    return {"durum": "tamam", "kayitlar": sonuclar}


@app.get("/export.xlsx")
def export_xlsx():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["id", "ts", "kaynak_id", "ad", "marka", "gram", "fiyat_tl", "gram_tl", "durum", "not_msg"])
    with sqlite3.connect(DB_PATH) as conn:
        for row in conn.execute(
            "SELECT id, ts, kaynak_id, ad, marka, gram, fiyat_tl, gram_tl, durum, not_msg FROM kayitlar ORDER BY id DESC"
        ):
            r = list(row)
            r[4] = _infer_marka(r[2] or "", r[3] or "", r[4] or "")
            ws.append(r)
    out = BASE_DIR / "gumus_fiyatlar.xlsx"
    wb.save(out)
    return FileResponse(out, filename="gumus_fiyatlar.xlsx")

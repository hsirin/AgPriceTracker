import io
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import warnings
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import openpyxl
import pytest
from fastapi.testclient import TestClient

import app as panel


@pytest.fixture
def temp_env(tmp_path, monkeypatch):
    """Isolate DB_PATH and BASE_DIR per test and reset cooldown."""
    db_path = tmp_path / "fiyatlar.db"
    monkeypatch.setattr(panel, "DB_PATH", db_path)
    monkeypatch.setattr(panel, "BASE_DIR", tmp_path)
    monkeypatch.setattr(panel, "SON_KONTROL", 0.0)
    panel.init_db()
    return db_path, tmp_path


@pytest.fixture
def real_db_env(tmp_path, monkeypatch):
    """Use a copy of fiyatlar.db when present, or seed equivalent rows for clean clones."""
    src_db = Path(__file__).parent / "fiyatlar.db"
    dst_db = tmp_path / "fiyatlar.db"
    monkeypatch.setattr(panel, "DB_PATH", dst_db)
    monkeypatch.setattr(panel, "BASE_DIR", tmp_path)
    monkeypatch.setattr(panel, "SON_KONTROL", 0.0)
    if src_db.exists():
        shutil.copy2(src_db, dst_db)
    else:
        panel.init_db()
        seed_rows = [
            ("2026-12-25 23:26:12", "nadirgold_50g", "NadirGold 50g Gümüş Külçe", 50.0, 5121.5, 102.43, "OK", "OK"),
            ("2026-12-25 23:26:12", "harem_50g", "Harem Altın 50g Gümüş Külçe", 50.0, 6706.71, 134.1342, "OK", "OK (#credit-card-price)"),
            ("2026-12-25 23:26:12", "rima_50g", "Rima Gold 50g NadirGold Gümüş Külçe", 50.0, 4982.81, 99.6562, "OK", "OK (Rima Sigortalı Kargo - K.Kartı)"),
            ("2026-12-25 23:26:12", "harem_100g", "Harem Altın 100g Gümüş Külçe", 100.0, 11046.35, 110.4635, "OK", "OK (#credit-card-price)"),
            ("2026-12-25 23:26:12", "nadirgold_100g", "NadirGold 100g Gümüş Külçe", 100.0, 9332.26, 93.3226, "OK", "OK"),
            ("2026-12-25 23:26:12", "rima_100g", "Rima Gold 100g NadirGold Gümüş Külçe", 100.0, 9206.19, 92.0619, "OK", "OK (Rima Sigortalı Kargo - K.Kartı)"),
            ("2026-12-25 23:26:12", "harem_250g", "Harem Altın 250g Gümüş Külçe", 250.0, 21777.08, 87.1083, "OK", "OK (#credit-card-price)"),
            ("2026-12-25 23:26:12", "nadirgold_250g", "NadirGold 250g Gümüş Külçe", 250.0, 22222.11, 88.8884, "OK", "OK"),
            ("2026-12-25 23:26:12", "rima_250g", "Rima Gold 250g NadirGold Gümüş Külçe", 250.0, 21593.97, 86.3759, "OK", "OK (Rima Sigortalı Kargo - K.Kartı)"),
            ("2026-12-25 23:26:12", "harem_500g", "Harem Altın 500g Gümüş Külçe", 500.0, 42449.53, 84.8991, "OK", "OK (#credit-card-price)"),
            ("2026-12-25 23:26:12", "nadirgold_500g", "NadirGold 500g Gümüş Külçe", 500.0, 42953.96, 85.9079, "OK", "OK"),
            ("2026-12-25 23:26:12", "rima_500g", "Rima Gold 500g NadirGold Gümüş Külçe", 500.0, 41833.29, 83.6666, "OK", "OK (Rima Sigortalı Kargo - K.Kartı)"),
        ]
        with sqlite3.connect(dst_db) as conn:
            conn.executemany(
                "INSERT INTO kayitlar (ts, kaynak_id, ad, gram, fiyat_tl, gram_tl, durum, not_msg) "
                "VALUES (?,?,?,?,?,?,?,?)",
                seed_rows,
            )
    return dst_db, tmp_path


def test_lifespan_initializes_db_without_on_event_deprecation(tmp_path, monkeypatch):
    db_path = tmp_path / "fresh.db"
    monkeypatch.setattr(panel, "DB_PATH", db_path)
    monkeypatch.setattr(panel, "BASE_DIR", tmp_path)

    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        with TestClient(panel.app) as client:
            resp = client.get("/")
            assert resp.status_code == 200

    on_event_warnings = [
        str(w.message)
        for w in caught
        if issubclass(w.category, DeprecationWarning) and "on_event" in str(w.message).lower()
    ]
    assert not on_event_warnings, f"Unexpected on_event deprecation warnings: {on_event_warnings}"

    assert db_path.exists()
    with sqlite3.connect(db_path) as conn:
        tables = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        indexes = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='index'")}
    assert "kayitlar" in tables
    assert "idx_kayitlar_gram_kaynak_id" in indexes


def test_extract_price_harem_credit_card_and_excludes_havale():
    html = """
    <html><body>
      <div class="havale-box">Havale / EFT: 4.500,00 TL</div>
      <div class="credit-card-box">
        <span id="credit-card-price">6.706,71 TL</span>
      </div>
    </body></html>
    """
    kaynak = {
        "id": "harem_50g",
        "ad": "Harem Altın 50g Gümüş Külçe",
        "url": "https://www.e-haremaltin.com/50-gram-gumus-kulce",
        "haric_tut": ["havale", "eft"],
    }
    price, reason = panel.extract_price_from_html(html, kaynak)
    assert price == 6706.71
    assert "credit-card-price" in reason


def test_extract_price_rima_excludes_gel_al_and_havale_and_handles_uppercase_turkish():
    html = """
    <html><body>
      <table>
        <thead>
          <tr><th>Teslimat</th><th>HAVALE / EFT</th><th>KREDİ KARTI</th></tr>
        </thead>
        <tbody>
          <tr><td>MAĞAZADAN TESLİM</td><td>4.100,00 TL</td><td>4.300,00 TL</td></tr>
          <tr><td>GEL-AL NOKTASI</td><td>4.150,00 TL</td><td>4.350,00 TL</td></tr>
          <tr><td>SİGORTALI KARGO</td><td>4.700,00 TL</td><td>4.982,81 TL</td></tr>
        </tbody>
      </table>
    </body></html>
    """
    kaynak = {
        "id": "rima_50g",
        "ad": "Rima Gold 50g NadirGold Gümüş Külçe",
        "url": "https://rimagold.com.tr/urunler/nadirgold-50-gr-gumus-kulce",
        "haric_tut": ["gel-al", "gel al", "mağazadan teslim", "havale", "eft"],
    }
    price, reason = panel.extract_price_from_html(html, kaynak)
    assert price == 4982.81
    assert "Sigortalı Kargo" in reason


def test_extract_price_rima_rejects_only_gel_al():
    html = """
    <html><body>
      <table>
        <tr><td>Mağazadan Teslim - Kredi Kartı</td><td>4.200,00 TL</td></tr>
        <tr><td>Gel-Al - Kredi Kartı Tek Çekim</td><td>4.250,00 TL</td></tr>
      </table>
    </body></html>
    """
    kaynak = {
        "id": "rima_100g",
        "ad": "Rima Gold 100g",
        "url": "https://rimagold.com.tr/urunler/nadirgold-100-gr-gumus-kulce",
        "haric_tut": [],
    }
    price, _ = panel.extract_price_from_html(html, kaynak)
    assert price is None


def test_extract_price_nadirgold_credit_card_vs_havale():
    html = """
    <html><body>
      <div>Havale / EFT Fiyatı: 4.890,00 TL</div>
      <div>Kredi Kartı Tek Çekim: 5.121,50 TL</div>
    </body></html>
    """
    kaynak = {
        "id": "nadirgold_50g",
        "ad": "NadirGold 50g Gümüş Külçe",
        "url": "https://www.nadirgold.com/nadir-gold-50gr-kulce-gumus",
        "haric_tut": ["havale", "eft"],
    }
    price, reason = panel.extract_price_from_html(html, kaynak)
    assert price == 5121.50
    assert reason.startswith("OK")


def test_extract_price_nadirgold_exact_user_snippet_and_two_box_html():
    user_snippet = (
        '<div class="font-tobias text-base mb-1">Tek çekim fiyatı</div>'
        '<div class="mb-4"><div class="font-medium text-base sm:text-lg md:text-xl '
        'flex leading-[30px] sm:leading-7 justify-center">5.121,50 TL</div></div>'
    )
    two_box_html = (
        '<div class="grid grid-cols-2 gap-4 mt-4">'
        '<div class="product-price-box pt-4 pb-6 px-2 lg:px-5 text-center text-blue-4">'
        '<div class="font-tobias text-base mb-1">Havale fiyatı</div>'
        '<div class="mb-4"><div>4.948,31 TL</div></div></div>'
        '<div class="product-price-box pt-4 pb-6 px-2 lg:px-5 text-center text-blue-4">'
        '<div class="font-tobias text-base mb-1">Tek çekim fiyatı</div>'
        '<div class="mb-4"><div class="font-medium text-base sm:text-lg md:text-xl '
        'flex leading-[30px] sm:leading-7 justify-center">'
        '<span class="relative inline-block"><span class="invisible no-js:visible">5.121,50 TL</span>'
        '</span></div></div></div></div>'
    )
    kaynak = {
        "id": "nadirgold_50g",
        "ad": "NadirGold 50g Gümüş Külçe",
        "url": "https://www.nadirgold.com/nadir-gold-50gr-kulce-gumus",
        "haric_tut": ["havale", "eft"],
    }
    p1, r1 = panel.extract_price_from_html(user_snippet, kaynak)
    assert p1 == 5121.50
    assert r1 == "OK (NadirGold Tek çekim fiyatı)"

    p2, r2 = panel.extract_price_from_html(two_box_html, kaynak)
    assert p2 == 5121.50
    assert r2 == "OK (NadirGold Tek çekim fiyatı)"


def test_extract_price_rima_exact_user_snippet_and_excludes_gel_al_or_havale():
    user_snippet = """
    <div class="text-[22px] mt-2 mb-2">
        <span class="mr-5">Satış Fiyatı</span>
        <span class="price">4.982,81₺</span>
    </div>
    """
    kaynak = {
        "id": "rima_50g",
        "ad": "Rima Gold 50g NadirGold Gümüş Külçe",
        "url": "https://rimagold.com.tr/urunler/nadirgold-50-gr-gumus-kulce",
        "haric_tut": ["gel-al", "gel al", "mağazadan teslim", "havale", "eft"],
    }
    price, reason = panel.extract_price_from_html(user_snippet, kaynak)
    assert price == 4982.81
    assert reason == "OK (Rima Satış Fiyatı - .price)"

    gel_al_html = (
        '<div class="text-[22px]"><span>Satış Fiyatı (Gel-Al)</span>'
        '<span class="price">4.100,00₺</span></div>'
    )
    assert panel.extract_price_from_html(gel_al_html, kaynak)[0] is None

    havale_html = (
        '<div class="text-[22px]"><span>Satış Fiyatı Havale/EFT</span>'
        '<span class="price">4.200,00₺</span></div>'
    )
    assert panel.extract_price_from_html(havale_html, kaynak)[0] is None

    parent_blocked_html = (
        '<div class="delivery-card"><div>MAĞAZADAN TESLİM</div>'
        '<div class="text-[22px]"><span>Satış Fiyatı</span>'
        '<span class="price">4.300,00₺</span></div></div>'
    )
    assert panel.extract_price_from_html(parent_blocked_html, kaynak)[0] is None


def test_real_db_default_summary_and_gram_filters(real_db_env):
    with TestClient(panel.app) as client:
        resp = client.get("/kayitlar")
        assert resp.status_code == 200
        rows = resp.json()
        assert [r["gram"] for r in rows] == [50.0, 100.0, 250.0, 500.0]

        for r in rows:
            assert "rima" in r["kaynak_id"]
            assert r["ref_fark"] == "En düşük"
            assert len(r["digerleri"]) == 2
            for d in r["digerleri"]:
                assert d["durum"] == "OK"
                assert d["fiyat_tl"] is not None
                assert d["fark_tl"] == round(d["fiyat_tl"] - r["fiyat_tl"], 2)
                assert d["fark_tl"] > 0

        # Check specific 50g values from real DB snapshot
        r50 = rows[0]
        assert r50["fiyat_tl"] == 4982.81
        diger_map = {d["kaynak_id"]: d for d in r50["digerleri"]}
        assert diger_map["nadirgold_50g"]["fiyat_tl"] == 5121.5
        assert diger_map["nadirgold_50g"]["fark_tl"] == 138.69
        assert diger_map["harem_50g"]["fiyat_tl"] == 6706.71
        assert diger_map["harem_50g"]["fark_tl"] == 1723.9

        for g in (50, 100, 250, 500):
            gr = client.get(f"/kayitlar?gram={g}")
            assert gr.status_code == 200
            grows = gr.json()
            assert len(grows) == 1
            assert grows[0]["gram"] == float(g)
            assert len(grows[0]["digerleri"]) == 2


def test_kayitlar_sql_cte_exceeds_limit_400(temp_env):
    db_path, _ = temp_env
    with sqlite3.connect(db_path) as conn:
        # Row 1: older harem_50g record that would be dropped by LIMIT 400
        conn.execute(
            "INSERT INTO kayitlar (ts, kaynak_id, ad, gram, fiyat_tl, gram_tl, durum, not_msg) "
            "VALUES (?,?,?,?,?,?,?,?)",
            ("2026-12-01 10:00:00", "harem_50g", "Harem 50g", 50.0, 5500.0, 110.0, "OK", "OK (#credit-card-price)"),
        )
        # Insert 450 newer rows for nadirgold_50g and rima_50g
        bulk = []
        for i in range(225):
            bulk.append((f"2026-12-02 10:{i % 60:02d}:00", "nadirgold_50g", "NadirGold 50g", 50.0, 5200.0 + (i == 224) * 10, 104.0, "OK", "OK"))
            bulk.append((f"2026-12-02 10:{i % 60:02d}:00", "rima_50g", "Rima Gold 50g", 50.0, 5000.0 + (i == 224) * 5, 100.0, "OK", "OK (Rima Sigortalı Kargo - K.Kartı)"))
        conn.executemany(
            "INSERT INTO kayitlar (ts, kaynak_id, ad, gram, fiyat_tl, gram_tl, durum, not_msg) "
            "VALUES (?,?,?,?,?,?,?,?)",
            bulk,
        )

    with TestClient(panel.app) as client:
        rows = client.get("/kayitlar?mod=ozet&gram=50").json()
        assert len(rows) == 1
        r50 = rows[0]
        assert r50["kaynak_id"] == "rima_50g"
        assert r50["fiyat_tl"] == 5005.0
        diger_map = {d["kaynak_id"]: d for d in r50["digerleri"]}
        assert "harem_50g" in diger_map, "harem_50g beyond LIMIT 400 window must be present"
        assert diger_map["harem_50g"]["fiyat_tl"] == 5500.0
        assert diger_map["harem_50g"]["fark_tl"] == 495.0
        assert diger_map["nadirgold_50g"]["fiyat_tl"] == 5210.0
        assert diger_map["nadirgold_50g"]["fark_tl"] == 205.0


def test_kayitlar_summary_excludes_havale_and_rima_gel_al_rows(temp_env):
    db_path, _ = temp_env
    with sqlite3.connect(db_path) as conn:
        conn.executemany(
            "INSERT INTO kayitlar (ts, kaynak_id, ad, gram, fiyat_tl, gram_tl, durum, not_msg) "
            "VALUES (?,?,?,?,?,?,?,?)",
            [
                ("2026-12-25 12:00:00", "rima_50g", "Rima Gold 50g Gel-Al", 50.0, 4100.0, 82.0, "OK", "Gel-Al"),
                ("2026-12-25 12:00:00", "harem_50g", "Harem Altın 50g", 50.0, 4200.0, 84.0, "OK", "Havale/EFT fiyatı"),
                ("2026-12-25 12:00:00", "nadirgold_50g", "NadirGold 50g", 50.0, 5121.5, 102.43, "OK", "OK"),
            ],
        )

    with TestClient(panel.app) as client:
        rows = client.get("/kayitlar?mod=ozet&gram=50").json()
        assert len(rows) == 1
        assert rows[0]["kaynak_id"] == "nadirgold_50g"
        assert rows[0]["fiyat_tl"] == 5121.5
        diger_map = {d["kaynak_id"]: d for d in rows[0]["digerleri"]}
        assert diger_map["rima_50g"]["durum"] == "HARIC"
        assert diger_map["rima_50g"]["fiyat_tl"] is None
        assert diger_map["harem_50g"]["durum"] == "HARIC"
        assert diger_map["harem_50g"]["fiyat_tl"] is None


class _FakePage:
    def __init__(self, behavior, events):
        self.behavior = behavior
        self.events = events
        self._closed = behavior.get("closed_initially", False)

    def set_default_timeout(self, t):
        self.events.append(("set_default_timeout", t))

    def set_default_navigation_timeout(self, t):
        self.events.append(("set_default_navigation_timeout", t))

    def is_closed(self):
        return self._closed

    def goto(self, url, wait_until=None, timeout=None):
        self.events.append(("goto", url, wait_until, timeout))
        if self.behavior.get("goto_error"):
            raise RuntimeError(self.behavior["goto_error"])
        if self.behavior.get("close_on_goto"):
            self._closed = True

    def wait_for_function(self, js, timeout=None):
        self.events.append(("wait_for_function", js, timeout))
        if self.behavior.get("wait_error"):
            raise TimeoutError(self.behavior["wait_error"])
        if self.behavior.get("close_on_wait"):
            self._closed = True

    def wait_for_load_state(self, state, timeout=None):
        self.events.append(("wait_for_load_state", state, timeout))
        if self.behavior.get("networkidle_error"):
            raise TimeoutError(self.behavior["networkidle_error"])

    def wait_for_timeout(self, ms):
        self.events.append(("wait_for_timeout", ms))

    def content(self):
        self.events.append(("content",))
        return self.behavior.get("html", "")

    def close(self):
        self.events.append(("page.close",))
        self._closed = True


class _FakeContext:
    def __init__(self, page, events):
        self.page = page
        self.events = events

    def new_page(self):
        self.events.append(("new_page",))
        return self.page

    def close(self):
        self.events.append(("context.close",))


class _FakeBrowser:
    def __init__(self, context, events):
        self.context = context
        self.events = events

    def new_context(self, **kwargs):
        self.events.append(("new_context", kwargs))
        return self.context

    def close(self):
        self.events.append(("browser.close",))


def _make_fake_sync_playwright(attempt_behaviors, log_list):
    idx = {"n": 0}

    def _sync_pw():
        class _CM:
            def __enter__(self):
                i = idx["n"]
                idx["n"] += 1
                events = []
                log_list.append(events)
                beh = attempt_behaviors[i]
                page = _FakePage(beh, events)
                ctx = _FakeContext(page, events)
                browser = _FakeBrowser(ctx, events)
                return SimpleNamespace(
                    chromium=SimpleNamespace(launch=lambda headless=True: browser)
                )

            def __exit__(self, exc_type, exc, tb):
                return False

        return _CM()

    return _sync_pw


def test_playwright_harem_retry_closed_page_and_cleanup():
    logs = []
    behaviors = [
        {"goto_error": "Navigation timeout"},
        {"close_on_goto": True},
        {"html": '<div id="credit-card-price">6.706,71 TL</div>'},
    ]
    fake_sp = _make_fake_sync_playwright(behaviors, logs)
    kaynak = {
        "id": "harem_50g",
        "ad": "Harem Altın 50g",
        "url": "https://www.e-haremaltin.com/50-gram-gumus-kulce",
        "haric_tut": ["havale", "eft"],
    }
    fake_mod = SimpleNamespace(sync_playwright=fake_sp)
    with patch.dict(sys.modules, {"playwright.sync_api": fake_mod}):
        html = panel.fetch_html_playwright(
            kaynak["url"], kaynak=kaynak, max_retries=3, retry_delay_sec=0
        )

    assert "6.706,71 TL" in html
    assert len(logs) == 3
    # Attempt 1: page not closed -> page.close, context.close, browser.close
    assert ("page.close",) in logs[0]
    assert ("context.close",) in logs[0]
    assert ("browser.close",) in logs[0]
    # Attempt 2: page closed during goto -> page.close skipped, context/browser closed
    assert ("page.close",) not in logs[1]
    assert ("context.close",) in logs[1]
    assert ("browser.close",) in logs[1]
    # Attempt 3: Harem waits for #credit-card-price and closes everything
    wait_calls = [e for e in logs[2] if e[0] == "wait_for_function"]
    assert wait_calls and "#credit-card-price" in wait_calls[0][1]
    assert ("page.close",) in logs[2]
    assert ("context.close",) in logs[2]
    assert ("browser.close",) in logs[2]


def test_playwright_rima_retry_uses_sigortali_kargo_wait():
    logs = []
    behaviors = [
        {"html": "<html><body>Yükleniyor...</body></html>", "wait_error": "timeout"},
        {
            "html": (
                "<table><tr><th>Teslimat</th><th>Kredi Kartı</th></tr>"
                "<tr><td>Sigortalı Kargo</td><td>4.982,81 TL</td></tr></table>"
            )
        },
    ]
    fake_sp = _make_fake_sync_playwright(behaviors, logs)
    kaynak = {
        "id": "rima_50g",
        "ad": "Rima Gold 50g",
        "url": "https://rimagold.com.tr/urunler/nadirgold-50-gr-gumus-kulce",
        "haric_tut": ["gel-al", "gel al", "mağazadan teslim", "havale", "eft"],
    }
    fake_mod = SimpleNamespace(sync_playwright=fake_sp)
    with patch.dict(sys.modules, {"playwright.sync_api": fake_mod}):
        html = panel.fetch_html_playwright(
            kaynak["url"], kaynak=kaynak, max_retries=3, retry_delay_sec=0
        )

    assert "4.982,81 TL" in html
    assert len(logs) == 2
    wait_js = [e[1] for e in logs[1] if e[0] == "wait_for_function"][0]
    assert "sigortalı kargo" in wait_js
    assert ".price" in wait_js
    assert "satış fiyatı" in wait_js
    assert "#credit-card-price" not in wait_js
    for attempt_log in logs:
        assert ("page.close",) in attempt_log
        assert ("context.close",) in attempt_log
        assert ("browser.close",) in attempt_log


def test_playwright_raises_after_all_retries_fail():
    logs = []
    behaviors = [
        {"goto_error": "err1"},
        {"goto_error": "err2"},
    ]
    fake_sp = _make_fake_sync_playwright(behaviors, logs)
    fake_mod = SimpleNamespace(sync_playwright=fake_sp)
    with patch.dict(sys.modules, {"playwright.sync_api": fake_mod}):
        with pytest.raises(RuntimeError, match="2 deneme sonunda Playwright başarısız"):
            panel.fetch_html_playwright(
                "https://www.e-haremaltin.com/50-gram-gumus-kulce",
                kaynak={"id": "harem_50g", "url": "https://www.e-haremaltin.com/50-gram-gumus-kulce"},
                max_retries=2,
                retry_delay_sec=0,
            )
    assert len(logs) == 2
    for attempt_log in logs:
        assert ("browser.close",) in attempt_log


def test_frontend_html_filters_no_innerhtml_and_xss_safe_dom():
    with TestClient(panel.app) as client:
        html = client.get("/").text

    for opt in ('value="tumu"', 'value="50"', 'value="100"', 'value="250"', 'value="500"'):
        assert opt in html
    assert 'value="ozet" selected' in html
    assert 'value="en_dusuk" selected' in html
    assert "innerHTML" not in html

    m = re.search(r"<script>(.*)</script>", html, re.S)
    assert m, "Script block not found"
    js_code = m.group(1)

    node_test = r"""
const fs = require('fs');
const vm = require('vm');
const scriptCode = fs.readFileSync(0, 'utf8');

function makeEl(tag) {
  return {
    tagName: tag.toUpperCase(),
    textContent: '',
    title: '',
    value: '',
    style: {},
    disabled: false,
    children: [],
    listeners: {},
    set innerHTML(_) { throw new Error('innerHTML must never be used!'); },
    appendChild(child) { this.children.push(child); return child; },
    append(...items) { this.children.push(...items); },
    replaceChildren(...items) { this.children = [...items]; },
    addEventListener(ev, fn) { this.listeners[ev] = fn; },
    click() { if (this.listeners.click) this.listeners.click(); },
    textTree() {
      if (this.nodeType === 3 || this.children.length === 0) return this.textContent;
      return this.children.map(c => c.textTree ? c.textTree() : String(c)).join('');
    }
  };
}

const elements = {
  gramFiltre: Object.assign(makeEl('select'), { value: 'tumu' }),
  refSecici: Object.assign(makeEl('select'), { value: 'en_dusuk' }),
  gorunumModu: Object.assign(makeEl('select'), { value: 'ozet' }),
  detayKutu: makeEl('div'),
  govde: makeEl('tbody'),
  durum: makeEl('p'),
  btnKontrol: makeEl('button'),
};

const mockData = [{
  gram: 50,
  kaynak_id: 'rima_50g',
  ad: '<img src=x onerror=alert(1)> Rima 50g',
  fiyat_tl: 4982.81,
  gram_tl: 99.6562,
  ref_fark: 'En düşük',
  ts: '2026-12-25 23:26:12',
  durum: 'OK',
  not_msg: 'OK',
  digerleri: [
    {
      kaynak_id: 'nadirgold_50g',
      ad: '<b>Nadir</b>',
      fiyat_tl: 5121.50,
      fark_tl: 138.69,
      durum: 'OK',
      not_msg: '<script>alert(2)</script>'
    },
    {
      kaynak_id: 'harem_50g',
      ad: 'Harem 50g',
      fiyat_tl: 6706.71,
      fark_tl: 1723.90,
      durum: 'OK',
      not_msg: 'OK (#credit-card-price)'
    }
  ]
}];

const ctx = {
  document: {
    getElementById: (id) => elements[id],
    createElement: (tag) => makeEl(tag),
    createTextNode: (txt) => ({ nodeType: 3, textContent: String(txt), textTree() { return this.textContent; } }),
  },
  fetch: async () => ({ ok: true, json: async () => mockData }),
  setTimeout: () => 0,
  encodeURIComponent,
  Number, String, Array, JSON,
};
vm.createContext(ctx);
vm.runInContext(scriptCode, ctx);

(async () => {
  await ctx.yukleGecmis();
  const trs = elements.govde.children;
  if (trs.length !== 1) throw new Error('Expected 1 row');
  const tr = trs[0];
  if (tr.children[1].textContent !== '<img src=x onerror=alert(1)> Rima 50g') {
    throw new Error('ad was not preserved safely via textContent');
  }
  if (!tr.title.includes('NadirGold: 5121.50 TL (+138.69 TL)')) {
    throw new Error('hover title missing NadirGold price/diff: ' + tr.title);
  }
  if (!tr.title.includes('Harem Altın: 6706.71 TL (+1723.90 TL)')) {
    throw new Error('hover title missing Harem price/diff: ' + tr.title);
  }
  tr.click();
  const detailText = elements.detayKutu.textTree();
  if (elements.detayKutu.style.display !== 'block') throw new Error('detayKutu did not open');
  if (!detailText.includes('<img src=x onerror=alert(1)> Rima 50g')) throw new Error('detail missing escaped ad');
  if (!detailText.includes('<script>alert(2)</script>')) throw new Error('detail missing escaped not_msg');
  if (!detailText.includes('5121.50 TL (+138.69 TL)')) throw new Error('detail missing NadirGold diff');
  if (!detailText.includes('6706.71 TL (+1723.90 TL)')) throw new Error('detail missing Harem diff');
  if (ctx.escapeHtml('<a href="x">\'&</a>') !== '&lt;a href=&quot;x&quot;&gt;&#39;&amp;&lt;/a&gt;') {
    throw new Error('escapeHtml mismatch');
  }
  console.log('NODE_DOM_TEST_OK');
})();
"""
    res = subprocess.run(
        ["node", "-e", node_test],
        input=js_code,
        text=True,
        capture_output=True,
        check=True,
    )
    assert "NODE_DOM_TEST_OK" in res.stdout


def test_export_xlsx_and_kontrol_cooldown(real_db_env, monkeypatch):
    db_path, _ = real_db_env
    with sqlite3.connect(db_path) as conn:
        expected_count = conn.execute("SELECT COUNT(*) FROM kayitlar").fetchone()[0]
    monkeypatch.setattr(panel, "KAYNAK_PATH", Path(__file__).parent / "kaynaklar.json")
    with TestClient(panel.app) as client:
        exp = client.get("/export.xlsx")
        assert exp.status_code == 200
        wb = openpyxl.load_workbook(io.BytesIO(exp.content))
        ws = wb.active
        assert ws.max_row == expected_count + 1  # 1 header + DB rows

        with patch.object(panel, "check_source", return_value=(5000.0, "OK")):
            r1 = client.post("/kontrol")
            assert r1.status_code == 200
            r2 = client.post("/kontrol")
            assert r2.status_code == 429
            assert "Bekleme kilidi aktif" in r2.json()["detail"]


def test_cloudflare_block_detection_and_fast_exit():
    cf_html = """
    <html>
      <head><title>Attention Required! | Cloudflare</title></head>
      <body>
        <h1>Sorry, you have been blocked</h1>
        <p>You are unable to access rimagold.com.tr</p>
      </body>
    </html>
    """
    kaynak = {
        "id": "rima_50g",
        "ad": "Rima Gold 50g NadirGold Gümüş Külçe",
        "url": "https://rimagold.com.tr/urunler/nadirgold-50-gr-gumus-kulce",
        "haric_tut": ["gel-al", "havale", "eft"],
    }
    price, reason = panel.extract_price_from_html(cf_html, kaynak)
    assert price is None
    assert reason == "Cloudflare engeli (bulut IP)"

    logs = []
    behaviors = [
        {"html": cf_html},
        {"html": "<html><body>Should not reach attempt 2</body></html>"},
    ]
    fake_sp = _make_fake_sync_playwright(behaviors, logs)
    fake_mod = SimpleNamespace(sync_playwright=fake_sp)
    with patch.dict(sys.modules, {"playwright.sync_api": fake_mod}):
        out_html = panel.fetch_html_playwright(
            kaynak["url"], kaynak=kaynak, max_retries=3, retry_delay_sec=0
        )

    assert "Cloudflare" in out_html
    assert len(logs) == 1, "Playwright must stop after 1 attempt on Cloudflare block"
    assert ("page.close",) in logs[0]
    assert ("context.close",) in logs[0]
    assert ("browser.close",) in logs[0]


def test_build_pages_outputs_and_static_frontend_xss_safe(tmp_path):
    import build_pages

    seeded = [
        {
            "id": 1,
            "ts": "2026-12-26 08:00:00",
            "kaynak_id": "harem_50g",
            "ad": "Harem Altın 50g Gümüş Külçe",
            "gram": 50.0,
            "fiyat_tl": 6706.71,
            "gram_tl": 134.1342,
            "durum": "OK",
            "not_msg": "OK (#credit-card-price)",
        },
        {
            "id": 2,
            "ts": "2026-12-26 08:00:00",
            "kaynak_id": "nadirgold_50g",
            "ad": "<img src=x onerror=alert(1)> NadirGold 50g",
            "gram": 50.0,
            "fiyat_tl": 5121.50,
            "gram_tl": 102.43,
            "durum": "OK",
            "not_msg": "<script>alert(2)</script>",
        },
        {
            "id": 3,
            "ts": "2026-12-26 08:00:00",
            "kaynak_id": "rima_50g",
            "ad": "Rima Gold 50g Gel-Al",
            "gram": 50.0,
            "fiyat_tl": 4100.00,
            "gram_tl": 82.0,
            "durum": "OK",
            "not_msg": "Gel-Al",
        },
    ]

    site_dir = tmp_path / "site"
    payload = build_pages.build_site(
        output_dir=site_dir,
        skip_fetch=True,
        initial_records=seeded,
    )
    assert payload["record_count"] == 3
    assert (site_dir / ".nojekyll").exists()
    assert (site_dir / "index.html").exists()
    assert (site_dir / "data" / "kayitlar.json").exists()
    assert (site_dir / "data" / "export.csv").exists()

    saved_json = json.loads((site_dir / "data" / "kayitlar.json").read_text(encoding="utf-8"))
    assert saved_json["record_count"] == 3
    assert len(saved_json["kayitlar"]) == 3

    csv_text = (site_dir / "data" / "export.csv").read_text(encoding="utf-8-sig")
    assert "kaynak_id" in csv_text
    assert "nadirgold_50g" in csv_text

    html = (site_dir / "index.html").read_text(encoding="utf-8")
    for opt in ('value="tumu"', 'value="10"', 'value="20"', 'value="50"', 'value="100"', 'value="250"', 'value="500"'):
        assert opt in html
    assert 'value="ahlatci"' in html
    assert "<th>Marka</th>" in html
    assert 'value="ozet" selected' in html
    assert 'value="en_dusuk" selected' in html
    assert "innerHTML" not in html

    m = re.search(r"<script>(.*)</script>", html, re.S)
    assert m, "Static script block not found"
    js_code = m.group(1)

    node_test = r"""
const fs = require('fs');
const vm = require('vm');
const scriptCode = fs.readFileSync(0, 'utf8');
const payloadData = JSON.parse(process.env.TEST_PAYLOAD);

function makeEl(tag) {
  return {
    tagName: tag.toUpperCase(),
    textContent: '',
    title: '',
    value: '',
    className: '',
    colSpan: 1,
    style: {},
    children: [],
    listeners: {},
    set innerHTML(_) { throw new Error('innerHTML must never be used!'); },
    appendChild(child) { this.children.push(child); return child; },
    append(...items) { this.children.push(...items); },
    replaceChildren(...items) { this.children = [...items]; },
    addEventListener(ev, fn) { this.listeners[ev] = fn; },
    click() { if (this.listeners.click) this.listeners.click(); },
    textTree() {
      if (this.nodeType === 3 || this.children.length === 0) return this.textContent;
      return this.children.map(c => c.textTree ? c.textTree() : String(c)).join('');
    }
  };
}

const elements = {
  gramFiltre: Object.assign(makeEl('select'), { value: 'tumu' }),
  refSecici: Object.assign(makeEl('select'), { value: 'en_dusuk' }),
  gorunumModu: Object.assign(makeEl('select'), { value: 'ozet' }),
  guncellemeBilgi: makeEl('p'),
  durum: makeEl('p'),
  detayKutu: makeEl('div'),
  govde: makeEl('tbody'),
  btnYenile: makeEl('button'),
  ghTokenInput: makeEl('input'),
  btnTokenKaydet: makeEl('button'),
  btnTokenSil: makeEl('button'),
  tokenDurum: makeEl('span'),
};

const lsStore = new Map();
const fetchCalls = [];
const ctx = {
  document: {
    getElementById: (id) => elements[id],
    createElement: (tag) => makeEl(tag),
    createTextNode: (txt) => ({ nodeType: 3, textContent: String(txt), textTree() { return this.textContent; } }),
  },
  localStorage: {
    getItem: (k) => lsStore.has(k) ? lsStore.get(k) : null,
    setItem: (k, v) => lsStore.set(k, String(v)),
    removeItem: (k) => lsStore.delete(k),
  },
  setInterval: () => 1,
  clearInterval: () => {},
  setTimeout: () => 1,
  clearTimeout: () => {},
  fetch: async (url, opts) => {
    fetchCalls.push({ url: String(url), opts: opts || {} });
    if (String(url).includes('/dispatches')) {
      return { ok: true, status: 204, json: async () => ({}) };
    }
    return { ok: true, status: 200, json: async () => payloadData };
  },
  Date, Intl, Map, Array, Object, Number, String, JSON, Math, Infinity,
};
vm.createContext(ctx);
vm.runInContext(scriptCode, ctx);

(async () => {
  await ctx.yukleVeri(false);
  const trs = elements.govde.children;
  if (trs.length !== 1) throw new Error('Expected 1 summary row for 50g, got ' + trs.length);
  const tr = trs[0];
  if (tr.children[1].textContent !== '<img src=x onerror=alert(1)> NadirGold 50g') {
    throw new Error('Expected NadirGold (Rima Gel-Al excluded), got: ' + tr.children[1].textContent);
  }
  if (!tr.title.includes('Harem Altın: 6706.71 TL (+1585.21 TL)')) {
    throw new Error('Hover title missing Harem price/diff: ' + tr.title);
  }
  if (!tr.title.includes('Rima Gold: HARİÇ')) {
    throw new Error('Hover title missing Rima HARİÇ: ' + tr.title);
  }
  tr.click();
  const detailText = elements.detayKutu.textTree();
  if (elements.detayKutu.style.display !== 'block') throw new Error('detayKutu did not open');
  if (!detailText.includes('<img src=x onerror=alert(1)> NadirGold 50g')) {
    throw new Error('detail missing literal ad');
  }
  if (!detailText.includes('Harem Altın') || !detailText.includes('+1585.21 TL')) {
    throw new Error('detail missing Harem diff: ' + detailText);
  }
  if (!detailText.includes('HARİÇ')) {
    throw new Error('detail missing HARİÇ status: ' + detailText);
  }

  // Test 60s cooldown lock without PAT: first click fetches, immediate second click is blocked
  const beforeNoPat = fetchCalls.length;
  await ctx.veriyiYenile();
  if (!elements.btnYenile.disabled) throw new Error('btnYenile must be disabled during 60s cooldown');
  if (!elements.btnYenile.textContent.includes('sn)')) {
    throw new Error('btnYenile missing countdown text: ' + elements.btnYenile.textContent);
  }
  if (fetchCalls.length !== beforeNoPat + 1) {
    throw new Error('Expected 1 fetch on first click without PAT, got ' + (fetchCalls.length - beforeNoPat));
  }
  await ctx.veriyiYenile();
  if (fetchCalls.length !== beforeNoPat + 1) {
    throw new Error('Second click within 60s cooldown must be blocked');
  }

  // Clear cooldown, save PAT, click Veriyi Yenile -> POST workflow_dispatch
  lsStore.delete('ag_refresh_until');
  elements.ghTokenInput.value = 'test-token';
  ctx.tokenKaydet();
  if (lsStore.get('ag_gh_pat') !== 'test-token') throw new Error('PAT was not saved');
  if (elements.ghTokenInput.value !== '') throw new Error('PAT input was not cleared after save');
  const beforePat = fetchCalls.length;
  await ctx.veriyiYenile();
  if (!elements.btnYenile.disabled) throw new Error('btnYenile must be disabled after PAT dispatch');
  if (fetchCalls.length !== beforePat + 1) throw new Error('Expected 1 dispatch fetch call');
  const call = fetchCalls[fetchCalls.length - 1];
  if (call.url !== 'https://api.github.com/repos/hsirin/AgPriceTracker/actions/workflows/pages.yml/dispatches') {
    throw new Error('Unexpected dispatch URL: ' + call.url);
  }
  if (call.opts.method !== 'POST') throw new Error('Dispatch must be POST');
  if (call.opts.headers.Authorization !== 'Bearer test-token') {
    throw new Error('Missing Bearer token header');
  }
  if (call.opts.body !== '{"ref":"main"}') throw new Error('Unexpected dispatch body: ' + call.opts.body);

  console.log('STATIC_NODE_DOM_TEST_OK');
})();
"""
    env = {**os.environ, "TEST_PAYLOAD": json.dumps(saved_json, ensure_ascii=False)}
    res = subprocess.run(
        ["node", "-e", node_test],
        input=js_code,
        text=True,
        capture_output=True,
        check=True,
        env=env,
    )
    assert "STATIC_NODE_DOM_TEST_OK" in res.stdout


def test_pages_workflow_yaml_structure():
    wf_path = Path(__file__).parent / ".github" / "workflows" / "pages.yml"
    assert wf_path.exists()
    content = wf_path.read_text(encoding="utf-8")

    try:
        import yaml  # type: ignore

        data = yaml.safe_load(content)
        assert isinstance(data, dict)
        triggers = data.get("on") or data.get(True)
        assert "push" in triggers
        assert "workflow_dispatch" in triggers
        assert "schedule" in triggers
        assert data["permissions"]["pages"] == "write"
        assert data["permissions"]["id-token"] == "write"
        assert "build" in data["jobs"]
        assert "deploy" in data["jobs"]
    except ImportError:
        for snippet in (
            "workflow_dispatch:",
            "schedule:",
            'cron: "0 * * * *"',
            "pages: write",
            "id-token: write",
            "python build_pages.py --output site",
            "actions/upload-pages-artifact@v5",
            "actions/deploy-pages@v5",
        ):
            assert snippet in content, f"Missing expected workflow snippet: {snippet}"


def test_rima_sources_use_playwright_in_kaynaklar_json():
    cfg_path = Path(__file__).parent / "kaynaklar.json"
    cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
    rima_sources = [k for k in cfg["kaynaklar"] if "rima" in k["id"].lower()]
    assert len(rima_sources) == 4
    for k in rima_sources:
        assert k["cekme_yontemi"] == "playwright", f"{k['id']} should use playwright"


def test_extract_price_rima_track_add_to_cart_fallback_and_precedence():
    cart_snippet = """
    <form class="inline-block" action="https://rimagold.com.tr/cart/store/652"
          x-data="{
              id: '652',
              quantity: 1,
              submit() {
                  window.trackAddToCart({
                      id: this.id,
                      sku: 'N88-0050-749',
                      name: '50 Gr NadirGold Gümüş Külçe',
                      brand: 'NadirGold',
                      item_category: 'Gümüş',
                      price: 4982.81,
                      quantity: this.quantity
                  });
              }
          }">
    </form>
    """
    kaynak = {
        "id": "rima_50g",
        "ad": "Rima Gold 50g NadirGold Gümüş Külçe",
        "url": "https://rimagold.com.tr/urunler/nadirgold-50-gr-gumus-kulce",
        "haric_tut": ["gel-al", "gel al", "mağazadan teslim", "havale", "eft"],
    }
    price, reason = panel.extract_price_from_html(cart_snippet, kaynak)
    assert price == 4982.81
    assert reason == "OK (Rima trackAddToCart)"

    # Satış Fiyatı + .price must take precedence over trackAddToCart
    both_sales_and_cart = (
        '<div class="text-[22px]"><span>Satış Fiyatı</span>'
        '<span class="price">5.010,25₺</span></div>'
        + cart_snippet
    )
    p_sales, r_sales = panel.extract_price_from_html(both_sales_and_cart, kaynak)
    assert p_sales == 5010.25
    assert r_sales == "OK (Rima Satış Fiyatı - .price)"

    # Sigortalı Kargo table must take precedence over both Satış Fiyatı and trackAddToCart
    all_three = (
        "<table><tr><th>Teslimat</th><th>Kredi Kartı</th></tr>"
        "<tr><td>Sigortalı Kargo</td><td>5.055,00 TL</td></tr></table>"
        + both_sales_and_cart
    )
    p_tbl, r_tbl = panel.extract_price_from_html(all_three, kaynak)
    assert p_tbl == 5055.00
    assert "Sigortalı Kargo" in r_tbl

    # Blocked terms inside trackAddToCart payload must be rejected
    blocked_cart = """
    <script>
      window.trackAddToCart({
        name: '50 Gr Gel-Al Gümüş Külçe',
        price: 4100.00
      });
    </script>
    """
    assert panel.extract_price_from_html(blocked_cart, kaynak)[0] is None


def test_check_source_auto_mode_fast_path_and_playwright_fallbacks():
    kaynak = {
        "id": "rima_50g",
        "ad": "Rima Gold 50g NadirGold Gümüş Külçe",
        "url": "https://rimagold.com.tr/urunler/nadirgold-50-gr-gumus-kulce",
        "cekme_yontemi": "auto",
        "haric_tut": ["gel-al", "gel al", "mağazadan teslim", "havale", "eft"],
    }
    valid_html = (
        "<script>window.trackAddToCart({ name: '50 Gr Gümüş', price: 4982.81 });</script>"
    )
    cf_html = "<html><title>Attention Required! | Cloudflare</title><body>Sorry, you have been blocked</body></html>"

    # 1. HTTP 200 with valid price skips Playwright completely
    fake_resp_ok = SimpleNamespace(status_code=200, text=valid_html)
    with patch.object(panel.requests, "get", return_value=fake_resp_ok), patch.object(
        panel, "fetch_html_playwright"
    ) as mock_pw:
        price, reason = panel.check_source(kaynak)
    assert price == 4982.81
    assert reason == "OK (Rima trackAddToCart)"
    mock_pw.assert_not_called()

    # 2. HTTP 403 Cloudflare falls back to Playwright
    fake_resp_403 = SimpleNamespace(status_code=403, text=cf_html)
    with patch.object(panel.requests, "get", return_value=fake_resp_403), patch.object(
        panel, "fetch_html_playwright", return_value=valid_html
    ) as mock_pw:
        price, reason = panel.check_source(kaynak)
    assert price == 4982.81
    assert reason == "OK (Rima trackAddToCart)"
    mock_pw.assert_called_once()

    # 3. HTTP 200 without parseable price falls back to Playwright
    fake_resp_empty = SimpleNamespace(status_code=200, text="<html><body>Yükleniyor</body></html>")
    with patch.object(panel.requests, "get", return_value=fake_resp_empty), patch.object(
        panel, "fetch_html_playwright", return_value=valid_html
    ) as mock_pw:
        price, reason = panel.check_source(kaynak)
    assert price == 4982.81
    assert reason == "OK (Rima trackAddToCart)"
    mock_pw.assert_called_once()


def test_fetch_html_playwright_reuses_shared_browser_without_closing_it():
    events = []
    page = _FakePage(
        {"html": "<script>window.trackAddToCart({ name: '50 Gr', price: 4982.81 });</script>"},
        events,
    )
    ctx = _FakeContext(page, events)
    shared_browser = _FakeBrowser(ctx, events)
    shared_browser.is_connected = lambda: True

    kaynak = {
        "id": "rima_50g",
        "ad": "Rima Gold 50g",
        "url": "https://rimagold.com.tr/urunler/nadirgold-50-gr-gumus-kulce",
        "haric_tut": ["gel-al", "havale", "eft"],
    }
    html = panel.fetch_html_playwright(
        kaynak["url"],
        kaynak=kaynak,
        max_retries=2,
        retry_delay_sec=0,
        browser=shared_browser,
    )
    assert "4982.81" in html
    assert ("page.close",) in events
    assert ("context.close",) in events
    assert ("browser.close",) not in events, "Shared browser must not be closed by fetch_html_playwright"
    wait_calls = [e[1] for e in events if e[0] == "wait_for_function"]
    assert wait_calls and "trackAddToCart" in wait_calls[0]


def test_ahlatci_sources_in_kaynaklar_json_have_marka_ahlatci():
    cfg_path = Path(__file__).parent / "kaynaklar.json"
    cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
    by_id = {k["id"]: k for k in cfg["kaynaklar"]}

    expected = {
        "ahlatci_10g": (10, "https://www.ahlatcistore.com.tr/urun/ahlatci-10-gram-gumus-kulce"),
        "ahlatci_20g": (20, "https://www.ahlatcistore.com.tr/urun/ahlatci-20-gram-gumus-kulce"),
        "ahlatci_50g": (50, "https://www.ahlatcistore.com.tr/urun/50-gram-kulce-gumus"),
        "ahlatci_100g": (100, "https://www.ahlatcistore.com.tr/urun/100-gram-kulce-gumus"),
    }
    for kid, (gram, url) in expected.items():
        assert kid in by_id, f"Missing {kid}"
        k = by_id[kid]
        assert k["gram"] == gram
        assert k["url"] == url
        assert k["marka"] == "Ahlatcı"
        assert "nadir" not in k["marka"].lower()
        assert k["aktif"] is True


def test_extract_price_ahlatci_grid_and_json_ld_fallback():
    grid_html = """
    <html><body>
      <div class="grid grid-cols-[minmax(0,1fr)_auto_minmax(0,1fr)]">
        <div><p>Tek çekim fiyatı</p></div>
        <div role="separator"><div></div></div>
        <div><p>Havale fiyatı</p><p>(% 3 indirim)</p></div>
        <div><p>1.040,48<!-- --> TL</p></div>
        <div><p>1.009,26<!-- --> TL</p></div>
        <div></div>
        <div><p>Havale indirimi: 31,22 TL</p></div>
      </div>
    </body></html>
    """
    ld_html = """
    <html><head>
      <script type="application/ld+json">
      {"@context":"https://schema.org","@type":"Product","name":"Ahlatcı 20 Gram Gümüş Külçe",
       "brand":{"@type":"Brand","name":"Ahlatcı"},
       "offers":{"@type":"Offer","price":"1881.07","priceCurrency":"TRY"}}
      </script>
    </head><body><div>Ahlatcı 20 Gram Gümüş Külçe</div></body></html>
    """
    kaynak = {
        "id": "ahlatci_10g",
        "ad": "Ahlatcı 10g Gümüş Külçe",
        "marka": "Ahlatcı",
        "url": "https://www.ahlatcistore.com.tr/urun/ahlatci-10-gram-gumus-kulce",
        "haric_tut": ["havale", "eft"],
    }
    p_grid, r_grid = panel.extract_price_from_html(grid_html, kaynak)
    assert p_grid == 1040.48
    assert r_grid == "OK (Ahlatcı Tek çekim fiyatı)"

    p_ld, r_ld = panel.extract_price_from_html(ld_html, kaynak)
    assert p_ld == 1881.07
    assert r_ld == "OK (Ahlatcı JSON-LD)"


def test_check_source_returns_http_404_without_playwright():
    kaynak = {
        "id": "ahlatci_50g",
        "ad": "Ahlatcı 50g Gümüş Külçe",
        "marka": "Ahlatcı",
        "url": "https://www.ahlatcistore.com.tr/urun/ahlatci-50-gram-gumus-kulce",
        "cekme_yontemi": "auto",
        "haric_tut": ["havale", "eft"],
    }
    fake_404 = SimpleNamespace(status_code=404, text="<html><title>404 Not Found</title></html>")
    with patch.object(panel.requests, "get", return_value=fake_404), patch.object(
        panel, "fetch_html_playwright"
    ) as mock_pw:
        price, reason = panel.check_source(kaynak)
    assert price is None
    assert reason == "HTTP 404"
    mock_pw.assert_not_called()


def test_init_db_migrates_legacy_table_and_exports_marka(tmp_path, monkeypatch):
    db_path = tmp_path / "legacy.db"
    monkeypatch.setattr(panel, "DB_PATH", db_path)
    monkeypatch.setattr(panel, "BASE_DIR", tmp_path)
    monkeypatch.setattr(panel, "SON_KONTROL", 0.0)

    # Create legacy table without marka column
    with sqlite3.connect(db_path) as conn:
        conn.execute("""
            CREATE TABLE kayitlar (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ts TEXT, kaynak_id TEXT, ad TEXT, gram REAL,
                fiyat_tl REAL, gram_tl REAL, durum TEXT, not_msg TEXT
            )
        """)
        conn.executemany(
            "INSERT INTO kayitlar (ts, kaynak_id, ad, gram, fiyat_tl, gram_tl, durum, not_msg) "
            "VALUES (?,?,?,?,?,?,?,?)",
            [
                ("2026-12-26 10:00:00", "nadirgold_50g", "NadirGold 50g", 50.0, 5121.5, 102.43, "OK", "OK"),
                ("2026-12-26 10:00:00", "ahlatci_10g", "Ahlatcı 10g", 10.0, 1040.48, 104.048, "OK", "OK (Ahlatcı Tek çekim fiyatı)"),
            ],
        )

    with TestClient(panel.app) as client:
        rows = client.get("/kayitlar?mod=ozet").json()
        by_id = {r["kaynak_id"]: r for r in rows}
        assert by_id["ahlatci_10g"]["marka"] == "Ahlatcı"
        assert by_id["nadirgold_50g"]["marka"] == "Nadir Metal Rafineri"

        # Verify ref_id=ahlatci works
        ahl = client.get("/kayitlar?mod=ozet&gram=10&ref_id=ahlatci").json()
        assert len(ahl) == 1 and ahl[0]["marka"] == "Ahlatcı"

        # Verify XLSX export includes marka column
        exp = client.get("/export.xlsx")
        assert exp.status_code == 200
        wb = openpyxl.load_workbook(io.BytesIO(exp.content))
        ws = wb.active
        headers = [c.value for c in ws[1]]
        assert "marka" in headers
        marka_idx = headers.index("marka")
        kid_idx = headers.index("kaynak_id")
        row_map = {ws.cell(r, kid_idx + 1).value: ws.cell(r, marka_idx + 1).value for r in range(2, ws.max_row + 1)}
        assert row_map["ahlatci_10g"] == "Ahlatcı"
        assert row_map["nadirgold_50g"] == "Nadir Metal Rafineri"


def test_cloudflare_challenge_detection_and_fast_exit():
    kaynak = {
        "id": "rima_50g",
        "ad": "Rima Gold 50g NadirGold Gümüş Külçe",
        "url": "https://rimagold.com.tr/urunler/nadirgold-50-gr-gumus-kulce",
        "haric_tut": ["gel-al", "havale", "eft"],
    }
    expected_msg = "Cloudflare doğrulaması gerekli (yerel/headless=0 dene)"

    samples = [
        "<html><head><title>Just a moment...</title></head><body>Checking</body></html>",
        "<html><body><div id='cf-browser-verification'>Please wait</div></body></html>",
        "<html><body><p>Verify you are human by completing the action below.</p></body></html>",
    ]
    for sample in samples:
        price, reason = panel.extract_price_from_html(sample, kaynak)
        assert price is None
        assert reason == expected_msg

    logs = []
    behaviors = [
        {"html": samples[0]},
        {"html": "<html><body>Should not reach attempt 2</body></html>"},
    ]
    fake_sp = _make_fake_sync_playwright(behaviors, logs)
    fake_mod = SimpleNamespace(sync_playwright=fake_sp)
    with patch.dict(sys.modules, {"playwright.sync_api": fake_mod}):
        out_html = panel.fetch_html_playwright(
            kaynak["url"], kaynak=kaynak, max_retries=3, retry_delay_sec=0
        )

    assert "Just a moment" in out_html
    assert len(logs) == 1
    assert ("page.close",) in logs[0]
    assert ("context.close",) in logs[0]
    assert ("browser.close",) in logs[0]


def test_playwright_headless_env_and_param(monkeypatch):
    seen_headless = []

    def _make_sp():
        def _sync_pw():
            class _CM:
                def __enter__(self):
                    events = []
                    page = _FakePage({"html": "<html><body>ok</body></html>"}, events)
                    ctx = _FakeContext(page, events)
                    browser = _FakeBrowser(ctx, events)

                    def _launch(headless=True):
                        seen_headless.append(headless)
                        return browser

                    return SimpleNamespace(chromium=SimpleNamespace(launch=_launch))

                def __exit__(self, exc_type, exc, tb):
                    return False

            return _CM()

        return _sync_pw

    fake_mod = SimpleNamespace(sync_playwright=_make_sp())
    with patch.dict(sys.modules, {"playwright.sync_api": fake_mod}):
        monkeypatch.delenv("PLAYWRIGHT_HEADLESS", raising=False)
        panel.fetch_html_playwright("https://example.com", max_retries=1, retry_delay_sec=0)

        monkeypatch.setenv("PLAYWRIGHT_HEADLESS", "0")
        panel.fetch_html_playwright("https://example.com", max_retries=1, retry_delay_sec=0)

        monkeypatch.setenv("PLAYWRIGHT_HEADLESS", "1")
        panel.fetch_html_playwright("https://example.com", max_retries=1, retry_delay_sec=0)

        panel.fetch_html_playwright(
            "https://example.com", max_retries=1, retry_delay_sec=0, headless=False
        )

    assert seen_headless == [True, False, True, False]





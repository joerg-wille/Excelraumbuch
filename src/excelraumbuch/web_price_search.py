#!/usr/bin/env python3
"""
web_price_search.py

Webrecherche-Modul für Produktpreise und Artikelnummern.
Durchsucht verschiedene Online-Shops nach dem günstigsten Preis
für Elektro-Produkte (Jung, MDT, Gira, etc.).

Unterstützte Shops:
  - voltus.de (OXID eShop)
  - voltking.de (JTL5)
  - herry-24.de (Shopware)
  - elektro-wandelt.de (OXID eShop)
  - elektroshopwagner.de (JTL)
  - amazon.de
  - idealo.de

Hersteller-Seiten (für Artikelnummern):
  - jung.de
  - mdt.de
"""

import re
import time
import urllib.parse
from dataclasses import dataclass, field

import requests
from bs4 import BeautifulSoup


# ═══════════════════════════════════════════════════════════════════════════════
# Konfiguration
# ═══════════════════════════════════════════════════════════════════════════════
REQUEST_TIMEOUT = 15  # Sekunden
DELAY_BETWEEN_SHOPS = 1.5  # Sekunden Pause zwischen Shop-Anfragen
DELAY_BETWEEN_PRODUCTS = 2.0  # Sekunden Pause zwischen Produkten

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": (
        "text/html,application/xhtml+xml,application/xml;"
        "q=0.9,image/avif,image/webp,*/*;q=0.8"
    ),
    "Accept-Language": "de-DE,de;q=0.9,en-US;q=0.5,en;q=0.3",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection": "keep-alive",
    "Upgrade-Insecure-Requests": "1",
}


@dataclass
class PriceResult:
    """Ergebnis einer Preissuche bei einem Shop."""
    shop_name: str
    price: float | None = None
    url: str = ""
    article_number: str = ""
    error: str = ""


@dataclass
class ProductSearchResult:
    """Gesamtergebnis der Suche für ein Produkt."""
    product_name: str
    article_number: str = ""
    best_price: float | None = None
    best_url: str = ""
    shop_results: list[PriceResult] = field(default_factory=list)


# ═══════════════════════════════════════════════════════════════════════════════
# Hilfsfunktionen
# ═══════════════════════════════════════════════════════════════════════════════
def _extract_search_term(product_name: str) -> str:
    """
    Extrahiert einen geeigneten Suchbegriff aus dem Produktnamen.
    z.B. 'Jung LS1520WW (SCHUKO-Steckdose)' → 'Jung LS1520WW'
    """
    return re.sub(r'\s*\([^)]*\)', '', product_name).strip()


def _extract_article_number(product_name: str) -> str:
    """
    Extrahiert die Artikelnummer aus dem Produktnamen.
    z.B. 'Jung LS1520WW (SCHUKO-Steckdose)' → 'LS1520WW'
         'MDT BE-02001.02 (2-fach Binäreingang)' → 'BE-02001.02'
    """
    clean = re.sub(r'\s*\([^)]*\)', '', product_name).strip()
    for prefix in ["Jung ", "JUNG ", "MDT ", "Gira ", "Seawin ", "Esylux ",
                    "ABB ", "Busch-Jaeger ", "Abalon "]:
        if clean.startswith(prefix):
            return clean[len(prefix):].strip()
    return clean


def _parse_german_price(text: str) -> float | None:
    """
    Parst einen deutschen Preis-String.
    z.B. '12,95 €' → 12.95, '1.234,56' → 1234.56
    """
    if not text:
        return None
    cleaned = re.sub(r'[^\d.,]', '', text.strip())
    if not cleaned:
        return None
    cleaned = cleaned.replace('.', '').replace(',', '.')
    try:
        price = float(cleaned)
        if 0.10 <= price <= 50000:
            return price
    except ValueError:
        pass
    return None


def _find_prices_in_text(text: str) -> list[float]:
    """Findet alle Preise im Text per Regex."""
    matches = re.findall(r'(\d{1,3}(?:\.\d{3})*,\d{2})\s*(?:€|EUR)', text)
    prices = []
    for m in matches:
        p = _parse_german_price(m + " €")
        if p and p >= 0.50:
            prices.append(p)
    return prices


def _safe_request(url: str, session: requests.Session,
                  timeout: int = REQUEST_TIMEOUT) -> requests.Response | None:
    """Führt eine HTTP-Anfrage mit Fehlerbehandlung durch."""
    try:
        resp = session.get(url, timeout=timeout, allow_redirects=True)
        resp.raise_for_status()
        return resp
    except (requests.exceptions.Timeout,
            requests.exceptions.ConnectionError,
            requests.exceptions.HTTPError,
            requests.exceptions.RequestException):
        return None


def _product_name_matches(title_text: str, search_term: str) -> bool:
    """
    Prüft ob der Titel eines Suchergebnisses zum gesuchten Produkt passt.
    Verhindert, dass z.B. 'LS1520WW'-Suche ein 'LS1520WWM' zurückgibt.
    """
    if not title_text or not search_term:
        return True
    art = _extract_article_number(search_term)
    if not art:
        return True
    pattern = re.compile(r'\b' + re.escape(art) + r'\b', re.IGNORECASE)
    return bool(pattern.search(title_text))


# ═══════════════════════════════════════════════════════════════════════════════
# Shop-spezifische Suchfunktionen
# ═══════════════════════════════════════════════════════════════════════════════

def _search_voltus(search_term: str, session: requests.Session) -> PriceResult:
    """
    voltus.de – OXID eShop.

    Suchverhalten: Bei exaktem Treffer leitet Voltus direkt auf die
    Produktdetailseite weiter (Redirect). Dort steht der Preis in
    .c4s-product-price.  Die .productData-Boxen auf der Detailseite
    sind nur Zubehör-Empfehlungen (ohne Preise) – die ignorieren wir.

    Bei mehreren Treffern bleibt man auf der Suchergebnis-Seite.
    Dort hat jede .productData-Box einen .c4s-gross-price mit Preis.
    """
    result = PriceResult(shop_name="voltus.de")
    art = _extract_article_number(search_term)
    query = urllib.parse.quote_plus(art)
    search_url = (f"https://www.voltus.de/index.php?"
                  f"cl=search&searchparam={query}")

    resp = _safe_request(search_url, session)
    if not resp:
        result.error = "Anfrage fehlgeschlagen"
        return result

    soup = BeautifulSoup(resp.text, "lxml")
    final_url = resp.url  # nach eventuellem Redirect

    # ── Fall 1: Redirect auf Produktdetailseite ──────────────────────
    # Voltus leitet bei eindeutigem Treffer direkt zur Detailseite.
    # Erkennbar daran, dass die finale URL NICHT "search" enthält.
    if "cl=search" not in final_url and "searchparam" not in final_url:
        # Artikelnummer in der URL prüfen (z.B. "jung-ls1520ww-...")
        art_lower = art.lower().replace("-", "").replace(".", "")
        url_lower = final_url.lower().replace("-", "")
        if art_lower not in url_lower:
            # Redirect zu einem falschen Produkt → ignorieren
            result.error = "Kein passender Treffer"
            return result

        # Preis auf der Detailseite: .c4s-product-price oder
        # #productPrice oder generisch per Regex
        price_el = (
            soup.select_one(".c4s-product-price") or
            soup.select_one("#productPrice") or
            soup.select_one("[id*='productPrice']")
        )
        if price_el:
            price = _parse_german_price(price_el.get_text())
            if price:
                result.price = price
                result.url = final_url
                return result

        # Fallback: Preis per Regex auf der Detailseite
        prices = _find_prices_in_text(soup.get_text())
        if prices:
            result.price = min(prices)
            result.url = final_url
            return result

        result.error = "Detailseite ohne Preis"
        return result

    # ── Fall 2: Suchergebnis-Liste ───────────────────────────────────
    for box in soup.select(".productData, .productBox")[:10]:
        link_el = box.select_one("a[href]")
        if not link_el:
            continue
        href = link_el.get("href", "")
        title = link_el.get("title", "") or link_el.get_text(strip=True)
        if not _product_name_matches(title, search_term):
            continue

        # Preis in der Suchergebnis-Box
        price_el = (
            box.select_one(".c4s-gross-price") or
            box.select_one(".c4s-product-price") or
            box.select_one("[class*='price']")
        )
        if price_el:
            price = _parse_german_price(price_el.get_text())
            if price:
                result.price = price
                result.url = (href if href.startswith("http")
                              else f"https://www.voltus.de{href}"
                              if href.startswith("/") else search_url)
                return result

        # Preis per Regex in der Box
        prices = _find_prices_in_text(box.get_text())
        if prices:
            result.price = min(prices)
            result.url = (href if href.startswith("http")
                          else f"https://www.voltus.de{href}"
                          if href.startswith("/") else search_url)
            return result

    if result.price is None:
        result.error = "Kein Preis gefunden"
    return result


def _search_voltking(search_term: str, session: requests.Session) -> PriceResult:
    """voltking.de – JTL5 Shop, qs="""
    result = PriceResult(shop_name="voltking.de")
    art = _extract_article_number(search_term)
    query = urllib.parse.quote_plus(art)
    url = f"https://www.voltking.de/search/?qs={query}"

    resp = _safe_request(url, session)
    if not resp:
        result.error = "Anfrage fehlgeschlagen"
        return result

    soup = BeautifulSoup(resp.text, "lxml")

    for box in soup.select(".productbox")[:5]:
        link_el = box.select_one("a[href]")
        if not link_el:
            continue
        href = link_el.get("href", "")
        title = link_el.get("title", "") or link_el.get_text(strip=True)
        if not _product_name_matches(title, search_term):
            continue

        price_area = (box.select_one(".price_wrapper") or
                      box.select_one(".productbox-price") or
                      box.select_one("[class*='price']"))
        if price_area:
            prices = _find_prices_in_text(price_area.get_text())
            if prices:
                result.price = min(prices)
                result.url = (href if href.startswith("http")
                              else f"https://www.voltking.de{href}"
                              if href.startswith("/") else url)
                return result

    if result.price is None:
        result.error = "Kein Preis gefunden"
    return result


def _search_herry24(search_term: str, session: requests.Session) -> PriceResult:
    """herry-24.de – Shopware, s="""
    result = PriceResult(shop_name="herry-24.de")
    art = _extract_article_number(search_term)
    query = urllib.parse.quote_plus(art)
    url = f"https://www.herry-24.de/?s={query}&post_type=product"

    resp = _safe_request(url, session)
    if not resp:
        result.error = "Anfrage fehlgeschlagen"
        return result

    soup = BeautifulSoup(resp.text, "lxml")

    for prod in soup.select(".product-info, .product, li.product")[:10]:
        title_el = (prod.select_one(".product-title a") or
                    prod.select_one("[class*='title'] a") or
                    prod.select_one("a[href]"))
        if not title_el:
            continue
        title = title_el.get_text(strip=True)
        href = title_el.get("href", "")
        if not _product_name_matches(title, search_term):
            continue

        price_el = (prod.select_one(".product-price") or
                    prod.select_one(".price") or
                    prod.select_one("[class*='price']"))
        if price_el:
            price = _parse_german_price(price_el.get_text())
            if price:
                result.price = price
                result.url = href if href.startswith("http") else url
                return result

    if result.price is None:
        result.error = "Kein Preis gefunden"
    return result


def _search_elektro_wandelt(search_term: str,
                             session: requests.Session) -> PriceResult:
    """elektro-wandelt.de – OXID eShop, searchparam="""
    result = PriceResult(shop_name="elektro-wandelt.de")
    art = _extract_article_number(search_term)
    query = urllib.parse.quote_plus(art)
    url = (f"https://www.elektro-wandelt.de/index.php?"
           f"cl=search&searchparam={query}")

    resp = _safe_request(url, session)
    if not resp:
        result.error = "Anfrage fehlgeschlagen"
        return result

    soup = BeautifulSoup(resp.text, "lxml")

    for box in soup.select(".productBox")[:5]:
        link_el = box.select_one("a[href]")
        if not link_el:
            continue
        href = link_el.get("href", "")
        title = link_el.get("title", "") or link_el.get_text(strip=True)
        if not _product_name_matches(title, search_term):
            continue

        # Verkaufspreis (nicht UVP)
        price_el = (
            box.select_one(".ks__toBasketForm__price_lead .price") or
            box.select_one(".ks__toBasketForm__price_wrapper .price") or
            box.select_one("[class*='price'] .price") or
            box.select_one(".price")
        )
        if price_el:
            price = _parse_german_price(price_el.get_text())
            if price:
                result.price = price
                result.url = (
                    f"https://www.elektro-wandelt.de{href}"
                    if href.startswith("/")
                    else href if href.startswith("http") else url
                )
                return result

    if result.price is None:
        result.error = "Kein Preis gefunden"
    return result


def _search_elektroshopwagner(search_term: str,
                               session: requests.Session) -> PriceResult:
    """elektroshopwagner.de – JTL Shop"""
    result = PriceResult(shop_name="elektroshopwagner.de")
    art = _extract_article_number(search_term)
    query = urllib.parse.quote_plus(art)
    url = f"https://www.elektroshopwagner.de/search/?qs={query}"

    resp = _safe_request(url, session)
    if not resp:
        result.error = "Anfrage fehlgeschlagen"
        return result

    soup = BeautifulSoup(resp.text, "lxml")

    for box in soup.select(".productbox, .product-wrapper, .product")[:5]:
        link_el = box.select_one("a[href]")
        if not link_el:
            continue
        href = link_el.get("href", "")
        title = link_el.get("title", "") or link_el.get_text(strip=True)
        if not _product_name_matches(title, search_term):
            continue

        price_area = (box.select_one(".productbox-price") or
                      box.select_one("[class*='price']"))
        if price_area:
            prices = _find_prices_in_text(price_area.get_text())
            if prices:
                result.price = min(prices)
                result.url = (
                    href if href.startswith("http")
                    else f"https://www.elektroshopwagner.de{href}"
                    if href.startswith("/") else url
                )
                return result

    if result.price is None:
        result.error = "Kein Preis gefunden"
    return result


def _search_amazon(search_term: str, session: requests.Session) -> PriceResult:
    """amazon.de – Suche über s?k="""
    result = PriceResult(shop_name="amazon.de")
    query = urllib.parse.quote_plus(search_term)
    url = f"https://www.amazon.de/s?k={query}"

    resp = _safe_request(url, session)
    if not resp:
        result.error = "Anfrage fehlgeschlagen"
        return result

    soup = BeautifulSoup(resp.text, "lxml")
    items = soup.select("[data-component-type='s-search-result']")

    for item in items[:5]:
        title_el = item.select_one("h2 a span")
        if title_el and not _product_name_matches(
            title_el.get_text(), search_term
        ):
            continue

        whole = item.select_one(".a-price-whole")
        frac = item.select_one(".a-price-fraction")
        if whole:
            price_text = whole.get_text().strip().rstrip(".,")
            if frac:
                price_text += "," + frac.get_text().strip()
            price = _parse_german_price(price_text + " €")
            if price:
                result.price = price
                link = item.select_one("a.a-link-normal[href*='/dp/']")
                if link:
                    href = link.get("href", "")
                    dp_match = re.search(r'/dp/[A-Z0-9]+', href)
                    result.url = (
                        f"https://www.amazon.de{dp_match.group()}"
                        if dp_match else url
                    )
                else:
                    result.url = url
                return result

    if result.price is None:
        result.error = "Kein Preis gefunden"
    return result


def _search_idealo(search_term: str, session: requests.Session) -> PriceResult:
    """idealo.de – Preisvergleich"""
    result = PriceResult(shop_name="idealo.de")
    query = urllib.parse.quote_plus(search_term)
    url = (f"https://www.idealo.de/preisvergleich/"
           f"MainSearchProductCategory.html?q={query}")

    resp = _safe_request(url, session)
    if not resp:
        result.error = "Anfrage fehlgeschlagen"
        return result

    soup = BeautifulSoup(resp.text, "lxml")

    items = (soup.select("[class*='sr-resultList__item']") or
             soup.select("[class*='resultList__item']") or
             soup.select("[data-testid*='result']"))

    for item in items[:5]:
        title_el = (item.select_one("[class*='productName']") or
                    item.select_one("[class*='title']") or
                    item.select_one("a[title]"))
        if title_el and not _product_name_matches(
            title_el.get_text(), search_term
        ):
            continue

        price_el = (item.select_one("[class*='price']") or
                    item.select_one("[data-testid*='price']"))
        if price_el:
            price = _parse_german_price(price_el.get_text())
            if price:
                result.price = price
                link = item.select_one("a[href]")
                if link:
                    href = link.get("href", "")
                    result.url = (
                        f"https://www.idealo.de{href}"
                        if href.startswith("/")
                        else href if href.startswith("http") else url
                    )
                else:
                    result.url = url
                return result

    if result.price is None:
        result.error = "Kein Preis gefunden"
    return result


# ═══════════════════════════════════════════════════════════════════════════════
# Hersteller-Seiten (Artikelnummer)
# ═══════════════════════════════════════════════════════════════════════════════

def _find_article_number(product_name: str,
                          session: requests.Session) -> str:
    """
    Versucht die Artikelnummer über Herstellerseiten zu finden.
    Fallback: Nummer aus dem Produktnamen extrahieren.
    """
    clean_name = re.sub(r'\s*\([^)]*\)', '', product_name).strip()
    article = _extract_article_number(product_name)

    try:
        if clean_name.lower().startswith(("jung ", "jung\t")):
            query = urllib.parse.quote_plus(article)
            url = (f"https://www.jung.de/de/online-katalog/suche/"
                   f"?tx_jung_search%5Bquery%5D={query}")
            resp = _safe_request(url, session)
            if resp:
                soup = BeautifulSoup(resp.text, "lxml")
                art_el = (
                    soup.select_one("[class*='article-number']") or
                    soup.select_one("[class*='artikelnummer']")
                )
                if art_el:
                    found = art_el.get_text().strip()
                    if found:
                        return found

        elif clean_name.lower().startswith("mdt "):
            query = urllib.parse.quote_plus(article)
            url = f"https://www.mdt.de/suche.html?q={query}"
            resp = _safe_request(url, session)
            if resp:
                soup = BeautifulSoup(resp.text, "lxml")
                art_el = (
                    soup.select_one("[class*='article']") or
                    soup.select_one("[class*='artnr']")
                )
                if art_el:
                    found = art_el.get_text().strip()
                    if found:
                        return found
    except Exception:
        pass

    return article


# ═══════════════════════════════════════════════════════════════════════════════
# Haupt-Suchfunktion
# ═══════════════════════════════════════════════════════════════════════════════

SHOP_SEARCHERS = [
    _search_voltus,
    _search_voltking,
    _search_herry24,
    _search_elektro_wandelt,
    _search_elektroshopwagner,
    _search_amazon,
    _search_idealo,
]


def search_product_price(product_name: str,
                          session: requests.Session | None = None,
                          verbose: bool = True) -> ProductSearchResult:
    """
    Sucht den günstigsten Preis für ein Produkt über alle konfigurierten Shops.
    """
    if session is None:
        session = requests.Session()
        session.headers.update(HEADERS)

    search_term = _extract_search_term(product_name)
    result = ProductSearchResult(product_name=product_name)

    if verbose:
        print(f"  🔍 Suche: {search_term}")

    # Artikelnummer ermitteln
    result.article_number = _find_article_number(product_name, session)
    if verbose and result.article_number:
        print(f"     📋 Artikelnr.: {result.article_number}")

    time.sleep(DELAY_BETWEEN_SHOPS)

    # Alle Shops durchsuchen
    for searcher in SHOP_SEARCHERS:
        try:
            shop_result = searcher(search_term, session)
            result.shop_results.append(shop_result)
            if shop_result.price is not None and verbose:
                print(f"     ✅ {shop_result.shop_name}: "
                      f"{shop_result.price:.2f} €")
            elif verbose and shop_result.error:
                print(f"     ❌ {shop_result.shop_name}: "
                      f"{shop_result.error}")
        except Exception as e:
            shop_name = searcher.__name__.replace("_search_", "")
            error_result = PriceResult(shop_name=shop_name, error=str(e))
            result.shop_results.append(error_result)
            if verbose:
                print(f"     ⚠️  {shop_name}: Fehler - {e}")

        time.sleep(DELAY_BETWEEN_SHOPS)

    # Günstigsten Preis ermitteln
    valid_results = [r for r in result.shop_results if r.price is not None]
    if valid_results:
        best = min(valid_results, key=lambda r: r.price)
        result.best_price = best.price
        result.best_url = best.url
        if verbose:
            print(f"     💰 Bester Preis: {best.price:.2f} € "
                  f"({best.shop_name})")
    elif verbose:
        print("     ⚠️  Kein Preis gefunden")

    return result


def search_all_products(products: list[tuple[str, int]],
                         verbose: bool = True) -> list[ProductSearchResult]:
    """
    Sucht Preise für eine Liste von Produkten.

    Args:
        products: Liste von (Produktname, Anzahl)-Tupeln
        verbose: Ausgabe von Status-Informationen

    Returns:
        Liste von ProductSearchResult-Objekten
    """
    session = requests.Session()
    session.headers.update(HEADERS)

    results = []
    total = len(products)

    if verbose:
        print(f"\n{'='*60}")
        print(f"🌐 Starte Webrecherche für {total} Produkte...")
        print(f"{'='*60}\n")

    for idx, (name, count) in enumerate(products, 1):
        if verbose:
            print(f"\n[{idx}/{total}] {name} (Anzahl: {count})")

        result = search_product_price(name, session, verbose)
        results.append(result)

        if idx < total:
            time.sleep(DELAY_BETWEEN_PRODUCTS)

    if verbose:
        print(f"\n{'='*60}")
        found = sum(1 for r in results if r.best_price is not None)
        print(f"✅ Webrecherche abgeschlossen: "
              f"{found}/{total} Preise gefunden")
        print(f"{'='*60}\n")

    return results

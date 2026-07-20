"""
Поиск и скачивание фото товара из каталога дистрибьютора Vivat и с
официальных сайтов брендов.

Как определяется бренд: по тексту категории из накладной (в накладных
Vivat строки-разделители брендов называются "KITE канцелярія", "AXENT" и
т.п. - см. parser.py, поле category). Помимо отдельных сайтов KITE и
AXENT используется общий товарный каталог Vivat: в нём есть фото всех
основных брендов поставщика.

Как работает поиск для одного бренда:
1. Угадываем прямую ссылку на фото по шаблону имени файла
   "{внутренний_код}_{артикул}_01.jpg" (подтверждено на реальных товарах
   и mykite.com.ua, и axent.com.ua - видимо, единый шаблон для сайтов
   этого поставщика). Быстро, без похода в поиск.
2. Фолбэк: предиктивный поиск Shopify (/search/suggest.json), затем
   обычная страница поиска (/search?q=...), затем JSON-карточка товара
   (/products/{handle}.json) для получения фото.

Чтобы добавить новый бренд с отдельным сайтом, достаточно добавить запись
в BRAND_SITES ниже. Бренды из VIVAT_BRANDS уже ищутся в общем каталоге.
"""

import re
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import requests

# Бренд определяется по вхождению ключа (в нижнем регистре) в текст
# категории товара из накладной. Порядок важен, если конфликтуют -
# используется первое совпадение.
BRAND_SITES = {
    "kite": "mykite.com.ua",
    "axent": "axent.com.ua",
    "gopack": "gopack.ua",
}

# Публичный каталог cc.vivat.in.ua содержит фотографии всех этих брендов.
# Папка в URL чувствительна к регистру, поэтому храним её отдельно от
# ключевых слов, встречающихся в категории накладной.
VIVAT_IMAGE_BASE_URL = "https://cc.vivat.in.ua/images/200x200/image/LKImages"
VIVAT_BRANDS = {
    "kite": "Kite",
    "axent": "Axent",
    "brunnen": "Brunnen",
    "gopack": "GoPack",
    "koh-i-noor": "Koh-i-noor",
    "koh i noor": "Koh-i-noor",
    "kohinoor": "Koh-i-noor",
    "kum": "Kum",
    "centropen": "Centropen",
    "edding": "Edding",
    "unimax": "Unimax",
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
    )
}
REQUEST_TIMEOUT = 10
DELAY_BETWEEN_REQUESTS = 0.5  # вежливая пауза, чтобы не спамить сайт запросами


@dataclass
class ImageSearchResult:
    found: bool
    image_url: Optional[str] = None
    product_url: Optional[str] = None
    product_title: Optional[str] = None
    error: Optional[str] = None


def detect_brand_site(category: str) -> Optional[str]:
    """По тексту категории ("KITE канцелярія", "AXENT"...) определяем домен сайта бренда."""
    if not category:
        return None
    cat_lower = category.lower()
    for keyword, domain in BRAND_SITES.items():
        if keyword in cat_lower:
            return domain
    return None


def detect_vivat_brand(category: str) -> Optional[str]:
    """Возвращает имя папки бренда в общем каталоге Vivat."""
    if not category:
        return None
    category_lower = category.lower()
    # Сначала длинные ключи: так "koh-i-noor" не зависит от порядка словаря.
    for keyword in sorted(VIVAT_BRANDS, key=len, reverse=True):
        if keyword in category_lower:
            return VIVAT_BRANDS[keyword]
    return None


def _guess_direct_image_url(base_url: str, supplier_code: str, article: str) -> Optional[str]:
    """
    Файлы фото на этих сайтах называются по шаблону
    "{внутренний_код}_{артикул}_01.jpg" (например 75110_HP26-181_01.jpg на
    mykite.com.ua, 76911_8810-27-01-A_01.jpg на axent.com.ua). Раз в
    накладной есть оба этих значения - можно угадать прямую ссылку без
    похода в поиск сайта.
    """
    if not supplier_code or not article:
        return None
    cdn_url = f"{base_url}/cdn/shop/files"
    for suffix in ("01", "1"):
        url = f"{cdn_url}/{supplier_code}_{article}_{suffix}.jpg"
        try:
            resp = requests.head(url, headers=HEADERS, timeout=REQUEST_TIMEOUT, allow_redirects=True)
            if resp.status_code == 200:
                return url
        except requests.RequestException:
            continue
    return None


def _article_variants(article: str) -> list[str]:
    """Артикул в накладной и в имени фото может отличаться только регистром."""
    variants = []
    for value in (article, article.upper(), article.lower()):
        value = str(value).strip()
        if value and value not in variants:
            variants.append(value)
    return variants


def _guess_vivat_catalog_image_url(brand_folder: str, supplier_code: str, article: str) -> Optional[str]:
    """Ищет фото по шаблону открытого каталога Vivat для всех его брендов."""
    if not supplier_code or not article:
        return None
    for article_variant in _article_variants(article):
        for suffix in ("01", "1"):
            url = (
                f"{VIVAT_IMAGE_BASE_URL}/{brand_folder}/"
                f"{supplier_code}_{article_variant}_{suffix}.jpg"
            )
            try:
                response = requests.head(url, headers=HEADERS, timeout=REQUEST_TIMEOUT,
                                         allow_redirects=True)
                if response.status_code == 200:
                    return url
            except requests.RequestException:
                continue
    return None


def _predictive_search(base_url: str, article: str) -> Optional[str]:
    """Пробуем /search/suggest.json - штатный поиск-автодополнение Shopify."""
    try:
        resp = requests.get(
            f"{base_url}/search/suggest.json",
            params={"q": article, "resources[type]": "product", "resources[limit]": 5},
            headers=HEADERS,
            timeout=REQUEST_TIMEOUT,
        )
        if resp.status_code != 200:
            return None
        data = resp.json()
        products = data.get("resources", {}).get("results", {}).get("products", [])
        if not products:
            return None
        article_norm = re.sub(r"[^a-z0-9]", "", article.lower())
        for p in products:
            haystack = re.sub(r"[^a-z0-9]", "", (p.get("title", "") + p.get("url", "")).lower())
            if article_norm and article_norm in haystack:
                return p.get("url")
        return products[0].get("url")
    except (requests.RequestException, ValueError):
        return None


def _html_search_fallback(base_url: str, article: str) -> Optional[str]:
    """Фолбэк: обычная страница поиска, вытаскиваем первую ссылку на товар."""
    try:
        resp = requests.get(
            f"{base_url}/search",
            params={"q": article, "type": "product"},
            headers=HEADERS,
            timeout=REQUEST_TIMEOUT,
        )
        if resp.status_code != 200:
            return None
        matches = re.findall(r'href="(/products/[^"?#]+)"', resp.text)
        return matches[0] if matches else None
    except requests.RequestException:
        return None


def _fetch_product_image_url(base_url: str, product_path: str) -> tuple[Optional[str], Optional[str]]:
    """По ссылке на товар (например /products/xxx) получаем URL первого фото."""
    if not product_path.startswith("http"):
        product_path = base_url + product_path
    json_url = product_path.split("?")[0].rstrip("/") + ".json"
    try:
        resp = requests.get(json_url, headers=HEADERS, timeout=REQUEST_TIMEOUT)
        if resp.status_code != 200:
            return None, None
        product = resp.json().get("product", {})
        images = product.get("images", [])
        if not images:
            return None, product.get("title")
        return images[0].get("src"), product.get("title")
    except (requests.RequestException, ValueError):
        return None, None


def find_product_image(article: str, supplier_code: Optional[str] = None, category: str = "") -> ImageSearchResult:
    """
    Главная функция: по категории определяет бренд/сайт, затем ищет
    товар по артикулу (и, если есть, внутреннему коду поставщика).
    """
    if not article or not article.strip():
        return ImageSearchResult(found=False, error="Пустой артикул")

    vivat_brand = detect_vivat_brand(category)
    domain = detect_brand_site(category)

    # Быстрый путь: открытый каталог Vivat подходит не только Kite/Axent,
    # но и Brunnen, GoPack, KOH-I-NOOR, KUM, Centropen, edding и Unimax.
    if vivat_brand and supplier_code:
        direct_url = _guess_vivat_catalog_image_url(vivat_brand, supplier_code, article)
        if direct_url:
            return ImageSearchResult(found=True, image_url=direct_url)

    if not domain:
        known = ", ".join(sorted(set(VIVAT_BRANDS.values())))
        return ImageSearchResult(
            found=False,
            error=(f"Для категории «{category or '?'}» не найден источник фото. "
                   f"Автоматически поддерживаются: {known}."),
        )
    base_url = f"https://{domain}"

    direct_url = _guess_direct_image_url(base_url, supplier_code, article) if supplier_code else None
    if direct_url:
        return ImageSearchResult(found=True, image_url=direct_url)

    product_path = _predictive_search(base_url, article)
    if not product_path:
        time.sleep(DELAY_BETWEEN_REQUESTS)
        product_path = _html_search_fallback(base_url, article)

    if not product_path:
        return ImageSearchResult(found=False, error=f"Товар не найден на {domain}")

    time.sleep(DELAY_BETWEEN_REQUESTS)
    image_url, title = _fetch_product_image_url(base_url, product_path)
    if not image_url:
        return ImageSearchResult(
            found=False, product_url=base_url + product_path,
            error="Товар найден, но без фото",
        )

    return ImageSearchResult(
        found=True,
        image_url=image_url,
        product_url=base_url + product_path if not product_path.startswith("http") else product_path,
        product_title=title,
    )


def download_image(image_url: str, save_path: str) -> bool:
    """Скачивает картинку по URL и сохраняет по указанному пути."""
    try:
        resp = requests.get(image_url, headers=HEADERS, timeout=REQUEST_TIMEOUT)
        if resp.status_code != 200:
            return False
        Path(save_path).parent.mkdir(parents=True, exist_ok=True)
        with open(save_path, "wb") as f:
            f.write(resp.content)
        return True
    except requests.RequestException:
        return False


def find_and_download(
    article: str, save_path: str, supplier_code: Optional[str] = None, category: str = "",
) -> ImageSearchResult:
    """Удобная обёртка: ищет и сразу сохраняет картинку по артикулу."""
    result = find_product_image(article, supplier_code=supplier_code, category=category)
    if result.found and result.image_url:
        ok = download_image(result.image_url, save_path)
        if not ok:
            result.found = False
            result.error = "Нашли фото, но не удалось скачать"
    return result

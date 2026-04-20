import sys
import time
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

# CONFIG

QUERY = "пальто из натуральной шерсти"
DEST  = "-1257786" # Moscow delivery region
MAX_SEARCH_PAGES = 100

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "*/*",
    "Accept-Language": "ru-RU,ru;q=0.9",
}

FILTER_MIN_RATING = 4.5
FILTER_MAX_PRICE  = 10_000
FILTER_COUNTRY    = "россия"

# WB CDN HELPERS

_BASKET_LIMITS = [
    (143, "01"), (287, "02"), (431, "03"), (719, "04"), (1007, "05"),
    (1061, "06"), (1115, "07"), (1169, "08"), (1313, "09"), (1601, "10"),
    (1655, "11"), (1919, "12"), (2045, "13"), (2189, "14"), (2405, "15"),
    (2621, "16"), (2837, "17"), (3053, "18"), (3269, "19"), (3485, "20"),
    (3701, "21"), (3917, "22"), (4133, "23"), (4349, "24"), (4565, "25"),
]


def _basket(vol: int) -> str:
    for limit, num in _BASKET_LIMITS:
        if vol <= limit:
            return num
    return "26"


def _cdn_base(article: int) -> str:
    vol    = article // 100_000
    part   = article // 1_000
    basket = _basket(vol)
    return f"https://basket-{basket}.wbbasket.ru/vol{vol}/part{part}/{article}"


def build_image_urls(article: int, count: int) -> list[str]:
    base = _cdn_base(article) + "/images/c516x688"
    return [f"{base}/{i}.jpg" for i in range(1, count + 1)]


def card_json_url(article: int) -> str:
    return _cdn_base(article) + "/info/ru/card.json"


# API CALLS

def search_articles(query: str) -> list[int]:
    articles: list[int] = []
    for page in range(1, MAX_SEARCH_PAGES):
        try:
            r = requests.get(
                "https://search.wb.ru/exactmatch/ru/common/v4/search",
                headers=HEADERS,
                params={
                    "query":     query,
                    "resultset": "catalog",
                    "limit":     100,
                    "sort":      "popular",
                    "page":      page,
                    "appType":   1,
                    "curr":      "rub",
                    "dest":      DEST,
                },
                timeout=20,
            )
            r.raise_for_status()
            products = r.json().get("data", {}).get("products", [])
        except Exception as exc:
            print(f"  [search] page {page} — error: {exc}")
            break

        if not products:
            print(f"  [search] page {page} — no more results")
            break

        ids = [int(p["id"]) for p in products]
        articles.extend(ids)
        print(f"  [search] page {page}: +{len(ids)}  total={len(articles)}")
        time.sleep(0.4)

    return articles

def fetch_details(article_ids: list[int]) -> dict[int, dict]:
    result: dict[int, dict] = {}
    total_batches = (len(article_ids) + 99) // 100
    for batch_no, i in enumerate(range(0, len(article_ids), 100), start=1):
        batch = article_ids[i : i + 100]
        try:
            r = requests.get(
                "https://card.wb.ru/cards/v2/detail",
                headers=HEADERS,
                params={
                    "appType": 1,
                    "curr":    "rub",
                    "dest":    DEST,
                    "nm":      ";".join(map(str, batch)),
                },
                timeout=20,
            )
            r.raise_for_status()
            for p in r.json().get("data", {}).get("products", []):
                result[int(p["id"])] = p
            print(f"  [details] batch {batch_no}/{total_batches}: +{len(result)} total")
        except Exception as exc:
            print(f"  [details] batch {batch_no} — error: {exc}")
        time.sleep(0.4)

    return result

def fetch_card(article: int) -> dict:
    try:
        r = requests.get(card_json_url(article), headers=HEADERS, timeout=12)
        if r.status_code == 200:
            return r.json()
    except Exception:
        pass
    return {}


# DATA EXTRACTION

def _extract_characteristics(card: dict) -> dict[str, str]:
    chars: dict[str, str] = {}

    for group in card.get("grouped_options", []):
        group_name = group.get("group_name", "").strip()
        for opt in group.get("options", []):
            key = f"{group_name} / {opt['name']}" if group_name else opt["name"]
            chars[key] = str(opt.get("value", ""))

    if not chars:
        for opt in card.get("options", []):
            chars[opt["name"]] = str(opt.get("value", ""))

    return chars


def parse_product(article: int, detail: dict, card: dict) -> dict:
    price_raw = detail.get("salePriceU") or detail.get("priceU") or 0
    price = price_raw / 100

    sizes_data = detail.get("sizes", [])
    size_names = [
        (s.get("origName") or s.get("name", "")).strip()
        for s in sizes_data
    ]
    size_names = [s for s in size_names if s and s not in ("-", "0")]
    total_stock = sum(
        st.get("qty", 0)
        for s in sizes_data
        for st in s.get("stocks", [])
    )

    supplier_id   = detail.get("supplierId", "")
    supplier_info = detail.get("supplierInfo") or {}
    seller_name   = (
        supplier_info.get("name")
        or detail.get("supplier")
        or detail.get("brand")
        or ""
    )
    seller_url = (
        f"https://www.wildberries.ru/seller/{supplier_id}"
        if supplier_id else ""
    )

    rating    = detail.get("reviewRating") or detail.get("rating") or 0
    feedbacks = detail.get("feedbacks", 0)

    description = card.get("description", "")
    chars       = _extract_characteristics(card)

    country = ""
    for key, val in chars.items():
        if "страна" in key.lower():
            country = val
            break

    photo_count = card.get("media", {}).get("photo_count") or 5
    photo_count = min(int(photo_count), 15)
    images = ", ".join(build_image_urls(article, photo_count))

    return {
        "url":             f"https://www.wildberries.ru/catalog/{article}/detail.aspx",
        "article":         article,
        "name":            detail.get("name", ""),
        "price":           price,
        "description":     description,
        "images":          images,
        "characteristics": chars,
        "seller_name":     seller_name,
        "seller_url":      seller_url,
        "sizes":           ", ".join(size_names),
        "stock":           total_stock,
        "rating":          rating,
        "reviews":         feedbacks,
        "country":         country,
    }


# XLSX WRITING

COLUMNS = [
    ("Ссылка на товар",     "url",             40),
    ("Артикул",             "article",         14),
    ("Название",            "name",            35),
    ("Цена, ₽",             "price",           12),
    ("Описание",            "description",     55),
    ("Изображения",         "images",          70),
    ("Характеристики",      "characteristics", 55),
    ("Продавец",            "seller_name",     28),
    ("Ссылка на продавца",  "seller_url",      42),
    ("Размеры",             "sizes",           22),
    ("Остатки",             "stock",           10),
    ("Рейтинг",             "rating",          10),
    ("Кол-во отзывов",      "reviews",         14),
]

_HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
_HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
_WRAP_TOP    = Alignment(wrap_text=True, vertical="top")


def write_xlsx(products: list[dict], path: str, sheet_title: str = "Каталог") -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title

    for col, (header, _, width) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(col)].width = width

    ws.row_dimensions[1].height = 30

    for row, product in enumerate(products, start=2):
        for col, (_, key, _) in enumerate(COLUMNS, start=1):
            val = product.get(key, "")
            if isinstance(val, dict):                          # characteristics
                val = "\n".join(f"{k}: {v}" for k, v in val.items())
            elif isinstance(val, float):
                val = round(val, 2)
            ws.cell(row=row, column=col, value=val).alignment = _WRAP_TOP

    ws.freeze_panes = "A2"
    wb.save(path)
    print(f"  → saved: {path}  ({len(products)} rows)")


# MAIN

def main() -> None:
    # search
    print(f"\n[1/3] Searching: {QUERY!r}")
    article_ids = search_articles(QUERY)
    if not article_ids:
        print("No products found. Exiting.")
        sys.exit(1)
    print(f"      Found {len(article_ids)} article IDs")

    # batch-fetch product details
    print(f"\n[2/3] Fetching product details...")
    detail_map = fetch_details(article_ids)

    # fetch card.json per product (description + characteristics)
    print(f"\n[3/3] Fetching card.json for each product (description + characteristics)...")
    products: list[dict] = []
    total = len(article_ids)
    for i, article in enumerate(article_ids, start=1):
        detail = detail_map.get(article)
        if not detail:
            continue
        card = fetch_card(article)
        products.append(parse_product(article, detail, card))
        if i % 50 == 0 or i == total:
            print(f"  processed {i}/{total}")
        time.sleep(0.15)

    # write full catalog
    print(f"\nTotal products collected: {len(products)}")
    print("Writing catalog_all.xlsx ...")
    write_xlsx(products, "catalog_all.xlsx", "Все товары")

    # filtered catalog
    filtered = [
        p for p in products
        if float(p["rating"] or 0) >= FILTER_MIN_RATING
        and float(p["price"]  or 0) <= FILTER_MAX_PRICE
        and float(p["price"]  or 0) > 0
        and FILTER_COUNTRY in (p["country"] or "").lower()
    ]
    print(f"Filtered (rating≥{FILTER_MIN_RATING}, price≤{FILTER_MAX_PRICE}₽, страна=Россия): {len(filtered)} products")
    print("Writing catalog_filtered.xlsx ...")
    write_xlsx(filtered, "catalog_filtered.xlsx", "Выборка")

    print("\nDone.")


if __name__ == "__main__":
    main()

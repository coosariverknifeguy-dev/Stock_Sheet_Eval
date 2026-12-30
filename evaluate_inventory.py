import os
import re
import json
import time
import urllib.parse
import requests
import openpyxl
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill, Alignment

INPUT_FILE = "Stock_sheet.xlsx"
OUTPUT_FILE = "Stock_sheet_Evaluated.xlsx"
SHEET_NAME = "Inventory"

AUTHORIZED_DEALERS = {
    "deadwoodknives.com": "Deadwood Knives",
    "casexx.com": "Shepherd Hills Cutlery",
    "knifeworks.com": "KnifeWorks",
    "knifecenter.com": "KnifeCenter",
    "smkw.com": "Smoky Mountain Knife Works",
    "atlanticknife.com": "Atlantic Knife",
    "dlttrading.com": "DLT Trading",
    "agrussell.com": "A.G. Russell Knives",
    "knivesplus.com": "Knives Plus",
    "bladehq.com": "Blade HQ",
    "knifecountryusa.com": "Knife Country USA",
    "perryknifeworks.com": "Perry Knife Works",
    "tennesseecutlery.com": "Tennessee Cutlery",
    "eaglevalleycutlery.com": "Eagle Valley Cutlery",
    "wildhorsecustom.com": "Wild Horse Custom",
    "cherrycutlery.com": "Cherry Cutlery",
    "caseknives.com": "Case Knives Direct",
    "walmart.com": "Walmart",
    "amazon.com": "Amazon",
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}

OOS_PHRASES = [
    "out of stock",
    "sold out",
    "currently unavailable",
    "no longer available",
    "discontinued",
    "notify me when available",
    "notify when available",
    "backordered",
    "item is not available",
]

IN_STOCK_BUTTONS = [
    "add to cart",
    "add to bag",
    "buy now",
    "add to basket",
]


def get_domain(url: str) -> str:
    netloc = urllib.parse.urlparse(url).netloc.lower()
    return netloc[4:] if netloc.startswith("www.") else netloc


def search_duckduckgo(query: str, max_results: int = 8) -> list:
    url = "https://duckduckgo.com"
    try:
        resp = requests.post(url, data={"q": query}, headers=HEADERS, timeout=15)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        links = []
        for a in soup.select("a.result__a"):
            href = a.get("href", "")
            if "uddg=" in href:
                parsed = urllib.parse.parse_qs(urllib.parse.urlparse(href).query)
                real_url = parsed.get("uddg", [None])[0]
                if real_url:
                    links.append(real_url)
            elif href.startswith("http"):
                links.append(href)
            if len(links) >= max_results:
                break
        return links
    except Exception:
        return []


def parse_json_ld(soup: BeautifulSoup):
    price = None
    in_stock = None

    for script in soup.find_all("script", type="application/ld+json"):
        raw = script.string or ""
        if not raw.strip():
            continue
        try:
            data = json.loads(raw)
        except Exception:
            continue

        items = data if isinstance(data, list) else [data]
        for obj in items:
            if not isinstance(obj, dict):
                continue
            graph = obj.get("@graph", [obj])
            for node in graph:
                if not isinstance(node, dict):
                    continue
                if node.get("@type") in ("Product", ["Product"]):
                    offers = node.get("offers", {})
                    if isinstance(offers, list):
                        offers = offers[0] if offers else {}
                    if isinstance(offers, dict):
                        raw_price = offers.get("price") or offers.get("lowPrice")
                        if raw_price is not None:
                            try:
                                val = float(str(raw_price).replace("$", "").replace(",", ""))
                                if 5.0 <= val <= 1500.0:
                                    price = val
                            except ValueError:
                                pass
                        avail = str(offers.get("availability", "")).lower()
                        if "instock" in avail:
                            in_stock = True
                        elif any(k in avail for k in ("outofstock", "discontinued", "soldout", "backorder")):
                            in_stock = False
    return price, in_stock


def verify_product_page(url: str):
    try:
        resp = requests.get(url, headers=HEADERS, timeout=15)
        if resp.status_code != 200:
            return None
        soup = BeautifulSoup(resp.text, "html.parser")

        ld_price, ld_in_stock = parse_json_ld(soup)

        for tag in soup(["script", "style", "nav", "footer", "header"]):
            tag.decompose()
        body_text = " ".join(soup.get_text(" ").split()).lower()

        buttons_text = " ".join(
            (el.get_text(" ") + " " + str(el.get("value", ""))).lower()
            for el in soup.find_all(["button", "input", "a"])
        )
        has_buy_button = any(btn in buttons_text for btn in IN_STOCK_BUTTONS)

        primary_snippet = body_text[:4500]
        has_oos_phrase = any(phrase in primary_snippet for phrase in OOS_PHRASES)

        if ld_in_stock is False:
            is_in_stock = False
        elif has_oos_phrase and not has_buy_button:
            is_in_stock = False
        elif ld_in_stock is True and not has_oos_phrase:
            is_in_stock = True
        elif has_buy_button and not has_oos_phrase:
            is_in_stock = True
        else:
            is_in_stock = False

        price = ld_price
        if price is None:
            meta_price = soup.find("meta", property="product:price:amount") or soup.find(
                "meta", property="og:price:amount"
            )
            if meta_price and meta_price.get("content"):
                try:
                    val = float(meta_price["content"].replace("$", "").replace(",", ""))
                    if 5.0 <= val <= 1500.0:
                        price = val
                except ValueError:
                    pass

        if price is None:
            matches = re.findall(r"\$\s*(\d{1,4}\.\d{2})", primary_snippet)
            valid_prices = [float(m) for m in matches if 8.0 <= float(m) <= 1200.0]
            if valid_prices:
                price = valid_prices[0]

        if price is None:
            return None

        return {"price": price, "in_stock": is_in_stock, "url": url}
    except Exception:
        return None


def check_ebay_buy_it_now(query: str):
    encoded = urllib.parse.quote_plus(query)
    url = f"https://ebay.com{encoded}&LH_BIN=1&_sop=15&LH_ItemCondition=1000"
    try:
        resp = requests.get(url, headers=HEADERS, timeout=15)
        if resp.status_code != 200:
            return None
        soup = BeautifulSoup(resp.text, "html.parser")
        for item in soup.select("li.s-item"):
            title_el = item.select_one(".s-item__title")
            price_el = item.select_one(".s-item__price")
            link_el = item.select_one("a.s-item__link")
            if not (title_el and price_el and link_el):
                continue
            title = title_el.get_text(strip=True)
            if "shop on ebay" in title.lower():
                continue
            price_txt = price_el.get_text(strip=True)
            if "to" in price_txt.lower():
                continue
            m = re.search(r"\$([\d,]+\.\d{2})", price_txt)
            if m:
                val = float(m.group(1).replace(",", ""))
                if 8.0 <= val <= 1200.0:
                    return {"price": val, "url": link_el["href"].split("?")[0]}
        return None
    except Exception:
        return None


def build_query(row_vals: dict) -> str:
    parts = [
        str(row_vals.get("Maker") or "").strip(),
        str(row_vals.get("Color") or "").strip(),
        str(row_vals.get("Detail 1") or "").strip(),
        str(row_vals.get("Pattern") or "").strip(),
        str(row_vals.get("Detail 2") or "").strip(),
    ]
    cleaned = [p for p in parts if p and p.lower() != "none"]
    return " ".join(cleaned)


def evaluate_workbook():
    if not os.path.exists(INPUT_FILE):
        raise FileNotFoundError(f"Could not find {INPUT_FILE} in repository root.")

    wb = openpyxl.load_workbook(INPUT_FILE)
    if SHEET_NAME not in wb.sheetnames:
        raise ValueError(f"Sheet '{SHEET_NAME}' not found in {INPUT_FILE}.")

    ws = wb[SHEET_NAME]

    header_map = {}
    for col_idx in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col_idx).value
        if val:
            header_map[str(val).strip()] = col_idx

    start_col = ws.max_column + 1
    new_headers = [
        "Min. In-Stock Retail ($)",
        "Lowest In-Stock Retailer",
        "Retail Stock Status",
        "Secondary Market Floor ($)",
        "Est. eBay Net Profit ($)",
        "Est. Whatnot Net Profit ($)",
        "Profit Opportunity",
        "Verified Listing URL",
    ]

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for offset, title in enumerate(new_headers):
        cell = ws.cell(row=1, column=start_col + offset, value=title)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    status_col = header_map.get("Status")
    cost_col = header_map.get("Purchase Price")
    cost_col_letter = openpyxl.utils.get_column_letter(cost_col) if cost_col else "M"

    ret_price_letter = openpyxl.utils.get_column_letter(start_col)
    sec_price_letter = openpyxl.utils.get_column_letter(start_col + 3)

    for r in range(2, ws.max_row + 1):
        status_val = str(ws.cell(row=r, column=status_col).value or "").strip().lower() if status_col else ""
        if status_val not in ("in stock", "listed"):
            continue
row_data = {name: ws.cell(row=r, column=idx).value for name, idx in header_map.items()}
query = build_query(row_data)
if not query:
continue
print(f"[Row {r}] Searching: {query}")
candidate_urls = search_duckduckgo(f"{query} pocket knife", max_results=10)
in_stock_offers = []
saw_any_retail_page = False
for link in candidate_urls:
domain = get_domain(link)
dealer_name = next(
(name for d, name in AUTHORIZED_DEALERS.items() if domain == d or domain.endswith("." + d)),
None,
)
if not dealer_name:
continue
saw_any_retail_page = True
result = verify_product_page(link)
if result and result["in_stock"]:
in_stock_offers.append(
{
"dealer": dealer_name,
"price": result["price"],
"url": result["url"],
}
)
time.sleep(0.8)
in_stock_offers.sort(key=lambda x: x["price"])
ebay_floor = check_ebay_buy_it_now(query)
time.sleep(0.8)
c_min_ret = ws.cell(row=r, column=start_col)
c_dealer = ws.cell(row=r, column=start_col + 1)
c_status = ws.cell(row=r, column=start_col + 2)
c_sec = ws.cell(row=r, column=start_col + 3)
c_ebay_prof = ws.cell(row=r, column=start_col + 4)
c_wn_prof = ws.cell(row=r, column=start_col + 5)
c_opp = ws.cell(row=r, column=start_col + 6)
c_url = ws.cell(row=r, column=start_col + 7)
if in_stock_offers:
best = in_stock_offers[0]
c_min_ret.value = best["price"]
c_min_ret.number_format = "$#,##0.00"
c_dealer.value = best["dealer"]
c_status.value = f"In Stock ({len(in_stock_offers)} dealer{'s' if len(in_stock_offers) > 1 else ''})"
best_url = best["url"]
else:
c_min_ret.value = None
c_dealer.value = "None (Sold Out)"
c_status.value = "Discontinued / OOS at Retailers" if saw_any_retail_page else "Not Found at Retailers"
best_url = ebay_floor["url"] if ebay_floor else ""
if ebay_floor:
c_sec.value = ebay_floor["price"]
c_sec.number_format = "$#,##0.00"
target_expr = f"IF(ISNUMBER({ret_price_letter}{r}),{ret_price_letter}{r},{sec_price_letter}{r})"
c_ebay_prof.value = (
f'=IF(OR(ISNUMBER({ret_price_letter}{r}),ISNUMBER({sec_price_letter}{r})),'
f'ROUND(({target_expr}*(1-0.1325))-0.30-4.85-{cost_col_letter}{r},2),"")'
)
c_ebay_prof.number_format = "$#,##0.00"
c_wn_prof.value = (
f'=IF(OR(ISNUMBER({ret_price_letter}{r}),ISNUMBER({sec_price_letter}{r})),'
f'ROUND(({target_expr}*(1-0.109))-0.30-{cost_col_letter}{r},2),"")'
)
c_wn_prof.number_format = "$#,##0.00"
wn_col_letter = openpyxl.utils.get_column_letter(start_col + 5)
c_opp.value = (
f'=IF({cost_col_letter}{r}=0,"100% Margin (Free/Bonus)",'
f'IF(ISNUMBER({wn_col_letter}{r}),'
f'IF({wn_col_letter}{r}/{cost_col_letter}{r}>=0.25,"HIGH PROFIT (>=25% ROI)",'
f'IF({wn_col_letter}{r}>0,"PROFITABLE (<25% ROI)","LOW / HOLD FOR SCARCITY")),'
f'"CHECK SCARCITY VALUE"))'
)
if best_url:
c_url.value = best_url
c_url.hyperlink = best_url
c_url.font = Font(color="0563C1", underline="single")
wb.save(OUTPUT_FILE)
print(f"Saved evaluated workbook to {OUTPUT_FILE}")
if name == "main":
evaluate_workbook()

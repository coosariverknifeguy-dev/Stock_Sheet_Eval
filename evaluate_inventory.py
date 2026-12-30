import os, re, json, time, urllib.parse, requests, openpyxl
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill, Alignment

INPUT_FILE = "Stock_sheet.xlsx"
OUTPUT_FILE = "Stock_sheet_Evaluated.xlsx"
SHEET_NAME = "Inventory"

DEALERS = {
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

HDRS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/124.0.0.0 Safari/537.36", "Accept-Language": "en-US,en;q=0.9"}
OOS = ("out of stock", "sold out", "currently unavailable", "no longer available", "discontinued", "notify me when available", "notify when available", "backordered", "item is not available")
BUY = ("add to cart", "add to bag", "buy now", "add to basket")

def get_domain(u):
    n = urllib.parse.urlparse(u).netloc.lower()
    return n[4:] if n.startswith("www.") else n

def ddg_search(q):
    try:
        r = requests.post("https://html." + "duckduckgo" + ".com/html/", data={"q": q}, headers=HDRS, timeout=15)
        soup = BeautifulSoup(r.text, "html.parser")
        out = []
        for a in soup.select("a.result__a"):
            h = a.get("href", "")
            if "uddg=" in h:
                u = urllib.parse.parse_qs(urllib.parse.urlparse(h).query).get("uddg", [None])[0]
                if u: out.append(u)
            elif h.startswith("http"):
                out.append(h)
            if len(out) >= 10: break
        return out
    except Exception:
        return []

def parse_ld(soup):
    price, stock = None, None
    for sc in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(sc.string or "")
        except Exception:
            continue
        for obj in (data if isinstance(data, list) else [data]):
            if not isinstance(obj, dict): continue
            for node in obj.get("@graph", [obj]):
                if isinstance(node, dict) and node.get("@type") in ("Product", ["Product"]):
                    off = node.get("offers", {})
                    if isinstance(off, list): off = off[0] if off else {}
                    if isinstance(off, dict):
                        rp = off.get("price") or off.get("lowPrice")
                        if rp is not None:
                            try:
                                v = float(str(rp).replace("$", "").replace(",", ""))
                                if 5.0 <= v <= 1500.0: price = v
                            except ValueError: pass
                        av = str(off.get("availability", "")).lower()
                        if "instock" in av: stock = True
                        elif any(k in av for k in ("outofstock", "discontinued", "soldout", "backorder")): stock = False
    return price, stock

def verify_page(url):
    try:
        r = requests.get(url, headers=HDRS, timeout=15)
        if r.status_code != 200: return None
        soup = BeautifulSoup(r.text, "html.parser")
        price, ld_stock = parse_ld(soup)
        for t in soup(["script", "style", "nav", "footer", "header"]): t.decompose()
        txt = " ".join(soup.get_text(" ").split()).lower()
        btns = " ".join((e.get_text(" ") + " " + str(e.get("value", ""))).lower() for e in soup.find_all(["button", "input", "a"]))
        has_buy = any(b in btns for b in BUY)
        snip = txt[:4500]
        has_oos = any(p in snip for p in OOS)
        if ld_stock is False or (has_oos and not has_buy): ok = False
        elif (ld_stock is True or has_buy) and not has_oos: ok = True
        else: ok = False
        if price is None:
            mp = soup.find("meta", property="product:price:amount") or soup.find("meta", property="og:price:amount")
            if mp and mp.get("content"):
                try:
                    v = float(mp["content"].replace("$", "").replace(",", ""))
                    if 5.0 <= v <= 1500.0: price = v
                except ValueError: pass
        if price is None:
            ms = [float(m) for m in re.findall(r"\$\s*(\d{1,4}\.\d{2})", snip) if 8.0 <= float(m) <= 1200.0]
            if ms: price = ms[0]
        return {"price": price, "in_stock": ok, "url": url} if price is not None else None
    except Exception:
        return None

def ebay_bin(q):
        u = "https://www." + "ebay" + f".com/sch/i.html?_nkw={urllib.parse.quote_plus(q)}&LH_BIN=1&_sop=15&LH_ItemCondition=1000"
    try:
        r = requests.get(u, headers=HDRS, timeout=15)
        if r.status_code != 200: return None
        soup = BeautifulSoup(r.text, "html.parser")
        for it in soup.select("li.s-item"):
            te, pe, le = it.select_one(".s-item__title"), it.select_one(".s-item__price"), it.select_one("a.s-item__link")
            if not (te and pe and le): continue
            if "shop on ebay" in te.get_text(strip=True).lower(): continue
            pt = pe.get_text(strip=True)
            if "to" in pt.lower(): continue
            m = re.search(r"\$([\d,]+\.\d{2})", pt)
            if m:
                v = float(m.group(1).replace(",", ""))
                if 8.0 <= v <= 1200.0: return {"price": v, "url": le["href"].split("?")[0]}
        return None
    except Exception:
        return None

def run():
    if not os.path.exists(INPUT_FILE): raise FileNotFoundError(f"Missing {INPUT_FILE}")
    wb = openpyxl.load_workbook(INPUT_FILE)
    ws = wb[SHEET_NAME]
    hmap = {str(ws.cell(1, c).value).strip(): c for c in range(1, ws.max_column + 1) if ws.cell(1, c).value}
    sc = ws.max_column + 1
    titles = ["Min. In-Stock Retail ($)", "Lowest In-Stock Retailer", "Retail Stock Status", "Secondary Market Floor ($)", "Est. eBay Net Profit ($)", "Est. Whatnot Net Profit ($)", "Profit Opportunity", "Verified Listing URL"]
    fill, font = PatternFill("solid", fgColor="1F4E78"), Font(color="FFFFFF", bold=True)
    for i, t in enumerate(titles):
        c = ws.cell(1, sc + i, t)
        c.fill, c.font, c.alignment = fill, font, Alignment("center", "center", wrap_text=True)

    st_col = hmap.get("Status")
    cost_col = hmap.get("Purchase Price")
    cost_let = openpyxl.utils.get_column_letter(cost_col) if cost_col else "M"
    ret_let = openpyxl.utils.get_column_letter(sc)
    sec_let = openpyxl.utils.get_column_letter(sc + 3)
    wn_let = openpyxl.utils.get_column_letter(sc + 5)

    for r in range(2, ws.max_row + 1):
        st = str(ws.cell(r, st_col).value or "").strip().lower() if st_col else ""
        if st not in ("in stock", "listed"): continue
        rd = {k: ws.cell(r, idx).value for k, idx in hmap.items()}
        q = " ".join(str(rd.get(k) or "").strip() for k in ("Maker", "Color", "Detail 1", "Pattern", "Detail 2") if str(rd.get(k) or "").strip() and str(rd.get(k)).strip().lower() != "none")
        if not q: continue
        print(f"[Row {r}] {q}")

        offers, saw_ret = [], False
        for lk in ddg_search(f"{q} pocket knife"):
            dom = get_domain(lk)
            dname = next((v for k, v in DEALERS.items() if dom == k or dom.endswith("." + k)), None)
            if not dname: continue
            saw_ret = True
            res = verify_page(lk)
            if res and res["in_stock"]: offers.append({"dealer": dname, "price": res["price"], "url": res["url"]})
            time.sleep(0.8)

        offers.sort(key=lambda x: x["price"])
        eb = ebay_bin(q)
        time.sleep(0.8)

        c0, c1, c2, c3, c4, c5, c6, c7 = [ws.cell(r, sc + i) for i in range(8)]
        if offers:
            b = offers[0]
            c0.value, c0.number_format = b["price"], "$#,##0.00"
            c1.value = b["dealer"]
            c2.value = f"In Stock ({len(offers)} dealer{'s' if len(offers) > 1 else ''})"
            burl = b["url"]
        else:
            c1.value = "None (Sold Out)"
            c2.value = "Discontinued / OOS at Retailers" if saw_ret else "Not Found at Retailers"
            burl = eb["url"] if eb else ""

        if eb:
            c3.value, c3.number_format = eb["price"], "$#,##0.00"

        tgt = f"IF(ISNUMBER({ret_let}{r}),{ret_let}{r},{sec_let}{r})"
        c4.value = f'=IF(OR(ISNUMBER({ret_let}{r}),ISNUMBER({sec_let}{r})),ROUND(({tgt}*(1-0.1325))-0.30-4.85-{cost_let}{r},2),"")'
        c4.number_format = "$#,##0.00"
        c5.value = f'=IF(OR(ISNUMBER({ret_let}{r}),ISNUMBER({sec_let}{r})),ROUND(({tgt}*(1-0.109))-0.30-{cost_let}{r},2),"")'
        c5.number_format = "$#,##0.00"
        c6.value = f'=IF({cost_let}{r}=0,"100% Margin (Free/Bonus)",IF(ISNUMBER({wn_let}{r}),IF({wn_let}{r}/{cost_let}{r}>=0.25,"HIGH PROFIT (>=25% ROI)",IF({wn_let}{r}>0,"PROFITABLE (<25% ROI)","LOW / HOLD FOR SCARCITY")),"CHECK SCARCITY VALUE"))'
        if burl:
            c7.value, c7.hyperlink, c7.font = burl, burl, Font(color="0563C1", underline="single")

    wb.save(OUTPUT_FILE)
    print(f"Done -> {OUTPUT_FILE}")

run()

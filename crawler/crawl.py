"""Blinkit ads crawler. Config: docs/config.json. Output: docs/data/latest.json + blinkit_ads.xlsx"""
import json, os, re, datetime as dt
from zoneinfo import ZoneInfo
from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

IST = ZoneInfo("Asia/Kolkata")
CFG = json.load(open("docs/config.json"))
OUT = "docs/data"
AD_RE = re.compile(r'is_?ad"\s*:\s*(true|1)|sponsored|"ad_id"|"ad_type"', re.I)

def due():
    if os.getenv("FORCE") == "true": return True
    now = dt.datetime.now(IST)
    try: last = dt.datetime.fromisoformat(json.load(open(f"{OUT}/latest.json"))["ran_at"])
    except Exception: last = None
    for s in CFG["schedule_ist"]:
        h, m = map(int, s.split(":"))
        slot = now.replace(hour=h, minute=m, second=0, microsecond=0)
        if dt.timedelta(0) <= now - slot < dt.timedelta(minutes=59) and (not last or last < slot):
            return True
    return False

def txt(v):
    if isinstance(v, dict): return str(v.get("text") or v.get("value") or "")
    return str(v) if isinstance(v, (str, int, float)) else ""

def walk(o, hits):
    if isinstance(o, dict):
        if ("name" in o or "title" in o) and ("brand_name" in o or "brand" in o or "product_id" in o or "variant_id" in o) and AD_RE.search(json.dumps(o)):
            hits.append(o)
        else:
            for v in o.values(): walk(v, hits)
    elif isinstance(o, list):
        for v in o: walk(v, hits)

def crawl_location(ctx, loc):
    rows, seen = [], set()
    page = ctx.new_page()
    def on_resp(r):
        if r.request.resource_type not in ("xhr", "fetch"): return
        try: data = r.json()
        except Exception: return
        hits = []; walk(data, hits)
        for h in hits:
            title = txt(h.get("name") or h.get("title"))
            brand = txt(h.get("brand_name") or h.get("brand")) or title.split(" ")[0]
            key = (title, brand, page.url)
            if not title or key in seen: continue
            seen.add(key)
            rows.append({"location": loc["name"], "keyword": cur["k"], "position": len(rows) + 1,
                         "brand": brand, "title": title, "price": txt(h.get("price") or h.get("offer_price")),
                         "pack": txt(h.get("variant") or h.get("unit")), "page": page.url})
    page.on("response", on_resp)
    cur = {"k": "home"}
    for kw in ["home"] + CFG["keywords"]:
        if len(rows) >= CFG["limit"]: break
        cur["k"] = kw
        url = "https://blinkit.com/" if kw == "home" else f"https://blinkit.com/s/?q={kw}"
        try:
            page.goto(url, wait_until="networkidle", timeout=45000)
            page.mouse.wheel(0, 3000); page.wait_for_timeout(2500)
        except Exception as e: print(f"[{loc['name']}] {kw}: {e}")
    page.close()
    return rows[:CFG["limit"]]

def main():
    if not due(): return print("Not due, skipping.")
    all_rows = []
    with sync_playwright() as p:
        proxy = {"server": os.environ["PROXY"]} if os.getenv("PROXY") else None  # India proxy recommended
        b = p.chromium.launch(headless=True, proxy=proxy)
        for loc in CFG["locations"]:
            ctx = b.new_context(geolocation={"latitude": loc["lat"], "longitude": loc["lon"]},
                                permissions=["geolocation"], locale="en-IN", timezone_id="Asia/Kolkata",
                                user_agent="Mozilla/5.0 (Linux; Android 13; Pixel 7) AppleWebKit/537.36 Chrome/124 Mobile Safari/537.36")
            ctx.add_cookies([{"name": n, "value": str(v), "domain": ".blinkit.com", "path": "/"}
                             for n, v in [("gr_1_lat", loc["lat"]), ("gr_1_lon", loc["lon"]), ("gr_1_locality", loc["name"])]])
            r = crawl_location(ctx, loc); print(loc["name"], len(r), "ads"); all_rows += r
            ctx.close()
        b.close()
    ran = dt.datetime.now(IST).isoformat(timespec="seconds")
    json.dump({"ran_at": ran, "rows": all_rows}, open(f"{OUT}/latest.json", "w"), ensure_ascii=False, indent=1)
    wb = Workbook(); wb.remove(wb.active)
    cols = ["location", "keyword", "position", "brand", "title", "price", "pack", "page"]
    for name in ["All"] + [l["name"] for l in CFG["locations"]]:
        ws = wb.create_sheet(name[:31]); ws.append([c.title() for c in cols])
        for c in ws[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="0C831F")
        for r in all_rows:
            if name == "All" or r["location"] == name: ws.append([r[c] for c in cols])
        for i, w in enumerate([22, 14, 9, 22, 55, 10, 14, 40]): ws.column_dimensions[chr(65 + i)].width = w
        ws.freeze_panes = "A2"
    wb.save(f"{OUT}/blinkit_ads.xlsx")
    if all_rows:
        os.makedirs(f"{OUT}/history", exist_ok=True)
        wb.save(f"{OUT}/history/{ran[:16].replace(':','-')}.xlsx")

if __name__ == "__main__": main()

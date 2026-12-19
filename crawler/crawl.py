"""Blinkit ads crawler. Reads docs/config.json, writes docs/data/latest.json + blinkit_ads.xlsx"""
import json, os, re, time, datetime as dt
from zoneinfo import ZoneInfo
from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

IST = ZoneInfo("Asia/Kolkata")
CFG = json.load(open("docs/config.json"))
OUT = "docs/data"
UA = "Mozilla/5.0 (Linux; Android 13; Pixel 7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Mobile Safari/537.36"
AD = re.compile(r'sponsor|is_?ad=(True|1)|ad_id=|ad_type=|_ad_|ad_product', re.I)
JAD = re.compile(r'sponsor|"is_?ad"\s*:\s*(true|1)|"ad_id"|"ad_type"|"text"\s*:\s*"Ad"', re.I)
PKEYS = ("product_id", "variant_id", "brand_name", "normal_price", "offer_price", "mrp", "atc_action")

def due():
    if os.getenv("FORCE") == "true": return True
    now = dt.datetime.now(IST)
    try: last = dt.datetime.fromisoformat(json.load(open(f"{OUT}/latest.json"))["ran_at"])
    except Exception: last = None
    for s in CFG["schedule_ist"]:
        h, m = map(int, s.split(":"))
        slot = now.replace(hour=h, minute=m, second=0, microsecond=0)
        if dt.timedelta(0) <= now - slot < dt.timedelta(minutes=59) and (not last or last < slot): return True
    return False

def txt(v):
    if isinstance(v, dict): return str(v.get("text") or v.get("value") or "")
    return str(v) if isinstance(v, (str, int, float)) else ""

def own(d):
    s = " ".join(f"{k}={v}" for k, v in d.items() if isinstance(v, (str, int, bool)))
    return s + (" sponsor" if d.get("text") in ("Ad", "AD", "Sponsored") else "")

def walk(o, out, ctx=False):
    if isinstance(o, dict):
        if ("name" in o or "title" in o) and any(k in o for k in PKEYS):
            out.append((o, ctx or bool(JAD.search(json.dumps(o))))); return
        c = ctx or bool(AD.search(own(o)))
        for v in o.values(): walk(v, out, c)
    elif isinstance(o, list):
        for v in o: walk(v, out, ctx)

def crawl_location(b, loc, dbg):
    ctx = b.new_context(**({} if os.getenv("HEADED") == "1" else {"viewport": {"width": 412, "height": 915}, "is_mobile": True, "user_agent": UA}), locale="en-IN",
                        timezone_id="Asia/Kolkata", permissions=["geolocation"],
                        geolocation={"latitude": loc["lat"], "longitude": loc["lon"]})
    ctx.add_cookies([{"name": n, "value": str(v), "domain": ".blinkit.com", "path": "/"}
                     for n, v in [("gr_1_lat", loc["lat"]), ("gr_1_lon", loc["lon"]), ("gr_1_locality", loc["name"])]])
    def hdr(route):
        r = route.request
        if r.resource_type in ("image", "media", "font") and os.getenv("HEADED") != "1": return route.abort()
        h = r.headers
        if r.resource_type in ("xhr", "fetch"): h = {**h, "lat": str(loc["lat"]), "lon": str(loc["lon"])}
        route.continue_(headers=h)
    ctx.route("**/*", hdr)
    page = ctx.new_page()
    rows, seen, cur = [], set(), {"k": "home"}
    st = {"resp": 0, "json": 0, "prod": 0, "ads": 0}; sample = {"v": ""}
    def on_resp(r):
        try:
            if r.request.resource_type not in ("xhr", "fetch"): return
            st["resp"] += 1
            data = r.json(); st["json"] += 1
            ps = []; walk(data, ps)
            for p, ad in ps:
                st["prod"] += 1
                if not sample["v"]: sample["v"] = json.dumps(p, ensure_ascii=False)[:900]
                if not ad: continue
                st["ads"] += 1
                title = txt(p.get("name") or p.get("title"))
                brand = txt(p.get("brand_name") or p.get("brand")) or title.split(" ")[0]
                key = (title, brand, cur["k"])
                if not title or key in seen or len(rows) >= CFG["limit"]: continue
                seen.add(key)
                rows.append({"location": loc["name"], "keyword": cur["k"], "position": len(rows) + 1, "brand": brand,
                             "title": title, "price": txt(p.get("normal_price") or p.get("offer_price") or p.get("price")),
                             "pack": txt(p.get("variant") or p.get("unit")), "page": page.url})
        except Exception: pass
    page.on("response", on_resp)
    t0 = time.time()
    for kw in ["home"] + CFG["keywords"]:
        if len(rows) >= CFG["limit"] or time.time() - t0 > 240: break
        cur["k"] = kw
        for k in ("resp", "json", "prod", "ads"): st[k] = 0
        info = {"location": loc["name"], "keyword": kw}
        url = "https://blinkit.com/" if kw == "home" else f"https://blinkit.com/s/?q={kw}"
        try:
            resp = page.goto(url, wait_until="domcontentloaded", timeout=25000)
            info["http_status"] = resp.status if resp else None
            page.wait_for_timeout(4000)
            for _ in range(3): page.mouse.wheel(0, 2500); page.wait_for_timeout(1200)
            info["title"] = page.title()[:80]
            info["page_text"] = page.inner_text("body")[:160].replace("\n", " ")
        except Exception as e: info["error"] = str(e)[:160]
        info.update(st)
        if sample["v"]: info["sample_product"] = sample["v"]; sample["v"] = "x"
        dbg.append(info); print(info.get("location"), kw, {k: st[k] for k in st}, info.get("title"))
    ctx.close()
    return rows

def main():
    if not due(): return print("Not due, skipping.")
    all_rows, dbg = [], []
    with sync_playwright() as p:
        proxy = {"server": os.environ["PROXY"]} if os.getenv("PROXY") else None
        b = p.chromium.launch(headless=os.getenv("HEADED") != "1", channel=os.getenv("BROWSER_CHANNEL") or None, proxy=proxy, args=["--disable-blink-features=AutomationControlled"])
        for loc in CFG["locations"]: all_rows += crawl_location(b, loc, dbg)
        b.close()
    ran = dt.datetime.now(IST).isoformat(timespec="seconds")
    json.dump({"ran_at": ran, "rows": all_rows, "debug": dbg}, open(f"{OUT}/latest.json", "w"), ensure_ascii=False, indent=1)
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

if __name__ == "__main__": main()

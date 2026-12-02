#!/usr/bin/env python3
"""
Lấy "Giá từ Yêu cầu báo giá" trên muasamcong (mục Hóa chất/vật tư xét nghiệm, thiết bị y tế)
và lọc các mặt hàng thuộc sản phẩm quan tâm (cùng bộ từ khóa với trang Gói thầu).

    python3 bao_gia.py

- Nguồn: POST /o/egp-portal-smart-price/services/smart/search_price (công khai, không cần token).
  Mỗi bản ghi là MỘT báo giá của một nhà cung cấp cho một dòng hàng trong yêu cầu báo giá (YCBG),
  nên một dòng hàng có thể có nhiều mức giá; API không trả tên nhà cung cấp.
- Muasamcong chỉ giữ dữ liệu khoảng 1 tháng gần nhất, nên file đầu ra cộng dồn: dòng cũ được giữ lại.
- YCBG đang nhận báo giá: danh sách id do bước quét hằng ngày (trình duyệt, vì trang tìm kiếm có reCAPTCHA)
  ghi vào index/ycbg_ids.json; chi tiết từng YCBG lấy qua API công khai
  POST /o/egp-portal-contractor-selection-v2/services/get-request-quote {"id"}.
- Đầu ra: data/bao_gia.json — trang /bao-gia của app.py đọc file này.
"""
import json, os, re, statistics, sys
from datetime import datetime, timedelta, timezone

import goi_thau as g

def now_vn():
    """Giờ Việt Nam (máy chủ GitHub Actions chạy giờ UTC)."""
    return datetime.now(timezone(timedelta(hours=7))).replace(tzinfo=None)


URL = g.HOST + "/o/egp-portal-smart-price/services/smart/search_price"
OUT_PATH = os.path.join(g.HERE, "data", "bao_gia.json")
RQ_URL = g.HOST + "/o/egp-portal-contractor-selection-v2/services/get-request-quote"
IDS_PATH = os.path.join(g.HERE, "index", "ycbg_ids.json")
# Tìm YCBG mới qua dịch vụ tìm kiếm tham chiếu (bên thứ ba, giống goi_thau_moi.py; không đụng reCAPTCHA của muasamcong).
# Dịch vụ có thể đổi/ngừng: lỗi thì bỏ qua, vẫn làm mới YCBG đã biết như cũ.
SEARCH_URL = os.environ.get("TENDER_SEARCH_URL", "https://tender-insight-pro.vercel.app/api/msc/search")
TIM_KW = ("test", "que thử", "khay thử", "xét nghiệm", "sinh phẩm", "hóa chất", "hoá chất", "chẩn đoán", "ma túy", "vật tư y tế")
# YCBG đã xem mà không có mặt hàng quan tâm (id -> hạn) để lần sau khỏi lấy chi tiết lại; chỉ là mã công khai
BO_PATH = os.path.join(g.HERE, "data", "ycbg_bo.json")
RQ_TYPES = {"VATTU_ALL": "Hóa chất, vật tư XN, TBYT", "HHDVK": "Hàng hóa, dịch vụ khác", "THUOC": "Thuốc"}
# (từ khóa, kiểu khớp) gõ vào ô tìm kiếm; trùng nhau thì gộp theo (mã YCBG, dòng hàng)
TINH_FIX = {"Đăklăk": "Đắk Lắk", "Đắklắk": "Đắk Lắk", "Đaklak": "Đắk Lắk", "Hồ Chí Minh": "TP Hồ Chí Minh", "HCM": "TP Hồ Chí Minh"}
KEYWORDS = [("test", "all-1"), ("test nhanh", "exact"), ("que thử", "exact"), ("khay thử", "exact"),
            ("xét nghiệm nhanh", "exact"), ("chẩn đoán nhanh", "exact"), ("thanh thử", "exact"), ("kit thử", "exact")]


def search(keyword, match, page):
    body = [{"pageSize": 100, "pageNumber": page, "query": [{
        "index": "es-smartprice", "keyWord": keyword, "keyWordNotMatch": "", "matchType": match,
        "matchFields": ["item_name", "description"],
        "filters": [{"fieldName": "quote_group", "searchType": "in", "fieldValues": ["4"]}]}]}]
    return json.loads(g.http(URL, body))["page"]


def fetch():
    """{(mã YCBG id, rowKey): [bản ghi báo giá...]} — lấy theo từ khóa cho nhiều báo giá nhất."""
    best = {}
    for kw, mt in KEYWORDS:
        pg = search(kw, mt, 0)
        rows = list(pg["content"])
        for p in range(1, min(pg["totalPages"], 100)):
            rows += search(kw, mt, p)["content"]
        grp = {}
        for r in rows:
            grp.setdefault((r["requestQuoteId"], r["rowKey"]), []).append(r)
        for k, v in grp.items():
            if len(v) > len(best.get(k, [])):
                best[k] = v
        print(f"{kw}: {len(rows)} báo giá, {len(grp)} dòng hàng", file=sys.stderr)
    return best


def tim_ycbg_moi(days=21):
    """{id: hạn} các YCBG còn hạn tìm được theo tên (mỗi từ khóa tối đa 20 trang x 50)."""
    import urllib.request
    now = now_vn()
    since = (now - timedelta(days=days)).strftime("%Y-%m-%d")
    found = {}
    for kw in TIM_KW:
        for page in range(20):
            body = {"keyWord": kw, "category": "ycbg", "searchTarget": "bidName", "pageSize": 50,
                    "pageNumber": page, "advanced": {"publicDateFrom": since}}
            req = urllib.request.Request(SEARCH_URL, data=json.dumps(body).encode(), headers={"Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=45) as r:
                d = json.load(r)
            pg = (d.get("data") or {}).get("page") or {}
            rows = pg.get("content")
            if d.get("success") is not True or not isinstance(rows, list):
                raise RuntimeError("dịch vụ tìm kiếm trả dữ liệu lạ")
            for x in rows:
                rid, han = x.get("id"), str(x.get("bidCloseDate") or "")[:16].replace("T", " ")
                if (isinstance(rid, str) and re.fullmatch(r"[0-9a-f-]{36}", rid) and x.get("status") != g.HUY
                        and han >= now.strftime("%Y-%m-%d")):
                    found[rid] = han
            if not rows or page + 1 >= int(pg.get("totalPages") or 1):
                break
    print(f"Tìm YCBG mới: {len(found)} YCBG còn hạn theo tên", file=sys.stderr)
    return found


def qty(v):
    try:
        f = float(str(v).replace(",", "."))
        return int(f) if f == int(f) else f
    except (TypeError, ValueError):
        return v


def ycbg_detail(rq_id):
    return json.loads(g.http(RQ_URL, {"id": rq_id}))["bidoRequestQuote"]


def build_open(kw, old_open, moi=(), bo=None):
    """YCBG (đang hoặc đã nhận báo giá) có mặt hàng thuộc sản phẩm quan tâm, từ danh sách id đã quét."""
    # id từ lần quét bằng trình duyệt (nếu có trên máy) + các YCBG đã có trong dữ liệu cũ
    # -> chạy tự động trên máy chủ (GitHub Actions, không có thư mục index/) vẫn làm mới được YCBG đã biết
    bo = {} if bo is None else bo
    ids = (json.load(open(IDS_PATH)) if os.path.exists(IDS_PATH) else []) + list(old_open) + [i for i in moi if i not in bo]
    now = now_vn()
    out, huy = {}, set()
    for rq_id in dict.fromkeys(ids):
        prev = old_open.get(rq_id)
        if prev and prev.get("han", "") < now.strftime("%Y-%m-%d %H:%M"):
            try:  # đã hết hạn: giữ nguyên nội dung, chỉ kiểm tra có bị hủy không
                if ycbg_detail(rq_id).get("status") == g.HUY:
                    huy.add(rq_id)
                    continue
            except Exception:
                pass
            out[rq_id] = prev
            continue
        try:
            d = ycbg_detail(rq_id)
        except Exception as e:
            print(rq_id, "lỗi lấy YCBG:", e, file=sys.stderr)
            if prev:
                out[rq_id] = prev
            continue
        han = (d.get("receptionDateTo") or "")[:16].replace("T", " ")
        if d.get("status") == g.HUY:  # YCBG đã hủy
            huy.add(rq_id)
            bo[rq_id] = han
            continue
        try:
            locs = json.loads(d.get("location") or "[]")
        except ValueError:
            locs = []
        rows = []
        try:
            for f in (json.loads(d.get("formValue") or "{}").get("forms") or {}).values():
                rows += [t for t in f.get("Table") or [] if not t.get("isGroup") and t.get("category")]
        except (ValueError, AttributeError):
            pass
        items = []
        for t in rows:
            name, desc = g.clean(t.get("category")), g.clean(t.get("description")).strip(" ;")
            nhom = g.group_of(name, kw, t.get("unit")) or g.group_of(name + " " + desc[:120], kw, t.get("unit"))
            if nhom in g.KHAC:
                nhom = g.group_of(name + " " + desc[:200], kw, t.get("unit")) or nhom
            if nhom and not g.bo_bg(nhom, name + " " + desc):
                items.append({"nhom": nhom, "ten": name, "mo_ta": desc, "dvt": g.clean(t.get("unit")),
                              "sl": qty(t.get("qty")), "noi_giao": g.clean(t.get("location"))})
        if not items:
            if not prev:
                bo[rq_id] = han  # không có mặt hàng quan tâm: lần sau bỏ qua
            continue
        tinh = next((l.get("provName") for l in locs if l.get("provName")), "")
        out[rq_id] = {
            "id": rq_id, "ma": d.get("requestQuoteNo"), "ten": g.clean(d.get("requestQuoteName") or d.get("pName")),
            "cdt": g.clean(d.get("investorName")), "tinh": TINH_FIX.get(t := g.short_prov(tinh), t),
            "dang": (d.get("publicDate") or "")[:16].replace("T", " "), "han": (d.get("receptionDateTo") or "")[:16].replace("T", " "),
            "hl_ngay": d.get("rqValidityPeriod"), "loai": RQ_TYPES.get(d.get("requestQuoteType"), d.get("requestQuoteType") or ""),
            "tong_mh": len(rows), "items": items,
            "link": g.HOST + "/web/guest/contractor-selection?p_p_id=egpportalcontractorselectionv2_WAR_egpportalcontractorselectionv2"
                    "&p_p_lifecycle=0&p_p_state=normal&p_p_mode=view&_egpportalcontractorselectionv2_WAR_egpportalcontractorselectionv2_render=detail-v2"
                    f"&type=es-ycbg&stepCode=request-quote-step-1&id={rq_id}&notifyNo={d.get('requestQuoteNo')}&step=tbmt&bidForm={d.get('requestQuoteType')}",
            "lan_dau": (prev or {}).get("lan_dau") or now.strftime("%Y-%m-%d %H:%M")}
    res = sorted(out.values(), key=lambda r: r["han"])
    print(f"YCBG: {len(ids)} id -> {len(res)} YCBG có sản phẩm quan tâm ({len(huy)} đã hủy, bỏ qua)", file=sys.stderr)
    return res, huy


def build():
    kw = g.load_kw()
    old, old_open = {}, {}
    if os.path.exists(OUT_PATH):
        prev = json.load(open(OUT_PATH, encoding="utf-8"))
        old = {it["key"]: it for it in prev.get("items", [])}
        old_open = {r["id"]: r for r in prev.get("ycbg", [])}
        # dữ liệu cộng dồn từ các lần trước: phân nhóm lại theo bộ từ khóa hiện tại, bỏ mặt hàng không còn quan tâm
        regroup = lambda it: (lambda nh: None if g.bo_bg(nh, it["ten"] + " " + (it.get("mo_ta") or "")) else nh)(g.group_of(it["ten"], kw, it.get("dvt")) or g.group_of(it["ten"] + " " + (it.get("mo_ta") or "")[:120], kw, it.get("dvt")))
        for k, it in list(old.items()):
            nh = regroup(it)
            if nh:
                it["nhom"] = nh
            else:
                del old[k]
        for k, r in list(old_open.items()):
            r["items"] = [dict(it, nhom=regroup(it)) for it in r.get("items", []) if regroup(it)]
            if not r["items"]:
                del old_open[k]
    try:
        moi = tim_ycbg_moi()
    except Exception as e:
        moi = {}
        print("Lỗi tìm YCBG mới (vẫn làm mới YCBG đã biết):", e, file=sys.stderr)
    bo = json.load(open(BO_PATH, encoding="utf-8")) if os.path.exists(BO_PATH) else {}
    ycbg, huy = build_open(kw, old_open, moi, bo)
    hom_qua = (now_vn() - timedelta(days=1)).strftime("%Y-%m-%d")
    bo = {k: v for k, v in sorted(bo.items()) if (v or "9") >= hom_qua}  # chỉ giữ YCBG còn hạn
    json.dump(bo, open(BO_PATH, "w", encoding="utf-8"), separators=(",", ":"))
    old = {k: v for k, v in old.items() if k.split("|")[0] not in huy}
    new = {}
    for (rq_id, row_key), quotes in fetch().items():
        if rq_id in huy:
            continue
        r = quotes[0]
        name = g.clean(r.get("itemName"))
        desc = g.clean(r.get("description"))
        nhom = g.group_of(name, kw, r.get("unit")) or g.group_of(name + " " + desc[:120], kw, r.get("unit"))
        if nhom in g.KHAC:
            nhom = g.group_of(name + " " + desc[:200], kw, r.get("unit")) or nhom
        if not nhom or g.bo_bg(nhom, name + " " + desc):
            continue
        prices = sorted(q["price"] for q in quotes if (q.get("price") or 0) > 1)  # bỏ giá 0 / 1đ (giá giữ chỗ)
        noi = g.clean(r.get("location"))
        key = rq_id + "|" + row_key
        new[key] = {
            "key": key, "ma": r.get("requestQuoteNo"), "noi": noi, "tinh": TINH_FIX.get(t := g.province({"inv": noi}, []), t),
            "hieu_luc": (r.get("validityFromDate") or "")[:10], "han": (r.get("receptionDateTo") or "")[:16].replace("T", " "),
            "hl_ngay": r.get("validityPeriod"), "nhom": nhom, "ten": name, "mo_ta": desc, "dvt": g.clean(r.get("unit")),
            "sl": qty(r.get("quantity")), "gia": prices, "so_bg": len(prices),
            "min": prices[0] if prices else None, "tv": statistics.median(prices) if prices else None,
            "max": prices[-1] if prices else None,
            "lan_dau": (old.get(key) or {}).get("lan_dau") or now_vn().strftime("%Y-%m-%d %H:%M")}
    items = list({**old, **new}.values())
    items.sort(key=lambda i: (i["hieu_luc"], i["ma"]), reverse=True)
    res = {"cap_nhat": now_vn().strftime("%Y-%m-%d %H:%M"), "nhom": [x["ten"] for x in kw["nhom"] if x["ten"] not in g.BO_NHOM_BG], "ycbg": ycbg, "items": items}
    json.dump(res, open(OUT_PATH, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    print(f"Xong: {len(items)} dòng hàng ({len(new)} lấy lần này), {len({i['ma'] for i in items})} YCBG -> {OUT_PATH}", file=sys.stderr)


if __name__ == "__main__":
    build()

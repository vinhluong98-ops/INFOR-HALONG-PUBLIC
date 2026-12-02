#!/usr/bin/env python3
"""Dựng _BOARD/wbs.json (WBS Dictionary) cho INFOR-HALONG PUBLIC từ BOQ cửa.
Chạy: python3 build_wbs_halong.py <SAILING-BOQ CỬA PUBLIC.xlsx> <links.json> <out_wbs.json>
links.json: {mã cửa: [{f: đường dẫn PDF (tính từ thư mục dự án), p: trang, n: số trang, b: [[x0,y0,x1,y1],...]}]}
  (tìm mã cửa trong chữ của các PDF trong 02-INCOMING — gợi ý tự động, cần duyệt trên app)."""
import sys, json, re, unicodedata, openpyxl

BOQ_FILE = "02-INCOMING/01-TENDER/SAILING-BOQ CỬA PUBLIC.xlsx"
CODE_RX = re.compile(r"\b(BK|P1|P2|RB|PA|KC)\s?-\s?(D|W)?\s?-?\s?(\d{1,2})([a-f])?\b", re.I)


def hash_str(s):  # giống hashStr() trong app.js -> id bộ hồ sơ "x" + hash(path)
    h = 5381
    for cu in memoryview(s.encode("utf-16-le")).cast("H"):
        h = (h * 33 + cu) & 0xFFFFFFFF
    if h >= 0x80000000:
        h -= 0x100000000
    h, digits, out = abs(h), "0123456789abcdefghijklmnopqrstuvwxyz", ""
    while True:
        h, r = divmod(h, 36)
        out = digits[r] + out
        if not h:
            return out


def doc_id(path):
    return "x" + hash_str(unicodedata.normalize("NFC", path))


def norm_code(m):
    return f"{m.group(1).upper()}-{(m.group(2) or 'D').upper()}{int(m.group(3)):02d}{(m.group(4) or '').lower()}"


def category(name, desc):
    n = name.lower()
    if "tủ pccc" in n:
        return "Cửa che tủ PCCC"
    if "tiểu nam" in n:
        return "Vách ngăn vệ sinh"
    if "bậu" in n:
        return "Bậu cửa sổ"
    if "cửa sổ" in n:
        return "Cửa sổ"
    if n.startswith("vách") or n.startswith("hệ vách"):
        return "Vách kính"
    if "màn" in n:
        return "Màn ngăn"
    if re.search(r"lùa|trượt|xếp", n):
        return "Cửa lùa / trượt / xếp"
    return "Cửa đi mở quay"


def read_boq(path):
    ws = openpyxl.load_workbook(path, data_only=True, read_only=True).worksheets[0]
    zones, zone, pkg = [], None, None
    for r in ws.iter_rows(min_row=5, values_only=True):
        stt, name, unit, qty, desc, note, kind, loc = (list(r) + [None] * 8)[:8]
        is_pkg = isinstance(stt, str) and re.fullmatch(r"[IVX]+", stt.strip()) and re.search(r"CỬA|VÁCH", str(name).upper())
        if isinstance(stt, str) and re.fullmatch(r"[A-Z]", stt.strip()) and not is_pkg:
            zone = {"key": stt.strip(), "title": " ".join(str(name).split()), "packages": []}
            zones.append(zone); pkg = None
            continue
        if is_pkg and zone:
            pkg = {"key": stt.strip(), "title": " ".join(str(name).split()).capitalize(), "items": []}
            zone["packages"].append(pkg)
            continue
        if isinstance(stt, (int, float)) and name and pkg is not None:
            pkg["items"].append(dict(stt=int(stt), name=" ".join(str(name).split()), unit=unit or "",
                                     qty=round(qty, 2) if isinstance(qty, (int, float)) else None,
                                     desc=(desc or "").strip(), note=(note or ""), loc=loc or ""))
    return [z for z in zones if any(p["items"] for p in z["packages"])]


def main(xlsx, links_p, outp):
    links = json.load(open(links_p, encoding="utf-8"))
    zones = read_boq(xlsx)
    used, out_z, n_items, n_nodwg = set(), [], 0, 0
    prefixes = {}
    for z in zones:
        zid = "Z" + z["key"]
        oz = {"id": zid, "title": z["key"] + ". " + z["title"], "note": "BOQ cửa Public – " + BOQ_FILE.split("/")[-1], "packages": []}
        zpre = set()
        for p in z["packages"]:
            op = {"id": zid + "-" + p["key"], "title": p["title"], "note": "", "items": []}
            for b in p["items"]:
                m = CODE_RX.search(b["name"])
                code = norm_code(m) if m else ""
                if not code and zpre:  # "Vách kính cạnh cửa D-04a" -> mã cửa cùng khu
                    m2 = re.search(r"\bD-?(\d{1,2})([a-f])?\b", b["name"])
                    if m2:
                        code = f"{sorted(zpre)[0]}-D{int(m2.group(1)):02d}{m2.group(2) or ''}"
                warns = []
                if m and not m.group(2):
                    warns.append(f"Tên trong BOQ '{m.group(0)}' thiếu chữ D – có thể là {code} (đối chiếu bản vẽ).")
                if code:
                    zpre.add(code.split("-")[0])
                if b["qty"] == 0:
                    warns.append("Khối lượng BOQ = 0 – xác nhận có làm hạng mục này không.")
                fire = re.findall(r"EI\s?\d{2,3}", b["desc"])
                dr = []
                seen = set()
                for L in links.get(code, []):
                    key = (L["f"].split("/")[-1], L["p"])
                    if key in seen:
                        continue
                    seen.add(key)
                    fn = L["f"].split("/")[-1]
                    dr.append(dict(label=re.sub(r"\.pdf$", "", fn, flags=re.I)[:90], sub=f"Trang {L['p']}/{L['n']} · {'/'.join(L['f'].split('/')[2:-1])[-80:]}",
                                   doc=doc_id(L["f"]), page=L["p"], boxes=L.get("b") or None))
                if code:
                    used.add(code)
                if not dr:
                    n_nodwg += 1
                    if code:
                        warns.append(f"Chưa tìm thấy mã {code} trong chữ của các PDF ở 02-INCOMING.")
                    else:
                        warns.append("Dòng BOQ không có mã cửa – cần tự gắn bản vẽ.")
                cat = category(b["name"], b["desc"])
                op["items"].append(dict(id=f"{zid}-{b['stt']:03d}", stt=b["stt"], cat=cat, name=b["name"],
                                        desc=b["desc"] + (f"\n\nVị trí lắp đặt: {b['loc']}" if b["loc"] else ""),
                                        unit=b["unit"], qty=b["qty"], boq_group=p["title"],
                                        matrix="", owner_boq="", code=code, fire=", ".join(dict.fromkeys(f.replace(" ", "") for f in fire)),
                                        specs=[], drawings=dr, files=[], warnings=warns))
                n_items += 1
            oz["packages"].append(op)
        prefixes[zid] = zpre
        out_z.append(oz)
    # mã cửa có trên bản vẽ nhưng không có dòng BOQ (theo tiền tố của từng khu)
    for oz in out_z:
        un = []
        for code, L in sorted(links.items()):
            if code in used or code.split("-")[0] not in prefixes[oz["id"]] or code.split("-")[1].startswith("W"):
                continue
            if code.split("-")[0] == "P1" and oz["id"] not in ("ZC",):
                continue  # mã P1 chỉ báo một lần ở khu C
            f = L[0]
            un.append(dict(code=code, desc=f["f"].split("/")[-1][:60], loc=f"{len(L)} trang gợi ý", doc=doc_id(f["f"]), page=f["p"]))
        if un:
            oz["spec_unlinked"] = un
            oz["unlinked_title"] = "Mã cửa có trên bản vẽ nhưng chưa thấy dòng BOQ"
    out = dict(version=1, boq_file=BOQ_FILE, source="Gợi ý tự động từ chữ trong PDF – cần duyệt", no_specs=True, zones=out_z)
    json.dump(out, open(outp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("khu", len(out_z), "| hạng mục", n_items, "| chưa có bản vẽ", n_nodwg,
          "| mã trên bản vẽ chưa có BOQ", sum(len(z.get("spec_unlinked", [])) for z in out_z))


if __name__ == "__main__":
    main(*sys.argv[1:4])

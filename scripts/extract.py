"""把資料夾裡的載具 CSV 和 PDF 轉成 rows（JSON），照片列成待看清單給 Claude 自己讀。

用法：python3 extract.py <資料夾> [--out rows.json]
輸出：{"rows": [...], "images": [要 Claude 看的照片路徑], "unreadable": [讀不到字的 PDF]}
"""
import csv, io, json, os, re, subprocess, sys

IMG = (".jpg", ".jpeg", ".png", ".heic", ".webp")


def read_text(path):
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "cp950", "big5hkscs"):  # 平台匯出多半 UTF-8，舊版或 Excel 另存是 Big5
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return raw.decode("utf-8", "replace")


def norm_date(s):
    s = (s or "").strip()
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s) or re.fullmatch(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})", s)
    if m:
        y, mo, d = m.groups()
    else:
        m = re.fullmatch(r"(\d{2,3})[/-]?(\d{2})[/-]?(\d{2})", s)  # 民國 1151205 或 115/12/05
        if not m:
            return s
        y, mo, d = str(int(m.group(1)) + 1911), m.group(2), m.group(3)
    return f"{int(y):04d}-{int(mo):02d}-{int(d):02d}"


def money(s):
    s = re.sub(r"[^\d.\-]", "", str(s or ""))
    return int(round(float(s))) if s not in ("", "-", ".") else 0


M_FIELDS = {"發票日期": "date", "商店統編": "seller_id", "商店店名": "store", "發票號碼": "invoice_no",
            "總金額": "amount", "發票狀態": "status"}
# 財政部「消費發票彙整通知」CSV 有兩種 M 列順序（新：載具在前；舊：狀態在前），沒表頭時靠內容判斷
M_NEW = ["M", "載具名稱", "載具號碼", "發票日期", "商店統編", "商店店名", "發票號碼", "總金額", "發票狀態"]
M_OLD = ["M", "發票狀態", "發票號碼", "發票日期", "商店統編", "商店店名", "載具名稱", "載具號碼", "總金額"]


def parse_carrier_pipe(text, fname):
    """M|…（發票表頭）＋ D|發票號碼|小計|品項名稱（明細），| 分隔，日期 YYYYMMDD。"""
    heads, items, cols = {}, {}, None
    for line in text.splitlines():
        if line.startswith("表頭="):
            cols = [x.strip() for x in line[3:].split("|")]
            continue
        p = [x.strip() for x in line.split("|")]
        if p[0] == "M" and len(p) >= 9:
            c = cols or (M_OLD if re.fullmatch(r"[A-Z]{2}\d{8}", p[2]) else M_NEW)
            r = {"buyer_id": "", "source": "載具CSV", "file": fname}
            for name, v in zip(c, p):
                key = M_FIELDS.get(name.replace("自訂", ""))
                if key:
                    r[key] = v
            r["date"], r["amount"] = norm_date(r.get("date")), money(r.get("amount"))
            heads[r.get("invoice_no", "")] = r
        elif p[0] == "D" and len(p) >= 4:
            items.setdefault(p[1], []).append(p[3])
    for no, r in heads.items():
        r["items"] = "、".join(items.get(no, []))
    return list(heads.values())


ALIASES = {  # 欄名 → 欄位；給 Excel 另存或其他 App 匯出的逗號 CSV
    "date": ("發票日期", "日期", "消費日期"),
    "store": ("商店店名", "商店名稱", "店家", "賣方名稱"),
    "seller_id": ("商店統編", "賣方統編", "賣方統一編號"),
    "buyer_id": ("買方統編", "買方統一編號"),
    "invoice_no": ("發票號碼",),
    "amount": ("總金額", "金額", "總計", "消費金額"),
    "status": ("發票狀態", "狀態"),
    "items": ("品項名稱", "品名", "品項"),
}


def parse_carrier_table(text, fname):
    rows = list(csv.DictReader(io.StringIO(text)))
    if not rows:
        return []
    keys = {f: next((k for k in rows[0] if k and k.strip() in names), None) for f, names in ALIASES.items()}
    if not keys["invoice_no"] and not keys["amount"]:
        return []
    out = []
    for r in rows:
        g = lambda f: (r.get(keys[f]) or "").strip() if keys[f] else ""
        out.append({"date": norm_date(g("date")), "store": g("store"), "seller_id": g("seller_id"), "buyer_id": g("buyer_id"),
                    "invoice_no": g("invoice_no"), "amount": money(g("amount")), "status": g("status"),
                    "items": g("items"), "source": "載具CSV", "file": fname})
    return out


def parse_csv(path):
    text, fname = read_text(path), os.path.basename(path)
    if re.search(r"^M\|", text, re.M):
        return parse_carrier_pipe(text, fname)
    return parse_carrier_table(text, fname)


def grab(pat, text):
    m = re.search(pat, text)
    return m.group(1).strip() if m else ""


def parse_pdf_text(text, fname):
    """電子發票證明聯／收據 PDF 的常見寫法。抓不到的欄位留空，交給 Claude 看原檔補。"""
    r = {
        "invoice_no": grab(r"([A-Z]{2}-?\d{8})", text),
        "date": norm_date(grab(r"(?:發票日期|日期|開立日期)\s*[:：]?\s*([\d/\-]{6,10})", text)),
        "seller_id": grab(r"賣方(?:統一編號|統編)?\s*[:：]?\s*(\d{8})", text),
        "buyer_id": grab(r"買方(?:統一編號|統編)?\s*[:：]?\s*(\d{8})", text),
        "amount": money(grab(r"(?:總計|合計金額|應付金額|總金額)\s*[:：]?\s*(?:NT\$|\$)?\s*([\d,]+)", text)),
        "store": grab(r"^\s*(\S+?(?:股份有限公司|有限公司|商行|行號|公司))", text),
        "items": "", "status": "", "source": "PDF", "file": fname,
    }
    if not r["store"]:
        r["store"] = text.strip().splitlines()[0][:30] if text.strip() else ""
    return r


def parse_pdf(path):
    try:
        text = subprocess.run(["pdftotext", "-layout", path, "-"], capture_output=True, text=True, check=True).stdout
    except (OSError, subprocess.CalledProcessError):
        return None
    return parse_pdf_text(text, os.path.basename(path)) if text.strip() else None


def main():
    folder = sys.argv[1]
    out = sys.argv[sys.argv.index("--out") + 1] if "--out" in sys.argv else None
    rows, images, unreadable = [], [], []
    for name in sorted(os.listdir(folder)):
        p = os.path.join(folder, name)
        low = name.lower()
        if low.endswith(".csv"):
            rows += parse_csv(p)
        elif low.endswith(".pdf"):
            r = parse_pdf(p)
            if r:
                rows.append(r)
            else:
                unreadable.append(p)  # 掃描檔沒有文字層 → 當圖片看
        elif low.endswith(IMG):
            images.append(p)
    result = {"rows": rows, "images": images, "unreadable": unreadable}
    s = json.dumps(result, ensure_ascii=False, indent=1)
    if out:
        open(out, "w", encoding="utf-8").write(s)
    print(s)


if __name__ == "__main__":
    main()

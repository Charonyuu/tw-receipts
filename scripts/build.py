"""rows.json → 報帳明細.xlsx + 摘要.html（只用標準庫）。

用法：python3 build.py rows.json --company-id 78220482 --company-name 阿班工作室 --period "2026 年 12 月" --out 輸出資料夾
rows.json 是 list，每筆：date(YYYY-MM-DD) store seller_id buyer_id invoice_no items amount category source file status note
"""
import argparse, datetime, html, json, os, re, sys, zipfile
from xml.sax.saxutils import escape

sys.path.insert(0, os.path.dirname(__file__))
from taxid import valid

CATEGORIES = [  # 順序 = 比對優先序
    ("交通", "高鐵 台鐵 捷運 計程車 車隊 客運 uber 加油 停車 悠遊卡 一卡通 機票 航空 車資 ETC".split()),
    ("餐費", "咖啡 便當 餐 飲 食 麵 飯 茶 早午 拿鐵 美式 披薩 漢堡 小吃 food".split()),
    ("設備", "電腦 筆電 螢幕 滑鼠 鍵盤 集線器 硬碟 耳機 手機 相機 充電 傳輸線 3C 電子".split()),
    ("雲端軟體", "主機 雲端 訂閱 軟體 授權 網域 hosting cloud saas app 月費".split()),
    ("文具雜支", "文具 影印 紙 筆 膠帶 郵資 快遞 雜貨 超市".split()),
]


def guess_category(r):
    text = f"{r.get('store','')} {r.get('items','')}".lower()
    for name, words in CATEGORIES:
        if any(w.lower() in text for w in words):
            return name
    return "其他"


def classify(rows, company_id):
    """回傳 rows（加上 kind：corporate / general / manual、reason、counted）。"""
    seen = set()
    for r in sorted(rows, key=lambda r: not r.get("buyer_id")):  # 重複時保留有買方統編的那筆（照片 vs 載具）
        r["amount"] = int(round(float(r.get("amount") or 0)))
        r["category"] = r.get("category") or guess_category(r)
        reasons, counted = [], True
        status = r.get("status") or ""
        inv = (r.get("invoice_no") or "").replace("-", "").upper()
        if "作廢" in status or "折讓" in status:
            reasons.append(f"發票狀態「{status}」，確認有新發票再報")
            counted = False
        elif inv and inv in seen:
            reasons.append("發票號碼重複（同一張可能匯入兩次）")
            counted = False
        if inv:
            seen.add(inv)
        if not r.get("date") or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", r["date"]):
            reasons.append("日期讀不到或格式不對")
        if r["amount"] <= 0:
            reasons.append("金額讀不到")
        sid, bid = r.get("seller_id") or "", r.get("buyer_id") or ""
        if sid and not valid(sid):
            reasons.append(f"賣方統編 {sid} 檢查碼不符，可能看錯一碼")
        if bid and not valid(bid):
            reasons.append(f"買方統編 {bid} 檢查碼不符")
        elif bid and company_id and bid != company_id:
            reasons.append(f"買方統編 {bid} 不是公司統編 {company_id}")
        if r.get("note_manual"):
            reasons.append(r["note_manual"])
        r["counted"] = counted
        r["reason"] = "；".join(reasons)
        if reasons:
            r["kind"] = "manual"
        elif bid and bid == company_id:
            r["kind"] = "corporate"
        else:
            r["kind"] = "general"
    return rows


def summarize(rows):
    counted = [r for r in rows if r["counted"]]
    corp = [r for r in rows if r["kind"] == "corporate"]
    cats = {}
    for r in counted:
        cats[r["category"]] = cats.get(r["category"], 0) + r["amount"]
    total = sum(r["amount"] for r in counted)
    return {
        "total": total,
        "corporate": sum(r["amount"] for r in corp),
        "corporate_n": len(corp),
        "tax": sum(round(r["amount"] / 21) for r in corp),  # 含稅價 × 5/105
        "general": sum(r["amount"] for r in counted if r["kind"] == "general"),
        "general_n": sum(1 for r in counted if r["kind"] == "general"),
        "manual_counted": sum(r["amount"] for r in counted if r["kind"] == "manual"),
        "manual": [r for r in rows if r["kind"] == "manual"],
        "cats": sorted(cats.items(), key=lambda kv: -kv[1]),
    }


# ---------- xlsx（手寫 OOXML，不靠 openpyxl） ----------
def col(i):
    s = ""
    i += 1
    while i:
        i, m = divmod(i - 1, 26)
        s = chr(65 + m) + s
    return s


def sheet_xml(header, data, widths, total_col=None):
    rows_xml = []
    for ri, row in enumerate([header] + data, start=1):
        cells = []
        for ci, v in enumerate(row):
            ref = f"{col(ci)}{ri}"
            if ri == 1:
                cells.append(f'<c r="{ref}" t="inlineStr" s="1"><is><t>{escape(str(v))}</t></is></c>')
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                cells.append(f'<c r="{ref}" s="2"><v>{v}</v></c>')
            else:
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{escape(str(v or ""))}</t></is></c>')
        rows_xml.append(f'<row r="{ri}">{"".join(cells)}</row>')
    if total_col is not None and data:
        n = len(data) + 1
        c = col(total_col)
        rows_xml.append(f'<row r="{n+1}"><c r="A{n+1}" t="inlineStr" s="1"><is><t>合計</t></is></c>'
                        f'<c r="{c}{n+1}" s="3"><f>SUM({c}2:{c}{n})</f><v>{sum(r[total_col] for r in data)}</v></c></row>')  # 附快取值，預覽器才看得到
    cols = "".join(f'<col min="{i+1}" max="{i+1}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
            f'<cols>{cols}</cols><sheetData>{"".join(rows_xml)}</sheetData></worksheet>')


STYLES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
          '<fonts count="2"><font><sz val="11"/><name val="Microsoft JhengHei"/></font><font><b/><sz val="11"/><name val="Microsoft JhengHei"/></font></fonts>'
          '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
          '<fill><patternFill patternType="solid"><fgColor rgb="FFEEF0EC"/></patternFill></fill></fills>'
          '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>'
          '<cellXfs count="4"><xf/><xf fontId="1" fillId="2" applyFont="1" applyFill="1"/>'
          '<xf numFmtId="3" applyNumberFormat="1"/><xf numFmtId="3" fontId="1" applyNumberFormat="1" applyFont="1"/></cellXfs>'
          '</styleSheet>')


def write_xlsx(path, sheets):
    """sheets: [(name, header, data, widths, total_col)]"""
    ns = "http://schemas.openxmlformats.org"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   f'<Types xmlns="{ns}/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                   '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                   + "".join(f'<Override PartName="/xl/worksheets/sheet{i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(len(sheets)))
                   + '</Types>')
        z.writestr("_rels/.rels",
                   f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{ns}/package/2006/relationships">'
                   f'<Relationship Id="rId1" Type="{ns}/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml",
                   f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="{ns}/spreadsheetml/2006/main" xmlns:r="{ns}/officeDocument/2006/relationships"><sheets>'
                   + "".join(f'<sheet name="{escape(s[0])}" sheetId="{i+1}" r:id="rId{i+1}"/>' for i, s in enumerate(sheets))
                   + '</sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels",
                   f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{ns}/package/2006/relationships">'
                   + "".join(f'<Relationship Id="rId{i+1}" Type="{ns}/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i+1}.xml"/>' for i in range(len(sheets)))
                   + f'<Relationship Id="rId{len(sheets)+1}" Type="{ns}/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
        z.writestr("xl/styles.xml", STYLES)
        for i, (name, header, data, widths, total_col) in enumerate(sheets):
            z.writestr(f"xl/worksheets/sheet{i+1}.xml", sheet_xml(header, data, widths, total_col))


KIND_LABEL = {"corporate": "可報公帳", "general": "一般收據", "manual": "需確認"}
HEADER = ["日期", "店家", "賣方統編", "買方統編", "發票號碼", "品項", "類別", "金額", "分類", "來源", "檔案", "備註"]
WIDTHS = [12, 18, 11, 11, 14, 28, 10, 10, 10, 9, 22, 40]


def row_cells(r):
    return [r.get("date", ""), r.get("store", ""), r.get("seller_id", ""), r.get("buyer_id", ""), r.get("invoice_no", ""),
            r.get("items", ""), r["category"], r["amount"], KIND_LABEL[r["kind"]] + ("" if r["counted"] else "（不計）"),
            r.get("source", ""), r.get("file", ""), r.get("reason") or r.get("note", "")]


def build_xlsx(path, rows, s):
    ordered = sorted(rows, key=lambda r: (r.get("date") or "", r.get("store") or ""))
    write_xlsx(path, [
        ("全部明細", HEADER, [row_cells(r) for r in ordered if r["counted"]], WIDTHS, 7),
        ("可報公帳", HEADER, [row_cells(r) for r in ordered if r["kind"] == "corporate"], WIDTHS, 7),
        ("需人工確認", HEADER, [row_cells(r) for r in ordered if r["kind"] == "manual"], WIDTHS, None),
        ("類別統計", ["類別", "金額", "占比"], [[k, v, f"{v / s['total']:.1%}" if s["total"] else ""] for k, v in s["cats"]], [14, 12, 10], 1),
    ])


# ---------- 摘要 HTML（照 Claude Design 稿 BkPv152cebVfkmxxMdhE1j） ----------
ICONS = {
    "交通": '<rect x="6" y="3" width="12" height="14" rx="3"/><path d="M6 11h12M9 20l-2 2M15 20l2 2"/>',
    "設備": '<rect x="3" y="6" width="18" height="12" rx="1.5"/><path d="M8 21h8M12 18v3"/>',
    "雲端軟體": '<path d="M7 18h10a4 4 0 0 0 .5-8A5.5 5.5 0 0 0 7 9.5 4.3 4.3 0 0 0 7 18z"/>',
    "餐費": '<path d="M5 8h12v5a6 6 0 0 1-12 0zM17 9h1.5a2.5 2.5 0 0 1 0 5H17M9 3v2M13 3v2"/>',
    "文具雜支": '<path d="M15 4l5 5L9 20H4v-5z"/><path d="M13 6l5 5"/>',
    "其他": '<circle cx="12" cy="12" r="8"/><path d="M8 12h8"/>',
}


WARN = '<path d="M12 3l10 18H2z"/><path d="M12 10v5M12 18v.5"/>'
VOID = '<circle cx="12" cy="12" r="9"/><path d="M6 18L18 6"/>'


def n(v):
    return f"{v:,}"


def md(d):
    return f"{int(d[5:7])}/{d[8:10]}" if d and len(d) == 10 else html.escape(d or "—")


def svg(paths, color="#16181D", w=1.6, size=20):
    return f'<svg width="{size}" height="{size}" viewBox="0 0 24 24" fill="none" stroke="{color}" stroke-width="{w}" aria-hidden="true">{paths}</svg>'


def build_html(path, rows, s, company_name, company_id, period, xlsx_name):
    e = html.escape
    src = {}
    for r in rows:
        src[r.get("source", "其他")] = src.get(r.get("source", "其他"), 0) + 1
    src_txt = "、".join(f"{k} {v}" for k, v in src.items())
    now = datetime.datetime.now().strftime("%Y/%m/%d %H:%M")
    total = s["total"] or 1
    cat_rows = "".join(
        f'<div class="cat"><div class="cn">{svg(ICONS.get(k, ICONS["其他"]))}{e(k)}</div>'
        f'<div class="bar"><div style="width:{v / total * 100:.1f}%"></div></div>'
        f'<div class="mono cv">{n(v)} <span class="mute">{v / total:.1%}</span></div></div>' for k, v in s["cats"])
    corp = sorted([r for r in rows if r["kind"] == "corporate"], key=lambda r: r.get("date") or "")
    corp_rows = "".join(
        f'<tr><td class="mono">{md(r.get("date"))}</td><td>{e(r.get("store",""))}</td><td class="mono">{e(r.get("seller_id",""))}</td>'
        f'<td class="mono">{e(r.get("invoice_no",""))}</td><td>{e(r.get("items",""))}</td><td>{e(r["category"])}</td>'
        f'<td class="mute">{e(r.get("source",""))}</td><td class="mono r">{n(r["amount"])}</td></tr>' for r in corp) \
        or '<tr><td colspan="8" class="mute">這期沒有打公司統編的發票。</td></tr>'
    manual_items = "".join(
        f'<div class="mi">{svg(WARN if r["counted"] else VOID, "#B45309", 1.8, 22)}'
        f'<div class="mt"><strong>{e(r.get("store") or "（店家不明）")}・{md(r.get("date"))}・<span class="mono">NT${n(r["amount"])}</span></strong>'
        f'<span>{e(r["reason"])}{("。檔案：" + e(r["file"])) if r.get("file") else ""}</span></div>'
        f'<span class="mute sm">{"已計入總額" if r["counted"] else "未計入總額"}</span></div>' for r in s["manual"]) \
        or '<p class="mute">沒有要人工確認的單據。</p>'
    reasons = {}
    for r in s["manual"]:
        k = "作廢／重複" if not r["counted"] else ("統編檢查碼不符" if "檢查碼" in r["reason"] else "其他")
        reasons[k] = reasons.get(k, 0) + 1
    t = s["total"]
    seg = lambda v, c: f'<div style="flex:{v};background:{c}"></div>' if v else ""
    page = f"""<!doctype html>
<html lang="zh-Hant-TW"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{e(period)}報帳摘要</title>
<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;500;700;900&family=IBM+Plex+Mono:wght@400;500;600&display=swap" rel="stylesheet">
<style>
body{{margin:0;background:#F4F5F3;font-family:'Noto Sans TC',system-ui,sans-serif;color:#16181D}}
.wrap{{max-width:1120px;margin:0 auto;padding:48px 24px 64px;display:flex;flex-direction:column;gap:28px}}
.mono{{font-family:'IBM Plex Mono',ui-monospace,monospace;font-feature-settings:'tnum'}}
.mute{{color:#5F6670}} .sm{{font-size:13px}} .r{{text-align:right}}
header{{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:flex-end;gap:16px}}
h1{{margin:0;font-size:40px;font-weight:900}} h2{{margin:0;font-size:20px}}
.btn{{display:inline-flex;align-items:center;gap:8px;height:44px;padding:0 18px;border-radius:999px;background:#16181D;color:#fff;text-decoration:none;font-size:14px}}
.card{{background:#fff;padding:28px 32px;display:flex;flex-direction:column;gap:14px}}
.hero{{display:flex;flex-wrap:wrap;gap:20px}}
.total{{flex:1 1 380px;position:relative;padding-bottom:44px}}
.side{{flex:1 1 260px;display:flex;flex-direction:column;gap:20px}} .side .card{{flex:1;gap:8px}}
.big{{font-size:64px;font-weight:600;line-height:1}} .mid{{font-size:34px;font-weight:600}}
.legend{{display:flex;flex-wrap:wrap;gap:16px;font-size:13px;color:#5F6670}} .legend i{{width:8px;height:8px;display:inline-block;margin-right:6px}}
.cat{{display:flex;align-items:center;gap:14px;flex-wrap:wrap}} .cn{{width:112px;display:flex;align-items:center;gap:8px;font-size:15px}}
.bar{{flex:1 1 300px;height:14px;background:#F0F1EE}} .bar div{{height:100%;background:#16181D}} .cv{{width:150px;text-align:right;font-size:15px}}
@media (max-width:600px){{.cn{{flex:1}} .cv{{width:auto}} .bar{{order:3;flex-basis:100%}}}}
table{{width:100%;min-width:860px;border-collapse:separate;border-spacing:0;font-size:14px}}
th{{font-weight:500;color:#5F6670;text-align:left;padding:10px 12px;border-bottom:1px solid #DADDD8;font-size:12px}}
td{{padding:14px 12px;border-bottom:1px solid #ECEEEA;vertical-align:top}} tbody tr:last-child td{{border-bottom:0}}
tfoot td{{border-top:1px solid #16181D;border-bottom:0;font-weight:700}}
.mi{{display:flex;gap:16px;align-items:flex-start;padding:16px 0;border-bottom:1px solid #ECEEEA;flex-wrap:wrap}} .mi:last-child{{border-bottom:0}}
.mt{{flex:1 1 400px;display:flex;flex-direction:column;gap:4px;font-size:14px;color:#3F454D}} .mt strong{{font-size:15px;color:#16181D}}
footer{{display:flex;justify-content:space-between;flex-wrap:wrap;gap:8px;font-size:12px;color:#5F6670}}
</style></head><body><div class="wrap">
<header><div style="display:flex;flex-direction:column;gap:8px">
<div class="sm mute" style="display:flex;align-items:center;gap:8px">{svg('<path d="M5 3h14v18l-2.3-1.5L14.3 21 12 19.5 9.7 21l-2.4-1.5L5 21z"/><path d="M8.5 8h7M8.5 11.5h7M8.5 15h4"/>', size=18)}
<span>tw-receipts・{e(company_name)}・統編 <span class="mono">{e(company_id)}</span></span></div>
<h1>{e(period)}報帳摘要</h1>
<p class="mute" style="margin:0;font-size:15px">{len(rows)} 張單據：{e(src_txt)}｜產生於 {now}</p></div>
<a class="btn" href="{e(xlsx_name)}">{svg('<path d="M12 4v11M7 10l5 5 5-5M5 20h14"/>', "currentColor", 1.8, 16)}{e(xlsx_name)}</a></header>
<section class="hero"><div class="card total"><span class="mute" style="font-size:14px">本期報帳總額（不含作廢、重複）</span>
<div style="display:flex;align-items:baseline;gap:10px"><span style="font-size:20px;font-weight:500">NT$</span><span class="mono big">{n(t)}</span></div>
<div style="display:flex;gap:6px;height:8px;margin-top:8px">{seg(s["corporate"], "#0E6B57")}{seg(s["general"], "#9AA39C")}{seg(s["manual_counted"], "#B45309")}</div>
<div class="legend"><span><i style="background:#0E6B57"></i>可報公帳 {n(s["corporate"])}</span><span><i style="background:#9AA39C"></i>一般收據 {n(s["general"])}</span><span><i style="background:#B45309"></i>待確認 {n(s["manual_counted"])}</span></div>
<svg style="position:absolute;left:0;bottom:-11px;width:100%;height:12px" viewBox="0 0 400 12" preserveAspectRatio="none" aria-hidden="true"><path d="M0 0H400V2{''.join(f'L{400 - 10 * (i + 1)} {12 if i % 2 == 0 else 2}' for i in range(40))}Z" fill="#fff"/></svg></div>
<div class="side"><div class="card"><span class="mute" style="font-size:14px">可報公帳（買方統編相符）</span><span class="mono mid" style="color:#0E6B57">NT${n(s["corporate"])}</span>
<span class="sm mute">{s["corporate_n"]} 張・可扣抵進項稅額約 <span class="mono">NT${n(s["tax"])}</span></span></div>
<div class="card" style="box-shadow:inset 0 0 0 1px #E8C9A8"><span class="mute" style="font-size:14px">需人工確認</span><span class="mono mid" style="color:#B45309">{len(s["manual"])} 張</span>
<span class="sm mute">{e("、".join(f"{k} {v}" for k, v in reasons.items()) or "全部讀得到")}</span></div></div></section>
<section class="card"><h2>類別</h2><div style="display:flex;flex-direction:column;gap:14px">{cat_rows}</div></section>
<section class="card"><div style="display:flex;justify-content:space-between;align-items:baseline;flex-wrap:wrap;gap:8px"><h2>可報公帳清單</h2>
<span class="sm mute">買方統編 = {e(company_id)}，賣方統編檢查碼通過</span></div>
<div style="overflow-x:auto"><table><thead><tr><th style="width:10%">日期</th><th style="width:16%">店家</th><th style="width:11%">賣方統編</th><th style="width:13%">發票號碼</th><th style="width:20%">品項</th><th style="width:10%">類別</th><th style="width:8%">來源</th><th style="width:12%" class="r">金額</th></tr></thead>
<tbody>{corp_rows}</tbody><tfoot><tr><td>合計</td><td colspan="6"></td><td class="mono r">{n(s["corporate"])}</td></tr></tfoot></table></div>
<p class="sm mute" style="margin:0">其餘 {s["general_n"]} 張一般收據（沒有公司統編）共 NT${n(s["general"])}，列在 Excel「全部明細」分頁。</p></section>
<section class="card"><h2>需人工確認</h2><div>{manual_items}</div></section>
<footer><span>CSV、PDF 在這台電腦解析；發票照片由 Claude 讀取。</span><span>統編檢查碼依財政部 2023 新制（可被 5 整除）</span></footer>
</div></body></html>"""
    with open(path, "w", encoding="utf-8") as f:
        f.write(page)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("rows")
    ap.add_argument("--company-id", default="")
    ap.add_argument("--company-name", default="")
    ap.add_argument("--period", default="")
    ap.add_argument("--out", default=".")
    a = ap.parse_args()
    if a.company_id and not valid(a.company_id):
        sys.exit(f"公司統編 {a.company_id} 檢查碼不符，請確認")
    rows = classify(json.load(open(a.rows, encoding="utf-8")), a.company_id)
    s = summarize(rows)
    os.makedirs(a.out, exist_ok=True)
    xlsx = "報帳明細.xlsx"
    build_xlsx(os.path.join(a.out, xlsx), rows, s)
    build_html(os.path.join(a.out, "摘要.html"), rows, s, a.company_name, a.company_id, a.period, xlsx)
    print(json.dumps({"total": s["total"], "corporate": s["corporate"], "corporate_n": s["corporate_n"], "tax": s["tax"],
                      "manual": [(r.get("store"), r["reason"]) for r in s["manual"]], "out": os.path.abspath(a.out)},
                     ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()

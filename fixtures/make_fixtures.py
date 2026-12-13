"""產生測試用假單據（店家、統編都是虛構）：3 張發票照片 + 1 份 PDF 收據。載具 CSV 是手寫的 carrier.csv。
用法：python3 make_fixtures.py   （輸出到 ./inbox/）
"""
import os, random, subprocess, tempfile
from PIL import Image, ImageDraw, ImageFilter, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "inbox")
FONT = "/System/Library/Fonts/STHeiti Medium.ttc"
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"


def f(size):
    return ImageFont.truetype(FONT, size)


def einvoice(path, store, seller, buyer, no, date, time, items, total, tilt):
    """電子發票證明聯（熱感紙）拍照的樣子。"""
    w, h = 460, 900
    paper = Image.new("RGB", (w, h), (250, 249, 245))
    d = ImageDraw.Draw(paper)
    y = 30
    d.text((w // 2, y), store, font=f(30), fill=(20, 20, 20), anchor="mt"); y += 50
    d.text((w // 2, y), "電子發票證明聯", font=f(36), fill=(10, 10, 10), anchor="mt"); y += 52
    d.text((w // 2, y), "115年11-12月", font=f(34), fill=(10, 10, 10), anchor="mt"); y += 50
    d.text((w // 2, y), no, font=f(34), fill=(10, 10, 10), anchor="mt"); y += 56
    d.text((30, y), f"{date} {time}", font=f(20), fill=(30, 30, 30))
    d.text((300, y), "格式 25", font=f(20), fill=(30, 30, 30)); y += 30
    d.text((30, y), f"隨機碼 {random.randint(1000, 9999)}", font=f(20), fill=(30, 30, 30))
    d.text((250, y), f"總計 {total}", font=f(20), fill=(30, 30, 30)); y += 30
    d.text((30, y), f"賣方 {seller}", font=f(20), fill=(30, 30, 30))
    if buyer:
        d.text((250, y), f"買方 {buyer}", font=f(20), fill=(30, 30, 30))
    y += 40
    x = 40  # 一維條碼（裝飾）
    while x < w - 40:
        bw = random.choice((2, 3, 5))
        d.rectangle((x, y, x + bw, y + 60), fill=(15, 15, 15)); x += bw + random.choice((2, 3, 4))
    y += 80
    for qx in (50, 250):  # 兩個 QR（裝飾）
        for i in range(21):
            for j in range(21):
                if random.random() < 0.5 or i < 7 and j < 7:
                    d.rectangle((qx + i * 7, y + j * 7, qx + i * 7 + 6, y + j * 7 + 6), fill=(15, 15, 15))
    y += 170
    d.line((20, y, w - 20, y), fill=(120, 120, 120)); y += 16
    d.text((30, y), "交易明細", font=f(22), fill=(30, 30, 30)); y += 34
    for name, qty, price in items:
        d.text((30, y), name, font=f(22), fill=(30, 30, 30))
        d.text((w - 30, y), f"{qty} x {price}  {qty * price}", font=f(22), fill=(30, 30, 30), anchor="ra"); y += 32
    d.text((w - 30, y + 6), f"合計 {total}", font=f(26), fill=(10, 10, 10), anchor="ra")
    bg = Image.new("RGB", (w + 220, h + 200), (92, 84, 74))  # 木頭桌面
    bg.paste(paper.rotate(tilt, expand=True, fillcolor=(92, 84, 74)), (110, 60))
    bg.filter(ImageFilter.GaussianBlur(0.6)).save(path, quality=88)


def receipt(path):
    """傳統三聯式收據，統編故意寫錯一碼（41403729 → 41403728）。"""
    w, h = 820, 520
    im = Image.new("RGB", (w, h), (252, 250, 240))
    d = ImageDraw.Draw(im)
    d.rectangle((20, 20, w - 20, h - 20), outline=(170, 60, 60), width=3)
    d.text((w // 2, 44), "斗大文具  統一發票（三聯式）", font=f(34), fill=(170, 60, 60), anchor="mt")
    d.text((40, 110), "買受人：阿班工作室", font=f(24), fill=(30, 30, 90))
    d.text((40, 150), "統一編號：78220482", font=f(24), fill=(30, 30, 90))
    d.text((470, 110), "中華民國 115 年 12 月 11 日", font=f(24), fill=(30, 30, 90))
    d.text((470, 150), "發票號碼 RV-55102233", font=f(24), fill=(30, 30, 90))
    d.line((40, 200, w - 40, 200), fill=(170, 60, 60), width=2)
    for i, (n, q, p) in enumerate([("A4 影印紙", 2, 120), ("便利貼", 3, 35)]):
        d.text((60, 220 + i * 40), n, font=f(26), fill=(30, 30, 90))
        d.text((w - 60, 220 + i * 40), f"{q} x {p} = {q * p}", font=f(26), fill=(30, 30, 90), anchor="ra")
    d.text((60, 330), "銷售額 329  營業稅 16  總計 345", font=f(28), fill=(30, 30, 90))
    d.text((60, 400), "賣方統一編號：41403728", font=f(26), fill=(30, 30, 90))
    d.ellipse((620, 360, 760, 480), outline=(200, 40, 40), width=4)
    d.text((690, 420), "發票專用章", font=f(20), fill=(200, 40, 40), anchor="mm")
    im.rotate(-2, expand=True, fillcolor=(80, 80, 80)).save(path, quality=88)


PDF_HTML = """<!doctype html><html lang="zh-Hant"><meta charset="utf-8"><body style="font-family:'PingFang TC',sans-serif;padding:40px">
<h2>雲朵主機股份有限公司　電子發票證明聯</h2>
<p>發票號碼：RU-21550307<br>發票日期：2026-12-01<br>賣方統一編號：72569631<br>買方統一編號：78220482<br>買受人：阿班工作室</p>
<table border="1" cellpadding="6" style="border-collapse:collapse"><tr><th>品名</th><th>數量</th><th>單價</th><th>金額</th></tr>
<tr><td>雲端主機 12 月月費</td><td>1</td><td>1,000</td><td>1,000</td></tr></table>
<p>銷售額合計：1,000<br>營業稅：50<br>總計：1,050</p></body></html>"""


def pdf(path):
    with tempfile.NamedTemporaryFile("w", suffix=".html", delete=False, encoding="utf-8") as t:
        t.write(PDF_HTML)
    subprocess.run([CHROME, "--headless", "--disable-gpu", "--no-pdf-header-footer", f"--print-to-pdf={path}", t.name],
                   check=True, capture_output=True)
    os.unlink(t.name)


if __name__ == "__main__":
    random.seed(3)
    os.makedirs(OUT, exist_ok=True)
    einvoice(f"{OUT}/IMG_2033.jpg", "光華電腦", "17874421", "78220482", "RT-40028816", "2026-12-05", "14:22:08",
             [("USB-C 集線器", 1, 1280)], 1280, 3)
    einvoice(f"{OUT}/IMG_2038.jpg", "好飽便當", "84641177", "78220482", "RT-40031502", "2026-12-09", "11:48:51",
             [("會議便當", 8, 95)], 760, -4)
    receipt(f"{OUT}/IMG_2041.jpg")
    pdf(f"{OUT}/雲朵主機_202612.pdf")
    print("ok", sorted(os.listdir(OUT)))

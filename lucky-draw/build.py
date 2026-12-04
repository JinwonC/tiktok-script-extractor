"""Build the lucky-draw page from a buyers spreadsheet.

Usage: python3 build.py <buyers.xlsx> "<period label>" "<draw date label>" [out/index.html]

The spreadsheet needs these columns in its first sheet:
  구매자 Username, 닉네임, 구매액($, 할인후), 주
Entries = floor(구매액 / 100), capped at CAP. The output embeds buyer data, so it is git-ignored.
"""
import base64, json, re, sys
from pathlib import Path
import openpyxl

CAP = 10
src, period, drawdate = sys.argv[1], sys.argv[2], sys.argv[3]
out = Path(sys.argv[4] if len(sys.argv) > 4 else Path(__file__).parent / "out" / "index.html")

ws = openpyxl.load_workbook(src, data_only=True).active
rows = ws.iter_rows(values_only=True)
head = [str(h).strip() if h else "" for h in next(rows)]
col = {name: head.index(name) for name in ["구매자 Username", "닉네임", "구매액($, 할인후)", "주"]}

buyers = []
for r in rows:
    u = r[col["구매자 Username"]]
    if not u:
        continue
    buyers.append({"u": str(u), "n": r[col["닉네임"]] or "", "amt": float(r[col["구매액($, 할인후)"]] or 0), "st": r[col["주"]] or ""})

key = re.sub(r"[^0-9A-Za-z]+", "-", Path(src).stem).strip("-")
html = (Path(__file__).parent / "template.html").read_text(encoding="utf-8")
html = html.replace("__DATA__", json.dumps(buyers, ensure_ascii=False)).replace("__PERIOD__", period).replace("__KEY__", key).replace("__DRAWDATE__", drawdate).replace("__CAP__", str(CAP))
html = html.replace("__HERO__", base64.b64encode((Path(__file__).parent / "assets" / "hero.jpg").read_bytes()).decode())
out.parent.mkdir(parents=True, exist_ok=True)
out.write_text(html, encoding="utf-8")
print(f"{len(buyers)} buyers, {sum(min(CAP, int(b['amt'] // 100)) for b in buyers)} tickets -> {out}")

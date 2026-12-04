"""把 Claude 成品的 index.html 加上 shim.js，產生 Apps Script 用的 Index.html。
用法：python3 build.py
"""
from pathlib import Path
here = Path(__file__).parent
page = (here.parent / "artifact" / "index.html").read_text(encoding="utf-8")
shim = (here / "shim.js").read_text(encoding="utf-8")
marker = '<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/'
assert page.count(marker) == 1
page = page.replace(marker, "<script>\n" + shim + "</script>\n" + marker)
page = page.replace("只有你（此頁擁有者）看得到這個總覽。其他人只看得到自己填的表單。",
                    "只有你（網站擁有者，登入 Google）看得到這個總覽。填表的人只看得到自己在這台裝置填的表單。")
out = '<!DOCTYPE html>\n<html lang="zh-Hant"><head><base target="_top"><meta charset="utf-8"></head><body>\n' + page + "\n</body></html>\n"
(here / "Index.html").write_text(out, encoding="utf-8")
print("Index.html", len(out), "bytes")

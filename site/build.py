"""把 Claude 成品的 index.html 加上 shim.js，產生 Apps Script 用的 Index.html。
用法：python3 build.py
"""
from pathlib import Path
here = Path(__file__).parent
page = (here.parent / "artifact" / "index.html").read_text(encoding="utf-8")
shim = (here / "shim.js").read_text(encoding="utf-8")
marker = '<script async src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/'
assert page.count(marker) == 1
page = page.replace(marker, "<script>\n" + shim + "</script>\n" + marker)
# Word 範本（約 6 萬字）不放在網頁裡，改存成 WordTpl.gs，匯出 Word 時才向伺服器拿，進網頁比較快
import re as _re
_m = _re.search(r"const WORD_TPL=\[(.*?)\]\.join\(\"\"\);", page, _re.S)
assert _m, "找不到 WORD_TPL"
_b64 = "".join(_re.findall(r'"([^"]*)"', _m.group(1))).replace("\\/", "/")
page = page[:_m.start()] + "let WORD_TPL=null;" + page[_m.end():]
_load = "if(!tplZip)tplZip=await JSZip.loadAsync(WORD_TPL,{base64:true});"
assert page.count(_load) == 1
page = page.replace(_load, "if(!tplZip){if(!WORD_TPL)WORD_TPL=await new Promise((ok,no)=>google.script.run.withSuccessHandler(ok).withFailureHandler(no).getWordTpl());tplZip=await JSZip.loadAsync(WORD_TPL,{base64:true})}")
(here / "WordTpl.gs").write_text("/** Word 匯出範本（由 build.py 產生，請勿手改）：base64 的 .docx。 */\nfunction getWordTpl() {\n  return '" + _b64 + "';\n}\n", encoding="utf-8")
page = page.replace("只有你（此頁擁有者）看得到這個總覽。其他人只看得到自己填的表單。",
                    "只有管理員（你和被你共用資料試算表的帳號）看得到這個總覽。填表的人只看得到所選住民的表單。")
page = page.replace("分享這個頁面給填表的人，他們送出後會即時出現在這裡。", "把填表網址給填表的人，他們送出後會出現在這裡。")
# 檢查：Apps Script 輸出網頁時會把每行「//」之後當註解刪掉，
# 所以 script 裡的字串不能出現字面「//」（網址寫成 https:\/\/…，斜線寫成 \/）
import re
for blk in re.findall(r"<script>(.*?)</script>", page, re.S):
    for no, line in enumerate(blk.split("\n"), 1):
        for m in re.finditer(r"//", line):
            before = line[:m.start()]
            if before.strip() == "" or before.endswith((" ", "\t", ";", "}", "{", ",")) and (before.count('"') - before.count('\\"')) % 2 == 0 and before.count("'") % 2 == 0:
                continue  # 正常的註解
            raise SystemExit("script 裡有字面「//」，Apps Script 會把它後面刪掉：" + line.strip()[:120])
out = '<!DOCTYPE html>\n<html lang="zh-Hant"><head><base target="_top"><meta charset="utf-8"></head><body>\n' + page + "\n</body></html>\n"
(here / "Index.html").write_text(out, encoding="utf-8")
print("Index.html", len(out), "bytes")

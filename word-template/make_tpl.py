"""把範本 docx 轉成「第一部：個別化住民服務計畫」的空白套印範本。

用法：python3 make_tpl.py <原始範本.docx> <輸出.docx> [index.html]

- 給了 index.html 時，會把範本的 base64 寫進頁面的 WORD_TPL，每段 500 字分行串接
  （每段 500 字，斜線寫成 \\/：Apps Script 輸出網頁時會把「//」之後當註解刪掉）。

- 只保留第一部（表 0–17 與第一節的版面設定、頁首頁尾），版面、字型、顏色、欄寬完全沿用原檔。
- 原檔裡住民的內容全部換成 {{代號|預設}} 標記，網頁匯出時再填入；預設是原檔的空白底線。
- {{@組.欄}} 的段落會依資料重複（例如備註條列）；{{%p.欄}} 的表格列會依護理問題重複。
- 拿掉縮圖，避免殘留原住民資料。輸出後會檢查不可有原住民的姓名等字樣。
"""
import sys, zipfile, copy, re
from lxml import etree

SRC, OUT = sys.argv[1], sys.argv[2]
HTML = sys.argv[3] if len(sys.argv) > 3 else None
WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W = '{%s}' % WNS
XMLSPACE = '{http://www.w3.org/XML/1998/namespace}space'

zin = zipfile.ZipFile(SRC)
doc = etree.fromstring(zin.read('word/document.xml'))
body = doc.find(W + 'body')
kids = list(body)

# ---- 只留第一部 ----
tcount = 0; cut = None
for i, el in enumerate(kids):
    if el.tag == W + 'tbl': tcount += 1
    sp = el.find('.//' + W + 'sectPr')
    if el.tag == W + 'p' and sp is not None and tcount == 18:
        cut = i; first_sect = sp; break
assert cut is not None
for el in kids[cut:]:
    body.remove(el)
body.append(first_sect)

tbls = body.findall(W + 'tbl')
assert len(tbls) == 18


def rows(t): return t.findall(W + 'tr')
def cells(tr): return tr.findall(W + 'tc')
def paras(tc): return tc.findall(W + 'p')
def runs(p): return [r for r in p.findall(W + 'r') if ''.join(x.text or '' for x in r.iter(W + 't'))]
def P(t, r, c, p): return paras(cells(rows(tbls[t])[r])[c])[p]


def setrun(r, text):
    for ch in list(r):
        if ch.tag != W + 'rPr': r.remove(ch)
    t = etree.SubElement(r, W + 't'); t.text = text; t.set(XMLSPACE, 'preserve')


def setcolor(r, val):
    rp = r.find(W + 'rPr'); c = rp.find(W + 'color')
    if c is not None: c.set(W + 'val', val)


def val(p, *tokens, idx=None):
    """把段落裡的值（標籤後面那段）換成標記。預設換第 2、4、6… 段文字。"""
    rs = runs(p)
    if idx is None: idx = [0] if len(rs) == 1 else list(range(1, len(rs), 2))
    assert len(idx) >= len(tokens), (len(rs), tokens)
    for i, tok in zip(idx, tokens): setrun(rs[i], tok)
    for i in idx[len(tokens):]: setrun(rs[i], '')


def drop_paras(tc, start):
    for p in paras(tc)[start:]: tc.remove(p)


def note_cell(t):
    """右欄「異動／專業補強備註」：第 1 段標題，第 2 段改成可重複的條列。"""
    tc = cells(rows(tbls[t])[1])[1]
    val(paras(tc)[1], '• {{@n%d.t}}' % t, idx=[0])
    drop_paras(tc, 2)


# 表頭
val(P(1, 0, 0, 0), '{{h.planType}}')
val(P(1, 0, 1, 0), '{{h.period|____ 個月}}')
val(P(1, 0, 2, 0), '{{h.planDate|____年__月__日}}')
val(P(1, 0, 3, 0), '{{h.nextReview|____年__月__日}}')
# 一、基本資訊
B = '____________'
for (r, c), tok in {
    (1, 0): '{{r.name|%s}}' % B, (1, 1): '{{r.age|___ 歲}}', (1, 2): '{{r.gender}}', (1, 3): '{{r.bed|%s}}' % B,
    (2, 0): '{{s1.height|___ 公分}}', (2, 1): '{{s1.weight|___ 公斤}}', (2, 2): '{{s1.bmi|___}}', (2, 3): '{{s1.welfare|%s}}' % B,
    (3, 0): '{{r.religion|%s}}' % B, (3, 1): '{{r.language|%s}}' % B, (3, 2): '{{s1.disab}}', (3, 3): '{{s1.contact|%s}}' % B,
    (4, 0): '{{s1.diseases|%s}}' % B, (4, 1): '{{s1.phone|%s}}' % B,
}.items():
    val(P(2, r, c, 0), tok)
fam = P(2, 5, 0, 0)
val(fam, '{{s1.family|（主要決策家屬、居住地及探訪支援情形）}}')
setcolor(runs(fam)[1], '1F2937')
# 二、服務目標
val(P(3, 1, 0, 0), '{{s2.goal}}', idx=[0])
note_cell(3)
# 三、照護風險警示：風險條列可重複
tc = cells(rows(tbls[4])[1])[0]
val(paras(tc)[0], '{{@risk.l}}', '{{@risk.v}}', idx=[0, 1])
drop_paras(tc, 1)
tc = cells(rows(tbls[4])[1])[1]
p1 = paras(tc)[1]
val(p1, '• 過敏史／藥物反應：{{s3.allergy}}', idx=[0])
extra = copy.deepcopy(p1); val(extra, '• {{@n4.t}}', idx=[0]); tc.append(extra)
# 四～十二：照護目標＋各行勾選
LINES = {
    5: [['{{s4.dementia}}', '{{s4.conscious}}'], ['{{s4.comm}}']],
    6: [['{{s5.activity}}', '{{s5.mobAid}}', '{{s5.knee}}'], ['{{s5.strength}}'], ['{{s5.transfer}}']],
    7: [['{{s6.l1}}'], ['{{s6.l2}}'], ['{{s6.l3}}'], ['{{s6.l4}}']],
    8: [['{{s7.l1}}'], ['{{s7.l2}}']],
    9: [['{{s8.risk}}', '{{s8.aids}}'], ['{{s8.relief}}'], ['{{s8.skin}}']],
    10: [['{{s9.l1}}'], ['{{s9.l2}}'], ['{{s9.l3}}']],
    11: [['{{s10.l1}}'], ['{{s10.l2}}']],
    12: [['{{s11.l1}}'], ['{{s11.l2}}']],
    13: [['{{s12.scale}}'], ['{{s12.abn}}'], ['{{s12.strat}}']],
}
for t, lines in LINES.items():
    sid = 's%d' % (t - 1)
    val(P(t, 1, 0, 0), '{{%s.goal}}' % sid)
    for i, toks in enumerate(lines): val(P(t, 1, 0, i + 1), *toks)
    note_cell(t)
# 十三、附加備註
p = P(14, 1, 0, 0)
val(p, '{{s13.special}}', idx=[0])
np_ = copy.deepcopy(p); val(np_, '{{s13.note}}', idx=[0]); cells(rows(tbls[14])[1])[1].append(np_)
# 十四、特殊護理計畫類別：勾選時用原檔的粗體棕色，未勾選用一般字
on_r = runs(P(15, 1, 1, 0))[0]; off_r = runs(P(15, 1, 2, 0))[0]
i = 0
for r in (1, 2, 3):
    for c in (1, 2, 3):
        p = P(15, r, c, 0)
        for x in runs(p): p.remove(x)
        a = copy.deepcopy(on_r); setrun(a, '{{cOn.%d}}' % i); p.append(a)
        b = copy.deepcopy(off_r); setrun(b, '{{cOff.%d}}' % i); p.append(b)
        i += 1
# 護理問題明細：第 1 列可重複，刪掉第 2 列，保留「其他新增問題」空白列
pr = rows(tbls[16])
val(P(16, 1, 0, 0), '【問題{{%p.n}}：{{%p.title}}】{{%p.steps}}', idx=[0])
val(P(16, 1, 1, 0), '{{%p.period|____}}', idx=[0])
val(P(16, 1, 2, 0), '{{%p.evalDate|____/__/__}}', idx=[0])
val(P(16, 1, 3, 0), '{{%p.result}}', idx=[0])
tbls[16].remove(pr[2])
# 十五、簽核
SIG = {(1, 0): 'director', (1, 1): 'nurse', (1, 2): 'social', (2, 0): 'aide', (2, 1): 'diet'}
for (r, c), k in SIG.items():
    val(P(17, r, c, 1), '簽署：{{s15.%s|____________________}}' % k, idx=[0])
    val(P(17, r, c, 2), '日期：{{s15.%sDate|____ 年 __ 月 __ 日}}' % k, idx=[0])
val(P(17, 2, 2, 1), '簽署：{{s15.family|_____________}}（關係：{{s15.relation|______}}）', idx=[0])
val(P(17, 2, 2, 2), '日期：{{s15.familyDate|____ 年 __ 月 __ 日}}', idx=[0])

docxml = etree.tostring(doc, xml_declaration=True, encoding='UTF-8', standalone=True)

# ---- 打包 ----
zout = zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED)
for item in zin.infolist():
    n = item.filename
    if n == 'docProps/thumbnail.jpeg': continue
    data = zin.read(n)
    if n == 'word/document.xml': data = docxml
    elif re.match(r'word/header\d\.xml', n):
        s = data.decode('utf8')
        s = re.sub(r'（個案：[^）<]*）', '（個案：{{r.name|________}}）', s)
        data = s.encode('utf8')
    elif n == '_rels/.rels':
        data = re.sub(rb'<Relationship [^>]*thumbnail[^>]*/>', b'', data)
    elif n == '[Content_Types].xml':
        data = re.sub(rb'<Default Extension="jpeg"[^>]*/>', b'', data)
    elif n == 'docProps/core.xml':
        data = re.sub(rb'<dc:creator>[^<]*</dc:creator>', b'<dc:creator></dc:creator>', data)
        data = re.sub(rb'<dc:description>[^<]*</dc:description>', b'<dc:description></dc:description>', data)
    zout.writestr(item, data)
zout.close()

# ---- 檢查：不可殘留原住民的資料 ----
z = zipfile.ZipFile(OUT)
alltext = ''.join(z.read(n).decode('utf8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
for bad in ['何溫', '秀鳳', '高血壓、糖尿病、頭暈', '156 公分', '52.4', '攪打餐（控糖原則）']:
    assert bad not in alltext, bad
print('ok', OUT, sum(i.compress_size for i in z.infolist()), 'bytes compressed')

# ---- 寫進網頁的 WORD_TPL（每段 500 字）----
if HTML:
    import base64
    b = base64.b64encode(open(OUT, 'rb').read()).decode()
    # Apps Script 會把每行「//」之後當註解刪掉，所以「/」一律寫成「\\/」（JS 讀到的內容不變）
    js = 'const WORD_TPL=[\n' + ',\n'.join('"%s"' % b[i:i + 500].replace('/', '\\/') for i in range(0, len(b), 500)) + '\n].join("");'
    page = open(HTML, encoding='utf8').read()
    page, n = re.subn(r'const WORD_TPL=(?:"[^"]*"|\[[^\]]*\]\.join\(""\));', lambda m: js, page)
    assert n == 1, 'index.html 裡找不到 WORD_TPL'
    open(HTML, 'w', encoding='utf8').write(page)
    print('updated WORD_TPL in', HTML)

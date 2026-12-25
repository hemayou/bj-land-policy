"""检查分类、文件编号、文字、官方链接、附件和汇编页序。"""
from pathlib import Path as P
from lxml import etree as ET
import os, re, zipfile as zf, json, fitz, hashlib, csv, difflib
os.chdir(P(__file__).resolve().parents[1])
d=P('deliverables')
s=P('sources')
def tab(name):return list(csv.DictReader((s/(name+'.tsv')).open(),delimiter='\t'))
def norm(t):return re.sub(r'\s+','',t)
def sha(f):return hashlib.sha256(f.read_bytes()).hexdigest()
urls=json.loads((s/'链接.json').read_text())
assert len(urls)==len(set(urls.values()))==46
catalog=tab('目录')
assert [int(c['编号']) for c in catalog]==list(range(1,41))
rows=tab('分类')
assert [r['代码'] for r in rows]==('A11 A12 A21 A22 A31 A32 A33 A34 A35 A41 A42 A51 A52 A53 A54 A59 A61 A62 A63 A64 A69 A7 A8 A9').split()
assert [len(tab(k)) for k in ['混合','供地']]==[16,9]
doc=fitz.open(next(d.glob('*报告.pdf')))
assert len(doc)==14 and len(doc.get_toc())==22
assert {a['uri'] for p in doc for a in p.get_links()}==set(urls.values())
with zf.ZipFile(next(d.glob('*.docx'))) as z:
 assert z.testzip() is None
 x=ET.fromstring(z.read('word/document.xml'))
 assert len(x.xpath('//*[local-name()="pStyle"]'))==22
 assert len(x.xpath('//*[local-name()="tbl"]'))==10
 assert set(urls.values())=={v.get('Target') for v in ET.fromstring(z.read('word/_rels/document.xml.rels')) if v.get('TargetMode')=='External'}
 w=norm(''.join(x.itertext()))
 for q in ('"',"'","/Users/","file://","PPT"):assert q not in w
 assert w.count('“')==w.count('”') and w.count('‘')==w.count('’')
 for r in rows:assert r['原标准名称'] in w
 for r in catalog:assert norm(r['文件名或内容']) in w
for i,p in enumerate(doc):
 assert norm(p.get_text().splitlines()[0])==f'—{i+1}—'
 assert all(25<b[0] and b[2]<p.rect.width-25 and 30<b[1]<811 for b in p.get_text('blocks'))
a=norm(''.join(''.join(p.get_text().splitlines()[1:]) for p in doc))
if w!=a:
 print([(w[i-15:j+12],a[k-15:l+12]) for op,i,j,k,l in difflib.SequenceMatcher(None,w,a,autojunk=False).get_opcodes() if op!='equal'][:5])
assert w==a, (len(w),len(a))
print('Word、PDF逐字相同（忽略分页符、页码和空白）',len(w),'字符，14页，22个层级标题，46个官方地址')
with zf.ZipFile(next(d.glob('*.xlsx'))) as z:
 assert z.testzip() is None
 assert len([i for i in z.namelist() if i.startswith('xl/tables/') and i.endswith('.xml')])==4
 for i,c in enumerate([25,10,17,41],1):
  text=z.read(f'xl/worksheets/sheet{i}.xml')
  assert b't="e"' not in text and b'state="frozen"' in text
  tree=ET.fromstring(text)
  assert len(tree.xpath('//*[local-name()="row"]'))==c
 formulas=tree.xpath('//*[local-name()="f"]/text()')
 assert formulas==['HYPERLINK("'+urls[r['键']]+'","查看原文")' for r in catalog]
 assert text.decode().count('<x:v>查看原文</x:v>')==40
print('检索表4个筛选表，40个公式目标及显示文本通过')
items=tab('原文清单')
assert len(items)==len(list((d/'政策原文').rglob('*.pdf')))==40
assert {int(r['编号']) for r in items}==set(range(1,35))
volume=fitz.open(d/'情况报告及核心政策原文选编.pdf')
assert len(volume)==120 and len(volume.get_toc())==47
anchors=sorted(a['page'] for a in volume[14].get_links())
assert len(anchors)==13 and anchors[0]==15
def pixels(page):return page.get_pixmap(matrix=fitz.Matrix(.55,.55),colorspace=fitz.csGRAY).digest
assert all(pixels(p)==pixels(volume[p.number]) for p in doc)
index=15
for r in items:
 p=d/'政策原文'/r['相对路径']
 assert sha(p)==r['SHA256']
 assert r['网址']==urls[r['键']]
 with fitz.open(p) as f:
  assert f.is_pdf and not f.needs_pass and len(f)==int(r['页数'])
  if r['格式']=='网页排印':
   raw=json.loads((s/'网页正文'/(r['键']+'.json')).read_text())
   assert raw['url']==r['网址']
   assert any(a.get('uri')==raw['url'] for a in f[0].get_links())
   tx=norm(''.join(re.sub(r'—\s*\d+\s*—\s*$','',page.get_text()) for page in f))
   src=norm(''.join(raw['body']))
   assert src in tx or difflib.SequenceMatcher(None,src,tx[-len(src):],autojunk=False).ratio()>.998,(p,len(src),len(tx))
  if r['键'] in 'notice mix1 mix2 mix3 pricerule priA nurse floor qna dir2025 oldbj res elder'.split():
   assert index in anchors
   for page in f:
    assert pixels(page)==pixels(volume[index]),(p.name,index+1)
    index+=1
assert index==120
print('40份原文及附件的哈希和页数通过，合订本13处目录跳转及119个内容页渲染比对通过。')

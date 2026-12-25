"""归档政府网站公开的 PDF 和网页正文。首次以已有网页目录导入，以后可离线排印。"""
from pathlib import Path as P
import json,csv,sys,re,shutil,hashlib,html,os
import fitz
from bs4 import BeautifulSoup as BS
from playwright.sync_api import sync_playwright
os.chdir(P(__file__).resolve().parents[1])
data=P("sources")
out=P("deliverables/政策原文")
cached=data/"网页正文";cached.mkdir(exist_ok=True)
rows=list(csv.DictReader((data/'目录.tsv').open(),delimiter='\t'))
u=json.loads((data/'链接.json').read_text())
base=P(sys.argv[1]).resolve() if len(sys.argv)>1 else None
def norm(t):return re.sub(r'[\u3000\s\u200b\ufeff]+','',t)
def web(k):
 f=cached/(k+'.json')
 if base:
  d=BS((base/(k+'.html')).read_bytes(),'html.parser',from_encoding='utf8')
  a=d.select_one({'reg':'#articleins','civil':'#fontzoom','sports':'#zoom','floor':'#Zoom','qna':'#Zoom'}.get(k,'.TRS_UEDITOR,.TRS_Editor'))
  assert a and not a.select('img,table'), k
  raw=a.get_text()
  for br in a.select('br'):br.replace_with('\n')
  for x in a.select('p,div,h1,h2,h3,h4,li,section'):x.insert_before('\n');x.insert_after('\n')
  lines=[l.strip() for l in a.get_text().splitlines() if l.strip()]
  assert norm(raw)==norm(''.join(lines)), k
  if k=='sports' and lines[-1]=='相关解读：':lines.pop()
  if k=='reg' and lines[0].endswith("实施条例"):lines=lines[2:]
  title=re.split('_| - |-[ 部]',d.title.text.strip())[0]
  f.write_text(json.dumps({'title':title,'url':u[k],'body':lines},ensure_ascii=False,indent=2))
 return json.loads(f.read_text())
def printpage(d,k,t,p):
 title=html.escape(d['title'])
 x=['<!doctype html><html lang="zh-CN"><meta charset="utf-8"><title>'+title+'</title><style>body{margin:0;color:#1e252c;font:14pt/1.65 "Songti SC","STSong",serif}h1{font-size:20pt;text-align:center;line-height:1.45;margin:9mm 0 6mm}p{text-indent:2em;margin:0 0 .25em;word-break:break-all;orphans:2;widows:2}h2{font-size:16pt;text-align:center;break-after:avoid}aside{color:#37506b;font:10pt "PingFang SC";padding-bottom:3mm;border-bottom:1px solid #9babb7}a{color:inherit;text-decoration:none}</style><body><aside>'+t+'　政府网站正文排印　｜　<a href="'+d['url']+'">点击查看发布页</a>　｜　2026年12月25日</aside><h1>'+title+'</h1>']
 for line in d['body']:
  tag='h2' if re.match(r'^第[一二三四五六七八九十百零〇]+[章编节]',line) and len(line)<36 else 'p'
  x.append('<'+tag+'>'+html.escape(line)+'</'+tag+'>')
 page.set_content(''.join(x)+'</body></html>')
 assert norm(''.join(page.locator('p,h2').all_text_contents()))==norm(''.join(d['body']))
 page.pdf(path=str(p),format='A4',margin={"top":"21mm","right":"23mm","bottom":"23mm","left":"23mm"},display_header_footer=True,header_template='<div></div>',footer_template='<div style="font-size:11px; text-align:center;width:100%;color:#555">— <span class="pageNumber"></span> —</div>')
def group(n):
 return '一 功能混合与城市更新' if n<13 else '二 用地分类与土地供应' if n<=22 else '三 公共服务分行业规定' if n<=32 else '四 征求意见及反馈（非正式依据）'
attachments={'oldA':'试行版指导意见（供对照）','priA':'土地价款核定缴纳实施细则（试行）','trsA':'国有建设用地过渡期支持政策实施细则（试行）','resA':'北京市居住公共服务设施配置指标','draft1':'实施细则（征求意见稿）','draft2':'起草说明（征求意见阶段）'}
manifest=[]
with sync_playwright() as pw:
 browser=pw.chromium.launch(channel='chrome',headless=True);page=browser.new_page()
 for r in rows[:34]:
  t=r['编号'];n=int(t); sub=out/group(n);sub.mkdir(parents=True,exist_ok=True)
  for j,k in enumerate([r['键']]+(r['附加原件'] or '').split(',')):
   if not k:continue
   typ='PDF原件' if u[k].endswith('.pdf') else '网页排印'
   name=attachments[k] if j else r['文件名或内容']
   name=re.sub('^关于|的通知$','',name)
   if not j and r['附加原件'] and n in [5,7,12]:name+='印发通知'
   if len(name)>45:name=name[:45]
   p=sub/((t+('-'+str(j) if j else ''))+' '+name+'.pdf')
   if typ=='PDF原件':
    if base:
     src=base/(k+'.pdf')
     assert src.read_bytes().startswith(b'%PDF'),src
     shutil.copyfile(src,p)
   else:
    d=web(k)
    printpage(d,k,t,p)
   with fitz.open(p) as doc:
    count=doc.page_count
    assert count and doc.is_pdf and not doc.needs_pass
    if typ=='网页排印':
     tx=''.join(g.get_text() for g in doc)
     sz=len(norm(''.join(d['body'])))
     print(t,k,len(d['body']),count,sz,len(norm(tx)),d['title'][:30],d['body'][-1][-15:],flush=True)
     assert len(norm(tx))>=sz*.975
   manifest.append([t,k,typ,count,str(p.relative_to(out)),hashlib.sha256(p.read_bytes()).hexdigest(),u[k]])
 browser.close()
with (data/'原文清单.tsv').open('w') as f:
 w=csv.writer(f,delimiter='\t',lineterminator='\n');w.writerow(['编号','键','格式','页数','相对路径','SHA256','网址']);w.writerows(manifest)
print('合计',len(manifest),sum(i[3] for i in manifest))

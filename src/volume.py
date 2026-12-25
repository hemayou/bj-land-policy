"""生成报告与核心政策原文合订本，原报告和原件均不改写。"""
from pathlib import Path as P
import fitz, subprocess, csv, os
os.chdir(P(__file__).resolve().parents[1])
out=P("deliverables")
rec={r["键"]:r for r in csv.DictReader(open('sources/原文清单.tsv'),delimiter='\t')}
items=[
("notice","01","继续施行建设用地功能混合使用指导意见的通知","京规自发〔2025〕384号"),
("mix1","02","北京市建设用地功能混合使用指导意见","主导功能、兼容和用途转换清单"),
("mix2","03","北京市建设用地功能混合使用流程指引","规划编制、规划实施、建筑更新"),
("mix3","04","北京市建设用地功能混合使用案例指引","9个案例，含西郊食品冷冻厂、美康大厦"),
("pricerule","05","城市更新项目土地价款核定缴纳实施细则印发通知","京规自发〔2026〕121号"),
("priA","05-1","城市更新项目土地价款核定缴纳实施细则（试行）","第六部分第（一）项，存量建筑用途转换"),
("nurse","09","支持养老服务机构举办护理院、护理站等医疗机构","京民发〔2026〕58号"),
("floor","10","老旧低效楼宇更新的四种办理场景","市住房城乡建设委公开答复"),
("qna","11","场景二中调整用途后的不动产登记","市住房城乡建设委公开答复"),
("dir2025","18","划拨用地目录","自然资源部令第16号，2025年9月1日起施行"),
("oldbj","21","北京市实施国土资源部《划拨用地目录》细则","京政办发〔2002〕54号，注意核对国家新目录"),
("res","23","居住公共服务设施配置指标印发通知及实施意见","京政发〔2025〕25号，配置指标另见原文包23-1"),
("elder","30","关于加快推进养老服务发展的实施方案","京政办发〔2020〕17号，第24项")]
doc=fitz.open(next(out.glob('*报告.pdf')))
base=len(doc)
toc=[[1,"情况报告及附件",1]]+[[i+1,t,p] for i,t,p in doc.get_toc()]
doc.new_page(width=595.3,height=841.9)
toc.append([1,"核心政策原文选编",base+1])
rlist=[]
for k,n,t,des in items:
 row=rec[k]
 with fitz.open(out/"政策原文"/row["相对路径"]) as s:
  start=len(doc)+1;doc.insert_pdf(s)
  if k=="dir2025":
   for i,source_page in enumerate(s):
    kind,value=s.xref_get_key(source_page.xref,"Group")
    assert kind=="dict" and "/DeviceRGB" in value and " R" not in value
    doc.xref_set_key(doc[start+i-1].xref,"Group",value)
  rlist.append((n,t,des,start,len(doc)))
  toc.append([2,n+'　'+t,start])
  if k=="mix1":
   for name,idx in [('地块性质兼容',4),('存量建筑用途转换',6),('街区主导功能清单',10),('公共管理与公共服务用地兼容清单',12),('存量建筑用途转换正面清单',17)]:
    toc.append([3,name,start+idx-1])
  if k=="mix3":
   toc.extend([[3,'海淀西郊食品冷冻厂',start+12],[3,'东城美康大厦',start+27]])
  if k=="dir2025":toc.extend([[3,'教育、托育和公益科研',start+3],[3,'文化体育及医疗卫生',start+4],[3,'社会保障和福利',start+5]])
sheet=fitz.open()
p=sheet.new_page(width=595.3,height=841.9)
jumps=[]
files={k:subprocess.check_output(['fc-match',f,'--format','%{file}'],text=True) for k,f in [('f','方正仿宋_GBK'),('b','方正黑体_GBK'),('t','方正小标宋简体')]}
fonts={k:fitz.Font(fontfile=f) for k,f in files.items()}
for k,f in files.items():p.insert_font(fontname=k,fontfile=f)
blue=(0.07,.24,.37);black=(.07,.09,.1);gray=(.24,.32,.38)
def tx(x,y,s,size=12,f='f',c=black,align='left'):
 w=fonts[f].text_length(s,fontsize=size)
 if align=='center':x-=w/2
 if align=='right':x-=w
 assert x>24 and x+w<573,(s,x+w)
 p.insert_text((x,y),s,fontsize=size,fontname=f,color=c)
tx(297,80,'核心政策原文选编',23,'t',black,'center')
tx(297,108,'点击条目跳转至相应全文。右列为合订本页序，原文件保留原页码。',12,'f',gray,'center')
p.draw_rect((53,127,542,155),fill=(.88,.91,.94),color=None)
tx(62,146,'编号',11,'b',blue);tx(110,146,'文件及查阅要点',11,'b',blue);tx(531,146,'合订页序',11,'b',blue,'right')
for i,(n,t,desc,s,e) in enumerate(rlist):
 y=155+i*44
 tx(62,y+19,n,12,'b',blue)
 tx(110,y+18,t,13,'b',blue)
 tx(110,y+35,desc,11,'f',gray)
 tx(531,y+19,str(s) if s==e else f'{s}—{e}',12,'b',blue,'right')
 p.draw_line((53,y+44),(542,y+44),color=(.74,.78,.8),width=.55)
 jumps.append({'kind':fitz.LINK_GOTO,'from':fitz.Rect(53,y,542,y+44),'page':s-1,'to':fitz.Point(0,0)})
tx(53,753,'编号沿用报告附件3。网页排印本保留发布页链接，全文资料包另收两版标准及相关法规。',11,'f',gray)
tx(297,797,'—  '+str(base+1)+'  —',14,'f',black,'center')
sheet.subset_fonts()
p=doc[base]
p.show_pdf_page(p.rect,sheet,0)
for jump in jumps:p.insert_link(jump)
doc.set_toc(toc,collapse=2)
doc.set_metadata({'title':'北京市建设用地功能混合使用和A类用地供应政策情况报告及核心政策原文选编','author':'政策资料整理'})
target=out/'情况报告及核心政策原文选编.pdf'
doc.save(target,garbage=3,deflate=True)
doc.close()
with fitz.open(target) as d:
 assert len(d[base].get_links())==len(items)
 assert sorted(x['page'] for x in d[base].get_links())==[r[3]-1 for r in rlist]
 d[base].get_pixmap(matrix=fitz.Matrix(1.15,1.15)).save("build/目录.png")
 print('合订本',len(d),'页',len(d.get_toc()),'个书签',len(items),'份文件')

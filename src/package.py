"""分发简版、合订版及附原文的完整压缩包。"""
from pathlib import Path as P
import json,csv,os,shutil,sys,zipfile
os.chdir(P(__file__).resolve().parents[1])
base=P("deliverables")
dest=P(sys.argv[1]).resolve() if len(sys.argv)>1 else P("build/分发").resolve()
dest.mkdir(parents=True,exist_ok=True)
book=next(base.glob('*.xlsx'))
report=next(base.glob('*报告.pdf'))
word=next(base.glob('*.docx'))
combo=base/'情况报告及核心政策原文选编.pdf'
for f in (word,report,combo):shutil.copy2(f,dest/f.name)
if len(sys.argv)>2:
 target=dest/sys.argv[2]
 target.mkdir(exist_ok=True)
 shutil.copy2(book,target/book.name)
rows=list(csv.DictReader(open('sources/原文清单.tsv'),delimiter='\t'))
parts=[word,report,book]+[base/'政策原文'/r['相对路径'] for r in rows]
text=['北京市建设用地功能混合使用和A类用地供应政策资料汇编','资料核对截至2026年12月25日。','',
'阅读顺序','报告第1至4页为正文，第5至8页为24项供地核查及供应方式，第9至10页为兼容和转换，第11至14页为可点击的文件目录。',
'Word供编辑，PDF供打印。检索表可按原规划代码筛选。01至34对应本包所附原文。35至40为项目公示或批复，详见报告末页链接。',
'14份文件为政府网站PDF原件，26份为政府网页正文排印本。网站排印件的页眉设有来源链接。原件保留原始页码、格式和文字。征求意见稿及反馈独立存放，仅供参考。',
'供地方式仅讨论国有建设用地。个案以正式批复、规划条件、供地文件和签约文本为准。','',
'原文索引']
for row in rows:text.extend([row['相对路径']+'　'+row['格式']+'　'+row['页数']+'页',row['网址'],''])
bundle=dest/'北京市建设用地功能混合使用和A类用地供应政策资料汇编.zip'
with zipfile.ZipFile(bundle,'w',compression=zipfile.ZIP_DEFLATED,compresslevel=6) as z:
 z.writestr('00 阅读说明和原文索引.txt',('\ufeff'+'\r\n'.join(text)).encode('utf-8'))
 for f in parts:z.write(f,f.relative_to(base))
with zipfile.ZipFile(bundle) as z:
 assert not z.testzip() and len(z.namelist())==44
 assert all(z.read(str(f.relative_to(base)))==f.read_bytes() for f in parts)
print('已逐项复核44个压缩包条目，含报告两版、检索表、阅读说明及40份原文。')

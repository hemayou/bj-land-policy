#!/bin/bash
set -euo pipefail
cd "$(dirname "$0")/.."
mkdir -p build deliverables
node src/report.cjs
python3 - <<'PY'
from pathlib import Path as P
from zipfile import ZipFile, ZIP_DEFLATED
p=next(P('deliverables').glob('*.docx'))
with ZipFile(p) as z: pages=[(n,z.read(n)) for n in z.namelist() if not n.endswith('/')]
with ZipFile(p,'w',compression=ZIP_DEFLATED) as z:
 for n,v in pages:z.writestr(n,v)
PY
soffice "-env:UserInstallation=file://$PWD/build/lo" --headless --convert-to 'pdf:writer_pdf_Export:{"ExportBookmarks":{"type":"boolean","value":"true"}}' --outdir deliverables deliverables/*.docx > build/render.log 2>&1
python3 - <<'PY'
import fitz,pathlib
d=fitz.open(next(pathlib.Path('deliverables').glob('*.pdf')))
print('页数',len(d),'书签',len(d.get_toc()),'链接',sum(len(p.get_links()) for p in d))
for p in d:
 t=p.get_text().strip().splitlines()
 print(p.number+1,len(t),' '.join(t[:3])[:36],t[-2][-30:] if len(t)>1 else '',t[-1],round(max([b[3] for b in p.get_text('blocks') if b[1]<768] or [0])))
PY

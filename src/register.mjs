import fs from 'node:fs'
import {Workbook,SpreadsheetFile,FileBlob} from '@oai/artifact-tool'
import {fileURLToPath} from 'node:url'
process.chdir(fileURLToPath(new URL('../',import.meta.url)))
const r=f=>fs.readFileSync(f,'utf8').trim()
const read=f=>r("sources/"+f+".tsv").split("\n").map(line=>line.split('\t'))
const links=JSON.parse(r('sources/链接.json'))
const catalog=read("目录").slice(1)
const wb=Workbook.create()
const out='deliverables/用地分类和政策文件检索表.xlsx'
const tabs=[]
function add(name,alias,arr,widths,height,cols){
 const sheet=wb.worksheets.add(name)
 const col=j=>String.fromCharCode(j+65)
 const last=col(widths.length-1)
 let range='A1:'+last+arr.length
 let all=sheet.getRange(range)
 all.values=arr
 const tbl=sheet.tables.add(range,true,alias)
 tbl.style='TableStyleMedium2'
 tbl.showFilterButton=true
 all.format.font={name:'PingFang SC',size:11,color:'#152E42'}
 all.format.wrapText=true
 all.format.verticalAlignment='center'
 all.format.rowHeight=height
 widths.forEach((w,j)=>{let a=sheet.getRange(col(j)+'1:'+col(j)+arr.length)
 a.format.columnWidthPx=w
 if(cols.includes(j))a.format.horizontalAlignment='center'
 })
 sheet.showGridLines=false
 const hd=sheet.getRange('A1:'+last+'1')
 hd.format.rowHeight=34
 hd.format.fill='#1E425B'
 hd.format.font={name:'PingFang SC',bold:true,size:11,color:'#FFFFFF'}
 hd.format.horizontalAlignment='center'
 sheet.freezePanes.freezeRows(1);sheet.freezePanes.freezeColumns(name==='用地分类'?2:1)
 tabs.push({name,range,last,arr})
 return sheet
}
const rows=read('分类')
rows[0]=['原主类','代码','原小类或未细分主类','现行码参考','划拨条件及重点核查事项','有偿供应及其他事项','文件18对应条目','补充依据编号']
for(let i=1;i<rows.length;i++){let x=rows[i];x[6]=(x[6]==='另核'?x[6]:x[6]==='十等'?'（十）等':'（'+x[6]+'）')}
add('用地分类','LandClass',rows,[154,76,178,161,332,330,158,141],66,[0,1,2,3,6,7])
add('供地方式','SupplyModes',read('供地'),[165,188,635,168],72,[0,1,3])
add('混合使用','MixedUse',read('混合'),[138,182,645,160],71,[0,1,3])
const refs=[['编号','文件、附件或项目','文号或版本','重点条款及适用提示','离线文件','政府网站']]
for(const [n,k,v,d,m,e] of catalog)refs.push([n,v,d,m,+n>=35?'仅链接':e?'含附加原件':links[k].endsWith('.pdf')?'PDF原件':'网页排印',null])
let sh=add('文件目录','SourcesIndex',refs,[88,396,256,403,130,144],60,[0,2,4,5])
sh.getRange('F2:F41').formulas=catalog.map(([,k])=>['=HYPERLINK("'+links[k]+'","查看原文")'])
sh.getRange('F2:F41').format.font={name:'PingFang SC',size:11,color:'#125B94',underline:'single'}
wb.recalculate()
let xl=await SpreadsheetFile.exportXlsx(wb)
await xl.save(out)
if(fs.existsSync(out+'.inspect.ndjson'))fs.renameSync(out+'.inspect.ndjson','build/检索表检查.ndjson')
let reopened=await SpreadsheetFile.importXlsx(await FileBlob.load(out))
for(const {name,range,last,arr} of tabs){
 const v=reopened.worksheets.getItem(name).getRange(range).values
 if(v.length!==arr.length || v.some((x,i)=>x[0]!==arr[i][0]))throw Error('首列或行数变化 '+name)
 let a=await reopened.inspect({kind:'table',range:name+'!A1:'+last+'4',include:'values,formulas',tableMaxRows:3,tableMaxCols:8})
 console.log(name,range,JSON.stringify(a).slice(0,115))
 const png=await reopened.render({sheetName:name,range:'A1:'+last+'5',scale:1,format:'png'})
 fs.writeFileSync('build/'+name+'.png',new Uint8Array(await png.arrayBuffer()))
}

const fs=require("node:fs"),path=require("node:path")
process.chdir(path.resolve(__dirname,'..'))
const {Document, Paragraph, TextRun, Packer, HeadingLevel:H, Footer, AlignmentType:A, PageNumber,Table,TableRow,TableCell,TableLayoutType,WidthType,BorderStyle,ShadingType,VerticalAlign,LineRuleType,ExternalHyperlink,UnderlineType,SectionType,HeightRule}=require('docx')
const read=f=>fs.readFileSync(f,'utf8').trim()
const tsv=f=>read("sources/"+f+".tsv").split("\n").slice(1).map(l=>l.split("\t"))
const data=tsv("分类"), mix=tsv("混合"), refs=tsv("目录"), urls=JSON.parse(read("sources/链接.json"))
if(data.length!==24||mix.length!==16||refs.length!==40)throw Error('条数')
const F='方正仿宋_GBK',K='方正楷体_GBK',B='方正黑体_GBK',T='方正小标宋简体',S='方正仿宋_GBK',R='Times New Roman',ink='111111',blue='17496B',gray='364855'
const font=(f=F)=>({ascii:R,hAnsi:R,eastAsia:f,cs:R})
const run=(text,f=F,size=32,o={})=>new TextRun({text,font:font(f),size,color:ink,...o})
const link=(n,text,size=22,f=S)=>new ExternalHyperlink({link:urls[refs[+n-1][1]],children:[run(text,f,size,{color:blue,underline:{type:UnderlineType.SINGLE,color:'6C869D'}})]})
const appendix=(keys)=>keys?keys.split(',').flatMap(k=>[run('　',K,21),new ExternalHyperlink({link:urls[k],children:[run(({draft1:'草案',draft2:'说明',resA:'指标'})[k]||'附件',K,21,{color:blue,underline:{type:UnderlineType.SINGLE,color:'6C869D'}})]})]):[]
const para=(children,pt=27.6,ops={})=>new Paragraph({children,spacing:{line:Math.round(pt*20),lineRule:LineRuleType.EXACT,before:0,after:0},widowControl:false,snapToGrid:false,...ops})
const head=(text,l,pg=false,ap=false)=>para([run(text,ap?T:l==1?B:K,ap?35:32)],ap?29:27.6,{heading:l==1?H.HEADING_1:H.HEADING_2,alignment:ap?A.CENTER:A.LEFT,pageBreakBefore:pg,indent:{firstLine:ap?0:640},keepNext:true})
const body=[],app=[]
const one='关于北京市建设用地功能混合使用和A类用地供应政策的情况报告'
let pg=false
for(const line of read("docs/情况报告.md").split('\n')){
 if(line==='---'){pg=true;continue}
 if(!line)continue
 if(line.startsWith('# '))body.push(para([run(line.slice(2),T,44)],32,{alignment:A.CENTER,keepNext:true}))
 else if(line[0]==='@')body.push(para([run('（'+line.slice(1)+'）',K,30)],33,{alignment:A.CENTER,keepNext:true}))
 else if(line[0]==='#'){let [h,...t]=line.split(' ');body.push(head(t.join(' '),h.length-1,pg));pg=false}
 else body.push(para([run(line)],27.6,{alignment:A.JUSTIFIED,indent:{firstLine:640}}))
}
function sm(v,color=gray,size=22){return run(v,S,size,{color})}
function note(v,pt=17){return para(Array.isArray(v)?v:[sm(v)],pt,{alignment:A.LEFT})}
function pageTitle(no,number,title,desc){
 app.push(para([run('附件'+no,B,28),run('　　'+number,K,24,{color:gray})],24,{pageBreakBefore:app.length>0,keepNext:true}))
 app.push(head(title,1,false,true))
 app.push(para([sm(desc)],18,{keepNext:true,spacing:{line:360,lineRule:LineRuleType.EXACT,before:70,after:160}}))
}
const aw=11906-2*1170
const br=(size=4,color="A9B4BD")=>({size,color,style:BorderStyle.SINGLE})
const vec=(text,ft=S,sz=23,pt=16.6,t=A.LEFT,c=ink)=>para([run(text,ft,sz,{color:c})],pt,{alignment:t})
function grid(headers,widths,rows,opt={}){
 widths[widths.length-1]=aw-widths.slice(0,-1).reduce((a,b)=>a+b,0)
 const make=(cells,i)=>new TableRow({cantSplit:true,tableHeader:i===-1,height:{value:i<0?475:opt.height||700,rule:HeightRule.ATLEAST},children:cells.map((c,j)=>new TableCell({width:{size:widths[j],type:WidthType.DXA},verticalAlign:VerticalAlign.CENTER,shading:{type:ShadingType.CLEAR,fill:i<0?'DFE7ED':i%2===1?'F6F8FA':'FFFFFF'},children:typeof c==='string'?[vec(c,i<0?B:S,i<0?23:opt.size||23,opt.pt||16.6,i<0||j===0?A.CENTER:A.LEFT)]:c}))})
 return new Table({width:{size:aw,type:WidthType.DXA},columnWidths:widths,layout:TableLayoutType.FIXED,margins:{top:opt.pad||70,bottom:opt.pad||70,left:94,right:94},borders:{top:br(8,'475D70'),bottom:br(8,'475D70'),left:br(),right:br(),insideHorizontal:br(),insideVertical:br()},rows:[make(headers,-1),...rows.map(make)]})
}
function tail(lines){
 app.push(para([run('查阅说明',B,24)],25,{keepNext:true}))
 for(let l of lines)app.push(note(l))
}
const classify=(r)=>{
 let [g,id,name,x,y,z,a,b]=r
 let first=[vec(id,B,26,19,A.CENTER),vec(name,S,21,15,A.CENTER)]
 let labels=x.split('、').map(k=>vec(k,R,23,16,A.CENTER))
 let base=a==='另核'?'另核':a==='十等'?'（十）等':'（'+a+'）'
 return [first,labels,y,z,[para(a==='另核'?[sm(base,ink,21)]:[link(18,'18',21),sm(base,ink,20)],15,{alignment:A.CENTER}),para(b.split('、').filter(n=>n!='18').flatMap((n,i)=>i?[run('  ',R,21),link(n,n,21)]:[link(n,n,21)]),15,{alignment:A.CENTER})]]
}
const citeRefs=d=>[para(d.split('、').every(x=>/^\d{2}$/.test(x))?d.split('、').flatMap((n,i)=>i?[run('  ',R,20),link(n,n,21)]:[link(n,n,21)]):[link(d.slice(0,2),d,21)],15.6,{alignment:A.CENTER})]
const land=(from,to,i,title,desc,notes)=>{
 pageTitle(1,'第'+i+'页　共4页',title,desc)
 app.push(grid(['原规划类别','现行码','申请划拨重点核查','有偿供应及其他事项','依据'],[1580,1000,2860,2840,0],data.slice(from,to).map(classify),{height:[0,860,995,970][i],pad:54,size:22,pt:15.3}))
 tail(notes)
}
land(0,9,1,'A类用地供应核查表（一）','A1 行政办公用地　　A2 文化设施用地　　A3 教育科研用地',[
 [sm('原规划代码取自'),link(13,'2014年实施标准表3.0.3'),sm('，现行码按'),link(14,'2024年版表1、表3'),sm('列举。涉及多个用途的，按批准的规划条件和实际设施分别核实。字母后缀为地类标注。')],
 '依据栏的数字对应附件3。18项下括号为《划拨用地目录》分类序号。列入审查范围的仍须满足确需划拨、主体资格及政府批准等条件。'])
land(9,16,2,'A类用地供应核查表（二）','A4 体育用地　　A5 医疗卫生用地',[
 '公共体育设施应核对服务对象、开放安排和管理单位法人资格。北京原实施细则列举专业训练场馆，新版国家目录的体育条款应按具体项目核对。',
 '社区卫生服务中心一般对应080602，社区卫生服务站在城镇社区服务设施用地下另有0702E标注。两者均须核实医疗机构分类登记。',
 [sm('社会办非营利性医疗机构还可依法协议出让或租赁。营利性项目按有偿方式办理，协议出让须另核法定条件。见'),link(28,'文件28'),sm('、'),link(29,'文件29'),sm('。')]])
land(16,24,3,'A类用地供应核查表（三）','A6 社会福利用地　　A7 文物古迹用地　　A8 社区综合服务设施用地　　A9 宗教用地',[
 'A7至A9在原标准中未再细分。A7栏第（十九）项仅指烈士纪念设施。农村社区代码仅作地类参照，表内供地判断限于国有建设用地。',
 [sm('2025年12月起，新建城镇居住项目（不含历史文化街区）的非营利配套设施按规定划拨供地，建成后无偿移交。商业设施由建设单位建设并办理产权。具体查供地文件，新旧衔接见'),link(23,'文件23实施意见三（四）'),sm('。')]])
pageTitle(1,'第4页　共4页','供地方式及办理条件对照','适用于国有建设用地。先核划拨条件，再定有偿使用方式。拟出让或出租的，另核交易程序。')
app.push(grid(['环节或项目','供地及交易','核查条件与办理要求','依据'],[1450,1620,5200,0],tsv('供地').map(([a,b,c,d])=>[a,b,c,citeRefs(d)]),{height:852,pad:45,pt:15,size:22}))
tail([[sm('同为A61，'),link(35,'昌平公示'),sm('列明代建单位并拟划拨供地。'),link(36,'大兴公示'),sm('明确营利性养老项目拟协议出让，只有一个意向用地者时方可协议，有两个以上时须公开竞价。公示仅说明当时办理安排。')]])
for(let i=0;i<2;i++){
 pageTitle(2,'第'+(i+1)+'页　共2页',i?'存量建筑用途转换办理要点':'地块兼容及供地办理要点',i?'先区分公共服务设施之间用途转换与补充便民服务，再核对建设规模及土地手续。':'规划编制看街区用地面积，地块兼容看地上建筑规模。以下以公共服务设施为重点。')
 app.push(grid(['环节','事项','主要要求','依据'],[1140,1440,5650,0],mix.slice(i*8,i*8+8).map(([a,b,c,d])=>[a,b,c,citeRefs(d)]),{height:915,pad:59,pt:15.5,size:22}))
 tail(i?['以地上总建筑规模1万平方米的非经营性公共服务设施为例，改作便利店等便民服务设施的面积上限为1000平方米。该上限不能与地块兼容比例相加。',[sm('东城美康大厦由办公楼改作养老设施，不增面积，按不改变规划用地性质和土地用途管理。案例记载时已完成实施方案联合审查。见'),link(4,'案例指引第25至28页'),sm('。')]]:['以地上总建筑规模1万平方米的文化设施项目为例，按一般比例，兼容零售和餐饮合计最多1500平方米。若零售占900平方米，餐饮最多可安排600平方米。','以上为测算示例。还须核实清单、供地文件及消防、安全、环境等要求。机关团体和社会福利等配套设施的供地、代建与移交，可查案例指引第12至13页。'])
}
const catpages=[
[0,12,'功能混合及城市更新文件','01至04为续行文件，05至09为配套规定，10至11为办事答复，12为原试行版。'],
[12,22,'用地分类和土地供应依据','核对原规划查13，现行分类查14。划拨查18，出让程序查17、19、20。'],
[22,32,'公共服务设施分行业政策','按设施类别补充核查。行业文件中的供地规定须与土地管理法律法规及现行划拨目录一并适用。'],
[32,40,'修订动态及项目公示索引','33、34仅反映政策修订进展。35至39为供地公示，40为项目核准批复，均不代替具体宗地的用地批准文件。']]
catpages.forEach(([f,t,title,desc],i)=>{
 pageTitle(3,'第'+(i+1)+'页　共4页',title,desc)
 const rs=refs.slice(f,t).map(([n,k,v,d,m,e])=>[[vec(n,R,24,18,A.CENTER)],[para([link(n,v,22)],14.8),para([run(d,K,21,{color:gray}),...appendix(e)],14.8)],m])
 app.push(grid(['编号','文件或项目名称及文号','重点条款及查阅提示'],[810,4560,0],rs,{pad:i?50:30,pt:15,size:22,height:[692,875,885,990][i]}))
 tail([['点击蓝色标题或附件查看政府发布页或原件。离线文件按本表编号排列，同号附件另加序号。'],['2025年9月1日前后受理、批准或调整的事项，须结合具体用地手续核对适用时点。北京原实施细则的发文依据为2001年版国家目录，衔接事项请核对最新规定。'],['居住配套设施还应查项目建设协议、供地方案及接收清单。涉及公办、民办及营利性认定的，应按建设单位、管理单位和运营单位各自的法定条件审查。'],['政策原文包收录01至34，共40份PDF，含直接下载的原件及政府网站正文排印本。征求意见资料单列。35至40提供政府网站链接。','目录采用部分文件及附件的简称，文件全称、附件和办理状态以发布机关原文为准。资料核对截至2026年12月25日。']][i])
})
const footer=new Footer({children:[para([run('—  ',R,28),new TextRun({children:[PageNumber.CURRENT],font:font(S),size:28}),run('  —',R,28)],21,{alignment:A.CENTER})]})
const sect=(children,ann)=>({properties:{type:SectionType.NEXT_PAGE,page:{size:{width:11906,height:16838},margin:{left:ann?1170:1588,right:ann?1170:1474,top:ann?1160:2098,bottom:ann?1230:1985,header:680,footer:870}}},footers:{default:footer},children})
const doc=new Document({creator:'政策资料整理',title:one,description:'北京市建设用地功能混合使用、公共服务设施供地政策及文件目录',styles:{default:{document:{run:{font:font(F),size:32,language:{eastAsia:'zh-CN'}}},heading1:{run:{font:font(B),bold:false,color:ink,size:32},paragraph:{outlineLevel:0,spacing:{before:0,after:0}}},heading2:{run:{font:font(K),bold:false,color:ink,size:32},paragraph:{outlineLevel:1,spacing:{before:0,after:0}}}}},sections:[sect(body,false),sect(app,true)]})
Packer.toBuffer(doc).then(b=>fs.writeFileSync('deliverables/北京市建设用地功能混合使用和A类用地供应政策情况报告.docx',b))

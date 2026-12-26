import fs from 'node:fs/promises'
import {createRequire} from 'node:module'
import {pathToFileURL} from 'node:url'
const resolve=createRequire(import.meta.url).resolve
const {Workbook,SpreadsheetFile}=await import(pathToFileURL(resolve('@oai/artifact-tool')).href)
const {cards,title,groups,asof}=JSON.parse(await fs.readFile('spec.json','utf8'))
const wb=Workbook.create(), cols='ABCDEFGHIJKLMN'
const fmt=(size=10,color='#163C55',bold=false)=>({name:'Microsoft YaHei',size,color,bold})
function sheet(name,widths,n,heading,help){
 const sh=wb.worksheets.add(name),r=k=>sh.getRange(k),set=(k,v)=>r(k).values=[[v]]
 const last=cols[widths.length-1]
 sh.showGridLines=false
 const b=r('A2:'+last+n)
 b.format.font=fmt();b.format.verticalAlignment='center';b.format.rowHeight=14
 widths.forEach((v,i)=>r(cols[i]+'2').format.columnWidth=v)
 set('B2',heading);r('B2:'+last+'2').format.borders={bottom:{color:'#83B5CD',style:'thin'}}
 r('B2').format.font=fmt(14,'#163C55',true);r('B2').format.rowHeight=27
 set('B3',help);r('B3').format.font=fmt(10,'#14668D');r('B3').format.rowHeight=19
 set('A5','x');r('A5').format.font=fmt(10,'#AFBFCB')
 r('B5:'+last+'5').format.fill='#DAEDF7'
 const h=r('B6:'+last+'6')
 h.format.fill='#F2F2F2';h.format.font=fmt(10,'#163C55',true);h.format.horizontalAlignment='center'
 return {sh,r,set}
}
const main=cards.filter(c=>c.group!=='另列'), extra=cards.filter(c=>c.group==='另列')
const fields=['id','status','group','year','code','no','name','finish','target','note','title']
function extent(k,min){
 return Math.max(min,...cards.map(c=>Array.from(String(c[k])).reduce((n,v)=>n+(v.charCodeAt(0)>255?2:1),3)))
}
for(const rows of [main,extra]){
 if(!rows.length)continue
 const opt=rows===extra,end=6+rows.length
 const {sh,r,set}=sheet(opt?'另列':'收藏清单',[2.5546875,12,11,extent('group',16),10,extent('code',13),extent('no',17),extent('name',32),extent('finish',18),extent('target',16),extent('note',53),extent('title',57),16,16],end,title+' · '+(opt?'另列收藏':'日文实体卡收藏清单'),opt?'单独记录，不计入主清单完成率。':'按日本发行时间排列。修改黄色状态列即可更新完成率，编号与图鉴和占位卡一致。')
 for(const [a,v,b,f] of [['B','总卡位','C','=COUNTA(B7:B'+end+')'],['D','已收','E','=COUNTIF(C7:C'+end+',"已收")'],['F','待收齐','G','=C5-E5'],['H','完成率','I','=IFERROR(E5/C5,"n.a.")']]){
  set(a+'5',v);r(b+'5').formulas=[[f]];r(b+'5').format.font=fmt(10,'#163C55',true)
 }
 r('I5').setNumberFormat('0.0%')
 set('J5','收录规则');set('K5','初版与再版合并。同号异闪、异图和不同盖章分别记录。')
 set('L5',opt?'超大卡或独立记录的特殊版本。':'客串的原卡中文名见辨认要点。同号异闪可能共用参考图。')
 set('M5','核对日期');set('N5',asof)
 r('B6:N6').values=[['编号','状态','分类','年份','系列','卡号','日文卡名','版本或稀有度','出现角色','辨认要点','日文收录来源','卡片资料','补充资料']]
 r('G7:G'+end).setNumberFormat('@')
 r('B7:N'+end).values=rows.map(c=>[...fields.map(k=>c[k]),new URL(c.url).hostname.endsWith('pokemon-card.com')?'日本官网':'卡片资料',c.more?'补充资料':null])
 const table=sh.tables.add('B6:N'+end,true,opt?'OptionalCards':'BinderList')
 table.style='TableStyleLight1';table.showFilterButton=true
 r('B5:J5').format.horizontalAlignment='center';r('C7:G'+end).format.horizontalAlignment='center'
 rows.forEach((c,i)=>{
  const n=i+7,line=r('B'+n+':N'+n)
  line.format.fill=i%2?'#F2F8FA':'#FFFFFF'
  r('B'+n).format.font=fmt(10,'#14668D',true)
  if(c.extra)r('I'+n).format.font=fmt(10,'#7D5515',true)
  if(i&&c.year!==rows[i-1].year)line.format.borders={top:{color:'#14668D',style:'thin'}}
  for(const k of c.more?['M','N']:['M'])r(k+n).format.font={...fmt(10,'#196A96'),underline:'single'}
 })
 const status=r('C7:C'+end)
 status.dataValidation={rule:{type:'list',values:['待收','在途','已收']}}
 status.format.fill='#FFF1CE';status.format.font=fmt(10,'#735214')
 status.conditionalFormats.addCustom('=$C7="已收"',{fill:'#D6F2E4',font:{color:'#145B48',bold:true}})
 status.conditionalFormats.addCustom('=$C7="在途"',{fill:'#DEEBFF',font:{color:'#214E88'}})
 r('E7:E'+end).setNumberFormat('0')
 sh.freezePanes.freezeRows(6);sh.freezePanes.freezeColumns(3)
}
const list=groups.filter(g=>g!=='另列'),end=6+main.length,n=7+list.length
const {r,set}=sheet('收藏进度',[2.5546875,extent('group',21),13,14,14,14,16,44],n+9,title+' · 收藏进度','更改主表状态后自动统计。另列不计入下表。')
set('B5','分类统计')
r('B6:H6').values=[['分类','总数','待收','在途','已收','完成率','编号前缀']]
const cat="'收藏清单'!$D$7:$D$"+end,status="'收藏清单'!$C$7:$C$"+end
list.forEach((g,i)=>{
 const j=i+7
 set('B'+j,g)
 r('B'+j+':H'+j).format.fill=i%2?'#F2F8FA':'#FFFFFF'
 r('C'+j+':G'+j).formulas=[['=COUNTIF('+cat+',$B'+j+')',...['D','E','F'].map(k=>'=COUNTIFS('+cat+',$B'+j+','+status+','+k+'$6)'), '=IFERROR(F'+j+'/C'+j+',"n.a.")']]
 set('H'+j,Array.from(new Set(main.filter(c=>c.group===g).map(c=>c.id.replace(/[0-9]/g,'')))).join(' / '))
})
set('B'+n,'合计')
r('C'+n+':G'+n).formulas=[[...['C','D','E','F'].map(k=>'=SUM('+k+'7:'+k+(n-1)+')'),'=IFERROR(F'+n+'/C'+n+',"n.a.")']]
r('G7:G'+n).setNumberFormat('0.0%');r('C7:H'+n).format.horizontalAlignment='center'
r('B'+n+':H'+n).format.font=fmt(10,'#163C55',true)
set('A'+(n+2),'x');r('A'+(n+2)).format.font=fmt(10,'#AFBFCB')
set('B'+(n+2),'辨认与打印');r('B'+(n+2)+':H'+(n+2)).format.fill='#DAEDF7'
;['促销卡按活动期排序。同一商品内按进化顺序、数字卡号、版本排列，客串排在该商品末尾。','不同产品即使卡号与插画一致也可能有不同标志。旧背卡的 No. 可能是图鉴号，请同时核对来源和卡图。','部分早期卡名采用中文译名。客串包含可辨认的剪影和造型物，不计进化栏头像，极小背景可能有遗漏。','A4 纸单面 100% 实际大小打印。用尺确认页脚刻度为 50 mm，沿虚线裁切成 63 × 88 mm。'].forEach((t,i)=>set('B'+(n+3+i),t))
const first=wb.worksheets.getItem('收藏清单').getRange('C7'), saved=main[0].status
first.values=[[saved==='已收'?'待收':'已收']];wb.recalculate()
const want=main.filter(c=>c.status==='已收').length+(saved==='已收'?-1:1)
if(r('F'+n).values[0][0]!==want)throw Error('进度联动测试失败')
first.values=[[saved]];wb.recalculate()
console.log((await wb.inspect({kind:'region',sheetId:'收藏清单',range:'B5:I5',maxChars:300})).ndjson)
for(const [name,range,file] of [['收藏清单','A1:K'+Math.min(16,end),'list'],['收藏进度','A1:H'+(n+7),'progress']]){
 const png=await wb.render({sheetName:name,range,scale:1,format:'png'})
 await fs.writeFile(file+'.png',new Uint8Array(await png.arrayBuffer()))
}
await (await SpreadsheetFile.exportXlsx(wb)).save('book.xlsx')

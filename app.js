const $=id=>document.getElementById(id)
const dims=['资格条件','评审办法','程序时限','政策落实','合同计价与支付条款']
const topics=['资质关联性、所有制与地域限制、规模门槛、特定业绩','重复评分、评审因素量化、分值对应关系','文件提供期限、投标截止时间、澄清与修改期限','中小企业扶持、节能环保政策','计价方式、质量保证金收退、各类款项支付条件']
$('scope').innerHTML=dims.map((d,i)=>'<details><summary>'+d+'</summary><p>'+topics[i]+'</p></details>').join('')
const phases=['解析中','提取条款','规则比对','生成报告']
$('steps').innerHTML=phases.map((s,i)=>'<span data-i="'+(i+1)+'">'+s+'</span>').join('')
$('help').onclick=()=>$('guide').showModal()
let file,busy=false
const example={name:'青溪教学楼施工招标文件（虚构示例）'}
function progress(n,msg){
 $('msg').textContent=msg
 $('bar').value=n
 Array.from($('steps').children).forEach((el,i)=>el.classList.toggle('on',i<n))
}
function choose(f){
 if(busy||!f)return
 $('result').hidden=true
 file=f===example||(/\.(pdf|docx)$/i.test(f.name)&&f.size<=30*1024*1024&&f.size)?f:null
 $('run').disabled=!file
 $('fileLabel').textContent=file?f.name:'请选择 30 MB 以内的 PDF 或 DOCX 文件'
 $('hint').textContent=file?'点击或拖入其他文件可替换':'不支持空文件、旧版 DOC 或其他格式'
 progress(0,file?'等待开始':'文件不可用')
}
$('demo').onclick=()=>choose(example)
$('drop').onclick=()=>$('pick').click()
$('pick').onchange=e=>{choose(e.target.files[0]);e.target.value=''}
window.ondragover=e=>e.preventDefault()
window.ondrop=e=>{e.preventDefault();choose(e.dataTransfer.files[0])}
async function parse(f){
 if(f===example)return ['第二章 投标人须知','招标文件发售期限为 3 日。','资格条件','投标人须在本市注册。','第三章 评标办法','施工组织设计 | 20分 | 酌情给分','第四章 合同条款','质量保证金按工程价款结算总额的 5% 预留。','落实中小企业扶持政策。'].map((t,i)=>['示例第 '+(i+1)+' 行',t])
 const data=new Uint8Array(await f.arrayBuffer()),out=[]
 if(/docx$/i.test(f.name)){
 const xml=z.unzipSync(data,{filter:e=>e.name==='word/document.xml'&&e.originalSize<60000000})['word/document.xml']
 const doc=new DOMParser().parseFromString(z.strFromU8(xml),'application/xml')
 const txt=e=>Array.from(e.getElementsByTagNameNS('*','t'),x=>x.textContent).join('').trim()
 let p=0,r=0
 for(const e of doc.getElementsByTagName('*')){
 if(e.localName==='tr')out.push(['表格行 '+ ++r,Array.from(e.children).filter(c=>c.localName==='tc').map(txt).join(' | ')])
 if(e.localName==='p'&&!e.closest('w\\:tr'))out.push(['正文段 '+ ++p,txt(e)])
 }
 }else{
 const pdf=await getDocument({data,isEvalSupported:false}).promise
 try{for(let i=1;i<=pdf.numPages;i++){
 $('msg').textContent='解析中 '+i+' / '+pdf.numPages
 const page=await pdf.getPage(i),lines=[]
 for(const item of (await page.getTextContent()).items){
 if(!item.str?.trim())continue
 const y=item.transform[5],x=item.transform[4]
 let line=lines.find(l=>Math.abs(l.y-y)<3)
 if(!line){line={y,items:[]};lines.push(line)}
 line.items.push({x,t:item.str,w:item.width})
 }
 lines.sort((a,b)=>b.y-a.y).forEach((l,j)=>out.push(['第 '+i+' 页 · 行 '+(j+1),l.items.sort((a,b)=>a.x-b.x).map((c,k,a)=>(k&&c.x-a[k-1].x-a[k-1].w>9?' | ':'')+c.t).join('')]))
 if(!lines.length)out.push(['第 '+i+' 页','【本页无可提取文字】'])
 }}finally{await pdf.destroy()}
 }
 if(!out.some(([,t])=>t.replace(/[|\s]/g,'')&&!t.includes('本页无可提取文字')))throw Error()
 return out.filter(a=>a[1])
}
function extract(rows){
 let chapter='未识别章节'
 return rows.map(([pos,t])=>{
 const s=t.replace(/\s/g,'')
 if(s.length<60&&/^(第.{1,8}[章节篇]|投标人须知|资格条件|评[标审]办法|合同条款|合同计价|支付条款)/.test(s))chapter=t
 const cats=[/资格|资质|注册|业绩|营收|纳税|所有制/,/评分|评标|评审|分值|\d+分/,/期限|截止|澄清|发售|修改|递交/,/小微|中小企业|节能|环保|绿色采购/,/合同|支付|价款|计价|保证金|付款|结算/,/投标人须知/]
 let tags=cats.flatMap((re,i)=>re.test(s)?[dims[i]||'投标人须知']:[])
 const score=s.match(/\d+(?:\.\d+)?分(?!钟)/)?.[0]
 return {pos:chapter+' · '+pos,t,tags,score}
 })
}
const esc=s=>String(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')

const catalog=dims.map(d=>library.filter(r=>r[0]===d))
$('scope').innerHTML=catalog.map((group,j)=>'<details><summary>'+dims[j]+' · '+group.length+' 条</summary><p>'+topics[j]+'</p></details>').join('')
$('search').oninput=()=>{
 const q=$('search').value.trim()
 const hits=library.filter(r=>r.join(' ').includes(q))
 $('matches').innerHTML='共 '+hits.length+' 条'+hits.map(([d,i,n,b,c,l,e,f,g,m,a])=>'<details><summary>'+esc(d+' · '+i+' 行 ｜ '+n+' · '+l)+'</summary><p>'+esc([b,c,l,e,f,g,m,a].map((v,j)=>['法规依据','判定要点','风险','违规示例','合规示例','修改建议','检测方法','备注'][j]+'　'+v).join('\n'))+'</p></details>').join('')
}
$('search').oninput()
const compact=t=>t.replace(/\s/g,'').replaceAll('％','%')
const facts=[
 ['招标人性质',/事业单位|国有企业|民营企业|国家机关/],
 ['资金来源',/资金来源|财政性资金|财政拨款|国有资金|自筹资金/],
 ['估算价与规模',/估算价|投资额|项目规模|预算金额/],
 ['采购方式',/公开招标|邀请招标|竞争性磋商|竞争性谈判/],
 ['政府采购工程',/政府采购工程项目/],
 ['依法必须招标',/依法必须(进行)?招标/],
 ['计价方式',/(总价|单价|费率)合同/],
 ['评标方法',/综合评估法|最低评标价法|综合评分法|性价比法/],
 ['标段划分',/标段划分|第.{1,4}标段/],
 ['版本及发布日期',/发布(日期|时间)|补遗|版本号|招标日期/]
]
function review(rows){
 const data=rows.map(r=>compact(r.t)),text=data.join('\n')
 const profile=facts.map(([k,re])=>[k,rows.filter((r,i)=>re.test(data[i]))])
 const mode=['总价合同','单价合同','费率合同'].filter(v=>text.includes(v))
 const goods=/政府采购货物(和|及)?服务招标|政府采购货物项目/.test(text)
 const work=!goods&&/施工招标|建设工程|工程价款|工程招标|施工合同/.test(text)
 const tender=/公开招标|邀请招标|施工招标|招标文件/.test(text)
 const must=/^(?:本项目|本工程)(?:为|属于|系)依法必须(?:进行)?招标/m.test(text)
 const index=new Map()
 function lookup(n){
 const terms=n.match(/投标保证金|履约保证金|质量保证金|缺陷责任期|评标委员会|资格预审|中标候选人|评标方法|财务要求|联合体|最高投标限价|注册资本|业绩|信用|评分标准|分值|评审因素|暗标|投标有效期|澄清|发售|答疑|公示期|中小企业|小微企业|节能|环保|预付款|进度款|结算|保函|分包|项目经理|技术负责人|质疑|异议|综合评分法|投标截止|工程量清单/g)||[]
 for(const t of terms){
 if(!index.has(t))index.set(t,rows.filter((r,i)=>data[i].includes(t)))
 if(index.get(t).length)return index.get(t).slice(0,2)
 }
 return []
 }
 const log=[],pending=[],issues=[],conflicts=[],seen=new Map()
 let before=0
 const select=(re,test=()=>true)=>rows.filter((r,j)=>{
  const m=data[j].match(re)
  return m&&!/不得|禁止|取消|无需|不要求|严禁|不收取|不适用|反例|示例|不超过|不得高于|不应|不低于|不允许/.test(data[j])&&test(m)
 })
 const above=v=>m=>+m[1]>v
 const auto=[
 [/质量保证金是否超过结算总额3%|质量保证金预留比例不得超过3%/,/质量保证金.{0,18}结算总额的?(\d+(?:\.\d+)?)%|结算总额的?(\d+(?:\.\d+)?)%.{0,6}质量保证金/,m=>+(m[1]||m[2])>3,'质量保证金比例超过规则上限 3%'],
 [/履约保证金是否超过中标合同金额10%|履约保证金不得超过中标合同金额10%/,/履约保证金.{0,12}中标合同金额的?(\d+(?:\.\d+)?)%/,above(10),'履约保证金比例超过规则上限 10%'],
 [/缺陷责任期约定不得超过2年/,/缺陷责任期(?:为|是|[:：])?(\d+(?:\.\d+)?)(年|个月|月)/,m=>+m[1]>(m[2]==='年'?2:24),'缺陷责任期超过规则上限 2 年'],
 [/财务要求按近年财务状况表述/,/(?:投标人|申请人).{0,6}(?:注册资本|营业收入|净资产)(?:须|应|必须)?(?:达到|不少于|至少|大于|不小于|≥)\d/ ,null,'投标人财务规模被设为准入门槛'],
 [/评审依据须事先公布/,/另按内部评分细则打分|按未公开的评分标准(?:打分|评分)/,null,'采用未公开评分依据'],
 [/工程建设项目招标文件\/资格预审文件发售期合规/,/(?:招标文件|资格预审文件)发售期(?:限)?(?:为|[:：])?(\d+)(?:日|天)/,m=>+m[1]<5,'文件发售期不足 5 日'],
 [/工程建设项目投标截止时间合规/,/招标文件(?:开始)?发出.{0,10}投标截止.{0,5}?(\d+)(日|天)/,m=>+m[1]<20,'发出至投标截止不足 20 日']
 ]
 const source=r=>r.pos+'　“'+r.t+'”'
 for(const rule of library){
 const [d,i,n,b,c,l,e,f,g,m,a]=rule,ref=d+' · 第'+i+'行 '+n
 const mark=(s,reason,rr=[])=>{log.push({s,reason,ref,m});if(s==='待核')pending.push(ref+' ｜ '+reason+' · '+m+(rr.length?'\n'+rr.map(source).join('\n'):''))}
 const skip=x=>mark('跳过',x),wait=(x,y)=>mark('待核',x,y)
 if(/待生效/.test(n)||/^.{0,18}2027-01-01\s*起施行/.test(a)){skip('待生效');continue}
 if(d===dims[0]&&/^(评标方法|评审因素|评标价|否决投标|投标保证金|质量保证金|付款条件|中小企业预留|综合评分法|节能环保|投标有效期|招标文件澄清|资格预审文件发售|中标候选人公示|最高投标限价|履约保证金|询问与质疑|缺陷责任期|暗标评审|采购政策落实)/.test(n)){skip('因维度主责归属而跳过');continue}
 if(d===dims[3]&&/^是否属于/.test(n)){wait('入口定性需确认资金、主体及规模');continue}
 if(/时效提醒|有效期至|2027年项目须重新核实/.test(a)){wait('依据时效待核');continue}
 if(/2017\s*版|2024\s*标准/.test(a)&&!text.includes(a.match(/2017|2024/)[0])){wait('适用版本待核');continue}
 const type=a.match(/^【(总价合同|单价合同|费率合同)】/)?.[1]
 if(type&&mode.length!==1){wait('计价方式待核');continue}
 if(type&&mode[0]!==type){skip('合同类型不符');continue}
 if(work&&/政府采购货物(和|及)?服务招标/.test(a+' '+n)){skip('货物服务专用');continue}
 if(goods&&/工程通用|工程评分|工程建设项目/.test(a+n)){skip('工程专用');continue}
 const check=auto.find(x=>x[0].test(n))
 if(check&&work&&(!n.includes('发售期')||tender)&&(!n.includes('投标截止时间')||must)){
 const hit=select(check[1],check[2]||undefined)
 if(hit.length&&/第[^《》\n]{1,15}条/.test(b)){
 mark('启用','命中可计算或明确表述');before++
 const key=check[3]
 if(seen.has(key)){
 let old=seen.get(key);old.refs.push(ref)
 if(old.l!==l)conflicts.push(ref+' 与 '+old.ref+' 风险等级不同，按主责规则展示，需复核。')
 continue
 }
 const issue={n,f,d,ref,l,b,g,c,hit,key,refs:[ref],order:rows.indexOf(hit[0]),kind:/不得|禁止|严禁/.test(c)?'禁止项出现':'条件项违规'}
 seen.set(key,issue);issues.push(issue);continue
 }
 }
 const examples=e.split(/[；;\n“”"]/).map(compact).filter(v=>v.length>=5&&text.includes(v))
 const related=examples.length?rows.filter((r,j)=>examples.some(v=>data[j].includes(v))):[]
 if(related.length){wait('示例相似，需核对适用性和上下文',related);continue}
 if(check&&work&&n.includes('财务要求')&&/财务要求/.test(text)&&!text.includes('近年财务状况表')){wait('全文检索「近年财务状况表」未检索到，核实资料完整性');continue}
 if(check&&work&&(!n.includes('发售期')||tender)&&(!n.includes('投标截止时间')||must)&&!text.includes('保证金')&&n.includes('保证金')){skip('未检索到条件项保证金');continue}
 wait(m.includes('语义')?'需人工判断语义':m==='日期计算'?'核对起止日期及日历':m==='数值比对'?'核对数值及基数':'核对适用范围和条款',lookup(n))
 }
 return {profile,log,pending,issues,before,conflicts,work,goods}
}
let paragraphs=[]
const templateStyle=document.createElement('style')
templateStyle.textContent='@page{size:A4;margin:25.4mm 31.75mm} #report{font:10.5pt/20pt Calibri,SimSun,宋体,serif;color:#000;max-width:146.5mm;margin:auto;text-align:justify} #report div{white-space:pre-wrap} #report .p0{font-size:22pt;font-weight:bold;text-align:center;margin:17pt 0 16.5pt;line-height:1.2} #report .p3,#report .p4{font-family:SimHei,黑体,sans-serif;font-size:15pt;margin:7.85pt 0} #report .p4{font-size:12pt;margin-top:0} #report strong{font:inherit;font-weight:bold;letter-spacing:0} #report .p3,#report .p4,#report .p0{break-after:avoid} #report .issue{break-inside:avoid} @media print{#result>.row{display:none} #result{box-shadow:none;margin:0} #report .p0{line-height:20pt}}'
document.head.append(templateStyle)
function overview(rows){
 const fields=[]
 for(const label of ['项目名称','招标人','建设地点','建设规模','资金来源','合同估算价','计划工期','招标方式','计价方式','评标方法']){
  const re=new RegExp('(?:^|[|。；\\s]|\\d[.、]?)'+label+'(?:\\s*[:：|]\\s*|\\s+)([^|。；]{1,96})(?=[|。；]|$)')
  const values=new Set(rows.map(r=>r.t.match(re)?.[1].trim()).filter(v=>v&&!/^(?:待核|未明确|详见|见|填入|_{2})/.test(v)))
  if(values.size===1)fields.push(label+'：'+[...values][0])
 }
 if(file===example)return '本次审查对象为青溪教学楼施工项目（虚构示例），招标范围为教学楼施工。'
 if(!fields.some(t=>t.startsWith('项目名称')))fields.unshift('审查文件：'+file.name)
 return fields.join('；').replace(/。?$/,'。')
}
function render(rows,{issues}){
 const base=file.name.replace(/\.(docx|pdf)$/i,'').replace(/招标文件(?:审查报告)?$/,'')
 const title=file===example?'青溪教学楼施工招标文件审查报告（示例）':base+'招标文件审查报告'
 paragraphs=[]
 function line(i,...parts){
  parts=parts.map(t=>t.replace(/[\x00-\x08\x0b-\x1f]/g,'').replace(/\n+/g,' '))
  paragraphs.push([i,parts])
  return '<div class="p'+i+'">'+(parts.length===1?esc(parts[0]):'<strong>'+esc(parts[0])+'</strong>'+esc(parts[1]))+'</div>'
 }
 let html=line(0,title)
 html+=line(3,'一、工程项目基本情况')+line(2,'　　'+overview(rows))+line(3,'二、问题描述')
 if(!issues.length)html+=line(2,'本次自动初筛未识别出明确问题。')
 issues.sort((a,b)=>a.order-b.order)
 issues.forEach((r,i)=>{
  const quotes=[...new Set(r.hit.map(x=>'“'+x.t+'”'))].join('、')
  const locations=[...new Set(r.hit.map(x=>x.pos.replace(/^未识别章节 · /,'')))].join('；')
  html+='<div class="issue">'+line(4,'2.'+(i+1)+' '+r.n)+
   line(5,'问题描述','：'+r.key+'。原文为'+quotes)+
   line(6,'风险等级','：'+r.l)+line(7,'违规依据','：'+r.b)+
   line(8,'原文定位','：'+locations)+
   line(9,'修改建议','：'+r.g.replace(/。?$/,'。')+(r.f?'例：'+r.f.replace(/。?$/,'。'):''))+'</div>'
 })
 html+='<div class="issue">'+line(3,'三、审查声明')+line(2,'　　本报告为依据规则库生成的合规风险提示，不构成对招标文件违法性的认定。风险等级仅表征风险高低，不代表违法认定，也不代表置信度。规则库未覆盖的事项不在本报告范围内。全部结论须经人工复核后方可作为处理依据。')+'</div>'
 $('report').innerHTML=html
 $('result').hidden=false
}
$('run').onclick=async()=>{
 if(!file||busy)return
 busy=true
 for(const id of ['run','drop','demo'])$(id).disabled=true
 $('result').hidden=true
 const stage=async i=>{progress(i+0.3,phases[i]);await new Promise(r=>setTimeout(r,320))}
 try{
 await stage(0);const raw=await parse(file)
 await stage(1);const rows=extract(raw)
 await stage(2);const audit=review(rows)
 await stage(3);render(rows,audit)
 progress(4,file===example?'示例报告已生成':'初筛完成 · 结果需人工复核')
 $('result').scrollIntoView({behavior:'smooth'})
 }catch(err){console.error(err);progress(0,'解析失败，请检查文件格式、加密状态或先进行文字识别')}
 finally{busy=false;for(const id of ['run','drop','demo'])$(id).disabled=false}
}

$('pdf').onclick=()=>window.print()
$('word').onclick=()=>{
 const files=z.unzipSync(Uint8Array.from(atob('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'),c=>c.charCodeAt(0)))
 const path='word/document.xml'
 const xml=z.strFromU8(files[path])
 const blocks=xml.match(/<w:p(?: [^>]*)?>[\s\S]*?<\/w:p>/g)
 const content=paragraphs.map(([i,parts])=>{
  let j=0
  return blocks[i].replace(/<w:t\b[^>]*>[^<]*<\/w:t>/g,()=>'<w:t xml:space="preserve">'+esc(parts[j++])+'</w:t>')
 }).join('')
 files[path]=z.strToU8(xml.slice(0,xml.indexOf(blocks[0]))+content+xml.slice(xml.lastIndexOf('<w:sectPr')))
 const a=document.createElement('a')
 a.href=URL.createObjectURL(new Blob([z.zipSync(files)],{type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'}))
 a.download=paragraphs[0][1][0]+'.docx'
 a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)
}

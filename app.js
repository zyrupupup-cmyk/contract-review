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
 const issue={d,ref,l,b,g,c,hit,key,refs:[ref],order:rows.indexOf(hit[0]),kind:/不得|禁止|严禁/.test(c)?'禁止项出现':'条件项违规'}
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
function render(rows,a){
 const {profile,log,pending,issues,before,conflicts,work,goods}=a
 const p=t=>'<p>'+esc(t)+'</p>',head=t=>'<h3>'+t+'</h3>',fold=(title,lines)=>'<details><summary>'+esc(title)+'</summary>'+lines.map(p).join('')+'</details>'
 let h=p(file.name+(file===example?' · 虚构示例':'')+' ｜ 规则初稿 · 局部自动初筛，未核验法规时效。请逐项复核。')
 h+=head('一、项目基本情况与定性结论')+p('初步识别为'+(work?'工程类项目':goods?'政府采购货物服务类项目':'类型待核项目')+'。国有资金属性、政府采购工程及依法必须招标的认定需人工确认。')
 for(const [k,list] of profile)h+=p(k+'　'+(list.length?list.slice(0,2).map(r=>r.t.slice(0,160)+'（'+r.pos+'）').join(' / '):'待核'))
 h+=head('二、审查范围与规则启用清单')+p('共 '+log.length+' 条，启用仅统计已生成自动提示的规则。其余按跳过或待核列示。')
 for(const s of ['启用','跳过','待核']){
 const set=log.filter(r=>r.s===s),counts={}
 for(const r of set)counts[r.reason]=(counts[r.reason]||0)+1
 h+=p(s+' '+set.length+' 条　'+Object.entries(counts).map(([k,v])=>k+' '+v).join(' · '))
 if(s!=='待核')h+=fold(s+'明细',set.map(r=>r.ref+' ｜ '+r.reason))
 }
 issues.sort((x,y)=>'高中低'.indexOf(x.l)-'高中低'.indexOf(y.l)||x.order-y.order)
 const ids={}
 for(const r of issues)r.id=r.d+'-'+String(ids[r.d]=(ids[r.d]||0)+1).padStart(2,'0')
 h+=head('三、问题清单')+p('3.1 问题汇总表 · 去重后 '+issues.length+' 项')
 if(!issues.length)h+=p('未生成自动提示，不能据此判定合规。')
 else h+='<table><tbody>'+[['编号','维度','问题描述','风险等级','原文定位','问题类型'],...issues.map(r=>[r.id,r.d,r.key,r.l,r.hit[0].pos,r.kind])].map(row=>'<tr>'+row.map(v=>'<td>'+esc(v)+'</td>').join('')+'</tr>').join('')+'</tbody></table>'
 h+=p('3.2 问题逐条详述')
 for(const r of issues)h+='<b>'+esc(r.id+' ｜ '+r.l+'风险 · '+r.key)+'</b>'+p(['问题类型　'+r.kind,'命中规则　'+r.refs.join(' / '),'判定要点　'+r.c,'违规依据（规则库）　'+r.b,...r.hit.map(x=>'原文定位　'+x.pos+'\n原文引用　“'+x.t+'”'),'修改建议　'+r.g,'复核建议　请核对原件、适用范围、补遗及发布日法规效力。'].join('\n'))
 h+=head('四、待核事项')
 for(const [k,v] of profile)if(!v.length)h+=p(k+'未识别，请补充项目资料。')
 for(const re of [/投标人须知/,/资格条件|资格要求/,/评标办法|评审办法/,/合同条款|合同协议/])if(!rows.some(r=>re.test(r.t)))h+=p('未识别「'+re.source+'」章节，请核实文件完整性。')
 h+=fold('逐条待核（'+pending.length+'）',pending)
 h+=head('五、跨维度重复与内部矛盾说明')+p('自动提示去重前 '+before+' 条，合并后 '+issues.length+' 条。相同比例问题合并展示，分标段差异及跨章冲突需人工核查。')+conflicts.map(p).join('')
 for(const d of ['投标人须知',...dims,'全部原文']){
 const list=rows.filter(r=>d==='全部原文'||r.tags.includes(d))
 h+=fold(d+' · 提取结果（'+list.length+'）',list.map(r=>r.pos+(r.score?'　候选分值 '+r.score:'')+'\n'+r.t))
 }
 h+=head('六、审查声明')+p('本报告为依据规则库生成的合规风险提示，不构成对招标文件违法性的认定。风险等级仅表征风险高低，不代表违法认定，也不代表置信度。规则库未覆盖的事项不在本报告范围内。全部结论须经人工复核后方可作为处理依据。')
 $('report').innerHTML=h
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
 progress(4,file===example?'示例报告已生成':'初筛完成 · 请查看待核事项')
 $('result').scrollIntoView({behavior:'smooth'})
 }catch(err){console.error(err);progress(0,'解析失败，请检查文件格式、加密状态或先进行文字识别')}
 finally{busy=false;for(const id of ['run','drop','demo'])$(id).disabled=false}
}

let closed=[]
window.onbeforeprint=()=>{closed=[...document.querySelectorAll('#report details:not([open])')];closed.forEach(d=>d.open=true)}
window.onafterprint=()=>closed.forEach(d=>d.open=false)
$('pdf').onclick=()=>window.print()
$('word').onclick=()=>{
 const ns='http://schemas.openxmlformats.org/'
 const data={}
 function put(path,xml){data[path]=z.strToU8('<?xml version="1.0" encoding="UTF-8"?>'+xml)}
 put('[Content_Types].xml','<Types xmlns="'+ns+'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
 put('_rels/.rels','<Relationships xmlns="'+ns+'package/2006/relationships"><Relationship Id="rId1" Type="'+ns+'officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
 let body=''
 for(const el of $('result').querySelectorAll('h2,h3,p,b,summary,tr')){
 for(const line of (el.tagName==='TR'?Array.from(el.cells,c=>c.textContent).join(' ｜ '):el.textContent).split('\n'))body+='<w:p><w:r><w:rPr>'+(el.tagName==='P'?'<w:sz w:val="21"/>':'<w:b/><w:color w:val="35584E"/><w:sz w:val="26"/>')+'</w:rPr><w:t>'+esc(line.replace(/[\x00-\x08\x0b-\x1f]/g,''))+'</w:t></w:r></w:p>'
 }
 put('word/document.xml','<w:document xmlns:w="'+ns+'wordprocessingml/2006/main"><w:body>'+body+'</w:body></w:document>')
 const a=document.createElement('a')
 a.href=URL.createObjectURL(new Blob([z.zipSync(data)]))
 a.download=file===example?'演示审查报告.docx':'合规初筛报告.docx'
 a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)
}

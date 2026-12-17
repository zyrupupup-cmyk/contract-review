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
 if(e.localName==='p'&&!e.closest('tr'))out.push(['正文段 '+ ++p,txt(e)])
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
function render(rows){
 const demo=file===example
 let h='<h3>'+esc(file.name)+'</h3><p>'+(demo?'演示报告 · 风险等级仅为示意，不用于实际判断。':'条款提取稿 · Excel 规则尚未接入，五个维度均未判定。')+' 仅供人工复核。</p>'
 h+='<h3>结构化风险清单</h3>'
 if(demo){
 for(const [i,level,title,law,fix] of [[3,'高','注册地限制','《招标投标法实施条例》第三十二条','核查地域限制的必要性，删除不合理门槛。'],[7,'中','质量保证金预留比例需复核','《建设工程质量保证金管理办法》第七条','核对结算基数及预留比例，按适用规定调整。'],[5,'低','评分标准不明确','待核实具体条款','列明各档评分条件。']]){
 h+='<b>'+level+'风险 · '+title+'</b><p>法规依据　'+law+'\n原文定位　'+rows[i].pos+'\n原文　'+rows[i].t+'\n修改建议　'+fix+'</p>'
 }
 }else h+='<p>待比对，暂不生成风险等级、法规依据或修改建议。不能据此认定合规。</p>'
 h+='<h3>条款与表格提取</h3><p>按关键词归类，分值为候选值。请对照原文核实。</p>'
 const fields=rows.filter(r=>r.score||r.t.includes('|')||r.tags.includes(dims[0]))
 h+='<details><summary>评分项与资格条件候选表（'+fields.length+'）</summary>'+fields.map(r=>{
 const cells=r.t.split('|').map(s=>s.trim())
 const label=cells.find(s=>s&&!/^\d+(\.\d+)?(分)?$/.test(s))||r.t
 return '<p>'+esc(r.pos)+'\n项目或条件　'+esc(label)+'\n分值　'+(r.score||'待核对')+'\n原文　'+esc(r.t)+'</p>'
 }).join('')+'</details>'
 for(const d of ['投标人须知',...dims,'全部原文']){
 const list=rows.filter(r=>d==='全部原文'||r.tags.includes(d))
 h+='<details><summary>'+d+'（'+list.length+'）</summary>'+list.map(r=>'<p>'+esc(r.pos)+(r.score?'　分值 '+r.score:'')+'\n'+esc(r.t)+'</p>').join('')+'</details>'
 }
 $('report').innerHTML=h
 $('result').hidden=false
}
$('run').onclick=async()=>{
 if(!file||busy)return
 busy=true
 for(const id of ['run','drop','demo'])$(id).disabled=true
 $('result').hidden=true
 const stage=async i=>{progress(i+0.3,i===2&&file!==example?'规则未接入，跳过比对':phases[i]);await new Promise(r=>setTimeout(r,320))}
 try{
 await stage(0);const raw=await parse(file)
 await stage(1);const rows=extract(raw)
 await stage(2)
 await stage(3);render(rows)
 progress(4,file===example?'示例报告已生成':'提取完成 · 未执行规则比对')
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
 for(const el of $('result').querySelectorAll('h2,h3,p,b,summary')){
 for(const line of el.textContent.split('\n'))body+='<w:p><w:r><w:rPr>'+(el.tagName==='P'?'<w:sz w:val="21"/>':'<w:b/><w:color w:val="35584E"/><w:sz w:val="26"/>')+'</w:rPr><w:t>'+esc(line.replace(/[\x00-\x08\x0b-\x1f]/g,''))+'</w:t></w:r></w:p>'
 }
 put('word/document.xml','<w:document xmlns:w="'+ns+'wordprocessingml/2006/main"><w:body>'+body+'</w:body></w:document>')
 const a=document.createElement('a')
 a.href=URL.createObjectURL(new Blob([z.zipSync(data)]))
 a.download=file===example?'演示审查报告.docx':'条款提取稿-待审查.docx'
 a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)
}

'use strict'
const $=s=>document.querySelector(s)
const form=$('#filters'), list=$('#list'), draft=$('#draft'), index=$('#index')
const inputs=form.elements, bus=window.chrome.webview
let serial=0, results=[], page=0, current=-1, activeQuery={}, latest={}, sortOld=false
let searching=null, batch=false, exporting=false, started=false, pendingDraft=null, creating=false
let searchTimer=0, queuedSearch='', composing=false, refreshDue=false
let preparing=false, standalone=false
const pending=new Map(), selected=new Set()
function command(command) {
  if(!creating)bus.postMessage({action:'window',command})
}
function caption(maximized) {
  const button=$('[data-command=maximize]')
  button.title=button.ariaLabel=maximized?'还原':'最大化'
  button.innerHTML=icon(maximized?'restore':'maximize')
}
for(const button of $('#captionKeys').children)button.onclick=()=>command(button.dataset.command)
function bindFrame(data) {
  caption(data.maximized)
  if(data.appRegion)document.body.classList.add('drag')
  else {
    const title=e=>!e.target.closest('.search,#captionKeys')
    $('#caption').onmousedown=e=>{if(e.button===0&&title(e))command('drag')}
    $('#caption').ondblclick=e=>{if(title(e)&&!standalone)command('maximize')}
  }
}
function rpc(action, data={}) {
  return new Promise((resolve,reject)=>{
    const id=++serial
    pending.set(id,{resolve,reject})
    bus.postMessage({id,action,...data})
  })
}
bus.addEventListener('message',({data})=>{
  if(data.status) return syncStatus(data.status)
  if(data.focusSearch) {if(!draft.open&&!index.open)$('#keyword').select();return}
  if('maximized' in data) return caption(data.maximized)
  if(data.progress) { $('#count').textContent=data.progress; return }
  const task=pending.get(data.id)
  if(!task) return
  pending.delete(data.id)
  if(data.error) task.reject(new Error(data.error))
  else task.resolve(data.value)
})
function element(tag,text,cls) {
  const e=document.createElement(tag)
  if(text!=null) e.textContent=text
  if(cls) e.className=cls
  return e
}
function symbol(key) {
  const s=element('span');s.dataset.icon=key;s.innerHTML=icon(key);return s
}
function notice(text='',details='') {
  const box=$('#notice'), body=box.querySelector('details')
  box.hidden=!text; body.open=false
  body.replaceChildren(element('summary',text))
  if(details) body.append(element('div',details))
}
$('#notice button').onclick=()=>notice()
const error=e=>notice(e.message||String(e))
function stamp(iso,short=false) {
  if(!iso || !Number.isFinite(Date.parse(iso))) return ''
  const date=new Date(iso),today=new Date()
  const pad=n=>String(n).padStart(2,'0')
  const time=pad(date.getHours())+':'+pad(date.getMinutes())
  if(short && date.toDateString()===today.toDateString()) return time
  const day=pad(date.getMonth()+1)+'/'+pad(date.getDate())
  if(short && date.getFullYear()===today.getFullYear()) return day
  return date.getFullYear()+'/'+day+(short?'':'  '+time)
}
function empty(title,text='') {
  $('main').hidden=true;$('#empty').hidden=false
  $('#empty h2').textContent=title;$('#empty p').textContent=text
}
function syncStatus(s) {
  if(started && s.next && s.next!==latest.next && (s.refresh||s.removed||s.added))refreshDue=true
  latest=s
  const health=$('#health')
  health.className=s.running?'sync':s.issue?'issue':s.ready?'ready':''
  const label=s.running?'同步中 '+s.done+'/'+s.total:s.issue?(s.ready?'部分同步':'同步异常'):s.ready?'已同步':'等待同步'
  health.children[1].textContent=label
  $('#indexed').textContent='已索引 '+s.indexed.toLocaleString('zh-CN')+' 封'
  $('#latest').textContent=s.running?(s.folder||'正在检查文件夹'):s.issue?(s.failed?s.failed+' 封读取受限':'点击查看详情'):s.lastSync?'上次更新 '+stamp(s.lastSync).slice(-5):''
  $('#latest').title=s.issue||s.folder||stamp(s.lastSync)
  health.title=s.issue || (s.indexed.toLocaleString('zh-CN')+' 封 · '+stamp(s.lastSync))
  const rows={'索引邮件':s.indexed.toLocaleString('zh-CN')+' 封','文件夹':s.done+' / '+s.total,
    '本轮变更':'新增 '+s.added+' · 更新 '+s.updated+' · 未变化 '+s.same,
    '移出索引':(s.removed||0)+' 封','读取受限':s.failed+' 封','上次同步':stamp(s.lastSync)||'尚未完成','下次检查':s.running?'同步中':stamp(s.next)||'等待中'}
  $('#index dl').replaceChildren(...Object.entries(rows).flatMap(([k,v])=>[element('dt',k),element('dd',v)]))
  $('#index p').textContent=s.issue||s.folder||'每 5 分钟自动更新'
  $('#index small').textContent='MailPanel '+s.version
  $('#refresh').disabled=!!s.running
  const scope=inputs.store
  if(s.stores && JSON.stringify(s.stores)!==scope.dataset.list) {
    const store=scope.value
    scope.dataset.list=JSON.stringify(s.stores)
    scope.replaceChildren(new Option('所有邮箱',''),...s.stores.map(x=>new Option(x.name,x.id)))
    scope.value=s.stores.some(x=>x.id===store)?store:''
  }
  $('#submit').disabled=(!s.ready&&!searching)||exporting
  if(!started) {
    if(!s.ready) empty(s.running?'正在建立本地索引':'索引尚未就绪',s.issue||s.folder||'请稍候')
    else { started=true; search() }
  } else if(refreshDue) runSearch()
}
$('#health').onclick=()=>index.showModal()
$('#index .dialogTitle button').onclick=()=>index.close()
$('#refresh').onclick=async()=>{try{await rpc('sync')}catch(e){index.close();error(e)}}
function highlight(parent,text,field) {
  if(!text) return
  const term=activeQuery[field]||activeQuery.keyword
  if(!term) {parent.append(text);return}
  const regex=new RegExp(term.replace(/[.*+?^$\x7b\x7d()|[\]\\]/g,'\\$&'),'gi')
  let offset=0
  for(const match of text.matchAll(regex)) {
    parent.append(text.slice(offset,match.index),element('mark',match[0]))
    offset=match.index+match[0].length
  }
  parent.append(text.slice(offset))
}
function expand(open) {
  $('#more').setAttribute('aria-expanded',String(open))
  $('#advanced').hidden=!open
  $('#limit').hidden=!open
  const count=[...$('#advanced').querySelectorAll('input')].filter(f=>f.value.trim()).length
  $('#more span:last-child').textContent=(open?'收起筛选':'更多筛选')+(count?' ('+count+')':'')
  $('#more').classList.toggle('active',open||!!count)
}
$('#more').onclick=()=>expand($('#advanced').hidden)
function displayFilters() {
  $('#dates').hidden=$('#period').value!=='custom'
  document.querySelectorAll('.choice').forEach(l=>l.classList.toggle('active',!!l.querySelector('select').value))
  expand(!$('#advanced').hidden)
}
function liveSearch(input) {
  const n=Array.from(input.value.trim()).length
  search('live',n===0?0:n<3?320:180)
}
form.addEventListener('compositionstart',()=>{composing=true;stopSearch()})
form.addEventListener('compositionend',e=>{composing=false;liveSearch(e.target)})
form.oninput=e=>{
  displayFilters()
  if(composing||e.isComposing||e.target.type==='date')return
  if(e.target.tagName==='SELECT')search('live')
  else liveSearch(e.target)
}
form.onchange=e=>{if(e.target.type==='date')search('live')}
form.onreset=()=>setTimeout(()=>{displayFilters();search()},0)
function query() {
  const q=Object.fromEntries([...new FormData(form)].map(([k,v])=>[k,v.trim()]))
  const period=$('#period').value
  if(period!=='custom') {
    q.dateFrom=q.dateTo=''
    if(period) {
      const date=new Date();date.setDate(date.getDate()-Number(period)+1)
      q.dateFrom=new Date(+date-date.getTimezoneOffset()*60000).toISOString().slice(0,10)
    }
  }
  if(q.dateFrom&&q.dateTo&&q.dateFrom>q.dateTo) throw new Error('开始日期不能晚于结束日期')
  q.oldest=sortOld;q.limit=Number(q.limit)
  return q
}
// At most one SQLite query is running. Its response is retired as soon as the input changes.
function stopSearch() {
  clearTimeout(searchTimer);searchTimer=0;queuedSearch=''
  if(searching&&!searching.obsolete) {
    searching.obsolete=true
    rpc('cancel').catch(error)
  }
}
form.onsubmit=e=>{e.preventDefault();if(!composing)search()}
$('#submit').onclick=e=>{
  if(searching&&!searching.obsolete) {e.preventDefault();stopSearch()}
}
function search(kind='manual',delay=0) {
  stopSearch()
  if(!latest.ready||exporting||composing)return
  queuedSearch=kind
  if(delay)searchTimer=setTimeout(()=>{searchTimer=0;runSearch()},delay)
  else runSearch()
}
async function runSearch() {
  if(searching||searchTimer||!latest.ready||exporting||composing)return
  const refresh=!queuedSearch && refreshDue
  if(!queuedSearch && (!refresh||pendingDraft||preparing))return
  const manual=queuedSearch==='manual'
  queuedSearch='';refreshDue=false
  const task=searching={obsolete:false}
  hideMenu()
  try {
    const q=refresh&&activeQuery.limit?activeQuery:query()
    if(!refresh){notice();toggleBatch(false)}
    if(batch)selection()
    if(manual)expand(false)
    $('#submit').textContent='取消'; $('#order').disabled=$('#batch').disabled=true
    const t=performance.now()
    const data=await rpc('search',{query:q})
    if(task.obsolete)return
    const key=m=>m.storeId+'\n'+m.entryId
    const old=refresh&&results[current]
    const marks=refresh&&batch?new Set([...selected].map(i=>key(results[i]))):null
    const match=old?data.items.findIndex(item=>key(item)===key(old)):-1
    const focus=match<0?0:match
    if(match<0)$('main').classList.remove('reader')
    $('#elapsed').textContent=Math.round(performance.now()-t)+' ms'
    const total=data.items.length.toLocaleString('zh-CN')+(data.truncated?'+':'')+' 封'
    $('#matches').textContent='匹配 '+total
    $('#total').textContent=total
    results=data.items;activeQuery=q;page=Math.floor(focus/size());current=-1
    if(marks) {
      selected.clear()
      results.forEach((m,i)=>{if(marks.has(key(m)))selected.add(i)})
      selection()
      if(!results.length)toggleBatch(false)
    }
    if(data.truncated)notice('仅列出前 '+results.length+' 封，缩小范围可查看更多结果')
    if(!results.length) {
      list.replaceChildren();$('#details').hidden=true;$('iframe').srcdoc=''
      empty('没有找到匹配的邮件','试试更短的关键词，或放宽筛选条件')
    } else { $('main').hidden=false; $('#empty').hidden=true; renderPage(false,focus) }
  } catch(e) {
    if(!task.obsolete){error(e);if(!results.length)empty('未显示结果',e.message)}
  } finally {
    searching=null; $('#submit').innerHTML=icon('search')+'搜索'
    $('#batch').disabled=!results.length;$('#order').disabled=false
    if(batch)selection()
    runSearch()
  }
}
$('#order').onclick=()=>{
  if(batch) {notice('请先退出批量导出');return}
  sortOld=!sortOld;$('#order span:last-child').textContent=sortOld?'最早在前':'最新在前';search()
}
function ref(i) {const {entryId,storeId,subject}=results[i];return {entryId,storeId,subject}}
const size=()=>Number($('#perPage').value)
function renderPage(keep=false,focus) {
  hideMenu()
  const start=page*size(), pages=Math.ceil(results.length/size())
  $('#prev').disabled=!page;$('#next').disabled=page>=pages-1;$('#page').textContent=(page+1)+' / '+pages
  const rows=results.slice(start,start+size()).map((m,n)=>{
    const pos=start+n, row=element('div',null,'row'), cell=element('div')
    row.setAttribute('role','option');row.tabIndex=-1;row.dataset.pos=pos
    if(batch) {
      const check=element('input');check.type='checkbox';check.checked=selected.has(pos)
      check.ariaLabel='选择 '+(m.subject||'无主题');check.disabled=exporting
      check.onclick=e=>{e.stopPropagation();check.checked?selected.add(pos):selected.delete(pos);selection()}
      row.append(check)
    }
    const line=element('div',null,'line'), sender=element('strong')
    highlight(sender,m.senderName||m.senderAddress||'（无发件人）','sender');line.append(sender)
    if(m.importance==='high')line.append(symbol('important'))
    if(m.hasImages)line.append(symbol('image'))
    if(m.hasAttachments)line.append(symbol('clip'))
    line.append(element('time',stamp(m.date,true)))
    const subject=element('div',null,'topic'), snippet=element('div',null,'snippet')
    highlight(subject,m.subject||'（无主题）','subject');highlight(snippet,m.limited?'部分内容受限，查看原件':m.preview||'（无正文）','body')
    cell.append(line,subject,snippet);row.append(cell)
    row.onclick=()=>{
      choose(pos)
      if(matchMedia('(max-width:760px)').matches) $('main').classList.add('reader')
    }
    row.ondblclick=()=>invoke('open',pos)
    row.oncontextmenu=e=>{
      e.preventDefault()
      if(!batch)openMenu(row,pos,e.clientX,e.clientY)
    }
    return row
  })
  list.replaceChildren(...rows)
  if(!keep) list.scrollTop=0
  choose(keep?current:(focus??start))
}
const menu=$('#rowMenu')
let menuRow=null
function hideMenu(restore=false) {
  if(restore)menuRow?.focus({preventScroll:true})
  menu.hidden=true
  menuRow=null
}
function openMenu(row,pos,x,y) {
  if(searching||preparing||draft.open)return
  choose(pos)
  menuRow=row
  menu.hidden=false
  const bounds=row.getBoundingClientRect()
  if(!x&&!y){x=bounds.left+30;y=bounds.top+24}
  menu.style.left=Math.max(4,Math.min(x,innerWidth-menu.offsetWidth-6))+'px'
  menu.style.top=Math.max(4,Math.min(y,innerHeight-menu.offsetHeight-6))+'px'
  menu.firstElementChild.focus({preventScroll:true})
}
menu.onclick=e=>{
  const button=e.target.closest('button')
  if(!button||!menuRow)return
  const pos=Number(menuRow.dataset.pos)
  hideMenu(true)
  invoke(button.dataset.action,pos)
}
menu.onkeydown=e=>{
  if(['Escape','Tab'].includes(e.key)){
    e.preventDefault();e.stopPropagation();hideMenu(true)
  }
  if(e.key==='ArrowDown'||e.key==='ArrowUp') {
    e.preventDefault()
    const buttons=[...menu.children]
    buttons[(buttons.indexOf(document.activeElement)+(e.key==='ArrowUp'?-1:1)+buttons.length)%buttons.length].focus()
  }
}
document.addEventListener('pointerdown',e=>{if(!menu.hidden&&!menu.contains(e.target))hideMenu()})
window.addEventListener('blur',()=>hideMenu())
window.addEventListener('resize',()=>hideMenu())
list.onscroll=()=>hideMenu()
function choose(pos) {
  for(const row of list.children) {
    const on=Number(row.dataset.pos)===pos
    row.setAttribute('aria-selected',on);row.tabIndex=on?0:-1
  }
  if(current===pos) return
  current=pos
  const m=results[pos], path=m.folderPath||m.storeName
  $('#path span:last-child').textContent=path;$('#path').title=path
  $('#details').hidden=$('iframe').hidden=true
  $('iframe').srcdoc='';$('#loading').hidden=false;$('#loading').textContent='正在读取邮件…'
  const source=results
  rpc('detail',{mail:ref(pos)}).then(detail=>{
    if(pos!==current||source!==results) return
    renderDetail(detail,m)
  }).catch(e=>{if(pos===current&&source===results)$('#loading').textContent=e.message})
}
function renderDetail(d,m) {
  const title=$('#details h2');title.replaceChildren();highlight(title,d.subject||'（无主题）','subject')
  const name=d.senderName||d.senderAddress||'（无发件人）'
  $('#avatar').textContent=Array.from(name)[0]
  $('.sender strong').textContent=name
  $('.sender span').textContent=d.senderAddress===name?'':d.senderAddress
  for(const [key,label] of [['to','收件人'],['cc','抄送']]) {
    const line=$('#'+key)
    line.title=line.textContent=d[key]?label+'　'+d[key]:''
  }
  $('#address time').textContent=stamp(m.date)
  $('#files').replaceChildren(...d.files.map(({name,index,canOpen,size})=>{
    const item=element('div',null,/\.pdf$/i.test(name)?'pdf':/\.xlsx?$/i.test(name)?'sheet':'')
    item.title=name+(size?' · '+Math.ceil(size/1024)+' KB':'')
    const mail=ref(current)
    async function transfer(button,action) {
      button.disabled=true
      try {
        const path=await rpc(action,{mail,index,name,size})
        if(path)notice('已保存附件',path)
      } catch(e) {error(e)}
      finally {button.disabled=false}
    }
    const save=element('button')
    save.innerHTML=icon('download');save.title='另存为 '+name;save.ariaLabel=save.title
    save.onclick=()=>transfer(save,'saveFile')
    const file=element(canOpen?'button':'span',null,'file-name')
    file.append(symbol('file'),element('span',name))
    if(canOpen) {
      file.title='打开 '+item.title;file.ariaLabel='打开 '+name
      file.onclick=()=>transfer(file,'openFile')
    }
    item.append(file,save);return item
  }))
  $('#warning').hidden=!d.metadataWarnings?.length
  $('#warning').textContent=d.metadataWarnings?.join(' · ')
  $('iframe').srcdoc=d.bodyUnavailable?'':renderBody(d,(parent,text)=>highlight(parent,text,'body'))
  $('#details').hidden=$('iframe').hidden=false;$('#loading').hidden=true;$('#details').scrollTop=0
}
$('#perPage').onchange=()=>{page=0;renderPage()}
$('#prev').onclick=()=>{page--;renderPage()}
$('#next').onclick=()=>{page++;renderPage()}
list.onkeydown=e=>{
  if(e.target.matches('input'))return
  if(!batch && (e.key==='ContextMenu'||(e.shiftKey&&e.key==='F10'))) {
    e.preventDefault()
    openMenu(list.querySelector('[aria-selected=true]'),current,0,0)
    return
  }
  if(e.key==='Enter'){if(matchMedia('(max-width:760px)').matches)$('main').classList.add('reader');else invoke('open')}
  if(!['ArrowUp','ArrowDown'].includes(e.key))return
  e.preventDefault()
  const pos=current+(e.key==='ArrowUp'?-1:1)
  if(!results[pos])return
  page=Math.floor(pos/size())
  if(!list.querySelector('[data-pos="'+pos+'"]'))renderPage()
  choose(pos);list.querySelector('[aria-selected=true]').focus()
}
async function invoke(action,pos=current) {
  const prepare=action==='prepareDraft'
  if(!results[pos]||preparing||pendingDraft)return
  if(prepare)preparing=$('#clone').disabled=true
  try {
    const value=await rpc(action,{mail:ref(pos)})
    if(value?.saved)notice('已导出 MSG',value.path)
    if(prepare)showDraft(value)
  } catch(e) { error(e) }
  finally {if(prepare){preparing=$('#clone').disabled=false;runSearch()}}
}
$('#back').onclick=()=>{$('main').classList.remove('reader');list.querySelector('[aria-selected=true]')?.focus()}
$('#open').onclick=()=>invoke('open')
$('#save').onclick=()=>invoke('save')
$('#clone').onclick=()=>invoke('prepareDraft')
function showDraft(d) {
  pendingDraft=d
  $('.summary strong').title=$('.summary strong').textContent=d.subject||'（无主题）'
  $('.summary p').textContent='保留正文'+(d.count?' · '+d.count+' 个附件（含内嵌图片）':'')
  $('.people').replaceChildren(...[['to','收件人'],['cc','抄送'],['bcc','密送']].map(([name,label])=>{
    const row=element('label'), box=element('input')
    box.type='checkbox';box.name=name;box.disabled=!d.counts[name]
    row.append(box,element('b',label),element('span',d.counts[name]+' 人'));return row
  }))
  $('#draftError').hidden=true
  if(standalone)draft.show()
  else draft.showModal()
  $('#discard').focus()
}
function closeDraft() {
  if(!pendingDraft)return
  // The dialog's close event is queued. Retire the source before another row can be opened.
  pendingDraft=null
  rpc('discard').catch(error)
  draft.close()
  if(!standalone)runSearch()
}
draft.oncancel=e=>{e.preventDefault();if(!creating)closeDraft()}
$('#discard').onclick=$('#draft .dialogTitle button').onclick=()=>{if(!creating)closeDraft()}
$('#create').onclick=async()=>{
  if(!pendingDraft||creating)return
  creating=$('#create').disabled=true
  const keep=[...draft.querySelectorAll('input')].filter(c=>c.checked).map(c=>c.name)
  try {await rpc('clone',{keep});closeDraft()}
  catch(e) {$('#draftError').hidden=false;$('#draftError').textContent=e.message}
  finally {creating=$('#create').disabled=false}
}
function selection() {
  $('#count').textContent='已选 '+selected.size+' 封'
  $('#all').checked=selected.size===results.length
  $('#all').indeterminate=selected.size>0&&selected.size<results.length
  $('#all').disabled=exporting
  $('#saveBatch').disabled=exporting||!!searching||!selected.size
  $('#cancelBatch').textContent=exporting?'停止导出':'取消'
  $('#submit').disabled=exporting||!latest.ready
  $('#order').disabled=exporting
  form.querySelector('[type=reset]').disabled=exporting
}
function toggleBatch(on) {
  if(batch===on)return
  $('main').classList.remove('reader')
  batch=on;selected.clear()
  $('#selection').hidden=!on;$('#batch').hidden=on;selection()
  if(results.length)renderPage(true)
}
$('#batch').onclick=()=>toggleBatch(true)
$('#cancelBatch').onclick=()=>exporting?rpc('stop').catch(error):toggleBatch(false)
$('#all').onchange=()=>{selected.clear();if($('#all').checked)results.forEach((_,i)=>selected.add(i));selection();renderPage(true)}
$('#saveBatch').onclick=async()=>{
  if(exporting||!selected.size)return
  const indices=[...selected]
  exporting=true;selection();renderPage(true)
  try {
    const r=await rpc('batch',{mails:indices.map(ref)})
    r.done.forEach(i=>selected.delete(indices[i]))
    notice((r.stopped?'已停止 · ':'')+'已导出 '+r.done.length+' 封 · 失败 '+r.errors.length+' 封',[r.directory,...r.errors].filter(Boolean).join('\n'))
  }catch(e){error(e)}
  finally{exporting=false;selection();if(selected.size)renderPage(true);else toggleBatch(false);runSearch()}
}
function split(pct,save=true) {
  const value=Math.max(26,Math.min(62,pct))
  $('main').style.setProperty('--left',value+'%')
  $('#split').setAttribute('aria-valuenow',Math.round(value))
  if(save)rpc('width',{width:Math.round(value)}).catch(error)
}
const bar=$('#split')
bar.onpointerdown=e=>bar.setPointerCapture(e.pointerId)
bar.onpointermove=e=>{if(bar.hasPointerCapture(e.pointerId)) split(e.clientX/innerWidth*100,false)}
bar.onpointerup=e=>{if(bar.hasPointerCapture(e.pointerId)) split(e.clientX/innerWidth*100)}
bar.ondblclick=()=>split(36)
bar.onkeydown=e=>{if(['ArrowLeft','ArrowRight'].includes(e.key))split(parseInt(bar.getAttribute('aria-valuenow'))+(e.key==='ArrowLeft'?-2:2))}
document.onkeydown=e=>{
  if(e.isComposing||composing||e.keyCode===229)return
  if(standalone&&e.key==='Escape'&&!creating){closeDraft();return}
  if(draft.open||index.open)return
  if(e.key==='Enter'&&e.target.form===form&&e.target.tagName==='INPUT') {e.preventDefault();search();return}
  if(e.ctrlKey&&e.key.toLowerCase()==='f'){e.preventDefault();$('#keyword').select()}
  if(e.key==='Escape') {
    if(searching||searchTimer||queuedSearch)stopSearch()
    else if($('main').classList.contains('reader'))$('#back').click()
    else if(batch) $('#cancelBatch').click()
    else if(!$('#advanced').hidden) expand(false)
  }
}
rpc('ready').then(data=>{
  standalone=!!data.draft
  bindFrame(data)
  if(standalone){document.body.classList.add('standalone');showDraft(data.draft)}
  else {split(data.width||36,false);syncStatus(data.status);$('#keyword').focus()}
  bus.postMessage({action:'displayed'})
}).catch(e=>{
  empty('无法打开 MailPanel',e.message)
  bus.postMessage({action:'startupError'})
})

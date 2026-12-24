// Only used by the local browser preview. All mail, names and addresses are fictional.
window.chrome ??= {}
window.chrome.webview=new EventTarget()
const examples=[
  ['小满','周末徒步 · 湖边环线和集合时间','这周六我们走湖边环线。路线图和随身物品清单放在附件里了。','summer',['湖边环线图.pdf','徒步清单.xlsx']],
  ['阿树','回复：周末徒步的天气和穿着','早晚温差有点大，湖边风也大，建议多带一件薄外套。','tree',[]],
  ['小溪','上次徒步的照片整理好了','选了几张日落时拍的照片，给大家留个纪念。','stream',['湖畔日落.jpg']],
  ['星野','夜间徒步观星指南','下个晴天一起去看星星吧，附件里是几张常用的星图。','star',['冬季星图.pdf']],
  ['山雀','徒步时听到的鸟鸣','上周在林子里录到了两种不同的鸟叫声，终于认出它们了。','bird',[]],
  ['小鹿','下个月的徒步路线推荐','北边的林间小径重新开放了，沿途有好几处可以休息的地方。','deer',[]],
  ['白云','轻装徒步 · 背包整理心得','把平时常用的小物件放在侧袋里，找起来会方便很多。','cloud',['打包笔记.docx']]
]
const previewItems=Array.from({length:34},(_,i)=>{
  const [senderName,subject,preview,user,attachmentNames]=examples[i%examples.length]
  const date=new Date();date.setHours(10,36,0,0);date.setMinutes(date.getMinutes()-i*73)
  if(i>1)date.setDate(date.getDate()-i)
  const body=i?preview:'大家好，\n\n'+preview+'\n\n全程约 8 公里，大部分是平路。我们会在湖边休息两次，沿途可以拍照。'
  const htmlBody=i?'':body.split('\n\n').map(p=>'<p>'+p+'</p>').join('')+
    '<table><tr><th>时间</th><th>地点</th><th>安排</th></tr><tr><td>09:00</td><td>公园南门</td><td>集合，沿湖向东出发</td></tr><tr><td>11:30</td><td>湖畔草坪</td><td>野餐，拍合照</td></tr></table><br><p>记得带上水和午餐。如果下雨，我们就改到下个周末。</p><p>周六见！<br>小满</p>'
  return {entryId:String(i),storeId:i%4===3?'2':'1',senderName,subject,preview,body,htmlBody,attachmentNames,date:date.toISOString(),
    folderPath:i%4===3?'归档 / 徒步':'示例邮箱 / 收件箱',senderAddress:user+'@example.invalid',to:'阿树、小溪',cc:'星野',bcc:'',importance:i%7===1?'high':'normal',hasAttachments:!!attachmentNames.length}
})
const mockStatus={ready:true,version:'APP_VERSION',stores:[{name:'示例邮箱',id:'1'},{name:'归档',id:'2'}],indexed:24836,total:38,done:38,added:13,updated:2,same:24821,failed:0,lastSync:new Date().toISOString(),next:new Date(Date.now()+300000).toISOString()}
window.chrome.webview.postMessage=function({action,id,mail,query:q,mails,keep,command}) {
  let value={}
  const m=mail&&previewItems[mail.entryId]
  switch(action){
    case 'ready':
      document.getElementById('keyword').value='徒步'
      value=location.hash==='#draft'?{draft:{subject:previewItems[0].subject,counts:{to:2,cc:1,bcc:0},count:2}}:{status:mockStatus}
      break
    case 'window':
      if(command==='maximize')this.dispatchEvent(new MessageEvent('message',{data:{maximized:document.querySelector('[data-command=maximize]').title==='最大化'}}))
      return
    case 'displayed':document.body.dataset.displayed='true';return
    case 'search':{
      let items=previewItems.filter(m=>['subject','sender','body','folder','recipients','cc','keyword'].every(k=>!q[k]||({sender:m.senderName+m.senderAddress,recipients:m.to,folder:m.folderPath,keyword:m.subject+m.body+m.senderName+m.senderAddress+m.to+m.cc}[k]||m[k]).toLowerCase().includes(q[k].toLowerCase()))
        &&(!q.store||m.storeId===q.store)&&(!q.importance||m.importance===q.importance)&&(!q.hasAttachments||m.hasAttachments===(q.hasAttachments==='yes'))
        &&(!q.dateFrom||m.date>=q.dateFrom)&&(!q.dateTo||m.date<q.dateTo+'T23:59:59Z'))
      value={items:q.oldest?items.reverse():items};break
    }
    case 'detail':value={...m,files:m.attachmentNames.map((name,i)=>({index:i+1,name,canOpen:true}))};break
    case 'prepareDraft':value={subject:m.subject,counts:{to:2,cc:1,bcc:0},count:m.attachmentNames.length};break
    case 'clone':window.previewRecipients=keep;notice('预览模式 · 未创建草稿');break
    case 'batch':value={done:[],errors:[],stopped:true,directory:'预览模式 · 未写入文件'};break
    case 'openFile':case 'saveFile':case 'open':case 'save':case 'sync':notice('预览模式 · 未连接 Outlook');break
  }
  queueMicrotask(()=>this.dispatchEvent(new MessageEvent('message',{data:{id,value}})))
}

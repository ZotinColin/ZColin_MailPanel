// Parse in an inert template. Only newly constructed, inert elements enter the sandbox.
function renderBody(mail, highlight) {
  const images=new Map((mail.inlineImages||[]).map(i=>[i.contentId.toLowerCase(),i.dataUrl]))
  const body=document.createElement('div')
  const permitted=new Set('div p span b i u em strong h1 h2 h3 h4 h5 h6 blockquote pre code br hr table thead tbody tfoot tr td th ul ol li sub sup s del center'.split(' '))
  const blocked=new Set('script style head title meta link base iframe object embed svg math template noscript'.split(' '))
  function copy(node,parent,depth) {
    if(node.nodeType===3) { highlight(parent,node.data); return }
    if(node.nodeType!==1 || depth>90 || blocked.has(node.localName)) return
    const tag=node.localName
    if(tag==='img') {
      const src=node.getAttribute('src')||''
      const data=/^cid:/i.test(src) && images.get(src.slice(4).replace(/[<>]/g,'').toLowerCase())
      if(data && /^data:image\/(?:png|gif|bmp|jpe?g|webp);base64,[a-z\d+/=]+$/i.test(data)) {
        const img=document.createElement('img');img.src=data;parent.append(img)
      } else if(node.alt) parent.append(node.alt)
      return
    }
    let out=parent
    if(permitted.has(tag)) {
      out=document.createElement(tag)
      if(tag==='td' || tag==='th') {
        out.colSpan=Math.min(node.colSpan||1,100)
        out.rowSpan=Math.min(node.rowSpan||1,100)
      }
      for(const prop of ['fontWeight','fontStyle','textAlign','textDecorationLine','color']) {
        const value=node.style?.[prop]
        if(value && !value.includes('var(')) out.style[prop]=value
      }
      parent.append(out)
    }
    for(const child of node.childNodes) copy(child,out,depth+1)
  }
  if(mail.htmlBody) {
    const t=document.createElement('template'); t.innerHTML=mail.htmlBody
    for(const child of t.content.childNodes) copy(child,body,0)
  }
  if(!body.textContent.trim()&&!body.querySelector('img')) {
    body.replaceChildren();body.style.whiteSpace='pre-wrap';highlight(body,mail.body||'（无正文）')
  }
  return '<!doctype html><html lang="zh-CN"><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src \'none\'; img-src data:; style-src \'unsafe-inline\'"><style>body{margin:20px 28px;color:#24272a;overflow-wrap:anywhere;font:15px/1.8 "Segoe UI","Microsoft YaHei UI","Noto Sans CJK SC",sans-serif}p{margin:0 0 14px}img{max-width:100%}table{border-collapse:collapse;max-width:100%;font-size:14px}td,th{border:1px solid #e3e5e7;text-align:left;padding:6px 12px}th{background:#f6f6f6}blockquote{margin-left:4px;padding-left:16px;border-left:2px solid #ddd}mark{background:#ffecac;color:inherit}pre{white-space:pre-wrap}@media(max-width:520px){body{margin:16px 20px}}</style><body>'+body.outerHTML+'</body></html>'
}

// ==UserScript==
// @name         淘宝采购清单 · 仅导出勾选项
// @namespace    local.cart.purchase
// @version      1.6.0
// @updateURL    https://raw.githubusercontent.com/happpyj/lab/userscripts/TaobaoCart.user.js
// @downloadURL  https://raw.githubusercontent.com/happpyj/lab/userscripts/TaobaoCart.user.js
// @description  优先采用优惠后预估单价，刷新后自动滚动加载并恢复勾选，预览已勾选的购物车商品，在本地生成带型号链接的 Excel。
// @match        https://*.taobao.com/*
// @match        https://*.tmall.com/*
// @sandbox      DOM
// @grant        GM_registerMenuCommand
// @grant        GM_getValue
// @grant        GM_setValue
// @run-at       document-end
// @noframes
// ==/UserScript==
(()=>{
'use strict';
const all=(e,s)=>Array.from(e.querySelectorAll(s)), txt=e=>(e?.innerText||e?.textContent||'').replace(/\s+/g,' ').trim();
const digits=v=>/^0*[1-9]\d*$/.test(v||'')?String(v):'';
function product(a){
 try{
 const u=new URL(a.href), id=digits(u.searchParams.get('id')||u.searchParams.get('itemId'));
 if(!id||! /^(item\.taobao\.com|detail\.tmall\.(com|hk)|detail\.tmall\.com\.hk|item\.tmall\.com)$/.test(u.hostname))return null;
 return {a,id,base:'https://'+u.hostname+'/item.htm?id='+id,sku:digits(u.searchParams.get('skuId')||u.searchParams.get('skuid')||u.searchParams.get('sku_id'))};
 }catch{return null}
}
const boxes='input[type=checkbox],[role=checkbox],[aria-checked],.cart-checkbox,[class*="checkbox" i],[class*="checkBoxIcon"],[class*="checkWrap" i],[class*="checkIcon" i]';
function selected(row){
 const controls=all(row,boxes).filter(c=>!c.closest('[hidden],[aria-hidden=true]')&&!c.matches('[class*="shopCheck" i],[class*="selectAll" i]'));
 const native=controls.filter(c=>c.type==='checkbox');
 if(native.length)return native.length===1&&native[0].checked&&!native[0].disabled&&!native[0].indeterminate;
 const aria=controls.filter(c=>c.hasAttribute('aria-checked'));
 if(aria.length)return aria.length===1&&aria[0].getAttribute('aria-checked')==='true'&&aria[0].getAttribute('aria-disabled')!=='true';
 const active=e=>/(^|[\s_-])(checked|selected|isChecked|isSelected|checkboxChecked|checkboxSelected|checkBoxOn|checkIconChecked)([\s_-]|$)/i.test(e.getAttribute('class')||'');
 return controls.some(c=>active(c)||all(c,'[class]').some(active));
}
const qtySel='input[type=number],input[type=text],input[inputmode=numeric],input:not([type]),[role=spinbutton],.quantity,[class*="quantity" i],[class*="amountInput" i],[class*="countValue" i]';
const specSel='.item-props,.sku,[class*="sku" i],[class*="propText" i],[class*="itemProps" i],[class*="propInfo" i]';
const priceSel='.price-now,[class*="price" i]';
function unitPrice(row){
 const ignore='del,s,strike,[hidden],[aria-hidden=true],[class*="original" i],[class*="originPrice" i],[class*="oldPrice" i],[class*="priceOld" i],[class*="priceOrigin" i],[class*="linePrice" i],[class*="total" i],[class*="subtotal" i],[class*="sumPrice" i],[class*="discountAmount" i],[class*="savePrice" i],[class*="freight" i]';
 const current='.price-now,[class*="currentPrice" i],[class*="priceCurrent" i],[class*="salePrice" i],[class*="actualPrice" i],[class*="realPrice" i],[class*="finalPrice" i],[class*="priceNow" i],[class*="promoPrice" i],[class*="unitPrice" i]';
 const hidden=e=>{const s=window.getComputedStyle(e);return s.display==='none'||s.visibility==='hidden'||s.textDecorationLine?.includes('line-through')};
 function clean(e){
 if(e.matches(ignore)||hidden(e))return ' ';
 return [...e.childNodes].map(n=>n.nodeType===3?n.nodeValue:n.nodeType===1?clean(n):'').join('');
 }
 // The cart may render the label, currency and decimal in separate siblings.
 // Only use an amount immediately following a visible unit-price label.
 const promo=/(?:优惠后|优惠价|券后|到手|预估价|折后价)/;
 const compact=s=>s.replace(/[\s,，\u200b]/g,'').replace(/．/g,'.');
 if(promo.test(compact(row.textContent))){
  const text=compact([...row.childNodes].map(n=>n.nodeType===3?n.nodeValue:
   n.nodeType===1&&!n.matches('a[href*="item.htm"],script,style,'+specSel)?clean(n):'').join(''));
  const matches=new Set();
  const labeled=/(?:店铺|跨店|平台|商品)?(?:预估|预计)?(?:优惠后|券后|折后价|优惠价|到手价?|预估价)(?:预估|预计)?(?:到手价?|单价|价格|价)?[:：]?[¥￥]?(\d+(?:\.\d{1,4})?)(?![\d.]|[-~～至]|折|%|件起)/g;
  for(const m of text.matchAll(labeled)){
   if(/(?:合计|小计|总价|共计|共省|已省|运费)[:：]?$/.test(text.slice(0,m.index)))continue;
   matches.add(Number(m[1]));
  }
  if(matches.size)return matches.size===1?[...matches][0]:'';
 }
 for(const sel of [current,priceSel]){
 const values=new Set();
 for(const e of all(row,sel)){
 if(e.closest(ignore)||e.parentElement.closest(sel)&&row.contains(e.parentElement.closest(sel)))continue;
 const t=clean(e).replace(/[\s,，]/g,'').replace(/．/g,'.');
 if(/^(原价|划线价|合计|小计|已省|优惠金额|运费)/.test(t))continue;
 const hit=t.match(/^(?:(?:优惠后|优惠价|折后价?|券后价?|活动价|淘宝价|到手价|现价|单价|促销价|预估价|价格)[:：]?)?[¥￥]?(\d+(?:\.\d{1,4})?)元?(?:\/(?:件|个|套|米|包))?$/);
 if(hit)values.add(+hit[1]);
 else{
 const money=[...t.matchAll(/[￥¥](\d+(?:\.\d{1,4})?)(?![\d.])/g)];
 if(money.length===1&&!/满|减|省|起|小计|合计|运费|原价|划线|折扣金额|[-~至]/.test(t))values.add(+money[0][1]);
 else if(money.length>1)return '';
 }
 }
 if(values.size)return values.size===1?[...values][0]:'';
 }
 return '';
}
function subtotal(q,p){return q&&p!==''?Math.round(Math.round(p*10000)*q/100)/100:''}

function read(visit){
 const items=[],seen=new Set();let skipped=0;
 for(const p of all(document,'a[href]').map(product).filter(Boolean)){
 let row=p.a.parentElement;
 while(row&&row!==document.body){
 if(seen.has(row)){row=null;break}
 if(row.querySelector(boxes)&&row.querySelector(qtySel+','+specSel+','+priceSel))break;
 row=row.parentElement;
 }
 if(!row||row===document.body||!row.getClientRects().length)continue;
 seen.add(row);
 if(!visit&&!selected(row))continue;
 const links=all(row,'a[href]').map(product).filter(Boolean);
 const q=all(row,qtySel).map(e=>digits(e.value||e.getAttribute('aria-valuenow')||txt(e))).filter(Boolean);
 if(links.some(l=>l.id!==p.id)||all(row,'input[type=checkbox]').length>1||all(row,'input').filter(i=>i.matches(qtySel)&&digits(i.value)).length>1||new Set(q).size>1||row.querySelector('[class*="shopHeader" i],.shop-info')){skipped++;continue}
 const skus=new Set(links.map(l=>l.sku).filter(Boolean));
 for(const el of [row,...all(row,'[data-sku-id],[data-skuid]')]){
 const sku=digits(el.dataset.skuId||el.dataset.skuid);if(sku)skus.add(sku);
 }
 const sku=skus.size===1?[...skus][0]:'';
 const url=p.base+(sku?'&skuId='+sku:'');
 const title=links.flatMap(l=>[txt(l.a),l.a.title,l.a.querySelector('img')?.alt]).filter(Boolean).sort((a,b)=>b.length-a.length)[0]||txt(row.querySelector('[class*="title" i]'))||'商品 '+p.id;
 const spec=[...new Set(all(row,specSel).filter(e=>!e.parentElement.closest(specSel)||!row.contains(e.parentElement.closest(specSel))).map(txt).filter(Boolean))].join(' / ').replace(/修改$/,'')||'待核对';
 if(visit){
  if(skus.size<=1&&(sku||spec!=='待核对'))visit(row,p.id+':'+(sku?'sku:'+sku:'spec:'+spec.trim().replace(/\s+/g,' ')));
  continue;
 }
 let shop='';
 for(let e=row;e&&e!==document.body;e=e.parentElement){
 const names=[...new Set(all(e,'.shop-name,[class*="shopName" i],[class*="shop-name" i],a[href*="shop.taobao.com"],a[href*=".tmall.com/shop/"]').map(txt).filter(Boolean))];
 if(names.length){if(names.length===1)shop=names[0];break}
 }
 const price=unitPrice(row);
 const qty=q.length?Number(q[0]):'';
 items.push([title,spec,qty,price,qty&&price!==''?Math.round(price*qty*100)/100:'',shop,url,sku,sku?'含 SKU，请核对':'仅商品页，需手选型号']);
 }
 return {items,skipped};
}
// Store UTF-8 XML parts in a ZIP archive without external dependencies.
function zip(files){
 const enc=new TextEncoder(), parts=[],index=[];let offset=0;
 function bytes(...nums){return Uint8Array.from(nums.flatMap(([n,k])=>Array.from({length:k},(_,i)=>n>>>(8*i)&255)))}
 const w=n=>[n,2],d=n=>[n,4];
 for(const [path,xml] of Object.entries(files)){
 const name=enc.encode(path),data=enc.encode(xml);let crc=-1;
 for(const b of data){crc^=b;for(let i=0;i<8;i++)crc=(crc>>>1)^((crc&1)?0xedb88320:0)}
 const info=[w(20),w(0),w(0),w(0),w(33),d(~crc),d(data.length),d(data.length),w(name.length),w(0)];
 const hdr=bytes(d(0x04034b50),...info);
 parts.push(hdr,name,data);
 index.push(bytes(d(0x02014b50),w(20),...info,w(0),w(0),w(0),d(0),d(offset)),name);
 offset+=hdr.length+name.length+data.length;
 }
 const n=index.length/2;
 return new Blob([...parts,...index,bytes(d(0x06054b50),w(0),w(0),w(n),w(n),d(index.reduce((s,a)=>s+a.length,0)),d(offset),w(0))],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}
const headers=['商品名称','已选规格','数量','单价参考','小计参考','采购备注','定制','店铺','商品链接','SKU ID','型号提示'];
function excel(items){
 const esc=v=>String(v).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;');
 const ns='http://schemas.openxmlformats.org/',main=ns+'spreadsheetml/2006/main',r=ns+'officeDocument/2006/relationships';
 const rels=entries=>'<Relationships xmlns="'+ns+'package/2006/relationships">'+entries.map(([type,target],i)=>'<Relationship Id="r'+i+'" Type="'+r+'/'+type+'" Target="'+esc(target)+'"'+(type==='hyperlink'?' TargetMode="External"':'')+'/>').join('')+'</Relationships>';
 const rows=[headers,...items.map(a=>[...a.slice(0,5),a[10],a[9],...a.slice(5,9)])].map((row,i)=>'<row r="'+(i+1)+'" ht="'+(i?Math.min(405,Math.max(54,17*row[5].split(/\n/).reduce((n,t)=>n+Math.max(1,Math.ceil(t.length/20)),0))):25)+'" customHeight="1">'+row.map((v,j)=>'<c r="'+'ABCDEFGHIJK'[j]+(i+1)+'" s="'+(!i?1:row[6]?(j===8?4:3):j===8?2:0)+'" '+(typeof v==='number'?'t="n"><v>'+v+'</v>':'t="inlineStr"><is><t>'+esc(v)+'</t></is>')+'</c>').join('')+'</row>').join('');
 const cols=[46,36,9,13,13,46,10,22,43,22,25].map((v,i)=>'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+v+'" customWidth="1"/>').join('');
 return zip({
 '[Content_Types].xml':'<Types xmlns="'+ns+'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+[['workbook','sheet.main'],['worksheets/sheet1','worksheet'],['styles','styles']].map(([p,t])=>'<Override PartName="/xl/'+p+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.'+t+'+xml"/>').join('')+'</Types>',
 '_rels/.rels':rels([['officeDocument','xl/workbook.xml']]),
 'xl/workbook.xml':'<workbook xmlns="'+main+'" xmlns:r="'+r+'"><sheets><sheet name="采购清单" sheetId="1" r:id="r0"/></sheets></workbook>',
 'xl/_rels/workbook.xml.rels':rels([['worksheet','worksheets/sheet1.xml'],['styles','styles.xml']]),
 'xl/styles.xml':'<styleSheet xmlns="'+main+'"><fonts count="3"><font><sz val="11"/></font><font><b/><color rgb="FFFFFFFF"/></font><font><u/><color rgb="FF1167AE"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF145561"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFE699"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5">'+[0,1,2,3,4].map(i=>'<xf xfId="0" fontId="'+([0,1,2,0,2][i])+'" fillId="'+(i===1?2:i>=3?3:0)+'" borderId="0" numFmtId="0" applyAlignment="1" applyFill="1" applyFont="1"><alignment vertical="center" wrapText="1"/></xf>').join('')+'</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
 'xl/worksheets/sheet1.xml':'<worksheet xmlns="'+main+'" xmlns:r="'+r+'"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>'+cols+'</cols><sheetData>'+rows+'</sheetData><autoFilter ref="A1:K'+(items.length+1)+'"/><hyperlinks>'+items.map((_,i)=>'<hyperlink ref="I'+(i+2)+'" r:id="r'+i+'"/>').join('')+'</hyperlinks></worksheet>',
 'xl/worksheets/_rels/sheet1.xml.rels':rels(items.map(a=>['hyperlink',a[6]]))
 });
}
const host=document.createElement('div'),root=host.attachShadow({mode:'open'});
function mount(){
 if(!document.body)return;
 if(!host.isConnected)document.body.append(host);
}

function add(parent,tag,label=''){
 const e=document.createElement(tag);e.textContent=label;parent.append(e);return e;
}
add(root,'style',`
:host{all:initial;font:14px/1.6 system-ui,sans-serif;color:#173842}
button{background:#10616a;color:white;font:600 14px system-ui;border:none;border-radius:9px;padding:11px 17px;cursor:pointer}
button:hover{background:#084752}button:disabled{opacity:.4;cursor:default}
#export{position:fixed;right:24px;bottom:128px;z-index:2147483646;box-shadow:0 3px 15px #1234}
dialog{width:min(1250px,92vw);padding:24px;border:none;border-radius:16px;color:#173842}
dialog::backdrop{background:#07242d77}h2{margin:0}section{max-height:53vh;overflow:auto}
table{font:14px/1.6 system-ui;border-collapse:collapse;width:100%}th,td{text-align:left;padding:9px;border-bottom:1px solid #dae6e9;overflow-wrap:anywhere}
th{position:sticky;top:0;background:#eaf3f4}td:first-child{width:24%}td:nth-child(2){width:21%}a{color:#006aa1}
table{min-width:870px}td:last-child{width:25%}tr.custom{background:#ffe699}textarea,input{font:inherit;border:1px solid #b7cbd0;border-radius:5px;padding:5px;box-sizing:border-box}
textarea{width:100%;min-height:64px;resize:vertical}input[type=number]{width:92px}input.missing{border-color:#c44;background:#fff3ef}small{display:block;color:#556578}input[type=checkbox]{width:19px;height:19px;accent-color:#10616a}
footer{text-align:right;margin-top:18px}footer button:first-child{margin-right:10px;background:#e5eef0;color:#173842}
`);
const btn=add(root,'button','导出勾选商品 · 1.6'),dlg=add(root,'dialog');btn.id='export';
function preview(){
 if(dlg.open)return;
 const {items,skipped}=read();
 dlg.replaceChildren();
 add(dlg,'h2','采购清单预览 · '+items.length+' 行');
 add(dlg,'p',(skipped?'已跳过 '+skipped+' 个无法区分的区域。':'')+(items.length?'请与购物车逐行核对。优先采用页面显示的优惠后预估单价，空白可手填。实际金额以结算页为准。点击链接可核对型号。':'没有识别到勾选商品。请勾选商品并滚动加载后重试。'));
 const snapshot=JSON.stringify(items);
 const notice=add(dlg,'p','勾选定制后整行标黄。定制与备注按商品型号自动保存，单价修改仅本次有效。');
 const table=add(add(dlg,'section'),'table'),head=add(table,'tr');
 for(const h of ['商品 / 链接','已选规格','数量','单价','小计','定制','采购备注'])add(head,'th',h);
 const editors=[];
 for(const a of items){
 const tr=add(table,'tr'),cell=add(tr,'td');
 const link=add(cell,'a',a[0]);link.href=a[6];link.target='_blank';link.rel='noopener noreferrer';
 add(cell,'small',a[7]?'SKU '+a[7]:'需手选型号');
 add(tr,'td',a[1]);add(tr,'td',a[2]);
 const price=add(add(tr,'td'),'input');price.type='number';price.min='0';price.max='99999999';price.step='0.0001';price.value=a[3];price.placeholder='待补';price.title='修改仅本次有效';
 const sum=add(tr,'td');
 const custom=add(add(tr,'td'),'input');custom.type='checkbox';
 const note=add(add(tr,'td'),'textarea');note.placeholder='如：按图加工，先确认尺寸';note.maxLength=2000;
 const key='purchase:'+new URL(a[6]).searchParams.get('id')+':'+(a[7]?'sku:'+a[7]:'spec:'+a[1].trim().replace(/\s+/g,' '));
 const entry={key,custom,note,a,tr,price};editors.push(entry);
 function show(c,n){custom.checked=c;if(note.value!==n)note.value=n;tr.classList.toggle('custom',c);a[9]=c?'定制':'';a[10]=n}
 entry.show=show;
 const record=GM_getValue(key,{});
 show(!!record.custom,record.note||'');
 function remember(){
 const c=custom.checked,n=note.value;
 for(const ed of editors)if(ed.key===key)ed.show(c,n);
 try{GM_setValue(key,{custom:c,note:n});notice.textContent='定制标记和备注已保存到油猴。单价修改仅本次有效。'}
 catch{notice.textContent='保存失败，当前内容仍可导出。请检查油猴存储权限。'}
 }
 custom.onchange=note.oninput=remember;
 function update(){
 a[3]=price.validity.valid&&price.value!==''?price.valueAsNumber:'';
 a[4]=subtotal(a[2],a[3]);sum.textContent=a[4]===''?'—':a[4].toFixed(2);
 price.classList.toggle('missing',a[3]==='');
 }
 price.oninput=update;update();
 }
 const foot=add(dlg,'footer');add(foot,'button','返回').onclick=()=>dlg.close();
 const save=add(foot,'button','下载 Excel');save.disabled=!items.length;
 save.onclick=()=>{
 if(JSON.stringify(read().items)!==snapshot){alert('购物车内容有变化，请返回重新预览。');return}
 for(const e of editors)if(!e.price.reportValidity())return;
 const missing=items.filter(a=>a[3]==='').length;
 if(missing&&!confirm('还有 '+missing+' 行缺单价，保留空白继续导出吗？'))return;
 const a=add(root,'a');a.href=URL.createObjectURL(excel(items));a.download='淘宝采购清单-'+new Date().toLocaleDateString('sv-SE')+'.xlsx';a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),30000);dlg.close();
 };
 dlg.showModal();
}
function openList(){
 try{mount();preview()}catch(e){alert('淘宝采购清单 1.6 打开失败：'+e.message)}
}
btn.onclick=openList;
function status(){
 const n=all(document,'a[href]').filter(product).length;
 alert('淘宝采购清单 1.6 已启动\n商品链接数（含重复）：'+n+'\n勾选框候选元素：'+all(document,boxes).length+'\n已识别勾选行：'+read().items.length+'\n以上仅统计当前页面已加载的内容。');
}
if(typeof GM_registerMenuCommand==='function'){
 GM_registerMenuCommand('打开采购清单 1.6',openList);
 GM_registerMenuCommand('检查脚本状态 1.6',status);
}
// Remember the current tab's selection only across a reload.
function cartPage(){
 const u=window.location;
 return /cart/i.test(u.hostname+u.pathname+u.hash.split('?')[0])||/购物车/.test(document.title.slice(0,16));
}
function choiceControl(row){
 const list=all(row,boxes).filter(e=>!e.closest('[hidden],[aria-hidden=true],[aria-disabled=true],[inert],[class*="shopCheck" i],[class*="selectAll" i],[class*="disabled" i]'));
 const native=list.filter(e=>e.type==='checkbox'), aria=list.filter(e=>e.hasAttribute('aria-checked'));
 const candidates=native.length?native:aria.length?aria:list.filter(e=>!list.some(o=>o!==e&&o.contains(e)));
 if(candidates.length!==1)return;
 const el=candidates[0];
 if(el.matches(':disabled')||el.indeterminate||el.getAttribute('aria-checked')==='mixed'||el.closest('a[href]')||el.querySelector('a[href]')||typeof el.click!=='function')return;
 if(el.tagName==='BUTTON'&&el.form&&el.type!=='button')return;
 return el;
}
function choices(){
 const map=new Map();
 read((row,key)=>{
  const el=choiceControl(row);
  map.set(key,map.has(key)||!el?null:{el,on:selected(row)});
 });
 return map;
}
function cartScroller(map){
 const page=document.scrollingElement||document.documentElement;
 for(const item of map.values()){
  if(!item)continue;
  for(let p=item.el.parentElement;p&&p!==document.body&&p!==page;p=p.parentElement){
   if(p.clientHeight>=160&&/auto|scroll|overlay/.test(window.getComputedStyle(p).overflowY))return p;
  }
  break;
 }
 return page;
}
function rememberChecks(){
 const storeKey='local.cart.purchase.reload.v1', path=window.location.pathname;
 let previousTop, pending=new Set(), attempted=new Set(), timer, stopped=false;
 try{
  const raw=window.sessionStorage.getItem(storeKey);
  window.sessionStorage.removeItem(storeKey);
  if(raw&&cartPage()&&window.performance.getEntriesByType?.('navigation')[0]?.type==='reload'){
   const rec=JSON.parse(raw);
   if(rec.path===path&&Date.now()-rec.time<120000&&Array.isArray(rec.keys)){pending=new Set(rec.keys);if(Number.isFinite(rec.top))previousTop=rec.top}
  }
 }catch{}
 let scroller, startTop, bottomSince, nudged, lastSize, lastCount, moved=false;
 function jump(y){
  if(scroller.scrollTo)scroller.scrollTo({top:y,behavior:'instant'});
  else scroller.scrollTop=y;
 }
 function stop(finish=false){
  if(stopped)return;
  if(finish&&scroller?.isConnected&&(moved||previousTop!=null))jump(previousTop??startTop);
  const missing=pending.size;
  stopped=true;window.clearTimeout(timer);pending.clear();btn.textContent=finish&&missing?'导出勾选商品 · '+missing+' 项未恢复':'导出勾选商品 · 1.6';
 }
 window.addEventListener('pagehide',()=>{
  try{
   if(!cartPage())return;
   const keys=new Set(pending);
   const visible=choices();
   const top=moved&&!stopped?(previousTop??startTop):cartScroller(visible).scrollTop;
   for(const [key,item] of visible){
    if(item?.on)keys.add(key);
    else if(!item||!pending.has(key))keys.delete(key);
   }
   window.sessionStorage.setItem(storeKey,JSON.stringify({top,path:window.location.pathname,time:Date.now(),keys:[...keys]}));
  }catch{}
  finally{stop()}
 });
 if(!pending.size)return;
 function manual(e){
  if(!e.isTrusted||stopped)return;
  if(e.type!=='keydown'||['Escape',' ','Enter','Home','End','PageDown','PageUp','ArrowUp','ArrowDown'].includes(e.key))stop();
 }
 for(const name of ['pointerdown','click','keydown','wheel','touchstart'])window.addEventListener(name,manual,{capture:true,passive:true});
 const deadline=Date.now()+120000+pending.size*2500;
 function restore(){
  if(stopped||dlg.open||!cartPage()||window.location.pathname!==path)return stop();
  const current=choices();
  for(const key of pending)if(current.get(key)?.on)pending.delete(key);
  if(!pending.size||Date.now()>deadline)return stop(true);
  btn.textContent='恢复勾选中 · 剩余 '+pending.size;
  for(const key of pending){
   const item=current.get(key);
   if(!item||attempted.has(key))continue;
   attempted.add(key);
   bottomSince=null;
   item.el.click();
   timer=window.setTimeout(restore,650);
   return;
  }
  // Let the cart mount before looking for a nested scroll container.
  if(!current.size&&!scroller){
   timer=window.setTimeout(restore,600);
   return;
  }
  if(!scroller?.isConnected){
   scroller=cartScroller(current);
   startTop=scroller.scrollTop;
   bottomSince=null;
  }
  const height=scroller.clientHeight||window.innerHeight;
  const max=Math.max(0,scroller.scrollHeight-height);
  if(lastSize!==max||lastCount!==current.size)bottomSince=null;
  lastSize=max;lastCount=current.size;
  if(!moved&&scroller.scrollTop>1){
   jump(0);moved=true;
  }else if(scroller.scrollTop<max-1){
   moved=true;
   jump(Math.min(max,scroller.scrollTop+Math.ceil(height*0.8)));
  }else{
   if(bottomSince==null){bottomSince=Date.now();nudged=false}
   if(Date.now()-bottomSince>=12000)return stop(true);
   // Re-enter the lazy-load threshold if the page opened at the bottom.
   if(!nudged&&max>0&&Date.now()-bottomSince>2500&&scroller.scrollTop>=max-1){
    nudged=true;moved=true;jump(Math.max(0,max-Math.min(height/2,300)));
   }
  }
  timer=window.setTimeout(restore,500);
 }
 timer=window.setTimeout(restore,1000);
}
rememberChecks();
function refresh(){
 if(cartPage())mount();
 else if(!dlg.open)host.remove();
}
refresh();
window.setInterval(refresh,1800);
})();

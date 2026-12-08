# -*- coding: utf-8 -*-
"""
editor_html.py  -  محرك الكتابة الداخلي (QWebEngineView + QWebChannel)
=====================================================================
يحتوي هذا الملف على:
  1) EDITOR_CSS      : تنسيق الأوراق (A4 حقيقية بظلال ناعمة فوق خلفية #E6E6E6) والمسطرة.
  2) EDITOR_JS       : محرك جافاسكربت (تقسيم الصفحات، التراجع/الإعادة، الجداول، الصور،
                       الأشكال، البحث والاستبدال، الرأس والتذييل، المسطرة ... إلخ).
  3) EditorBridge    : كائن QObject مُسجَّل في QWebChannel (جسر JS <-> Python).
  4) EditorWidget    : عنصر العرض الذي تستخدمه النافذة الرئيسية.

معمارية التصفح (Pagination)
---------------------------
* كل المحتوى داخل عنصر واحد قابل للتحرير (#flow) فيعمل التحديد والنسخ والحذف
  والتنقل بالأسهم عبر الصفحات بشكل طبيعي تماماً.
* الأوراق البيضاء (#papers) طبقة خلفية مرسومة تحت المحتوى، والرأس/التذييل (#hfl)
  طبقة شفافة فوقه.
* عندما تتجاوز فقرة/عنصر قائمة/صف جدول حدّ الصفحة يُدرج المحرك "فاصلاً" غير
  قابل للتحرير (.pgsp) ارتفاعه يدفع باقي المحتوى إلى أعلى الصفحة التالية. يمكن
  أن يقع الفاصل داخل الفقرة نفسها (تقسيم عند سطر) مع مراقبة الأسطر الوحيدة
  (Widow/Orphan). تُحذف الفواصل كلها قبل الحفظ واللقطات (getHTML).
* التراجع/الإعادة مبنيّان على لقطات HTML خاصة بنا لأن تعديلات DOM البرمجية لا
  تدخل في سجل المتصفح (وإلا لانهار سجل التراجع الأصلي).
"""
import json

from PyQt5.QtCore import QObject, QUrl, pyqtSignal, pyqtSlot, Qt, QFile, QIODevice
from PyQt5.QtGui import QDesktopServices
from PyQt5.QtWebChannel import QWebChannel
from PyQt5.QtWebEngineWidgets import (QWebEngineView, QWebEnginePage,
                                      QWebEngineSettings)
from PyQt5.QtWidgets import QWidget, QVBoxLayout, QMenu

# ---------------------------------------------------------------------------
#  CSS
# ---------------------------------------------------------------------------
EDITOR_CSS = r"""
:root{--pw:210mm;--ph:297mm;--mt:25.4mm;--mb:25.4mm;--ml:25.4mm;--mr:25.4mm;
  --pgbg:#ffffff;--pbi:8mm;--pbw:1px;--pbs:solid;--pbc:#000000}
*{box-sizing:border-box}
html{scroll-padding-top:44px;scroll-padding-bottom:40px}
html,body{margin:0;padding:0;background:#E6E6E6;color:#000;
  font-family:Calibri,'Segoe UI',Tahoma,Arial,sans-serif;font-size:11pt;
  overflow-x:auto;overflow-y:scroll}
::-webkit-scrollbar{width:17px;height:17px}
::-webkit-scrollbar-track{background:#F1F1F1}
::-webkit-scrollbar-thumb{background:#C1C1C1;border:3px solid #F1F1F1}
::-webkit-scrollbar-thumb:hover{background:#A8A8A8}
::-webkit-scrollbar-corner{background:#F1F1F1}

#ruler-wrap{position:fixed;left:0;top:0;right:17px;height:22px;z-index:60;
  background:#E6E6E6;overflow:hidden;-webkit-user-select:none;user-select:none}
#ruler{display:block}
body.no-ruler #ruler-wrap,body.reading #ruler-wrap{display:none}
#workspace{padding-top:22px}
body.no-ruler #workspace,body.reading #workspace{padding-top:0}

#pages{width:max-content;min-width:100%;padding:16px 24px 60px 24px}
#sheet{position:relative;width:var(--pw);margin:0 auto}
#papers{position:absolute;left:0;top:0;width:100%;height:100%;pointer-events:none;z-index:1}
.paper{position:absolute;left:0;width:100%;height:var(--ph);background-color:var(--pgbg);
  box-shadow:0 0 0 1px rgba(0,0,0,.07),0 1px 3px rgba(0,0,0,.18),0 4px 14px rgba(0,0,0,.16)}
.paper.bordered::after{content:'';position:absolute;left:var(--pbi);top:var(--pbi);
  right:var(--pbi);bottom:var(--pbi);border:var(--pbw) var(--pbs) var(--pbc);pointer-events:none}
body.gridlines .paper{
  background-image:linear-gradient(to right,rgba(0,0,0,.14) 1px,transparent 1px),
                   linear-gradient(to bottom,rgba(0,0,0,.14) 1px,transparent 1px);
  background-size:10mm 10mm;background-position:var(--ml) var(--mt)}

.wflow{padding:var(--mt) var(--mr) var(--mb) var(--ml);overflow-wrap:break-word;word-wrap:break-word;
  white-space:pre-wrap;tab-size:36pt;-moz-tab-size:36pt}
#flow{position:relative;z-index:2;outline:none;display:flow-root;min-height:200px;caret-color:#000}
body.hf-mode #flow{opacity:.35}
#hfl{position:absolute;left:0;top:0;width:100%;height:100%;z-index:3;pointer-events:none}
.hfpage{position:absolute;left:0;width:100%;height:var(--ph);pointer-events:none}
.hdr,.ftr{position:absolute;left:var(--ml);right:var(--mr);pointer-events:auto;
  font-size:10pt;color:#404040;min-height:9mm;outline:none;overflow:visible;
  -webkit-user-select:none;user-select:none;white-space:pre-wrap}
.hdr{top:12.5mm}.ftr{bottom:12.5mm;display:flex;flex-direction:column;justify-content:flex-end}
.hdr p,.ftr p{margin:0;line-height:1.2}
.hdr:not(.editing),.ftr:not(.editing){pointer-events:none}
.hdr.editing,.ftr.editing{-webkit-user-select:text;user-select:text;color:#000;
  outline:1px dashed #2B579A;background:rgba(255,255,255,.95);z-index:5}
.hdr.editing::before,.ftr.editing::before{content:attr(data-label);position:absolute;
  left:0;top:-20px;background:#2B579A;color:#fff;font:9pt 'Segoe UI',Tahoma,sans-serif;
  padding:1px 10px;direction:ltr}
.ftr.editing::before{top:auto;bottom:-20px}
body.hf-mode .hdr:not(.editing),body.hf-mode .ftr:not(.editing){opacity:.5}

/* ----------  عناصر المحتوى  ---------- */
.wflow p,.wflow>div:not(.pbreak):not(.tbx):not(.pgsp){margin:0 0 8pt 0;line-height:1.32}
.wflow h1,.wflow h2,.wflow h3,.wflow h4,.wflow h5,.wflow h6{font-weight:normal;line-height:1.25}
.wflow h1{font-family:'Calibri Light','Segoe UI Light',Calibri,'Segoe UI',Tahoma,sans-serif;
  font-size:16pt;color:#2F5496;margin:12pt 0 0 0}
.wflow h2{font-family:'Calibri Light','Segoe UI Light',Calibri,'Segoe UI',Tahoma,sans-serif;
  font-size:13pt;color:#2F5496;margin:2pt 0 0 0}
.wflow h3{font-family:'Calibri Light','Segoe UI Light',Calibri,'Segoe UI',Tahoma,sans-serif;
  font-size:12pt;color:#1F3763;margin:2pt 0 0 0}
.wflow h4,.wflow h5,.wflow h6{font-size:11pt;color:#2F5496;font-style:italic;margin:2pt 0 0 0}
.wflow blockquote{margin:10pt 43.2pt 8pt 43.2pt;font-style:italic;color:#404040;
  text-align:center;line-height:1.32}
.wflow ul,.wflow ol{margin:0 0 8pt 0;padding-inline-start:36pt}
.wflow li{line-height:1.32}
.wflow li>ul,.wflow li>ol{margin:0}
.wflow pre{font-family:Consolas,'Courier New',monospace;margin:0 0 8pt 0}
.wflow table.wt{border-collapse:collapse;table-layout:fixed;width:100%;margin:0 0 8pt 0}
.wflow table.wt>colgroup>col{min-width:0}
.wflow table.wt td,.wflow table.wt th{border:1px solid #000;padding:2px 5.4pt;vertical-align:top;
  word-wrap:break-word;overflow-wrap:break-word}
.wflow table.wt.nb td,.wflow table.wt.nb th{border:none}
.wflow table.wt.grayhead tr:first-child td{background:#D9D9D9;font-weight:bold}
.wflow td p,.wflow th p{margin:0}
.wflow a{color:#0563C1;text-decoration:underline}
.wflow img{vertical-align:middle;max-width:100%}
.wflow img[style*=width]{max-width:none}
.wflow hr{border:none;border-top:1px solid #000;margin:6pt 0}
.fld{background:rgba(120,120,120,.2);padding:0 1px}
.hdr .fld,.ftr .fld{background:transparent}
.hdr.editing .fld,.ftr.editing .fld{background:rgba(120,120,120,.2)}
.wflow .tbx{display:block;border:1px solid #000;padding:6px 8px;margin:0 0 8pt 0;width:240px;
  min-height:48px;background:#fff;white-space:normal}
.wflow .tbx.al-c{margin-left:auto;margin-right:auto}
.wflow .tbx.al-r{margin-left:auto;margin-right:0}
.wflow .tbx-in{display:block;outline:none;min-height:1.3em}
.wflow .tbx-in p{margin:0 0 4pt 0}
.wflow .shp{display:inline-block;vertical-align:middle;line-height:0}
.wflow .shp svg{display:block}
.wflow .pbreak{position:relative;height:22px;margin:0;line-height:22px;text-align:center;
  font:8pt 'Segoe UI',Tahoma,sans-serif;color:#6A6A6A;-webkit-user-select:none;user-select:none;
  white-space:normal;cursor:default;direction:ltr}
.wflow .pbreak::before{content:'';position:absolute;left:0;right:0;top:50%;border-top:1px dashed #8A8A8A}
.wflow .pbreak::after{content:attr(data-label);position:relative;background:var(--pgbg);padding:0 8px}
.wflow .pgsp{display:block;margin:0;padding:0;border:0;height:0;-webkit-user-select:none;user-select:none}
.wflow span.pgsp{display:inline-block;width:100%;vertical-align:top;line-height:0;font-size:0}
.wflow tr.pgsp{display:table-row}
.wflow tr.pgsp td{padding:0 !important;border:0 !important;background:transparent !important}
.wflow li.pgsp{display:block;list-style:none}
.wflow [data-pgtop]{margin-top:0 !important}

#objbox{position:absolute;display:none;border:1px solid #2B579A;z-index:40;pointer-events:none}
#objbox .h{position:absolute;width:9px;height:9px;background:#fff;border:1px solid #2B579A;pointer-events:auto}
#objbox .h[data-h=nw]{left:-5px;top:-5px;cursor:nwse-resize}
#objbox .h[data-h=n]{left:50%;margin-left:-4px;top:-5px;cursor:ns-resize}
#objbox .h[data-h=ne]{right:-5px;top:-5px;cursor:nesw-resize}
#objbox .h[data-h=e]{right:-5px;top:50%;margin-top:-4px;cursor:ew-resize}
#objbox .h[data-h=se]{right:-5px;bottom:-5px;cursor:nwse-resize}
#objbox .h[data-h=s]{left:50%;margin-left:-4px;bottom:-5px;cursor:ns-resize}
#objbox .h[data-h=sw]{left:-5px;bottom:-5px;cursor:nesw-resize}
#objbox .h[data-h=w]{left:-5px;top:50%;margin-top:-4px;cursor:ew-resize}
#tblbox{position:absolute;display:none;border:1px solid #2B579A;z-index:39;pointer-events:none}
#tblbox.sel{background:rgba(43,87,154,.16)}
#tblbox .t{position:absolute;width:9px;height:9px;background:#fff;border:1px solid #2B579A;pointer-events:auto}
#tblbox .t[data-t=move]{width:17px;height:17px;right:-22px;top:-22px;cursor:move;background-color:#fff;
  background-repeat:no-repeat;background-position:center;background-size:13px 13px;
  background-image:url("data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16'><path d='M8 0.5l2.8 3.2H9v3.3h3.3V5.2L15.5 8l-3.2 2.8V9H9v3.3h1.8L8 15.5l-2.8-3.2H7V9H3.7v1.8L0.5 8l3.2-2.8V7H7V3.7H5.2z' fill='%232B579A'/></svg>")}
#tblbox .t[data-t=e]{right:-5px;top:50%;margin-top:-4px;cursor:ew-resize}
#tblbox .t[data-t=w]{left:-5px;top:50%;margin-top:-4px;cursor:ew-resize}
#tblbox .t[data-t=s]{left:50%;margin-left:-4px;bottom:-5px;cursor:ns-resize}
#tblbox .t[data-t=se]{right:-5px;bottom:-5px;cursor:nwse-resize}
#rguide{position:fixed;top:22px;bottom:0;width:0;border-left:1px dashed #2B579A;z-index:55;display:none;pointer-events:none}
body.rdrag #rguide{display:block}
body.rdrag,body.rdrag *{cursor:ew-resize !important}
#findlayer{position:absolute;left:0;top:0;width:100%;height:100%;z-index:30;pointer-events:none}
.findhl{position:absolute;background:rgba(255,213,0,.45);outline:1px solid rgba(214,160,0,.7)}
.findhl.cur{background:rgba(255,140,0,.55);outline:1px solid #D07000}
body.painting #flow{cursor:copy}
#printroot{display:none}

@media print{
  html,body{background:#fff !important;overflow:visible !important;height:auto !important}
  #ruler-wrap,#workspace,#objbox,#tblbox,#rguide{display:none !important}
  #printroot{display:block !important}
  .ppage{position:relative;overflow:hidden;background:var(--pgbg);break-after:page;page-break-after:always}
  .ppage:last-child{break-after:auto;page-break-after:auto}
  .pflow{position:absolute;left:0}
  .ppage .pbreak{visibility:hidden}
  .ppage .fld{background:none}
  .ppage .hdr,.ppage .ftr{position:absolute;opacity:1;color:#000}
  .ppage .pbrd{position:absolute;pointer-events:none}
}
"""

# ---------------------------------------------------------------------------
#  قالب الصفحة (HTML)
# ---------------------------------------------------------------------------
EDITOR_TEMPLATE = r"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<style id="basecss">__CSS__</style>
<style id="pagestyle">@page{size:210mm 297mm;margin:0}</style>
</head>
<body>
<div id="ruler-wrap"><canvas id="ruler"></canvas></div>
<div id="workspace"><div id="pages"><div id="sheet">
  <div id="papers"></div>
  <div id="flow" class="wflow" contenteditable="true" spellcheck="false"></div>
  <div id="hfl"></div>
  <div id="findlayer"></div>
  <div id="objbox"><div class="h" data-h="nw"></div><div class="h" data-h="n"></div>
  <div class="h" data-h="ne"></div><div class="h" data-h="e"></div>
  <div class="h" data-h="se"></div><div class="h" data-h="s"></div>
  <div class="h" data-h="sw"></div><div class="h" data-h="w"></div></div>
  <div id="tblbox"><div class="t" data-t="move" title="تحريك الجدول (انقر لتحديد الجدول كاملاً، اسحب لإزاحته)"></div>
  <div class="t" data-t="w" title="تغيير عرض الجدول"></div><div class="t" data-t="e" title="تغيير عرض الجدول"></div>
  <div class="t" data-t="s" title="تغيير ارتفاع الجدول"></div><div class="t" data-t="se" title="تغيير حجم الجدول"></div></div>
</div></div></div>
<div id="rguide"></div>
<div id="printroot"></div>
<script>__QWC__</script>
<script>__JS__</script>
</body></html>
"""

# ---------------------------------------------------------------------------
#  JavaScript - الجزء 1 : النواة (الطبقات، التقسيم إلى صفحات، التراجع، دورة الحفظ)
# ---------------------------------------------------------------------------
JS_CORE = r"""
(function(){
'use strict';
var MM=96/25.4, GAP=14;
var $=function(id){return document.getElementById(id);};
var flow=$('flow'), sheet=$('sheet'), papers=$('papers'), hfl=$('hfl'), flayer=$('findlayer'),
    objbox=$('objbox'), tblbox=$('tblbox'), rguide=$('rguide'), rulerC=$('ruler'), printroot=$('printroot');
var bridge=null;
var L={w:210,h:297,mt:25.4,mb:25.4,ml:25.4,mr:25.4,orient:'portrait',paper:'A4',bg:'#ffffff',
       border:{on:false,style:'solid',w:1,color:'#000000',inset:8}};
var H={hdr:'',ftr:''}, hfVer=0, layVer=0, nPages=1;
var BLOCKCH={P:1,DIV:1,H1:1,H2:1,H3:1,H4:1,H5:1,H6:1,UL:1,OL:1,TABLE:1,BLOCKQUOTE:1,PRE:1,HR:1};
var BLKSEL='p,h1,h2,h3,h4,h5,h6,li,blockquote,pre,td,th,div';
var pendSize=11;
var api={};
function Pitch(){return L.h*MM+GAP;}
function Hc(){return (L.h-L.mt-L.mb)*MM;}
function send(name,arg){ if(bridge&&bridge[name]) bridge[name](arg); }

/* ============================ التقسيم إلى صفحات ============================ */
var busy=false, base=0, curK=0, force=false;
function limit(k){return L.mt*MM+k*Pitch()+Hc();}
function pageStart(k){return L.mt*MM+k*Pitch();}
function rel(el){var r=el.getBoundingClientRect();return {t:r.top-base,b:r.bottom-base};}

function stripSpacers(root){
  var a=root.querySelectorAll('.pgsp'),i;
  for(i=a.length-1;i>=0;i--) a[i].parentNode.removeChild(a[i]);
  a=root.querySelectorAll('[data-pgtop]');
  for(i=0;i<a.length;i++) a[i].removeAttribute('data-pgtop');
  root.normalize();
}
function makeSpacer(parent,inline){
  var t=parent?parent.tagName:'',e;
  if(inline){e=document.createElement('span');}
  else if(t==='TBODY'||t==='THEAD'||t==='TABLE'){
    e=document.createElement('tr');var td=document.createElement('td');
    var tb=parent.closest('table');td.colSpan=tb&&tb.rows[0]?Math.max(1,tb.rows[0].cells.length):1;
    td.appendChild(document.createElement('div'));e.appendChild(td);
  } else if(t==='UL'||t==='OL'){e=document.createElement('li');}
  else {e=document.createElement('div');}
  e.className='pgsp';e.setAttribute('contenteditable','false');
  return e;
}
function setH(sp,h){
  if(h<0)h=0;
  var el=sp.tagName==='TR'?sp.firstChild.firstChild:sp;
  el.style.height=h+'px';
}
function breakBefore(b,parent){
  var sp=makeSpacer(parent,false);
  parent.insertBefore(sp,b);
  b.setAttribute('data-pgtop','1');
  curK++;
  setH(sp,1000);
  var t=rel(b).t;
  setH(sp,1000+pageStart(curK)-t);
}
function hasBlockChild(el){
  for(var c=el.firstElementChild;c;c=c.nextElementSibling){
    if(BLOCKCH[c.tagName]&&!c.classList.contains('pgsp')&&!c.classList.contains('shp')) return true;
  }
  return false;
}
function atomic(b,parent){
  var r=rel(b),lim=limit(curK);
  if(r.b>lim+0.5){
    if(r.t>pageStart(curK)+2){breakBefore(b,parent);r=rel(b);}
    while(limit(curK)<r.b-0.5&&curK<2000)curK++;
  }
}
/* جمع العقد النصية (بعد آخر فاصل داخل الفقرة) لحساب الأسطر */
function collect(b){
  var w=document.createTreeWalker(b,NodeFilter.SHOW_TEXT,null,false),nodes=[],n;
  var sps=b.querySelectorAll('span.pgsp'),lastSp=sps.length?sps[sps.length-1]:null;
  while((n=w.nextNode())){
    if(!n.data.length)continue;
    if(lastSp&&!(lastSp.compareDocumentPosition(n)&Node.DOCUMENT_POSITION_FOLLOWING))continue;
    nodes.push(n);
  }
  var pre=[],tot=0;
  for(var i=0;i<nodes.length;i++){pre.push(tot);tot+=nodes[i].data.length;}
  return {nodes:nodes,pre:pre,N:tot,first:!lastSp};
}
var rg=document.createRange();
function locate(info,i){
  var lo=0,hi=info.nodes.length-1;
  while(lo<hi){var m=(lo+hi+1)>>1;if(info.pre[m]<=i)lo=m;else hi=m-1;}
  return lo;
}
function crect(info,i){
  if(i<0||i>=info.N)return null;
  var k=locate(info,i),nd=info.nodes[k],o=i-info.pre[k];
  rg.setStart(nd,o);rg.setEnd(nd,o+1);
  var rs=rg.getClientRects();if(!rs.length)return null;
  var x=rs[0];for(var j=1;j<rs.length;j++)if(rs[j].height>x.height)x=rs[j];
  return {t:x.top-base,b:x.bottom-base};
}
function cr(info,i){
  var r=crect(info,i),d=1;
  while(!r&&d<10){r=crect(info,i+d)||crect(info,i-d);d++;}
  return r||{t:0,b:0};
}
function findSplit(info,lim,atTop){
  var N=info.N,lo=0,hi=N;
  while(lo<hi){var m=(lo+hi)>>1;if(cr(info,m).b>lim+0.5)hi=m;else lo=m+1;}
  if(lo>=N)return null;
  var i0=lo;
  function nl(a,b){var A=cr(info,a),B=cr(info,b);return B.t-A.t>0.5*(A.b-A.t);}
  function lstart(i){while(i>0&&!nl(i-1,i))i--;return i;}
  function before(s){if(s<=0)return 0;var p=lstart(s-1);if(p<=0)return 1;return lstart(p-1)<=0?2:3;}
  var s=lstart(i0),e=i0;
  while(e<N-1&&!nl(e,e+1))e++;
  var last=(e>=N-1),minBefore=info.first?2:1;
  if(last&&s>0&&before(s)>minBefore)s=lstart(s-1);   /* التحكم بالسطر الأرملة */
  if(s<=0)return (info.first&&!atTop)?'whole':'accept';
  if(info.first&&before(s)<2&&!atTop)return 'whole';  /* التحكم بالسطر اليتيم */
  return s;
}
function insertSplit(info,s){
  var k=locate(info,s),nd=info.nodes[k],o=s-info.pre[k];
  var n2=o>0?nd.splitText(o):nd;
  var sp=makeSpacer(null,true);
  n2.parentNode.insertBefore(sp,n2);
  curK++;
  setH(sp,1000);
  rg.setStart(n2,0);rg.setEnd(n2,1);
  var rs=rg.getClientRects(),t=rs.length?rs[0].top-base:0;
  setH(sp,1000+pageStart(curK)-t);
}
function fitLeaf(b,parent){
  for(var g=0;g<400;g++){
    var r=rel(b),lim=limit(curK);
    if(r.b<=lim+0.5)return;
    var atTop=r.t<=pageStart(curK)+2;
    var info=collect(b),sp=info.N?findSplit(info,lim,atTop):null;
    if(sp==='whole'||(sp===null&&!atTop)){breakBefore(b,parent);continue;}
    if(sp===null||sp==='accept'){
      while(limit(curK)<r.b-0.5&&curK<2000)curK++;
      return;
    }
    insertSplit(info,sp);
  }
}
function place(b,parent){
  if(b.classList.contains('pgsp'))return;
  if(force){force=false;breakBefore(b,parent);}
  var tg=b.tagName;
  if(b.classList.contains('pbreak')){force=true;return;}
  if(tg==='TABLE'){
    var rows=[].slice.call(b.rows);
    for(var i=0;i<rows.length;i++)atomic(rows[i],rows[i].parentNode);
    return;
  }
  if(b.classList.contains('tbx')||tg==='HR'||tg==='IMG'||b.classList.contains('shp')){atomic(b,parent);return;}
  if(tg==='UL'||tg==='OL'||hasBlockChild(b)){
    var kids=[].slice.call(b.children);
    for(var j=0;j<kids.length;j++)place(kids[j],b);
    return;
  }
  fitLeaf(b,parent);
}
function paginate(){
  if(busy)return;busy=true;
  try{
    base=flow.getBoundingClientRect().top;curK=0;force=false;
    var kids=[].slice.call(flow.children),i;
    for(i=0;i<kids.length;i++)place(kids[i],flow);
    var lastReal=null;
    for(i=flow.children.length-1;i>=0;i--){if(!flow.children[i].classList.contains('pgsp')){lastReal=flow.children[i];break;}}
    var n=Math.max(curK+1,1);
    if(lastReal){var rb=rel(lastReal).b;while(limit(n-1)<rb-0.5&&n<2000)n++;}
    nPages=n;
    flow.style.minHeight=(n*Pitch()-GAP)+'px';
    buildPapers();renderHF();updateObjBox();drawRuler();
  }finally{busy=false;}
}
var paperKey='';
function buildPapers(){
  var key=nPages+'|'+layVer+'|'+(L.border.on?1:0);
  if(key===paperKey)return;paperKey=key;
  var h='';
  for(var k=0;k<nPages;k++)h+='<div class="paper'+(L.border.on?' bordered':'')+'" style="top:'+(k*Pitch())+'px"></div>';
  papers.innerHTML=h;
}

/* ============================ سلامة البنية ============================ */
function saveSel(){
  var s=window.getSelection();
  if(!s.rangeCount)return null;
  return {a:s.anchorNode,ao:s.anchorOffset,f:s.focusNode,fo:s.focusOffset};
}
function restoreSel(o){
  if(!o||!o.a||!o.a.isConnected||!o.f||!o.f.isConnected)return;
  try{window.getSelection().setBaseAndExtent(o.a,o.ao,o.f,o.fo);}catch(e){}
}
var INLINE={SPAN:1,B:1,I:1,U:1,A:1,FONT:1,STRONG:1,EM:1,S:1,STRIKE:1,SUB:1,SUP:1,IMG:1,BR:1,MARK:1,CODE:1};
function newP(){var p=document.createElement('p');p.setAttribute('dir','auto');p.appendChild(document.createElement('br'));return p;}
function ensureBlocks(){
  var sv=saveSel(),i,n,grp=null,moved=false;
  var kids=[].slice.call(flow.childNodes);
  for(i=0;i<kids.length;i++){
    n=kids[i];
    var inl=(n.nodeType===3&&n.data.trim().length>0)||(n.nodeType===3&&grp)||
            (n.nodeType===1&&(INLINE[n.tagName]||n.classList.contains('shp')||n.classList.contains('fld')));
    if(n.nodeType===3&&!n.data.trim().length&&!grp){flow.removeChild(n);continue;}
    if(inl){
      if(!grp){grp=document.createElement('p');grp.setAttribute('dir','auto');flow.insertBefore(grp,n);}
      grp.appendChild(n);moved=true;
    } else grp=null;
  }
  if(!flow.firstElementChild){flow.appendChild(newP());}
  var last=flow.lastElementChild;
  if(last&&(last.classList.contains('pbreak')||last.tagName==='TABLE'||last.classList.contains('tbx')||last.tagName==='HR'||last.classList.contains('pgsp')))
    flow.appendChild(newP());
  if(moved)restoreSel(sv);
}
function fixSizes(root){
  var els=root.querySelectorAll('[style*="xxx-large"],font[size]'),i,e;
  for(i=0;i<els.length;i++){
    e=els[i];
    if(e.tagName==='FONT'){
      var sp=document.createElement('span');
      while(e.firstChild)sp.appendChild(e.firstChild);
      if(e.getAttribute('size')==='7')sp.style.fontSize=pendSize+'pt';
      if(e.face)sp.style.fontFamily=e.face;
      if(e.color)sp.style.color=e.color;
      e.parentNode.replaceChild(sp,e);
    } else e.style.fontSize=pendSize+'pt';
  }
  /* ازالة الاحجام المكررة */
  var sps=root.querySelectorAll('span[style*="font-size"]');
  for(i=0;i<sps.length;i++){
    var p=sps[i].parentElement;
    if(p&&p.tagName==='SPAN'&&p.childNodes.length===1&&p.style.fontSize&&p.style.fontSize!==sps[i].style.fontSize)p.style.fontSize='';
  }
}

/* ============================ التراجع / الإعادة ============================ */
var undo=[],uidx=-1,lastTyping=false,lastT=0,typing=false;
var imgMap=new Map(),imgList=[];
function pack(h){
  return h.replace(/src="(data:[^"]+)"/g,function(m,u){
    var id=imgMap.get(u);if(id===undefined){id=imgList.length;imgList.push(u);imgMap.set(u,id);}
    return 'data-img="'+id+'"';
  });
}
function unpack(h){return h.replace(/data-img="(\d+)"/g,function(m,i){return 'src="'+imgList[+i]+'"';});}
function pathOf(n){
  var p=[];
  while(n&&n!==flow){var q=n.parentNode;if(!q)return null;p.unshift(Array.prototype.indexOf.call(q.childNodes,n));n=q;}
  return n===flow?p:null;
}
function nodeAt(p){
  var n=flow;
  for(var i=0;i<p.length;i++){if(!n.childNodes[p[i]])break;n=n.childNodes[p[i]];}
  return n;
}
function selPath(){
  var s=window.getSelection();
  if(!s.rangeCount||!flow.contains(s.anchorNode)||!flow.contains(s.focusNode))return null;
  var a=pathOf(s.anchorNode),f=pathOf(s.focusNode);
  if(!a||!f)return null;
  return {a:a,ao:s.anchorOffset,f:f,fo:s.focusOffset};
}
function restoreSelPath(o){
  if(!o)return;
  try{
    var a=nodeAt(o.a),f=nodeAt(o.f);
    var al=a.nodeType===3?a.data.length:a.childNodes.length,fl=f.nodeType===3?f.data.length:f.childNodes.length;
    window.getSelection().setBaseAndExtent(a,Math.min(o.ao,al),f,Math.min(o.fo,fl));
  }catch(e){}
}
function pushUndo(){
  var st={h:pack(flow.innerHTML),hd:H.hdr,ft:H.ftr,lay:JSON.stringify(L),sel:selPath()};
  var cur=undo[uidx];
  if(cur&&cur.h===st.h&&cur.hd===st.hd&&cur.ft===st.ft&&cur.lay===st.lay){cur.sel=st.sel||cur.sel;return;}
  var now=Date.now();
  if(typing&&lastTyping&&now-lastT<1000&&uidx>0){undo[uidx]=st;}
  else{undo.length=uidx+1;undo.push(st);uidx++;if(undo.length>150){undo.shift();uidx--;}}
  lastTyping=typing;lastT=now;
}
function restoreState(st){
  flow.innerHTML=unpack(st.h);H.hdr=st.hd;H.ftr=st.ft;hfVer++;
  var l=JSON.parse(st.lay);L=l;applyLayout();
  ensureBlocks();paginate();
  flow.focus();restoreSelPath(st.sel);
  undoDirty();
}
function undoDirty(){clearFind();notifyStats();notifyState(true);send('onModified',1);}
api.undo=function(){
  if(hfEdit)exitHF();
  flushCommit();
  if(uidx<=0)return;
  uidx--;restoreState(undo[uidx]);lastTyping=false;
};
api.redo=function(){
  flushCommit();
  if(uidx>=undo.length-1)return;
  uidx++;restoreState(undo[uidx]);lastTyping=false;
};

/* ============================ دورة الحفظ والتحديث ============================ */
var timer=null,composing=false;
function schedule(structural){
  if(structural)typing=false;
  clearTimeout(timer);timer=setTimeout(commit,30);
}
function flushCommit(){if(timer){clearTimeout(timer);commit();}}
function commit(){
  timer=null;
  if(composing){schedule(false);return;}
  stripSpacers(flow);fixSizes(flow);ensureBlocks();
  pushUndo();typing=false;
  paginate();
  notifyStats();notifyState(true);
  send('onModified',1);
}
function resetUndo(){undo=[];uidx=-1;lastTyping=false;typing=false;}

/* ============================ إحصائيات المستند ============================ */
function docText(){
  var c=flow.cloneNode(true);
  var a=c.querySelectorAll('.pgsp,.pbreak'),i;
  for(i=0;i<a.length;i++)a[i].parentNode.removeChild(a[i]);
  return c;
}
function stats(){
  var c=docText(),txt=c.innerText||c.textContent||'';
  txt=txt.replace(/\u200b/g,'');
  var words=(txt.match(/[^\s]+/g)||[]).length;
  var chars=txt.replace(/[\r\n]/g,'').length;
  var charsNS=txt.replace(/\s/g,'').length;
  var paras=0,ps=c.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre,div:not(.tbx)');
  for(var i=0;i<ps.length;i++){
    var e=ps[i];if(e.querySelector('p,li,div,h1,h2,h3,table'))continue;
    if((e.textContent||'').trim().length)paras++;
  }
  var lines=0;
  return {words:words,chars:chars,charsNS:charsNS,paras:paras,pages:nPages};
}
var stT=null;
function notifyStats(){
  clearTimeout(stT);
  stT=setTimeout(function(){var s=stats();s.page=caretPage();send('onStats',JSON.stringify(s));},120);
}
api.getStats=function(){var s=stats();s.page=caretPage();return JSON.stringify(s);};
function caretPage(){
  var s=window.getSelection();
  if(!s.rangeCount||!flow.contains(s.focusNode))return 1;
  var r=s.getRangeAt(0).cloneRange();r.collapse(false);
  var rs=r.getClientRects(),y;
  if(rs.length)y=rs[0].top;
  else{var e=s.focusNode.nodeType===1?s.focusNode:s.focusNode.parentNode;y=e.getBoundingClientRect().top;}
  var k=Math.floor((y-sheet.getBoundingClientRect().top+1)/Pitch())+1;
  return Math.max(1,Math.min(nPages,k));
}
"""

# ---------------------------------------------------------------------------
#  JavaScript - الجزء 2 : التنسيق، الجداول، الصور، الأشكال، الرأس والتذييل
# ---------------------------------------------------------------------------
JS_API1 = r"""
/* ============================ مساعدات التحديد ============================ */
var hfEdit=null,hfWhich='',lastRange=null;
function curRoot(){return hfEdit||flow;}
function focusRoot(){try{curRoot().focus({preventScroll:true});}catch(e){curRoot().focus();}}
function ensureSel(){
  var s=window.getSelection(),r=curRoot();
  if(s.rangeCount&&r.contains(s.anchorNode)&&r.contains(s.focusNode))return;
  focusRoot();
  if(lastRange&&lastRange.startContainer.isConnected&&r.contains(lastRange.startContainer)&&r.contains(lastRange.endContainer)){
    s.removeAllRanges();s.addRange(lastRange);return;
  }
  var rg2=document.createRange();rg2.selectNodeContents(r);rg2.collapse(false);
  s.removeAllRanges();s.addRange(rg2);
}
function prep(){ if(hfEdit)return; flushCommit(); stripSpacers(flow); }
function done(structural){ if(hfEdit){hfSync();} else schedule(structural!==false); }
function caretEl(){
  var s=window.getSelection();if(!s.rangeCount)return null;
  var r=s.getRangeAt(0),n=r.startContainer;
  if(n.nodeType===1){n=n.childNodes[r.startOffset]||n.lastChild||n;}
  while(n&&n.nodeType!==1&&n.nodeType!==3)n=n.parentNode;
  return n?(n.nodeType===3?n.parentElement:n):null;
}
var BSEL='p,h1,h2,h3,h4,h5,h6,li,blockquote,pre,td,th,div,ul,ol,table';
function isLeaf(e){
  if(e.classList.contains('pgsp')||e.classList.contains('pbreak')||e.classList.contains('tbx')||
     e.classList.contains('shp')||e.tagName==='UL'||e.tagName==='OL'||e.tagName==='TABLE')return false;
  return !e.querySelector(BSEL);
}
function getBlocks(){
  var s=window.getSelection(),out=[],rt=curRoot();
  if(!s.rangeCount)return out;
  var r=s.getRangeAt(0);
  if(r.collapsed||(r.startContainer===r.endContainer&&r.startContainer.nodeType===3)){
    var el=caretEl(),b=el&&el.closest?el.closest('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre,td,th,div'):null;
    while(b&&!isLeaf(b)&&b!==rt){var c=b.querySelector('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre,td,th,div');b=c||null;break;}
    if(b&&rt.contains(b)&&b!==rt)return [b];
  }
  var all=rt.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre,td,th,div');
  for(var i=0;i<all.length;i++){
    var e=all[i];
    if(!isLeaf(e)||!r.intersectsNode(e))continue;
    if(!r.collapsed&&e.textContent.length){
      var pre=document.createRange();
      try{pre.setStart(e,0);pre.setEnd(r.endContainer,r.endOffset);
        if(pre.toString()===''&&!pre.collapsed===false&&false)continue;
        if(pre.toString()===''&&e!==r.endContainer&&e.contains(r.endContainer)===false&&r.startContainer!==e)continue;
      }catch(x){}
    }
    out.push(e);
  }
  if(!out.length){var el2=caretEl(),b2=el2&&el2.closest('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre,td,th,div');if(b2&&rt.contains(b2))out.push(b2);}
  return out;
}
var STRONG_RTL=/[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/,STRONG_LTR=/[A-Za-z\u00C0-\u024F\u0370-\u03FF\u0400-\u04FF]/;
function blockDir(b){
  var d=b.getAttribute('dir');
  if(d==='rtl'||d==='ltr')return d;
  var t=b.textContent||'',m,i;
  for(i=0;i<t.length;i++){var ch=t.charAt(i);if(STRONG_RTL.test(ch))return 'rtl';if(STRONG_LTR.test(ch))return 'ltr';}
  var tb=b.closest('table');if(tb&&tb.getAttribute('dir'))return tb.getAttribute('dir');
  return 'ltr';
}
function retag(b,tag){
  if(b.tagName===tag)return b;
  var sv=saveSel(),n=document.createElement(tag),i,a;
  for(i=0;i<b.attributes.length;i++){a=b.attributes[i];n.setAttribute(a.name,a.value);}
  while(b.firstChild)n.appendChild(b.firstChild);
  b.parentNode.replaceChild(n,b);restoreSel(sv);return n;
}
function toHex(c){
  if(!c)return '';
  var m=c.match(/rgba?\(\s*(\d+)[ ,]+(\d+)[ ,]+(\d+)(?:[ ,\/]+([\d.]+))?/);
  if(!m)return c;
  if(m[4]!==undefined&&parseFloat(m[4])===0)return '';
  function h(x){x=(+x).toString(16);return x.length<2?'0'+x:x;}
  return '#'+h(m[1])+h(m[2])+h(m[3]);
}

/* ============================ حالة التنسيق (JS -> Python) ============================ */
var lastState='',stateCache={},selT=null;
function bgOf(el,rt){
  while(el&&el!==rt.parentNode){
    var c=toHex(getComputedStyle(el).backgroundColor);
    if(c&&el!==rt&&!(el.classList&&(el.classList.contains('tbx')||el.classList.contains('page'))))return c;
    el=el.parentElement;
  }
  return '';
}
function computeState(){
  var s=window.getSelection(),rt=curRoot(),st={};
  st.canUndo=uidx>0;st.canRedo=uidx<undo.length-1;st.hf=hfEdit?hfWhich:'';
  if(!s.rangeCount||!rt.contains(s.anchorNode)){return Object.assign({},stateCache,st);}
  var q=function(c){try{return document.queryCommandState(c);}catch(e){return false;}};
  st.bold=q('bold');st.italic=q('italic');st.underline=q('underline');st.strike=q('strikeThrough');
  st.sub=q('subscript');st.sup=q('superscript');
  var el=caretEl();
  if(el){
    var cs=getComputedStyle(el);
    var ff=(cs.fontFamily||'').split(',')[0].replace(/["']/g,'').trim();
    st.font=ff;st.size=Math.round(parseFloat(cs.fontSize)*0.75*2)/2;
    st.color=toHex(cs.color)||'#000000';st.hilite=bgOf(el,rt);
    var a=el.closest('a');st.link=a?a.getAttribute('href'):'';
    st.inTable=!!(el.closest('td,th')&&flow.contains(el));
    var ul=el.closest('ul,ol');st.list=ul?ul.tagName.toLowerCase():'';
  }
  var bl=getBlocks(),b=bl[0];
  if(b){
    var bs=getComputedStyle(b),d=blockDir(b);
    st.dir=d;
    var ta=bs.textAlign;
    if(ta==='start')ta=d==='rtl'?'right':'left';else if(ta==='end')ta=d==='rtl'?'left':'right';
    st.align=ta==='-webkit-center'?'center':ta;
    var fs=parseFloat(bs.fontSize)||14.67,lh=parseFloat(bs.lineHeight);
    st.ls=isNaN(lh)?1.1:Math.round(lh/fs/1.2*20)/20;
    var tg=b.tagName;
    var p=b.closest('h1,h2,h3,h4,h5,h6,blockquote');
    st.style=p?(p.tagName==='BLOCKQUOTE'?'quote':p.tagName.toLowerCase()):'p';
    st.shade=toHex(bs.backgroundColor)||'';
  }
  st.obj=selObj?(selObj.tagName==='IMG'?'img':selObj.classList.contains('shp')?'shp':'tbx'):'';
  st.sel=!s.isCollapsed;
  stateCache=st;
  return st;
}
function notifyState(force){
  var st=computeState(),j=JSON.stringify(st);
  if(!force&&j===lastState)return;
  lastState=j;send('onFormatState',j);
}
function onSel(){
  var s=window.getSelection();
  if(s.rangeCount&&curRoot().contains(s.anchorNode)&&curRoot().contains(s.focusNode))lastRange=s.getRangeAt(0).cloneRange();
  clearTimeout(selT);
  selT=setTimeout(function(){updateObjBox();notifyState(false);notifyStats();},40);
}
document.addEventListener('selectionchange',onSel);

/* ============================ الأوامر الأساسية ============================ */
var PT_STEPS=[8,9,10,10.5,11,12,14,16,18,20,22,24,26,28,36,48,72];
api.exec=function(cmd,val){
  prep();ensureSel();document.execCommand(cmd,false,val===undefined?null:val);
  if(cmd==='insertUnorderedList'||cmd==='insertOrderedList'){
    var a=curRoot().querySelectorAll('ul:not([dir]),ol:not([dir])'),i;
    for(i=0;i<a.length;i++)a[i].setAttribute('dir','auto');
  }
  done(true);notifyState(true);
};
api.setFont=function(n){api.exec('fontName',n);};
api.setSize=function(pt){
  pt=parseFloat(pt);if(!(pt>0))return;pendSize=pt;
  prep();ensureSel();document.execCommand('fontSize',false,'7');
  fixSizes(curRoot());done(true);notifyState(true);
};
api.sizeStep=function(d){
  var cur=stateCache.size||11,i,n=cur;
  if(d>0){for(i=0;i<PT_STEPS.length;i++)if(PT_STEPS[i]>cur){n=PT_STEPS[i];break;}if(n===cur)n=cur+10;}
  else{for(i=PT_STEPS.length-1;i>=0;i--)if(PT_STEPS[i]<cur){n=PT_STEPS[i];break;}if(n===cur)n=Math.max(1,cur-1);}
  api.setSize(n);
};
api.setColor=function(c){api.exec('foreColor',c);};
api.setHilite=function(c){api.exec('hiliteColor',c==='none'?'transparent':c);};
api.clearFormat=function(){
  prep();ensureSel();
  document.execCommand('removeFormat');document.execCommand('unlink');
  var bl=getBlocks(),i;
  for(i=0;i<bl.length;i++){
    var b=bl[i];b.removeAttribute('style');
    if(/^(H[1-6]|BLOCKQUOTE|PRE)$/.test(b.tagName))retag(b,'P');
  }
  var ss=curRoot().querySelectorAll('span:not([style]):not([class])');
  for(i=0;i<ss.length;i++){var sp=ss[i];while(sp.firstChild)sp.parentNode.insertBefore(sp.firstChild,sp);sp.parentNode.removeChild(sp);}
  done(true);notifyState(true);
};
api.setStyle=function(name){
  prep();ensureSel();
  var tag=name==='h1'?'H1':name==='h2'?'H2':name==='h3'?'H3':name==='quote'?'BLOCKQUOTE':'P';
  var bl=getBlocks(),i;
  for(i=0;i<bl.length;i++){
    var b=bl[i];
    if(/^(LI|TD|TH)$/.test(b.tagName))continue;
    var sv=saveSel(),n=retag(b,tag);
    n.removeAttribute('style');
    if(tag==='P'&&!n.getAttribute('dir'))n.setAttribute('dir','auto');
    if(!n.getAttribute('dir'))n.setAttribute('dir','auto');
    n.setAttribute('data-keep','1');n.removeAttribute('data-keep');
  }
  done(true);notifyState(true);
};
api.align=function(a){
  prep();ensureSel();
  var bl=getBlocks();
  bl.forEach(function(b){b.style.textAlign=a;});
  done(true);notifyState(true);
};
api.setDir=function(d){
  prep();ensureSel();
  getBlocks().forEach(function(b){
    b.setAttribute('dir',d);b.style.textAlign='';
    if(!b.getAttribute('style'))b.removeAttribute('style');
    var l=b.parentElement&&b.parentElement.closest('ul,ol');
    if(b.tagName==='LI'&&l&&flow.contains(l))l.setAttribute('dir',d);
  });
  done(true);notifyState(true);
};
api.indent=function(d){
  prep();ensureSel();
  getBlocks().forEach(function(b){
    var cur=parseFloat(b.style.marginInlineStart)||0;
    cur=Math.max(0,cur+d*36);
    if(cur)b.style.marginInlineStart=cur+'pt';else{b.style.marginInlineStart='';if(!b.getAttribute('style'))b.removeAttribute('style');}
  });
  done(true);notifyState(true);
};
api.lineSpacing=function(v){
  prep();ensureSel();
  getBlocks().forEach(function(b){b.style.lineHeight=(v*1.2).toFixed(3);});
  done(true);notifyState(true);
};
api.shade=function(c){
  prep();ensureSel();
  getBlocks().forEach(function(b){
    if(c==='none'){b.style.backgroundColor='';if(!b.getAttribute('style'))b.removeAttribute('style');}
    else b.style.backgroundColor=c;
  });
  done(true);notifyState(true);
};
api.toggleList=function(t){api.exec(t==='ol'?'insertOrderedList':'insertUnorderedList');};
api.selectAll=function(){focusRoot();document.execCommand('selectAll');};
api.focus=function(){focusRoot();};
api.getSelectedText=function(){return window.getSelection().toString();};

/* ----  نسخ التنسيق (Format Painter)  ---- */
var painter=null;
api.copyFormat=function(){
  ensureSel();var st=computeState();
  painter={bold:st.bold,italic:st.italic,underline:st.underline,strike:st.strike,sub:st.sub,sup:st.sup,
           font:st.font,size:st.size,color:st.color,hilite:st.hilite};
  document.body.classList.add('painting');
};
api.cancelPainter=function(){if(painter){painter=null;document.body.classList.remove('painting');}};
function applyPainter(){
  var p=painter;painter=null;document.body.classList.remove('painting');send('onPainterDone',1);
  if(!p)return;
  prep();
  var st=computeState();
  ['bold','italic','underline'].forEach(function(k){if(!!st[k]!==!!p[k])document.execCommand(k);});
  if(!!st.strike!==!!p.strike)document.execCommand('strikeThrough');
  if(!!st.sub!==!!p.sub)document.execCommand('subscript');
  if(!!st.sup!==!!p.sup)document.execCommand('superscript');
  if(p.font)document.execCommand('fontName',false,p.font);
  if(p.color)document.execCommand('foreColor',false,p.color);
  document.execCommand('hiliteColor',false,p.hilite||'transparent');
  if(p.size){pendSize=p.size;document.execCommand('fontSize',false,'7');fixSizes(curRoot());}
  done(true);
}

/* ============================ الجداول ============================ */
function curCell(){
  var el=caretEl();if(!el)return null;
  var c=el.closest('td,th');
  return c&&flow.contains(c)?c:null;
}
function setCaret(el,start){
  var r=document.createRange();r.selectNodeContents(el);r.collapse(start!==false);
  var s=window.getSelection();s.removeAllRanges();s.addRange(r);
}
function ins(html){
  prep();ensureSel();
  document.execCommand('insertHTML',false,html);
  done(true);
}
api.insertTable=function(rows,cols,rtl){
  rows=Math.max(1,Math.min(100,rows|0));cols=Math.max(1,Math.min(30,cols|0));
  var h='<table class="wt" data-new="1"'+(rtl?' dir="rtl"':'')+'><tbody>',i,j;
  for(i=0;i<rows;i++){h+='<tr>';for(j=0;j<cols;j++)h+='<td dir="auto"><br></td>';h+='</tr>';}
  h+='</tbody></table>';
  ins(h);
  var t=flow.querySelector('table[data-new]');
  if(t){t.removeAttribute('data-new');var c=t.querySelector('td');if(c)setCaret(c,true);}
  done(true);
};
api.tableOp=function(op){
  prep();var c=curCell();if(!c)return;
  var tb=c.closest('table'),tr=c.parentNode,ci=c.cellIndex,rows=tb.rows,tag=c.tagName.toLowerCase();
  function mk(){var td=document.createElement(tag==='th'?'th':'td');td.setAttribute('dir','auto');td.appendChild(document.createElement('br'));return td;}
  var focus=c,i,nr;
  switch(op){
    case 'rowAbove':case 'rowBelow':
      nr=document.createElement('tr');
      for(i=0;i<tr.cells.length;i++)nr.appendChild(mk());
      tr.parentNode.insertBefore(nr,op==='rowAbove'?tr:tr.nextSibling);focus=nr.cells[Math.min(ci,nr.cells.length-1)];break;
    case 'colLeft':case 'colRight':
      for(i=0;i<rows.length;i++){
        var rc=rows[i].cells[ci],nc=mk();
        if(rc)rows[i].insertBefore(nc,op==='colLeft'?rc:rc.nextSibling);else rows[i].appendChild(nc);
        if(i===tr.rowIndex)focus=nc;
      }
      var cg1=colsOf(tb);
      if(cg1&&cg1.children[ci]){var nco=document.createElement('col');nco.style.width=cg1.children[ci].style.width;
        cg1.insertBefore(nco,op==='colLeft'?cg1.children[ci]:cg1.children[ci].nextSibling);}
      break;
    case 'delRow':
      if(rows.length===1){tb.parentNode.removeChild(tb);focus=null;break;}
      var nx=rows[tr.rowIndex+1]||rows[tr.rowIndex-1];tr.parentNode.removeChild(tr);
      focus=nx.cells[Math.min(ci,nx.cells.length-1)];break;
    case 'delCol':
      if(rows[0].cells.length===1){tb.parentNode.removeChild(tb);focus=null;break;}
      for(i=0;i<rows.length;i++){if(rows[i].cells[ci])rows[i].removeChild(rows[i].cells[ci]);}
      var cg2=colsOf(tb);if(cg2&&cg2.children[ci])cg2.removeChild(cg2.children[ci]);
      focus=tr.cells[Math.min(ci,tr.cells.length-1)];break;
    case 'delTable':tb.parentNode.removeChild(tb);focus=null;break;
    case 'borders':tb.classList.toggle('nb');break;
    case 'alignLeft':case 'alignCenter':case 'alignRight':tblAlign(tb,op.slice(5).toLowerCase());break;
    case 'fitWidth':
      tb.style.width='';tb.style.marginLeft='';tb.style.marginRight='';break;
    case 'equalCols':
      var cg3=colsOf(tb);if(cg3)cg3.parentNode.removeChild(cg3);
      for(i=0;i<rows.length;i++)rows[i].style.height='';break;
    case 'headRow':tb.classList.toggle('grayhead');break;
    case 'dir':tb.setAttribute('dir',tb.getAttribute('dir')==='rtl'?'ltr':'rtl');break;
    case 'shade':
      c.style.backgroundColor=arguments[1]&&arguments[1]!=='none'?arguments[1]:'';break;
  }
  ensureBlocks();
  if(focus&&focus.isConnected)setCaret(focus,true);
  schedule(true);
};
api.tableShade=function(color){
  prep();var c=curCell();if(!c)return;
  var s=window.getSelection(),r=s.rangeCount?s.getRangeAt(0):null,tb=c.closest('table'),cells=tb.querySelectorAll('td,th'),any=false;
  cells.forEach(function(x){if(r&&!r.collapsed&&r.intersectsNode(x)){x.style.backgroundColor=color==='none'?'':color;any=true;}});
  if(!any)c.style.backgroundColor=color==='none'?'':color;
  schedule(true);
};

/* ============================ الصور والأشكال والصناديق ============================ */
function contentW(){return (L.w-L.ml-L.mr)*MM;}
api.insertImage=function(url,w,h){
  w=w||300;h=h||200;
  var mx=contentW();if(w>mx){h=h*mx/w;w=mx;}
  ins('<img src="'+url+'" style="width:'+Math.round(w)+'px;height:'+Math.round(h)+'px" data-new="1">');
  var im=flow.querySelector('img[data-new]');
  if(im){im.removeAttribute('data-new');selectObj(im);}
};
api.imageScale=function(pct){
  if(!selObj||selObj.tagName!=='IMG')return;
  var nw=selObj.naturalWidth||parseFloat(selObj.style.width)||300,nh=selObj.naturalHeight||parseFloat(selObj.style.height)||200;
  var w=Math.min(nw*pct/100,contentW());
  selObj.style.width=Math.round(w)+'px';selObj.style.height=Math.round(w*nh/nw)+'px';
  schedule(true);
};
api.imageFit=function(){
  if(!selObj||selObj.tagName!=='IMG')return;
  var w=contentW(),r=(parseFloat(selObj.style.height)||selObj.height)/(parseFloat(selObj.style.width)||selObj.width);
  selObj.style.width=Math.round(w)+'px';selObj.style.height=Math.round(w*r)+'px';schedule(true);
};
var SHAPES={
 rect:'<rect x="1" y="1" width="98" height="98"/>',
 round:'<rect x="1" y="1" width="98" height="98" rx="16" ry="16"/>',
 ellipse:'<ellipse cx="50" cy="50" rx="49" ry="49"/>',
 triangle:'<polygon points="50,2 98,98 2,98"/>',
 rtriangle:'<polygon points="2,2 98,98 2,98"/>',
 diamond:'<polygon points="50,2 98,50 50,98 2,50"/>',
 pentagon:'<polygon points="50,2 98,38 80,98 20,98 2,38"/>',
 hexagon:'<polygon points="25,4 75,4 98,50 75,96 25,96 2,50"/>',
 star:'<polygon points="50,3 61,37 97,37 68,58 79,93 50,72 21,93 32,58 3,37 39,37"/>',
 arrowr:'<polygon points="2,32 60,32 60,6 98,50 60,94 60,68 2,68"/>',
 arrowl:'<polygon points="98,32 40,32 40,6 2,50 40,94 40,68 98,68"/>',
 arrowu:'<polygon points="32,98 32,40 6,40 50,2 94,40 68,40 68,98"/>',
 arrowd:'<polygon points="32,2 32,60 6,60 50,98 94,60 68,60 68,2"/>',
 cross:'<polygon points="35,2 65,2 65,35 98,35 98,65 65,65 65,98 35,98 35,65 2,65 2,35 35,35"/>',
 heart:'<path d="M50 94 C8 62 0 30 22 14 C36 4 48 12 50 24 C52 12 64 4 78 14 C100 30 92 62 50 94Z"/>',
 line:'<line x1="2" y1="98" x2="98" y2="2"/>'
};
api.insertShape=function(type,fill,stroke){
  var g=SHAPES[type]||SHAPES.rect,w=type==='line'?160:120,h=type==='line'?60:type==='ellipse'||type==='star'||type==='heart'||type==='pentagon'||type==='hexagon'||type==='cross'?120:90;
  if(type.indexOf('arrow')===0){w=type==='arrowu'||type==='arrowd'?70:140;h=type==='arrowu'||type==='arrowd'?140:70;}
  fill=type==='line'?'none':(fill||'#4472C4');stroke=stroke||'#2F528F';
  ins('<span class="shp" contenteditable="false" data-new="1" data-shape="'+type+'" style="width:'+w+'px;height:'+h+'px">'+
      '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" preserveAspectRatio="none" width="'+w+'" height="'+h+
      '" fill="'+fill+'" stroke="'+stroke+'" stroke-width="2" stroke-linejoin="round">'+g+'</svg></span>');
  var sp=flow.querySelector('.shp[data-new]');
  if(sp){sp.removeAttribute('data-new');selectObj(sp);}
};
api.shapeStyle=function(fill,stroke){
  if(!selObj||!selObj.classList.contains('shp'))return;
  var sv=selObj.querySelector('svg');
  if(fill!==null&&fill!==undefined&&selObj.getAttribute('data-shape')!=='line')sv.setAttribute('fill',fill);
  if(stroke)sv.setAttribute('stroke',stroke);
  schedule(true);
};
api.insertTextBox=function(){
  ins('<div class="tbx" contenteditable="false" data-new="1"><div class="tbx-in" contenteditable="true" dir="auto"><p dir="auto"><br></p></div></div>');
  var t=flow.querySelector('.tbx[data-new]');
  if(t){t.removeAttribute('data-new');var p=t.querySelector('p');if(p)setCaret(p,true);}
  done(true);
};
/* مربع التحديد وتغيير الحجام */
var selObj=null,drag=null;
function selectObj(el){
  var r=document.createRange();r.selectNode(el);
  var s=window.getSelection();s.removeAllRanges();s.addRange(r);
  selObj=el;updateObjBox();
}
function findSelObj(){
  var s=window.getSelection();if(!s.rangeCount||hfEdit)return null;
  var r=s.getRangeAt(0),n;
  if(r.startContainer===r.endContainer&&r.startContainer.nodeType===1&&r.endOffset-r.startOffset===1){
    n=r.startContainer.childNodes[r.startOffset];
    if(n&&n.nodeType===1&&(n.tagName==='IMG'||n.classList.contains('shp')))return n;
    /* بعد التقسيم إلى فقرات قد يصبح التحديد هو الفقرة الحاملة للصورة/الشكل وحدها */
    if(n&&n.nodeType===1&&/^(P|DIV)$/.test(n.tagName)&&!n.classList.contains('tbx')){
      var kid=null,cnt=0,j;
      for(j=0;j<n.childNodes.length;j++){
        var c=n.childNodes[j];
        if(c.nodeType===1&&c.tagName==='BR')continue;
        if(c.nodeType===3&&!c.data.replace(/[\u200B\s]/g,'').length)continue;
        cnt++;kid=c;
      }
      if(cnt===1&&kid.nodeType===1&&(kid.tagName==='IMG'||kid.classList.contains('shp')))return kid;
    }
  }
  var el=caretEl();
  if(el&&flow.contains(el)){var t=el.closest('.tbx');if(t)return t;}
  return null;
}
function updateObjBox(){
  if(drag||tdrag)return;
  selObj=findSelObj();
  updateTblBox();
  if(!selObj||!selObj.isConnected){objbox.style.display='none';return;}
  var sr=sheet.getBoundingClientRect(),r=selObj.getBoundingClientRect();
  objbox.style.display='block';
  objbox.style.left=(r.left-sr.left)+'px';objbox.style.top=(r.top-sr.top)+'px';
  objbox.style.width=r.width+'px';objbox.style.height=r.height+'px';
}
objbox.addEventListener('mousedown',function(e){
  var h=e.target.getAttribute&&e.target.getAttribute('data-h');
  if(!h||!selObj)return;
  e.preventDefault();e.stopPropagation();
  var r=selObj.getBoundingClientRect();
  drag={h:h,x:e.clientX,y:e.clientY,w:r.width,hh:r.height,el:selObj};
  flushCommit();
});
document.addEventListener('mousemove',function(e){
  if(!drag)return;
  var dx=e.clientX-drag.x,dy=e.clientY-drag.y,h=drag.h,w=drag.w,hh=drag.hh,el=drag.el;
  var ratio=drag.w/drag.hh,corner=h.length===2;
  if(h.indexOf('e')>=0)w=drag.w+dx;if(h.indexOf('w')>=0)w=drag.w-dx;
  if(h.indexOf('s')>=0)hh=drag.hh+dy;if(h.indexOf('n')>=0)hh=drag.hh-dy;
  var lock=el.tagName==='IMG'&&corner;
  if(lock){hh=w/ratio;}
  w=Math.max(12,Math.min(w,contentW()));hh=Math.max(12,hh);
  if(el.classList.contains('tbx')){el.style.width=Math.round(w)+'px';if(h.indexOf('n')>=0||h.indexOf('s')>=0)el.style.minHeight=Math.round(hh)+'px';}
  else if(el.tagName==='IMG'){el.style.width=Math.round(w)+'px';el.style.height=Math.round(hh)+'px';}
  else{
    el.style.width=Math.round(w)+'px';el.style.height=Math.round(hh)+'px';
    var sv=el.querySelector('svg');sv.setAttribute('width',Math.round(w));sv.setAttribute('height',Math.round(hh));
  }
  var sr=sheet.getBoundingClientRect(),r=el.getBoundingClientRect();
  objbox.style.left=(r.left-sr.left)+'px';objbox.style.top=(r.top-sr.top)+'px';
  objbox.style.width=r.width+'px';objbox.style.height=r.height+'px';
});
document.addEventListener('mouseup',function(){
  if(!drag)return;var el=drag.el;drag=null;
  schedule(true);setTimeout(function(){if(el.isConnected)updateObjBox();},80);
});
flow.addEventListener('mousedown',function(e){
  if(hfEdit)exitHF();
  var cb=e.button===0?tblBorderAt(e):null;
  if(cb){e.preventDefault();startColDrag(cb,e);return;}
  var t=e.target;
  if(t&&t.closest){
    var o=t.closest('img,.shp');
    if(o&&flow.contains(o)){e.preventDefault();focusRoot();selectObj(o);}
  }
});
flow.addEventListener('mouseup',function(){ if(painter){var s=window.getSelection();if(!s.isCollapsed)applyPainter();} });
flow.addEventListener('click',function(e){
  var a=e.target.closest&&e.target.closest('a');
  if(a&&(e.ctrlKey||e.metaKey)){e.preventDefault();send('onOpenLink',a.getAttribute('href')||'');}
});


/* ============================ تحديد الجداول: مقابض التحريك والتحجيم وسحب حدود الأعمدة ============================ */
var selTbl=null,tdrag=null;
function realRows(tb){return [].filter.call(tb.rows,function(r){return !r.classList.contains('pgsp');});}
function spanRow(r){for(var i=0;i<r.cells.length;i++)if(r.cells[i].colSpan>1||r.cells[i].rowSpan>1)return true;return false;}
function hasSpans(tb){var rs=realRows(tb);for(var i=0;i<rs.length;i++)if(spanRow(rs[i]))return true;return false;}
function ncolsOf(tb){var n=1;realRows(tb).forEach(function(r){var m=0;for(var i=0;i<r.cells.length;i++)m+=r.cells[i].colSpan;if(m>n)n=m;});return n;}
function colsOf(tb){for(var i=0;i<tb.children.length;i++)if(tb.children[i].tagName==='COLGROUP')return tb.children[i];return null;}
function colWidths(cg){return [].map.call(cg.children,function(c){return parseFloat(c.style.width)||40;});}
function ensureCols(tb){
  var n=ncolsOf(tb),cg=colsOf(tb);
  if(cg&&cg.children.length===n)return cg;
  var rows=realRows(tb),ref=null,ws=[],i,tw=tb.getBoundingClientRect().width;
  for(i=0;i<rows.length;i++){if(rows[i].cells.length===n&&!spanRow(rows[i])){ref=rows[i];break;}}
  for(i=0;i<n;i++)ws.push(ref?ref.cells[i].getBoundingClientRect().width:tw/n);
  if(cg)cg.parentNode.removeChild(cg);
  cg=document.createElement('colgroup');
  ws.forEach(function(w){var c=document.createElement('col');c.style.width=w.toFixed(1)+'px';cg.appendChild(c);});
  tb.insertBefore(cg,tb.firstChild);
  return cg;
}
function availOf(tb){
  var pr=tb.parentNode,cs=getComputedStyle(pr),pl=parseFloat(cs.paddingLeft)||0,pr2=parseFloat(cs.paddingRight)||0,rc=pr.getBoundingClientRect();
  return {w:pr.clientWidth-pl-pr2,left:rc.left+(parseFloat(cs.borderLeftWidth)||0)+pl,pl:pl,pr:pr2,top:pr===flow};
}
/* يضبط موضع الجدول (الإزاحة من يسار الحاوية) وعرضه مع توزيع الأعمدة نسبياً */
function setGeom(tb,left,width,baseWs){
  var a=availOf(tb),cg=ensureCols(tb),ws=baseWs||colWidths(cg),sum=0,i;
  ws.forEach(function(w){sum+=w;});
  var k=width/sum;
  for(i=0;i<cg.children.length;i++)cg.children[i].style.width=Math.max(10,ws[i]*k).toFixed(1)+'px';
  tb.style.width=Math.round(width)+'px';
  tb.style.marginLeft=Math.round(left)+'px';
  tb.style.marginRight=Math.round(a.w-width-left)+'px';
}
function tblAlign(tb,al){
  var a=availOf(tb),w=tb.getBoundingClientRect().width;
  if(w>=a.w-2)setGeom(tb,0,Math.round(a.w*0.8));
  tb.style.marginLeft=al==='left'?'0px':'auto';
  tb.style.marginRight=al==='right'?'0px':'auto';
}
function tblAllSel(tb){
  var s=window.getSelection();
  if(!s.rangeCount||s.isCollapsed)return false;
  var rr=s.getRangeAt(0),rows=realRows(tb);if(!rows.length)return false;
  var fc=rows[0].cells[0],lr=rows[rows.length-1],lc=lr.cells[lr.cells.length-1];
  return !!(fc&&lc&&fc.contains(rr.startContainer)&&lc.contains(rr.endContainer)&&
    (rr.startContainer!==fc||rr.startOffset===0));
}
function selectTable(tb){
  var rows=realRows(tb);if(!rows.length)return;
  var fc=rows[0].cells[0],lr=rows[rows.length-1],lc=lr.cells[lr.cells.length-1];
  focusRoot();
  var r=document.createRange();r.setStart(fc,0);r.setEnd(lc,lc.childNodes.length);
  var s=window.getSelection();s.removeAllRanges();s.addRange(r);
  updateObjBox();notifyState(true);
}
function positionTblBox(tb){
  var sr=sheet.getBoundingClientRect(),r=tb.getBoundingClientRect();
  tblbox.style.display='block';
  tblbox.style.left=(r.left-sr.left)+'px';tblbox.style.top=(r.top-sr.top)+'px';
  tblbox.style.width=r.width+'px';tblbox.style.height=r.height+'px';
  tblbox.classList.toggle('sel',tblAllSel(tb));
}
function updateTblBox(){
  var tb=null;
  if(!selObj&&!hfEdit&&!document.body.classList.contains('reading')){var c=curCell();if(c)tb=c.closest('table');}
  selTbl=tb;
  if(!tb||!tb.isConnected){tblbox.style.display='none';selTbl=null;return;}
  positionTblBox(tb);
}
function tblBorderAt(e){
  var t=e.target;if(!t||!t.closest||hfEdit)return null;
  var c=t.closest('td,th');if(!c||!flow.contains(c)||c.parentNode.classList.contains('pgsp'))return null;
  var tb=c.closest('table');if(!tb||hasSpans(tb))return null;
  var r=c.getBoundingClientRect(),rtl=getComputedStyle(tb).direction==='rtl',n=ncolsOf(tb),ci=c.cellIndex,k=-1;
  if(Math.abs(e.clientX-r.right)<=4)k=rtl?ci-1:ci;
  else if(Math.abs(e.clientX-r.left)<=4)k=rtl?ci:ci-1;
  if(k<0||k>=n-1)return null;
  return {tb:tb,k:k,sgn:rtl?-1:1};
}
function startColDrag(b,e){
  flushCommit();
  var tb=b.tb;
  if(!tb.style.width)tb.style.width=Math.round(tb.getBoundingClientRect().width)+'px';
  var cg=ensureCols(tb);
  tdrag={h:'col',tb:tb,k:b.k,sgn:b.sgn,x:e.clientX,ws:colWidths(cg)};
  document.body.classList.add('rdrag');rguide.style.display='none';
}
tblbox.addEventListener('mousedown',function(e){
  var h=e.target.getAttribute&&e.target.getAttribute('data-t');
  if(!h||!selTbl)return;
  e.preventDefault();e.stopPropagation();flushCommit();
  var tb=selTbl,r=tb.getBoundingClientRect(),a=availOf(tb),rows=realRows(tb);
  tdrag={h:h,tb:tb,x:e.clientX,y:e.clientY,w:r.width,left:r.left-a.left,a:a,moved:false,n:ncolsOf(tb),
    rows:rows,rh:rows.map(function(x){return x.getBoundingClientRect().height;})};
  if(h!=='move')tdrag.ws=colWidths(ensureCols(tb));
  tdrag.min=a.top?-(a.pl-8):0;
  document.body.classList.add('rdrag');rguide.style.display='none';
});
document.addEventListener('mousemove',function(e){
  if(!tdrag)return;
  var d=e.clientX-tdrag.x,tb=tdrag.tb,h=tdrag.h,i;
  if(h==='col'){
    var ws=tdrag.ws,k=tdrag.k,dd=d*tdrag.sgn;
    dd=Math.max(-(ws[k]-14),Math.min(ws[k+1]-14,dd));
    var cg=colsOf(tb);
    cg.children[k].style.width=(ws[k]+dd).toFixed(1)+'px';
    cg.children[k+1].style.width=(ws[k+1]-dd).toFixed(1)+'px';
  } else if(h==='move'){
    var a=tdrag.a,mx=a.top?a.w+a.pr-8-tdrag.w:a.w-tdrag.w,left=Math.max(tdrag.min,Math.min(Math.max(mx,tdrag.min),tdrag.left+d));
    if(Math.abs(d)>3)tdrag.moved=true;
    tb.style.marginLeft=Math.round(left)+'px';tb.style.marginRight=Math.round(a.w-tdrag.w-left)+'px';
  } else {
    var w=tdrag.w,left=tdrag.left,a2=tdrag.a,minW=tdrag.n*24,right=a2.top?a2.w+a2.pr-8:a2.w;
    if(h==='e'||h==='se'){w=Math.max(minW,Math.min(tdrag.w+d,right-left));}
    else if(h==='w'){w=Math.max(minW,Math.min(tdrag.w-d,tdrag.left+tdrag.w-tdrag.min));left=tdrag.left+tdrag.w-w;}
    if(h!=='s')setGeom(tb,left,w,tdrag.ws);
    if(h==='s'||h==='se'){
      var dy=(e.clientY-tdrag.y)/tdrag.rows.length;
      for(i=0;i<tdrag.rows.length;i++)tdrag.rows[i].style.height=Math.max(14,Math.round(tdrag.rh[i]+dy))+'px';
    }
  }
  positionTblBox(tb);
});
document.addEventListener('mouseup',function(){
  if(!tdrag)return;
  var d=tdrag;tdrag=null;document.body.classList.remove('rdrag');
  if(d.h==='move'&&!d.moved){selectTable(d.tb);return;}
  schedule(true);setTimeout(function(){updateObjBox();},80);
});
flow.addEventListener('mousemove',function(e){
  if(tdrag)return;
  flow.style.cursor=tblBorderAt(e)?'col-resize':'';
});

/* ============================ الروابط والنصوص والفواصل ============================ */
function esc(t){return String(t).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');}
api.insertLink=function(url,text){
  prep();ensureSel();
  var s=window.getSelection();
  if(s.isCollapsed){
    var el=caretEl(),a=el&&el.closest('a');
    if(a){a.setAttribute('href',url);if(text)a.textContent=text;done(true);return;}
    document.execCommand('insertHTML',false,'<a href="'+esc(url)+'">'+esc(text||url)+'</a>');
  } else {
    document.execCommand('createLink',false,url);
  }
  done(true);
};
api.removeLink=function(){api.exec('unlink');};
api.insertText=function(t){prep();ensureSel();document.execCommand('insertText',false,t);done(true);};
api.insertHTML=function(h){ins(h);};
function pbHTML(){return '<div class="pbreak" contenteditable="false" data-label="فاصل صفحات"></div>';}
api.pageBreak=function(){
  if(hfEdit)return;
  ins(pbHTML()+'<p dir="auto"><br></p>');
  done(true);
};
api.blankPage=function(){
  if(hfEdit)return;
  ins(pbHTML()+'<p dir="auto" data-new="1"><br></p>'+pbHTML()+'<p dir="auto"><br></p>');
  var p=flow.querySelector('p[data-new]');if(p){p.removeAttribute('data-new');setCaret(p,true);}
  done(true);
};
api.insertField=function(f){
  prep();ensureSel();
  document.execCommand('insertHTML',false,fieldHTML(f)+'&#8203;');
  done(true);
  if(hfEdit)hfSync();
};

/* ============================ الرأس والتذييل ============================ */
function fieldHTML(f){return '<span class="fld" data-f="'+f+'" contenteditable="false">'+(f==='date'?'':'1')+'</span>';}
function fillFields(root,k){
  var a=root.querySelectorAll('.fld'),i;
  for(i=0;i<a.length;i++){
    var f=a[i].getAttribute('data-f');
    a[i].textContent=f==='page'?String(k+1):f==='pages'?String(nPages):f==='date'?new Date().toLocaleDateString():a[i].textContent;
  }
}
function renderHF(){
  if(hfEdit){
    var els=hfl.querySelectorAll('.hdr,.ftr'),i;
    for(i=0;i<els.length;i++){
      var e=els[i];if(e===hfEdit)continue;
      var w=e.classList.contains('hdr')?'hdr':'ftr';
      if(w===hfWhich){e.innerHTML=H[w];fillFields(e,+e.parentNode.getAttribute('data-k'));}
    }
    fillFields(hfEdit,+hfEdit.parentNode.getAttribute('data-k'));
    return;
  }
  var h='',k;
  for(k=0;k<nPages;k++){
    h+='<div class="hfpage" data-k="'+k+'" style="top:'+(k*Pitch())+'px"><div class="hdr">'+H.hdr+'</div><div class="ftr">'+H.ftr+'</div></div>';
  }
  hfl.innerHTML=h;
  var pages=hfl.children;
  for(k=0;k<pages.length;k++)fillFields(pages[k],k);
}
function syncHF(){ if(hfEdit)H[hfWhich]=hfEdit.innerHTML; }
function hfSync(){syncHF();renderHF();send('onModified',1);}
function enterHF(which,k){
  if(hfEdit)exitHF(true);
  flushCommit();
  hfWhich=which;
  document.body.classList.add('hf-mode');
  var pg=hfl.querySelector('.hfpage[data-k="'+k+'"]')||hfl.querySelector('.hfpage');
  var el=pg.querySelector(which==='hdr'?'.hdr':'.ftr');
  el.classList.add('editing');el.setAttribute('contenteditable','true');
  el.setAttribute('data-label',which==='hdr'?'الرأس - Header':'التذييل - Footer');
  if(!el.firstElementChild)el.innerHTML='<p dir="auto"><br></p>';
  hfEdit=el;focusRoot();
  var last=el.lastElementChild;setCaret(last||el,false);
  window.scrollTo(0,Math.max(0,sheet.getBoundingClientRect().top+window.scrollY+k*Pitch()-60));
  send('onHFMode',1);notifyState(true);
}
function exitHF(noPush){
  if(!hfEdit)return;
  syncHF();
  var tmp=document.createElement('div');tmp.innerHTML=H[hfWhich];
  if(!tmp.querySelector('.fld,img,table')&&!tmp.textContent.replace(/[\u200b\s]/g,'').length)H[hfWhich]='';
  hfEdit.classList.remove('editing');hfEdit.removeAttribute('contenteditable');hfEdit.removeAttribute('data-label');
  hfEdit=null;document.body.classList.remove('hf-mode');
  renderHF();
  if(!noPush){pushUndo();send('onModified',1);}
  send('onHFMode',0);notifyState(true);
}
api.editHF=function(which){enterHF(which,0);};
api.closeHF=function(){exitHF();flow.focus({preventScroll:true});};
api.removeHF=function(which){exitHF(true);H[which]='';renderHF();pushUndo();send('onModified',1);};
api.setHF=function(which,html){exitHF(true);H[which]=html;renderHF();pushUndo();send('onModified',1);};
api.addPageNumber=function(where,align,fmt){
  var which=where==='top'?'hdr':'ftr',cur=hfEdit?(syncHF(),H[which]):H[which];
  var f=fmt==='xofy'?'الصفحة '+fieldHTML('page')+' من '+fieldHTML('pages'):fieldHTML('page');
  var h='<p dir="auto" style="text-align:'+align+'">'+f+'</p>';
  exitHF(true);
  H[which]=(H[which]||'')+h;renderHF();pushUndo();send('onModified',1);
};
api.hasHF=function(){return JSON.stringify({hdr:!!H.hdr,ftr:!!H.ftr});};
document.addEventListener('dblclick',function(e){
  if(hfEdit||!flow.contains(e.target)&&e.target!==flow)return;
  var sr=sheet.getBoundingClientRect(),y=e.clientY-sr.top,P=Pitch(),k=Math.floor(y/P),ly=y-k*P;
  if(k<0||k>=nPages||ly>L.h*MM)return;
  if(ly<L.mt*MM-6)enterHF('hdr',k);
  else if(ly>(L.h-L.mb)*MM+6)enterHF('ftr',k);
});
hfl.addEventListener('input',function(){ if(hfEdit)hfSync(); });
"""

# ---------------------------------------------------------------------------
#  JavaScript - الجزء 3 : البحث، التخطيط، المسطرة، الحفظ/التحميل، الطباعة، الأحداث
# ---------------------------------------------------------------------------
JS_API2 = r"""
/* ============================ البحث والاستبدال ============================ */
var F={ms:[],i:-1};
function leafBlocks(root){
  return [].slice.call(root.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre,td,th,div')).filter(function(e){
    return isLeaf(e)&&!e.classList.contains('pgsp');});
}
function makeRe(q,o){
  var s=String(q).replace(/[.*+?^${}()|[\]\\]/g,'\\$&');
  if(o.whole)s='(?<![\\p{L}\\p{N}_])'+s+'(?![\\p{L}\\p{N}_])';
  return new RegExp(s,'gu'+(o.matchCase?'':'i'));
}
function buildMatches(q,o){
  var out=[];if(!q)return out;
  var re=makeRe(q,o),bl=leafBlocks(flow),b,i;
  for(b=0;b<bl.length;b++){
    var w=document.createTreeWalker(bl[b],NodeFilter.SHOW_TEXT,null,false),n,nodes=[],txt='';
    while((n=w.nextNode())){nodes.push({n:n,s:txt.length});txt+=n.data;}
    if(!txt)continue;
    re.lastIndex=0;var m;
    while((m=re.exec(txt))){
      if(!m[0].length){re.lastIndex++;continue;}
      var a=m.index,z=m.index+m[0].length,ra=null,rz=null;
      for(i=0;i<nodes.length;i++){
        var nd=nodes[i],e=nd.s+nd.n.data.length;
        if(!ra&&a>=nd.s&&a<e)ra={n:nd.n,o:a-nd.s};
        if(z>nd.s&&z<=e){rz={n:nd.n,o:z-nd.s};break;}
      }
      if(ra&&rz){var r=document.createRange();r.setStart(ra.n,ra.o);r.setEnd(rz.n,rz.o);out.push(r);}
    }
  }
  return out;
}
function clearFind(){F.ms=[];F.i=-1;flayer.innerHTML='';}
function drawFind(){
  flayer.innerHTML='';
  if(!F.ms.length)return;
  var sr=sheet.getBoundingClientRect(),h='',i,j;
  for(i=0;i<F.ms.length&&i<600;i++){
    var rs;try{rs=F.ms[i].getClientRects();}catch(e){continue;}
    for(j=0;j<rs.length;j++){
      var r=rs[j];if(!r.width)continue;
      h+='<div class="findhl'+(i===F.i?' cur':'')+'" style="left:'+(r.left-sr.left)+'px;top:'+(r.top-sr.top)+'px;width:'+r.width+'px;height:'+r.height+'px"></div>';
    }
  }
  flayer.innerHTML=h;
}
function gotoMatch(i){
  F.i=i;var r=F.ms[i],s=window.getSelection();
  focusRoot();s.removeAllRanges();s.addRange(r);
  var rc=r.getBoundingClientRect();
  if(rc.top<50||rc.bottom>window.innerHeight-30)window.scrollBy(0,rc.top-window.innerHeight/3);
  drawFind();
}
api.find=function(q,optsJSON,fromCaret){
  var o=JSON.parse(optsJSON||'{}');
  flushCommit();
  F.ms=buildMatches(q,o);F.i=-1;
  if(!F.ms.length){flayer.innerHTML='';return JSON.stringify({count:0,index:0});}
  var s=window.getSelection(),idx=0;
  if(s.rangeCount&&flow.contains(s.anchorNode)){
    var cur=s.getRangeAt(0),pt=fromCaret===false?0:1;
    idx=F.ms.length;
    for(var i=0;i<F.ms.length;i++){
      if(F.ms[i].compareBoundaryPoints(Range.START_TO_START,cur)>=(fromCaret===false?0:(cur.collapsed?0:1))){idx=i;break;}
    }
    if(idx>=F.ms.length)idx=0;
  }
  gotoMatch(idx);
  return JSON.stringify({count:F.ms.length,index:idx+1});
};
api.findNext=function(dir){
  if(!F.ms.length)return JSON.stringify({count:0,index:0});
  var n=F.ms.length;
  gotoMatch(((F.i+(dir<0?-1:1))%n+n)%n);
  return JSON.stringify({count:n,index:F.i+1});
};
api.replaceOne=function(q,rep,optsJSON){
  var o=JSON.parse(optsJSON||'{}');
  prep();
  var s=window.getSelection(),t=s.toString(),ok=false;
  if(t){var re=makeRe(q,o);re.lastIndex=0;var m=re.exec(t);ok=!!m&&m[0].length===t.length;}
  if(ok){
    focusRoot();
    if(rep==='')document.execCommand('delete');else document.execCommand('insertText',false,rep);
    flushCommit();schedule(true);flushCommit();
  }
  return api.find(q,optsJSON,true);
};
api.replaceAll=function(q,rep,optsJSON){
  var o=JSON.parse(optsJSON||'{}');
  prep();
  var ms=buildMatches(q,o),s=window.getSelection(),i;
  focusRoot();
  for(i=ms.length-1;i>=0;i--){
    s.removeAllRanges();s.addRange(ms[i]);
    if(rep==='')document.execCommand('delete');else document.execCommand('insertText',false,rep);
  }
  clearFind();
  if(ms.length){schedule(true);flushCommit();}
  return ms.length;
};
api.clearFind=clearFind;

/* ============================ تخطيط الصفحة ============================ */
var PAPERS={A4:[210,297],A3:[297,420],A5:[148,210],Letter:[215.9,279.4],Legal:[215.9,355.6]};
function applyLayout(){
  var r=document.documentElement.style,b=L.border;
  r.setProperty('--pw',L.w+'mm');r.setProperty('--ph',L.h+'mm');
  r.setProperty('--mt',L.mt+'mm');r.setProperty('--mb',L.mb+'mm');
  r.setProperty('--ml',L.ml+'mm');r.setProperty('--mr',L.mr+'mm');
  r.setProperty('--pgbg',L.bg);
  r.setProperty('--pbi',b.inset+'mm');r.setProperty('--pbw',b.w+'px');
  r.setProperty('--pbs',b.style);r.setProperty('--pbc',b.color);
  $('pagestyle').textContent='@page{size:'+L.w+'mm '+L.h+'mm;margin:0}';
  layVer++;paperKey='';
}
api.setLayout=function(js){
  var o=JSON.parse(js);prep();
  if(o.paper){var p=PAPERS[o.paper];if(p){L.paper=o.paper;L.w=p[0];L.h=p[1];if(L.orient==='landscape'){var t=L.w;L.w=L.h;L.h=t;}}}
  if(o.orient&&o.orient!==L.orient){
    L.orient=o.orient;
    if((o.orient==='landscape'&&L.w<L.h)||(o.orient==='portrait'&&L.w>L.h)){var t2=L.w;L.w=L.h;L.h=t2;}
  }
  ['mt','mb','ml','mr'].forEach(function(k){if(o[k]!==undefined)L[k]=+o[k];});
  if(o.bg)L.bg=o.bg;
  if(o.border)L.border=Object.assign(L.border,o.border);
  applyLayout();schedule(true);
  setTimeout(drawRuler,60);
};
api.getLayout=function(){return JSON.stringify(L);};

/* ============================ المسطرة (سم) ============================ */
function drawRuler(){
  var wrap=$('ruler-wrap');
  if(!wrap||wrap.offsetHeight===0)return;
  var W=wrap.clientWidth,Hh=22,dpr=window.devicePixelRatio||1;
  if(rulerC.width!==Math.round(W*dpr)||rulerC.height!==Math.round(Hh*dpr)){
    rulerC.width=Math.round(W*dpr);rulerC.height=Math.round(Hh*dpr);
    rulerC.style.width=W+'px';rulerC.style.height=Hh+'px';
  }
  var c=rulerC.getContext('2d');c.setTransform(dpr,0,0,dpr,0,0);
  c.fillStyle='#E6E6E6';c.fillRect(0,0,W,Hh);
  var sl=sheet.getBoundingClientRect().left,pw=L.w*MM,ml=L.ml*MM,mr=L.mr*MM,y0=4,hh=Hh-8;
  c.fillStyle='#B8BFC9';c.fillRect(sl,y0,pw,hh);
  c.fillStyle='#FFFFFF';c.fillRect(sl+ml,y0,pw-ml-mr,hh);
  c.strokeStyle='#8A8F96';c.lineWidth=1;c.strokeRect(sl+.5,y0+.5,pw-1,hh-1);
  var x0=sl+ml,step=2.5*MM,nMin=Math.ceil(-ml/step),nMax=Math.floor((pw-ml)/step),n;
  c.fillStyle='#404040';c.strokeStyle='#505050';c.font='9px "Segoe UI",Tahoma,Arial,sans-serif';
  c.textAlign='center';c.textBaseline='middle';
  for(n=nMin;n<=nMax;n++){
    var x=Math.round(x0+n*step)+.5;
    if(x<0||x>W)continue;
    if(n%4===0){ if(n!==0)c.fillText(String(Math.abs(n/4)),x,Hh/2); }
    else if(n%2===0){c.beginPath();c.moveTo(x,Hh/2-3);c.lineTo(x,Hh/2+3);c.stroke();}
    else{c.fillRect(x-.5,Hh/2-1,1,2);}
  }
  var xr=sl+pw-mr;
  function marker(x,on){
    c.fillStyle=on?'#1B3F73':'#2B579A';c.strokeStyle='#FFFFFF';c.lineWidth=1;
    c.beginPath();c.moveTo(x-5,1);c.lineTo(x+5,1);c.lineTo(x+5,4);c.lineTo(x,9);c.lineTo(x-5,4);c.closePath();c.fill();c.stroke();
    c.beginPath();c.moveTo(x-5,Hh-1);c.lineTo(x+5,Hh-1);c.lineTo(x+5,Hh-4);c.lineTo(x,Hh-9);c.lineTo(x-5,Hh-4);c.closePath();c.fill();c.stroke();
  }
  marker(x0,rdrag?rdrag.k==='ml':rhover==='ml');marker(xr,rdrag?rdrag.k==='mr':rhover==='mr');
  if(rdrag){
    var v=(rdrag.k==='ml'?L.ml:L.mr)/10,lbl=(Math.round(v*10)/10).toFixed(1)+' سم',lx=rdrag.k==='ml'?x0:xr;
    c.font='bold 11px Tahoma,Arial,sans-serif';var tw=c.measureText(lbl).width+10;
    var bx=Math.max(2,Math.min(W-tw-2,lx-tw/2));
    c.fillStyle='#1B3F73';c.fillRect(bx,3,tw,Hh-6);c.fillStyle='#fff';c.textAlign='center';c.fillText(lbl,bx+tw/2,Hh/2+1);
  }
}
var rdrag=null,rhover='';
function rulerGeo(){var sl=sheet.getBoundingClientRect().left;return {sl:sl,x0:sl+L.ml*MM,xr:sl+(L.w-L.mr)*MM};}
function rulerHit(e){
  var g=rulerGeo();
  if(Math.abs(e.clientX-g.x0)<=7)return 'ml';
  if(Math.abs(e.clientX-g.xr)<=7)return 'mr';
  return '';
}
var rulerWrap=$('ruler-wrap'),rdragRaf=0;
rulerWrap.addEventListener('mousemove',function(e){
  if(rdrag)return;
  var h=rulerHit(e);
  if(h!==rhover){
    rhover=h;rulerWrap.style.cursor=h?'ew-resize':'default';
    rulerWrap.title=h?(h==='ml'?'الهامش الأيسر':'الهامش الأيمن')+': '+(Math.round((h==='ml'?L.ml:L.mr))/10).toFixed(1)+' سم  (اسحب لتغيير الهامش)':'';
    drawRuler();
  }
});
rulerWrap.addEventListener('mouseleave',function(){if(!rdrag&&rhover){rhover='';drawRuler();}});
rulerWrap.addEventListener('mousedown',function(e){
  if(e.button!==0)return;
  var h=rulerHit(e);if(!h)return;
  e.preventDefault();e.stopPropagation();
  prep();
  rdrag={k:h,x:e.clientX,v:L[h]};
  document.body.classList.add('rdrag');rguide.style.display='block';
  rguide.style.left=(h==='ml'?rulerGeo().x0:rulerGeo().xr)+'px';
  drawRuler();
});
document.addEventListener('mousemove',function(e){
  if(!rdrag)return;
  var d=(e.clientX-rdrag.x)/MM*(rdrag.k==='ml'?1:-1),v=Math.round(rdrag.v+d);
  var other=rdrag.k==='ml'?L.mr:L.ml;
  v=Math.max(0,Math.min(v,L.w-other-30));
  if(v===L[rdrag.k])return;
  L[rdrag.k]=v;applyLayout();
  var g=rulerGeo();rguide.style.left=(rdrag.k==='ml'?g.x0:g.xr)+'px';
  drawRuler();
  if(!rdragRaf)rdragRaf=requestAnimationFrame(function(){rdragRaf=0;if(rdrag){stripSpacers(flow);paginate();}});
});
document.addEventListener('mouseup',function(){
  if(!rdrag)return;
  rdrag=null;rhover='';document.body.classList.remove('rdrag');rguide.style.display='';
  stripSpacers(flow);schedule(true);setTimeout(function(){drawRuler();updateObjBox();},80);
  send('onLayoutChanged',1);
});
window.addEventListener('resize',function(){drawRuler();updateObjBox();});
window.addEventListener('scroll',function(){drawRuler();notifyStats();});
api.refresh=function(){drawRuler();updateObjBox();};
api.setRuler=function(on){document.body.classList.toggle('no-ruler',!on);setTimeout(function(){drawRuler();},20);};
api.setGrid=function(on){document.body.classList.toggle('gridlines',!!on);};
api.setReading=function(on){document.body.classList.toggle('reading',!!on);flow.setAttribute('contenteditable',on?'false':'true');setTimeout(drawRuler,20);};

/* ============================ الحفظ والتحميل والتصدير ============================ */
api.getDoc=function(){
  flushCommit();if(hfEdit)syncHF();
  var c=flow.cloneNode(true);stripSpacers(c);
  return JSON.stringify({body:c.innerHTML,hdr:H.hdr,ftr:H.ftr,layout:L});
};
api.loadDoc=function(js){
  var o=JSON.parse(js||'{}');
  clearTimeout(timer);timer=null;
  if(hfEdit){hfEdit.classList.remove('editing');hfEdit=null;document.body.classList.remove('hf-mode');send('onHFMode',0);}
  clearFind();
  var lo=o.layout||{};
  L={w:210,h:297,mt:25.4,mb:25.4,ml:25.4,mr:25.4,orient:'portrait',paper:'A4',bg:'#ffffff',
     border:{on:false,style:'solid',w:1,color:'#000000',inset:8}};
  var bd=lo.border;Object.assign(L,lo);L.border=Object.assign({on:false,style:'solid',w:1,color:'#000000',inset:8},bd||{});
  H.hdr=o.hdr||'';H.ftr=o.ftr||'';
  flow.innerHTML=o.body||'';
  applyLayout();ensureBlocks();
  resetUndo();paginate();pushUndo();
  window.scrollTo(0,0);
  focusRoot();setCaret(flow.firstElementChild||flow,true);
  notifyStats();notifyState(true);
  setTimeout(function(){paginate();drawRuler();},80);
};
function svgToPng(sp,cb){
  var sv=sp.querySelector('svg'),w=parseFloat(sp.style.width)||120,h=parseFloat(sp.style.height)||90;
  var x=new XMLSerializer().serializeToString(sv);
  var img=new Image();
  img.onload=function(){
    var cv=document.createElement('canvas'),k=3;cv.width=w*k;cv.height=h*k;
    cv.getContext('2d').drawImage(img,0,0,cv.width,cv.height);
    var out=document.createElement('img');out.src=cv.toDataURL('image/png');
    out.style.width=w+'px';out.style.height=h+'px';cb(out);
  };
  img.onerror=function(){cb(null);};
  img.src='data:image/svg+xml;charset=utf-8,'+encodeURIComponent(x);
}
api.prepareExport=function(token){
  flushCommit();if(hfEdit)syncHF();
  var c=flow.cloneNode(true);stripSpacers(c);
  var sh=[].slice.call(c.querySelectorAll('.shp')),pend=sh.length;
  function fin(){
    if(bridge)bridge.onExportReady(token,JSON.stringify({body:c.innerHTML,hdr:H.hdr,ftr:H.ftr,layout:L}));
  }
  if(!pend){fin();return;}
  sh.forEach(function(sp){
    svgToPng(sp,function(im){
      if(im)sp.parentNode.replaceChild(im,sp);else sp.parentNode.removeChild(sp);
      if(--pend===0)fin();
    });
  });
};
/* ----  الطباعة: نسخة لكل ورقة مقصوصة بإزاحة رأسية  ---- */
api.preparePrint=function(){
  flushCommit();if(hfEdit)exitHF(true);
  var P=Pitch(),w=sheet.offsetWidth,k,html=document.createDocumentFragment();
  for(k=0;k<nPages;k++){
    var pg=document.createElement('div');pg.className='ppage';
    pg.style.cssText='width:'+L.w+'mm;height:'+(L.h*MM-0.8)+'px';
    if(L.border.on){var bd=document.createElement('div');bd.className='pbrd';
      bd.style.cssText='left:'+L.border.inset+'mm;top:'+L.border.inset+'mm;right:'+L.border.inset+'mm;bottom:'+L.border.inset+'mm;border:'+L.border.w+'px '+L.border.style+' '+L.border.color;
      pg.appendChild(bd);}
    var fl=flow.cloneNode(true);fl.removeAttribute('id');fl.removeAttribute('contenteditable');
    fl.className='wflow pflow';fl.style.cssText='width:'+w+'px;top:'+(-k*P)+'px;min-height:0;opacity:1';
    pg.appendChild(fl);
    var hd=document.createElement('div');hd.className='hdr';hd.innerHTML=H.hdr;fillFields(hd,k);pg.appendChild(hd);
    var ft=document.createElement('div');ft.className='ftr';ft.innerHTML=H.ftr;fillFields(ft,k);pg.appendChild(ft);
    html.appendChild(pg);
  }
  printroot.innerHTML='';printroot.appendChild(html);
  return nPages;
};
api.endPrint=function(){printroot.innerHTML='';};
api.pageCount=function(){return nPages;};

/* ============================ لصق وتنظيف ============================ */
var ALLOWED={P:1,DIV:1,SPAN:1,B:1,I:1,U:1,S:1,STRIKE:1,STRONG:1,EM:1,A:1,BR:1,UL:1,OL:1,LI:1,H1:1,H2:1,H3:1,H4:1,H5:1,H6:1,
  TABLE:1,TBODY:1,THEAD:1,TR:1,TD:1,TH:1,IMG:1,SUB:1,SUP:1,BLOCKQUOTE:1,PRE:1,HR:1};
var DROPT='SCRIPT,STYLE,META,LINK,TITLE,HEAD,IFRAME,OBJECT,EMBED,FORM,INPUT,BUTTON,SVG,NOSCRIPT,XML';
var OKCSS={'font-family':1,'font-size':1,'color':1,'background-color':1,'font-weight':1,'font-style':1,'text-decoration':1,'text-align':1,'direction':1};
function cleanHTML(html){
  var d=new DOMParser().parseFromString(html,'text/html'),b=d.body;
  [].slice.call(b.querySelectorAll(DROPT)).forEach(function(e){e.parentNode&&e.parentNode.removeChild(e);});
  var all=[].slice.call(b.querySelectorAll('*'));
  all.forEach(function(e){
    if(!e.parentNode)return;
    var tg=e.tagName;
    if(!ALLOWED[tg]){
      if(tg==='FONT'){var sp=d.createElement('span');
        if(e.getAttribute('face'))sp.style.fontFamily=e.getAttribute('face');
        if(e.getAttribute('color'))sp.style.color=e.getAttribute('color');
        while(e.firstChild)sp.appendChild(e.firstChild);e.parentNode.replaceChild(sp,e);return;}
      while(e.firstChild)e.parentNode.insertBefore(e.firstChild,e);e.parentNode.removeChild(e);return;
    }
    var keep={},st=e.getAttribute('style');
    if(tg==='A')keep.href=e.getAttribute('href');
    if(tg==='IMG'){keep.src=e.getAttribute('src');}
    if(tg==='TD'||tg==='TH'){keep.colspan=e.getAttribute('colspan');keep.rowspan=e.getAttribute('rowspan');}
    if(e.getAttribute('dir'))keep.dir=e.getAttribute('dir');
    while(e.attributes.length)e.removeAttribute(e.attributes[0].name);
    for(var k in keep)if(keep[k])e.setAttribute(k,keep[k]);
    if(tg==='TABLE')e.className='wt';
    if(st){
      var ok=[];st.split(';').forEach(function(p){
        var i=p.indexOf(':');if(i<0)return;var n=p.slice(0,i).trim().toLowerCase(),v=p.slice(i+1).trim();
        if(OKCSS[n]&&!/mso-|url\(|expression/i.test(v))ok.push(n+':'+v);});
      if(ok.length)e.setAttribute('style',ok.join(';'));
    }
  });
  return b.innerHTML;
}
function readFile(f,cb){var r=new FileReader();r.onload=function(){cb(r.result);};r.readAsDataURL(f);}
function insertImgFile(f){
  readFile(f,function(url){
    var im=new Image();
    im.onload=function(){api.insertImage(url,im.naturalWidth*0.75*1.333,im.naturalHeight*0.75*1.333);};
    im.src=url;
  });
}
flow.addEventListener('paste',function(e){
  var cd=e.clipboardData;if(!cd)return;
  var i,files=cd.files;
  if(files&&files.length&&/^image\//.test(files[0].type)&&!cd.getData('text/html')){e.preventDefault();insertImgFile(files[0]);return;}
  var html=cd.getData('text/html');
  if(html){
    e.preventDefault();prep();
    var c=cleanHTML(html);
    document.execCommand('insertHTML',false,c);done(true);
  }
});
document.addEventListener('paste',function(e){
  if(!hfEdit)return;var t=e.clipboardData&&e.clipboardData.getData('text/plain');
  if(t!==undefined){e.preventDefault();document.execCommand('insertText',false,t);}
},true);
flow.addEventListener('dragover',function(e){e.preventDefault();});
flow.addEventListener('drop',function(e){
  var f=e.dataTransfer&&e.dataTransfer.files;
  if(f&&f.length&&/^image\//.test(f[0].type)){e.preventDefault();insertImgFile(f[0]);}
});

/* ============================ الأحداث ============================ */
flow.addEventListener('compositionstart',function(){composing=true;});
flow.addEventListener('compositionend',function(){composing=false;typing=true;schedule(false);});
flow.addEventListener('beforeinput',function(e){
  if(e.inputType==='historyUndo'){e.preventDefault();api.undo();}
  else if(e.inputType==='historyRedo'){e.preventDefault();api.redo();}
});
flow.addEventListener('input',function(e){
  var t=e.inputType||'';
  typing=/^(insertText|deleteContent|insertCompositionText)/.test(t)||t==='';
  clearFind();
  schedule(false);
});
flow.addEventListener('keydown',function(e){
  var k=e.key;
  if(k==='Backspace'&&selTbl&&tblAllSel(selTbl)&&!e.ctrlKey&&!e.altKey){e.preventDefault();api.tableOp('delTable');return;}
  if((e.ctrlKey||e.metaKey)&&!e.altKey){
    var lk=k.toLowerCase();
    if(lk==='z'&&!e.shiftKey){e.preventDefault();api.undo();return;}
    if(lk==='y'||(lk==='z'&&e.shiftKey)){e.preventDefault();api.redo();return;}
    if(lk==='k'){e.preventDefault();send('onShortcut','link');return;}
    if(lk==='l'){e.preventDefault();api.align('left');return;}
    if(lk==='e'){e.preventDefault();api.align('center');return;}
    if(lk==='r'){e.preventDefault();api.align('right');return;}
    if(lk==='j'){e.preventDefault();api.align('justify');return;}
    if(e.key==='Enter'){e.preventDefault();api.pageBreak();return;}
  }
  if(k==='Tab'){
    var el=caretEl();if(!el)return;
    e.preventDefault();
    var cell=el.closest('td,th');
    if(cell&&flow.contains(cell)){
      var tb=cell.closest('table'),cells=[].slice.call(tb.querySelectorAll('td,th')),ix=cells.indexOf(cell)+(e.shiftKey?-1:1);
      if(ix>=cells.length){api.tableOp('rowBelow');return;}
      if(ix>=0)setCaret(cells[ix],true);
      return;
    }
    if(el.closest('li')){document.execCommand(e.shiftKey?'outdent':'indent');schedule(true);return;}
    if(!e.shiftKey){document.execCommand('insertText',false,'\t');}
  }
});
flow.addEventListener('keyup',function(e){
  if(painter&&e.shiftKey){var s=window.getSelection();if(!s.isCollapsed)applyPainter();}
});
window.addEventListener('wheel',function(e){
  if(e.ctrlKey){e.preventDefault();send('onZoomWheel',e.deltaY<0?1:-1);}
},{passive:false});
document.addEventListener('keydown',function(e){
  if(e.key==='Escape'){
    if(document.body.classList.contains('reading'))send('onShortcut','escape');
    if(hfEdit){api.closeHF();}
    if(painter){painter=null;document.body.classList.remove('painting');send('onPainterDone',1);}
  }
});
document.addEventListener('mousedown',function(e){
  if(hfEdit&&!hfEdit.contains(e.target)&&!(e.target.closest&&e.target.closest('.hdr,.ftr'))){
    exitHF();
  }
},true);

/* ============================ التهيئة ============================ */
function init(){
  try{document.execCommand('defaultParagraphSeparator',false,'p');}catch(e){}
  try{document.execCommand('styleWithCSS',false,true);}catch(e){}
  flow.innerHTML='<p dir="auto"><br></p>';
  applyLayout();paginate();pushUndo();
  drawRuler();
  window.WP=api;
  if(typeof QWebChannel!=='undefined'&&window.qt&&qt.webChannelTransport){
    new QWebChannel(qt.webChannelTransport,function(ch){
      bridge=ch.objects.bridge;
      flow.focus();
      send('onReady',1);notifyState(true);notifyStats();
    });
  }
}
window.WP=api;
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',init);else init();
})();
"""

EDITOR_JS = JS_CORE + JS_API1 + JS_API2


# ---------------------------------------------------------------------------
#  بناء صفحة HTML النهائية
# ---------------------------------------------------------------------------
def _read_qwebchannel_js():
    """قراءة qwebchannel.js من موارد Qt (متاحة تلقائياً مع QtWebChannel)."""
    f = QFile(":/qtwebchannel/qwebchannel.js")
    if not f.open(QIODevice.ReadOnly):
        return ""
    data = bytes(f.readAll()).decode("utf-8", "replace")
    f.close()
    return data


def build_editor_html():
    html = EDITOR_TEMPLATE
    html = html.replace("__CSS__", EDITOR_CSS)
    html = html.replace("__QWC__", _read_qwebchannel_js())
    html = html.replace("__JS__", EDITOR_JS)
    return html


# ---------------------------------------------------------------------------
#  الجسر JS <-> Python
# ---------------------------------------------------------------------------
class EditorBridge(QObject):
    """كائن يُسجَّل في QWebChannel باسم 'bridge'؛ تستدعي جافاسكربت دوالّه."""
    ready = pyqtSignal()
    modified = pyqtSignal()
    formatState = pyqtSignal(dict)      # حالة التنسيق عند موضع المؤشر/التحديد
    statsChanged = pyqtSignal(dict)     # كلمات/أحرف/فقرات/صفحات
    painterDone = pyqtSignal()
    hfMode = pyqtSignal(bool)           # الدخول/الخروج من وضع الرأس والتذييل
    openLink = pyqtSignal(str)
    shortcut = pyqtSignal(str)
    zoomWheel = pyqtSignal(int)
    layoutChanged = pyqtSignal()        # تغيير الهوامش بالسحب على المسطرة
    exportReady = pyqtSignal(str, str)  # (token, json)

    @pyqtSlot(int)
    def onReady(self, _):
        self.ready.emit()

    @pyqtSlot(int)
    def onModified(self, _):
        self.modified.emit()

    @pyqtSlot(str)
    def onFormatState(self, js):
        try:
            self.formatState.emit(json.loads(js))
        except ValueError:
            pass

    @pyqtSlot(str)
    def onStats(self, js):
        try:
            self.statsChanged.emit(json.loads(js))
        except ValueError:
            pass

    @pyqtSlot(int)
    def onPainterDone(self, _):
        self.painterDone.emit()

    @pyqtSlot(int)
    def onHFMode(self, v):
        self.hfMode.emit(bool(v))

    @pyqtSlot(str)
    def onOpenLink(self, url):
        self.openLink.emit(url)

    @pyqtSlot(str)
    def onShortcut(self, name):
        self.shortcut.emit(name)

    @pyqtSlot(int)
    def onLayoutChanged(self, _):
        self.layoutChanged.emit()

    @pyqtSlot(int)
    def onZoomWheel(self, d):
        self.zoomWheel.emit(d)

    @pyqtSlot(str, str)
    def onExportReady(self, token, js):
        self.exportReady.emit(token, js)


class EditorPage(QWebEnginePage):
    """صفحة مخصصة: تمنع التنقل خارج المحرر وتمرر رسائل الكونسول."""
    consoleMessage = pyqtSignal(str)

    def acceptNavigationRequest(self, url, nav_type, is_main_frame):
        if nav_type == QWebEnginePage.NavigationTypeLinkClicked:
            return False
        return True

    def javaScriptConsoleMessage(self, level, message, line, source):
        self.consoleMessage.emit("[JS %d] %s (line %d)" % (level, message, line))


# ---------------------------------------------------------------------------
#  عنصر المحرر الذي تستخدمه النافذة الرئيسية
# ---------------------------------------------------------------------------
class EditorWidget(QWidget):
    """يغلّف QWebEngineView ويوفّر واجهة بايثون نظيفة لاستدعاء WP.* في جافاسكربت."""

    def __init__(self, parent=None):
        super().__init__(parent)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        self.view = QWebEngineView(self)
        self.page_ = EditorPage(self.view)
        self.view.setPage(self.page_)
        s = self.view.settings()
        s.setAttribute(QWebEngineSettings.JavascriptCanAccessClipboard, True)
        s.setAttribute(QWebEngineSettings.LocalContentCanAccessFileUrls, True)
        s.setAttribute(QWebEngineSettings.ScrollAnimatorEnabled, True)
        s.setAttribute(QWebEngineSettings.PluginsEnabled, False)
        s.setAttribute(QWebEngineSettings.FocusOnNavigationEnabled, False)
        self.view.setContextMenuPolicy(Qt.DefaultContextMenu)
        lay.addWidget(self.view)

        self.bridge = EditorBridge(self)
        self.channel = QWebChannel(self.page_)
        self.channel.registerObject("bridge", self.bridge)
        self.page_.setWebChannel(self.channel)

        self.is_ready = False
        self._pending = []           # أوامر مؤجلة حتى جاهزية الصفحة
        self._export_cbs = {}
        self._token = 0
        self.bridge.ready.connect(self._on_ready)
        self.bridge.exportReady.connect(self._on_export_ready)

        self.view.setHtml(build_editor_html(), QUrl("https://wordpro.local/"))

    # ------------------------------------------------------------------ JS
    def _on_ready(self):
        self.is_ready = True
        for code, cb in self._pending:
            self._run(code, cb)
        self._pending = []
        self.ready_signal()

    def ready_signal(self):
        pass

    @staticmethod
    def _lit(a):
        """تحويل وسيط بايثون إلى حرفية جافاسكربت آمنة."""
        return json.dumps(a, ensure_ascii=True)

    def _run(self, code, cb=None):
        if cb is None:
            self.page_.runJavaScript(code)
        else:
            self.page_.runJavaScript(code, cb)

    def js(self, code, cb=None):
        if not self.is_ready:
            self._pending.append((code, cb))
        else:
            self._run(code, cb)

    def call(self, fn, *args, cb=None):
        """استدعاء WP.fn(args...) داخل المحرر."""
        code = "WP.%s(%s)" % (fn, ",".join(self._lit(a) for a in args))
        self.js(code, cb)

    def focus_editor(self):
        self.view.setFocus()
        self.call("focus")

    # ---------------------------------------------------------------- zoom
    def set_zoom(self, factor):
        self.view.setZoomFactor(max(0.25, min(5.0, factor)))
        self.call("refresh")

    def zoom(self):
        return self.view.zoomFactor()

    # ------------------------------------------------------- أحداث الحافظة
    def trigger(self, action):
        """cut / copy / paste / selectAll عبر إجراءات الصفحة الأصلية."""
        a = {"cut": QWebEnginePage.Cut, "copy": QWebEnginePage.Copy,
             "paste": QWebEnginePage.Paste,
             "selectAll": QWebEnginePage.SelectAll}.get(action)
        if a is not None:
            self.view.setFocus()
            self.page_.triggerAction(a)

    # ------------------------------------------------------ تحميل / حفظ
    def load_doc(self, doc):
        self.call("loadDoc", json.dumps(doc, ensure_ascii=False))

    def get_doc(self, cb):
        """يعيد قاموس المستند (body/hdr/ftr/layout) إلى cb."""
        def _cb(js):
            try:
                cb(json.loads(js))
            except Exception:
                cb({"body": "<p><br></p>", "hdr": "", "ftr": "", "layout": {}})
        self.js("WP.getDoc()", _cb)

    def export_doc(self, cb):
        """نسخة للتصدير: الأشكال SVG تتحول إلى صور PNG أولاً (لملفات docx)."""
        self._token += 1
        tok = str(self._token)
        self._export_cbs[tok] = cb
        self.call("prepareExport", tok)

    def _on_export_ready(self, token, js):
        cb = self._export_cbs.pop(token, None)
        if cb:
            try:
                cb(json.loads(js))
            except Exception:
                cb(None)

    # ------------------------------------------------------ PDF والطباعة
    def _page_mm(self, layout):
        w = float(layout.get("w", 210))
        h = float(layout.get("h", 297))
        return w, h

    def export_pdf(self, path, cb):
        """تصدير PDF بجودة الطباعة: صفحة بحجم الورقة الفعلي وبلا هوامش."""
        from PyQt5.QtGui import QPageLayout, QPageSize
        from PyQt5.QtCore import QSizeF, QMarginsF

        def after_layout(js):
            try:
                lay = json.loads(js)
            except Exception:
                lay = {}
            w, h = self._page_mm(lay)

            def after_prepare(n):
                size = QPageSize(QSizeF(w, h), QPageSize.Millimeter)
                pl = QPageLayout(size, QPageLayout.Portrait, QMarginsF(0, 0, 0, 0))

                def done(data):
                    self.call("endPrint")
                    ok = False
                    try:
                        b = bytes(data)
                        if b[:4] == b"%PDF":
                            with open(path, "wb") as f:
                                f.write(b)
                            ok = True
                    except Exception:
                        ok = False
                    cb(ok)
                self.page_.printToPdf(done, pl)
            self.js("WP.preparePrint()", after_prepare)
        self.js("WP.getLayout()", after_layout)

    def print_to_printer(self, printer, cb):
        """طباعة مباشرة إلى QPrinter."""
        def after_prepare(n):
            def done(ok):
                self.call("endPrint")
                cb(bool(ok))
            self.page_.print(printer, done)
        self.js("WP.preparePrint()", after_prepare)

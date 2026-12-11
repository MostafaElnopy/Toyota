// ==UserScript==
// @name         Toyota - Report 3 Columns - PDF + Excel
// @namespace    https://toyota.meshelnopy.com/
// @version      1.0
// @updateURL    https://toyota.meshelnopy.com/scripts/toyota-partstore-report.user.js
// @downloadURL  https://toyota.meshelnopy.com/scripts/toyota-partstore-report.user.js
// @match        *://partstore.toyota.com.sa/*
// @run-at       document-idle
// @grant        none
// @require      https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js
// ==/UserScript==
(function(){
let run=false, records=[];
try{ records=JSON.parse(localStorage.getItem('toy_3col_records')||'[]'); }catch(e){ records=[]; }
function slp(m){return new Promise(r=>setTimeout(r,m));}
function getPage(){let m=location.search.match(/page=(\d+)/);return m?parseInt(m[1]):0;}
function getTotal(){ let t=document.body.innerText.match(/(\d+)\s*من\s*المستندات/); if(t) return parseInt(t[1]); return 0; }
function lg(m){let e=document.getElementById('toyLog'); if(e) e.innerHTML='<div>'+m+'</div>'+e.innerHTML; let s=document.getElementById('toyStatus'); if(s) s.innerText=m;}
function updateReport(){
let el=document.getElementById('toyReport');
if(!el) return;
let done=records.filter(r=>r.pdf==='نزل' && r.xls==='نزل').length;
let missPdf=records.filter(r=>r.pdf!=='نزل').length;
let missXls=records.filter(r=>r.xls!=='نزل').length;
let html='<b>التقرير - 3 أعمدة:</b> نزل كامل: '+done+' | PDF ما نزلش: '+missPdf+' | اكسيل ما نزلش: '+missXls
+'<table style="width:100%;border-collapse:collapse;margin-top:6px;font-size:12px;"><tr><th style="border:1px solid #ccc;padding:4px;">فاتورة</th><th style="border:1px solid #ccc;padding:4px;">PDF</th><th style="border:1px solid #ccc;padding:4px;">اكسيل</th></tr>';
records.slice(-20).forEach(function(r){
let cPdf = r.pdf==='نزل' ? 'green' : 'red';
let cXls = r.xls==='نزل' ? 'green' : 'red';
html+='<tr><td style="border:1px solid #ccc;padding:4px;">'+r.inv+'</td><td style="border:1px solid #ccc;padding:4px;color:'+cPdf+';font-weight:bold;">'+r.pdf+'</td><td style="border:1px solid #ccc;padding:4px;color:'+cXls+';font-weight:bold;">'+r.xls+'</td></tr>';
});
html+='</table>';
el.innerHTML=html;
document.getElementById('toyCount').innerText=done;
document.getElementById('toyMissing').innerText=missPdf;
}
function createBox(){
if(document.getElementById('toyBox')) return;
let b=document.createElement('div');
b.id='toyBox';
b.style.cssText='position:fixed;bottom:20px;right:20px;z-index:2147483647;background:white;border:3px solid #c00;border-radius:12px;font-family:Arial;direction:rtl;width:440px;box-shadow:0 4px 20px rgba(0,0,0,0.3);';
b.innerHTML='<div id="toyHeader" style="background:#c00;color:white;padding:10px;border-radius:9px 9px 0 0;cursor:move;display:flex;justify-content:space-between;align-items:center;"><span style="font-weight:bold;">🔴 تويوتا - تقرير 3 أعمدة</span><span><button id="toyMin" style="background:white;color:#c00;border:none;border-radius:5px;padding:3px 12px;cursor:pointer;font-weight:bold;">_ تصغير</button></span></div>'
+'<div id="toyBody" style="padding:12px;">'
+'<div style="background:#fff3cd;padding:8px;border-radius:6px;font-size:13px;">التقرير دلوقتي <b>3 أعمدة</b>: <b>فاتورة | PDF | اكسيل</b>، عشان تعرف كل واحدة حالتها إيه لوحدها.</div>'
+'<div style="margin-top:8px;">اكتب عدد الفواتير: <input id="toyTotalInput" type="number" placeholder="مثال: 280" style="width:120px;padding:8px;"> <button id="toyCalc" style="background:#007bff;color:white;padding:8px 12px;border:none;border-radius:5px;cursor:pointer;font-weight:bold;">احسب ➗ 5</button></div>'
+'<div style="margin-top:8px;">من صفحة: <input id="toyFrom" type="number" value="1" style="width:60px;padding:7px;"> الى: <input id="toyTo" type="number" value="5" style="width:60px;padding:7px;"></div>'
+'<div style="margin-top:10px;display:flex;gap:8px;"><button id="toyGo" style="background:#007bff;color:white;padding:12px;border:none;border-radius:5px;cursor:pointer;flex:1;font-weight:bold;">روح ➡️ للصفحة</button><button id="toyLast" style="background:#ff9800;color:white;padding:12px;border:none;border-radius:5px;cursor:pointer;flex:1;font-weight:bold;">آخر صفحة ⏭️</button></div>'
+'<div style="margin-top:8px;"><button id="toyReset" style="background:#ff9800;color:white;padding:12px;border:none;border-radius:5px;cursor:pointer;width:100%;font-weight:bold;">🔄 تصفير - ابدأ من صفر</button></div>'
+'<div style="margin-top:8px;display:flex;gap:8px;"><button id="toyStart" style="background:green;color:white;padding:10px;border:none;border-radius:5px;cursor:pointer;flex:1;">ابدأ - PDF + اكسيل</button><button id="toyStop" style="background:red;color:white;padding:10px;border:none;border-radius:5px;cursor:pointer;flex:1;">وقف</button></div>'
+'<div style="margin-top:8px;"><button id="toyDownloadReport" style="background:#333;color:white;padding:12px;border:none;border-radius:5px;cursor:pointer;width:100%;font-weight:bold;">📄 تحميل التقرير - 3 أعمدة</button></div>'
+'<div id="toyStatus" style="margin-top:10px;font-weight:bold;">واقف</div>'
+'<div>صفحة: <span id="toyPage" style="color:blue;font-weight:bold;">-</span> - فاتورة: <span id="toyInv" style="color:blue;">-</span></div>'
+'<div>نزل كامل: <span id="toyCount" style="color:green;font-weight:bold;">0</span> - PDF ما نزلش: <span id="toyMissing" style="color:red;font-weight:bold;">0</span></div>'
+'<div id="toyReport" style="margin-top:8px;background:#f5f5f5;padding:8px;border-radius:6px;font-size:13px;max-height:180px;overflow-y:auto;"></div>'
+'<div id="toyLog" style="max-height:110px;overflow-y:auto;background:#f5f5f5;padding:8px;font-size:13px;margin-top:8px;"></div>'
+'</div>';
document.body.appendChild(b);
document.getElementById('toyPage').innerText=String(getPage()+1);
updateReport();
let mini = localStorage.getItem('toy_mini')==='1';
let bodyEl=document.getElementById('toyBody');
let minBtn=document.getElementById('toyMin');
if(mini){ bodyEl.style.display='none'; minBtn.innerText='تكبير'; }
let drag=false,sx=0,sy=0,sl=0,st=0;
let hd=document.getElementById('toyHeader');
hd.addEventListener('mousedown',function(e){ if(e.target.id==='toyMin') return; drag=true; sx=e.clientX; sy=e.clientY; let r=b.getBoundingClientRect(); sl=r.left; st=r.top; b.style.left=sl+'px'; b.style.top=st+'px'; b.style.right='auto'; b.style.bottom='auto'; e.preventDefault(); });
document.addEventListener('mousemove',function(e){ if(!drag) return; let nx=sl+(e.clientX-sx); let ny=st+(e.clientY-sy); if(nx<0) nx=0; if(ny<0) ny=0; b.style.left=nx+'px'; b.style.top=ny+'px'; });
document.addEventListener('mouseup',function(){ drag=false; });
minBtn.onclick=function(){ mini=!mini; bodyEl.style.display=mini?'none':'block'; this.innerText=mini?'تكبير':'_ تصغير'; localStorage.setItem('toy_mini', mini?'1':'0'); };
function goTo(i){ let u=new URL(location.href); u.searchParams.set('page',String(i)); location.href=u.toString(); }
document.getElementById('toyCalc').onclick=function(){ let total=parseInt(document.getElementById('toyTotalInput').value)||0; if(total<=0){ lg('اكتب عدد الفواتير الأول'); return; } let pages=Math.ceil(total/5); document.getElementById('toyTo').value=pages; lg(total+' ÷ 5 = '+pages+' صفحة'); };
document.getElementById('toyGo').onclick=function(){ let from=parseInt(document.getElementById('toyFrom').value)||1; lg('هروح لصفحة '+from); goTo(from-1); };
document.getElementById('toyLast').onclick=function(){ let totalInput=parseInt(document.getElementById('toyTotalInput').value)||0; let pages=0; if(totalInput>0) pages=Math.ceil(totalInput/5); else { let t=getTotal(); if(t>0) pages=Math.ceil(t/5); } if(pages>0){ lg('آخر صفحة هي '+pages); goTo(pages-1); } };
document.getElementById('toyReset').onclick=function(){ run=false; localStorage.removeItem('toy_3col_records'); localStorage.removeItem('toy_3col_auto'); records=[]; updateReport(); lg('🔄 صفرت - التقرير اتمسح والعد بقى 0'); };
document.getElementById('toyDownloadReport').onclick=function(){
let csv='رقم الفاتورة,حالة PDF,حالة اكسيل\n';
records.forEach(function(r){ csv+=r.inv+','+r.pdf+','+r.xls+'\n'; });
let blob=new Blob(['\ufeff'+csv],{type:'text/csv'});
let a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download='تقرير_تويوتا_3_اعمدة.csv'; a.click();
lg('نزلت التقرير - 3 أعمدة: فاتورة | PDF | اكسيل');
};
document.getElementById('toyStart').onclick=function(){
if(run) return;
let from=parseInt(document.getElementById('toyFrom').value)||1;
let to=parseInt(document.getElementById('toyTo').value)||5;
localStorage.setItem('toy_3col_from',String(from));
localStorage.setItem('toy_3col_to',String(to));
localStorage.setItem('toy_3col_auto','1');
localStorage.setItem('toy_3col_just','1');
run=true;
lg('هروح لصفحة '+from+' لـ '+to+' وابدأ');
if(getPage() !== (from-1)){ goTo(from-1); return; }
localStorage.removeItem('toy_3col_just');
runLoop(from,to);
};
document.getElementById('toyStop').onclick=function(){ run=false; localStorage.removeItem('toy_3col_auto'); lg('وقفت'); };
async function runLoop(from,to){
let fromIdx=from-1,toIdx=to-1;
let cur=getPage();
if(cur<fromIdx){ goTo(fromIdx); return; }
if(cur>toIdx){ lg('خلصنا'); localStorage.removeItem('toy_3col_auto'); run=false; return; }
while(run){
let page=getPage(); if(page>toIdx) break;
document.getElementById('toyPage').innerText=String(page+1);
lg('صفحة '+(page+1)+' - بنزل PDF + اكسيل ونسجل 3 أعمدة');
let rows=[...document.querySelectorAll('table tbody tr')].filter(r=>/\d{9,}/.test(r.innerText));
for(let row of rows){
if(!run) return;
let inv=row.querySelectorAll('td')[1]?.innerText?.trim();
if(!inv) continue;
if(records.find(r=>r.inv===inv)) continue;
document.getElementById('toyInv').innerText=inv;
lg('فاتورة: '+inv);
let pdf=[...row.querySelectorAll('a.download-lnk')].find(a=>a.innerHTML.includes('export-pdf'));
let xls=[...row.querySelectorAll('a.download-lnk')].find(a=>a.innerHTML.includes('export-excel')||a.innerHTML.includes('xls'));
let pdfStatus='لسه الشركة ما نزلتهوش';
let xlsStatus='مش موجود';
if(pdf){ pdf.scrollIntoView({block:'center'}); await slp(500); pdf.click(); lg('دوسنا PDF: '+inv); await slp(3500); pdfStatus='نزل'; }
else { lg('⚠️ '+inv+' - PDF لسه الشركة ما نزلتهوش'); }
if(xls){ xls.scrollIntoView({block:'center'}); await slp(500); xls.click(); lg('دوسنا اكسيل: '+inv); await slp(3500); xlsStatus='نزل'; }
else { lg('⚠️ '+inv+' - اكسيل مش موجود'); }
records.push({inv:inv, pdf:pdfStatus, xls:xlsStatus});
localStorage.setItem('toy_3col_records',JSON.stringify(records));
updateReport();
await slp(500);
}
lg('خلصت صفحة '+(page+1)+' - هقلب');
if(page>=toIdx) break;
await slp(1500);
goTo(page+1); return;
}
if(run){ lg('خلصنا'); localStorage.removeItem('toy_3col_auto'); run=false; }
}
setTimeout(function(){
if(localStorage.getItem('toy_3col_auto')==='1'){
let from=parseInt(localStorage.getItem('toy_3col_from')||'1');
let to=parseInt(localStorage.getItem('toy_3col_to')||'5');
document.getElementById('toyFrom').value=from; document.getElementById('toyTo').value=to;
if(localStorage.getItem('toy_3col_just')==='1'){
localStorage.removeItem('toy_3col_just');
if(getPage() !== (from-1)){ goTo(from-1); return; }
}
run=true; runLoop(from,to);
}
},2500);
}
function createFloat(){
if(document.getElementById('toyFloat')) return;
let f=document.createElement('button');
f.id='toyFloat'; f.innerText='🔴 تويوتا';
f.style.cssText='position:fixed;bottom:20px;left:20px;z-index:2147483647;background:#c00;color:white;border:none;border-radius:50px;padding:12px 18px;cursor:pointer;font-weight:bold;';
f.onclick=function(){ let box=document.getElementById('toyBox'); if(!box){ createBox(); return; } let body=document.getElementById('toyBody'); if(body.style.display==='none'){ body.style.display='block'; localStorage.setItem('toy_mini','0'); document.getElementById('toyMin').innerText='_ تصغير'; } else { body.style.display='none'; localStorage.setItem('toy_mini','1'); document.getElementById('toyMin').innerText='تكبير'; } };
document.body.appendChild(f);
}
if(document.readyState==='loading'){ document.addEventListener('DOMContentLoaded',function(){ createBox(); createFloat(); }); } else { createBox(); createFloat(); }
setInterval(function(){ if(!document.getElementById('toyBox')) createBox(); if(!document.getElementById('toyFloat')) createFloat(); },2000);
    // ===== إضافة بس =====
function toyAddOnly(){
let body=document.getElementById('toyBody');
if(!body) return;
if(document.getElementById('toyAddExcel')) return;
let d=document.createElement('div');
d.innerHTML='<div style="margin-top:8px;"><button id="toyAddExcel" style="background:#217346;color:white;padding:12px;border:none;border-radius:5px;cursor:pointer;width:100%;font-weight:bold;">⬇️ نزل إكسيل - كل الفواتير + البيان</button></div>'
+'<div style="margin-top:8px;"><button id="toyAddPrint" style="background:#000;color:white;padding:12px;border:none;border-radius:5px;cursor:pointer;width:100%;font-weight:bold;">🖨️ اطبع كل الفواتير بالبيان</button></div>';
body.appendChild(d);
document.getElementById('toyAddExcel').onclick=function(){
let recs=[]; try{ recs=JSON.parse(localStorage.getItem('toy_3col_records')||'[]'); }catch(e){ recs=[]; }
if(recs.length===0){ alert('مفيش فواتير لسه'); return; }
let rows=[['رقم الفاتورة','حالة PDF','حالة اكسيل']];
recs.forEach(function(r){ rows.push([r.inv, r.pdf, r.xls]); });
let ws=XLSX.utils.aoa_to_sheet(rows);
ws['!cols']=[{wch:22},{wch:22},{wch:22}];
let wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'الفواتير');
XLSX.writeFile(wb, 'تقرير_تويوتا.xlsx');
};
document.getElementById('toyAddPrint').onclick=function(){
let recs=[]; try{ recs=JSON.parse(localStorage.getItem('toy_3col_records')||'[]'); }catch(e){ recs=[]; }
if(recs.length===0){ alert('مفيش فواتير لسه'); return; }
let w=window.open('','_blank');
let h='<html><head><meta charset="utf-8"><style>body{direction:rtl;font-family:Arial} table{width:100%;border-collapse:collapse} th,td{border:1px solid #000;padding:8px;text-align:center}</style></head><body>';
h+='<h2 style="text-align:center;">تقرير فواتير تويوتا - للطباعة</h2>';
h+='<table><tr><th>م</th><th>رقم الفاتورة</th><th>PDF</th><th>اكسيل</th></tr>';
recs.forEach(function(r,i){ h+='<tr><td>'+(i+1)+'</td><td><b>'+r.inv+'</b></td><td>'+r.pdf+'</td><td>'+r.xls+'</td></tr>'; });
h+='</table><br><button onclick="window.print()">🖨️ اطبع</button></body></html>';
w.document.write(h); w.document.close(); setTimeout(function(){ w.print(); },500);
};
}
setInterval(toyAddOnly, 1000);
// ===== نهاية الإضافة =====
    // خلي زرار تويوتا يتحرك برضه - إضافة بس
function toyMoveFloat(){
let f=document.getElementById('toyFloat');
if(!f || f.dataset.moved) return;
f.dataset.moved='1';
let drag=false,sx=0,sy=0,sl=0,st=0;
f.addEventListener('mousedown',function(e){ drag=true; sx=e.clientX; sy=e.clientY; let r=f.getBoundingClientRect(); sl=r.left; st=r.top; f.style.left=sl+'px'; f.style.top=st+'px'; f.style.right='auto'; f.style.bottom='auto'; e.preventDefault(); });
document.addEventListener('mousemove',function(e){ if(!drag) return; f.style.left=(sl+e.clientX-sx)+'px'; f.style.top=(st+e.clientY-sy)+'px'; });
document.addEventListener('mouseup',function(){ drag=false; });
}
setInterval(toyMoveFloat, 1000);
})();
// ==UserScript==
// @name         WhatsApp - Fix Recurring One Send Per Day
// @namespace    https://toyota.meshelnopy.com/
// @version      1.0
// @updateURL    https://toyota.meshelnopy.com/scripts/whatsapp-scheduler.user.js
// @downloadURL  https://toyota.meshelnopy.com/scripts/whatsapp-scheduler.user.js
// @match        *://web.whatsapp.com/*
// @run-at       document-idle
// @grant        none
// @require      https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js
// ==/UserScript==
(function(){
let queue=[]; try{ queue=JSON.parse(localStorage.getItem('wa_num_queue')||'[]'); }catch(e){ queue=[]; }
let report=[]; try{ report=JSON.parse(localStorage.getItem('wa_num_report')||'[]'); }catch(e){ report=[]; }
if(report.length===0){ try{ let old1=JSON.parse(localStorage.getItem('wa_report')||'[]'); let old2=JSON.parse(localStorage.getItem('wa_clean_report')||'[]'); let merged=[...old1, ...old2]; if(merged.length>0){ report=merged.slice(0,100); localStorage.setItem('wa_num_report',JSON.stringify(report)); } }catch(e){} }
let recurring=[]; try{ recurring=JSON.parse(localStorage.getItem('wa_num_recurring')||'[]'); }catch(e){ recurring=[]; }
let savedNums=[]; try{ savedNums=JSON.parse(localStorage.getItem('wa_saved_nums')||'[]'); }catch(e){ savedNums=[]; }
let busy=false;
function simpleClean(to){ let c=String(to||'').replace(/\D/g,''); if(c.startsWith('00')) c=c.slice(2); if(c.startsWith('0')) c='966'+c.slice(1); if(c.length===9) c='966'+c; return c; }
function collectNums(){ let all=[...savedNums]; for(let q of queue){ let c=simpleClean(q.to); if(c.length>=9 && !all.includes(c)) all.push(c); } for(let r of recurring){ let c=simpleClean(r.to); if(c.length>=9 && !all.includes(c)) all.push(c); } savedNums=all; localStorage.setItem('wa_saved_nums',JSON.stringify(savedNums)); }
function rememberNum(to){ let c=simpleClean(to); if(c.length>=9 && !savedNums.includes(c)){ savedNums.push(c); localStorage.setItem('wa_saved_nums',JSON.stringify(savedNums)); } }
function showNumSuggest(inputId, suggId){
let inp=document.getElementById(inputId); let sugg=document.getElementById(suggId); if(!inp||!sugg) return;
let q=inp.value.trim();
let filtered=savedNums.filter(n=> n.includes(q));
if(filtered.length===0){ sugg.innerHTML='<div style="padding:8px;font-size:12px;color:#666;">لسه مفيش رقم محفوظ بـ "'+q+'" - اكتب الرقم كامل مرة واحدة، وهيتحفظ</div>'; sugg.style.display='block'; return; }
sugg.innerHTML='<div style="padding:6px;font-size:12px;color:#666;">👇 دوس على الرقم - ('+filtered.length+' رقم محفوظ):</div>';
filtered.slice(0,50).forEach(function(n){
let d=document.createElement('div'); d.innerText='📞 '+n; d.style.cssText='padding:12px;border:1px solid #25D366;border-radius:5px;margin-top:4px;cursor:pointer;background:#e8f5e9;font-weight:bold;font-size:16px;';
d.addEventListener('mousedown', function(e){ e.preventDefault(); });
d.addEventListener('click', function(){ inp.value=n; sugg.style.display='none'; let m=document.getElementById(inputId==='waTo'?'waMsg':'waRecMsg'); if(m) m.focus(); });
d.onmouseenter=function(){ d.style.background='#c8e6c9'; }; d.onmouseleave=function(){ d.style.background='#e8f5e9'; }; sugg.appendChild(d);
});
sugg.style.display='block';
}
function setupNumSuggest(inputId, suggId){
let inp=document.getElementById(inputId); let sugg=document.getElementById(suggId); if(!inp||!sugg) return;
inp.addEventListener('input', function(){ showNumSuggest(inputId, suggId); });
inp.addEventListener('focus', function(){ collectNums(); showNumSuggest(inputId, suggId); });
inp.addEventListener('click', function(){ collectNums(); showNumSuggest(inputId, suggId); });
document.addEventListener('click', function(e){ if(!sugg.contains(e.target) && e.target!==inp){ sugg.style.display='none'; } });
}
function slp(m){return new Promise(r=>setTimeout(r,m));}
function lg(m){let e=document.getElementById('waLog'); if(e) e.innerHTML='<div>'+m+'</div>'+e.innerHTML;}
function saveAll(){ localStorage.setItem('wa_num_queue',JSON.stringify(queue)); localStorage.setItem('wa_num_report',JSON.stringify(report)); localStorage.setItem('wa_num_recurring',JSON.stringify(recurring)); }
function addReport(to,msg,status){ report.unshift({to:to,msg:msg,at:new Date().toLocaleString('ar-EG'),status:status}); if(report.length>100) report=report.slice(0,100); saveAll(); renderReport(); }
function cleanNum(to){ let c=String(to).replace(/[٠-٩]/g, d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/\D/g,''); if(c.startsWith('00')) c=c.slice(2); if(c.startsWith('0')) c='966'+c.slice(1); if(c.length===9) c='966'+c; return c; }
function isNumber(to){ let c=cleanNum(to); return c.length>=9 && c.length<=15; }
function getChatBox(){ let all=[...document.querySelectorAll('div[contenteditable="true"]')]; for(let b of all){ if(b.offsetParent!==null && b.getAttribute('data-tab')==='10') return b; } for(let i=all.length-1;i>=0;i--){ let b=all[i]; if(b.offsetParent===null) continue; let lb=(b.getAttribute('aria-label')||'').toLowerCase(); if(lb.includes('بحث')||lb.includes('search')) continue; return b; } return null; }
async function waitBox(sec){ for(let i=0;i<sec*2;i++){ let b=getChatBox(); if(b && b.offsetParent!==null) return b; await slp(500);} return null; }
async function typeAndSend(msg){
let box=await waitBox(25); if(!box){ lg('مش لاقي مكان الكتابة - افتح المحادثة بايدك الأول'); return false; }
box.focus(); box.click(); await slp(600); box.focus();
try{ let dt=new DataTransfer(); dt.setData('text/plain', msg); box.dispatchEvent(new ClipboardEvent('paste',{bubbles:true, cancelable:true, clipboardData:dt})); await slp(900); }catch(e){}
if(((box.innerText||'').trim().length)<2){ try{ box.focus(); document.execCommand('selectAll',false,null); document.execCommand('insertText',false,msg); await slp(900); }catch(e){} }
await slp(500);
if(((box.innerText||'').trim().length)<1){ lg('الرسالة ما اتكتبتش'); return false; }
let btn=document.querySelector('span[data-icon="send"]')?.closest('button') || document.querySelector('span[data-icon="wds-ic-send-filled"]')?.closest('button');
if(btn){ btn.click(); await slp(800); return true; }
box.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',code:'Enter',keyCode:13,which:13,bubbles:true})); await slp(800); return true;
}
function parseDateText(txt){
txt=(txt||'').trim().replace(/[٠-٩]/g, d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d));
if(!txt) return null;
if(txt.includes('بكرة')){ let d=new Date(); d.setDate(d.getDate()+1); return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0'); }
if(txt.includes('النهارده')||txt.includes('اليوم')){ let d=new Date(); return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0'); }
let parts=txt.split(/[\/\-\.]/).map(p=>p.trim());
if(parts.length===3){ let y,m,dd; if(parts[0].length===4){ y=parts[0]; m=parts[1]; dd=parts[2]; } else { dd=parts[0]; m=parts[1]; y=parts[2]; if(y.length===2) y='20'+y; } return y+'-'+String(m).padStart(2,'0')+'-'+String(dd).padStart(2,'0'); }
return null;
}
function parseTimeText(txt){
txt=(txt||'').trim().replace(/[٠-٩]/g, d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d));
if(!txt) return null;
let isPM = txt.includes('م') || txt.toLowerCase().includes('pm'); let isAM = txt.includes('ص') || txt.toLowerCase().includes('am');
txt=txt.replace(/ص|م|a|p|m/gi,'').trim();
let parts=txt.split(':'); let h=parseInt(parts[0]); let mi=parts[1]?parseInt(parts[1]):0;
if(isNaN(h)) return null; if(isPM && h<12) h+=12; if(isAM && h===12) h=0;
return String(h).padStart(2,'0')+':'+String(mi).padStart(2,'0');
}
function renderQueue(){ let el=document.getElementById('waQueue'); if(!el) return; if(queue.length===0){ el.innerHTML='لا يوجد'; return; } let html=''; queue.forEach(function(q,i){ let d=new Date(q.at); let when=d.toLocaleString('ar-EG'); let sentWhen=q.sentAt?new Date(q.sentAt).toLocaleString('ar-EG'):''; let st=q.sent?('✅ اتبعت - كان ميعاده: '+when+(sentWhen?' - اتبعت: '+sentWhen:'')):(q.trying?'🔄 بيبعت... - ميعاده: '+when:'⏰ ميعاده: '+when); html+='<div style="border:1px solid #ddd;padding:6px;margin-top:4px;border-radius:5px;">'+(i+1)+'. <b>'+q.to+'</b> - "'+q.msg+'" - '+st+' <button data-i="'+i+'" class="waDel" style="background:red;color:white;border:none;border-radius:3px;padding:2px 6px;cursor:pointer;">حذف</button></div>'; }); el.innerHTML=html; [...el.querySelectorAll('.waDel')].forEach(function(btn){ btn.onclick=function(){ queue.splice(parseInt(btn.getAttribute('data-i')),1); saveAll(); renderQueue(); }; }); }
function renderReport(){ let el=document.getElementById('waReport'); if(!el) return; let sent=report.filter(r=>r.status==='sent').length; let fail=report.filter(r=>r.status==='fail').length; let head='<div style="font-weight:bold;margin-bottom:6px;position:sticky;top:0;background:#f9f9f9;padding:6px;z-index:1;">أرسلت: '+sent+' | ما اتبعتش: '+fail+' | الكل: '+report.length+'<br><button id="waSaveReport" style="background:#25D366;color:white;border:none;border-radius:4px;padding:6px 10px;cursor:pointer;margin-top:6px;">💾 حفظ التقرير إكسيل</button> <button id="waCopyReport" style="background:#007bff;color:white;border:none;border-radius:4px;padding:6px 10px;cursor:pointer;margin-top:6px;">📋 نسخ التقرير</button> <button id="waClearReport" style="background:#666;color:white;border:none;border-radius:4px;padding:6px 10px;cursor:pointer;margin-top:6px;">مسح التقرير</button></div>'; if(report.length===0){ el.innerHTML=head+'<div>لسه ما بعتش حاجة</div>'; return; } let html=head; report.slice(0,50).forEach(function(r){ let icon=r.status==='sent'?'✅':'❌'; html+='<div style="border-bottom:1px solid #eee;padding:5px;">'+icon+' <b>'+r.to+'</b> - "'+r.msg+'" - '+r.at+'</div>'; }); el.innerHTML=html;
let sv=document.getElementById('waSaveReport'); if(sv) sv.onclick=function(){ try{ let rows=[['الرقم','الرسالة','التاريخ','الحالة']]; report.forEach(function(r){ rows.push([r.to, r.msg, r.at, r.status==='sent'?'اتبعت':'ما اتبعتش']); }); let ws=XLSX.utils.aoa_to_sheet(rows); let wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'تقرير واتساب'); let n=new Date(); let fname='تقرير_واتساب_'+n.getFullYear()+'-'+String(n.getMonth()+1).padStart(2,'0')+'-'+String(n.getDate()).padStart(2,'0')+'.xlsx'; XLSX.writeFile(wb, fname); lg('✅ حفظت التقرير: '+fname); }catch(e){ lg('مش عارف أحفظ التقرير'); } };
let cp=document.getElementById('waCopyReport'); if(cp) cp.onclick=function(){ let txt='تقرير واتساب\n'; report.forEach(function(r){ txt+=(r.status==='sent'?'✅ ':'❌ ')+r.to+' - "'+r.msg+'" - '+r.at+'\n'; }); try{ navigator.clipboard.writeText(txt); lg('✅ نسخت التقرير'); }catch(e){ let ta=document.createElement('textarea'); ta.value=txt; document.body.appendChild(ta); ta.select(); document.execCommand('copy'); ta.remove(); lg('✅ نسخت التقرير'); } };
let clr=document.getElementById('waClearReport'); if(clr) clr.onclick=function(){ if(!confirm('تمسح التقرير كله؟')) return; report=[]; saveAll(); renderReport(); }; }
function renderRecurring(){ let el=document.getElementById('waRecList'); if(!el) return; if(recurring.length===0){ el.innerHTML='لا يوجد'; return; } let dayNames=['الأحد','الاثنين','الثلاثاء','الأربعاء','الخميس','الجمعة','السبت']; let html=''; recurring.forEach(function(r,i){ let days=r.days.map(d=>dayNames[d]).join(' - '); let nxt=''; try{ let now=new Date(); let best=null; for(let k=0;k<8;k++){ let d=new Date(now.getFullYear(), now.getMonth(), now.getDate()+k); if(r.days.includes(d.getDay())){ let t=new Date(d.getFullYear(), d.getMonth(), d.getDate(), parseInt(r.time.split(':')[0]), parseInt(r.time.split(':')[1]||0)); if(t>=now || k>0){ best=t; break; } } } if(best) nxt=' - الجاي: '+best.toLocaleString('ar-EG'); }catch(e){}  let st=r.active?'✅ شغال':'⏸️ واقف'; html+='<div style="border:1px solid #ddd;padding:6px;margin-top:4px;border-radius:5px;">'+(i+1)+'. <b>'+r.to+'</b> - "'+r.msg+'" - كل: '+days+' - الساعة '+r.time+nxt+' - '+st+' <button data-i="'+i+'" class="waRecToggle" style="background:#007bff;color:white;border:none;border-radius:3px;padding:2px 6px;cursor:pointer;">تشغيل / إيقاف</button> <button data-i="'+i+'" class="waRecDel" style="background:red;color:white;border:none;border-radius:3px;padding:2px 6px;cursor:pointer;">حذف</button> <button data-i="'+i+'" class="waRecNow" style="background:#25D366;color:white;border:none;border-radius:3px;padding:2px 6px;cursor:pointer;">📤 ابعت دلوقتي</button></div>'; }); el.innerHTML=html; [...el.querySelectorAll('.waRecDel')].forEach(function(btn){ btn.onclick=function(){ recurring.splice(parseInt(btn.getAttribute('data-i')),1); saveAll(); renderRecurring(); }; }); [...el.querySelectorAll('.waRecToggle')].forEach(function(btn){ btn.onclick=function(){ let r=recurring[parseInt(btn.getAttribute('data-i'))]; r.active=!r.active; saveAll(); renderRecurring(); }; }); [...el.querySelectorAll('.waRecNow')].forEach(function(btn){ btn.onclick=async function(){ let r=recurring[parseInt(btn.getAttribute('data-i'))]; if(busy){ lg('استنى، بيبعت حاجة تانية'); return; } busy=true; lg('هبعت دلوقتي لـ '+r.to); let res=await sendOne(r.to,r.msg); if(res===true){ let n=new Date(); r.lastSent=n.getFullYear()+'-'+String(n.getMonth()+1).padStart(2,'0')+'-'+String(n.getDate()).padStart(2,'0'); saveAll(); renderRecurring(); } busy=false; }; }); }
function makeDraggable(el, handle, saveKey){
let drag=false,sx=0,sy=0,sl=0,st=0,moved=false;
function start(e){ let x=e.clientX!==undefined?e.clientX:e.touches[0].clientX; let y=e.clientY!==undefined?e.clientY:e.touches[0].clientY; drag=true; moved=false; el.dataset.moved='0'; sx=x; sy=y; let r=el.getBoundingClientRect(); sl=r.left; st=r.top; el.style.left=sl+'px'; el.style.top=st+'px'; el.style.right='auto'; el.style.bottom='auto'; }
function move(e){ if(!drag) return; let x=e.clientX!==undefined?e.clientX:e.touches[0].clientX; let y=e.clientY!==undefined?e.clientY:e.touches[0].clientY; if(Math.abs(x-sx)>5||Math.abs(y-sy)>5) moved=true; let nx=sl+(x-sx); let ny=st+(y-sy); if(nx<0) nx=0; if(ny<0) ny=0; el.style.left=nx+'px'; el.style.top=ny+'px'; if(e.cancelable) e.preventDefault(); }
function end(){ if(!drag) return; drag=false; if(moved){ el.dataset.moved='1'; if(saveKey) localStorage.setItem(saveKey, JSON.stringify({left:el.style.left, top:el.style.top})); setTimeout(function(){ el.dataset.moved='0'; },200); } else { el.dataset.moved='0'; } }
handle.addEventListener('mousedown',start); document.addEventListener('mousemove',move); document.addEventListener('mouseup',end);
handle.addEventListener('touchstart',start,{passive:true}); document.addEventListener('touchmove',move,{passive:false}); document.addEventListener('touchend',end);
}
async function sendOne(to,msg){
let c=cleanNum(to);
if(!isNumber(to)){ lg('❌ ده مش رقم: '+to+' - اكتب الرقم بس، مش الاسم. الاسم واتساب قافله'); addReport(to,msg,'fail'); return false; }
lg('هفتح الرقم '+c);
localStorage.setItem('wa_num_pending', JSON.stringify({to:c,msg:msg}));
location.href='https://web.whatsapp.com/send?phone='+c;
return 'navigating';
}
function parseExcelFile(file){
let reader=new FileReader();
reader.onload=function(e){
try{
let data=new Uint8Array(e.target.result); let wb=XLSX.read(data,{type:'array'}); let ws=wb.Sheets[wb.SheetNames[0]]; let rows=XLSX.utils.sheet_to_json(ws,{header:1, defval:''});
if(rows.length<2){ lg('الملف فاضي'); return; }
let header=rows[0].map(h=>String(h).trim().toLowerCase());
function findIdx(names){ for(let i=0;i<header.length;i++){ for(let n of names){ if(header[i].includes(n)) return i; } } return -1; }
let iTo=findIdx(['رقم','number','phone','to']); let iMsg=findIdx(['رسالة','message','msg','الرساله']); let iDate=findIdx(['تاريخ','date','اليوم']); let iTime=findIdx(['وقت','time','الساعة','الساعه']);
if(iTo<0) iTo=0; if(iMsg<0) iMsg=1; if(iDate<0) iDate=2; if(iTime<0) iTime=3; let added=0;
for(let r=1;r<rows.length;r++){ let row=rows[r]; if(!row) continue; let to=String(row[iTo]||'').trim(); let msg=String(row[iMsg]||'').trim(); let dateVal=row[iDate]; let timeVal=row[iTime]; if(!to || !msg) continue; if(!isNumber(to)){ lg('تخطيت: '+to+' - ده مش رقم'); continue; } let dateStr=''; if(dateVal){ if(typeof dateVal==='number'){ let d=XLSX.SSF.parse_date_code(dateVal); dateStr=d.y+'-'+String(d.m).padStart(2,'0')+'-'+String(d.d).padStart(2,'0'); } else dateStr=String(dateVal).trim(); } let timeStr=String(timeVal||'10:00').trim(); if(timeStr.includes(' ')) timeStr=timeStr.split(' ')[1]||timeStr; if(timeStr.length===5 || timeStr.length===8) timeStr=timeStr.substring(0,5); if(!dateStr){ let t=new Date(); dateStr=t.getFullYear()+'-'+String(t.getMonth()+1).padStart(2,'0')+'-'+String(t.getDate()).padStart(2,'0'); } if(dateStr.includes('/')){ let p=dateStr.split('/'); if(p.length===3){ if(p[0].length===4) dateStr=p[0]+'-'+p[1].padStart(2,'0')+'-'+p[2].padStart(2,'0'); else dateStr=p[2]+'-'+p[1].padStart(2,'0')+'-'+p[0].padStart(2,'0'); } } let target=new Date(dateStr+'T'+timeStr); if(isNaN(target.getTime())) continue; if(target-new Date()<=0) target.setDate(target.getDate()+1); rememberNum(to); rememberNum(to); queue.push({to:cleanNum(to),msg:msg,at:target.toISOString(),sent:false,trying:false}); added++; }
saveAll(); renderQueue(); lg('✅ استوردت '+added+' رسالة - كلهم أرقام');
} catch(err){ lg('مش عارف أقرا الملف'); }
};
reader.readAsArrayBuffer(file);
}
function createBox(){
if(document.getElementById('waBox')) return;
let b=document.createElement('div'); b.id='waBox';
b.style.cssText='position:fixed;top:20px;right:20px;z-index:2147483647;background:white;border:2px solid #25D366;border-radius:12px;font-family:Arial;direction:rtl;width:460px;max-height:92vh;overflow-y:auto;box-shadow:0 4px 20px rgba(0,0,0,0.3);display:none;';
let today=new Date(); let dateTxt=today.getFullYear()+'-'+String(today.getMonth()+1).padStart(2,'0')+'-'+String(today.getDate()).padStart(2,'0');
b.innerHTML='<div id="waHeader" style="background:#25D366;color:white;padding:10px;border-radius:9px 9px 0 0;display:flex;justify-content:space-between;align-items:center;position:sticky;top:0;z-index:2;"><span style="display:flex;align-items:center;gap:8px;"><span id="waGrip" title="اسحب من هنا" style="cursor:move;background:rgba(0,0,0,0.25);padding:6px 8px;border-radius:6px;font-size:16px;line-height:1;touch-action:none;user-select:none;">⠿</span><span style="font-weight:bold;cursor:default;">واتساب</span></span><span><button id="waMin" style="background:white;color:#25D366;border:none;border-radius:5px;padding:3px 12px;cursor:pointer;font-weight:bold;">_</button></span></div>'
+'<div id="waBody" style="padding:12px;">'
+'<div style="background:#fff3cd;padding:10px;border-radius:6px;font-size:13px;">⚠️ مهم: واتساب الجديد قافل قراءة الأسماء. عشان كده هنا <b>بالرقم بس</b> - الرقم بيفتح على طول وبيبعت. الاسم مش بيفتح. لو عايز تبعت لاسم، افتح محادثته بايدك الأول، ودوس <b>ابعت للمفتوح دلوقتي</b> تحت.</div>'
+'<div id="waDrop" style="border:2px dashed #25D366;border-radius:8px;padding:12px;text-align:center;background:#f0fff4;cursor:pointer;margin-top:10px;">📂 اسحب ملف الإكسيل هنا وأفلته<br><span style="font-size:12px;color:#666;">فيه: الرقم | الرسالة | التاريخ | الوقت - الرقم بس</span><br><input id="waFile" type="file" accept=".xlsx,.xls,.csv" style="display:none;"></div>'
+'<div style="margin-top:12px;font-weight:bold;border-top:1px solid #eee;padding-top:8px;">رسالة واحدة - بالرقم:</div>'
+'<div style="margin-top:8px;"><label style="font-size:13px;">الرقم - دوس هنا واختار من المحفوظ، أو اكتب أول رقم وهيطلع</label><input id="waTo" type="text" placeholder="دوس هنا - هتطلع الأرقام المحفوظة" autocomplete="off" style="width:100%;padding:10px;box-sizing:border-box;font-size:16px;margin-top:4px;"></div><div id="waToSuggest" style="display:none;margin-top:4px;max-height:200px;overflow-y:auto;"></div>'
+'<div style="margin-top:8px;"><textarea id="waMsg" rows="2" placeholder="الرسالة" style="width:100%;padding:8px;box-sizing:border-box;"></textarea></div>'
+'<div style="margin-top:10px;font-weight:bold;">✍️ اكتب الميعاد والتاريخ هنا - بايدك:</div>'
+'<div style="margin-top:6px;"><label style="font-size:13px;">التاريخ - دوس واختار من القايمة</label><input id="waDate" type="date" value="'+dateTxt+'" style="width:100%;padding:10px;box-sizing:border-box;font-size:16px;margin-top:4px;"></div>'
+'<div style="margin-top:8px;"><label style="font-size:13px;">الوقت - دوس واختار من القايمة</label><input id="waTime" type="time" value="10:00" style="width:100%;padding:10px;box-sizing:border-box;font-size:16px;margin-top:4px;"></div>'
+'<div id="waNowInfo" style="font-size:12px;color:#666;margin-top:6px;"></div>'
+'<div style="margin-top:10px;display:flex;gap:6px;"><button id="waAdd" style="background:#007bff;color:white;padding:12px;border:none;border-radius:5px;cursor:pointer;flex:1;font-weight:bold;">➕ ضيف للجدول</button><button id="waTestNow" style="background:#25D366;color:white;padding:12px;border:none;border-radius:5px;cursor:pointer;flex:1;font-weight:bold;">📤 ابعت دلوقتي - جرب</button></div>'
+'<div style="margin-top:8px;"><button id="waSendOpen" style="background:#6c757d;color:white;padding:10px;border:none;border-radius:5px;cursor:pointer;width:100%;">📤 ابعت للمحادثة المفتوحة دلوقتي - لو فاتح اسم بايدك</button></div>'
+'<div style="margin-top:14px;font-weight:bold;border-top:1px solid #eee;padding-top:8px;">رسالة تذكيرية متكررة - بالرقم:</div>'
+'<div style="margin-top:8px;"><label style="font-size:13px;">الرقم - دوس هنا واختار من المحفوظ</label><input id="waRecTo" type="text" placeholder="دوس هنا - هتطلع الأرقام المحفوظة" style="width:100%;padding:10px;box-sizing:border-box;font-size:16px;margin-top:4px;"></div><div id="waRecSuggest" style="display:none;margin-top:4px;max-height:200px;overflow-y:auto;"></div>'
+'<div style="margin-top:8px;"><textarea id="waRecMsg" rows="2" placeholder="رسالة التذكير - مثلا: الفواتير" style="width:100%;padding:8px;box-sizing:border-box;"></textarea></div>'
+'<div style="margin-top:8px;display:flex;flex-wrap:wrap;gap:6px;"><label><input type="checkbox" class="waDay" value="6"> السبت</label><label><input type="checkbox" class="waDay" value="0"> الأحد</label><label><input type="checkbox" class="waDay" value="1"> الاثنين</label><label><input type="checkbox" class="waDay" value="2"> الثلاثاء</label><label><input type="checkbox" class="waDay" value="3"> الأربعاء</label><label><input type="checkbox" class="waDay" value="4"> الخميس</label><label><input type="checkbox" class="waDay" value="5"> الجمعة</label><label><input type="checkbox" class="waDay" value="7"> كل يوم</label></div>'
+'<div style="margin-top:8px;"><label style="font-size:13px;">الوقت - دوس واختار من القايمة</label><input id="waRecTime" type="time" value="09:00" style="width:100%;padding:10px;box-sizing:border-box;font-size:16px;margin-top:4px;"></div>'
+'<div style="margin-top:8px;"><button id="waRecAdd" style="background:#ff9800;color:white;padding:12px;border:none;border-radius:5px;cursor:pointer;width:100%;font-weight:bold;">🔁 ضيف تذكير متكرر</button></div>'
+'<div style="margin-top:8px;"><div id="waRecList" style="max-height:140px;overflow-y:auto;"></div></div>'
+'<div style="margin-top:12px;"><button id="waStart" style="background:#25D366;color:white;padding:12px;border:none;border-radius:5px;cursor:pointer;width:100%;font-weight:bold;">▶️ شغل</button></div>'
+'<div style="margin-top:8px;"><button id="waStop" style="background:red;color:white;padding:10px;border:none;border-radius:5px;cursor:pointer;width:100%;">وقف</button></div>'
+'<div style="margin-top:10px;"><div id="waQueue" style="max-height:120px;overflow-y:auto;"></div></div>'
+'<div style="margin-top:14px;font-weight:bold;border-top:1px solid #eee;padding-top:8px;">📊 التقرير - أرسلت لمين:</div>'
+'<div id="waReport" style="height:250px;max-height:250px;overflow-y:scroll;overscroll-behavior:contain;background:#f9f9f9;padding:8px;margin-top:8px;font-size:13px;border:2px solid #25D366;border-radius:6px;scrollbar-width:thin;"></div><div style="font-size:12px;color:#666;text-align:center;margin-top:4px;">↕ مرر هنا للتقرير بس - من غير ما تحرك البوكس</div>'
+'<div id="waStatus" style="margin-top:10px;font-weight:bold;"></div>'
+'<div id="waLog" style="max-height:140px;overflow-y:auto;background:#f5f5f5;padding:8px;font-size:13px;margin-top:8px;"></div>'
+'</div>';
document.body.appendChild(b);
collectNums(); renderQueue(); renderReport(); renderRecurring(); setupNumSuggest('waTo','waToSuggest'); setupNumSuggest('waRecTo','waRecSuggest');
makeDraggable(b, document.getElementById('waGrip'), 'wa_num_box_pos');
let savedBox=localStorage.getItem('wa_num_box_pos'); if(savedBox){ try{ let p=JSON.parse(savedBox); b.style.left=p.left; b.style.top=p.top; b.style.right='auto'; b.style.bottom='auto'; }catch(e){} }
let mini=false; let minBtn=document.getElementById('waMin'); let bodyEl=document.getElementById('waBody');
minBtn.onclick=function(){ mini=!mini; bodyEl.style.display=mini?'none':'block'; this.innerText=mini?'+':'_'; };
function updateNow(){ let el=document.getElementById('waNowInfo'); if(!el) return; let n=new Date(); el.innerText='دلوقتي: '+n.getFullYear()+'/'+String(n.getMonth()+1).padStart(2,'0')+'/'+String(n.getDate()).padStart(2,'0')+' - الساعة '+String(n.getHours()).padStart(2,'0')+':'+String(n.getMinutes()).padStart(2,'0'); }
updateNow(); setInterval(updateNow, 10000);
let drop=document.getElementById('waDrop'); let fileIn=document.getElementById('waFile');
drop.onclick=function(){ fileIn.click(); };
fileIn.onchange=function(){ if(fileIn.files[0]) parseExcelFile(fileIn.files[0]); fileIn.value=''; };
drop.ondragover=function(e){ e.preventDefault(); drop.style.background='#d4edda'; };
drop.ondragleave=function(){ drop.style.background='#f0fff4'; };
drop.ondrop=function(e){ e.preventDefault(); drop.style.background='#f0fff4'; if(e.dataTransfer.files[0]) parseExcelFile(e.dataTransfer.files[0]); };
document.getElementById('waAdd').onclick=function(){
let to=document.getElementById('waTo').value.trim(); let msg=document.getElementById('waMsg').value; let dateTxt=document.getElementById('waDate').value; let timeTxt=document.getElementById('waTime').value;
if(!to){ lg('اكتب الرقم'); return; } if(!isNumber(to)){ lg('❌ ده مش رقم - اكتب الرقم بس: 966553234111 - الاسم مش هيفتح'); return; } if(!msg){ lg('اكتب الرسالة'); return; }
let dateStr=parseDateText(dateTxt); let timeStr=parseTimeText(timeTxt);
if(!dateStr){ lg('التاريخ مش مظبوط - اكتبه كده: 2026/12/01'); return; } if(!timeStr){ lg('الوقت مش مظبوط - اكتبه كده: 10:00'); return; }
let target=new Date(dateStr+'T'+timeStr); let now=new Date();
if(isNaN(target.getTime())){ lg('التاريخ أو الوقت مش مظبوط'); return; }
if(target-now<=0){ let oldStr=target.toLocaleString('ar-EG'); target.setDate(target.getDate()+1); lg('⚠️ الميعاد '+oldStr+' عدى - عشان دلوقتي '+now.getHours()+':'+String(now.getMinutes()).padStart(2,'0')+' - حطيته بكرة: '+target.toLocaleString('ar-EG')); }
rememberNum(to); queue.push({to:cleanNum(to),msg:msg,at:target.toISOString(),sent:false,trying:false}); saveAll(); renderQueue(); lg('✅ ضفت: '+cleanNum(to)+' - هيتبعت: '+target.toLocaleString('ar-EG')); document.getElementById('waTo').value=''; };
document.getElementById('waTestNow').onclick=async function(){
let to=document.getElementById('waTo').value.trim(); let msg=document.getElementById('waMsg').value;
if(!to){ lg('اكتب الرقم الأول'); return; } if(!isNumber(to)){ lg('❌ ده مش رقم'); return; } if(!msg){ lg('اكتب الرسالة'); return; }
if(busy){ lg('استنى'); return; } busy=true; let res=await sendOne(to,msg); if(res==='navigating') return; busy=false;
};
document.getElementById('waSendOpen').onclick=async function(){
let msg=document.getElementById('waMsg').value; if(!msg){ lg('اكتب الرسالة الأول'); return; }
let sent=await typeAndSend(msg); if(sent){ lg('✅ اتبعت للمفتوح'); addReport('المحادثة المفتوحة',msg,'sent'); } else { lg('❌ ما اتبعتش - افتح محادثة بايدك الأول'); addReport('المحادثة المفتوحة',msg,'fail'); }
};
document.getElementById('waRecAdd').onclick=function(){
let to=document.getElementById('waRecTo').value.trim(); let msg=document.getElementById('waRecMsg').value; let timeTxt=document.getElementById('waRecTime').value;
let days=[...document.querySelectorAll('.waDay:checked')].map(c=>parseInt(c.value)); if(days.includes(7)) days=[0,1,2,3,4,5,6];
if(!to){ lg('اكتب الرقم للمتكرر'); return; } if(!isNumber(to)){ lg('❌ ده مش رقم - اكتب الرقم بس'); return; } if(!msg){ lg('اكتب رسالة التذكير'); return; } if(days.length===0){ lg('اختار يوم'); return; }
let timeStr=parseTimeText(timeTxt); if(!timeStr){ lg('الوقت مش مظبوط - اكتبه كده: 09:00'); return; }
rememberNum(to); recurring.push({to:cleanNum(to),msg:msg,days:days,time:timeStr,active:true,lastSent:''}); saveAll(); renderRecurring(); lg('ضفت تذكير: '+cleanNum(to)+' الساعة '+timeStr); document.getElementById('waRecTo').value='';
};
let checker=null;
function startChecker(){
if(checker) clearInterval(checker);
checker=setInterval(async function(){
let lock=parseInt(localStorage.getItem('wa_send_lock')||'0'); if(Date.now()-lock<120000) return; // لو حد بيبعت دلوقتي، استنى - عشان لو كودين شغالين ما يبعتوش مرتين
if(busy) return; let now=new Date();
for(let q of queue){ if(q.sent||q.trying) continue; if(now>=new Date(q.at)){ busy=true; q.trying=true; saveAll(); renderQueue(); let res=await sendOne(q.to,q.msg); if(res==='navigating') return; if(res===true){ q.sent=true; q.sentAt=new Date().toISOString(); } q.trying=false; saveAll(); renderQueue(); localStorage.removeItem('wa_send_lock'); busy=false; break; } }
for(let r of recurring){ if(!r.active) continue; if(!r.days.includes(now.getDay())) continue; let todayStr=now.getFullYear()+'-'+String(now.getMonth()+1).padStart(2,'0')+'-'+String(now.getDate()).padStart(2,'0'); if(r.lastSent===todayStr) continue; let [hh,mm]=r.time.split(':').map(Number); let target=new Date(now.getFullYear(), now.getMonth(), now.getDate(), hh, mm); if(now>=target){
let dup=report.find(function(rr){ return rr.to===r.to && rr.msg===r.msg && rr.status==='sent' && (Date.now()-new Date(rr.at).getTime())<300000; });
if(dup){ r.lastSent=todayStr; saveAll(); renderRecurring(); continue; }
localStorage.setItem('wa_send_lock', String(Date.now()));
// FIX: علم عليه اتبعت النهاردة BEFORE ما تبعت، عشان ما يفضلش ماسك رقم 1 ويبعتله كل 5 ثواني ويسيب رقم 2
r.lastSent=todayStr; saveAll(); renderRecurring(); busy=true; let res=await sendOne(r.to,r.msg); if(res==='navigating') return; if(res!==true){ /* لو فشل فعلا، رجعه عشان يحاول تاني بعد شوية - بس مش كل 5 ثواني */ r.lastSent=''; saveAll(); renderRecurring(); } localStorage.removeItem('wa_send_lock'); busy=false; break; } }
},5000);
}
document.getElementById('waStart').onclick=function(){ if(queue.length===0 && recurring.filter(r=>r.active).length===0){ lg('ضيف رسالة أو تذكير الأول'); return; } document.getElementById('waStatus').innerText='شغال'; lg('شغلت - سيبه مفتوح'); startChecker(); };
document.getElementById('waStop').onclick=function(){ if(checker) clearInterval(checker); busy=false; document.getElementById('waStatus').innerText='وقفت'; lg('وقفت'); };
// بعد ما يفتح الرقم، ابعت الرسالة
setTimeout(async function(){
let pend=localStorage.getItem('wa_num_pending');
if(pend){ try{ let p=JSON.parse(pend); await slp(3500); let sent=await typeAndSend(p.msg); localStorage.removeItem('wa_send_lock'); if(sent){ let q=queue.find(x=>x.to===p.to && !x.sent); if(q){ q.sent=true; q.sentAt=new Date().toISOString(); } addReport(p.to,p.msg,'sent'); saveAll(); renderQueue(); renderReport(); lg('✅ اتبعت لـ '+p.to); } else { addReport(p.to,p.msg,'fail'); lg('❌ ما اتبعتش لـ '+p.to+' - افتح المحادثة بايدك ودوس ابعت للمفتوح'); } localStorage.removeItem('wa_num_pending'); startChecker(); }catch(e){ localStorage.removeItem('wa_num_pending'); } } else { if(queue.filter(q=>!q.sent).length>0 || recurring.filter(r=>r.active).length>0) startChecker(); }
},3000);
}
function createFloat(){
if(document.getElementById('waFloat')) return;
let wrap=document.createElement('div'); wrap.id='waFloat';
wrap.style.cssText='position:fixed;bottom:20px;left:20px;z-index:2147483647;display:flex;align-items:stretch;box-shadow:0 4px 12px rgba(0,0,0,0.3);border-radius:50px;overflow:hidden;user-select:none;';
let grip=document.createElement('div'); grip.id='waFloatGrip'; grip.innerText='⠿'; grip.title='اسحب من هنا';
grip.style.cssText='background:#128C7E;color:white;padding:14px 10px;cursor:move;font-size:18px;line-height:1;display:flex;align-items:center;touch-action:none;';
let f=document.createElement('button'); f.id='waFloatBtn'; f.innerText='واتساب';
f.style.cssText='background:#25D366;color:white;border:none;padding:12px 18px;cursor:pointer;font-weight:bold;font-size:15px;';
wrap.appendChild(grip); wrap.appendChild(f); document.body.appendChild(wrap);
makeDraggable(wrap,grip,'wa_num_float_pos');
let saved=localStorage.getItem('wa_num_float_pos'); if(saved){ try{ let p=JSON.parse(saved); wrap.style.left=p.left; wrap.style.top=p.top; wrap.style.bottom='auto'; }catch(e){} }
f.onclick=function(){ let box=document.getElementById('waBox'); if(!box){ createBox(); box=document.getElementById('waBox'); } if(box){ let r=box.getBoundingClientRect(); if(r.left<-100||r.top<-100||r.left>window.innerWidth-50||r.top>window.innerHeight-50){ box.style.left='auto'; box.style.top='20px'; box.style.right='20px'; box.style.bottom='auto'; localStorage.removeItem('wa_num_box_pos'); } box.style.display=box.style.display==='none'?'block':'none'; } };
}
if(document.readyState==='loading'){ document.addEventListener('DOMContentLoaded',function(){ createBox(); createFloat(); }); } else { createBox(); createFloat(); }
setInterval(function(){ if(!document.getElementById('waBox')) createBox(); if(!document.getElementById('waFloat')) createFloat(); },2000);
})();

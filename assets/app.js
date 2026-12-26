(function(){
"use strict";
var DATA = window.EXL.exercises;
var LS_P = "excelmasry_progress_v1", LS_U = "excelmasry_unlock_v1";
var SALT = "excelmasry-2026-mohab";

function load(k,d){ try{ var v=localStorage.getItem(k); return v?JSON.parse(v):d; }catch(e){ return d; } }
function save(k,v){ try{ localStorage.setItem(k,JSON.stringify(v)); }catch(e){} }
function progress(){ return load(LS_P,{}); }
function unlocked(){ var c=load(LS_U,""); return !!c && validCode(c); }

function hash32(str){ var h=2166136261; for(var i=0;i<str.length;i++){ h^=str.charCodeAt(i); h=Math.imul(h,16777619)>>>0; } return h>>>0; }
var ALPHA="23456789ABCDEFGHJKLMNPQRSTUVWXYZ";
function validCode(raw){
  var c=String(raw||"").toUpperCase().replace(/[^A-Z0-9]/g,"");
  if(c.indexOf("EXL")===0) c=c.slice(3);
  if(c.length!==8) return false;
  var body=c.slice(0,6), chk=c.slice(6,8);
  if(!/^[0-9A-Z]{6}$/.test(body)) return false;
  var h=hash32(body+SALT);
  var a=ALPHA.charAt(h%32), b=ALPHA.charAt((h>>>5)%32);
  return chk===a+b;
}
function isOpen(ex){ return true; }

function colIdx(letter){ var n=0; for(var i=0;i<letter.length;i++) n=n*26+(letter.charCodeAt(i)-64); return n-1; }
function parseRef(ref){ var m=/^([A-Z]+)(\d+)$/.exec(ref); return {c:colIdx(m[1]), r:parseInt(m[2],10)-1, letter:m[1]}; }
function sv(el,o){ if(el&&el.scrollIntoView) el.scrollIntoView(o); }
function fmt(v){
  if(v===null||v===undefined||v==="") return "";
  if(typeof v==="number"){ if(!isFinite(v)) return ""; var r=Math.round(v*100)/100; return String(r); }
  if(v && v.type && v.type==="ERROR") return String(v.value);
  return String(v);
}
function isErr(v){ return v && typeof v==="object" && v.type==="ERROR"; }
function errText(v){
  var e=String(v&&v.value||"");
  if(e.indexOf("NA")>=0) return "البحث مش لاقي القيمة اللي بتدوّر عليها — اتأكد إن الكود مكتوب زي ما هو في القائمة بالظبط.";
  if(e.indexOf("REF")>=0) return "في مرجع خانة غلط (#REF!). اتأكد إن الخانات اللي بتشاور عليها موجودة.";
  if(e.indexOf("VALUE")>=0) return "في خانة فيها كلام مش رقم، أو عملية على نوع بيانات غلط.";
  if(e.indexOf("NAME")>=0) return "في اسم دالة مكتوب غلط أو علامة زيادة. راجع اسم الدالة والفواصل.";
  if(e.indexOf("DIV")>=0) return "بتقسم على صفر — اتأكد إن المقام مش صفر.";
  return "في خطأ في المعادلة ("+e+").";
}

/* ---------- spreadsheet ---------- */
var hf=null, sheetId=null, cur=null, sel=null, user={}, fbInput=null, fbRef=null;

function buildHF(ex){
  var rows=ex.rows.length, cols=ex.cols.length;
  var content=ex.rows.map(function(row){
    var r=[]; for(var c=0;c<cols;c++){ var v=row[c]; r.push(v===null||v===undefined?"":v); } return r;
  });
  var full = ex.header ? [ex.header.map(function(h){return h||"";})].concat(content) : content;
  hf=HyperFormula.buildEmpty({licenseKey:"gpl-v3"});
  sheetId=hf.getSheetId(hf.addSheet("ورقة"));
  hf.setSheetContent(sheetId, full);
  ex.tasks.forEach(function(t){ var p=parseRef(t.cell); t._c=p.c; t._r=p.r; });
}
function cellRaw(c,r){ try{ return hf.getCellFormula({sheet:sheetId,col:c,row:r}); }catch(e){ return ""; } }
function cellVal(c,r){ try{ return hf.getCellValue({sheet:sheetId,col:c,row:r}); }catch(e){ return ""; } }

function renderSheet(ex, mount){
  var html='<div class="sheetwrap"><table class="sheet"><thead><tr><th class="rowhead"></th>';
  ex.cols.forEach(function(L){ html+='<th>'+L+'</th>'; });
  html+='</tr>';
  if(ex.header){ html+='<tr><th class="rowhead">1</th>'; ex.header.forEach(function(h){ html+='<th>'+(h||"")+'</th>'; }); html+='</tr>'; }
  html+='</thead><tbody>';
  var off = ex.header?2:1;
  ex.rows.forEach(function(row,ri){
    html+='<tr><td class="rowhead">'+(ri+off)+'</td>';
    ex.cols.forEach(function(L,ci){
      var t=ex.tasks.filter(function(x){return x.cell===L+(ri+off);})[0];
      var v=row[ci];
      html+='<td class="'+(t?"task":"given")+'" data-cell="'+L+(ri+off)+'" data-r="'+ri+'" data-c="'+ci+'">'+fmt(v)+'</td>';
    });
    html+='</tr>';
  });
  html+='</tbody></table></div>';
  mount.innerHTML=html;
  mount.querySelectorAll("td.task").forEach(function(td){
    td.addEventListener("click",function(){ select(td.getAttribute("data-cell")); });
  });
}
function select(ref){
  if(!cur) return;
  var t=cur.ex.tasks.filter(function(x){return x.cell===ref;})[0];
  if(!t) return;
  sel=ref;
  document.querySelectorAll("td.sel").forEach(function(e){e.classList.remove("sel");});
  var td=document.querySelector('td[data-cell="'+ref+'"]');
  if(td) td.classList.add("sel");
  fbRef.textContent=ref;
  var p=parseRef(ref);
  var raw=user[ref]!==undefined?user[ref]:cellRaw(p.c,p.r);
  fbInput.value=raw||"";
  fbInput.focus();
}
function commit(){
  if(!cur||!sel) return;
  var p=parseRef(sel), raw=fbInput.value.trim();
  user[sel]=raw;
  try{
    hf.setCellContents({sheet:sheetId,col:p.c,row:p.r}, [[raw===""?null:raw]]);
  }catch(e){ window.__lastErr=String(e&&e.message||e); }
  var td=document.querySelector('td[data-cell="'+sel+'"]');
  if(td){
    var v=cellVal(p.c,p.r);
    td.textContent=raw===""?"":fmt(v);
    td.classList.toggle("filled",raw!=="");
  }
  refreshCells();
  saveDraft();
}
function refreshCells(){
  if(!cur) return;
  cur.ex.tasks.forEach(function(t){
    var td=document.querySelector('td[data-cell="'+t.cell+'"]');
    if(!td) return;
    var raw=user[t.cell];
    td.textContent = raw ? fmt(cellVal(t._c,t._r)) : "";
    td.classList.toggle("filled", !!raw);
    td.classList.remove("right"); td.classList.remove("wrong");
  });
}
function saveDraft(){
  if(!cur) return;
  var p=progress(); p["draft_"+cur.ex.id]=user; save(LS_P,p);
}

/* ---------- checking ---------- */
function refsOf(formula){
  var out=[], re=/\$?([A-Z]{1,2})\$?(\d{1,3})/g, m;
  while((m=re.exec(formula))) out.push({c:colIdx(m[1]), r:parseInt(m[2],10)});
  return out;
}
function checkTask(t){
  var raw=user[t.cell]!==undefined?user[t.cell]:cellRaw(t._c,t._r);
  raw=(raw||"").trim();
  var label="خانة "+t.cell+" ("+t.ask+")";
  if(raw==="") return {ok:false,msg:"❌ "+label+": لسه فاضية. اكتب المعادلة اللي تحسبها — مش الرقم على طول."};
  if(raw.charAt(0)!=="=") return {ok:false,msg:"❌ "+label+": كتبت الرقم بإيدك. المطلوب معادلة تبدأ بـ = وتخلي الإكسل يحسبها لوحده."};
  if(t.mustUse){
    var miss=t.mustUse.filter(function(fn){ return raw.toUpperCase().indexOf(fn.toUpperCase())<0; });
    if(miss.length) return {ok:false,msg:"❌ "+label+": الطلب هنا يستخدم "+miss[0]+" ومش موجودة في معادلتك. عندك دلوقتي: "+raw};
  }
  if(t.absRequired && raw.indexOf("$")<0) return {ok:false,msg:"❌ "+label+": مدى البحث مش مقفول بـ $. حط $ قبل حرف العمود وقبل رقم الصف (زي $A$8:$C$11) عشان ما يتزحلقش لما تسحب المعادلة."};
  var v=cellVal(t._c,t._r);
  if(isErr(v)) return {ok:false,msg:"❌ "+label+": "+errText(v)};
  var exp=t.expect;
  if(typeof exp==="number"){
    var n=typeof v==="number"?v:parseFloat(v);
    if(isNaN(n)) return {ok:false,msg:"❌ "+label+": الخانة طلعت كلام مش رقم ("+fmt(v)+"). راجع المعادلة."};
    if(Math.abs(n-exp)<0.011) return {ok:true,msg:"✅ "+label+": صح."};
    // rounding hint
    if(Math.abs(n-exp)<=0.6 && Math.abs(n-exp)>0.011 && Math.round(exp*100)/100!==exp)
      return {ok:false,msg:"⚠️ "+label+": الرقم قريب أوي ("+fmt(n)+") بس محتاج تقرّبه لخانتين. جرّب تحط ROUND(المعادلة,2)."};
    // sum vs product mixup
    var refs=refsOf(raw).map(function(r){ return cellVal(r.c,r.r); }).filter(function(x){ return typeof x==="number"; });
    if(refs.length===2){
      var s=refs[0]+refs[1], pr=refs[0]*refs[1];
      if(Math.abs(n-s)<0.011 && Math.abs(exp-pr)<0.011) return {ok:false,msg:"❌ "+label+": جمعت الخانتين بدل ما تضربهم. المطلوب × مش +."};
      if(Math.abs(n-pr)<0.011 && Math.abs(exp-s)<0.011) return {ok:false,msg:"❌ "+label+": ضربت بدل ما تجمع. المطلوب + مش ×."};
    }
    return {ok:false,msg:"❌ "+label+": النتيجة اللي طلعت "+fmt(n)+"، والصح "+fmt(exp)+". "+t.why};
  }
  var sv=String(v).trim();
  if(sv===String(exp).trim()) return {ok:true,msg:"✅ "+label+": صح."};
  return {ok:false,msg:"❌ "+label+": طلعت «"+sv+"»، والصح «"+exp+"». "+t.why};
}
function runCheck(){
  if(!cur) return;
  var res=cur.ex.tasks.map(function(t){ var r=checkTask(t); r.t=t; return r; });
  var allOk=res.every(function(r){return r.ok;});
  var box=document.getElementById("feedback");
  box.innerHTML=res.map(function(r){ return '<div class="msg '+(r.ok?"ok":"bad")+'">'+r.msg.replace(/</g,"&lt;")+'</div>'; }).join("");
  var td;
  res.forEach(function(r){
    td=document.querySelector('td[data-cell="'+r.t.cell+'"]');
    if(td){ td.classList.toggle("right",r.ok); td.classList.toggle("wrong",!r.ok); }
  });
  if(allOk){
    var p=progress(); p[cur.ex.id]={done:true,at:Date.now()}; delete p["draft_"+cur.ex.id]; save(LS_P,p);
    box.innerHTML='<div class="msg ok">🎉 التمرين خلص صح كله. اتسجل في تقدمك.</div>'+box.innerHTML;
    renderProgress();
  }
  sv(box,{behavior:"smooth",block:"nearest"});
}

/* ---------- exercise page ---------- */
function renderProgress(){
  var el=document.getElementById("progress");
  if(!el) return;
  var p=progress(), n=0;
  DATA.forEach(function(ex){ if(p[ex.id]&&p[ex.id].done) n++; });
  el.innerHTML='<div class="bar"><i style="width:'+Math.round(n/DATA.length*100)+'%"></i></div><div class="lead">خلصت '+n+' من '+DATA.length+' تمرين</div>';
  var cb=document.getElementById("certbtn");
  if(cb) cb.style.display = n===DATA.length ? "inline-flex" : "none";
}
function bootExercise(ex){
  cur={ex:ex};
  user=load(LS_P,{})["draft_"+ex.id]||{};
  var mount=document.getElementById("sheet");
  if(!window.HyperFormula){ mount.innerHTML='<div class="msg bad">محرك الحساب مش اتحمّل. اتأكد إن فيه نت أول مرة، وبعدها الشغل بيشتغل أوفلاين.</div>'; return; }
  buildHF(ex);
  // apply saved draft values
  Object.keys(user).forEach(function(ref){ var p=parseRef(ref); try{ hf.setCellContents({sheet:sheetId,col:p.c,row:p.r},[[user[ref]===""?null:user[ref]]]); }catch(e){} });
  renderSheet(ex,mount);
  ex.tasks.forEach(function(t){
    var td=document.querySelector('td[data-cell="'+t.cell+'"]');
    if(!td) return;
    var raw=user[t.cell];
    if(raw){ td.classList.add("filled"); td.textContent=fmt(cellVal(t._c,t._r)); }
    else td.textContent="";
  });
  fbInput=document.getElementById("finput"); fbRef=document.getElementById("fref");
  fbInput.addEventListener("keydown",function(e){ if(e.key==="Enter"){ e.preventDefault(); commit(); } });
  document.getElementById("fok").addEventListener("click",commit);
  document.getElementById("check").addEventListener("click",runCheck);
  document.getElementById("reset").addEventListener("click",function(){
    var p=progress(); delete p["draft_"+ex.id]; save(LS_P,p); location.reload();
  });
  document.getElementById("fbottom").addEventListener("click",function(){
    var t=ex.tasks.filter(function(x){ return !user[x.cell] || checkTask(x).ok===false; })[0]||ex.tasks[0];
    select(t.cell); sv(document.getElementById("sheet"),{behavior:"smooth",block:"center"});
  });
  select(ex.tasks[0].cell);
}

/* ---------- index page ---------- */
function renderIndex(){
  var p=progress();
  var wrap=document.getElementById("list");
  var skills={}, order=[];
  DATA.forEach(function(ex){ if(!skills[ex.skill]){ skills[ex.skill]=[]; order.push(ex.skill); } skills[ex.skill].push(ex); });
  var html="";
  order.forEach(function(s){
    html+='<div class="skill">'+s+'</div><div class="grid">';
    skills[s].forEach(function(ex){
      var done=p[ex.id]&&p[ex.id].done, open=isOpen(ex);
      html+='<a class="ex-card" href="ex/'+ex.slug+'/"><div class="n">تمرين '+ex.id+' · '+ex.minutes+' دقايق</div><div class="t">'+ex.title+
        '</div><div class="d">'+ex.goal.slice(0,88)+'…</div>'+
        (done?'<span class="badge done">خلصته</span>':(open?'<span class="badge free">مجاني</span>':'<span class="badge lock">مقفول</span>'))+'</a>';
    });
    html+='</div>';
  });
  wrap.innerHTML=html;
  renderProgress();
  var form=document.getElementById("codeform");
  if(form) form.addEventListener("submit",function(e){
    e.preventDefault();
    var v=document.getElementById("codeinput").value;
    if(validCode(v)){ save(LS_U,v.trim().toUpperCase()); document.getElementById("codemsg").innerHTML='<div class="msg ok">تمام، اتفتح. كل التمارين شغالة دلوقتي.</div>'; setTimeout(function(){location.reload();},900); }
    else document.getElementById("codemsg").innerHTML='<div class="msg bad">الكود مش مظبوط. راجع الحروف والأرقام، أو كلّمنا لو دفعته ومافتحش.</div>';
  });
  var cb=document.getElementById("certbtn");
  if(cb) cb.addEventListener("click",function(){
    var name=(document.getElementById("certname").value||"").trim();
    if(!name){ document.getElementById("certname").focus(); return; }
    var box=document.getElementById("certbox");
    var d=new Date();
    box.innerHTML='<div class="cert"><div style="font-size:13px;letter-spacing:2px;color:#64748b">إكسل بالمصري</div><h2>شهادة إتمام</h2>'+
      '<p style="color:#0b1220">بتشهد إن <b>'+name.replace(/</g,"&lt;")+'</b> خلّص كل تمارين الإكسل العملية على الموقع (١٢ تمرين: فواتير وضريبة، مخزون، مرتبات وعمولات، بحث وتقارير).</p>'+
      '<p style="color:#475569;font-size:13px">'+d.getDate()+"/"+(d.getMonth()+1)+"/"+d.getFullYear()+'</p></div>'+
      '<div class="noprint" style="margin-top:10px"><button class="btn" onclick="window.print()">اطبع / احفظ PDF</button></div>';
    box.style.display="block";
  });
}

/* ---------- exam ---------- */
var exTimerId=null;
function bootExam(){
  var E=window.EXAM; cur={ex:E}; user={};
  var mount=document.getElementById("sheet");
  if(!window.HyperFormula){ mount.innerHTML='<div class="msg bad">محرك الحساب مش اتحمّل. اتصل بالنت أول مرة وبعدها يشتغل.</div>'; return; }
  buildHF(E); renderSheet(E,mount);
  fbInput=document.getElementById("finput"); fbRef=document.getElementById("fref");
  fbInput.addEventListener("keydown",function(e){ if(e.key==="Enter"){ e.preventDefault(); commit(); } });
  document.getElementById("fok").addEventListener("click",commit);
  document.getElementById("check").addEventListener("click",function(){ gradeExam(false); });
  document.getElementById("reset").style.display="none";
  document.getElementById("fbottom").addEventListener("click",function(){
    var t=E.tasks.filter(function(x){ return !user[x.cell]; })[0]||E.tasks[0]; select(t.cell);
    sv(document.getElementById("sheet"),{behavior:"smooth",block:"center"});
  });
  var left=E.minutes*60, el=document.getElementById("timer");
  function tick(){
    if(left<=0){ clearInterval(exTimerId); gradeExam(true); return; }
    var m=Math.floor(left/60), sec=left%60;
    if(el) el.textContent=(m<10?"0":"")+m+":"+(sec<10?"0":"")+sec;
    left--;
  }
  tick(); exTimerId=setInterval(tick,1000);
  select(E.tasks[0].cell);
}
function gradeExam(timeout){
  if(exTimerId) clearInterval(exTimerId);
  var E=window.EXAM;
  var res=E.tasks.map(function(t){ var r=checkTask(t); r.t=t; return r; });
  var okN=res.filter(function(r){return r.ok;}).length;
  var pct=Math.round(okN/res.length*100);
  var axes={}, order=[];
  res.forEach(function(r){ var a=r.t.axis; if(!axes[a]){ axes[a]={ok:0,n:0}; order.push(a);} axes[a].n++; if(r.ok) axes[a].ok++; });
  var weak=order.filter(function(a){ return axes[a].ok/axes[a].n<0.7; });
  var p=progress(); var prev=p["exam_best"]||0; if(pct>prev){ p["exam_best"]=pct; save(LS_P,p); }
  var html='<div class="card"><h3>'+(pct>=80?"نتيجة قوية 💪":pct>=50?"مقبول، وينفع أحسن":"محتاج شغل على الأساسيات")+'</h3>'+
   '<p style="font-size:15px;color:var(--ink)">جبت <b>'+pct+'٪</b> — '+okN+' من '+res.length+' مهمة صح.'+(timeout?' (الوقت خلص)':'')+'</p>';
  order.forEach(function(a){
    var p2=Math.round(axes[a].ok/axes[a].n*100);
    html+='<div style="margin:8px 0"><div class="d" style="font-size:13px;color:var(--muted)">'+a+' — '+axes[a].ok+'/'+axes[a].n+'</div><div class="bar"><i style="width:'+p2+'%"></i></div></div>';
  });
  var weakTxt = weak.length ? ('ضعفك دلوقتي في: '+weak.join(' · ')+'. ابدأ بالتمارين دي وهتوصل.') : 'مفيش محور ضعيف — جرب امتحان تاني بعدين.';
  html+='<p style="color:var(--muted);font-size:14px">'+weakTxt+'</p></div>';
  var wrong=res.filter(function(r){return !r.ok;});
  if(wrong.length){
    html+='<div class="card"><h3>اللي محتاج تصححه</h3>'+wrong.map(function(r){ return '<div class="msg bad" style="margin:6px 0">'+r.msg.replace(/</g,"&lt;")+'</div>'; }).join("")+'</div>';
  }
  var shareText="جبت "+pct+"٪ في امتحان إكسل العملي على «إكسل بالمصري» ("+okN+" من "+res.length+" مهمة). امتحن نفسك: "+location.origin+"/excel-masry/excel-practice-test/";
  html+='<div class="card noprint"><h3>كارت النتيجة</h3><p>شارك نتيجتك — اللينك بيرجّع أي حد لنفس الامتحان.</p>'+
   '<div style="display:flex;gap:8px;flex-wrap:wrap;margin-top:8px">'+
   '<button class="btn sm" id="sharebtn">شارك النتيجة</button>'+
   '<button class="btn ghost sm" id="copybtn">انسخ النتيجة</button>'+
   '<a class="btn ghost sm" href="../excel-exercises/">التمارين</a></div>'+
   '<div id="sharemsg" style="margin-top:8px"></div></div>';
  html+='<div class="card"><div class="cert"><div style="font-size:12px;letter-spacing:2px;color:#64748b">إكسل بالمصري</div>'+
   '<h2 style="margin:4px 0">'+pct+'٪ في امتحان إكسل العملي</h2><p style="color:#334155">'+okN+' من '+res.length+' مهمة صح · '+new Date().toLocaleDateString("ar-EG")+'</p>'+
   '<p style="color:#64748b;font-size:12px">امتحن نفسك: '+location.host+'/excel-masry/excel-practice-test/</p></div></div>';
  var out=document.getElementById("feedback");
  out.innerHTML=html; sv(out,{behavior:"smooth",block:"start"});
  document.getElementById("sharebtn").addEventListener("click",function(){
    if(navigator.share){ navigator.share({title:"امتحان إكسل عملي",text:shareText,url:location.href}).catch(function(){}); }
    else { copyText(shareText); }
  });
  document.getElementById("copybtn").addEventListener("click",function(){ copyText(shareText); });
}
function copyText(t){
  var m=document.getElementById("sharemsg");
  function done(){ if(m) m.innerHTML='<div class="msg ok">اتنسخ. الصقه في واتساب أو أي مكان.</div>'; }
  if(navigator.clipboard&&navigator.clipboard.writeText){ navigator.clipboard.writeText(t).then(done,function(){ fallback(); }); }
  else fallback();
  function fallback(){ var ta=document.createElement("textarea"); ta.value=t; document.body.appendChild(ta); ta.select(); try{document.execCommand("copy");}catch(e){} document.body.removeChild(ta); done(); }
}
window.EXLApp={bootExercise:bootExercise,renderIndex:renderIndex,bootExam:bootExam,validCode:validCode};
window.__dbg={get hf(){return hf;},get sid(){return sheetId;},get sel(){return sel;},get user(){return user;},commit:commit};

})();

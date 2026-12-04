// 讓同一份頁面程式在 Google Apps Script 網站上執行：
// 把 Claude 成品的 db／user／downloads 換成 google.script.run，並加上「先選住民再填表」。
// 頁面以 user.id() 得到固定的 "current"，db 路徑 <類別>/current 會對應到目前選的住民。
(function(){
 if(!(window.google&&google.script&&google.script.run))return;
 const CUR="current";
 const call=(fn,...a)=>new Promise((res,rej)=>google.script.run.withSuccessHandler(res).withFailureHandler(e=>{const m=String(e&&e.message||e);rej({code:/forbidden|bad_path|wrong_pin|locked|no_resident|exists|bad_pin|too_many|bad_body/.test(m)?"invalid_argument":"unavailable",message:m})})[fn](...a));
 const esc=v=>String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
 const store={get(k){try{return JSON.parse(localStorage.getItem(k)||"null")}catch(e){return null}},set(k,v){try{v==null?localStorage.removeItem(k):localStorage.setItem(k,JSON.stringify(v))}catch(e){}}};
 const SITE=window.SITE={admin:false,resident:null,roster:[]};
 let cred=null; // {rid,pin}
 const token=()=>cred?cred.rid+"~"+(cred.pin||""):"";
 const real=path=>{const [k,id]=path.split("/");if(id!==CUR)return path;if(!cred)return null;return k+"/"+cred.rid};

 // ---------- db ----------
 const snapOf=(id,obj)=>({id,exists:!!obj,data:()=>obj||undefined,metadata:{fromCache:false,hasPendingWrites:false}});
 const docL={},colL={};
 async function fireDoc(path){const L=docL[path];if(!L||!L.length)return;const rp=real(path);
  if(!rp){const s=snapOf(path.split("/")[1],null);L.forEach(l=>l.next(s));return}
  try{const j=await call("getDoc",rp,token());const s=snapOf(path.split("/")[1],j?JSON.parse(j):null);L.forEach(l=>l.next(s))}catch(e){L.forEach(l=>l.err&&l.err(e))}}
 async function fireCol(kind){const L=colL[kind];if(!L||!L.length)return;try{const rows=await call("listKind",kind);const docs=rows.map(r=>snapOf(r.id,r.json?JSON.parse(r.json):null));const q={docs,size:docs.length,empty:!docs.length,docChanges:()=>[],metadata:{fromCache:false,hasPendingWrites:false}};L.forEach(l=>l.next(q))}catch(e){L.forEach(l=>l.err&&l.err(e))}}
 setInterval(()=>{if(document.visibilityState==="visible"){if(SITE.admin)refreshRoster();Object.keys(colL).forEach(fireCol)}},60000);
 document.addEventListener("click",e=>{const t=e.target.closest&&e.target.closest("[data-tab]");if(t&&/^(admin|daily)$/.test(t.dataset.tab)){Object.keys(colL).forEach(fireCol);refreshRoster()}},true);
 async function refreshRoster(){try{SITE.roster=await call("getRosterPublic")}catch(e){}}
 const db={
  doc:path=>({path,id:path.split("/").pop(),
   get:async()=>{const rp=real(path);if(!rp)return snapOf(CUR,null);const j=await call("getDoc",rp,token());return snapOf(path.split("/")[1],j?JSON.parse(j):null)},
   set:async data=>{const rp=real(path);if(!rp)throw{code:"invalid_argument",message:"no_resident"};await call("setDoc",rp,token(),JSON.stringify(data));fireDoc(path);fireCol(path.split("/")[0])},
   onSnapshot:(next,err)=>{(docL[path]=docL[path]||[]).push({next,err});fireDoc(path);return()=>{docL[path]=docL[path].filter(l=>l.next!==next)}}}),
  collection:kind=>{const q={path:kind,where:()=>q,orderBy:()=>q,limit:()=>q,
   get:async()=>{const rows=await call("listKind",kind);const docs=rows.map(r=>snapOf(r.id,JSON.parse(r.json||"null")));return{docs,size:docs.length,empty:!docs.length}},
   onSnapshot:(next,err)=>{(colL[kind]=colL[kind]||[]).push({next,err});fireCol(kind);return()=>{colL[kind]=colL[kind].filter(l=>l.next!==next)}}};return q}
 };
 // 管理總覽的「填表人」欄改顯示住民名冊上的姓名
 const user={isOwner:async()=>(await ready).admin,canEdit:async()=>(await ready).admin,id:async()=>CUR,me:async()=>({id:CUR}),can:async()=>true,
  profiles:async ids=>Object.fromEntries(ids.map(i=>{const r=SITE.roster.find(r=>r.rid===i);return[i,{name:r?r.name:""}]}))};
 const downloads={save:async({filename,data})=>{const blob=data instanceof Blob?data:new Blob([data]);const u=URL.createObjectURL(blob);const a=document.createElement("a");a.href=u;a.download=filename;a.target="_self";document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),30000)}};
 const caps={db,user,downloads};

 // ---------- 選住民 ----------
 const css=document.createElement("style");
 css.textContent=`#rsBar{max-width:1100px;margin:0 auto 16px;display:flex;gap:8px 12px;align-items:center;flex-wrap:wrap;padding:12px 0;border-bottom:1px solid var(--line)}#rsBar b{font-size:18px}#rsBar .grow{flex:1 1 200px}
#rsPick{position:fixed;inset:0;z-index:50;background:var(--bg);overflow:auto;padding:24px max(5vw,16px) 48px}#rsPick .in{max-width:640px;margin:0 auto}#rsPick h2{font-size:26px;margin:0 0 4px}
#rsList{display:grid;gap:8px;margin-top:12px}#rsList button{display:flex;gap:16px;align-items:center;text-align:left;font:inherit;font-size:19px;color:var(--ink);background:var(--surface);border:1px solid var(--line);border-radius:var(--r2);padding:12px 16px;cursor:pointer;min-height:52px}#rsList button:hover{border-color:var(--accent)}#rsList .bed{min-width:4.5em;color:var(--mute);font-variant-numeric:tabular-nums}
#rsPin{display:flex;gap:8px;margin-top:16px}#rsPin input{max-width:180px;font-size:22px;letter-spacing:.3em}.rs-err{color:var(--coral);font-size:17px;margin-top:8px}
.rsTable td,.rsTable th{white-space:nowrap}
#rsAddOpen{margin-top:16px;width:100%;min-height:52px}#rsAdd{margin-top:16px;padding:16px}#rsAdd h3{margin:0 0 12px;font-size:19px}#rsAdd .g{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,200px),1fr));gap:12px 16px}#rsAdd .row{display:flex;gap:8px;flex-wrap:wrap;margin-top:16px}.rs-tag{font-size:14px;color:var(--accent);border:1px solid var(--accent);border-radius:4px;padding:1px 6px;margin-left:8px;white-space:nowrap}`;
 document.head.appendChild(css);
 function bar(){
  let el=document.getElementById("rsBar");
  if(!el){el=document.createElement("div");el.id="rsBar";const app=document.getElementById("app");app.parentNode.insertBefore(el,app)}
  const r=SITE.resident;
  if(SITE.noAccess){el.innerHTML=`<div class="alert" style="flex:1 1 100%;margin:0">這個 Google 帳號${SITE.email?"（"+esc(SITE.email)+"）":""}沒有管理權限。請網站擁有者把資料試算表「共用」給這個帳號（編輯者），再重新開啟。</div>`;return}
  el.innerHTML=r?`<div class="grow"><span class="note">目前填寫的住民</span><br><b>${esc(r.bedNo?r.bedNo+"　":"")}${esc(r.name)}</b></div><button class="btn ghost" id="rsSwitch" type="button">切換住民</button>`
   :`<div class="grow"><span class="note">${SITE.admin?"要自己填表時，請先選擇住民。":"請先選擇住民。"}</span></div><button class="btn" id="rsSwitch" type="button">選擇住民</button>`;
  el.querySelector("#rsSwitch").onclick=()=>picker(true);
 }
 // 瀏覽器／平板返回鍵：選住民畫面開著就先關掉（還沒選住民的填表人除外）
 SITE.onNav=()=>{const el=document.getElementById("rsPick");if(!el)return false;if(!SITE.resident&&!SITE.admin){window.__NAV?.push("pick");return true}el.remove();return false};
 let pickDone=null;
 function picker(canClose){
  const old=document.getElementById("rsPick");if(old)old.remove();
  const el=document.createElement("div");el.id="rsPick";
  el.innerHTML=`<div class="in"><h2>請選擇住民</h2><p class="note">選好後，這台裝置會記住，下次打開直接進入。</p>
   <input id="rsQ" type="search" placeholder="搜尋姓名或床號" aria-label="搜尋住民">
   <div id="rsList"></div><div id="rsPinBox"></div>
   <button class="btn ghost" id="rsAddOpen" type="button">＋ 名冊上沒有？新增住民</button><div id="rsAddBox"></div>${canClose&&(SITE.resident||SITE.admin)?`<p><button class="btn ghost" id="rsClose" type="button">${SITE.resident?"取消，回到 "+esc(SITE.resident.name):"返回"}</button></p>`:""}</div>`;
  document.body.appendChild(el);window.scrollTo(0,0);
  if(canClose)window.__NAV?.push("pick");
  const list=el.querySelector("#rsList"),q=el.querySelector("#rsQ");
  const draw=()=>{const t=q.value.trim();const rs=SITE.roster.filter(r=>!t||(r.name+r.bedNo).includes(t));
   list.innerHTML=rs.length?rs.map(r=>`<button type="button" data-rid="${esc(r.rid)}"><span class="bed">${esc(r.bedNo||"—")}</span><span>${esc(r.name)}</span></button>`).join("")
    :`<div class="empty"><b>${SITE.roster.length?"找不到符合的住民":"名冊上還沒有住民"}</b>可以按下面的「新增住民」先建立，${SITE.admin?"或到「住民名冊」上傳 Excel。":"或請管理員上傳住民名冊。"}</div>`};
  draw();q.oninput=draw;
  if(el.querySelector("#rsClose"))el.querySelector("#rsClose").onclick=()=>{try{history.back()}catch(e){}setTimeout(()=>el.remove(),300)};
  list.onclick=e=>{const b=e.target.closest("[data-rid]");if(!b)return;const r=SITE.roster.find(x=>x.rid===b.dataset.rid);
   if(r.needPin&&!SITE.admin){const box=el.querySelector("#rsPinBox");box.innerHTML=`<p style="margin:16px 0 0"><b>${esc(r.bedNo)}　${esc(r.name)}</b>：請輸入密碼</p><form id="rsPin"><input id="rsPinIn" type="password" inputmode="numeric" autocomplete="off" aria-label="密碼"><button class="btn" type="submit">進入</button></form><div class="rs-err" id="rsErr"></div>`;
    const inp=box.querySelector("#rsPinIn");inp.focus();box.querySelector("#rsPin").onsubmit=ev=>{ev.preventDefault();choose(r.rid,inp.value,box.querySelector("#rsErr"))}}
   else choose(r.rid,"",el.querySelector("#rsPinBox"))};
  el.querySelector("#rsAddOpen").onclick=()=>addForm(el,q.value.trim());
  setTimeout(()=>q.focus(),50);
 }
 function addForm(el,guess){
  el.querySelector("#rsAddOpen").hidden=true;
  const box=el.querySelector("#rsAddBox"),isBed=/\d/.test(guess);
  box.innerHTML=`<form id="rsAdd" class="card" novalidate><h3>新增住民</h3><p class="note" style="margin:-4px 0 12px">第一次填表、名冊上還沒有的住民，先在這裡建立基本資料。管理員會在名冊看到「填表端新增」的標示。</p>
   <div class="g"><label class="f"><span class="lab">姓名（必填）</span><input name="name" required maxlength="40" value="${isBed?"":esc(guess)}" autocomplete="off"></label>
   <label class="f"><span class="lab">床號</span><input name="bedNo" maxlength="20" value="${isBed?esc(guess):""}" autocomplete="off"></label>
   <label class="f"><span class="lab">住民編號</span><input name="residentNo" maxlength="30" autocomplete="off"></label>
   <label class="f"><span class="lab">性別</span><select name="gender"><option value=""></option><option>女</option><option>男</option></select></label>
   <label class="f"><span class="lab">出生日期</span><input name="birth" type="date"></label>
   <label class="f"><span class="lab">宗教</span><input name="religion" maxlength="20"></label>
   <label class="f"><span class="lab">主要語言</span><input name="language" maxlength="20"></label>
   <label class="f"><span class="lab">密碼（選填，4–12 位數字或英文）</span><input name="pin" type="password" inputmode="numeric" maxlength="12" autocomplete="new-password"></label></div>
   <div class="rs-err" id="rsAddErr"></div>
   <div class="row"><button class="btn" type="submit">建立並開始填表</button><button class="btn ghost" type="button" id="rsAddCancel">取消</button></div></form>`;
  const f=box.querySelector("#rsAdd"),err=box.querySelector("#rsAddErr");
  (f.name.value?f.bedNo:f.name).focus();
  box.querySelector("#rsAddCancel").onclick=()=>{box.innerHTML="";el.querySelector("#rsAddOpen").hidden=false};
  f.onsubmit=async ev=>{ev.preventDefault();const o={};for(const k of["name","bedNo","residentNo","gender","birth","religion","language","pin"])o[k]=f[k].value.trim();
   if(!o.name){err.textContent="請填寫姓名。";f.name.focus();return}
   if(o.pin&&!/^[0-9A-Za-z]{4,12}$/.test(o.pin)){err.textContent="密碼請用 4–12 位數字或英文，或留空。";return}
   const b=f.querySelector('[type=submit]');b.disabled=true;b.textContent="建立中…";err.textContent="";
   try{const r=await call("addResident",o);SITE.roster.push(r);await choose(r.rid,o.pin,err)}
   catch(e){err.textContent=/exists/.test(e.message)?"名冊上已經有這位住民（同姓名＋床號，或同住民編號），請直接從上面的名單選。":/too_many/.test(e.message)?"這一小時新增的住民太多了，請稍後再試或請管理員上傳名冊。":"建立失敗，請重新整理後再試。";b.disabled=false;b.textContent="建立並開始填表"}};
 }
 async function choose(rid,pin,errEl){
  try{const info=await call("openResident",rid+"~"+pin);cred={rid,pin};SITE.resident=info;store.set("rs_cred",cred);
   const wasOpen=document.getElementById("rsPick");wasOpen?.remove();bar();if(wasOpen&&!pickDone&&window.__NAV)window.__NAV.replace(window.__NAV.cur||"mine");
   Object.keys(docL).forEach(fireDoc);
   if(pickDone){pickDone();pickDone=null}else document.querySelector('[data-tab="mine"]')?.click();
  }catch(e){if(errEl)errEl.innerHTML=`<div class="rs-err">${/wrong_pin/.test(e.message)?"密碼不正確，請再試一次。":/locked/.test(e.message)?"密碼錯誤太多次，請 10 分鐘後再試。":"無法開啟這位住民，請重新整理後再試。"}</div>`}
 }
 // ---------- 管理員：住民名冊 ----------
 const MAP={name:["姓名","住民姓名","名字","個案姓名"],bedNo:["床號","床位"],residentNo:["住民編號","編號","入家編號"],gender:["性別"],birth:["出生日期","生日","出生年月日"],religion:["宗教","宗教信仰"],language:["主要語言","語言"],pin:["密碼","PIN","pin"]};
 const fmtDate=v=>{const p2=n=>String(n).padStart(2,"0");if(v instanceof Date&&!isNaN(v))return`${v.getFullYear()}-${p2(v.getMonth()+1)}-${p2(v.getDate())}`;if(typeof v==="number"&&v>1000&&v<80000&&window.XLSX){const d=XLSX.SSF.parse_date_code(v);if(d)return`${d.y}-${p2(d.m)}-${p2(d.d)}`}const s=String(v??"").trim().split("/").join("-");const m=s.match(/^(\d{2,4})\s*[年.-]\s*(\d{1,2})\s*[月.-]\s*(\d{1,2})/);if(!m)return s;let y=+m[1];if(y<1000)y+=1911;return`${y}-${p2(m[2])}-${p2(m[3])}`};
 const norm=h=>String(h??"").replace(/\s+/g,"");
 // 讀成二維陣列：一般 Excel／CSV 用 SheetJS；凱琳等系統匯出的「.xls」其實是網頁表格，用瀏覽器直接解析（只取最外層表格，內嵌小表格的文字併入同一格）
 async function readAoa(file){const buf=await file.arrayBuffer();const head=new TextDecoder().decode(buf.slice(0,4096)).replace(/^\uFEFF/,"").trim();
  if(head[0]==="<"){const d=new DOMParser().parseFromString(new TextDecoder().decode(buf),"text/html");const t=[...d.querySelectorAll("table")].find(t=>!t.parentElement.closest("table"));if(!t)throw new Error("no table");return[...t.rows].map(r=>[...r.cells].map(c=>c.textContent.replace(/\s+/g," ").trim()))}
  const wb=XLSX.read(buf,{cellDates:true});return XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,defval:"",raw:true})}
 function parseRoster(aoa){const hi=aoa.slice(0,20).findIndex(r=>r.some(h=>MAP.name.includes(norm(h))));if(hi<0)return null;
  const H=aoa[hi].map(norm),col=k=>H.findIndex(h=>MAP[k].includes(h)),at=(r,name)=>{const i=H.indexOf(name);return i<0?"":String(r[i]??"").trim()};
  const kaili=H.includes("BED_NAME")&&H.includes("個案姓名");let skipped=0;
  const rows=aoa.slice(hi+1).map(r=>{const o={};for(const k in MAP){const i=col(k);o[k]=i<0?"":(k==="birth"?fmtDate(r[i]):String(r[i]??"").trim())}
   if(!o.bedNo&&H.includes("BED_NAME"))o.bedNo=[at(r,"ROOM_NAME")||at(r,"AREA_NAME"),at(r,"BED_NAME")].filter(Boolean).join("-");
   if(o.name&&(at(r,"結案日期")||/結案|退住|死亡|出院/.test(at(r,"目前動態")))){skipped++;o.name=""}return o}).filter(o=>o.name);
  return{rows,kaili,skipped}}
 let staged=null,full=null,rmsg="",keep=true;
 const added=()=>full.filter(x=>x.source&&!staged.some(o=>(o.residentNo&&o.residentNo===x.residentNo)||(o.name===x.name&&o.bedNo===x.bedNo)));
 SITE.renderRoster=async app=>{
  if(!full){app.innerHTML='<p class="note">讀取名冊中…</p>';try{full=await call("getRoster")}catch(e){app.innerHTML='<div class="alert">讀取名冊失敗，請用管理網址開啟。</div>';return}}
  const rows=staged||full;
  app.innerHTML=`<div class="bar"><div class="grow"><p style="margin:0">${staged?`<b>預覽：共 ${staged.length} 位住民，尚未儲存。</b>`:`目前名冊共 <b>${full.length}</b> 位住民。填表的人會從這份名單選名字。`}</p>
   <p class="note" style="margin:4px 0 0">Excel 第一列放欄位名稱：姓名（必填）、床號、住民編號、性別、出生日期、宗教、主要語言、密碼（選填，填了才需要輸入）。也可以直接上傳凱琳系統匯出的住民資料（.xls），會自動對應欄位。上傳會整份取代名冊，已填的表單依住民編號或姓名＋床號接回。</p></div></div>
   <div class="bar">${staged?'<button class="btn" id="rsSave" type="button">儲存這份名冊</button><button class="btn ghost" id="rsCancel" type="button">取消</button>':'<label class="btn" for="rsFile" style="display:inline-flex;align-items:center">上傳住民 Excel</label><input id="rsFile" type="file" accept=".xlsx,.xls,.csv" hidden><button class="btn ghost" id="rsTpl" type="button">下載空白範本</button>'}</div>
   ${staged&&added().length?`<div class="alert"><label style="display:flex;gap:8px;align-items:center;min-height:44px"><input type="checkbox" id="rsKeep" ${keep?"checked":""} style="width:22px;height:22px;min-height:0">保留填表端新增、但這份 Excel 裡沒有的 ${added().length} 位住民（${added().map(r=>esc(r.name)).join("、")}）</label><span class="note">取消勾選，儲存後他們會從名單移除（已填的表單仍留在試算表）。</span></div>`:""}
   ${rmsg?`<p class="note">${esc(rmsg)}</p>`:""}
   ${rows.length?`<div class="scroll"><table class="rsTable"><thead><tr><th>床號</th><th>姓名</th><th>住民編號</th><th>性別</th><th>出生日期</th><th>宗教</th><th>主要語言</th><th>密碼</th><th>來源</th></tr></thead><tbody>${rows.map(r=>`<tr style="cursor:default"><td>${esc(r.bedNo)}</td><td><b>${esc(r.name)}</b></td><td>${esc(r.residentNo)}</td><td>${esc(r.gender)}</td><td>${esc(r.birth)}</td><td>${esc(r.religion)}</td><td>${esc(r.language)}</td><td>${r.pin?esc(r.pin):'<span class="note">不需要</span>'}</td><td>${r.source?`<span class="rs-tag" style="margin:0">${esc(r.source)}</span>`:'<span class="note">Excel</span>'}</td></tr>`).join("")}</tbody></table></div>`:'<div class="empty"><b>還沒有住民名冊</b>按「上傳住民 Excel」開始。可先下載空白範本照格式填寫。</div>'}`;
  const f=app.querySelector("#rsFile");
  if(f)f.onchange=async()=>{const file=f.files[0];if(!file)return;try{const p=parseRoster(await readAoa(file));staged=p&&p.rows.length?p.rows:null;
   rmsg=!p?"檔案裡找不到「姓名」欄，請確認有一列是欄位名稱。":!p.rows.length?"檔案裡沒有可匯入的住民。":(p.kaili?"已辨識為凱琳系統匯出的住民資料，":"")+`讀到 ${p.rows.length} 位住民`+(p.skipped?`，略過 ${p.skipped} 位已結案`:"")+"。只會存姓名、床號、住民編號、性別、出生日期、宗教、語言，其他欄位（例如身分證字號）不會存進系統。"}catch(e){staged=null;rmsg="無法讀取這個檔案，請存成 .xlsx 後再試。"}SITE.renderRoster(app)};
  const t=app.querySelector("#rsTpl");
  if(t)t.onclick=()=>{const ws=XLSX.utils.aoa_to_sheet([["姓名","床號","住民編號","性別","出生日期","宗教","主要語言","密碼"],["範例住民甲","A-101","R-0001","女","1938-03-15","佛教","台語",""],["範例住民乙","B-205","R-0002","男","1942-11-02","","國語","1234"]]);const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"住民名冊");downloads.save({filename:"住民名冊範本.xlsx",data:XLSX.write(wb,{bookType:"xlsx",type:"array"})})};
  const s=app.querySelector("#rsSave");
  if(s)s.onclick=async()=>{s.disabled=true;s.textContent="儲存中…";try{full=await call("setRoster",staged,keep);keep=true;staged=null;rmsg=`已儲存，共 ${full.length} 位住民。`;SITE.roster=full.map(r=>({rid:r.rid,name:r.name,bedNo:r.bedNo,needPin:!!r.pin}))}catch(e){rmsg="儲存失敗："+e.message}SITE.renderRoster(app)};
  const k=app.querySelector("#rsKeep");if(k)k.onchange=()=>{keep=k.checked};
  const c=app.querySelector("#rsCancel");if(c)c.onclick=()=>{staged=null;rmsg="";SITE.renderRoster(app)};
 };

 // ---------- 啟動 ----------
 const ready=(async()=>{
  const [who,roster]=await Promise.all([call("whoami").catch(()=>({admin:false})),call("getRosterPublic").catch(()=>[])]);
  SITE.admin=!!who.admin;SITE.noAccess=!!who.noAccess;SITE.email=who.email||"";SITE.roster=roster;
  const saved=store.get("rs_cred");
  if(saved&&roster.some(r=>r.rid===saved.rid)){try{SITE.resident=await call("openResident",saved.rid+"~"+(saved.pin||""));cred=saved}catch(e){store.set("rs_cred",null)}}
  const whenDom=()=>new Promise(r=>document.getElementById("app")?r():document.addEventListener("DOMContentLoaded",r,{once:true}));
  await whenDom();bar();
  if(!cred&&!SITE.admin&&!SITE.noAccess)await new Promise(r=>{pickDone=r;picker(false)});
  return who;
 })();
 window.claude={use:async n=>{await ready;return caps[n]||null}};
})();

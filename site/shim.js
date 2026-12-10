// 讓同一份頁面程式在 Google Apps Script 網站上執行：
// 把 Claude 成品的 db／user／downloads 換成 google.script.run，並加上「先選住民再填表」。
// 頁面以 user.id() 得到固定的 "current"，db 路徑 <類別>/current 會對應到目前選的住民。
(function(){
 if(!(window.google&&google.script&&google.script.run))return;
 const CUR="current";
 // 所有呼叫都帶登入憑證經過伺服器的 api()；憑證過期就先跳出登入畫面，登入後自動重試一次
 const sess=()=>{const x=store.get("rs_sess");return x&&x.exp>Date.now()?x:null};
 const raw=(fn,...a)=>new Promise((res,rej)=>google.script.run.withSuccessHandler(res).withFailureHandler(e=>{const m=String(e&&e.message||e);rej({code:/forbidden|bad_path|no_resident|exists|too_many|need_login|bad_\w+|locked|no_role|conflict/.test(m)?"invalid_argument":"unavailable",message:m})})[fn](...a));
 let relog=null;
 const call=async(fn,...a)=>{try{return await raw("api",(sess()||{}).token||"",fn,a)}catch(e){if(!/need_login/.test(e.message)||fn==="boot")throw e;store.set("rs_sess",null);relog=relog||askLogin().finally(()=>{relog=null});await relog;return raw("api",(sess()||{}).token||"",fn,a)}};
 const esc=v=>String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
 const store={get(k){try{return JSON.parse(localStorage.getItem(k)||"null")}catch(e){return null}},set(k,v){try{v==null?localStorage.removeItem(k):localStorage.setItem(k,JSON.stringify(v))}catch(e){}}};
 const SITE=window.SITE={admin:false,resident:null,roster:[],who:()=>store.get("rs_who")||""};
 let cred=null; // {rid}
 // 全機構共用的填表通行碼：輸入一次，這台裝置記住 30 天
 const passVal=()=>"";
 const token=()=>(cred?cred.rid:"")+"~"+passVal();
 // 填表人姓名（修改紀錄用）：選一次，這台裝置記住
 const whoName=()=>(sess()||{}).name||store.get("rs_who")||"";
 const real=path=>{const [k,id]=path.split("/");if(id!==CUR)return path;if(!cred)return null;return k+"/"+cred.rid};

 // ---------- db ----------
 const snapOf=(id,obj)=>({id,exists:!!obj,data:()=>obj||undefined,metadata:{fromCache:false,hasPendingWrites:false}});
 const docL={},colL={};
 // 一次拿回來的資料先放這裡，第一次讀取直接用，不再呼叫伺服器
 const primeD={},primeC={};
 // ---------- 離線：存不上去的資料先放在這台平板，連線後自動上傳 ----------
 const isNet=e=>!navigator.onLine||/network|connection|failed to fetch|HTTP 0|timeout/i.test(String(e&&e.message||e));
 const outbox=()=>store.get("rs_outbox")||{};
 // ---------- 多人同時編輯：記住每份資料讀到的版本；存檔時若別人先存過，就三方合併（只蓋掉自己有改的欄位）再存 ----------
 const vers={},bases={};
 const same=(a,b)=>JSON.stringify(a)===JSON.stringify(b),isObj=x=>!!x&&typeof x==="object"&&!Array.isArray(x);
 function merge3(b,m,s){if(same(m,b))return s;if(same(s,b))return m;if(isObj(m)&&isObj(s)){const o={},bb=isObj(b)?b:{};new Set([...Object.keys(m),...Object.keys(s)]).forEach(k=>{const v=merge3(bb[k],m[k],s[k]);if(v!==undefined)o[k]=v});return o}return m}
 const seen=(rp,j)=>{const o=j?JSON.parse(j):null;if(o&&typeof o==="object"){vers[rp]=String(o._v||"");delete o._v}else vers[rp]="";bases[rp]=o;return o};
 async function put(rp,json,tok,who,base,bj){
  for(let i=0;;i++){try{const v=await call("setDoc",rp,tok,json,who,base);if(typeof v==="string"){vers[rp]=v;bases[rp]=JSON.parse(json)}return}
   catch(e){if(!/conflict/.test(e.message)||i>2)throw e;const s=seen(rp,await call("getDoc",rp,tok));json=JSON.stringify(merge3(bj,JSON.parse(json),s));bj=s;base=vers[rp]}}}
 function offBar(){let el=document.getElementById("rsOff");const n=Object.keys(outbox()).length;
  if(!n&&navigator.onLine){if(el)el.remove();return}
  if(!el){el=document.createElement("div");el.id="rsOff";document.body.appendChild(el)}
  el.textContent=navigator.onLine?`有 ${n} 份資料還沒上傳，正在重試…`:`目前離線${n?`：${n} 份資料先存在這台平板，連線後會自動上傳`:"，填寫的內容會先存在這台平板"}`}
 async function flushOut(){const ob=outbox();const ks=Object.keys(ob);if(!ks.length||!navigator.onLine){offBar();return}
  for(const rp of ks){try{await put(rp,ob[rp].json,ob[rp].token,ob[rp].who,ob[rp].base,ob[rp].bj);const cur=outbox();delete cur[rp];store.set("rs_outbox",cur)}catch(e){if(isNet(e))break}}
  offBar();Object.keys(docL).forEach(fireDoc)}
 window.addEventListener("online",flushOut);window.addEventListener("offline",offBar);setInterval(flushOut,20000);
 const primeOpen=o=>{if(o&&o.docs)Object.assign(primeD,o.docs)};
 async function fireDoc(path){const L=docL[path];if(!L||!L.length)return;const rp=real(path);
  if(!rp){const s=snapOf(path.split("/")[1],null);L.forEach(l=>l.next(s));return}
  try{const ob=outbox()[rp];let o;if(ob)o=JSON.parse(ob.json);else{const j=rp in primeD?primeD[rp]:await call("getDoc",rp,token());o=seen(rp,j)}delete primeD[rp];const s=snapOf(path.split("/")[1],o);L.forEach(l=>l.next(s))}catch(e){L.forEach(l=>l.err&&l.err(e))}}
 async function fireCol(kind){const L=colL[kind];if(!L||!L.length)return;try{const rows=primeC[kind]||await call("listKind",kind);delete primeC[kind];const docs=rows.map(r=>snapOf(r.id,r.json?JSON.parse(r.json):null));const q={docs,size:docs.length,empty:!docs.length,docChanges:()=>[],metadata:{fromCache:false,hasPendingWrites:false}};L.forEach(l=>l.next(q))}catch(e){L.forEach(l=>l.err&&l.err(e))}}
 // 管理頁：每 15 秒問一次「最後變更時間」，填表端有存檔、送出、刪除、新增住民時才重新載入；分頁在背景時暫停
 let ver=null;
 async function poll(force){if(!SITE.admin||document.visibilityState!=="visible")return;try{const v=await call("getVersion");if(force||(ver!==null&&v!==ver)){await refreshRoster();await fireAllCols()}ver=v}catch(e){}}
 // 管理員的三種資料一次讀回來再分別通知
 async function fireAllCols(){const ks=Object.keys(colL).filter(k=>colL[k]&&colL[k].length);if(ks.length>1){try{const o=await call("listAll");SITE.log=o.log||SITE.log;delete o.log;Object.assign(primeC,o)}catch(e){}}ks.forEach(fireCol)}
 setInterval(()=>poll(false),15000);
 document.addEventListener("visibilitychange",()=>{if(document.visibilityState==="visible")poll(false)});
 document.addEventListener("click",e=>{const t=e.target.closest&&e.target.closest("[data-tab]");if(t&&t.dataset.tab==="accounts")SITE.accounts=null;if(t&&t.dataset.tab==="perm"){SITE.rolePerm=null;pdraft=null}if(t&&/^(admin|daily)$/.test(t.dataset.tab)){fireAllCols();refreshRoster()}},true);
 async function refreshRoster(){try{SITE.roster=await call("getRosterPublic",passVal())}catch(e){}}
 const db={
  doc:path=>({path,id:path.split("/").pop(),
   get:async()=>{const rp=real(path);if(!rp)return snapOf(CUR,null);const j=await call("getDoc",rp,token());return snapOf(path.split("/")[1],seen(rp,j))},
   set:async data=>{const rp=real(path);if(!rp)throw{code:"invalid_argument",message:"no_resident"};const json=JSON.stringify(data);
    const base=vers[rp],bj=bases[rp];
    try{await put(rp,json,token(),whoName(),base,bj)}catch(e){if(!isNet(e))throw e;const ob=outbox();ob[rp]=ob[rp]?{...ob[rp],json,t:Date.now()}:{json,token:token(),who:whoName(),base,bj,t:Date.now()};store.set("rs_outbox",ob);offBar();return}
    fireDoc(path);fireCol(path.split("/")[0])},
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
#rsLogin{position:fixed;inset:0;z-index:95;background:var(--bg);overflow:auto;padding:24px max(5vw,16px) 48px}#rsLogin .in{margin:0 auto}#rsLogin h2{font-size:26px;margin:0 0 4px;color:var(--accent)}#rsAcct table td,#rsAcct table th{white-space:nowrap}
#acEdit{position:fixed;inset:0;z-index:60;background:var(--bg);overflow:auto;padding:24px max(5vw,16px) 48px}#acEdit .in{max-width:560px;margin:0 auto}#acEdit h2{font-size:26px;margin:0 0 4px;color:var(--accent)}#acF{display:grid;gap:16px;margin-top:16px}#acF .row{display:flex;gap:8px;flex-wrap:wrap}
.ac-head{display:flex;gap:16px;flex-wrap:wrap;align-items:flex-end;justify-content:space-between}.ac-head h2{margin:0 0 4px;font-size:24px;color:var(--accent)}.ac-head p{margin:0;max-width:640px}
.ac-stats{display:flex;gap:8px}.ac-stats div{background:var(--surface);border:1px solid var(--line);border-radius:var(--r2);padding:8px 16px;text-align:center;min-width:76px}.ac-stats b{display:block;font-size:24px;color:var(--accent);font-variant-numeric:tabular-nums}.ac-stats span{font-size:14px;color:var(--mute)}
.ac-help{margin:16px 0;background:var(--surface);border:1px solid var(--line);border-radius:var(--r2);padding:12px 16px}.ac-help summary{cursor:pointer;font-weight:700;min-height:32px}.ac-rules{display:grid;gap:12px;margin-top:8px}.ac-rules>div{display:flex;gap:12px;align-items:flex-start}.ac-rules p{margin:0}
.ac-tools{display:flex;gap:8px;flex-wrap:wrap}.ac-tools input{flex:1 1 240px}.ac-chips{display:flex;flex-wrap:wrap;gap:8px;margin:12px 0}.ac-chips .chip[aria-pressed=true]{background:var(--accent);color:var(--onaccent);border-color:var(--accent);font-weight:700}
.ac-grid{display:grid;gap:8px;grid-template-columns:repeat(auto-fill,minmax(min(100%,250px),1fr))}.ac-card{display:flex;flex-direction:column;gap:4px;text-align:left;font:inherit;color:var(--ink);background:var(--surface);border:1px solid var(--line);border-radius:var(--r2);padding:12px 16px;cursor:pointer;min-height:96px}.ac-card:hover{border-color:var(--accent)}.ac-card.off{opacity:.55}.ac-top{display:flex;gap:8px;align-items:center;justify-content:space-between}.ac-top b{font-size:19px}.ac-sub{font-size:15px;color:var(--mute)}.ac-sub.st-ok{color:var(--ink)}
.ac-role{display:inline-block;flex:none;font-size:14px;font-weight:700;border-radius:999px;padding:2px 10px;white-space:nowrap;border:1px solid}.r-admin{color:var(--accent);border-color:var(--accent)}.r-nurse{color:var(--accent2);border-color:var(--accent2)}.r-social{color:var(--ink);border-color:var(--ink)}.r-none{color:var(--mute);border-color:var(--line)}
.ac-pick{border:0;padding:0;margin:0;display:flex;flex-wrap:wrap;gap:8px}.ac-pick legend{margin-bottom:8px}.ac-pick label{display:flex;gap:8px;align-items:center;border:1px solid var(--line);border-radius:var(--r2);padding:8px 14px;min-height:48px;cursor:pointer;background:var(--surface)}.ac-pick input{width:20px;height:20px;min-height:0}.ac-pick label:has(input:disabled){opacity:.5}
.ac-on{display:flex;gap:10px;align-items:center;min-height:48px}.ac-on input{width:22px;height:22px;min-height:0}
.pm-roles{display:grid;gap:8px;margin:16px 0;grid-template-columns:repeat(auto-fit,minmax(min(100%,300px),1fr))}.pm-roles>div{display:flex;gap:12px;align-items:flex-start;background:var(--surface);border:1px solid var(--line);border-radius:var(--r2);padding:12px 16px}.pm-roles p{margin:0}
.pm-wrap{background:var(--surface);border:1px solid var(--line);border-radius:var(--r2)}.pm{width:100%;border-collapse:collapse}.pm th,.pm td{padding:6px 12px;vertical-align:middle;border-bottom:1px solid var(--line);text-align:center}.pm thead th{position:sticky;top:0;background:var(--surface);z-index:1}.pm .pm-l,.pm thead th:first-child{text-align:left}.pm-g th{text-align:left;color:var(--accent);font-size:16px;padding-top:16px;background:var(--bg)}
.pm-c{display:inline-flex;align-items:center;justify-content:center;width:48px;height:44px;cursor:pointer}.pm-c input{width:24px;height:24px;min-height:0;accent-color:var(--accent)}.pm-fix{color:var(--mute);font-size:18px}
.pm-bar{position:sticky;bottom:0;display:flex;gap:8px;flex-wrap:wrap;align-items:center;padding:12px 0;background:var(--bg);margin-top:8px}
#rsPick{position:fixed;inset:0;z-index:50;background:var(--bg);overflow:auto;padding:24px max(5vw,16px) 48px}#rsPick .in{max-width:900px;margin:0 auto}#rsPick h2{font-size:26px;margin:0 0 4px}
#rsRooms,#rsSt{display:flex;flex-wrap:wrap;gap:8px;margin-top:12px}#rsSt .chip[aria-pressed=true],#rsRooms .chip[aria-pressed=true]{background:var(--accent);color:var(--onaccent);border-color:var(--accent);font-weight:700}
#rsList{display:grid;gap:16px;margin-top:12px}.rs-room h3{display:flex;gap:12px;align-items:baseline;margin:8px 0 8px;font-size:20px;color:var(--accent)}.rs-g{display:grid;gap:8px;grid-template-columns:repeat(auto-fill,minmax(min(100%,220px),1fr))}.rs-g button{display:flex;gap:12px;align-items:center;text-align:left;font:inherit;font-size:19px;color:var(--ink);background:var(--surface);border:1px solid var(--line);border-radius:var(--r2);padding:0 16px;cursor:pointer;height:64px;overflow:hidden}.rs-g .nm{flex:1 1 auto;min-width:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.rs-g button:hover{border-color:var(--accent)}#rsList .bed{min-width:2em;color:var(--mute);font-variant-numeric:tabular-nums}
.rs-err{color:var(--coral);font-size:17px;margin-top:8px}
.rsTable td,.rsTable th{white-space:nowrap}
#rsAddOpen{margin-top:16px;width:100%;min-height:52px}#rsAdd{margin-top:16px;padding:16px}#rsAdd h3{margin:0 0 12px;font-size:19px}#rsAdd .g{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,200px),1fr));gap:12px 16px}#rsAdd .row{display:flex;gap:8px;flex-wrap:wrap;margin-top:16px}#rsBasic{position:fixed;inset:0;z-index:55;background:var(--bg);overflow:auto;padding:24px max(5vw,16px) 48px}#rsBasic .in{max-width:720px;margin:0 auto}#rsBasic h2{font-size:26px;margin:0 0 4px;color:var(--accent)}#rsBasic .g{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,260px),1fr));gap:12px 16px;margin-top:16px}#rsBasic .row{display:flex;gap:8px;flex-wrap:wrap;margin-top:24px}
.rs-st{margin-left:auto;flex:none;text-align:right;line-height:1.25;font-size:15px;color:var(--mute);white-space:nowrap}.rs-st small{display:block;font-size:13px}.rs-st.st-submitted{color:var(--accent)}.rs-st.st-draft{color:var(--accent2)}
.st-none::before,.st-draft::before,.st-submitted::before{content:"";display:inline-block;width:10px;height:10px;border-radius:50%;margin-right:6px;vertical-align:middle}.st-none::before{border:2px solid var(--mute)}.st-draft::before{background:var(--sun)}.st-submitted::before{background:var(--accent)}
#rsWho{margin:0 0 16px}.rs-staff{display:flex;flex-wrap:wrap;gap:6px;margin-top:8px}
#rsOff{position:fixed;left:50%;bottom:16px;transform:translateX(-50%);z-index:90;background:var(--ink);color:var(--bg);padding:10px 16px;border-radius:var(--r2);font-size:17px;box-shadow:0 6px 20px rgb(0 0 0 / .25);max-width:calc(100vw - 32px)}
.rs-tag{font-size:14px;color:var(--accent);border:1px solid var(--accent);border-radius:4px;padding:1px 6px;margin-left:8px;white-space:nowrap}`;
 document.head.appendChild(css);
 function bar(){
  let el=document.getElementById("rsBar");
  if(!el){el=document.createElement("div");el.id="rsBar";const app=document.getElementById("app");app.parentNode.insertBefore(el,app)}
  const r=SITE.resident;
  if(SITE.noAccess){el.innerHTML=`<div class="alert" style="flex:1 1 100%;margin:0">這個 Google 帳號${SITE.email?"（"+esc(SITE.email)+"）":""}沒有管理權限。請網站擁有者把資料試算表「共用」給這個帳號（編輯者），再重新開啟。</div>`;return}
  el.innerHTML=r?`<div class="grow"><span class="note">目前填寫的住民</span><br><b>${esc(r.bedNo?r.bedNo+"　":"")}${esc(r.name)}</b></div>${missing().length?`<button class="btn ghost" id="rsFix" type="button">補齊基本資料（缺 ${missing().length} 項）</button>`:""}<button class="btn ghost" id="rsSwitch" type="button">切換住民</button>`
   :`<div class="grow"><span class="note">${SITE.admin?"要自己填表時，請先選擇住民。":"請先選擇住民。"}</span></div><button class="btn" id="rsSwitch" type="button">選擇住民</button>`;
  const me=sess();if(me)el.insertAdjacentHTML("beforeend",`<span class="note">${esc(me.name)}（${esc(me.title)}）</span><button class="btn ghost" id="rsOut" type="button">登出</button>`);
  const lo=el.querySelector("#rsOut");if(lo)lo.onclick=logout;
  el.querySelector("#rsSwitch").onclick=()=>picker(true);
  const fx=el.querySelector("#rsFix");if(fx)fx.onclick=()=>basicForm();
 }
 // ---------- 補齊住民基本資料：缺的欄位第一次填表時請填表人補上，寫回試算表，之後的表單就會預填 ----------
 const BF=[
  {k:"gender",l:"性別",o:["女","男"],ros:1},{k:"birth",l:"出生日期",t:"date",ros:1},
  {k:"religion",l:"宗教",ros:1,h:"沒有請填「無」"},{k:"language",l:"主要語言",ros:1,h:"例：台語、國語"},
  {k:"身高",l:"身高（公分）",t:"number"},{k:"CMS",l:"CMS 等級",t:"number"},
  {k:"失智程度",l:"失智程度",a:["SPMSQ結果"],o:["無","輕度","中度","重度","未鑑定"]},
  {k:"溝通方式",l:"溝通方式",o:["正常","重聽","失聰","無法言語"]},
  {k:"個人疾病史",l:"疾病史",h:"例：高血壓、糖尿病；沒有請填「無」"},
  {k:"過敏資料",l:"過敏史／藥物反應",h:"例：藥物：Penicillin；沒有請填「無」"},
  {k:"飲食習慣",l:"飲食習慣",h:"例：葷食、素食、不吃牛"},
  {k:"主要照顧服務決定者",a:["主要照顧服務決定者姓名","主要照顧者","主要照顧者姓名","簽約人","簽約人姓名"],l:"主要聯絡人姓名"},
  {k:"決定者關係",a:["主要照顧服務決定者關係","簽約人關係"],l:"與住民的關係",h:"例：兒子、女兒、配偶"},
  {k:"主要照顧者電話",a:["聯絡電話","行動電話","簽約人電話"],l:"聯絡電話",t:"tel"},
  {k:"家庭狀況",l:"家庭狀況與支持系統",h:"主要決策家屬、居住地、探訪情形"}];
 const bval=f=>{const r=SITE.resident||{},b=r.basic||{};if(f.ros)return String(r[f.k]||"").trim();for(const k of[f.k,...(f.a||[])])if(String(b[k]||"").trim())return b[k];return""};
 const FAM=/家屬|家庭|照顧者|決定者|簽約人|聯絡|電話/;
 const missing=()=>SITE.resident?BF.filter(f=>!bval(f)&&(SITE.perm?.family!==false||!FAM.test(f.k))):[];
 function basicForm(){
  const miss=missing();if(!miss.length)return;
  document.getElementById("rsBasic")?.remove();
  const el=document.createElement("div");el.id="rsBasic";const r=SITE.resident;
  el.innerHTML=`<div class="in"><h2>補齊住民基本資料</h2><p style="margin:0">${esc(r.bedNo?r.bedNo+"　":"")}<b>${esc(r.name)}</b> 的基本資料還缺 ${miss.length} 項。第一次幫這位住民填表時請先補上，之後所有表單都會自動帶入，不用再填。</p>
   <p class="note">不確定的可以先空著，按「先略過」直接填表；之後在上方「補齊基本資料」可以再補。</p>
   <form id="rsBasicF" novalidate><div class="g">${miss.map(f=>`<label class="f"><span class="lab">${esc(f.l)}${f.h?` <span class="hint">${esc(f.h)}</span>`:""}</span>${f.o?`<select name="${esc(f.k)}"><option value=""></option>${f.o.map(o=>`<option>${esc(o)}</option>`).join("")}</select>`:`<input name="${esc(f.k)}" type="${f.t||"text"}" ${f.t==="number"?'inputmode="decimal"':""} maxlength="200" autocomplete="off">`}</label>`).join("")}</div>
   <div class="rs-err" id="rsBasicErr"></div>
   <div class="row"><button class="btn" type="submit">儲存並開始填表</button><button class="btn ghost" type="button" id="rsBasicSkip">先略過</button></div></form></div>`;
  document.body.appendChild(el);window.scrollTo(0,0);
  const f=el.querySelector("#rsBasicF"),err=el.querySelector("#rsBasicErr");
  const close=()=>{store.set("rs_basic_seen_"+r.rid,1);el.remove();bar()};
  el.querySelector("#rsBasicSkip").onclick=close;
  f.onsubmit=async ev=>{ev.preventDefault();const o={};miss.forEach(x=>{const v=f.elements[x.k].value.trim();if(v)o[x.k]=v});
   if(!Object.keys(o).length){close();return}
   const b=f.querySelector("[type=submit]");b.disabled=true;b.textContent="儲存中…";err.textContent="";
   try{SITE.resident=await call("saveBasic",token(),o);close()}catch(e){err.textContent="儲存失敗，請稍後再試。";b.disabled=false;b.textContent="儲存並開始填表"}};
 }
 // 瀏覽器／平板返回鍵：選住民畫面開著就先關掉（還沒選住民的填表人除外）
 SITE.onNav=()=>{const el=document.getElementById("rsPick");if(!el)return false;if(!SITE.resident&&!SITE.admin){window.__NAV?.push("pick");return true}el.remove();return false};
 let pickDone=null;
 function askLogin(){return new Promise(done=>{document.getElementById("rsLogin")?.remove();const el=document.createElement("div");el.id="rsLogin";el.className="rsFull";
  el.innerHTML=`<div class="in" style="max-width:480px"><h2>請登入</h2><p class="note">帳號密碼請向管理員索取。登入後這台裝置 12 小時內不用再輸入；共用平板用完請按右上角「登出」。</p>
   <form id="rsLoginF"><label class="f"><span class="lab">帳號</span><input id="rsLoginId" autocomplete="username" autocapitalize="off" spellcheck="false" value="${esc(store.get("rs_lastid")||"")}" style="font-size:22px"></label>
   <label class="f" style="margin-top:12px"><span class="lab">密碼</span><input id="rsLoginPw" type="password" autocomplete="current-password" style="font-size:22px"></label>
   <div class="rs-err" id="rsLoginErr"></div><p><button class="btn" type="submit" style="width:100%;min-height:52px">登入</button></p></form></div>`;
  document.body.appendChild(el);const id=el.querySelector("#rsLoginId"),pw=el.querySelector("#rsLoginPw"),er=el.querySelector("#rsLoginErr");(id.value?pw:id).focus();
  el.querySelector("#rsLoginF").onsubmit=async ev=>{ev.preventDefault();if(!id.value.trim()||!pw.value)return;const b=ev.target.querySelector("[type=submit]");b.disabled=true;b.textContent="登入中…";er.textContent="";
   try{let x=await raw("login",id.value.trim(),pw.value);if(x.must)x=await mustChange(el,x,pw.value);store.set("rs_sess",x);store.set("rs_lastid",id.value.trim());el.remove();done(x)}
   catch(e){er.textContent=/locked/.test(e.message)?"密碼錯太多次，請 10 分鐘後再試。":/no_role/.test(e.message)?"這個帳號沒有設定職位，請管理員到帳號管理設定。":/bad_login/.test(e.message)?"帳號或密碼不正確。":"無法登入，請檢查網路後再試。";pw.select();b.disabled=false;b.textContent="登入"}}})}
 // 第一次登入（密碼是管理員設的或在試算表打的）：一定要換成自己的新密碼
 function mustChange(el,x,oldPw){return new Promise(done=>{
  el.innerHTML=`<div class="in" style="max-width:480px"><h2>請設定自己的新密碼</h2><p class="note">這是第一次登入，原本的密碼是別人設的，請換成只有你知道的密碼（至少 8 個字）。</p>
   <form id="rsPwF"><label class="f"><span class="lab">新密碼</span><input id="rsPw1" type="password" autocomplete="new-password" style="font-size:22px"></label>
   <label class="f" style="margin-top:12px"><span class="lab">再輸入一次</span><input id="rsPw2" type="password" autocomplete="new-password" style="font-size:22px"></label>
   <div class="rs-err" id="rsPwErr"></div><p><button class="btn" type="submit" style="width:100%;min-height:52px">設定並登入</button></p></form></div>`;
  const p1=el.querySelector("#rsPw1"),p2=el.querySelector("#rsPw2"),er=el.querySelector("#rsPwErr");p1.focus();
  el.querySelector("#rsPwF").onsubmit=async ev=>{ev.preventDefault();er.textContent="";
   if(p1.value.length<8){er.textContent="新密碼至少要 8 個字。";return}if(p1.value!==p2.value){er.textContent="兩次輸入的密碼不一樣。";return}if(p1.value===oldPw){er.textContent="新密碼不能和原本的一樣。";return}
   const b=ev.target.querySelector("[type=submit]");b.disabled=true;b.textContent="設定中…";
   try{done(await raw("changePw",x.token,oldPw,p1.value))}catch(e){er.textContent="設定失敗，請檢查網路後再試。";b.disabled=false;b.textContent="設定並登入"}}})}
 const logout=async()=>{await flushOut().catch(()=>{});const n=Object.keys(outbox()).length;
  if(n&&!confirm(`還有 ${n} 份資料沒上傳（可能是沒有網路）。現在登出，這些資料會從這台平板刪除，確定要登出嗎？`))return;
  store.set("rs_outbox",null);store.set("rs_sess",null);store.set("rs_cred",null);store.set("rs_boot",null);location.reload()};
 // 床號「1F-5番茄-A」→ 房間「番茄」（1F），床位「A」；沒有房間的歸到「其他」
 function roomOf(bed){const p=String(bed||"").split("-").map(x=>x.trim()).filter(Boolean);
  if(p.length<2)return{key:"_none",label:"未分房",floor:"",sort:"zzzz",bed:b=>b};
  const roomRaw=p.length>=3?p[p.length-2]:p[0],floor=p.length>=3?p.slice(0,-2).join("-"):"";
  const label=roomRaw.replace(/^\d+/,"")||roomRaw;
  return{key:floor+"|"+roomRaw,label,floor,sort:floor+"|"+roomRaw.padStart(8,"0"),bed:b=>String(b||"").split("-").pop()}}
 // 住民格子固定大小：名字太長就把字縮小，不撐大格子
 const fitNames=root=>{root.querySelectorAll(".rs-g .nm").forEach(n=>{n.style.fontSize="";let z=parseFloat(getComputedStyle(n).fontSize);while(n.scrollWidth>n.clientWidth&&z>12){z-=1;n.style.fontSize=z+"px"}})};
 addEventListener("resize",()=>{const l=document.getElementById("rsList");if(l)fitNames(l)});
 function picker(canClose){
  const old=document.getElementById("rsPick");if(old)old.remove();
  const el=document.createElement("div");el.id="rsPick";
  el.innerHTML=`<div class="in"><h2>請選擇住民</h2><p class="note">選好後，這台裝置會記住，下次打開直接進入。</p>
   ${SITE.admin||sess()?"":`<div id="rsWho"><label class="f"><span class="lab">填表人（你的名字）</span><input id="rsWhoIn" value="${esc(whoName())}" placeholder="點選或輸入你的名字" autocomplete="off"></label><div class="rs-staff" id="rsWhoList"></div></div>`}
   <input id="rsQ" type="search" placeholder="搜尋姓名或床號" aria-label="搜尋住民">
   <div id="rsRooms" role="group" aria-label="依房間篩選"></div><div id="rsSt" role="group" aria-label="依填寫狀態篩選"></div><div id="rsList"></div><div id="rsErrBox"></div>
   <button class="btn ghost" id="rsAddOpen" type="button">＋ 名冊上沒有？新增住民</button><div id="rsAddBox"></div>${canClose&&(SITE.resident||SITE.admin)?`<p><button class="btn ghost" id="rsClose" type="button">${SITE.resident?"取消，回到 "+esc(SITE.resident.name):"返回"}</button></p>`:""}</div>`;
  document.body.appendChild(el);window.scrollTo(0,0);
  if(canClose)window.__NAV?.push("pick");
  const list=el.querySelector("#rsList"),q=el.querySelector("#rsQ");
  const rooms=el.querySelector("#rsRooms"),stEl=el.querySelector("#rsSt");let room=store.get("rs_room")||"",stf="";
  const ST={none:"還沒填",draft:"草稿中",submitted:"已送出"},stOf=r=>(SITE.status||{})[r.rid]||"none";
  if(!SITE.status||canClose)call("getStatus",passVal()).then(x=>{SITE.status=x.plans||{};SITE.week=x.weekly||{};draw()}).catch(()=>{});
  const groups=()=>{const m=new Map();for(const r of SITE.roster){const g=roomOf(r.bedNo);if(!m.has(g.key))m.set(g.key,{...g,list:[]});m.get(g.key).list.push(r)}
   return[...m.values()].sort((a,b)=>a.sort.localeCompare(b.sort,"zh-Hant",{numeric:true}))};
  const draw=()=>{const t=q.value.trim(),gs=groups();if(room&&!gs.some(g=>g.key===room))room="";
   rooms.innerHTML=gs.length>1?[`<button type="button" class="chip" data-room="" aria-pressed="${!room}">全部 ${SITE.roster.length}</button>`,...gs.map(g=>`<button type="button" class="chip" data-room="${esc(g.key)}" aria-pressed="${room===g.key}">${esc(g.label)} ${g.list.length}</button>`)].join(""):"";
   stEl.innerHTML=SITE.status?["none","draft","submitted"].map(k=>`<button type="button" class="chip st-${k}" data-st="${k}" aria-pressed="${stf===k}">${ST[k]} ${SITE.roster.filter(r=>stOf(r)===k).length}</button>`).join(""):"";
   const show=gs.map(g=>({...g,list:g.list.filter(r=>(!t||(r.name+r.bedNo).includes(t))&&(t||!room||room===g.key)&&(!stf||stOf(r)===stf))})).filter(g=>g.list.length);
   list.innerHTML=show.length?show.map(g=>`<section class="rs-room">${gs.length>1?`<h3>${esc(g.label)}${g.floor?`<span class="note">${esc(g.floor)}</span>`:""}<span class="note">${g.list.length} 位</span></h3>`:""}<div class="rs-g">${g.list.map(r=>`<button type="button" data-rid="${esc(r.rid)}"><span class="bed">${esc(gs.length>1&&g.bed(r.bedNo)||r.bedNo||"—")}</span><span class="nm">${esc(r.name)}</span>${SITE.status?`<span class="rs-st st-${stOf(r)}">${ST[stOf(r)]}${SITE.week&&SITE.week[r.rid]?"<small>表A 本週已填</small>":""}</span>`:""}</button>`).join("")}</div></section>`).join("")
    :`<div class="empty"><b>${SITE.roster.length?"找不到符合的住民":"名冊上還沒有住民"}</b>可以按下面的「新增住民」先建立，${SITE.admin?"或到「住民名冊」上傳 Excel。":"或請管理員上傳住民名冊。"}</div>`;fitNames(list)};
  draw();q.oninput=draw;
  const wi=el.querySelector("#rsWhoIn"),wl=el.querySelector("#rsWhoList");
  if(wi){const wdraw=()=>{const t=wi.value.trim();const l=(SITE.staff||[]).filter(p=>!t||p.name.includes(t)||p.role.includes(t)).slice(0,12);wl.innerHTML=t&&l.some(p=>p.name===t)?"":l.map(p=>`<button type="button" class="chip" data-who="${esc(p.name)}">${esc(p.name)} <span class="note">${esc(p.role)}</span></button>`).join("")};
   wdraw();wi.oninput=()=>{store.set("rs_who",wi.value.trim());wdraw()};wl.onclick=e=>{const b=e.target.closest("[data-who]");if(!b)return;wi.value=b.dataset.who;store.set("rs_who",wi.value);wdraw()}}
  stEl.onclick=e=>{const b=e.target.closest("[data-st]");if(!b)return;stf=stf===b.dataset.st?"":b.dataset.st;draw()};
  rooms.onclick=e=>{const b=e.target.closest("[data-room]");if(!b)return;room=b.dataset.room;store.set("rs_room",room);draw()};
  if(el.querySelector("#rsClose"))el.querySelector("#rsClose").onclick=()=>{try{history.back()}catch(e){}setTimeout(()=>el.remove(),300)};
  list.onclick=e=>{const b=e.target.closest("[data-rid]");if(!b)return;const r=SITE.roster.find(x=>x.rid===b.dataset.rid);if(!r)return;
   if(wi&&!wi.value.trim()){wi.focus();el.querySelector("#rsErrBox").innerHTML='<div class="rs-err">請先填寫你的名字（填表人），再選住民。</div>';window.scrollTo(0,0);return}
   choose(r.rid,el.querySelector("#rsErrBox"))};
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
</div>
   <div class="rs-err" id="rsAddErr"></div>
   <div class="row"><button class="btn" type="submit">建立並開始填表</button><button class="btn ghost" type="button" id="rsAddCancel">取消</button></div></form>`;
  const f=box.querySelector("#rsAdd"),err=box.querySelector("#rsAddErr");
  (f.name.value?f.bedNo:f.name).focus();
  box.querySelector("#rsAddCancel").onclick=()=>{box.innerHTML="";el.querySelector("#rsAddOpen").hidden=false};
  f.onsubmit=async ev=>{ev.preventDefault();const o={};for(const k of["name","bedNo","residentNo","gender","birth","religion","language"])o[k]=f[k].value.trim();
   if(!o.name){err.textContent="請填寫姓名。";f.name.focus();return}
   const b=f.querySelector('[type=submit]');b.disabled=true;b.textContent="建立中…";err.textContent="";
   try{const r=await call("addResident",o,passVal());SITE.roster.push(r);await choose(r.rid,err)}
   catch(e){err.textContent=/exists/.test(e.message)?"名冊上已經有這位住民（同姓名＋床號，或同住民編號），請直接從上面的名單選。":/too_many/.test(e.message)?"這一小時新增的住民太多了，請稍後再試或請管理員上傳名冊。":"建立失敗，請重新整理後再試。";b.disabled=false;b.textContent="建立並開始填表"}};
 }
 SITE.choose=(rid,done)=>{pickDone=done;return choose(rid)};
 async function choose(rid,errEl){
  try{const o=await call("openAll",rid+"~"+passVal());const info=o.resident;primeOpen(o);cred={rid};SITE.resident=info;store.set("rs_cred",cred);
   const wasOpen=document.getElementById("rsPick");wasOpen?.remove();bar();if(wasOpen&&!pickDone&&window.__NAV)window.__NAV.replace(window.__NAV.cur||"mine");
   Object.keys(docL).forEach(fireDoc);
   if(pickDone){pickDone();pickDone=null}else document.querySelector('[data-tab="mine"]')?.click();
   if(!store.get("rs_basic_seen_"+rid))basicForm();
  }catch(e){if(errEl)errEl.innerHTML=`<div class="rs-err">無法開啟這位住民，請重新整理後再試。</div>`}
 }
 // ---------- 管理員：住民名冊 ----------
 const MAP={name:["姓名","住民姓名","名字","個案姓名"],bedNo:["床號","床位"],residentNo:["住民編號","編號","入家編號"],gender:["性別"],birth:["出生日期","生日","出生年月日"],religion:["宗教","宗教信仰"],language:["主要語言","語言"]};
 const fmtDate=v=>{const p2=n=>String(n).padStart(2,"0");if(v instanceof Date&&!isNaN(v))return`${v.getFullYear()}-${p2(v.getMonth()+1)}-${p2(v.getDate())}`;if(typeof v==="number"&&v>1000&&v<80000&&window.XLSX){const d=XLSX.SSF.parse_date_code(v);if(d)return`${d.y}-${p2(d.m)}-${p2(d.d)}`}const s=String(v??"").trim().split("/").join("-");const m=s.match(/^(\d{2,4})\s*[年.-]\s*(\d{1,2})\s*[月.-]\s*(\d{1,2})/);if(!m)return s;let y=+m[1];if(y<1000)y+=1911;return`${y}-${p2(m[2])}-${p2(m[3])}`};
 const norm=h=>String(h??"").replace(/\s+/g,"");
 // 讀成二維陣列：一般 Excel／CSV 用 SheetJS；凱琳等系統匯出的「.xls」其實是網頁表格，用瀏覽器直接解析（只取最外層表格，內嵌小表格的文字併入同一格）
 async function readAoa(file){const buf=await file.arrayBuffer();const head=new TextDecoder().decode(buf.slice(0,4096)).replace(/^\uFEFF/,"").trim();
  if(head[0]==="<"){const d=new DOMParser().parseFromString(new TextDecoder().decode(buf),"text/html");const t=[...d.querySelectorAll("table")].find(t=>!t.parentElement.closest("table"));if(!t)throw new Error("no table");return[...t.rows].map(r=>[...r.cells].map(c=>c.textContent.replace(/\s+/g," ").trim()))}
  const wb=XLSX.read(buf,{cellDates:true});return XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,defval:"",raw:true})}
 // 凱琳匯出檔裡、表單用得到的欄位：一起存進「住民基本資料」工作表，填表時預填（身分證、地址、費用等不存）
 const BASIC_COLS=["個案姓名","入家編號","AREA_NAME","ROOM_NAME","BED_NAME","住民類別","服務類型","性別","出生日期","年齡","教育程度","宗教信仰","語言","婚姻狀況","飲食習慣","特殊習慣","身份別","健保身分","經濟狀況","身障類別","等級","失智程度","失能程度","CMS","家族史","個人疾病史","手術史","身高","體重","家庭狀況","過敏資料","溝通方式","入住方式","服藥方式","入住原因","兒子數","女兒數","吸菸","檳榔","飲酒","緊急醫療院所","籍貫","目前管路","洗腎","DNR","DNR說明","入住前職業","專長/興趣","主要照顧者姓名","主要照顧者電話","主要照顧服務決定者姓名","主要照顧服務決定者關係","聯絡家屬","聯絡電話","行動電話","簽約人姓名","簽約人關係","主護","負責社工","主責輔導員","備註"];
 function parseRoster(aoa){const hi=aoa.slice(0,20).findIndex(r=>r.some(h=>MAP.name.includes(norm(h))));if(hi<0)return null;
  const H=aoa[hi].map(norm),col=k=>H.findIndex(h=>MAP[k].includes(h)),at=(r,name)=>{const i=H.indexOf(name);return i<0?"":String(r[i]??"").trim()};
  const kaili=H.includes("BED_NAME")&&H.includes("個案姓名");let skipped=0;
  const rows=aoa.slice(hi+1).map(r=>{const o={};for(const k in MAP){const i=col(k);o[k]=i<0?"":(k==="birth"?fmtDate(r[i]):String(r[i]??"").trim())}
   if(!o.bedNo&&H.includes("BED_NAME"))o.bedNo=[at(r,"AREA_NAME"),at(r,"ROOM_NAME"),at(r,"BED_NAME")].filter(Boolean).join("-");
   if(kaili)o.source="凱琳匯入";if(o.name&&(at(r,"結案日期")||/結案|退住|死亡|出院/.test(at(r,"目前動態")))){skipped++;o.name=""}return o}).filter(o=>o.name);
  let basic=null;if(kaili){const cols=BASIC_COLS.map(c=>H.indexOf(norm(c))).filter(i=>i>=0),names=new Set(rows.map(o=>o.name)),ni=H.indexOf("個案姓名");
   basic={head:cols.map(i=>aoa[hi][i]),rows:aoa.slice(hi+1).filter(r=>names.has(String(r[ni]??"").trim())&&!at(r,"結案日期")).map(r=>cols.map(i=>{const h=H[i],v=String(r[i]??"").trim();return/日期/.test(h)?fmtDate(v):v}))}}
  return{rows,kaili,skipped,basic}}
 let staged=null,stagedBasic=null,full=null,rmsg="",keep=true;
 const added=()=>full.filter(x=>/^填表端新增/.test(x.source||"")&&!staged.some(o=>(o.residentNo&&o.residentNo===x.residentNo)||(o.name===x.name&&o.bedNo===x.bedNo)));
 SITE.renderRoster=async app=>{
  if(!full){app.innerHTML='<p class="note">讀取名冊中…</p>';try{full=await call("getRoster")}catch(e){app.innerHTML='<div class="alert">讀取名冊失敗，請用管理網址開啟。</div>';return}}
  const rows=staged||full;
  app.innerHTML=`<div class="bar"><div class="grow"><p style="margin:0">${staged?`<b>預覽：共 ${staged.length} 位住民，尚未儲存。</b>`:`目前名冊共 <b>${full.length}</b> 位住民。填表的人會從這份名單選名字。`}</p>
   <p class="note" style="margin:4px 0 0">Excel 第一列放欄位名稱：姓名（必填）、床號、住民編號、性別、出生日期、宗教、主要語言。也可以直接上傳凱琳系統匯出的住民資料（.xls），會自動對應欄位。上傳會整份取代名冊，已填的表單依住民編號或姓名＋床號接回。</p></div></div>
   <div class="bar">${staged?'<button class="btn" id="rsSave" type="button">儲存這份名冊</button><button class="btn ghost" id="rsCancel" type="button">取消</button>':'<label class="btn" for="rsFile" style="display:inline-flex;align-items:center">上傳住民 Excel</label><input id="rsFile" type="file" accept=".xlsx,.xls,.csv" hidden><button class="btn ghost" id="rsTpl" type="button">下載空白範本</button>'}</div>
   ${staged&&added().length?`<div class="alert"><label style="display:flex;gap:8px;align-items:center;min-height:44px"><input type="checkbox" id="rsKeep" ${keep?"checked":""} style="width:22px;height:22px;min-height:0">保留填表端新增、但這份 Excel 裡沒有的 ${added().length} 位住民（${added().map(r=>esc(r.name)).join("、")}）</label><span class="note">取消勾選，儲存後他們會從名單移除（已填的表單仍留在試算表）。</span></div>`:""}
   ${rmsg?`<p class="note">${esc(rmsg)}</p>`:""}
   ${rows.length?`<div class="scroll"><table class="rsTable"><thead><tr><th>床號</th><th>姓名</th><th>住民編號</th><th>性別</th><th>出生日期</th><th>宗教</th><th>主要語言</th><th>來源</th></tr></thead><tbody>${[...rows].sort((a,b)=>roomOf(a.bedNo).sort.localeCompare(roomOf(b.bedNo).sort,"zh-Hant",{numeric:true})||String(a.bedNo).localeCompare(String(b.bedNo))).map((r,i,arr)=>(i===0||roomOf(arr[i-1].bedNo).key!==roomOf(r.bedNo).key?`<tr style="cursor:default"><th colspan="8" style="text-align:left;color:var(--accent);font-size:17px;padding-top:16px">${esc(roomOf(r.bedNo).label)} <span class="note">${esc(roomOf(r.bedNo).floor)}</span></th></tr>`:"")+`<tr style="cursor:default"><td>${esc(r.bedNo)}</td><td><b>${esc(r.name)}</b></td><td>${esc(r.residentNo)}</td><td>${esc(r.gender)}</td><td>${esc(r.birth)}</td><td>${esc(r.religion)}</td><td>${esc(r.language)}</td><td>${r.source?`<span class="rs-tag" style="margin:0">${esc(r.source)}</span>`:'<span class="note">Excel</span>'}</td></tr>`).join("")}</tbody></table></div>`:'<div class="empty"><b>還沒有住民名冊</b>按「上傳住民 Excel」開始。可先下載空白範本照格式填寫。</div>'}`;
  const f=app.querySelector("#rsFile");
  if(f)f.onchange=async()=>{const file=f.files[0];if(!file)return;try{const p=parseRoster(await readAoa(file));staged=p&&p.rows.length?p.rows:null;stagedBasic=staged&&p.basic||null;
   rmsg=!p?"檔案裡找不到「姓名」欄，請確認有一列是欄位名稱。":!p.rows.length?"檔案裡沒有可匯入的住民。":(p.kaili?"已辨識為凱琳系統匯出的住民資料，":"")+`讀到 ${p.rows.length} 位住民`+(p.skipped?`，略過 ${p.skipped} 位已結案`:"")+"。"+(p.basic?`另外 ${p.basic.head.length} 個表單用得到的欄位（身高、疾病史、過敏、聯絡人等）會存到試算表「住民基本資料」，填表時自動預填。身分證字號、地址、費用等不會存。`:"")}catch(e){staged=null;rmsg="無法讀取這個檔案，請存成 .xlsx 後再試。"}SITE.renderRoster(app)};
  const t=app.querySelector("#rsTpl");
  if(t)t.onclick=()=>{const ws=XLSX.utils.aoa_to_sheet([["姓名","床號","住民編號","性別","出生日期","宗教","主要語言"],["範例住民甲","A-101","R-0001","女","1938-03-15","佛教","台語"],["範例住民乙","B-205","R-0002","男","1942-11-02","","國語"]]);const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"住民名冊");downloads.save({filename:"住民名冊範本.xlsx",data:XLSX.write(wb,{bookType:"xlsx",type:"array"})})};
  const s=app.querySelector("#rsSave");
  if(s)s.onclick=async()=>{s.disabled=true;s.textContent="儲存中…";try{full=await call("setRoster",staged,keep,stagedBasic);keep=true;staged=null;stagedBasic=null;rmsg=`已儲存，共 ${full.length} 位住民。`;SITE.roster=full.map(r=>({rid:r.rid,name:r.name,bedNo:r.bedNo,}))}catch(e){rmsg="儲存失敗："+e.message}SITE.renderRoster(app)};
  const k=app.querySelector("#rsKeep");if(k)k.onchange=()=>{keep=k.checked};
  const c=app.querySelector("#rsCancel");if(c)c.onclick=()=>{staged=null;stagedBasic=null;rmsg="";SITE.renderRoster(app)};
 };


 // ---------- 管理員：帳號管理（帳號對應表＝試算表「員工」） ----------
 const RL={admin:"管理員",nurse:"護理師",social:"社工"};
 let af_="",aq_="";
 SITE.renderAcct=async app=>{
  if(!SITE.accounts){app.innerHTML='<p class="note">讀取員工名單中…</p>';try{SITE.accounts=await call("listAccounts")}catch(e){app.innerHTML='<div class="alert">讀取失敗，請重新整理。</div>';return}}
  const L=SITE.accounts,st=a=>!a.on?"off":a.id&&a.hasPw&&a.role?"ok":a.id&&a.role?"nopw":"none";
  const n={all:L.length,ok:L.filter(a=>st(a)==="ok").length,none:L.filter(a=>st(a)==="none"||st(a)==="nopw").length,off:L.filter(a=>st(a)==="off").length};
  const F=[["","全部",n.all],["ok","已開通",n.ok],["none","未開通",n.none],["off","停用／離職",n.off],["admin","管理員"],["nurse","護理師"],["social","社工"]];
  const show=L.filter(a=>(!af_||(RL[af_]?a.role===af_&&a.on:af_==="none"?["none","nopw"].includes(st(a)):st(a)===af_))&&(!aq_||(a.name+a.title+a.dept+a.id).includes(aq_)));
  const pill=a=>a.mgr?'<span class="ac-role r-admin">系統管理員</span>':a.role?`<span class="ac-role r-${a.role}">${RL[a.role]}</span>`:'<span class="ac-role r-none">不能登入</span>';
  const sub=a=>a.id?(a.hasPw?`帳號 <b>${esc(a.id)}</b>`:`帳號 <b>${esc(a.id)}</b>・<span style="color:var(--coral)">還沒設密碼</span>`):"尚未開通";
  app.innerHTML=`<div class="ac-head"><div><h2>帳號管理</h2><p class="note">帳號對應表就是試算表的「員工」工作表。點一位員工就能開通帳號、設定權限或重設密碼；也可以直接在試算表填「帳號」「密碼」欄。</p></div>
    <div class="ac-stats"><div><b>${n.ok}</b><span>已開通</span></div><div><b>${n.none}</b><span>未開通</span></div><div><b>${n.off}</b><span>停用</span></div></div></div>
   <p class="note" style="margin:12px 0">各職位看得到哪些內容，在「職位權限」分頁設定。權限預設依「職稱」判斷；照服員、營養師等其他職稱要登入，就在個人設定裡指定權限。</p>
   <div class="ac-tools"><input id="acQ" type="search" placeholder="搜尋姓名、職稱、部門或帳號" value="${esc(aq_)}"><button class="btn" id="acNew" type="button">＋ 新增人員</button></div>
   <div class="ac-chips">${F.map(([k,l,c])=>`<button type="button" class="chip" data-af="${k}" aria-pressed="${af_===k}">${l}${c!=null?` ${c}`:""}</button>`).join("")}</div>
   <div class="ac-grid">${show.map((a,i)=>`<button type="button" class="ac-card${a.on?"":" off"}" data-ai="${L.indexOf(a)}"><span class="ac-top"><b>${esc(a.name||a.id)}</b>${pill(a)}</span><span class="note">${esc([a.title,a.dept].filter(Boolean).join("・")||"　")}</span><span class="ac-sub st-${st(a)}">${a.on?sub(a):"停用／離職"}</span></button>`).join("")||'<div class="empty"><b>沒有符合的人員</b></div>'}</div>`;
  const q=app.querySelector("#acQ");q.oninput=()=>{aq_=q.value.trim();const p=q.selectionStart;SITE.renderAcct(app).then(()=>{const x=app.querySelector("#acQ");x.focus();x.setSelectionRange(p,p)})};
  app.querySelectorAll("[data-af]").forEach(b=>b.onclick=()=>{af_=af_===b.dataset.af?"":b.dataset.af;SITE.renderAcct(app)});
  app.querySelectorAll("[data-ai]").forEach(b=>b.onclick=()=>acctEdit(app,L[+b.dataset.ai]));
  app.querySelector("#acNew").onclick=()=>acctEdit(app,null);
 };
 function acctEdit(app,a){
  document.getElementById("acEdit")?.remove();const isNew=!a;a=a||{name:"",title:"",sys:"",id:"",on:true,hasPw:false};
  const rt=t=>/^(系統管理員|管理員|執行長|院長|總監|主任|機構主任)$/.test(String(t||"").replace(/\s+/g,""))?"admin":/社工/.test(t)?"social":/護理/.test(t)?"nurse":"",byTitle=isNew?"":RL[rt(a.title)]||"";
  const el=document.createElement("div");el.id="acEdit";
  el.innerHTML=`<div class="in"><h2>${isNew?"新增人員":esc(a.name)}</h2><p class="note">${isNew?"新增的人會加到試算表「員工」最下面。":esc([a.title,a.dept].filter(Boolean).join("・"))}</p>
   <form id="acF" novalidate>
    ${isNew?`<label class="f"><span class="lab">姓名</span><input name="name" maxlength="40" autocomplete="off"></label>`:""}
    <label class="f"><span class="lab">帳號 <span class="hint">英文字母或數字，登入時輸入；也可以填 email，@ 後面打不打都可以登入</span></span><input name="id" value="${esc(a.id)}" autocapitalize="off" autocomplete="off" spellcheck="false" maxlength="40" placeholder="例：nurse01"></label>
    <fieldset class="ac-pick"><legend class="lab">權限</legend>
     ${isNew?"":`<label><input type="radio" name="sys" value="" ${!a.sys?"checked":""} ${byTitle?"":"disabled"}><span>依職稱${byTitle?`（${byTitle}）`:"（這個職稱不能登入）"}</span></label>`}
     ${[["系統管理員","admin"],["管理員","admin"],["護理師","nurse"],["社工","social"]].map(([l,k])=>`<label><input type="radio" name="sys" value="${l}" ${(l==="系統管理員"?a.mgr:a.sys&&!a.mgr&&a.role===k)||isNew&&k==="nurse"?"checked":""}><span class="ac-role r-${k}">${l}</span></label>`).join("")}
    </fieldset>
    <label class="f"><span class="lab">${a.hasPw?"重設密碼":"密碼"} <span class="hint">${a.hasPw?"不改請留空":"至少 6 個字"}</span></span><input name="pw" type="text" autocomplete="off" maxlength="60"></label>
    <label class="ac-on"><input type="checkbox" name="on" ${a.on?"checked":""}><span>可以登入（取消＝停用，試算表「在職」會改成「否」）</span></label>
    <div class="rs-err" id="acErr"></div>
    <div class="row"><button class="btn" type="submit">儲存</button><button class="btn ghost" type="button" id="acX">取消</button></div></form></div>`;
  document.body.appendChild(el);window.scrollTo(0,0);
  const f=el.querySelector("#acF"),err=el.querySelector("#acErr");(isNew?f.name:f.id).focus();
  el.querySelector("#acX").onclick=()=>el.remove();
  f.onsubmit=async ev=>{ev.preventDefault();const b=f.querySelector("[type=submit]");const sys=(f.querySelector("[name=sys]:checked")||{}).value||"";
   const name=isNew?f.name.value.trim():a.name;if(!name){err.textContent="請填姓名。";return}
   b.disabled=true;b.textContent="儲存中…";err.textContent="";
   try{SITE.accounts=await call("saveAccount",{row:a.row||0,id:f.id.value,name,title:sys,pw:f.pw.value,on:f.on.checked});el.remove();SITE.renderAcct(app)}
   catch(e){b.disabled=false;b.textContent="儲存";err.textContent=/bad_id/.test(e.message)?"帳號請用 2–40 個英文字母、數字或 . _ - @。":/dup_id/.test(e.message)?"這個帳號已經有人用了，請換一個。":/bad_pw/.test(e.message)?"密碼至少 6 個字（第一次開通一定要設密碼）。":/bad_title/.test(e.message)?"請選擇權限。":"儲存失敗，請稍後再試。"}};
 }

 // ---------- 系統管理員：職位權限（每個職位看得到哪些區段） ----------
 const PITEMS=[["第一部　個別化服務計畫",[["s1","一、基本資訊"],["s2","二、服務目標"],["s3","三、照護風險警示"],["s4","四、意識及溝通"],["s5","五、移動及位移"],["s6","六、營養及水分"],["s7","七、排泄"],["s8","八、皮膚照護"],["s9","九、個人衛生清潔"],["s10","十、日常作息及睡眠"],["s11","十一、心靈及活動"],["s12","十二、情緒及行為"],["s13","十三、附加備註"],["s14","十四、特殊護理計畫"],["s15","十五、共同確認簽名"]]],
  ["第二部、第三部",[["p2","第二部　24 小時執行表"],["p3","第三部　季評值（PDCA）"],["k:weekly","第三部　表A 每週檢核"],["k:behavior","第三部　表B 情緒行為"]]],
  ["其他",[["f","家屬資料（聯絡人、電話、家庭狀況）"]]]];
 let pdraft=null,pmsg="";
 const pHas=(p,k)=>k==="f"?!!p.family:k.startsWith("k:")?p.kinds.includes(k.slice(2)):p.secs.includes(k);
 SITE.renderPerm=async app=>{
  if(!SITE.rolePerm){app.innerHTML='<p class="note">讀取中…</p>';try{SITE.rolePerm=await call("getRolePerm")}catch(e){app.innerHTML='<div class="alert">讀取失敗，請重新整理。</div>';return}}
  if(!pdraft)pdraft=JSON.parse(JSON.stringify(SITE.rolePerm.cur));
  const dirty=JSON.stringify(pdraft)!==JSON.stringify(SITE.rolePerm.cur),isDef=JSON.stringify({n:SITE.rolePerm.cur.nurse,s:SITE.rolePerm.cur.social})===JSON.stringify({n:SITE.rolePerm.def.nurse,s:SITE.rolePerm.def.social});
  const cell=(r,k)=>`<td><label class="pm-c"><input type="checkbox" data-r="${r}" data-k="${k}" ${pHas(pdraft[r],k)?"checked":""} aria-label="${RL[r]}：${k}"></label></td>`;
  app.innerHTML=`<div class="ac-head"><div><h2>職位權限</h2><p class="note">勾選每個職位登入後看得到、能填寫的內容。沒勾的區段，那個職位看不到也改不到（伺服器端擋下）。改完按「儲存」，大家下次重新整理就會套用。</p></div></div>
   <div class="pm-roles"><div><span class="ac-role r-admin">系統管理員</span><p>管理員的全部權限，再加上「帳號管理」與這一頁。在帳號管理把某人的權限設為「系統管理員」。</p></div><div><span class="ac-role r-admin">管理員</span><p>主任、總監、執行長：一律看得到全部內容、管理首頁、Excel／Word 匯出、住民名冊。</p></div></div>
   <div class="scroll pm-wrap"><table class="pm"><thead><tr><th>內容</th><th><span class="ac-role r-nurse">護理師</span></th><th><span class="ac-role r-social">社工</span></th><th><span class="ac-role r-admin">管理員</span></th></tr></thead><tbody>
   ${PITEMS.map(([g,items])=>`<tr class="pm-g"><th colspan="4">${g}</th></tr>`+items.map(([k,l])=>`<tr><td class="pm-l">${l}</td>${cell("nurse",k)}${cell("social",k)}<td><span class="pm-fix" title="管理員一律全部">✓</span></td></tr>`).join("")).join("")}
   </tbody></table></div>
   <div class="pm-bar"><button class="btn" id="pmSave" type="button" ${dirty?"":"disabled"}>儲存</button>${dirty?'<button class="btn ghost" id="pmUndo" type="button">取消變更</button>':""}${isDef&&!dirty?"":'<button class="btn ghost" id="pmDef" type="button">恢復預設</button>'}<span class="note" id="pmMsg">${dirty?"有變更還沒儲存。":esc(pmsg)}</span></div>`;
  app.querySelectorAll("[data-r]").forEach(c=>c.onchange=()=>{const p=pdraft[c.dataset.r],k=c.dataset.k;pmsg="";
   if(k==="f")p.family=c.checked;else if(k.startsWith("k:")){const x=k.slice(2);p.kinds=p.kinds.filter(y=>y!==x);if(c.checked)p.kinds.push(x)}else{p.secs=p.secs.filter(y=>y!==k&&!(k==="p2"&&y==="p2t"));if(c.checked)p.secs.push(...(k==="p2"?["p2","p2t"]:[k]))}
   SITE.renderPerm(app)});
  const sv=async o=>{const m=app.querySelector("#pmMsg");m.textContent="儲存中…";try{SITE.rolePerm=await call("setRolePerm",o);pdraft=null;pmsg=o?"已儲存。":"已恢復預設。";SITE.renderPerm(app)}catch(e){m.textContent="儲存失敗，請稍後再試。"}};
  app.querySelector("#pmSave").onclick=()=>sv({nurse:pdraft.nurse,social:pdraft.social});
  const u=app.querySelector("#pmUndo");if(u)u.onclick=()=>{pdraft=null;SITE.renderPerm(app)};
  const d=app.querySelector("#pmDef");if(d)d.onclick=()=>{if(confirmBox(d))sv(null)};
 };
 // 「恢復預設」按兩次才執行（不用瀏覽器的確認視窗）
 const confirmBox=b=>{if(b.dataset.sure)return true;b.dataset.sure=1;b.textContent="再按一次確認恢復預設";setTimeout(()=>{if(b.isConnected){delete b.dataset.sure;b.textContent="恢復預設"}},4000);return false};
 // ---------- 啟動 ----------
 const ready=(async()=>{
  // 進網頁只呼叫伺服器一次：身分、名冊、員工、填寫狀態，記住的住民連同表單，管理員連同全部資料
  const saved=store.get("rs_cred");
  const whenDom0=()=>new Promise(r=>document.getElementById("app")?r():document.addEventListener("DOMContentLoaded",r,{once:true}));
  // 先用這台平板上次的名冊畫出選住民畫面，伺服器資料回來再更新
  const pre=!saved&&sess()&&store.get("rs_boot");let pickP=null;
  if(pre){Object.assign(SITE,{roster:pre.roster||[],staff:pre.staff||[],status:pre.status||null,week:pre.week||{}});await whenDom0();bar();pickP=new Promise(r=>{pickDone=r;picker(false)})}
  let bt;for(;;){try{bt=await call("boot",saved&&saved.rid||"")}catch(e){if(pre)bt={who:{admin:false},...pre};else{await whenDom0();document.getElementById("rsPick")?.remove();const el=document.createElement("div");el.id="rsLogin";el.innerHTML=`<div class="in" style="max-width:560px"><h2>無法連線到伺服器</h2><p>請檢查網路後按「重新整理」。如果一直出現，請把這個畫面截圖給管理員。</p><p class="note">錯誤訊息：${esc(e&&e.message||e)}</p><p><button class="btn" type="button" style="width:100%;min-height:52px" onclick="location.reload()">重新整理</button></p></div>`;document.body.appendChild(el);await new Promise(()=>{})}}
   if(!bt.needLogin)break;if(pickP){document.getElementById("rsPick")?.remove();pickDone=null;pickP=null}store.set("rs_sess",null);await whenDom0();await askLogin()}
  const fresh={roster:bt.roster||[],staff:bt.staff||[],status:bt.status||null,week:bt.week||{}};
  if(!(bt.who||{}).admin&&bt.roster)store.set("rs_boot",fresh);
  const changed=pre&&JSON.stringify(fresh)!==JSON.stringify({roster:pre.roster||[],staff:pre.staff||[],status:pre.status||null,week:pre.week||{}});
  SITE.week=bt.week||{};SITE.log=bt.log||[];SITE.accounts=bt.accounts||null;SITE.rolePerm=bt.rolePerm||null;
  const who=bt.who||{admin:false},roster=bt.roster||[];
  SITE.staff=bt.staff||[];SITE.status=bt.status||null;SITE.admin=!!who.admin;SITE.noAccess=!!who.noAccess;SITE.email=who.email||"";SITE.roster=roster;SITE.role=who.role||"";SITE.perm=who.perm||null;SITE.me=who.name||"";SITE.manage=!!who.manage;
  if(bt.lists)Object.assign(primeC,bt.lists);
  if(saved&&bt.open){SITE.resident=bt.open.resident;primeOpen(bt.open);cred={rid:saved.rid}}else if(saved)store.set("rs_cred",null);
  const whenDom=()=>new Promise(r=>document.getElementById("app")?r():document.addEventListener("DOMContentLoaded",r,{once:true}));
  await whenDom();bar();
  if(!cred&&!SITE.admin&&!SITE.noAccess){if(pickP&&pickDone&&document.getElementById("rsPick")){if(changed){const q=document.getElementById("rsQ")?.value||"";picker(false);const n=document.getElementById("rsQ");if(n&&q){n.value=q;n.dispatchEvent(new Event("input"))}}await pickP}else await new Promise(r=>{pickDone=r;picker(false)})}
  return who;
 })();
 window.claude={use:async n=>{await ready;return caps[n]||null}};
})();

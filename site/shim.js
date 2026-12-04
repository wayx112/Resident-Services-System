// 讓同一份頁面程式在 Google Apps Script 網站上執行：把 Claude 成品的 db／user／downloads 換成 google.script.run
(function(){
 if(!(window.google&&google.script&&google.script.run))return;
 const call=(fn,...a)=>new Promise((res,rej)=>google.script.run.withSuccessHandler(res).withFailureHandler(e=>{const m=String(e&&e.message||e);rej({code:/forbidden|bad_path/.test(m)?"invalid_argument":"unavailable",message:m})})[fn](...a));
 let token="";
 try{token=localStorage.getItem("rs_token")||""}catch(e){}
 if(!/^[a-f0-9]{32}$/.test(token)){const b=new Uint8Array(16);crypto.getRandomValues(b);token=[...b].map(x=>x.toString(16).padStart(2,"0")).join("");try{localStorage.setItem("rs_token",token)}catch(e){}}
 const who=call("whoami").catch(()=>({admin:false}));
 const snapOf=(id,obj)=>({id,exists:!!obj,data:()=>obj||undefined,metadata:{fromCache:false,hasPendingWrites:false}});
 const docL={},colL={};
 async function fireDoc(path){const L=docL[path];if(!L||!L.length)return;try{const j=await call("getDoc",path,token);const s=snapOf(path.split("/")[1],j?JSON.parse(j):null);L.forEach(l=>l.next(s))}catch(e){L.forEach(l=>l.err&&l.err(e))}}
 async function fireCol(kind){const L=colL[kind];if(!L||!L.length)return;try{const rows=await call("listKind",kind);const docs=rows.map(r=>snapOf(r.id,r.json?JSON.parse(r.json):null));const q={docs,size:docs.length,empty:!docs.length,docChanges:()=>[],metadata:{fromCache:false,hasPendingWrites:false}};L.forEach(l=>l.next(q))}catch(e){L.forEach(l=>l.err&&l.err(e))}}
 setInterval(()=>{if(document.visibilityState==="visible")Object.keys(colL).forEach(fireCol)},60000);
 const db={
  doc:path=>({path,id:path.split("/").pop(),
   get:async()=>{const j=await call("getDoc",path,token);return snapOf(path.split("/")[1],j?JSON.parse(j):null)},
   set:async data=>{await call("setDoc",path,token,JSON.stringify(data));fireDoc(path);fireCol(path.split("/")[0])},
   onSnapshot:(next,err)=>{(docL[path]=docL[path]||[]).push({next,err});fireDoc(path);return()=>{docL[path]=docL[path].filter(l=>l.next!==next)}}}),
  collection:kind=>{const q={path:kind,where:()=>q,orderBy:()=>q,limit:()=>q,
   get:async()=>{const rows=await call("listKind",kind);const docs=rows.map(r=>snapOf(r.id,JSON.parse(r.json||"null")));return{docs,size:docs.length,empty:!docs.length}},
   onSnapshot:(next,err)=>{(colL[kind]=colL[kind]||[]).push({next,err});fireCol(kind);return()=>{colL[kind]=colL[kind].filter(l=>l.next!==next)}}};return q}
 };
 const user={isOwner:async()=>(await who).admin,canEdit:async()=>(await who).admin,id:async()=>token,me:async()=>({id:token}),can:async()=>true,profiles:async()=>({})};
 const downloads={save:async({filename,data})=>{const blob=data instanceof Blob?data:new Blob([data]);const u=URL.createObjectURL(blob);const a=document.createElement("a");a.href=u;a.download=filename;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),30000)}};
 const caps={db,user,downloads};
 window.claude={use:async n=>caps[n]||null};
})();

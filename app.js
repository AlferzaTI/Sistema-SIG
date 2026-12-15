(() => {
  "use strict";
  const $ = (id) => document.getElementById(id);
  const config = window.APP_CONFIG;
  const state = { records: [], account: null, files: [] };
  const today = new Date();
  const dateISO = new Date(today.getTime() - today.getTimezoneOffset() * 60000).toISOString().slice(0,10);
  $("date").value = dateISO;
  $("today-label").textContent = today.toLocaleDateString("es-PE", { weekday:"long", day:"numeric", month:"long", year:"numeric" });

  const escapeHTML = (v="") => String(v).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
  const dateLabel = (v) => v ? new Date(`${v}T12:00:00`).toLocaleDateString("es-PE") : "—";
  const initials = (name="U") => name.trim().split(/\s+/).slice(0,2).map(x=>x[0]).join("").toUpperCase();
  const toast = (msg) => { const el=$("toast"); el.textContent=msg; el.classList.add("show"); setTimeout(()=>el.classList.remove("show"),3200); };

  function showView(view) {
    document.querySelectorAll(".view").forEach(el=>el.classList.toggle("active",el.id===`view-${view}`));
    document.querySelectorAll(".nav-link").forEach(el=>el.classList.toggle("active",el.dataset.view===view));
    $("breadcrumb-current").textContent = ({dashboard:"Panel general",records:"Registros",new:"Nueva no conformidad"})[view];
    $("sidebar").classList.remove("open");
    if(view==="new") $("date").value=dateISO;
    window.scrollTo({top:0,behavior:"smooth"});
  }
  document.querySelectorAll("[data-view]").forEach(b=>b.addEventListener("click",()=>showView(b.dataset.view)));
  document.querySelectorAll("[data-go]").forEach(b=>b.addEventListener("click",()=>showView(b.dataset.go)));
  $("top-new").addEventListener("click",()=>showView("new"));
  $("cancel-form").addEventListener("click",()=>showView("dashboard"));
  $("mobile-menu").addEventListener("click",()=>$("sidebar").classList.toggle("open"));
  $("refresh-button").addEventListener("click",loadRecords);

  function sampleRecords() {
    const y=dateISO.slice(0,4), d=(n)=>`${y}-12-${String(n).padStart(2,"0")}`;
    return [
      {id:"NC-2026-001",date:d(15),title:"Documentación incompleta en expediente",description:"Se identificó documentación pendiente en el expediente revisado.",area:"Administración",issuer:"María Salas",receiver:"Jefatura de Administración",evidence:[]},
      {id:"NC-2026-002",date:d(12),title:"Demora en atención de requerimiento",description:"El requerimiento no fue atendido dentro del plazo establecido.",area:"Operaciones",issuer:"Carlos Medina",receiver:"Coordinación de Operaciones",evidence:[]},
      {id:"NC-2026-003",date:d(10),title:"Equipo sin actualización de inventario",description:"El equipo asignado no figura con información actualizada.",area:"Tecnología de Información",issuer:"Andrea López",receiver:"Soporte TI",evidence:[]},
      {id:"NC-2026-004",date:d(5),title:"Registro de asistencia con observaciones",description:"Se detectaron inconsistencias en el registro de asistencia.",area:"Recursos Humanos",issuer:"Luis Paredes",receiver:"RR. HH.",evidence:[]}
    ];
  }

  async function graph(path, options={}) {
    const token = await getToken();
    const response = await fetch(`https://graph.microsoft.com/v1.0${path}`, {
      ...options, headers: {Authorization:`Bearer ${token}`, ...(options.headers||{})}
    });
    if(!response.ok) throw new Error(`Microsoft Graph (${response.status}): ${await response.text()}`);
    if(response.status===204) return null;
    return response.json();
  }
  async function getToken() {
    const result = await msalApp.acquireTokenSilent({scopes:config.scopes,account:state.account});
    return result.accessToken;
  }
  let msalApp=null;
  async function initMicrosoft() {
    if(config.demoMode) {
      $("connection-label").textContent="Modo de demostración";
      $("user-name").textContent="Usuario de prueba";
      $("user-email").textContent="Datos de ejemplo";
      return;
    }
    if(!window.msal || config.msal.clientId.startsWith("TU_")) throw new Error("Completa config.js antes de conectar Microsoft 365.");
    msalApp = new msal.PublicClientApplication({auth:config.msal,cache:{cacheLocation:"sessionStorage"}});
    await msalApp.initialize();
    const redirect=await msalApp.handleRedirectPromise();
    state.account=redirect?.account || msalApp.getAllAccounts()[0] || null;
    if(!state.account) { $("connection-label").textContent="Sesión no iniciada"; $("user-name").textContent="Sin iniciar sesión"; $("user-email").textContent="Pulsa para conectar"; return; }
    msalApp.setActiveAccount(state.account);
    $("connection-label").textContent="Conectado a Microsoft 365";
    $("user-name").textContent=state.account.name || state.account.username;
    $("user-email").textContent=state.account.username;
    $("user-avatar").textContent=initials(state.account.name || state.account.username);
    $("issuer").value=state.account.name || state.account.username;
  }
  $("login-button").addEventListener("click",async()=>{
    if(config.demoMode){toast("Activa demoMode:false y configura Entra ID para iniciar sesión.");return;}
    try { await msalApp.loginRedirect({scopes:config.scopes}); } catch(e){toast(e.message);}
  });

  async function loadRecords() {
    try {
      if(config.demoMode) state.records=sampleRecords();
      else {
        if(!state.account) { state.records=[]; render(); return; }
        const data=await graph(`/sites/${config.graph.siteId}/lists/${config.graph.listId}/items?$expand=fields&$top=500`);
        state.records=(data.value||[]).map(item=>{
          const f=item.fields||{};
          return {id:f.Title||`NC-${item.id}`,date:f.Fecha||"",title:f.Titulo||"",description:f.Descripcion||"",area:f.Area||"Sin área",issuer:f.Emisor||"",receiver:f.Receptor||"",evidence:f.Evidencias||""};
        }).sort((a,b)=>b.date.localeCompare(a.date));
      }
      render();
    } catch(e){console.error(e);toast("No se pudieron cargar los registros: "+e.message);}
  }

  function render() {
    const records=state.records;
    $("stat-total").textContent=records.length;
    const month=dateISO.slice(0,7);
    $("stat-month").textContent=records.filter(r=>r.date.startsWith(month)).length;
    $("stat-areas").textContent=new Set(records.map(r=>r.area).filter(Boolean)).size;
    const week=new Date(); week.setDate(week.getDate()-7);
    $("stat-week").textContent=records.filter(r=>r.date && new Date(`${r.date}T23:59:59`)>=week).length;
    const counts={}; records.forEach(r=>counts[r.area||"Sin área"]=(counts[r.area||"Sin área"]||0)+1);
    const max=Math.max(1,...Object.values(counts));
    $("area-breakdown").innerHTML=Object.entries(counts).sort((a,b)=>b[1]-a[1]).map(([name,n])=>`<div class="area-row"><div class="area-label"><span>${escapeHTML(name)}</span><strong>${n}</strong></div><div class="bar-track"><i style="width:${n/max*100}%"></i></div></div>`).join("")||'<div class="empty-state compact">Aún no hay registros.</div>';
    $("recent-list").innerHTML=records.slice(0,4).map(r=>`<div class="recent-item"><span class="recent-mark">${escapeHTML(initials(r.issuer))}</span><div><strong>${escapeHTML(r.title)}</strong><small>${escapeHTML(r.area)} · ${dateLabel(r.date)}</small></div><span class="recent-code">${escapeHTML(r.id)}</span></div>`).join("")||'<div class="empty-state compact">Aún no hay actividad.</div>';
    $("dashboard-table").innerHTML=records.slice(0,5).map(r=>`<tr><td><span class="code">${escapeHTML(r.id)}</span></td><td>${dateLabel(r.date)}</td><td><strong>${escapeHTML(r.title)}</strong></td><td>${escapeHTML(r.area)}</td><td>${escapeHTML(r.issuer)}</td><td>${escapeHTML(r.receiver)}</td></tr>`).join("")||'<tr><td colspan="6" class="empty-cell">Todavía no hay registros.</td></tr>';
    const areas=[...new Set(records.map(r=>r.area).filter(Boolean))].sort();
    $("area-filter").innerHTML='<option value="">Todas las áreas</option>'+areas.map(a=>`<option>${escapeHTML(a)}</option>`).join("");
    const years=[...new Set(records.map(r=>r.date.slice(0,4)).filter(Boolean))].sort().reverse();
    $("year-filter").innerHTML='<option value="">Todos los años</option>'+years.map(y=>`<option>${y}</option>`).join("");
    renderTable();
  }
  function renderTable() {
    const q=$("search-input").value.toLowerCase(), area=$("area-filter").value, year=$("year-filter").value;
    const list=state.records.filter(r=>(!area||r.area===area)&&(!year||r.date.startsWith(year))&&[r.id,r.title,r.description,r.issuer,r.receiver,r.area].join(" ").toLowerCase().includes(q));
    $("result-count").textContent=`${list.length} ${list.length===1?"registro":"registros"}`;
    $("records-empty").classList.toggle("hidden",list.length>0);
    $("records-table").innerHTML=list.map(r=>{
      const evidence=Array.isArray(r.evidence)?r.evidence.join(", "):r.evidence;
      return `<tr><td><span class="code">${escapeHTML(r.id)}</span></td><td>${dateLabel(r.date)}</td><td><strong>${escapeHTML(r.title)}</strong><small class="table-description">${escapeHTML(r.description)}</small></td><td><span class="area-pill">${escapeHTML(r.area)}</span></td><td>${escapeHTML(r.issuer)}</td><td>${escapeHTML(r.receiver)}</td><td>${evidence?`<span class="evidence-link">↗ ${escapeHTML(Array.isArray(r.evidence)?r.evidence.length+" archivo(s)":"Ver archivos")}</span>`:"—"}</td></tr>`;
    }).join("");
  }
  ["search-input","area-filter","year-filter"].forEach(id=>$(id).addEventListener("input",renderTable));
  $("clear-filters").addEventListener("click",()=>{$("search-input").value="";$("area-filter").value="";$("year-filter").value="";renderTable();});

  $("description").addEventListener("input",e=>$("description-count").textContent=e.target.value.length);
  $("evidence").addEventListener("change",e=>{
    state.files=Array.from(e.target.files||[]);
    $("file-list").innerHTML=state.files.map((f,i)=>`<div class="file-item"><span class="file-type">${escapeHTML(f.name.split(".").pop().toUpperCase())}</span><span>${escapeHTML(f.name)}<small>${(f.size/1024/1024).toFixed(2)} MB</small></span><button type="button" data-remove-file="${i}" aria-label="Quitar archivo">×</button></div>`).join("");
  });
  $("file-list").addEventListener("click",e=>{
    const b=e.target.closest("[data-remove-file]"); if(!b)return;
    state.files.splice(Number(b.dataset.removeFile),1);
    const dt=new DataTransfer();state.files.forEach(f=>dt.items.add(f));$("evidence").files=dt.files;
    $("evidence").dispatchEvent(new Event("change"));
  });

  async function uploadEvidence(recordId) {
    const links=[];
    for(const file of state.files) {
      const safeName=file.name.replace(/[^\w.\-() ]/g,"_");
      const path=`/drives/${config.graph.driveId}/root:/${config.graph.evidenceFolder}/${recordId}/${safeName}:/content`;
      const result=await graph(path,{method:"PUT",headers:{"Content-Type":file.type||"application/octet-stream"},body:file});
      links.push(result.webUrl||result.name);
    }
    return links;
  }
  $("nc-form").addEventListener("submit",async e=>{
    e.preventDefault();
    const btn=$("submit-button"), msg=$("form-message");
    if(!e.target.reportValidity())return;
    btn.disabled=true;btn.textContent="Guardando...";msg.textContent="";
    try {
      const record={id:`NC-${new Date().getFullYear()}-${String(Date.now()).slice(-6)}`,date:dateISO,title:$("title").value.trim(),description:$("description").value.trim(),area:$("area").value,issuer:$("issuer").value.trim(),receiver:$("receiver").value.trim(),evidence:[]};
      if(config.demoMode) {
        record.evidence=state.files.map(f=>f.name);
        state.records.unshift(record);
      } else {
        if(!state.account) throw new Error("Inicia sesión con tu cuenta Microsoft antes de registrar.");
        // Los archivos se guardan primero en la biblioteca de SharePoint y sus enlaces quedan en la lista.
        if(state.files.length) record.evidence=await uploadEvidence(record.id);
        const fields={Title:record.id,Fecha:record.date,Titulo:record.title,Descripcion:record.description,Area:record.area,Emisor:record.issuer,Receptor:record.receiver,Evidencias:record.evidence.join("\n")};
        await graph(`/sites/${config.graph.siteId}/lists/${config.graph.listId}/items`,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({fields})});
        state.records.unshift(record);
      }
      e.target.reset();$("date").value=dateISO;$("description-count").textContent="0";state.files=[];$("file-list").innerHTML="";
      render();showView("dashboard");toast("No conformidad registrada correctamente.");
    } catch(err){console.error(err);msg.textContent=err.message;toast("No se pudo guardar el registro.");}
    finally{btn.disabled=false;btn.innerHTML='Registrar no conformidad <span>→</span>';}
  });

  (async()=>{try{await initMicrosoft();await loadRecords();}catch(e){console.error(e);toast(e.message);}})();
})();
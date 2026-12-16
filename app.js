(() => {
  "use strict";

  const $ = (id) => document.getElementById(id);
  const config = window.APP_CONFIG;
  const MAX_FILES = 10;
  const MAX_FILE_MB = 25;
  const SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024;   // Graph: subida simple hasta 4 MB
  const CHUNK_SIZE = 5 * 1024 * 1024;          // múltiplo de 320 KiB

  const state = {
    records: [],
    account: null,
    siteId: null,
    listId: null,
    lists: [],
    columns: {},
    currentUser: "",
    people: null,      // cache de la lista de información de usuarios
    evidence: []       // File[]
  };

  const todayISO = () => {
    const d = new Date();
    return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
  };
  const normalize = (value = "") => String(value)
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
    .toLowerCase().replace(/[^a-z0-9]/g, "");
  const escapeHTML = (v = "") => String(v).replace(/[&<>"']/g, c => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
  }[c]));
  const initials = (name = "U") => String(name).trim().split(/\s+/).slice(0, 2)
    .map(x => x[0] || "").join("").toUpperCase();
  const dateLabel = (value) => {
    if (!value) return "—";
    const d = new Date(value);
    return Number.isNaN(d.getTime()) ? "—" : d.toLocaleDateString("es-PE");
  };
  const formatSize = (bytes) => {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  };
  const encodePath = (p) => p.split("/").map(encodeURIComponent).join("/");
  const toast = (message) => {
    const el = $("toast");
    if (!el) return;
    el.textContent = message;
    el.classList.add("show");
    setTimeout(() => el.classList.remove("show"), 3800);
  };
  // Valor de un campo Persona/Grupo: puede venir como texto, objeto o arreglo
  const personName = (value) => {
    if (value === null || value === undefined) return "";
    if (Array.isArray(value)) return value.map(personName).filter(Boolean).join(", ");
    if (typeof value === "object") {
      return String(value.LookupValue || value.displayName || value.Title || value.title || value.email || "");
    }
    return String(value);
  };

  $("date").value = todayISO();
  $("today-label").textContent = new Date().toLocaleDateString("es-PE", {
    weekday: "long", day: "numeric", month: "long", year: "numeric"
  });

  function showView(view) {
    document.querySelectorAll(".view").forEach(el =>
      el.classList.toggle("active", el.id === `view-${view}`)
    );
    document.querySelectorAll(".nav-link").forEach(el =>
      el.classList.toggle("active", el.dataset.view === view)
    );
    $("breadcrumb-current").textContent = ({
      dashboard: "Panel general", records: "Registros", new: "Nueva no conformidad"
    })[view] || "Panel general";
    $("sidebar").classList.remove("open");
    if (view === "new") {
      $("date").value = todayISO();
      updateNextCode();
    }
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  document.querySelectorAll("[data-view]").forEach(b =>
    b.addEventListener("click", () => showView(b.dataset.view))
  );
  document.querySelectorAll("[data-go]").forEach(b =>
    b.addEventListener("click", () => showView(b.dataset.go))
  );
  $("top-new").addEventListener("click", () => showView("new"));
  $("cancel-form").addEventListener("click", () => showView("dashboard"));
  $("mobile-menu").addEventListener("click", () => $("sidebar").classList.toggle("open"));
  $("refresh-button").addEventListener("click", loadRecords);

  let msalApp = null;

  // ---------- Tokens ----------
  async function getToken() {
    if (!state.account) throw new Error("Inicia sesión con tu cuenta Microsoft.");
    const request = { scopes: config.scopes, account: state.account };
    try {
      const result = await msalApp.acquireTokenSilent(request);
      return result.accessToken;
    } catch (error) {
      if (error && (error.name === "InteractionRequiredAuthError" ||
          error.errorCode === "interaction_required" ||
          error.errorCode === "consent_required")) {
        const result = await msalApp.acquireTokenPopup(request);
        return result.accessToken;
      }
      throw error;
    }
  }

  // ---------- Microsoft Graph ----------
  async function graph(path, options = {}) {
    const token = await getToken();
    const url = path.startsWith("https://")
      ? path
      : `https://graph.microsoft.com/v1.0${path}`;
    const response = await fetch(url, {
      ...options,
      headers: {
        Authorization: `Bearer ${token}`,
        ...(options.body && !(options.body instanceof Blob) ? { "Content-Type": "application/json" } : {}),
        ...(options.headers || {})
      }
    });
    const raw = await response.text();
    let data = null;
    try { data = raw ? JSON.parse(raw) : null; } catch { data = raw; }
    if (!response.ok) {
      const detail = data?.error?.message || raw || response.statusText;
      throw new Error(`Microsoft Graph (${response.status}): ${detail}`);
    }
    return data;
  }

  async function getAllPages(path) {
    let next = path;
    const all = [];
    while (next) {
      const page = await graph(next);
      all.push(...(page.value || []));
      next = page["@odata.nextLink"] || null;
    }
    return all;
  }

  async function resolveSharePoint() {
    const siteUrl = new URL(config.graph.siteUrl);
    const sitePath = siteUrl.pathname.replace(/\/$/, "");
    const site = await graph(`/sites/${siteUrl.hostname}:${sitePath}`);
    state.siteId = site.id;

    const lists = await getAllPages(
      `/sites/${encodeURIComponent(state.siteId)}/lists?$select=id,displayName,name,list&$top=200`
    );
    state.lists = lists;
    const wantedList = normalize(config.graph.listName);
    const list = lists.find(item => normalize(item.displayName) === wantedList);
    if (!list) {
      throw new Error(`No se encontró la lista "${config.graph.listName}" en ${config.graph.siteUrl}. Verifica el nombre de la lista.`);
    }
    state.listId = list.id;

    const columns = await getAllPages(
      `/sites/${encodeURIComponent(state.siteId)}/lists/${encodeURIComponent(state.listId)}/columns?$select=name,displayName&$top=200`
    );

    const aliases = {
      titulo: ["titulo", "title"],
      codigonc: ["codigonc"],
      area: ["area"],
      descripcion: ["descripcion"],
      responsable: ["responsable"],
      persona: ["persona"]
    };
    // Opcional: columna de texto donde se guarda el enlace a la carpeta de evidencias
    const optional = { evidencia: ["evidencias", "evidencia"] };

    for (const [key, candidates] of Object.entries(aliases)) {
      const column = columns.find(c =>
        candidates.includes(normalize(c.displayName)) ||
        candidates.includes(normalize(c.name))
      );
      if (!column) {
        const available = columns.map(c => `${c.displayName} (${c.name})`).join(", ");
        throw new Error(`No se encontró la columna "${key}" en SharePoint. Columnas detectadas: ${available || "ninguna"}. Revisa el nombre de la columna.`);
      }
      state.columns[key] = column.name;
    }
    for (const [key, candidates] of Object.entries(optional)) {
      const column = columns.find(c =>
        candidates.includes(normalize(c.displayName)) ||
        candidates.includes(normalize(c.name))
      );
      state.columns[key] = column ? column.name : null;
    }
  }

    // ---------- Personas (lista de información de usuarios del sitio) ----------
  async function loadPeople() {
    if (state.people) return state.people;

    // 1) Buscar en las listas visibles; 2) si está oculta, pedirla directamente por su nombre interno
    let uilId = state.lists.find(l =>
      l.list?.template === "userinfo" ||
      normalize(l.name) === "userinfo" ||
      normalize(l.displayName) === "userinformationlist" ||
      normalize(l.displayName) === "informaciondeusuario"
    )?.id;

    if (!uilId) {
      const direct = await graph(
        `/sites/${encodeURIComponent(state.siteId)}/lists/UserInfo?$select=id`
      ).catch(() => null);
      uilId = direct?.id;
    }
    if (!uilId) {
      throw new Error("No se pudo acceder a la lista de información de usuarios del sitio.");
    }

    const items = await getAllPages(
      `/sites/${encodeURIComponent(state.siteId)}/lists/${encodeURIComponent(uilId)}/items?$expand=fields&$top=999`
    );
    state.people = items.map(it => ({
      id: it.id,
      name: String(it.fields?.Title || "").trim(),
      email: String(it.fields?.EMail || "").trim()
    })).filter(p => p.name);
    return state.people;
  }

  async function searchPeople(query) {
    const q = String(query || "").trim();
    if (q.length < 2) return [];
    const n = normalize(q);
    const people = await loadPeople();
    return people
      .filter(p => normalize(p.name).includes(n) || p.email.toLowerCase().includes(q.toLowerCase()))
      .slice(0, 10);
  }

  async function resolvePersonLookupId(inputId, label) {
    const typed = $(inputId).value.trim();
    if (!typed) throw new Error(`Completa el campo ${label}.`);
    const people = await loadPeople();

    // Coincidencia exacta por nombre o correo; si no, una coincidencia única parcial
    let match = people.find(p =>
      normalize(p.name) === normalize(typed) ||
      p.email.toLowerCase() === typed.toLowerCase()
    );
    if (!match) {
      const partial = people.filter(p => normalize(p.name).includes(normalize(typed)));
      if (partial.length === 1) match = partial[0];
    }
    if (!match) {
      const sample = people.slice(0, 5).map(p => p.name).join(", ") || "ninguna";
      console.warn(`Personas disponibles (primeras 5): ${sample}. Total: ${people.length}`);
      throw new Error(
        `No se encontró a "${typed}" en ${label}. Escribe el nombre o correo exacto y elige la opción que aparece. ` +
        `Si la persona nunca ha entrado al sitio, pide que ingrese una vez a ${config.graph.siteUrl}.`
      );
    }
    return match.id;
  }

  async function resolvePersonLookupId(inputId, label) {
    const name = $(inputId).value.trim();
    if (!name) throw new Error(`Completa el campo ${label}.`);
    const people = await loadPeople();
    const match = people.find(p => normalize(p.name) === normalize(name));
    if (!match) {
      throw new Error(`Selecciona a "${name}" de la lista de ${label} (escribe el nombre y elige una opción).`);
    }
    return match.id;
  }

  let peopleTimer = null;
  function onPeopleInput(event) {
    clearTimeout(peopleTimer);
    const q = event.target.value;
    peopleTimer = setTimeout(async () => {
      try {
        const results = await searchPeople(q);
        $("people-options").innerHTML = results.map(p =>
          `<option value="${escapeHTML(p.name)}" label="${escapeHTML(p.email)}"></option>`
        ).join("");
      } catch (error) {
        console.warn("Búsqueda de personas:", error.message);
      }
    }, 300);
  }
  $("persona").addEventListener("input", onPeopleInput);
  $("responsable").addEventListener("input", onPeopleInput);

  // ---------- Autenticación e inicialización ----------
  async function initMicrosoft() {
    if (!window.msal) throw new Error("No se pudo cargar la librería de autenticación de Microsoft (MSAL).");
    if (!config?.msal?.clientId || config.msal.clientId.startsWith("TU_")) {
      throw new Error("Completa los datos de Microsoft Entra ID en config.js.");
    }

    msalApp = new msal.PublicClientApplication({
      auth: config.msal,
      cache: { cacheLocation: "sessionStorage" }
    });
    await msalApp.initialize();

    const redirectResult = await msalApp.handleRedirectPromise();
    state.account = redirectResult?.account || msalApp.getAllAccounts()[0] || null;

    if (!state.account) {
      $("connection-label").textContent = "Sesión no iniciada";
      $("user-name").textContent = "Sin iniciar sesión";
      $("user-email").textContent = "Pulsa para conectar";
      return;
    }

    msalApp.setActiveAccount(state.account);
    $("connection-label").textContent = "Conectando con SharePoint...";
    $("user-name").textContent = state.account.name || state.account.username;
    $("user-email").textContent = state.account.username;
    $("user-avatar").textContent = initials(state.account.name || state.account.username);

    const me = await graph("/me?$select=displayName,mail,userPrincipalName");
    state.currentUser = me.displayName || state.account.name || me.mail || state.account.username;
    if ($("persona") && !$("persona").value.trim()) $("persona").value = state.currentUser;

    await resolveSharePoint();
    $("connection-label").textContent = "Conectado a SharePoint";
  }

  $("login-button").addEventListener("click", async () => {
    try {
      if (!msalApp) throw new Error("La autenticación todavía no está inicializada. Actualiza la página.");
      await msalApp.loginRedirect({ scopes: config.scopes });
    } catch (error) {
      console.error(error);
      toast(error.message);
    }
  });

  function fieldValue(fields, key) {
    const internalName = state.columns[key];
    return internalName ? (fields?.[internalName] ?? "") : "";
  }

  async function loadRecords() {
    try {
      if (!state.account) {
        state.records = [];
        render();
        return;
      }
      if (!state.siteId || !state.listId || !Object.keys(state.columns).length) {
        await resolveSharePoint();
      }
      const items = await getAllPages(
        `/sites/${encodeURIComponent(state.siteId)}/lists/${encodeURIComponent(state.listId)}/items?$expand=fields&$top=500`
      );
      state.records = items.map(item => {
        const f = item.fields || {};
        return {
          id: String(fieldValue(f, "codigonc") || `NC-${item.id}`),
          title: String(fieldValue(f, "titulo") || ""),
          area: String(fieldValue(f, "area") || ""),
          description: String(fieldValue(f, "descripcion") || ""),
          responsible: personName(fieldValue(f, "responsable")),
          person: personName(fieldValue(f, "persona")),
          date: item.createdDateTime || item.lastModifiedDateTime || ""
        };
      }).sort((a, b) => new Date(b.date) - new Date(a.date));

      render();
      updateNextCode();
    } catch (error) {
      console.error(error);
      toast("No se pudieron cargar los registros: " + error.message);
    }
  }

  function nextCode() {
    const year = new Date().getFullYear();
    const prefix = `NC-${year}-`;
    const max = state.records.reduce((highest, record) => {
      const code = String(record.id || "");
      if (!code.startsWith(prefix)) return highest;
      const number = Number(code.slice(prefix.length));
      return Number.isFinite(number) ? Math.max(highest, number) : highest;
    }, 0);
    return `${prefix}${String(max + 1).padStart(4, "0")}`;
  }

  function updateNextCode() {
    if ($("codigonc")) $("codigonc").value = nextCode();
  }

  function render() {
    const records = state.records;
    $("stat-total").textContent = records.length;
    const now = new Date();
    const month = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}`;
    $("stat-month").textContent = records.filter(r => String(r.date).startsWith(month)).length;
    $("stat-areas").textContent = new Set(records.map(r => r.area).filter(Boolean)).size;
    const week = new Date();
    week.setDate(week.getDate() - 7);
    $("stat-week").textContent = records.filter(r => r.date && new Date(r.date) >= week).length;

    const counts = {};
    records.forEach(r => counts[r.area || "Sin área"] = (counts[r.area || "Sin área"] || 0) + 1);
    const max = Math.max(1, ...Object.values(counts));
    $("area-breakdown").innerHTML = Object.entries(counts)
      .sort((a, b) => b[1] - a[1])
      .map(([name, n]) => `<div class="area-row"><div class="area-label"><span>${escapeHTML(name)}</span><strong>${n}</strong></div><div class="bar-track"><i style="width:${n / max * 100}%"></i></div></div>`)
      .join("") || '<div class="empty-state compact">Aún no hay registros.</div>';

    $("recent-list").innerHTML = records.slice(0, 4).map(r =>
      `<div class="recent-item"><span class="recent-mark">${escapeHTML(initials(r.person))}</span><div><strong>${escapeHTML(r.title)}</strong><small>${escapeHTML(r.area)} · ${dateLabel(r.date)}</small></div><span class="recent-code">${escapeHTML(r.id)}</span></div>`
    ).join("") || '<div class="empty-state compact">Aún no hay actividad.</div>';

    $("dashboard-table").innerHTML = records.slice(0, 5).map(r =>
      `<tr><td><span class="code">${escapeHTML(r.id)}</span></td><td>${dateLabel(r.date)}</td><td><strong>${escapeHTML(r.title)}</strong></td><td>${escapeHTML(r.area)}</td><td>${escapeHTML(r.person)}</td><td>${escapeHTML(r.responsible)}</td></tr>`
    ).join("") || '<tr><td colspan="6" class="empty-cell">Todavía no hay registros.</td></tr>';

    const areas = [...new Set(records.map(r => r.area).filter(Boolean))].sort();
    $("area-filter").innerHTML = '<option value="">Todas las áreas</option>' +
      areas.map(a => `<option value="${escapeHTML(a)}">${escapeHTML(a)}</option>`).join("");
    const years = [...new Set(records.map(r => r.date ? String(new Date(r.date).getFullYear()) : "").filter(Boolean))].sort().reverse();
    $("year-filter").innerHTML = '<option value="">Todos los años</option>' +
      years.map(y => `<option value="${y}">${y}</option>`).join("");
    renderTable();
  }

  function renderTable() {
    const q = $("search-input").value.toLowerCase().trim();
    const area = $("area-filter").value;
    const year = $("year-filter").value;
    const list = state.records.filter(r =>
      (!area || r.area === area) &&
      (!year || (r.date && String(new Date(r.date).getFullYear()) === year)) &&
      [r.id, r.title, r.description, r.person, r.responsible, r.area].join(" ").toLowerCase().includes(q)
    );
    $("result-count").textContent = `${list.length} ${list.length === 1 ? "registro" : "registros"}`;
    $("records-empty").classList.toggle("hidden", list.length > 0);
    $("records-table").innerHTML = list.map(r =>
      `<tr><td><span class="code">${escapeHTML(r.id)}</span></td><td>${dateLabel(r.date)}</td><td><strong>${escapeHTML(r.title)}</strong><small class="table-description">${escapeHTML(r.description)}</small></td><td><span class="area-pill">${escapeHTML(r.area)}</span></td><td>${escapeHTML(r.person)}</td><td>${escapeHTML(r.responsible)}</td></tr>`
    ).join("");
  }

  ["search-input", "area-filter", "year-filter"].forEach(id =>
    $(id).addEventListener("input", renderTable)
  );
  $("clear-filters").addEventListener("click", () => {
    $("search-input").value = "";
    $("area-filter").value = "";
    $("year-filter").value = "";
    renderTable();
  });

  // ---------- Evidencias ----------
  function renderEvidence() {
    $("evidence-list").innerHTML = state.evidence.map((file, i) =>
      `<li class="evidence-item"><span class="evidence-name" title="${escapeHTML(file.name)}">${escapeHTML(file.name)}</span><small>${formatSize(file.size)}</small><button type="button" class="evidence-remove" data-index="${i}" aria-label="Quitar ${escapeHTML(file.name)}">✕</button></li>`
    ).join("");
    $("evidence-count").textContent = `${state.evidence.length} / ${MAX_FILES} archivos`;
  }

  function addEvidence(fileList) {
    const files = Array.from(fileList || []);
    for (const file of files) {
      if (state.evidence.length >= MAX_FILES) {
        toast(`Máximo ${MAX_FILES} archivos por registro.`);
        break;
      }
      if (file.size > MAX_FILE_MB * 1024 * 1024) {
        toast(`"${file.name}" supera los ${MAX_FILE_MB} MB.`);
        continue;
      }
      if (state.evidence.some(f => f.name === file.name && f.size === file.size)) continue;
      state.evidence.push(file);
    }
    renderEvidence();
  }

  $("evidence").addEventListener("change", (event) => {
    addEvidence(event.target.files);
    event.target.value = "";
  });

  const dropZone = $("file-drop");
  ["dragenter", "dragover"].forEach(type =>
    dropZone.addEventListener(type, (event) => {
      event.preventDefault();
      dropZone.classList.add("dragover");
    })
  );
  ["dragleave", "drop"].forEach(type =>
    dropZone.addEventListener(type, (event) => {
      event.preventDefault();
      dropZone.classList.remove("dragover");
    })
  );
  dropZone.addEventListener("drop", (event) => addEvidence(event.dataTransfer?.files));

  $("evidence-list").addEventListener("click", (event) => {
    const btn = event.target.closest(".evidence-remove");
    if (!btn) return;
    state.evidence.splice(Number(btn.dataset.index), 1);
    renderEvidence();
  });

  async function ensureFolder(parent, name) {
    const ref = parent ? `root:/${encodePath(parent)}:` : "root";
    try {
      await graph(`/sites/${encodeURIComponent(state.siteId)}/drive/${ref}/children`, {
        method: "POST",
        body: JSON.stringify({ name, folder: {}, "@microsoft.graph.conflictBehavior": "fail" })
      });
    } catch (error) {
      // 409 = la carpeta ya existe; es correcto seguir
      if (!String(error.message).includes("(409)")) throw error;
    }
  }

  async function uploadFile(folderPath, file) {
    const itemPath = `root:/${encodePath(folderPath)}/${encodeURIComponent(file.name)}`;
    const base = `/sites/${encodeURIComponent(state.siteId)}/drive/${itemPath}`;

    if (file.size <= SIMPLE_UPLOAD_MAX) {
      await graph(`${base}:/content`, { method: "PUT", body: file });
      return;
    }

    // Archivos grandes: sesión de carga por fragmentos
    const session = await graph(`${base}:/createUploadSession`, {
      method: "POST",
      body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "replace" } })
    });
    for (let start = 0; start < file.size; start += CHUNK_SIZE) {
      const end = Math.min(start + CHUNK_SIZE, file.size) - 1;
      const response = await fetch(session.uploadUrl, {
        method: "PUT",
        headers: { "Content-Range": `bytes ${start}-${end}/${file.size}` },
        body: file.slice(start, end + 1)
      });
      if (!response.ok && response.status !== 202) {
        throw new Error(`Subida fallida (${response.status})`);
      }
    }
  }

  // Sube todas las evidencias a Evidencias NC/<código>/ y devuelve el enlace a la carpeta
  async function uploadEvidenceFolder(code, files) {
    const root = config.graph.evidenceFolder;
    const folder = `${root}/${code}`;
    const errors = [];

    await ensureFolder(null, root);
    await ensureFolder(root, code);

    for (const file of files) {
      try {
        await uploadFile(folder, file);
      } catch (error) {
        console.error(error);
        errors.push(`${file.name}: ${error.message}`);
      }
    }

    const info = await graph(
      `/sites/${encodeURIComponent(state.siteId)}/drive/root:/${encodePath(folder)}?$select=webUrl`
    );
    return { url: info?.webUrl || "", errors };
  }

  // ---------- Registro ----------
  $("nc-form").addEventListener("submit", async event => {
    event.preventDefault();
    const form = event.currentTarget;
    const button = $("submit-button");
    const message = $("form-message");
    if (!form.reportValidity()) return;

    button.disabled = true;
    button.textContent = "Guardando...";
    message.textContent = "";

    try {
      if (!state.account) throw new Error("Primero inicia sesión con tu cuenta Microsoft.");
      if (!state.siteId || !state.listId || !Object.keys(state.columns).length) {
        await resolveSharePoint();
      }

      const code = nextCode();
      const values = {
        titulo: $("title").value.trim(),
        codigonc: code,
        area: $("area").value.trim(),
        descripcion: $("description").value.trim()
      };
      const personaName = $("persona").value.trim();
      const responsableName = $("responsable").value.trim();

      const fields = {};
      for (const [key, value] of Object.entries(values)) {
        const internalName = state.columns[key];
        if (!internalName) throw new Error(`No está configurada la columna ${key}.`);
        fields[internalName] = value;
      }

      // Columnas Persona/Grupo: se envían con su LookupId
      const personaId = await resolvePersonLookupId("persona", "Persona");
      const responsableId = await resolvePersonLookupId("responsable", "Responsable");
      fields[`${state.columns.persona}LookupId`] = personaId;
      fields[`${state.columns.responsable}LookupId`] = responsableId;

      const created = await graph(
        `/sites/${encodeURIComponent(state.siteId)}/lists/${encodeURIComponent(state.listId)}/items`,
        {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ fields })
        }
      );

      // Evidencias
      const failedFiles = [];
      if (state.evidence.length) {
        try {
          const { url, errors } = await uploadEvidenceFolder(code, state.evidence);
          failedFiles.push(...errors);
          if (url && state.columns.evidencia) {
            await graph(
              `/sites/${encodeURIComponent(state.siteId)}/lists/${encodeURIComponent(state.listId)}/items/${created.id}/fields`,
              {
                method: "PATCH",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ [state.columns.evidencia]: url })
              }
            );
          }
        } catch (error) {
          console.error(error);
          failedFiles.push(`Evidencias: ${error.message}`);
        }
      }

      state.records.unshift({
        id: code,
        title: values.titulo,
        area: values.area,
        description: values.descripcion,
        responsible: responsableName,
        person: personaName,
        date: created?.createdDateTime || new Date().toISOString()
      });

      form.reset();
      state.evidence = [];
      renderEvidence();
      $("date").value = todayISO();
      $("description-count").textContent = "0";
      $("persona").value = state.currentUser || "";
      updateNextCode();
      render();
      showView("dashboard");

      if (failedFiles.length) {
        message.textContent = `No conformidad ${code} registrada, pero hubo errores con las evidencias: ${failedFiles.join(" | ")}`;
        toast("Registro guardado con errores en evidencias. Revisa la consola.");
      } else if (!state.columns.evidencia) {
        toast(`No conformidad ${code} registrada. Agrega la columna "Evidencias" para guardar el enlace.`);
      } else {
        toast(`No conformidad ${code} registrada correctamente en SharePoint.`);
      }
    } catch (error) {
      console.error(error);
      message.textContent = error.message;
      toast("No se pudo guardar: " + error.message);
    } finally {
      button.disabled = false;
      button.innerHTML = 'Registrar no conformidad <span>→</span>';
    }
  });

  $("description").addEventListener("input", event => {
    $("description-count").textContent = event.target.value.length;
  });

  (async () => {
    try {
      await initMicrosoft();
      await loadRecords();
      updateNextCode();
    } catch (error) {
      console.error(error);
      $("connection-label").textContent = "Error de conexión";
      toast(error.message);
    }
  })();
})();
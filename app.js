(() => {
  "use strict";

  const $ = (id) => document.getElementById(id);
  const config = window.APP_CONFIG;
  const MAX_FILES = 10;
  const MAX_FILE_MB = 25;
  const SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024;   // Graph: subida simple hasta 4 MB
  const CHUNK_SIZE = 5 * 1024 * 1024;          // múltiplo de 320 KiB
  const IMAGE_RE = /\.(png|jpe?g|gif|webp|bmp)$/i;
  const PDF_RE = /\.pdf$/i;

  const state = {
    records: [],
    account: null,
    siteId: null,
    listId: null,
    columns: {},
    currentUser: "",
    evidence: [],          // File[] pendientes de subir
    detailCode: null,      // código del registro abierto
    detailFiles: [],       // evidencias del registro abierto
    viewerIndex: 0,
    contentCache: new Map(), // clave -> blob URL
    blobUrls: new Set()
  };

  // ---------- Utilidades ----------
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
    if (!bytes) return "0 KB";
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
    clearTimeout(toast._t);
    toast._t = setTimeout(() => el.classList.remove("show"), 3800);
  };

  $("date").value = todayISO();
  $("today-label").textContent = new Date().toLocaleDateString("es-PE", {
    weekday: "long", day: "numeric", month: "long", year: "numeric"
  });

  // ---------- Navegación ----------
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

  // ---------- Autenticación ----------
  let msalApp = null;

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

  // Descarga binaria (imágenes, PDF) con el token de la sesión
  async function graphBlob(path) {
    const token = await getToken();
    const url = path.startsWith("https://")
      ? path
      : `https://graph.microsoft.com/v1.0${path}`;
    const response = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
    if (!response.ok) throw new Error(`Microsoft Graph (${response.status})`);
    return response.blob();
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

  // ---------- Resolución de SharePoint ----------
  async function resolveSharePoint() {
    const siteUrl = new URL(config.graph.siteUrl);
    const sitePath = siteUrl.pathname.replace(/\/$/, "");
    const site = await graph(`/sites/${siteUrl.hostname}:${sitePath}`);
    state.siteId = site.id;

    const lists = await getAllPages(
      `/sites/${encodeURIComponent(state.siteId)}/lists?$select=id,displayName&$top=200`
    );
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
      persona: ["persona", "personap"]
    };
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

  // ---------- Inicialización de sesión ----------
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

  // ---------- Carga de registros ----------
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
          itemId: item.id,
          id: String(fieldValue(f, "codigonc") || `NC-${item.id}`),
          title: String(fieldValue(f, "titulo") || ""),
          area: String(fieldValue(f, "area") || ""),
          description: String(fieldValue(f, "descripcion") || ""),
          responsible: String(fieldValue(f, "responsable") || ""),
          person: String(fieldValue(f, "persona") || ""),
          hasEvidence: Boolean(fieldValue(f, "evidencia")),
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

  // ---------- Renderizado ----------
  function dashboardRow(r) {
    return `<tr class="clickable" tabindex="0" data-code="${escapeHTML(r.id)}">
      <td><span class="code">${escapeHTML(r.id)}</span></td>
      <td>${dateLabel(r.date)}</td>
      <td><strong>${escapeHTML(r.title)}</strong></td>
      <td>${escapeHTML(r.area)}</td>
      <td>${escapeHTML(r.person)}</td>
      <td>${escapeHTML(r.responsible)}</td>
    </tr>`;
  }

  function recordRow(r) {
    const evidence = r.hasEvidence
      ? '<span class="evi-badge">● Con evidencia</span>'
      : '<span class="muted">Sin evidencia</span>';
    return `<tr class="clickable" tabindex="0" data-code="${escapeHTML(r.id)}">
      <td><span class="code">${escapeHTML(r.id)}</span></td>
      <td>${dateLabel(r.date)}</td>
      <td><strong>${escapeHTML(r.title)}</strong></td>
      <td><span class="area-pill">${escapeHTML(r.area || "—")}</span></td>
      <td>${escapeHTML(r.person || "—")}</td>
      <td>${escapeHTML(r.responsible || "—")}</td>
      <td class="desc-cell" title="${escapeHTML(r.description)}">${escapeHTML(r.description || "—")}</td>
      <td>${evidence}</td>
    </tr>`;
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

    $("dashboard-table").innerHTML = records.slice(0, 5).map(dashboardRow).join("")
      || '<tr><td colspan="6" class="empty-cell">Todavía no hay registros.</td></tr>';

    const areas = [...new Set(records.map(r => r.area).filter(Boolean))].sort();
    const currentArea = $("area-filter").value;
    $("area-filter").innerHTML = '<option value="">Todas las áreas</option>' +
      areas.map(a => `<option value="${escapeHTML(a)}">${escapeHTML(a)}</option>`).join("");
    $("area-filter").value = currentArea;

    const years = [...new Set(records.map(r => r.date ? String(new Date(r.date).getFullYear()) : "").filter(Boolean))].sort().reverse();
    const currentYear = $("year-filter").value;
    $("year-filter").innerHTML = '<option value="">Todos los años</option>' +
      years.map(y => `<option value="${y}">${y}</option>`).join("");
    $("year-filter").value = currentYear;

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
    $("records-table").innerHTML = list.map(recordRow).join("");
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

  // ---------- Evidencias: carga de archivos en el formulario ----------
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

  // ---------- Evidencias: subida a SharePoint ----------
  async function ensureFolder(parent, name) {
    const ref = parent ? `root:/${encodePath(parent)}:` : "root";
    try {
      await graph(`/sites/${encodeURIComponent(state.siteId)}/drive/${ref}/children`, {
        method: "POST",
        body: JSON.stringify({ name, folder: {}, "@microsoft.graph.conflictBehavior": "fail" })
      });
    } catch (error) {
      if (!String(error.message).includes("(409)")) throw error;   // 409 = ya existe
    }
  }

  async function uploadFile(folderPath, file) {
    const itemPath = `root:/${encodePath(folderPath)}/${encodeURIComponent(file.name)}`;
    const base = `/sites/${encodeURIComponent(state.siteId)}/drive/${itemPath}`;

    if (file.size <= SIMPLE_UPLOAD_MAX) {
      await graph(`${base}:/content`, { method: "PUT", body: file });
      return;
    }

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

  // ---------- Evidencias: consulta y visualización ----------
  const folderPath = (code) => `${config.graph.evidenceFolder}/${code}`;

  async function listEvidence(code) {
    try {
      const data = await graph(
        `/sites/${encodeURIComponent(state.siteId)}/drive/root:/${encodePath(folderPath(code))}:/children?$select=id,name,size,file&$top=200`
      );
      return (data.value || [])
        .filter(item => item.file)
        .map(item => ({
          id: item.id,
          name: item.name,
          size: item.size || 0,
          isImage: IMAGE_RE.test(item.name),
          isPdf: PDF_RE.test(item.name)
        }));
    } catch (error) {
      if (String(error.message).includes("(404)")) return [];   // sin carpeta = sin evidencias
      throw error;
    }
  }

  function blobUrl(blob) {
    const url = URL.createObjectURL(blob);
    state.blobUrls.add(url);
    return url;
  }

  function releaseBlobs() {
    state.blobUrls.forEach(url => URL.revokeObjectURL(url));
    state.blobUrls.clear();
    state.contentCache.clear();
  }

  async function contentUrl(file) {
    const key = `full:${file.id}`;
    if (state.contentCache.has(key)) return state.contentCache.get(key);
    const blob = await graphBlob(
      `/sites/${encodeURIComponent(state.siteId)}/drive/items/${file.id}/content`
    );
    const url = blobUrl(blob);
    state.contentCache.set(key, url);
    return url;
  }

  async function thumbUrl(file) {
    const key = `thumb:${file.id}`;
    if (state.contentCache.has(key)) return state.contentCache.get(key);
    try {
      const blob = await graphBlob(
        `/sites/${encodeURIComponent(state.siteId)}/drive/items/${file.id}/thumbnails/0/medium/content`
      );
      const url = blobUrl(blob);
      state.contentCache.set(key, url);
      return url;
    } catch {
      return contentUrl(file);   // si no hay miniatura, usa el archivo completo
    }
  }

  // ---------- Modal de detalle ----------
  function syncBodyLock() {
    const open = $("detail-modal").classList.contains("open") || $("viewer").classList.contains("open");
    document.body.classList.toggle("modal-open", open);
  }

  async function openDetail(code) {
    const rec = state.records.find(r => r.id === code);
    if (!rec) return;

    state.detailCode = code;
    state.detailFiles = [];
    $("detail-code").textContent = rec.id;
    $("detail-title").textContent = rec.title || "Sin título";
    $("detail-fields").innerHTML = [
      ["Fecha de registro", dateLabel(rec.date)],
      ["Área", rec.area],
      ["Persona", rec.person],
      ["Responsable", rec.responsible]
    ].map(([label, value]) =>
      `<div class="dl-item"><dt>${label}</dt><dd>${escapeHTML(value || "—")}</dd></div>`
    ).join("");
    $("detail-description").textContent = rec.description || "Sin descripción";
    $("detail-evidence").innerHTML = '<div class="evidence-loading">Cargando evidencias…</div>';

    $("detail-modal").classList.add("open");
    $("detail-modal").setAttribute("aria-hidden", "false");
    syncBodyLock();
    $("detail-modal").querySelector(".modal-close").focus();

    try {
      const files = await listEvidence(code);
      if (state.detailCode !== code) return;
      state.detailFiles = files;
      renderGallery(code, files);
    } catch (error) {
      console.error(error);
      if (state.detailCode === code) {
        $("detail-evidence").innerHTML = `<div class="evidence-empty">No se pudieron cargar las evidencias: ${escapeHTML(error.message)}</div>`;
      }
    }
  }

  function renderGallery(code, files) {
    const box = $("detail-evidence");
    if (!files.length) {
      box.innerHTML = '<div class="evidence-empty">Esta no conformidad no tiene evidencias adjuntas.</div>';
      return;
    }
    box.innerHTML = `<div class="gallery">${files.map((f, i) => `
      <button class="gallery-card" type="button" data-index="${i}" aria-label="Ver ${escapeHTML(f.name)}">
        <span class="gallery-thumb" id="thumb-${i}">
          ${f.isImage
            ? '<span class="thumb-loading"></span>'
            : `<span class="file-icon">${f.isPdf ? "PDF" : "ARCHIVO"}</span>`}
        </span>
        <span class="gallery-name" title="${escapeHTML(f.name)}">${escapeHTML(f.name)}</span>
        <small>${formatSize(f.size)}</small>
      </button>`).join("")}</div>`;

    files.forEach((f, i) => { if (f.isImage) loadThumb(code, f, i); });
  }

  async function loadThumb(code, file, index) {
    try {
      const url = await thumbUrl(file);
      if (state.detailCode !== code) return;
      const el = $(`thumb-${index}`);
      if (el) el.innerHTML = `<img src="${url}" alt="${escapeHTML(file.name)}">`;
    } catch {
      if (state.detailCode !== code) return;
      const el = $(`thumb-${index}`);
      if (el) el.innerHTML = '<span class="file-icon">IMG</span>';
    }
  }

  function closeDetail() {
    closeViewer();
    $("detail-modal").classList.remove("open");
    $("detail-modal").setAttribute("aria-hidden", "true");
    state.detailCode = null;
    state.detailFiles = [];
    releaseBlobs();
    syncBodyLock();
  }

  // ---------- Visor de evidencias ----------
  function openViewer(index) {
    state.viewerIndex = index;
    $("viewer").classList.add("open");
    $("viewer").setAttribute("aria-hidden", "false");
    syncBodyLock();
    showViewerItem(index);
  }

  function closeViewer() {
    $("viewer").classList.remove("open");
    $("viewer").setAttribute("aria-hidden", "true");
    $("viewer-body").innerHTML = "";
    $("viewer-download").removeAttribute("href");
    syncBodyLock();
  }

  async function showViewerItem(index) {
    const files = state.detailFiles;
    const file = files[index];
    if (!file) return;

    state.viewerIndex = index;
    $("viewer-name").textContent = file.name;
    $("viewer-count").textContent = `${index + 1} de ${files.length} · ${formatSize(file.size)}`;
    $("viewer-prev").disabled = index === 0;
    $("viewer-next").disabled = index === files.length - 1;
    $("viewer-download").removeAttribute("href");

    const body = $("viewer-body");
    body.innerHTML = '<div class="viewer-loading"><span class="thumb-loading"></span><span>Cargando archivo…</span></div>';

    try {
      const url = await contentUrl(file);
      if (state.viewerIndex !== index || !$("viewer").classList.contains("open")) return;

      const dl = $("viewer-download");
      dl.href = url;
      dl.download = file.name;

      if (file.isImage) {
        body.innerHTML = `<img class="viewer-img" src="${url}" alt="${escapeHTML(file.name)}">`;
      } else if (file.isPdf) {
        body.innerHTML = `<iframe class="viewer-frame" src="${url}" title="${escapeHTML(file.name)}"></iframe>`;
      } else {
        body.innerHTML = `<div class="viewer-fallback"><p>Este tipo de archivo no tiene vista previa.</p><a class="viewer-btn" href="${url}" download="${escapeHTML(file.name)}">Descargar archivo</a></div>`;
      }
    } catch (error) {
      console.error(error);
      if (state.viewerIndex === index) {
        body.innerHTML = `<div class="viewer-fallback"><p>No se pudo cargar el archivo.</p><small>${escapeHTML(error.message)}</small></div>`;
      }
    }
  }

  // ---------- Eventos de modales y tablas ----------
  $("viewer-prev").addEventListener("click", () => showViewerItem(state.viewerIndex - 1));
  $("viewer-next").addEventListener("click", () => showViewerItem(state.viewerIndex + 1));

  document.querySelectorAll("[data-close]").forEach(el =>
    el.addEventListener("click", () => {
      if (el.dataset.close === "viewer") closeViewer();
      else closeDetail();
    })
  );

  $("viewer-stage").addEventListener("click", (event) => {
    if (event.target === event.currentTarget || event.target.id === "viewer-body") closeViewer();
  });

  $("detail-evidence").addEventListener("click", (event) => {
    const card = event.target.closest(".gallery-card");
    if (card) openViewer(Number(card.dataset.index));
  });

  function onRowActivate(event) {
    const row = event.target.closest("tr[data-code]");
    if (row) openDetail(row.dataset.code);
  }
  $("records-table").addEventListener("click", onRowActivate);
  $("dashboard-table").addEventListener("click", onRowActivate);
  [$("records-table"), $("dashboard-table")].forEach(tbody =>
    tbody.addEventListener("keydown", (event) => {
      if (event.key === "Enter") onRowActivate(event);
    })
  );

  document.addEventListener("keydown", (event) => {
    if ($("viewer").classList.contains("open")) {
      if (event.key === "Escape") closeViewer();
      if (event.key === "ArrowLeft" && state.viewerIndex > 0) showViewerItem(state.viewerIndex - 1);
      if (event.key === "ArrowRight" && state.viewerIndex < state.detailFiles.length - 1) {
        showViewerItem(state.viewerIndex + 1);
      }
    } else if ($("detail-modal").classList.contains("open") && event.key === "Escape") {
      closeDetail();
    }
  });

  // ---------- Registro de nueva no conformidad ----------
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
        descripcion: $("description").value.trim(),
        responsable: $("responsable").value.trim(),
        persona: $("persona").value.trim()
      };

      const fields = {};
      for (const [key, value] of Object.entries(values)) {
        const internalName = state.columns[key];
        if (!internalName) throw new Error(`No está configurada la columna ${key}.`);
        fields[internalName] = value;
      }

      const created = await graph(
        `/sites/${encodeURIComponent(state.siteId)}/lists/${encodeURIComponent(state.listId)}/items`,
        {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ fields })
        }
      );

      const failedFiles = [];
      let hasEvidence = false;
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
          hasEvidence = state.evidence.length > errors.length;
        } catch (error) {
          console.error(error);
          failedFiles.push(`Evidencias: ${error.message}`);
        }
      }

      state.records.unshift({
        itemId: created.id,
        id: code,
        title: values.titulo,
        area: values.area,
        description: values.descripcion,
        responsible: values.responsable,
        person: values.persona,
        hasEvidence,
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

  // ---------- Arranque ----------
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
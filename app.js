(() => {
  "use strict";

  const $ = (id) => document.getElementById(id);
  const config = window.APP_CONFIG;
  const MAX_FILES = 10;
  const MAX_FILE_MB = 25;
  const SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024;   // Graph: subida simple hasta 4 MB
  const CHUNK_SIZE = 5 * 1024 * 1024;          // múltiplo de 320 KiB
  const EVIDENCE_ROOT_FOLDER = config?.graph?.evidenceFolder || "EvidenciasNC";

  // Correos autorizados para ver el menú lateral completo (Panel general y Registros)
  const FULL_ACCESS_EMAILS = new Set([
    "soporte1@alferza.pe",
    "soporte@alferza.pe",
    "procesos@alferza.pe"
  ]);

  const state = {
    records: [],
    account: null,
    siteId: null,
    listId: null,
    columns: {},
    columnTypes: {},
    currentUser: "",
    currentEmail: "",
    hasFullAccess: false,
    evidence: [],       // File[] seleccionados en el formulario
    lightbox: {
      items: [],
      index: 0,
      recordCode: ""
    }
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

  const encodePath = (p) => p.split("/").filter(Boolean).map(encodeURIComponent).join("/");

  const isImageName = (nameOrUrl = "") => {
    const clean = String(nameOrUrl).split("?")[0].toLowerCase();
    return /\.(jpg|jpeg|png|gif|webp|bmp|svg|avif)$/i.test(clean);
  };

  const toast = (message) => {
    const el = $("toast");
    if (!el) return;
    el.textContent = message;
    el.classList.add("show");
    setTimeout(() => el.classList.remove("show"), 3800);
  };

  // ---------- Permisos de barra lateral según correo ----------
  function checkEmailPermission(...candidates) {
    return candidates.some(email =>
      FULL_ACCESS_EMAILS.has(String(email || "").trim().toLowerCase())
    );
  }

  function applyRolePermissions() {
    document.querySelectorAll('[data-admin-only="true"]').forEach(el => {
      el.classList.toggle("role-hidden", !state.hasFullAccess);
    });

    // Si no tiene acceso completo, forzar vista de "Nueva no conformidad"
    if (!state.hasFullAccess) {
      showView("new");
    }
  }

  $("date").value = todayISO();
  $("today-label").textContent = new Date().toLocaleDateString("es-PE", {
    weekday: "long", day: "numeric", month: "long", year: "numeric"
  });

  function showView(view) {
    // Bloquear acceso a dashboard o records si el usuario no está en la lista permitida
    const targetView = (!state.hasFullAccess && view !== "new") ? "new" : view;

    document.querySelectorAll(".view").forEach(el =>
      el.classList.toggle("active", el.id === `view-${targetView}`)
    );
    document.querySelectorAll(".nav-link").forEach(el =>
      el.classList.toggle("active", el.dataset.view === targetView)
    );
    $("breadcrumb-current").textContent = ({
      dashboard: "Panel general",
      records: "Registros",
      new: "Nueva no conformidad"
    })[targetView] || "Nueva no conformidad";
    $("sidebar").classList.remove("open");

    if (targetView === "new") {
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
  $("cancel-form").addEventListener("click", () => {
    if (state.hasFullAccess) {
      showView("dashboard");
    } else {
      $("nc-form").reset();
      state.evidence = [];
      renderEvidence();
      $("description-count").textContent = "0";
      $("date").value = todayISO();
      updateNextCode();
      if ($("persona") && state.currentUser) $("persona").value = state.currentUser;
    }
  });
  $("mobile-menu").addEventListener("click", () => $("sidebar").classList.toggle("open"));
  $("refresh-button").addEventListener("click", loadRecords);

  // Aplicar estado inicial restringido antes de autenticar
  applyRolePermissions();

  let msalApp = null;

  // ---------- Tokens ----------
  async function getToken() {
    if (!state.account) throw new Error("Inicia sesión con tu cuenta Microsoft.");
    const request = { scopes: config.scopes, account: state.account };
    try {
      const result = await msalApp.acquireTokenSilent(request);
      return result.accessToken;
    } catch (error) {
      if (error && (
        error.name === "InteractionRequiredAuthError" ||
        error.errorCode === "interaction_required" ||
        error.errorCode === "consent_required"
      )) {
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

    const isBinary = options.body instanceof Blob || options.body instanceof ArrayBuffer || ArrayBuffer.isView(options.body);

    const response = await fetch(url, {
      ...options,
      headers: {
        Authorization: `Bearer ${token}`,
        ...(options.body && !isBinary ? { "Content-Type": "application/json" } : {}),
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
      `/sites/${encodeURIComponent(state.siteId)}/lists?$select=id,displayName&$top=200`
    );
    const wantedList = normalize(config.graph.listName);
    const list = lists.find(item => normalize(item.displayName) === wantedList);
    if (!list) {
      throw new Error(`No se encontró la lista "${config.graph.listName}" en ${config.graph.siteUrl}. Verifica el nombre de la lista.`);
    }
    state.listId = list.id;

    const columns = await getAllPages(
      `/sites/${encodeURIComponent(state.siteId)}/lists/${encodeURIComponent(state.listId)}/columns?$top=200`
    );

    const aliases = {
      titulo: ["titulo", "title"],
      codigonc: ["codigonc"],
      area: ["area"],
      descripcion: ["descripcion"],
      responsable: ["responsable1", "responsable"],
      persona: ["personap", "persona"]
    };
    const optional = {
      evidencia: ["evidencias", "evidencia", "adjuntos"]
    };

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
      state.columnTypes[key] = column.hyperlinkOrPicture ? "hyperlink" : "text";
    }

    for (const [key, candidates] of Object.entries(optional)) {
      const column = columns.find(c =>
        candidates.includes(normalize(c.displayName)) ||
        candidates.includes(normalize(c.name))
      );
      state.columns[key] = column ? column.name : null;
      state.columnTypes[key] = column?.hyperlinkOrPicture ? "hyperlink" : "text";
    }
  }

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
      state.hasFullAccess = false;
      applyRolePermissions();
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
    state.currentEmail = (me.mail || me.userPrincipalName || state.account.username || "").trim().toLowerCase();

    // Evaluar si el usuario conectado está en la lista de correos con acceso completo
    state.hasFullAccess = checkEmailPermission(
      state.account.username,
      me.mail,
      me.userPrincipalName
    );
    applyRolePermissions();
    if (state.hasFullAccess) {
      showView("dashboard");
    }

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

  // ---------- Parseo y carga de evidencias ----------
  function parseEvidencesFromField(rawValue) {
    if (!rawValue) return [];

    // Si es columna tipo Hyperlink/Picture en SharePoint ({ Url, Description })
    if (typeof rawValue === "object" && !Array.isArray(rawValue)) {
      const url = rawValue.Url || rawValue.url || "";
      if (!url) return [];
      const name = rawValue.Description || decodeURIComponent(url.split("/").pop().split("?")[0]) || "Evidencia";
      return [{ name, url, previewUrl: url, isImage: isImageName(name) || isImageName(url) }];
    }

    const str = String(rawValue).trim();
    if (!str) return [];

    // Si es JSON guardado por esta app
    if (str.startsWith("[")) {
      try {
        const arr = JSON.parse(str);
        if (Array.isArray(arr)) {
          return arr.filter(x => x && (x.url || x.Url)).map(x => {
            const url = x.url || x.Url;
            const name = x.name || decodeURIComponent(url.split("/").pop().split("?")[0]) || "Evidencia";
            return {
              name,
              url,
              previewUrl: x.previewUrl || url,
              isImage: typeof x.isImage === "boolean" ? x.isImage : (isImageName(name) || isImageName(url))
            };
          });
        }
      } catch {
        // continúa al parseo por líneas
      }
    }

    // Si son URLs separadas por salto de línea o coma
    return str
      .split(/[\n,]+/)
      .map(s => s.trim())
      .filter(s => /^https?:\/\//i.test(s))
      .map(url => {
        const name = decodeURIComponent(url.split("/").pop().split("?")[0]) || "Evidencia";
        return { name, url, previewUrl: url, isImage: isImageName(name) || isImageName(url) };
      });
  }

  // Obtiene también los archivos reales de la carpeta Drive del registro
  async function fetchDriveEvidencesByFolder() {
    const map = new Map();
    if (!state.siteId) return map;

    try {
      const folders = await getAllPages(
        `/sites/${encodeURIComponent(state.siteId)}/drive/root:/${encodePath(EVIDENCE_ROOT_FOLDER)}:/children?$select=id,name,folder&$top=500`
      );

      await Promise.all(
        folders.filter(f => f.folder).map(async (folder) => {
          try {
            const files = await getAllPages(
              `/sites/${encodeURIComponent(state.siteId)}/drive/items/${encodeURIComponent(folder.id)}/children?$select=id,name,webUrl,@microsoft.graph.downloadUrl&$expand=thumbnails&$top=50`
            );
            const parsedFiles = files.map(file => {
              const thumb = file.thumbnails?.[0]?.large?.url || file.thumbnails?.[0]?.medium?.url || "";
              const downloadUrl = file["@microsoft.graph.downloadUrl"] || "";
              const isImg = isImageName(file.name);
              return {
                name: file.name,
                url: file.webUrl || downloadUrl,
                previewUrl: isImg ? (downloadUrl || thumb || file.webUrl) : (file.webUrl || downloadUrl),
                isImage: isImg
              };
            });
            if (parsedFiles.length) {
              map.set(folder.name, parsedFiles);
            }
          } catch {
            // ignorar carpeta individual inaccesible
          }
        })
      );
    } catch {
      // Si aún no existe la carpeta EvidenciasNC en Drive, no interrumpe la carga
    }
    return map;
  }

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

      const [items, driveEvidenceMap] = await Promise.all([
        getAllPages(
          `/sites/${encodeURIComponent(state.siteId)}/lists/${encodeURIComponent(state.listId)}/items?$expand=fields&$top=500`
        ),
        state.hasFullAccess ? fetchDriveEvidencesByFolder() : Promise.resolve(new Map())
      ]);

      state.records = items.map(item => {
        const f = item.fields || {};
        const code = String(fieldValue(f, "codigonc") || `NC-${item.id}`);
        const fieldEvidences = parseEvidencesFromField(fieldValue(f, "evidencia"));
        const folderEvidences = driveEvidenceMap.get(code) || [];

        const merged = [...folderEvidences];
        fieldEvidences.forEach(fe => {
          if (!merged.some(m => m.name === fe.name || m.url === fe.url)) {
            merged.push(fe);
          }
        });

        return {
          itemId: item.id,
          id: code,
          title: String(fieldValue(f, "titulo") || ""),
          area: String(fieldValue(f, "area") || ""),
          description: String(fieldValue(f, "descripcion") || ""),
          responsible: String(fieldValue(f, "responsable") || ""),
          person: String(fieldValue(f, "persona") || ""),
          evidences: merged,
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

  // ---------- Renderizado de celdas de Evidencia ----------
  function renderEvidenceCell(record) {
    const items = record.evidences || [];
    if (!items.length) {
      return '<span class="ev-empty">Sin evidencias</span>';
    }

    const encodedCode = encodeURIComponent(record.id);
    const htmlItems = items.map((ev, idx) => {
      if (ev.isImage) {
        return `
          <button type="button"
                  class="ev-thumb-btn"
                  data-open-evidence="${encodedCode}"
                  data-ev-index="${idx}"
                  title="Ver imagen: ${escapeHTML(ev.name)}">
            <img src="${escapeHTML(ev.previewUrl || ev.url)}"
                 alt="${escapeHTML(ev.name)}"
                 loading="lazy"
                 onerror="this.onerror=null;this.src='data:image/svg+xml;utf8,<svg xmlns=%22http://www.w3.org/2000/svg%22 width=%2244%22 height=%2244%22><rect width=%22100%25%22 height=%22100%25%22 fill=%22%23e2e8f0%22/><text x=%2250%25%22 y=%2255%25%22 font-size=%2214%22 text-anchor=%22middle%22 fill=%22%23475569%22>IMG</text></svg>';">
          </button>`;
      }
      return `
        <a class="ev-file-chip"
           href="${escapeHTML(ev.url)}"
           target="_blank"
           rel="noopener noreferrer"
           title="${escapeHTML(ev.name)}">
          📄 ${escapeHTML(ev.name)}
        </a>`;
    }).join("");

    return `<div class="evidence-thumbs">${htmlItems}</div>`;
  }

  function renderRecordRow(r, useAreaPill = false) {
    const areaHtml = useAreaPill
      ? `<span class="area-pill">${escapeHTML(r.area)}</span>`
      : escapeHTML(r.area);

    return `
      <tr>
        <td><span class="code">${escapeHTML(r.id)}</span></td>
        <td>${dateLabel(r.date)}</td>
        <td><strong>${escapeHTML(r.title)}</strong></td>
        <td><div class="desc-cell" title="${escapeHTML(r.description)}">${escapeHTML(r.description || "—")}</div></td>
        <td>${areaHtml}</td>
        <td>${escapeHTML(r.person)}</td>
        <td>${escapeHTML(r.responsible)}</td>
        <td>${renderEvidenceCell(r)}</td>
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
      .map(([name, n]) => `
        <div class="area-row">
          <div class="area-label"><span>${escapeHTML(name)}</span><strong>${n}</strong></div>
          <div class="bar-track"><i style="width:${n / max * 100}%"></i></div>
        </div>`)
      .join("") || '<div class="empty-state compact">Aún no hay registros.</div>';

    $("recent-list").innerHTML = records.slice(0, 4).map(r => `
      <div class="recent-item">
        <span class="recent-mark">${escapeHTML(initials(r.person))}</span>
        <div>
          <strong>${escapeHTML(r.title)}</strong>
          <small>${escapeHTML(r.area)} · ${dateLabel(r.date)}${r.evidences?.length ? ` · ${r.evidences.length} evid.` : ""}</small>
        </div>
        <span class="recent-code">${escapeHTML(r.id)}</span>
      </div>`
    ).join("") || '<div class="empty-state compact">Aún no hay actividad.</div>';

    $("dashboard-table").innerHTML = records.slice(0, 5)
      .map(r => renderRecordRow(r, false))
      .join("") || '<tr><td colspan="8" class="empty-cell">Todavía no hay registros.</td></tr>';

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
    $("records-table").innerHTML = list.map(r => renderRecordRow(r, true)).join("");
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

  // ---------- Lightbox Visor de Imágenes ----------
  function openLightbox(recordCode, startIndex = 0) {
    const record = state.records.find(r => r.id === recordCode);
    if (!record) return;
    const images = (record.evidences || []).filter(e => e.isImage);
    if (!images.length) return;

    const clickedItem = record.evidences[startIndex];
    const imageIndex = Math.max(0, images.findIndex(img => img.url === clickedItem?.url));

    state.lightbox = {
      items: images,
      index: imageIndex,
      recordCode: record.id
    };
    updateLightboxView();
    $("evidence-lightbox").classList.add("open");
  }

  function updateLightboxView() {
    const { items, index, recordCode } = state.lightbox;
    const current = items[index];
    if (!current) return;

    $("lightbox-title").textContent = `${recordCode} · ${current.name}`;
    $("lightbox-subtitle").textContent = `Imagen ${index + 1} de ${items.length}`;
    $("lightbox-img").src = current.previewUrl || current.url;
    $("lightbox-img").alt = current.name;
    $("lightbox-open-tab").href = current.url;

    const showNav = items.length > 1;
    $("lightbox-prev").style.display = showNav ? "block" : "none";
    $("lightbox-next").style.display = showNav ? "block" : "none";
  }

  function closeLightbox() {
    $("evidence-lightbox").classList.remove("open");
    $("lightbox-img").src = "";
  }

  document.addEventListener("click", (e) => {
    const btn = e.target.closest("[data-open-evidence]");
    if (btn) {
      const code = decodeURIComponent(btn.dataset.openEvidence);
      const idx = Number(btn.dataset.evIndex || 0);
      openLightbox(code, idx);
    }
  });

  $("lightbox-close").addEventListener("click", closeLightbox);
  $("evidence-lightbox").addEventListener("click", (e) => {
    if (e.target === $("evidence-lightbox")) closeLightbox();
  });
  $("lightbox-prev").addEventListener("click", () => {
    const len = state.lightbox.items.length;
    state.lightbox.index = (state.lightbox.index - 1 + len) % len;
    updateLightboxView();
  });
  $("lightbox-next").addEventListener("click", () => {
    const len = state.lightbox.items.length;
    state.lightbox.index = (state.lightbox.index + 1) % len;
    updateLightboxView();
  });
  document.addEventListener("keydown", (e) => {
    if (!$("evidence-lightbox").classList.contains("open")) return;
    if (e.key === "Escape") closeLightbox();
    if (e.key === "ArrowLeft") $("lightbox-prev").click();
    if (e.key === "ArrowRight") $("lightbox-next").click();
  });

  // ---------- Evidencias en el Formulario ----------
  function renderEvidence() {
    const listEl = $("evidence-list");
    $("evidence-count").textContent = `${state.evidence.length} / ${MAX_FILES} archivos`;

    listEl.innerHTML = state.evidence.map((file, idx) => {
      const isImg = file.type.startsWith("image/") || isImageName(file.name);
      const thumbHtml = isImg
        ? `<img src="${URL.createObjectURL(file)}" alt="${escapeHTML(file.name)}">`
        : `<span>📄</span>`;

      return `
        <li class="evidence-item-row">
          <div class="evidence-item-preview">
            ${thumbHtml}
            <div>
              <div class="evidence-item-name">${escapeHTML(file.name)}</div>
              <small>${formatSize(file.size)}</small>
            </div>
          </div>
          <button type="button" class="evidence-remove-btn" data-remove-ev="${idx}">Quitar</button>
        </li>`;
    }).join("");
  }

  function addFiles(fileList) {
    const incoming = Array.from(fileList || []);
    for (const file of incoming) {
      if (state.evidence.length >= MAX_FILES) {
        toast(`Máximo ${MAX_FILES} archivos permitidos.`);
        break;
      }
      if (file.size > MAX_FILE_MB * 1024 * 1024) {
        toast(`"${file.name}" supera el límite de ${MAX_FILE_MB} MB.`);
        continue;
      }
      const exists = state.evidence.some(f => f.name === file.name && f.size === file.size);
      if (!exists) {
        state.evidence.push(file);
      }
    }
    renderEvidence();
  }

  $("evidence").addEventListener("change", (e) => {
    addFiles(e.target.files);
    e.target.value = "";
  });

  $("evidence-list").addEventListener("click", (e) => {
    const btn = e.target.closest("[data-remove-ev]");
    if (!btn) return;
    const idx = Number(btn.dataset.removeEv);
    state.evidence.splice(idx, 1);
    renderEvidence();
  });

  const fileDrop = $("file-drop");
  ["dragenter", "dragover"].forEach(evt =>
    fileDrop.addEventListener(evt, (e) => {
      e.preventDefault();
      fileDrop.classList.add("dragover");
    })
  );
  ["dragleave", "drop"].forEach(evt =>
    fileDrop.addEventListener(evt, (e) => {
      e.preventDefault();
      fileDrop.classList.remove("dragover");
    })
  );
  fileDrop.addEventListener("drop", (e) => {
    if (e.dataTransfer?.files?.length) {
      addFiles(e.dataTransfer.files);
    }
  });

  // ---------- Contador de caracteres y búsqueda de personas M365 ----------
  $("description").addEventListener("input", (e) => {
    $("description-count").textContent = e.target.value.length;
  });

  let peopleTimer = null;
  async function searchPeople(term) {
    if (!state.account || term.trim().length < 2) return;
    try {
      const clean = term.trim().replace(/'/g, "''");
      const data = await graph(
        `/users?$filter=startswith(displayName,'${encodeURIComponent(clean)}') or startswith(mail,'${encodeURIComponent(clean)}')&$select=displayName,mail&$top=10`
      );
      $("people-options").innerHTML = (data.value || [])
        .map(u => `<option value="${escapeHTML(u.displayName)}">${escapeHTML(u.mail || "")}</option>`)
        .join("");
    } catch {
      // Silencioso si no hay permiso User.ReadBasic.All
    }
  }

  ["persona", "responsable"].forEach(id => {
    $(id).addEventListener("input", (e) => {
      clearTimeout(peopleTimer);
      peopleTimer = setTimeout(() => searchPeople(e.target.value), 300);
    });
  });

  // ---------- Subida de archivos a SharePoint Drive ----------
  
  // ---------- Creación y recuperación de carpetas en SharePoint ----------

  async function findOrCreateFolder(parentId, folderName) {
    const childrenPath = parentId
      ? `/sites/${encodeURIComponent(state.siteId)}/drive/items/${encodeURIComponent(parentId)}/children`
      : `/sites/${encodeURIComponent(state.siteId)}/drive/root/children`;

    const children = await getAllPages(
      `${childrenPath}?$select=id,name,folder&$top=500`
    );

    const existing = children.find(item =>
      item.folder &&
      item.name.toLowerCase() === folderName.toLowerCase()
    );

    if (existing) {
      return existing.id;
    }

    const created = await graph(childrenPath, {
      method: "POST",
      body: JSON.stringify({
        name: folderName,
        folder: {},
        "@microsoft.graph.conflictBehavior": "fail"
      })
    });

    return created.id;
  }

  async function getEvidenceFolderId(code) {
    const rootId = await findOrCreateFolder(
      null,
      EVIDENCE_ROOT_FOLDER
    );

    const recordFolderId = await findOrCreateFolder(
      rootId,
      code
    );

    return recordFolderId;
  }

  // ---------- Subida de archivos a SharePoint Drive ----------

  async function uploadEvidenceFile(code, file) {
    const safeName = file.name.replace(/[#%*:<>?/\\|]/g, "_");

    // Obtener o crear la carpeta de evidencias del registro
    const folderId = await getEvidenceFolderId(code);

    const filePath =
      `/sites/${encodeURIComponent(state.siteId)}/drive/items/${encodeURIComponent(folderId)}:/${encodeURIComponent(safeName)}`;

    // SUBIDA SIMPLE: archivos de hasta 4 MB
    if (file.size <= SIMPLE_UPLOAD_MAX) {
      const uploaded = await graph(`${filePath}:/content`, {
        method: "PUT",
        headers: {
          "Content-Type": file.type || "application/octet-stream"
        },
        body: file
      });

      return {
        name: uploaded.name || safeName,
        url: uploaded.webUrl || "",
        previewUrl:
          uploaded["@microsoft.graph.downloadUrl"] ||
          uploaded.webUrl ||
          "",
        isImage: isImageName(safeName)
      };
    }

    // SUBIDA POR FRAGMENTOS: archivos mayores de 4 MB
    const session = await graph(`${filePath}:/createUploadSession`, {
      method: "POST",
      body: JSON.stringify({
        item: {
          "@microsoft.graph.conflictBehavior": "replace",
          name: safeName
        }
      })
    });

    let offset = 0;
    let uploadedItem = null;

    while (offset < file.size) {
      const end = Math.min(offset + CHUNK_SIZE, file.size);
      const chunk = file.slice(offset, end);

      const response = await fetch(session.uploadUrl, {
        method: "PUT",
        headers: {
          "Content-Length": String(chunk.size),
          "Content-Range": `bytes ${offset}-${end - 1}/${file.size}`
        },
        body: chunk
      });

      if (!response.ok) {
        throw new Error(
          `Error al subir "${safeName}": ${response.status}`
        );
      }

      if (response.status === 200 || response.status === 201) {
        uploadedItem = await response.json();
      }

      offset = end;
    }

    return {
      name: uploadedItem?.name || safeName,
      url: uploadedItem?.webUrl || "",
      previewUrl:
        uploadedItem?.["@microsoft.graph.downloadUrl"] ||
        uploadedItem?.webUrl ||
        "",
      isImage: isImageName(safeName)
    };
  }


  // ---------- Envío del formulario ----------
  $("nc-form").addEventListener("submit", async (e) => {
    e.preventDefault();
    const submitBtn = $("submit-button");
    const msgEl = $("form-message");

    if (!state.account) {
      toast("Inicia sesión con Microsoft 365 antes de registrar.");
      return;
    }

    const code = $("codigonc").value.trim() || nextCode();
    const title = $("title").value.trim();
    const description = $("description").value.trim();
    const area = $("area").value.trim();
    const person = $("persona").value.trim();
    const responsible = $("responsable").value.trim();

    if (!title || !description || !area || !person || !responsible) {
      toast("Completa todos los campos obligatorios (*).");
      return;
    }

    submitBtn.disabled = true;
    msgEl.textContent = "Guardando registro en SharePoint...";

    try {
      // 1. Subir evidencias si existen
      const uploadedEvidences = [];
      for (let i = 0; i < state.evidence.length; i++) {
        const f = state.evidence[i];
        msgEl.textContent = `Subiendo evidencia ${i + 1} de ${state.evidence.length}: ${f.name}...`;
        const uploaded = await uploadEvidenceFile(code, f);
        uploadedEvidences.push(uploaded);
      }

      // 2. Preparar campos para la lista de SharePoint
      const fields = {
        [state.columns.codigonc]: code,
        [state.columns.titulo]: title,
        [state.columns.descripcion]: description,
        [state.columns.area]: area,
        [state.columns.persona]: person,
        [state.columns.responsable]: responsible
      };

      if (state.columns.evidencia && uploadedEvidences.length) {
        if (state.columnTypes.evidencia === "hyperlink") {
          fields[state.columns.evidencia] = {
            Url: uploadedEvidences[0].url,
            Description: uploadedEvidences.length > 1
              ? `${uploadedEvidences[0].name} (+${uploadedEvidences.length - 1} más)`
              : uploadedEvidences[0].name
          };
        } else {
          fields[state.columns.evidencia] = uploadedEvidences
            .map(ev => ev.url)
            .join("\n");
        }
      }

      msgEl.textContent = "Registrando datos en la lista...";
      await graph(
        `/sites/${encodeURIComponent(state.siteId)}/lists/${encodeURIComponent(state.listId)}/items`,
        {
          method: "POST",
          body: JSON.stringify({ fields })
        }
      );

      // 3. Limpiar formulario y recargar registros
      $("nc-form").reset();
      state.evidence = [];
      renderEvidence();
      $("description-count").textContent = "0";
      if ($("persona")) $("persona").value = state.currentUser;
      msgEl.textContent = "";

      await loadRecords();
      toast(`No conformidad ${code} registrada correctamente.`);
      showView(state.hasFullAccess ? "records" : "new");
    } catch (error) {
      console.error(error);
      msgEl.textContent = "Error: " + error.message;
      toast("No se pudo registrar: " + error.message);
    } finally {
      submitBtn.disabled = false;
    }
  });

  // ---------- Arranque ----------
  (async () => {
    try {
      await initMicrosoft();
      await loadRecords();
    } catch (error) {
      console.error(error);
      $("connection-label").textContent = "Error de conexión";
      toast(error.message);
    }
  })();
})();
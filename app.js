(() => {
  "use strict";

  // =========================================================
  // CONFIGURACION Y ESTADO
  // =========================================================

  const $ = id => document.getElementById(id);
  const config = window.APP_CONFIG;

  const MAX_FILES = 10;
  const MAX_FILE_BYTES = 25 * 1024 * 1024;
  const SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024;
  const CHUNK_SIZE = 5 * 1024 * 1024;
  const EVIDENCE_ROOT = config?.graph?.evidenceFolder || "EvidenciasNC";
  const PAGE_SIZES = [10, 25, 1000];

  const FULL_ACCESS_EMAILS = new Set([
    "soporte1@alferza.pe",
    "soporte@alferza.pe",
    "procesos@alferza.pe"
  ]);

  const VIEW_TITLES = {
    dashboard: "Panel general",
    records: "Registros",
    new: "Nueva no conformidad"
  };

  const COLUMN_ALIASES = {
    titulo: ["titulo", "title"],
    codigonc: ["codigonc"],
    area: ["area"],
    descripcion: ["descripcion"],
    responsable: ["responsable10"],
    persona: ["personapp"]
  };

  const OPTIONAL_ALIASES = {
    evidencia: ["evidencias", "evidencia", "adjuntos"]
  };

  const state = {
    records: [],
    account: null,
    siteId: null,
    listId: null,
    columns: {},
    columnTypes: {},
    currentUserObject: null,
    hasFullAccess: false,
    evidence: [],
    lightbox: { items: [], index: 0, recordCode: "" },
    page: 1,
    pageSize: PAGE_SIZES[0]
  };

  let msalApp = null;

  const selected = new Map();
  const peopleTimers = {};
  const peopleReq = { persona: 0, responsable: 0 };
  const peopleResults = { persona: [], responsable: [] };
  const previewCache = new WeakMap();

  // =========================================================
  // UTILIDADES
  // =========================================================

  const normalize = (v = "") => String(v)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");

  const esc = (v = "") => String(v).replace(/[&<>"']/g, c => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
  }[c]));

  const todayISO = () =>
    new Date(Date.now() - new Date().getTimezoneOffset() * 60000)
      .toISOString()
      .slice(0, 10);

  const initials = (name = "U") =>
    String(name).trim().split(/\s+/).slice(0, 2)
      .map(x => x[0] || "").join("").toUpperCase();

  const dateLabel = v => {
    if (!v) return "—";
    const d = new Date(v);
    return isNaN(d) ? "—" : d.toLocaleDateString("es-PE");
  };

  const formatSize = b =>
    b < 1024 ? `${b} B`
      : b < 1048576 ? `${Math.round(b / 1024)} KB`
      : `${(b / 1048576).toFixed(1)} MB`;

  const isImageName = v => /\.(jpe?g|png|gif|webp|bmp|svg|avif)$/i.test(String(v).split("?")[0]);

  const fileNameFromUrl = url => {
    try {
      return decodeURIComponent(url.split("/").pop().split("?")[0]) || "Evidencia";
    } catch {
      return "Evidencia";
    }
  };

  const encodePath = v =>
    String(v).split("/").filter(Boolean).map(encodeURIComponent).join("/");

  const hasFullAccessEmail = (...emails) =>
    emails.some(e => FULL_ACCESS_EMAILS.has(String(e || "").trim().toLowerCase()));

  function toast(message) {
    const el = $("toast");
    if (!el) return;
    el.textContent = message;
    el.classList.add("show");
    clearTimeout(toast.timer);
    toast.timer = setTimeout(() => el.classList.remove("show"), 5000);
  }

  // =========================================================
  // ESTILOS (tabla, paginacion, boton Excel)
  // =========================================================

  const STYLES = `
    .nc-scroll { overflow-x: auto; width: 100%; }
    .nc-table { table-layout: fixed; width: 100%; min-width: 1240px; border-collapse: separate; border-spacing: 0; }
    .nc-table th, .nc-table td {
      vertical-align: top; text-align: left; padding: 12px 14px;
      border-bottom: 1px solid rgba(127,127,127,.2); overflow-wrap: anywhere;
    }
    .nc-table th { font-size: .78rem; text-transform: uppercase; letter-spacing: .04em; opacity: .75; white-space: nowrap; }
    .nc-table td:nth-child(1) { width: 130px; }
    .nc-table td:nth-child(2) { width: 110px; white-space: nowrap; }
    .nc-table td:nth-child(3) { width: 210px; font-weight: 600; line-height: 1.45; }
    .nc-table td:nth-child(4) { width: 320px; white-space: pre-wrap; line-height: 1.5; font-size: .92rem; }
    .nc-table td:nth-child(5) { width: 120px; }
    .nc-table td:nth-child(6), .nc-table td:nth-child(7) { width: 150px; }
    .nc-table td:nth-child(8) { min-width: 200px; }
    .nc-code { font-family: ui-monospace, monospace; font-size: .85rem; font-weight: 600; white-space: nowrap; }
    .nc-muted { opacity: .6; font-size: .88rem; }
    .nc-pill { display: inline-block; padding: 3px 10px; border-radius: 999px; background: rgba(127,127,127,.15); font-size: .85rem; }
    .nc-evs { display: flex; flex-wrap: wrap; gap: 6px; }
    .nc-thumb { width: 52px; height: 52px; padding: 0; border: 0; border-radius: 8px; overflow: hidden; cursor: pointer; background: none; }
    .nc-thumb img { width: 100%; height: 100%; object-fit: cover; display: block; }
    .nc-chip { display: inline-block; max-width: 180px; padding: 4px 8px; border-radius: 6px; font-size: .8rem;
      background: rgba(127,127,127,.15); color: inherit; text-decoration: none; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
    .nc-pager { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 12px; margin: 14px 0 4px; }
    .nc-pager-ctrl { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }
    .nc-pager button { padding: 8px 14px; border-radius: 8px; border: 1px solid rgba(127,127,127,.35); background: transparent; color: inherit; cursor: pointer; }
    .nc-pager button:disabled { opacity: .4; cursor: not-allowed; }
    .nc-pager select { padding: 6px 8px; border-radius: 8px; }
    .records-title { display: flex; align-items: center; gap: 14px; }

    .nc-export {
      margin-left: auto;
      padding: 12px 22px;
      font-size: .95rem;
      border-radius: 10px;
      border: 0;
      background: #1d6f42;
      color: #fff;
      cursor: pointer;
      font-weight: 700;
      white-space: nowrap;
      box-shadow: 0 4px 12px rgba(29,111,66,.25);
    }
    .nc-export:hover { background: #185a36; }
    .nc-export:disabled { opacity: .5; cursor: wait; }
  `;

  const styleEl = document.createElement("style");
  styleEl.textContent = STYLES;
  document.head.appendChild(styleEl);

  // =========================================================
  // NAVEGACION Y PERMISOS
  // =========================================================

  function showView(view) {
    const target = !state.hasFullAccess && view !== "new" ? "new" : view;

    document.querySelectorAll(".view").forEach(el =>
      el.classList.toggle("active", el.id === `view-${target}`));

    document.querySelectorAll(".nav-link").forEach(el =>
      el.classList.toggle("active", el.dataset.view === target));

    $("breadcrumb-current").textContent = VIEW_TITLES[target] || VIEW_TITLES.new;
    $("sidebar").classList.remove("open");

    if (target === "new") {
      $("date").value = todayISO();
      updateNextCode();
    }

    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  function applyRolePermissions() {
    document.querySelectorAll('[data-admin-only="true"]').forEach(el =>
      el.classList.toggle("role-hidden", !state.hasFullAccess));

    if (!state.hasFullAccess) showView("new");
  }

  function setConnection(label, name, email) {
    $("connection-label").textContent = label;
    $("user-name").textContent = name;
    $("user-email").textContent = email;
    $("user-avatar").textContent = initials(name || "U");
  }

  function restorePerson() {
    if (!state.currentUserObject) return;
    $("persona").value = state.currentUserObject.name;
    selected.set("persona", state.currentUserObject);
  }

  function resetForm() {
    $("nc-form").reset();
    state.evidence = [];
    renderEvidenceList();

    ["persona", "responsable"].forEach(field => {
      clearTimeout(peopleTimers[field]);
      peopleReq[field]++;
      selected.delete(field);
      peopleResults[field] = [];
      $(`${field}-results`).hidden = true;
    });

    restorePerson();

    $("description-count").textContent = "0";
    $("date").value = todayISO();
    updateNextCode();
  }

  // =========================================================
  // MICROSOFT GRAPH Y SHAREPOINT
  // =========================================================

  async function getToken(scopes) {
    if (!state.account) {
      throw new Error("Inicia sesión con tu cuenta Microsoft.");
    }

    const request = { scopes, account: state.account };

    try {
      return (await msalApp.acquireTokenSilent(request)).accessToken;
    } catch (error) {
      if (
        error?.name === "InteractionRequiredAuthError" ||
        ["interaction_required", "consent_required"].includes(error?.errorCode)
      ) {
        return (await msalApp.acquireTokenPopup(request)).accessToken;
      }
      throw error;
    }
  }

  const spToken = () =>
    getToken([`${new URL(config.graph.siteUrl).origin}/AllSites.Write`]);

  async function graph(path, options = {}) {
    const token = await getToken(config.scopes);

    const isBinary =
      options.body instanceof Blob ||
      options.body instanceof ArrayBuffer ||
      ArrayBuffer.isView(options.body);

    const res = await fetch(
      path.startsWith("https://") ? path : `https://graph.microsoft.com/v1.0${path}`,
      {
        ...options,
        headers: {
          Authorization: `Bearer ${token}`,
          ...(options.body && !isBinary ? { "Content-Type": "application/json" } : {}),
          ...(options.headers || {})
        }
      }
    );

    const raw = await res.text();
    let data = raw;

    try {
      data = raw ? JSON.parse(raw) : null;
    } catch {
      // Respuesta no JSON: se devuelve el texto.
    }

    if (!res.ok) {
      throw new Error(
        `Microsoft Graph (${res.status}): ${data?.error?.message || raw || res.statusText}`
      );
    }

    return data;
  }

  async function getAll(path) {
    const out = [];
    let next = path;

    while (next) {
      const page = await graph(next);
      out.push(...(page.value || []));
      next = page["@odata.nextLink"] || null;
    }

    return out;
  }

  const pickColumn = (columns, names) => {
    const wanted = names.map(normalize);

    return columns.find(c => wanted.includes(normalize(c.displayName))) ||
      columns.find(c => wanted.includes(normalize(c.name))) ||
      null;
  };

  async function resolveSharePoint() {
    const siteUrl = new URL(config.graph.siteUrl);
    const sitePath = siteUrl.pathname.replace(/\/$/, "");

    if (!sitePath) {
      throw new Error("La URL del sitio SharePoint no está configurada correctamente.");
    }

    const site = await graph(`/sites/${siteUrl.hostname}:${sitePath}`);

    if (!site?.id) {
      throw new Error("Microsoft Graph no devolvió el identificador del sitio SharePoint.");
    }

    state.siteId = site.id;
    const sid = encodeURIComponent(site.id);

    const lists = await getAll(`/sites/${sid}/lists?$select=id,displayName&$top=200`);
    const list = lists.find(l => normalize(l.displayName) === normalize(config.graph.listName));

    if (!list) {
      throw new Error(`No se encontró la lista "${config.graph.listName}".`);
    }

    state.listId = list.id;

    const columns = await getAll(
      `/sites/${sid}/lists/${encodeURIComponent(list.id)}/columns?$top=200`
    );

    state.columns = {};
    state.columnTypes = {};

    for (const [key, names] of Object.entries(COLUMN_ALIASES)) {
      const col = pickColumn(columns, names);

      if (!col) {
        const available = columns.map(c => `${c.displayName} (${c.name})`).join(", ");
        throw new Error(`No se encontró la columna "${key}". Columnas disponibles: ${available}`);
      }

      state.columns[key] = col.name;
      state.columnTypes[key] = col.personOrGroup ? "person"
        : col.choice ? "choice"
        : col.hyperlinkOrPicture ? "hyperlink"
        : "other";

      if (key === "persona" || key === "responsable") {
        if (!col.personOrGroup) {
          throw new Error(`La columna "${col.displayName}" no es de tipo Persona o grupo.`);
        }
        if (col.personOrGroup.allowMultipleSelection === true) {
          throw new Error(`La columna "${col.displayName}" permite varias personas. Configúrala para seleccionar una sola persona.`);
        }
      }
    }

    for (const [key, names] of Object.entries(OPTIONAL_ALIASES)) {
      const col = pickColumn(columns, names);
      state.columns[key] = col?.name || null;
      state.columnTypes[key] = col?.hyperlinkOrPicture ? "hyperlink" : "other";
    }
  }

  async function initMicrosoft() {
    if (!window.msal) {
      throw new Error("No se pudo cargar la librería MSAL.");
    }

    if (!config?.msal?.clientId || config.msal.clientId.startsWith("TU_")) {
      throw new Error("Completa los datos de Microsoft Entra ID en config.js.");
    }

    msalApp = new msal.PublicClientApplication({
      auth: config.msal,
      cache: { cacheLocation: "sessionStorage" }
    });

    if (typeof msalApp.initialize === "function") {
      await msalApp.initialize();
    }

    const redirect = await msalApp.handleRedirectPromise();

    state.account = redirect?.account || msalApp.getAllAccounts()[0] || null;

    if (!state.account) {
      state.hasFullAccess = false;
      applyRolePermissions();
      setConnection("Sesión no iniciada", "Sin iniciar sesión", "Pulsa para conectar");
      return;
    }

    const acc = state.account;
    msalApp.setActiveAccount(acc);

    setConnection("Conectando con Microsoft 365...", acc.name || acc.username, acc.username);

    const me = await graph("/me?$select=id,displayName,mail,userPrincipalName");

    const email = (me.mail || me.userPrincipalName || acc.username || "").trim().toLowerCase();
    const name = me.displayName || acc.name || me.mail || acc.username;

    state.currentUserObject = { id: me.id, name, email };
    state.hasFullAccess = hasFullAccessEmail(acc.username, me.mail, me.userPrincipalName);

    applyRolePermissions();

    if (state.hasFullAccess) showView("dashboard");

    restorePerson();
    await resolveSharePoint();

    setConnection("Conectado a SharePoint", name, acc.username);
  }

  // =========================================================
  // BUSCADOR DE PERSONAS
  // =========================================================

  const PEOPLE_FIELDS = ["persona", "responsable"];

  function showPeopleMessage(field, text) {
    const box = $(`${field}-results`);
    box.innerHTML = `<div class="people-empty">${esc(text)}</div>`;
    box.hidden = false;
  }

  function renderPeopleResults(field, users) {
    if (!users.length) {
      return showPeopleMessage(field, "No se encontraron usuarios. Prueba con otro nombre o correo.");
    }

    const box = $(`${field}-results`);

    box.innerHTML = users.map((u, i) => `
      <button type="button" class="people-option" role="option"
        data-person-field="${field}" data-person-index="${i}">
        <strong>${esc(u.name)}</strong>
        <small>${esc(u.email)}</small>
      </button>
    `).join("");

    box.hidden = false;
  }

  async function searchPeople(field, term) {
    const req = ++peopleReq[field];
    showPeopleMessage(field, "Buscando usuarios en Microsoft 365...");

    try {
      const t = term.replace(/'/g, "''");

      const params = new URLSearchParams({
        $filter: `startswith(displayName,'${t}') or startswith(mail,'${t}') or startswith(userPrincipalName,'${t}')`,
        $select: "id,displayName,mail,userPrincipalName",
        $top: "15",
        $count: "true"
      });

      const data = await graph(`/users?${params}`, {
        headers: { ConsistencyLevel: "eventual" }
      });

      if (req !== peopleReq[field] || normalize($(field).value) !== normalize(term)) return;

      const users = new Map();

      (data.value || []).forEach(u => {
        const email = u.mail || u.userPrincipalName;
        if (u.id && u.displayName && email && !users.has(u.id)) {
          users.set(u.id, { id: u.id, name: u.displayName, email });
        }
      });

      peopleResults[field] = [...users.values()];
      renderPeopleResults(field, peopleResults[field]);

    } catch (error) {
      console.error(`Error buscando usuarios en ${field}:`, error);

      if (req === peopleReq[field]) {
        showPeopleMessage(field, `No se pudo consultar el directorio: ${error.message}`);
      }
    }
  }

  PEOPLE_FIELDS.forEach(field => {
    const input = $(field);
    const box = $(`${field}-results`);

    input.addEventListener("input", () => {
      selected.delete(field);
      clearTimeout(peopleTimers[field]);
      peopleReq[field]++;
      peopleResults[field] = [];

      const term = input.value.trim();

      if (term.length < 2) {
        return showPeopleMessage(field, "Escribe al menos 2 caracteres para buscar.");
      }

      showPeopleMessage(field, "Preparando búsqueda...");
      peopleTimers[field] = setTimeout(() => searchPeople(field, term), 350);
    });

    input.addEventListener("focus", () => {
      if (input.value.trim().length >= 2 && !selected.has(field)) {
        showPeopleMessage(field, "Escribe para buscar usuarios.");
      }
    });

    input.addEventListener("blur", () => {
      setTimeout(() => { box.hidden = true; }, 180);
    });

    box.addEventListener("click", event => {
      const btn = event.target.closest("[data-person-index]");
      if (!btn) return;

      const user = peopleResults[field][Number(btn.dataset.personIndex)];
      if (!user) return;

      selected.set(field, user);
      input.value = user.name;
      box.hidden = true;
      peopleResults[field] = [];
    });
  });

  function getSelectedPerson(field) {
    const input = $(field);
    const user = selected.get(field);
    const label = field === "persona" ? "Persona involucrada" : "Responsable asignado";

    if (!user || normalize(input.value) !== normalize(user.name)) {
      throw new Error(`Debes buscar y seleccionar un usuario de Microsoft 365 en el campo "${label}".`);
    }

    return user;
  }

  // =========================================================
  // USUARIOS SHAREPOINT
  // =========================================================

  async function ensureSharePointUser(user) {
    const siteUrl = new URL(config.graph.siteUrl);
    const base = `${siteUrl.origin}${siteUrl.pathname.replace(/\/$/, "")}`;

    const res = await fetch(`${base}/_api/web/ensureuser`, {
      method: "POST",
      headers: {
        Authorization: `Bearer ${await spToken()}`,
        Accept: "application/json;odata=nometadata",
        "Content-Type": "application/json;odata=nometadata"
      },
      body: JSON.stringify({ logonName: `i:0#.f|membership|${user.email}` })
    });

    const raw = await res.text();
    let data = {};

    try {
      data = raw ? JSON.parse(raw) : {};
    } catch {
      data = {};
    }

    if (!res.ok) {
      const detail = data?.["odata.error"]?.message?.value || data?.error?.message || raw || res.statusText;
      throw new Error(`SharePoint no pudo reconocer a ${user.email} (${res.status}): ${detail}`);
    }

    const id = Number((data.d || data).Id);

    if (!id) {
      throw new Error(`SharePoint no devolvió el identificador interno de ${user.email}.`);
    }

    return id;
  }

  async function getSharePointUsers() {
    const map = new Map();
    const token = await spToken();
    const siteUrl = new URL(config.graph.siteUrl);

    let url = `${siteUrl.origin}${siteUrl.pathname.replace(/\/$/, "")}/_api/web/siteusers?$select=Id,Title,Email&$top=500`;

    while (url) {
      const res = await fetch(url, {
        headers: {
          Authorization: `Bearer ${token}`,
          Accept: "application/json;odata=nometadata"
        }
      });

      if (!res.ok) {
        throw new Error(`No se pudieron consultar los usuarios de SharePoint (${res.status}).`);
      }

      const data = await res.json();

      (data.value || data.d?.results || []).forEach(u => {
        map.set(Number(u.Id), u.Title || u.Email || "");
      });

      url = data["@odata.nextLink"] || data.d?.__next || null;
    }

    return map;
  }

  function personName(fields, key, users) {
    const internal = state.columns[key];
    if (!internal) return "";

    const value = fields[internal];

    if (value && typeof value === "object") {
      return value.displayName || value.LookupValue || value.Title || "";
    }

    if (typeof value === "string" && value.trim() && !/^\d+$/.test(value.trim())) {
      return value.trim();
    }

    const lookupId = fields[`${internal}LookupId`] ?? fields[`${internal}Id`] ?? (typeof value === "number" ? value : null);

    return lookupId != null && lookupId !== "" ? (users.get(Number(lookupId)) || "") : "";
  }

  // =========================================================
  // EVIDENCIAS
  // =========================================================

  function parseEvidenceField(raw) {
    if (!raw) return [];

    const toEvidence = (url, name) => ({
      name: name || fileNameFromUrl(url),
      url,
      previewUrl: url,
      isImage: isImageName(name || url)
    });

    if (typeof raw === "object" && !Array.isArray(raw)) {
      return raw.Url ? [toEvidence(raw.Url, raw.Description)] : [];
    }

    const str = String(raw).trim();
    if (!str) return [];

    if (str.startsWith("[")) {
      try {
        const arr = JSON.parse(str);

        if (Array.isArray(arr)) {
          return arr
            .filter(x => x && (x.url || x.Url))
            .map(x => {
              const url = x.url || x.Url;

              return {
                ...toEvidence(url, x.name),
                previewUrl: x.previewUrl || url,
                isImage: typeof x.isImage === "boolean" ? x.isImage : isImageName(x.name || url)
              };
            });
        }
      } catch {
        // Si no es JSON válido, se interpreta como lista de enlaces.
      }
    }

    return str
      .split(/[\n,]+/)
      .map(s => s.trim())
      .filter(s => /^https?:\/\//i.test(s))
      .map(url => toEvidence(url));
  }

  async function fetchDriveEvidence() {
    const map = new Map();
    if (!state.siteId) return map;

    const sid = encodeURIComponent(state.siteId);

    try {
      const folders = (await getAll(
        `/sites/${sid}/drive/root:/${encodePath(EVIDENCE_ROOT)}:/children?$select=id,name,folder&$top=500`
      )).filter(f => f.folder);

      await Promise.all(folders.map(async folder => {
        try {
          const files = await getAll(
            `/sites/${sid}/drive/items/${encodeURIComponent(folder.id)}/children?$select=id,name,webUrl&$expand=thumbnails&$top=200`
          );

          const parsed = files.map(f => {
            const isImage = isImageName(f.name);
            const thumb = f.thumbnails?.[0]?.large?.url || f.thumbnails?.[0]?.medium?.url || "";

            return {
              name: f.name,
              url: f.webUrl || "",
              previewUrl: isImage ? (thumb || f.webUrl || "") : (f.webUrl || ""),
              isImage
            };
          });

          if (parsed.length) map.set(folder.name, parsed);

        } catch (error) {
          console.warn(`No se pudieron leer las evidencias de ${folder.name}:`, error);
        }
      }));

    } catch (error) {
      console.info("No se pudieron consultar las evidencias:", error.message);
    }

    return map;
  }

  // =========================================================
  // CARGA DE REGISTROS
  // =========================================================

  const fieldValue = (fields, key) => {
    const internal = state.columns[key];
    return internal ? (fields[internal] ?? "") : "";
  };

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

      const sid = encodeURIComponent(state.siteId);
      const lid = encodeURIComponent(state.listId);

      const [items, driveMap, users] = await Promise.all([
        getAll(`/sites/${sid}/lists/${lid}/items?$expand=fields&$top=500`),
        fetchDriveEvidence(),
        getSharePointUsers().catch(error => {
          console.warn("No se pudieron resolver los nombres de usuarios:", error);
          return new Map();
        })
      ]);

      state.records = items.map(item => {
        const fields = item.fields || {};
        const code = String(fieldValue(fields, "codigonc") || `NC-${item.id}`);

        const merged = [...(driveMap.get(code) || [])];

        parseEvidenceField(fieldValue(fields, "evidencia")).forEach(ev => {
          if (!merged.some(x => x.name === ev.name || x.url === ev.url)) merged.push(ev);
        });

        return {
          itemId: item.id,
          id: code,
          title: String(fieldValue(fields, "titulo") || ""),
          area: String(fieldValue(fields, "area") || ""),
          description: String(fieldValue(fields, "descripcion") || ""),
          responsible: personName(fields, "responsable", users),
          person: personName(fields, "persona", users),
          evidences: merged,
          date: item.createdDateTime || item.lastModifiedDateTime || ""
        };
      }).sort((a, b) => new Date(b.date) - new Date(a.date));

      render();
      updateNextCode();

    } catch (error) {
      console.error("Error cargando registros:", error);
      toast("No se pudieron cargar los registros: " + error.message);
    }
  }

  // =========================================================
  // CODIGO DE NO CONFORMIDAD
  // =========================================================

  function nextCode() {
    const prefix = `NC-${new Date().getFullYear()}-`;

    const max = state.records.reduce((highest, r) => {
      const code = String(r.id || "");
      if (!code.startsWith(prefix)) return highest;

      const n = Number(code.slice(prefix.length));
      return Number.isFinite(n) ? Math.max(highest, n) : highest;
    }, 0);

    return prefix + String(max + 1).padStart(4, "0");
  }

  function updateNextCode() {
    if ($("codigonc")) $("codigonc").value = nextCode();
  }

  // =========================================================
  // TABLAS, FILTROS Y PAGINACION
  // =========================================================

  function evidenceHTML(record) {
    if (!record.evidences.length) {
      return `<span class="nc-muted">Sin evidencias</span>`;
    }

    const code = encodeURIComponent(record.id);

    return `<div class="nc-evs">${record.evidences.map((ev, i) => ev.isImage
      ? `<button type="button" class="nc-thumb" data-open-evidence="${code}" data-ev-index="${i}" title="${esc(ev.name)}">
           <img src="${esc(ev.previewUrl || ev.url)}" alt="${esc(ev.name)}" loading="lazy">
         </button>`
      : `<a class="nc-chip" href="${esc(ev.url)}" target="_blank" rel="noopener noreferrer" title="${esc(ev.name)}">📄 ${esc(ev.name)}</a>`
    ).join("")}</div>`;
  }

  function rowHTML(r, pillArea = false) {
    return `
      <tr>
        <td><span class="nc-code">${esc(r.id)}</span></td>
        <td>${dateLabel(r.date)}</td>
        <td>${esc(r.title)}</td>
        <td>${esc(r.description || "—")}</td>
        <td>${pillArea ? `<span class="nc-pill">${esc(r.area)}</span>` : esc(r.area)}</td>
        <td>${esc(r.person || "—")}</td>
        <td>${esc(r.responsible || "—")}</td>
        <td>${evidenceHTML(r)}</td>
      </tr>`;
  }

  function fillSelect(select, options, allLabel) {
    const current = select.value;

    select.innerHTML = `<option value="">${allLabel}</option>` +
      options.map(o => `<option value="${esc(o)}">${esc(o)}</option>`).join("");

    select.value = options.includes(current) ? current : "";
  }

  function filteredRecords() {
    const q = $("search-input").value.toLowerCase().trim();
    const area = $("area-filter").value;
    const year = $("year-filter").value;

    return state.records.filter(r =>
      (!area || r.area === area) &&
      (!year || (r.date && String(new Date(r.date).getFullYear()) === year)) &&
      [r.id, r.title, r.description, r.person, r.responsible, r.area]
        .join(" ").toLowerCase().includes(q)
    );
  }

  function renderTable(resetPage = false) {
    if (resetPage) state.page = 1;

    const list = filteredRecords();
    const pages = Math.max(1, Math.ceil(list.length / state.pageSize));

    state.page = Math.min(Math.max(1, state.page), pages);

    const start = (state.page - 1) * state.pageSize;
    const slice = list.slice(start, start + state.pageSize);

    $("result-count").textContent = `${list.length} ${list.length === 1 ? "registro" : "registros"}`;
    $("records-empty").classList.toggle("hidden", list.length > 0);
    $("records-table").innerHTML = slice.map(r => rowHTML(r, true)).join("");

    $("pager-info").textContent = list.length
      ? `Mostrando ${start + 1}–${start + slice.length} de ${list.length} · Página ${state.page} de ${pages}`
      : "Sin resultados";

    $("pager-prev").disabled = state.page <= 1;
    $("pager-next").disabled = state.page >= pages;
  }

  function wrapTable(tbodyId) {
    const table = $(tbodyId)?.closest("table");
    if (!table) return null;

    table.classList.add("nc-table");

    const wrap = document.createElement("div");
    wrap.className = "nc-scroll";

    table.replaceWith(wrap);
    wrap.appendChild(table);

    return wrap;
  }

  function buildPager() {
    const wrap = wrapTable("records-table");
    if (!wrap) return;

    const bar = document.createElement("div");
    bar.className = "nc-pager";

    bar.innerHTML = `
      <div class="nc-pager-ctrl">
        <label>Mostrar
          <select id="pager-size">
            ${PAGE_SIZES.map(n => `<option value="${n}">${n}</option>`).join("")}
          </select>
        </label>
        <span id="pager-info"></span>
      </div>
      <div class="nc-pager-ctrl">
        <button type="button" id="pager-prev">← Anterior</button>
        <button type="button" id="pager-next">Siguiente →</button>
      </div>`;

    wrap.insertAdjacentElement("afterend", bar);

    $("pager-size").value = String(state.pageSize);

    $("pager-size").addEventListener("change", e => {
      state.pageSize = Number(e.target.value);
      renderTable(true);
    });

    $("pager-prev").addEventListener("click", () => {
      state.page--;
      renderTable();
    });

    $("pager-next").addEventListener("click", () => {
      state.page++;
      renderTable();
    });
  }

  function buildExportButton() {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.id = "export-excel";
    btn.className = "nc-export";
    btn.textContent = "⬇ Descargar Excel";

    const header = document.querySelector("#view-records .records-title");
    if (header) header.appendChild(btn);

    btn.addEventListener("click", exportExcel);
  }

  function exportExcel() {
    if (typeof XLSX === "undefined") {
      return toast("No se cargó la librería de Excel (SheetJS). Revisa el script en la página.");
    }

    const list = filteredRecords();
    if (!list.length) return toast("No hay registros para exportar.");

    const rows = list.map(r => ({
      "Código": r.id,
      "Fecha": dateLabel(r.date),
      "Título": r.title,
      "Descripción": r.description,
      "Área": r.area,
      "Persona involucrada": r.person,
      "Responsable": r.responsible,
      "Nº evidencias": r.evidences.length,
      "Evidencias": r.evidences.map(e => e.url || e.name).join("\n")
    }));

    const ws = XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = [14, 12, 30, 60, 18, 24, 24, 14, 60].map(wch => ({ wch }));

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "No conformidades");
    XLSX.writeFile(wb, `No_conformidades_${todayISO()}.xlsx`);
  }

  // =========================================================
  // DASHBOARD
  // =========================================================

  function renderDashboard() {
    const recs = state.records;
    const now = new Date();
    const month = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}`;
    const weekAgo = new Date(now - 7 * 86400000);

    $("stat-total").textContent = recs.length;
    $("stat-month").textContent = recs.filter(r => String(r.date).startsWith(month)).length;
    $("stat-areas").textContent = new Set(recs.map(r => r.area).filter(Boolean)).size;
    $("stat-week").textContent = recs.filter(r => r.date && new Date(r.date) >= weekAgo).length;

    const counts = {};
    recs.forEach(r => {
      const area = r.area || "Sin área";
      counts[area] = (counts[area] || 0) + 1;
    });

    const max = Math.max(1, ...Object.values(counts));

    $("area-breakdown").innerHTML = Object.entries(counts)
      .sort((a, b) => b[1] - a[1])
      .map(([name, count]) => `
        <div class="area-row">
          <div class="area-label"><span>${esc(name)}</span><strong>${count}</strong></div>
          <div class="bar-track"><i style="width:${count / max * 100}%"></i></div>
        </div>`)
      .join("") || `<div class="empty-state compact">Aún no hay registros.</div>`;

    $("recent-list").innerHTML = recs.slice(0, 4).map(r => `
      <div class="recent-item">
        <span class="recent-mark">${esc(initials(r.person || "NC"))}</span>
        <div>
          <strong>${esc(r.title)}</strong>
          <small>${esc(r.area)} · ${dateLabel(r.date)}${r.evidences.length ? ` · ${r.evidences.length} evid.` : ""}</small>
        </div>
        <span class="recent-code">${esc(r.id)}</span>
      </div>`).join("") || `<div class="empty-state compact">Aún no hay actividad.</div>`;

    $("dashboard-table").innerHTML = recs.slice(0, 5).map(r => rowHTML(r)).join("") ||
      `<tr><td colspan="8" class="empty-cell">Todavía no hay registros.</td></tr>`;
  }

  function render() {
    renderDashboard();

    fillSelect($("area-filter"), [...new Set(state.records.map(r => r.area).filter(Boolean))].sort(), "Todas las áreas");

    fillSelect($("year-filter"), [...new Set(
      state.records.map(r => r.date ? String(new Date(r.date).getFullYear()) : "").filter(Boolean)
    )].sort().reverse(), "Todos los años");

    renderTable();
  }

  // =========================================================
  // VISOR DE IMAGENES
  // =========================================================

  function openLightbox(recordCode, clickedIndex) {
    const record = state.records.find(r => r.id === recordCode);
    if (!record) return;

    const images = record.evidences.filter(e => e.isImage);
    if (!images.length) return;

    const clicked = record.evidences[clickedIndex];

    state.lightbox = {
      items: images,
      index: Math.max(0, images.findIndex(img => img.url === clicked?.url)),
      recordCode: record.id
    };

    updateLightbox();
    $("evidence-lightbox").classList.add("open");
  }

  function updateLightbox() {
    const { items, index, recordCode } = state.lightbox;
    const cur = items[index];
    if (!cur) return;

    $("lightbox-title").textContent = `${recordCode} · ${cur.name}`;
    $("lightbox-subtitle").textContent = `Imagen ${index + 1} de ${items.length}`;
    $("lightbox-img").src = cur.previewUrl || cur.url;
    $("lightbox-img").alt = cur.name;
    $("lightbox-open-tab").href = cur.url;

    const nav = items.length > 1 ? "block" : "none";
    $("lightbox-prev").style.display = nav;
    $("lightbox-next").style.display = nav;
  }

  function moveLightbox(step) {
    const n = state.lightbox.items.length;
    if (!n) return;

    state.lightbox.index = (state.lightbox.index + step + n) % n;
    updateLightbox();
  }

  function closeLightbox() {
    $("evidence-lightbox").classList.remove("open");
    $("lightbox-img").src = "";
  }

  // =========================================================
  // SELECCION DE ARCHIVOS
  // =========================================================

  function previewUrlOf(file) {
    if (!previewCache.has(file)) previewCache.set(file, URL.createObjectURL(file));
    return previewCache.get(file);
  }

  function renderEvidenceList() {
    $("evidence-count").textContent = `${state.evidence.length} / ${MAX_FILES} archivos`;

    $("evidence-list").innerHTML = state.evidence.map((file, i) => {
      const isImg = file.type.startsWith("image/") || isImageName(file.name);

      return `
        <li class="evidence-item-row">
          <div class="evidence-item-preview">
            ${isImg ? `<img src="${previewUrlOf(file)}" alt="${esc(file.name)}">` : "<span>📄</span>"}
            <div>
              <div class="evidence-item-name">${esc(file.name)}</div>
              <small>${formatSize(file.size)}</small>
            </div>
          </div>
          <button type="button" class="evidence-remove-btn" data-remove-ev="${i}">Quitar</button>
        </li>`;
    }).join("");
  }

  function addFiles(fileList) {
    for (const file of Array.from(fileList || [])) {
      if (state.evidence.length >= MAX_FILES) {
        toast(`Máximo ${MAX_FILES} archivos permitidos.`);
        break;
      }

      if (file.size > MAX_FILE_BYTES) {
        toast(`"${file.name}" supera el límite de 25 MB.`);
        continue;
      }

      if (!file.size) {
        toast(`"${file.name}" está vacío.`);
        continue;
      }

      const duplicated = state.evidence.some(f =>
        f.name === file.name && f.size === file.size && f.lastModified === file.lastModified
      );

      if (!duplicated) state.evidence.push(file);
    }

    renderEvidenceList();
  }

  // =========================================================
  // CARPETAS Y SUBIDA A SHAREPOINT
  // =========================================================

  async function findOrCreateFolder(parentId, name) {
    const sid = encodeURIComponent(state.siteId);

    const base = parentId
      ? `/sites/${sid}/drive/items/${encodeURIComponent(parentId)}/children`
      : `/sites/${sid}/drive/root/children`;

    const find = async () =>
      (await getAll(`${base}?$select=id,name,folder&$top=500`))
        .find(i => i.folder && i.name.toLowerCase() === name.toLowerCase());

    const existing = await find();
    if (existing) return existing.id;

    try {
      const created = await graph(base, {
        method: "POST",
        body: JSON.stringify({
          name,
          folder: {},
          "@microsoft.graph.conflictBehavior": "fail"
        })
      });
      return created.id;
    } catch (error) {
      const again = await find();
      if (again) return again.id;
      throw error;
    }
  }

  async function evidenceFolderId(code) {
    const rootId = await findOrCreateFolder(null, EVIDENCE_ROOT);
    return findOrCreateFolder(rootId, code);
  }

  async function uploadEvidence(code, file) {
    const safeName = file.name.replace(/[#%*:<>?\/\\|"]/g, "_").trim();

    if (!safeName) {
      throw new Error(`Nombre de archivo no válido: ${file.name}`);
    }

    const folderId = await evidenceFolderId(code);
    const sid = encodeURIComponent(state.siteId);

    const itemPath = `/sites/${sid}/drive/items/${encodeURIComponent(folderId)}:/${encodeURIComponent(safeName)}`;

    const toResult = item => ({
      id: item.id,
      name: item.name || safeName,
      url: item.webUrl || "",
      previewUrl: item["@microsoft.graph.downloadUrl"] || item.webUrl || "",
      isImage: isImageName(safeName)
    });

    if (file.size <= SIMPLE_UPLOAD_MAX) {
      const uploaded = await graph(`${itemPath}:/content`, {
        method: "PUT",
        headers: { "Content-Type": file.type || "application/octet-stream" },
        body: file
      });

      if (!uploaded?.id) {
        throw new Error(`SharePoint no confirmó la subida de "${safeName}".`);
      }

      return toResult(uploaded);
    }

    const session = await graph(`${itemPath}:/createUploadSession`, {
      method: "POST",
      body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "replace" } })
    });

    if (!session?.uploadUrl) {
      throw new Error(`Microsoft Graph no devolvió una URL de carga para "${safeName}".`);
    }

    let offset = 0;
    let last = null;

    while (offset < file.size) {
      const end = Math.min(offset + CHUNK_SIZE, file.size);

      const res = await fetch(session.uploadUrl, {
        method: "PUT",
        headers: { "Content-Range": `bytes ${offset}-${end - 1}/${file.size}` },
        body: file.slice(offset, end)
      });

      const text = await res.text();
      let data = text;

      try {
        data = text ? JSON.parse(text) : null;
      } catch {
        // Respuesta no JSON.
      }

      if (!res.ok) {
        throw new Error(
          `Error al subir "${safeName}" (${res.status}): ${data?.error?.message || data?.error || res.statusText}`
        );
      }

      if (res.status === 200 || res.status === 201) last = data;

      offset = end;
    }

    if (!last?.id) {
      throw new Error(`La carga de "${safeName}" no se completó correctamente.`);
    }

    return toResult(last);
  }

  // =========================================================
  // REGISTRO DE NO CONFORMIDAD
  // =========================================================

  async function submitRecord(event) {
    event.preventDefault();

    const btn = $("submit-button");
    const msg = $("form-message");

    if (!state.account) {
      return toast("Inicia sesión con Microsoft 365 antes de registrar.");
    }

    const val = id => $(id).value.trim();

    const code = val("codigonc") || nextCode();
    const title = val("title");
    const description = val("description");
    const area = val("area");
    const personText = val("persona");
    const responsibleText = val("responsable");

    if (!title || !description || !area || !personText || !responsibleText) {
      return toast("Completa todos los campos obligatorios (*).");
    }

    btn.disabled = true;
    msg.textContent = "Preparando registro...";

    try {
      const person = getSelectedPerson("persona");
      const responsible = getSelectedPerson("responsable");

      if (state.columnTypes.persona !== "person" || state.columnTypes.responsable !== "person") {
        throw new Error("Las columnas Persona y Responsable deben ser de tipo Persona o grupo en SharePoint.");
      }

      msg.textContent = "Validando usuarios en SharePoint...";

      const personId = await ensureSharePointUser(person);
      const responsibleId = await ensureSharePointUser(responsible);

      for (let i = 0; i < state.evidence.length; i++) {
        const file = state.evidence[i];
        msg.textContent = `Subiendo evidencia ${i + 1} de ${state.evidence.length}: ${file.name}`;
        await uploadEvidence(code, file);
      }

      msg.textContent = "Registrando datos en SharePoint...";

      const fields = {
        [state.columns.codigonc]: code,
        [state.columns.titulo]: title,
        [state.columns.descripcion]: description,
        [state.columns.area]: area,
        [`${state.columns.persona}LookupId`]: personId,
        [`${state.columns.responsable}LookupId`]: responsibleId
      };

      await graph(
        `/sites/${encodeURIComponent(state.siteId)}/lists/${encodeURIComponent(state.listId)}/items`,
        { method: "POST", body: JSON.stringify({ fields }) }
      );

      const adjuntos = state.evidence.length;

      resetForm();
      msg.textContent = "";

      await loadRecords();

      toast(`No conformidad ${code} registrada correctamente. ${adjuntos} archivo(s) adjuntado(s).`);
      showView(state.hasFullAccess ? "records" : "new");

    } catch (error) {
      console.error("Error al registrar la no conformidad:", error);
      msg.textContent = "Error: " + error.message;
      toast("No se pudo registrar: " + error.message);

    } finally {
      btn.disabled = false;
    }
  }

  // =========================================================
  // EVENTOS
  // =========================================================

  function bindEvents() {
    document.querySelectorAll("[data-view], [data-go]").forEach(el =>
      el.addEventListener("click", () => showView(el.dataset.view || el.dataset.go)));

    $("top-new").addEventListener("click", () => showView("new"));

    $("cancel-form").addEventListener("click", () => {
      if (state.hasFullAccess) return showView("dashboard");
      resetForm();
    });

    $("mobile-menu").addEventListener("click", () => $("sidebar").classList.toggle("open"));
    $("refresh-button").addEventListener("click", loadRecords);
    $("login-button").addEventListener("click", async () => {
      try {
        if (!msalApp) throw new Error("La autenticación todavía no está inicializada.");
        await msalApp.loginRedirect({ scopes: config.scopes });
      } catch (error) {
        console.error(error);
        toast(error.message);
      }
    });

    ["search-input", "area-filter", "year-filter"].forEach(id => {
      $(id).addEventListener("input", () => renderTable(true));
      $(id).addEventListener("change", () => renderTable(true));
    });

    $("clear-filters").addEventListener("click", () => {
      $("search-input").value = "";
      $("area-filter").value = "";
      $("year-filter").value = "";
      renderTable(true);
    });

    $("description").addEventListener("input", e => {
      $("description-count").textContent = e.target.value.length;
    });

    $("evidence").addEventListener("change", e => {
      addFiles(e.target.files);
      e.target.value = "";
    });

    $("evidence-list").addEventListener("click", e => {
      const btn = e.target.closest("[data-remove-ev]");
      if (!btn) return;
      state.evidence.splice(Number(btn.dataset.removeEv), 1);
      renderEvidenceList();
    });

    const drop = $("file-drop");

    ["dragenter", "dragover"].forEach(ev => drop.addEventListener(ev, e => {
      e.preventDefault();
      drop.classList.add("dragover");
    }));

    ["dragleave", "drop"].forEach(ev => drop.addEventListener(ev, e => {
      e.preventDefault();
      drop.classList.remove("dragover");
    }));

    drop.addEventListener("drop", e => addFiles(e.dataTransfer?.files));

    $("nc-form").addEventListener("submit", submitRecord);

    document.addEventListener("click", e => {
      const btn = e.target.closest("[data-open-evidence]");
      if (btn) openLightbox(decodeURIComponent(btn.dataset.openEvidence), Number(btn.dataset.evIndex));
    });

    $("lightbox-close").addEventListener("click", closeLightbox);
    $("lightbox-prev").addEventListener("click", () => moveLightbox(-1));
    $("lightbox-next").addEventListener("click", () => moveLightbox(1));

    $("evidence-lightbox").addEventListener("click", e => {
      if (e.target === e.currentTarget) closeLightbox();
    });

    document.addEventListener("keydown", e => {
      if (!$("evidence-lightbox").classList.contains("open")) return;
      if (e.key === "Escape") closeLightbox();
      if (e.key === "ArrowLeft") moveLightbox(-1);
      if (e.key === "ArrowRight") moveLightbox(1);
    });
  }

  // =========================================================
  // INICIALIZACION
  // =========================================================

  function init() {
    $("date").value = todayISO();

    $("today-label").textContent = new Date().toLocaleDateString("es-PE", {
      weekday: "long", day: "numeric", month: "long", year: "numeric"
    });

    wrapTable("dashboard-table");
    buildPager();
    buildExportButton();
    bindEvents();
    applyRolePermissions();
  }

  init();

  // =========================================================
  // API PARA MODULOS COMPLEMENTARIOS (survey.js)
  // Reutiliza la autenticación MSAL existente; no crea una nueva sesión.
  // =========================================================

  window.NCApp = {
    graph,
    getAll,
    getToken,
    toast,
    esc,
    normalize,
    dateLabel,
    encodePath,
    showView,
    isAdmin: () => state.hasFullAccess
  };

  (async () => {
    try {
      await initMicrosoft();
      await loadRecords();
    } catch (error) {
      console.error("Error de inicialización:", error);
      $("connection-label").textContent = "Error de conexión";
      toast(error.message);
    }
  })();

})();
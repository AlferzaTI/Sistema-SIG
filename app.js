
(() => {
  "use strict";

  const $ = id => document.getElementById(id);
  const config = window.APP_CONFIG;

  const MAX_FILES = 10;
  const MAX_FILE_MB = 25;
  const SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024;
  const CHUNK_SIZE = 5 * 1024 * 1024;
  const EVIDENCE_ROOT_FOLDER = config?.graph?.evidenceFolder || "EvidenciasNC";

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
    evidence: [],
    lightbox: { items: [], index: 0, recordCode: "" }
  };

  let msalApp = null;
  let peopleTimer = null;

  // Almacena los usuarios encontrados en Microsoft 365.
  // La clave es el nombre normalizado y el valor contiene
  // el ID, nombre y correo electrónico.
  const selectedPeople = new Map();

  const todayISO = () => {
    const d = new Date();
    return new Date(d.getTime() - d.getTimezoneOffset() * 60000)
      .toISOString().slice(0, 10);
  };

  const normalize = (value = "") => String(value)
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
    .toLowerCase().replace(/[^a-z0-9]/g, "");

  const escapeHTML = (value = "") => String(value).replace(/[&<>"']/g, c => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
  }[c]));

  const initials = (name = "U") => String(name).trim()
    .split(/\s+/).slice(0, 2).map(x => x[0] || "").join("").toUpperCase();

  const dateLabel = value => {
    if (!value) return "—";
    const d = new Date(value);
    return Number.isNaN(d.getTime()) ? "—" : d.toLocaleDateString("es-PE");
  };

  const formatSize = bytes => {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  };

  const isImageName = value => {
    const clean = String(value).split("?")[0].toLowerCase();
    return /\.(jpg|jpeg|png|gif|webp|bmp|svg|avif)$/i.test(clean);
  };

  const toast = message => {
    const el = $("toast");
    if (!el) return;
    el.textContent = message;
    el.classList.add("show");
    setTimeout(() => el.classList.remove("show"), 3800);
  };

  const encodeDrivePath = value => String(value)
    .split("/")
    .filter(Boolean)
    .map(encodeURIComponent)
    .join("/");

  function checkEmailPermission(...emails) {
    return emails.some(email =>
      FULL_ACCESS_EMAILS.has(String(email || "").trim().toLowerCase())
    );
  }

  function applyRolePermissions() {
    document.querySelectorAll('[data-admin-only="true"]').forEach(el => {
      el.classList.toggle("role-hidden", !state.hasFullAccess);
    });

    if (!state.hasFullAccess) showView("new");
  }

  function showView(view) {
    const target = (!state.hasFullAccess && view !== "new") ? "new" : view;

    document.querySelectorAll(".view").forEach(el => {
      el.classList.toggle("active", el.id === `view-${target}`);
    });

    document.querySelectorAll(".nav-link").forEach(el => {
      el.classList.toggle("active", el.dataset.view === target);
    });

    $("breadcrumb-current").textContent = ({
      dashboard: "Panel general",
      records: "Registros",
      new: "Nueva no conformidad"
    })[target] || "Nueva no conformidad";

    $("sidebar").classList.remove("open");

    if (target === "new") {
      $("date").value = todayISO();
      updateNextCode();
    }

    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  $("date").value = todayISO();

  $("today-label").textContent = new Date().toLocaleDateString("es-PE", {
    weekday: "long", day: "numeric", month: "long", year: "numeric"
  });

  document.querySelectorAll("[data-view]").forEach(el => {
    el.addEventListener("click", () => showView(el.dataset.view));
  });

  document.querySelectorAll("[data-go]").forEach(el => {
    el.addEventListener("click", () => showView(el.dataset.go));
  });

  $("top-new").addEventListener("click", () => showView("new"));

  $("cancel-form").addEventListener("click", () => {
    if (state.hasFullAccess) {
      showView("dashboard");
      return;
    }

    $("nc-form").reset();
    state.evidence = [];
    renderEvidence();
    $("description-count").textContent = "0";
    $("date").value = todayISO();
    updateNextCode();

    if ($("persona") && state.currentUser) {
      $("persona").value = state.currentUser;
    }
  });

  $("mobile-menu").addEventListener("click", () => {
    $("sidebar").classList.toggle("open");
  });

  $("refresh-button").addEventListener("click", loadRecords);

  applyRolePermissions();

  // =========================================================
  // AUTENTICACIÓN Y MICROSOFT GRAPH
  // =========================================================

  async function getToken() {
    if (!state.account) {
      throw new Error("Inicia sesión con tu cuenta Microsoft.");
    }

    const request = {
      scopes: config.scopes,
      account: state.account
    };

    try {
      const result = await msalApp.acquireTokenSilent(request);
      return result.accessToken;
    } catch (error) {
      if (
        error?.name === "InteractionRequiredAuthError" ||
        error?.errorCode === "interaction_required" ||
        error?.errorCode === "consent_required"
      ) {
        const result = await msalApp.acquireTokenPopup(request);
        return result.accessToken;
      }
      throw error;
    }
  }

  async function graph(path, options = {}) {
    const token = await getToken();

    const url = path.startsWith("https://")
      ? path
      : `https://graph.microsoft.com/v1.0${path}`;

    const isBinary =
      options.body instanceof Blob ||
      options.body instanceof ArrayBuffer ||
      ArrayBuffer.isView(options.body);

    const headers = {
      Authorization: `Bearer ${token}`,
      ...(options.body && !isBinary
        ? { "Content-Type": "application/json" }
        : {}),
      ...(options.headers || {})
    };

    const response = await fetch(url, {
      ...options,
      headers
    });

    const raw = await response.text();
    let data = null;

    try {
      data = raw ? JSON.parse(raw) : null;
    } catch {
      data = raw;
    }

    if (!response.ok) {
      const detail = data?.error?.message || raw || response.statusText;
      throw new Error(`Microsoft Graph (${response.status}): ${detail}`);
    }

    return data;
  }

  async function getAllPages(path) {
    let next = path;
    const results = [];

    while (next) {
      const page = await graph(next);
      results.push(...(page.value || []));
      next = page["@odata.nextLink"] || null;
    }

    return results;
  }

  async function resolveSharePoint() {
    const siteUrl = new URL(config.graph.siteUrl);
    const sitePath = siteUrl.pathname.replace(/\/$/, "");

    const site = await graph(
      `/sites/${siteUrl.hostname}:${sitePath}`
    );

    state.siteId = site.id;

    const lists = await getAllPages(
      `/sites/${encodeURIComponent(state.siteId)}/lists?$select=id,displayName&$top=200`
    );

    const wantedList = normalize(config.graph.listName);

    const list = lists.find(item =>
      normalize(item.displayName) === wantedList
    );

    if (!list) {
      throw new Error(
        `No se encontró la lista "${config.graph.listName}". Verifica el nombre en config.js.`
      );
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
        const available = columns
          .map(c => `${c.displayName} (${c.name})`)
          .join(", ");

        throw new Error(
          `No se encontró la columna "${key}". Columnas detectadas: ${available || "ninguna"}.`
        );
      }

      state.columns[key] = column.name;
      state.columnTypes[key] =
        column.hyperlinkOrPicture ? "hyperlink" : "text";
    }

    for (const [key, candidates] of Object.entries(optional)) {
      const column = columns.find(c =>
        candidates.includes(normalize(c.displayName)) ||
        candidates.includes(normalize(c.name))
      );

      state.columns[key] = column ? column.name : null;
      state.columnTypes[key] =
        column?.hyperlinkOrPicture ? "hyperlink" : "text";
    }
  }

  async function initMicrosoft() {
    if (!window.msal) {
      throw new Error("No se pudo cargar la librería MSAL.");
    }

    if (
      !config?.msal?.clientId ||
      config.msal.clientId.startsWith("TU_")
    ) {
      throw new Error("Completa los datos de Microsoft Entra ID en config.js.");
    }

    msalApp = new msal.PublicClientApplication({
      auth: config.msal,
      cache: { cacheLocation: "sessionStorage" }
    });

    await msalApp.initialize();

    const redirectResult = await msalApp.handleRedirectPromise();

    state.account =
      redirectResult?.account ||
      msalApp.getAllAccounts()[0] ||
      null;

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
    $("user-name").textContent =
      state.account.name || state.account.username;
    $("user-email").textContent = state.account.username;
    $("user-avatar").textContent =
      initials(state.account.name || state.account.username);

    // Se solicita también el ID de Microsoft 365 del usuario actual.
    const me = await graph(
      "/me?$select=id,displayName,mail,userPrincipalName"
    );

    state.currentUser =
      me.displayName ||
      state.account.name ||
      me.mail ||
      state.account.username;

    state.currentEmail = (
      me.mail ||
      me.userPrincipalName ||
      state.account.username ||
      ""
    ).trim().toLowerCase();

    // Registrar al usuario actual en el mapa.
    // Esto permite que el campo Persona autocompletado
    // también sea reconocido al enviar el formulario.
    if (me.id && state.currentEmail) {
      selectedPeople.set(normalize(state.currentUser), {
        id: me.id,
        name: state.currentUser,
        email: state.currentEmail
      });
    }

    state.hasFullAccess = checkEmailPermission(
      state.account.username,
      me.mail,
      me.userPrincipalName
    );

    applyRolePermissions();

    if (state.hasFullAccess) showView("dashboard");

    if ($("persona") && !$("persona").value.trim()) {
      $("persona").value = state.currentUser;
    }

    await resolveSharePoint();

    $("connection-label").textContent = "Conectado a SharePoint";
  }

  $("login-button").addEventListener("click", async () => {
    try {
      if (!msalApp) {
        throw new Error("La autenticación todavía no está inicializada. Actualiza la página.");
      }

      await msalApp.loginRedirect({ scopes: config.scopes });
    } catch (error) {
      console.error(error);
      toast(error.message);
    }
  });

  // =========================================================
  // USUARIOS DE MICROSOFT 365 Y SHAREPOINT
  // =========================================================

  async function searchPeople(term) {
    if (!state.account || term.trim().length < 2) return;

    try {
      const clean = term.trim().replace(/'/g, "''");

      const data = await graph(
        `/users?$filter=startswith(displayName,'${encodeURIComponent(clean)}') or startswith(mail,'${encodeURIComponent(clean)}') or startswith(userPrincipalName,'${encodeURIComponent(clean)}')&$select=id,displayName,mail,userPrincipalName&$top=15`
      );

      const users = data.value || [];
      const options = $("people-options");

      users.forEach(user => {
        const email = user.mail || user.userPrincipalName;
        if (!email) return;

        selectedPeople.set(normalize(user.displayName), {
          id: user.id,
          name: user.displayName,
          email: email
        });
      });

      options.innerHTML = users.map(user => {
        const email = user.mail || user.userPrincipalName || "";

        return `
          <option
            value="${escapeHTML(user.displayName)}"
            label="${escapeHTML(email)}">
          </option>`;
      }).join("");

    } catch (error) {
      console.error("Error buscando usuarios:", error);
      toast("No se pudo consultar el directorio de Microsoft 365.");
    }
  }

  async function getSharePointToken() {
    if (!state.account) {
      throw new Error("Inicia sesión con tu cuenta Microsoft.");
    }

    const siteOrigin = new URL(config.graph.siteUrl).origin;

    try {
      const result = await msalApp.acquireTokenSilent({
        scopes: [`${siteOrigin}/AllSites.ReadWrite`],
        account: state.account
      });

      return result.accessToken;

    } catch (error) {
      if (
        error?.name === "InteractionRequiredAuthError" ||
        error?.errorCode === "interaction_required" ||
        error?.errorCode === "consent_required"
      ) {
        const result = await msalApp.acquireTokenPopup({
          scopes: [`${siteOrigin}/AllSites.ReadWrite`],
          account: state.account
        });

        return result.accessToken;
      }

      throw error;
    }
  }

  async function ensureSharePointUser(user) {
    if (!user || !user.email) {
      throw new Error("No se ha seleccionado un usuario válido de Microsoft 365.");
    }

    const siteUrl = new URL(config.graph.siteUrl);
    const token = await getSharePointToken();

    const endpoint =
      `${siteUrl.origin}${siteUrl.pathname.replace(/\/$/, "")}/_api/web/ensureuser`;

    const response = await fetch(endpoint, {
      method: "POST",
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: "application/json;odata=nometadata",
        "Content-Type": "application/json;odata=nometadata"
      },
      body: JSON.stringify({
        logonName: `i:0#.f|membership|${user.email}`
      })
    });

    const raw = await response.text();

    let data;

    try {
      data = raw ? JSON.parse(raw) : {};
    } catch {
      data = {};
    }

    if (!response.ok) {
      throw new Error(
        data?.["odata.error"]?.message?.value ||
        data?.error?.message ||
        `SharePoint no pudo reconocer a ${user.email} (${response.status}).`
      );
    }

    const sharePointUser = data.d || data;

    if (!sharePointUser.Id) {
      throw new Error(
        `SharePoint no devolvió el identificador de ${user.email}.`
      );
    }

    return Number(sharePointUser.Id);
  }

  function getSelectedPerson(inputId) {
    const name = $(inputId).value.trim();
    const user = selectedPeople.get(normalize(name));

    if (!user) {
      throw new Error(
        `Selecciona una persona de la lista de Microsoft 365 en el campo ${inputId}.`
      );
    }

    return user;
  }

  ["persona", "responsable"].forEach(id => {
    $(id).addEventListener("input", event => {
      // Si se modifica el nombre, se elimina la selección anterior
      // para evitar utilizar accidentalmente el ID de otro usuario.
      const currentName = normalize(event.target.value);
      const currentUser = selectedPeople.get(currentName);

      if (!currentUser) {
        clearTimeout(peopleTimer);

        peopleTimer = setTimeout(() => {
          searchPeople(event.target.value);
        }, 300);
      }
    });
  });

  // =========================================================
  // EVIDENCIAS: LECTURA DESDE SHAREPOINT
  // =========================================================

  function parseEvidencesFromField(rawValue) {
    if (!rawValue) return [];

    if (typeof rawValue === "object" && !Array.isArray(rawValue)) {
      const url = rawValue.Url || rawValue.url || "";
      if (!url) return [];

      const name =
        rawValue.Description ||
        decodeURIComponent(url.split("/").pop().split("?")[0]) ||
        "Evidencia";

      return [{
        name,
        url,
        previewUrl: url,
        isImage: isImageName(name) || isImageName(url)
      }];
    }

    const str = String(rawValue).trim();
    if (!str) return [];

    if (str.startsWith("[")) {
      try {
        const arr = JSON.parse(str);

        if (Array.isArray(arr)) {
          return arr.filter(x => x && (x.url || x.Url)).map(x => {
            const url = x.url || x.Url;
            const name =
              x.name ||
              decodeURIComponent(url.split("/").pop().split("?")[0]) ||
              "Evidencia";

            return {
              name,
              url,
              previewUrl: x.previewUrl || url,
              isImage: typeof x.isImage === "boolean"
                ? x.isImage
                : isImageName(name) || isImageName(url)
            };
          });
        }
      } catch {
        // Se intenta interpretar como enlaces separados.
      }
    }

    return str.split(/[\n,]+/)
      .map(s => s.trim())
      .filter(s => /^https?:\/\//i.test(s))
      .map(url => {
        const name =
          decodeURIComponent(url.split("/").pop().split("?")[0]) ||
          "Evidencia";

        return {
          name,
          url,
          previewUrl: url,
          isImage: isImageName(name) || isImageName(url)
        };
      });
  }

  async function fetchDriveEvidencesByFolder() {
    const map = new Map();
    if (!state.siteId) return map;

    try {
      const folders = await getAllPages(
        `/sites/${encodeURIComponent(state.siteId)}/drive/root:/${encodeDrivePath(EVIDENCE_ROOT_FOLDER)}:/children?$select=id,name,folder&$top=500`
      );

      await Promise.all(
        folders.filter(folder => folder.folder).map(async folder => {
          try {
            const files = await getAllPages(
              `/sites/${encodeURIComponent(state.siteId)}/drive/items/${encodeURIComponent(folder.id)}/children?$select=id,name,webUrl&$expand=thumbnails&$top=200`
            );

            const parsed = files.map(file => {
              const thumbnail =
                file.thumbnails?.[0]?.large?.url ||
                file.thumbnails?.[0]?.medium?.url ||
                "";

              const isImage = isImageName(file.name);

              return {
                name: file.name,
                url: file.webUrl || "",
                previewUrl: isImage
                  ? (thumbnail || file.webUrl || "")
                  : (file.webUrl || ""),
                isImage
              };
            });

            if (parsed.length) map.set(folder.name, parsed);

          } catch (error) {
            console.warn(
              `No se pudieron leer las evidencias de ${folder.name}:`,
              error
            );
          }
        })
      );

    } catch (error) {
      console.info("No hay carpeta de evidencias o no se pudo consultar:", error.message);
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
        fetchDriveEvidencesByFolder()
      ]);

      state.records = items.map(item => {
        const fields = item.fields || {};

        const code = String(
          fieldValue(fields, "codigonc") || `NC-${item.id}`
        );

        const fieldEvidences =
          parseEvidencesFromField(fieldValue(fields, "evidencia"));

        const folderEvidences = driveEvidenceMap.get(code) || [];
        const merged = [...folderEvidences];

        fieldEvidences.forEach(evidence => {
          if (!merged.some(existing =>
            existing.name === evidence.name || existing.url === evidence.url
          )) {
            merged.push(evidence);
          }
        });

        return {
          itemId: item.id,
          id: code,
          title: String(fieldValue(fields, "titulo") || ""),
          area: String(fieldValue(fields, "area") || ""),
          description: String(fieldValue(fields, "descripcion") || ""),
          responsible: String(fieldValue(fields, "responsable") || ""),
          person: String(fieldValue(fields, "persona") || ""),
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

      return Number.isFinite(number)
        ? Math.max(highest, number)
        : highest;
    }, 0);

    return `${prefix}${String(max + 1).padStart(4, "0")}`;
  }

  function updateNextCode() {
    if ($("codigonc")) $("codigonc").value = nextCode();
  }

  // =========================================================
  // TABLAS Y PANEL
  // =========================================================

  function renderEvidenceCell(record) {
    const items = record.evidences || [];

    if (!items.length) {
      return '<span class="ev-empty">Sin evidencias</span>';
    }

    const encodedCode = encodeURIComponent(record.id);

    const html = items.map((ev, index) => {
      if (ev.isImage) {
        return `
          <button type="button"
            class="ev-thumb-btn"
            data-open-evidence="${encodedCode}"
            data-ev-index="${index}"
            title="Ver imagen: ${escapeHTML(ev.name)}">
            <img src="${escapeHTML(ev.previewUrl || ev.url)}"
              alt="${escapeHTML(ev.name)}"
              loading="lazy">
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

    return `<div class="evidence-thumbs">${html}</div>`;
  }

  function renderRecordRow(record, useAreaPill = false) {
    const areaHtml = useAreaPill
      ? `<span class="area-pill">${escapeHTML(record.area)}</span>`
      : escapeHTML(record.area);

    return `
      <tr>
        <td><span class="code">${escapeHTML(record.id)}</span></td>
        <td>${dateLabel(record.date)}</td>
        <td><strong>${escapeHTML(record.title)}</strong></td>
        <td><div class="desc-cell" title="${escapeHTML(record.description)}">${escapeHTML(record.description || "—")}</div></td>
        <td>${areaHtml}</td>
        <td>${escapeHTML(record.person)}</td>
        <td>${escapeHTML(record.responsible)}</td>
        <td>${renderEvidenceCell(record)}</td>
      </tr>`;
  }

  function render() {
    const records = state.records;

    $("stat-total").textContent = records.length;

    const now = new Date();

    const month =
      `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}`;

    $("stat-month").textContent =
      records.filter(r => String(r.date).startsWith(month)).length;

    $("stat-areas").textContent =
      new Set(records.map(r => r.area).filter(Boolean)).size;

    const week = new Date();
    week.setDate(week.getDate() - 7);

    $("stat-week").textContent =
      records.filter(r => r.date && new Date(r.date) >= week).length;

    const counts = {};

    records.forEach(record => {
      const area = record.area || "Sin área";
      counts[area] = (counts[area] || 0) + 1;
    });

    const max = Math.max(1, ...Object.values(counts));

    $("area-breakdown").innerHTML = Object.entries(counts)
      .sort((a, b) => b[1] - a[1])
      .map(([name, count]) => `
        <div class="area-row">
          <div class="area-label">
            <span>${escapeHTML(name)}</span>
            <strong>${count}</strong>
          </div>
          <div class="bar-track">
            <i style="width:${count / max * 100}%"></i>
          </div>
        </div>`)
      .join("") || '<div class="empty-state compact">Aún no hay registros.</div>';

    $("recent-list").innerHTML = records.slice(0, 4).map(record => `
      <div class="recent-item">
        <span class="recent-mark">${escapeHTML(initials(record.person))}</span>
        <div>
          <strong>${escapeHTML(record.title)}</strong>
          <small>${escapeHTML(record.area)} · ${dateLabel(record.date)}${record.evidences?.length ? ` · ${record.evidences.length} evid.` : ""}</small>
        </div>
        <span class="recent-code">${escapeHTML(record.id)}</span>
      </div>`)
      .join("") || '<div class="empty-state compact">Aún no hay actividad.</div>';

    $("dashboard-table").innerHTML = records.slice(0, 5)
      .map(record => renderRecordRow(record))
      .join("") || '<tr><td colspan="8" class="empty-cell">Todavía no hay registros.</td></tr>';

    const areas = [...new Set(records.map(r => r.area).filter(Boolean))].sort();

    $("area-filter").innerHTML =
      '<option value="">Todas las áreas</option>' +
      areas.map(area =>
        `<option value="${escapeHTML(area)}">${escapeHTML(area)}</option>`
      ).join("");

    const years = [...new Set(
      records
        .map(r => r.date ? String(new Date(r.date).getFullYear()) : "")
        .filter(Boolean)
    )].sort().reverse();

    $("year-filter").innerHTML =
      '<option value="">Todos los años</option>' +
      years.map(year => `<option value="${year}">${year}</option>`).join("");

    renderTable();
  }

  function renderTable() {
    const query = $("search-input").value.toLowerCase().trim();
    const area = $("area-filter").value;
    const year = $("year-filter").value;

    const list = state.records.filter(record =>
      (!area || record.area === area) &&
      (!year || (
        record.date &&
        String(new Date(record.date).getFullYear()) === year
      )) &&
      [
        record.id,
        record.title,
        record.description,
        record.person,
        record.responsible,
        record.area
      ].join(" ").toLowerCase().includes(query)
    );

    $("result-count").textContent =
      `${list.length} ${list.length === 1 ? "registro" : "registros"}`;

    $("records-empty").classList.toggle("hidden", list.length > 0);

    $("records-table").innerHTML =
      list.map(record => renderRecordRow(record, true)).join("");
  }

  ["search-input", "area-filter", "year-filter"].forEach(id => {
    $(id).addEventListener("input", renderTable);
  });

  $("clear-filters").addEventListener("click", () => {
    $("search-input").value = "";
    $("area-filter").value = "";
    $("year-filter").value = "";
    renderTable();
  });

  // =========================================================
  // VISOR DE IMÁGENES
  // =========================================================

  function openLightbox(recordCode, startIndex = 0) {
    const record = state.records.find(r => r.id === recordCode);
    if (!record) return;

    const images = (record.evidences || []).filter(e => e.isImage);
    if (!images.length) return;

    const clickedItem = record.evidences[startIndex];

    const imageIndex = Math.max(
      0,
      images.findIndex(img => img.url === clickedItem?.url)
    );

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

    $("lightbox-title").textContent =
      `${recordCode} · ${current.name}`;

    $("lightbox-subtitle").textContent =
      `Imagen ${index + 1} de ${items.length}`;

    $("lightbox-img").src = current.previewUrl || current.url;
    $("lightbox-img").alt = current.name;
    $("lightbox-open-tab").href = current.url;

    const showNavigation = items.length > 1;

    $("lightbox-prev").style.display = showNavigation ? "block" : "none";
    $("lightbox-next").style.display = showNavigation ? "block" : "none";
  }

  function closeLightbox() {
    $("evidence-lightbox").classList.remove("open");
    $("lightbox-img").src = "";
  }

  document.addEventListener("click", event => {
    const button = event.target.closest("[data-open-evidence]");
    if (!button) return;

    openLightbox(
      decodeURIComponent(button.dataset.openEvidence),
      Number(button.dataset.evIndex || 0)
    );
  });

  $("lightbox-close").addEventListener("click", closeLightbox);

  $("evidence-lightbox").addEventListener("click", event => {
    if (event.target === $("evidence-lightbox")) closeLightbox();
  });

  $("lightbox-prev").addEventListener("click", () => {
    const length = state.lightbox.items.length;
    if (!length) return;

    state.lightbox.index = (state.lightbox.index - 1 + length) % length;
    updateLightboxView();
  });

  $("lightbox-next").addEventListener("click", () => {
    const length = state.lightbox.items.length;
    if (!length) return;

    state.lightbox.index = (state.lightbox.index + 1) % length;
    updateLightboxView();
  });

  document.addEventListener("keydown", event => {
    if (!$("evidence-lightbox").classList.contains("open")) return;

    if (event.key === "Escape") closeLightbox();
    if (event.key === "ArrowLeft") $("lightbox-prev").click();
    if (event.key === "ArrowRight") $("lightbox-next").click();
  });

  // =========================================================
  // SELECCIÓN DE VARIOS ARCHIVOS EN EL FORMULARIO
  // =========================================================

  function renderEvidence() {
    const listEl = $("evidence-list");

    $("evidence-count").textContent =
      `${state.evidence.length} / ${MAX_FILES} archivos`;

    listEl.innerHTML = state.evidence.map((file, index) => {
      const isImage =
        file.type.startsWith("image/") || isImageName(file.name);

      const thumbnail = isImage
        ? `<img src="${URL.createObjectURL(file)}" alt="${escapeHTML(file.name)}">`
        : "<span>📄</span>";

      return `
        <li class="evidence-item-row">
          <div class="evidence-item-preview">
            ${thumbnail}
            <div>
              <div class="evidence-item-name">${escapeHTML(file.name)}</div>
              <small>${formatSize(file.size)}</small>
            </div>
          </div>
          <button type="button"
            class="evidence-remove-btn"
            data-remove-ev="${index}">
            Quitar
          </button>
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

      if (file.size === 0) {
        toast(`"${file.name}" está vacío.`);
        continue;
      }

      const exists = state.evidence.some(existing =>
        existing.name === file.name &&
        existing.size === file.size &&
        existing.lastModified === file.lastModified
      );

      if (!exists) state.evidence.push(file);
    }

    renderEvidence();
  }

  $("evidence").addEventListener("change", event => {
    addFiles(event.target.files);
    event.target.value = "";
  });

  $("evidence-list").addEventListener("click", event => {
    const button = event.target.closest("[data-remove-ev]");
    if (!button) return;

    const index = Number(button.dataset.removeEv);
    state.evidence.splice(index, 1);
    renderEvidence();
  });

  const fileDrop = $("file-drop");

  ["dragenter", "dragover"].forEach(eventName => {
    fileDrop.addEventListener(eventName, event => {
      event.preventDefault();
      fileDrop.classList.add("dragover");
    });
  });

  ["dragleave", "drop"].forEach(eventName => {
    fileDrop.addEventListener(eventName, event => {
      event.preventDefault();
      fileDrop.classList.remove("dragover");
    });
  });

  fileDrop.addEventListener("drop", event => {
    if (event.dataTransfer?.files?.length) {
      addFiles(event.dataTransfer.files);
    }
  });

  // =========================================================
  // CONTADOR DE DESCRIPCIÓN
  // =========================================================

  $("description").addEventListener("input", event => {
    $("description-count").textContent = event.target.value.length;
  });

  // =========================================================
  // CREACIÓN AUTOMÁTICA DE CARPETAS EN SHAREPOINT
  // =========================================================

  async function findOrCreateFolder(parentId, folderName) {
    const childrenPath = parentId
      ? `/sites/${encodeURIComponent(state.siteId)}/drive/items/${encodeURIComponent(parentId)}/children`
      : `/sites/${encodeURIComponent(state.siteId)}/drive/root/children`;

    // Primero comprobamos si la carpeta ya existe.
    const children = await getAllPages(
      `${childrenPath}?$select=id,name,folder&$top=500`
    );

    const existing = children.find(item =>
      item.folder &&
      item.name.toLowerCase() === folderName.toLowerCase()
    );

    if (existing) return existing.id;

    try {
      const created = await graph(childrenPath, {
        method: "POST",
        body: JSON.stringify({
          name: folderName,
          folder: {},
          "@microsoft.graph.conflictBehavior": "fail"
        })
      });

      return created.id;

    } catch (error) {
      // Si otro usuario creó la carpeta al mismo tiempo,
      // volvemos a consultar antes de informar un error.
      const refreshed = await getAllPages(
        `${childrenPath}?$select=id,name,folder&$top=500`
      );

      const folder = refreshed.find(item =>
        item.folder &&
        item.name.toLowerCase() === folderName.toLowerCase()
      );

      if (folder) return folder.id;

      throw error;
    }
  }

  async function getEvidenceFolderId(code) {
    const rootId = await findOrCreateFolder(
      null,
      EVIDENCE_ROOT_FOLDER
    );

    return await findOrCreateFolder(rootId, code);
  }

  // =========================================================
  // SUBIDA DE ARCHIVOS A SHAREPOINT
  // =========================================================

  async function uploadEvidenceFile(code, file) {
    const safeName = file.name
      .replace(/[#%*:<>?\/\\|"]/g, "_")
      .trim();

    if (!safeName) {
      throw new Error(`Nombre de archivo no válido: ${file.name}`);
    }

    const folderId = await getEvidenceFolderId(code);

    // Ruta de destino dentro de la carpeta de la no conformidad.
    const filePath =
      `/sites/${encodeURIComponent(state.siteId)}` +
      `/drive/items/${encodeURIComponent(folderId)}:/${encodeURIComponent(safeName)}`;

    // -------------------------------------------------------
    // SUBIDA SIMPLE: archivos de hasta 4 MB
    // -------------------------------------------------------

    if (file.size <= SIMPLE_UPLOAD_MAX) {
      const uploaded = await graph(`${filePath}:/content`, {
        method: "PUT",
        headers: {
          "Content-Type": file.type || "application/octet-stream"
        },
        body: file
      });

      if (!uploaded?.id) {
        throw new Error(`SharePoint no confirmó la subida de "${safeName}".`);
      }

      return {
        id: uploaded.id,
        name: uploaded.name || safeName,
        url: uploaded.webUrl || "",
        previewUrl:
          uploaded["@microsoft.graph.downloadUrl"] ||
          uploaded.webUrl ||
          "",
        isImage: isImageName(safeName)
      };
    }

    // -------------------------------------------------------
    // SUBIDA POR FRAGMENTOS: archivos mayores de 4 MB
    // -------------------------------------------------------

    const session = await graph(`${filePath}:/createUploadSession`, {
      method: "POST",
      body: JSON.stringify({
        item: {
          "@microsoft.graph.conflictBehavior": "replace"
        }
      })
    });

    if (!session?.uploadUrl) {
      throw new Error(
        `Microsoft Graph no devolvió una URL de carga para "${safeName}".`
      );
    }

    let offset = 0;
    let uploadedItem = null;

    while (offset < file.size) {
      const end = Math.min(offset + CHUNK_SIZE, file.size);
      const chunk = file.slice(offset, end);

      // No se envía Authorization: la URL de sesión ya está autorizada.
      // Tampoco se establece Content-Length manualmente.
      const response = await fetch(session.uploadUrl, {
        method: "PUT",
        headers: {
          "Content-Range": `bytes ${offset}-${end - 1}/${file.size}`
        },
        body: chunk
      });

      const responseText = await response.text();
      let responseData = null;

      try {
        responseData = responseText ? JSON.parse(responseText) : null;
      } catch {
        responseData = responseText;
      }

      if (!response.ok) {
        const detail =
          responseData?.error?.message ||
          responseData?.error ||
          response.statusText;

        throw new Error(
          `Error al subir "${safeName}" (${response.status}): ${detail}`
        );
      }

      // 200 o 201 significa que el archivo terminó de cargarse.
      if (response.status === 200 || response.status === 201) {
        uploadedItem = responseData;
      }

      // 202 significa que Graph recibió el fragmento y espera el siguiente.
      offset = end;
    }

    if (!uploadedItem?.id) {
      throw new Error(
        `La carga de "${safeName}" no se completó correctamente.`
      );
    }

    return {
      id: uploadedItem.id,
      name: uploadedItem.name || safeName,
      url: uploadedItem.webUrl || "",
      previewUrl:
        uploadedItem["@microsoft.graph.downloadUrl"] ||
        uploadedItem.webUrl ||
        "",
      isImage: isImageName(safeName)
    };
  }

  // =========================================================
  // REGISTRO DE LA NO CONFORMIDAD
  // =========================================================

  $("nc-form").addEventListener("submit", async event => {
    event.preventDefault();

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

    // Se validan los campos de texto antes de iniciar el proceso.
    const personName = $("persona").value.trim();
    const responsibleName = $("responsable").value.trim();

    if (!title || !description || !area || !personName || !responsibleName) {
      toast("Completa todos los campos obligatorios (*).");
      return;
    }

    if (state.evidence.length > MAX_FILES) {
      toast(`Solo puedes adjuntar un máximo de ${MAX_FILES} archivos.`);
      return;
    }

    submitBtn.disabled = true;
    msgEl.textContent = "Preparando registro...";

    try {
      // -------------------------------------------------------
      // 1. Obtener los usuarios seleccionados en Microsoft 365.
      // -------------------------------------------------------

      const person = getSelectedPerson("persona");
      const responsible = getSelectedPerson("responsable");

      // -------------------------------------------------------
      // 2. Validar y registrar usuarios en SharePoint.
      // -------------------------------------------------------

      msgEl.textContent = "Validando usuarios en SharePoint...";

      const personLookupId = await ensureSharePointUser(person);
      const responsibleLookupId = await ensureSharePointUser(responsible);

      // -------------------------------------------------------
      // 3. Subir todos los archivos seleccionados.
      // -------------------------------------------------------

      const uploadedEvidences = [];

      for (let index = 0; index < state.evidence.length; index++) {
        const file = state.evidence[index];

        msgEl.textContent =
          `Subiendo evidencia ${index + 1} de ${state.evidence.length}: ${file.name}`;

        const uploaded = await uploadEvidenceFile(code, file);
        uploadedEvidences.push(uploaded);
      }

      // -------------------------------------------------------
      // 4. Preparar los campos de la lista SharePoint.
      // -------------------------------------------------------

      const fields = {
        [state.columns.codigonc]: code,
        [state.columns.titulo]: title,
        [state.columns.descripcion]: description,
        [state.columns.area]: area,

        // Columnas Persona o grupo:
        // Se envían los identificadores internos de SharePoint.
        [`${state.columns.persona}LookupId`]: personLookupId,
        [`${state.columns.responsable}LookupId`]: responsibleLookupId
      };

      // IMPORTANTE:
      // La columna Evidencia es de una sola línea de texto
      // (máximo 255 caracteres).
      // No se guardan aquí múltiples URLs porque pueden superar ese límite.
      //
      // Los archivos quedan almacenados en:
      // EvidenciasNC / CODIGO-NC / archivos

      // -------------------------------------------------------
      // 5. Crear el elemento de la lista SharePoint.
      // -------------------------------------------------------

      msgEl.textContent = "Registrando datos en SharePoint...";

      await graph(
        `/sites/${encodeURIComponent(state.siteId)}/lists/${encodeURIComponent(state.listId)}/items`,
        {
          method: "POST",
          body: JSON.stringify({ fields })
        }
      );

      // -------------------------------------------------------
      // 6. Limpiar formulario.
      // -------------------------------------------------------

      $("nc-form").reset();

      state.evidence = [];
      renderEvidence();

      $("description-count").textContent = "0";
      $("date").value = todayISO();

      if ($("persona")) {
        $("persona").value = state.currentUser;
      }

      msgEl.textContent = "";

      // -------------------------------------------------------
      // 7. Actualizar registros y evidencias.
      // -------------------------------------------------------

      await loadRecords();

      toast(
        `No conformidad ${code} registrada correctamente. ${uploadedEvidences.length} archivo(s) adjuntado(s).`
      );

      showView(state.hasFullAccess ? "records" : "new");

    } catch (error) {
      console.error("Error al registrar la no conformidad:", error);

      msgEl.textContent = "Error: " + error.message;
      toast("No se pudo registrar: " + error.message);

    } finally {
      submitBtn.disabled = false;
    }
  });

  // =========================================================
  // INICIALIZACIÓN
  // =========================================================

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

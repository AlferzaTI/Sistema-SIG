(() => {
  "use strict";

  // =========================================================
  // MODULO DE ENCUESTAS
  // Catálogo: lista SharePoint (config.surveys.catalogListName)
  // Respuestas: libros Excel de Microsoft Forms, leídos con Graph Excel API
  // Reutiliza la autenticación de app.js (NCApp); no crea otra sesión.
  // =========================================================

  const NC = window.NCApp;
  const config = window.APP_CONFIG;

  if (!NC || !config) {
    console.error("survey.js requiere que app.js y config.js se carguen antes que él.");
    return;
  }

  const $ = id => document.getElementById(id);
  const { graph, getAll, toast, esc, normalize, dateLabel, encodePath, isAdmin } = NC;

  const CATALOG_LIST = config.surveys?.catalogListName || "CatalogoEncuestas";
  const MAX_ROWS = config.surveys?.maxRows || 5000;
  const MAX_PARTICIPANTS = 500;

  // Columnas de metadatos que Forms exporta a Excel (en español e inglés)
  const EMAIL_KEYS = ["correoelectronico", "email"];
  const NAME_KEYS = ["nombre", "name"];
  const START_KEYS = ["horadeinicio", "starttime"];
  const TIME_KEYS = ["horadeinicio", "horadefinalizacion", "starttime", "completiontime"];
  const META_KEYS = ["id", ...TIME_KEYS, ...EMAIL_KEYS, ...NAME_KEYS];

  const STATUS_LABEL = { activa: "Activa", finalizada: "Finalizada", borrador: "Borrador" };

  const S = {
    siteId: null,
    listId: null,
    listWebUrl: "",
    surveys: [],
    data: new Map(),     // listItemId -> { headers, rows, tableName, fetchedAt }
    errors: new Map(),   // listItemId -> mensaje de error
    items: new Map(),    // ruta de Excel -> { driveId, itemId } (cache)
    current: null,
    panel: "list",
    loaded: false,
    loading: false,
    catalogError: ""
  };

  // =========================================================
  // ESTILOS (solo elementos propios del módulo)
  // =========================================================

  const STYLES = `
    .sv-badge { display: inline-block; padding: 4px 10px; border-radius: 999px; font-size: .78rem; font-weight: 700; white-space: nowrap; }
    .sv-badge.activa { background: #e8f7f1; color: #0f7a59; }
    .sv-badge.finalizada { background: #eef1f5; color: #475569; }
    .sv-badge.borrador { background: #fff5e8; color: #a4611b; }
    .sv-link { background: none; border: 0; padding: 0; text-align: left; color: #641C2D; font-weight: 700; cursor: pointer; font-size: inherit; }
    .sv-link:hover { text-decoration: underline; }
    .sv-actions { display: flex; flex-wrap: wrap; gap: 6px; }
    .sv-actions a, .sv-actions button { padding: 6px 10px; border-radius: 7px; font-size: .78rem; font-weight: 700; border: 1px solid #dfe5ed; background: #fff; color: #641C2D; text-decoration: none; cursor: pointer; white-space: nowrap; }
    .sv-actions a:hover, .sv-actions button:hover { background: #F8EDEF; }
    .sv-back { margin-bottom: 14px; }
    .sv-detail-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 16px; margin: 20px 0; }
    .sv-detail-item span { display: block; font-size: .7rem; font-weight: 800; letter-spacing: .8px; color: #8190a5; text-transform: uppercase; margin-bottom: 6px; }
    .sv-detail-item strong { font-size: .95rem; color: #172b4d; word-break: break-word; }
    .sv-question { padding: 18px 20px; border: 1px solid #e5eaf2; border-radius: 12px; margin-bottom: 14px; background: #fff; }
    .sv-question h3 { font: 800 14px Manrope, sans-serif; margin: 0 0 4px; color: #20324d; }
    .sv-q-meta { font-size: .78rem; color: #8190a5; margin-bottom: 14px; }
    .sv-option { display: grid; gap: 6px; margin-bottom: 12px; }
    .sv-option-label { display: flex; justify-content: space-between; gap: 10px; font-size: .86rem; color: #34445d; }
    .sv-text-answer { padding: 8px 10px; background: #f7f9fc; border-radius: 8px; font-size: .86rem; margin-top: 6px; color: #34445d; white-space: pre-wrap; }
    .sv-note { font-size: .8rem; color: #8190a5; margin: 12px 0 0; }
    .sv-error { padding: 18px 20px; border: 1px dashed #d94b55; background: #fff0f0; border-radius: 12px; color: #8a1f28; font-size: .88rem; line-height: 1.6; margin: 12px 0; }
    .sv-na { color: #a7b1bf; }
    .surveys-heading-actions { display: flex; gap: 10px; align-items: center; flex-wrap: wrap; }
  `;

  const styleEl = document.createElement("style");
  styleEl.textContent = STYLES;
  document.head.appendChild(styleEl);

  // =========================================================
  // UTILIDADES
  // =========================================================

  const cell = v => (v === null || v === undefined ? "" : String(v).trim());

  // Hipervínculo de SharePoint: puede llegar como objeto o como "url, descripción"
  const linkValue = v => {
    if (!v) return "";
    if (typeof v === "object") return v.Url || "";
    return cell(v).split(",")[0].trim();
  };

  const statusOf = v => STATUS_LABEL[normalize(v)] || "Borrador";

  const badge = status => `<span class="sv-badge ${normalize(status)}">${esc(status)}</span>`;

  const kv = (label, value) =>
    `<div class="sv-detail-item"><span>${esc(label)}</span><strong>${value}</strong></div>`;

  // Forms puede exportar fechas como número serial de Excel o como texto
  function timeCell(v) {
    const raw = cell(v);
    if (!raw) return "—";

    const n = Number(raw);
    if (Number.isFinite(n) && n > 20000 && n < 80000) {
      return new Date(Math.round((n - 25569) * 86400000)).toLocaleString("es-PE");
    }

    const d = new Date(raw);
    return isNaN(d) ? raw : d.toLocaleString("es-PE");
  }

  function hasWorkbook(s) {
    return Boolean((s.excelDriveId && s.excelItemId) || s.excelPath);
  }

  // =========================================================
  // CATÁLOGO (lista SharePoint)
  // =========================================================

  async function resolveCatalog() {
    if (S.siteId && S.listId) return;

    const url = new URL(config.graph.siteUrl);
    const path = url.pathname.replace(/\/$/, "");

    const site = await graph(`/sites/${url.hostname}:${path}`);
    if (!site?.id) throw new Error("Microsoft Graph no devolvió el sitio SharePoint.");
    S.siteId = site.id;

    const lists = await getAll(
      `/sites/${encodeURIComponent(S.siteId)}/lists?$select=id,displayName,webUrl&$top=200`
    );

    const list = lists.find(l => normalize(l.displayName) === normalize(CATALOG_LIST));

    if (!list) {
      throw new Error(
        `No se encontró la lista "${CATALOG_LIST}" en el sitio SharePoint. ` +
        `Créala con las columnas indicadas en la documentación del módulo.`
      );
    }

    S.listId = list.id;
    S.listWebUrl = list.webUrl || "";
  }

  function toSurvey(item) {
    const f = item.fields || {};

    return {
      listItemId: String(item.id),
      name: cell(f.Title) || "Sin nombre",
      description: cell(f.Descripcion),
      formUrl: linkValue(f.UrlFormulario),
      excelDriveId: cell(f.ExcelDriveId),
      excelItemId: cell(f.ExcelItemId),
      excelPath: cell(f.ExcelRuta),
      excelTable: cell(f.ExcelTabla),
      status: statusOf(f.Estado),
      startDate: f.FechaInicio || "",
      endDate: f.FechaFin || "",
      createdDate: f.FechaRegistro || item.createdDateTime || "",
      itemWebUrl: item.webUrl || ""
    };
  }

  async function loadCatalog() {
    await resolveCatalog();

    const items = await getAll(
      `/sites/${encodeURIComponent(S.siteId)}/lists/${encodeURIComponent(S.listId)}/items?$expand=fields&$top=500`
    );

    S.surveys = items
      .map(toSurvey)
      .sort((a, b) => (new Date(b.createdDate) || 0) - (new Date(a.createdDate) || 0));
  }

  // =========================================================
  // LIBRO DE EXCEL (Microsoft Forms) VIA GRAPH
  // =========================================================

  // Convierte la ruta escrita en ExcelRuta a una ruta relativa a la raíz de Documentos.
  // Acepta: "EJEMPLO.xlsx", "/EJEMPLO.xlsx", "Documentos/EJEMPLO.xlsx", "Carpeta/EJEMPLO.xlsx"
  function cleanExcelPath(raw) {
    return cell(raw)
      .replace(/\\/g, "/")
      .replace(/^\/+/, "")
      .replace(/^documentos\//i, "")
      .replace(/^shared documents\//i, "")
      .replace(/\/+$/, "");
  }

  // Obtiene el identificador del archivo (driveId + itemId).
  // Primero intenta con ExcelDriveId + ExcelItemId; si no existen, busca por ruta.
  async function resolveExcelItem(s) {
    if (s.excelDriveId && s.excelItemId) {
      return { driveId: s.excelDriveId, itemId: s.excelItemId };
    }

    const path = cleanExcelPath(s.excelPath);

    if (!path) {
      throw new Error("La encuesta no tiene libro de Excel vinculado. Completa ExcelRuta en la lista.");
    }

    if (S.items.has(path)) return S.items.get(path);

    let item;

    try {
      item = await graph(`/sites/${encodeURIComponent(S.siteId)}/drive/root:/${encodePath(path)}`);
    } catch (error) {
      throw new Error(
        `No se encontró el libro "${path}" en tu OneDrive. Revisa ExcelRuta: ` +
        `debe ser la ruta dentro de Documentos, por ejemplo "EJEMPLO.xlsx" o "Carpeta/EJEMPLO.xlsx". ` +
        `Detalle: ${error.message}`
      );
    }

    if (!item?.id) {
      throw new Error(`Microsoft Graph no devolvió el identificador de "${path}".`);
    }

    const resolved = {
      driveId: item.parentReference?.driveId || "",
      itemId: item.id
    };

    S.items.set(path, resolved);
    return resolved;
  }

  // Base de la ruta de Graph para el libro, usando siempre el identificador del archivo.
  async function workbookBase(s) {
    const { driveId, itemId } = await resolveExcelItem(s);

    if (driveId) {
      return `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}`;
    }

    return `/sites/${encodeURIComponent(S.siteId)}/drive/items/${encodeURIComponent(itemId)}`;
  }

  async function readWorkbook(s) {
    await resolveCatalog();

    const base = await workbookBase(s);

    const tables = (await graph(`${base}/workbook/tables`)).value || [];

    if (!tables.length) {
      throw new Error("El libro de Excel no tiene tablas. En Excel, selecciona el rango de respuestas y pulsa Insertar > Tabla.");
    }

    const table = s.excelTable
      ? tables.find(t => normalize(t.name) === normalize(s.excelTable))
      : tables[0];

    if (!table) {
      throw new Error(`No se encontró la tabla "${s.excelTable}" en el libro de Excel.`);
    }

    const tbl = `${base}/workbook/tables/${encodeURIComponent(table.id)}`;

    const [header, rowsRes] = await Promise.all([
      graph(`${tbl}/headerRowRange`),
      graph(`${tbl}/rows`)
    ]);

    return {
      tableName: table.name || "Tabla",
      headers: (header.values?.[0] || []).map(cell),
      rows: (rowsRes.value || []).map(r => r.values?.[0] || []).slice(0, MAX_ROWS),
      fetchedAt: new Date()
    };
  }

  async function loadData(s, force = false) {
    if (!hasWorkbook(s)) {
      S.errors.set(s.listItemId, "Sin libro de Excel vinculado.");
      return null;
    }

    if (!force && S.data.has(s.listItemId)) return S.data.get(s.listItemId);

    try {
      const data = await readWorkbook(s);
      S.data.set(s.listItemId, data);
      S.errors.delete(s.listItemId);
      return data;
    } catch (error) {
      console.warn(`No se pudieron leer las respuestas de "${s.name}":`, error);
      S.data.delete(s.listItemId);
      S.errors.set(s.listItemId, error.message);
      return null;
    }
  }

  // =========================================================
  // ANÁLISIS DE RESPUESTAS
  // =========================================================

  function buildQuestion(h, i, rows) {
    const answers = rows.map(r => cell(r[i])).filter(Boolean);
    const counts = new Map();

    answers.forEach(a => {
      const parts = a.includes(";")
        ? a.split(";").map(x => x.trim()).filter(Boolean)
        : [a];

      parts.forEach(p => counts.set(p, (counts.get(p) || 0) + 1));
    });

    const distinct = counts.size;
    const open = distinct > 15 && distinct / Math.max(answers.length, 1) > 0.6;

    return {
      title: h,
      answered: answers.length,
      multi: answers.some(a => a.includes(";")),
      open,
      options: [...counts.entries()]
        .sort((a, b) => b[1] - a[1])
        .map(([label, count]) => ({
          label,
          count,
          pct: answers.length ? (count / answers.length) * 100 : 0
        })),
      texts: open ? answers.slice(-10).reverse() : []
    };
  }

  function analyze({ headers, rows }) {
    const keys = headers.map(h => normalize(h));
    const idx = list => keys.findIndex(k => list.includes(k));

    const emailIdx = idx(EMAIL_KEYS);
    const nameIdx = idx(NAME_KEYS);
    const startIdx = idx(START_KEYS);
    const hasIdentity = emailIdx >= 0 || nameIdx >= 0;

    const questions = headers
      .map((h, i) => ({ h, i }))
      .filter(c => c.h && !META_KEYS.includes(normalize(c.h)))
      .map(c => buildQuestion(c.h, c.i, rows));

    const participants = rows.map(r => {
      const email = emailIdx >= 0 ? cell(r[emailIdx]) : "";
      const name = nameIdx >= 0 ? cell(r[nameIdx]) : "";

      return {
        name: name || "—",
        email: email || "—",
        start: startIdx >= 0 ? timeCell(r[startIdx]) : "—",
        key: email || name
      };
    });

    const uniqueParticipants = new Set(participants.map(p => p.key).filter(Boolean)).size;

    return { hasIdentity, questions, participants, uniqueParticipants };
  }

  // =========================================================
  // NAVEGACIÓN ENTRE PANELES
  // =========================================================

  function setPanel(name, title = "Encuestas") {
    S.panel = name;

    $("surveys-main").classList.toggle("hidden", name !== "list");
    $("survey-detail").classList.toggle("hidden", name !== "detail");
    $("survey-results").classList.toggle("hidden", name !== "results");

    $("breadcrumb-current").textContent = name === "list" ? "Encuestas" : title;
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  // =========================================================
  // LISTADO
  // =========================================================

  function updateStats() {
    let responses = 0;
    let pending = 0;

    S.surveys.forEach(s => {
      const d = S.data.get(s.listItemId);
      if (d) responses += d.rows.length;
      else pending++;
    });

    $("sv-stat-total").textContent = S.surveys.length;
    $("sv-stat-active").textContent = S.surveys.filter(s => s.status === "Activa").length;
    $("sv-stat-finished").textContent = S.surveys.filter(s => s.status === "Finalizada").length;
    $("sv-stat-responses").textContent = responses;
    $("sv-stat-responses-note").textContent = pending
      ? `${pending} encuesta(s) sin lectura`
      : "Desde los libros de Excel";
  }

  function rowHTML(s) {
    const id = esc(s.listItemId);
    const d = S.data.get(s.listItemId);
    const err = S.errors.get(s.listItemId);

    const responsesCell = d
      ? `<strong>${d.rows.length}</strong>`
      : err
        ? `<span class="sv-na" title="${esc(err)}">Sin lectura</span>`
        : `<span class="sv-na">…</span>`;

    const form = s.formUrl
      ? `<a href="${esc(s.formUrl)}" target="_blank" rel="noopener noreferrer">Formulario ↗</a>`
      : "";

    const edit = isAdmin() && s.itemWebUrl
      ? `<button type="button" data-sv-action="edit" data-id="${id}">Editar</button>`
      : "";

    return `
      <tr>
        <td><button type="button" class="sv-link" data-sv-action="detail" data-id="${id}">${esc(s.name)}</button></td>
        <td>${esc(s.description || "—")}</td>
        <td>${dateLabel(s.createdDate)}</td>
        <td>${dateLabel(s.startDate)}</td>
        <td>${dateLabel(s.endDate)}</td>
        <td>${badge(s.status)}</td>
        <td>${responsesCell}</td>
        <td>
          <div class="sv-actions">
            <button type="button" data-sv-action="results" data-id="${id}">Ver resultados</button>
            ${form}
            <button type="button" data-sv-action="detail" data-id="${id}">Detalle</button>
            ${edit}
          </div>
        </td>
      </tr>`;
  }

  function renderList() {
    const status = $("survey-status");
    const tbody = $("survey-table");

    if (S.catalogError) {
      status.className = "sv-error";
      status.innerHTML = `<strong>No se pudo cargar el catálogo de encuestas.</strong><br>${esc(S.catalogError)}`;
      tbody.innerHTML = "";
      $("survey-count").textContent = "0 encuestas";
      updateStats();
      return;
    }

    if (S.loading && !S.surveys.length) {
      status.className = "empty-state";
      status.innerHTML = `<strong>Cargando encuestas...</strong><p>Consultando el catálogo en SharePoint.</p>`;
    } else {
      status.className = "hidden";
      status.innerHTML = "";
    }

    const q = normalize($("survey-search").value);
    const st = $("survey-status-filter").value;

    const list = S.surveys.filter(s =>
      (!st || s.status === st) &&
      normalize(`${s.name} ${s.description}`).includes(q)
    );

    $("survey-count").textContent = `${list.length} ${list.length === 1 ? "encuesta" : "encuestas"}`;

    tbody.innerHTML = list.map(rowHTML).join("") ||
      `<tr><td colspan="8" class="empty-cell">${S.surveys.length
        ? "No hay encuestas que coincidan con los filtros."
        : "Todavía no hay encuestas registradas en el catálogo."}</td></tr>`;

    updateStats();
  }

  async function loadSurveys(force = false) {
    if (S.loading) return;

    S.loading = true;
    S.catalogError = "";

    if (force) {
      S.data.clear();
      S.errors.clear();
      S.items.clear();
    }

    renderList();

    try {
      await loadCatalog();
      S.loaded = true;
      renderList();

      await Promise.all(S.surveys.map(s =>
        loadData(s, force).then(() => renderList())
      ));

    } catch (error) {
      console.error("Error cargando encuestas:", error);
      S.catalogError = error.message;
      S.loaded = false;
      toast("No se pudieron cargar las encuestas: " + error.message);

    } finally {
      S.loading = false;
      renderList();
    }
  }

  // =========================================================
  // DETALLE
  // =========================================================

  function detailHTML(s) {
    const id = esc(s.listItemId);
    const data = S.data.get(s.listItemId);
    const err = S.errors.get(s.listItemId);

    const source = s.excelPath
      ? esc(cleanExcelPath(s.excelPath))
      : s.excelItemId ? "Vinculado por identificador" : "No vinculado";

    const actions = [
      `<button type="button" data-sv-action="results" data-id="${id}">Ver resultados</button>`,
      s.formUrl
        ? `<a href="${esc(s.formUrl)}" target="_blank" rel="noopener noreferrer">Abrir formulario ↗</a>`
        : "",
      isAdmin() && s.itemWebUrl
        ? `<button type="button" data-sv-action="edit" data-id="${id}">Editar configuración</button>`
        : ""
    ].join("");

    return `
      <div class="sv-actions sv-back">
        <button type="button" data-sv-action="back-list">← Volver al listado</button>
      </div>

      <section class="panel form-panel">
        <div class="form-section-title">
          <span class="section-number">▤</span>
          <div><h2>${esc(s.name)}</h2><p>${esc(s.description || "Sin descripción.")}</p></div>
          ${badge(s.status)}
        </div>

        <div class="sv-detail-grid">
          ${kv("Respuestas", data ? data.rows.length : "—")}
          ${kv("Fecha de registro", dateLabel(s.createdDate))}
          ${kv("Fecha de inicio", dateLabel(s.startDate))}
          ${kv("Fecha de finalización", dateLabel(s.endDate))}
          ${kv("Libro de Excel", source)}
          ${kv("Tabla", esc(data?.tableName || s.excelTable || "Automática"))}
        </div>

        ${err ? `<div class="sv-error">${esc(err)}</div>` : ""}

        <div class="sv-actions">${actions}</div>
      </section>`;
  }

  function openDetail(s) {
    S.current = s;
    setPanel("detail", s.name);
    $("sd-body").innerHTML = detailHTML(s);

    if (!S.data.has(s.listItemId) && hasWorkbook(s)) {
      loadData(s).then(() => {
        if (S.current === s && S.panel === "detail") {
          $("sd-body").innerHTML = detailHTML(s);
        }
        renderList();
      });
    }
  }

  // =========================================================
  // RESULTADOS
  // =========================================================

  function questionHTML(q) {
    if (!q.answered) {
      return `<div class="sv-question"><h3>${esc(q.title)}</h3><div class="sv-q-meta">Sin respuestas.</div></div>`;
    }

    if (q.open) {
      return `
        <div class="sv-question">
          <h3>${esc(q.title)}</h3>
          <div class="sv-q-meta">Respuestas de texto · ${q.answered} en total (se muestran las 10 más recientes)</div>
          ${q.texts.map(t => `<div class="sv-text-answer">${esc(t)}</div>`).join("")}
        </div>`;
    }

    const bars = q.options.map(o => `
      <div class="sv-option">
        <div class="sv-option-label"><span>${esc(o.label)}</span><strong>${o.count} · ${o.pct.toFixed(1)} %</strong></div>
        <div class="bar-track"><i style="width:${Math.min(100, o.pct).toFixed(1)}%"></i></div>
      </div>`).join("");

    return `
      <div class="sv-question">
        <h3>${esc(q.title)}</h3>
        <div class="sv-q-meta">${q.answered} respuestas${q.multi ? " · selección múltiple: los porcentajes pueden sumar más de 100 %" : ""}</div>
        ${bars}
      </div>`;
  }

  function resultsHTML(s, data) {
    const a = analyze(data);
    const id = esc(s.listItemId);
    const total = data.rows.length;

    const nav = `
      <div class="sv-actions sv-back">
        <button type="button" data-sv-action="back-list">← Listado</button>
        <button type="button" data-sv-action="back-detail" data-id="${id}">← Detalle</button>
        <button type="button" data-sv-action="refresh-results" data-id="${id}">↻ Actualizar respuestas</button>
        ${s.formUrl ? `<a href="${esc(s.formUrl)}" target="_blank" rel="noopener noreferrer">Abrir formulario ↗</a>` : ""}
      </div>`;

    const summary = `
      <section class="panel form-panel">
        <div class="form-section-title">
          <span class="section-number">Σ</span>
          <div>
            <h2>${esc(s.name)}</h2>
            <p>Tabla leída: ${esc(data.tableName)} · Actualizado ${esc(data.fetchedAt.toLocaleTimeString("es-PE"))}</p>
          </div>
          ${badge(s.status)}
        </div>

        <div class="sv-detail-grid">
          ${kv("Respuestas recibidas", total)}
          ${kv("Participantes identificados", a.hasIdentity ? a.uniqueParticipants : "No disponible")}
          ${kv("Preguntas", a.questions.length)}
        </div>

        <p class="sv-note">Las respuestas pueden tardar unos minutos en sincronizarse desde Microsoft Forms hacia el libro de Excel.</p>
      </section>`;

    const participation = a.hasIdentity
      ? (a.participants.length
          ? `<div class="table-wrap"><table>
               <thead><tr><th>NOMBRE</th><th>CORREO</th><th>INICIO</th></tr></thead>
               <tbody>${a.participants.slice(0, MAX_PARTICIPANTS).map(p =>
                 `<tr><td>${esc(p.name)}</td><td>${esc(p.email)}</td><td>${esc(p.start)}</td></tr>`).join("")}</tbody>
             </table></div>`
          : `<div class="empty-state compact">Aún no hay respuestas.</div>`)
      : `<div class="empty-state compact">Esta encuesta no incluye correo ni nombre del participante (anónima o sin esas preguntas), por lo que no se puede identificar la participación.</div>`;

    const participationPanel = `
      <section class="panel table-panel">
        <div class="panel-heading">
          <div>
            <div class="section-overline">PARTICIPACIÓN</div>
            <h2>Participantes</h2>
            <p>Personas que respondieron, según los datos del formulario.</p>
          </div>
        </div>
        ${participation}
      </section>`;

    const questions = a.questions.length
      ? a.questions.map(questionHTML).join("")
      : `<div class="empty-state compact">El libro no contiene columnas de preguntas.</div>`;

    const questionsPanel = `
      <section class="panel form-panel">
        <div class="form-section-title">
          <span class="section-number">▦</span>
          <div><h2>Resultados por pregunta</h2><p>Distribución calculada a partir de las respuestas reales del libro.</p></div>
        </div>
        ${questions}
      </section>`;

    return nav + summary + participationPanel + questionsPanel;
  }

  async function openResults(s, force = false) {
    S.current = s;
    setPanel("results", s.name);

    $("sr-body").innerHTML = `
      <div class="empty-state">
        <strong>Leyendo respuestas...</strong>
        <p>Consultando el libro de Excel en Microsoft 365.</p>
      </div>`;

    const data = await loadData(s, force);

    if (S.current !== s || S.panel !== "results") return;

    if (!data) {
      $("sr-body").innerHTML = `
        <div class="sv-actions sv-back">
          <button type="button" data-sv-action="back-list">← Listado</button>
          <button type="button" data-sv-action="back-detail" data-id="${esc(s.listItemId)}">← Detalle</button>
        </div>
        <div class="sv-error">
          <strong>No se pudieron leer las respuestas.</strong><br>
          ${esc(S.errors.get(s.listItemId) || "Error desconocido.")}
        </div>`;
      return;
    }

    $("sr-body").innerHTML = resultsHTML(s, data);
    renderList();
  }

  // =========================================================
  // EVENTOS
  // =========================================================

  document.addEventListener("click", e => {
    const el = e.target.closest("[data-sv-action]");
    if (!el) return;

    const action = el.dataset.svAction;
    const s = S.surveys.find(x => x.listItemId === el.dataset.id) || S.current;

    switch (action) {
      case "detail":
        if (s) openDetail(s);
        break;

      case "results":
        if (s) openResults(s);
        break;

      case "refresh-results":
        if (s) openResults(s, true);
        break;

      case "back-list":
        setPanel("list");
        break;

      case "back-detail":
        if (S.current) openDetail(S.current);
        break;

      case "edit":
        if (!isAdmin()) return toast("No tienes permisos para editar encuestas.");
        if (s?.itemWebUrl) {
          window.open(s.itemWebUrl.replace("DispForm.aspx", "EditForm.aspx"), "_blank", "noopener");
        }
        break;
    }
  });

  $("surveys-refresh").addEventListener("click", () => loadSurveys(true));

  $("surveys-new").addEventListener("click", async () => {
    try {
      await resolveCatalog();
      if (!S.listWebUrl) throw new Error("No se obtuvo la dirección de la lista de encuestas.");
      window.open(`${S.listWebUrl}/Forms/DefaultNew.aspx`, "_blank", "noopener");
    } catch (error) {
      toast(error.message);
    }
  });

  ["survey-search", "survey-status-filter"].forEach(id => {
    $(id).addEventListener("input", () => renderList());
    $(id).addEventListener("change", () => renderList());
  });

  $("survey-clear-filters").addEventListener("click", () => {
    $("survey-search").value = "";
    $("survey-status-filter").value = "";
    renderList();
  });

  // Al entrar a "Encuestas" desde el menú, se carga el catálogo si aún no se ha cargado.
  document.querySelector('[data-view="surveys"]')?.addEventListener("click", () => {
    setPanel("list", "Encuestas");
    if (!S.loaded && !S.loading) loadSurveys();
  });

})();

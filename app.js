
const ORIGINAL_DATA = JSON.parse(JSON.stringify(window.BAGNOLI_DATA || {}));
let appData = JSON.parse(JSON.stringify(ORIGINAL_DATA));
let datasetMode = "Pubblicato";
let charts = {};

const dom = {};

document.addEventListener("DOMContentLoaded", () => {
  cacheDom();
  bindNavigation();
  bindImport();
  bindDrawer();
  initFilters();
  renderAll();
});

function cacheDom(){
  [
    "datasetMode","datasetMeta","datasetGeneratedAt","kpiGrid","summaryBox",
    "timelineSearch","timelineYear","timelineType","timelineList","timelineExportBtn",
    "decretiSearch","decretiYear","decretiCategoria","decretiFunzione","decretiTableBody","decretiExportBtn",
    "cdrSearch","cdrYear","cdrCategoria","cdrTableBody","cdrExportBtn",
    "relazioniAutoBody","relazioniCdrBody","relazioniDecExportBtn","relazioniCdrExportBtn",
    "archivioSearch","archivioTipo","archivioAnno","archivioBody","archivioExportBtn",
    "anomalieSearch","anomalieTipo","anomalieBody","anomalieExportBtn",
    "excelUpload","resetDatasetBtn","detailDrawer","drawerBackdrop","drawerCloseBtn","drawerTitle","drawerContent","drawerEyebrow"
  ].forEach(id => dom[id] = document.getElementById(id));
}

function bindNavigation(){
  document.querySelectorAll(".nav-btn").forEach(btn => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".nav-btn").forEach(x => x.classList.remove("active"));
      document.querySelectorAll(".content-section").forEach(x => x.classList.remove("active"));
      btn.classList.add("active");
      document.getElementById(`section-${btn.dataset.section}`).classList.add("active");
    });
  });
}

function bindImport(){
  dom.excelUpload.addEventListener("change", async (event) => {
    const file = event.target.files?.[0];
    if (!file) return;
    try{
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
      appData = workbookToAppData(workbook, file.name);
      datasetMode = "Excel caricato localmente";
      initFilters();
      renderAll();
    } catch (error){
      console.error(error);
      alert("Non è stato possibile leggere il file Excel selezionato. Verificare la struttura del workbook.");
    } finally {
      dom.excelUpload.value = "";
    }
  });

  dom.resetDatasetBtn.addEventListener("click", () => {
    appData = JSON.parse(JSON.stringify(ORIGINAL_DATA));
    datasetMode = "Pubblicato";
    initFilters();
    renderAll();
  });
}

function bindDrawer(){
  const close = () => dom.detailDrawer.classList.remove("open");
  dom.drawerBackdrop.addEventListener("click", close);
  dom.drawerCloseBtn.addEventListener("click", close);
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") close();
  });
}

function initFilters(){
  fillSelect(dom.timelineYear, yearOptions(), "Tutti gli anni");
  fillSelect(dom.decretiYear, yearOptions(), "Tutti gli anni");
  fillSelect(dom.cdrYear, yearOptions(), "Tutti gli anni");
  fillSelect(dom.archivioAnno, yearOptions(), "Tutti gli anni");
  fillSelect(dom.decretiCategoria, uniqueValues(appData.decreti, "macro_categoria"), "Tutte le macro-categorie");
  fillSelect(dom.decretiFunzione, uniqueValues(appData.decreti, "funzione_prevalente"), "Tutte le funzioni");
  fillSelect(dom.cdrCategoria, uniqueValues(appData.cdr, "macro_categoria"), "Tutte le macro-categorie");

  [
    dom.timelineSearch, dom.timelineYear, dom.timelineType,
    dom.decretiSearch, dom.decretiYear, dom.decretiCategoria, dom.decretiFunzione,
    dom.cdrSearch, dom.cdrYear, dom.cdrCategoria,
    dom.archivioSearch, dom.archivioTipo, dom.archivioAnno,
    dom.anomalieSearch, dom.anomalieTipo
  ].forEach(el => el && el.addEventListener("input", renderAll));

  dom.timelineExportBtn.onclick = () => downloadCsv(filteredTimeline(), "timeline_bagnoli.csv");
  dom.decretiExportBtn.onclick = () => downloadCsv(filteredDecreti(), "decreti_bagnoli.csv");
  dom.cdrExportBtn.onclick = () => downloadCsv(filteredCdr(), "cabine_regia_bagnoli.csv");
  dom.relazioniDecExportBtn.onclick = () => downloadCsv(relazioniAutoCross(), "relazioni_decreti.csv");
  dom.relazioniCdrExportBtn.onclick = () => downloadCsv(appData.cdrRelazioni || [], "relazioni_cdr_decreti.csv");
  dom.archivioExportBtn.onclick = () => downloadCsv(filteredArchivio(), "archivio_bagnoli.csv");
  dom.anomalieExportBtn.onclick = () => downloadCsv(filteredAnomalie(), "anomalie_bagnoli.csv");
}

function renderAll(){
  renderDatasetHeader();
  renderKpi();
  renderSummary();
  renderCharts();
  renderTimeline();
  renderDecreti();
  renderCdr();
  renderRelazioni();
  renderArchivio();
  renderAnomalie();
}

function renderDatasetHeader(){
  dom.datasetMode.textContent = datasetMode;
  const meta = appData.meta || {};
  dom.datasetMeta.textContent = `${meta.source_file || "Dataset interno"} · versione ${meta.version || "1.0.0"}`;
  dom.datasetGeneratedAt.textContent = formatDate(meta.generated_at) || "—";
}

function getStats(){
  const decreti = appData.decreti || [];
  const cdr = appData.cdr || [];
  const decretiArchivio = appData.decretiArchivio || [];
  const cdrArchivio = appData.cdrArchivio || [];
  const anomalie = [...(appData.anomalieDecreti || []), ...(appData.anomalieCdr || [])];
  return {
    decreti: decreti.length,
    decretiArchivio: decretiArchivio.length,
    duplicatiDecreti: decretiArchivio.filter(x => truthy(x.duplicato) && String(x.duplicato).toLowerCase() !== "no").length,
    richiamoCabina: decreti.filter(x => truthy(x.richiama_cabina_regia)).length,
    cdr: cdr.length,
    cdrArchivio: cdrArchivio.length,
    anomalie: anomalie.length,
    relazioniDecreti: relazioniAutoCross().length + (appData.cdrRelazioni || []).length
  };
}

function renderKpi(){
  const stats = getStats();
  const cards = [
    {label:"Decreti master", value:stats.decreti, sub:"Record unici classificati"},
    {label:"Archivio decreti", value:stats.decretiArchivio, sub:`Duplicati rilevati: ${stats.duplicatiDecreti}`},
    {label:"Cabine di regia", value:stats.cdr, sub:"Sedute e dossier istruttori"},
    {label:"Archivio CdR", value:stats.cdrArchivio, sub:"File e fascicoli correlati"},
    {label:"Relazioni", value:stats.relazioniDecreti, sub:"Collegamenti tra atti"},
    {label:"Anomalie", value:stats.anomalie, sub:"Record da verificare"}
  ];
  dom.kpiGrid.innerHTML = cards.map(card => `
    <article class="kpi-card">
      <h3>${escapeHtml(card.label)}</h3>
      <span class="value">${escapeHtml(String(card.value))}</span>
      <span class="sub">${escapeHtml(card.sub)}</span>
    </article>
  `).join("");
}

function renderSummary(){
  const stats = getStats();
  const anniDec = countBy(appData.decreti || [], "anno");
  const anniCdr = countBy(appData.cdr || [], "anno");
  const topCat = topEntries(countBy(appData.decreti || [], "macro_categoria"), 3);
  const items = [
    `Il dataset attivo comprende <strong>${stats.decreti}</strong> decreti master e <strong>${stats.cdr}</strong> record relativi alle Cabine di regia.`,
    `L’archivio documentale aggrega <strong>${stats.decretiArchivio + stats.cdrArchivio}</strong> file complessivi, con focus distinto tra attuazione e governance.`,
    `Le principali macro-categorie dei decreti risultano: <strong>${escapeHtml(topCat.map(([k,v]) => `${k} (${v})`).join("; "))}</strong>.`,
    `La distribuzione annuale dei decreti copre il periodo <strong>${Object.keys(anniDec).sort().join(", ")}</strong>; per le Cabine di regia emergono i riferimenti annuali <strong>${Object.keys(anniCdr).sort().join(", ") || "n.d."}</strong>.`,
    `Le anomalie attualmente censite sono <strong>${stats.anomalie}</strong> e costituiscono un presidio operativo utile per il consolidamento del fascicolo digitale.`
  ];
  dom.summaryBox.innerHTML = items.map(text => `<div class="summary-item">${text}</div>`).join("");
}

function renderCharts(){
  drawChart("decretiPerAnnoChart", {
    type: "bar",
    labels: sortedKeys(countBy(appData.decreti || [], "anno")),
    values: sortedValues(countBy(appData.decreti || [], "anno"))
  }, "Decreti");

  drawChart("cdrPerAnnoChart", {
    type: "bar",
    labels: sortedKeys(countBy(appData.cdr || [], "anno")),
    values: sortedValues(countBy(appData.cdr || [], "anno"))
  }, "Cabine di regia");

  const topMacro = topEntries(countBy(appData.decreti || [], "macro_categoria"), 8);
  drawChart("macroDecretiChart", {
    type: "bar",
    labels: topMacro.map(x => x[0]),
    values: topMacro.map(x => x[1])
  }, "Macro-categorie");
}

function drawChart(canvasId, data, label){
  if (charts[canvasId]) charts[canvasId].destroy();
  const ctx = document.getElementById(canvasId);
  charts[canvasId] = new Chart(ctx, {
    type: data.type,
    data: {
      labels: data.labels,
      datasets: [{
        label,
        data: data.values,
        borderWidth: 1,
        borderRadius: 8
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { display: false }
      },
      scales: {
        y: { beginAtZero: true, ticks: { precision: 0 } }
      }
    }
  });
}

function filteredTimeline(){
  const query = normalize(dom.timelineSearch.value);
  const year = dom.timelineYear.value;
  const type = dom.timelineType.value;

  const timeline = [
    ...(appData.decreti || []).map(item => ({
      kind: "Decreto",
      id: item.id_decreto,
      date: item.data_atto,
      year: String(item.anno || ""),
      title: item.oggetto,
      category: item.macro_categoria,
      phase: item.fase_procedimentale,
      excerpt: item.decisione_chiave || item.adempimenti_scadenze || item.procedimento_intervento || "",
      raw: item
    })),
    ...(appData.cdr || []).map(item => ({
      kind: "Cabina di regia",
      id: item.id_cdr,
      date: item.data_riferimento,
      year: String(item.anno || ""),
      title: item.oggetto,
      category: item.macro_categoria,
      phase: item.fase_procedimentale,
      excerpt: item.focus_principale || item.decisione_chiave || "",
      raw: item
    }))
  ].sort((a,b) => safeDate(b.date) - safeDate(a.date));

  return timeline.filter(item => {
    const matchesYear = !year || item.year === year;
    const matchesType = !type || item.kind === type;
    const haystack = normalize([item.title, item.category, item.phase, item.excerpt, item.id].join(" "));
    const matchesQuery = !query || haystack.includes(query);
    return matchesYear && matchesType && matchesQuery;
  });
}

function renderTimeline(){
  const items = filteredTimeline();
  if (!items.length){
    dom.timelineList.innerHTML = `<div class="empty-state">Nessun record corrisponde ai filtri selezionati.</div>`;
    return;
  }
  dom.timelineList.innerHTML = items.map((item, index) => `
    <article class="timeline-item" data-view="timeline" data-index="${index}">
      <div class="timeline-date">${escapeHtml(formatDate(item.date))}</div>
      <div>
        <div class="timeline-meta">
          ${badge(item.kind, item.kind === "Decreto" ? "info" : "success")}
          ${badge(item.category || "n.d.", "neutral")}
          ${item.phase ? badge(item.phase, "neutral") : ""}
        </div>
        <h3 class="timeline-title">${escapeHtml(item.title || item.id)}</h3>
        <p class="timeline-excerpt">${escapeHtml(item.excerpt || "Nessuna nota di sintesi disponibile.")}</p>
      </div>
    </article>
  `).join("");
  dom.timelineList.querySelectorAll(".timeline-item").forEach((node) => {
    node.addEventListener("click", () => {
      const item = items[Number(node.dataset.index)];
      showDetails(item.title || item.id, item.raw, item.kind);
    });
  });
}

function filteredDecreti(){
  const query = normalize(dom.decretiSearch.value);
  const year = dom.decretiYear.value;
  const categoria = dom.decretiCategoria.value;
  const funzione = dom.decretiFunzione.value;
  return (appData.decreti || []).filter(item => {
    const matchesYear = !year || String(item.anno || "") === year;
    const matchesCategoria = !categoria || String(item.macro_categoria || "") === categoria;
    const matchesFunzione = !funzione || String(item.funzione_prevalente || "") === funzione;
    const haystack = normalize(Object.values(item).join(" "));
    const matchesQuery = !query || haystack.includes(query);
    return matchesYear && matchesCategoria && matchesFunzione && matchesQuery;
  }).sort((a,b) => safeDate(b.data_atto) - safeDate(a.data_atto));
}

function renderDecreti(){
  const rows = filteredDecreti();
  if (!rows.length){
    dom.decretiTableBody.innerHTML = `<tr><td colspan="8"><div class="empty-state">Nessun decreto corrisponde ai filtri correnti.</div></td></tr>`;
    return;
  }
  dom.decretiTableBody.innerHTML = rows.map((item, index) => `
    <tr data-index="${index}">
      <td>${escapeHtml(item.id_decreto || "")}</td>
      <td>${escapeHtml(String(item.anno || ""))}</td>
      <td>${escapeHtml(String(item.numero_decreto || ""))}</td>
      <td>${escapeHtml(formatDate(item.data_atto))}</td>
      <td>${escapeHtml(item.macro_categoria || "")}</td>
      <td>${escapeHtml(item.fase_procedimentale || "")}</td>
      <td>${escapeHtml(item.oggetto || "")}</td>
      <td>${badge(item.stato_record || "n.d.", classifyStatus(item.stato_record))}</td>
    </tr>
  `).join("");
  dom.decretiTableBody.querySelectorAll("tr").forEach(node => {
    node.addEventListener("click", () => showDetails("Decreto", rows[Number(node.dataset.index)], "Decreto"));
  });
}

function filteredCdr(){
  const query = normalize(dom.cdrSearch.value);
  const year = dom.cdrYear.value;
  const categoria = dom.cdrCategoria.value;
  return (appData.cdr || []).filter(item => {
    const matchesYear = !year || String(item.anno || "") === year;
    const matchesCategoria = !categoria || String(item.macro_categoria || "") === categoria;
    const haystack = normalize(Object.values(item).join(" "));
    const matchesQuery = !query || haystack.includes(query);
    return matchesYear && matchesCategoria && matchesQuery;
  }).sort((a,b) => safeDate(b.data_riferimento) - safeDate(a.data_riferimento));
}

function renderCdr(){
  const rows = filteredCdr();
  if (!rows.length){
    dom.cdrTableBody.innerHTML = `<tr><td colspan="7"><div class="empty-state">Nessun record di Cabina di regia corrisponde ai filtri correnti.</div></td></tr>`;
    return;
  }
  dom.cdrTableBody.innerHTML = rows.map((item, index) => `
    <tr data-index="${index}">
      <td>${escapeHtml(item.id_cdr || "")}</td>
      <td>${escapeHtml(String(item.anno || ""))}</td>
      <td>${escapeHtml(formatDate(item.data_riferimento))}</td>
      <td>${escapeHtml(item.natura_record || "")}</td>
      <td>${escapeHtml(item.macro_categoria || "")}</td>
      <td>${escapeHtml(item.oggetto || "")}</td>
      <td>${badge(item.stato_documentazione || item.stato_record || "n.d.", classifyStatus(item.stato_documentazione || item.stato_record))}</td>
    </tr>
  `).join("");
  dom.cdrTableBody.querySelectorAll("tr").forEach(node => {
    node.addEventListener("click", () => showDetails("Cabina di regia", rows[Number(node.dataset.index)], "Cabina di regia"));
  });
}

function relazioniAutoCross(){
  return (appData.relazioniAuto || []).filter(item => String(item.id_atto_origine || "") !== String(item.id_atto_destinazione_probabile || ""));
}

function renderRelazioni(){
  const autoRows = relazioniAutoCross();
  dom.relazioniAutoBody.innerHTML = autoRows.length ? autoRows.map((item, index) => `
    <tr data-kind="auto" data-index="${index}">
      <td>${escapeHtml(item.id_atto_origine || "")}</td>
      <td>${escapeHtml(item.riferimento_testuale || "")}</td>
      <td>${escapeHtml(item.id_atto_destinazione_probabile || "")}</td>
      <td>${escapeHtml(item.relazione_probabile || "")}</td>
    </tr>
  `).join("") : `<tr><td colspan="4"><div class="empty-state">Non risultano relazioni automatiche incrociate oltre i richiami autoreferenziali.</div></td></tr>`;

  const cdrRows = appData.cdrRelazioni || [];
  dom.relazioniCdrBody.innerHTML = cdrRows.length ? cdrRows.map((item, index) => `
    <tr data-kind="cdrrel" data-index="${index}">
      <td>${escapeHtml(item.id_atto_origine || "")}</td>
      <td>${escapeHtml(item.riferimento_testuale || "")}</td>
      <td>${escapeHtml(item.id_atto_destinazione_probabile || "")}</td>
      <td>${escapeHtml(item.esito_matching || "")}</td>
    </tr>
  `).join("") : `<tr><td colspan="4"><div class="empty-state">Non risultano relazioni formalizzate Cabina di regia → Decreti.</div></td></tr>`;

  dom.relazioniAutoBody.querySelectorAll("tr[data-index]").forEach(node => {
    node.addEventListener("click", () => showDetails("Relazione tra decreti", autoRows[Number(node.dataset.index)], "Relazione"));
  });
  dom.relazioniCdrBody.querySelectorAll("tr[data-index]").forEach(node => {
    node.addEventListener("click", () => showDetails("Relazione Cabina di regia → Decreto", cdrRows[Number(node.dataset.index)], "Relazione"));
  });
}

function filteredArchivio(){
  const query = normalize(dom.archivioSearch.value);
  const type = dom.archivioTipo.value;
  const year = dom.archivioAnno.value;
  const decreti = (appData.decretiArchivio || []).map(item => ({
    tipo: "decreto",
    id: item.id_decreto,
    anno: String(item.anno || ""),
    data: item.data_atto,
    nome_file: item.nome_file,
    percorso_file: item.percorso_file,
    qualita: [item.duplicato, item.ocr_o_verifica_manuale].filter(Boolean).join("; "),
    raw: item
  }));
  const cdr = (appData.cdrArchivio || []).map(item => ({
    tipo: "cdr",
    id: item.id_cdr,
    anno: String(item.anno || ""),
    data: item.data_riferimento,
    nome_file: item.nome_file,
    percorso_file: item.percorso_file,
    qualita: [item.duplicato_probabile, item.ocr_o_verifica_manuale].filter(Boolean).join("; "),
    raw: item
  }));
  return [...decreti, ...cdr].filter(item => {
    const matchesType = !type || item.tipo === type;
    const matchesYear = !year || item.anno === year;
    const haystack = normalize([item.id, item.nome_file, item.percorso_file, item.qualita].join(" "));
    const matchesQuery = !query || haystack.includes(query);
    return matchesType && matchesYear && matchesQuery;
  }).sort((a,b) => safeDate(b.data) - safeDate(a.data));
}

function renderArchivio(){
  const rows = filteredArchivio();
  if (!rows.length){
    dom.archivioBody.innerHTML = `<tr><td colspan="7"><div class="empty-state">Nessun file corrisponde ai filtri selezionati.</div></td></tr>`;
    return;
  }
  dom.archivioBody.innerHTML = rows.map((item, index) => `
    <tr data-index="${index}">
      <td>${badge(item.tipo === "decreto" ? "Archivio decreti" : "Archivio CdR", item.tipo === "decreto" ? "info" : "success")}</td>
      <td>${escapeHtml(item.id || "")}</td>
      <td>${escapeHtml(item.anno || "")}</td>
      <td>${escapeHtml(formatDate(item.data))}</td>
      <td>${escapeHtml(item.nome_file || "")}</td>
      <td>${escapeHtml(item.percorso_file || "")}</td>
      <td>${badge(item.qualita || "Regolare", classifyStatus(item.qualita || "Regolare"))}</td>
    </tr>
  `).join("");
  dom.archivioBody.querySelectorAll("tr").forEach(node => {
    node.addEventListener("click", () => showDetails("Archivio file", rows[Number(node.dataset.index)].raw, "Archivio"));
  });
}

function filteredAnomalie(){
  const query = normalize(dom.anomalieSearch.value);
  const type = dom.anomalieTipo.value;
  const decreti = (appData.anomalieDecreti || []).map(item => ({
    tipo: "decreto",
    id: item.id_decreto,
    nome: item.nome_file || item.nome_file_o_cartella,
    criticita: item.criticita_rilevata,
    azione: item.azione_suggerita,
    raw: item
  }));
  const cdr = (appData.anomalieCdr || []).map(item => ({
    tipo: "cdr",
    id: item.id_cdr,
    nome: item.nome_file || item.nome_file_o_cartella,
    criticita: item.criticita_rilevata,
    azione: item.azione_suggerita,
    raw: item
  }));
  return [...decreti, ...cdr].filter(item => {
    const matchesType = !type || item.tipo === type;
    const haystack = normalize([item.id, item.nome, item.criticita, item.azione].join(" "));
    const matchesQuery = !query || haystack.includes(query);
    return matchesType && matchesQuery;
  });
}

function renderAnomalie(){
  const rows = filteredAnomalie();
  if (!rows.length){
    dom.anomalieBody.innerHTML = `<tr><td colspan="5"><div class="empty-state">Nessuna anomalia corrisponde ai filtri selezionati.</div></td></tr>`;
    return;
  }
  dom.anomalieBody.innerHTML = rows.map((item, index) => `
    <tr data-index="${index}">
      <td>${badge(item.tipo === "decreto" ? "Decreto" : "Cabina di regia", item.tipo === "decreto" ? "warn" : "danger")}</td>
      <td>${escapeHtml(item.id || "")}</td>
      <td>${escapeHtml(item.nome || "")}</td>
      <td>${escapeHtml(item.criticita || "")}</td>
      <td>${escapeHtml(item.azione || "")}</td>
    </tr>
  `).join("");
  dom.anomalieBody.querySelectorAll("tr").forEach(node => {
    node.addEventListener("click", () => showDetails("Anomalia", rows[Number(node.dataset.index)].raw, "Anomalia"));
  });
}

function showDetails(title, record, eyebrow="Dettaglio"){
  dom.drawerEyebrow.textContent = eyebrow;
  dom.drawerTitle.textContent = title || "Dettaglio record";
  const entries = Object.entries(record || {}).filter(([,value]) => value !== null && value !== undefined && value !== "");
  dom.drawerContent.innerHTML = `<div class="detail-grid">${
    entries.map(([key, value]) => `
      <div class="detail-row">
        <span class="detail-key">${escapeHtml(labelize(key))}</span>
        <span class="detail-value">${renderValue(key, value)}</span>
      </div>
    `).join("")
  }</div>`;
  dom.detailDrawer.classList.add("open");
}

function renderValue(key, value){
  const text = formatMaybeDate(value);
  if (String(key).toLowerCase().includes("percorso") || String(key).toLowerCase().includes("file")) {
    const href = String(value);
    if (/\.(pdf|doc|docx|xls|xlsx)$/i.test(href)) {
      return `<a href="${escapeAttribute(href)}" target="_blank" rel="noopener noreferrer">${escapeHtml(text)}</a>`;
    }
  }
  return escapeHtml(text);
}

function downloadCsv(rows, filename){
  if (!rows || !rows.length){
    alert("Nessun dato disponibile per l'esportazione.");
    return;
  }
  const normalized = rows.map(row => normalizeExportRow(row));
  const headers = Array.from(new Set(normalized.flatMap(row => Object.keys(row))));
  const csv = [
    headers.join(";"),
    ...normalized.map(row => headers.map(h => csvValue(row[h] ?? "")).join(";"))
  ].join("\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  link.click();
  URL.revokeObjectURL(url);
}

function normalizeExportRow(row){
  if (row && row.raw) return row.raw;
  return row;
}

function csvValue(value){
  const text = String(value).replace(/"/g, '""');
  return `"${text}"`;
}

function fillSelect(select, values, placeholder){
  if (!select) return;
  const current = select.value;
  const options = [`<option value="">${escapeHtml(placeholder)}</option>`]
    .concat(values.map(value => `<option value="${escapeAttribute(String(value))}">${escapeHtml(String(value))}</option>`));
  select.innerHTML = options.join("");
  if (values.includes(current)) select.value = current;
}

function yearOptions(){
  const years = new Set([
    ...(appData.decreti || []).map(x => String(x.anno || "")),
    ...(appData.cdr || []).map(x => String(x.anno || "")),
    ...(appData.decretiArchivio || []).map(x => String(x.anno || "")),
    ...(appData.cdrArchivio || []).map(x => String(x.anno || "")),
  ]);
  return Array.from(years).filter(Boolean).sort();
}

function uniqueValues(rows, field){
  return Array.from(new Set((rows || []).map(x => x[field]).filter(Boolean))).sort((a,b) => String(a).localeCompare(String(b), "it"));
}

function countBy(rows, field){
  const out = {};
  (rows || []).forEach(row => {
    const key = row[field] || "n.d.";
    out[key] = (out[key] || 0) + 1;
  });
  return out;
}

function topEntries(obj, limit=5){
  return Object.entries(obj).sort((a,b) => b[1]-a[1]).slice(0, limit);
}

function sortedKeys(obj){
  return Object.keys(obj).sort((a,b) => String(a).localeCompare(String(b), "it", {numeric:true}));
}

function sortedValues(obj){
  return sortedKeys(obj).map(key => obj[key]);
}

function badge(text, type="neutral"){
  return `<span class="badge ${type}">${escapeHtml(String(text))}</span>`;
}

function classifyStatus(text){
  const value = normalize(text);
  if (!value || value === "n.d.") return "neutral";
  if (/(anom|crit|duplica|ocr|verifica|manuale|miscolloc|incongruenza)/.test(value)) return "danger";
  if (/(valid|esatto|verificat|regolare|completo)/.test(value)) return "success";
  if (/(bozza|istrutt|parziale|correlat)/.test(value)) return "warn";
  return "info";
}

function labelize(key){
  return String(key).replace(/_/g, " ").replace(/\b\w/g, ch => ch.toUpperCase());
}

function formatDate(value){
  if (!value) return "";
  const date = safeDate(value);
  if (Number.isNaN(date.getTime())) return String(value);
  return new Intl.DateTimeFormat("it-IT", { day:"2-digit", month:"2-digit", year:"numeric" }).format(date);
}

function formatMaybeDate(value){
  if (value instanceof Date) return formatDate(value);
  if (typeof value === "string" && /^\d{4}-\d{2}-\d{2}/.test(value)) return formatDate(value);
  return String(value);
}

function safeDate(value){
  if (value instanceof Date) return value;
  const parsed = new Date(value);
  if (!Number.isNaN(parsed.getTime())) return parsed;
  return new Date(0);
}

function normalize(value){
  return String(value || "").toLowerCase().normalize("NFD").replace(/\p{Diacritic}/gu,"").trim();
}

function truthy(value){
  if (value === null || value === undefined) return false;
  return String(value).trim() !== "" && String(value).toLowerCase() !== "no";
}

function escapeHtml(value){
  return String(value)
    .replace(/&/g,"&amp;")
    .replace(/</g,"&lt;")
    .replace(/>/g,"&gt;")
    .replace(/"/g,"&quot;")
    .replace(/'/g,"&#39;");
}

function escapeAttribute(value){
  return escapeHtml(value).replace(/"/g, "&quot;");
}

function workbookToAppData(workbook, fileName){
  return {
    meta: {
      title: "Gestionale atti Bagnoli Coroglio",
      source_file: fileName,
      generated_at: new Date().toISOString(),
      version: "1.0.0",
      timezone: "Europe/Rome"
    },
    decreti: sheetToObjects(workbook, "01_Decreti_master"),
    decretiArchivio: sheetToObjects(workbook, "02_Archivio_file"),
    relazioniAuto: sheetToObjects(workbook, "03_Relazioni_auto"),
    tassonomia: sheetToObjects(workbook, "04_Tassonomia"),
    cruscotto: sheetToObjects(workbook, "05_Cruscotto"),
    anomalieDecreti: sheetToObjects(workbook, "06_Anomalie"),
    cdr: sheetToObjects(workbook, "07_CdR_master"),
    cdrArchivio: sheetToObjects(workbook, "08_CdR_archivio"),
    cdrRelazioni: sheetToObjects(workbook, "09_CdR_relazioni_decreti"),
    anomalieCdr: sheetToObjects(workbook, "10_CdR_anomalie")
  };
}

function sheetToObjects(workbook, sheetName, headerRow=4, startRow=5){
  const sheet = workbook.Sheets[sheetName];
  if (!sheet) return [];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: "" });
  const headers = rows[headerRow - 1] || [];
  return rows.slice(startRow - 1)
    .filter(row => row.some(cell => String(cell ?? "").trim() !== ""))
    .map(row => {
      const obj = {};
      headers.forEach((header, index) => {
        if (header !== null && header !== undefined && String(header).trim() !== "") {
          obj[String(header)] = normalizeCellValue(row[index]);
        }
      });
      return obj;
    });
}

function normalizeCellValue(value){
  if (value === null || value === undefined) return "";
  if (value instanceof Date) return value.toISOString();
  if (typeof value === "number" && value > 20000 && value < 60000) {
    const excelDate = XLSX.SSF.parse_date_code(value);
    if (excelDate) {
      const jsDate = new Date(Date.UTC(excelDate.y, excelDate.m - 1, excelDate.d));
      return jsDate.toISOString();
    }
  }
  return value;
}

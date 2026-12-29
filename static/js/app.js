/* --- Paperless Tax Exporter · Frontend v2.2 -------------------------- */

const $ = id => document.getElementById(id);

let allTags          = [];
let defaultTags      = [];    // Namen aus DEFAULT_TAGS
let allDoctypes      = [];
let selectedTags     = new Set();
let doctypeDropdown  = null;  // createChipDropdown Handle für Dokumenttypen
let pollTimer    = null;   // setTimeout-Handle (ersetzt setInterval)
let pollRunning  = false;  // true solange ein fetch läuft → keine Parallelinstanz
let lastLogCount = 0;
let pollFailures = 0;      // Statusabfragen in Folge ohne Antwort

// --- Init --------------------------------------------------------------
document.addEventListener("DOMContentLoaded", () => {
  const fy = $("footer-year");
  if (fy) fy.textContent = new Date().getFullYear();

  buildYearButtons();
  loadFilters();
  checkConnection();
  resumeRunningJob();
  updateOutputPath();

  $("date-from").addEventListener("change", () => { clearActiveYear(); updateInfo(); updateSubfolderPreview(); });
  $("date-to").addEventListener("change",   () => { clearActiveYear(); updateInfo(); });
  initSubfolderPicker();

  $("btn-stage0").addEventListener("click",  () => startExport("stage0"));
  $("btn-stage1").addEventListener("click",  () => startExport("stage1"));
  $("btn-both").addEventListener("click",    () => startExport("both"));
  $("btn-stage2").addEventListener("click",  () => startExport("stage2"));
  $("btn-cancel").addEventListener("click",  cancelJob);
  $("new-export-btn").addEventListener("click", resetUI);
  initBankMatchUI();
  initStbPackageUI();

  // Segmented Control für Datumsfeld (Issue #10)
  // A4: ARIA radiogroup-Pattern mit Arrow-Key-Navigation
  updateDateToggleHint();
  const pillBtns = Array.from(document.querySelectorAll('.pill-btn'));
  pillBtns.forEach((btn, idx) => {
    btn.addEventListener('click', () => activatePill(btn));
    btn.addEventListener('keydown', e => {
      let next = null;
      if (e.key === 'ArrowRight' || e.key === 'ArrowDown') {
        e.preventDefault();
        next = pillBtns[(idx + 1) % pillBtns.length];
      } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') {
        e.preventDefault();
        next = pillBtns[(idx - 1 + pillBtns.length) % pillBtns.length];
      }
      if (next) { activatePill(next); next.focus(); }
    });
  });

  function activatePill(btn) {
    pillBtns.forEach(b => {
      b.classList.remove('pill-active');
      b.setAttribute('aria-pressed', 'false');
      b.setAttribute('tabindex', '-1');
    });
    btn.classList.add('pill-active');
    btn.setAttribute('aria-pressed', 'true');
    btn.setAttribute('tabindex', '0');
    updateDateToggleHint();
    updateInfo();
  }
  // Nur aktiven Pill im Tab-Pfad (roving tabindex)
  pillBtns.forEach(b => b.setAttribute('tabindex', b.classList.contains('pill-active') ? '0' : '-1'));
});

// --- Verbindungscheck --------------------------------------------------
// SVG-Icons für Connection-Badge (S1: nicht nur Farbe)
const BADGE_ICONS = {
  checking: '<svg class="badge-icon" width="10" height="10" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3"><circle cx="12" cy="12" r="10"/></svg>',
  ok:       '<svg class="badge-icon" width="10" height="10" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3"><polyline points="20 6 9 17 4 12"/></svg>',
  error:    '<svg class="badge-icon" width="10" height="10" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>',
};

function setBadge(state, text, title = "") {
  const badge = $("connection-status");
  badge.className = `badge badge-${state}`;
  badge.title     = title;
  badge.innerHTML = (BADGE_ICONS[state] || "") + `<span class="badge-label">${text}</span>`;
}

// S4: Globaler API-Fehler-Banner (Paperless nicht erreichbar)
function showGlobalError(msg) {
  let banner = $("global-error-banner");
  if (!banner) {
    banner = document.createElement("div");
    banner.id        = "global-error-banner";
    banner.setAttribute("role", "alert");
    banner.className = "global-error-banner";
    banner.innerHTML = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg><span id="global-error-text"></span><button class="global-error-retry" onclick="checkConnection(); loadFilters();" title="Erneut versuchen">Verbindung wiederherstellen</button>';
    document.querySelector(".main").prepend(banner);
  }
  $("global-error-text").textContent = msg;
  banner.classList.remove("hidden");
}

function hideGlobalError() {
  const banner = $("global-error-banner");
  if (banner) banner.classList.add("hidden");
}

async function checkConnection() {
  setBadge("checking", "Verbinde…");
  try {
    const res  = await fetch("/api/health");
    const data = await res.json();
    if (!data.token_configured) {
      setBadge("error", "Token nicht konfiguriert", "PAPERLESS_TOKEN fehlt – bitte .env auf dem NAS anlegen");
      showGlobalError("PAPERLESS_TOKEN nicht konfiguriert. Bitte .env auf dem NAS anlegen und Container neu starten.");
    } else if (data.paperless_reachable === false) {
      setBadge("error", "Paperless nicht erreichbar", data.error || "");
      showGlobalError("Paperless NGX ist nicht erreichbar. Bitte Verbindung und URL prüfen.");
    } else {
      const ollama = data.ollama_available ? " · KI bereit" : " · KI nicht erreichbar";
      setBadge("ok", "Paperless verbunden" + ollama, data.ollama_status || "");
      hideGlobalError();
    }
  } catch {
    setBadge("error", "Verbindungsfehler");
    showGlobalError("Verbindung zur App unterbrochen. Bitte Seite neu laden.");
  }
}

// --- Output-Pfad + Unterordner (Issue #9, Issue #12 Schritt 4: Picker) ------
// Allowlist-Regex (spiegelt Backend-Validierung exakt)
const SUBFOLDER_RE = /^[A-Za-z0-9_\-]{1,50}$/;

async function updateOutputPath() {
  try {
    const res  = await fetch("/api/config");
    const data = await res.json();
    if (data.output_dir) {
      $("output-path-text").textContent = data.output_dir + "/{Jahr}/";
    }
  } catch {
    $("output-path-text").textContent = "(konfigurierter Ausgabepfad auf dem NAS)";
  }
}

// Liefert den aktuell gewählten Unterordner-Wert (hidden input)
function getSubfolder() {
  return ($("subfolder-input").value || "").trim();
}

// Pfad-Vorschau unter dem Picker-Button aktualisieren
function updateSubfolderPreview() {
  const val     = getSubfolder();
  const preview = $("subfolder-preview");
  if (!val) {
    preview.classList.add("hidden");
    return;
  }
  const year = $("date-from").value ? $("date-from").value.slice(0, 4) : "{Jahr}";
  preview.textContent = `→ ${year}/${val}/Belege/`;
  preview.classList.remove("hidden");
}

// Picker-Button-Label + hidden input setzen
function setSubfolderValue(name) {
  $("subfolder-input").value = name;
  const label = $("subfolder-picker-label");
  if (name) {
    label.textContent = name;
    label.classList.add("has-value");
  } else {
    label.textContent = "(kein Unterordner)";
    label.classList.remove("has-value");
  }
  updateSubfolderPreview();
  if (filtersReady) updateInfo();
}

// ---------------------------------------------------------------------------
// Subfolder-Picker Modal (Issue #12, Schritt 4)
// ---------------------------------------------------------------------------
let _pickerSelectedValue = "";  // aktuell im Modal selektierter Wert

function initSubfolderPicker() {
  $("subfolder-picker-btn").addEventListener("click", openSubfolderModal);
}

async function openSubfolderModal() {
  const modal     = $("subfolder-modal");
  const list      = $("subfolder-list");
  const searchEl  = $("subfolder-search");
  const newInput  = $("subfolder-new-input");
  const newErr    = $("subfolder-new-error");
  const confirmBtn = $("subfolder-modal-confirm");

  // Reset Modal-State
  searchEl.value     = "";
  newInput.value     = "";
  newErr.classList.add("hidden");
  newErr.textContent = "";
  _pickerSelectedValue = getSubfolder(); // aktuell gesetzter Wert vorselektieren
  confirmBtn.disabled = false; // immer erlaubt (auch "Kein Unterordner" wählen)

  modal.classList.remove("hidden");

  // Unterordner laden
  list.innerHTML = '<li class="subfolder-list-empty">Lade Unterordner…</li>';
  let folders = [];
  try {
    const res  = await fetch("/api/subfolders");
    const data = await res.json();
    folders = data.subfolders || [];
  } catch {
    // Fallback: API nicht erreichbar → leere Liste + Info
    folders = null;
  }

  renderFolderList(list, folders, searchEl.value);

  // Fokus auf Suche setzen (erste fokussierbare Element)
  setTimeout(() => searchEl.focus(), 50);

  // Suche filtern
  searchEl.addEventListener("input", () => renderFolderList(list, folders, searchEl.value), { once: false });

  // Focus-Trap + Keyboard-Handling
  function closeModal(confirmed) {
    modal.classList.add("hidden");
    document.removeEventListener("keydown", escHandler);
    modal.removeEventListener("click",     backdropHandler);
    searchEl.removeEventListener("input",  filterHandler);
    if (confirmed) {
      setSubfolderValue(_pickerSelectedValue);
    }
    // Fokus zurück auf Picker-Button
    $("subfolder-picker-btn").focus();
  }

  function filterHandler() {
    renderFolderList(list, folders, searchEl.value);
  }
  searchEl.addEventListener("input", filterHandler);

  function escHandler(e) {
    if (e.key === "Escape") closeModal(false);
  }
  document.addEventListener("keydown", escHandler);

  function backdropHandler(e) {
    if (e.target === modal) closeModal(false);
  }
  modal.addEventListener("click", backdropHandler);

  $("subfolder-modal-close").onclick  = () => closeModal(false);
  $("subfolder-modal-cancel").onclick = () => closeModal(false);
  $("subfolder-modal-confirm").onclick = () => closeModal(true);

  // Neuen Ordner anlegen
  $("subfolder-new-btn").onclick = async () => {
    const name = (newInput.value || "").trim();
    newErr.classList.add("hidden");

    if (!name) {
      newErr.textContent = "Bitte einen Ordnernamen eingeben.";
      newErr.classList.remove("hidden");
      newInput.focus();
      return;
    }
    if (!SUBFOLDER_RE.test(name)) {
      newErr.textContent = "Nur Buchstaben, Zahlen, _ und - erlaubt (1–50 Zeichen).";
      newErr.classList.remove("hidden");
      newInput.focus();
      return;
    }

    try {
      const res  = await fetch("/api/subfolders", {
        method:  "POST",
        headers: { "Content-Type": "application/json" },
        body:    JSON.stringify({ name }),
      });
      const data = await res.json();
      if (!res.ok) {
        newErr.textContent = data.error || "Fehler beim Erstellen.";
        newErr.classList.remove("hidden");
        return;
      }
      // Ordner angelegt → Liste aktualisieren + auswählen
      if (folders !== null && !folders.includes(name)) {
        folders.push(name);
        folders.sort();
      }
      newInput.value = "";
      _pickerSelectedValue = name;
      renderFolderList(list, folders, searchEl.value);
    } catch {
      newErr.textContent = "API nicht erreichbar – Ordner konnte nicht angelegt werden.";
      newErr.classList.remove("hidden");
    }
  };

  // Enter in new-input triggert Erstellen
  newInput.addEventListener("keydown", e => {
    if (e.key === "Enter") { e.preventDefault(); $("subfolder-new-btn").click(); }
  });
}

function renderFolderList(list, folders, filter) {
  list.innerHTML = "";
  const q = (filter || "").toLowerCase().trim();

  // "Kein Unterordner" Option immer oben
  const noneItem = document.createElement("li");
  noneItem.className   = "subfolder-list-item item-none";
  noneItem.tabIndex    = 0;
  noneItem.setAttribute("role", "option");
  noneItem.setAttribute("aria-selected", _pickerSelectedValue === "" ? "true" : "false");
  noneItem.innerHTML   = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><circle cx="12" cy="12" r="10"/><line x1="8" y1="12" x2="16" y2="12"/></svg>(kein Unterordner)';
  noneItem.addEventListener("click", () => { _pickerSelectedValue = ""; renderFolderList(list, folders, filter); });
  noneItem.addEventListener("keydown", e => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); noneItem.click(); } });
  list.appendChild(noneItem);

  if (folders === null) {
    // API-Fallback: Nur "kein Unterordner" + Hinweis
    const fallback = document.createElement("li");
    fallback.className = "subfolder-list-empty";
    fallback.textContent = "Unterordner-Liste nicht verfügbar (API nicht erreichbar).";
    list.appendChild(fallback);
    return;
  }

  const filtered = folders.filter(f => !q || f.toLowerCase().includes(q));
  if (filtered.length === 0 && folders.length > 0) {
    const empty = document.createElement("li");
    empty.className = "subfolder-list-empty";
    empty.textContent = 'Keine Treffer für ' + '"' + filter + '".';
    list.appendChild(empty);
    return;
  }
  if (folders.length === 0) {
    const empty = document.createElement("li");
    empty.className = "subfolder-list-empty";
    empty.textContent = "Noch keine Unterordner vorhanden – neuen Ordner anlegen.";
    list.appendChild(empty);
    return;
  }

  filtered.forEach(name => {
    const item = document.createElement("li");
    item.className  = "subfolder-list-item";
    item.tabIndex   = 0;
    item.setAttribute("role", "option");
    item.setAttribute("aria-selected", _pickerSelectedValue === name ? "true" : "false");
    item.innerHTML  = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/></svg>' + name;
    item.addEventListener("click", () => { _pickerSelectedValue = name; renderFolderList(list, folders, filter); });
    item.addEventListener("keydown", e => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); item.click(); } });
    list.appendChild(item);
  });
}

// --- Schnellauswahl Kalenderjahre -------------------------------------
function buildYearButtons() {
  const container = $("quick-years");
  const thisYear  = new Date().getFullYear();
  let firstBtn    = null;
  for (let y = thisYear; y >= thisYear - 3; y--) {
    const btn = document.createElement("button");
    btn.className        = "year-btn";
    btn.textContent      = y;
    btn.dataset.year     = y;
    btn.setAttribute("aria-pressed", "false");
    btn.addEventListener("click", () => selectYear(y, btn));
    container.appendChild(btn);
    if (!firstBtn) firstBtn = btn;
  }
  // Aktuelles Jahr (= erster Button) automatisch vorauswählen (Issue #12)
  if (firstBtn) selectYear(thisYear, firstBtn);
}

function selectYear(year, btn) {
  document.querySelectorAll(".year-btn").forEach(b => {
    b.classList.remove("active");
    b.setAttribute("aria-pressed", "false");
  });
  btn.classList.add("active");
  btn.setAttribute("aria-pressed", "true");
  $("date-from").value = `${year}-01-01`;
  $("date-to").value   = `${year}-12-31`;
  updateInfo();
}

function clearActiveYear() {
  document.querySelectorAll(".year-btn").forEach(b => {
    b.classList.remove("active");
    b.setAttribute("aria-pressed", "false");
  });
}

function getDateField() {
  const active = document.querySelector('.pill-btn.pill-active');
  return active ? active.dataset.value : 'created';
}

// --- Datumsfeld-Hilfetext (Issue #10) --------------------------------------
const DATE_TOGGLE_HINTS = {
  created: 'Zeitraum bezieht sich auf das Datum der Rechnung',
  added:   'Zeitraum bezieht sich auf den Tag, an dem der Beleg in Paperless aufgenommen wurde',
};

function updateDateToggleHint() {
  const hintEl = $('date-toggle-hint');
  if (!hintEl) return;
  const field = getDateField();
  hintEl.textContent = DATE_TOGGLE_HINTS[field] || '';
}

// --- createChipDropdown() Factory ------------------------------------
/**
 * Erstellt ein wiederverwendbares Chip-Dropdown-Widget.
 *
 * config: {
 *   containerId:    ID des äußeren Wrapper-Elements (z.B. 'tag-dropdown')
 *   inputWrapId:    ID des Klick-Bereichs mit Chips + Suchinput
 *   chipsId:        ID des Chip-Containers
 *   searchId:       ID des Suchinput-Elements
 *   panelId:        ID der Dropdown-Liste
 *   loadingId:      ID des Lade-Spinners (optional)
 *   errorId:        ID des Fehler-Elements (optional)
 *   items:          Array von { id, name } Objekten
 *   onSelectionChange: callback(selectedIds: Set) – wird bei jeder Änderung aufgerufen
 *   initialIds:     vorausgewählte IDs (optional)
 *   placeholder:    Placeholder-Text wenn nichts ausgewählt (default: 'Auswählen…')
 * }
 *
 * Gibt zurück: { selectedIds: Set, refresh(items) }
 */
function createChipDropdown(config) {
  const {
    containerId, inputWrapId, chipsId, searchId, panelId,
    loadingId, errorId,
    items = [],
    onSelectionChange = () => {},
    placeholder = 'Auswählen…',
    initialIds = [],
  } = config;

  const container  = $(containerId);
  const inputWrap  = $(inputWrapId);
  const chipsEl    = $(chipsId);
  const searchEl   = $(searchId);
  const panel      = $(panelId);

  const selectedIds = new Set(initialIds);
  let currentItems  = [...items].sort((a, b) => a.name.localeCompare(b.name, 'de'));

  function renderPanel(filter = '') {
    panel.innerHTML = '';
    const f = filter.toLowerCase();
    const visible = currentItems.filter(item => item.name.toLowerCase().includes(f));
    if (visible.length === 0) {
      panel.innerHTML = '<div class="tag-no-results">Keine Einträge gefunden.</div>';
      return;
    }
    visible.forEach(item => {
      const opt = document.createElement('div');
      opt.className  = 'tag-option' + (selectedIds.has(item.id) ? ' selected' : '');
      opt.dataset.id = item.id;
      opt.innerHTML = `<span class="tag-option-check">${selectedIds.has(item.id) ? '<svg width="10" height="10" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3"><polyline points="20 6 9 17 4 12"/></svg>' : ''}</span>${item.name}`;
      opt.addEventListener('click', () => toggle(item.id));
      panel.appendChild(opt);
    });
  }

  function renderChips() {
    chipsEl.innerHTML = '';
    selectedIds.forEach(id => {
      const item = currentItems.find(t => t.id === id);
      if (!item) return;
      const chip = document.createElement('div');
      chip.className = 'tag-chip';
      chip.innerHTML = `${item.name}<button class="tag-chip-remove" data-id="${id}" title="Entfernen">×</button>`;
      chip.querySelector('.tag-chip-remove').addEventListener('click', e => {
        e.stopPropagation();
        toggle(id);
      });
      chipsEl.appendChild(chip);
    });
    searchEl.placeholder = selectedIds.size === 0 ? placeholder : '';
    onSelectionChange(selectedIds);
  }

  function toggle(id) {
    if (selectedIds.has(id)) selectedIds.delete(id);
    else selectedIds.add(id);
    renderChips();
    renderPanel(searchEl.value);
  }

  function openPanel() {
    renderPanel(searchEl.value);
    panel.classList.remove('hidden');
  }

  function closePanel() {
    panel.classList.add('hidden');
    searchEl.value = '';
  }

  // Events
  inputWrap.addEventListener('click', () => { searchEl.focus(); openPanel(); });
  searchEl.addEventListener('input',  () => renderPanel(searchEl.value));
  searchEl.addEventListener('focus',  () => openPanel());
  document.addEventListener('click',  e => {
    if (!container.contains(e.target)) closePanel();
  });

  // Initialer Render
  if (loadingId) $(loadingId).classList.add('hidden');
  if (container) container.classList.remove('hidden');
  renderChips();

  // Öffentliche API
  return {
    selectedIds,
    /** Ersetzt die Item-Liste (z.B. nach asynchronem Nachladen) */
    refresh(newItems) {
      currentItems = [...newItems].sort((a, b) => a.name.localeCompare(b.name, 'de'));
      renderChips();
      renderPanel(searchEl.value);
    },
  };
}

// --- Dokumenttypen laden (Issue #7) -----------------------------------
const DEFAULT_DOCTYPE_RE = /^rechnung(en)?$/i;
let filtersReady = false;

/** Rückgabe: true, wenn die Auswahl nutzbar ist. */
async function loadDocumentTypes() {
  try {
    const res  = await fetch('/api/document-types');
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    if (data.error) throw new Error(data.error);

    const types = data.document_types || [];
    allDoctypes = types;
    if (types.length === 0) {
      // Keine Typen vorhanden – Lade-Spinner ausblenden, kein Fehler
      $('doctype-loading').classList.add('hidden');
      $('doctype-hint').textContent = 'In Paperless sind keine Dokumenttypen angelegt';
      return true;
    }

    doctypeDropdown = createChipDropdown({
      containerId:  'doctype-dropdown',
      inputWrapId:  'doctype-input-wrap',
      chipsId:      'doctype-chips',
      searchId:     'doctype-search',
      panelId:      'doctype-panel',
      loadingId:    'doctype-loading',
      items:        types,
      placeholder:  'Typ wählen…',
      initialIds:   types.filter(t => DEFAULT_DOCTYPE_RE.test(t.name)).map(t => t.id),
      onSelectionChange: (ids) => { updateDoctypeHint(ids); updateInfo(); },
    });
    return true;
  } catch (err) {
    $('doctype-loading').classList.add('hidden');
    $('doctype-hint').textContent = '';
    const errEl = $('doctype-error');
    errEl.textContent = `Dokumenttypen konnten nicht geladen werden: ${err.message}. Bitte Seite neu laden.`;
    errEl.classList.remove('hidden');
    return false;
  }
}

function updateDoctypeHint(ids) {
  const hint = $('doctype-hint');
  hint.textContent = ids.size > 0
    ? 'Nur diese Typen werden übernommen'
    : 'Achtung: Alle Dokumente im Zeitraum werden übernommen, auch Verträge und Privates';
  hint.classList.toggle('field-hint-warn', ids.size === 0);
}

// --- Tags laden --------------------------------------------------------
async function loadTags() {
  try {
    const healthRes  = await fetch("/api/health");
    const healthData = await healthRes.json();
    if (!healthData.token_configured) {
      throw new Error("PAPERLESS_TOKEN nicht gesetzt. Bitte .env auf dem NAS anlegen.");
    }
    const res  = await fetch("/api/tags");
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    if (data.error) throw new Error(data.error);

    allTags = data.tags || [];
    defaultTags = data.default_tags || [];
    renderTags();
    return true;
  } catch (err) {
    $("tag-loading").classList.add("hidden");
    $("tag-error").textContent = `Fehler beim Laden der Tags: ${err.message}`;
    $("tag-error").classList.remove("hidden");
    return false;
  }
}

/** Startknöpfe erst freigeben, wenn die Vorauswahl steht – sonst ginge alles in den Export. */
async function loadFilters() {
  const [tagsOk, typesOk] = await Promise.all([loadTags(), loadDocumentTypes()]);
  filtersReady = tagsOk && typesOk;
  if (filtersReady) {
    enableButtons();
  } else {
    // Der Grund steht beim jeweiligen Filter
    $("config-details").open = true;
    setExportPreview("Export nicht möglich: Tags oder Dokumenttypen konnten nicht geladen werden.", true);
  }
  updateInfo();
}

const EXPORT_BTN_IDS = ["btn-stage0", "btn-stage1", "btn-both", "btn-stage2"];

function enableButtons() {
  // F3: aria-disabled + disabled synchron; Buttons bleiben fokussierbar bis disabled gesetzt
  EXPORT_BTN_IDS.forEach(id => {
    const btn = $(id);
    btn.disabled = false;
    btn.removeAttribute("aria-disabled");
  });
}

function disableButtons() {
  EXPORT_BTN_IDS.forEach(id => {
    const btn = $(id);
    btn.disabled = true;
    btn.setAttribute("aria-disabled", "true");
  });
}

// tagDropdown-Handle für externen Zugriff (selectedTags sync)
let tagDropdown = null;

function isDefaultTag(tag) {
  return defaultTags.some(name => name.toLowerCase() === tag.name.toLowerCase());
}

/** Fehlt ein vorgesehener Tag (entfernt oder umbenannt), kämen fremde Belege in die Excel. */
function updateTagWarning() {
  const active  = allTags.filter(t => selectedTags.has(t.id)).map(t => t.name.toLowerCase());
  const missing = defaultTags.filter(name => !active.includes(name.toLowerCase()));
  $("tag-warning").textContent = missing.length
    ? `Achtung: Ohne den Tag „${missing.join("“, „")}“ werden auch andere Belege in die Excel übernommen.` : "";
  $("tag-warning").classList.toggle("hidden", !missing.length);
}

function renderTags() {
  $('tag-loading').classList.add('hidden');

  if (allTags.length === 0) {
    $('tag-error').textContent = 'Keine Tags in Paperless gefunden.';
    $('tag-error').classList.remove('hidden');
    return;
  }

  // createChipDropdown() Factory verwenden
  tagDropdown = createChipDropdown({
    containerId:  'tag-dropdown',
    inputWrapId:  'tag-input-wrap',
    chipsId:      'tag-chips',
    searchId:     'tag-search',
    panelId:      'tag-panel',
    loadingId:    'tag-loading',
    items:        allTags,
    placeholder:  'Tags wählen…',
    initialIds:   allTags.filter(isDefaultTag).map(t => t.id),
    onSelectionChange: (ids) => {
      // selectedTags (globale Variable) synchron halten
      selectedTags = ids;
      updateInfo();
    },
  });

  // selectedTags auf das gleiche Set zeigen lassen
  selectedTags = tagDropdown.selectedIds;
}

// --- Info-Text und Vorschau --------------------------------------------
function updateInfo() {
  const from = $("date-from").value;
  const to   = $("date-to").value;
  updateYearExcel();
  if (!from || !to) {
    $("selected-info").textContent = "Bitte Zeitraum wählen";
    setExportPreview("Bitte unter „Auswahl ändern“ einen Zeitraum wählen.", true);
    return;
  }
  const names = doctypeDropdown
    ? allDoctypes.filter(t => doctypeDropdown.selectedIds.has(t.id)).map(t => t.name) : [];
  $("selected-info").textContent = [
    `${formatDate(from)} – ${formatDate(to)}`,
    names.length ? names.join(", ") : "alle Dokumenttypen",
    allTags.filter(t => selectedTags.has(t.id)).map(t => t.name).join(", ") || "alle Tags",
  ].filter(Boolean).join(" · ");
  updateTagWarning();
  schedulePreview();
}

/** Auswahl aus Schritt 1, für Vorschau und Export gleich. */
function getSelection() {
  const from = $("date-from").value;
  return {
    date_from: from, date_to: $("date-to").value,
    date_field:        getDateField(),
    tag_ids:           Array.from(selectedTags),
    document_type_ids: doctypeDropdown ? Array.from(doctypeDropdown.selectedIds) : [],
    year_label:        from.slice(0, 4),
  };
}

let previewTimer = null;
let previewSeq   = 0;  // nur die Antwort auf die letzte Anfrage zählt

function setExportPreview(text, isWarning = false) {
  clearTimeout(previewTimer);
  previewSeq++;
  $("export-preview").textContent = text;
  $("export-preview").classList.toggle("step-info-warn", isWarning);
  $("btn-both-label").textContent = "Belege holen";
  $("path-warning").classList.add("hidden");
  $("export-target").classList.add("hidden");
}

function schedulePreview() {
  if (!filtersReady) return;
  $("start-msg").classList.add("hidden");
  setExportPreview("Suche Belege in Paperless…");
  previewTimer = setTimeout(loadPreview, 400);
}

async function loadPreview() {
  const seq = previewSeq;
  const selection = getSelection();
  let data;
  try {
    const res = await fetch("/api/preview", {
      method:  "POST",
      headers: { "Content-Type": "application/json" },
      body:    JSON.stringify({ ...selection, subfolder: getSubfolder() }),
    });
    data = await res.json();
    if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
  } catch (err) {
    if (seq === previewSeq) setExportPreview(`Vorschau nicht möglich: ${err.message}`, true);
    return;
  }
  if (seq !== previewSeq) return;
  setExportPreview(previewText(data, selection.year_label), data.found === 0);
  const warnings = [...data.warnings];
  if (data.broken_links) {
    warnings.push(`${data.broken_links} ${data.broken_links === 1 ? "Link" : "Links"} in der Excel ${data.broken_links === 1 ? "führt" : "führen"} zu keinem PDF. „Belege holen“ lädt die fehlenden Belege dieser Auswahl neu.`);
  }
  $("path-warning").textContent = warnings.join(" ");
  $("path-warning").classList.toggle("hidden", !warnings.length);
  $("export-target").textContent = `Belege werden abgelegt in ${data.target}`;
  $("export-target").classList.toggle("hidden", !data.target);
  if (data.new) {
    $("btn-both-label").textContent = data.new === 1
      ? "1 neuen Beleg holen" : `${data.new} neue Belege holen`;
  }
}

function previewText(d, year) {
  if (!d.found) return "Keine passenden Belege in Paperless gefunden.";
  if (!d.excel_exists) {
    return `${d.found} ${d.found === 1 ? "Beleg" : "Belege"} gefunden. Für ${year} wird eine neue Excel angelegt.`;
  }
  const parts = [d.new
    ? `${d.new} ${d.new === 1 ? "neuer Beleg" : "neue Belege"}. Deine Excel bleibt erhalten und wird nur ergänzt.`
    : `Keine neuen Belege, alle ${d.found} stehen in der Excel.`];
  const at = n => `Bei ${n} ${n === 1 ? "Beleg" : "Belegen"} fehlt`;
  if (d.without_pdf) parts.push(`${at(d.without_pdf)} noch das PDF.`);
  if (d.incomplete)  parts.push(`${at(d.incomplete)} der Betrag oder der Absender.`);
  return parts.join(" ");
}

function formatDate(iso) {
  if (!iso) return "";
  const [y, m, d] = iso.split("-");
  return `${d}.${m}.${y}`;
}

function formatDuration(seconds) {
  const s = Math.round(seconds);
  if (s < 60) return `${s} Sek.`;
  const m = Math.floor(s / 60);
  const r = s % 60;
  if (m < 60) return r > 0 ? `${m} Min. ${r} Sek.` : `${m} Min.`;
  const h  = Math.floor(m / 60);
  const rm = m % 60;
  return rm > 0 ? `${h} Std. ${rm} Min.` : `${h} Std.`;
}

// --- Issue #4: Überschreib-Prüfung – Excel wird nie zerstört ----------
async function checkExistsAndConfirm(yearLabel, mode) {
  // Stufe 2 ändert nur Zellen, kein Neu-Anlegen
  if (mode === "stage2") return true;

  let data;
  try {
    const res = await fetch(`/api/check-exists?year=${encodeURIComponent(yearLabel)}`);
    data = await res.json();
  } catch {
    return true; // Bei Fehler einfach fortfahren (Server schützt Excel zusätzlich)
  }

  // Vorhandene Excel: Der Server hängt nur an, die Vorschau zeigt das bereits.
  if (data.excel_exists) return "append";
  if (!data.pdfs_exist) return true;

  $("overwrite-details").innerHTML = `<li>PDF-Ordner: <strong>Belege/</strong> (${data.pdf_count} Dateien)</li>`;
  const modal = $("overwrite-modal");
  modal.classList.remove("hidden");
  setTimeout(() => $("btn-overwrite-cancel").focus(), 50);

  return new Promise(resolve => {
    function closeModal(result) {
      modal.classList.add("hidden");
      document.removeEventListener("keydown", escHandler);
      modal.removeEventListener("click", backdropHandler);
      resolve(result);
    }

    function escHandler(e) {
      if (e.key === "Escape") closeModal(false);
    }
    document.addEventListener("keydown", escHandler);

    function backdropHandler(e) {
      if (e.target === modal) closeModal(false);
    }
    modal.addEventListener("click", backdropHandler);

    $("btn-overwrite-confirm").onclick = () => closeModal(true);
    $("btn-overwrite-cancel").onclick  = () => closeModal(false);
  });
}

// --- Export starten ----------------------------------------------------
async function startExport(mode, confirmOwnNumbers = false) {
  const from = $("date-from").value;
  const to   = $("date-to").value;
  if (!from || !to) {
    alert("Bitte Datumsbereich auswählen.");
    return;
  }

  const selection       = getSelection();
  const tagNames        = selection.tag_ids.map(id => { const t = allTags.find(t => t.id === id); return t ? t.name : String(id); });
  const subfolder       = getSubfolder();

  // Clientseitige Subfolder-Validierung (Issue #9 / #12):
  // Picker setzt nur valide Werte (SUBFOLDER_RE). Zur Sicherheit trotzdem prüfen.
  if (subfolder && !SUBFOLDER_RE.test(subfolder)) {
    // Sollte durch Picker nicht mehr passieren – trotzdem absichern
    $("subfolder-picker-btn").focus();
    return;
  }

  // Issue #4: false = Abbrechen, true = neue Excel, "append" = vorhandene Excel ergänzen
  const confirmed = await checkExistsAndConfirm(selection.year_label, mode);
  if (confirmed === false) return;


  const appendMode = confirmed === "append";

  const titles = {
    stage0:  appendMode ? "Neue Belege werden angehängt…" : "Nur Excel wird erstellt…",
    stage1:  appendMode ? "Neue Belege werden hinzugefügt…" : "PDFs & Excel wird erstellt…",
    stage2:  "Beträge werden ausgelesen…",
    both:    appendMode ? "Neue Belege werden hinzugefügt…" : "Vollständiger Export läuft…",
  };

  showProgress(titles[mode] || "Export läuft…");

  try {
    const res = await fetch("/api/start", {
      method:  "POST",
      headers: { "Content-Type": "application/json" },
      body:    JSON.stringify({
        ...selection, tag_names: tagNames,
        subfolder, mode,
        append_mode: appendMode,
        confirm_own_numbers: confirmOwnNumbers,
      }),
    });
    if (res.status === 409) {
      // Jemand anderes war schneller: dessen Lauf anzeigen
      showProgress("Es läuft bereits ein Export", "Dein Export wurde nicht gestartet. Du siehst hier den laufenden.");
    } else if (!res.ok) {
      const err = await res.json();
      resetUI();
      if (err.needs_confirm && confirm(`${err.error}\n\nTrotzdem ergänzen?`)) {
        return startExport(mode, true);
      }
      showStartError(err.error || "Export konnte nicht gestartet werden.");
      return;
    }
  } catch (err) {
    resetUI();
    showStartError(`Keine Verbindung zur App: ${err.message}`);
    return;
  }

  // setTimeout-Loop starten (kein setInterval → keine parallelen Instanzen)
  schedulePoll();
}

function showStartError(text) {
  $("start-msg").textContent = text;
  $("start-msg").classList.remove("hidden");
}

/** Laufenden Export nach dem Neuladen oder in einem zweiten Fenster anzeigen. */
async function resumeRunningJob() {
  try {
    const data = await (await fetch("/api/status")).json();
    if (!data.running || pollTimer !== null || pollRunning) return;
    showProgress("Export läuft…");
    schedulePoll();
  } catch { /* checkConnection zeigt Verbindungsfehler */ }
}

const OVERVIEW_CARDS = ["year-card", "config-card", "bank-match-card", "stb-package-card"];

function setProgressMsg(text, type = "info") {
  const el = $("progress-msg");
  el.textContent = text || "";
  el.className = `progress-msg progress-msg-${type}` + (text ? "" : " hidden");
}

function showProgress(title, message = "") {
  OVERVIEW_CARDS.forEach(id => $(id).classList.add("hidden"));
  $("start-msg").classList.add("hidden");
  $("progress-card").classList.remove("hidden");
  $("download-area").style.display = "none";
  setProgressMsg(message);
  pollFailures = 0;
  $("s0-progress").classList.add("hidden");
  $("s1-progress").classList.add("hidden");
  $("ocr-progress").classList.add("hidden");
  // Zeiten des vorigen Laufs entfernen – neue kommen erst nach dem ersten Dokument
  ["s0", "s1", "ocr"].forEach(p => {
    $(`${p}-avg-time`).textContent = "";
    $(`${p}-eta`).textContent = "";
  });
  $("btn-cancel").classList.add("hidden");

  const titleEl = $("progress-title");
  if (titleEl) {
    titleEl.textContent = title;
    delete titleEl.dataset.phase;
  }

  const bar = $("progress-bar");
  bar.className     = "progress-bar indeterminate";
  bar.style.width   = "";
  bar.style.background = "";
  bar.setAttribute("aria-valuenow", "0");

  $("log-box").innerHTML = "";
  lastLogCount = 0;
}

// --- Poll-Loop (setTimeout statt setInterval) --------------------------
// Garantiert: nächster Poll startet erst NACH Abschluss des aktuellen fetch.
// Damit kann es keine zwei gleichzeitig laufenden pollStatus()-Instanzen geben,
// die den Button-Zustand wechselseitig überschreiben (Blink-Ursache).
function schedulePoll() {
  pollTimer = setTimeout(pollStatus, 800);
}

function stopPoll() {
  if (pollTimer !== null) {
    clearTimeout(pollTimer);
    pollTimer = null;
  }
  pollRunning = false;
}

/** Issue #19: Stage-Fortschritt (Zähler, %, Ø-Zeit, ETA) aktualisieren. */
function updateStageProgress(data) {
  const mainBar = $("progress-bar");

  // Sichtbarkeit der Stage-Blöcke
  const showS0  = data.stage === "stage0" && data.s0_total > 0;
  const showS1  = data.stage === "stage1" && data.s1_total > 0;
  const showOcr = data.stage === "stage2" && data.ocr_total > 0;
  $("s0-progress").classList.toggle("hidden", !showS0);
  $("s1-progress").classList.toggle("hidden", !showS1);
  $("ocr-progress").classList.toggle("hidden", !showOcr);

  if (showS0) {
    const cur = data.s0_current || 0;
    const tot = data.s0_total;
    const pct = Math.round((cur / tot) * 100);
    $("s0-counter").textContent   = `${cur} / ${tot} Dokumente`;
    $("s0-doc-title").textContent = data.s0_current_title || "";
    $("progress-bar-s0").style.width = pct + "%";
    if (data.s0_avg_sec_per_doc != null) {
      $("s0-avg-time").textContent = `Ø ${formatDuration(data.s0_avg_sec_per_doc)} / Dokument`;
    }
    if (data.s0_eta_seconds != null && data.s0_eta_seconds >= 0) {
      $("s0-eta").textContent = data.s0_eta_seconds < 10
        ? "Gleich fertig…"
        : `noch ca. ${formatDuration(data.s0_eta_seconds)}`;
    }
    // Hauptbalken: Prozent statt indeterminate
    mainBar.classList.remove("indeterminate");
    mainBar.style.width = pct + "%";
    mainBar.setAttribute("aria-valuenow", String(pct));
  } else if (showS1) {
    const cur = data.s1_current || 0;
    const tot = data.s1_total;
    const pct = Math.round((cur / tot) * 100);
    $("s1-counter").textContent   = `${cur} / ${tot} Dokumente`;
    $("s1-doc-title").textContent = data.s1_current_title || "";
    $("progress-bar-s1").style.width = pct + "%";
    if (data.s1_avg_sec_per_doc != null) {
      $("s1-avg-time").textContent = `Ø ${formatDuration(data.s1_avg_sec_per_doc)} / Dokument`;
    }
    if (data.s1_eta_seconds != null && data.s1_eta_seconds >= 0) {
      $("s1-eta").textContent = data.s1_eta_seconds < 10
        ? "Gleich fertig…"
        : `noch ca. ${formatDuration(data.s1_eta_seconds)}`;
    }
    mainBar.classList.remove("indeterminate");
    mainBar.style.width = pct + "%";
    mainBar.setAttribute("aria-valuenow", String(pct));
  } else if (showOcr) {
    // Stage 2: bestehende OCR-Logik (Hauptbalken bleibt / wird wieder indeterminate)
    if (!mainBar.classList.contains("indeterminate")) {
      mainBar.className = "progress-bar indeterminate";
      mainBar.style.width = "";
      mainBar.setAttribute("aria-valuenow", "0");
    }
    $("ocr-counter").textContent   = `${data.ocr_current} / ${data.ocr_total} Dokumente`;
    $("ocr-doc-title").textContent = data.ocr_current_title || "";
    const pct = Math.round((data.ocr_current / data.ocr_total) * 100);
    $("progress-bar-ocr").style.width = pct + "%";
    if (data.avg_sec_per_doc != null) {
      $("ocr-avg-time").textContent = `Ø ${formatDuration(data.avg_sec_per_doc)} / Dokument`;
    }
    if (data.eta_seconds != null && data.eta_seconds >= 0) {
      $("ocr-eta").textContent = data.eta_seconds < 10
        ? "Gleich fertig…"
        : `noch ca. ${formatDuration(data.eta_seconds)}`;
    }
  } else if (!data.done && mainBar && !mainBar.classList.contains("indeterminate")) {
    // total noch unbekannt → indeterminate beibehalten/herstellen
    mainBar.className = "progress-bar indeterminate";
    mainBar.style.width = "";
    mainBar.setAttribute("aria-valuenow", "0");
  }
}

async function pollStatus() {
  pollTimer   = null;
  pollRunning = true;

  try {
    const res  = await fetch("/api/status");
    const data = await res.json();

    if (pollFailures) { pollFailures = 0; setProgressMsg(""); }

    const lines = data.log || [];
    for (let i = lastLogCount; i < lines.length; i++) {
      const line = lines[i];
      if (line.includes("✗") || line.toLowerCase().includes("fehler")) {
        logLine(line, "error");
      } else if (line.startsWith("✓")) {
        logLine(line, "done");
      } else if (line.startsWith("⚠")) {
        logLine(line, "warn");
      } else {
        logLine(line);
      }
    }
    lastLogCount = lines.length;

    // Abbrechen-Button:
    // - Nur beim ersten Einblenden (hidden→sichtbar) wird der Inhalt gesetzt.
    // - Wenn bereits sichtbar: DOM NICHT anfassen → "Wird abgebrochen…" bleibt.
    // - pollRunning=true schützt auch vor Race Conditions durch setInterval.
    const cancelBtn = $("btn-cancel");
    if (data.cancellable) {
      if (cancelBtn.classList.contains("hidden")) {
        cancelBtn.disabled  = false;
        cancelBtn.innerHTML = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5"><circle cx="12" cy="12" r="10"/><line x1="15" y1="9" x2="9" y2="15"/><line x1="9" y1="9" x2="15" y2="15"/></svg> Abbrechen';
        cancelBtn.classList.remove("hidden");
        // P4: Fokus auf Cancel-Button beim ersten Einblenden
        cancelBtn.focus();
      }
      // bereits sichtbar → nichts tun
    } else {
      cancelBtn.classList.add("hidden");
    }

    // Stage-Fortschritt (Issue #19): Stage 0 / 1 / 2
    updateStageProgress(data);

    // P3: Phasen-Label in progress-title aktualisieren
    const titleEl = $("progress-title");
    if (titleEl && data.stage && !data.done) {
      const phaseLabels = {
        stage0: "Excel wird erstellt…",
        stage1: "PDFs werden heruntergeladen…",
        stage2: "Beträge werden ausgelesen…",
        both:   "Export läuft…",
      };
      const lbl = phaseLabels[data.stage];
      // Nur ändern wenn sich Phase geändert hat (nicht bei jedem Poll-Tick)
      if (lbl && titleEl.dataset.phase !== data.stage) {
        titleEl.textContent   = lbl;
        titleEl.dataset.phase = data.stage;
      }
    }

    if (data.done || !data.running) {
      stopPoll();
      lastLogCount = 0;
      $("btn-cancel").classList.add("hidden");

      const bar = $("progress-bar");
      bar.className = "progress-bar";

      // Ohne „done“ wurde die App während des Laufs neu gestartet
      const error = data.error
        || (data.done ? null : "Der Export wurde unterbrochen. Bitte erneut starten.");
      bar.style.width      = "100%";
      bar.style.background = error ? "#e53e3e" : data.cancelled ? "#e69800" : "#2e7d32";
      const hint = [data.warning, data.notice].filter(Boolean).join(" ");
      setProgressMsg(error || hint, error || data.warning ? "error" : "info");
      $("download-area").style.display = "flex";
      $("download-excel-link").classList.toggle("hidden", !data.excel_path);
      const ct = $("progress-title");
      ct.textContent = error ? "Nicht abgeschlossen"
        : data.cancelled ? "Abgebrochen"
        : data.warning ? "Fertig, bitte Links prüfen"
        : data.notice ? "Nichts Neues" : "Fertig";
      ct.dataset.phase = "done";
      return; // kein schedulePoll() mehr
    }
  } catch {
    if (++pollFailures === 5) {
      setProgressMsg("Keine Verbindung zur App. Es wird weiter versucht, der Export läuft eventuell noch.", "error");
    }
  }

  pollRunning = false;
  schedulePoll(); // nächsten Tick erst hier einplanen → nie parallel
}

// --- Issue #2: Job abbrechen -------------------------------------------
async function cancelJob() {
  const btn = $("btn-cancel");
  btn.disabled  = true;
  btn.innerHTML = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5"><circle cx="12" cy="12" r="10"/><line x1="15" y1="9" x2="9" y2="15"/><line x1="9" y1="9" x2="15" y2="15"/></svg> Wird abgebrochen…';
  try {
    await fetch("/api/cancel", { method: "POST" });
  } catch { /* ignore */ }
  // Button bleibt disabled – pollStatus() versteckt ihn wenn cancellable=false
}

function logLine(text, type = "") {
  const logBox = $("log-box");
  const line   = document.createElement("div");
  line.textContent = text;
  if (type === "error") line.classList.add("log-line-error");
  if (type === "done")  line.classList.add("log-line-done");
  if (type === "warn")  line.classList.add("log-line-warn");
  logBox.appendChild(line);
  logBox.scrollTop = logBox.scrollHeight;
}

// --- Reset -------------------------------------------------------------
function resetUI() {
  stopPoll();
  $("progress-card").classList.add("hidden");
  OVERVIEW_CARDS.forEach(id => $(id).classList.remove("hidden"));
  $("start-msg").classList.add("hidden");
  loadExcelLists();
  $("progress-bar").style.width      = "0%";
  $("progress-bar").style.background = "var(--primary)";
  $("progress-bar").className        = "progress-bar";
  $("progress-bar").setAttribute("aria-valuenow", "0");
  $("log-box").innerHTML             = "";
  $("s0-progress").classList.add("hidden");
  $("s1-progress").classList.add("hidden");
  $("ocr-progress").classList.add("hidden");
  $("btn-cancel").classList.add("hidden");
  lastLogCount = 0;
  if (filtersReady) enableButtons();
  updateInfo();
}

// --- Issue #25 / #28 / #29 / #34: Kontoauszug-Matching ----------------
let bankUploadKey = null;
let bankCsvRelPath = null;
let bankExcelRelPath = null;
let bankDryRunOk = false;
let bankLastPreviewStats = null;
let bankPreviewToken = "";

function setBankApplyEnabled(enabled) {
  const ba = $("btn-bank-apply");
  if (!ba) return;
  ba.disabled = !enabled;
  // Immer nur ein Hauptknopf: erst Vorschau, danach Übernehmen
  ba.classList.toggle("hidden", !enabled);
  $("btn-bank-dryrun").classList.toggle("btn-primary", !enabled);
  $("btn-bank-dryrun").classList.toggle("btn-secondary", enabled);
  ba.title = enabled
    ? "Vorschau geprüft – Zuordnung ins Excel schreiben"
    : "Zuerst Vorschau anzeigen";
}

function invalidateBankDryRun() {
  bankDryRunOk = false;
  bankLastPreviewStats = null;
  bankPreviewToken = "";
  setBankApplyEnabled(false);
}

function initBankMatchUI() {
  const bp = $("btn-bank-preview");
  const bd = $("btn-bank-dryrun");
  const ba = $("btn-bank-apply");
  const stb = $("btn-bank-stb-export");
  if (bp) bp.addEventListener("click", () => bankCsvPreview());
  if (bd) bd.addEventListener("click", () => bankCsvMatch(true));
  if (ba) ba.addEventListener("click", () => bankCsvMatch(false));
  if (stb) stb.addEventListener("click", () => bankStbExport());
  setBankApplyEnabled(false);

  const excelSel = $("bank-excel-select");
  const csvSel = $("bank-csv-select");
  if (excelSel) {
    excelSel.addEventListener("change", function () {
      bankExcelRelPath = excelSel.value || null;
      resetBankResult();
      renderExcelInfo();
    });
  }
  if (csvSel) {
    csvSel.addEventListener("change", function () {
      bankCsvRelPath = csvSel.value || null;
      bankUploadKey = null;
      const fn = $("bank-csv-filename");
      if (fn && bankCsvRelPath) fn.textContent = bankCsvRelPath;
      invalidateBankDryRun();
    });
  }

  const debits = $("bank-debits-only");
  const relevant = $("bank-only-relevant");
  if (debits) debits.addEventListener("change", invalidateBankDryRun);
  if (relevant) relevant.addEventListener("change", invalidateBankDryRun);

  const browse = $("btn-bank-csv-browse");
  const fileInput = $("bank-csv-file");
  if (browse && fileInput) {
    browse.addEventListener("click", () => fileInput.click());
    fileInput.addEventListener("change", function () {
      const fn = $("bank-csv-filename");
      if (fn) fn.textContent = (fileInput.files && fileInput.files[0])
        ? fileInput.files[0].name : "Keine Datei";
      bankUploadKey = null;
      invalidateBankDryRun();
    });
  }

  const re = $("btn-bank-excel-refresh");
  const rc = $("btn-bank-csv-refresh");
  if (re) re.addEventListener("click", loadExcelLists);
  if (rc) rc.addEventListener("click", () => loadBankFileList("csv"));
  loadBankFileList("csv");
}

// --- Excel des gewählten Jahres für Schritt 2 und 3 -----------------------
let excelFiles = null;   // null = noch nicht geladen
let excelYear  = null;   // Jahr, für das die Auswahl zuletzt gesetzt wurde

function resetBankResult() {
  invalidateBankDryRun();
  bankMatchShowMsg("");
  $("bank-match-result").classList.add("hidden");
}

function yearExcelPath() {
  const year = $("date-from").value.slice(0, 4);
  const path = `${year}/Rechnungsaufstellung_${year}.xlsx`;
  return (excelFiles || []).some(f => f.rel_path === path) ? path : "";
}

/** Bei einem Jahreswechsel gelten Schritt 2 und 3 für die Excel dieses Jahres. */
function updateYearExcel() {
  const year = $("date-from").value.slice(0, 4);
  if (!excelFiles || year === excelYear) return;
  excelYear = year;
  $("bank-excel-select").value = $("stb-excel-select").value = yearExcelPath();
  bankExcelRelPath = $("bank-excel-select").value || null;
  $("stb-excel-file").value = "";
  resetStbResult();
  resetBankResult();
  renderExcelInfo();
}

function renderExcelInfo() {
  const year = $("date-from").value.slice(0, 4);
  const show = (id, rel, upload) => {
    const file = (excelFiles || []).find(f => f.rel_path === rel);
    const el = $(id);
    el.textContent = upload ? `Excel vom PC: ${upload.name}`
      : file ? `Excel: ${file.rel_path}, gespeichert am ${formatTimestamp(file.mtime)}`
      : yearExcelPath() ? "Keine Excel gewählt."
      : `Für ${year || "dieses Jahr"} gibt es noch keine Excel. Zuerst Schritt 1 ausführen.`;
    el.classList.toggle("step-info-warn", !upload && !file);
  };
  show("bank-excel-info", $("bank-excel-select").value);
  show("stb-excel-info", $("stb-excel-select").value, $("stb-excel-file").files[0]);
  loadExcelReview();
}

function formatTimestamp(seconds) {
  return new Date(seconds * 1000).toLocaleString("de-AT", { dateStyle: "medium", timeStyle: "short" });
}

async function loadExcelLists() {
  const selects = [$("bank-excel-select"), $("stb-excel-select")];
  try {
    const res = await fetch("/api/bank-csv/files?type=xlsx");
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || "Dateiliste fehlgeschlagen");
    excelFiles = data.files || [];
  } catch (err) {
    ["bank-excel-info", "stb-excel-info"].forEach(id => {
      $(id).textContent = "Dateiliste nicht verfügbar: " + err.message;
      $(id).classList.add("step-info-warn");
    });
    return;
  }
  selects.forEach(sel => {
    const prev = sel.value;
    sel.replaceChildren(new Option("– Excel wählen –", ""));
    excelFiles.forEach(f => sel.appendChild(new Option(f.rel_path, f.rel_path)));
    sel.value = excelFiles.some(f => f.rel_path === prev) ? prev : yearExcelPath();
  });
  const rel = selects[0].value || null;
  if (rel !== bankExcelRelPath) resetBankResult();
  bankExcelRelPath = rel;
  updateYearExcel();
  renderExcelInfo();
}

async function loadBankFileList(type) {
  const sel = $("bank-csv-select");
  if (!sel) return;
  const prev = sel.value;
  sel.innerHTML = "";
  const ph = document.createElement("option");
  ph.value = "";
  ph.textContent = "– CSV wählen –";
  sel.appendChild(ph);
  try {
    const res = await fetch("/api/bank-csv/files?type=" + encodeURIComponent(type));
    const data = await res.json();
    if (!res.ok) {
      bankMatchShowMsg(data.error || "Dateiliste fehlgeschlagen", true);
      return;
    }
    (data.files || []).forEach(function (f) {
      const opt = document.createElement("option");
      opt.value = f.rel_path;
      opt.textContent = f.rel_path;
      sel.appendChild(opt);
    });
    if (prev) {
      sel.value = prev;
      bankCsvRelPath = sel.value || null;
    }
  } catch (err) {
    bankMatchShowMsg("Dateiliste: " + err.message, true);
  }
}

function bankMatchShowMsg(text, isError) {
  const el = $("bank-match-msg");
  if (!el) return;
  if (!text) { el.classList.add("hidden"); el.textContent = ""; return; }
  el.textContent = text;
  el.classList.remove("hidden");
  el.style.color = isError ? "#e53e3e" : "#1a6478";
}

function renderBankMatchResult(data) {
  const box = $("bank-match-result");
  if (!box) return;
  const s = data.stats || {};
  let html = '<div class="bank-stats">';
  html += "<strong>" + (data.dry_run ? "Vorschau (noch nicht geschrieben)" : "Geschrieben") + "</strong> · ";
  html += "offen: " + (s.invoices || 0) + " · ";
  html += '<span class="bank-pill bank-pill-ok">gefunden ' + (s.gefunden || 0) + "</span> · ";
  html += '<span class="bank-pill bank-pill-ambig">mehrdeutig ' + (s.mehrdeutig || 0) + "</span> · ";
  html += '<span class="bank-pill bank-pill-miss">nicht gefunden ' + (s.nicht_gefunden || 0) + "</span> · ";
  html += '<span class="bank-pill bank-pill-amt">kein Betrag ' + (s.kein_betrag || 0) + "</span>";
  if (s.ohne_beleg_nr || s.beleg_auto) {
    html += ' · <span class="bank-pill bank-pill-warn">Beleg-Nr. auto '
      + (s.beleg_auto || s.ohne_beleg_nr || 0) + "</span>";
  }
  html += "</div>";
  if (data.excel_rel_path) {
    html += "<p>Excel: <code>" + data.excel_rel_path + "</code></p>";
  }
  html += "<p class=\"field-hint\">Spalte C: grün=Datum gesetzt, gelb=mehrdeutig, rot=nicht gefunden, grau=kein Betrag. "
    + "Fehlende Beleg-Nr. (A) werden fortlaufend vergeben und gelb markiert („bitte prüfen“). "
    + "Gelbe und rote Zeilen vor der Weitergabe klären.</p>";
  const missing = data.beleg_auto_assigned || data.missing_beleg_nr || data.data_issues || [];
  if (missing.length) {
    html += "<details open><summary>Beleg-Nr. automatisch (" + missing.length
      + ") – gelb = bitte prüfen</summary><ul>";
    missing.slice(0, 25).forEach(function (u) {
      const nr = u.beleg_nr != null && u.beleg_nr !== ""
        ? u.beleg_nr
        : (u.proposed_beleg_nr != null ? "→ " + u.proposed_beleg_nr : "?");
      html += "<li>Zeile " + (u.row || "?") + " · Beleg " + nr + " · "
        + (u.absender || u.beschreibung || "–")
        + (u.betrag != null ? " · " + u.betrag : "")
        + "</li>";
    });
    html += "</ul></details>";
  }
  if ((data.matches || []).length) {
    html += "<details open><summary>Gefunden (" + data.matches.length + ")</summary><ul>";
    data.matches.slice(0, 20).forEach(function (m) {
      html += "<li>" + (m.beleg_nr != null && m.beleg_nr !== "" ? "Beleg " + m.beleg_nr : "Zeile " + (m.invoice_row || "?"))
        + " → " + (m.date || "") + " · " + (m.text || "").slice(0, 80) + "</li>";
    });
    html += "</ul></details>";
  }
  if ((data.ambiguous || []).length) {
    html += "<details open><summary>Mehrdeutig (" + data.ambiguous.length + ")</summary><ul>";
    data.ambiguous.slice(0, 15).forEach(function (a) {
      html += "<li>" + (a.beleg_nr != null && a.beleg_nr !== "" ? "Beleg " + a.beleg_nr : "Zeile " + (a.row || "?"))
        + " · " + (a.candidates || []).length + " Kandidaten</li>";
    });
    html += "</ul></details>";
  }
  if ((data.unmatched || []).length) {
    html += "<details><summary>Nicht gefunden (" + data.unmatched.length + ")</summary><ul>";
    data.unmatched.slice(0, 20).forEach(function (u) {
      html += "<li>" + (u.beleg_nr != null && u.beleg_nr !== "" ? "Beleg " + u.beleg_nr : "Zeile " + (u.row || "?"))
        + " · " + (u.beschreibung || u.absender || "") + "</li>";
    });
    html += "</ul></details>";
  }
  if ((data.no_amount || []).length) {
    html += "<details><summary>Kein Betrag (" + data.no_amount.length + ")</summary><ul>";
    data.no_amount.slice(0, 20).forEach(function (u) {
      html += "<li>" + (u.beleg_nr != null && u.beleg_nr !== "" ? "Beleg " + u.beleg_nr : "Zeile " + (u.row || "?"))
        + " · " + (u.beschreibung || u.absender || "") + "</li>";
    });
    html += "</ul></details>";
  }
  box.innerHTML = html;
  box.classList.remove("hidden");
}

function appendBankFormCommon(fd) {
  fd.append("dry_run", "true");
  fd.append("debits_only", ($("bank-debits-only") && $("bank-debits-only").checked) ? "true" : "false");
  fd.append("only_relevant", ($("bank-only-relevant") && $("bank-only-relevant").checked) ? "true" : "false");
  const excelRel = ($("bank-excel-select") && $("bank-excel-select").value) || bankExcelRelPath || "";
  if (excelRel) fd.append("excel_rel_path", excelRel);
  const csvRel = ($("bank-csv-select") && $("bank-csv-select").value) || bankCsvRelPath || "";
  const fileInput = $("bank-csv-file");
  const hasUpload = fileInput && fileInput.files && fileInput.files[0];
  if (hasUpload) {
    fd.append("file", fileInput.files[0]);
  } else if (csvRel) {
    fd.append("csv_rel_path", csvRel);
  } else if (bankUploadKey) {
    fd.append("upload_key", bankUploadKey);
  }
  return { excelRel: excelRel, csvRel: csvRel, hasUpload: !!hasUpload };
}

async function bankCsvPreview() {
  bankMatchShowMsg("");
  const fd = new FormData();
  const info = appendBankFormCommon(fd);
  if (!info.hasUpload && !info.csvRel && !bankUploadKey) {
    bankMatchShowMsg("Bitte CSV aus der Liste wählen oder vom PC hochladen.", true);
    return;
  }
  try {
    const res = await fetch("/api/bank-csv/preview", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) {
      bankMatchShowMsg(data.error || "Preview fehlgeschlagen", true);
      return;
    }
    if (data.csv_rel_path) bankCsvRelPath = data.csv_rel_path;
    if (data.upload_key) bankUploadKey = data.upload_key;
    bankMatchShowMsg(
      "CSV OK · Preset: " + (data.preset || "?") + " · Delimiter: " + (data.delimiter || "?") +
      " · Spalten: " + (data.fieldnames || []).length +
      (data.csv_rel_path ? (" · " + data.csv_rel_path) : ""),
      false
    );
    if (data.csv_rel_path && data.csv_rel_path.indexOf("_uploads/") === 0) {
      loadBankFileList("csv");
    }
  } catch (err) {
    bankMatchShowMsg("Verbindungsfehler: " + err.message, true);
  }
}

async function bankCsvMatch(dryRun) {
  bankMatchShowMsg("");
  const fd = new FormData();
  const info = appendBankFormCommon(fd);
  fd.set("dry_run", dryRun ? "true" : "false");
  if (!info.excelRel) {
    bankMatchShowMsg("Für dieses Jahr gibt es noch keine Excel. Zuerst Schritt 1 ausführen.", true);
    return;
  }
  if (!info.hasUpload && !info.csvRel && !bankUploadKey) {
    bankMatchShowMsg("Bitte CSV aus der Liste wählen oder vom PC hochladen.", true);
    return;
  }
  if (!dryRun) {
    if (!bankDryRunOk || !bankLastPreviewStats) {
      bankMatchShowMsg("Bitte zuerst „Vorschau anzeigen“ wählen und das Ergebnis prüfen.", true);
      return;
    }
    const s = bankLastPreviewStats;
    const autoN = s.beleg_auto || s.ohne_beleg_nr || 0;
    let msg =
      "Zuordnung ins Excel schreiben?\n\n" +
      "gefunden: " + (s.gefunden || 0) + " (C = Datum, grün)\n" +
      "mehrdeutig: " + (s.mehrdeutig || 0) + " (C leer, gelb)\n" +
      "nicht gefunden: " + (s.nicht_gefunden || 0) + " (C leer, rot)\n" +
      "kein Betrag: " + (s.kein_betrag || 0) + " (C leer, grau)";
    if (autoN) {
      msg +=
        "\n\n" + autoN + " fehlende Beleg-Nr. werden fortlaufend vergeben\n" +
        "und in Spalte A gelb markiert („bitte prüfen“).";
    }
    const ok = window.confirm(msg);
    if (!ok) return;
    fd.set("preview_token", bankPreviewToken);
  }
  try {
    const res = await fetch("/api/bank-csv/match", { method: "POST", body: fd });
    const data = await res.json();
    if (dryRun && info.excelRel !== $("bank-excel-select").value) return;  // Jahr inzwischen gewechselt
    if (!res.ok) {
      if (res.status === 409) invalidateBankDryRun();
      bankMatchShowMsg(data.error || "Matching fehlgeschlagen", true);
      return;
    }
    if (data.upload_key) bankUploadKey = data.upload_key;
    if (data.csv_rel_path) bankCsvRelPath = data.csv_rel_path;
    if (data.excel_rel_path) bankExcelRelPath = data.excel_rel_path;
    renderBankMatchResult(data);
    if (dryRun) {
      bankDryRunOk = true;
      bankLastPreviewStats = data.stats || {};
      bankPreviewToken = data.preview_token || "";
      setBankApplyEnabled(true);
      const autoN = (data.stats && (data.stats.beleg_auto || data.stats.ohne_beleg_nr)) || 0;
      const warn = autoN
        ? " " + autoN + " Beleg-Nr. werden beim Schreiben automatisch vergeben (gelb = prüfen)."
        : "";
      bankMatchShowMsg(
        "Vorschau fertig. Bitte prüfen, danach „In Excel übernehmen“ wählen." + warn,
        false
      );
    } else {
      invalidateBankDryRun();
      const belegMsg = data.beleg_assigned
        ? " Beleg-Nr. vergeben: " + data.beleg_assigned + " (gelb = bitte prüfen)."
        : "";
      bankMatchShowMsg(
        "Geschrieben. Excel-Updates: " + (data.excel_updated || 0) + "." + belegMsg +
        " Gelbe und rote Zeilen vor der Weitergabe klären.",
        false
      );
      loadExcelLists();  // neuer Speicherzeitpunkt
    }
  } catch (err) {
    bankMatchShowMsg("Verbindungsfehler: " + err.message, true);
  }
}

async function bankStbExport() {
  bankMatchShowMsg("");
  const excelRel = ($("bank-excel-select") && $("bank-excel-select").value) || bankExcelRelPath || "";
  if (!excelRel) {
    bankMatchShowMsg("Für dieses Jahr gibt es noch keine Excel. Zuerst Schritt 1 ausführen.", true);
    return;
  }
  const ok = window.confirm(
    "Markierungen aus der Excel entfernen?\n\n" +
    "Das ändert die Excel selbst: Farben und Kommentare beim Zahlungsdatum\n" +
    "sowie der Match-Status werden entfernt. Zahlungsdaten bleiben erhalten.\n\n" +
    "Für die Weitergabe ist das nicht nötig: „Paket erstellen“ entfernt\n" +
    "die Markierungen nur in der Kopie."
  );
  if (!ok) return;
  try {
    const fd = new FormData();
    fd.append("excel_rel_path", excelRel);
    const res = await fetch("/api/bank-csv/stb-export", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) {
      bankMatchShowMsg(data.error || "Markierungen konnten nicht entfernt werden", true);
      return;
    }
    bankMatchShowMsg(
      "Markierungen entfernt · Zahlungsdatum: " + (data.cleared_payment_styles || 0) +
      " · Status geleert: " + (data.cleared_status || 0) +
      (data.status_column_hidden ? " · Match-Status ausgeblendet" : ""),
      false
    );
  } catch (err) {
    bankMatchShowMsg("Verbindungsfehler: " + err.message, true);
  }
}

// --- Hinweise zur Excel aus Schritt 3 ------------------------------------
let reviewSeq = 0;  // nur die Antwort auf die letzte Anfrage zählt

function appendStbExcel(fd) {
  const file = $("stb-excel-file").files[0];
  const rel  = $("stb-excel-select").value;
  if (file) fd.append("excel_file", file);
  else if (rel) fd.append("excel_rel_path", rel);
  return !!(file || rel);
}

async function loadExcelReview() {
  const seq = ++reviewSeq;
  const fd  = new FormData();
  const box = $("excel-review");
  if (!appendStbExcel(fd)) {
    box.classList.add("hidden");
    return;
  }
  const content = $("excel-review-content");
  content.textContent = "Excel wird geprüft…";
  box.classList.remove("hidden");
  try {
    const res  = await fetch("/api/excel-review", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
    if (seq === reviewSeq) content.replaceChildren(...reviewNodes(data));
  } catch (err) {
    if (seq === reviewSeq) content.textContent = `Prüfung nicht möglich: ${err.message}`;
  }
}

function reviewNodes(d) {
  const line = e => [`Zeile ${e.row}`, e.beleg_nr && `Beleg ${e.beleg_nr}`, e.datum,
    e.absender, e.beschreibung,
    e.betrag != null && e.betrag.toLocaleString("de-AT", { style: "currency", currency: "EUR" }),
    e.text && `„${e.text}“ ist Text und zählt nicht in der Summe`].filter(Boolean).join(" · ");
  const paragraph = text => {
    const p = document.createElement("p");
    p.textContent = text;
    return p;
  };
  const group = (count, title, hint, lines) => {
    if (!count) return null;
    const details = document.createElement("details");
    const summary = document.createElement("summary");
    summary.textContent = `${count} ${title}`;
    const list = document.createElement("ul");
    lines.forEach(text => {
      const li = document.createElement("li");
      li.textContent = text;
      list.appendChild(li);
    });
    details.append(summary, paragraph(hint), list);
    return details;
  };
  const groups = [
    group(d.missing.length, "ohne gültigen Betrag",
      "In der Spalte „Rechnungssumme“ fehlt eine Zahl.", d.missing.map(line)),
    group(d.whole.length, "mit möglicher falscher Kommastelle",
      "Von der KI gelesene Beträge ohne Cent. Stimmt der Betrag, den Kommentar in der Zelle löschen.",
      d.whole.map(line)),
    group(d.duplicates.length, d.duplicates.length === 1 ? "möglicher Doppelbeleg" : "mögliche Doppelbelege",
      "Gleicher Absender, gleiches Datum und gleicher Betrag. Alle Zeilen zählen in der Summe.",
      d.duplicates.map(rows => rows.map(line).join("  =  "))),
  ].filter(Boolean);
  const others = d.other_years ? [paragraph(d.other_years === 1
    ? "1 Zeile mit Rechnungsdatum in einem anderen Jahr ist nicht mitgeprüft."
    : `${d.other_years} Zeilen mit Rechnungsdatum in anderen Jahren sind nicht mitgeprüft.`)] : [];
  if (!groups.length) {
    return [paragraph(`${d.rows} Belege geprüft: keine fehlenden Beträge und keine Doppelten gefunden.`), ...others];
  }
  return [paragraph("Vor der Weitergabe prüfen und in der Excel korrigieren:"), ...groups, ...others];
}

// --- Paket für Steuerberater --------------------------------------------
function initStbPackageUI() {
  $("btn-stb-refresh").addEventListener("click", loadExcelLists);
  $("btn-review-refresh").addEventListener("click", loadExcelLists);
  $("stb-excel-select").addEventListener("change", () => {
    $("stb-excel-file").value = "";  // die letzte Wahl gilt
    resetStbResult();
    renderExcelInfo();
  });
  $("stb-excel-file").addEventListener("change", () => {
    resetStbResult();
    renderExcelInfo();
  });
  $("btn-stb-package").addEventListener("click", createStbPackage);
  loadExcelLists();
}

let stbSeq = 0;  // ein Paket nur zeigen, solange Jahr und Excel unverändert sind

function resetStbResult() {
  stbSeq++;
  $("stb-package-result").classList.add("hidden");
}

function stbShow(lines, isError, link) {
  const box = $("stb-package-result");
  box.replaceChildren();
  lines.forEach(function (text) {
    const p = document.createElement("p");
    p.textContent = text;
    if (isError) p.style.color = "#e53e3e";
    box.appendChild(p);
  });
  if (link) {
    const a = document.createElement("a");
    a.href = link;
    a.textContent = "ZIP herunterladen";
    a.className = "btn btn-secondary";
    box.insertBefore(a, box.children[1] || null);
  }
  box.classList.remove("hidden");
}

async function createStbPackage() {
  const fd = new FormData();
  if (!appendStbExcel(fd)) {
    stbShow(["Für dieses Jahr gibt es noch keine Excel. Zuerst Schritt 1 ausführen."], true);
    return;
  }
  const btn = $("btn-stb-package");
  btn.disabled = true;
  stbShow(["Paket wird erstellt…"]);
  const seq = stbSeq;
  try {
    const res = await fetch("/api/stb-package", { method: "POST", body: fd });
    const d = await res.json();
    if (seq !== stbSeq) return;
    if (!res.ok) throw new Error(d.error || "Paket fehlgeschlagen");
    const lines = [d.linked + " von " + d.rows + " Zeilen mit Beleg, " + d.pdf_count
      + " PDFs. Gespeichert unter " + d.rel_path];
    if (d.excel_open) {
      lines.push("Achtung: Die Excel ist gerade geöffnet. Nicht gespeicherte Änderungen fehlen im Paket.");
    }
    if (d.missing.length) lines.push("Ohne Beleg im Paket:");
    d.missing.forEach((m) => lines.push(
      "Zeile " + m.row + " · " + (m.beleg_nr || "–") + " · " + m.beschreibung + " (" + m.grund + ")"));
    stbShow(lines, false, "/api/stb-package/" + d.year + "/" + encodeURIComponent(d.name));
  } catch (err) {
    if (seq === stbSeq) stbShow([err.message], true);
  } finally {
    btn.disabled = false;
  }
}

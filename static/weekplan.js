/* VDM Weekplanning — Interactieve Frontend (Tab 3: 6-vakjes vrachtwagen, Weekbord, Adresboek & Kaart) */

let WP_STATE = null;
let WP_ADDRESS_BOOK = [];
let WP_HEALTH = null;
let WP_EXPANDED_ITEMS = new Set();
let WP_MAP = null;
let WP_MAP_LAYERS = [];
let WP_MAP_DAY_FILTER = 0; // 0 = alle dagen
let WP_DRAG_STOP_ID = null;
let WP_SELECTED_DAY_EDITOR = null; // 1..5 of null
let WP_DAY_DRAFT = null;
let WP_EDIT_DRIVERS = [];
let WP_EDIT_CLOSURES = [];
let WP_EXPANDED_DRIVER_RULES = new Set();

const WP_LOAD_LABELS = {
  1: '1/6 (klein)',
  2: '2/6 (1/3)',
  3: '3/6 (1/2)',
  4: '4/6 (2/3)',
  5: '5/6 (bijna vol)',
  6: '6/6 (VOL)',
};
const WP_LOAD_SEG_SHORT = ['1/6', '1/3', '1/2', '2/3', '5/6', 'VOL'];
const WP_DAY_SHORT = { 1: 'Ma', 2: 'Di', 3: 'Wo', 4: 'Do', 5: 'Vr' };
const WP_DAY_NAMES = { 1: 'Maandag', 2: 'Dinsdag', 3: 'Woensdag', 4: 'Donderdag', 5: 'Vrijdag' };
const WP_DAY_COLORS = { 1: '#0053ff', 2: '#0f766e', 3: '#7c3aed', 4: '#d97706', 5: '#be123c' };

function wpIco(name, cls) {
  return `<svg class="ico${cls ? ' ' + cls : ''}"><use href="#ico-${name}"/></svg>`;
}

function wpEsc(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function wpFmtMin(m) {
  const tot = Math.max(0, Math.round(Number(m || 0)));
  const h = Math.floor(tot / 60);
  const mm = tot % 60;
  return h === 0 ? `${mm}m` : `${h}u ${String(mm).padStart(2, '0')}m`;
}

function wpMinToTimeInput(m) {
  const tot = Math.max(0, Math.min(1439, Math.round(Number(m || 0))));
  const h = Math.floor(tot / 60);
  const mm = tot % 60;
  return `${String(h).padStart(2, '0')}:${String(mm).padStart(2, '0')}`;
}

function wpTimeInputToMin(val, fallback) {
  if (!val || !val.includes(':')) return fallback;
  const [h, m] = val.split(':').map(Number);
  if (Number.isNaN(h) || Number.isNaN(m)) return fallback;
  return h * 60 + m;
}

function wpOptMinToTimeInput(m) {
  if (m == null || m === '') return '';
  return wpMinToTimeInput(m);
}

function wpOptTimeInputToMin(val) {
  if (!val || !String(val).includes(':')) return null;
  const [h, m] = String(val).split(':').map(Number);
  if (Number.isNaN(h) || Number.isNaN(m)) return null;
  return h * 60 + m;
}

function wpFormatTwLabel(openMin, closeMin) {
  if (openMin != null && closeMin != null) return `${wpMinToTimeInput(openMin)}–${wpMinToTimeInput(closeMin)}`;
  if (openMin != null) return `vanaf ${wpMinToTimeInput(openMin)}`;
  if (closeMin != null) return `tot ${wpMinToTimeInput(closeMin)}`;
  return '';
}

async function loadWeekplanState() {
  try {
    const res = await fetch('/api/weekplan/state');
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'Kon weekplanning niet laden');
    WP_STATE = data.state;
    WP_ADDRESS_BOOK = data.address_book || [];
    WP_HEALTH = data.health || null;
    updateWeekplanPill();
    renderWeekplanView();
  } catch (err) {
    console.error(err);
    if (typeof showToast === 'function') showToast('Fout bij laden weekplanning: ' + err.message, true);
  }
}

function updateWeekplanPill() {
  const pill = document.getElementById('nav-weekplan-pill');
  if (!pill || !WP_STATE) return;
  const n = (WP_STATE.items || []).filter(i => i.priority !== 'skip').length;
  pill.textContent = String(n);
  pill.style.display = n > 0 ? 'inline-flex' : 'none';
  if (typeof updateHubSummary === 'function') updateHubSummary();
}

function renderWeekplanView() {
  if (!WP_STATE) return;
  renderWpHealthBadge();
  renderWpKpis();
  renderWpWeekBar();
  renderWpCards();
  renderWpResults();
  if (typeof updateHubSummary === 'function') updateHubSummary();
}

function renderWpHealthBadge() {
  const el = document.getElementById('wp-api-badge');
  if (!el) return;
  const h = WP_HEALTH || {};
  if (h.online) {
    el.className = 'wp-api-badge online';
    el.innerHTML = `<span class="wp-dot"></span> route-optimizer online (${wpEsc(h.api_url || '')})`;
  } else {
    el.className = 'wp-api-badge offline';
    el.innerHTML = `<span class="wp-dot"></span> route-optimizer offline — JSON export beschikbaar`;
  }
}

function renderWpKpis() {
  const items = WP_STATE.items || [];
  const active = items.filter(i => i.priority !== 'skip');
  const totalUnits = active.reduce((acc, i) => acc + Number(i.load_units || 1), 0);
  const cap = Number((WP_STATE.settings && WP_STATE.settings.params && WP_STATE.settings.params.truck_capacity) || 6);
  const allowReload = !!(WP_STATE.settings && WP_STATE.settings.params && WP_STATE.settings.params.allow_reload);
  const withAddr = active.filter(i => i.has_address).length;
  const trucksEq = (totalUnits / cap).toFixed(1).replace('.', ',');
  const rw = WP_STATE.resolved_week || {};
  const activeDayCount = rw.active_day_count != null ? Number(rw.active_day_count) : 5;
  const p = (WP_STATE.settings && WP_STATE.settings.params) || {};
  const defTw = wpFormatTwLabel(p.default_delivery_open_min, p.default_delivery_close_min) || 'onbeperkt';

  const kpiEl = document.getElementById('wp-kpi-strip');
  if (!kpiEl) return;
  kpiEl.innerHTML = `
    <div class="wp-kpi">
      <div class="wp-kpi-label">Backorders ingeladen</div>
      <div class="wp-kpi-val">${active.length} klanten</div>
      <div class="wp-kpi-sub">${(WP_STATE.source_files || []).length} Excel-bestand(en) · ${wpEsc(WP_STATE.scanned_at || 'nog niet gescand')}</div>
    </div>
    <div class="wp-kpi">
      <div class="wp-kpi-label">Geschatte Vracht</div>
      <div class="wp-kpi-val">${totalUnits} vakjes (~${trucksEq} vrachten)</div>
      <div class="wp-kpi-sub">${activeDayCount} rijdag(en) = ${activeDayCount * cap} basis-vakjes${allowReload ? ' · Herladen actief' : ''}</div>
    </div>
    <div class="wp-kpi">
      <div class="wp-kpi-label">Leveringsadressen &amp; Uren</div>
      <div class="wp-kpi-val" style="color:${withAddr === active.length ? 'var(--status-success)' : 'var(--status-warning)'}">${withAddr} / ${active.length} compleet</div>
      <div class="wp-kpi-sub">Standaard klanturen: ${wpEsc(defTw)} · ${WP_ADDRESS_BOOK.length} adressen</div>
    </div>
    <div class="wp-kpi">
      <div class="wp-kpi-label">EU 561/2006 Venster</div>
      <div class="wp-kpi-val">${wpMinToTimeInput(p.earliest_depart_min)} – ${wpMinToTimeInput(p.latest_return_min)}</div>
      <div class="wp-kpi-sub">Max ${p.allow_extended_drive_10h ? '9–10u' : '9u'} rijden · ${p.allow_reduced_rest_9h ? '9–11u' : '11u'} rust · 45m/4u30</div>
    </div>
  `;

  const btnOpt = document.getElementById('btn-wp-optimize');
  if (btnOpt) {
    btnOpt.disabled = active.length === 0;
  }
}

// =========================================================================
// WEEK- & CHAUFFEURSBALK (Ma–Vr · Feestdagen, Verlof & Dag-uitzonderingen)
// =========================================================================

function renderWpWeekBar() {
  const wrap = document.getElementById('wp-weekbar-wrap');
  if (!wrap || !WP_STATE) return;
  const rw = WP_STATE.resolved_week;
  if (!rw || !rw.days) {
    wrap.innerHTML = '';
    return;
  }
  const drivers = (WP_STATE.settings && WP_STATE.settings.drivers) || [];
  const driverOpts = drivers.map(d =>
    `<option value="${wpEsc(d.id)}"${d.id === rw.default_driver_id ? ' selected' : ''}>${wpEsc(d.name)}</option>`
  ).join('');

  const dayCardsHtml = rw.days.map(d => {
    const isSel = WP_SELECTED_DAY_EDITOR === d.day;
    let cls = 'wp-day-pill-card';
    if (isSel) cls += ' is-selected';
    if (d.status === 'holiday') cls += ' is-holiday';
    else if (d.status === 'vacation') cls += ' is-vacation';
    else if (d.status === 'off') cls += ' is-off';
    else if (d.has_exception) cls += ' has-exception';

    let bodyHtml = '';
    if (d.status !== 'active') {
      const bCls = d.status === 'holiday' ? 'holiday' : (d.status === 'vacation' ? 'vacation' : 'off');
      const lbl = d.status === 'holiday'
        ? `🇧🇪 ${d.status_label || 'Feestdag'}`
        : (d.status === 'vacation' ? `Verlof` : (d.status_label || 'Geen rit'));
      bodyHtml = `
        <div class="wp-day-pill-badges">
          <span class="wp-ex-badge ${bCls}">${wpEsc(lbl)}</span>
        </div>
        ${d.note ? `<div class="wp-day-pill-driver">${wpEsc(d.note)}</div>` : `<div class="wp-day-pill-driver">Niet rijden</div>`}
      `;
    } else {
      const timeStr = `${wpMinToTimeInput(d.earliest_depart_min)} – ${wpMinToTimeInput(d.latest_return_min)}`;
      const badgesHtml = (d.exception_badges || []).map(b => `<span class="wp-ex-badge">${wpEsc(b)}</span>`).join('');
      bodyHtml = `
        <div class="wp-day-pill-time">${wpEsc(timeStr)}</div>
        <div class="wp-day-pill-driver">${wpEsc(d.driver_name || 'Chauffeur')}</div>
        ${badgesHtml ? `<div class="wp-day-pill-badges">${badgesHtml}</div>` : ''}
      `;
    }

    return `
      <button type="button" class="${cls}" onclick="wpToggleDayEditor(${d.day})" title="Klik om uitzondering, verlof, feestdag of invaller voor ${wpEsc(d.day_name)} in te stellen">
        <div class="wp-day-pill-top">
          <span class="wp-day-pill-name">${wpEsc(d.day_short)} <span class="wp-day-pill-date">${wpEsc(d.date_short)}</span></span>
          <span style="font-size:11px;color:var(--text-muted);">${isSel ? '✕' : '✎'}</span>
        </div>
        ${bodyHtml}
      </button>
    `;
  }).join('');

  let editorHtml = '';
  if (WP_SELECTED_DAY_EDITOR != null) {
    const dayObj = rw.days.find(x => x.day === WP_SELECTED_DAY_EDITOR);
    if (dayObj) {
      if (!WP_DAY_DRAFT || WP_DAY_DRAFT.day !== dayObj.day) {
        WP_DAY_DRAFT = {
          day: dayObj.day,
          status: dayObj.status,
          status_label: dayObj.status_label || '',
          driver_id: dayObj.driver_id,
          earliest_depart_min: dayObj.earliest_depart_min,
          latest_return_min: dayObj.latest_return_min,
          allow_reload: dayObj.allow_reload,
          note: dayObj.note || '',
        };
      }
      const dr = WP_DAY_DRAFT;
      const isAct = dr.status === 'active';
      const dayDriverOpts = drivers.map(dv =>
        `<option value="${wpEsc(dv.id)}"${dv.id === dr.driver_id ? ' selected' : ''}>${wpEsc(dv.name)}${dv.id === rw.default_driver_id ? ' (weekstandaard)' : ''}</option>`
      ).join('');
      const autoHint = dayObj.auto_closure_label
        ? `<span class="wp-ex-badge holiday" style="margin-left:6px;">Automatisch: ${wpEsc(dayObj.auto_closure_label)}</span>`
        : '';

      editorHtml = `
        <div class="wp-day-editor">
          <div class="wp-day-editor-head">
            <div>
              <strong>${wpEsc(dayObj.day_name)} ${wpEsc(dayObj.date_nl)}</strong>${autoHint}
            </div>
            <div style="display:flex;gap:6px;align-items:center;">
              ${dayObj.is_overridden ? `<button type="button" class="btn-secondary btn-sm" onclick="wpResetDayEditor(${dayObj.day})">Herstel standaard</button>` : ''}
              <button type="button" class="btn-secondary btn-sm" onclick="wpToggleDayEditor(${dayObj.day})">Sluiten</button>
            </div>
          </div>

          <div class="wp-status-seg">
            <button type="button" class="wp-status-btn${dr.status === 'active' ? ' active-active' : ''}" onclick="wpDayDraftSetStatus('active')">Rijden</button>
            <button type="button" class="wp-status-btn${dr.status === 'vacation' ? ' active-vacation' : ''}" onclick="wpDayDraftSetStatus('vacation')">Verlof</button>
            <button type="button" class="wp-status-btn${dr.status === 'holiday' ? ' active-holiday' : ''}" onclick="wpDayDraftSetStatus('holiday')">Feestdag</button>
            <button type="button" class="wp-status-btn${dr.status === 'off' ? ' active-off' : ''}" onclick="wpDayDraftSetStatus('off')">Geen rit</button>
          </div>

          <div class="wp-day-editor-grid">
            ${isAct ? `
              <div class="form-group" style="margin:0;">
                <label>Vertrek vanaf (bv. 09:00)</label>
                <input type="time" id="wp-de-earliest" value="${wpMinToTimeInput(dr.earliest_depart_min)}" onchange="WP_DAY_DRAFT.earliest_depart_min = wpTimeInputToMin(this.value, WP_DAY_DRAFT.earliest_depart_min)">
              </div>
              <div class="form-group" style="margin:0;">
                <label>Uiterlijk terug</label>
                <input type="time" id="wp-de-latest-ret" value="${wpMinToTimeInput(dr.latest_return_min)}" onchange="WP_DAY_DRAFT.latest_return_min = wpTimeInputToMin(this.value, WP_DAY_DRAFT.latest_return_min)">
              </div>
              <div class="form-group" style="margin:0;">
                <label>Chauffeur deze dag</label>
                <select id="wp-de-driver" onchange="WP_DAY_DRAFT.driver_id = this.value">${dayDriverOpts}</select>
              </div>
              <div class="form-group" style="margin:0;display:flex;align-items:center;height:36px;">
                <label style="display:flex;align-items:center;gap:6px;cursor:pointer;font-weight:600;margin:0;">
                  <input type="checkbox" id="wp-de-reload"${dr.allow_reload ? ' checked' : ''} onchange="WP_DAY_DRAFT.allow_reload = this.checked"> Herladen (Rit 2)
                </label>
              </div>
            ` : `
              <div class="form-group" style="margin:0;grid-column:span 2;">
                <label>Reden / Label (op weekbord &amp; PDF)</label>
                <input type="text" id="wp-de-status-lbl" value="${wpEsc(dr.status_label)}" placeholder="${dr.status === 'vacation' ? 'bv. Verlof chauffeur' : (dr.status === 'holiday' ? 'bv. Brugdag / Feestdag' : 'bv. Onderhoud vrachtwagen')}" oninput="WP_DAY_DRAFT.status_label = this.value">
              </div>
            `}
            <div class="form-group" style="margin:0;grid-column:span ${isAct ? 3 : 2};">
              <label>Dagnotitie (optioneel, zichtbaar op ritblad)</label>
              <input type="text" id="wp-de-note" value="${wpEsc(dr.note)}" placeholder="bv. Tandarts tot 08:30, enkel korte rit" oninput="WP_DAY_DRAFT.note = this.value">
            </div>
            <div style="display:flex;justify-content:flex-end;">
              <button type="button" class="btn-primary btn-sm" style="height:36px;" onclick="wpSaveDayEditor()">Opslaan (${wpEsc(dayObj.day_short)} ${wpEsc(dayObj.date_short)})</button>
            </div>
          </div>
        </div>
      `;
    }
  }

  wrap.innerHTML = `
    <div class="wp-weekbar">
      <div class="wp-weekbar-head">
        <div class="wp-week-nav">
          <button type="button" class="wp-week-nav-btn" onclick="wpSetWeekMonday('${wpEsc(rw.prev_monday)}')" title="Vorige week">◀</button>
          <span class="wp-week-label-pill">${wpIco('calendar')} ${wpEsc(rw.week_label)}</span>
          <button type="button" class="wp-week-nav-btn" onclick="wpSetWeekMonday('${wpEsc(rw.next_monday)}')" title="Volgende week">▶</button>
          <input type="date" class="wp-week-date-picker" value="${wpEsc(rw.week_monday)}" onchange="if(this.value) wpSetWeekMonday(this.value)" title="Spring naar specifieke week">
          <button type="button" class="wp-week-nav-btn" onclick="wpSetWeekToday()" title="Spring naar huidige/komende werkweek">Huidige week</button>
        </div>
        <div class="wp-driver-bar">
          <span><strong>Chauffeur:</strong></span>
          <select class="wp-driver-select" onchange="wpSetWeekDriver(this.value)" title="Standaard chauffeur voor deze week">
            ${driverOpts}
          </select>
          <button type="button" class="btn-secondary btn-sm" onclick="wpOpenSettingsModal('drivers')">Beheer chauffeurs &amp; sluitingsdagen</button>
        </div>
      </div>
      <div class="wp-weekbar-days">${dayCardsHtml}</div>
      ${editorHtml}
    </div>
  `;
}

async function wpPostWeekSchedule(payload, toastMsg) {
  try {
    const res = await fetch('/api/weekplan/week_schedule', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'Weekschema opslaan mislukt');
    WP_STATE = data.state;
    WP_DAY_DRAFT = null;
    renderWeekplanView();
    if (toastMsg && typeof showToast === 'function') showToast(toastMsg);
  } catch (err) {
    if (typeof showToast === 'function') showToast('Fout: ' + err.message, true);
  }
}

function wpSetWeekMonday(isoDate) {
  WP_SELECTED_DAY_EDITOR = null;
  WP_DAY_DRAFT = null;
  wpPostWeekSchedule({ week_monday: isoDate });
}

function wpSetWeekToday() {
  wpSetWeekMonday('default');
}

function wpSetWeekDriver(driverId) {
  WP_DAY_DRAFT = null;
  wpPostWeekSchedule({ default_driver_id: driverId }, 'Weekchauffeur bijgewerkt.');
}

function wpToggleDayEditor(dayNum) {
  if (WP_SELECTED_DAY_EDITOR === dayNum) {
    WP_SELECTED_DAY_EDITOR = null;
    WP_DAY_DRAFT = null;
  } else {
    WP_SELECTED_DAY_EDITOR = dayNum;
    WP_DAY_DRAFT = null;
  }
  renderWpWeekBar();
}

function wpDayDraftSetStatus(st) {
  if (!WP_DAY_DRAFT) return;
  WP_DAY_DRAFT.status = st;
  if (st === 'vacation' && !WP_DAY_DRAFT.status_label) WP_DAY_DRAFT.status_label = 'Verlof';
  else if (st === 'off' && !WP_DAY_DRAFT.status_label) WP_DAY_DRAFT.status_label = 'Geen rit';
  else if (st === 'active') WP_DAY_DRAFT.status_label = '';
  renderWpWeekBar();
}

function wpSaveDayEditor() {
  if (!WP_DAY_DRAFT) return;
  const dr = WP_DAY_DRAFT;
  const dayNum = dr.day;
  const ov = {
    status: dr.status,
    status_label: dr.status_label || '',
    note: dr.note || '',
  };
  if (dr.status === 'active') {
    ov.driver_id = dr.driver_id;
    ov.earliest_depart_min = dr.earliest_depart_min;
    ov.latest_return_min = dr.latest_return_min;
    ov.allow_reload = !!dr.allow_reload;
  }
  WP_SELECTED_DAY_EDITOR = null;
  wpPostWeekSchedule({ day: dayNum, override: ov }, `${WP_DAY_NAMES[dayNum]} bijgewerkt voor deze week.`);
}

function wpResetDayEditor(dayNum) {
  WP_SELECTED_DAY_EDITOR = null;
  wpPostWeekSchedule({ reset_day: dayNum }, `${WP_DAY_NAMES[dayNum]} hersteld naar standaard.`);
}

function renderWpCards() {
  const emptyEl = document.getElementById('wp-empty-drop');
  const secEl = document.getElementById('wp-cards-section');
  const listEl = document.getElementById('wp-cards-list');
  const items = WP_STATE.items || [];

  if (!items.length) {
    if (emptyEl) emptyEl.style.display = 'block';
    if (secEl) secEl.style.display = 'none';
    return;
  }
  if (emptyEl) emptyEl.style.display = 'none';
  if (secEl) secEl.style.display = 'block';

  const html = items.map(item => {
    const isSkip = item.priority === 'skip';
    const units = Number(item.load_units || 2);
    const blocked = new Set((item.blocked_days || []).map(Number));
    const fixedBlocked = new Set((item.fixed_blocked_days || []).map(Number));
    const sum = item.summary || {};
    const isExpanded = WP_EXPANDED_ITEMS.has(item.id);

    // Build 6 truck segments
    let segsHtml = '';
    for (let s = 1; s <= 6; s++) {
      const filled = s <= units;
      const cls = `wp-truck-seg${filled ? ' filled' : ''}${filled && units === 6 ? ' full-load' : ''}`;
      segsHtml += `<button type="button" class="${cls}"
        onmouseenter="wpHoverTruck('${wpEsc(item.id)}', ${s})"
        onmouseleave="wpHoverTruck('${wpEsc(item.id)}', 0)"
        onclick="wpSetLoad('${wpEsc(item.id)}', ${s})"
        title="${WP_LOAD_LABELS[s]}">${WP_LOAD_SEG_SHORT[s - 1]}</button>`;
    }

    // Build Ma-Vr blocked day toggles
    let daysHtml = '';
    for (let d = 1; d <= 5; d++) {
      const isB = blocked.has(d);
      const isF = fixedBlocked.has(d);
      daysHtml += `<button type="button" class="wp-day-btn${isB ? ' blocked' : ''}${isF ? ' is-fixed' : ''}"
        onclick="wpToggleBlockedDay('${wpEsc(item.id)}', ${d})"
        title="${isB ? 'Mag NIET leveren op ' + WP_DAY_NAMES[d] : 'Levering toegestaan op ' + WP_DAY_NAMES[d]}${isF ? ' (vaste klantregel)' : ''}">${isB ? '✕ ' : ''}${WP_DAY_SHORT[d]}</button>`;
    }

    // Summary chips
    const chips = [
      `<span class="wp-chip blue">${sum.order_count || 0} order(s)</span>`,
      `<span class="wp-chip">${sum.total_qty || 0} stuks (${sum.row_count || 0} regels)</span>`,
    ];
    if (sum.poorten_count) chips.push(`<span class="wp-chip green">${sum.poorten_count} poort(en)</span>`);
    if (sum.palen_count) chips.push(`<span class="wp-chip">${sum.palen_count} palen</span>`);
    if (sum.panelen_count) chips.push(`<span class="wp-chip">${sum.panelen_count} panelen</span>`);
    if (sum.klaar_rows) chips.push(`<span class="wp-chip green">✓ ${sum.klaar_rows}/${sum.row_count} klaar-hint</span>`);
    if (sum.retour_count) chips.push(`<span class="wp-chip purple">${sum.retour_count} retour</span>`);

    const pGlobal = (WP_STATE.settings && WP_STATE.settings.params) || {};
    const defOpen = pGlobal.default_delivery_open_min != null ? Number(pGlobal.default_delivery_open_min) : null;
    const defClose = pGlobal.default_delivery_close_min != null ? Number(pGlobal.default_delivery_close_min) : null;
    const hasCustomTw = item.delivery_open_min != null || item.delivery_close_min != null;
    const effOpen = item.delivery_open_min != null ? Number(item.delivery_open_min) : defOpen;
    const effClose = item.delivery_close_min != null ? Number(item.delivery_close_min) : defClose;
    const twTxt = wpFormatTwLabel(effOpen, effClose);
    const isEarly = hasCustomTw && effOpen != null && defOpen != null && effOpen < defOpen;
    const twBadge = twTxt
      ? `<button type="button" class="wp-tw-badge${isEarly ? ' early' : (hasCustomTw ? ' custom' : '')}" onclick="wpOpenAddressEditForItem('${wpEsc(item.id)}')" title="Centrale leveringsuren uit het VDM Adresboek — klik om aan te passen">${isEarly ? '⚡ ' : ''}${wpEsc(twTxt)}${isEarly ? ' (vroeg)' : (hasCustomTw ? '' : ' (std)')}</button>`
      : '';

    const addrBlock = item.has_address
      ? `<span style="display:inline-flex;align-items:center;gap:5px;">${wpIco('map')} ${wpEsc(item.full_address)}</span>
         ${twBadge}
         <button type="button" class="wp-addr-edit-link" onclick="wpOpenAddressEditForItem('${wpEsc(item.id)}')">${wpIco('edit')} Wijzig</button>`
      : `<button type="button" class="wp-addr-missing-btn" onclick="wpOpenAddressEditForItem('${wpEsc(item.id)}')">${wpIco('alert')} Leveradres aanvullen</button> ${twBadge}`;

    let drawerHtml = '';
    if (isExpanded) {
      const rows = item.rows || [];
      drawerHtml = `
        <div class="wp-rows-drawer">
          <table>
            <thead>
              <tr>
                <th>Order</th>
                <th>Kleur</th>
                <th>Omschrijving</th>
                <th>Aantal</th>
                <th>Productie</th>
                <th>Referentie</th>
              </tr>
            </thead>
            <tbody>
              ${rows.map(r => `
                <tr>
                  <td><strong>${wpEsc(r.verkooporder || '')}</strong></td>
                  <td><span style="display:inline-block;padding:2px 6px;border-radius:4px;font-weight:700;font-size:11px;background:${wpEsc(r.ral_hex || '#e2e8f0')};color:${wpEsc(r.ral_text || '#0f172a')};">${wpEsc(r.kleur_raw || '-')}</span></td>
                  <td>${wpEsc(r.tekst || '')}</td>
                  <td><strong>${wpEsc(r.aantal_str != null ? r.aantal_str : r.aantal)}</strong></td>
                  <td>${wpEsc(r.productie || '')}</td>
                  <td>${wpEsc(r.klantverwijzing || '')}</td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      `;
    }

    const p = item.priority || 'must';
    return `
      <div class="wp-card${isSkip ? ' is-skip' : ''}${!item.has_address ? ' missing-addr' : ''}" id="wp-card-${wpEsc(item.id)}">
        <div class="wp-card-grid">
          <div>
            <div class="wp-cust-name">
              <span>${wpEsc(item.klantnaam || item.leveringsnaam)}</span>
              ${item.klantnaam && item.klantnaam !== item.leveringsnaam ? `<span class="wp-cust-lev">${wpEsc(item.leveringsnaam)}</span>` : ''}
              ${item.locked_day ? `<span class="wp-chip warn">${wpIco('pin')} ${WP_DAY_SHORT[item.locked_day]}${item.locked_trip ? ' R' + item.locked_trip : ''}</span>` : ''}
            </div>
            <div class="wp-cust-addr">${addrBlock}</div>
            <div class="wp-order-meta">${chips.join('')}</div>
            <div class="wp-card-mini-actions">
              <button type="button" class="btn-secondary btn-sm" onclick="wpToggleRows('${wpEsc(item.id)}')">
                ${isExpanded ? `${wpIco('x')} Verberg regels` : `${wpIco('list')} Regels (${sum.row_count || 0})`}
              </button>
              <button type="button" class="btn-secondary btn-sm" onclick="wpSendToPakbon('${wpEsc(item.id)}')" title="Open de orderregels van deze klant in de Magazijn Pakbon/Picklijst-tab">
                ${wpIco('box')} Naar Pakbon
              </button>
            </div>
          </div>

          <div class="wp-truck-wrap" id="wp-truck-${wpEsc(item.id)}">
            <div class="wp-truck-label-row">
              <span style="display:inline-flex;align-items:center;gap:5px;">${wpIco('truck')} Vrachtwagenvulling</span>
              <span class="wp-truck-badge">${WP_LOAD_LABELS[units] || (units + '/6')}</span>
            </div>
            <div class="wp-truck-graphic">
              <div class="wp-truck-trailer">${segsHtml}</div>
              <div class="wp-truck-cab" title="Cabine"></div>
            </div>
            <div class="wp-truck-sub">Klik op vakje 1–6 (lostijd ~${WP_STATE.settings.params.base_unload_min + units * WP_STATE.settings.params.per_unit_unload_min} min)</div>
          </div>

          <div class="wp-days-wrap">
            <div class="wp-days-label">Dagen dat men NIET mag leveren:</div>
            <div class="wp-days-row">${daysHtml}</div>
            <div class="wp-prio-row">
              <button type="button" class="wp-prio-btn${p === 'must' ? ' active-must' : ''}" onclick="wpSetPriority('${wpEsc(item.id)}', 'must')">Moet deze week</button>
              <button type="button" class="wp-prio-btn${p === 'flexible' ? ' active-flexible' : ''}" onclick="wpSetPriority('${wpEsc(item.id)}', 'flexible')">Flexibel</button>
              <button type="button" class="wp-prio-btn${p === 'skip' ? ' active-skip' : ''}" onclick="wpSetPriority('${wpEsc(item.id)}', 'skip')">Overslaan</button>
            </div>
          </div>
        </div>
        ${drawerHtml}
      </div>
    `;
  }).join('');

  listEl.innerHTML = html;
}

function wpHoverTruck(itemId, seg) {
  const wrap = document.getElementById('wp-truck-' + itemId);
  if (!wrap) return;
  const btns = wrap.querySelectorAll('.wp-truck-seg');
  btns.forEach((b, idx) => {
    const s = idx + 1;
    b.classList.toggle('preview', seg > 0 && s <= seg && !b.classList.contains('filled'));
  });
}

function wpToggleRows(itemId) {
  if (WP_EXPANDED_ITEMS.has(itemId)) WP_EXPANDED_ITEMS.delete(itemId);
  else WP_EXPANDED_ITEMS.add(itemId);
  renderWpCards();
}

async function wpUpdateItem(itemId, patch) {
  const item = (WP_STATE.items || []).find(i => i.id === itemId);
  if (!item) return;
  Object.assign(item, patch);
  updateWeekplanPill();
  renderWpKpis();
  renderWpCards();
  try {
    const res = await fetch('/api/weekplan/update_item', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ id: itemId, patch }),
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'Opslaan mislukt');
    WP_STATE = data.state;
  } catch (err) {
    if (typeof showToast === 'function') showToast('Fout bij opslaan: ' + err.message, true);
  }
}

function wpSetLoad(itemId, units) {
  wpUpdateItem(itemId, { load_units: units, load_confirmed: true });
}

function wpToggleBlockedDay(itemId, dayNum) {
  const item = (WP_STATE.items || []).find(i => i.id === itemId);
  if (!item) return;
  const set = new Set((item.blocked_days || []).map(Number));
  if (set.has(dayNum)) set.delete(dayNum);
  else set.add(dayNum);
  const next = Array.from(set).sort((a, b) => a - b);
  wpUpdateItem(itemId, { blocked_days: next, blocked_days_edited: true });
}

function wpSetPriority(itemId, prio) {
  wpUpdateItem(itemId, { priority: prio });
}

async function wpScanFolder() {
  try {
    const res = await fetch('/api/weekplan/scan', { method: 'POST' });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'Scannen mislukt');
    WP_STATE = data.state;
    WP_ADDRESS_BOOK = data.address_book || WP_ADDRESS_BOOK;
    WP_HEALTH = data.health || WP_HEALTH;
    updateWeekplanPill();
    renderWeekplanView();
    if (typeof showToast === 'function') {
      showToast(`Map gescand: ${(WP_STATE.items || []).length} klant(en) uit ${(WP_STATE.source_files || []).length} bestand(en).`);
    }
  } catch (err) {
    if (typeof showToast === 'function') showToast('Scannen mislukt: ' + err.message, true);
  }
}

async function wpUploadBackorders(fileList) {
  if (!fileList || !fileList.length) return;
  const filesPayload = [];
  for (const f of fileList) {
    if (!f.name.toLowerCase().endsWith('.xlsx')) continue;
    const b64 = await new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onload = () => resolve(String(r.result || '').split(',')[1] || '');
      r.onerror = reject;
      r.readAsDataURL(f);
    });
    filesPayload.push({ filename: f.name, data_b64: b64 });
  }
  if (!filesPayload.length) {
    if (typeof showToast === 'function') showToast('Selecteer één of meer .xlsx backorderbestanden uit MS Dynamics.', true);
    return;
  }
  try {
    const res = await fetch('/api/weekplan/upload', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ files: filesPayload }),
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'Upload mislukt');
    WP_STATE = data.state;
    updateWeekplanPill();
    renderWeekplanView();
    if (typeof showToast === 'function') showToast(`${data.saved_files.length} backorderbestand(en) ingeladen!`);
  } catch (err) {
    if (typeof showToast === 'function') showToast('Upload mislukt: ' + err.message, true);
  }
}

async function wpClearDropFolder() {
  if (!confirm('Alle backorder-Excels uit confidential/weekplanning/ leegmaken voor een nieuwe week? (Je adressenboek blijft altijd bewaard!)')) return;
  try {
    const res = await fetch('/api/weekplan/clear_folder', { method: 'POST' });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'Leegmaken mislukt');
    WP_STATE = data.state;
    updateWeekplanPill();
    renderWeekplanView();
    if (typeof showToast === 'function') showToast(`Drop-map leeggemaakt (${data.removed} bestand(en) verwijderd).`);
  } catch (err) {
    if (typeof showToast === 'function') showToast('Fout: ' + err.message, true);
  }
}

async function wpOpenFolder(which) {
  await fetch('/api/weekplan/open_folder', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ which }),
  });
}

async function wpSendToPakbon(itemId) {
  try {
    const res = await fetch('/api/weekplan/send_to_pakbon', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ id: itemId }),
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'Doorsturen mislukt');
    if (typeof showToast === 'function') showToast(`${data.klant_label} geladen in Pakbon/Picklijst (${data.row_count} regels).`);
    if (typeof switchModule === 'function') switchModule('pakbon');
  } catch (err) {
    if (typeof showToast === 'function') showToast('Fout: ' + err.message, true);
  }
}

// =========================================================================
// OPTIMIZE & MANUAL RECALCULATE
// =========================================================================

async function wpRunOptimize() {
  const active = (WP_STATE.items || []).filter(i => i.priority !== 'skip');
  const missing = active.filter(i => !i.has_address);
  if (missing.length > 0) {
    const proceed = confirm(
      `${missing.length} klant(en) hebben nog geen leveringsadres (${missing.map(m => m.klantnaam).slice(0, 4).join(', ')}).\n` +
      `Zij komen onder 'Niet ingepland' te staan. Toch alvast optimaliseren?`
    );
    if (!proceed) return;
  }

  const btn = document.getElementById('btn-wp-optimize');
  const oldTxt = btn ? btn.innerHTML : '';
  if (btn) { btn.disabled = true; btn.innerHTML = `${wpIco('refresh')} OR-Tools rekent Ma–Vr uit...`; }

  try {
    const res = await fetch('/api/weekplan/optimize', { method: 'POST' });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'Optimalisatie mislukt');
    WP_STATE = data.state;
    WP_HEALTH = { online: true, api_url: WP_STATE.settings.api_url };
    renderWeekplanView();
    const resEl = document.getElementById('wp-result-wrap');
    if (resEl) resEl.scrollIntoView({ behavior: 'smooth', block: 'start' });
    if (typeof showToast === 'function') {
      const s = (WP_STATE.last_plan && WP_STATE.last_plan.summary) || {};
      showToast(`Optimale weekplanning klaar: ${s.days_used || 0} rijdagen, ${s.total_km || 0} km!`);
    }
  } catch (err) {
    if (typeof showToast === 'function') showToast(err.message, true);
  } finally {
    if (btn) { btn.disabled = false; btn.innerHTML = oldTxt || `${wpIco('route')} Bereken Weekplanning`; }
  }
}

function wpExtractAssignmentsFromPlan(plan) {
  const assignments = [];
  for (const d of (plan.days || [])) {
    for (const tr of (d.trips || [])) {
      assignments.push({
        day: d.day,
        trip_nr: tr.trip_nr,
        stop_ids: (tr.stops || []).map(s => s.id),
        depart_min: tr.trip_nr === 1 ? d.depart_min : null,
      });
    }
  }
  return assignments;
}

async function wpMoveStopTo(stopId, targetSpec) {
  const plan = WP_STATE && WP_STATE.last_plan;
  if (!plan) return;

  const assignments = wpExtractAssignmentsFromPlan(plan);
  // Remove stopId from current trip
  for (const a of assignments) {
    a.stop_ids = a.stop_ids.filter(id => id !== stopId);
  }

  if (targetSpec && targetSpec !== 'unassigned') {
    const [dStr, tStr] = targetSpec.split(':');
    const day = Number(dStr);
    const trip_nr = Number(tStr);
    let bucket = assignments.find(a => a.day === day && a.trip_nr === trip_nr);
    if (!bucket) {
      bucket = { day, trip_nr, stop_ids: [], depart_min: null };
      assignments.push(bucket);
    }
    bucket.stop_ids.push(stopId);
  }

  const cleaned = assignments.filter(a => a.stop_ids.length > 0);
  try {
    const res = await fetch('/api/weekplan/recalculate', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ assignments: cleaned, auto_order_stops: true }),
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'Herberekenen mislukt');
    WP_STATE = data.state;
    renderWeekplanView();
    if (typeof showToast === 'function') showToast('Rit herberekend (km, tijden & EU-tachograaf bijgewerkt).');
  } catch (err) {
    if (typeof showToast === 'function') showToast('Herberekening mislukt: ' + err.message, true);
  }
}

async function wpTogglePinStop(stopId, dayNum, tripNr) {
  const item = (WP_STATE.items || []).find(i => i.id === stopId);
  if (!item) return;
  const alreadyPinned = item.locked_day === dayNum && item.locked_trip === tripNr;
  await wpUpdateItem(stopId, {
    locked_day: alreadyPinned ? null : dayNum,
    locked_trip: alreadyPinned ? null : tripNr,
  });
  renderWpResults();
  if (typeof showToast === 'function') {
    showToast(alreadyPinned ? 'Vastpinnen opgeheven.' : `Klant vastgepind op ${WP_DAY_NAMES[dayNum]} Rit ${tripNr} voor volgende heroptimalisatie.`);
  }
}

// Drag-and-drop handlers on the Ma-Vr board
function wpOnDragStart(ev, stopId) {
  WP_DRAG_STOP_ID = stopId;
  ev.dataTransfer.effectAllowed = 'move';
  ev.dataTransfer.setData('text/plain', stopId);
}
function wpOnDragOver(ev) {
  ev.preventDefault();
  ev.currentTarget.classList.add('drop-hover');
}
function wpOnDragLeave(ev) {
  ev.currentTarget.classList.remove('drop-hover');
}
function wpOnDrop(ev, targetSpec) {
  ev.preventDefault();
  ev.currentTarget.classList.remove('drop-hover');
  const stopId = ev.dataTransfer.getData('text/plain') || WP_DRAG_STOP_ID;
  WP_DRAG_STOP_ID = null;
  if (stopId) wpMoveStopTo(stopId, targetSpec);
}

// =========================================================================
// RENDER RESULTS: WEEK BOARD + LEAFLET MAP
// =========================================================================

function renderWpResults() {
  const wrap = document.getElementById('wp-result-wrap');
  if (!wrap) return;
  const plan = WP_STATE && WP_STATE.last_plan;
  if (!plan || !plan.days) {
    wrap.style.display = 'none';
    return;
  }
  wrap.style.display = 'block';

  const sum = plan.summary || {};
  const cap = Number((plan.params && plan.params.truck_capacity) || 6);
  const allowReload = !!(plan.params && plan.params.allow_reload);
  const itemById = {};
  (WP_STATE.items || []).forEach(it => { itemById[it.id] = it; });

  // Move options for select dropdowns
  const moveOpts = [];
  for (let d = 1; d <= 5; d++) {
    moveOpts.push({ val: `${d}:1`, lbl: `${WP_DAY_SHORT[d]} Rit 1` });
    if (allowReload) moveOpts.push({ val: `${d}:2`, lbl: `${WP_DAY_SHORT[d]} Rit 2 (Herladen)` });
  }
  moveOpts.push({ val: 'unassigned', lbl: 'Niet ingepland' });

  const euBadge = sum.eu_compliant
    ? `<span class="wp-eu-pill ok">${wpIco('check')} EU 561/2006 &amp; Capaciteit Conform</span>`
    : `<span class="wp-eu-pill warn">${wpIco('alert')} ${sum.eu_error_count || 1} waarschuwing(en) — controleer dagkaarten</span>`;

  const weekWarnsHtml = (sum.week_warnings || []).map(w => `<div class="wp-warn-box" style="margin-top:10px;">${wpIco('alert')} <span>${wpEsc(w.message)}</span></div>`).join('');

  // Render 5-day board
  const daysHtml = (plan.days || []).map(day => {
    const dStatus = day.status || 'active';
    const dColor = dStatus === 'holiday'
      ? '#b91c1c'
      : (dStatus === 'vacation' ? '#b45309' : (dStatus === 'off' ? '#475569' : (day.color || WP_DAY_COLORS[day.day] || '#0053ff')));
    const trips = day.trips || [];
    const dayTitle = `${day.day_name}${day.date_short ? ' ' + day.date_short : ''}`;

    const headSub = day.is_empty
      ? (dStatus === 'holiday'
          ? `🇧🇪 Feestdag: ${day.status_label || 'Niet rijden'}`
          : (dStatus === 'vacation'
              ? `Verlof${day.driver_name ? ' (' + day.driver_name + ')' : ''}`
              : (dStatus === 'off' ? (day.status_label || 'Geen rit') : 'Geen ritten gepland')))
      : `${wpEsc(day.depart_hhmm)} → ${wpEsc(day.return_hhmm)} · ${day.total_km} km · ${wpFmtMin(day.total_drive_min)} rijden`;

    const driverSub = day.driver_name && dStatus === 'active'
      ? `<div style="font-size:11px;opacity:.92;margin-top:2px;font-weight:600;">👤 ${wpEsc(day.driver_name)}${day.note ? ' · ' + wpEsc(day.note) : ''}</div>`
      : (day.note ? `<div style="font-size:10.5px;opacity:.88;margin-top:2px;">📝 ${wpEsc(day.note)}</div>` : '');

    const restSub = day.overnight_rest_after_label
      ? `<div style="font-size:10.5px;opacity:.88;margin-top:2px;">Nachtrust hierna: ${wpEsc(day.overnight_rest_after_label)}</div>`
      : '';

    let tripsHtml = '';
    if (!trips.length) {
      const emptyTxt = dStatus !== 'active'
        ? `<strong>${wpEsc(day.status_label || (dStatus === 'holiday' ? 'Feestdag' : (dStatus === 'vacation' ? 'Verlof' : 'Geen rit')))}</strong><br><span style="font-size:11px;">Niet rijden (sleep enkel indien uitzondering)</span>`
        : `Sleep een klant hierheen voor ${wpEsc(day.day_name)} Rit 1`;
      tripsHtml = `
        <div class="wp-trip-box" ondragover="wpOnDragOver(event)" ondragleave="wpOnDragLeave(event)" ondrop="wpOnDrop(event, '${day.day}:1')" style="text-align:center;color:var(--text-muted);padding:24px 10px;border-style:dashed;font-size:12px;">
          ${emptyTxt}
        </div>
      `;
    } else {
      tripsHtml = trips.map(tr => {
        const load = Number(tr.load_units || 0);
        let miniSegs = '';
        for (let k = 1; k <= cap; k++) {
          const cls = k <= load ? (load > cap ? 'wp-mini-seg over' : 'wp-mini-seg on') : 'wp-mini-seg';
          miniSegs += `<div class="${cls}"></div>`;
        }
        const breaksBySeq = {};
        (tr.breaks || []).forEach(b => { breaksBySeq[b.before_stop_seq == null ? 'ret' : b.before_stop_seq] = b; });

        const stopsHtml = (tr.stops || []).map(st => {
          const item = itemById[st.id];
          const isPinned = item && item.locked_day === day.day && item.locked_trip === tr.trip_nr;
          const curSpec = `${day.day}:${tr.trip_nr}`;
          const optsHtml = moveOpts.map(o => `<option value="${o.val}"${o.val === curSpec ? ' selected' : ''}>${o.lbl}</option>`).join('');
          const brkBefore = breaksBySeq[st.seq];
          const brkHtml = brkBefore
            ? `<div class="wp-break-pill">${wpIco('clock')} ${wpEsc(brkBefore.start_hhmm)}–${wpEsc(brkBefore.end_hhmm)} (${brkBefore.duration_min}m EU-pauze)</div>`
            : '';
          const waitHtml = Number(st.wait_min || 0) >= 1
            ? `<div class="wp-wait-pill">⏳ ${wpFmtMin(st.wait_min)} wachten (${wpEsc(st.raw_arrival_hhmm)} → open ${wpEsc(st.arrival_hhmm)})</div>`
            : '';
          const twSub = st.delivery_window_label
            ? `<div style="font-size:10.5px;color:${st.time_window_violation ? 'var(--status-danger)' : 'var(--text-muted)'};font-weight:${st.time_window_violation ? '700' : '500'};">🕒 Open ${wpEsc(st.delivery_window_label)}${st.time_window_violation ? ' · Buiten leveringsuren!' : ''}</div>`
            : '';

          return `
            ${brkHtml}
            ${waitHtml}
            <div class="wp-stop-card${(st.blocked_violation || st.time_window_violation) ? ' has-error' : ''}" draggable="true" ondragstart="wpOnDragStart(event, '${wpEsc(st.id)}')">
              <div class="wp-stop-top">
                <span class="wp-stop-seq" style="background:${dColor};">${st.seq}</span>
                <div class="wp-stop-title">${wpEsc(st.name)}</div>
                <span class="wp-stop-load">${st.load_units}/${cap}</span>
              </div>
              <div class="wp-stop-meta">
                <div><strong>${wpEsc(st.arrival_hhmm)}–${wpEsc(st.departure_hhmm)}</strong> (+${st.leg_km} km · ${st.unload_min}m los)</div>
                <div style="color:var(--text-muted);">${wpEsc(st.address || '-')}</div>
                ${twSub}
                ${st.blocked_violation ? `<div style="color:var(--status-danger);font-weight:700;margin-top:2px;">Verboden leverdag</div>` : ''}
              </div>
              <div class="wp-stop-controls">
                <select class="wp-move-select" onchange="wpMoveStopTo('${wpEsc(st.id)}', this.value)" title="Verplaats klant naar andere dag of rit">
                  ${optsHtml}
                </select>
                <button type="button" class="wp-icon-btn${isPinned ? ' pinned' : ''}" onclick="wpTogglePinStop('${wpEsc(st.id)}', ${day.day}, ${tr.trip_nr})" title="${isPinned ? 'Vastgepind op deze rit' : 'Pin klant vast op deze rit'}">${wpIco('pin')}</button>
                <button type="button" class="wp-icon-btn" onclick="wpSendToPakbon('${wpEsc(st.id)}')" title="Open Pakbon/Picklijst voor deze klant">${wpIco('box')}</button>
              </div>
            </div>
          `;
        }).join('');

        const retBrk = breaksBySeq['ret'];
        const retBrkHtml = retBrk
          ? `<div class="wp-break-pill" style="margin-top:6px;">${wpIco('clock')} ${wpEsc(retBrk.start_hhmm)}–${wpEsc(retBrk.end_hhmm)} (${retBrk.duration_min}m EU-pauze vóór terugkeer)</div>`
          : '';

        const mapsBtn = (tr.maps_urls && tr.maps_urls.length)
          ? `<a href="${wpEsc(tr.maps_urls[0])}" target="_blank" rel="noopener" style="font-size:11.5px;font-weight:600;color:var(--accent-primary);text-decoration:none;white-space:nowrap;display:inline-flex;align-items:center;gap:4px;">${wpIco('map')} Maps ${wpIco('external')}</a>`
          : '';

        return `
          <div class="wp-trip-box${tr.is_reload ? ' is-reload' : ''}" ondragover="wpOnDragOver(event)" ondragleave="wpOnDragLeave(event)" ondrop="wpOnDrop(event, '${day.day}:${tr.trip_nr}')">
            <div class="wp-trip-head">
              <span style="display:inline-flex;align-items:center;gap:5px;">${wpIco(tr.is_reload ? 'refresh' : 'truck')} ${tr.is_reload ? `Rit 2 (Herl. ${wpEsc(tr.reload_start_hhmm)})` : 'Rit 1'} · ${load}/${cap}</span>
              ${mapsBtn}
            </div>
            <div class="wp-mini-bar">${miniSegs}</div>
            <div class="wp-trip-stats">
              ${wpEsc(tr.depart_hhmm)} → ${wpEsc(tr.return_hhmm)} · <strong>${tr.total_km} km</strong> · ${wpFmtMin(tr.drive_min)} rijden
            </div>
            ${stopsHtml}
            ${retBrkHtml}
          </div>
        `;
      }).join('');

      // Add empty Trip 2 dropzone if reload is allowed and day currently only has Trip 1
      if (allowReload && trips.length === 1) {
        tripsHtml += `
          <div class="wp-trip-box is-reload" style="border-style:dashed;text-align:center;color:var(--status-warning);font-size:11.5px;padding:10px;"
               ondragover="wpOnDragOver(event)" ondragleave="wpOnDragLeave(event)" ondrop="wpOnDrop(event, '${day.day}:2')">
            Sleep klant hierheen voor <strong>Rit 2 (Herladen)</strong>
          </div>
        `;
      }
    }

    const dayWarns = (day.warnings || []).map(w => {
      const cls = w.severity === 'error' ? 'wp-warn-box' : 'wp-info-box';
      return `<div class="${cls}">${wpIco(w.severity === 'error' ? 'alert' : 'info')} <span>${wpEsc(w.message)}</span></div>`;
    }).join('');

    return `
      <div class="wp-day-col">
        <div class="wp-day-head" style="background:${dColor};">
          <div class="wp-day-head-top">
            <h4>${wpEsc(dayTitle)}</h4>
            <span style="font-size:11.5px;font-weight:700;font-variant-numeric:tabular-nums;background:rgba(255,255,255,0.2);padding:2px 8px;border-radius:999px;">${day.total_load_units}/${cap * Math.max(1, trips.length)}</span>
          </div>
          <div class="wp-day-head-sub">${headSub}</div>
          ${driverSub}
          ${restSub}
        </div>
        <div class="wp-day-body">
          ${tripsHtml}
          ${dayWarns}
        </div>
      </div>
    `;
  }).join('');

  // Unassigned overflow box
  const unass = plan.unassigned || [];
  let unassHtml = '';
  if (unass.length) {
    unassHtml = `
      <div class="wp-unassigned-box">
        <h4 style="color:var(--status-danger);font-size:13.5px;margin:0 0 10px;display:flex;align-items:center;gap:6px;">${wpIco('alert')} Niet ingepland (${unass.length})</h4>
        <div style="display:flex;flex-wrap:wrap;gap:10px;">
          ${unass.map(u => {
            const optsHtml = `<option value="unassigned" selected>Kies dag om toch te plaatsen...</option>` +
              moveOpts.filter(o => o.val !== 'unassigned').map(o => `<option value="${o.val}">${o.lbl}</option>`).join('');
            return `
              <div class="wp-unassigned-card">
                <div style="font-weight:700;font-size:13px;color:var(--text-primary);">${wpEsc(u.name)} <span style="color:var(--status-danger);">(${u.load_units}/${cap})</span></div>
                <div style="font-size:11.5px;color:var(--text-secondary);margin:3px 0 8px;">${wpEsc(u.reason || '')}</div>
                <select class="wp-move-select" style="width:100%;" onchange="wpMoveStopTo('${wpEsc(u.id)}', this.value)">${optsHtml}</select>
              </div>
            `;
          }).join('')}
        </div>
      </div>
    `;
  }

  const bannerWeekLbl = plan.week_label || (plan.params && plan.params.week_label) || 'Ma–Vr';
  wrap.innerHTML = `
    <div class="wp-result-banner">
      <div class="wp-result-banner-top">
        <div>
          <h3 style="margin:0;font-size:16.5px;">${wpIco('calendar', 'ico-lg')} Optimale Weekplanning (${wpEsc(bannerWeekLbl)})</h3>
          <div style="font-size:12px;color:#9aa3b2;margin-top:3px;">Berekend via Google OR-Tools CVRPTW · ${wpEsc(plan.generated_at || '')} · Matrix: ${wpEsc(plan.matrix_source || 'OSRM')}</div>
        </div>
        <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;">
          ${euBadge}
          <button type="button" class="btn-primary btn-sm" onclick="wpExportPdf()">${wpIco('printer')} Exporteer PDF &amp; Ritbladen</button>
          <button type="button" class="btn-secondary btn-sm" style="background:rgba(255,255,255,0.1);color:#f3f4f6;border-color:rgba(255,255,255,0.2);" onclick="wpOpenFolder('output')">${wpIco('folder')} Output Map</button>
        </div>
      </div>
      <div class="wp-result-metrics">
        <div class="wp-rm"><div class="wp-rm-lbl">Rijdagen &amp; Ritten</div><div class="wp-rm-val">${sum.days_used || 0} dagen · ${sum.total_trips || 0} ritten (${sum.reload_trips || 0} herl.)</div></div>
        <div class="wp-rm"><div class="wp-rm-lbl">Geplande Klanten</div><div class="wp-rm-val">${sum.planned_stops || 0} stops · ${sum.avg_trip_fill_pct || 0}% benutting</div></div>
        <div class="wp-rm"><div class="wp-rm-lbl">Totale Afstand</div><div class="wp-rm-val">${sum.total_km || 0} km</div></div>
        <div class="wp-rm"><div class="wp-rm-lbl">Rijtijd / Diensttijd</div><div class="wp-rm-val">${wpEsc(sum.total_drive_label || '0m')} / ${wpEsc(sum.total_spread_label || '0m')}</div></div>
        <div class="wp-rm"><div class="wp-rm-lbl">EU Pauzes / Herladen</div><div class="wp-rm-val">${wpFmtMin(sum.total_break_min || 0)} / ${wpFmtMin(sum.total_reload_min || 0)}</div></div>
      </div>
      ${weekWarnsHtml}
    </div>

    <div class="wp-board">${daysHtml}</div>
    ${unassHtml}

    <div class="wp-map-card">
      <div class="wp-map-head">
        <div>
          <strong style="font-family:var(--font-display);font-size:14.5px;color:var(--text-primary);display:inline-flex;align-items:center;gap:6px;">${wpIco('map')} Interactieve Route-kaart (Ma–Vr)</strong>
          <span style="font-size:12px;color:var(--text-muted);margin-left:8px;">Volle lijn = Rit 1 · Stippellijn = Rit 2 (Herladen)</span>
        </div>
        <div class="wp-map-filters" id="wp-map-filters">
          <button type="button" class="wp-map-chip${WP_MAP_DAY_FILTER === 0 ? ' active' : ''}" onclick="wpSetMapFilter(0)">Alle dagen</button>
          ${(plan.days || []).filter(d => !d.is_empty).map(d => `
            <button type="button" class="wp-map-chip${WP_MAP_DAY_FILTER === d.day ? ' active' : ''}"
              style="${WP_MAP_DAY_FILTER === d.day ? 'background:' + d.color + ';border-color:' + d.color + ';color:#fff;' : ''}"
              onclick="wpSetMapFilter(${d.day})">${wpEsc(d.day_short)} (${d.total_km} km)</button>
          `).join('')}
        </div>
      </div>
      <div id="wp-map"></div>
    </div>
  `;

  setTimeout(() => renderWpLeafletMap(plan), 30);
}

function wpSetMapFilter(dayNum) {
  WP_MAP_DAY_FILTER = dayNum;
  renderWpResults();
}

function renderWpLeafletMap(plan) {
  const el = document.getElementById('wp-map');
  if (!el) return;
  if (typeof L === 'undefined') {
    el.innerHTML = `<div style="display:flex;align-items:center;justify-content:center;height:100%;color:#64748b;font-size:13px;padding:20px;text-align:center;">
      🗺️ Kaartweergave vereist een actieve internetverbinding (Leaflet/OpenStreetMap). Alle ritten, tijden en PDF-exports werken ook volledig offline.
    </div>`;
    return;
  }

  if (WP_MAP) {
    try { WP_MAP.remove(); } catch (e) {}
    WP_MAP = null;
  }
  const depot = plan.depot || WP_STATE.settings.depot;
  WP_MAP = L.map(el).setView([depot.lat || 51.0695, depot.lng || 5.0875], 9);
  L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', {
    attribution: '&copy; OpenStreetMap',
    maxZoom: 18,
  }).addTo(WP_MAP);

  const bounds = [];
  if (depot.lat && depot.lng) {
    bounds.push([depot.lat, depot.lng]);
    const depotIcon = L.divIcon({
      className: '',
      html: `<div style="background:#0f172a;color:#fff;border:2px solid #fff;border-radius:8px;padding:3px 7px;font-size:11px;font-weight:800;white-space:nowrap;box-shadow:0 2px 6px rgba(0,0,0,0.35);">🏭 DEPOT</div>`,
      iconSize: [70, 24],
      iconAnchor: [35, 12],
    });
    L.marker([depot.lat, depot.lng], { icon: depotIcon })
      .addTo(WP_MAP)
      .bindPopup(`<strong>${wpEsc(depot.name || 'Vandermaesen NV')}</strong><br>${wpEsc(depot.full_address || depot.address || '')}`);
  }

  for (const day of (plan.days || [])) {
    if (day.is_empty) continue;
    if (WP_MAP_DAY_FILTER !== 0 && day.day !== WP_MAP_DAY_FILTER) continue;
    const color = day.color || WP_DAY_COLORS[day.day] || '#1b5e20';

    for (const tr of (day.trips || [])) {
      const geom = tr.geometry || [];
      if (geom.length >= 2) {
        L.polyline(geom, {
          color,
          weight: tr.is_reload ? 3.5 : 4.5,
          opacity: 0.85,
          dashArray: tr.is_reload ? '8, 7' : null,
        }).addTo(WP_MAP);
        geom.forEach(pt => bounds.push(pt));
      }

      for (const st of (tr.stops || [])) {
        if (st.lat == null || st.lng == null) continue;
        bounds.push([st.lat, st.lng]);
        const icon = L.divIcon({
          className: '',
          html: `<div style="background:${color};color:#fff;border:2px solid #fff;border-radius:50%;width:24px;height:24px;display:flex;align-items:center;justify-content:center;font-size:11px;font-weight:800;box-shadow:0 2px 5px rgba(0,0,0,0.3);">${st.seq}</div>`,
          iconSize: [24, 24],
          iconAnchor: [12, 12],
        });
        L.marker([st.lat, st.lng], { icon })
          .addTo(WP_MAP)
          .bindPopup(
            `<strong>${wpEsc(day.day_short)} Rit ${tr.trip_nr} — #${st.seq} ${wpEsc(st.name)}</strong><br>` +
            `📍 ${wpEsc(st.address || '')}<br>` +
            `🚛 Lading: <strong>${st.load_units}/6</strong> · 🕒 ${wpEsc(st.arrival_hhmm)}–${wpEsc(st.departure_hhmm)}`
          );
      }
    }
  }

  if (bounds.length >= 2) {
    WP_MAP.fitBounds(bounds, { padding: [30, 30] });
  }
}

// =========================================================================
// PDF & JSON EXCHANGE EXPORTS
// =========================================================================

async function wpExportPdf() {
  try {
    const res = await fetch('/api/weekplan/export_pdf', { method: 'POST' });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'PDF genereren mislukt');
    window.open(data.url, '_blank');
    if (typeof showToast === 'function') showToast(`PDF aangemaakt (${data.pages} pagina's): ${data.filename}`);
  } catch (err) {
    if (typeof showToast === 'function') showToast('PDF mislukt: ' + err.message, true);
  }
}

async function wpExportJson() {
  try {
    const res = await fetch('/api/weekplan/export_json', { method: 'POST' });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'JSON export mislukt');
    window.open(data.url, '_blank');
    if (typeof showToast === 'function') showToast(`Uitwisselingsbestand opgeslagen: ${data.filename}`);
  } catch (err) {
    if (typeof showToast === 'function') showToast('Export mislukt: ' + err.message, true);
  }
}

async function wpImportResultJson(fileInput) {
  const f = fileInput && fileInput.files && fileInput.files[0];
  if (!f) return;
  try {
    const txt = await f.text();
    const res = await fetch('/api/weekplan/import_result_json', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: txt,
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'Import mislukt');
    WP_STATE = data.state;
    renderWeekplanView();
    if (typeof showToast === 'function') showToast('Weekplanning-resultaat succesvol ingeladen!');
  } catch (err) {
    if (typeof showToast === 'function') showToast('Import mislukt: ' + err.message, true);
  } finally {
    fileInput.value = '';
  }
}

// =========================================================================
// ADRESBOEK & DYNAMICS ADRES-IMPORT MODAL
// =========================================================================

function wpOpenAddressBookModal(prefillItem) {
  const modal = document.getElementById('wp-address-modal');
  if (!modal) return;
  modal.style.display = 'flex';
  wpResetAddressForm();
  if (prefillItem) {
    document.getElementById('wp-ab-id').value = prefillItem.address_entry_id || '';
    document.getElementById('wp-ab-klantnr').value = prefillItem.klantnr || '';
    document.getElementById('wp-ab-klantnaam').value = prefillItem.klantnaam || prefillItem.leveringsnaam || '';
    document.getElementById('wp-ab-lev').value = prefillItem.leveringsnaam || '';
    document.getElementById('wp-ab-street').value = prefillItem.street || '';
    document.getElementById('wp-ab-zip').value = prefillItem.zipcode || '';
    document.getElementById('wp-ab-city').value = prefillItem.city || '';
    document.getElementById('wp-ab-country').value = prefillItem.country || 'BE';
    document.getElementById('wp-ab-open').value = wpOptMinToTimeInput(prefillItem.delivery_open_min);
    document.getElementById('wp-ab-close').value = wpOptMinToTimeInput(prefillItem.delivery_close_min);
    document.getElementById('wp-ab-note').value = prefillItem.note || '';
    wpSetAbBlockedChecks(prefillItem.fixed_blocked_days || []);
    document.getElementById('wp-ab-street').focus();
  }
  renderWpAddressBookTable();
}

function wpOpenAddressEditForItem(itemId) {
  const item = (WP_STATE.items || []).find(i => i.id === itemId);
  wpOpenAddressBookModal(item || null);
}

function wpCloseAddressBookModal() {
  const modal = document.getElementById('wp-address-modal');
  if (modal) modal.style.display = 'none';
}

function wpResetAddressForm() {
  ['wp-ab-id', 'wp-ab-klantnr', 'wp-ab-klantnaam', 'wp-ab-lev', 'wp-ab-street', 'wp-ab-zip', 'wp-ab-city', 'wp-ab-open', 'wp-ab-close', 'wp-ab-note'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.value = '';
  });
  const c = document.getElementById('wp-ab-country');
  if (c) c.value = 'BE';
  wpSetAbBlockedChecks([]);
}

function wpSetAbBlockedChecks(days) {
  const set = new Set((days || []).map(Number));
  for (let d = 1; d <= 5; d++) {
    const cb = document.getElementById('wp-ab-blk-' + d);
    if (cb) cb.checked = set.has(d);
  }
}

function wpEditAddressBookEntry(entryId) {
  const entry = WP_ADDRESS_BOOK.find(e => e.id === entryId);
  if (!entry) return;
  document.getElementById('wp-ab-id').value = entry.id || '';
  document.getElementById('wp-ab-klantnr').value = entry.klantnr || '';
  document.getElementById('wp-ab-klantnaam').value = entry.klantnaam || '';
  document.getElementById('wp-ab-lev').value = entry.leveringsnaam || '';
  document.getElementById('wp-ab-street').value = entry.street || '';
  document.getElementById('wp-ab-zip').value = entry.zipcode || '';
  document.getElementById('wp-ab-city').value = entry.city || '';
  document.getElementById('wp-ab-country').value = entry.country || 'BE';
  document.getElementById('wp-ab-open').value = wpOptMinToTimeInput(entry.delivery_open_min);
  document.getElementById('wp-ab-close').value = wpOptMinToTimeInput(entry.delivery_close_min);
  document.getElementById('wp-ab-note').value = entry.note || '';
  wpSetAbBlockedChecks(entry.fixed_blocked_days || []);
}

async function wpSaveAddressEntry() {
  const fixed_blocked_days = [];
  for (let d = 1; d <= 5; d++) {
    const cb = document.getElementById('wp-ab-blk-' + d);
    if (cb && cb.checked) fixed_blocked_days.push(d);
  }
  const payload = {
    id: document.getElementById('wp-ab-id').value.trim(),
    klantnr: document.getElementById('wp-ab-klantnr').value.trim(),
    klantnaam: document.getElementById('wp-ab-klantnaam').value.trim(),
    leveringsnaam: document.getElementById('wp-ab-lev').value.trim(),
    street: document.getElementById('wp-ab-street').value.trim(),
    zipcode: document.getElementById('wp-ab-zip').value.trim(),
    city: document.getElementById('wp-ab-city').value.trim(),
    country: document.getElementById('wp-ab-country').value.trim() || 'BE',
    delivery_open_min: wpOptTimeInputToMin(document.getElementById('wp-ab-open').value),
    delivery_close_min: wpOptTimeInputToMin(document.getElementById('wp-ab-close').value),
    note: document.getElementById('wp-ab-note').value.trim(),
    fixed_blocked_days,
  };
  if (!payload.klantnaam && !payload.leveringsnaam) {
    alert('Vul minstens een Klantnaam of Dynamics Leveringsnaam in.');
    return;
  }
  if (!payload.street && !payload.city) {
    alert('Vul minstens straat of gemeente in.');
    return;
  }
  try {
    const res = await fetch('/api/weekplan/addresses/save', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'Opslaan mislukt');
    WP_ADDRESS_BOOK = data.address_book || [];
    WP_STATE = data.state || WP_STATE;
    wpResetAddressForm();
    renderWpAddressBookTable();
    renderWeekplanView();
    if (typeof showToast === 'function') showToast('Leveringsadres opgeslagen & gekoppeld!');
  } catch (err) {
    if (typeof showToast === 'function') showToast('Fout: ' + err.message, true);
  }
}

async function wpDeleteAddressEntry(entryId) {
  if (!confirm('Dit leveringsadres verwijderen uit het adresboek?')) return;
  const res = await fetch('/api/weekplan/addresses/delete', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ id: entryId }),
  });
  const data = await res.json();
  if (data.ok) {
    WP_ADDRESS_BOOK = data.address_book || [];
    WP_STATE = data.state || WP_STATE;
    renderWpAddressBookTable();
    renderWeekplanView();
  }
}

async function wpImportDynamicsAddresses(fileInput) {
  const f = fileInput && fileInput.files && fileInput.files[0];
  if (!f) return;
  try {
    const b64 = await new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onload = () => resolve(String(r.result || '').split(',')[1] || '');
      r.onerror = reject;
      r.readAsDataURL(f);
    });
    const res = await fetch('/api/weekplan/addresses/import', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ filename: f.name, data_b64: b64 }),
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'Import mislukt');
    WP_ADDRESS_BOOK = data.address_book || [];
    WP_STATE = data.state || WP_STATE;
    renderWpAddressBookTable();
    renderWeekplanView();
    if (typeof showToast === 'function') showToast(`Dynamics adreslijst geïmporteerd: ${data.imported} adressen toegevoegd/bijgewerkt!`);
  } catch (err) {
    if (typeof showToast === 'function') showToast('Import mislukt: ' + err.message, true);
  } finally {
    fileInput.value = '';
  }
}

function renderWpAddressBookTable() {
  const tbody = document.getElementById('wp-ab-tbody');
  if (!tbody) return;
  const q = (document.getElementById('wp-ab-search')?.value || '').trim().toLowerCase();
  const rows = WP_ADDRESS_BOOK.filter(e => {
    if (!q) return true;
    const hay = `${e.klantnr || ''} ${e.klantnaam || ''} ${e.leveringsnaam || ''} ${e.street || ''} ${e.zipcode || ''} ${e.city || ''}`.toLowerCase();
    return hay.includes(q);
  });
  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="6" style="text-align:center;color:var(--text-muted);padding:18px;">Nog geen leveringsadressen. Importeer een Dynamics-export (.xlsx/.csv) of voeg er hierboven één toe.</td></tr>`;
    return;
  }
  const pGlobal = (WP_STATE && WP_STATE.settings && WP_STATE.settings.params) || {};
  const defO = pGlobal.default_delivery_open_min != null ? Number(pGlobal.default_delivery_open_min) : null;
  const defC = pGlobal.default_delivery_close_min != null ? Number(pGlobal.default_delivery_close_min) : null;
  const defLbl = wpFormatTwLabel(defO, defC) || '-';

  tbody.innerHTML = rows.map(e => {
    const blk = (e.fixed_blocked_days || []).map(d => WP_DAY_SHORT[d]).join(', ') || '-';
    const hasCustom = e.delivery_open_min != null || e.delivery_close_min != null;
    const effO = e.delivery_open_min != null ? Number(e.delivery_open_min) : defO;
    const effC = e.delivery_close_min != null ? Number(e.delivery_close_min) : defC;
    const isEarly = hasCustom && effO != null && defO != null && effO < defO;
    const twCell = hasCustom
      ? `<span class="wp-tw-badge${isEarly ? ' early' : ' custom'}" style="cursor:default;">${isEarly ? '⚡ ' : ''}${wpEsc(wpFormatTwLabel(effO, effC))}</span>`
      : `<span style="font-size:11.5px;color:var(--text-muted);">Std (${wpEsc(defLbl)})</span>`;

    return `
      <tr>
        <td><strong>${wpEsc(e.klantnaam || '')}</strong><br><span style="font-size:11px;color:var(--text-muted);">${wpEsc(e.leveringsnaam || '')}${e.klantnr ? ' · ' + wpEsc(e.klantnr) : ''}</span></td>
        <td>${wpEsc([e.street, `${e.zipcode || ''} ${e.city || ''}`.trim()].filter(Boolean).join(', '))}</td>
        <td style="white-space:nowrap;">${twCell}</td>
        <td>${wpEsc(blk)}</td>
        <td style="font-size:11.5px;color:var(--text-secondary);">${wpEsc(e.note || '')}</td>
        <td style="white-space:nowrap;text-align:right;">
          <button type="button" class="btn-secondary btn-sm" onclick="wpEditAddressBookEntry('${wpEsc(e.id)}')" title="Bewerken">${wpIco('edit')}</button>
          <button type="button" class="btn-danger-soft btn-sm" onclick="wpDeleteAddressEntry('${wpEsc(e.id)}')" title="Verwijderen">${wpIco('trash')}</button>
        </td>
      </tr>
    `;
  }).join('');
}

// =========================================================================
// INSTELLINGEN MODAL (DEPOT, CHAUFFEURS, SLUITINGSDAGEN, EU 561/2006 & API)
// =========================================================================

function wpOpenSettingsModal(focusSection) {
  const modal = document.getElementById('wp-settings-modal');
  if (!modal || !WP_STATE) return;
  const st = WP_STATE.settings;
  const dep = st.depot || {};
  const p = st.params || {};

  document.getElementById('wp-set-api-url').value = st.api_url || 'http://127.0.0.1:8104';
  document.getElementById('wp-set-api-key').value = '';
  document.getElementById('wp-set-api-key').placeholder = st.api_key_masked ? `Ingesteld (${st.api_key_masked}) — laat leeg om te behouden` : 'Optioneel (enkel voor gehoste route-optimizer)';
  document.getElementById('wp-set-depot-name').value = dep.name || 'Vandermaesen NV';
  document.getElementById('wp-set-depot-street').value = dep.address || 'Hulsterweg 19';
  document.getElementById('wp-set-depot-zip').value = dep.zipcode || '3980';
  document.getElementById('wp-set-depot-city').value = dep.city || 'Tessenderlo-Ham';

  document.getElementById('wp-set-earliest').value = wpMinToTimeInput(p.earliest_depart_min);
  document.getElementById('wp-set-preferred').value = wpMinToTimeInput(p.preferred_depart_min);
  document.getElementById('wp-set-latest-dep').value = wpMinToTimeInput(p.latest_depart_min);
  document.getElementById('wp-set-latest-ret').value = wpMinToTimeInput(p.latest_return_min);
  document.getElementById('wp-set-def-open').value = wpOptMinToTimeInput(p.default_delivery_open_min);
  document.getElementById('wp-set-def-close').value = wpOptMinToTimeInput(p.default_delivery_close_min);

  document.getElementById('wp-set-allow-reload').checked = !!p.allow_reload;
  document.getElementById('wp-set-reload-min').value = p.reload_minutes != null ? p.reload_minutes : 45;
  document.getElementById('wp-set-base-unload').value = p.base_unload_min != null ? p.base_unload_min : 30;
  document.getElementById('wp-set-unit-unload').value = p.per_unit_unload_min != null ? p.per_unit_unload_min : 0;

  document.getElementById('wp-set-ext-10h').checked = !!p.allow_extended_drive_10h;
  document.getElementById('wp-set-red-9h').checked = !!p.allow_reduced_rest_9h;
  document.getElementById('wp-set-break-dur').value = p.break_duration_min != null ? p.break_duration_min : 45;

  WP_EDIT_DRIVERS = JSON.parse(JSON.stringify(st.drivers || []));
  WP_EDIT_CLOSURES = JSON.parse(JSON.stringify(st.company_closures || []));
  WP_EXPANDED_DRIVER_RULES = new Set();
  renderWpSettingsDrivers();
  renderWpSettingsClosures();

  modal.style.display = 'flex';
  if (focusSection === 'drivers') {
    setTimeout(() => {
      const el = document.getElementById('wp-set-drivers-list');
      if (el) el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }, 60);
  }
}

function wpCloseSettingsModal() {
  const modal = document.getElementById('wp-settings-modal');
  if (modal) modal.style.display = 'none';
}

function renderWpSettingsDrivers() {
  const container = document.getElementById('wp-set-drivers-list');
  if (!container) return;
  if (!WP_EDIT_DRIVERS.length) {
    WP_EDIT_DRIVERS = [{ id: 'DRV_STANDAARD', name: 'Vaste chauffeur', phone: '', is_default: true, earliest_depart_min: null, preferred_depart_min: null, latest_return_min: null, weekly_rules: {} }];
  }
  container.innerHTML = WP_EDIT_DRIVERS.map((drv, idx) => {
    const isExp = WP_EXPANDED_DRIVER_RULES.has(idx);
    const rules = drv.weekly_rules || {};
    const ruleCount = Object.keys(rules).length;

    let rulesHtml = '';
    if (isExp) {
      let rows = '';
      for (let d = 1; d <= 5; d++) {
        const r = rules[String(d)] || {};
        const st = r.status || 'active';
        rows += `
          <div class="wp-drv-rule-row">
            <strong>${WP_DAY_SHORT[d]}</strong>
            <select onchange="wpDrvRuleChange(${idx}, ${d}, 'status', this.value)">
              <option value="active"${st === 'active' ? ' selected' : ''}>Rijden</option>
              <option value="off"${st === 'off' ? ' selected' : ''}>Vrij (niet rijden)</option>
            </select>
            <input type="time" value="${wpOptMinToTimeInput(r.earliest_depart_min)}" title="Afwijkend vroegst vertrek op ${WP_DAY_NAMES[d]}" onchange="wpDrvRuleChange(${idx}, ${d}, 'earliest_depart_min', wpOptTimeInputToMin(this.value))"${st !== 'active' ? ' disabled' : ''}>
            <input type="time" value="${wpOptMinToTimeInput(r.latest_return_min)}" title="Afwijkend uiterlijk terug op ${WP_DAY_NAMES[d]}" onchange="wpDrvRuleChange(${idx}, ${d}, 'latest_return_min', wpOptTimeInputToMin(this.value))"${st !== 'active' ? ' disabled' : ''}>
            <input type="text" value="${wpEsc(r.note || '')}" placeholder="Vaste notitie (optioneel)" oninput="wpDrvRuleChange(${idx}, ${d}, 'note', this.value)">
          </div>
        `;
      }
      rulesHtml = `
        <div class="wp-drv-rules">
          <div class="wp-drv-rule-row" style="font-size:11px;color:var(--text-muted);font-weight:600;">
            <span>Dag</span><span>Status</span><span>Vertrek vanaf</span><span>Uiterlijk terug</span><span>Notitie</span>
          </div>
          ${rows}
        </div>
      `;
    }

    return `
      <div class="wp-drv-card">
        <div class="wp-drv-top">
          <div class="form-group" style="margin:0;">
            <label>Naam chauffeur</label>
            <input type="text" value="${wpEsc(drv.name || '')}" placeholder="bv. Jan Peeters" oninput="WP_EDIT_DRIVERS[${idx}].name = this.value">
          </div>
          <div class="form-group" style="margin:0;">
            <label>GSM / Tel (ritblad)</label>
            <input type="text" value="${wpEsc(drv.phone || '')}" placeholder="optioneel" oninput="WP_EDIT_DRIVERS[${idx}].phone = this.value">
          </div>
          <div class="form-group" style="margin:0;">
            <label>Vroegst</label>
            <input type="time" value="${wpOptMinToTimeInput(drv.earliest_depart_min)}" title="Eigen vroegste vertrektijd (leeg = globaal)" onchange="WP_EDIT_DRIVERS[${idx}].earliest_depart_min = wpOptTimeInputToMin(this.value)">
          </div>
          <div class="form-group" style="margin:0;">
            <label>Voorkeur</label>
            <input type="time" value="${wpOptMinToTimeInput(drv.preferred_depart_min)}" title="Eigen voorkeurstart (leeg = globaal)" onchange="WP_EDIT_DRIVERS[${idx}].preferred_depart_min = wpOptTimeInputToMin(this.value)">
          </div>
          <div class="form-group" style="margin:0;">
            <label>Terug max</label>
            <input type="time" value="${wpOptMinToTimeInput(drv.latest_return_min)}" title="Eigen uiterlijke terugkomst (leeg = globaal)" onchange="WP_EDIT_DRIVERS[${idx}].latest_return_min = wpOptTimeInputToMin(this.value)">
          </div>
          <div style="display:flex;gap:5px;align-items:center;height:36px;">
            <label style="display:inline-flex;align-items:center;gap:4px;font-size:11.5px;cursor:pointer;white-space:nowrap;" title="Standaard chauffeur">
              <input type="radio" name="wp-def-drv"${drv.is_default ? ' checked' : ''} onchange="wpSettingsSetDefaultDriver(${idx})"> Std
            </label>
            <button type="button" class="btn-secondary btn-sm" onclick="wpSettingsToggleDriverRules(${idx})" title="Vaste wekelijkse voorkeuren (Ma–Vr)">
              ${isExp ? '▲' : '▼'} Regels${ruleCount ? ' (' + ruleCount + ')' : ''}
            </button>
            ${WP_EDIT_DRIVERS.length > 1 ? `<button type="button" class="btn-danger-soft btn-sm" onclick="wpSettingsRemoveDriver(${idx})" title="Verwijder chauffeur">${wpIco('trash')}</button>` : ''}
          </div>
        </div>
        ${rulesHtml}
      </div>
    `;
  }).join('');
}

function wpSettingsAddDriver() {
  WP_EDIT_DRIVERS.push({
    id: 'DRV_' + Date.now().toString(36).toUpperCase(),
    name: '',
    phone: '',
    is_default: false,
    earliest_depart_min: null,
    preferred_depart_min: null,
    latest_return_min: null,
    weekly_rules: {},
  });
  renderWpSettingsDrivers();
}

function wpSettingsRemoveDriver(idx) {
  if (WP_EDIT_DRIVERS.length <= 1) return;
  WP_EDIT_DRIVERS.splice(idx, 1);
  if (!WP_EDIT_DRIVERS.some(d => d.is_default)) WP_EDIT_DRIVERS[0].is_default = true;
  WP_EXPANDED_DRIVER_RULES.clear();
  renderWpSettingsDrivers();
}

function wpSettingsSetDefaultDriver(idx) {
  WP_EDIT_DRIVERS.forEach((d, i) => { d.is_default = (i === idx); });
}

function wpSettingsToggleDriverRules(idx) {
  if (WP_EXPANDED_DRIVER_RULES.has(idx)) WP_EXPANDED_DRIVER_RULES.delete(idx);
  else WP_EXPANDED_DRIVER_RULES.add(idx);
  renderWpSettingsDrivers();
}

function wpDrvRuleChange(drvIdx, dayNum, field, val) {
  const drv = WP_EDIT_DRIVERS[drvIdx];
  if (!drv) return;
  if (!drv.weekly_rules) drv.weekly_rules = {};
  const k = String(dayNum);
  const cur = drv.weekly_rules[k] || { status: 'active' };
  cur[field] = val;
  if (
    (cur.status || 'active') === 'active'
    && cur.earliest_depart_min == null
    && cur.latest_return_min == null
    && !cur.note
  ) {
    delete drv.weekly_rules[k];
  } else {
    drv.weekly_rules[k] = cur;
  }
  if (field === 'status') renderWpSettingsDrivers();
}

function renderWpSettingsClosures() {
  const el = document.getElementById('wp-set-closures-list');
  if (!el) return;
  if (!WP_EDIT_CLOSURES.length) {
    el.innerHTML = `<div style="font-size:12px;color:var(--text-muted);">Nog geen extra brugdagen of bouwverlof ingesteld (Belgische wettelijke feestdagen worden al automatisch toegepast).</div>`;
    return;
  }
  el.innerHTML = WP_EDIT_CLOSURES.map((cl, idx) => {
    const span = cl.end_date && cl.end_date !== cl.start_date ? `${cl.start_date} t/m ${cl.end_date}` : cl.start_date;
    return `
      <div class="wp-closure-chip">
        <span><strong>${wpEsc(span)}</strong> — ${wpEsc(cl.label || 'Sluitingsdag')}</span>
        <button type="button" class="btn-danger-soft btn-sm" onclick="wpSettingsRemoveClosure(${idx})" title="Verwijder">${wpIco('trash')}</button>
      </div>
    `;
  }).join('');
}

function wpSettingsAddClosure() {
  const s = document.getElementById('wp-set-cl-start').value;
  const e = document.getElementById('wp-set-cl-end').value || s;
  const lbl = document.getElementById('wp-set-cl-label').value.trim() || 'Bedrijfssluiting';
  if (!s) {
    alert('Kies minstens een startdatum.');
    return;
  }
  WP_EDIT_CLOSURES.push({
    id: 'CL_' + Date.now().toString(36).toUpperCase(),
    start_date: s,
    end_date: e >= s ? e : s,
    label: lbl,
  });
  WP_EDIT_CLOSURES.sort((a, b) => a.start_date.localeCompare(b.start_date));
  document.getElementById('wp-set-cl-start').value = '';
  document.getElementById('wp-set-cl-end').value = '';
  document.getElementById('wp-set-cl-label').value = '';
  renderWpSettingsClosures();
}

function wpSettingsRemoveClosure(idx) {
  WP_EDIT_CLOSURES.splice(idx, 1);
  renderWpSettingsClosures();
}

async function wpSaveSettings() {
  const validDrivers = WP_EDIT_DRIVERS.filter(d => String(d.name || '').trim().length > 0);
  if (!validDrivers.length) {
    alert('Vul minstens één chauffeursnaam in.');
    return;
  }
  const payload = {
    api_url: document.getElementById('wp-set-api-url').value.trim(),
    api_key: document.getElementById('wp-set-api-key').value.trim(),
    depot: {
      name: document.getElementById('wp-set-depot-name').value.trim() || 'Vandermaesen NV',
      address: document.getElementById('wp-set-depot-street').value.trim(),
      zipcode: document.getElementById('wp-set-depot-zip').value.trim(),
      city: document.getElementById('wp-set-depot-city').value.trim(),
      country: 'BE',
    },
    drivers: validDrivers,
    company_closures: WP_EDIT_CLOSURES,
    params: {
      earliest_depart_min: wpTimeInputToMin(document.getElementById('wp-set-earliest').value, 240),
      preferred_depart_min: wpTimeInputToMin(document.getElementById('wp-set-preferred').value, 360),
      latest_depart_min: wpTimeInputToMin(document.getElementById('wp-set-latest-dep').value, 540),
      latest_return_min: wpTimeInputToMin(document.getElementById('wp-set-latest-ret').value, 1140),
      default_delivery_open_min: wpOptTimeInputToMin(document.getElementById('wp-set-def-open').value),
      default_delivery_close_min: wpOptTimeInputToMin(document.getElementById('wp-set-def-close').value),
      allow_reload: document.getElementById('wp-set-allow-reload').checked,
      reload_minutes: Number(document.getElementById('wp-set-reload-min').value || 45),
      base_unload_min: Number(document.getElementById('wp-set-base-unload').value || 30),
      per_unit_unload_min: Number(document.getElementById('wp-set-unit-unload').value || 0),
      allow_extended_drive_10h: document.getElementById('wp-set-ext-10h').checked,
      allow_reduced_rest_9h: document.getElementById('wp-set-red-9h').checked,
      break_duration_min: Number(document.getElementById('wp-set-break-dur').value || 45),
    },
  };
  try {
    const res = await fetch('/api/weekplan/settings', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'Instellingen opslaan mislukt');
    WP_STATE = data.state;
    WP_HEALTH = data.health;
    wpCloseSettingsModal();
    renderWeekplanView();
    if (typeof showToast === 'function') showToast('Rit-, chauffeurs-, sluitings- & EU-instellingen opgeslagen!');
  } catch (err) {
    if (typeof showToast === 'function') showToast('Fout: ' + err.message, true);
  }
}

// Drag-and-drop onto empty dropzone
document.addEventListener('DOMContentLoaded', () => {
  const dz = document.getElementById('wp-empty-drop');
  if (!dz) return;
  dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('dragover'); });
  dz.addEventListener('dragleave', () => dz.classList.remove('dragover'));
  dz.addEventListener('drop', e => {
    e.preventDefault();
    dz.classList.remove('dragover');
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
      wpUploadBackorders(e.dataTransfer.files);
    }
  });
});

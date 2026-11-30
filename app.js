/* ============================================================================
   app.js — JARO NHS Science Department · Project STARS
   Resource Inventory, Risk Monitoring, Utilization & Requisition Tool

   ────────────────────────────────────────────────────────────────────────────
   WHAT THIS FILE DOES (in order of the sections below)
     1. CONFIG       — the only place you ever need to edit (Supabase keys)
     2. Icons        — small built-in icons (no icon library needed)
     3. Small helpers
     4. Dropdown choices + table cell behaviour
     5. Table definitions (which columns exist in each table)
     6. Saving to the database (autosave)
     7. Adding / deleting rows
     8. The KPI dashboard (assets, risks, EUR)
     9. Loading data, staff login / logout

   Word & Excel exports live in export.js (kept separate because they are the
   key feature of this tool).

   HOW THE PAGE WORKS IN ONE SENTENCE
     A teacher signs in (Supabase account), types into the tables, every change
     saves itself to the database, and the Export buttons turn the data into
     real Word (.docx) and Excel (.xlsx) files matching the DepEd forms.
   ============================================================================ */


/* ============================================================================
   1. CONFIG — the only part you normally need to edit
   ----------------------------------------------------------------------------
   Get the two values from Supabase (Project Settings -> API):
     SUPABASE_URL      = your project URL   (https://xxxx.supabase.co)
     SUPABASE_ANON_KEY = the "anon / publishable" key

   These two values are MEANT to be public. The "anon" key can only do what
   the security rules in supabase_setup.sql allow, and those rules let nobody
   in except signed-in staff. NEVER paste the "service_role" (secret) key here.
   ============================================================================ */
const APP_CONFIG = {
    SUPABASE_URL: 'https://vdgrbbddkczgdcrtdqeh.supabase.co',
    SUPABASE_ANON_KEY: 'sb_publishable_nuZsubKC1Nwpyvgks_xWHQ_DA6vLmdp'
};

/* True only when real Supabase values are present (used at startup). */
const CONFIGURED = /^https:\/\//i.test(APP_CONFIG.SUPABASE_URL || '')
    && !/YOUR/i.test(APP_CONFIG.SUPABASE_URL)
    && !/YOUR/i.test(APP_CONFIG.SUPABASE_ANON_KEY);


/* ============================================================================
   2. ICONS — small built-in icons
   ----------------------------------------------------------------------------
   Each icon is a few lines of SVG drawn inline, so the site needs no icon
   library. `<i data-icon="plus"></i>` becomes the SVG when injectIcons() runs.
   ============================================================================ */
const ICONS = {
    'microscope':
        '<path d="M6 18h8"/><path d="M3 22h18"/><path d="M14 22a7 7 0 1 0 0-14h-1"/>' +
        '<path d="M9 14h2"/><path d="M9 12a2 2 0 0 1-2-2V6h6v4a2 2 0 0 1-2 2Z"/>' +
        '<path d="M12 6V3a1 1 0 0 0-1-1H9a1 1 0 0 0-1 1v3"/>',
    'shield-check':
        '<path d="M20 13c0 5-3.5 7.5-7.66 8.95a1 1 0 0 1-.67-.01C7.5 20.5 4 18 4 13V6a1 1 0 0 1 1-1c2 0 4.5-1.2 6.24-2.72a1.17 1.17 0 0 1 1.52 0C14.51 3.81 17 5 19 5a1 1 0 0 1 1 1z"/>' +
        '<path d="m9 12 2 2 4-4"/>',
    'package':
        '<path d="m7.5 4.27 9 5.15"/>' +
        '<path d="M21 8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16Z"/>' +
        '<path d="m3.3 7 8.7 5 8.7-5"/><path d="M12 22V12"/>',
    'check-circle': '<path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><path d="m9 11 3 3L22 4"/>',
    'wrench':
        '<path d="M14.7 6.3a1 1 0 0 0 0 1.4l1.6 1.6a1 1 0 0 0 1.4 0l3.77-3.77a6 6 0 0 1-7.94 7.94l-6.91 6.91a2.12 2.12 0 0 1-3-3l6.91-6.91a6 6 0 0 1 7.94-7.94l-3.76 3.76z"/>',
    'shield-alert':
        '<path d="M20 13c0 5-3.5 7.5-7.66 8.95a1 1 0 0 1-.67-.01C7.5 20.5 4 18 4 13V6a1 1 0 0 1 1-1c2 0 4.5-1.2 6.24-2.72a1.17 1.17 0 0 1 1.52 0C14.51 3.81 17 5 19 5a1 1 0 0 1 1 1z"/>' +
        '<path d="M12 8v4"/><path d="M12 16h.01"/>',
    'layout-dashboard':
        '<rect width="7" height="9" x="3" y="3" rx="1"/><rect width="7" height="5" x="14" y="3" rx="1"/>' +
        '<rect width="7" height="9" x="14" y="12" rx="1"/><rect width="7" height="5" x="3" y="16" rx="1"/>',
    'boxes':
        '<path d="M2.97 12.92A2 2 0 0 0 2 14.63v3.24a2 2 0 0 0 .97 1.71l3 1.8a2 2 0 0 0 2.06 0L12 19v-5.5l-5-3-4.03 2.42Z"/>' +
        '<path d="m7 16.5-4.74-2.85"/><path d="m7 16.5 5-3"/><path d="M7 16.5v5.17"/>' +
        '<path d="M12 13.5V19l3.97 2.38a2 2 0 0 0 2.06 0l3-1.8a2 2 0 0 0 .97-1.71v-3.24a2 2 0 0 0-.97-1.71L17 10.5l-5 3Z"/>' +
        '<path d="m17 16.5-5-3"/><path d="m17 16.5 4.74-2.85"/><path d="M17 16.5v5.17"/>' +
        '<path d="M7.97 4.42A2 2 0 0 0 7 6.13v4.37l5 3 5-3V6.13a2 2 0 0 0-.97-1.71l-3-1.8a2 2 0 0 0-2.06 0l-3 1.8Z"/>' +
        '<path d="M12 8 7.26 5.15"/><path d="m12 8 4.74-2.85"/><path d="M12 13.5V8"/>',
    'alert-triangle':
        '<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3Z"/>' +
        '<path d="M12 9v4"/><path d="M12 17h.01"/>',
    'activity':
        '<path d="M22 12h-2.48a2 2 0 0 0-1.93 1.46l-2.35 8.36a.25.25 0 0 1-.48 0L9.24 2.18a.25.25 0 0 0-.48 0l-2.35 8.36A2 2 0 0 1 4.49 12H2"/>',
    'clipboard-list':
        '<rect width="8" height="4" x="8" y="2" rx="1" ry="1"/>' +
        '<path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/>' +
        '<path d="M12 11h4"/><path d="M12 16h4"/><path d="M8 11h.01"/><path d="M8 16h.01"/>',
    'sliders-horizontal':
        '<line x1="21" x2="14" y1="4" y2="4"/><line x1="10" x2="3" y1="4" y2="4"/>' +
        '<line x1="21" x2="12" y1="12" y2="12"/><line x1="8" x2="3" y1="12" y2="12"/>' +
        '<line x1="21" x2="16" y1="20" y2="20"/><line x1="12" x2="3" y1="20" y2="20"/>' +
        '<line x1="14" x2="14" y1="2" y2="6"/><line x1="8" x2="8" y1="10" y2="14"/>' +
        '<line x1="16" x2="16" y1="18" y2="22"/>',
    'plus': '<path d="M5 12h14"/><path d="M12 5v14"/>',
    'download': '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" x2="12" y1="15" y2="3"/>',
    'file-text':
        '<path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/>' +
        '<path d="M14 2v4a2 2 0 0 0 2 2h4"/>' +
        '<path d="M10 9H8"/><path d="M16 13H8"/><path d="M16 17H8"/>',
    'trash-2':
        '<path d="M3 6h18"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6"/>' +
        '<path d="M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/>' +
        '<line x1="10" x2="10" y1="11" y2="17"/><line x1="14" x2="14" y1="11" y2="17"/>'
};

/* Replaces every <i data-icon="..."> inside `scope` with the real SVG.
   Used once at startup, then again every time rows are added/loaded. */
function injectIcons(scope) {
    const root = scope || document;
    root.querySelectorAll('i[data-icon]').forEach(el => {
        const svg = ICONS[el.getAttribute('data-icon')];
        if (!svg) return;
        el.outerHTML = '<svg class="' + el.className + '" viewBox="0 0 24 24" fill="none" ' +
            'stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">' +
            svg + '</svg>';
    });
}


/* ============================================================================
   3. SMALL HELPERS — used everywhere
   ============================================================================ */

/* Shortcut for document.getElementById */
const $ = id => document.getElementById(id);

/* Show/hide an element. `display` is the CSS display value to use when shown. */
function show(el, on, display) { if (el) el.style.display = on ? (display || '') : 'none'; }

/* Today's date as YYYY-MM-DD (in the user's own time zone) */
function todayISO() {
    const n = new Date();
    return n.getFullYear() + '-' + String(n.getMonth() + 1).padStart(2, '0') + '-' + String(n.getDate()).padStart(2, '0');
}

/* The visible text of a table cell. For dropdowns and date pickers this
   returns the CHOSEN value (plain textContent would list every option). */
function cellText(el) {
    if (!el) return '';
    const field = el.querySelector('select, input');
    return (field ? field.value : el.textContent).replace(/\s+/g, ' ').trim();
}

/* Reads the text inside a cell without the browser's whitespace quirks. */
function textOf(td) {
    return String(td.innerText != null ? td.innerText : td.textContent)
        .replace(/\u00a0/g, ' ').replace(/\r/g, '').trim();
}

/* A loose number parser: "2,500.50" -> 2500.5, junk -> 0 */
function numOf(v) {
    const t = String(v == null ? '' : v).replace(/[^0-9.\-]/g, '');
    const n = parseFloat(t);
    return Number.isFinite(n) ? n : 0;
}

/* 1234.5 -> "1,234.50" */
function fmtMoney(n) {
    return Number(n || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

/* 12 -> "12", 12.5 -> "12.5" (quantities don't need trailing zeroes) */
function fmtQty(n) {
    n = Number(n || 0);
    return Number.isInteger(n) ? String(n) : String(+n.toFixed(2));
}

/* A utilization percentage: 66.666 -> "66.7%" */
function fmtPct(p) {
    return (Math.round(p * 10) / 10) + '%';
}

/* Formats a property number into the official DepEd mask 0000-00-00-0000-00.
   Only the digits matter: "20240101234" -> "2024-01-01-0000-00".
   Blank stays blank. */
function formatPropertyNo(raw) {
    const t = String(raw || '').replace(/\D/g, '');
    if (!t) return '';
    const digits = t.slice(0, 14).padStart(14, '0');
    return digits.slice(0, 4) + '-' + digits.slice(4, 6) + '-' + digits.slice(6, 8) +
        '-' + digits.slice(8, 12) + '-' + digits.slice(12, 14);
}

/* Turns a database error into a sentence a teacher can understand. */
function friendly(err) {
    const m = (err && (err.message || err.error_description)) || String(err || 'Unknown error');
    if (/failed to fetch|networkerror|load failed|network request failed/i.test(m))
        return "Can't reach the database. Check your internet connection, then click Retry.";
    if (/duplicate key/i.test(m))
        return 'That property number is already used by another item.';
    if (/row-level security|permission denied/i.test(m))
        return "Your account isn't allowed to change data. Ask the administrator to add your e-mail to the staff list.";
    if (/violates check constraint/i.test(m))
        return 'One of the values is not allowed (for example a negative number, or a required field left empty).';
    if (/jwt expired|invalid jwt|not authenticated/i.test(m))
        return 'Your session expired. Please sign in again.';
    return m;
}


/* ============================================================================
   4. DROPDOWN CHOICES + TABLE CELL BEHAVIOUR
   ----------------------------------------------------------------------------
   FIELD_OPTIONS = what people can pick in the dropdown cells.
   TONES         = the colour badge each choice gets.
   To change the choices, edit FIELD_OPTIONS (and add a colour in TONES).
   ============================================================================ */
const FIELD_OPTIONS = {
    condition:  ['Serviceable', 'Needs Repair', 'Unserviceable / Expired', 'Condemned'],
    status:     ['Compliant', 'Partial', 'Non-Compliant'],
    severity:   ['Low', 'Medium', 'High'],
    category:   ['Machinery', 'Apparatus', 'Science Equipment', 'Glassware', 'Learning Materials', 'Chemicals & Reagents'],
    unit:       ['piece', 'set', 'unit', 'box', 'bottle', 'pack', 'mL', 'L', 'g', 'kg', 'meter'],
    riskclass:  ['', 'Very Low Risk', 'Low Risk', 'Moderate Risk', 'High Risk', 'Very High Risk'],
    issuance:   ['Borrowed', 'Reserved', 'Returned'],
    returncond: ['Intact / Good', 'Damaged', 'Lost']
};

const TONES = {
    'Serviceable': 'green', 'Needs Repair': 'amber', 'Unserviceable / Expired': 'red', 'Condemned': 'yellow',
    'Compliant': 'green', 'Partial': 'amber', 'Non-Compliant': 'red',
    'Low': 'green', 'Medium': 'amber', 'High': 'red',
    'Very Low Risk': 'green', 'Low Risk': 'emerald', 'Moderate Risk': 'amber',
    'High Risk': 'orange', 'Very High Risk': 'red'
};

/* Paints a dropdown with the colour that matches its chosen value. */
function applyTone(sel) {
    sel.className = 'cell-select tone-' + (TONES[sel.value] || 'slate');
}

/* Builds a coloured dropdown for one of the FIELD_OPTIONS lists. */
function buildSelect(type, value) {
    const sel = document.createElement('select');
    const options = FIELD_OPTIONS[type].slice();
    if (value && !options.includes(value)) options.push(value);   // keep a value not in the list
    options.forEach(o => {
        const opt = document.createElement('option');
        opt.value = o;
        opt.textContent = o === '' ? '(not classified)' : o;     // blank = no classification yet
        sel.appendChild(opt);
    });
    sel.value = value || options[0];
    applyTone(sel);
    return sel;
}

/* Total Value = Qty per Physical Count x Unit Value (recalculated live). */
function recalcTotal(tr) {
    const total = tr.querySelector('[data-type="total"]');
    if (!total) return;
    const value = numOf(cellText(tr.cells[8])) * numOf(cellText(tr.cells[6]));   // cells 8 & 6 = physical count / unit value
    total.textContent = Number.isFinite(value)
        ? value.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
        : '';
}

/* The 5-band EUR interpretation (matches the legend in index.html). */
function eurVerdict(pct) {
    if (pct >= 81) return 'Very High Utilization';
    if (pct >= 61) return 'High Utilization';
    if (pct >= 41) return 'Moderate Utilization';
    if (pct >= 21) return 'Low Utilization';
    return 'Very Low Utilization';
}

/* EUR% = items utilized / total available x 100, plus the interpretation.
   Written into the row's two calculated cells (not saved — always live). */
function recalcEUR(tr) {
    const avail = numOf(cellText(tr.cells[1]));
    const used = numOf(cellText(tr.cells[2]));
    const eur = tr.querySelector('[data-type="eur"]');
    const interp = tr.querySelector('[data-type="eurint"]');
    if (!eur) return;
    if (avail > 0) {
        const pct = (used / avail) * 100;
        eur.textContent = fmtPct(pct);
        interp.textContent = eurVerdict(pct);
        interp.className = 'text-xs font-semibold ' + EUR_TEXT[eurVerdict(pct)];
    } else {
        eur.textContent = '';
        interp.textContent = '';
        interp.className = 'text-xs';
    }
}

/* Turns a freshly-built row into the interactive version: dropdowns become
   real <select>s, date cells become date pickers, other cells become
   click-to-type (contenteditable). Runs once per row. */
function initRow(tr) {
    const SELECT_TYPES = { condition: 'condition', status: 'status', severity: 'severity',
        category: 'category', unit: 'unit', riskclass: 'riskclass',
        issuance: 'issuance', returncond: 'returncond' };
    [...tr.cells].forEach(td => {
        if (td.dataset.ready) return;
        td.dataset.ready = '1';
        const type = td.dataset.type;
        if (SELECT_TYPES[type]) {
            td.replaceChildren(buildSelect(SELECT_TYPES[type], td.textContent.trim()));
        } else if (type === 'date') {
            const input = document.createElement('input');
            input.type = 'date';
            input.value = td.textContent.trim();
            input.className = 'cell-date';
            td.replaceChildren(input);
        } else if (type !== 'total' && type !== 'eur' && type !== 'eurint' && type !== 'no' && !td.querySelector('button')) {
            td.setAttribute('contenteditable', 'true');      // plain typing cell
        }
    });
    recalcTotal(tr);
    recalcEUR(tr);
    updateRiskClassCell(tr);
}

/* Facility Risk Classification only applies to Chemicals & Reagents.
   For every other category the dropdown is greyed out and emptied. */
function updateRiskClassCell(tr) {
    const catTd = tr.querySelector('[data-col="category"]');
    const rcTd = tr.querySelector('[data-col="facility_risk_classification"]');
    if (!catTd || !rcTd) return;
    const sel = rcTd.querySelector('select');
    if (!sel) return;
    const isChem = cellText(catTd) === 'Chemicals & Reagents';
    sel.disabled = !isChem;
    if (!isChem && sel.value) sel.value = '';
    rcTd.classList.toggle('dimmed-cell', !isChem);
    rcTd.title = isChem ? '' : 'Only for Chemicals & Reagents';
}


/* ============================================================================
   5. TABLE DEFINITIONS — the shape of every table on the page
   ----------------------------------------------------------------------------
   Each entry describes:
     table     = database table name (see supabase_setup.sql)
     tbody     = the <tbody> on the page
     required  = the column that must be filled before a new row is saved
     emptyId   = the "no rows yet" message element
     cols      = database column -> kind of cell
                 ('text' = typing cell, 'select' = dropdown, 'date' = date
                  picker, 'qty'/'money' = number cell, 'propno' = property
                  number with mask; total/eur/eurint are calculated)
     label     = nicer name for error messages
     row       = the HTML skeleton of one row (same order as the <thead>)
   ============================================================================ */
const DELETE_CELL = '<td class="text-center">' +
    '<button class="text-red-600 hover:text-red-800" onclick="deleteRow(this)" title="Delete this row">' +
    '<svg class="w-4 h-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">' +
    ICONS['trash-2'] + '</svg></button></td>';

const CONFIGS = {
    /* --- Resource & Property Tracker (Form 1) -------------------------------
       Cell order: 0 article · 1 description · 2 category · 3 old_property_no
       4 new_property_no · 5 unit · 6 unit_value · 7 qty_property_card
       8 qty_physical_count · 9 total(auto) · 10 acquired_on · 11 condition
       12 location · 13 focal_person · 14 facility_risk_classification
       15 remarks · 16 delete */
    inventory: {
        table: 'inventory_items', tbody: '#inventory-tbody', required: 'article', emptyId: 'inventory-empty',
        cols: {
            article: 'text', description: 'text', category: 'select', old_property_no: 'text',
            new_property_no: 'propno', unit_of_measure: 'select', unit_value: 'money',
            qty_property_card: 'qty', qty_physical_count: 'qty', acquired_on: 'date',
            condition: 'select', location: 'text', focal_person: 'text',
            facility_risk_classification: 'riskclass', remarks: 'text'
        },
        label: { unit_value: 'Unit Value', qty_property_card: 'Qty per Property Card', qty_physical_count: 'Qty per Physical Count' },
        row: `
            <td class="font-medium" data-col="article" data-placeholder="Article / item (required)"></td>
            <td data-col="description" data-placeholder="Description & specifications"></td>
            <td data-type="category" data-col="category"></td>
            <td class="font-mono text-slate-600" data-col="old_property_no" data-placeholder="Old property no."></td>
            <td class="font-mono text-slate-600" data-col="new_property_no" data-placeholder="0000-00-00-0000-00"></td>
            <td data-type="unit" data-col="unit_of_measure"></td>
            <td data-col="unit_value" data-placeholder="0.00"></td>
            <td data-col="qty_property_card" data-placeholder="0"></td>
            <td data-col="qty_physical_count" data-placeholder="0"></td>
            <td class="total-cell" data-type="total" title="Calculated automatically: Qty per Physical Count × Unit Value"></td>
            <td data-type="date" data-col="acquired_on"></td>
            <td data-type="condition" data-col="condition"></td>
            <td data-col="location" data-placeholder="Location / whereabouts"></td>
            <td data-col="focal_person" data-placeholder="Focal person"></td>
            <td data-type="riskclass" data-col="facility_risk_classification"></td>
            <td data-col="remarks" data-placeholder="Remarks / action required"></td>
            ${DELETE_CELL}`
    },

    /* --- Facility & Risk Monitoring Checklist (Form 2) ---------------------- */
    risk: {
        table: 'risk_entries', tbody: '#risk-tbody', required: 'area', emptyId: 'risk-empty',
        cols: {
            area: 'text', parameter: 'text', status: 'select', severity: 'select',
            deficiencies: 'text', action_plan: 'text', target_date: 'text', responsible: 'text'
        },
        label: {},
        row: `
            <td class="font-bold text-slate-700" data-col="area" data-placeholder="Area / risk domain (required)"></td>
            <td data-col="parameter" data-placeholder="Inspection parameters (one per line)"></td>
            <td data-type="status" data-col="status"></td>
            <td data-type="severity" data-col="severity"></td>
            <td data-col="deficiencies" data-placeholder="Observed deficiencies / hazards"></td>
            <td data-col="action_plan" data-placeholder="Corrective action plan"></td>
            <td data-col="target_date" data-placeholder="YYYY-MM-DD or Ongoing"></td>
            <td data-col="responsible" data-placeholder="Responsible person"></td>
            ${DELETE_CELL}`
    },

    /* --- Equipment Utilization Rate (EUR) -----------------------------------
       Cell order: 0 article · 1 total_available · 2 items_utilized
       3 eur(auto) · 4 eurint(auto) · 5 delete */
    utilization: {
        table: 'utilization_entries', tbody: '#utilization-tbody', required: 'article', emptyId: 'utilization-empty',
        cols: { article: 'text', total_available: 'qty', items_utilized: 'qty' },
        label: { total_available: 'Total available', items_utilized: 'Items utilized' },
        row: `
            <td class="font-medium" data-col="article" data-placeholder="Equipment / article (required)"></td>
            <td data-col="total_available" data-placeholder="0"></td>
            <td data-col="items_utilized" data-placeholder="0"></td>
            <td class="total-cell" data-type="eur" title="Calculated automatically: utilized ÷ available × 100"></td>
            <td data-type="eurint" class="text-xs"></td>
            ${DELETE_CELL}`
    },

    /* --- Lab Requisition (equipment issuance rows) --------------------------
       Cell order: 0 no(auto) · 1 property_tag · 2 description · 3 qty_issued
       4 issuance_status · 5 return_condition · 6 delete */
    requisition: {
        table: 'requisition_items', tbody: '#requisition-tbody', required: 'description', emptyId: 'requisition-empty',
        cols: { property_tag: 'text', description: 'text', qty_issued: 'qty', issuance_status: 'select', return_condition: 'select' },
        label: { qty_issued: 'Qty Issued' },
        row: `
            <td class="text-slate-500" data-type="no"></td>
            <td class="font-mono text-slate-600" data-col="property_tag" data-placeholder="Property tag / ID"></td>
            <td class="font-medium" data-col="description" data-placeholder="Equipment description (required)"></td>
            <td data-col="qty_issued" data-placeholder="0"></td>
            <td data-type="issuance" data-col="issuance_status"></td>
            <td data-type="returncond" data-col="return_condition"></td>
            ${DELETE_CELL}`
    }
};

const tbodyOf = key => document.querySelector(CONFIGS[key].tbody);

/* Colours of the EUR interpretation text (full class names so the CSS build
   includes them). */
const EUR_TEXT = {
    'Very High Utilization': 'text-green-700',
    'High Utilization': 'text-emerald-700',
    'Moderate Utilization': 'text-amber-700',
    'Low Utilization': 'text-orange-700',
    'Very Low Utilization': 'text-red-700'
};


/* ============================================================================
   6. SAVING TO THE DATABASE (autosave)
   ----------------------------------------------------------------------------
   Every cell saves itself the moment the teacher clicks away (text cells) or
   changes a value (dropdowns / dates). Edits wait in a small queue for 0.4 s
   so quick typing becomes ONE database update instead of dozens. Only the
   changed column is sent, so two teachers editing different cells of the same
   row never overwrite each other.
   ============================================================================ */

let sb = null;               // the Supabase client (created in boot())
let signedIn = false;        // is a staff member inside the app right now?
let entering = false;        // login is in progress
let userSignedOut = false;   // the person clicked "Sign out" themselves
let hadError = false;        // an error banner is showing

/* Read one cell into a clean value (or an error message for numbers). */
function readCell(td, kind) {
    switch (kind) {
        case 'qty':
        case 'money': {
            const t = (td.textContent || '').replace(/[₱,\s]|PHP/gi, '');
            if (t === '') return { ok: true, value: 0 };
            const n = Number(t);
            if (!Number.isFinite(n) || n < 0 || n >= 1e10)
                return { ok: false, msg: 'must be a number (0 or more)' };
            return { ok: true, value: Math.round(n * 100) / 100 };
        }
        case 'date': {
            const i = td.querySelector('input');
            return { ok: true, value: i && i.value ? i.value : null };
        }
        case 'propno': {
            const t = textOf(td);
            return { ok: true, value: t ? formatPropertyNo(t) : '' };
        }
        case 'select': {
            const s = td.querySelector('select');
            return { ok: true, value: s ? s.value : '' };
        }
        default:
            return { ok: true, value: textOf(td) };
    }
}

/* Outlines a cell in red while its value is invalid or unsaved. */
function flagCell(td, on) { if (td) td.classList.toggle('cell-error', !!on); }

/* Reads a whole row into {column: value}. Returns null if a number is bad. */
function readRow(tr, cfg) {
    const rec = {};
    let bad = null;
    Object.keys(cfg.cols).forEach(col => {
        const td = tr.querySelector('[data-col="' + col + '"]');
        const r = readCell(td, cfg.cols[col]);
        if (!r.ok) { flagCell(td, true); bad = bad || (cfg.label[col] || col) + ' ' + r.msg + '.'; }
        else { flagCell(td, false); rec[col] = r.value; }
    });
    if (bad) { showError(bad, false); return null; }
    return rec;
}

/* Remembers the last-saved value of every cell, so we can tell later
   whether a cell actually changed. */
function stampSaved(tr, cfg, rec) {
    Object.keys(cfg.cols).forEach(col => {
        const td = tr.querySelector('[data-col="' + col + '"]');
        if (td) td.dataset.saved = JSON.stringify(rec ? rec[col] : readCell(td, cfg.cols[col]).value);
    });
}

/* --- status light (top-right corner) -------------------------------------- */
const pending = new Map();   // row id -> { table, patch, tds } waiting to be sent
let inFlight = 0;            // how many saves are being sent right now
let flushTimer = null;       // the 0.4 s "wait and combine" timer

const LIGHT = {
    loading: ['Loading…', '#fbbf24'], saving: ['Saving…', '#fbbf24'],
    saved: ['All changes saved', '#4ade80'], error: ['Not saved — see message above', '#f87171']
};

function setStatus(state) {
    const el = $('sync-status');
    if (!el) return;
    const dot = document.createElement('span');
    dot.style.cssText = 'display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:6px;background:' + LIGHT[state][1];
    el.textContent = '';
    el.appendChild(dot);
    el.appendChild(document.createTextNode(LIGHT[state][0]));
}

/* Recalculates which light should show based on the current situation. */
function settle() {
    if (hadError) setStatus('error');
    else if (pending.size || inFlight) setStatus('saving');
    else setStatus('saved');
}

function showError(msg, canRetry) {
    hadError = true;
    $('db-error-text').textContent = msg;
    show($('db-error-retry'), canRetry !== false, 'inline-block');
    show($('db-error'), true, 'flex');
    setStatus('error');
}

function clearError() {
    hadError = false;
    show($('db-error'), false);
}

/* Queues one changed cell for saving. Changes to the same row pile up in one
   database update; after 0.4 s of quiet, flush() sends them. */
function queuePatch(id, table, col, value, td) {
    const job = pending.get(id) || { table: table, patch: {}, tds: new Map() };
    job.patch[col] = value;
    job.tds.set(col, td);
    pending.set(id, job);
    setStatus('saving');
    clearTimeout(flushTimer);
    flushTimer = setTimeout(flush, 400);
}

/* Sends every queued change to the database, one update per row. */
async function flush() {
    clearTimeout(flushTimer);
    flushTimer = null;
    const jobs = [...pending.entries()];
    pending.clear();
    for (const [id, job] of jobs) {
        inFlight++;
        setStatus('saving');
        let res;
        try { res = await sb.from(job.table).update(job.patch).eq('id', id).select('id'); }
        catch (e) { res = { error: e }; }
        inFlight--;
        const { data, error } = res;
        if (error) {
            // Keep the change so Retry can send it again; anything typed since
            // then wins over the older value.
            const newer = pending.get(id);
            pending.set(id, {
                table: job.table,
                patch: Object.assign({}, job.patch, newer ? newer.patch : {}),
                tds: new Map([...job.tds, ...(newer ? newer.tds : [])])
            });
            job.tds.forEach(td => flagCell(td, true));
            showError(friendly(error), true);
        } else if (!data || !data.length) {
            // Nothing was updated: the row is gone (deleted by someone else).
            job.tds.forEach(td => flagCell(td, true));
            showError("Couldn't save that change: the row no longer exists (someone may have deleted it) or you don't have permission. Click Refresh to reload the data.", false);
        } else {
            job.tds.forEach((td, col) => {
                const tr = td.closest('tr');
                if (!tr) return;      // the row itself was deleted meanwhile
                flagCell(td, false);
                td.dataset.saved = JSON.stringify(readCell(td, CONFIGS[tr.dataset.table].cols[col]).value);
            });
            if (!pending.size && !inFlight) clearError();
            renderDashboard();
        }
    }
    settle();
}

/* A brand-new row becomes a database row the moment its required cell
   (Article, or Area for risks, or Description for requisitions) is filled. */
async function tryInsert(tr, cfg) {
    if (tr.dataset.id || tr.dataset.inserting) return;
    const rec = readRow(tr, cfg);
    if (!rec) return;
    if (!String(rec[cfg.required] || '').trim()) return;      // wait for the required field
    tr.dataset.inserting = '1';
    inFlight++;
    setStatus('saving');
    let res;
    try { res = await sb.from(cfg.table).insert(rec).select().single(); }
    catch (e) { res = { error: e }; }
    inFlight--;
    delete tr.dataset.inserting;
    const { data, error } = res;
    if (error || !data) {
        tr.classList.add('row-error');
        showError(friendly(error), true);
        return;
    }
    tr.dataset.id = data.id;
    tr.classList.remove('unsaved-row', 'row-error');
    stampSaved(tr, cfg, rec);
    // The teacher may have kept typing while the insert was in flight —
    // queue anything typed since.
    Object.keys(cfg.cols).forEach(col => {
        const td = tr.querySelector('[data-col="' + col + '"]');
        const r = readCell(td, cfg.cols[col]);
        if (r.ok && td.dataset.saved !== JSON.stringify(r.value)) queuePatch(data.id, cfg.table, col, r.value, td);
    });
    if (!pending.size && !inFlight) clearError();
    updateEmptyStates();
    renderDashboard();
    settle();
}

/* Called after any cell edit. Decides: insert the row (if new), save the
   cell (if changed), or do nothing (if unchanged). */
function onCellEdited(td) {
    const tr = td.closest('tr');
    if (!tr || !tr.dataset.table) return;
    const cfg = CONFIGS[tr.dataset.table];
    const col = td.dataset.col;
    if (!col || !cfg.cols[col]) return;
    if (!tr.dataset.id) { tryInsert(tr, cfg); return; }
    const r = readCell(td, cfg.cols[col]);
    if (!r.ok) { flagCell(td, true); showError((cfg.label[col] || col) + ' ' + r.msg + '.', false); return; }
    flagCell(td, false);
    if (td.dataset.saved === JSON.stringify(r.value)) return;      // nothing changed
    queuePatch(tr.dataset.id, cfg.table, col, r.value, td);
}

/* Typing in a text/number cell: save when the cell loses focus. */
document.addEventListener('focusout', e => {
    const td = e.target.closest && e.target.closest('td[data-col][contenteditable]');
    if (!td || !signedIn) return;
    const row = td.closest('tr');
    if (!row || !row.dataset.table) return;
    const kind = CONFIGS[row.dataset.table].cols[td.dataset.col];
    if (td.textContent.trim() === '') td.textContent = '';       // let the placeholder show again
    if (kind === 'qty' || kind === 'money') {                    // tidy numbers: 2500.5 -> 2,500.50
        const r = readCell(td, kind);
        if (r.ok && td.textContent.trim() !== '') td.textContent = kind === 'money' ? fmtMoney(r.value) : fmtQty(r.value);
    }
    if (kind === 'propno' && td.textContent.trim() !== '') {     // tidy property no: digits -> 0000-00-00-0000-00
        td.textContent = formatPropertyNo(td.textContent);
    }
    onCellEdited(td);
    applyInventoryFilter();
});

/* Dropdowns and date pickers: save the moment they change. */
document.addEventListener('change', e => {
    if (!signedIn) return;
    if (e.target.matches && e.target.matches('select.cell-select')) applyTone(e.target);   // recolour badge
    const td = e.target.closest && e.target.closest('td[data-col]');
    if (td && e.target.matches('select, input')) {
        const tr = td.closest('tr');
        onCellEdited(td);
        // Category changed: grey out (or enable) Facility Risk Classification,
        // and clear it in the database when the item is no longer a chemical.
        if (td.dataset.col === 'category') {
            updateRiskClassCell(tr);
            const rcTd = tr.querySelector('[data-col="facility_risk_classification"]');
            if (rcTd) onCellEdited(rcTd);
        }
        if (tr && tr.dataset.table === 'utilization') recalcEUR(tr);
        renderDashboard();
    }
});

/* Keep the calculated cells up to date while typing Qty / Unit Value / EUR. */
document.addEventListener('input', e => {
    const tr = e.target.closest && e.target.closest('tr');
    if (!tr) return;
    if (tr.dataset.table === 'inventory') recalcTotal(tr);
    if (tr.dataset.table === 'utilization') recalcEUR(tr);
});


/* ============================================================================
   7. ADDING / DELETING ROWS
   ============================================================================ */

/* Builds one <tr> from the table definition; fills it from `rec` (a database
   row) or leaves it empty when `rec` is null (a new row being typed). */
function buildRow(key, rec) {
    const cfg = CONFIGS[key];
    const tr = document.createElement('tr');
    tr.dataset.table = key;
    tr.innerHTML = cfg.row;
    Object.keys(cfg.cols).forEach(col => {
        const td = tr.querySelector('[data-col="' + col + '"]');
        const kind = cfg.cols[col];
        const v = rec ? rec[col] : null;
        if (kind === 'money') td.textContent = rec ? fmtMoney(v) : '';
        else if (kind === 'qty') td.textContent = rec ? fmtQty(v) : '';
        else td.textContent = v == null ? '' : String(v);
    });
    if (rec) tr.dataset.id = rec.id;
    else tr.classList.add('unsaved-row');
    return tr;
}

/* Final touches for a row loaded from the database. */
function finishRow(tr, cfg) {
    initRow(tr);            // dropdowns, date picker, editable cells
    stampSaved(tr, cfg);    // remember what was saved
}

/* Re-numbers the Item No. column of the requisition table (1, 2, 3 …). */
function renumberRequisition() {
    document.querySelectorAll('#requisition-tbody tr').forEach((tr, i) => {
        const td = tr.querySelector('[data-type="no"]');
        if (td) td.textContent = String(i + 1);
    });
}

/* The "Add New …" buttons call this. */
function addRow(key) {
    const cfg = CONFIGS[key];
    if (!cfg || !signedIn) return;
    // Start a new inventory row with a clear view: reset search + filter.
    const search = $('inventory-search'), filter = $('filter-condition');
    if (key === 'inventory' && (search.value || filter.value !== 'ALL')) {
        search.value = '';
        filter.value = 'ALL';
        applyInventoryFilter();
    }
    const tr = buildRow(key, null);
    // Sensible starting values. Nothing is saved until the required cell is filled in.
    const set = (col, v) => { tr.querySelector('[data-col="' + col + '"]').textContent = v; };
    if (key === 'inventory') {
        set('category', 'Science Equipment');
        set('unit_of_measure', 'piece');
        set('qty_property_card', '1');
        set('qty_physical_count', '1');
        set('acquired_on', todayISO());
        set('condition', 'Serviceable');
    } else if (key === 'risk') {
        set('status', 'Partial');
        set('severity', 'Medium');
    } else if (key === 'utilization') {
        set('total_available', '1');
        set('items_utilized', '0');
    } else if (key === 'requisition') {
        set('qty_issued', '1');
        set('issuance_status', 'Borrowed');
        set('return_condition', 'Intact / Good');
    }
    tbodyOf(key).appendChild(tr);
    initRow(tr);
    tr.querySelectorAll('[data-col]').forEach(td => { td.dataset.saved = ''; });   // nothing saved yet
    if (key === 'requisition') renumberRequisition();
    updateEmptyStates();
    const first = tr.querySelector('[data-col="' + cfg.required + '"]');
    if (first) first.focus();
}

/* The trash button on each row calls this. */
async function deleteRow(btn) {
    const tr = btn.closest('tr');
    if (!tr) return;
    const saved = !!tr.dataset.id;
    const msg = saved
        ? 'Delete this entry? It will be removed from the database for everyone and cannot be undone.'
        : 'Remove this unsaved row?';
    if (!confirm(msg)) return;
    if (saved) {
        inFlight++;
        setStatus('saving');
        let res;
        try { res = await sb.from(CONFIGS[tr.dataset.table].table).delete().eq('id', tr.dataset.id).select('id'); }
        catch (e) { res = { error: e }; }
        inFlight--;
        if (res.error) { showError(friendly(res.error), false); return; }
        if (!res.data || !res.data.length) {
            showError("Couldn't delete: it may already be gone, or you don't have permission. Click Refresh to reload the data.", false);
            return;
        }
        pending.delete(tr.dataset.id);
    }
    tr.remove();
    if (tr.dataset.table === 'requisition') renumberRequisition();
    updateEmptyStates();
    renderDashboard();
    settle();
}

/* Shows / hides the "no rows yet" messages under each table. */
function updateEmptyStates() {
    Object.keys(CONFIGS).forEach(k => show($(CONFIGS[k].emptyId), !tbodyOf(k).children.length));
}


/* ============================================================================
   8. THE KPI DASHBOARD — every number is calculated from the rows on the page
   ============================================================================ */

function el(tag, cls, text) {
    const e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text != null) e.textContent = text;
    return e;
}

/* The colour classes are written out in full (not assembled from pieces)
   so the CSS build can see and include them. */
const BAR_TEXT = { green: 'text-green-600', amber: 'text-amber-600', red: 'text-red-600' };
const BAR_FILL = { green: 'bg-green-500', amber: 'bg-amber-500', red: 'bg-red-500' };
const CARD_STYLE = {
    red:   { box: 'p-3 bg-red-50 border-l-4 border-red-500 rounded text-xs flex justify-between items-start gap-3',
             title: 'font-bold text-red-800', badge: 'bg-red-200 text-red-800 px-2 py-0.5 rounded text-[10px] font-bold uppercase whitespace-nowrap' },
    amber: { box: 'p-3 bg-amber-50 border-l-4 border-amber-500 rounded text-xs flex justify-between items-start gap-3',
             title: 'font-bold text-amber-800', badge: 'bg-amber-200 text-amber-800 px-2 py-0.5 rounded text-[10px] font-bold uppercase whitespace-nowrap' },
    blue:  { box: 'p-3 bg-blue-50 border-l-4 border-blue-500 rounded text-xs flex justify-between items-start gap-3',
             title: 'font-bold text-blue-800', badge: 'bg-blue-200 text-blue-800 px-2 py-0.5 rounded text-[10px] font-bold uppercase whitespace-nowrap' }
};

/* Reads the tables and redraws: KPI cards, per-area compliance bars, the
   5 most urgent actions, and the overall Equipment Utilization Rate. */
function renderDashboard() {
    const inv = [...document.querySelectorAll('#inventory-tbody tr[data-id]')].map(tr => ({
        qty: readCell(tr.querySelector('[data-col="qty_physical_count"]'), 'qty').value || 0,
        condition: readCell(tr.querySelector('[data-col="condition"]'), 'select').value,
        riskclass: readCell(tr.querySelector('[data-col="facility_risk_classification"]'), 'select').value,
        category: readCell(tr.querySelector('[data-col="category"]'), 'select').value
    }));
    const risks = [...document.querySelectorAll('#risk-tbody tr[data-id]')].map(tr => {
        const get = (col, kind) => readCell(tr.querySelector('[data-col="' + col + '"]'), kind || 'text').value;
        return {
            area: get('area'), parameter: get('parameter'), status: get('status', 'select'),
            severity: get('severity', 'select'), deficiencies: get('deficiencies'),
            action: get('action_plan'), target: get('target_date'), who: get('responsible')
        };
    });
    const util = [...document.querySelectorAll('#utilization-tbody tr[data-id]')].map(tr => ({
        article: readCell(tr.querySelector('[data-col="article"]'), 'text').value,
        available: readCell(tr.querySelector('[data-col="total_available"]'), 'qty').value || 0,
        utilized: readCell(tr.querySelector('[data-col="items_utilized"]'), 'qty').value || 0
    }));

    // --- KPI numbers (counted in units, i.e. Qty per Physical Count) ---
    const total = inv.reduce((s, r) => s + r.qty, 0);
    const good = inv.filter(r => r.condition === 'Serviceable').reduce((s, r) => s + r.qty, 0);
    const other = total - good;
    $('kpi-total-items').textContent = fmtQty(total);
    $('kpi-total-sub').textContent = inv.length + ' item ' + (inv.length === 1 ? 'entry' : 'entries');
    $('kpi-serviceable').textContent = fmtQty(good);
    $('kpi-serviceable-pct').textContent = total ? (good / total * 100).toFixed(1) + '% Operational' : 'No assets yet';
    $('kpi-unserviceable').textContent = fmtQty(other);
    $('kpi-unserviceable-pct').textContent = total ? (other / total * 100).toFixed(1) + '% Pending Action' : 'No assets yet';
    // An "open high risk" = a checklist item (severity High, not Compliant)
    // OR a chemical/reagent classified High / Very High Risk.
    const riskCount = risks.filter(r => r.severity === 'High' && r.status !== 'Compliant').length
        + inv.filter(r => r.category === 'Chemicals & Reagents' && (r.riskclass === 'High Risk' || r.riskclass === 'Very High Risk')).length;
    $('kpi-high-risks').textContent = String(riskCount);

    // --- % compliant, one bar per area ---
    const byArea = new Map();
    risks.forEach(r => {
        const key = r.area.toLowerCase();
        if (!byArea.has(key)) byArea.set(key, { name: r.area, n: 0, ok: 0 });
        const a = byArea.get(key);
        a.n++;
        if (r.status === 'Compliant') a.ok++;
    });
    const bars = $('risk-bars');
    bars.textContent = '';
    if (!byArea.size)
        bars.appendChild(el('p', 'text-xs text-slate-500', 'No risk entries yet. Add them in the Facility & Risk Checklist tab.'));
    byArea.forEach(a => {
        const pct = Math.round(a.ok / a.n * 100);
        const tone = pct >= 80 ? 'green' : pct >= 65 ? 'amber' : 'red';
        const wrap = el('div');
        const head = el('div', 'flex justify-between text-xs mb-1 font-medium');
        head.appendChild(el('span', '', a.name));
        head.appendChild(el('span', BAR_TEXT[tone], pct + '% Compliant'));
        const track = el('div', 'w-full bg-slate-100 rounded-full h-2.5');
        const fill = el('div', BAR_FILL[tone] + ' h-2.5 rounded-full');
        fill.style.width = pct + '%';
        track.appendChild(fill);
        wrap.append(head, track);
        bars.appendChild(wrap);
    });

    // --- open corrective actions: worst first, maximum 5 ---
    const rank = { High: 0, Medium: 1, Low: 2 };
    const open = risks.filter(r => r.status !== 'Compliant')
        .sort((a, b) => (rank[a.severity] ?? 3) - (rank[b.severity] ?? 3)
            || String(a.target || '~').localeCompare(String(b.target || '~')))
        .slice(0, 5);
    const log = $('action-log');
    log.textContent = '';
    if (!risks.length) log.appendChild(el('p', 'text-xs text-slate-500', 'No risk entries yet.'));
    else if (!open.length) log.appendChild(el('p', 'text-xs text-slate-500', 'Nothing outstanding: every entry is marked Compliant.'));
    open.forEach(r => {
        const tone = r.severity === 'High' ? 'red' : r.severity === 'Medium' ? 'amber' : 'blue';
        const S = CARD_STYLE[tone];
        const card = el('div', S.box);
        const body = el('div');
        body.appendChild(el('p', S.title, r.deficiencies || r.parameter.split('\n')[0] || r.area));
        body.appendChild(el('p', 'text-slate-600 mt-0.5', 'Area: ' + r.area + ' | Target: ' + (r.target || '—') + (r.who ? ' | ' + r.who : '')));
        if (r.action) body.appendChild(el('p', 'text-slate-500 italic mt-1', 'Action: ' + r.action));
        card.append(body, el('span', S.badge, r.severity || '—'));
        log.appendChild(card);
    });

    // --- overall Equipment Utilization Rate ---
    const availSum = util.reduce((s, r) => s + r.available, 0);
    const usedSum = util.reduce((s, r) => s + r.utilized, 0);
    const eurOverall = $('eur-overall'), eurBar = $('eur-bar'), eurVerd = $('eur-verdict'), eurMini = $('eur-mini');
    if (availSum > 0) {
        const pct = (usedSum / availSum) * 100;
        eurOverall.textContent = fmtPct(pct);
        eurVerd.textContent = eurVerdict(pct);
        eurBar.style.width = Math.min(100, pct) + '%';
        eurVerd.className = 'text-xs font-semibold bg-blue-50 text-blue-700 px-2 py-1 rounded';
    } else {
        eurOverall.textContent = '—';
        eurVerd.textContent = 'No data yet';
        eurVerd.className = 'text-xs font-semibold bg-blue-50 text-blue-700 px-2 py-1 rounded';
        eurBar.style.width = '0%';
    }
    eurMini.textContent = '';
    if (!util.length) {
        eurMini.appendChild(el('p', 'text-xs text-slate-500', 'No utilization entries yet.'));
    } else {
        // show the three least-utilized items first (the ones needing attention)
        util.slice().sort((a, b) =>
            (a.available ? a.utilized / a.available : 0) - (b.available ? b.utilized / b.available : 0))
            .slice(0, 3)
            .forEach(r => {
                const pct = r.available ? (r.utilized / r.available) * 100 : 0;
                const row = el('div', 'flex justify-between text-xs');
                row.appendChild(el('span', 'text-slate-600 truncate mr-2', r.article));
                row.appendChild(el('span', EUR_TEXT[eurVerdict(pct)] + ' font-semibold whitespace-nowrap', fmtPct(pct)));
                eurMini.appendChild(row);
            });
    }
}


/* ============================================================================
   9. LAB REQUISITION HEADER — the shared form details (single row)
   ============================================================================ */

/* Map of page input id -> database column of the requisition header. */
const REQ_META = {
    'req-control-no': 'control_no', 'req-request-date': 'request_date', 'req-teacher': 'teacher',
    'req-grade-section': 'grade_section', 'req-subject-topic': 'subject_topic',
    'req-activity-date': 'activity_date', 'req-lab-room': 'lab_room'
};

/* Fills the header fields with the saved values (called after login). */
function fillRequisitionMeta(rec) {
    Object.keys(REQ_META).forEach(id => {
        const el = $(id);
        if (el && rec && rec[REQ_META[id]] != null) el.value = rec[REQ_META[id]];
    });
}

/* Saves the whole header whenever any field is edited (it is one row). */
let metaTimer = null;
function saveRequisitionMeta() {
    if (!sb || !signedIn) return;
    clearTimeout(metaTimer);
    metaTimer = setTimeout(async () => {
        const row = { id: 1 };
        Object.keys(REQ_META).forEach(id => { row[REQ_META[id]] = ($(id).value || '').trim(); });
        let res;
        try { res = await sb.from('requisition_meta').upsert(row); }
        catch (e) { res = { error: e }; }
        if (res.error) showError('The requisition header was not saved: ' + friendly(res.error), false);
        else setStatus('saved');
    }, 500);
}


/* ============================================================================
   10. LOADING DATA, STAFF LOGIN / LOGOUT
   ============================================================================ */

/* Loads everything from the database: all tables + the shared export
   settings (which export.js knows how to apply). Returns true on success. */
async function loadAll() {
    setStatus('loading');
    let inv, risk, util, reqItems, reqMeta, set;
    try {
        [inv, risk, util, reqItems, reqMeta, set] = await Promise.all([
            sb.from('inventory_items').select('*').order('seq', { ascending: true }),
            sb.from('risk_entries').select('*').order('seq', { ascending: true }),
            sb.from('utilization_entries').select('*').order('seq', { ascending: true }),
            sb.from('requisition_items').select('*').order('seq', { ascending: true }),
            sb.from('requisition_meta').select('*').eq('id', 1).maybeSingle(),
            sb.from('export_settings').select('data').eq('id', 1).maybeSingle()
        ]);
    } catch (e) {
        showError('Could not load the data: ' + friendly(e), true);
        return false;
    }
    const err = (inv && inv.error) || (risk && risk.error) || (util && util.error) || (reqItems && reqItems.error);
    if (err) { showError('Could not load the data: ' + friendly(err), true); return false; }

    [['inventory', inv.data], ['risk', risk.data], ['utilization', util.data], ['requisition', reqItems.data]]
        .forEach(([key, rows]) => {
            const cfg = CONFIGS[key];
            const trs = (rows || []).map(rec => buildRow(key, rec));
            tbodyOf(key).replaceChildren(...trs);
            trs.forEach(tr => finishRow(tr, cfg));
        });
    if (reqMeta && reqMeta.data) fillRequisitionMeta(reqMeta.data);
    renumberRequisition();
    // The Word-export look saved in the database is shared by all staff.
    if (set && set.data && set.data.data && typeof applyRemoteSettings === 'function')
        applyRemoteSettings(set.data.data);

    injectIcons();
    applyInventoryFilter();
    updateEmptyStates();
    renderDashboard();
    clearError();
    settle();
    return true;
}

/* Saves the Export Settings (changed on the Settings tab) into the database
   so every staff member sees the same form look. Called by export.js. */
let settingsTimer = null;
window.onSettingsChanged = function () {
    if (!sb || !signedIn) return;
    clearTimeout(settingsTimer);
    settingsTimer = setTimeout(async () => {
        let res;
        try { res = await sb.from('export_settings').upsert({ id: 1, data: SETTINGS }); }
        catch (e) { res = { error: e }; }
        if (res.error) showError('The export settings were saved on this computer only: ' + friendly(res.error), false);
    }, 800);
};

/* --- login screens --------------------------------------------------------- */
function showPanel(name) {
    ['loading', 'login', 'setup', 'noaccess'].forEach(p => show($('auth-' + p), p === name));
    show($('auth-overlay'), !!name, 'flex');
}

function say(id, msg) { const e = $(id); if (e) e.textContent = msg || ''; }

function friendlyAuth(error) {
    const m = (error && error.message) || String(error);
    if (/invalid login credentials/i.test(m)) return 'Wrong e-mail or password.';
    if (/email not confirmed/i.test(m)) return "This account's e-mail isn't confirmed yet. Ask the administrator to confirm it in Supabase.";
    if (/failed to fetch|network/i.test(m)) return "Can't reach the database. Check your internet connection.";
    return m;
}

/* Opens the app after a successful sign-in: checks the staff list, then
   loads the data. */
async function enterApp(session) {
    if (signedIn || entering) return;
    entering = true;
    userSignedOut = false;
    showPanel('loading');
    const email = (session && session.user && session.user.email) || '';
    $('user-email').textContent = email;

    // Is this person on the staff list? (see supabase_setup.sql)
    let isStaff, error;
    try { ({ data: isStaff, error } = await sb.rpc('is_staff')); }
    catch (e) { error = e; }
    if (error || isStaff !== true) {
        entering = false;
        say('noaccess-text', error
            ? 'The database is not set up yet (or cannot be reached): ' + friendly(error) + ' The administrator needs to run supabase_setup.sql.'
            : 'You are signed in as ' + email + ', but this e-mail is not on the staff list. Ask the administrator to add it.');
        showPanel('noaccess');
        return;
    }

    signedIn = true;
    entering = false;
    show($('app-main'), true);
    show($('user-bar'), true, 'flex');
    if (pending.size) await flush();      // send anything typed before a session timeout
    const ok = await loadAll();
    showPanel(null);
    if (!ok) setStatus('error');
}

/* Returns to the login screen. */
function leaveApp(message) {
    signedIn = false;
    entering = false;
    clearTimeout(flushTimer);
    if (userSignedOut) {      // wipe the screen on a shared computer
        pending.clear();
        Object.keys(CONFIGS).forEach(k => tbodyOf(k).replaceChildren());
        renderDashboard();
    }
    show($('app-main'), false);
    show($('user-bar'), false);
    say('login-msg', message || '');
    $('login-password').value = '';
    showPanel('login');
}

async function signOut() {
    if ((pending.size || inFlight) && !confirm('Some changes have not finished saving. Sign out anyway?')) return;
    userSignedOut = true;
    await sb.auth.signOut();
    leaveApp('You have signed out.');
}

async function refresh() {
    if ((pending.size || inFlight) && !confirm('Some changes have not finished saving and would be lost. Reload anyway?')) return;
    pending.clear();
    await loadAll();
}

/* Startup: connect to Supabase, restore any existing session, and wire up
   the login form and buttons. */
async function boot() {
    show($('app-main'), false);
    show($('user-bar'), false);

    // Missing configuration -> show setup instructions instead of a login box.
    if (!CONFIGURED) {
        showPanel('setup');
        say('setup-text', 'The site is not connected to a database yet. Open app.js, section 1 (CONFIG), and paste in your Supabase URL and key. Full steps are in README.md.');
        return;
    }
    if (!window.supabase || !window.supabase.createClient) {
        showPanel('setup');
        say('setup-text', 'The database library (js/vendor/supabase.min.js) could not be loaded. Check that the file is present and reload the page.');
        return;
    }

    sb = window.supabase.createClient(APP_CONFIG.SUPABASE_URL, APP_CONFIG.SUPABASE_ANON_KEY);
    window.__sb = sb;    // handy for debugging in the browser console
    showPanel('loading');

    // Supabase tells us whenever the session changes (login / logout / expiry).
    sb.auth.onAuthStateChange((event, session) => {
        if (event === 'SIGNED_OUT' && signedIn)
            setTimeout(() => leaveApp(userSignedOut ? 'You have signed out.' : 'Your session expired. Please sign in again.'), 0);
        else if (event === 'SIGNED_IN' && session && !signedIn)
            setTimeout(() => enterApp(session), 0);
    });

    // Login form
    $('login-form').addEventListener('submit', async e => {
        e.preventDefault();
        const btn = $('login-submit');
        btn.disabled = true;
        say('login-msg', 'Signing in…');
        let res;
        try {
            res = await sb.auth.signInWithPassword({ email: $('login-email').value.trim(), password: $('login-password').value });
        } catch (err) { res = { error: err }; }
        btn.disabled = false;
        if (res.error) { say('login-msg', friendlyAuth(res.error)); return; }
        say('login-msg', '');
        enterApp(res.data.session);
    });

    // Top-bar and error-banner buttons
    $('btn-signout').addEventListener('click', signOut);
    $('btn-signout-2').addEventListener('click', signOut);
    $('btn-refresh').addEventListener('click', refresh);
    $('db-error-retry').addEventListener('click', async () => {
        clearError();
        await flush();
        for (const tr of document.querySelectorAll('tr.unsaved-row, tr.row-error'))
            await tryInsert(tr, CONFIGS[tr.dataset.table]);
        settle();
    });
    $('db-error-close').addEventListener('click', () => { clearError(); settle(); });

    // The requisition header saves itself whenever a field is edited.
    document.querySelectorAll('#requisition-meta input').forEach(inp => {
        inp.addEventListener('change', saveRequisitionMeta);
        inp.addEventListener('focusout', saveRequisitionMeta);
    });

    // Warn before closing the tab with unsaved changes.
    window.addEventListener('beforeunload', e => {
        if (pending.size || inFlight) { e.preventDefault(); e.returnValue = ''; }
    });

    // Already signed in on this computer? Open the app straight away.
    let data;
    try { ({ data } = await sb.auth.getSession()); } catch (e) { data = {}; }
    if (data && data.session) enterApp(data.session);
    else showPanel('login');
}


/* ============================================================================
   11. PAGE SETUP — tabs, search box, filter dropdown, first icons
   ============================================================================ */

/* Switches between the tabs (called by the tab buttons in index.html). */
function switchTab(tabName) {
    ['dashboard', 'inventory', 'risk', 'utilization', 'requisition', 'settings'].forEach(t => {
        const tabBtn = $('tab-' + t);
        const viewDiv = $('view-' + t);
        if (t === tabName) {
            tabBtn.classList.add('active-tab');
            tabBtn.classList.remove('text-slate-600');
            viewDiv.classList.remove('hidden');
        } else {
            tabBtn.classList.remove('active-tab');
            tabBtn.classList.add('text-slate-600');
            viewDiv.classList.add('hidden');
        }
    });
}

/* The inventory search box + condition filter (rows that don't match hide). */
function applyInventoryFilter() {
    const q = $('inventory-search').value.trim().toLowerCase();
    const cond = $('filter-condition').value;
    document.querySelectorAll('#inventory-tbody tr').forEach(tr => {
        const text = [...tr.cells].slice(0, 16).map(cellText).join(' ').toLowerCase();
        const sel = tr.querySelector('select');
        const okText = !q || text.includes(q);
        const okCond = cond === 'ALL' || (sel && sel.value === cond);
        tr.style.display = okText && okCond ? '' : 'none';
    });
}

/* Fill the condition filter dropdown with the same choices as the table. */
(function initFilterDropdown() {
    FIELD_OPTIONS.condition.forEach(c => {
        const o = document.createElement('option');
        o.value = c;
        o.textContent = c;
        $('filter-condition').appendChild(o);
    });
})();

/* Wire up the search box + filter, draw the first icons, then start the app. */
(function start() {
    $('inventory-search').addEventListener('input', applyInventoryFilter);
    $('filter-condition').addEventListener('change', applyInventoryFilter);
    injectIcons();          // static icons in the header / tabs / cards
    boot();                 // connect to Supabase and show the login screen
})();

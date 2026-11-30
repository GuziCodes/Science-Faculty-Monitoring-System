/* ============================================================================
   export.js — the EXPORT ENGINE (Word + Excel) and the Export Settings tab
   JARO NHS Science Department · Project STARS

   ────────────────────────────────────────────────────────────────────────────
   WHAT THIS FILE DOES
     1. Word export (.docx) — the full instrument:
          Form 1   Science Laboratory Resource & Property Tracker (new DepEd
                   columns: Old/New Property No., Unit of Measure, Qty per
                   Property Card, Qty per Physical Count …)
          Form 2   Science Facility and Risk Monitoring Checklist (+ legend)
          Annex A  Equipment Utilization Rate (EUR) — formula, table, legend
          Annex B  Facility Risk Classification — classified chemicals, risk
                   interpretation table, CSL hazard levels, OSHA sign colours
          Form 3   Sign-off and Verification Sheet

     2. Inventory Custodian Slip (.docx) — separate official ICS export.

     3. Lab Requisition (.docx) — separate requisition/issuance form export.

     4. Excel export (.xlsx) — one workbook whose sheets mirror the Word
        forms: Property Tracker, Risk Checklist, Utilization (EUR),
        Facility Risk, Requisitions, ICS, Dashboard.

     5. Export Settings tab — fonts, sizes, letterhead, signatories, colours
        of the Word forms. Changes save automatically and are shared with all
        staff through the database (app.js).

   Uses the `docx` library (js/vendor/docx.min.js) and SheetJS
   (js/vendor/xlsx.full.min.js). Data comes from the tables on the page.
   ============================================================================ */


/* ============================================================================
   PART 1 — SETTINGS
   ----------------------------------------------------------------------------
   DEFAULT_SETTINGS is the starting look of the Word forms. Staff can change it
   on the "Export Settings" tab; their changes are saved in the browser and,
   through app.js, in the database so every computer sees the same look.
   ============================================================================ */

/* Layout details that are NOT editable from the page */
const FORM_CONFIG = {
    // Letterhead line styles, top to bottom (the text itself lives in SETTINGS)
    letterheadStyle: [
        { oldEnglish: true },            // "Republic of the Philippines"
        { oldEnglish: true },            // "Department of Education" (seal sits here)
        {}, {}, {}, {},                  // normal lines
        { doubleRuleBelow: true }        // last line has a double rule under it
    ],
    // Must match the "Monitoring Cycle" dropdown options in index.html
    monitoringCycles: ['Baseline Audit', 'Bi-Weekly', 'Monthly', 'Quarterly']
};

const SETTINGS_KEY = 'jnhs-export-settings-v1';

/* Column widths are relative shares. Whatever is typed, the export scales
   them so the table always fills the page exactly. */
const toPercent = arr => {
    const t = arr.reduce((a, b) => a + b, 0);
    return arr.map(x => x * 100 / t);
};

const DEFAULT_SETTINGS = {
    fonts: { body: 'Arial', letterhead: 'Times New Roman', oldEnglish: 'Old English Text MT' },

    // text sizes in points
    sizes: { body: 8, headings: 9, letterhead: 10, legend: 8 },

    // true = bold
    bold: {
        title: true, formHeadings: true, sectionLabels: true,
        infoLabels: true, infoValues: true, tableHeaders: true,
        parameterNames: true, signRoles: true, signNames: true
    },

    widths: {
        // Form 1 — 13 columns (relative shares; always scaled to fit the page)
        form1: toPercent([400, 1500, 2200, 1100, 1100, 1100, 700, 900, 700, 700, 1200, 900, 1500]),
        form2: toPercent([4105, 2127, 1843, 2976, 2410, 1560, 1701])
    },

    // Letterhead, top to bottom (first two lines use the Old English font)
    letterhead: [
        'Republic of the Philippines',
        'Department of Education',
        'Region VI-Western Visayas',
        'Schools Division of Iloilo City',
        'Jaro National High School',
        'SCIENCE DEPARTMENT',
        'Fajardo Ext., Jaro, Iloilo City'
    ],
    title: 'SCIENCE RESOURCE INVENTORY & FACILITY RISK MONITORING INSTRUMENT',

    // Form 3 sign-off blocks
    signatories: [
        { role: 'Prepared & Monitored by:', name: 'HARLY S. SOLLANO', position: 'Head Teacher IV/Project Proponent' },
        { role: 'Verified & Reconciled with School Inventory:', name: 'JOHN CRUZ', position: 'Designated Property Custodian' },
        { role: 'Recommending Approval & MOOE Allocation:', name: 'MELANIE J. TABACULDE', position: 'School Principal IV' }
    ],

    colors: {
        heading: '002060',          // navy form headings / labels
        form1Header: '92D050',      // green header row (Form 1)
        form2Cell: 'F8FAFD',        // pale blue-white cells (Form 2)
        legendHigh: 'FBD4B4',
        legendMedium: 'FFC000',
        legendLow: '00B050'
    },

    // Row shading in Form 1, chosen from the Physical Condition text
    conditionColors: {
        serviceable: 'D9D9D9',      // grey
        repair: 'FBD4B4',           // peach   (Needs Repair)
        condemned: 'FFFF00',        // yellow
        unserviceable: 'CCC0D9'     // lavender (Unserviceable / Expired)
    }
};

const cloneSettings = o => JSON.parse(JSON.stringify(o));
const validSetting = (def, val) =>
    typeof val === typeof def && (typeof val !== 'number' || (Number.isFinite(val) && val > 0));

/* Copies saved values onto the defaults, ignoring anything with the wrong
   shape (so a half-edited settings file can never break the export). */
function mergeSettings(base, saved) {
    if (!saved || typeof saved !== 'object') return;
    Object.keys(base).forEach(k => {
        if (!(k in saved)) return;
        const b = base[k], v = saved[k];
        if (Array.isArray(b)) {
            if (!Array.isArray(v) || v.length !== b.length) return;
            b.forEach((item, i) => {
                if (item && typeof item === 'object') mergeSettings(item, v[i]);
                else if (validSetting(item, v[i])) b[i] = v[i];
            });
        } else if (b && typeof b === 'object') {
            mergeSettings(b, v);
        } else if (validSetting(b, v)) {
            base[k] = v;
        }
    });
}

/* Loads the settings saved in this browser, laid over the defaults. */
function loadSettings() {
    const merged = cloneSettings(DEFAULT_SETTINGS);
    try {
        mergeSettings(merged, JSON.parse(localStorage.getItem(SETTINGS_KEY) || 'null'));
    } catch (e) { /* storage blocked or unreadable: use the defaults */ }
    return merged;
}

let SETTINGS = loadSettings();

/* Persists the settings here and asks app.js to share them with the database. */
function saveSettings() {
    try { localStorage.setItem(SETTINGS_KEY, JSON.stringify(SETTINGS)); } catch (e) { /* ignore */ }
    if (typeof window.onSettingsChanged === 'function') window.onSettingsChanged(SETTINGS);
}

/* "Reset to defaults" button on the Settings tab. */
function resetSettings() {
    SETTINGS = cloneSettings(DEFAULT_SETTINGS);
    try { localStorage.removeItem(SETTINGS_KEY); } catch (e) { /* ignore */ }
    renderSettingsPanel();
    if (typeof window.onSettingsChanged === 'function') window.onSettingsChanged(SETTINGS);
}

/* Called by app.js with the settings stored in the database (shared by all
   staff). Overwrites local settings so everyone exports the same look. */
function applyRemoteSettings(data) {
    const merged = cloneSettings(DEFAULT_SETTINGS);
    mergeSettings(merged, data);
    SETTINGS = merged;
    try { localStorage.setItem(SETTINGS_KEY, JSON.stringify(SETTINGS)); } catch (e) { /* ignore */ }
    renderSettingsPanel();
}

/* Sets a nested value like "fonts.body" inside the settings object. */
function setByPath(obj, path, value) {
    const keys = path.split('.');
    const last = keys.pop();
    keys.reduce((o, k) => o[k], obj)[last] = value;
}

/* Scales relative width shares to a total (in twips, 1/20 of a point) so the
   table always fits the page exactly. */
function fitWidths(parts, total) {
    const sum = parts.reduce((a, b) => a + b, 0);
    const w = parts.map(x => Math.round(x * total / sum));
    w[w.length - 1] += total - w.reduce((a, b) => a + b, 0);
    return w;
}


/* ============================================================================
   PART 2 — EXPORT SETTINGS PANEL (the "Export Settings" tab)
   ----------------------------------------------------------------------------
   Builds the whole settings form into <div id="settings-root">. Every field
   carries data-path="fonts.body" etc.; one listener saves whatever changes.
   ============================================================================ */

const FONT_SUGGESTIONS = [
    'Arial', 'Calibri', 'Cambria', 'Times New Roman', 'Georgia', 'Verdana', 'Tahoma',
    'Trebuchet MS', 'Segoe UI', 'Century Gothic', 'Garamond', 'Book Antiqua',
    'Bookman Old Style', 'Amasis MT Pro', 'Avenir Next LT Pro', 'Old English Text MT'
];
const FORM1_COLUMNS = ['Item No.', 'Article / Item', 'Description', 'Category',
    'Old Property No.', 'New Property No.', 'Unit of Measure', 'Unit Value',
    'Qty Property Card', 'Qty Physical Count', 'Location', 'Condition', 'Remarks'];
const FORM2_COLUMNS = ['Parameter', 'Status', 'Risk Rating', 'Specific Deficiencies', 'Corrective Action Plan',
    'Target Date', 'Responsible Person'];

/* Draws the whole settings form (called on load and after reset/remote load). */
function renderSettingsPanel() {
    const root = document.getElementById('settings-root');
    if (!root) return;
    const S = SETTINGS;

    const esc = v => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    const box = 'mt-1 block w-full px-3 py-1.5 text-xs font-normal text-slate-800 border border-slate-300 rounded focus:outline-none focus:ring-2 focus:ring-blue-500';
    const lbl = 'block text-xs font-semibold text-blue-900';

    const card = (title, hint, body) => `
    <section class="bg-white p-5 rounded-xl shadow-sm border border-slate-200">
      <h3 class="font-bold text-slate-800 text-sm uppercase tracking-wide">${title}</h3>
      ${hint ? `<p class="text-xs text-slate-500 mt-1">${hint}</p>` : ''}
      <div class="mt-4">${body}</div>
    </section>`;
    const grid = (cls, html) => `<div class="grid grid-cols-1 ${cls} gap-3">${html}</div>`;

    const textField = (label, path, value, o = {}) => `
    <label class="${lbl}">${label}
      <input type="text" data-path="${path}" value="${esc(value)}" class="${box}"
        ${o.font ? 'list="export-fonts" data-required="1"' : ''}>
    </label>`;
    const numField = (label, path, value, o = {}) => `
    <label class="${lbl}">${label}
      <input type="number" data-path="${path}" data-type="number" value="${value}"
        step="${o.step || 0.5}" min="${o.min || 5}" max="${o.max || 30}" ${o.width ? 'data-width="1"' : ''} class="${box}">
    </label>`;
    const boolField = (label, path, checked) => `
    <label class="flex items-start space-x-2 text-xs text-slate-700">
      <input type="checkbox" data-path="${path}" data-type="bool" ${checked ? 'checked' : ''} class="mt-0.5">
      <span>${label}</span>
    </label>`;
    const colorField = (label, path, hex) => `
    <label class="${lbl}">${label}
      <input type="color" data-path="${path}" data-type="color" value="#${hex}"
        class="mt-1 block w-full h-9 p-0.5 border border-slate-300 rounded cursor-pointer">
    </label>`;
    const widthFields = (key, names) => grid('md:grid-cols-3 lg:grid-cols-5',
        names.map((n, i) => numField(n, `widths.${key}.${i}`, S.widths[key][i].toFixed(1), { step: 0.1, min: 1, max: 100, width: true })).join(''));

    const boolLabels = {
        title: 'Main title',
        formHeadings: 'Form headings (FORM 1, FORM 2, FORM 3)',
        sectionLabels: 'Section labels (Monitoring Cycle, I. Physical &amp; Safety Inspection Matrix)',
        infoLabels: 'Info strip labels (School Year, Focal Person, Date of Inspection)',
        infoValues: 'Info strip values',
        tableHeaders: 'Table column headers',
        parameterNames: 'Form 2 parameter names (1. Chemical Safety &amp; Storage …)',
        signRoles: 'Sign-off roles (Prepared &amp; Monitored by …)',
        signNames: 'Signatory names'
    };

    root.innerHTML = `
    <div class="bg-white p-4 rounded-lg shadow-sm border border-slate-200 flex flex-col md:flex-row justify-between items-start md:items-center gap-3">
      <div class="text-xs text-slate-600">
        <span class="font-bold text-slate-800">Export Settings</span> — change how the Word forms look.
        Changes save automatically and are shared with all staff. Click <b>Export Form</b> to see the result.
      </div>
      <div class="flex items-center gap-2">
        <button type="button" data-action="export" class="bg-blue-800 hover:bg-blue-900 text-white px-3 py-1.5 rounded text-xs font-medium transition">Export Form (.docx)</button>
        <button type="button" data-action="reset" class="bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 px-3 py-1.5 rounded text-xs font-medium transition">Reset to defaults</button>
      </div>
    </div>

    ${card('Fonts', 'Type any font name, or pick from the list. The font must be installed on the computer that opens the Word file, otherwise Word substitutes another one.',
        grid('md:grid-cols-3',
            textField('Main font (tables, headings, sign-off)', 'fonts.body', S.fonts.body, { font: true }) +
            textField('Letterhead font', 'fonts.letterhead', S.fonts.letterhead, { font: true }) +
            textField('Old English lines (Republic of the Philippines, Department of Education)', 'fonts.oldEnglish', S.fonts.oldEnglish, { font: true })) +
        `<datalist id="export-fonts">${FONT_SUGGESTIONS.map(f => `<option value="${f}">`).join('')}</datalist>`)}

    ${card('Text sizes', 'In points (pt). Typical form text is 8–11 pt.',
        grid('md:grid-cols-4',
            numField('Body text (tables, info strip, sign-off)', 'sizes.body', S.sizes.body, { min: 5 }) +
            numField('Title, form headings &amp; section labels', 'sizes.headings', S.sizes.headings, { min: 5 }) +
            numField('Letterhead', 'sizes.letterhead', S.sizes.letterhead, { min: 5 }) +
            numField('Risk legend', 'sizes.legend', S.sizes.legend, { min: 5 })))}

    ${card('Bold text', 'Untick to make that text regular weight.',
        `<div class="grid grid-cols-1 md:grid-cols-2 gap-2">${Object.keys(boolLabels).map(k => boolField(boolLabels[k], `bold.${k}`, S.bold[k])).join('')}</div>`)}

    ${card('Column widths', 'Relative shares of the table width. Make a number bigger to widen that column; the others shrink automatically so the table always fits the page.',
        `<h4 class="text-xs font-bold text-slate-700 mb-2">Form 1 — Property Tracker (13 columns)</h4>` + widthFields('form1', FORM1_COLUMNS) +
        `<p class="text-xs text-slate-500 mt-2">Total: <span data-total="form1" class="font-semibold"></span>%</p>` +
        `<h4 class="text-xs font-bold text-slate-700 mt-5 mb-2">Form 2 — Risk Matrix</h4>` + widthFields('form2', FORM2_COLUMNS) +
        `<p class="text-xs text-slate-500 mt-2">Total: <span data-total="form2" class="font-semibold"></span>%</p>`)}

    ${card('Letterhead &amp; title', 'The first two lines use the Old English font; the seal stays beside the second line.',
        grid('md:grid-cols-2', S.letterhead.map((t, i) => textField(`Letterhead line ${i + 1}`, `letterhead.${i}`, t)).join('')) +
        `<div class="mt-3">${textField('Main title', 'title', S.title)}</div>`)}

    ${card('Sign-off (Form 3)', '',
        S.signatories.map((g, i) => `
        <div class="${i ? 'mt-4' : ''}">
          <h4 class="text-xs font-bold text-slate-700 mb-2">Signatory ${i + 1}</h4>
          ${grid('md:grid-cols-3',
            textField('Role', `signatories.${i}.role`, g.role) +
            textField('Name', `signatories.${i}.name`, g.name) +
            textField('Position', `signatories.${i}.position`, g.position))}
        </div>`).join(''))}

    ${card('Colors', '',
        `<h4 class="text-xs font-bold text-slate-700 mb-2">Tables and headings</h4>` +
        grid('md:grid-cols-3 lg:grid-cols-5',
            colorField('Form headings text', 'colors.heading', S.colors.heading) +
            colorField('Form 1 header row', 'colors.form1Header', S.colors.form1Header) +
            colorField('Form 2 cells', 'colors.form2Cell', S.colors.form2Cell) +
            colorField('Legend: High risk', 'colors.legendHigh', S.colors.legendHigh) +
            colorField('Legend: Medium risk', 'colors.legendMedium', S.colors.legendMedium) +
            colorField('Legend: Low risk', 'colors.legendLow', S.colors.legendLow)) +
        `<h4 class="text-xs font-bold text-slate-700 mt-5 mb-2">Form 1 row color by Physical Condition</h4>` +
        grid('md:grid-cols-3 lg:grid-cols-5',
            colorField('Serviceable', 'conditionColors.serviceable', S.conditionColors.serviceable) +
            colorField('Needs Repair', 'conditionColors.repair', S.conditionColors.repair) +
            colorField('Condemned', 'conditionColors.condemned', S.conditionColors.condemned) +
            colorField('Unserviceable / Expired', 'conditionColors.unserviceable', S.conditionColors.unserviceable)))}
  `;
    updateWidthTotals();
}

/* Shows the running total of each column-width group (should stay 100%). */
function updateWidthTotals() {
    ['form1', 'form2'].forEach(k => {
        const el = document.querySelector(`[data-total="${k}"]`);
        if (el) el.textContent = SETTINGS.widths[k].reduce((a, b) => a + b, 0).toFixed(1);
    });
}

/* One listener handles every field on the panel: it reads data-path, writes
   the new value into SETTINGS, and saves. */
function initSettingsPanel() {
    const root = document.getElementById('settings-root');
    if (!root) return;
    renderSettingsPanel();

    const onEdit = e => {
        const el = e.target;
        const path = el.dataset && el.dataset.path;
        if (!path) return;
        let v;
        switch (el.dataset.type) {
            case 'bool':  v = el.checked; break;
            case 'color': v = el.value.replace('#', '').toUpperCase(); break;
            case 'number':
                v = parseFloat(el.value);
                if (!(v > 0)) return;                                   // ignore blank / invalid
                if (!el.dataset.width) v = Math.min(30, Math.max(5, v)); // text sizes: 5–30 pt
                if (e.type === 'change') el.value = el.dataset.width ? v.toFixed(1) : v;
                break;
            default:
                v = el.value;
                if (el.dataset.required && !v.trim()) return;           // fonts can't be blank
        }
        setByPath(SETTINGS, path, v);
        saveSettings();
        updateWidthTotals();
    };
    root.addEventListener('input', onEdit);
    root.addEventListener('change', onEdit);

    root.addEventListener('click', e => {
        const btn = e.target.closest('[data-action]');
        if (!btn) return;
        if (btn.dataset.action === 'export') exportToWord();
        if (btn.dataset.action === 'reset' && confirm('Reset all export settings to the defaults?')) resetSettings();
    });
}


/* ============================================================================
   PART 3 — REFERENCE TABLES (from the master teacher's instrument)
   ----------------------------------------------------------------------------
   Fixed content that appears in the Word annexes and the Excel sheets.
   ============================================================================ */

/* EUR legend: percentage band -> interpretation + meaning */
const EUR_LEGEND = [
    ['81-100', 'Very High Utilization', 'Almost all available equipment and materials are being utilized'],
    ['61-80', 'High Utilization', 'Most available equipment and materials are being utilized'],
    ['41-60', 'Moderate Utilization', 'Approximately half of the available resources are being utilized'],
    ['21-40', 'Low Utilization', 'Only a relatively small proportion of available resources are being utilized'],
    ['0-20', 'Very Low Utilization', 'Very few available resources are being used']
];

/* Facility Risk Classification: risk score % -> description, action, verbal */
const FRP_TABLE = [
    ['81-100', 'Very High Risk', 'Immediate intervention', 'Suspend affected laboratory activities or restrict access to hazardous areas. Isolate dangerous equipment/substances. Implement emergency controls. Require professional inspection before resuming use.'],
    ['61-80', 'High Risk', 'Prioritize corrective action', 'Immediately address identified hazards. Restrict access to affected areas or equipment when necessary. Implement engineering and administrative controls. Conduct a formal safety assessment.'],
    ['41-60', 'Moderate Risk', 'Mitigate and strengthen', 'Develop corrective measures. Improve storage arrangements. Provide additional safety equipment. Conduct laboratory safety orientation and monitoring.'],
    ['21-40', 'Low Risk', 'Prevent and improve', 'Address minor safety deficiencies. Reinforce proper equipment handling. Improve warning labels and signage. Conduct periodic safety inspections.'],
    ['0-20', 'Very Low Risk', 'Maintain and monitor', 'Sustain existing safety practices. Conduct routine inspections. Maintain safety equipment. Ensure continuous compliance with laboratory safety.']
];
/* Quick lookup: classification label -> its action + verbal interpretation */
const FRP_LOOKUP = {};
FRP_TABLE.forEach(row => { FRP_LOOKUP[row[1]] = { action: row[2], verbal: row[3] }; });

/* Chemical Safety Levels (Levels of Hazard) — Source: American Chemical Society, 2026 */
const CSL_LEVELS = [
    ['CSL Level 1 (Minimal Hazard)', 'Involves prepackaged kits or small quantities of low-threat chemicals (<500 mL). Fume hoods are generally not required.'],
    ['CSL Level 2 (Low Hazard)', 'Involves small amounts (<1 Liter) of concentrated acids or bases. Typical of undergraduate chemistry teaching labs.'],
    ['CSL Level 3 (Moderate Hazard)', 'Involves larger volumes (>40 Liters) of flammable liquids or highly toxic substances like cyanides. Requires extensive local exhaust ventilation or fume hoods.'],
    ['CSL Level 4 (High Hazard)', 'Involves explosive compounds, highly reactive pyrophorics, or materials presenting immediate danger to life and health (IDLH).']
];

/* OSHA safety sign colours (hazard severity) */
const OSHA_COLORS = [
    ['RED', 'Used exclusively for DANGER signs. Indicates an imminently hazardous situation that, if not avoided, will result in death or catastrophic injury.'],
    ['ORANGE', 'Used for WARNING signs. Indicates a potentially hazardous situation that could result in death or serious injury.'],
    ['YELLOW', 'Used for CAUTION signs. Alerts personnel against minor to moderate injury or unsafe habits.'],
    ['GREEN', 'Used for SAFETY INSTRUCTIONS or locations of emergency gear (e.g., eyewash stations, first aid kits).']
];


/* ============================================================================
   PART 4 — READ THE PAGE (shared by all exports)
   ----------------------------------------------------------------------------
   collectFormData() reads every table on screen into a plain object.
   Word and Excel use this, so all exports always contain the same data.
   ============================================================================ */

/* A YYYY-MM-DD string becomes MM/DD/YYYY for display in the exports. */
function fmtDate(s) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || '');
    return m ? m[2] + '/' + m[3] + '/' + m[1] : (s || '');
}

function collectFormData() {
    const clean = cellText;                                          // helper from app.js
    const value = id => { const el = document.getElementById(id); return el ? el.value.trim() : ''; };

    /* ---- Inventory rows ----------------------------------------------------
       Cell order: 0 article · 1 description · 2 category · 3 old_property_no
       4 new_property_no · 5 unit · 6 unit_value · 7 qty_property_card
       8 qty_physical_count · 9 total · 10 acquired_on · 11 condition
       12 location · 13 focal_person · 14 facility_risk_classification
       15 remarks · 16 delete */
    const inventory = [...document.querySelectorAll('#inventory-tbody tr')]
        .filter(tr => cellText(tr.querySelectorAll('td')[0]) !== '')
        .map((tr, i) => {
            const td = tr.querySelectorAll('td');
            const unitValueN = numOf(clean(td[6]));
            const qtyCountN = numOf(clean(td[8]));
            return {
                no: i + 1,
                article: clean(td[0]),
                description: clean(td[1]),
                category: clean(td[2]),
                oldPropertyNo: clean(td[3]),
                newPropertyNo: formatPropertyNo(clean(td[4])),   // always exported in the 0000-00-00-0000-00 mask
                unit: clean(td[5]),
                unitValue: clean(td[6]),
                unitValueN: unitValueN,
                qtyCard: clean(td[7]),
                qtyCardN: numOf(clean(td[7])),
                qtyCount: clean(td[8]),
                qtyCountN: qtyCountN,
                totalN: Math.round(qtyCountN * unitValueN * 100) / 100,
                acquiredOn: clean(td[10]),
                condition: clean(td[11]),
                location: clean(td[12]),
                focal: clean(td[13]),
                riskclass: clean(td[14]),
                remarks: clean(td[15])
            };
        });

    /* ---- Risk rows (Form 2) ------------------------------------------------
       Cell order: 0 area · 1 parameter · 2 status · 3 severity
       4 deficiencies · 5 action_plan · 6 target_date · 7 responsible */
    const risks = [...document.querySelectorAll('#risk-table tbody tr')]
        .filter(tr => cellText(tr.querySelectorAll('td')[0]) !== '')
        .map((tr, i) => {
            const td = tr.querySelectorAll('td');
            return {
                no: i + 1,
                area: clean(td[0]),
                // one bullet per line when the cell was typed with line breaks
                parameters: (td[1] ? td[1].innerText || td[1].textContent : '')
                    .split(/\n+/).map(s => s.trim()).filter(Boolean),
                status: clean(td[2]),
                rating: clean(td[3]),
                deficiencies: clean(td[4]),
                action: clean(td[5]),
                targetDate: clean(td[6]),
                responsible: clean(td[7])
            };
        });

    /* ---- Utilization (EUR) rows ---------------------------------------------
       Cell order: 0 article · 1 total_available · 2 items_utilized */
    const utilization = [...document.querySelectorAll('#utilization-tbody tr')]
        .filter(tr => cellText(tr.querySelectorAll('td')[0]) !== '')
        .map(tr => {
            const td = tr.querySelectorAll('td');
            const available = numOf(clean(td[1]));
            const utilized = numOf(clean(td[2]));
            const pct = available > 0 ? Math.round(utilized / available * 1000) / 10 : 0;
            return {
                article: clean(td[0]),
                available: available,
                utilized: utilized,
                pct: pct,
                verdict: eurVerdict(pct)      // helper from app.js
            };
        });
    const overall = {
        available: utilization.reduce((s, r) => s + r.available, 0),
        utilized: utilization.reduce((s, r) => s + r.utilized, 0)
    };
    overall.pct = overall.available > 0
        ? Math.round(overall.utilized / overall.available * 1000) / 10 : 0;

    /* ---- Requisition (header + item rows) ---------------------------------- */
    const requisition = {
        controlNo: value('req-control-no'),
        requestDate: value('req-request-date'),
        teacher: value('req-teacher'),
        gradeSection: value('req-grade-section'),
        subjectTopic: value('req-subject-topic'),
        activityDate: value('req-activity-date'),
        labRoom: value('req-lab-room'),
        items: [...document.querySelectorAll('#requisition-tbody tr')]
            .filter(tr => cellText(tr.querySelectorAll('td')[2]) !== '')
            .map((tr, i) => {
                const td = tr.querySelectorAll('td');
                return {
                    no: i + 1,
                    tag: clean(td[1]),
                    description: clean(td[2]),
                    qty: clean(td[3]),
                    qtyN: numOf(clean(td[3])),
                    status: clean(td[4]),
                    returnCond: clean(td[5])
                };
            })
    };

    return {
        schoolYear: value('form-school-year'),
        focalPerson: value('form-focal-person'),
        inspectionDate: value('form-inspection-date'),
        cycle: value('form-monitoring-cycle'),
        inventory: inventory,
        risks: risks,
        utilization: utilization,
        overallEUR: overall,
        requisition: requisition
    };
}

/* Only the chemicals & reagents that have a classification. */
function classifiedChemicals(data) {
    return data.inventory.filter(it =>
        it.category === 'Chemicals & Reagents' && it.riskclass);
}


/* ============================================================================
   PART 5 — EXCEL EXPORT (.xlsx)
   ----------------------------------------------------------------------------
   One workbook with sheets mirroring the Word forms. Teachers open the file
   in Excel / LibreOffice / Google Sheets.
   ============================================================================ */

/* Shortcut: one row of style for the dark-blue header cells. */
function headerStyle() {
    return {
        font: { bold: true, color: { rgb: 'FFFFFF' }, sz: 10 },
        fill: { fgColor: { rgb: '1E3A8A' } },
        alignment: { vertical: 'center', wrapText: true }
    };
}

/* Builds one worksheet from an array-of-arrays, with column widths and a
   styled header row. Returns the worksheet. */
function buildSheet(rows, widths, headerRowIndex, headerHeight) {
    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws['!cols'] = widths.map(wch => ({ wch: wch }));
    for (let c = 0; c < rows[headerRowIndex].length; c++) {
        const addr = XLSX.utils.encode_cell({ r: headerRowIndex, c: c });
        if (!ws[addr]) ws[addr] = { t: 's', v: '' };
        ws[addr].s = headerStyle();
    }
    if (!ws['!rows']) ws['!rows'] = [];
    ws['!rows'][headerRowIndex] = { hpt: headerHeight || 30 };
    return ws;
}

/* Applies the #,##0.00 money format to a cell if it holds a number. */
function moneyCell(ws, addr) {
    const cell = ws[addr];
    if (cell && cell.t === 'n') cell.z = '#,##0.00';
}

function exportToExcel() {
    // The XLSX global comes from js/vendor/xlsx.full.min.js.
    if (typeof XLSX === 'undefined') {
        alert('The Excel export library could not be loaded. Check that js/vendor/xlsx.full.min.js exists and reload the page.');
        return;
    }
    const d = collectFormData();
    const wb = XLSX.utils.book_new();
    const TITLE1 = 'JARO NATIONAL HIGH SCHOOL — SCIENCE DEPARTMENT';
    const TITLE2 = 'SCIENCE RESOURCE INVENTORY & FACILITY RISK MONITORING INSTRUMENT';

    /* ---- Sheet 1: Property Tracker ----------------------------------------- */
    const inv = [];
    inv.push([TITLE1]);
    inv.push([TITLE2]);
    inv.push([]);
    inv.push(['School Year:', d.schoolYear, '', 'Focal Person / Accountable Person:', d.focalPerson, '', 'Date of Inspection:', fmtDate(d.inspectionDate)]);
    inv.push([]);
    inv.push(['Article / Item', 'Description', 'Category', 'Old Property No.', 'New Property No.',
        'Unit of Measure', 'Unit Value (PHP)', 'Qty per Property Card', 'Qty per Physical Count',
        'Total Value (PHP)', 'Acquisition Date', 'Physical Condition', 'Location / Whereabouts',
        'Focal Person', 'Facility Risk Classification', 'Remarks / Action Required']);
    let grandTotal = 0;
    d.inventory.forEach(it => {
        grandTotal += it.totalN;
        inv.push([it.article, it.description, it.category, it.oldPropertyNo, it.newPropertyNo,
            it.unit, it.unitValueN, it.qtyCardN, it.qtyCountN, it.totalN,
            fmtDate(it.acquiredOn), it.condition, it.location, it.focal, it.riskclass, it.remarks]);
    });
    inv.push([]);
    inv.push(['TOTAL ASSET VALUE', '', '', '', '', '', '', '', '', grandTotal]);
    const wsInv = buildSheet(inv, [22, 30, 16, 14, 16, 10, 12, 11, 11, 14, 12, 18, 16, 16, 18, 24], 5);
    d.inventory.forEach((it, i) => { moneyCell(wsInv, 'G' + (7 + i)); moneyCell(wsInv, 'J' + (7 + i)); });
    XLSX.utils.book_append_sheet(wb, wsInv, 'Property Tracker');

    /* ---- Sheet 2: Risk Checklist ------------------------------------------- */
    const risk = [];
    risk.push([TITLE1]);
    risk.push(['FACILITY AND RISK MONITORING CHECKLIST']);
    risk.push([]);
    risk.push(['Monitoring Cycle:', d.cycle]);
    risk.push([]);
    risk.push(['Area / Risk Domain', 'Specific Inspection Parameter', 'Status / Compliance',
        'Risk Severity', 'Observed Deficiencies / Hazards',
        'Corrective Action Plan (MOOE / Internal)', 'Target Date', 'Responsible Person']);
    d.risks.forEach(r => {
        risk.push([r.area, r.parameters.join('\n'), r.status, r.rating,
            r.deficiencies, r.action, fmtDate(r.targetDate), r.responsible]);
    });
    XLSX.utils.book_append_sheet(wb, buildSheet(risk, [24, 40, 16, 13, 34, 34, 13, 20], 5), 'Risk Checklist');

    /* ---- Sheet 3: Utilization (EUR) ---------------------------------------- */
    const ut = [];
    ut.push(['EQUIPMENT UTILIZATION RATE (EUR)']);
    ut.push(['EUR = (No. of Items Utilized ÷ Total No. of Available Items) × 100']);
    ut.push([]);
    ut.push(['Equipment / Article', 'Total No. of Available Items', 'No. of Items Utilized', 'EUR %', 'Descriptive Interpretation']);
    d.utilization.forEach(r => ut.push([r.article, r.available, r.utilized, r.pct / 100, r.verdict]));
    ut.push(['OVERALL', d.overallEUR.available, d.overallEUR.utilized, d.overallEUR.pct / 100, eurVerdict(d.overallEUR.pct)]);
    ut.push([]);
    ut.push(['Legend (CI = Class Interval = (100 − 0) ÷ 5 = 20)', '', '', '', '']);
    ut.push(['EUR %', 'Descriptive Interpretation', 'Meaning', '', '']);
    EUR_LEGEND.forEach(r => ut.push([r[0], r[1], r[2], '', '']));
    const wsUt = buildSheet(ut, [30, 16, 16, 10, 26], 3);
    ut.forEach((row, i) => { if (row[3] === 'EUR %' || row[0] === 'OVERALL') return; });
    // percentages read as percentages in Excel
    ut.forEach((row, i) => {
        if (i >= 4 && i < 4 + d.utilization.length + 1) {
            const cell = wsUt['D' + (i + 1)];
            if (cell && cell.t === 'n') cell.z = '0.0%';
        }
    });
    XLSX.utils.book_append_sheet(wb, wsUt, 'Utilization (EUR)');

    /* ---- Sheet 4: Facility Risk Classification ----------------------------- */
    const fr = [];
    fr.push(['FACILITY RISK CLASSIFICATION']);
    fr.push(['FRP = (Actual Risk Score Obtained ÷ Maximum Possible Risk Score) × 100']);
    fr.push(['Facility Risk Level = measures the safety conditions and potential hazards associated with the science laboratory and its facilities.']);
    fr.push([]);
    fr.push(['Classified Chemicals & Reagents', '', '', '', '']);
    fr.push(['Article / Item', 'Category', 'Risk Classification', 'Recommended Action', 'Verbal Interpretation']);
    const chems = classifiedChemicals(d);
    chems.forEach(c => {
        const f = FRP_LOOKUP[c.riskclass] || { action: '', verbal: '' };
        fr.push([c.article, c.category, c.riskclass, f.action, f.verbal]);
    });
    if (!chems.length) fr.push(['No chemicals or reagents classified yet.', '', '', '', '']);
    fr.push([]);
    fr.push(['Risk Score (%)', 'Descriptive Interpretation', 'Recommended Action', 'Verbal Interpretation', '']);
    FRP_TABLE.forEach(r => fr.push([r[0], r[1], r[2], r[3], '']));
    fr.push([]);
    fr.push(['Levels of Hazard (Chemical Safety Levels) — Source: American Chemical Society, 2026', '', '', '', '']);
    fr.push(['Level', 'Description', '', '', '']);
    CSL_LEVELS.forEach(r => fr.push([r[0], r[1], '', '', '']));
    fr.push([]);
    fr.push(['OSHA Safety Sign Colors (Hazard Severity)', '', '', '', '']);
    fr.push(['Color', 'Meaning', '', '', '']);
    OSHA_COLORS.forEach(r => fr.push([r[0], r[1], '', '', '']));
    XLSX.utils.book_append_sheet(wb, buildSheet(fr, [26, 16, 20, 34, 60], 5), 'Facility Risk');

    /* ---- Sheet 5: Requisitions --------------------------------------------- */
    const rq = [];
    rq.push(['DEPARTMENT OF EDUCATION • PROJECT STARS']);
    rq.push(['SCIENCE LABORATORY REQUISITION & ISSUANCE FORM']);
    rq.push([]);
    rq.push(['Requisition Control No.:', d.requisition.controlNo, 'Date of Request:', fmtDate(d.requisition.requestDate)]);
    rq.push(['Requesting Teacher:', d.requisition.teacher, 'Grade Level & Section:', d.requisition.gradeSection]);
    rq.push(['Subject & Unit / Topic:', d.requisition.subjectTopic, 'Target Activity Date:', fmtDate(d.requisition.activityDate)]);
    rq.push(['Lab Room No.:', d.requisition.labRoom, '', '']);
    rq.push([]);
    rq.push(['Item No.', 'Property Tag / ID', 'Equipment Description', 'Qty Issued', 'Issuance Status', 'Return Condition']);
    d.requisition.items.forEach(r => rq.push([r.no, r.tag, r.description, r.qtyN, r.status, r.returnCond]));
    XLSX.utils.book_append_sheet(wb, buildSheet(rq, [10, 20, 40, 11, 16, 16], 8), 'Requisitions');

    /* ---- Sheet 6: Inventory Custodian Slip (ICS) --------------------------- */
    const ics = [];
    ics.push(['INVENTORY CUSTODIAN SLIP']);
    ics.push([]);
    ics.push(['Entity Name:', 'JARO NATIONAL HIGH SCHOOL', 'ICS No.:', '']);
    ics.push(['Fund Cluster 1:', '', '', '']);
    ics.push([]);
    ics.push(['Quantity', 'Unit', 'Unit Cost', 'Total Cost', 'Description', 'Inventory Item No.', 'Estimated Useful Life']);
    d.inventory.forEach(it => ics.push([
        it.qtyCountN, it.unit, it.unitValueN, it.totalN,
        it.article + (it.description ? ' — ' + it.description : ''),
        it.newPropertyNo || it.oldPropertyNo, ''
    ]));
    ics.push([]);
    ics.push(['Received from:', '', '', '', '', '', '']);
    ics.push([]);
    ics.push(['', '', 'Received by:', 'Issued by:', '', '']);
    ics.push(['', '', 'Signature Over Printed Name', 'Signature Over Printed Name', '', '']);
    ics.push(['', '', 'Position/Office', 'Position/Office', '', '']);
    ics.push(['', '', 'Date', 'Date', '', '']);
    const wsIcs = buildSheet(ics, [10, 10, 12, 12, 44, 18, 16], 5);
    d.inventory.forEach((it, i) => { moneyCell(wsIcs, 'C' + (7 + i)); moneyCell(wsIcs, 'D' + (7 + i)); });
    XLSX.utils.book_append_sheet(wb, wsIcs, 'ICS');

    /* ---- Sheet 7: Dashboard summary ---------------------------------------- */
    const dash = [];
    dash.push(['EXECUTIVE SUMMARY — calculated from the current data']);
    dash.push([]);
    const totalQty = d.inventory.reduce((s, it) => s + it.qtyCountN, 0);
    const serviceableQty = d.inventory.filter(it => it.condition === 'Serviceable').reduce((s, it) => s + it.qtyCountN, 0);
    const highRisks = d.risks.filter(r => r.rating === 'High' && r.status !== 'Compliant').length
        + d.inventory.filter(it => it.category === 'Chemicals & Reagents' && (it.riskclass === 'High Risk' || it.riskclass === 'Very High Risk')).length;
    dash.push(['KPI', 'Value']);
    dash.push(['Total tracked assets (units)', totalQty]);
    dash.push(['Serviceable assets (units)', serviceableQty]);
    dash.push(['Needs maintenance / unserviceable (units)', totalQty - serviceableQty]);
    dash.push(['Open high-risk items', highRisks]);
    dash.push(['Overall EUR', d.overallEUR.pct / 100]);
    dash.push([]);

    dash.push(['Compliance by area', '', '', '']);
    dash.push(['Area', 'Total entries', 'Compliant', '% Compliant']);
    const byArea = new Map();
    d.risks.forEach(r => {
        const key = r.area.toLowerCase();
        if (!byArea.has(key)) byArea.set(key, { name: r.area, n: 0, ok: 0 });
        const a = byArea.get(key);
        a.n++;
        if (r.status === 'Compliant') a.ok++;
    });
    byArea.forEach(a => dash.push([a.name, a.n, a.ok, Math.round(a.ok / a.n * 100) / 100]));
    dash.push([]);

    dash.push(['Most urgent open actions']);
    dash.push(['Area', 'Severity', 'Deficiency / Hazard', 'Corrective action', 'Target date', 'Responsible']);
    const rank = { High: 0, Medium: 1, Low: 2 };
    d.risks.filter(r => r.status !== 'Compliant')
        .sort((a, b) => (rank[a.rating] ?? 3) - (rank[b.rating] ?? 3)
            || String(a.targetDate || '~').localeCompare(String(b.targetDate || '~')))
        .slice(0, 5)
        .forEach(r => dash.push([r.area, r.rating, r.deficiencies, r.action, fmtDate(r.targetDate), r.responsible]));

    const wsDash = buildSheet(dash, [38, 14, 14, 12], 0);
    // percentages read as percentages in Excel
    dash.forEach((row, i) => {
        if (row[0] === 'Overall EUR') { const c = wsDash['B' + (i + 1)]; if (c && c.t === 'n') c.z = '0.0%'; }
        if (row[0] === 'Compliance by area') {
            for (let r = i + 2; r < dash.length && dash[r][0]; r++) {
                const cell = wsDash['D' + (r + 1)];
                if (cell && cell.t === 'n') cell.z = '0%';
            }
        }
    });
    XLSX.utils.book_append_sheet(wb, wsDash, 'Dashboard');

    /* ---- Download ------------------------------------------------------------ */
    const blob = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([blob], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    a.download = 'Science_Inventory_Risk_Monitoring_' + todayISO() + '.xlsx';
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
}


/* ============================================================================
   PART 6 — WORD EXPORT (.docx): the full instrument
   ----------------------------------------------------------------------------
   buildFormDocument() assembles the forms top-to-bottom exactly like the
   printed instrument: letterhead, FORM 1 (new DepEd columns), FORM 2,
   ANNEX A (EUR), ANNEX B (Facility Risk Classification), FORM 3.
   ============================================================================ */

/* The DepEd seal (PNG, base64) drawn beside the letterhead. */
const SEAL_BASE64 = 'iVBORw0KGgoAAAANSUhEUgAAAKcAAACfCAMAAACr4TkeAAABgFBMVEXo1Z6rmWOWWl0oGmRhU1rQpSyrmpifZiM1JptPLmLr1V+xo+VQKZnMqJvhrFWulSGVLClhICJnUseIXJxkTKsdA8YiHS7qzSB9gXaWOkiLb868w7Lg2+FmTjdPNsTBcS/AouA8Rki/yNjDYGf+/v0AAAAWAo/r6O8PAnIaAqojA6wjBZLX2NSXl5RqaGt2dnSJhorJyMu2trSop6ksF40uGHFLN4/RyOo0JXJYWFdsWI8mB3WMd483Jo7k2/MNAlVURo90ZpDb1ez3xS6LeK2wp9JqWKx0Zq6UiMuHaZGlmdGqp5aIZ6tWRqyRhbDp59aalq2GhnZKOK67tdJnSY16doqbk8fKxbRHKHJNOHTFueb4+df0x0yHd8xtV3NGKI1SRnIzJVKnmq/TtVF8c6zQuI/Eu9WNeXL2vDK2ly2vii35xxVbU4+2qeckAsVnSXXImTDOuG+ymFMnGFNqZlrLqE15acbvyG/o2c/Luaz01DOyiBXGp28wGKiVNzX01m64RxpNAAAAgHRSTlP/////////////////////////////////////////////////AP///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////70dbXYAACSISURBVHja7X2HW9vYtq9cMB1CIMlMZube+97T23vLso2LJBt3G3ew6cX0TiAkhBYgIcm/ftfacpFBJmQmc8r3HZ3zERfJ+mnt1dfaa4T//+9xCP8+OMV//eM/OP+D8y8f1OX3BwJu/QgE/H4f/RfD6Qu4Rz2jcHgRYECH6/XCB55R98+A+9dxUj9C9AZ8LmpKYl/Ay8HSfyZOH2AEiN/DQAGsx+P2/XNw+rxAJ9+q8aN3pTj8DRZ69bfxuOEJXPhMvn80TpfbMxpwNd7qaGmMncA/0yyP73qTqqyczBkumpoAqK5/IE7/qMddux81kIzOElYQxUWOc5GwWDnG8IN7z/cnePXP4KR4q/qbQGzR8BXgVIKAMweLDwgBTybB0vcfcsHjpn87TkBZW7o03myHlY04pVmWFLOIM1/7orKXfsg03rEfRPrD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';

/* Small shared helpers used by every docx builder in this file. */
function docxKit() {
    const {
        Document, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun,
        WidthType, AlignmentType, VerticalAlign, BorderStyle, ShadingType, TableLayoutType,
        PageOrientation, LevelFormat,
        HorizontalPositionRelativeFrom, VerticalPositionRelativeFrom, TextWrappingType
    } = docx;
    const S = SETTINGS;
    const C = S.colors;
    const FONT = S.fonts;
    const B = S.bold;
    const pt = v => Math.round(v * 2);            // points -> Word half-points
    const SZ = {
        body: pt(S.sizes.body), headings: pt(S.sizes.headings),
        letterhead: pt(S.sizes.letterhead), legend: pt(S.sizes.legend)
    };
    const run = (text, o = {}) => new TextRun({
        text: String(text == null ? '' : text),
        font: o.font || FONT.body,
        size: o.size || SZ.body,
        bold: o.bold,
        italics: o.italics,
        color: o.color
    });
    const para = (children, o = {}) => new Paragraph({
        children: Array.isArray(children) ? children : [children],
        alignment: o.align,
        spacing: o.spacing,
        border: o.border,
        pageBreakBefore: o.pageBreakBefore,
        keepNext: o.keepNext,
        numbering: o.bullet ? { reference: 'bullets', level: 0 } : undefined
    });
    const blank = () => para(run(''));
    const noSpace = { before: 0, after: 0 };
    const line = { style: BorderStyle.SINGLE, size: 4, space: 0, color: '000000' };
    const none = { style: BorderStyle.NONE, size: 0, space: 0, color: 'auto' };
    const allLines = { top: line, bottom: line, left: line, right: line };
    const allNone = { top: none, bottom: none, left: none, right: none };
    const fillOf = hex => hex ? { type: ShadingType.CLEAR, fill: hex, color: 'auto' } : undefined;
    const cell = (children, width, o = {}) => new TableCell({
        children: children,
        width: { size: width, type: WidthType.DXA },
        shading: fillOf(o.fill),
        verticalAlign: o.vAlign,
        borders: o.borders || allLines,
        rowSpan: o.rowSpan,
        columnSpan: o.columnSpan
    });
    const row = (cells, o = {}) => new TableRow({
        children: cells,
        tableHeader: o.header,
        cantSplit: true,
        height: o.height ? { value: o.height, rule: docx.HeightRule.ATLEAST } : undefined
    });
    const table = (columnWidths, rows, o = {}) => new Table({
        rows: rows,
        columnWidths: columnWidths,
        width: { size: columnWidths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        indent: o.indent ? { size: o.indent, type: WidthType.DXA } : undefined,
        borders: o.borders || { ...allLines, insideHorizontal: line, insideVertical: line },
        margins: o.margins || { top: 120, bottom: 120, left: 180, right: 180 }
    });
    const peso = amount => {
        const v = (amount || '').replace(/^[₱]|^PHP\s*/i, '').trim();
        if (!v) return [run('')];
        return [new TextRun({ text: '₱', size: SZ.body }), run(v)];
    };
    const heading = (text, o = {}) => para(
        run(text, { bold: B.formHeadings, color: C.heading, size: SZ.headings }),
        { pageBreakBefore: o.pageBreakBefore, keepNext: true }
    );
    const conditionFill = cond => {
        const c = (cond || '').toLowerCase();
        const key = c.includes('condemn') ? 'condemned'
            : (c.includes('expired') || c.includes('unserviceable')) ? 'unserviceable'
            : c.includes('repair') ? 'repair'
            : c.includes('serviceable') ? 'serviceable'
            : null;
        return key ? S.conditionColors[key] : undefined;
    };
    const letterhead = (() => {
        const sealBytes = Uint8Array.from(atob(SEAL_BASE64), ch => ch.charCodeAt(0));
        const seal = new ImageRun({
            type: 'png',
            data: sealBytes,
            transformation: { width: 70, height: 69 },
            floating: {
                horizontalPosition: { relative: HorizontalPositionRelativeFrom.COLUMN, offset: 3739515 },
                verticalPosition: { relative: VerticalPositionRelativeFrom.PARAGRAPH, offset: 34925 },
                wrap: { type: TextWrappingType.NONE },
                behindDocument: false,
                allowOverlap: true
            }
        });
        return S.letterhead.map((text, i) => {
            const st = FORM_CONFIG.letterheadStyle[i] || {};
            const children = [new TextRun({
                text: text,
                font: st.oldEnglish ? FONT.oldEnglish : FONT.letterhead,
                size: SZ.letterhead
            })];
            if (i === 1) children.unshift(seal);     // seal anchors to the 2nd line
            return para(children, {
                align: AlignmentType.CENTER,
                border: st.doubleRuleBelow ? { bottom: { style: BorderStyle.DOUBLE, size: 6, space: 1, color: '000000' } } : undefined
            });
        });
    })();
    return {
        Document, AlignmentType, VerticalAlign, BorderStyle, PageOrientation, LevelFormat,
        run, para, blank, noSpace, line, none, allLines, allNone, fillOf, cell, row, table,
        peso, heading, conditionFill, letterhead, S, C, FONT, B, SZ
    };
}

/* The main three-form instrument + annexes. */
function buildFormDocument(data) {
    const K = docxKit();
    const { Document, AlignmentType, VerticalAlign, BorderStyle, PageOrientation, LevelFormat } = K;
    const { run, para, blank, noSpace, line, none, allLines, allNone, fillOf, cell, row, table,
        peso, heading, conditionFill, letterhead, S, C, FONT, B, SZ } = K;
    const ctr = AlignmentType.CENTER;

    /* ---- Form 1: info strip (School Year / Focal Person / Date) ---- */
    const infoWidths = [1695, 284, 1277, 283, 3968, 284, 1984, 285, 2121, 287, 2416];
    const infoUnderline = { ...allNone, bottom: line };
    const lab = (text, w) => cell([para(run(text, { bold: B.infoLabels, color: C.heading }), { align: AlignmentType.RIGHT, spacing: noSpace })], w, { borders: allNone });
    const colon = w => cell([para(run(':', { bold: B.infoLabels }), { spacing: noSpace })], w, { borders: allNone });
    const val = (text, w, align) => cell([para(run(text, { bold: B.infoValues }), { align: align, spacing: noSpace })], w, { borders: infoUnderline });
    const gap = w => cell([para(run(''), { spacing: noSpace })], w, { borders: allNone });

    const infoTable = table(infoWidths, [row([
        lab('School Year ', infoWidths[0]), colon(infoWidths[1]), val(data.schoolYear, infoWidths[2]), gap(infoWidths[3]),
        lab('Focal Person/Accountable Person', infoWidths[4]), colon(infoWidths[5]), val(data.focalPerson, infoWidths[6]), gap(infoWidths[7]),
        lab('Date of Inspection', infoWidths[8]), colon(infoWidths[9]), val(fmtDate(data.inspectionDate), infoWidths[10], ctr)
    ])], { borders: { ...allNone, insideHorizontal: none, insideVertical: none }, margins: { top: 0, bottom: 0, left: 108, right: 108 } });

    /* ---- Form 1: property tracker (13 columns) ---- */
    const w1 = fitWidths(S.widths.form1, 16864);
    const hd = (children, w) => cell(children, w, { fill: C.form1Header, vAlign: VerticalAlign.CENTER });
    const hBold = t => para(run(t, { bold: B.tableHeaders }), { align: ctr });

    const form1Header = row([
        hd([hBold('ITEM NO.')], w1[0]),
        hd([hBold('ARTICLE / ITEM')], w1[1]),
        hd([hBold('DESCRIPTION & SPECIFICATIONS')], w1[2]),
        hd([hBold('CATEGORY')], w1[3]),
        hd([hBold('OLD PROPERTY NO. ASSIGNED')], w1[4]),
        hd([hBold('NEW PROPERTY NO.')], w1[5]),
        hd([hBold('UNIT OF MEASURE')], w1[6]),
        hd([hBold('UNIT VALUE (Php)')], w1[7]),
        hd([hBold('QTY PER PROPERTY CARD')], w1[8]),
        hd([hBold('QTY PER PHYSICAL COUNT')], w1[9]),
        hd([hBold('LOCATION / WHEREABOUTS')], w1[10]),
        hd([hBold('PHYSICAL CONDITION')], w1[11]),
        hd([hBold('REMARKS / ACTION REQUIRED')], w1[12])
    ], { header: true });

    const form1Rows = data.inventory.map(it => {
        const f = conditionFill(it.condition);
        const td = (children, i) => cell(children, w1[i], { fill: f });
        const p = (t, align) => para(run(t), { align: align });
        return row([
            td([p(String(it.no), ctr)], 0),
            td([p(it.article)], 1),
            td([p(it.description)], 2),
            td([p(it.category, ctr)], 3),
            td([p(it.oldPropertyNo)], 4),
            td([p(it.newPropertyNo)], 5),
            td([p(it.unit, ctr)], 6),
            td([para(peso(it.unitValue), { align: ctr })], 7),
            td([p(it.qtyCard, ctr)], 8),
            td([p(it.qtyCount, ctr)], 9),
            td([p(it.location)], 10),
            td([p(it.condition)], 11),
            td([p(it.remarks)], 12)
        ], { height: 20 });
    });

    const form1Table = table(w1, [form1Header, ...form1Rows]);

    /* ---- Form 2: monitoring cycle line + risk matrix table ---- */
    const cycleText = FORM_CONFIG.monitoringCycles
        .map(c => `[ ${c === data.cycle ? 'X' : ' '} ] ${c}`)
        .join('     ');

    const w2 = fitWidths(S.widths.form2, 16722);
    const h2 = (children, w) => cell(children, w, { fill: C.form2Cell, vAlign: VerticalAlign.CENTER });
    const reg = t => para(run(t), { align: ctr });

    const form2Header = row([
        h2([hBold('Parameter')], w2[0]),
        h2([hBold('Status'), reg('(Compliant/Partial/'), reg('Non-Compliant)')], w2[1]),
        h2([hBold('Risk Rating'), reg('(High/Med/Low)')], w2[2]),
        h2([hBold('Specific Deficiencies/'), hBold('Hazards Observed')], w2[3]),
        h2([hBold('Immediate Corrective Action Plan')], w2[4]),
        h2([hBold('Target Date')], w2[5]),
        h2([hBold('Responsible Person')], w2[6])
    ], { header: true, height: 131 });

    const form2Rows = data.risks.map(r => {
        const td = (children, i) => cell(children, w2[i], { fill: C.form2Cell });
        const p = (t, align) => para(run(t), { align: align });
        const param = [
            para(run(r.no + '. ' + r.area, { bold: B.parameterNames })),
            ...r.parameters.map(t => para(run(t), { bullet: true, spacing: { before: 80 } }))
        ];
        return row([
            td(param, 0),
            td([p(r.status, ctr)], 1),
            td([p(r.rating, ctr)], 2),
            td([p(r.deficiencies)], 3),
            td([p(r.action)], 4),
            td([p(fmtDate(r.targetDate))], 5),
            td([p(r.responsible)], 6)
        ]);
    });

    const form2Table = table(w2, [form2Header, ...form2Rows]);

    /* ---- Form 2: severity legend ---- */
    const wl = [991, 284, 5671];
    const legendRow = (label, text, fill) => row([
        cell([para(run(label, { size: SZ.legend }), { spacing: noSpace })], wl[0], { fill: fill, borders: allNone }),
        cell([para(run('', { size: SZ.legend }), { spacing: noSpace })], wl[1], { fill: fill, borders: allNone }),
        cell([para(run(text, { size: SZ.legend }), { spacing: noSpace })], wl[2], { fill: fill, borders: allNone })
    ]);
    const legendTable = table(wl, [
        legendRow('High Risk', 'Poses immediate threat to life, health, or major property loss. Requires immediate interim protocol (isolation/tagging) and emergency School Head/MOOE intervention within 48 hours.', C.legendHigh),
        legendRow('Medium Risk', 'Operational deficiency affecting instructional quality or minor safety hazard. Requires corrective action within 1–2 weeks.', C.legendMedium),
        legendRow('Low Risk', 'Routine maintenance issue or minor administrative non-compliance. Handled during regular departmental tasks.', C.legendLow)
    ], { indent: 1412, borders: { ...allNone, insideHorizontal: none, insideVertical: none }, margins: { top: 0, bottom: 0, left: 108, right: 108 } });

    /* ---- Annex A: Equipment Utilization Rate (EUR) ---- */
    const wa = fitWidths([3800, 2100, 2000, 1000, 2700], 11600);
    const hA = (children, w) => cell(children, w, { fill: C.form2Cell, vAlign: VerticalAlign.CENTER });
    const eurHeader = row([
        hA([hBold('Equipment / Article')], wa[0]),
        hA([hBold('Total No. of Available Items')], wa[1]),
        hA([hBold('No. of Items Utilized')], wa[2]),
        hA([hBold('EUR %')], wa[3]),
        hA([hBold('Descriptive Interpretation')], wa[4])
    ], { header: true });
    const eurRows = data.utilization.map(r => {
        const p = (t, align) => para(run(t), { align: align });
        return row([
            cell([p(r.article)], wa[0]),
            cell([p(String(r.available), ctr)], wa[1]),
            cell([p(String(r.utilized), ctr)], wa[2]),
            cell([p(String(r.pct) + '%', ctr)], wa[3]),
            cell([p(r.verdict, ctr)], wa[4])
        ]);
    });
    const eurTable = table(wa, [eurHeader, ...eurRows]);

    const wlg = fitWidths([1200, 2800, 7600], 11600);
    const eurLegendHeader = row([
        cell([para(run('EUR %', { bold: true, size: SZ.legend }), { spacing: noSpace })], wlg[0], { fill: 'F2F2F2' }),
        cell([para(run('Descriptive Interpretation', { bold: true, size: SZ.legend }), { spacing: noSpace })], wlg[1], { fill: 'F2F2F2' }),
        cell([para(run('Meaning', { bold: true, size: SZ.legend }), { spacing: noSpace })], wlg[2], { fill: 'F2F2F2' })
    ]);
    const eurLegendRows = EUR_LEGEND.map(r => row([
        cell([para(run(r[0], { size: SZ.legend }), { spacing: noSpace })], wlg[0]),
        cell([para(run(r[1], { size: SZ.legend, bold: true }), { spacing: noSpace })], wlg[1]),
        cell([para(run(r[2], { size: SZ.legend }), { spacing: noSpace })], wlg[2])
    ]));
    const eurLegendTable = table(wlg, [eurLegendHeader, ...eurLegendRows]);

    /* ---- Annex B: Facility Risk Classification ---- */
    const wb2 = fitWidths([3000, 1600, 1600, 2600, 2800], 11600);
    const hB = (children, w) => cell(children, w, { fill: C.form2Cell, vAlign: VerticalAlign.CENTER });
    const chemHeader = row([
        hB([hBold('Article / Item')], wb2[0]),
        hB([hBold('Category')], wb2[1]),
        hB([hBold('Risk Classification')], wb2[2]),
        hB([hBold('Recommended Action')], wb2[3]),
        hB([hBold('Verbal Interpretation')], wb2[4])
    ], { header: true });
    const chems = classifiedChemicals(data);
    const chemRows = chems.map(c => {
        const f = FRP_LOOKUP[c.riskclass] || { action: '', verbal: '' };
        const p = (t, align) => para(run(t, { size: SZ.legend }), { align: align });
        return row([
            cell([p(c.article)], wb2[0]),
            cell([p(c.category, ctr)], wb2[1]),
            cell([p(c.riskclass, ctr)], wb2[2]),
            cell([p(f.action)], wb2[3]),
            cell([p(f.verbal)], wb2[4])
        ]);
    });
    const chemTable = table(wb2, [chemHeader, ...chemRows]);

    const wrf = fitWidths([1000, 1900, 2100, 6600], 11600);
    const frpHeader = row([
        cell([para(run('Risk Score (%)', { bold: true, size: SZ.legend }), { spacing: noSpace })], wrf[0], { fill: 'F2F2F2' }),
        cell([para(run('Descriptive Interpretation', { bold: true, size: SZ.legend }), { spacing: noSpace })], wrf[1], { fill: 'F2F2F2' }),
        cell([para(run('Recommended Action', { bold: true, size: SZ.legend }), { spacing: noSpace })], wrf[2], { fill: 'F2F2F2' }),
        cell([para(run('Verbal Interpretation', { bold: true, size: SZ.legend }), { spacing: noSpace })], wrf[3], { fill: 'F2F2F2' })
    ]);
    const frpRows = FRP_TABLE.map(r => row([
        cell([para(run(r[0], { size: SZ.legend }), { spacing: noSpace })], wrf[0]),
        cell([para(run(r[1], { size: SZ.legend, bold: true }), { spacing: noSpace })], wrf[1]),
        cell([para(run(r[2], { size: SZ.legend }), { spacing: noSpace })], wrf[2]),
        cell([para(run(r[3], { size: SZ.legend }), { spacing: noSpace })], wrf[3])
    ]));
    const frpTable = table(wrf, [frpHeader, ...frpRows]);

    const wcs = fitWidths([2200, 9400], 11600);
    const cslHeader = row([
        cell([para(run('Level', { bold: true, size: SZ.legend }), { spacing: noSpace })], wcs[0], { fill: 'F2F2F2' }),
        cell([para(run('Description', { bold: true, size: SZ.legend }), { spacing: noSpace })], wcs[1], { fill: 'F2F2F2' })
    ]);
    const cslRows = CSL_LEVELS.map(r => row([
        cell([para(run(r[0], { size: SZ.legend, bold: true }), { spacing: noSpace })], wcs[0]),
        cell([para(run(r[1], { size: SZ.legend }), { spacing: noSpace })], wcs[1])
    ]));
    const cslTable = table(wcs, [cslHeader, ...cslRows]);

    const wos = fitWidths([1400, 10200], 11600);
    const oshaHeader = row([
        cell([para(run('Color', { bold: true, size: SZ.legend }), { spacing: noSpace })], wos[0], { fill: 'F2F2F2' }),
        cell([para(run('Meaning', { bold: true, size: SZ.legend }), { spacing: noSpace })], wos[1], { fill: 'F2F2F2' })
    ]);
    const oshaRows = OSHA_COLORS.map(r => row([
        cell([para(run(r[0], { size: SZ.legend, bold: true }), { spacing: noSpace })], wos[0]),
        cell([para(run(r[1], { size: SZ.legend }), { spacing: noSpace })], wos[1])
    ]));
    const oshaTable = table(wos, [oshaHeader, ...oshaRows]);

    /* ---- Form 3: sign-off blocks ---- */
    const dateLine = 'Date: ________________________';
    const signoff = S.signatories.flatMap((s, i) => [
        para(run(s.role, { bold: B.signRoles }), { keepNext: true }),
        blank(), blank(),
        para(run(s.name, { bold: B.signNames }), { keepNext: true }),
        para(run(s.position), { keepNext: true }),
        para(run(dateLine)),
        ...(i < S.signatories.length - 1 ? [blank(), blank()] : [])
    ]);

    /* ---- assemble the whole document ---- */
    return new Document({
        creator: 'Jaro National High School — Science Department',
        title: 'Science Resource Inventory & Facility Risk Monitoring Instrument',
        styles: { default: { document: { run: { font: 'Arial', size: 22 } } } },
        numbering: {
            config: [{
                reference: 'bullets',
                levels: [{
                    level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT,
                    style: { paragraph: { indent: { left: 300, hanging: 220 } } }
                }]
            }]
        },
        sections: [{
            properties: {
                page: {
                    // long-bond landscape (13" x 8.5"), 0.59" margins — same as the original form
                    size: { width: 12240, height: 18720, orientation: PageOrientation.LANDSCAPE },
                    margin: { top: 851, bottom: 851, left: 851, right: 851, header: 0, footer: 0 }
                }
            },
            children: [
                blank(), blank(),
                ...letterhead,
                blank(),
                para(run(S.title, { bold: B.title, size: SZ.headings }), { align: ctr }),
                blank(),

                heading('FORM 1: SCIENCE LABORATORY RESOURCE & PROPERTY TRACKER'),
                blank(),
                infoTable,
                blank(),
                form1Table,

                heading('FORM 2: SCIENCE FACILITY AND RISK MONITORING CHECKLIST', { pageBreakBefore: true }),
                blank(),
                para([run('Monitoring Cycle:', { bold: B.sectionLabels, size: SZ.headings }), run(' ' + cycleText)]),
                blank(),
                para(run('I. Physical & Safety Inspection Matrix', { bold: B.sectionLabels, size: SZ.headings }), { keepNext: true }),
                blank(),
                form2Table,
                blank(),
                para(run('Risk Severity & Matrix Legend:', { italics: true }), { keepNext: true }),
                blank(),
                legendTable,

                heading('ANNEX A: EQUIPMENT UTILIZATION RATE (EUR)', { pageBreakBefore: true }),
                blank(),
                para(run('Extent of utilization = measures how frequently and extensively science equipment, apparatuses, and learning materials are used.', { italics: true }), { keepNext: true }),
                blank(),
                para(run('EUR = (No. of Items Utilized ÷ Total No. of Available Items) × 100', { bold: true })),
                blank(),
                eurTable,
                blank(),
                para(run('Legend:', { italics: true }), { keepNext: true }),
                blank(),
                eurLegendTable,
                blank(),
                para(run('CI = Class Interval  •  100 = Maximum possible utilization percentage  •  0 = Minimum possible utilization percentage  •  5 = Number of descriptive categories', { size: SZ.legend, italics: true })),
                blank(),
                para(run('CI = (100 − 0) ÷ 5 = 20', { size: SZ.legend, bold: true })),

                heading('ANNEX B: FACILITY RISK CLASSIFICATION', { pageBreakBefore: true }),
                blank(),
                para(run('Facility Risk Level = measures the safety conditions and potential hazards associated with the science laboratory and its facilities.', { italics: true }), { keepNext: true }),
                blank(),
                para(run('FRP = (Actual Risk Score Obtained ÷ Maximum Possible Risk Score) × 100', { bold: true })),
                blank(),
                para(run('Classified Chemicals & Reagents:', { bold: B.sectionLabels }), { keepNext: true }),
                blank(),
                chemRows.length ? chemTable : para(run('No chemicals or reagents classified yet.', { italics: true })),
                blank(),
                para(run('Facility Risk Classification Matrix:', { bold: B.sectionLabels }), { keepNext: true }),
                blank(),
                frpTable,
                blank(),
                para(run('Levels of Hazard (Chemical Safety Levels) — Source: American Chemical Society, 2026:', { bold: B.sectionLabels }), { keepNext: true }),
                blank(),
                cslTable,
                blank(),
                para(run('OSHA Safety Sign Colors (Hazard Severity):', { bold: B.sectionLabels }), { keepNext: true }),
                blank(),
                oshaTable,

                heading('FORM 3: SIGN-OFF AND VERIFICATION SHEET', { pageBreakBefore: true }),
                blank(), blank(),
                ...signoff
            ]
        }]
    });
}

/* The "Export Form (.docx)" buttons call this. */
async function exportToWord() {
    if (typeof docx === 'undefined') {
        alert('The Word export library could not be loaded. Check that js/vendor/docx.min.js exists and reload the page.');
        return;
    }
    try {
        const doc = buildFormDocument(collectFormData());
        const blob = await docx.Packer.toBlob(doc);
        const a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = 'Science_Inventory_Risk_Monitoring_Form_' + todayISO() + '.docx';
        a.style.display = 'none';
        document.body.appendChild(a);
        a.click();
        setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
    } catch (err) {
        console.error(err);
        alert('Sorry, the Word export failed: ' + err.message);
    }
}


/* ============================================================================
   PART 7 — INVENTORY CUSTODIAN SLIP (.docx)
   ----------------------------------------------------------------------------
   The official ICS slip (portrait letter): quantity / unit / amount table
   with description, inventory item no. and estimated useful life.
   ============================================================================ */
function buildICSDocument(data) {
    const K = docxKit();
    const { Document, AlignmentType, VerticalAlign, PageOrientation } = K;
    const { run, para, blank, noSpace, line, none, allLines, cell, row, table, S, B, SZ } = K;
    const ctr = AlignmentType.CENTER;
    const PAGE = 12240 - 1702;                     // usable width of a letter page

    /* header info: Entity Name / ICS No. / Fund Cluster */
    const hi = fitWidths([1600, 3400, 1400, 4200], PAGE);
    const hlab = (text, w) => cell([para(run(text, { bold: true, size: SZ.body }), { spacing: noSpace })], w);
    const hval = (text, w) => cell([para(run(text, { size: SZ.body }), { spacing: noSpace })], w);
    const info = table(hi, [
        row([hlab('Entity Name:', hi[0]), hval('JARO NATIONAL HIGH SCHOOL', hi[1]), hlab('ICS No.:', hi[2]), hval('', hi[3])]),
        row([hlab('Fund Cluster 1:', hi[0]), hval('', hi[1]), hlab('', hi[2]), hval('', hi[3])])
    ], { borders: { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none }, margins: { top: 60, bottom: 60, left: 80, right: 80 } });

    /* main table: 7 columns, with "Amount" spanning Unit Cost + Total Cost */
    const w = fitWidths([800, 800, 1500, 1700, 4700, 1900, 1500], PAGE);
    const hc = (children, wi) => cell(children, wi, { vAlign: VerticalAlign.CENTER });
    const p = (t, align) => para(run(t, { size: SZ.body }), { align: align, spacing: noSpace });
    // Build the two header rows manually (rowSpan / columnSpan)
    const mkHeader = () => {
        const c1 = new docx.TableCell({ children: [p('Quantity', ctr)], width: { size: w[0], type: docx.WidthType.DXA }, rowSpan: 2, verticalAlign: VerticalAlign.CENTER });
        const c2 = new docx.TableCell({ children: [p('Unit', ctr)], width: { size: w[1], type: docx.WidthType.DXA }, rowSpan: 2, verticalAlign: VerticalAlign.CENTER });
        const c3 = new docx.TableCell({ children: [p('Amount', ctr)], columnSpan: 2, width: { size: w[2] + w[3], type: docx.WidthType.DXA }, verticalAlign: VerticalAlign.CENTER });
        const c4 = new docx.TableCell({ children: [p('Description', ctr)], width: { size: w[4], type: docx.WidthType.DXA }, rowSpan: 2, verticalAlign: VerticalAlign.CENTER });
        const c5 = new docx.TableCell({ children: [p('Inventory Item No.', ctr)], width: { size: w[5], type: docx.WidthType.DXA }, rowSpan: 2, verticalAlign: VerticalAlign.CENTER });
        const c6 = new docx.TableCell({ children: [p('Estimated Useful Life', ctr)], width: { size: w[6], type: docx.WidthType.DXA }, rowSpan: 2, verticalAlign: VerticalAlign.CENTER });
        const hr1 = new docx.TableRow({ children: [c1, c2, c3, c4, c5, c6], tableHeader: true });
        const hr2 = new docx.TableRow({ children: [
            new docx.TableCell({ children: [p('Unit Cost', ctr)], width: { size: w[2], type: docx.WidthType.DXA }, verticalAlign: VerticalAlign.CENTER }),
            new docx.TableCell({ children: [p('Total Cost', ctr)], width: { size: w[3], type: docx.WidthType.DXA }, verticalAlign: VerticalAlign.CENTER })
        ], tableHeader: true });
        return [hr1, hr2];
    };
    const dataRows = data.inventory.map(it => row([
        cell([p(it.qtyCount, ctr)], w[0]),
        cell([p(it.unit, ctr)], w[1]),
        cell([p(it.unitValue, AlignmentType.RIGHT)], w[2]),
        cell([p(it.totalN.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }), AlignmentType.RIGHT)], w[3]),
        cell([p(it.article + (it.description ? ' — ' + it.description : ''))], w[4]),
        cell([p(it.newPropertyNo || it.oldPropertyNo)], w[5]),
        cell([p('')], w[6])
    ]));
    const main = table(w, [...mkHeader(), ...dataRows], { margins: { top: 80, bottom: 80, left: 100, right: 100 } });

    /* received-from + signature block */
    const sigW = fitWidths([5800, 5800], PAGE);
    const sigBlock = (title) => [
        para(run('', { size: SZ.body })), para(run('', { size: SZ.body })),
        para(run(title, { bold: true }), { align: ctr, keepNext: true }),
        para(run('', { size: SZ.body })), para(run('', { size: SZ.body })),
        para(run('Signature Over Printed Name', { bold: B.infoLabels }), { align: ctr, keepNext: true }),
        para(run('', { size: SZ.body })),
        para(run('Position/Office', { bold: B.infoLabels }), { align: ctr, keepNext: true }),
        para(run('', { size: SZ.body })),
        para(run('Date', { bold: B.infoLabels }), { align: ctr })
    ];
    const signatures = table(sigW, [row([
        cell(sigBlock('Received by:'), sigW[0], { borders: { top: none, bottom: none, left: none, right: none } }),
        cell(sigBlock('Issued by:'), sigW[1], { borders: { top: none, bottom: none, left: none, right: none } })
    ])], { borders: { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none }, margins: { top: 60, bottom: 60, left: 80, right: 80 } });

    return new Document({
        creator: 'Jaro National High School — Science Department',
        title: 'Inventory Custodian Slip',
        styles: { default: { document: { run: { font: S.fonts.body, size: 20 } } } },
        sections: [{
            properties: {
                page: {
                    size: { width: 12240, height: 15840, orientation: PageOrientation.PORTRAIT },
                    margin: { top: 851, bottom: 851, left: 851, right: 851, header: 0, footer: 0 }
                }
            },
            children: [
                para(run('INVENTORY CUSTODIAN SLIP', { bold: true, size: 24 }), { align: ctr }),
                blank(),
                info,
                blank(),
                main,
                blank(),
                para(run('Received from: _______________________________________________', { bold: B.infoLabels })),
                blank(), blank(),
                signatures
            ]
        }]
    });
}

/* The "Inventory Custodian Slip (.docx)" button calls this. */
async function exportToICS() {
    if (typeof docx === 'undefined') {
        alert('The Word export library could not be loaded. Check that js/vendor/docx.min.js exists and reload the page.');
        return;
    }
    try {
        const doc = buildICSDocument(collectFormData());
        const blob = await docx.Packer.toBlob(doc);
        const a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = 'Inventory_Custodian_Slip_' + todayISO() + '.docx';
        a.style.display = 'none';
        document.body.appendChild(a);
        a.click();
        setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
    } catch (err) {
        console.error(err);
        alert('Sorry, the ICS export failed: ' + err.message);
    }
}


/* ============================================================================
   PART 8 — LAB REQUISITION (.docx)
   ----------------------------------------------------------------------------
   The simplified Project STARS requisition & issuance form (landscape).
   ============================================================================ */
function buildRequisitionDocument(data) {
    const K = docxKit();
    const { Document, AlignmentType, VerticalAlign, PageOrientation } = K;
    const { run, para, blank, noSpace, none, cell, row, table, S, B, SZ } = K;
    const ctr = AlignmentType.CENTER;
    const PAGE = 15840 - 1702;                     // usable width of a letter-landscape page
    const rq = data.requisition;

    /* header fields (label/value pairs) */
    const hw = fitWidths([2200, 3400, 2200, 3800], PAGE);
    const hlab = (text, w) => cell([para(run(text, { bold: B.infoLabels, color: S.colors.heading }), { spacing: noSpace })], w);
    const hval = (text, w) => cell([para(run(text, { bold: B.infoValues }), { spacing: noSpace })], w);
    const headerTable = table(hw, [
        row([hlab('Requisition Control No.:', hw[0]), hval(rq.controlNo, hw[1]), hlab('Date of Request:', hw[2]), hval(fmtDate(rq.requestDate), hw[3])]),
        row([hlab('Requesting Teacher:', hw[0]), hval(rq.teacher, hw[1]), hlab('Grade Level & Section:', hw[2]), hval(rq.gradeSection, hw[3])]),
        row([hlab('Subject & Unit / Topic:', hw[0]), hval(rq.subjectTopic, hw[1]), hlab('Target Activity Date:', hw[2]), hval(fmtDate(rq.activityDate), hw[3])]),
        row([hlab('Lab Room No.:', hw[0]), hval(rq.labRoom, hw[1]), hlab('', hw[2]), hval('', hw[3])])
    ], { borders: { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none }, margins: { top: 80, bottom: 80, left: 100, right: 100 } });

    /* items table */
    const iw = fitWidths([800, 2300, 6400, 1200, 1800, 1800], PAGE);
    const hc = (children, w) => cell(children, w, { fill: S.colors.form2Cell, vAlign: VerticalAlign.CENTER });
    const p = (t, align) => para(run(t, { size: SZ.body }), { align: align, spacing: noSpace });
    const head = row([
        hc([p('Item No.', ctr)], iw[0]),
        hc([p('Property Tag / ID', ctr)], iw[1]),
        hc([p('Equipment Description', ctr)], iw[2]),
        hc([p('Qty Issued', ctr)], iw[3]),
        hc([p('Issuance Status', ctr)], iw[4]),
        hc([p('Return Condition', ctr)], iw[5])
    ], { header: true });
    const itemRows = rq.items.map(it => row([
        cell([p(String(it.no), ctr)], iw[0]),
        cell([p(it.tag)], iw[1]),
        cell([p(it.description)], iw[2]),
        cell([p(it.qty, ctr)], iw[3]),
        cell([p(it.status, ctr)], iw[4]),
        cell([p(it.returnCond, ctr)], iw[5])
    ]));
    const itemsTable = table(iw, [head, ...itemRows]);

    /* sign-off block (3 columns) */
    const sw = fitWidths([3800, 3800, 3800], PAGE);
    const sig = (title) => [
        para(run('', { size: SZ.body })), para(run('', { size: SZ.body })),
        para(run(title, { bold: true, size: SZ.body }), { align: ctr, keepNext: true }),
        para(run('', { size: SZ.body })),
        para(run('Signature Over Printed Name', { bold: B.infoLabels }), { align: ctr, keepNext: true }),
        para(run('', { size: SZ.body })), para(run('', { size: SZ.body })),
        para(run('Date: ______________', { bold: B.infoLabels }), { align: ctr })
    ];
    const signTable = table(sw, [row([
        cell(sig('Requesting Science Teacher'), sw[0], { borders: { top: none, bottom: none, left: none, right: none } }),
        cell(sig('Science Lab In-Charge'), sw[1], { borders: { top: none, bottom: none, left: none, right: none } }),
        cell(sig('Property Custodian'), sw[2], { borders: { top: none, bottom: none, left: none, right: none } })
    ])], { borders: { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none }, margins: { top: 60, bottom: 60, left: 80, right: 80 } });

    return new Document({
        creator: 'Jaro National High School — Science Department',
        title: 'Science Laboratory Requisition & Issuance Form',
        styles: { default: { document: { run: { font: S.fonts.body, size: 20 } } } },
        sections: [{
            properties: {
                page: {
                    size: { width: 15840, height: 12240, orientation: PageOrientation.LANDSCAPE },
                    margin: { top: 851, bottom: 851, left: 851, right: 851, header: 0, footer: 0 }
                }
            },
            children: [
                para(run('DEPARTMENT OF EDUCATION • PROJECT STARS', { bold: true, size: 24 }), { align: ctr }),
                para(run('SCIENCE LABORATORY REQUISITION & ISSUANCE FORM', { bold: true, size: 20, color: S.colors.heading }), { align: ctr }),
                blank(),
                headerTable,
                blank(),
                itemsTable,
                blank(), blank(),
                signTable
            ]
        }]
    });
}

/* The "Export Requisition (.docx)" button calls this. */
async function exportRequisition() {
    if (typeof docx === 'undefined') {
        alert('The Word export library could not be loaded. Check that js/vendor/docx.min.js exists and reload the page.');
        return;
    }
    try {
        const doc = buildRequisitionDocument(collectFormData());
        const blob = await docx.Packer.toBlob(doc);
        const a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = 'Lab_Requisition_' + todayISO() + '.docx';
        a.style.display = 'none';
        document.body.appendChild(a);
        a.click();
        setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
    } catch (err) {
        console.error(err);
        alert('Sorry, the requisition export failed: ' + err.message);
    }
}

/* Default the "Date of Inspection" field to today (only if still empty). */
function setDefaultInspectionDate() {
    const el = document.getElementById('form-inspection-date');
    if (el && !el.value) el.value = todayISO();
}


/* ============================================================================
   STARTUP — draw the settings panel and fill the inspection date
   ============================================================================ */
(function initExportModule() {
    if (typeof document === 'undefined') return;
    const ready = () => { initSettingsPanel(); setDefaultInspectionDate(); };
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', ready);
    else ready();
})();

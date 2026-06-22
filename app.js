'use strict';

/* ============================================================
   Server Inventory Dashboard — application logic
   Parses uploaded Excel files (via SheetJS/xlsx) into a unified
   server list, then drives search, filters, sort, pagination,
   stats, details drawer, export, and theme toggle.
   ============================================================ */

// ---- State ----------------------------------------------------
const State = {
    files: [],          // { id, name, count }
    servers: [],        // normalized server objects (+ _raw, _file)
    filtered: [],       // after search + filters
    page: 1,
    perPage: 10,
    sortKey: null,
    sortDir: 'asc',
    search: '',
    filters: { environment: '', state: '', os: '' },
};

let fileSeq = 0;
let serverSeq = 0;

// ---- Header mapping -------------------------------------------
// Normalize an arbitrary spreadsheet header to a canonical field.
const FIELD_SYNONYMS = {
    hostname:    ['hostname', 'host', 'servername', 'name', 'server', 'computername', 'machinename'],
    instanceId:  ['instanceid', 'instance', 'ec2instanceid', 'instanceidentifier', 'vmid'],
    environment: ['environment', 'env', 'tier', 'stage'],
    application: ['application', 'app', 'appname', 'service', 'workload'],
    os:          ['os', 'operatingsystem', 'platform', 'osname', 'image'],
    state:       ['state', 'status', 'powerstate', 'instancestate', 'power'],
    ipAddress:   ['ipaddress', 'ip', 'privateip', 'ipaddr', 'primaryip', 'privateipaddress'],
    patched:     ['patched', 'patchstatus', 'patch', 'patchcompliance', 'compliance'],
};

const normKey = (s) => String(s).toLowerCase().replace(/[^a-z0-9]/g, '');

function buildHeaderMap(headers) {
    const map = {};               // canonicalField -> original header
    const used = new Set();
    for (const [field, syns] of Object.entries(FIELD_SYNONYMS)) {
        for (const h of headers) {
            if (used.has(h)) continue;
            if (syns.includes(normKey(h))) { map[field] = h; used.add(h); break; }
        }
    }
    return map;
}

const RUNNING_WORDS = ['running', 'started', 'start', 'on', 'active', 'up'];
const STOPPED_WORDS = ['stopped', 'stop', 'terminated', 'off', 'down', 'shutdown', 'inactive'];

function normState(v) {
    const n = normKey(v || '');
    if (RUNNING_WORDS.includes(n)) return 'running';
    if (STOPPED_WORDS.includes(n)) return 'stopped';
    return v ? String(v) : '';
}

function isPatched(v) {
    const n = normKey(v || '');
    return ['patched', 'yes', 'true', 'compliant', 'y', 'done', 'updated'].includes(n);
}

// ---- File parsing ---------------------------------------------
function parseWorkbook(arrayBuffer, fileName) {
    const wb = XLSX.read(arrayBuffer, { type: 'array' });
    const out = [];
    wb.SheetNames.forEach((sheetName) => {
        const sheet = wb.Sheets[sheetName];
        const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
        if (!rows.length) return;
        const headers = Object.keys(rows[0]);
        const map = buildHeaderMap(headers);
        rows.forEach((row) => {
            const get = (f) => (map[f] != null ? row[map[f]] : '');
            const server = {
                _id: ++serverSeq,
                _file: fileName,
                _sheet: sheetName,
                _raw: row,
                hostname:    String(get('hostname') || '').trim(),
                instanceId:  String(get('instanceId') || '').trim(),
                environment: String(get('environment') || '').trim(),
                application: String(get('application') || '').trim(),
                os:          String(get('os') || '').trim(),
                state:       normState(get('state')),
                ipAddress:   String(get('ipAddress') || '').trim(),
                patched:     isPatched(get('patched')),
            };
            // Skip fully empty rows
            if (Object.values(server._raw).some((v) => String(v).trim() !== '')) out.push(server);
        });
    });
    return out;
}

function handleFiles(fileList) {
    const files = Array.from(fileList).filter((f) => /\.(xlsx|xls)$/i.test(f.name));
    if (!files.length) { toast('No valid Excel files selected.', 'warning'); return; }

    let pending = files.length;
    files.forEach((file) => {
        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const parsed = parseWorkbook(e.target.result, file.name);
                const fileId = ++fileSeq;
                parsed.forEach((s) => (s._fileId = fileId));
                State.files.push({ id: fileId, name: file.name, count: parsed.length });
                State.servers.push(...parsed);
                toast(`Loaded ${parsed.length} servers from ${file.name}`, 'success');
            } catch (err) {
                console.error(err);
                toast(`Failed to parse ${file.name}`, 'error');
            } finally {
                if (--pending === 0) refreshAll();
            }
        };
        reader.onerror = () => {
            toast(`Could not read ${file.name}`, 'error');
            if (--pending === 0) refreshAll();
        };
        reader.readAsArrayBuffer(file);
    });
}

function removeFile(fileId) {
    State.files = State.files.filter((f) => f.id !== fileId);
    State.servers = State.servers.filter((s) => s._fileId !== fileId);
    refreshAll();
}

// ---- Filtering / search ---------------------------------------
function applyFilters() {
    const q = State.search.trim().toLowerCase();
    const { environment, state, os } = State.filters;
    State.filtered = State.servers.filter((s) => {
        if (environment && s.environment !== environment) return false;
        if (state && s.state !== state) return false;
        if (os && s.os !== os) return false;
        if (q) {
            const hay = `${s.hostname} ${s.instanceId} ${s.ipAddress} ${s.application}`.toLowerCase();
            if (!hay.includes(q)) return false;
        }
        return true;
    });
    if (State.sortKey) sortFiltered();
    State.page = 1;
}

function sortFiltered() {
    const { sortKey, sortDir } = State;
    const dir = sortDir === 'asc' ? 1 : -1;
    State.filtered.sort((a, b) => {
        const av = String(a[sortKey] ?? '').toLowerCase();
        const bv = String(b[sortKey] ?? '').toLowerCase();
        if (av < bv) return -1 * dir;
        if (av > bv) return 1 * dir;
        return 0;
    });
}

// ---- Rendering ------------------------------------------------
const $ = (sel) => document.querySelector(sel);
const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

function renderStats() {
    const list = State.servers;
    $('#stat-total').textContent = list.length;
    $('#stat-running').textContent = list.filter((s) => s.state === 'running').length;
    $('#stat-stopped').textContent = list.filter((s) => s.state === 'stopped').length;
    $('#stat-patched').textContent = list.filter((s) => s.patched).length;
}

function renderFileList() {
    const el = $('#file-list');
    el.innerHTML = State.files.map((f) => `
        <div class="file-item">
            <span title="${esc(f.name)}"><i class="fa-solid fa-file-excel"></i> ${esc(f.name)} (${f.count})</span>
            <i class="fa-solid fa-trash-can" data-remove="${f.id}" title="Remove"></i>
        </div>`).join('');
}

function uniqueSorted(key) {
    return [...new Set(State.servers.map((s) => s[key]).filter(Boolean))].sort();
}

function renderFilters() {
    const has = State.servers.length > 0;
    fillSelect('#filter-env', 'All Environments', uniqueSorted('environment'));
    fillSelect('#filter-state', 'All States', uniqueSorted('state'));
    fillSelect('#filter-os', 'All OS', uniqueSorted('os'));
    ['#filter-env', '#filter-state', '#filter-os', '#reset-filters', '#btn-export'].forEach((s) => { $(s).disabled = !has; });
}

function fillSelect(sel, allLabel, values) {
    const el = $(sel);
    const current = el.value;
    el.innerHTML = `<option value="">${allLabel}</option>` +
        values.map((v) => `<option value="${esc(v)}">${esc(v)}</option>`).join('');
    if (values.includes(current)) el.value = current;
}

function stateBadge(s) {
    if (s === 'running') return '<span class="badge badge-running">Running</span>';
    if (s === 'stopped') return '<span class="badge badge-stopped">Stopped</span>';
    return s ? esc(s) : '—';
}

function renderTable() {
    const body = $('#table-body');
    const total = State.filtered.length;

    if (!State.servers.length) {
        body.innerHTML = `<tr><td colspan="7" class="empty-table-state">
            <i class="fa-solid fa-folder-open"></i>
            <p>No data available. Please upload server inventory Excel files to get started.</p></td></tr>`;
        $('#pagination-info').textContent = 'Showing 0 to 0 of 0 entries';
        $('#page-numbers').innerHTML = '';
        $('#prev-page').disabled = $('#next-page').disabled = true;
        return;
    }
    if (!total) {
        body.innerHTML = `<tr><td colspan="7" class="empty-table-state">
            <i class="fa-solid fa-magnifying-glass"></i>
            <p>No servers match the current search/filters.</p></td></tr>`;
        $('#pagination-info').textContent = 'Showing 0 to 0 of 0 entries';
        $('#page-numbers').innerHTML = '';
        $('#prev-page').disabled = $('#next-page').disabled = true;
        return;
    }

    const pages = Math.ceil(total / State.perPage);
    State.page = Math.min(State.page, pages);
    const start = (State.page - 1) * State.perPage;
    const slice = State.filtered.slice(start, start + State.perPage);

    body.innerHTML = slice.map((s) => `
        <tr data-id="${s._id}">
            <td><strong>${esc(s.hostname) || '—'}</strong></td>
            <td>${esc(s.instanceId) || '—'}</td>
            <td>${esc(s.environment) || '—'}</td>
            <td>${esc(s.application) || '—'}</td>
            <td>${esc(s.os) || '—'}</td>
            <td>${stateBadge(s.state)}</td>
            <td>${esc(s.ipAddress) || '—'}</td>
        </tr>`).join('');

    $('#pagination-info').textContent =
        `Showing ${start + 1} to ${start + slice.length} of ${total} entries`;
    renderPageNumbers(pages);
    $('#prev-page').disabled = State.page <= 1;
    $('#next-page').disabled = State.page >= pages;
}

function renderPageNumbers(pages) {
    const el = $('#page-numbers');
    const cur = State.page;
    const nums = [];
    const push = (n) => nums.push(n);
    if (pages <= 7) { for (let i = 1; i <= pages; i++) push(i); }
    else {
        push(1);
        if (cur > 3) push('…');
        for (let i = Math.max(2, cur - 1); i <= Math.min(pages - 1, cur + 1); i++) push(i);
        if (cur < pages - 2) push('…');
        push(pages);
    }
    el.innerHTML = nums.map((n) =>
        n === '…' ? `<span class="page-num" style="border:none;cursor:default">…</span>`
                  : `<span class="page-num ${n === cur ? 'active' : ''}" data-page="${n}">${n}</span>`
    ).join('');
}

function updateSortIcons() {
    document.querySelectorAll('#inventory-table th[data-sort]').forEach((th) => {
        const i = th.querySelector('i');
        if (!i) return;
        if (th.dataset.sort === State.sortKey) {
            i.className = State.sortDir === 'asc' ? 'fa-solid fa-sort-up' : 'fa-solid fa-sort-down';
            i.style.opacity = '1';
        } else {
            i.className = 'fa-solid fa-sort';
            i.style.opacity = '0.6';
        }
    });
}

// ---- Details drawer -------------------------------------------
function openDrawer(server) {
    const fields = [
        ['Hostname', server.hostname], ['Instance ID', server.instanceId],
        ['Environment', server.environment], ['Application', server.application],
        ['Operating System', server.os], ['State', server.state || '—'],
        ['IP Address', server.ipAddress], ['Patched', server.patched ? 'Yes' : 'No'],
    ];
    const rawKeys = Object.keys(server._raw);
    const rawRows = rawKeys.map((k) =>
        `<div class="detail-row"><span class="detail-label">${esc(k)}</span><span class="detail-value">${esc(server._raw[k]) || '—'}</span></div>`).join('');

    $('#drawer-content').innerHTML = `
        <div class="detail-section">
            <div class="detail-section-title">Summary</div>
            ${fields.map(([l, v]) =>
                `<div class="detail-row"><span class="detail-label">${l}</span><span class="detail-value">${esc(v) || '—'}</span></div>`).join('')}
        </div>
        <div class="detail-section">
            <div class="detail-section-title">Source</div>
            <div class="detail-row"><span class="detail-label">File</span><span class="detail-value">${esc(server._file)}</span></div>
            <div class="detail-row"><span class="detail-label">Sheet</span><span class="detail-value">${esc(server._sheet)}</span></div>
        </div>
        <div class="detail-section">
            <div class="detail-section-title">All Columns</div>
            ${rawRows}
        </div>`;
    $('#details-drawer').classList.add('open');
    $('#drawer-overlay').classList.add('open');
}

function closeDrawer() {
    $('#details-drawer').classList.remove('open');
    $('#drawer-overlay').classList.remove('open');
}

// ---- Search suggestions ---------------------------------------
function renderSuggestions() {
    const box = $('#search-suggestions');
    const q = State.search.trim().toLowerCase();
    if (!q) { box.classList.add('hidden'); return; }

    const seen = new Set();
    const out = [];
    const tryAdd = (val, type) => {
        if (!val) return;
        const key = type + '|' + val.toLowerCase();
        if (seen.has(key)) return;
        if (val.toLowerCase().includes(q)) { seen.add(key); out.push({ val, type }); }
    };
    for (const s of State.servers) {
        tryAdd(s.hostname, 'Host'); tryAdd(s.instanceId, 'Instance');
        tryAdd(s.ipAddress, 'IP'); tryAdd(s.application, 'App');
        if (out.length > 40) break;
    }
    if (!out.length) { box.classList.add('hidden'); return; }
    box.innerHTML = out.slice(0, 8).map((o) =>
        `<div class="suggestion-item" data-val="${esc(o.val)}">
            <span>${esc(o.val)}</span><span class="suggestion-type">${o.type}</span></div>`).join('');
    box.classList.remove('hidden');
}

// ---- Export ---------------------------------------------------
function exportData() {
    if (!State.filtered.length) { toast('Nothing to export.', 'warning'); return; }
    const rows = State.filtered.map((s) => ({
        Hostname: s.hostname, 'Instance ID': s.instanceId, Environment: s.environment,
        Application: s.application, OS: s.os, State: s.state, 'IP Address': s.ipAddress,
        Patched: s.patched ? 'Yes' : 'No',
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Inventory');
    XLSX.writeFile(wb, 'server-inventory-export.xlsx');
    toast(`Exported ${rows.length} servers.`, 'success');
}

// ---- Toasts ---------------------------------------------------
const ICONS = { success: 'fa-circle-check', error: 'fa-circle-exclamation', warning: 'fa-triangle-exclamation', info: 'fa-circle-info' };
function toast(msg, type = 'info') {
    const el = document.createElement('div');
    el.className = `toast ${type}`;
    el.innerHTML = `<i class="fa-solid ${ICONS[type] || ICONS.info}"></i><span>${esc(msg)}</span>`;
    $('#toast-container').appendChild(el);
    setTimeout(() => { el.style.opacity = '0'; el.style.transform = 'translateX(20px)'; setTimeout(() => el.remove(), 250); }, 3200);
}

// ---- Theme ----------------------------------------------------
function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme);
    const icon = $('#theme-toggle i');
    icon.className = theme === 'dark' ? 'fa-solid fa-sun' : 'fa-solid fa-moon';
    try { localStorage.setItem('dashboard-theme', theme); } catch (e) {}
}

// ---- Orchestration --------------------------------------------
function refreshAll() {
    applyFilters();
    renderStats();
    renderFileList();
    renderFilters();
    renderTable();
    updateSortIcons();
}

// ---- Event wiring ---------------------------------------------
function init() {
    // Theme (restore)
    let saved = 'light';
    try { saved = localStorage.getItem('dashboard-theme') || 'light'; } catch (e) {}
    applyTheme(saved);
    $('#theme-toggle').addEventListener('click', () => {
        const next = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
        applyTheme(next);
    });

    // Dropzone + browse
    const dz = $('#dropzone');
    const input = $('#file-input');
    dz.addEventListener('click', () => input.click());
    input.addEventListener('change', (e) => { handleFiles(e.target.files); input.value = ''; });
    ['dragenter', 'dragover'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add('dragover'); }));
    ['dragleave', 'drop'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove('dragover'); }));
    dz.addEventListener('drop', (e) => handleFiles(e.dataTransfer.files));

    // Remove file (delegated)
    $('#file-list').addEventListener('click', (e) => {
        const t = e.target.closest('[data-remove]');
        if (t) removeFile(Number(t.dataset.remove));
    });

    // Filters
    $('#filter-env').addEventListener('change', (e) => { State.filters.environment = e.target.value; refreshAll(); });
    $('#filter-state').addEventListener('change', (e) => { State.filters.state = e.target.value; refreshAll(); });
    $('#filter-os').addEventListener('change', (e) => { State.filters.os = e.target.value; refreshAll(); });
    $('#reset-filters').addEventListener('click', () => {
        State.filters = { environment: '', state: '', os: '' };
        State.search = '';
        $('#global-search').value = '';
        $('#filter-env').value = $('#filter-state').value = $('#filter-os').value = '';
        $('#search-suggestions').classList.add('hidden');
        refreshAll();
    });

    // Search
    const searchEl = $('#global-search');
    searchEl.addEventListener('input', (e) => {
        State.search = e.target.value;
        renderSuggestions();
        applyFilters(); renderTable(); updateSortIcons();
    });
    $('#search-suggestions').addEventListener('click', (e) => {
        const item = e.target.closest('.suggestion-item');
        if (!item) return;
        searchEl.value = item.dataset.val;
        State.search = item.dataset.val;
        $('#search-suggestions').classList.add('hidden');
        applyFilters(); renderTable(); updateSortIcons();
    });
    document.addEventListener('click', (e) => {
        if (!e.target.closest('.search-wrapper')) $('#search-suggestions').classList.add('hidden');
    });

    // Sort
    document.querySelectorAll('#inventory-table th[data-sort]').forEach((th) => {
        th.addEventListener('click', () => {
            const key = th.dataset.sort;
            if (State.sortKey === key) State.sortDir = State.sortDir === 'asc' ? 'desc' : 'asc';
            else { State.sortKey = key; State.sortDir = 'asc'; }
            applyFilters(); renderTable(); updateSortIcons();
        });
    });

    // Row click -> drawer (delegated)
    $('#table-body').addEventListener('click', (e) => {
        const tr = e.target.closest('tr[data-id]');
        if (!tr) return;
        const s = State.servers.find((x) => x._id === Number(tr.dataset.id));
        if (s) openDrawer(s);
    });
    $('#close-drawer').addEventListener('click', closeDrawer);
    $('#drawer-overlay').addEventListener('click', closeDrawer);
    document.addEventListener('keydown', (e) => { if (e.key === 'Escape') closeDrawer(); });

    // Pagination
    $('#prev-page').addEventListener('click', () => { if (State.page > 1) { State.page--; renderTable(); } });
    $('#next-page').addEventListener('click', () => { State.page++; renderTable(); });
    $('#page-numbers').addEventListener('click', (e) => {
        const t = e.target.closest('[data-page]');
        if (t) { State.page = Number(t.dataset.page); renderTable(); }
    });

    // Export
    $('#btn-export').addEventListener('click', exportData);
}

document.addEventListener('DOMContentLoaded', init);

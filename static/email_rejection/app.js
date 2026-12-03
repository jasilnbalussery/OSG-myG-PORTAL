const REJ_BASE = '/email-rejection';
let appState = { user: { role: 'viewer' }, settings: {}, sync: { items: [], counts: {} } };
let statusFilter = 'all';
let sortField = 'row_number';
let sortDir = 'desc';
let currentPage = 1;
let pageSize = 25;
let selectedKeys = new Set();
let focusedRowIdx = -1; // Only highlights when user navigates with arrow keys
let filteredItemsCache = [];
let branchesCache = [];
let confirmPendingKeys = [];
let previewDedupKey = null;
let previewBaseHtml = '';
let previewOrigReason = '';
let previewClaimCategory = '';
let previewAttachments = [];

const TAB_TITLES = {
  queue: 'Claims Queue',
  reports: 'Reports & Analytics',
  audit: 'Audit Log',
  branches: 'Branches & Emails',
  templates: 'Templates & Rules',
};

function decodeHtmlEntities(s) {
  if (s == null) return '';
  const str = String(s);
  if (!str.includes('&')) return str;
  const ta = document.createElement('textarea');
  ta.innerHTML = str;
  return ta.value;
}

function escapeHtml(s) {
  const d = document.createElement('div');
  d.textContent = decodeHtmlEntities(s);
  return d.innerHTML;
}
function canMutate() { return appState.user && (appState.user.role === 'admin' || appState.user.role === 'sender'); }
function isAdmin() { return appState.user && appState.user.role === 'admin'; }

/* ===================== THEME ===================== */
function initTheme() {
  const saved = localStorage.getItem('myg_portal_theme') || 'light';
  document.documentElement.setAttribute('data-theme', saved);
}
function toggleTheme() {
  const next = (document.documentElement.getAttribute('data-theme') || 'light') === 'dark' ? 'light' : 'dark';
  document.documentElement.setAttribute('data-theme', next);
  localStorage.setItem('myg_portal_theme', next);
}

/* ===================== POPOVERS ===================== */
function togglePopover(id, ev) {
  if (ev) ev.stopPropagation();
  const target = document.getElementById(id);
  const wasOpen = target.classList.contains('open');
  closePopovers();
  if (!wasOpen) target.classList.add('open');
}
function closePopovers() {
  document.querySelectorAll('.popover-panel.open').forEach(p => p.classList.remove('open'));
}
document.addEventListener('click', closePopovers);

/* ===================== TOASTS & 10s UNDO ===================== */
function showToast(msg, type = 'info', duration = 4200) {
  const stack = document.getElementById('toastContainer');
  const el = document.createElement('div');
  el.className = 'toast ' + (type === 'success' ? 't-success' : type === 'error' ? 't-error' : '');
  const iconSvg = type === 'success'
    ? '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>'
    : type === 'error'
      ? '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>'
      : '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><circle cx="12" cy="12" r="9"/><line x1="12" y1="8" x2="12" y2="12"/><circle cx="12" cy="16" r="0.8" fill="currentColor"/></svg>';
  const nowStr = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' });
  el.innerHTML = `
    <div class="toast-left">
      <span class="toast-icon">${iconSvg}</span>
      <div class="toast-text-wrap">
        <div class="toast-msg">${escapeHtml(msg)}</div>
        <div class="toast-sub">${escapeHtml(nowStr)}</div>
      </div>
    </div>
    <button type="button" class="toast-close" onclick="this.closest('.toast').remove()" aria-label="Dismiss">&times;</button>
  `;
  stack.appendChild(el);
  setTimeout(() => el.remove(), duration);
}

function showUndoToast(jobId, summary, delaySec) {
  const stack = document.getElementById('toastContainer');
  const el = document.createElement('div');
  el.className = 'toast';
  let remaining = delaySec;
  const prefix = `Sending ${summary}`;

  const span = document.createElement('span');
  const btn = document.createElement('button');
  btn.className = 'toast-undo-btn';
  btn.textContent = 'Undo';
  const render = () => { span.textContent = `${prefix} in ${remaining}s`; };
  render();

  el.appendChild(span);
  el.appendChild(btn);
  stack.appendChild(el);

  let cancelled = false;
  const iv = setInterval(() => {
    remaining -= 1;
    if (remaining <= 0) {
      clearInterval(iv);
      if (!cancelled) {
        span.textContent = `Sending ${summary}...`;
        btn.style.display = 'none';
        pollJobUntilDone(jobId, el);
      }
    } else render();
  }, 1000);

  btn.onclick = async () => {
    cancelled = true;
    clearInterval(iv);
    btn.disabled = true;
    const res = await fetch(`${REJ_BASE}/api/cancel-send/${jobId}`, { method: 'POST' });
    const data = await res.json();
    el.remove();
    showToast(data.ok ? data.message : data.error, data.ok ? 'info' : 'error');
  };
}

async function pollJobUntilDone(jobId, toastEl) {
  const progWrap = document.getElementById('sendProgressWrap');
  const check = async () => {
    const res = await fetch(`${REJ_BASE}/api/job-status/${jobId}`);
    const data = await res.json();
    if (!data.ok) { toastEl.remove(); return; }
    if (data.total > 1) {
      progWrap.classList.add('open');
      document.getElementById('sendProgressLabel').textContent = `Sending ${data.summary}...`;
      document.getElementById('sendProgressCount').textContent = `${data.done_count} / ${data.total}`;
      document.getElementById('sendProgressFill').style.width = `${Math.round((data.done_count / Math.max(1, data.total)) * 100)}%`;
    }
    if (data.status === 'completed') {
      toastEl.remove();
      setTimeout(() => progWrap.classList.remove('open'), 1200);
      const okCount = (data.results || []).filter(r => r.ok).length;
      const failCount = (data.results || []).length - okCount;
      if (failCount === 0 && data.results.length === 1) {
        showToast(data.results[0].message, 'success', 5000);
      } else if (failCount === 0) {
        showToast(`Sent ${okCount} email(s) successfully.`, 'success', 5000);
      } else {
        const err = (data.results.find(r => !r.ok) || {}).message || 'Send failed';
        showToast(`Sent ${okCount}, Failed ${failCount}: ${err}`, 'error', 6500);
      }
      await loadInitialState();
    } else if (data.status === 'cancelled') {
      toastEl.remove();
      progWrap.classList.remove('open');
    } else {
      setTimeout(check, 600);
    }
  };
  setTimeout(check, 400);
}

/* ===================== NAVIGATION ===================== */
function switchTab(tabName) {
  document.querySelectorAll('.nav-item[data-tab]').forEach(b => b.classList.toggle('active', b.dataset.tab === tabName));
  document.querySelectorAll('.tab-pane').forEach(p => p.classList.toggle('active', p.id === 'tab-' + tabName));
  document.getElementById('pageTitle').textContent = TAB_TITLES[tabName] || 'Claims Queue';
  if (tabName === 'reports') loadReports();
  if (tabName === 'audit') loadAuditLogs();
  if (tabName === 'branches') loadBranches();
  if (tabName === 'templates') loadTemplates();
}

function clearAutofilledSearches() {
  ['searchInput', 'auditSearch', 'branchSearch'].forEach(id => {
    const el = document.getElementById(id);
    if (el && !el.dataset.userTyped && el.value) {
      el.value = '';
    }
  });
}

let bootSyncTimer = null;

/* ===================== STATE & PERMISSIONS ===================== */
async function loadInitialState(isPoll = false) {
  const res = await fetch(REJ_BASE + '/api/state');
  if (res.status === 401) { window.location.href = '/login'; return; }
  appState = await res.json();
  if (!isPoll) clearAutofilledSearches();
  applyRolePermissions();
  populateFilterDropdowns();
  updateUI();

  if (bootSyncTimer) { clearTimeout(bootSyncTimer); bootSyncTimer = null; }
  if (!appState.sync.last_sync_at && !appState.sync.last_error) {
    bootSyncTimer = setTimeout(() => loadInitialState(true), 2500);
  }
}

function applyRolePermissions() {
  document.querySelectorAll('.can-mutate').forEach(el => { el.style.display = canMutate() ? '' : 'none'; });
  document.querySelectorAll('.admin-only').forEach(el => { el.style.display = isAdmin() ? '' : 'none'; });
}

function populateFilterDropdowns() {
  const items = appState.sync.items || [];
  const brSel = document.getElementById('branchFilter');
  const catSel = document.getElementById('categoryFilter');
  const curBr = brSel.value, curCat = catSel.value;
  const branches = [...new Set(items.map(i => i.branch).filter(Boolean))].sort();
  const cats = [...new Set(items.map(i => i.category).filter(Boolean))].sort();
  brSel.innerHTML = '<option value="">All Branches</option>' + branches.map(b => `<option value="${escapeHtml(b)}">${escapeHtml(b)}</option>`).join('');
  catSel.innerHTML = '<option value="">All Reasons</option>' + cats.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('');
  brSel.value = curBr;
  catSel.value = curCat;
}

function updateUI() {
  const { settings, sync } = appState;
  const c = sync.counts || {};

  // Auto-send label inside More menu
  document.getElementById('menuAutoLabel').textContent = settings.auto_send_enabled
    ? 'Auto-Send: ON (Switch to Manual)'
    : 'Auto-Send: OFF (Switch to Auto)';

  // Banners
  document.getElementById('setupPrompt').style.display = (!settings.has_sender_configured && canMutate()) ? 'flex' : 'none';
  const errEl = document.getElementById('errorBanner');
  const errMsg = sync.last_error ? ('Sync error: ' + sync.last_error) : (sync.last_warning || '');
  errEl.style.display = errMsg ? 'flex' : 'none';
  if (errMsg) errEl.textContent = errMsg;

  const autoTag = settings.auto_send_enabled ? ' · Auto-Send ON' : '';
  const srcTag = sync.sources ? ` · ${sync.sources}` : '';
  document.getElementById('lastSyncLabel').textContent = sync.last_sync_at
    ? `Last synced: ${sync.last_sync_at}${srcTag} · Auto-sync: ${settings.auto_sync_interval_minutes || 10}m${autoTag}`
    : (sync.last_error ? 'Sync failed — check error banner' : 'Syncing Google Sheet + PostgreSQL...');

  // Status counts (all 6 summary cards always visible)
  document.getElementById('countAll').textContent = c.total_rejected || 0;
  document.getElementById('countReady').textContent = c.ready_to_send || 0;
  document.getElementById('countWaiting').textContent = c.waiting_info || 0;
  document.getElementById('countSent').textContent = c.sent || 0;
  document.getElementById('countSkipped').textContent = c.skipped || 0;
  document.getElementById('countFailed').textContent = c.failed || 0;

  const readyCount = c.ready_to_send || 0;
  const navBadge = document.getElementById('navReadyBadge');
  navBadge.textContent = readyCount;
  navBadge.style.display = readyCount > 0 ? 'inline-block' : 'none';
  document.getElementById('sendAllLabel').textContent = readyCount > 0 ? `Send Ready Emails (${readyCount})` : 'Send Ready Emails';
  document.getElementById('sendAllBtn').disabled = readyCount === 0;

  renderTable();
}

async function toggleTestMode(isTest) {
  if (!canMutate()) return;
  await fetch(REJ_BASE + '/api/quick-toggle', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ dry_run: isTest }) });
  appState.settings.dry_run = isTest;
  updateUI();
  showToast(isTest ? 'Test Mode enabled — emails redirect to your address.' : 'Live Mode enabled — emails go to branches & CCs.', isTest ? 'info' : 'success');
}

async function toggleAutoModeFromMenu() {
  if (!canMutate()) return;
  const next = !appState.settings.auto_send_enabled;
  await fetch(REJ_BASE + '/api/quick-toggle', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ auto_send_enabled: next }) });
  appState.settings.auto_send_enabled = next;
  updateUI();
  showToast(next ? 'Auto-Send turned ON.' : 'Switched back to Manual review.');
}

/* ===================== FILTERING, SORTING & CLEAN 6-COL TABLE ===================== */
function setStatusFilter(st) {
  statusFilter = st;
  currentPage = 1;
  focusedRowIdx = -1;
  ['all', 'ready', 'waiting', 'sent', 'skipped', 'failed'].forEach(k => {
    const el = document.getElementById('pill-' + k);
    if (el) el.classList.toggle('active', k === st);
  });
  const sel = document.getElementById('statusSelect');
  if (sel) sel.value = st;
  renderTable();
}

function onFilterChange() {
  const srch = document.getElementById('searchInput');
  if (srch) srch.dataset.userTyped = '1';
  currentPage = 1;
  focusedRowIdx = -1;
  const hasFilters = !!(
    document.getElementById('branchFilter').value ||
    document.getElementById('categoryFilter').value ||
    document.getElementById('dateFrom').value ||
    document.getElementById('dateTo').value
  );
  document.getElementById('filterDot').classList.toggle('on', hasFilters);
  renderTable();
}

function clearFilters() {
  document.getElementById('searchInput').value = '';
  document.getElementById('branchFilter').value = '';
  document.getElementById('categoryFilter').value = '';
  document.getElementById('dateFrom').value = '';
  document.getElementById('dateTo').value = '';
  document.getElementById('filterDot').classList.remove('on');
  setStatusFilter('all');
}

function toggleSort(field) {
  if (sortField === field) sortDir = sortDir === 'asc' ? 'desc' : 'asc';
  else { sortField = field; sortDir = field === 'row_number' ? 'desc' : 'asc'; }
  renderTable();
}

function getFilteredSortedItems() {
  const q = (document.getElementById('searchInput').value || '').trim().toLowerCase();
  const br = document.getElementById('branchFilter').value;
  const cat = document.getElementById('categoryFilter').value;
  const dFrom = document.getElementById('dateFrom').value;
  const dTo = document.getElementById('dateTo').value;

  const list = (appState.sync.items || []).filter(it => {
    if (statusFilter === 'ready' && it.state !== 'ready') return false;
    if (statusFilter === 'waiting' && it.state !== 'waiting') return false;
    if (statusFilter === 'sent' && it.state !== 'sent') return false;
    if (statusFilter === 'failed' && it.state !== 'failed') return false;
    if (statusFilter === 'skipped' && !it.state.startsWith('skipped')) return false;
    if (br && it.branch !== br) return false;
    if (cat && it.category !== cat) return false;
    if (dFrom && it.submitted_date && it.submitted_date < dFrom) return false;
    if (dTo && it.submitted_date && it.submitted_date > dTo) return false;
    if (q) {
      const hay = `${it.claim_id} ${it.sr_no} ${it.osid} ${it.customer_name} ${it.branch} ${it.remarks} ${it.mobile} ${it.model}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  list.sort((a, b) => {
    const va = a[sortField] ?? '', vb = b[sortField] ?? '';
    if (typeof va === 'number' && typeof vb === 'number') return sortDir === 'asc' ? va - vb : vb - va;
    return sortDir === 'asc' ? String(va).localeCompare(String(vb)) : String(vb).localeCompare(String(va));
  });
  return list;
}

function formatAgePill(item) {
  const d = item.age_days || 0;
  const txt = d === 0 ? 'Today' : `${d}d`;
  const unsent = item.state === 'ready' || item.state === 'waiting' || item.state === 'failed';
  const cls = (unsent && d >= 7) ? 'age-red' : (unsent && d >= 3) ? 'age-amber' : 'age-ok';
  return `<span class="age-pill ${cls}" title="${d} day(s) since rejection">${txt}</span>`;
}

function renderTable() {
  const tbody = document.getElementById('claimsBody');
  filteredItemsCache = getFilteredSortedItems();

  ['customer_name', 'osid', 'category', 'state'].forEach(f => {
    const el = document.getElementById('sort-' + f);
    if (el) el.textContent = sortField === f ? (sortDir === 'asc' ? '↑' : '↓') : '';
  });

  const total = filteredItemsCache.length;
  const totalPages = Math.max(1, Math.ceil(total / pageSize));
  if (currentPage > totalPages) currentPage = totalPages;
  const start = (currentPage - 1) * pageSize;
  const pageItems = filteredItemsCache.slice(start, start + pageSize);

  document.getElementById('pagerInfo').textContent = total === 0
    ? 'Showing 0 claims'
    : `Showing ${start + 1}–${Math.min(start + pageSize, total)} of ${total} claims`;
  document.getElementById('pagerPageNum').textContent = `${currentPage} / ${totalPages}`;
  document.getElementById('btnPrevPage').disabled = currentPage <= 1;
  document.getElementById('btnNextPage').disabled = currentPage >= totalPages;
  renderPageNumbers(totalPages);

  if (pageItems.length === 0) {
    if (!appState.sync.last_sync_at && !appState.sync.last_error) {
      tbody.innerHTML = `<tr><td colspan="6"><div class="empty-state"><h3>Syncing Google Sheet...</h3><div>Loading rejected claims — this takes a few seconds on startup.</div></div></td></tr>`;
      updateBulkBar();
      return;
    }
    const heading = (statusFilter === 'ready' || statusFilter === 'waiting') ? 'Nothing waiting — all caught up' : 'No matching claims';
    tbody.innerHTML = `<tr><td colspan="6"><div class="empty-state"><h3>${heading}</h3><div>Adjust filters or click Sync to check for updates.</div></div></td></tr>`;
    updateBulkBar();
    return;
  }

  const allowMutate = canMutate();
  tbody.innerHTML = pageItems.map((item, idx) => {
    const unsent = item.state === 'ready' || item.state === 'waiting' || item.state === 'failed';
    const ageCls = (unsent && item.age_days >= 7) ? 'age-danger' : (unsent && item.age_days >= 3) ? 'age-warn' : '';
    const focusCls = idx === focusedRowIdx ? 'kbd-active' : '';
    const keyJs = JSON.stringify(item.dedup_key).replace(/"/g, '&quot;');
    const isSelected = selectedKeys.has(item.dedup_key);
    const selCls = isSelected ? 'row-selected' : '';
    const checked = isSelected ? 'checked' : '';

    // OSID cell (inline fix only when missing)
    const osidHtml = item.osid_missing
      ? (allowMutate
          ? `<div class="inline-osid">
               <input type="text" id="osid-${item.row_number}" placeholder="Enter OSID..." onclick="event.stopPropagation()" />
               <button class="btn-secondary btn-xs" onclick="event.stopPropagation(); saveInlineOsid(${keyJs}, ${item.row_number})">Save</button>
             </div>`
          : `<span style="color:var(--st-waiting);font-weight:600;">OSID missing</span>`)
      : `<div class="osid-code">${escapeHtml(item.osid)}</div>`;

    // Status badge + compact expandable recipients link
    let badge = '';
    if (item.state === 'sent') badge = `<span class="status-badge sb-sent">Sent</span>`;
    else if (item.state === 'failed') badge = `<span class="status-badge sb-failed" title="${escapeHtml(item.error_message)}">Failed</span>`;
    else if (item.state.startsWith('skipped')) badge = `<span class="status-badge sb-skipped">Skipped</span>`;
    else if (item.state === 'ready') badge = `<span class="status-badge sb-ready">Ready</span>`;
    else badge = `<span class="status-badge sb-waiting">Waiting</span>`;

    const rcptId = `rcpt-${item.row_number}-${idx}`;
    const statusSub = item.state === 'failed'
      ? `<div class="cell-secondary" style="color:var(--st-failed);max-width:165px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;" title="${escapeHtml(item.error_message)}">${escapeHtml(item.error_message)}</div>`
      : item.state === 'sent' && item.processed_at
        ? `<div class="status-time">${escapeHtml(item.processed_at.slice(0, 16))}</div>`
        : `<button class="rcpt-link" onclick="event.stopPropagation(); toggleRcpt('${rcptId}')">${item.to_emails.length} To · ${item.cc_emails.length} CC ▾</button>
           <div class="rcpt-popover" id="${rcptId}" onclick="event.stopPropagation()">
             <div><strong>To:</strong> ${escapeHtml(item.to_emails.join(', ') || 'None')}</div>
             <div style="margin-top:4px;"><strong>CC:</strong> ${escapeHtml(item.cc_emails.join(', ') || 'None')}</div>
           </div>`;

    // Clean, calm actions (Brand Orange strictly for Send / Retry!)
    const isDone = item.state === 'sent' || item.state.startsWith('skipped');
    const atts = item.attachments || [];
    const isPhysical = item.category === 'Physical Damage';
    let attachPillHtml = '';
    if (atts.length > 0) {
      attachPillHtml = `<button type="button" class="attach-chip" onclick="event.stopPropagation(); openPreview(${keyJs})" title="View or manage attached image(s)">&#128206; ${atts.length} photo${atts.length === 1 ? '' : 's'}</button>`;
    } else if (isPhysical && !isDone && allowMutate) {
      attachPillHtml = `<button type="button" class="attach-prompt-chip" onclick="event.stopPropagation(); openPreview(${keyJs})" title="Attach physical damage image before sending">+ Attach photo</button>`;
    }

    let actions = '';
    if (allowMutate && item.state === 'failed') {
      actions += `<button class="btn-send btn-xs" onclick="event.stopPropagation(); sendSingleClaim(${keyJs})">Retry</button>`;
    } else if (allowMutate && !isDone && item.ready) {
      actions += `<button class="btn-send btn-xs" onclick="event.stopPropagation(); sendSingleClaim(${keyJs})">Send</button>`;
    }
    actions += `<button class="btn-secondary btn-xs" onclick="event.stopPropagation(); openPreview(${keyJs})">Preview</button>`;
    if (allowMutate) {
      actions += !isDone
        ? `<button class="btn-secondary btn-xs btn-action-subtle" onclick="event.stopPropagation(); setClaimState(${keyJs}, 'skip')">Skip</button>`
        : `<button class="btn-secondary btn-xs btn-action-subtle" onclick="event.stopPropagation(); setClaimState(${keyJs}, 'reset')">Reset</button>`;
    }

    return `
      <tr class="${ageCls} ${focusCls} ${selCls}">
        <td class="col-select" data-label="Select"><input type="checkbox" ${checked} onclick="event.stopPropagation()" onchange="toggleRowSelect(${keyJs}, this.checked, this)" /></td>
        <td class="col-customer" data-label="Customer">
          <div class="cell-primary"><span class="customer-name-text">${escapeHtml(item.customer_name)}</span> ${formatAgePill(item)}</div>
          <div class="cell-secondary">${escapeHtml(item.branch || 'No branch')} - ${escapeHtml(item.mobile)}</div>
        </td>
        <td class="col-osid" data-label="OSID & SR">
          ${osidHtml}
          <div class="cell-secondary mono nowrap">SR ${escapeHtml(item.sr_no)} &middot; ${escapeHtml(item.submitted_date || '')}</div>
        </td>
        <td class="col-reason" data-label="Reason">
          <div class="reason-tags-row"><span class="cat-tag">${escapeHtml(item.category)}</span>${attachPillHtml}</div>
          <div class="reason-truncate" title="${escapeHtml(item.formatted_reason)}">${escapeHtml(item.remarks || '—')}</div>
        </td>
        <td class="col-status" data-label="Status">
          <div class="status-stack">
            ${badge}
            ${statusSub}
          </div>
        </td>
        <td class="col-actions" data-label="Actions"><div class="row-actions">${actions}</div></td>
      </tr>
    `;
  }).join('');

  updateBulkBar();
}

function toggleRcpt(id) {
  const el = document.getElementById(id);
  if (el) el.classList.toggle('open');
}
function changePageSize(v) { pageSize = parseInt(v, 10) || 25; currentPage = 1; renderTable(); }
function goPage(d) { currentPage = Math.max(1, currentPage + d); focusedRowIdx = -1; renderTable(); }
function goToPage(p) { currentPage = Math.max(1, p); focusedRowIdx = -1; renderTable(); }
function renderPageNumbers(totalPages) {
  const wrap = document.getElementById('pagerNumbers');
  if (!wrap) return;
  const pages = [];
  if (totalPages <= 7) {
    for (let i = 1; i <= totalPages; i++) pages.push(i);
  } else {
    pages.push(1);
    if (currentPage > 3) pages.push('...');
    const lo = Math.max(2, currentPage - 1);
    const hi = Math.min(totalPages - 1, currentPage + 1);
    for (let i = lo; i <= hi; i++) pages.push(i);
    if (currentPage < totalPages - 2) pages.push('...');
    pages.push(totalPages);
  }
  wrap.innerHTML = pages.map(p => p === '...'
    ? '<span class="page-ellipsis">&hellip;</span>'
    : `<button class="page-btn${p === currentPage ? ' active' : ''}" onclick="goToPage(${p})">${p}</button>`
  ).join('');
}

/* ===================== BULK SELECT ===================== */
function toggleRowSelect(key, checked, el) {
  if (checked) selectedKeys.add(key); else selectedKeys.delete(key);
  if (el) {
    const tr = el.closest('tr');
    if (tr) tr.classList.toggle('row-selected', checked);
  }
  updateBulkBar();
}
function toggleSelectAll(checked) {
  const start = (currentPage - 1) * pageSize;
  filteredItemsCache.slice(start, start + pageSize).forEach(i => { if (checked) selectedKeys.add(i.dedup_key); else selectedKeys.delete(i.dedup_key); });
  renderTable();
}
function clearSelection() { selectedKeys.clear(); document.getElementById('chkSelectAll').checked = false; renderTable(); }
function updateBulkBar() {
  const n = selectedKeys.size;
  document.getElementById('bulkBar').classList.toggle('open', n > 0);
  document.getElementById('bulkCountLabel').textContent = `${n} claim${n === 1 ? '' : 's'} selected`;
}

/* ===================== INLINE OSID FIX ===================== */
async function saveInlineOsid(dedupKey, rowNum) {
  const input = document.getElementById('osid-' + rowNum);
  const val = (input ? input.value : '').trim();
  if (!val) { showToast('Enter an OSID first.', 'error'); return; }
  const res = await fetch(REJ_BASE + '/api/override-osid', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ dedup_key: dedupKey, osid: val }) });
  const data = await res.json();
  if (!data.ok) { showToast(data.error, 'error'); return; }
  appState.sync = data.sync;
  updateUI();
  showToast(`OSID ${val} saved — row is now Ready.`, 'success');
}

/* ===================== SYNC & EXPORT ===================== */
async function syncNow() {
  const btn = document.getElementById('syncBtn');
  btn.disabled = true;
  btn.innerHTML = '<span class="spinner"></span> Syncing';
  try {
    const res = await fetch(REJ_BASE + '/api/sync', { method: 'POST' });
    const data = await res.json();
    appState.sync = data.sync;
    populateFilterDropdowns();
    updateUI();
    showToast(data.ok ? 'Google Sheet & PostgreSQL synced.' : data.sync.last_error, data.ok ? 'success' : 'error');
  } finally {
    btn.disabled = false;
    btn.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 12a9 9 0 1 1-2.64-6.36"/><path d="M21 3v6h-6"/></svg> Sync';
  }
}

function exportFiltered(fmt) {
  const params = new URLSearchParams({
    format: fmt,
    status: statusFilter,
    branch: document.getElementById('branchFilter').value,
    category: document.getElementById('categoryFilter').value,
    q: document.getElementById('searchInput').value.trim(),
    date_from: document.getElementById('dateFrom').value,
    date_to: document.getElementById('dateTo').value,
  });
  window.location.href = REJ_BASE + '/api/export?' + params.toString();
}

/* ===================== SAFE SEND ===================== */
function openSendAllConfirm() {
  const ready = (appState.sync.items || []).filter(i => i.state === 'ready');
  if (!ready.length) { showToast('No Ready claims to send.'); return; }
  openConfirmModal(ready);
}
function openBulkSendConfirm() {
  const chosen = (appState.sync.items || []).filter(i => selectedKeys.has(i.dedup_key) && (i.state === 'ready' || i.state === 'failed'));
  if (!chosen.length) { showToast('Select Ready or Failed rows to send.', 'error'); return; }
  openConfirmModal(chosen);
}
function openConfirmModal(claims) {
  confirmPendingKeys = claims.map(c => c.dedup_key);
  const branches = new Set(claims.map(c => c.branch).filter(Boolean));
  const missingPhotoPhysical = claims.filter(c => c.category === 'Physical Damage' && !(c.attachments && c.attachments.length));
  document.getElementById('confirmTitle').textContent = 'Confirm Send';
  document.getElementById('confirmSubtitle').textContent = `Send ${claims.length} email${claims.length === 1 ? '' : 's'} to ${branches.size} branch${branches.size === 1 ? '' : 'es'}?`;
  const alertEl = document.getElementById('confirmModeAlert');
  if (missingPhotoPhysical.length > 0) {
    alertEl.style.display = 'flex';
    alertEl.innerHTML = `<span><strong>Heads up:</strong> ${missingPhotoPhysical.length} Physical Damage claim${missingPhotoPhysical.length === 1 ? ' has' : 's have'} no photo attached yet. Click Cancel and open Preview to attach photo(s), or confirm to send without photos.</span>`;
  } else {
    alertEl.style.display = 'none';
  }
  document.getElementById('confirmList').innerHTML = claims.map(c => {
    const cnt = (c.attachments || []).length;
    const tag = cnt > 0
      ? `<span class="confirm-att-tag">&#128206; ${cnt} photo${cnt === 1 ? '' : 's'}</span>`
      : (c.category === 'Physical Damage' ? '<span class="confirm-warn-tag">No photo</span>' : '');
    return `
      <div class="confirm-item">
        <div><strong>${escapeHtml(c.customer_name)}</strong> <span class="mono" style="color:var(--muted);">${escapeHtml(c.osid)}</span>${tag}</div>
        <div style="color:var(--muted);">${escapeHtml(c.branch)}</div>
      </div>
    `;
  }).join('');
  document.getElementById('confirmModal').classList.add('open');
}
function closeConfirm() { document.getElementById('confirmModal').classList.remove('open'); }

function sendSingleClaim(dedupKey) {
  const claim = (appState.sync.items || []).find(i => i.dedup_key === dedupKey);
  if (claim && claim.category === 'Physical Damage' && !(claim.attachments && claim.attachments.length)) {
    showToast('Physical Damage claim — attach damage photo(s) below before sending.', 'info', 4800);
    openPreview(dedupKey);
    return;
  }
  queueSingleSend(dedupKey);
}

async function executeConfirmedSend() {
  closeConfirm();
  const res = await fetch(REJ_BASE + '/api/queue-send', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ dedup_keys: confirmPendingKeys }) });
  const data = await res.json();
  if (!data.ok) { showToast(data.error, 'error', 6000); return; }
  clearSelection();
  showUndoToast(data.job_id, data.summary, data.delay_seconds, data.is_test_mode);
}

async function queueSingleSend(dedupKey, overrides = {}, testOnly = false) {
  const res = await fetch(REJ_BASE + '/api/queue-send', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ dedup_key: dedupKey, test_only: testOnly, ...overrides }) });
  const data = await res.json();
  if (!data.ok) { showToast(data.error, 'error', 6000); return false; }
  if (data.status === 'completed') {
    const r = (data.results || [])[0] || {};
    showToast(r.message || 'Done.', r.ok ? 'success' : 'error', 5000);
    await loadInitialState();
    return r.ok;
  }
  showUndoToast(data.job_id, data.summary, data.delay_seconds, data.is_test_mode);
  return true;
}

async function bulkSkipSelected() {
  const keys = [...selectedKeys];
  if (!keys.length) return;
  const res = await fetch(REJ_BASE + '/api/bulk-skip', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ dedup_keys: keys }) });
  const data = await res.json();
  clearSelection();
  appState.sync = data.sync;
  updateUI();
  showToast(`Skipped ${data.count} claim(s).`);
}

async function markHistorical() {
  if (!confirm('Mark all currently unsent rows as historical (skipped)?')) return;
  const res = await fetch(REJ_BASE + '/api/mark-historical', { method: 'POST' });
  const data = await res.json();
  appState.sync = data.sync;
  updateUI();
  showToast(`Marked ${data.marked_count} row(s) as historical.`, 'success');
}

async function setClaimState(dedupKey, action) {
  const res = await fetch(REJ_BASE + '/api/set-claim-state', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ dedup_key: dedupKey, action }) });
  const data = await res.json();
  appState.sync = data.sync;
  updateUI();
}

/* ===================== PREVIEW & EDIT MODAL (+ IMAGE ATTACHMENTS) ===================== */
function formatFileSize(bytes) {
  if (!bytes || bytes < 1024) return `${bytes || 0} B`;
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function renderPreviewAttachments(atts) {
  previewAttachments = atts || [];
  const box = document.getElementById('previewAttachBox');
  const grid = document.getElementById('previewAttachmentsGrid');
  const countEl = document.getElementById('previewAttachCount');
  const alertEl = document.getElementById('previewPhotoAlert');
  const isPhysical = previewClaimCategory === 'Physical Damage';

  if (box) box.classList.toggle('is-physical', isPhysical);
  if (countEl) {
    countEl.textContent = previewAttachments.length;
    countEl.classList.toggle('has-files', previewAttachments.length > 0);
  }
  if (alertEl) {
    alertEl.style.display = (isPhysical && previewAttachments.length === 0) ? 'block' : 'none';
  }
  if (!grid) return;

  const allowMutate = canMutate();
  grid.innerHTML = previewAttachments.map(a => `
    <div class="attach-thumb">
      <a href="${escapeHtml(a.url)}" target="_blank" title="Open full image">
        <img src="${escapeHtml(a.url)}" alt="${escapeHtml(a.original_name)}" loading="lazy" />
      </a>
      <div class="attach-thumb-meta">
        <div class="attach-thumb-name" title="${escapeHtml(a.original_name)}">${escapeHtml(a.original_name)}</div>
        <div class="attach-thumb-size">${formatFileSize(a.size_bytes)}</div>
      </div>
      ${allowMutate ? `<button type="button" class="attach-remove" onclick="deleteAttachment(${a.id})" title="Remove image">&times;</button>` : ''}
    </div>
  `).join('');
}

function syncLocalAttachments(dedupKey, atts) {
  (appState.sync.items || []).forEach(it => {
    if (it.dedup_key === dedupKey) it.attachments = atts;
  });
  renderTable();
}

async function uploadPreviewFiles(fileList) {
  if (!previewDedupKey || !fileList || !fileList.length) return;
  const fd = new FormData();
  fd.append('dedup_key', previewDedupKey);
  for (const f of fileList) fd.append('files', f);

  const dz = document.getElementById('previewDropzone');
  if (dz) dz.style.opacity = '0.6';
  try {
    const res = await fetch(REJ_BASE + '/api/attachments', { method: 'POST', body: fd });
    const data = await res.json();
    if (!data.ok) { showToast(data.error || 'Upload failed.', 'error', 5500); return; }
    renderPreviewAttachments(data.attachments || []);
    syncLocalAttachments(previewDedupKey, data.attachments || []);
    showToast(`Attached ${fileList.length} image${fileList.length === 1 ? '' : 's'} to this email.`, 'success');
  } catch (err) {
    showToast('Failed to upload image: ' + err.message, 'error');
  } finally {
    if (dz) dz.style.opacity = '';
  }
}

async function deleteAttachment(attId) {
  if (!previewDedupKey) return;
  const res = await fetch(`${REJ_BASE}/api/attachments/${attId}`, { method: 'DELETE' });
  const data = await res.json();
  if (!data.ok) { showToast(data.error || 'Could not remove image.', 'error'); return; }
  renderPreviewAttachments(data.attachments || []);
  syncLocalAttachments(previewDedupKey, data.attachments || []);
  showToast('Image attachment removed.');
}

(function initAttachmentDropAndPaste() {
  const dz = document.getElementById('previewDropzone');
  if (dz) {
    ['dragenter', 'dragover'].forEach(evt => dz.addEventListener(evt, e => {
      e.preventDefault(); e.stopPropagation(); dz.classList.add('drag-over');
    }));
    ['dragleave', 'drop'].forEach(evt => dz.addEventListener(evt, e => {
      e.preventDefault(); e.stopPropagation(); dz.classList.remove('drag-over');
    }));
    dz.addEventListener('drop', e => {
      const files = e.dataTransfer && e.dataTransfer.files;
      if (files && files.length) uploadPreviewFiles(files);
    });
  }
  document.addEventListener('paste', e => {
    const modal = document.getElementById('previewModal');
    if (!modal || !modal.classList.contains('open') || !previewDedupKey || !canMutate()) return;
    const items = (e.clipboardData && e.clipboardData.items) || [];
    const pastedImages = [];
    for (const item of items) {
      if (item.type && item.type.startsWith('image/')) {
        const f = item.getAsFile();
        if (f) pastedImages.push(f);
      }
    }
    if (pastedImages.length > 0) {
      e.preventDefault();
      uploadPreviewFiles(pastedImages);
    }
  });
})();

async function openPreview(dedupKey) {
  previewDedupKey = dedupKey;
  const claim = (appState.sync.items || []).find(i => i.dedup_key === dedupKey);
  const res = await fetch(REJ_BASE + '/api/preview', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ dedup_key: dedupKey }) });
  const data = await res.json();
  if (!data.ok) { showToast(data.error, 'error'); return; }

  previewClaimCategory = data.category || (claim ? claim.category : '');
  renderPreviewAttachments(data.attachments || (claim ? claim.attachments : []) || []);

  document.getElementById('previewMetaStrip').textContent = claim
    ? decodeHtmlEntities(`Row #${claim.row_number} · Claim ${claim.claim_id || '—'} · Model: ${claim.model} · Serial: ${claim.serial}`)
    : '';
  document.getElementById('prevSubjectInput').value = decodeHtmlEntities(data.subject || '');
  document.getElementById('prevToInput').value = (data.to || []).join(', ');
  document.getElementById('prevCcInput').value = (data.cc || []).join(', ');
  document.getElementById('prevReasonInput').value = decodeHtmlEntities(data.formatted_reason || '');
  document.getElementById('prevRawRemarks').textContent = decodeHtmlEntities(`Sheet remarks: ${data.raw_remarks}`);
  previewBaseHtml = (data.html_body || '').replace(/&amp;(#x27;|#39;|apos;)/gi, '&$1');
  previewOrigReason = data.formatted_reason || '';
  document.getElementById('prevHtml').innerHTML = previewBaseHtml;

  const warn = document.getElementById('previewWarnings');
  warn.style.display = (data.missing_reasons && data.missing_reasons.length) ? 'flex' : 'none';
  if (data.missing_reasons && data.missing_reasons.length) warn.textContent = data.missing_reasons.join('; ');
  document.getElementById('previewModal').classList.add('open');
}
function closePreview() { document.getElementById('previewModal').classList.remove('open'); }
function refreshPreviewReason() {
  const edited = document.getElementById('prevReasonInput').value;
  const origEsc = escapeHtml(previewOrigReason).replace(/\r?\n/g, '<br>');
  const newEsc = escapeHtml(edited).replace(/\r?\n/g, '<br>');
  document.getElementById('prevHtml').innerHTML = previewBaseHtml.replace(origEsc, newEsc);
}
async function sendFromPreview() {
  if (!previewDedupKey) return;
  const overrides = {
    custom_subject: document.getElementById('prevSubjectInput').value.trim(),
    custom_to: document.getElementById('prevToInput').value.trim(),
    custom_cc: document.getElementById('prevCcInput').value.trim(),
    custom_reason: document.getElementById('prevReasonInput').value.trim(),
  };
  const ok = await queueSingleSend(previewDedupKey, overrides, false);
  if (ok) closePreview();
}

/* ===================== REPORTS, AUDIT, BRANCHES, TEMPLATES ===================== */
function renderBars(id, list) {
  const el = document.getElementById(id);
  if (!list || !list.length) { el.innerHTML = '<div class="cell-secondary">No data yet.</div>'; return; }
  const max = Math.max(...list.map(x => x.count), 1);
  el.innerHTML = list.map(x => `
    <div class="bar-row">
      <div class="bar-meta"><span>${escapeHtml(x.label)}</span><strong>${x.count}</strong></div>
      <div class="bar-track"><div class="bar-fill" style="width:${Math.round((x.count / max) * 100)}%"></div></div>
    </div>
  `).join('');
}

async function loadReports() {
  const data = await (await fetch(REJ_BASE + '/api/reports')).json();
  if (!data.ok) return;
  document.getElementById('repTotal').textContent = data.total;
  document.getElementById('repAvgTime').textContent = data.avg_turnaround_hours != null ? `${data.avg_turnaround_hours} hrs` : '—';
  document.getElementById('repTopBranch').textContent = data.by_branch[0] ? `${data.by_branch[0].label} (${data.by_branch[0].count})` : '—';
  document.getElementById('repTopReason').textContent = data.by_category[0] ? `${data.by_category[0].label} (${data.by_category[0].count})` : '—';
  renderBars('repByBranch', data.by_branch);
  renderBars('repByCategory', data.by_category);
  renderBars('repByWeek', data.by_week);
}

function formatDisplayDate(isoStr) {
  if (!isoStr) return '—';
  const m = String(isoStr).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : isoStr;
}

async function loadAuditLogs() {
  const params = new URLSearchParams({
    q: (document.getElementById('auditSearch').value || '').trim(),
    date_from: document.getElementById('auditDateFrom').value || '',
    date_to: document.getElementById('auditDateTo').value || '',
    status: document.getElementById('auditStatusFilter').value || '',
  });
  const data = await (await fetch(REJ_BASE + '/api/audit-logs?' + params.toString())).json();
  const tbody = document.getElementById('auditBody');
  if (!data.logs || !data.logs.length) {
    tbody.innerHTML = '<tr><td colspan="7" style="text-align:center;padding:30px;color:var(--muted);">No logs found for the selected date/filter.</td></tr>';
    return;
  }
  tbody.innerHTML = data.logs.map(lg => {
    const cls = lg.status === 'sent' ? 'sb-sent' : lg.status === 'failed' ? 'sb-failed' : 'sb-waiting';
    return `
      <tr>
        <td class="mono nowrap">${escapeHtml(lg.created_at)}</td>
        <td class="mono nowrap" style="font-weight:700;">${escapeHtml(formatDisplayDate(lg.settled_date))}</td>
        <td><span class="status-badge ${cls}">${escapeHtml(lg.status)}</span></td>
        <td><strong>${escapeHtml(lg.customer_name)}</strong><div class="cell-secondary mono">${escapeHtml(lg.customer_mobile || '—')}</div></td>
        <td>${escapeHtml(lg.branch)}</td>
        <td style="font-size:12px;max-width:260px;">${escapeHtml(lg.recipients_to)}${lg.error_message ? `<div style="color:var(--st-failed);margin-top:2px;">${escapeHtml(lg.error_message)}</div>` : ''}</td>
        <td>${escapeHtml(lg.sent_by || 'system')}</td>
      </tr>
    `;
  }).join('');
}

function clearAuditFilters() {
  document.getElementById('auditSearch').value = '';
  document.getElementById('auditDateFrom').value = '';
  document.getElementById('auditDateTo').value = '';
  document.getElementById('auditStatusFilter').value = '';
  loadAuditLogs();
}

async function loadBranches() {
  const data = await (await fetch(REJ_BASE + '/api/branches')).json();
  branchesCache = data.branches || [];
  renderBranchesTable();
}

function renderBranchesTable() {
  const q = (document.getElementById('branchSearch').value || '').trim().toLowerCase();
  const list = branchesCache.filter(b => !q || JSON.stringify(b).toLowerCase().includes(q));
  const adm = isAdmin();
  document.getElementById('branchesBody').innerHTML = list.map(b => {
    const isFut = b.branch_name.toUpperCase().includes('FUTURE');
    const toList = isFut ? [b.email, b.service_coordinator_email, b.abm_operation_email].filter(Boolean) : [b.email].filter(Boolean);
    const bJson = JSON.stringify(b).replace(/"/g, '&quot;');
    return `
      <tr>
        <td><strong>${escapeHtml(b.branch_name)}</strong></td>
        <td><span class="cat-tag">${isFut ? 'Future · 3 To' : 'Normal · 1 To'}</span></td>
        <td style="font-size:12px;">${toList.map(escapeHtml).join('<br>') || '—'}</td>
        <td style="font-size:12px;"><strong>${escapeHtml(b.rbm)}</strong><div class="cell-secondary">${escapeHtml(b.rbm_email)}</div></td>
        <td style="font-size:12px;"><strong>${escapeHtml(b.bdm)}</strong><div class="cell-secondary">${escapeHtml(b.bdm_email)}</div></td>
        ${adm ? `<td style="text-align:right;white-space:nowrap;"><button class="btn-secondary btn-xs" onclick="openBranchModal(${bJson})">Edit</button> <button class="btn-danger-soft btn-xs" onclick="deleteBranch(${JSON.stringify(b.branch_name).replace(/"/g, '&quot;')})">Delete</button></td>` : ''}
      </tr>
    `;
  }).join('');
}

function openBranchModal(rec) {
  document.getElementById('branchModalTitle').textContent = rec ? 'Edit Branch' : 'Add Branch';
  document.getElementById('b_orig_name').value = rec ? rec.branch_name : '';
  document.getElementById('b_branch_name').value = rec ? rec.branch_name : '';
  document.getElementById('b_email').value = rec ? rec.email : '';
  document.getElementById('b_sc_email').value = rec ? rec.service_coordinator_email : '';
  document.getElementById('b_abm_email').value = rec ? rec.abm_operation_email : '';
  document.getElementById('b_rbm').value = rec ? rec.rbm : '';
  document.getElementById('b_rbm_email').value = rec ? rec.rbm_email : '';
  document.getElementById('b_bdm').value = rec ? rec.bdm : '';
  document.getElementById('b_bdm_email').value = rec ? rec.bdm_email : '';
  document.getElementById('branchModal').classList.add('open');
}
function closeBranchModal() { document.getElementById('branchModal').classList.remove('open'); }
async function saveBranch() {
  const payload = {
    original_branch_name: document.getElementById('b_orig_name').value,
    branch_name: document.getElementById('b_branch_name').value.trim(),
    email: document.getElementById('b_email').value.trim(),
    service_coordinator_email: document.getElementById('b_sc_email').value.trim(),
    abm_operation_email: document.getElementById('b_abm_email').value.trim(),
    rbm: document.getElementById('b_rbm').value.trim(),
    rbm_email: document.getElementById('b_rbm_email').value.trim(),
    bdm: document.getElementById('b_bdm').value.trim(),
    bdm_email: document.getElementById('b_bdm_email').value.trim(),
  };
  const data = await (await fetch(REJ_BASE + '/api/branches', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) })).json();
  if (!data.ok) { showToast(data.error, 'error'); return; }
  branchesCache = data.branches; renderBranchesTable(); closeBranchModal();
  showToast('Branch saved.', 'success');
}
async function deleteBranch(name) {
  if (!confirm(`Delete "${name}"?`)) return;
  const data = await (await fetch(REJ_BASE + '/api/branches', { method: 'DELETE', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ branch_name: name }) })).json();
  if (data.ok) { branchesCache = data.branches; renderBranchesTable(); showToast('Branch removed.'); }
}

async function loadTemplates() {
  const data = await (await fetch(REJ_BASE + '/api/templates')).json();
  if (!data.ok) return;
  document.getElementById('tplSubject').value = data.template.subject_tpl;
  document.getElementById('tplBody').value = data.template.body_tpl;
  document.getElementById('tplClaimLink').value = data.claim_link_template || '';
  document.getElementById('categoryRulesList').innerHTML = (data.categories || []).map(cat => `
    <div class="field">
      <label>${escapeHtml(cat)}</label>
      <input type="text" class="cat-rule-input" data-cat="${escapeHtml(cat)}" value="${escapeHtml((data.category_rules || {})[cat] || '')}" placeholder="Extra CC email(s), optional" />
    </div>
  `).join('');
}
async function saveTemplatesAndRules() {
  const category_rules = {};
  document.querySelectorAll('.cat-rule-input').forEach(i => { category_rules[i.dataset.cat] = i.value.trim(); });
  const data = await (await fetch(REJ_BASE + '/api/templates', {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      subject_tpl: document.getElementById('tplSubject').value,
      body_tpl: document.getElementById('tplBody').value,
      claim_link_template: document.getElementById('tplClaimLink').value.trim(),
      category_rules,
    })
  })).json();
  if (!data.ok) { showToast(data.error, 'error'); return; }
  showToast('Template & rules saved.', 'success');
  await loadInitialState();
}

/* ===================== SETTINGS & USERS ===================== */
function openSettings() {
  const s = appState.settings;
  ['gmail_relay_url', 'sender_email', 'sender_name', 'main_sheet_url', 'details_sheet_url', 'always_cc_emails', 'min_submitted_date', 'auto_sync_interval_minutes', 'undo_delay_seconds'].forEach(k => {
    const el = document.getElementById('s_' + k);
    if (el) el.value = s[k] ?? '';
  });
  document.getElementById('envPwdBadge').textContent = s.env_password_configured ? 'Loaded from .env' : 'Not set (using Relay URL)';
  document.getElementById('settingsModal').classList.add('open');
}
function closeSettings() { document.getElementById('settingsModal').classList.remove('open'); }
async function saveSettings() {
  const btn = document.querySelector('#settingsModal .modal-footer .btn-send');
  const origText = btn ? btn.textContent : 'Save Settings';
  if (btn) { btn.disabled = true; btn.textContent = 'Saving...'; }
  try {
    const payload = {
      gmail_relay_url: document.getElementById('s_gmail_relay_url').value.trim(),
      sender_email: document.getElementById('s_sender_email').value.trim(),
      sender_name: document.getElementById('s_sender_name').value.trim(),
      main_sheet_url: document.getElementById('s_main_sheet_url').value.trim(),
      details_sheet_url: document.getElementById('s_details_sheet_url').value.trim(),
      always_cc_emails: document.getElementById('s_always_cc_emails').value.trim(),
      min_submitted_date: document.getElementById('s_min_submitted_date').value.trim(),
      auto_sync_interval_minutes: parseInt(document.getElementById('s_auto_sync_interval_minutes').value || '10', 10),
      undo_delay_seconds: parseInt(document.getElementById('s_undo_delay_seconds').value || '10', 10),
    };
    const res = await fetch(REJ_BASE + '/api/settings', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    if (res.status === 401) { window.location.href = '/login'; return; }
    const text = await res.text();
    let data = {};
    try { data = JSON.parse(text); } catch (_) {
      showToast(`Server error (${res.status}) while saving settings. Please try again.`, 'error', 6000);
      return;
    }
    if (!res.ok || !data.ok) {
      showToast(data.error || `Failed to save settings (HTTP ${res.status}).`, 'error', 6000);
      return;
    }
    if (data.settings) appState.settings = data.settings;
    closeSettings();
    updateUI();
    showToast('Settings saved successfully.', 'success');
    loadInitialState(true);
  } catch (err) {
    showToast('Network error saving settings: ' + err.message, 'error', 6000);
  } finally {
    if (btn) { btn.disabled = false; btn.textContent = origText; }
  }
}
async function testSmtp() {
  showToast('Sending test email...');
  const data = await (await fetch(REJ_BASE + '/api/test-smtp', {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      gmail_relay_url: document.getElementById('s_gmail_relay_url').value.trim(),
      sender_email: document.getElementById('s_sender_email').value.trim(),
      sender_name: document.getElementById('s_sender_name').value.trim(),
      test_recipient_email: document.getElementById('s_sender_email').value.trim(),
    })
  })).json();
  showToast(data.ok ? data.message : data.error, data.ok ? 'success' : 'error', 6000);
}
async function copyRelayCode() {
  const data = await (await fetch(REJ_BASE + '/api/relay-code')).json();
  if (!data.ok) { showToast(data.error, 'error'); return; }
  await navigator.clipboard.writeText(data.code);
  showToast('Relay script copied!', 'success');
}
async function loadUsersList() {
  const data = await (await fetch(REJ_BASE + '/api/users')).json();
  if (!data.ok) return;
  document.getElementById('usersListWrap').innerHTML = (data.users || []).map(u => `
    <div style="display:flex;justify-content:space-between;align-items:center;padding:6px 0;border-bottom:1px solid var(--border);font-size:12.5px;">
      <div><strong>${escapeHtml(u.username)}</strong> <span class="cell-secondary" style="display:inline;margin-left:4px;">${escapeHtml(u.full_name)} · ${escapeHtml(u.role)}</span></div>
      ${u.id !== appState.user.id ? `<button class="btn-danger-soft btn-xs" onclick="deleteUser(${u.id})">Remove</button>` : '<span class="cell-secondary">Current</span>'}
    </div>
  `).join('');
}
async function saveUser() {
  const data = await (await fetch(REJ_BASE + '/api/users', {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      username: document.getElementById('u_username').value.trim(),
      full_name: document.getElementById('u_fullname').value.trim(),
      role: document.getElementById('u_role').value,
      password: document.getElementById('u_password').value,
    })
  })).json();
  if (!data.ok) { showToast(data.error, 'error'); return; }
  ['u_username', 'u_fullname', 'u_password'].forEach(id => document.getElementById(id).value = '');
  showToast('User saved.', 'success'); loadUsersList();
}
async function deleteUser(uid) {
  if (!confirm('Remove this user?')) return;
  await fetch(REJ_BASE + '/api/users', { method: 'DELETE', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ id: uid }) });
  loadUsersList();
}

/* ===================== KEYBOARD SHORTCUTS ===================== */
document.addEventListener('keydown', (e) => {
  const tag = (e.target.tagName || '').toLowerCase();
  const inInput = tag === 'input' || tag === 'textarea' || tag === 'select';
  if (e.key === 'Escape') { closeConfirm(); closePreview(); closeBranchModal(); closeSettings(); closePopovers(); return; }
  if (inInput) return;
  if (e.key === '/') {
    e.preventDefault();
    const srch = document.getElementById('searchInput');
    if (srch) { srch.removeAttribute('readonly'); srch.focus(); }
    return;
  }

  const start = (currentPage - 1) * pageSize;
  const pageItems = filteredItemsCache.slice(start, start + pageSize);
  if (!pageItems.length) return;
  if (e.key === 'ArrowDown') { e.preventDefault(); focusedRowIdx = Math.min(pageItems.length - 1, focusedRowIdx + 1); renderTable(); }
  else if (e.key === 'ArrowUp') { e.preventDefault(); focusedRowIdx = Math.max(0, focusedRowIdx - 1); renderTable(); }
  else if (e.key.toLowerCase() === 'p' && focusedRowIdx >= 0) { e.preventDefault(); openPreview(pageItems[focusedRowIdx].dedup_key); }
  else if (e.key.toLowerCase() === 's' && focusedRowIdx >= 0 && canMutate()) {
    e.preventDefault();
    const cur = pageItems[focusedRowIdx];
    if (cur && (cur.state === 'ready' || cur.state === 'failed')) openConfirmModal([cur]);
  }
});

initTheme();
clearAutofilledSearches();
window.addEventListener('pageshow', () => { clearAutofilledSearches(); renderTable(); });
setTimeout(clearAutofilledSearches, 250);
loadInitialState();
setInterval(() => { loadInitialState(true); }, 60000);

/* ==========================================================================
   K K Enterprise — Credit Card & QR Ledger (Static + Excel + Google Sheets)
   ========================================================================== */

(function () {
    'use strict';

    // ------------------------------------------------------------------
    // Storage Keys & Defaults
    // ------------------------------------------------------------------
    const KEYS = {
        ACCOUNTS: 'kk_ledger_accounts_v1',
        TRANSACTIONS: 'kk_ledger_transactions_v1',
        AUTH_USER: 'kk_ledger_auth_user_v1',
        SESSION: 'kk_ledger_session_v1',
        SYNC_URL: 'kk_ledger_sync_url_v1'
    };

    const DEFAULT_USER = { username: 'kano', password: 'Kano@1010', full_name: 'Kano' };

    const SEED_ACCOUNTS = [
        { id: 1, person_name: 'Person 1 - HDFC QR', qr_label: 'person1@okhdfcbank', phone: '9876543210', qr_image: '', opening_balance: 0, is_active: 1 },
        { id: 2, person_name: 'Person 2 - SBI QR', qr_label: 'person2@oksbi', phone: '9876543211', qr_image: '', opening_balance: 0, is_active: 1 },
        { id: 3, person_name: 'Person 3 - ICICI QR', qr_label: 'person3@okicici', phone: '9876543212', qr_image: '', opening_balance: 0, is_active: 1 },
        { id: 4, person_name: 'Person 4 - Kotak QR', qr_label: 'person4@kotak', phone: '9876543213', qr_image: '', opening_balance: 0, is_active: 1 },
        { id: 5, person_name: 'Person 5 - Canara QR', qr_label: 'person5@cnrb', phone: '9876543214', qr_image: '', opening_balance: 0, is_active: 1 },
        { id: 6, person_name: 'Person 6 - Axis QR', qr_label: 'person6@okaxis', phone: '9876543215', qr_image: '', opening_balance: 0, is_active: 1 }
    ];

    // ------------------------------------------------------------------
    // App State
    // ------------------------------------------------------------------
    let state = {
        accounts: [],
        transactions: [],
        currentView: 'dashboard',
        selectedDate: getTodayStr(),
        selectedMonth: getTodayStr().slice(0, 7),
        filters: {
            account_id: '',
            type: '',
            card_tag: '',
            start_date: '',
            end_date: '',
            search: ''
        }
    };

    // Bootstrap Modal instances
    let modals = {};

    // ------------------------------------------------------------------
    // Utility Helpers
    // ------------------------------------------------------------------
    function getTodayStr() {
        const now = new Date();
        const y = now.getFullYear();
        const m = String(now.getMonth() + 1).padStart(2, '0');
        const d = String(now.getDate()).padStart(2, '0');
        return `${y}-${m}-${d}`;
    }

    function addDays(dateStr, delta) {
        const parts = dateStr.split('-').map(Number);
        const dt = new Date(parts[0], parts[1] - 1, parts[2] + delta);
        const y = dt.getFullYear();
        const m = String(dt.getMonth() + 1).padStart(2, '0');
        const d = String(dt.getDate()).padStart(2, '0');
        return `${y}-${m}-${d}`;
    }

    function addMonths(monthStr, delta) {
        const parts = monthStr.split('-').map(Number);
        const dt = new Date(parts[0], parts[1] - 1 + delta, 1);
        const y = dt.getFullYear();
        const m = String(dt.getMonth() + 1).padStart(2, '0');
        return `${y}-${m}`;
    }

    function getMonthEnd(monthStr) {
        const parts = monthStr.split('-').map(Number);
        const dt = new Date(parts[0], parts[1], 0);
        const y = dt.getFullYear();
        const m = String(dt.getMonth() + 1).padStart(2, '0');
        const d = String(dt.getDate()).padStart(2, '0');
        return `${y}-${m}-${d}`;
    }

    function formatDateNice(dateStr, includeWeekday = false) {
        if (!dateStr) return '';
        const parts = dateStr.split('-').map(Number);
        const dt = new Date(parts[0], parts[1] - 1, parts[2]);
        const opts = includeWeekday
            ? { weekday: 'short', day: '2-digit', month: 'short', year: 'numeric' }
            : { day: '2-digit', month: 'short', year: 'numeric' };
        return dt.toLocaleDateString('en-IN', opts);
    }

    function formatMonthNice(monthStr, shortMonth = false) {
        const parts = monthStr.split('-').map(Number);
        const dt = new Date(parts[0], parts[1] - 1, 1);
        return dt.toLocaleDateString('en-IN', { month: shortMonth ? 'short' : 'long', year: 'numeric' });
    }

    function formatINR(amount, showPlus = false) {
        let num = Number(amount) || 0;
        let prefix = '';
        if (num < 0) {
            prefix = '-';
            num = Math.abs(num);
        } else if (showPlus && num > 0) {
            prefix = '+';
        }
        return prefix + '₹' + num.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }

    function esc(str) {
        return String(str ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#39;');
    }

    function showFlash(type, message) {
        const container = document.getElementById('flashContainer');
        const icon = type === 'success' ? 'bi-check-circle-fill' : 'bi-exclamation-triangle-fill';
        const cls = type === 'success' ? 'alert-success' : 'alert-danger';
        container.innerHTML = `
            <div class="alert ${cls} alert-dismissible fade show shadow-sm" role="alert">
                <i class="bi ${icon} me-2"></i>${esc(message)}
                <button type="button" class="btn-close" data-bs-dismiss="alert" aria-label="Close"></button>
            </div>
        `;
        window.scrollTo({ top: 0, behavior: 'smooth' });
    }

    function nextId(list) {
        if (!list.length) return 1;
        return Math.max(...list.map(x => Number(x.id) || 0)) + 1;
    }

    function normalizeAccount(a) {
        return {
            id: Number(a.id),
            person_name: String(a.person_name || '').trim(),
            qr_label: String(a.qr_label || '').trim(),
            phone: String(a.phone || '').trim(),
            qr_image: String(a.qr_image || ''),
            opening_balance: Number(Number(a.opening_balance || 0).toFixed(2)),
            is_active: Number(a.is_active) === 0 ? 0 : 1
        };
    }

    function normalizeTx(t) {
        return {
            id: Number(t.id),
            qr_account_id: Number(t.qr_account_id),
            type: String(t.type || 'credit').toLowerCase() === 'debit' ? 'debit' : 'credit',
            amount: Number(Number(t.amount || 0).toFixed(2)),
            transaction_date: String(t.transaction_date || getTodayStr()).slice(0, 10),
            card_tag: String(t.card_tag || '').trim(),
            remarks: String(t.remarks || '').trim()
        };
    }

    // Compress uploaded QR image to small base64 JPEG/PNG so it fits in localStorage & Google Sheets
    function compressImageFile(file, maxDim = 380) {
        return new Promise((resolve, reject) => {
            if (!file) return resolve('');
            const reader = new FileReader();
            reader.onerror = () => reject(new Error('Failed to read image file.'));
            reader.onload = (e) => {
                const img = new Image();
                img.onerror = () => reject(new Error('Invalid image file.'));
                img.onload = () => {
                    let w = img.width;
                    let h = img.height;
                    if (w > maxDim || h > maxDim) {
                        if (w > h) {
                            h = Math.round((h * maxDim) / w);
                            w = maxDim;
                        } else {
                            w = Math.round((w * maxDim) / h);
                            h = maxDim;
                        }
                    }
                    const canvas = document.createElement('canvas');
                    canvas.width = w;
                    canvas.height = h;
                    const ctx = canvas.getContext('2d');
                    ctx.drawImage(img, 0, 0, w, h);
                    resolve(canvas.toDataURL('image/jpeg', 0.78));
                };
                img.src = e.target.result;
            };
            reader.readAsDataURL(file);
        });
    }

    // ------------------------------------------------------------------
    // Data Persistence (LocalStorage + Optional Google Sheets Sync)
    // ------------------------------------------------------------------
    function loadLocalData() {
        const rawAcc = localStorage.getItem(KEYS.ACCOUNTS);
        const rawTx = localStorage.getItem(KEYS.TRANSACTIONS);

        if (rawAcc) {
            try {
                state.accounts = JSON.parse(rawAcc).map(normalizeAccount);
            } catch {
                state.accounts = SEED_ACCOUNTS.map(normalizeAccount);
            }
        } else {
            state.accounts = SEED_ACCOUNTS.map(normalizeAccount);
            localStorage.setItem(KEYS.ACCOUNTS, JSON.stringify(state.accounts));
        }

        if (rawTx) {
            try {
                state.transactions = JSON.parse(rawTx).map(normalizeTx);
            } catch {
                state.transactions = [];
            }
        } else {
            state.transactions = [];
            localStorage.setItem(KEYS.TRANSACTIONS, JSON.stringify(state.transactions));
        }
    }

    function saveLocalData() {
        localStorage.setItem(KEYS.ACCOUNTS, JSON.stringify(state.accounts));
        localStorage.setItem(KEYS.TRANSACTIONS, JSON.stringify(state.transactions));
    }

    function getSyncUrl() {
        return (localStorage.getItem(KEYS.SYNC_URL) || '').trim();
    }

    function updateSyncBadge() {
        const url = getSyncUrl();
        const dot = document.getElementById('syncStatusDot');
        const liSync = document.getElementById('liSyncNow');
        const quickBtn = document.getElementById('btnQuickSync');
        if (url) {
            dot.classList.remove('local');
            dot.classList.add('cloud');
            liSync.classList.remove('d-none');
            if (quickBtn) quickBtn.classList.remove('d-none');
        } else {
            dot.classList.remove('cloud');
            dot.classList.add('local');
            liSync.classList.add('d-none');
            if (quickBtn) quickBtn.classList.add('d-none');
        }
    }

    async function pushToGoogleSheets() {
        const url = getSyncUrl();
        if (!url) return;
        const accMap = getAccountMap();
        const enrichedTxs = state.transactions.map(tx => ({
            ...tx,
            person_name: (accMap[tx.qr_account_id] && accMap[tx.qr_account_id].person_name) || ''
        }));
        try {
            await fetch(url, {
                method: 'POST',
                mode: 'no-cors',
                headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                body: JSON.stringify({
                    action: 'sync_all',
                    accounts: state.accounts,
                    transactions: enrichedTxs
                })
            });
        } catch (err) {
            console.warn('Google Sheets push error:', err);
        }
    }

    async function pullFromGoogleSheets(silent = false) {
        const url = getSyncUrl();
        if (!url) return { ok: false, remoteTxCount: 0 };
        const quickBtn = document.getElementById('btnQuickSync');
        if (quickBtn) quickBtn.disabled = true;
        try {
            const res = await fetch(url, { method: 'GET', cache: 'no-store' });
            const data = await res.json();
            if (!data || !data.ok) {
                throw new Error((data && data.error) || 'Invalid response from Google Sheets.');
            }
            const remoteAccounts = Array.isArray(data.accounts) ? data.accounts.map(normalizeAccount) : [];
            const remoteTransactions = Array.isArray(data.transactions) ? data.transactions.map(normalizeTx) : [];

            // Google Sheets is the source of truth once connected
            if (remoteAccounts.length > 0) {
                state.accounts = remoteAccounts;
            }
            state.transactions = remoteTransactions;
            saveLocalData();
            renderCurrentView();
            if (!silent) showFlash('success', `Synced from Google Sheets (${state.transactions.length} transactions).`);
            return { ok: true, remoteTxCount: remoteTransactions.length };
        } catch (err) {
            if (!silent) showFlash('error', 'Could not fetch from Google Sheets: ' + err.message);
            return { ok: false, remoteTxCount: 0 };
        } finally {
            if (quickBtn) quickBtn.disabled = false;
        }
    }

    function persistAndSync() {
        saveLocalData();
        pushToGoogleSheets();
    }

    // ------------------------------------------------------------------
    // Excel (.xlsx) Export & Import (SheetJS) — Monthly & All-Months
    // ------------------------------------------------------------------
    const MONTH_SHEET_RE = /^\d{4}-\d{2}$/;

    function buildMonthSummaryRows(monthStr) {
        const monthStart = `${monthStr}-01`;
        const monthEnd = getMonthEnd(monthStr);
        return state.accounts.map(acc => {
            let prevC = 0, prevD = 0, mC = 0, mD = 0;
            state.transactions.forEach(tx => {
                if (tx.qr_account_id !== acc.id) return;
                if (tx.transaction_date < monthStart) {
                    if (tx.type === 'credit') prevC += tx.amount;
                    else prevD += tx.amount;
                } else if (tx.transaction_date >= monthStart && tx.transaction_date <= monthEnd) {
                    if (tx.type === 'credit') mC += tx.amount;
                    else mD += tx.amount;
                }
            });
            const opening = Number((acc.opening_balance + prevC - prevD).toFixed(2));
            const net = Number((mC - mD).toFixed(2));
            const closing = Number((opening + net).toFixed(2));
            return {
                person_name: acc.person_name,
                qr_label: acc.qr_label,
                opening_balance: opening,
                monthly_credit: Number(mC.toFixed(2)),
                monthly_debit: Number(mD.toFixed(2)),
                monthly_net: net,
                closing_balance: closing
            };
        });
    }

    function exportMonthExcel(monthStr) {
        if (typeof XLSX === 'undefined') {
            showFlash('error', 'Excel library failed to load. Check your internet connection.');
            return;
        }
        const monthStart = `${monthStr}-01`;
        const monthEnd = getMonthEnd(monthStr);
        const monthTxs = state.transactions
            .filter(tx => tx.transaction_date >= monthStart && tx.transaction_date <= monthEnd)
            .sort((a, b) => a.transaction_date.localeCompare(b.transaction_date) || (a.id - b.id));

        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(monthTxs), monthStr);
        XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(buildMonthSummaryRows(monthStr)), 'summary');
        XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(state.accounts), 'qr_accounts');

        XLSX.writeFile(wb, `KK_Enterprise_Ledger_${monthStr}.xlsx`);
        showFlash('success', `Exported ${formatMonthNice(monthStr)} Excel (${monthTxs.length} entries).`);
    }

    function exportToExcel() {
        if (typeof XLSX === 'undefined') {
            showFlash('error', 'Excel library failed to load. Check your internet connection.');
            return;
        }
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(state.accounts), 'qr_accounts');

        // Group transactions into one sheet per month (YYYY-MM)
        const byMonth = {};
        state.transactions.forEach(tx => {
            const ym = String(tx.transaction_date || '').slice(0, 7);
            const key = MONTH_SHEET_RE.test(ym) ? ym : getTodayStr().slice(0, 7);
            if (!byMonth[key]) byMonth[key] = [];
            byMonth[key].push(tx);
        });
        const months = Object.keys(byMonth).sort();
        if (months.length === 0) {
            XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet([]), getTodayStr().slice(0, 7));
        } else {
            months.forEach(ym => {
                XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(byMonth[ym]), ym);
            });
        }

        const ts = new Date().toISOString().slice(0, 10);
        XLSX.writeFile(wb, `KK_Enterprise_All_Months_${ts}.xlsx`);
        showFlash('success', `Exported All-Months Excel (${months.length || 1} monthly sheet(s)).`);
    }

    function importFromExcel(file) {
        if (!file) return;
        const reader = new FileReader();
        reader.onload = function (e) {
            try {
                const data = new Uint8Array(e.target.result);
                const wb = XLSX.read(data, { type: 'array' });

                const accSheet = wb.Sheets['qr_accounts'];
                const monthSheets = wb.SheetNames.filter(n => MONTH_SHEET_RE.test(n));
                const legacyTxSheet = wb.Sheets['transactions'];

                if (!accSheet && monthSheets.length === 0 && !legacyTxSheet) {
                    throw new Error('Excel file must contain a monthly sheet (e.g. "2026-12"), "transactions", or "qr_accounts".');
                }

                if (accSheet) {
                    const importedAccs = XLSX.utils.sheet_to_json(accSheet).map(normalizeAccount);
                    if (importedAccs.length > 0) {
                        const accMap = getAccountMap();
                        importedAccs.forEach(a => { accMap[a.id] = a; });
                        state.accounts = Object.values(accMap).sort((a, b) => a.id - b.id);
                    }
                }

                let importedCount = 0;
                let lastImportedMonth = '';

                if (monthSheets.length > 0) {
                    // Merge/replace only the imported month(s) so other months stay intact
                    const importedMonthSet = new Set(monthSheets);
                    const kept = state.transactions.filter(tx => !importedMonthSet.has(String(tx.transaction_date).slice(0, 7)));
                    const added = [];
                    monthSheets.sort().forEach(ym => {
                        lastImportedMonth = ym;
                        const rows = XLSX.utils.sheet_to_json(wb.Sheets[ym]).map(normalizeTx);
                        rows.forEach(r => added.push(r));
                    });
                    state.transactions = [...kept, ...added];
                    importedCount = added.length;
                } else if (legacyTxSheet) {
                    const rows = XLSX.utils.sheet_to_json(legacyTxSheet).map(normalizeTx);
                    state.transactions = rows;
                    importedCount = rows.length;
                }

                persistAndSync();
                if (lastImportedMonth) {
                    state.selectedMonth = lastImportedMonth;
                    switchView('monthly');
                    showFlash('success', `Loaded ${formatMonthNice(lastImportedMonth)} Excel (${importedCount} entries). You can now view & manage it.`);
                } else {
                    renderCurrentView();
                    showFlash('success', `Imported ${state.accounts.length} accounts and ${importedCount} transactions from Excel.`);
                }
            } catch (err) {
                showFlash('error', 'Import failed: ' + err.message);
            }
        };
        reader.readAsArrayBuffer(file);
    }

    function exportFilteredCsv() {
        const filtered = getFilteredTransactions();
        const accMap = getAccountMap();
        const headers = ['ID', 'Date', 'Person / QR', 'QR Label', 'Type', 'Amount (INR)', 'Card / Source Tag', 'Remarks'];
        const rows = [headers];
        filtered.forEach(tx => {
            const acc = accMap[tx.qr_account_id] || {};
            rows.push([
                tx.id,
                tx.transaction_date,
                acc.person_name || 'Unknown',
                acc.qr_label || '',
                tx.type.toUpperCase(),
                tx.amount.toFixed(2),
                tx.card_tag || '',
                tx.remarks || ''
            ]);
        });
        const csvContent = '\uFEFF' + rows.map(r => r.map(v => `"${String(v).replace(/"/g, '""')}"`).join(',')).join('\r\n');
        const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        const ts = new Date().toISOString().slice(0, 16).replace('T', '_').replace(':', '-');
        a.href = url;
        a.download = `transactions_ledger_${ts}.csv`;
        a.click();
        URL.revokeObjectURL(url);
    }

    // ------------------------------------------------------------------
    // Auth
    // ------------------------------------------------------------------
    function getStoredUser() {
        try {
            const raw = localStorage.getItem(KEYS.AUTH_USER);
            if (raw) return JSON.parse(raw);
        } catch {}
        localStorage.setItem(KEYS.AUTH_USER, JSON.stringify(DEFAULT_USER));
        return { ...DEFAULT_USER };
    }

    function isLoggedIn() {
        return localStorage.getItem(KEYS.SESSION) === '1';
    }

    function showAuthOrApp() {
        const loginScreen = document.getElementById('loginScreen');
        const appShell = document.getElementById('appShell');
        if (isLoggedIn()) {
            loginScreen.classList.add('d-none-important');
            appShell.classList.remove('d-none-important');
            const user = getStoredUser();
            document.getElementById('navUsername').textContent = user.username;
            updateSyncBadge();
            renderCurrentView();
            if (getSyncUrl()) {
                pullFromGoogleSheets(true);
            }
        } else {
            appShell.classList.add('d-none-important');
            loginScreen.classList.remove('d-none-important');
        }
    }

    // ------------------------------------------------------------------
    // Navigation & Rendering
    // ------------------------------------------------------------------
    function getAccountMap() {
        const map = {};
        state.accounts.forEach(a => { map[a.id] = a; });
        return map;
    }

    function switchView(viewName) {
        state.currentView = viewName;
        document.querySelectorAll('.app-view').forEach(el => el.classList.add('d-none'));
        const target = document.getElementById('view-' + viewName);
        if (target) target.classList.remove('d-none');

        document.querySelectorAll('[data-nav]').forEach(link => {
            if (link.classList.contains('nav-link')) {
                if (link.dataset.nav === viewName) {
                    link.classList.add('active', 'fw-semibold');
                } else {
                    link.classList.remove('active', 'fw-semibold');
                }
            } else if (link.classList.contains('m-nav-btn')) {
                if (link.dataset.nav === viewName) {
                    link.classList.add('active');
                } else {
                    link.classList.remove('active');
                }
            }
        });

        // Close mobile navbar if open
        const navCollapse = document.getElementById('mainNav');
        if (navCollapse && navCollapse.classList.contains('show')) {
            bootstrap.Collapse.getOrCreateInstance(navCollapse).hide();
        }

        renderCurrentView();
    }

    function renderCurrentView() {
        populateAccountDropdowns();
        if (state.currentView === 'dashboard') renderDashboard();
        else if (state.currentView === 'transactions') renderTransactions();
        else if (state.currentView === 'monthly') renderMonthlyReport();
        else if (state.currentView === 'accounts') renderAccounts();
    }

    function populateAccountDropdowns() {
        const active = state.accounts.filter(a => a.is_active === 1);
        const sortedAll = [...state.accounts].sort((a, b) => (b.is_active - a.is_active) || a.person_name.localeCompare(b.person_name));

        // Add Tx dropdown (active only)
        const addSel = document.getElementById('add_qr_account_id');
        const prevAdd = addSel.value;
        const activeOpts = '<option value="">-- Select Account --</option>' +
            active.map(a => `<option value="${a.id}">${esc(a.person_name)}</option>`).join('');
        addSel.innerHTML = activeOpts;
        if (prevAdd) addSel.value = prevAdd;

        // Transfer From / To dropdowns (active only)
        const trFrom = document.getElementById('tr_from_account');
        const trTo = document.getElementById('tr_to_account');
        if (trFrom) trFrom.innerHTML = activeOpts;
        if (trTo) trTo.innerHTML = activeOpts;

        // Edit Tx dropdown (all)
        const editSel = document.getElementById('edit_qr_account_id');
        editSel.innerHTML = sortedAll.map(a =>
            `<option value="${a.id}">${esc(a.person_name)}${a.is_active ? '' : ' (Inactive)'}</option>`
        ).join('');

        // Filter dropdown (all)
        const filterSel = document.getElementById('filterAccount');
        filterSel.innerHTML = '<option value="">All Accounts</option>' +
            sortedAll.map(a =>
                `<option value="${a.id}">${esc(a.person_name)}${a.is_active ? '' : ' (Inactive)'}</option>`
            ).join('');
        filterSel.value = state.filters.account_id;
    }

    // ------------------------------------------------------------------
    // VIEW 1: DASHBOARD
    // ------------------------------------------------------------------
    function renderDashboard() {
        const d = state.selectedDate;
        const today = getTodayStr();
        document.getElementById('dashDateInput').value = d;
        document.getElementById('dashDateLabel').textContent = formatDateNice(d, true);
        document.querySelectorAll('.dash-date-short').forEach(el => { el.textContent = formatDateNice(d, false); });

        const todayBtn = document.getElementById('dashTodayDate');
        if (d === today) todayBtn.classList.add('active');
        else todayBtn.classList.remove('active');

        let globalDayCredit = 0;
        let globalDayDebit = 0;

        // Precompute per-account totals
        const totals = {};
        state.accounts.forEach(a => {
            totals[a.id] = { totalCredit: 0, totalDebit: 0, dayCredit: 0, dayDebit: 0 };
        });

        state.transactions.forEach(tx => {
            if (tx.transaction_date === d) {
                if (tx.type === 'credit') globalDayCredit += tx.amount;
                else globalDayDebit += tx.amount;
            }
            const t = totals[tx.qr_account_id];
            if (t) {
                if (tx.type === 'credit') {
                    t.totalCredit += tx.amount;
                    if (tx.transaction_date === d) t.dayCredit += tx.amount;
                } else {
                    t.totalDebit += tx.amount;
                    if (tx.transaction_date === d) t.dayDebit += tx.amount;
                }
            }
        });

        const activeAccounts = state.accounts.filter(a => a.is_active === 1);
        let totalHolding = 0;

        const gridHtml = activeAccounts.length === 0
            ? `<div class="col-12"><div class="alert alert-info">No active QR accounts found. Go to <strong>People &amp; QRs</strong> to add one.</div></div>`
            : activeAccounts.map(acc => {
                const t = totals[acc.id];
                const liveBalance = acc.opening_balance + t.totalCredit - t.totalDebit;
                const dayNet = t.dayCredit - t.dayDebit;
                totalHolding += liveBalance;

                const qrHtml = acc.qr_image
                    ? `<img src="${esc(acc.qr_image)}" alt="QR" class="qr-thumb btn-view-qr" title="View QR Code" data-acc-id="${acc.id}">`
                    : `<span class="badge bg-light text-muted border"><i class="bi bi-qr-code"></i></span>`;

                return `
                    <div class="col">
                        <div class="card qr-card bg-white h-100">
                            <div class="card-body d-flex flex-column">
                                <div class="d-flex justify-content-between align-items-start gap-2 mb-3">
                                    <div>
                                        <h6 class="fw-bold mb-0">${esc(acc.person_name)}</h6>
                                        ${acc.qr_label ? `<div class="text-muted small">${esc(acc.qr_label)}</div>` : ''}
                                    </div>
                                    ${qrHtml}
                                </div>
                                <div class="mb-3">
                                    <div class="small text-muted">Current Live Balance</div>
                                    <div class="fs-4 fw-bold tabular-nums ${liveBalance < 0 ? 'text-debit' : 'text-dark'}">
                                        ${formatINR(liveBalance)}
                                    </div>
                                </div>
                                <div class="bg-light rounded p-2 mb-3 small">
                                    <div class="row text-center g-1">
                                        <div class="col-4 border-end">
                                            <div class="text-muted" style="font-size: 0.72rem;">Day Credit</div>
                                            <div class="fw-semibold text-credit tabular-nums">${formatINR(t.dayCredit)}</div>
                                        </div>
                                        <div class="col-4 border-end">
                                            <div class="text-muted" style="font-size: 0.72rem;">Day Debit</div>
                                            <div class="fw-semibold text-debit tabular-nums">${formatINR(t.dayDebit)}</div>
                                        </div>
                                        <div class="col-4">
                                            <div class="text-muted" style="font-size: 0.72rem;">Day Net</div>
                                            <div class="fw-semibold tabular-nums ${dayNet >= 0 ? 'text-primary' : 'text-debit'}">${formatINR(dayNet, true)}</div>
                                        </div>
                                    </div>
                                </div>
                                <div class="mt-auto d-flex flex-column gap-2">
                                    <div class="d-flex gap-2">
                                        <button type="button" class="btn btn-success btn-sm flex-fill btn-quick-tx" data-account-id="${acc.id}" data-type="credit">
                                            <i class="bi bi-plus-circle me-1"></i>+ Credit
                                        </button>
                                        <button type="button" class="btn btn-danger btn-sm flex-fill btn-quick-tx" data-account-id="${acc.id}" data-type="debit">
                                            <i class="bi bi-dash-circle me-1"></i>- Debit
                                        </button>
                                    </div>
                                    <button type="button" class="btn btn-outline-secondary btn-sm w-100 btn-account-entries" data-account-id="${acc.id}" data-scope="all">
                                        <i class="bi bi-pencil-square me-1"></i>View / Edit Transactions
                                    </button>
                                </div>
                            </div>
                        </div>
                    </div>
                `;
            }).join('');

        document.getElementById('kpiDayCredit').textContent = formatINR(globalDayCredit);
        document.getElementById('kpiDayDebit').textContent = formatINR(globalDayDebit);
        document.getElementById('kpiDayNet').textContent = formatINR(globalDayCredit - globalDayDebit, true);
        document.getElementById('kpiTotalHolding').textContent = formatINR(totalHolding);
        document.getElementById('kpiActiveCount').textContent = activeAccounts.length;
        document.getElementById('dashAccountsGrid').innerHTML = gridHtml;

        // Selected Date Transactions
        const accMap = getAccountMap();
        const dayTxs = state.transactions
            .filter(t => t.transaction_date === d)
            .sort((a, b) => b.id - a.id);

        document.getElementById('dashTxCount').textContent = dayTxs.length;
        const tbody = document.getElementById('dashTxTableBody');
        const mobileList = document.getElementById('dashTxMobileList');
        if (dayTxs.length === 0) {
            tbody.innerHTML = `<tr><td colspan="6" class="text-center text-muted py-4">No transactions recorded for ${esc(formatDateNice(d))}.</td></tr>`;
            mobileList.innerHTML = `<div class="text-center text-muted py-4 px-3 small">No transactions recorded for ${esc(formatDateNice(d))}.</div>`;
        } else {
            tbody.innerHTML = dayTxs.map(tx => {
                const acc = accMap[tx.qr_account_id] || { person_name: 'Unknown', qr_label: '' };
                return `
                    <tr>
                        <td>
                            <div class="fw-semibold">${esc(acc.person_name)}</div>
                            ${acc.qr_label ? `<div class="small text-muted">${esc(acc.qr_label)}</div>` : ''}
                        </td>
                        <td>
                            <span class="badge ${tx.type === 'credit' ? 'badge-credit' : 'badge-debit'}">${tx.type.toUpperCase()}</span>
                        </td>
                        <td class="text-end fw-bold tabular-nums ${tx.type === 'credit' ? 'text-credit' : 'text-debit'}">
                            ${formatINR(tx.amount)}
                        </td>
                        <td>
                            ${tx.card_tag ? `<span class="badge bg-light text-dark border">${esc(tx.card_tag)}</span>` : '<span class="text-muted">&mdash;</span>'}
                        </td>
                        <td class="small text-muted">${esc(tx.remarks || '—')}</td>
                        <td class="text-end text-nowrap">
                            <button type="button" class="btn btn-outline-primary btn-sm btn-edit-tx" data-id="${tx.id}" title="Edit"><i class="bi bi-pencil"></i></button>
                            <button type="button" class="btn btn-outline-danger btn-sm btn-delete-tx" data-id="${tx.id}" title="Delete"><i class="bi bi-trash"></i></button>
                        </td>
                    </tr>
                `;
            }).join('');

            mobileList.innerHTML = dayTxs.map(tx => {
                const acc = accMap[tx.qr_account_id] || { person_name: 'Unknown', qr_label: '' };
                return `
                    <div class="m-list-card">
                        <div class="d-flex justify-content-between align-items-start gap-2 mb-1">
                            <div>
                                <div class="fw-semibold">${esc(acc.person_name)}</div>
                                ${acc.qr_label ? `<div class="small text-muted">${esc(acc.qr_label)}</div>` : ''}
                            </div>
                            <div class="text-end">
                                <div class="fw-bold tabular-nums ${tx.type === 'credit' ? 'text-credit' : 'text-debit'}">${formatINR(tx.amount)}</div>
                                <span class="badge ${tx.type === 'credit' ? 'badge-credit' : 'badge-debit'}" style="font-size: 0.65rem;">${tx.type.toUpperCase()}</span>
                            </div>
                        </div>
                        ${(tx.card_tag || tx.remarks) ? `
                            <div class="small text-muted mb-2">
                                ${tx.card_tag ? `<span class="badge bg-light text-dark border me-1">${esc(tx.card_tag)}</span>` : ''}
                                ${esc(tx.remarks || '')}
                            </div>
                        ` : ''}
                        <div class="d-flex gap-2 mt-2">
                            <button type="button" class="btn btn-outline-primary btn-sm flex-fill btn-edit-tx" data-id="${tx.id}">
                                <i class="bi bi-pencil me-1"></i>Edit
                            </button>
                            <button type="button" class="btn btn-outline-danger btn-sm btn-delete-tx px-3" data-id="${tx.id}" title="Delete">
                                <i class="bi bi-trash"></i>
                            </button>
                        </div>
                    </div>
                `;
            }).join('');
        }
    }

    // ------------------------------------------------------------------
    // VIEW 2: TRANSACTIONS LEDGER
    // ------------------------------------------------------------------
    function getFilteredTransactions() {
        const f = state.filters;
        const searchLower = f.search.toLowerCase();
        return state.transactions
            .filter(tx => {
                if (f.account_id && String(tx.qr_account_id) !== String(f.account_id)) return false;
                if (f.type && tx.type !== f.type) return false;
                if (f.card_tag) {
                    if (f.card_tag === 'Other') {
                        if (!tx.card_tag || CARD_TAG_PRESETS.includes(tx.card_tag)) return false;
                    } else if (tx.card_tag !== f.card_tag) {
                        return false;
                    }
                }
                if (f.start_date && tx.transaction_date < f.start_date) return false;
                if (f.end_date && tx.transaction_date > f.end_date) return false;
                if (searchLower) {
                    const hay = `${tx.card_tag} ${tx.remarks}`.toLowerCase();
                    if (!hay.includes(searchLower)) return false;
                }
                return true;
            })
            .sort((a, b) => b.transaction_date.localeCompare(a.transaction_date) || (b.id - a.id));
    }

    function renderTransactions() {
        document.getElementById('filterAccount').value = state.filters.account_id;
        document.getElementById('filterType').value = state.filters.type;
        document.getElementById('filterCardTag').value = state.filters.card_tag || '';
        document.getElementById('filterStartDate').value = state.filters.start_date;
        document.getElementById('filterEndDate').value = state.filters.end_date;
        document.getElementById('filterSearch').value = state.filters.search;

        const list = getFilteredTransactions();
        const accMap = getAccountMap();

        let sumCredit = 0;
        let sumDebit = 0;
        list.forEach(tx => {
            if (tx.type === 'credit') sumCredit += tx.amount;
            else sumDebit += tx.amount;
        });
        const sumNet = sumCredit - sumDebit;

        document.getElementById('ledgerSumCredit').textContent = formatINR(sumCredit);
        document.getElementById('ledgerSumDebit').textContent = formatINR(sumDebit);
        document.getElementById('ledgerCount').textContent = list.length;
        const netEl = document.getElementById('ledgerSumNet');
        netEl.textContent = formatINR(sumNet, true);
        netEl.className = 'fs-5 fw-bold tabular-nums ' + (sumNet >= 0 ? 'text-primary' : 'text-debit');

        const tbody = document.getElementById('ledgerTableBody');
        const mobileList = document.getElementById('ledgerMobileList');
        if (list.length === 0) {
            tbody.innerHTML = '<tr><td colspan="7" class="text-center text-muted py-5">No transactions match the selected filters.</td></tr>';
            mobileList.innerHTML = '<div class="text-center text-muted py-5 px-3 small">No transactions match the selected filters.</div>';
        } else {
            tbody.innerHTML = list.map(tx => {
                const acc = accMap[tx.qr_account_id] || { person_name: 'Unknown', qr_label: '' };
                return `
                    <tr>
                        <td class="text-nowrap tabular-nums">${esc(formatDateNice(tx.transaction_date))}</td>
                        <td>
                            <div class="fw-semibold">${esc(acc.person_name)}</div>
                            ${acc.qr_label ? `<div class="small text-muted">${esc(acc.qr_label)}</div>` : ''}
                        </td>
                        <td>
                            <span class="badge ${tx.type === 'credit' ? 'badge-credit' : 'badge-debit'}">${tx.type.toUpperCase()}</span>
                        </td>
                        <td class="text-end fw-bold tabular-nums ${tx.type === 'credit' ? 'text-credit' : 'text-debit'}">
                            ${formatINR(tx.amount)}
                        </td>
                        <td>
                            ${tx.card_tag ? `<span class="badge bg-light text-dark border">${esc(tx.card_tag)}</span>` : '<span class="text-muted">&mdash;</span>'}
                        </td>
                        <td class="small text-muted">${esc(tx.remarks || '—')}</td>
                        <td class="text-end text-nowrap">
                            <button type="button" class="btn btn-outline-primary btn-sm btn-edit-tx" data-id="${tx.id}" title="Edit"><i class="bi bi-pencil"></i></button>
                            <button type="button" class="btn btn-outline-danger btn-sm btn-delete-tx" data-id="${tx.id}" title="Delete"><i class="bi bi-trash"></i></button>
                        </td>
                    </tr>
                `;
            }).join('');

            mobileList.innerHTML = list.map(tx => {
                const acc = accMap[tx.qr_account_id] || { person_name: 'Unknown', qr_label: '' };
                return `
                    <div class="m-list-card">
                        <div class="d-flex justify-content-between align-items-start gap-2 mb-1">
                            <div>
                                <div class="small text-muted tabular-nums">${esc(formatDateNice(tx.transaction_date))}</div>
                                <div class="fw-semibold">${esc(acc.person_name)}</div>
                            </div>
                            <div class="text-end">
                                <div class="fw-bold tabular-nums ${tx.type === 'credit' ? 'text-credit' : 'text-debit'}">${formatINR(tx.amount)}</div>
                                <span class="badge ${tx.type === 'credit' ? 'badge-credit' : 'badge-debit'}" style="font-size: 0.65rem;">${tx.type.toUpperCase()}</span>
                            </div>
                        </div>
                        ${(tx.card_tag || tx.remarks) ? `
                            <div class="small text-muted mb-2">
                                ${tx.card_tag ? `<span class="badge bg-light text-dark border me-1">${esc(tx.card_tag)}</span>` : ''}
                                ${esc(tx.remarks || '')}
                            </div>
                        ` : ''}
                        <div class="d-flex gap-2 mt-2">
                            <button type="button" class="btn btn-outline-primary btn-sm flex-fill btn-edit-tx" data-id="${tx.id}">
                                <i class="bi bi-pencil me-1"></i>Edit
                            </button>
                            <button type="button" class="btn btn-outline-danger btn-sm btn-delete-tx px-3" data-id="${tx.id}" title="Delete">
                                <i class="bi bi-trash"></i>
                            </button>
                        </div>
                    </div>
                `;
            }).join('');
        }
    }

    // ------------------------------------------------------------------
    // VIEW 3: MONTHLY REPORT
    // ------------------------------------------------------------------
    function renderMonthlyReport() {
        const m = state.selectedMonth;
        const currMonth = getTodayStr().slice(0, 7);
        const monthStart = `${m}-01`;
        const monthEnd = getMonthEnd(m);

        document.getElementById('monthInput').value = m;
        document.getElementById('monthBtnLabel').textContent = formatMonthNice(m, true);
        document.querySelectorAll('.month-short-label').forEach(el => { el.textContent = formatMonthNice(m, true); });
        document.querySelectorAll('.month-full-label').forEach(el => { el.textContent = formatMonthNice(m, false); });

        const currBtn = document.getElementById('monthCurr');
        if (m === currMonth) currBtn.classList.add('active');
        else currBtn.classList.remove('active');

        const sortedAccounts = [...state.accounts].sort((a, b) => (b.is_active - a.is_active) || (a.id - b.id));

        let totalOpening = 0, totalCredit = 0, totalDebit = 0, totalNet = 0, totalClosing = 0;
        const computedRows = [];

        sortedAccounts.forEach(acc => {
            let prevCredit = 0, prevDebit = 0, mCredit = 0, mDebit = 0;
            state.transactions.forEach(tx => {
                if (tx.qr_account_id !== acc.id) return;
                if (tx.transaction_date < monthStart) {
                    if (tx.type === 'credit') prevCredit += tx.amount;
                    else prevDebit += tx.amount;
                } else if (tx.transaction_date >= monthStart && tx.transaction_date <= monthEnd) {
                    if (tx.type === 'credit') mCredit += tx.amount;
                    else mDebit += tx.amount;
                }
            });

            const opening = acc.opening_balance + prevCredit - prevDebit;
            const net = mCredit - mDebit;
            const closing = opening + net;

            totalOpening += opening;
            totalCredit += mCredit;
            totalDebit += mDebit;
            totalNet += net;
            totalClosing += closing;

            computedRows.push({ acc, opening, mCredit, mDebit, net, closing });
        });

        const rowsHtml = computedRows.length === 0
            ? '<tr><td colspan="7" class="text-center text-muted py-4">No QR accounts found.</td></tr>'
            : computedRows.map(({ acc, opening, mCredit, mDebit, net, closing }) => `
                <tr class="${acc.is_active ? '' : 'table-secondary text-muted'}">
                    <td>
                        <div class="fw-semibold">
                            ${esc(acc.person_name)}
                            ${acc.is_active ? '' : '<span class="badge bg-secondary ms-1">Inactive</span>'}
                        </div>
                        ${acc.qr_label ? `<div class="small text-muted">${esc(acc.qr_label)}</div>` : ''}
                    </td>
                    <td class="text-end tabular-nums">${formatINR(opening)}</td>
                    <td class="text-end tabular-nums text-credit fw-semibold">${formatINR(mCredit)}</td>
                    <td class="text-end tabular-nums text-debit fw-semibold">${formatINR(mDebit)}</td>
                    <td class="text-end tabular-nums fw-semibold ${net >= 0 ? 'text-primary' : 'text-debit'}">${formatINR(net, true)}</td>
                    <td class="text-end tabular-nums fw-bold ${closing < 0 ? 'text-debit' : 'text-dark'}">${formatINR(closing)}</td>
                    <td class="text-end text-nowrap">
                        <button type="button" class="btn btn-outline-primary btn-sm btn-account-entries" data-account-id="${acc.id}" data-scope="month" title="View / Edit Entries">
                            <i class="bi bi-pencil-square"></i>
                        </button>
                    </td>
                </tr>
            `).join('');

        document.getElementById('mKpiCredit').textContent = formatINR(totalCredit);
        document.getElementById('mKpiDebit').textContent = formatINR(totalDebit);
        document.getElementById('mKpiNet').textContent = formatINR(totalNet, true);
        document.getElementById('monthlyTableBody').innerHTML = rowsHtml;

        document.getElementById('monthlyTableFoot').innerHTML = computedRows.length === 0 ? '' : `
            <tr>
                <td>Total (All Accounts)</td>
                <td class="text-end tabular-nums">${formatINR(totalOpening)}</td>
                <td class="text-end tabular-nums text-credit">${formatINR(totalCredit)}</td>
                <td class="text-end tabular-nums text-debit">${formatINR(totalDebit)}</td>
                <td class="text-end tabular-nums ${totalNet >= 0 ? 'text-primary' : 'text-debit'}">${formatINR(totalNet, true)}</td>
                <td class="text-end tabular-nums">${formatINR(totalClosing)}</td>
                <td></td>
            </tr>
        `;

        // Mobile Monthly Cards (zero horizontal overflow)
        const mMobile = document.getElementById('monthlyMobileList');
        if (computedRows.length === 0) {
            mMobile.innerHTML = '<div class="text-center text-muted py-4 px-3 small">No QR accounts found.</div>';
        } else {
            const cardsHtml = computedRows.map(({ acc, opening, mCredit, mDebit, net, closing }) => `
                <div class="m-list-card ${acc.is_active ? '' : 'bg-light text-muted'}">
                    <div class="d-flex justify-content-between align-items-start gap-2 mb-2">
                        <div>
                            <div class="fw-bold">${esc(acc.person_name)} ${acc.is_active ? '' : '<span class="badge bg-secondary ms-1">Inactive</span>'}</div>
                            ${acc.qr_label ? `<div class="small text-muted">${esc(acc.qr_label)}</div>` : ''}
                        </div>
                        <div class="text-end">
                            <div style="font-size: 0.68rem;" class="text-muted text-uppercase fw-semibold">Closing</div>
                            <div class="fs-6 fw-bold tabular-nums ${closing < 0 ? 'text-debit' : 'text-dark'}">${formatINR(closing)}</div>
                        </div>
                    </div>
                    <div class="m-stat-grid mb-2">
                        <div class="m-stat-box">
                            <div class="m-label">Opening</div>
                            <div class="m-val tabular-nums">${formatINR(opening)}</div>
                        </div>
                        <div class="m-stat-box">
                            <div class="m-label">Net Change</div>
                            <div class="m-val tabular-nums ${net >= 0 ? 'text-primary' : 'text-debit'}">${formatINR(net, true)}</div>
                        </div>
                        <div class="m-stat-box">
                            <div class="m-label">Credit</div>
                            <div class="m-val tabular-nums text-credit">${formatINR(mCredit)}</div>
                        </div>
                        <div class="m-stat-box">
                            <div class="m-label">Debit</div>
                            <div class="m-val tabular-nums text-debit">${formatINR(mDebit)}</div>
                        </div>
                    </div>
                    <button type="button" class="btn btn-outline-primary btn-sm w-100 btn-account-entries" data-account-id="${acc.id}" data-scope="month">
                        <i class="bi bi-pencil-square me-1"></i>View / Edit ${esc(formatMonthNice(m, true))} Entries
                    </button>
                </div>
            `).join('');

            const totalCardHtml = `
                <div class="m-list-card bg-light">
                    <div class="d-flex justify-content-between align-items-center mb-2">
                        <div class="fw-bold">Total (All Accounts)</div>
                        <div class="fs-6 fw-bold tabular-nums">${formatINR(totalClosing)}</div>
                    </div>
                    <div class="m-stat-grid">
                        <div class="m-stat-box bg-white">
                            <div class="m-label">Opening</div>
                            <div class="m-val tabular-nums">${formatINR(totalOpening)}</div>
                        </div>
                        <div class="m-stat-box bg-white">
                            <div class="m-label">Net Change</div>
                            <div class="m-val tabular-nums ${totalNet >= 0 ? 'text-primary' : 'text-debit'}">${formatINR(totalNet, true)}</div>
                        </div>
                        <div class="m-stat-box bg-white">
                            <div class="m-label">Credit</div>
                            <div class="m-val tabular-nums text-credit">${formatINR(totalCredit)}</div>
                        </div>
                        <div class="m-stat-box bg-white">
                            <div class="m-label">Debit</div>
                            <div class="m-val tabular-nums text-debit">${formatINR(totalDebit)}</div>
                        </div>
                    </div>
                </div>
            `;
            mMobile.innerHTML = cardsHtml + totalCardHtml;
        }
    }

    // ------------------------------------------------------------------
    // VIEW 4: PEOPLE & QRs
    // ------------------------------------------------------------------
    function renderAccounts() {
        const sorted = [...state.accounts].sort((a, b) => (b.is_active - a.is_active) || (a.id - b.id));
        document.getElementById('accountsTotalBadge').textContent = `${sorted.length} total`;

        const tbody = document.getElementById('accountsTableBody');
        const mobileList = document.getElementById('accountsMobileList');
        if (sorted.length === 0) {
            tbody.innerHTML = '<tr><td colspan="6" class="text-center text-muted py-4">No QR accounts added yet.</td></tr>';
            mobileList.innerHTML = '<div class="text-center text-muted py-4 px-3 small">No QR accounts added yet.</div>';
            return;
        }

        const accWithBal = sorted.map(acc => {
            let tc = 0, td = 0;
            state.transactions.forEach(tx => {
                if (tx.qr_account_id === acc.id) {
                    if (tx.type === 'credit') tc += tx.amount;
                    else td += tx.amount;
                }
            });
            return { acc, liveBalance: acc.opening_balance + tc - td };
        });

        tbody.innerHTML = accWithBal.map(({ acc, liveBalance }) => {
            const qrHtml = acc.qr_image
                ? `<img src="${esc(acc.qr_image)}" alt="QR" class="qr-thumb btn-view-qr" title="Click to preview QR" data-acc-id="${acc.id}">`
                : `<span class="badge bg-light text-muted border p-2"><i class="bi bi-qr-code"></i></span>`;

            return `
                <tr class="${acc.is_active ? '' : 'table-light text-muted'}">
                    <td>${qrHtml}</td>
                    <td>
                        <div class="fw-semibold">${esc(acc.person_name)}</div>
                        <div class="small text-muted">
                            ${esc(acc.qr_label || 'No label')}
                            ${acc.phone ? ' &middot; ' + esc(acc.phone) : ''}
                        </div>
                    </td>
                    <td class="text-end tabular-nums small">${formatINR(acc.opening_balance)}</td>
                    <td class="text-end tabular-nums fw-bold ${liveBalance < 0 ? 'text-debit' : 'text-dark'}">${formatINR(liveBalance)}</td>
                    <td>
                        ${acc.is_active
                            ? '<span class="badge bg-success-subtle text-success border border-success-subtle">Active</span>'
                            : '<span class="badge bg-secondary-subtle text-secondary border border-secondary-subtle">Inactive</span>'}
                    </td>
                    <td class="text-end text-nowrap">
                        <button type="button" class="btn btn-outline-primary btn-sm btn-edit-account" data-id="${acc.id}" title="Edit Account">
                            <i class="bi bi-pencil"></i>
                        </button>
                        <button type="button" class="btn btn-sm ${acc.is_active ? 'btn-outline-warning' : 'btn-outline-success'} btn-toggle-account" data-id="${acc.id}" title="${acc.is_active ? 'Deactivate' : 'Activate'}">
                            <i class="bi ${acc.is_active ? 'bi-pause-circle' : 'bi-play-circle'}"></i>
                        </button>
                        <button type="button" class="btn btn-outline-danger btn-sm btn-delete-account" data-id="${acc.id}" title="Delete Account">
                            <i class="bi bi-trash"></i>
                        </button>
                    </td>
                </tr>
            `;
        }).join('');

        mobileList.innerHTML = accWithBal.map(({ acc, liveBalance }) => {
            const qrHtml = acc.qr_image
                ? `<img src="${esc(acc.qr_image)}" alt="QR" class="qr-thumb btn-view-qr" data-acc-id="${acc.id}">`
                : `<span class="badge bg-light text-muted border p-2"><i class="bi bi-qr-code"></i></span>`;

            return `
                <div class="m-list-card ${acc.is_active ? '' : 'bg-light text-muted'}">
                    <div class="d-flex justify-content-between align-items-start gap-2 mb-2">
                        <div class="d-flex align-items-start gap-2">
                            ${qrHtml}
                            <div>
                                <div class="fw-bold">${esc(acc.person_name)}</div>
                                <div class="small text-muted">${esc(acc.qr_label || 'No label')}${acc.phone ? ' · ' + esc(acc.phone) : ''}</div>
                            </div>
                        </div>
                        <div class="text-end">
                            <div class="fw-bold tabular-nums ${liveBalance < 0 ? 'text-debit' : 'text-dark'}">${formatINR(liveBalance)}</div>
                            ${acc.is_active
                                ? '<span class="badge bg-success-subtle text-success border border-success-subtle" style="font-size:0.65rem;">Active</span>'
                                : '<span class="badge bg-secondary-subtle text-secondary border border-secondary-subtle" style="font-size:0.65rem;">Inactive</span>'}
                        </div>
                    </div>
                    <div class="d-flex gap-2 mt-2">
                        <button type="button" class="btn btn-outline-primary btn-sm flex-fill btn-edit-account" data-id="${acc.id}">
                            <i class="bi bi-pencil me-1"></i>Edit
                        </button>
                        <button type="button" class="btn btn-sm flex-fill ${acc.is_active ? 'btn-outline-warning' : 'btn-outline-success'} btn-toggle-account" data-id="${acc.id}">
                            <i class="bi ${acc.is_active ? 'bi-pause-circle' : 'bi-play-circle'} me-1"></i>${acc.is_active ? 'Deactivate' : 'Activate'}
                        </button>
                        <button type="button" class="btn btn-outline-danger btn-sm px-3 btn-delete-account" data-id="${acc.id}" title="Delete Account">
                            <i class="bi bi-trash"></i>
                        </button>
                    </div>
                </div>
            `;
        }).join('');
    }

    const CARD_TAG_PRESETS = ['Bill payment', 'Upi payment', 'Charge'];

    function toggleOtherCardTag(prefix) {
        const sel = document.getElementById(`${prefix}_card_tag_select`);
        const other = document.getElementById(`${prefix}_card_tag_other`);
        if (sel.value === 'Other') {
            other.classList.remove('d-none');
            other.focus();
        } else {
            other.classList.add('d-none');
            other.value = '';
        }
    }

    function getSelectedCardTag(prefix) {
        const selVal = document.getElementById(`${prefix}_card_tag_select`).value;
        if (selVal === 'Other') {
            return document.getElementById(`${prefix}_card_tag_other`).value.trim();
        }
        return selVal;
    }

    function setCardTagUI(prefix, value) {
        const sel = document.getElementById(`${prefix}_card_tag_select`);
        const other = document.getElementById(`${prefix}_card_tag_other`);
        const v = String(value || '').trim();
        if (!v) {
            sel.value = '';
            other.value = '';
            other.classList.add('d-none');
        } else if (CARD_TAG_PRESETS.includes(v)) {
            sel.value = v;
            other.value = '';
            other.classList.add('d-none');
        } else {
            sel.value = 'Other';
            other.value = v;
            other.classList.remove('d-none');
        }
    }

    // ------------------------------------------------------------------
    // Event Binding
    // ------------------------------------------------------------------
    function bindEvents() {
        // Initialize Bootstrap Modals
        modals.transfer = new bootstrap.Modal(document.getElementById('transferModal'));
        modals.quickTx = new bootstrap.Modal(document.getElementById('quickTxModal'));
        modals.editTx = new bootstrap.Modal(document.getElementById('editTxModal'));
        modals.editAccount = new bootstrap.Modal(document.getElementById('editAccountModal'));
        modals.qrPreview = new bootstrap.Modal(document.getElementById('qrPreviewModal'));
        modals.changePassword = new bootstrap.Modal(document.getElementById('changePasswordModal'));
        modals.cloudSync = new bootstrap.Modal(document.getElementById('cloudSyncModal'));

        // Login form
        document.getElementById('loginForm').addEventListener('submit', function (e) {
            e.preventDefault();
            const u = document.getElementById('login_username').value.trim();
            const p = document.getElementById('login_password').value;
            const stored = getStoredUser();
            const alertEl = document.getElementById('loginAlert');
            if (u === stored.username && p === stored.password) {
                localStorage.setItem(KEYS.SESSION, '1');
                alertEl.classList.add('d-none');
                document.getElementById('login_password').value = '';
                showAuthOrApp();
                showFlash('success', `Welcome back, ${stored.full_name}!`);
            } else {
                alertEl.textContent = 'Invalid username or password.';
                alertEl.classList.remove('d-none');
            }
        });

        // Logout
        document.getElementById('btnLogout').addEventListener('click', function () {
            localStorage.removeItem(KEYS.SESSION);
            showAuthOrApp();
        });

        // Change Password
        document.getElementById('changePasswordForm').addEventListener('submit', function (e) {
            e.preventDefault();
            const curr = document.getElementById('current_password').value;
            const next = document.getElementById('new_password').value;
            const conf = document.getElementById('confirm_password').value;
            const stored = getStoredUser();
            if (curr !== stored.password) {
                showFlash('error', 'Current password is incorrect.');
                return;
            }
            if (next.length < 6) {
                showFlash('error', 'New password must be at least 6 characters.');
                return;
            }
            if (next !== conf) {
                showFlash('error', 'New password and confirmation do not match.');
                return;
            }
            stored.password = next;
            localStorage.setItem(KEYS.AUTH_USER, JSON.stringify(stored));
            this.reset();
            modals.changePassword.hide();
            showFlash('success', 'Password updated successfully.');
        });

        // Navigation clicks
        document.querySelectorAll('[data-nav]').forEach(el => {
            el.addEventListener('click', function (e) {
                e.preventDefault();
                switchView(this.dataset.nav);
            });
        });

        // Dashboard date controls
        document.getElementById('dashPrevDate').addEventListener('click', () => {
            state.selectedDate = addDays(state.selectedDate, -1);
            renderDashboard();
        });
        document.getElementById('dashTodayDate').addEventListener('click', () => {
            state.selectedDate = getTodayStr();
            renderDashboard();
        });
        document.getElementById('dashNextDate').addEventListener('click', () => {
            state.selectedDate = addDays(state.selectedDate, 1);
            renderDashboard();
        });
        document.getElementById('dashDateInput').addEventListener('change', function () {
            if (this.value) {
                state.selectedDate = this.value;
                renderDashboard();
            }
        });
        document.getElementById('btnViewInLedger').addEventListener('click', () => {
            state.filters = { account_id: '', type: '', start_date: state.selectedDate, end_date: state.selectedDate, search: '' };
            switchView('transactions');
        });
        document.getElementById('btnOpenTransfer').addEventListener('click', () => {
            document.getElementById('transferForm').reset();
            document.getElementById('tr_date').value = state.selectedDate;
            modals.transfer.show();
        });

        document.getElementById('transferForm').addEventListener('submit', function (e) {
            e.preventDefault();
            const fromId = Number(document.getElementById('tr_from_account').value);
            const toId = Number(document.getElementById('tr_to_account').value);
            const amount = Number(document.getElementById('tr_amount').value);
            const txDate = document.getElementById('tr_date').value;
            const note = document.getElementById('tr_remarks').value.trim();

            if (!fromId || !toId || !(amount > 0) || !txDate) {
                showFlash('error', 'Please fill all transfer fields with valid values.');
                return;
            }
            if (fromId === toId) {
                showFlash('error', 'From Account and To Account cannot be the same.');
                return;
            }
            const fromAcc = state.accounts.find(a => a.id === fromId);
            const toAcc = state.accounts.find(a => a.id === toId);
            if (!fromAcc || !toAcc) {
                showFlash('error', 'Selected account not found.');
                return;
            }
            const fromName = fromAcc.person_name;
            const toName = toAcc.person_name;

            // Check if From Account has a credit entry on this date >= amount
            const fromCreditTx = state.transactions
                .filter(t => t.qr_account_id === fromId && t.type === 'credit' && t.transaction_date === txDate && t.amount >= amount)
                .sort((a, b) => b.id - a.id)[0];

            if (fromCreditTx) {
                // Subtract from From Account's existing credit entry (no debit entry created!)
                const remaining = Number((fromCreditTx.amount - amount).toFixed(2));
                if (remaining <= 0) {
                    state.transactions = state.transactions.filter(t => t.id !== fromCreditTx.id);
                } else {
                    fromCreditTx.amount = remaining;
                }

                // Add to To Account's existing credit entry on this date if one exists, else create 1 credit entry
                const toCreditTx = state.transactions
                    .filter(t => t.qr_account_id === toId && t.type === 'credit' && t.transaction_date === txDate)
                    .sort((a, b) => b.id - a.id)[0];

                if (toCreditTx) {
                    toCreditTx.amount = Number((toCreditTx.amount + amount).toFixed(2));
                    if (note) {
                        toCreditTx.remarks = toCreditTx.remarks ? `${toCreditTx.remarks} | +${formatINR(amount)} from ${fromName} (${note})` : `Transfer from ${fromName} — ${note}`;
                    }
                } else {
                    state.transactions.push(normalizeTx({
                        id: nextId(state.transactions),
                        qr_account_id: toId,
                        type: 'credit',
                        amount,
                        transaction_date: txDate,
                        card_tag: 'Transfer',
                        remarks: note ? `Transfer from ${fromName} — ${note}` : `Transfer from ${fromName}`
                    }));
                }
            } else {
                // Record Debit (From) and Credit (To) entries so the transfer always appears in the Transactions Ledger
                const id1 = nextId(state.transactions);
                state.transactions.push(
                    normalizeTx({
                        id: id1,
                        qr_account_id: fromId,
                        type: 'debit',
                        amount,
                        transaction_date: txDate,
                        card_tag: 'Transfer',
                        remarks: note ? `Transfer to ${toName} — ${note}` : `Transfer to ${toName}`
                    }),
                    normalizeTx({
                        id: id1 + 1,
                        qr_account_id: toId,
                        type: 'credit',
                        amount,
                        transaction_date: txDate,
                        card_tag: 'Transfer',
                        remarks: note ? `Transfer from ${fromName} — ${note}` : `Transfer from ${fromName}`
                    })
                );
            }

            persistAndSync();
            modals.transfer.hide();
            renderCurrentView();
            showFlash('success', `Transferred ${formatINR(amount)} from ${fromName} to ${toName}.`);
        });

        document.getElementById('btnOpenAddTx').addEventListener('click', () => {
            document.getElementById('addTxForm').reset();
            setCardTagUI('add', '');
            document.getElementById('add_date').value = state.selectedDate;
            document.getElementById('add_type_credit').checked = true;
            modals.quickTx.show();
        });

        // Ledger filters
        ['filterAccount', 'filterType', 'filterCardTag', 'filterStartDate', 'filterEndDate', 'filterSearch'].forEach(id => {
            const ev = id === 'filterSearch' ? 'input' : 'change';
            document.getElementById(id).addEventListener(ev, () => {
                state.filters.account_id = document.getElementById('filterAccount').value;
                state.filters.type = document.getElementById('filterType').value;
                state.filters.card_tag = document.getElementById('filterCardTag').value;
                state.filters.start_date = document.getElementById('filterStartDate').value;
                state.filters.end_date = document.getElementById('filterEndDate').value;
                state.filters.search = document.getElementById('filterSearch').value.trim();
                renderTransactions();
            });
        });
        document.getElementById('btnResetFilters').addEventListener('click', () => {
            state.filters = { account_id: '', type: '', card_tag: '', start_date: '', end_date: '', search: '' };
            renderTransactions();
        });
        document.getElementById('btnExportCsv').addEventListener('click', exportFilteredCsv);
        document.getElementById('btnExportLedgerExcel').addEventListener('click', exportToExcel);
        document.getElementById('btnLedgerNewEntry').addEventListener('click', () => {
            document.getElementById('addTxForm').reset();
            setCardTagUI('add', '');
            document.getElementById('add_date').value = getTodayStr();
            document.getElementById('add_type_credit').checked = true;
            modals.quickTx.show();
        });

        // Monthly Report controls
        document.getElementById('monthPrev').addEventListener('click', () => {
            state.selectedMonth = addMonths(state.selectedMonth, -1);
            renderMonthlyReport();
        });
        document.getElementById('monthCurr').addEventListener('click', () => {
            state.selectedMonth = getTodayStr().slice(0, 7);
            renderMonthlyReport();
        });
        document.getElementById('monthNext').addEventListener('click', () => {
            state.selectedMonth = addMonths(state.selectedMonth, 1);
            renderMonthlyReport();
        });
        document.getElementById('monthInput').addEventListener('change', function () {
            if (this.value) {
                state.selectedMonth = this.value;
                renderMonthlyReport();
            }
        });
        document.getElementById('btnViewMonthEntries').addEventListener('click', () => {
            state.filters = {
                account_id: '',
                type: '',
                start_date: `${state.selectedMonth}-01`,
                end_date: getMonthEnd(state.selectedMonth),
                search: ''
            };
            switchView('transactions');
        });

        // Card / Source dropdown "Other" toggle
        document.getElementById('add_card_tag_select').addEventListener('change', () => toggleOtherCardTag('add'));
        document.getElementById('edit_card_tag_select').addEventListener('change', () => toggleOtherCardTag('edit'));

        // Add Transaction Form
        document.getElementById('addTxForm').addEventListener('submit', function (e) {
            e.preventDefault();
            const accountId = Number(document.getElementById('add_qr_account_id').value);
            const type = document.querySelector('input[name="add_type"]:checked').value;
            const amount = Number(document.getElementById('add_amount').value);
            const txDate = document.getElementById('add_date').value;
            const cardTag = getSelectedCardTag('add');
            const remarks = document.getElementById('add_remarks').value.trim();

            if (!accountId || !(amount > 0) || !txDate) {
                showFlash('error', 'Please fill all required fields with valid values.');
                return;
            }
            const acc = state.accounts.find(a => a.id === accountId);
            const tx = normalizeTx({
                id: nextId(state.transactions),
                qr_account_id: accountId,
                type,
                amount,
                transaction_date: txDate,
                card_tag: cardTag,
                remarks
            });
            state.transactions.push(tx);
            persistAndSync();
            modals.quickTx.hide();
            renderCurrentView();
            showFlash('success', `${type.toUpperCase()} of ${formatINR(amount)} recorded for ${acc ? acc.person_name : 'Account'}.`);
        });

        // Edit Transaction Form
        document.getElementById('editTxForm').addEventListener('submit', function (e) {
            e.preventDefault();
            const id = Number(document.getElementById('edit_tx_id').value);
            const idx = state.transactions.findIndex(t => t.id === id);
            if (idx === -1) return;

            const updatedTx = normalizeTx({
                id,
                qr_account_id: Number(document.getElementById('edit_qr_account_id').value),
                type: document.querySelector('input[name="edit_type"]:checked').value,
                amount: Number(document.getElementById('edit_amount').value),
                transaction_date: document.getElementById('edit_date').value,
                card_tag: getSelectedCardTag('edit'),
                remarks: document.getElementById('edit_remarks').value.trim()
            });
            state.transactions[idx] = updatedTx;
            persistAndSync();
            modals.editTx.hide();
            renderCurrentView();
            const acc = state.accounts.find(a => a.id === updatedTx.qr_account_id);
            const accName = acc ? acc.person_name : `Account #${updatedTx.qr_account_id}`;
            showFlash('success', `Transaction for ${accName} (${formatINR(updatedTx.amount)}) updated successfully.`);
        });

        // Add Account Form
        document.getElementById('addAccountForm').addEventListener('submit', async function (e) {
            e.preventDefault();
            const personName = document.getElementById('acc_person_name').value.trim();
            if (!personName) return;
            const qrFile = document.getElementById('acc_qr_image').files[0];
            let qrData = '';
            try {
                if (qrFile) qrData = await compressImageFile(qrFile);
            } catch (err) {
                showFlash('error', err.message);
                return;
            }

            const newAcc = normalizeAccount({
                id: nextId(state.accounts),
                person_name: personName,
                qr_label: document.getElementById('acc_qr_label').value.trim(),
                phone: document.getElementById('acc_phone').value.trim(),
                opening_balance: Number(document.getElementById('acc_opening_balance').value || 0),
                qr_image: qrData,
                is_active: 1
            });
            state.accounts.push(newAcc);
            persistAndSync();
            this.reset();
            document.getElementById('acc_opening_balance').value = '0.00';
            renderCurrentView();
            showFlash('success', `QR Account "${personName}" added successfully.`);
        });

        // Edit Account Form
        document.getElementById('editAccountForm').addEventListener('submit', async function (e) {
            e.preventDefault();
            const id = Number(document.getElementById('edit_acc_id').value);
            const idx = state.accounts.findIndex(a => a.id === id);
            if (idx === -1) return;

            const existing = state.accounts[idx];
            let finalQr = existing.qr_image || '';
            const qrFile = document.getElementById('edit_qr_image').files[0];
            const removeQr = document.getElementById('remove_qr_image').checked;

            try {
                if (qrFile) {
                    finalQr = await compressImageFile(qrFile);
                } else if (removeQr) {
                    finalQr = '';
                }
            } catch (err) {
                showFlash('error', err.message);
                return;
            }

            state.accounts[idx] = normalizeAccount({
                ...existing,
                person_name: document.getElementById('edit_person_name').value.trim(),
                qr_label: document.getElementById('edit_qr_label').value.trim(),
                phone: document.getElementById('edit_phone').value.trim(),
                opening_balance: Number(document.getElementById('edit_opening_balance').value || 0),
                qr_image: finalQr
            });
            persistAndSync();
            modals.editAccount.hide();
            renderCurrentView();
            showFlash('success', `QR Account "${state.accounts[idx].person_name}" updated.`);
        });

        // Delegated click handlers for dynamic buttons
        document.addEventListener('click', function (e) {
            // Quick + Credit / - Debit
            const quickBtn = e.target.closest('.btn-quick-tx');
            if (quickBtn) {
                document.getElementById('addTxForm').reset();
                setCardTagUI('add', '');
                document.getElementById('add_qr_account_id').value = quickBtn.dataset.accountId;
                document.getElementById('add_date').value = state.selectedDate;
                if (quickBtn.dataset.type === 'debit') {
                    document.getElementById('add_type_debit').checked = true;
                } else {
                    document.getElementById('add_type_credit').checked = true;
                }
                modals.quickTx.show();
                setTimeout(() => document.getElementById('add_amount').focus(), 250);
                return;
            }

            // Edit Transaction
            const editTxBtn = e.target.closest('.btn-edit-tx');
            if (editTxBtn) {
                const tx = state.transactions.find(t => t.id === Number(editTxBtn.dataset.id));
                if (!tx) return;
                document.getElementById('edit_tx_id').value = tx.id;
                document.getElementById('edit_qr_account_id').value = tx.qr_account_id;
                if (tx.type === 'debit') document.getElementById('edit_type_debit').checked = true;
                else document.getElementById('edit_type_credit').checked = true;
                document.getElementById('edit_amount').value = tx.amount.toFixed(2);
                document.getElementById('edit_date').value = tx.transaction_date;
                setCardTagUI('edit', tx.card_tag);
                document.getElementById('edit_remarks').value = tx.remarks;
                modals.editTx.show();
                return;
            }

            // Delete Transaction
            const delTxBtn = e.target.closest('.btn-delete-tx');
            if (delTxBtn) {
                const id = Number(delTxBtn.dataset.id);
                const tx = state.transactions.find(t => t.id === id);
                if (!confirm('Delete this transaction permanently?')) return;
                const acc = tx ? state.accounts.find(a => a.id === tx.qr_account_id) : null;
                const accName = acc ? acc.person_name : 'Account';
                state.transactions = state.transactions.filter(t => t.id !== id);
                persistAndSync();
                renderCurrentView();
                showFlash('success', `Transaction for ${accName}${tx ? ' (' + formatINR(tx.amount) + ')' : ''} deleted.`);
                return;
            }

            // Edit Account
            const editAccBtn = e.target.closest('.btn-edit-account');
            if (editAccBtn) {
                const acc = state.accounts.find(a => a.id === Number(editAccBtn.dataset.id));
                if (!acc) return;
                document.getElementById('edit_acc_id').value = acc.id;
                document.getElementById('edit_person_name').value = acc.person_name;
                document.getElementById('edit_qr_label').value = acc.qr_label;
                document.getElementById('edit_phone').value = acc.phone;
                document.getElementById('edit_opening_balance').value = acc.opening_balance.toFixed(2);
                document.getElementById('edit_qr_image').value = '';
                document.getElementById('remove_qr_image').checked = false;
                document.getElementById('removeQrWrapper').style.display = acc.qr_image ? 'block' : 'none';
                modals.editAccount.show();
                return;
            }

            // Toggle Account Active/Inactive
            const toggleBtn = e.target.closest('.btn-toggle-account');
            if (toggleBtn) {
                const acc = state.accounts.find(a => a.id === Number(toggleBtn.dataset.id));
                if (!acc) return;
                acc.is_active = acc.is_active ? 0 : 1;
                persistAndSync();
                renderCurrentView();
                showFlash('success', `Account "${acc.person_name}" ${acc.is_active ? 'activated' : 'deactivated'}.`);
                return;
            }

            // Delete Account
            const delAccBtn = e.target.closest('.btn-delete-account');
            if (delAccBtn) {
                const id = Number(delAccBtn.dataset.id);
                const acc = state.accounts.find(a => a.id === id);
                if (!acc) return;
                const txCount = state.transactions.filter(t => t.qr_account_id === id).length;
                const msg = txCount > 0
                    ? `Delete "${acc.person_name}" and its ${txCount} transaction(s) permanently?`
                    : `Delete "${acc.person_name}" permanently?`;
                if (!confirm(msg)) return;
                state.accounts = state.accounts.filter(a => a.id !== id);
                state.transactions = state.transactions.filter(t => t.qr_account_id !== id);
                persistAndSync();
                renderCurrentView();
                showFlash('success', `Account "${acc.person_name}" deleted.`);
                return;
            }

            // Direct View / Edit Transactions for an Account
            const accEntriesBtn = e.target.closest('.btn-account-entries');
            if (accEntriesBtn) {
                const accountId = accEntriesBtn.dataset.accountId || '';
                const scope = accEntriesBtn.dataset.scope || 'all';
                state.filters = {
                    account_id: accountId,
                    type: '',
                    start_date: scope === 'month' ? `${state.selectedMonth}-01` : '',
                    end_date: scope === 'month' ? getMonthEnd(state.selectedMonth) : '',
                    search: ''
                };
                switchView('transactions');
                window.scrollTo({ top: 0, behavior: 'smooth' });
                return;
            }

            // QR Preview
            const qrBtn = e.target.closest('.btn-view-qr');
            if (qrBtn) {
                const acc = state.accounts.find(a => a.id === Number(qrBtn.dataset.accId));
                if (!acc || !acc.qr_image) return;
                document.getElementById('qrPreviewModalLabel').textContent = acc.person_name;
                document.getElementById('qrPreviewSubtitle').textContent = acc.qr_label || '';
                document.getElementById('qrPreviewImg').src = acc.qr_image;
                modals.qrPreview.show();
            }
        });

        // Excel Export & Import
        document.getElementById('btnExportThisMonthExcel').addEventListener('click', () => {
            exportMonthExcel(getTodayStr().slice(0, 7));
        });
        document.getElementById('btnExportLastMonthExcel').addEventListener('click', () => {
            exportMonthExcel(addMonths(getTodayStr().slice(0, 7), -1));
        });
        document.getElementById('btnExportSelectedMonthExcel').addEventListener('click', () => {
            exportMonthExcel(state.selectedMonth);
        });
        document.getElementById('btnExportExcel').addEventListener('click', exportToExcel);
        document.getElementById('btnImportExcelTrigger').addEventListener('click', () => {
            document.getElementById('excelFileInput').value = '';
            document.getElementById('excelFileInput').click();
        });
        document.getElementById('excelFileInput').addEventListener('change', function () {
            if (this.files && this.files[0]) {
                importFromExcel(this.files[0]);
            }
        });

        // Mobile Floating Add Button
        document.getElementById('fabAddTx').addEventListener('click', () => {
            document.getElementById('addTxForm').reset();
            setCardTagUI('add', '');
            document.getElementById('add_date').value = state.currentView === 'dashboard' ? state.selectedDate : getTodayStr();
            document.getElementById('add_type_credit').checked = true;
            modals.quickTx.show();
        });

        // Cloud Sync Modal
        document.getElementById('cloudSyncModal').addEventListener('show.bs.modal', () => {
            document.getElementById('sync_url').value = getSyncUrl();
        });
        document.getElementById('cloudSyncForm').addEventListener('submit', async function (e) {
            e.preventDefault();
            const url = document.getElementById('sync_url').value.trim();
            if (!url) {
                localStorage.removeItem(KEYS.SYNC_URL);
                updateSyncBadge();
                modals.cloudSync.hide();
                showFlash('success', 'Switched to Local + Excel (.xlsx) mode.');
                return;
            }
            localStorage.setItem(KEYS.SYNC_URL, url);
            updateSyncBadge();
            modals.cloudSync.hide();
            // ALWAYS pull first so a new device/browser never overwrites existing Google Sheet data!
            const result = await pullFromGoogleSheets(false);
            if (result.ok && result.remoteTxCount === 0 && state.transactions.length > 0) {
                await pushToGoogleSheets();
            }
        });
        document.getElementById('btnDisconnectSync').addEventListener('click', () => {
            localStorage.removeItem(KEYS.SYNC_URL);
            document.getElementById('sync_url').value = '';
            updateSyncBadge();
            modals.cloudSync.hide();
            showFlash('success', 'Disconnected from Google Sheets. Using Local + Excel mode.');
        });
        document.getElementById('btnSyncNow').addEventListener('click', () => {
            pullFromGoogleSheets(false);
        });
        document.getElementById('btnQuickSync').addEventListener('click', () => {
            pullFromGoogleSheets(false);
        });
    }

    // ------------------------------------------------------------------
    // Boot
    // ------------------------------------------------------------------
    document.addEventListener('DOMContentLoaded', function () {
        loadLocalData();
        bindEvents();
        showAuthOrApp();
    });
})();

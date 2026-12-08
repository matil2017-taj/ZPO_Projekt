/* Punkt Obsługi – logika interfejsu.
   Dane przechowuje backend (SQLite). Ten plik odpowiada za widok, walidację wpisów
   i natychmiastową aktualizację liczników (zmiana pojawia się od razu, serwer potwierdza w tle). */
'use strict';

// ======================================================================
// STAN
// ======================================================================
const COUNT_MAX = 500;        // maks. jednorazowy wpis w Ruchu
const BAG_MAX = 50;           // maks. liczba sztuk w jednym przyjęciu
const POLL_MS = 15000;        // odświeżanie w tle (kilka stanowisk naraz)

let USERS = ['AK', 'JJ', 'JB', 'JS'];   // inicjały jak w arkuszach miesięcy; serwer podaje listę w /api/meta
let EXCEL_PATTERN = 'STATYSTYKI_{year}.xlsx';
let currentUser = loadSavedUser() || 'AK';
let activeTab = 'ruch';

// Kategorie podstawowe z szablonu Excel
const baseCategories = [
    { id: 'cat1', name: 'Turyści krajowi', excelCol: 'Kolumna B', color: 'blue' },
    { id: 'cat2', name: 'Mieszkańcy / Lokalni', excelCol: 'Kolumna C', color: 'emerald' }
];

// Najczęstsze kraje / języki dla „Turyści zagraniczni” (Kolumna F)
const foreignCountries = [
    { code: 'EN', name: 'Wielka Brytania / EN', flag: '🇬🇧' },
    { code: 'DE', name: 'Niemcy / DE', flag: '🇩🇪' },
    { code: 'ES', name: 'Hiszpania / ES', flag: '🇪🇸' },
    { code: 'CZ', name: 'Czechy / CZ', flag: '🇨🇿' },
    { code: 'UA', name: 'Ukraina / UA', flag: '🇺🇦' }
];

// Stan dnia (z serwera) – tabela wpisów i sumy dla wybranej daty
// totals.cat1 / cat2 = wybrana osoba (tak jak jej kolumny w Excelu); foreign = cały dzień; day_all = wszyscy razem
let state = { totals: { cat1: 0, cat2: 0, foreign: 0, day_all: 0, countries: {} }, entries: [], entriesTotal: 0 };
let baggageList = [];
let baggageActivePieces = 0;

// Kolejka zapisów: kliknięcia aktualizują widok od razu, a na serwer idą po kolei
let queue = Promise.resolve();
let pending = 0;
let tempId = -1;
let daySeq = 0, bagSeq = 0, chartSeq = 0;
let saving = false, bagSubmitting = false, offline = false;

// ======================================================================
// POMOCNICZE
// ======================================================================
const $ = (id) => document.getElementById(id);

function loadSavedUser() { try { return localStorage.getItem('punkt.user'); } catch (e) { return null; } }
function saveUser(u) { try { localStorage.setItem('punkt.user', u); } catch (e) { /* tryb prywatny – pomijamy */ } }

function escapeHtml(value) {
    return String(value ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function icons() { try { if (window.lucide) window.lucide.createIcons(); } catch (e) { /* brak CDN – bez ikon */ } }

// Daty w czasie LOKALNYM (toISOString dawało wczorajszą datę tuż po północy w Polsce)
function toLocalISO(d) {
    const p = (n) => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}
function getTodayISO() { return toLocalISO(new Date()); }
function getTomorrowISO() { const d = new Date(); d.setDate(d.getDate() + 1); return toLocalISO(d); }
function getCurrentTime() { return new Date().toTimeString().slice(0, 5); }

function selectedDate() {
    const v = $('entry-date').value;
    return /^\d{4}-\d{2}-\d{2}$/.test(v) ? v : getTodayISO();
}

// Tylko cyfry, bez znaków, kropek i notacji „1e2”; zwraca liczbę całkowitą albo null
function parseWhole(raw, min, max) {
    const s = String(raw ?? '').trim();
    if (!/^\d{1,4}$/.test(s)) return null;
    const n = parseInt(s, 10);
    return n >= min && n <= max ? n : null;
}

async function api(path, options = {}) {
    let res;
    try {
        res = await fetch('/api' + path, {
            method: options.method || 'GET',
            headers: options.body ? { 'Content-Type': 'application/json' } : undefined,
            body: options.body ? JSON.stringify(options.body) : undefined,
            cache: 'no-store'
        });
    } catch (e) {
        throw new Error('Brak połączenia z serwerem.');
    }
    let data = null;
    try { data = await res.json(); } catch (e) { /* odpowiedź bez JSON */ }
    if (!res.ok) throw new Error((data && data.error) || `Błąd serwera (${res.status}).`);
    return data;
}

function showToast(message, type = 'info') {
    const container = $('toast-container');
    const toast = document.createElement('div');
    const styles = {
        success: 'bg-emerald-900 text-white border-emerald-700',
        warning: 'bg-amber-900 text-white border-amber-700',
        error: 'bg-rose-900 text-white border-rose-700',
        info: 'bg-slate-900 text-white border-slate-700'
    };
    toast.className = `pointer-events-auto flex items-center gap-2.5 px-4 py-3 rounded-xl shadow-lg border text-sm font-medium transition-all duration-300 ${styles[type] || styles.info}`;
    toast.textContent = message;
    container.appendChild(toast);
    const life = type === 'info' || type === 'success' ? 3000 : 5500;
    setTimeout(() => {
        toast.classList.add('opacity-0', 'translate-y-2');
        setTimeout(() => toast.remove(), 300);
    }, life);
}

function setOnline(ok) {
    if (ok && offline) { offline = false; showToast('Połączenie z serwerem przywrócone.', 'success'); }
    if (!ok && !offline) { offline = true; showToast('Brak połączenia z serwerem – dane mogą być nieaktualne.', 'error'); }
}

// Dwustopniowe potwierdzenie (usuwanie / wydanie bagażu): pierwszy klik uzbraja przycisk na 3 s
function armAction(btn, action, label, tone) {
    if (btn.dataset.armed === '1') {
        clearTimeout(btn._armTimer);
        action();
        return;
    }
    const origHtml = btn.innerHTML, origClass = btn.className;
    btn.dataset.armed = '1';
    btn.className = `px-3 py-1.5 rounded-lg text-white text-xs font-bold cursor-pointer ${tone === 'emerald' ? 'bg-emerald-700' : 'bg-rose-600'}`;
    btn.textContent = label;
    btn._armTimer = setTimeout(() => {
        btn.dataset.armed = '0';
        btn.className = origClass;
        btn.innerHTML = origHtml;
        icons();
    }, 3000);
}

// ======================================================================
// INICJALIZACJA
// ======================================================================
document.addEventListener('DOMContentLoaded', async () => {
    $('entry-date').value = getTodayISO();
    $('bag-pickup').value = `${getTodayISO()}T18:00`;

    buildCategoryCards();
    buildForeignCards();
    renderAll();
    renderBaggage();
    fillUserSelects();
    updateExcelLabel();
    icons();

    // Blokada znaków, które pole liczbowe przepuszcza (e, +, -, kropka, przecinek)
    document.addEventListener('keydown', (e) => {
        const t = e.target;
        if (t instanceof HTMLInputElement && t.type === 'number' && ['e', 'E', '+', '-', '.', ','].includes(e.key)) e.preventDefault();
    });
    ['other-country-name', 'other-country-count'].forEach((id) =>
        $(id).addEventListener('keydown', (e) => { if (e.key === 'Enter') addOtherCountry(); }));

    $('entry-date').addEventListener('change', () => {
        if (!$('entry-date').value) $('entry-date').value = getTodayISO();
        updateExcelLabel();
        loadDay().catch((e) => showToast(e.message, 'error'));
        if (activeTab === 'wykresy') renderCharts();
    });

    try {
        const meta = await api('/meta');
        if (Array.isArray(meta.users) && meta.users.length) USERS = meta.users;
        if (meta.excel_pattern) EXCEL_PATTERN = meta.excel_pattern;
        if (Array.isArray(meta.country_suggestions)) buildCountryDatalist(meta.country_suggestions);
        if (!USERS.includes(currentUser)) currentUser = USERS[0];
        fillUserSelects();
        updateExcelLabel();
        await Promise.all([loadDay(), loadBaggage()]);
        renderCharts(true).catch(() => {});
    } catch (e) {
        setOnline(false);
    }

    setInterval(syncInBackground, POLL_MS);
    document.addEventListener('visibilitychange', () => { if (!document.hidden) syncInBackground(); });
    window.addEventListener('beforeunload', (e) => { if (pending > 0) { e.preventDefault(); e.returnValue = ''; } });
});

async function syncInBackground() {
    if (document.hidden || pending > 0) return;
    try {
        await Promise.all([loadDay(), loadBaggage()]);
        if (activeTab === 'wykresy') await renderCharts(true);
        setOnline(true);
    } catch (e) {
        setOnline(false);
    }
}

// Podpowiedzi nazw krajów w polu „Inny kraj” (serwer dopasowuje je do kolumn Excela; nieznane -> INNE)
function buildCountryDatalist(names) {
    let dl = $('country-suggestions');
    if (!dl) {
        dl = document.createElement('datalist');
        dl.id = 'country-suggestions';
        document.body.appendChild(dl);
        $('other-country-name').setAttribute('list', 'country-suggestions');
    }
    dl.innerHTML = names.map((n) => `<option value="${escapeHtml(n)}"></option>`).join('');
}

function updateExcelLabel() {
    $('excel-file-label').textContent = EXCEL_PATTERN.replace('{year}', selectedDate().slice(0, 4));
}

// ======================================================================
// ZAKŁADKI I UŻYTKOWNIK
// ======================================================================
function switchTab(tabName) {
    activeTab = tabName;
    ['ruch', 'wykresy', 'bagaz'].forEach((t) => {
        const view = $(`view-${t}`);
        const btn = $(`tab-btn-${t}`);
        if (t === tabName) {
            view.classList.remove('hidden');
            btn.classList.add('bg-white', 'text-blue-600', 'shadow-sm');
            btn.classList.remove('text-slate-600', 'hover:text-slate-900');
        } else {
            view.classList.add('hidden');
            btn.classList.remove('bg-white', 'text-blue-600', 'shadow-sm');
            btn.classList.add('text-slate-600', 'hover:text-slate-900');
        }
    });
    if (tabName === 'wykresy') renderCharts();
    if (tabName === 'bagaz') loadBaggage().catch(() => {});
    icons();
}

function setOptions(select, pairs, wanted) {
    select.innerHTML = pairs.map(([v, l]) => `<option value="${escapeHtml(v)}">${escapeHtml(l)}</option>`).join('');
    select.value = pairs.some((p) => p[0] === wanted) ? wanted : pairs[0][0];
}

function fillUserSelects() {
    const users = USERS.map((u) => [u, u]);
    setOptions($('user-select-mobile'), users, currentUser);
    setOptions($('user-select-desktop'), users, currentUser);
    const filter = $('chart-user-filter');
    setOptions(filter, [['ALL', 'Wszyscy pracownicy'], ...users], filter.value || 'ALL');
    $('user-avatar').textContent = initialsOf(currentUser);
}

function initialsOf(name) {
    return name.length <= 3 ? name.toUpperCase() : (name[0] || '?').toUpperCase();
}

function changeUser(newUser) {
    if (!USERS.includes(newUser)) return;
    currentUser = newUser;
    saveUser(newUser);
    $('user-select-mobile').value = newUser;
    $('user-select-desktop').value = newUser;
    $('user-avatar').textContent = initialsOf(newUser);
    renderCategories();   // podpis kafelków; liczby osoby dociągamy z serwera
    loadDay().catch((e) => showToast(e.message, 'error'));
    showToast(`Przełączono użytkownika na: ${newUser}`, 'info');
}

// ======================================================================
// RUCH / ZLICZENIA
// ======================================================================
function getCategoryTotal(catId) {
    return Math.max(0, state.totals[catId] || 0);
}

function getForeignCountryTotal(code) {
    return Math.max(0, (state.totals.countries && state.totals.countries[code]) || 0);
}

function renderAll() {
    renderCategories();
    renderForeignCountries();
    renderEntriesTable();
    updateBaggageBadge();
}

function acceptState(res) {
    state = { totals: res.totals, entries: res.entries, entriesTotal: res.entries_total };
    if (res.baggage) { baggageActivePieces = res.baggage.active_pieces; }
    renderAll();
}

async function loadDay() {
    await queue;
    const seq = ++daySeq;
    const day = selectedDate();
    const user = currentUser;
    const res = await api(`/day?date=${encodeURIComponent(day)}&user=${encodeURIComponent(user)}`);
    // odpowiedź nieaktualna (zmieniono datę / osobę / trwają zapisy) – pomijamy
    if (seq !== daySeq || pending > 0 || day !== selectedDate() || user !== currentUser) return;
    acceptState(res);
}

// Kafelki budujemy RAZ (identyczny markup jak w prototypie); potem podmieniamy tylko liczby,
// dzięki czemu wpisane w polach wartości nie znikają przy odświeżeniu.
function buildCategoryCards() {
    const grid = $('categories-grid');
    grid.innerHTML = '';
    const badgeColors = {
        blue: 'bg-blue-100 text-blue-700',
        emerald: 'bg-emerald-100 text-emerald-700',
        indigo: 'bg-indigo-100 text-indigo-700',
        violet: 'bg-violet-100 text-violet-700'
    };
    baseCategories.forEach((cat) => {
        const card = document.createElement('div');
        card.className = 'bg-white rounded-2xl p-5 shadow-sm border border-slate-200/80 flex flex-col justify-between transition-all hover:shadow-md';
        card.innerHTML = `
            <div class="flex items-start justify-between gap-2">
                <h3 class="text-base font-bold text-slate-800 leading-snug">${cat.name}</h3>
                <span class="text-[11px] font-semibold px-2 py-0.5 rounded-md shrink-0 ${badgeColors[cat.color] || 'bg-slate-100 text-slate-600'}">${cat.excelCol}</span>
            </div>

            <div class="my-4 text-center bg-slate-50 py-3 rounded-xl border border-slate-100">
                <span id="count-${cat.id}" class="text-4xl font-extrabold text-slate-900 tracking-tight">0</span>
                <span id="caption-${cat.id}" class="block text-xs text-slate-400 mt-0.5">osób w wybranym dniu</span>
            </div>

            <div class="space-y-2.5">
                <div class="grid grid-cols-2 gap-2.5">
                    <button onclick="quickAdjust('${cat.id}', -1)" class="flex items-center justify-center py-3 rounded-xl bg-slate-100 hover:bg-rose-100 text-slate-700 hover:text-rose-700 font-bold text-xl transition-colors active:scale-95 cursor-pointer" title="Odejmij 1 osobę">
                        <i data-lucide="minus" class="w-5 h-5"></i>
                    </button>
                    <button onclick="quickAdjust('${cat.id}', 1)" class="flex items-center justify-center py-3 rounded-xl bg-blue-600 hover:bg-blue-700 text-white font-bold text-xl shadow-sm transition-colors active:scale-95 cursor-pointer" title="Dodaj 1 osobę">
                        <i data-lucide="plus" class="w-5 h-5"></i>
                    </button>
                </div>

                <div class="flex items-center gap-2 pt-1 border-t border-slate-100">
                    <input type="number" id="input-${cat.id}" min="1" max="${COUNT_MAX}" step="1" inputmode="numeric" placeholder="Liczba..." onkeydown="if(event.key==='Enter')addCustomAmount('${cat.id}')" class="w-full bg-slate-50 border border-slate-200 rounded-xl px-3 py-2 text-sm font-semibold text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500">
                    <button onclick="addCustomAmount('${cat.id}')" class="bg-slate-800 hover:bg-slate-900 text-white text-xs font-semibold px-3.5 py-2.5 rounded-xl transition-colors shrink-0 cursor-pointer">
                        Dodaj
                    </button>
                </div>
            </div>
        `;
        grid.appendChild(card);
    });
}

function buildForeignCards() {
    const grid = $('foreign-countries-grid');
    grid.innerHTML = '';
    foreignCountries.forEach((country) => {
        const card = document.createElement('div');
        card.className = 'bg-amber-50/40 rounded-xl p-4 border border-amber-200/80 flex flex-col justify-between transition-all hover:bg-amber-50/80';
        card.innerHTML = `
            <div class="flex items-center justify-between gap-2 mb-2">
                <div class="flex items-center gap-2">
                    <span class="text-xl leading-none" role="img" aria-label="${country.code}">${country.flag}</span>
                    <span class="text-sm font-extrabold text-slate-900">${country.code}</span>
                </div>
                <span class="text-[11px] font-medium text-slate-500 truncate">${country.name.split('/')[0].trim()}</span>
            </div>

            <div class="my-2 text-center bg-white py-2 rounded-lg border border-amber-100">
                <span id="count-foreign-${country.code}" class="text-3xl font-extrabold text-slate-900">0</span>
            </div>

            <div class="space-y-2 mt-1">
                <div class="grid grid-cols-2 gap-2">
                    <button onclick="quickAdjustForeign('${country.code}', '${country.code}', -1)" class="flex items-center justify-center py-2.5 rounded-lg bg-white border border-slate-200 hover:bg-rose-100 hover:border-rose-200 text-slate-700 hover:text-rose-700 transition-colors active:scale-95 cursor-pointer" title="Odejmij 1 (${country.code})">
                        <i data-lucide="minus" class="w-4 h-4"></i>
                    </button>
                    <button onclick="quickAdjustForeign('${country.code}', '${country.code}', 1)" class="flex items-center justify-center py-2.5 rounded-lg bg-amber-600 hover:bg-amber-700 text-white shadow-sm transition-colors active:scale-95 cursor-pointer" title="Dodaj 1 (${country.code})">
                        <i data-lucide="plus" class="w-4 h-4"></i>
                    </button>
                </div>

                <div class="flex items-center gap-1.5 pt-1 border-t border-amber-200/60">
                    <input type="number" id="input-foreign-${country.code}" min="1" max="${COUNT_MAX}" step="1" inputmode="numeric" placeholder="Ile..." onkeydown="if(event.key==='Enter')addCustomForeignAmount('${country.code}', '${country.code}')" class="w-full bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 text-xs font-semibold text-slate-800 focus:outline-none focus:ring-2 focus:ring-amber-500">
                    <button onclick="addCustomForeignAmount('${country.code}', '${country.code}')" class="bg-slate-800 hover:bg-slate-900 text-white text-xs font-semibold px-2.5 py-1.5 rounded-lg transition-colors shrink-0 cursor-pointer">
                        Dodaj
                    </button>
                </div>
            </div>
        `;
        grid.appendChild(card);
    });
}

function renderCategories() {
    baseCategories.forEach((cat) => {
        const total = getCategoryTotal(cat.id);
        const el = $(`count-${cat.id}`);
        if (el) el.textContent = total;
        const cap = $(`caption-${cat.id}`);
        if (cap) cap.textContent = `osób w wybranym dniu · ${currentUser}`;
    });
    const foreignTotal = getCategoryTotal('foreign');
    $('total-foreign-count').textContent = foreignTotal;
    $('foreign-panel-total').textContent = foreignTotal;
    $('total-visitors-count').textContent = Math.max(0, state.totals.day_all || 0);
}

function renderForeignCountries() {
    foreignCountries.forEach((c) => {
        const el = $(`count-foreign-${c.code}`);
        if (el) el.textContent = getForeignCountryTotal(c.code);
    });
    $('other-foreign-total').textContent = `${getForeignCountryTotal('OTHER')} os.`;
}

// Zmiana lokalnego stanu (natychmiast po kliknięciu)
function applyLocal(categoryId, countryCode, delta) {
    const t = state.totals;
    t.day_all = Math.max(0, (t.day_all || 0) + delta);
    if (categoryId === 'foreign') {
        t.countries = t.countries || {};
        t.countries[countryCode] = Math.max(0, (t.countries[countryCode] || 0) + delta);
        t.foreign = Object.values(t.countries).reduce((a, b) => a + b, 0);
    } else {
        t[categoryId] = Math.max(0, (t[categoryId] || 0) + delta);
    }
}

// Jedyne miejsce, które dodaje wpis ruchu. Zwraca false, gdy wpis byłby niepoprawny.
function submitEntry({ categoryId, countryCode = null, countryLabel = null, count }) {
    const day = selectedDate();
    const bucket = categoryId === 'foreign' ? getForeignCountryTotal(countryCode) : getCategoryTotal(categoryId);
    if (count < 0 && bucket + count < 0) return false;   // ochrona przed wartością ujemną

    const temp = {
        id: tempId--, category: categoryId, country_code: countryCode, country_label: countryLabel,
        count, date: day, time: getCurrentTime(), user: currentUser
    };
    applyLocal(categoryId, countryCode, count);
    state.entries.unshift(temp);
    state.entriesTotal += 1;
    renderAll();

    const body = { date: day, user: currentUser, category: categoryId, country_code: countryCode, country_label: countryLabel, count };
    pending += 1;
    queue = queue
        .then(() => api('/entries', { method: 'POST', body }))
        .then(
            (res) => {
                pending -= 1;
                setOnline(true);
                if (pending === 0 && res.date === selectedDate()) acceptState(res);
            },
            (err) => {
                pending -= 1;
                // wycofanie zmiany z widoku
                state.entries = state.entries.filter((e) => e.id !== temp.id);
                state.entriesTotal = Math.max(0, state.entriesTotal - 1);
                applyLocal(categoryId, countryCode, -count);
                renderAll();
                showToast(`Nie zapisano wpisu: ${err.message}`, 'error');
                if (pending === 0) loadDay().catch(() => {});
            }
        )
        .catch((e) => console.error(e));
    return true;
}

function quickAdjust(catId, delta) {
    if (delta < 0 && getCategoryTotal(catId) <= 0) {
        showToast('Liczba osób w tej kategorii wynosi już 0.', 'warning');
        return;
    }
    submitEntry({ categoryId: catId, count: delta });
}

function addCustomAmount(catId) {
    const input = $(`input-${catId}`);
    const val = parseWhole(input.value, 1, COUNT_MAX);
    if (val === null) {
        showToast(`Wpisz poprawną liczbę osób (całkowitą, od 1 do ${COUNT_MAX}).`, 'warning');
        input.focus();
        return;
    }
    submitEntry({ categoryId: catId, count: val });
    input.value = '';
    const cat = baseCategories.find((c) => c.id === catId);
    showToast(`Dodano +${val} os. (${cat.name})`, 'success');
}

function quickAdjustForeign(countryCode, countryLabel, delta) {
    if (delta < 0 && getForeignCountryTotal(countryCode) <= 0) {
        showToast(`Liczba turystów (${countryLabel}) wynosi już 0.`, 'warning');
        return;
    }
    submitEntry({ categoryId: 'foreign', countryCode, countryLabel, count: delta });
}

function addCustomForeignAmount(countryCode, countryLabel) {
    const input = $(`input-foreign-${countryCode}`);
    const val = parseWhole(input.value, 1, COUNT_MAX);
    if (val === null) {
        showToast(`Wpisz poprawną liczbę osób dla kraju ${countryLabel} (od 1 do ${COUNT_MAX}).`, 'warning');
        input.focus();
        return;
    }
    submitEntry({ categoryId: 'foreign', countryCode, countryLabel, count: val });
    input.value = '';
    showToast(`Dodano: Turysta zagraniczny (${countryLabel}) +${val} os.`, 'success');
}

function addOtherCountry() {
    const nameInput = $('other-country-name');
    const countInput = $('other-country-count');
    const countryName = nameInput.value.trim().replace(/\s+/g, ' ');
    const val = parseWhole(countInput.value, 1, COUNT_MAX);

    if (!countryName) {
        showToast('Wpisz nazwę lub kod kraju (np. Francja, IT).', 'warning');
        nameInput.focus();
        return;
    }
    if (countryName.length > 40) {
        showToast('Nazwa kraju może mieć maksymalnie 40 znaków.', 'warning');
        nameInput.focus();
        return;
    }
    if (val === null) {
        showToast(`Wpisz poprawną liczbę osób (całkowitą, od 1 do ${COUNT_MAX}).`, 'warning');
        countInput.focus();
        return;
    }
    submitEntry({ categoryId: 'foreign', countryCode: 'OTHER', countryLabel: countryName, count: val });
    nameInput.value = '';
    countInput.value = '1';
    showToast(`Dodano: Turysta zagraniczny (${countryName}) +${val} os.`, 'success');
}

async function deleteEntry(entryId) {
    if (entryId < 0) return;   // wpis jeszcze niezapisany na serwerze
    try {
        await queue;
        const res = await api(`/entries/${entryId}?date=${encodeURIComponent(selectedDate())}&user=${encodeURIComponent(currentUser)}`, { method: 'DELETE' });
        if (pending === 0) acceptState(res);
        showToast('Usunięto wpis z listy.', 'info');
    } catch (e) {
        showToast(e.message, 'warning');
        loadDay().catch(() => {});
    }
}

function getEntryDisplayName(entry) {
    if (entry.category === 'foreign') {
        return `Turysta zagraniczny (${entry.country_label || entry.country_code || 'Inny'})`;
    }
    const cat = baseCategories.find((c) => c.id === entry.category);
    return cat ? cat.name : 'Inna';
}

function renderEntriesTable() {
    const tbody = $('entries-table-body');
    const shown = state.entries.length;
    $('entries-count-label').textContent = state.entriesTotal > shown ? `${shown} z ${state.entriesTotal} wpisów` : `${shown} wpisów`;

    if (shown === 0) {
        tbody.innerHTML = `<tr><td colspan="5" class="py-8 text-center text-slate-400">Brak wpisów do wyświetlenia. Użyj przycisków + na kafelkach powyżej.</td></tr>`;
        return;
    }

    tbody.innerHTML = state.entries.map((entry) => {
        const isForeign = entry.category === 'foreign';
        const isPositive = entry.count > 0;
        const unsaved = entry.id < 0;
        return `
            <tr class="hover:bg-slate-50/80 transition-colors ${unsaved ? 'opacity-60' : ''}">
                <td class="py-3.5 px-5 font-semibold text-slate-800">
                    <div class="flex items-center gap-2">
                        <span class="w-2 h-2 rounded-full ${isForeign ? 'bg-amber-500' : 'bg-blue-500'}"></span>
                        <span>${escapeHtml(getEntryDisplayName(entry))}</span>
                    </div>
                </td>
                <td class="py-3.5 px-5">
                    <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-bold ${isPositive ? 'bg-blue-100 text-blue-800' : 'bg-rose-100 text-rose-800'}">
                        ${isPositive ? '+' + entry.count : entry.count} os.
                    </span>
                </td>
                <td class="py-3.5 px-5 text-slate-600">${escapeHtml(entry.date)} • <span class="font-medium text-slate-800">${escapeHtml(entry.time)}</span></td>
                <td class="py-3.5 px-5">
                    <span class="inline-flex items-center gap-1.5 text-slate-700 font-medium">
                        <span class="w-2 h-2 rounded-full bg-slate-400"></span>
                        ${escapeHtml(entry.user)}
                    </span>
                </td>
                <td class="py-3.5 px-5 text-right">
                    <button ${unsaved ? 'disabled' : ''} onclick="armAction(this, () => deleteEntry(${entry.id}), 'Na pewno?', 'rose')" class="text-slate-400 hover:text-rose-600 p-1.5 rounded-lg hover:bg-rose-50 transition-colors cursor-pointer" title="Usuń wpis">
                        <i data-lucide="trash-2" class="w-4 h-4"></i>
                    </button>
                </td>
            </tr>`;
    }).join('');
    icons();
}

// ======================================================================
// BAGAŻ
// ======================================================================
function updateBaggageBadge() {
    $('baggage-badge').textContent = baggageActivePieces;
}

function applyBaggage(res) {
    baggageList = res.items;
    baggageActivePieces = res.active_pieces;
    updateBaggageBadge();
    renderBaggage();
}

async function loadBaggage() {
    const seq = ++bagSeq;
    const res = await api('/baggage');
    if (seq !== bagSeq) return;
    applyBaggage(res);
}

function formatPickup(pickup) {
    const [d, t] = pickup.split('T');
    let label = `${d.slice(8, 10)}.${d.slice(5, 7)}.${d.slice(0, 4)}`;
    if (d === getTodayISO()) label = 'Dziś';
    else if (d === getTomorrowISO()) label = 'Jutro';
    return { label, time: t, overdue: new Date(pickup) < new Date() };
}

function clearBaggageDateFilter() {
    $('filter-bag-date').value = '';
    renderBaggage();
}

function renderBaggage() {
    const tbody = $('baggage-table-body');
    const status = $('filter-bag-status').value;
    const date = $('filter-bag-date').value;
    const q = $('filter-bag-search').value.trim().toLowerCase();
    const qDigits = q.replace(/\D/g, '');
    $('clear-date-btn').classList.toggle('hidden', !date);

    const items = baggageList.filter((b) =>
        (status === 'ALL' || b.status === status) &&
        (!date || b.pickup.slice(0, 10) === date) &&
        (!q || b.name.toLowerCase().includes(q) || b.phone.toLowerCase().includes(q) ||
            (qDigits.length > 0 && b.phone.replace(/\D/g, '').includes(qDigits)))
    );

    if (items.length === 0) {
        const msg = baggageList.length === 0 ? 'Brak przechowywanych bagaży.' : 'Brak bagaży pasujących do filtrów.';
        tbody.innerHTML = `<tr><td colspan="7" class="py-8 text-center text-slate-400">${msg}</td></tr>`;
        return;
    }

    tbody.innerHTML = items.map((b) => {
        const p = formatPickup(b.pickup);
        const paid = b.status === 'Opłacone';
        const tel = b.phone.replace(/[^\d+]/g, '');
        return `
            <tr class="hover:bg-slate-50/80 transition-colors">
                <td class="py-3.5 px-5 font-semibold text-slate-800">${escapeHtml(b.name)}</td>
                <td class="py-3.5 px-5 text-slate-600"><a href="tel:${escapeHtml(tel)}" class="hover:text-blue-600">${escapeHtml(b.phone)}</a></td>
                <td class="py-3.5 px-5">
                    <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-bold bg-blue-100 text-blue-800">${b.count} szt.</span>
                </td>
                <td class="py-3.5 px-5 text-slate-600">
                    <span class="font-medium text-slate-800">${p.label}</span> • ${escapeHtml(p.time)}
                    ${p.overdue ? '<span class="ml-1.5 inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-bold bg-rose-100 text-rose-800">po terminie</span>' : ''}
                </td>
                <td class="py-3.5 px-5">
                    <button onclick="toggleBaggageStatus(${b.id}, '${paid ? 'Nieopłacone' : 'Opłacone'}')" title="Kliknij, aby zmienić status płatności"
                        class="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-bold cursor-pointer transition-colors ${paid ? 'bg-emerald-100 text-emerald-800 hover:bg-emerald-200' : 'bg-amber-100 text-amber-800 hover:bg-amber-200'}">
                        ${b.status}
                    </button>
                </td>
                <td class="py-3.5 px-5 text-slate-500 max-w-xs truncate" title="${escapeHtml(b.notes)}">${b.notes ? escapeHtml(b.notes) : '—'}</td>
                <td class="py-3.5 px-5 text-right">
                    <div class="inline-flex items-center gap-1.5">
                        <button onclick="armAction(this, () => markPickedUp(${b.id}), 'Potwierdź', 'emerald')" class="px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold shadow-sm transition-colors active:scale-95 cursor-pointer" title="Klient odebrał bagaż">Wydaj</button>
                        <button onclick="armAction(this, () => deleteBaggage(${b.id}), 'Na pewno?', 'rose')" class="text-slate-400 hover:text-rose-600 p-1.5 rounded-lg hover:bg-rose-50 transition-colors cursor-pointer" title="Usuń wpis (pomyłka)">
                            <i data-lucide="trash-2" class="w-4 h-4"></i>
                        </button>
                    </div>
                </td>
            </tr>`;
    }).join('');
    icons();
}

async function addBaggage(event) {
    event.preventDefault();
    if (bagSubmitting) return;

    const name = $('bag-name').value.trim();
    const phone = $('bag-phone').value.trim();
    const count = parseWhole($('bag-count').value, 1, BAG_MAX);
    const pickup = $('bag-pickup').value;
    const status = $('bag-status').value;
    const notes = $('bag-notes').value.trim();

    if (!name) { showToast('Wpisz imię i nazwisko klienta.', 'warning'); $('bag-name').focus(); return; }
    if (!/^[0-9+()\-\s]{7,25}$/.test(phone) || (phone.match(/\d/g) || []).length < 7) {
        showToast('Wpisz poprawny numer kontaktowy (min. 7 cyfr).', 'warning'); $('bag-phone').focus(); return;
    }
    if (count === null) { showToast(`Liczba sztuk: wpisz liczbę całkowitą od 1 do ${BAG_MAX}.`, 'warning'); $('bag-count').focus(); return; }
    if (!pickup) { showToast('Podaj planowany odbiór (data i godzina).', 'warning'); $('bag-pickup').focus(); return; }

    bagSubmitting = true;
    const submit = $('baggage-form').querySelector('[type="submit"]');
    submit.disabled = true;
    try {
        const res = await api('/baggage', { method: 'POST', body: { user: currentUser, name, phone, count, pickup, status, notes } });
        applyBaggage(res);
        $('baggage-form').reset();
        $('bag-count').value = '1';
        $('bag-pickup').value = `${getTodayISO()}T18:00`;
        showToast(`Przyjęto bagaż: ${name} (${count} szt.)`, 'success');
    } catch (e) {
        showToast(`Nie zapisano bagażu: ${e.message}`, 'error');
    } finally {
        bagSubmitting = false;
        submit.disabled = false;
    }
}

async function markPickedUp(id) {
    try {
        const res = await api(`/baggage/${id}/pickup`, { method: 'POST', body: { user: currentUser } });
        applyBaggage(res);
        showToast('Bagaż wydany – zdjęto z listy.', 'success');
    } catch (e) {
        showToast(e.message, 'error');
        loadBaggage().catch(() => {});
    }
}

async function toggleBaggageStatus(id, newStatus) {
    try {
        applyBaggage(await api(`/baggage/${id}/status`, { method: 'POST', body: { status: newStatus } }));
    } catch (e) {
        showToast(e.message, 'error');
        loadBaggage().catch(() => {});
    }
}

async function deleteBaggage(id) {
    try {
        applyBaggage(await api(`/baggage/${id}`, { method: 'DELETE' }));
        showToast('Usunięto wpis bagażu.', 'info');
    } catch (e) {
        showToast(e.message, 'error');
    }
}

// ======================================================================
// WYKRESY
// ======================================================================
function barRow(label, value, total, barClass, prefix = '') {
    const pct = total > 0 ? Math.round((value / total) * 100) : 0;
    return `
        <div>
            <div class="flex items-center justify-between text-sm mb-1.5">
                <span class="font-semibold text-slate-700">${prefix}${escapeHtml(label)}</span>
                <span class="font-bold text-slate-900">${value} <span class="text-xs font-medium text-slate-400">(${pct}%)</span></span>
            </div>
            <div class="h-3 bg-slate-100 rounded-full overflow-hidden">
                <div class="h-full rounded-full ${barClass} transition-all duration-500" style="width: ${pct}%"></div>
            </div>
        </div>`;
}

async function renderCharts(quiet = false) {
    const seq = ++chartSeq;
    const user = $('chart-user-filter').value || 'ALL';
    const period = $('chart-period-filter').value || 'TODAY';
    let res;
    try {
        await queue;
        res = await api(`/stats?date=${encodeURIComponent(selectedDate())}&user=${encodeURIComponent(user)}&period=${encodeURIComponent(period)}`);
    } catch (e) {
        if (quiet) throw e;
        showToast(`Nie udało się wczytać wykresów: ${e.message}`, 'error');
        return;
    }
    if (seq !== chartSeq) return;

    const cats = res.categories;
    $('chart-cat-total').textContent = `Suma: ${res.total}`;
    $('chart-categories-container').innerHTML =
        barRow('Turyści krajowi', cats.cat1, res.total, 'bg-blue-500') +
        barRow('Mieszkańcy / Lokalni', cats.cat2, res.total, 'bg-emerald-500') +
        barRow('Turyści zagraniczni', cats.foreign, res.total, 'bg-amber-500');

    $('chart-foreign-total').textContent = `Suma: ${cats.foreign}`;
    $('chart-foreign-container').innerHTML =
        foreignCountries.map((c) => barRow(c.code, res.foreign[c.code] || 0, cats.foreign, 'bg-amber-500', `${c.flag} `)).join('') +
        barRow('Inne kraje', res.foreign.OTHER || 0, cats.foreign, 'bg-slate-400', '🌍 ');

    const usersTotal = res.users.reduce((a, u) => a + u.count, 0);
    $('chart-users-container').innerHTML = res.users.map((u) => barRow(u.user, u.count, usersTotal, 'bg-blue-600')).join('');
}

// ======================================================================
// ZAPIS DO EXCELA
// ======================================================================
async function saveToExcel() {
    if (saving) return;
    saving = true;
    const info = $('last-saved-info');
    info.textContent = 'Zapisywanie…';
    info.classList.remove('hidden');
    try {
        await queue;   // najpierw dokończ zapisy wpisów, żeby plik zawierał wszystko
        const res = await api('/export', { method: 'POST', body: { date: selectedDate() } });
        if (res.written === 0) {
            info.textContent = 'Brak danych do zapisu';
            showToast(res.message, 'warning');
        } else {
            info.textContent = `Ostatni zapis: ${res.saved_at}`;
            showToast(`${res.message} • godz. ${res.saved_at}`, 'success');
        }
    } catch (e) {
        info.textContent = 'Zapis nieudany';
        showToast(`Nie udało się zapisać do Excela: ${e.message}`, 'error');
    } finally {
        saving = false;
    }
}

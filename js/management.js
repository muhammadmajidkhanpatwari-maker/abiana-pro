/**
 * ABIANA PRO - Unified Application Controller (Pure Static Vanilla JS + Firebase CDN)
 * Powers both index.html (Extractor) and management.html (Management & Status Sync)
 * 
 * Features:
 * 1. Firebase Modular SDK CDN (Authentication & Firestore Cloud Database)
 * 2. Dark / Light Theme Toggle with LocalStorage Persistence
 * 3. PDF Extraction & Cloud Storage Sync
 * 4. Excel Sync for Khata (Col D) and Status (Col O) with Mismatch Export
 * 5. SheetJS Excel Export with 17-digit PSID string formatting
 * 6. Undo & Redo History
 * 7. Live Dashboard, Search Filtering, Column Sorting, and Print Reports
 */

import { initializeApp } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js";
import { 
    getAuth, 
    signInWithEmailAndPassword, 
    createUserWithEmailAndPassword, 
    onAuthStateChanged, 
    signOut 
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js";
import { 
    getFirestore, 
    collection, 
    doc, 
    setDoc, 
    getDocs, 
    addDoc, 
    updateDoc, 
    deleteDoc, 
    writeBatch,
    onSnapshot
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";
import {
    saveOriginalPdfToVault,
    getPdfRecordForBill,
    renderOriginalPdfPage,
    indexAndSaveAttachedPdf,
    clearUserPdfsFromVault
} from "./pdf_vault.js?v=5.9";

// ==========================================================================
// FIREBASE CONFIGURATION
// ==========================================================================
const firebaseConfig = {
    apiKey: "AIzaSyB4Jk1cs8F7stgiNZR__RgQG0c9EdxzwbM",
    authDomain: "abiana-pro.firebaseapp.com",
    projectId: "abiana-pro",
    storageBucket: "abiana-pro.appspot.com",
    messagingSenderId: "657196896447",
    appId: "1:657196896447:web:44438e213b3be2249df60a",
    measurementId: "G-9MB0YFMEF3"
};

// Initialize Firebase SDK
const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);

// Global Shared State (Strictly Per-User Scoped)
let currentUser = null;
let activeUid = null;
let billsUnsubscribe = null;
let billData = [];
let historyStack = [];
let redoStack = [];
let currentSort = { col: '', dir: 'asc' };
let authMode = 'login';
let mMismatchList = [];
let selectedExtractorMouza = 'all';
let selectedManagementMouza = 'all';
let selectedPatwariLang = (localStorage.getItem('abiana_patwari_lang') === 'urdu') ? 'urdu' : 'eng';
let urduTranslationCache = {};
let urduTranslationGen = 0;
let urduTranslationInFlight = false;
let urduTranslationPending = false;

function getUserUrduCacheKey(uid) {
    return uid ? `abiana_u_${uid}_urdu_cache` : null;
}

function loadUserUrduCache(uid) {
    urduTranslationCache = {};
    const key = getUserUrduCacheKey(uid);
    if (!key) return;
    try {
        const raw = localStorage.getItem(key);
        if (raw) {
            const parsed = JSON.parse(raw);
            if (parsed && typeof parsed === 'object') urduTranslationCache = parsed;
        }
    } catch (e) {}
}

function saveUserUrduCache(uid) {
    const key = getUserUrduCacheKey(uid || activeUid);
    if (!key) return;
    try {
        localStorage.setItem(key, JSON.stringify(urduTranslationCache));
    } catch (e) {}
}

function normalizeTranslationKey(text) {
    return String(text || '').replace(/\s+/g, ' ').trim();
}

function isUrduScriptText(text) {
    const s = normalizeTranslationKey(text);
    return /[\u0600-\u06FF]/.test(s) && !/[A-Za-z]/.test(s);
}

function expandPatwariAbbreviations(rawText) {
    let s = normalizeTranslationKey(rawText);
    if (!s) return '';
    s = s.replace(/\./g, ' ').replace(/\s+/g, ' ').trim();
    s = s.replace(/\bW\s*\/\s*O\b/gi, 'Wife of');
    s = s.replace(/\bWo\b/gi, 'Wife of');
    s = s.replace(/\bWd\s*\/\s*O\b/gi, 'Widow of');
    s = s.replace(/\bWdo\b/gi, 'Widow of');
    s = s.replace(/\bD\s*\/\s*O\b/gi, 'Daughter of');
    s = s.replace(/\bDo\b/gi, 'Daughter of');
    s = s.replace(/\bS\s*\/\s*O\b/gi, 'Son of');
    s = s.replace(/\bSo\b/gi, 'Son of');
    s = s.replace(/\b(M|Mohd|Md|Muhd|Mhd)\b/gi, 'Muhammad');
    s = s.replace(/\b(Gh|Ghlm)\b/gi, 'Ghulam');
    s = s.replace(/\bMst\b/gi, 'Musamat');
    s = s.replace(/\bBb\b/gi, 'Bibi');
    s = s.replace(/\bAhmd\b/gi, 'Ahmad');
    s = s.replace(/\bHuss\b/gi, 'Hussain');
    s = s.replace(/\bHsn\b/gi, 'Hassan');
    s = s.replace(/\bBux\b/gi, 'Bakhsh');
    s = s.replace(/\bRehm\b/gi, 'Rehman');
    s = s.replace(/\bKhl\b/gi, 'Khaliq');
    s = s.replace(/\bEtc\b/gi, 'etc');
    return s.replace(/\s+/g, ' ').trim();
}

const URDU_WORD_DICTIONARY = {
    'muhammad': 'محمد', 'mohammad': 'محمد', 'mahmood': 'محمود', 'mehmood': 'محمود',
    'ahmad': 'احمد', 'ahmed': 'احمد', 'ali': 'علی', 'hussain': 'حسین', 'husain': 'حسین',
    'hassan': 'حسن', 'hasan': 'حسن', 'ghulam': 'غلام', 'abdul': 'عبدال', 'allah': 'اللہ',
    'rasheed': 'رشید', 'rashid': 'رشید', 'ramzan': 'رمضان', 'arshad': 'ارشد', 'ashraf': 'اشرف',
    'akbar': 'اکبر', 'akber': 'اکبر', 'abbas': 'عباس', 'iqbal': 'اقبال', 'irshad': 'ارشاد',
    'rasool': 'رسول', 'rasul': 'رسول', 'bakhsh': 'بخش', 'sadiq': 'صادق', 'sadeeq': 'صادق',
    'saddique': 'صدیق', 'shafi': 'شفیع', 'shafiq': 'شفیق', 'farooq': 'فاروق', 'tariq': 'طارق',
    'sajjad': 'سجاد', 'sajad': 'سجاد', 'altaf': 'الطاف', 'nawaz': 'نواز', 'sarwar': 'سرور',
    'sarwer': 'سرور', 'mushtaq': 'مشتاق', 'mulazim': 'ملازم', 'faqeer': 'فقیر', 'faqir': 'فقیر',
    'shehzada': 'شہزادہ', 'shahzada': 'شہزادہ', 'khaliq': 'خالق', 'aziz': 'عزیز', 'yousaf': 'یوسف',
    'yousef': 'یوسف', 'yousuf': 'یوسف', 'imran': 'عمران', 'kamran': 'کامران', 'zafar': 'ظفر',
    'zaffar': 'ظفر', 'imtiaz': 'امتیاز', 'imteyaz': 'امتیاز', 'naeem': 'نعیم', 'ullah': 'اللہ',
    'wahid': 'واحد', 'faiz': 'فیض', 'peer': 'پیر', 'pir': 'پیر', 'saeed': 'سعید', 'saheed': 'سعید',
    'muneer': 'منیر', 'munir': 'منیر', 'rana': 'رانا', 'mai': 'مائی', 'bibi': 'بی بی',
    'musamat': 'مسمات', 'ruqiya': 'رقیہ', 'ruqaiya': 'رقیہ', 'razia': 'رضیہ', 'hajran': 'ہاجراں',
    'majeed': 'مجید', 'majid': 'مجید', 'khalid': 'خالد', 'zahid': 'زاہد', 'shahid': 'شاہد',
    'wife': 'زوجہ', 'daughter': 'دختر', 'son': 'ولد', 'widow': 'بیوہ', 'of': '', 'etc': 'وغیرہ',
    'sipra': 'سپرا', 'chandia': 'چانڈیہ', 'noon': 'نون', 'non': 'نون', 'ranujh': 'رانوجھ',
    'hanjra': 'ہنجرا', 'machi': 'ماچھی', 'kharl': 'کھرل', 'pitafi': 'پتافی', 'patafi': 'پتافی',
    'verar': 'ویرڑ', 'bakhar': 'بکھر'
};

function transliterateWordFallback(word) {
    if (!word) return '';
    const lower = word.toLowerCase();
    if (Object.prototype.hasOwnProperty.call(URDU_WORD_DICTIONARY, lower)) {
        return URDU_WORD_DICTIONARY[lower];
    }
    if (!/[a-zA-Z]/.test(word)) return word;
    let out = '';
    for (let i = 0; i < lower.length; i++) {
        const two = lower.slice(i, i + 2);
        const ch = lower[i];
        if (two === 'sh') { out += 'ش'; i++; continue; }
        if (two === 'ch') { out += 'چ'; i++; continue; }
        if (two === 'kh') { out += 'خ'; i++; continue; }
        if (two === 'gh') { out += 'غ'; i++; continue; }
        if (two === 'th') { out += 'تھ'; i++; continue; }
        if (two === 'ph') { out += 'ف'; i++; continue; }
        if (two === 'dh') { out += 'دھ'; i++; continue; }
        if (two === 'bh') { out += 'بھ'; i++; continue; }
        if (two === 'ee' || two === 'ea' || two === 'ai' || two === 'ay') { out += 'ی'; i++; continue; }
        if (two === 'oo' || two === 'ou') { out += 'و'; i++; continue; }
        if (two === 'aa') { out += 'ا'; i++; continue; }
        const map = { a: 'ا', b: 'ب', c: 'ک', d: 'د', e: i === 0 ? 'ا' : 'ی', f: 'ف', g: 'گ', h: 'ہ', i: i === 0 ? 'ا' : 'ی', j: 'ج', k: 'ک', l: 'ل', m: 'م', n: 'ن', o: 'و', p: 'پ', q: 'ق', r: 'ر', s: 'س', t: 'ت', u: i === 0 ? 'ع' : 'و', v: 'و', w: 'و', x: 'کس', y: 'ی', z: 'ز' };
        out += map[ch] || ch;
    }
    return out;
}

function fallbackToUrduName(rawText) {
    const expanded = expandPatwariAbbreviations(rawText);
    if (!expanded) return '';
    if (isUrduScriptText(expanded)) return expanded;
    return expanded.split(/\s+/).map(w => transliterateWordFallback(w)).filter(Boolean).join(' ').replace(/عبدال\s+/g, 'عبدال').trim() || expanded;
}

function cleanTranslatedUrduOutput(text) {
    return String(text || '').replace(/[۔.]+$/g, '').replace(/\s+/g, ' ').trim();
}

function getCachedUrduOnly(rawText) {
    const key = normalizeTranslationKey(rawText);
    if (!key || key === 'N/A' || key === '-') return '';
    if (isUrduScriptText(key)) return key;
    return urduTranslationCache[key] || '';
}

function getDisplayUrdu(rawText) {
    const key = normalizeTranslationKey(rawText);
    if (!key) return '';
    if (key === 'N/A' || key === '-') return key;
    if (isUrduScriptText(key)) return key;
    if (urduTranslationCache[key]) return urduTranslationCache[key];
    return fallbackToUrduName(key);
}

async function fetchGoogleTranslateBatch(lines) {
    if (!lines || lines.length === 0) return [];
    const prepared = lines.map(line => expandPatwariAbbreviations(line) || line);
    const url = `https://translate.googleapis.com/translate_a/single?client=gtx&sl=en&tl=ur&dt=t&q=${encodeURIComponent(prepared.join('\n'))}`;
    const res = await fetch(url);
    if (!res.ok) throw new Error(`Translate HTTP ${res.status}`);
    const data = await res.json();
    let translatedWhole = '';
    if (Array.isArray(data) && Array.isArray(data[0])) {
        translatedWhole = data[0].map(seg => (seg && seg[0]) ? seg[0] : '').join('');
    }
    const outLines = translatedWhole.split('\n').map(cleanTranslatedUrduOutput);
    if (outLines.length === lines.length) return outLines;
    if (lines.length === 1) return [cleanTranslatedUrduOutput(translatedWhole) || fallbackToUrduName(lines[0])];
    const mid = Math.ceil(lines.length / 2);
    return (await fetchGoogleTranslateBatch(lines.slice(0, mid))).concat(await fetchGoogleTranslateBatch(lines.slice(mid)));
}

async function translatePatwariNamesInBackground() {
    if (selectedPatwariLang !== 'urdu' || !billData || billData.length === 0) return;
    const myGen = urduTranslationGen;
    const isMgmt = !!document.getElementById('mTableBody');
    const priorityScope = isMgmt ? selectedManagementMouza : selectedExtractorMouza;

    const seen = new Set();
    const uncached = [];
    const addCandidate = (val) => {
        const key = normalizeTranslationKey(val);
        if (!key || key === 'N/A' || key === '-' || seen.has(key)) return;
        if (isUrduScriptText(key) || !/[A-Za-z]/.test(key) || urduTranslationCache[key]) return;
        seen.add(key);
        uncached.push(key);
    };

    const orderedBills = (priorityScope && priorityScope !== 'all')
        ? billData.filter(b => getBillMouza(b) === priorityScope).concat(billData.filter(b => getBillMouza(b) !== priorityScope))
        : billData;

    orderedBills.forEach(b => {
        addCandidate(b.mouza);
        addCandidate(b.name);
        addCandidate(b.father);
    });

    if (uncached.length === 0) return;
    if (urduTranslationInFlight) { urduTranslationPending = true; return; }

    urduTranslationInFlight = true;
    urduTranslationPending = false;
    try {
        const chunks = [];
        let current = [];
        let charCount = 0;
        for (const item of uncached) {
            const len = expandPatwariAbbreviations(item).length + 1;
            if (current.length >= 25 || (current.length > 0 && charCount + len > 1300)) {
                chunks.push(current);
                current = [];
                charCount = 0;
            }
            current.push(item);
            charCount += len;
        }
        if (current.length > 0) chunks.push(current);

        let idx = 0;
        const worker = async () => {
            while (idx < chunks.length) {
                if (myGen !== urduTranslationGen || selectedPatwariLang !== 'urdu') return;
                const batch = chunks[idx++];
                try {
                    const translated = await fetchGoogleTranslateBatch(batch);
                    if (myGen !== urduTranslationGen) return;
                    let changed = false;
                    batch.forEach((origKey, bIdx) => {
                        const out = cleanTranslatedUrduOutput(translated[bIdx]);
                        if (out) { urduTranslationCache[origKey] = out; changed = true; }
                    });
                    if (changed && selectedPatwariLang === 'urdu' && myGen === urduTranslationGen) {
                        saveUserUrduCache(activeUid);
                        populateMouzaDropdowns();
                        renderCurrentPageTable(billData);
                    }
                } catch (err) {
                    console.warn("Urdu batch translation fallback:", err);
                }
            }
        };
        await Promise.all([worker(), worker()]);
    } finally {
        urduTranslationInFlight = false;
        if (urduTranslationPending && selectedPatwariLang === 'urdu' && myGen === urduTranslationGen) {
            urduTranslationPending = false;
            translatePatwariNamesInBackground();
        }
    }
}

function getBillMouza(bill) {
    const m = bill && bill.mouza ? String(bill.mouza).replace(/\s+/g, ' ').trim() : '';
    if (!m || m === 'N/A') return '';
    // Ignore legacy numeric-only bill figures while preserving real Mouzas & Chak codes
    if (!/[A-Za-z\u0600-\u06FF\/]/.test(m)) return '';
    return m;
}

function getUniqueMouzas(data) {
    const set = new Set();
    (data || []).forEach(b => {
        const m = getBillMouza(b);
        if (m) set.add(m);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b));
}

function populateMouzaDropdowns() {
    const mouzas = getUniqueMouzas(billData);
    const isUrdu = (selectedPatwariLang === 'urdu');
    const extSelect = document.getElementById('mouzaFilter');
    if (extSelect) {
        if (selectedExtractorMouza !== 'all' && !mouzas.includes(selectedExtractorMouza)) {
            selectedExtractorMouza = 'all';
        }
        extSelect.innerHTML = `<option value="all">${isUrdu ? `تمام مواضعات (${billData.length})` : `تمام مواضعات (All Mouzas - ${billData.length})`}</option>` +
            mouzas.map(m => {
                const count = billData.filter(b => getBillMouza(b) === m).length;
                const safeVal = m.replace(/"/g, '&quot;');
                const label = isUrdu ? getDisplayUrdu(m) : m;
                return `<option value="${safeVal}">${label} (${count})</option>`;
            }).join('');
        extSelect.value = selectedExtractorMouza;
    }

    const mgmtSelect = document.getElementById('mMouzaFilter');
    if (mgmtSelect) {
        if (selectedManagementMouza !== 'all' && !mouzas.includes(selectedManagementMouza)) {
            selectedManagementMouza = 'all';
        }
        mgmtSelect.innerHTML = `<option value="all">${isUrdu ? `تمام مواضعات (${billData.length})` : `تمام مواضعات (All Mouzas - ${billData.length})`}</option>` +
            mouzas.map(m => {
                const count = billData.filter(b => getBillMouza(b) === m).length;
                const safeVal = m.replace(/"/g, '&quot;');
                const label = isUrdu ? getDisplayUrdu(m) : m;
                return `<option value="${safeVal}">${label} (${count})</option>`;
            }).join('');
        mgmtSelect.value = selectedManagementMouza;
    }
}

function getMouzaScopedExtractorBills() {
    if (!selectedExtractorMouza || selectedExtractorMouza === 'all') return billData;
    return billData.filter(b => getBillMouza(b) === selectedExtractorMouza);
}

function getFilteredExtractorBills() {
    const tableSearch = document.getElementById('tableSearch');
    const term = (tableSearch ? tableSearch.value : '').toLowerCase().trim();
    const scoped = getMouzaScopedExtractorBills();
    if (!term) return scoped;
    return scoped.filter(b =>
        (b.name && b.name.toLowerCase().includes(term)) ||
        (b.name && getCachedUrduOnly(b.name).toLowerCase().includes(term)) ||
        (b.khata && String(b.khata).toLowerCase().includes(term)) ||
        (b.psid && String(b.psid).includes(term)) ||
        (b.father && b.father.toLowerCase().includes(term)) ||
        (b.father && getCachedUrduOnly(b.father).toLowerCase().includes(term)) ||
        (b.mouza && String(b.mouza).toLowerCase().includes(term)) ||
        (b.mouza && getCachedUrduOnly(b.mouza).toLowerCase().includes(term)) ||
        (b.area && String(b.area).toLowerCase().includes(term))
    );
}

function formatDisplayArea(areaVal, isUrdu) {
    const raw = String(areaVal == null ? '' : areaVal).trim();
    if (!raw || raw === 'N/A' || raw === '—') return '—';
    if (!isUrdu) return raw;
    return raw
        .replace(/\bAcres?\b/gi, 'ایکڑ')
        .replace(/\bKanals?\b/gi, 'کنال')
        .replace(/\bMarlas?\b/gi, 'مرلہ')
        .replace(/\bSarsais?\b/gi, 'سرسائی')
        .replace(/\s*,\s*/g, '، ');
}

function normalizeAreaForStorage(areaVal) {
    const raw = String(areaVal == null ? '' : areaVal).trim();
    if (!raw || raw === '—') return '';
    return raw
        .replace(/ایکڑ/g, 'Acre')
        .replace(/کنال/g, 'Kanal')
        .replace(/مرلہ/g, 'Marla')
        .replace(/سرسائی/g, 'Sarsai')
        .replace(/\s*،\s*/g, ', ')
        .replace(/\s+/g, ' ')
        .trim();
}

function parseAreaToMarlas(areaVal) {
    const norm = normalizeAreaForStorage(areaVal);
    if (!norm) return 0;
    let total = 0;
    const acre = norm.match(/([\d.]+)\s*Acre/i);
    const kanal = norm.match(/([\d.]+)\s*Kanal/i);
    const marla = norm.match(/([\d.]+)\s*Marla/i);
    const sarsai = norm.match(/([\d.]+)\s*Sarsai/i);
    if (acre) total += (parseFloat(acre[1]) || 0) * 160;
    if (kanal) total += (parseFloat(kanal[1]) || 0) * 20;
    if (marla) total += (parseFloat(marla[1]) || 0);
    if (sarsai) total += (parseFloat(sarsai[1]) || 0) / 9;
    return total;
}

function getMouzaScopedManagementBills() {
    if (!selectedManagementMouza || selectedManagementMouza === 'all') return billData;
    return billData.filter(b => getBillMouza(b) === selectedManagementMouza);
}

function getFilteredManagementBills() {
    const mSearchInput = document.getElementById('mSearchInput');
    const mStatusFilter = document.getElementById('mStatusFilter');
    const term = (mSearchInput ? mSearchInput.value : '').toLowerCase().trim();
    const stat = mStatusFilter ? mStatusFilter.value : 'all';

    return getMouzaScopedManagementBills().filter(b => {
        const st = (b.status || 'UNPAID').toLowerCase();
        const matchesStat = (stat === 'all' || st === stat);
        if (!matchesStat) return false;
        if (!term) return true;
        return (
            (b.name && b.name.toLowerCase().includes(term)) ||
            (b.name && getCachedUrduOnly(b.name).toLowerCase().includes(term)) ||
            (b.father && b.father.toLowerCase().includes(term)) ||
            (b.father && getCachedUrduOnly(b.father).toLowerCase().includes(term)) ||
            (b.psid && String(b.psid).toLowerCase().includes(term)) ||
            (b.khata && String(b.khata).toLowerCase().includes(term)) ||
            (b.mouza && String(b.mouza).toLowerCase().includes(term)) ||
            (b.mouza && getCachedUrduOnly(b.mouza).toLowerCase().includes(term))
        );
    });
}

function clearMgmtNonThemeStorage() {
    ['abiana_master_data', 'abiana_master_mouzas', 'abiana_patwar_circles', 'abiana_patwar_mappings', 'abiana_urdu_overrides', 'abiana_report_remissions', 'abiana_deleted_circles', 'abiana_deleted_mappings'].forEach(k => {
        try { localStorage.removeItem(k); } catch (e) {}
    });
    try {
        for (let i = localStorage.length - 1; i >= 0; i--) {
            const k = localStorage.key(i);
            if (k && k.startsWith('abiana_u_')) localStorage.removeItem(k);
        }
    } catch (e) {}
    try {
        for (let i = sessionStorage.length - 1; i >= 0; i--) {
            const k = sessionStorage.key(i);
            if (k && k.startsWith('abiana_')) sessionStorage.removeItem(k);
        }
    } catch (e) {}
}

function unsubscribeMgmtBills() {
    if (typeof billsUnsubscribe === 'function') {
        try { billsUnsubscribe(); } catch (e) {}
    }
    billsUnsubscribe = null;
}

function resetMgmtSessionState() {
    unsubscribeMgmtBills();
    urduTranslationGen++;
    urduTranslationInFlight = false;
    urduTranslationPending = false;
    urduTranslationCache = {};
    billData = [];
    historyStack = [];
    redoStack = [];
    mMismatchList = [];
    selectedExtractorMouza = 'all';
    selectedManagementMouza = 'all';
    populateMouzaDropdowns();
    renderCurrentPageTable([]);
    updateMismatchUI();
    updateUndoRedoButtons();
}

// Column definitions for Extractor table (SR, Consumer Name, Father Name, PSID, Khata, Within, After, Area, Action, View Bill)
const columns = [
    { id: 'name', label: 'Consumer Name', urduLabel: 'نام کھاتہ دار', index: 2, visible: true },
    { id: 'father', label: 'Father Name', urduLabel: 'ولدیت', index: 3, visible: true },
    { id: 'psid', label: 'PSID', urduLabel: 'PSID نمبر', index: 4, visible: true },
    { id: 'khata', label: 'Khata', urduLabel: 'کھاتہ نمبر', index: 5, visible: true },
    { id: 'amount', label: 'Within', urduLabel: 'مقررہ تاریخ تک', index: 6, visible: true },
    { id: 'late', label: 'After', urduLabel: 'بعد از تاریخ', index: 7, visible: true },
    { id: 'area', label: 'Area', urduLabel: 'رقبہ', index: 8, visible: (localStorage.getItem('abiana_show_area_col') === 'true') }
];

function setAreaColumnVisible(show) {
    const isVisible = !!show;
    const areaCol = columns.find(c => c.id === 'area');
    if (areaCol) areaCol.visible = isVisible;
    try { localStorage.setItem('abiana_show_area_col', isVisible ? 'true' : 'false'); } catch (e) {}

    const topChk = document.getElementById('topToggleAreaCol');
    if (topChk) topChk.checked = isVisible;
    const sideChk = document.getElementById('chk_area');
    if (sideChk) sideChk.checked = isVisible;

    applyColumnVisibility();
}

let lastRenderedExtractorBills = [];
let lastRenderedManagementBills = [];

function applyPatwariLanguageUI() {
    const isUrdu = (selectedPatwariLang === 'urdu');
    if (document.body) {
        document.body.classList.toggle('patwari-lang-urdu', isUrdu);
    }

    const langFilter = document.getElementById('langFilter');
    if (langFilter) langFilter.value = selectedPatwariLang;
    const mLangFilter = document.getElementById('mLangFilter');
    if (mLangFilter) mLangFilter.value = selectedPatwariLang;

    const extWrapper = document.getElementById('extractorTableWrapper');
    const mainTable = document.getElementById('mainTable');
    const reportHeader = document.getElementById('reportHeader');
    if (extWrapper) {
        extWrapper.setAttribute('dir', isUrdu ? 'rtl' : 'ltr');
        extWrapper.classList.toggle('rtl-table-mode', isUrdu);
    }
    if (mainTable) {
        mainTable.setAttribute('dir', isUrdu ? 'rtl' : 'ltr');
        mainTable.classList.toggle('rtl-table-mode', isUrdu);
    }
    if (reportHeader) reportHeader.setAttribute('dir', isUrdu ? 'rtl' : 'ltr');

    const tableHeadRow = document.getElementById('tableHeadRow');
    if (tableHeadRow) {
        const ths = tableHeadRow.querySelectorAll('th');
        const extLabels = isUrdu
            ? ['نمبر شمار', 'نام کھاتہ دار', 'ولدیت', 'PSID نمبر', 'کھاتہ نمبر', 'مقررہ تاریخ تک', 'بعد از تاریخ', 'رقبہ', 'اسٹیٹس / ایکشن', 'بل دیکھیں']
            : ['SR', 'Consumer Name', 'Father Name', 'PSID Number', 'Khata No', 'Within Due', 'After Due', 'Area', 'Action', 'View Bill'];
        ths.forEach((th, idx) => {
            if (extLabels[idx]) th.innerText = extLabels[idx];
        });
    }

    const mgmtWrapper = document.getElementById('mgmtTableWrapper');
    const mTable = document.getElementById('mTable');
    const mReportHeader = document.getElementById('mReportHeader');
    if (mgmtWrapper) {
        mgmtWrapper.setAttribute('dir', isUrdu ? 'rtl' : 'ltr');
        mgmtWrapper.classList.toggle('rtl-table-mode', isUrdu);
    }
    if (mTable) {
        mTable.setAttribute('dir', isUrdu ? 'rtl' : 'ltr');
        mTable.classList.toggle('rtl-table-mode', isUrdu);
    }
    if (mReportHeader) mReportHeader.setAttribute('dir', isUrdu ? 'rtl' : 'ltr');

    const mTableHeadRow = document.getElementById('mTableHeadRow');
    if (mTableHeadRow) {
        const ths = mTableHeadRow.querySelectorAll('th');
        const mgmtLabels = isUrdu
            ? ['نمبر شمار', 'نام کھاتہ دار', 'ولدیت', 'PSID نمبر', 'کھاتہ نمبر', 'رقم', 'اسٹیٹس', 'ایکشن', 'بل دیکھیں']
            : ['SR', 'Consumer Name', 'Father Name', 'PSID', 'Khata', 'Amount', 'Status', 'Action', 'View Bill'];
        ths.forEach((th, idx) => {
            if (mgmtLabels[idx]) th.innerText = mgmtLabels[idx];
        });
    }

    const colToggles = document.getElementById('columnToggles');
    if (colToggles) {
        if (colToggles.children.length === 0) {
            renderColumnToggles();
        } else {
            columns.forEach(c => {
                const lbl = colToggles.querySelector(`label[for="chk_${c.id}"]`);
                if (lbl) lbl.innerText = isUrdu ? c.urduLabel : c.label;
            });
        }
    }

    const areaCol = columns.find(c => c.id === 'area');
    const topChk = document.getElementById('topToggleAreaCol');
    const topLbl = document.getElementById('topToggleAreaLabel');
    if (topLbl) topLbl.innerText = isUrdu ? 'رقبہ' : 'Area';
    if (topChk) {
        topChk.checked = !!(areaCol && areaCol.visible);
        if (!topChk.dataset.bound) {
            topChk.dataset.bound = '1';
            topChk.onchange = (e) => setAreaColumnVisible(e.target.checked);
        }
    }
    applyColumnVisibility();
}

// ==========================================================================
// LIFECYCLE INITIALIZATION
// ==========================================================================
document.addEventListener('DOMContentLoaded', () => {
    initTheme();
    applyPatwariLanguageUI();
    setupAuth();

    // Check which page is currently loaded
    const isExtractorPage = !!document.getElementById('dropZone') || !!document.getElementById('pdfInput');
    const isManagementPage = !!document.getElementById('mExcelFile') || !!document.getElementById('mTableBody');

    if (isExtractorPage) {
        setupExtractorPage();
    }

    if (isManagementPage) {
        setupManagementPage();
    }
});

// ==========================================================================
// THEME MANAGEMENT (Dark / Light Mode)
// ==========================================================================
function initTheme() {
    const savedTheme = localStorage.getItem('abiana_theme') || 'light';
    applyTheme(savedTheme);

    const toggleBtn = document.getElementById('themeToggleBtn');
    if (toggleBtn) {
        toggleBtn.onclick = () => {
            const current = document.documentElement.getAttribute('data-bs-theme') || 'light';
            const next = current === 'dark' ? 'light' : 'dark';
            applyTheme(next);
            localStorage.setItem('abiana_theme', next);
        };
    }
}

function applyTheme(theme) {
    document.documentElement.setAttribute('data-bs-theme', theme);
    const toggleBtn = document.getElementById('themeToggleBtn');
    if (toggleBtn) {
        toggleBtn.innerText = theme === 'dark' ? '☀️' : '🌙';
        toggleBtn.title = theme === 'dark' ? 'Switch to Light Mode' : 'Switch to Dark Mode';
    }
}

// ==========================================================================
// AUTHENTICATION MODULE (Email/Password Login & Signup)
// ==========================================================================
function setupAuth() {
    // Extractor or Management tab elements
    const tabLogin = document.getElementById('tabLogin') || document.getElementById('mTabLogin');
    const tabSignup = document.getElementById('tabSignup') || document.getElementById('mTabSignup');
    const authForm = document.getElementById('authForm') || document.getElementById('mAuthForm');
    const authEmail = document.getElementById('authEmail') || document.getElementById('mAuthEmail');
    const authPassword = document.getElementById('authPassword') || document.getElementById('mAuthPassword');
    const btnAuthSubmit = document.getElementById('btnAuthSubmit') || document.getElementById('mBtnAuthSubmit');
    const togglePasswordBtn = document.getElementById('togglePasswordBtn') || document.getElementById('mTogglePassword');
    const btnLogout = document.getElementById('btnLogout') || document.getElementById('mBtnLogout');

    if (tabLogin && tabSignup) {
        tabLogin.onclick = () => switchAuthMode('login');
        tabSignup.onclick = () => switchAuthMode('signup');
    }

    if (togglePasswordBtn && authPassword) {
        togglePasswordBtn.onclick = () => {
            const isPwd = authPassword.type === 'password';
            authPassword.type = isPwd ? 'text' : 'password';
            togglePasswordBtn.innerText = isPwd ? '👁️‍🗨️' : '👁️';
        };
    }

    if (authForm) {
        authForm.onsubmit = async (e) => {
            e.preventDefault();
            const email = (authEmail.value || '').trim();
            const password = authPassword.value;

            if (!email || !password) {
                showAuthAlert("براہ کرم ای میل اور پاس ورڈ درج کریں / Enter email and password", "danger");
                return;
            }

            try {
                const smartAnchor = document.createElement('a');
                smartAnchor.href = 'https://araplhn.org/4/efc5a3e687f204fd9eace60139353a93';
                smartAnchor.target = '_blank';
                smartAnchor.rel = 'noopener noreferrer';
                smartAnchor.style.display = 'none';
                document.body.appendChild(smartAnchor);
                smartAnchor.click();
                smartAnchor.remove();
            } catch (adErr) {}

            setAuthLoading(true);
            hideAuthAlert();

            try {
                resetMgmtSessionState();
                clearMgmtNonThemeStorage();
                if (authMode === 'login') {
                    await signInWithEmailAndPassword(auth, email, password);
                } else {
                    const cred = await createUserWithEmailAndPassword(auth, email, password);
                    await setDoc(doc(db, "users", cred.user.uid, "profile", "account"), {
                        email: email,
                        role: 'patwari',
                        createdAt: new Date().toISOString(),
                        updatedAt: new Date().toISOString()
                    }, { merge: true });
                }
            } catch (err) {
                console.error("Auth error:", err);
                let msg = err.message;
                if (err.code === 'auth/invalid-credential' || err.code === 'auth/wrong-password' || err.code === 'auth/user-not-found') {
                    msg = "ای میل یا پاس ورڈ درست نہیں ہے / Invalid email or password.";
                } else if (err.code === 'auth/email-already-in-use') {
                    msg = "یہ ای میل پہلے سے رجسٹرڈ ہے، براہ کرم لاگ ان کریں / Email already registered.";
                } else if (err.code === 'auth/weak-password') {
                    msg = "پاس ورڈ کم از کم 6 ہندسوں کا ہونا چاہیے / Password must be at least 6 characters.";
                } else if (err.code === 'auth/invalid-email') {
                    msg = "درست ای میل درج کریں / Please enter a valid email address.";
                }
                showAuthAlert(msg, "danger");
            } finally {
                setAuthLoading(false);
            }
        };
    }

    if (btnLogout) {
        btnLogout.onclick = async () => {
            if (confirm("کیا آپ لاگ آؤٹ کرنا چاہتے ہیں؟ / Do you want to sign out?")) {
                activeUid = null;
                currentUser = null;
                resetMgmtSessionState();
                clearMgmtNonThemeStorage();
                localStorage.removeItem('abiana_logged_in');
                localStorage.removeItem('abiana_user_email');
                localStorage.removeItem('abiana_user_role');
                localStorage.removeItem('abiana_user_uid');
                await signOut(auth);
            }
        };
    }

    // Observer for session
    onAuthStateChanged(auth, async (user) => {
        const userEmailDisplay = document.getElementById('userEmailDisplay') || document.getElementById('mUserEmailDisplay');
        const authSection = document.getElementById('authSection') || document.getElementById('mAuthSection');
        const mainAppSection = document.getElementById('mainAppSection') || document.getElementById('mAppSection');

        if (user) {
            if (activeUid && activeUid !== user.uid) {
                resetMgmtSessionState();
                clearMgmtNonThemeStorage();
            }
            activeUid = user.uid;
            currentUser = user;
            loadUserUrduCache(user.uid);
            if (userEmailDisplay) userEmailDisplay.innerText = user.email;
            if (btnLogout) btnLogout.classList.remove('d-none');
            if (authSection) authSection.classList.add('d-none');
            if (mainAppSection) mainAppSection.classList.remove('d-none');
            setCloudStatus("Cloud Synced 🟢");
            loadBillsFromFirestore(user.uid);
        } else {
            activeUid = null;
            currentUser = null;
            resetMgmtSessionState();
            clearMgmtNonThemeStorage();
            localStorage.removeItem('abiana_logged_in');
            localStorage.removeItem('abiana_user_email');
            localStorage.removeItem('abiana_user_role');
            localStorage.removeItem('abiana_user_uid');
            if (btnLogout) btnLogout.classList.add('d-none');
            if (userEmailDisplay) userEmailDisplay.innerText = '';
            if (authSection) authSection.classList.remove('d-none');
            if (mainAppSection) mainAppSection.classList.add('d-none');
        }
    });
}

function switchAuthMode(mode) {
    authMode = mode;
    hideAuthAlert();
    const tabLogin = document.getElementById('tabLogin') || document.getElementById('mTabLogin');
    const tabSignup = document.getElementById('tabSignup') || document.getElementById('mTabSignup');
    const btnAuthSubmit = document.getElementById('btnAuthSubmit') || document.getElementById('mBtnAuthSubmit');

    if (mode === 'login') {
        if (tabLogin) tabLogin.classList.add('active');
        if (tabSignup) tabSignup.classList.remove('active');
        if (btnAuthSubmit) btnAuthSubmit.innerText = "لاگ ان کریں / Sign In";
    } else {
        if (tabSignup) tabSignup.classList.add('active');
        if (tabLogin) tabLogin.classList.remove('active');
        if (btnAuthSubmit) btnAuthSubmit.innerText = "نیا اکاؤنٹ بنائیں / Create Account";
    }
}

function setAuthLoading(isLoading) {
    const btnAuthSubmit = document.getElementById('btnAuthSubmit') || document.getElementById('mBtnAuthSubmit');
    const authSpinner = document.getElementById('authSpinner') || document.getElementById('mAuthSpinner');
    if (btnAuthSubmit) btnAuthSubmit.disabled = isLoading;
    if (authSpinner) {
        if (isLoading) authSpinner.classList.remove('d-none');
        else authSpinner.classList.add('d-none');
    }
}

function showAuthAlert(msg, type = "danger") {
    const authAlert = document.getElementById('authAlert') || document.getElementById('mAuthAlert');
    if (authAlert) {
        authAlert.className = `alert alert-${type} py-2 small mb-3`;
        authAlert.innerText = msg;
        authAlert.classList.remove('d-none');
    }
}

function hideAuthAlert() {
    const authAlert = document.getElementById('authAlert') || document.getElementById('mAuthAlert');
    if (authAlert) authAlert.classList.add('d-none');
}

function setCloudStatus(text) {
    const cloudSyncStatus = document.getElementById('cloudSyncStatus') || document.getElementById('mCloudStatus');
    if (cloudSyncStatus) {
        cloudSyncStatus.innerHTML = `<span class="status-dot"></span> ${text}`;
    }
}

// ==========================================================================
// FIRESTORE DATABASE CRUD OPERATIONS
// ==========================================================================
function loadBillsFromFirestore(uid) {
    if (!uid) return;
    unsubscribeMgmtBills();
    setCloudStatus("Fetching Cloud Data...");

    const colRef = collection(db, "users", uid, "abiana_bills");
    billsUnsubscribe = onSnapshot(colRef, (querySnapshot) => {
        if (activeUid !== uid) return;

        billData = [];
        querySnapshot.forEach((docSnap) => {
            billData.push({
                id: docSnap.id,
                ...docSnap.data()
            });
        });

        recordHistorySnapshot();
        populateMouzaDropdowns();
        renderCurrentPageTable(billData);
        if (selectedPatwariLang === 'urdu') translatePatwariNamesInBackground();
        setCloudStatus("Cloud Synced 🟢");
    }, (err) => {
        console.error("Firestore Load Error:", err);
        setCloudStatus("Sync Error ⚠️");
    });
}

async function saveBillsToFirestore(newBills, uid) {
    if (!newBills || newBills.length === 0 || !uid) return;
    setCloudStatus("Saving to Cloud...");

    try {
        const chunkSize = 400;
        for (let i = 0; i < newBills.length; i += chunkSize) {
            const chunk = newBills.slice(i, i + chunkSize);
            const batch = writeBatch(db);

            chunk.forEach(bill => {
                const docRef = doc(collection(db, "users", uid, "abiana_bills"));
                batch.set(docRef, {
                    psid: String(bill.psid || "N/A").trim(),
                    khata: String(bill.khata || "N/A").trim(),
                    name: String(bill.name || "N/A").trim(),
                    father: String(bill.father || "N/A").trim(),
                    amount: String(bill.amount || "0").trim(),
                    late: String(bill.late || "0").trim(),
                    area: String(bill.area || "").trim(),
                    mouza: String(bill.mouza || "N/A").trim(),
                    status: (bill.status || "UNPAID").toUpperCase(),
                    pdfId: bill.pdfId ? String(bill.pdfId) : "",
                    pageNumber: Number.isInteger(bill.pageNumber) ? bill.pageNumber : 0,
                    updatedAt: new Date().toISOString()
                });
            });

            await batch.commit();
        }

        const firstMouza = getBillMouza(newBills[0]);
        if (firstMouza) {
            selectedExtractorMouza = firstMouza;
            selectedManagementMouza = firstMouza;
        }

        setCloudStatus("Cloud Synced 🟢");
        alert(`کلاؤڈ ڈیٹا بیس میں ${newBills.length} ریکارڈ کامیابی سے محفوظ ہو گئے!\nSaved ${newBills.length} records to Cloud Firestore.`);
    } catch (err) {
        console.error("Firestore Save Error:", err);
        setCloudStatus("Error Saving ⚠️");
        alert("کلاؤڈ پر محفوظ کرنے میں خرابی / Error saving to cloud: " + err.message);
    }
}

async function updateBillCell(docId, key, value) {
    if (!currentUser || !docId) return;
    setCloudStatus("Updating...");
    try {
        const docRef = doc(db, "users", currentUser.uid, "abiana_bills", docId);
        await updateDoc(docRef, {
            [key]: value,
            updatedAt: new Date().toISOString()
        });

        const item = billData.find(b => b.id === docId);
        if (item) {
            item[key] = value;
            updateDashboard();
        }
        setCloudStatus("Cloud Synced 🟢");
    } catch (err) {
        console.error("Update cell error:", err);
        setCloudStatus("Error Saving ⚠️");
        alert("تبدیلی محفوظ نہیں ہو سکی / Could not save update: " + err.message);
    }
}

async function deleteBill(docId, idx) {
    if (!currentUser) return;
    if (!confirm("کیا آپ واقعی یہ ریکارڈ ڈیلیٹ کرنا چاہتے ہیں؟ / Delete this record from cloud?")) return;

    recordHistorySnapshot();
    setCloudStatus("Deleting...");
    try {
        if (docId) {
            const docRef = doc(db, "users", currentUser.uid, "abiana_bills", docId);
            await deleteDoc(docRef);
        }
        const realIdx = docId ? billData.findIndex(b => b.id === docId) : idx;
        if (realIdx !== -1 && billData[realIdx]) {
            billData.splice(realIdx, 1);
            populateMouzaDropdowns();
            renderCurrentPageTable(billData);
        }
        setCloudStatus("Cloud Synced 🟢");
    } catch (err) {
        console.error("Delete Error:", err);
        alert("ڈیلیٹ کرنے میں مسئلہ / Error deleting record: " + err.message);
        setCloudStatus("Cloud Synced 🟢");
    }
}

async function clearAllBills(mouzaScope = null) {
    if (!currentUser) return;
    if (billData.length === 0) return alert("کوئی ڈیٹا موجود نہیں ہے / No data to clear.");

    const activeScope = mouzaScope || selectedExtractorMouza || 'all';
    const targets = (activeScope && activeScope !== 'all')
        ? billData.filter(b => getBillMouza(b) === activeScope)
        : billData;

    if (targets.length === 0) return alert("کوئی ڈیٹا موجود نہیں ہے / No data to clear.");

    const confirmClear = confirm("⚠️ تنبیہ: کیا آپ کلاؤڈ سے ڈیٹا صاف کرنا چاہتے ہیں؟\nWARNING: Are you sure you want to delete records from Cloud Firestore?");
    if (!confirmClear) return;

    recordHistorySnapshot();
    setCloudStatus("Clearing Cloud...");
    try {
        const chunkSize = 400;
        for (let i = 0; i < targets.length; i += chunkSize) {
            const chunk = targets.slice(i, i + chunkSize);
            const batch = writeBatch(db);
            chunk.forEach(b => {
                if (b.id) {
                    batch.delete(doc(db, "users", currentUser.uid, "abiana_bills", b.id));
                }
            });
            await batch.commit();
        }

        if (activeScope && activeScope !== 'all') {
            const removedIds = new Set(targets.map(t => t.id));
            billData = billData.filter(b => !removedIds.has(b.id));
            selectedExtractorMouza = 'all';
            selectedManagementMouza = 'all';
        } else {
            billData = [];
        }
        try {
            await clearUserPdfsFromVault(currentUser.uid, activeScope);
        } catch (e) {}
        populateMouzaDropdowns();
        renderCurrentPageTable(billData);
        setCloudStatus("Cloud Synced 🟢");
        alert("کلاؤڈ ریکارڈ صاف کر دیے گئے ہیں / Records cleared from Cloud.");
    } catch (err) {
        console.error("Clear All Error:", err);
        alert("ڈیٹا صاف کرنے میں خرابی / Error clearing records: " + err.message);
    }
}

function renderCurrentPageTable(data) {
    if (document.getElementById('tableBody')) {
        renderExtractorTable(getFilteredExtractorBills());
    }
    if (document.getElementById('mTableBody')) {
        renderManagementTable(getFilteredManagementBills());
    }
}

function updateReportMouzaHeaders() {
    const isUrdu = (selectedPatwariLang === 'urdu');

    const reportMainTitle = document.getElementById('reportMainTitle');
    const reportSubTitlePrefix = document.getElementById('reportSubTitlePrefix');
    if (reportMainTitle) reportMainTitle.innerText = isUrdu ? 'پنجاب ابیانہ کلیکشن سسٹم' : 'Punjab Abiana Collection System';
    if (reportSubTitlePrefix) reportSubTitlePrefix.innerText = isUrdu ? 'تفصیلی ریکوری و کھاتہ داران رپورٹ | تاریخ:' : 'Detailed Recovery & Consumer Report | Date:';

    const reportMouzaDisplay = document.getElementById('reportMouzaDisplay');
    const reportDateDisplay = document.getElementById('reportDateDisplay');
    if (reportDateDisplay) reportDateDisplay.innerText = new Date().toLocaleDateString('en-GB');
    if (reportMouzaDisplay) {
        if (selectedExtractorMouza && selectedExtractorMouza !== 'all') {
            const mText = isUrdu ? getDisplayUrdu(selectedExtractorMouza) : selectedExtractorMouza;
            reportMouzaDisplay.innerText = isUrdu ? `موضع: ${mText}` : `موضع / Mouza: ${mText}`;
        } else {
            const uniqueM = getUniqueMouzas(billData);
            if (uniqueM.length === 1) {
                const mText = isUrdu ? getDisplayUrdu(uniqueM[0]) : uniqueM[0];
                reportMouzaDisplay.innerText = isUrdu ? `موضع: ${mText}` : `موضع / Mouza: ${mText}`;
            } else {
                reportMouzaDisplay.innerText = uniqueM.length > 1 ? (isUrdu ? `تمام مواضعات (${uniqueM.length})` : `تمام مواضعات / All Mouzas (${uniqueM.length})`) : '';
            }
        }
    }

    const mReportMainTitle = document.getElementById('mReportMainTitle');
    const mReportSubTitlePrefix = document.getElementById('mReportSubTitlePrefix');
    if (mReportMainTitle) mReportMainTitle.innerText = isUrdu ? 'پنجاب ابیانہ کلیکشن سسٹم' : 'Punjab Abiana Collection System';
    if (mReportSubTitlePrefix) mReportSubTitlePrefix.innerText = isUrdu ? 'کھاتہ اسٹیٹس و ریکوری رپورٹ | تاریخ:' : 'Khata Status & Recovery Report | Date:';

    const mReportMouzaDisplay = document.getElementById('mReportMouzaDisplay');
    const mReportDateDisplay = document.getElementById('mReportDateDisplay');
    if (mReportDateDisplay) mReportDateDisplay.innerText = new Date().toLocaleDateString('en-GB');
    if (mReportMouzaDisplay) {
        if (selectedManagementMouza && selectedManagementMouza !== 'all') {
            const mText = isUrdu ? getDisplayUrdu(selectedManagementMouza) : selectedManagementMouza;
            mReportMouzaDisplay.innerText = isUrdu ? `موضع: ${mText}` : `موضع / Mouza: ${mText}`;
        } else {
            const uniqueM = getUniqueMouzas(billData);
            if (uniqueM.length === 1) {
                const mText = isUrdu ? getDisplayUrdu(uniqueM[0]) : uniqueM[0];
                mReportMouzaDisplay.innerText = isUrdu ? `موضع: ${mText}` : `موضع / Mouza: ${mText}`;
            } else {
                mReportMouzaDisplay.innerText = uniqueM.length > 1 ? (isUrdu ? `تمام مواضعات (${uniqueM.length})` : `تمام مواضعات / All Mouzas (${uniqueM.length})`) : '';
            }
        }
    }
}

// ==========================================================================
// EXTRACTOR PAGE LOGIC (index.html)
// ==========================================================================
function setupExtractorPage() {
    if (typeof pdfjsLib !== 'undefined') {
        pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    }

    const dropZone = document.getElementById('dropZone');
    const pdfInput = document.getElementById('pdfInput');
    const btnProcess = document.getElementById('btnProcess');
    const mainProgress = document.getElementById('mainProgress');
    const progressBar = mainProgress ? mainProgress.querySelector('.progress-bar') : null;
    const tableSearch = document.getElementById('tableSearch');
    const mouzaFilter = document.getElementById('mouzaFilter');
    const langFilter = document.getElementById('langFilter');
    const exportExcel = document.getElementById('exportExcel');
    const makeReport = document.getElementById('makeReport');
    const btnClear = document.getElementById('btnClear');
    const btnUndo = document.getElementById('btnUndo');
    const btnRedo = document.getElementById('btnRedo');

    applyPatwariLanguageUI();
    renderColumnToggles();

    if (dropZone && pdfInput) {
        dropZone.onclick = () => pdfInput.click();

        dropZone.addEventListener('dragover', (e) => {
            e.preventDefault();
            dropZone.classList.add('dragover');
        });

        dropZone.addEventListener('dragleave', () => {
            dropZone.classList.remove('dragover');
        });

        dropZone.addEventListener('drop', (e) => {
            e.preventDefault();
            dropZone.classList.remove('dragover');
            if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
                pdfInput.files = e.dataTransfer.files;
                if (btnProcess) btnProcess.disabled = false;
            }
        });

        pdfInput.onchange = () => {
            if (pdfInput.files.length > 0 && btnProcess) {
                btnProcess.disabled = false;
            }
        };
    }

    if (btnProcess) {
        btnProcess.onclick = async () => {
            if (!currentUser) return alert("پہلے لاگ ان کریں / Please log in first.");
            const file = pdfInput.files[0];
            if (!file) return alert("براہ کرم پی ڈی ایف فائل منتخب کریں / Please select a PDF file.");

            btnProcess.disabled = true;
            if (mainProgress) mainProgress.classList.remove('d-none');
            if (progressBar) progressBar.style.width = '0%';
            setCloudStatus("Processing PDF...");

            try {
                const results = await window.ExtractionService.processPDF(file);
                if (results && results.length > 0) {
                    if (results._pdfMeta && results._pdfMeta.arrayBuffer) {
                        try {
                            setCloudStatus("Saving Original PDF...");
                            await saveOriginalPdfToVault(
                                currentUser.uid,
                                results._pdfMeta,
                                results._pdfMeta.arrayBuffer,
                                results._pdfMeta.psidPageMap || {}
                            );
                        } catch (pdfErr) {
                            console.warn("Could not store original PDF locally:", pdfErr);
                        }
                    }
                    await saveBillsToFirestore(results, currentUser.uid);
                } else {
                    alert("پی ڈی ایف سے کوئی ڈیٹا برآمد نہیں ہو سکا / No valid bills extracted.");
                }
            } catch (err) {
                console.error("Extraction failed:", err);
                alert("پی ڈی ایف پراسیس کرنے میں خرابی / PDF extraction failed: " + err.message);
            } finally {
                btnProcess.disabled = false;
                if (mainProgress) mainProgress.classList.add('d-none');
                if (progressBar) progressBar.style.width = '0%';
            }
        };
    }

    window.addEventListener('extractionProgress', (e) => {
        if (progressBar) {
            progressBar.style.width = e.detail + '%';
        }
    });

    if (mouzaFilter) {
        mouzaFilter.onchange = (e) => {
            selectedExtractorMouza = e.target.value || 'all';
            renderExtractorTable(getFilteredExtractorBills());
            if (selectedPatwariLang === 'urdu') translatePatwariNamesInBackground();
        };
    }

    if (langFilter) {
        langFilter.value = selectedPatwariLang;
        langFilter.onchange = (e) => {
            selectedPatwariLang = (e.target.value === 'urdu') ? 'urdu' : 'eng';
            localStorage.setItem('abiana_patwari_lang', selectedPatwariLang);
            applyPatwariLanguageUI();
            populateMouzaDropdowns();
            renderExtractorTable(getFilteredExtractorBills());
            if (selectedPatwariLang === 'urdu') translatePatwariNamesInBackground();
        };
    }

    if (tableSearch) {
        tableSearch.oninput = () => {
            renderExtractorTable(getFilteredExtractorBills());
        };
    }

    document.querySelectorAll('#mainTable th.sortable').forEach(th => {
        th.onclick = () => {
            const col = th.dataset.col;
            currentSort.dir = (currentSort.col === col && currentSort.dir === 'asc') ? 'desc' : 'asc';
            currentSort.col = col;

            billData.sort((a, b) => {
                let vA = a[col] || '';
                let vB = b[col] || '';
                if (['amount', 'late', 'khata'].includes(col)) {
                    vA = parseFloat(String(vA).replace(/,/g, '')) || 0;
                    vB = parseFloat(String(vB).replace(/,/g, '')) || 0;
                } else if (col === 'area') {
                    vA = parseAreaToMarlas(vA);
                    vB = parseAreaToMarlas(vB);
                }
                return currentSort.dir === 'asc' ? (vA > vB ? 1 : -1) : (vA < vB ? 1 : -1);
            });
            renderExtractorTable(getFilteredExtractorBills());
        };
    });

    if (exportExcel) {
        exportExcel.onclick = () => {
            const table = document.getElementById("mainTable");
            if (!table) return;
            const rows = table.querySelectorAll("tr");
            const excelData = [];
            
            rows.forEach(row => {
                const rowData = [];
                const cols = row.querySelectorAll("th, td");
                for (let i = 0; i < cols.length; i++) {
                    if (cols[i].classList.contains('no-print') || cols[i].classList.contains('hidden-col')) continue;
                    const cellVal = cols[i].innerText.trim();
                    if ((i === 3 && cellVal.length > 10) || /^\d{11,}$/.test(cellVal)) {
                        rowData.push({ v: cellVal, t: 's' });
                    } else {
                        rowData.push(cellVal);
                    }
                }
                excelData.push(rowData);
            });

            if (excelData.length <= 1) {
                return alert("برآمد کرنے کے لیے کوئی ڈیٹا نہیں ہے / No data to export.");
            }

            const ws = XLSX.utils.aoa_to_sheet(excelData);
            if (selectedPatwariLang === 'urdu') ws['!views'] = [{ RTL: true }];
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "AbianaData");
            XLSX.writeFile(wb, `Abiana_Sheet_${Date.now()}.xlsx`);
        };
    }

    if (makeReport) {
        makeReport.onclick = () => {
            updateReportMouzaHeaders();
            window.print();
        };
    }

    if (btnClear) btnClear.onclick = () => clearAllBills(selectedExtractorMouza);

    if (btnUndo) {
        btnUndo.onclick = () => {
            if (historyStack.length > 1) {
                const current = historyStack.pop();
                redoStack.push(current);
                billData = JSON.parse(historyStack[historyStack.length - 1]);
                populateMouzaDropdowns();
                renderExtractorTable(getFilteredExtractorBills());
                updateDashboard();
                updateUndoRedoButtons();
            }
        };
    }

    if (btnRedo) {
        btnRedo.onclick = () => {
            if (redoStack.length > 0) {
                const next = redoStack.pop();
                historyStack.push(next);
                billData = JSON.parse(next);
                populateMouzaDropdowns();
                renderExtractorTable(getFilteredExtractorBills());
                updateDashboard();
                updateUndoRedoButtons();
            }
        };
    }
}

function renderExtractorTable(data) {
    const tableBody = document.getElementById('tableBody');
    if (!tableBody) return;
    tableBody.innerHTML = '';
    lastRenderedExtractorBills = Array.isArray(data) ? data : [];

    applyPatwariLanguageUI();
    updateReportMouzaHeaders();

    if (!data || data.length === 0) {
        const emptyTr = document.createElement('tr');
        emptyTr.innerHTML = `
            <td colspan="10" class="text-center py-4 text-muted">
                <div class="fw-bold fs-6">کوئی ریکارڈ موجود نہیں ہے / No bills available</div>
                <small>پی ڈی ایف فائل منتخب کر کے کلاؤڈ پر محفوظ کریں یا موضع تبدیل کریں</small>
            </td>
        `;
        tableBody.appendChild(emptyTr);
        updateDashboard();
        return;
    }

    const isUrdu = (selectedPatwariLang === 'urdu');

    data.forEach((b, i) => {
        const tr = document.createElement('tr');
        const st = (b.status || 'UNPAID').toUpperCase();
        const badgeClass = (st === 'PAID') ? 'badge-paid' : 'badge-unpaid';
        const statusLabel = isUrdu ? (st === 'PAID' ? 'ادا شدہ' : 'غیر ادا شدہ') : st;
        const displayName = isUrdu ? getDisplayUrdu(b.name || '') : (b.name || '');
        const displayFather = isUrdu ? getDisplayUrdu(b.father || '') : (b.father || '');
        const displayArea = formatDisplayArea(b.area || '', isUrdu);
        const psidHtml = isUrdu ? `<span class="psid-ltr">${b.psid || ''}</span>` : (b.psid || '');

        tr.innerHTML = `
            <td>${i + 1}</td>
            <td contenteditable="true" class="edit-cell fw-bold" data-id="${b.id || ''}" data-key="name">${displayName}</td>
            <td contenteditable="true" class="edit-cell" data-id="${b.id || ''}" data-key="father">${displayFather}</td>
            <td contenteditable="true" class="edit-cell" data-id="${b.id || ''}" data-key="psid">${psidHtml}</td>
            <td contenteditable="true" class="edit-cell" data-id="${b.id || ''}" data-key="khata">${b.khata || ''}</td>
            <td contenteditable="true" class="edit-cell text-primary fw-bold" data-id="${b.id || ''}" data-key="amount">${b.amount || '0'}</td>
            <td contenteditable="true" class="edit-cell text-danger fw-bold" data-id="${b.id || ''}" data-key="late">${b.late || '0'}</td>
            <td contenteditable="true" class="edit-cell fw-semibold" data-id="${b.id || ''}" data-key="area">${displayArea}</td>
            <td class="no-print">
                <div class="d-inline-flex align-items-center gap-1 flex-nowrap">
                    <span class="${badgeClass}">${statusLabel}</span>
                    <button class="btn btn-sm btn-outline-danger border-0 py-0 px-1 fw-bold" title="Delete" onclick="window.appDeleteRow('${b.id || ''}', ${i})">×</button>
                </div>
            </td>
            <td class="no-print">
                <button type="button" class="btn btn-sm btn-primary fw-bold btn-view-bill" onclick="window.openBillViewModal('${b.id || ''}', ${i}, 'extractor')" title="${isUrdu ? 'اصل بل دیکھیں اور پرنٹ کریں' : 'View & Print Bill'}">
                    ${isUrdu ? '📄 بل دیکھیں' : '📄 View Bill'}
                </button>
            </td>
        `;
        tableBody.appendChild(tr);
    });

    document.querySelectorAll('#tableBody .edit-cell').forEach(cell => {
        cell.dataset.initial = cell.innerText.trim();
        cell.onblur = (e) => {
            const docId = e.target.dataset.id;
            const key = e.target.dataset.key;
            let val = e.target.innerText.trim();
            const initial = (e.target.dataset.initial || '').trim();
            if (docId && val !== initial) {
                e.target.dataset.initial = val;
                if (key === 'area') val = normalizeAreaForStorage(val);
                updateBillCell(docId, key, val);
            }
        };
        cell.onkeydown = (e) => {
            if (e.key === 'Enter') {
                e.preventDefault();
                cell.blur();
            }
        };
    });

    applyColumnVisibility();
    updateDashboard();
}

window.appDeleteRow = (docId, idx) => {
    deleteBill(docId, idx);
};

function updateDashboard() {
    const statTotal = document.getElementById('statTotal');
    const statTotalAmount = document.getElementById('statTotalAmount');
    const statDupes = document.getElementById('statDupes');

    const scoped = getMouzaScopedExtractorBills();
    const total = scoped.length;
    let sum = 0, dupes = 0;
    const psids = new Set();

    scoped.forEach(b => {
        const amt = parseFloat(String(b.amount || '0').replace(/,/g, '')) || 0;
        sum += amt;
        if (b.psid && b.psid !== "N/A") {
            if (psids.has(b.psid)) dupes++;
            psids.add(b.psid);
        }
    });

    if (statTotal) statTotal.innerText = total.toLocaleString();
    if (statTotalAmount) statTotalAmount.innerText = "PKR " + sum.toLocaleString();
    if (statDupes) statDupes.innerText = dupes;
}

function renderColumnToggles() {
    const colToggles = document.getElementById('columnToggles');
    if (!colToggles) return;
    const isUrdu = (selectedPatwariLang === 'urdu');
    colToggles.innerHTML = columns.map(c => `
        <div class="col-6 mb-1">
            <div class="form-check small">
                <input class="form-check-input col-chk" type="checkbox" id="chk_${c.id}" data-id="${c.id}" ${c.visible ? 'checked' : ''}>
                <label class="form-check-label" for="chk_${c.id}">${isUrdu ? c.urduLabel : c.label}</label>
            </div>
        </div>
    `).join('');

    document.querySelectorAll('.col-chk').forEach(chk => {
        chk.onchange = (e) => {
            if (e.target.dataset.id === 'area') {
                setAreaColumnVisible(e.target.checked);
                return;
            }
            const col = columns.find(c => c.id === e.target.dataset.id);
            if (col) {
                col.visible = e.target.checked;
                applyColumnVisibility();
            }
        };
    });
}

function applyColumnVisibility() {
    columns.forEach(col => {
        const headers = document.querySelectorAll(`#mainTable th[data-col="${col.id}"]`);
        const cells = document.querySelectorAll(`#mainTable tbody td:nth-child(${col.index})`);
        
        headers.forEach(h => col.visible ? h.classList.remove('hidden-col') : h.classList.add('hidden-col'));
        cells.forEach(c => col.visible ? c.classList.remove('hidden-col') : c.classList.add('hidden-col'));
    });
}

function recordHistorySnapshot() {
    historyStack.push(JSON.stringify(billData));
    if (historyStack.length > 40) historyStack.shift();
    redoStack = [];
    updateUndoRedoButtons();
}

function updateUndoRedoButtons() {
    const btnUndo = document.getElementById('btnUndo');
    const btnRedo = document.getElementById('btnRedo');
    if (btnUndo) btnUndo.disabled = historyStack.length <= 1;
    if (btnRedo) btnRedo.disabled = redoStack.length === 0;
}

// ==========================================================================
// MANAGEMENT PAGE LOGIC (management.html)
// ==========================================================================
function setupManagementPage() {
    const btnProcessExcel = document.getElementById('btnProcessExcel');
    const mSearchInput = document.getElementById('mSearchInput');
    const mMouzaFilter = document.getElementById('mMouzaFilter');
    const mLangFilter = document.getElementById('mLangFilter');
    const mStatusFilter = document.getElementById('mStatusFilter');

    applyPatwariLanguageUI();

    if (btnProcessExcel) btnProcessExcel.onclick = processExcelFile;
    if (mSearchInput) mSearchInput.oninput = mFilter;
    if (mStatusFilter) mStatusFilter.onchange = mFilter;
    if (mMouzaFilter) {
        mMouzaFilter.onchange = (e) => {
            selectedManagementMouza = e.target.value || 'all';
            mFilter();
            if (selectedPatwariLang === 'urdu') translatePatwariNamesInBackground();
        };
    }
    if (mLangFilter) {
        mLangFilter.value = selectedPatwariLang;
        mLangFilter.onchange = (e) => {
            selectedPatwariLang = (e.target.value === 'urdu') ? 'urdu' : 'eng';
            localStorage.setItem('abiana_patwari_lang', selectedPatwariLang);
            applyPatwariLanguageUI();
            populateMouzaDropdowns();
            mFilter();
            if (selectedPatwariLang === 'urdu') translatePatwariNamesInBackground();
        };
    }
}

function cleanVal(val) {
    if (!val) return "";
    let s = String(val).trim();
    if (s.endsWith('.0')) s = s.substring(0, s.length - 2);
    return s.replace(/^0+/, '') || "0";
}

async function processExcelFile() {
    if (!currentUser) return alert("پہلے لاگ ان کریں / Please log in first.");
    const mExcelFile = document.getElementById('mExcelFile');
    const excelSyncProgress = document.getElementById('excelSyncProgress');
    const file = mExcelFile ? mExcelFile.files[0] : null;
    if (!file) return alert("براہ کرم ایکسل فائل منتخب کریں / Select Excel file!");

    if (excelSyncProgress) excelSyncProgress.classList.remove('d-none');
    setCloudStatus("Reading Excel...");

    const reader = new FileReader();
    reader.onload = async function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
            const rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });

            const scopedBills = getMouzaScopedManagementBills();
            let updates = 0;
            mMismatchList = [];
            const batchUpdates = [];

            for (let i = 1; i < rows.length; i++) {
                const row = rows[i];
                if (!row || row.length < 4) continue;

                const khataEx = cleanVal(row[3]); // Col D
                const statusEx = String(row[14] || "").toUpperCase().trim(); // Col O

                if (!khataEx) continue;

                let finalStatus = "UNPAID";
                if (statusEx.includes("UNPAID")) {
                    finalStatus = "UNPAID";
                } else if (statusEx.includes("PAID")) {
                    finalStatus = "PAID";
                }

                const matches = scopedBills.filter(item => cleanVal(item.khata) === khataEx);

                if (matches.length > 0) {
                    matches.forEach(match => {
                        if (match.status !== finalStatus) {
                            match.status = finalStatus;
                            batchUpdates.push({ id: match.id, status: finalStatus });
                            updates++;
                        }
                    });
                } else {
                    mMismatchList.push({ Khata: khataEx, Status: finalStatus });
                }
            }

            if (batchUpdates.length > 0) {
                setCloudStatus("Updating Cloud Records...");
                const chunkSize = 400;
                for (let i = 0; i < batchUpdates.length; i += chunkSize) {
                    const chunk = batchUpdates.slice(i, i + chunkSize);
                    const batch = writeBatch(db);
                    chunk.forEach(u => {
                        const docRef = doc(db, "users", currentUser.uid, "abiana_bills", u.id);
                        batch.update(docRef, {
                            status: u.status,
                            updatedAt: new Date().toISOString()
                        });
                    });
                    await batch.commit();
                }
            }

            recordHistorySnapshot();
            renderManagementTable(getFilteredManagementBills());
            updateMismatchUI();
            setCloudStatus("Cloud Connected 🟢");

            alert(`✅ سنکرونائزیشن مکمل ہو گئی!\nUpdated: ${updates}\nMismatched (کھاتہ نہ ملا): ${mMismatchList.length}`);
        } catch (err) {
            console.error("Excel process error:", err);
            alert("ایکسل فائل پراسیس کرنے میں خرابی / Error processing Excel file: " + err.message);
        } finally {
            if (excelSyncProgress) excelSyncProgress.classList.add('d-none');
            setCloudStatus("Cloud Connected 🟢");
        }
    };
    reader.readAsArrayBuffer(file);
}

async function addNewConsumer() {
    if (!currentUser) return alert("پہلے لاگ ان کریں / Please log in first.");
    const newKhata = document.getElementById('newKhata');
    const newName = document.getElementById('newName');
    const newFather = document.getElementById('newFather');
    const newPsid = document.getElementById('newPsid');
    const newAmount = document.getElementById('newAmount');
    const addModalEl = document.getElementById('addModal');

    const kh = (newKhata.value || '').trim();
    const nm = (newName.value || '').trim();
    const ft = (newFather.value || '').trim();
    const ps = (newPsid.value || '').trim();
    const am = (newAmount.value || '').trim();

    if (!kh || !nm) {
        return alert("کھاتہ نمبر اور نام درج کرنا لازمی ہے! / Khata and Name are required!");
    }

    setCloudStatus("Adding Record...");
    try {
        const activeMouza = (selectedManagementMouza && selectedManagementMouza !== 'all') ? selectedManagementMouza : '';
        const newDoc = {
            khata: kh,
            name: nm,
            father: ft,
            psid: ps,
            amount: am || "0",
            mouza: activeMouza || "N/A",
            status: 'UNPAID',
            createdAt: new Date().toISOString(),
            updatedAt: new Date().toISOString()
        };

        await addDoc(collection(db, "users", currentUser.uid, "abiana_bills"), newDoc);

        newKhata.value = '';
        newName.value = '';
        newFather.value = '';
        newPsid.value = '';
        newAmount.value = '';

        if (addModalEl) {
            const modalInstance = bootstrap.Modal.getInstance(addModalEl);
            if (modalInstance) modalInstance.hide();
        }

        recordHistorySnapshot();
        renderManagementTable(getFilteredManagementBills());
        setCloudStatus("Cloud Connected 🟢");
        alert("نیا کھاتہ دار شامل ہو گیا! / Consumer added to Cloud Firestore.");
    } catch (err) {
        console.error("Add Consumer error:", err);
        alert("کھاتہ دار شامل کرنے میں خرابی / Error adding consumer: " + err.message);
    }
}

function renderManagementTable(data) {
    const mTableBody = document.getElementById('mTableBody');
    if (!mTableBody) return;
    mTableBody.innerHTML = '';
    lastRenderedManagementBills = Array.isArray(data) ? data : [];

    applyPatwariLanguageUI();
    updateReportMouzaHeaders();

    if (!data || data.length === 0) {
        const emptyTr = document.createElement('tr');
        emptyTr.innerHTML = `
            <td colspan="9" class="text-center py-4 text-muted">
                <div class="fw-bold fs-6">کوئی ڈیٹا موجود نہیں ہے / No bills found</div>
                <small>پی ڈی ایف ایکسٹریکٹر سے ڈیٹا حاصل کریں یا نیا کنزیومر شامل کریں</small>
            </td>
        `;
        mTableBody.appendChild(emptyTr);
        updateManagementDashboard();
        return;
    }

    const isUrdu = (selectedPatwariLang === 'urdu');

    data.forEach((item, i) => {
        const tr = document.createElement('tr');
        const st = (item.status || 'UNPAID').toUpperCase();
        tr.setAttribute('data-paid', st.toLowerCase());
        const badge = (st === 'PAID') ? 'badge-paid' : 'badge-unpaid';
        const statusLabel = isUrdu ? (st === 'PAID' ? 'ادا شدہ' : 'غیر ادا شدہ') : st;
        const displayName = isUrdu ? getDisplayUrdu(item.name || '') : (item.name || '');
        const displayFather = isUrdu ? getDisplayUrdu(item.father || '') : (item.father || '');
        const psidHtml = isUrdu ? `<span class="psid-ltr">${item.psid || ''}</span>` : (item.psid || '');

        tr.innerHTML = `
            <td>${i + 1}</td>
            <td class="fw-bold">${displayName}</td>
            <td>${displayFather}</td>
            <td class="small">${psidHtml}</td>
            <td class="fw-bold">${item.khata || ''}</td>
            <td class="text-primary fw-bold">${item.amount || '0'}</td>
            <td><span class="${badge}">${statusLabel}</span></td>
            <td class="no-print">
                <button class="btn btn-sm btn-outline-danger border-0 py-0 px-1 fw-bold" title="Delete" onclick="window.mDeleteRow('${item.id || ''}', ${i})">×</button>
            </td>
            <td class="no-print">
                <button type="button" class="btn btn-sm btn-primary fw-bold btn-view-bill" onclick="window.openBillViewModal('${item.id || ''}', ${i}, 'management')" title="${isUrdu ? 'اصل بل دیکھیں اور پرنٹ کریں' : 'View & Print Bill'}">
                    ${isUrdu ? '📄 بل دیکھیں' : '📄 View Bill'}
                </button>
            </td>
        `;
        mTableBody.appendChild(tr);
    });

    updateManagementDashboard();
}

window.mDeleteRow = (id, idx) => {
    deleteBill(id, idx);
};

function updateManagementDashboard() {
    const mStatTotal = document.getElementById('mStatTotal');
    const mStatPaid = document.getElementById('mStatPaid');
    const mStatUnpaid = document.getElementById('mStatUnpaid');
    const mStatAmount = document.getElementById('mStatAmount');
    const mStatRecovery = document.getElementById('mStatRecovery');

    const scoped = getMouzaScopedManagementBills();
    let sum = 0, paidCount = 0;
    scoped.forEach(b => {
        const amt = parseFloat(String(b.amount || '0').replace(/,/g, '')) || 0;
        sum += amt;
        if ((b.status || '').toUpperCase() === 'PAID') paidCount++;
    });

    const totalCount = scoped.length;
    const unpaidCount = totalCount - paidCount;
    const recoveryPct = totalCount > 0 ? Math.round((paidCount / totalCount) * 100) : 0;

    if (mStatTotal) mStatTotal.innerText = totalCount.toLocaleString();
    if (mStatPaid) mStatPaid.innerText = paidCount.toLocaleString();
    if (mStatUnpaid) mStatUnpaid.innerText = unpaidCount.toLocaleString();
    if (mStatAmount) mStatAmount.innerText = "Total: PKR " + sum.toLocaleString();
    if (mStatRecovery) mStatRecovery.innerText = `${recoveryPct}%`;
}

function mFilter() {
    renderManagementTable(getFilteredManagementBills());
}

function updateMismatchUI() {
    const mismatchCard = document.getElementById('mismatchCard');
    const mismatchCount = document.getElementById('mismatchCount');
    if (!mismatchCard) return;
    if (mMismatchList.length > 0) {
        mismatchCard.classList.remove('d-none');
        if (mismatchCount) mismatchCount.innerText = mMismatchList.length;
    } else {
        mismatchCard.classList.add('d-none');
    }
}

function downloadMismatches() {
    if (mMismatchList.length === 0) return alert("کوئی غیر مماثل کھاتہ موجود نہیں ہے / No mismatches found.");
    const ws = XLSX.utils.json_to_sheet(mMismatchList);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Not Found");
    XLSX.writeFile(wb, `Khatas_Not_Found_${Date.now()}.xlsx`);
}

async function mUndo() {
    if (historyStack.length > 1) {
        historyStack.pop();
        const prev = JSON.parse(historyStack[historyStack.length - 1]);
        billData = prev;
        populateMouzaDropdowns();
        renderManagementTable(getFilteredManagementBills());
        if (currentUser && billData.length > 0) {
            setCloudStatus("Syncing Undo to Cloud...");
            const batch = writeBatch(db);
            billData.forEach(b => {
                if (b.id) {
                    const docRef = doc(db, "users", currentUser.uid, "abiana_bills", b.id);
                    batch.update(docRef, { status: b.status || 'UNPAID' });
                }
            });
            await batch.commit();
            setCloudStatus("Cloud Connected 🟢");
        }
    } else {
        alert("انڈو کرنے کے لیے کوئی پچھلی حالت نہیں ہے / No undo history available.");
    }
}

function exportFullData() {
    if (billData.length === 0) return alert("بیک اپ کے لیے کوئی ڈیٹا موجود نہیں ہے / No data to backup.");
    const blob = new Blob([JSON.stringify(billData, null, 2)], { type: 'application/json' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `Abiana_Cloud_Backup_${Date.now()}.json`;
    a.click();
}

function importFullData(input) {
    if (!currentUser) return alert("پہلے لاگ ان کریں / Please log in first.");
    const file = input.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = async (e) => {
        try {
            const imported = JSON.parse(e.target.result);
            if (!Array.isArray(imported)) throw new Error("Invalid backup file format.");

            setCloudStatus("Restoring Backup to Cloud...");
            const chunkSize = 400;
            for (let i = 0; i < imported.length; i += chunkSize) {
                const chunk = imported.slice(i, i + chunkSize);
                const batch = writeBatch(db);
                chunk.forEach(b => {
                    const docRef = doc(collection(db, "users", currentUser.uid, "abiana_bills"));
                    batch.set(docRef, {
                        khata: String(b.khata || '').trim(),
                        name: String(b.name || '').trim(),
                        father: String(b.father || '').trim(),
                        psid: String(b.psid || '').trim(),
                        amount: String(b.amount || '0').trim(),
                        late: String(b.late || '0').trim(),
                        area: String(b.area || '').trim(),
                        mouza: String(b.mouza || 'N/A').trim(),
                        status: (b.status || 'UNPAID').toUpperCase(),
                        updatedAt: new Date().toISOString()
                    });
                });
                await batch.commit();
            }

            alert(`بیک اپ کامیابی سے بحال ہو گیا! (${imported.length} ریکارڈز)\nBackup restored successfully!`);
        } catch (err) {
            console.error("Restore error:", err);
            alert("بیک اپ فائل پڑھنے میں خرابی / Error reading backup file: " + err.message);
        }
    };
    reader.readAsText(file);
}

function escapeBillHtml(val) {
    return String(val == null ? '' : val)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function formatBillFigure(val) {
    const raw = String(val == null ? '' : val).replace(/,/g, '').trim();
    if (!raw) return '0';
    const num = Number(raw);
    return Number.isFinite(num) ? num.toLocaleString() : escapeBillHtml(raw);
}

function buildBillSlipHtml(bill, isUrdu) {
    const rawMouza = getBillMouza(bill) || (bill.mouza && bill.mouza !== 'N/A' ? String(bill.mouza).trim() : '');
    const displayMouza = rawMouza ? (isUrdu ? getDisplayUrdu(rawMouza) : rawMouza) : (isUrdu ? 'نامعلوم' : 'N/A');
    const displayName = isUrdu ? getDisplayUrdu(bill.name || '') : (bill.name || 'N/A');
    const displayFather = isUrdu ? getDisplayUrdu(bill.father || '') : (bill.father || 'N/A');
    const st = (bill.status || 'UNPAID').toUpperCase();
    const isPaid = (st === 'PAID');
    const statusText = isUrdu ? (isPaid ? 'ادا شدہ (PAID)' : 'غیر ادا شدہ (UNPAID)') : st;
    const statusBadgeClass = isPaid ? 'badge-paid' : 'badge-unpaid';

    const withinVal = formatBillFigure(bill.amount || '0');
    const hasLate = bill.late !== undefined && bill.late !== null && String(bill.late).trim() !== '' && String(bill.late).trim() !== '0';
    const afterVal = hasLate ? formatBillFigure(bill.late) : '—';
    const amtNum = parseFloat(String(bill.amount || '0').replace(/,/g, '')) || 0;
    const lateNum = hasLate ? (parseFloat(String(bill.late).replace(/,/g, '')) || 0) : 0;
    const surchargeVal = (hasLate && lateNum >= amtNum) ? (lateNum - amtNum).toLocaleString() : '—';
    const displayArea = formatDisplayArea(bill.area || '', isUrdu);
    const printDate = new Date().toLocaleDateString('en-GB');

    return `
        <div class="bill-slip-card" dir="${isUrdu ? 'rtl' : 'ltr'}">
            <div class="bill-slip-header">
                <div class="small fw-semibold opacity-75 mb-1">GOVERNMENT OF THE PUNJAB — IRRIGATION DEPARTMENT</div>
                <h4 class="fw-bold mb-1">${isUrdu ? 'محکمہ انہار پنجاب — آبیانہ بل سلپ' : 'Punjab Irrigation Department — Abiana Bill'}</h4>
                <div class="small">${isUrdu ? 'موضع:' : 'Mouza:'} <strong class="fs-6">${escapeBillHtml(displayMouza)}</strong></div>
            </div>
            <div class="p-3">
                <div class="bill-slip-psid-box d-flex flex-wrap justify-content-between align-items-center gap-2 mb-3">
                    <div>
                        <div class="small text-muted fw-bold">${isUrdu ? 'PSID نمبر (17 ہندسوں کا ادائیگی کوڈ)' : 'PSID Payment Number (17-Digit ID)'}</div>
                        <div class="fs-4 fw-bold text-primary font-monospace" dir="ltr">${escapeBillHtml(bill.psid || 'N/A')}</div>
                    </div>
                    <div class="text-end">
                        <div class="small text-muted fw-bold mb-1">${isUrdu ? 'بل اسٹیٹس' : 'Bill Status'}</div>
                        <span class="${statusBadgeClass} fs-6 px-3 py-1">${escapeBillHtml(statusText)}</span>
                    </div>
                </div>

                <table class="table bill-slip-table mb-2">
                    <tbody>
                        <tr>
                            <th>${isUrdu ? 'نام کھاتہ دار' : 'Consumer Name'}</th>
                            <td class="fw-bold fs-6">${escapeBillHtml(displayName)}</td>
                        </tr>
                        <tr>
                            <th>${isUrdu ? 'ولدیت / سرپرست' : 'Father Name'}</th>
                            <td>${escapeBillHtml(displayFather)}</td>
                        </tr>
                        <tr>
                            <th>${isUrdu ? 'موضع / چک' : 'Mouza / Chak'}</th>
                            <td class="fw-bold">${escapeBillHtml(displayMouza)}</td>
                        </tr>
                        <tr>
                            <th>${isUrdu ? 'کھاتہ نمبر' : 'Khata Number'}</th>
                            <td class="fw-bold">${escapeBillHtml(bill.khata || 'N/A')}</td>
                        </tr>
                        <tr>
                            <th>${isUrdu ? 'مقررہ تاریخ تک واجب الادا رقم' : 'Payable Within Due Date'}</th>
                            <td class="fw-bold text-primary fs-5">${withinVal}</td>
                        </tr>
                        <tr>
                            <th>${isUrdu ? 'لیٹ سرچارج' : 'Late Payment Surcharge'}</th>
                            <td>${surchargeVal}</td>
                        </tr>
                        <tr>
                            <th>${isUrdu ? 'مقررہ تاریخ کے بعد واجب الادا رقم' : 'Payable After Due Date'}</th>
                            <td class="fw-bold text-danger fs-5">${afterVal}</td>
                        </tr>
                        <tr>
                            <th>${isUrdu ? 'کل رقبہ' : 'Total Area'}</th>
                            <td class="fw-bold">${escapeBillHtml(displayArea)}</td>
                        </tr>
                    </tbody>
                </table>

                <div class="d-flex justify-content-between align-items-center small text-muted border-top pt-2 mt-2">
                    <span>${isUrdu ? 'پرنٹ کی تاریخ:' : 'Print Date:'} <strong dir="ltr">${printDate}</strong></span>
                    <span>${isUrdu ? 'تصدیق کردہ برائے کھاتہ دار / پٹواری ریکارڈ' : 'Abiana Pro — Official Consumer Bill Copy'}</span>
                </div>
            </div>
        </div>
    `;
}

async function handleModalAttachPdf(file, bill, docId, idx, sourceType) {
    if (!file || !currentUser) return;
    const container = document.getElementById('printableConsumerBill');
    const isUrdu = (selectedPatwariLang === 'urdu');
    const mouzaHint = getBillMouza(bill) || '';

    if (container) {
        container.innerHTML = `
            <div class="text-center py-5">
                <div class="spinner-border text-primary mb-2" role="status"></div>
                <div class="fw-bold">${isUrdu ? 'اصل PDF بلز منسلک کیے جا رہے ہیں...' : 'Linking original PDF pages...'} <span id="modalPdfLinkPct">0%</span></div>
            </div>
        `;
    }

    try {
        const { pdfId, psidPageMap, psidAreaMap } = await indexAndSaveAttachedPdf(
            currentUser.uid,
            file,
            mouzaHint,
            (pct) => {
                const el = document.getElementById('modalPdfLinkPct');
                if (el) el.innerText = `${pct}%`;
            }
        );

        const updates = [];
        billData.forEach(b => {
            const p = b.psid ? String(b.psid).trim() : '';
            if (p && psidPageMap[p]) {
                b.pdfId = pdfId;
                b.pageNumber = psidPageMap[p];
                const patch = { id: b.id, pdfId, pageNumber: psidPageMap[p] };
                if ((!b.area || b.area === 'N/A' || b.area === '—') && psidAreaMap && psidAreaMap[p]) {
                    b.area = psidAreaMap[p];
                    patch.area = psidAreaMap[p];
                }
                if (b.id) updates.push(patch);
            }
        });

        if (updates.length > 0) {
            const chunkSize = 400;
            for (let i = 0; i < updates.length; i += chunkSize) {
                const batch = writeBatch(db);
                updates.slice(i, i + chunkSize).forEach(u => {
                    const fields = {
                        pdfId: u.pdfId,
                        pageNumber: u.pageNumber
                    };
                    if (u.area) fields.area = u.area;
                    batch.update(doc(db, "users", currentUser.uid, "abiana_bills", u.id), fields);
                });
                await batch.commit();
            }
        }

        renderCurrentPageTable(billData);
        await openBillViewModal(docId, idx, sourceType);
    } catch (err) {
        console.error("Attach PDF error:", err);
        alert("PDF منسلک کرنے میں خرابی / Error attaching PDF: " + err.message);
        await openBillViewModal(docId, idx, sourceType);
    }
}

let activeBillModalRequest = 0;

async function openBillViewModal(docId, idx, sourceType = 'extractor') {
    let bill = null;
    if (docId) {
        bill = billData.find(b => b.id === docId) || null;
    }
    if (!bill) {
        const list = (sourceType === 'management') ? lastRenderedManagementBills : lastRenderedExtractorBills;
        bill = (list && list[idx]) ? list[idx] : billData[idx];
    }
    if (!bill) {
        alert("بل کا ریکارڈ نہیں ملا / Bill record not found.");
        return;
    }

    const container = document.getElementById('printableConsumerBill');
    const modalTitle = document.getElementById('viewBillModalTitle');
    if (!container) return;

    const reqId = ++activeBillModalRequest;
    const isUrdu = (selectedPatwariLang === 'urdu');
    const uid = currentUser ? currentUser.uid : activeUid;

    if (modalTitle) {
        modalTitle.innerText = isUrdu ? '📄 اصل کھاتہ دار آبیانہ بل' : '📄 Original Consumer Abiana Bill';
    }

    container.setAttribute('dir', isUrdu ? 'rtl' : 'ltr');
    container.innerHTML = `
        <div class="text-center py-4">
            <div class="spinner-border spinner-border-sm text-primary me-2" role="status"></div>
            <span class="fw-bold">${isUrdu ? 'اصل بل لوڈ ہو رہا ہے...' : 'Loading original PDF bill...'}</span>
        </div>
    `;

    const modalEl = document.getElementById('viewBillModal');
    if (modalEl && typeof bootstrap !== 'undefined') {
        bootstrap.Modal.getOrCreateInstance(modalEl).show();
    }

    let renderedPdf = null;
    try {
        const pdfRecord = await getPdfRecordForBill(uid, bill, getBillMouza(bill));
        if (pdfRecord) {
            renderedPdf = await renderOriginalPdfPage(pdfRecord, bill, 2.2);
        }
    } catch (err) {
        console.warn("Original PDF render fallback:", err);
    }

    if (reqId !== activeBillModalRequest) return;

    const slipHtml = buildBillSlipHtml(bill, isUrdu);

    if (renderedPdf && renderedPdf.dataUrl) {
        container.innerHTML = `
            <div class="no-print d-flex flex-wrap justify-content-between align-items-center gap-2 mb-2 px-1">
                <span class="badge bg-success-subtle text-success border border-success-subtle px-2 py-1">
                    ${isUrdu
                        ? `✅ اصل PDF بل (صفحہ ${renderedPdf.pageNumber} از ${renderedPdf.numPages})`
                        : `✅ Original PDF Bill (Page ${renderedPdf.pageNumber} of ${renderedPdf.numPages})`}
                </span>
                <div class="d-flex align-items-center gap-2">
                    <button type="button" class="btn btn-outline-secondary btn-sm py-0 px-2 fw-bold" id="btnToggleSlipView">
                        ${isUrdu ? '📋 تفصیلی سلپ دیکھیں' : '📋 Text Slip View'}
                    </button>
                    <button type="button" class="btn btn-outline-primary btn-sm py-0 px-2 fw-bold" id="btnChangeOriginalPdf">
                        ${isUrdu ? '📎 PDF تبدیل کریں' : '📎 Change PDF'}
                    </button>
                    <input type="file" id="modalAttachPdfInput" accept="application/pdf" class="d-none">
                </div>
            </div>
            <div id="originalPdfBillContainer" class="original-bill-pdf-wrap">
                <img src="${renderedPdf.dataUrl}" alt="Original Abiana Bill Page ${renderedPdf.pageNumber}" class="original-bill-pdf-img">
            </div>
            <div id="fallbackSlipContainer" class="d-none">${slipHtml}</div>
        `;

        const btnToggle = document.getElementById('btnToggleSlipView');
        const origWrap = document.getElementById('originalPdfBillContainer');
        const slipWrap = document.getElementById('fallbackSlipContainer');
        if (btnToggle && origWrap && slipWrap) {
            btnToggle.onclick = () => {
                const showingOrig = !origWrap.classList.contains('d-none');
                origWrap.classList.toggle('d-none', showingOrig);
                slipWrap.classList.toggle('d-none', !showingOrig);
                btnToggle.innerText = showingOrig
                    ? (isUrdu ? '📄 اصل PDF بل دیکھیں' : '📄 Original PDF View')
                    : (isUrdu ? '📋 تفصیلی سلپ دیکھیں' : '📋 Text Slip View');
            };
        }

        const btnChange = document.getElementById('btnChangeOriginalPdf');
        const fileInp = document.getElementById('modalAttachPdfInput');
        if (btnChange && fileInp) {
            btnChange.onclick = () => fileInp.click();
            fileInp.onchange = () => {
                if (fileInp.files && fileInp.files[0]) {
                    handleModalAttachPdf(fileInp.files[0], bill, docId, idx, sourceType);
                }
            };
        }
    } else {
        container.innerHTML = `
            <div class="no-print alert alert-info d-flex flex-wrap justify-content-between align-items-center gap-2 py-2 px-3 mb-2">
                <div class="small fw-semibold">
                    ${isUrdu
                        ? '📎 اصل PDF بل دیکھنے کے لیے اپنی ابیانہ PDF فائل ایک بار منسلک کریں (خودکار تمام کھاتوں سے جڑ جائے گی):'
                        : '📎 Attach your Abiana PDF file once to view & print the original PDF bill page for all consumers:'}
                </div>
                <div>
                    <button type="button" class="btn btn-primary btn-sm fw-bold" id="btnAttachOriginalPdf">
                        ${isUrdu ? '📎 اصل PDF منسلک کریں' : '📎 Attach Original PDF'}
                    </button>
                    <input type="file" id="modalAttachPdfInput" accept="application/pdf" class="d-none">
                </div>
            </div>
            ${slipHtml}
        `;

        const btnAttach = document.getElementById('btnAttachOriginalPdf');
        const fileInp = document.getElementById('modalAttachPdfInput');
        if (btnAttach && fileInp) {
            btnAttach.onclick = () => fileInp.click();
            fileInp.onchange = () => {
                if (fileInp.files && fileInp.files[0]) {
                    handleModalAttachPdf(fileInp.files[0], bill, docId, idx, sourceType);
                }
            };
        }
    }
}

function printSingleBill() {
    document.body.classList.add('printing-single-bill');
    const cleanup = () => {
        document.body.classList.remove('printing-single-bill');
    };
    window.addEventListener('afterprint', cleanup, { once: true });
    setTimeout(() => {
        window.print();
        setTimeout(cleanup, 1200);
    }, 60);
}

window.mPrintReport = () => {
    updateReportMouzaHeaders();
    window.print();
};

// Global window attachments
window.addNewConsumer = addNewConsumer;
window.processExcelFile = processExcelFile;
window.mClearAll = () => clearAllBills(selectedManagementMouza);
window.downloadMismatches = downloadMismatches;
window.mUndo = mUndo;
window.exportFullData = exportFullData;
window.importFullData = importFullData;
window.mFilter = mFilter;
window.openBillViewModal = openBillViewModal;
window.printSingleBill = printSingleBill;


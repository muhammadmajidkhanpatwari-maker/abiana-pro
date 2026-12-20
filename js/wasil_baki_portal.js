/**
 * ABIANA PRO - Wasil Baki Nawees Dedicated Portal Controller
 * Pure Static Vanilla JS + Firebase SDK Modular CDN
 * 
 * Upgraded Features:
 * 1. Multi-Excel Cumulative Merge (Uploading new circles adds to existing data without wiping previous circles)
 * 2. Auto Urdu Name Transliterator (Converts English village & circle names into Urdu Nastaliq)
 * 3. Central Mouza Dropdown (No typing needed; automatically sets Patwar Circle Name)
 * 4. Automatic Hiding of Assigned Mouzas (Assigned central & sub-mouzas disappear from future circle selections)
 * 5. Instant Sub-Mouzas Search Filter
 * 6. Live Created Patwar Circles Display Box (Large circle title + small sub-mouzas list)
 * 7. Zero Demo Data (Clean slate for user's actual Punjab Irrigation Excel sheets)
 * 8. Patwari Assignment with No Duplicates & Full Edit/Delete
 * 9. Automated 1-Page Official Recovery Report with Remission Toggle & Excel Export
 */

import { initializeApp } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js";
import { 
    getAuth, 
    signInWithEmailAndPassword, 
    createUserWithEmailAndPassword, 
    sendPasswordResetEmail,
    onAuthStateChanged, 
    signOut 
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js";
import { 
    getFirestore, 
    collection, 
    doc, 
    setDoc, 
    getDoc,
    getDocs, 
    deleteDoc,
    writeBatch,
    onSnapshot
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";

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

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);

// State - Clean Slate (Strictly Per-User Scoped)
let currentUser = null;
let activeUid = null;
let firestoreUnsubscribes = [];
let masterMouzas = [];
let patwarCircles = [];
let patwarMappings = [];
let authMode = 'login';
let currentEditingMappingId = null;
let currentEditingMasterIndex = -1;
let mouzaDirLang = localStorage.getItem('abiana_mouza_dir_lang') || 'eng';
let urduOverrides = {};
let reportRemissions = {};
let deletedCircleIds = [];
let deletedMappingIds = [];
let cloudStateSyncTimer = null;
let manualAddUrduTouched = false;
let pendingAssignCircles = [];
let editModalPatwariName = '';
let editModalOriginalPatwariName = '';
let editPendingTransfer = null;
let aitTaxpayers = [];
let aitListViewMode = 'circle';
let aitListPage = 1;
const AIT_LIST_PAGE_SIZE = 100;
let lastLoadedAitMetaUpdatedAt = '';
let aitKnownCloudPackCount = 0;
let currentAitReportRowDetails = [];
let activeAitReportRowIdx = -1;
let activeAitReportMouzaFilter = 'all';
let dailyRecoveryLedger = {};
let lastGeneratedReportData = null;
let lastGeneratedStatementData = null;
let aitGovSyncSnapshot = null;
let aitLastGovChallans = [];
let aitMissingFromDbList = [];
let aitExtraChallansForExistingDbList = [];
let pendingMissingGovSourceItem = null;
let aitExcludedCircles = [];
let currentMissingAitChallansList = [];
let aitDupesPanelExpanded = true;
let isAitAutoCleanRunning = false;
let abianaChallanDates = {};
const AIT_DEDUP_MIGRATION_VERSION = 'v3_20261215_digits';
let wbGovDiffEntries = [];
let selectedPatwariReportKeys = new Set();
let lastGeneratedPatwariReports = [];
let patwariWiseAitMouzaDetails = [];

function normalizeAitExcludedCirclesArray(arr) {
    if (!Array.isArray(arr)) return [];
    const seen = new Set();
    const out = [];
    arr.forEach(c => {
        const nk = normalizeEngKey(c);
        if (nk && !seen.has(nk)) {
            seen.add(nk);
            out.push(nk);
        }
    });
    return out;
}

function isAitCircleExcluded(circleName) {
    if (!isAitMode() || !Array.isArray(aitExcludedCircles) || aitExcludedCircles.length === 0) return false;
    const nk = normalizeEngKey(circleName);
    return Boolean(nk && aitExcludedCircles.includes(nk));
}

function getAitReportCircles() {
    const all = getUniqueCircles();
    if (!isAitMode() || !Array.isArray(aitExcludedCircles) || aitExcludedCircles.length === 0) return all;
    return all.filter(c => !aitExcludedCircles.includes(normalizeEngKey(c)));
}

function updateAitExcludedCirclesUi() {
    const li = document.getElementById('liRestoreExcludedAitCircles');
    const badge = document.getElementById('aitExcludedCirclesCountBadge');
    const cnt = isAitMode() && Array.isArray(aitExcludedCircles) ? aitExcludedCircles.length : 0;
    if (li) li.classList.toggle('d-none', cnt === 0);
    if (badge) badge.innerText = cnt.toLocaleString();
}

function resolveInitialWbMode() {
    try {
        const params = new URLSearchParams(window.location.search);
        const paramMode = (params.get('mode') || '').toLowerCase().trim();
        if (paramMode === 'ait' || paramMode === 'abiana') {
            localStorage.setItem('abiana_wb_mode', paramMode);
            return paramMode;
        }
    } catch (e) {}
    return localStorage.getItem('abiana_wb_mode') === 'ait' ? 'ait' : 'abiana';
}

let activeWbMode = resolveInitialWbMode();

function isAitMode(mode = activeWbMode) {
    return mode === 'ait';
}

function getUserStorageKey(uid, suffix, mode = activeWbMode) {
    if (!uid) return null;
    const modePrefix = isAitMode(mode) ? 'ait_' : '';
    return `abiana_u_${uid}_${modePrefix}${suffix}`;
}

function getMasterDocId(m, mode = activeWbMode) {
    const baseId = `${m.revenueCircle}_${m.village}_${m.year || '2025'}_${m.season || 'Kharif'}`.replace(/[\/\s]/g, '_');
    return isAitMode(mode) ? `ait__${baseId}` : baseId;
}

function getStateDocIdForMode(mode = activeWbMode) {
    return isAitMode(mode) ? 'ait_main' : 'main';
}

function isDocForMode(docId, data, mode = activeWbMode) {
    const idStr = String(docId || '');
    const docIsAit = idStr.startsWith('ait__') || idStr.startsWith('ait_') || (data && data.recoveryMode === 'ait');
    return isAitMode(mode) ? docIsAit : !docIsAit;
}

function saveUserCache(uid, suffix, value, mode = activeWbMode) {
    const key = getUserStorageKey(uid, suffix, mode);
    if (!key) return;
    try {
        localStorage.setItem(key, JSON.stringify(value));
    } catch (e) {}
}

function removeUserCache(uid, suffix, mode = activeWbMode) {
    const key = getUserStorageKey(uid, suffix, mode);
    if (!key) return;
    try {
        localStorage.removeItem(key);
    } catch (e) {}
}

const LEGACY_UNSCOPED_DATA_KEYS = [
    'abiana_master_mouzas',
    'abiana_patwar_circles',
    'abiana_patwar_mappings',
    'abiana_urdu_overrides',
    'abiana_report_remissions',
    'abiana_deleted_circles',
    'abiana_deleted_mappings',
    'abiana_master_data'
];

function purgeLegacyUnscopedStorage() {
    LEGACY_UNSCOPED_DATA_KEYS.forEach(k => {
        try { localStorage.removeItem(k); } catch (e) {}
    });
    try { sessionStorage.removeItem('abiana_cached_bills'); } catch (e) {}
}

function clearAllUserDataStorage() {
    purgeLegacyUnscopedStorage();
    try {
        const lsKeys = [];
        for (let i = 0; i < localStorage.length; i++) {
            const k = localStorage.key(i);
            if (k && k.startsWith('abiana_u_')) lsKeys.push(k);
        }
        lsKeys.forEach(k => localStorage.removeItem(k));
    } catch (e) {}
    try {
        const ssKeys = [];
        for (let i = 0; i < sessionStorage.length; i++) {
            const k = sessionStorage.key(i);
            if (k && k.startsWith('abiana_')) ssKeys.push(k);
        }
        ssKeys.forEach(k => sessionStorage.removeItem(k));
    } catch (e) {}
}

function unsubscribeAllWbListeners() {
    if (cloudStateSyncTimer) {
        clearTimeout(cloudStateSyncTimer);
        cloudStateSyncTimer = null;
    }
    firestoreUnsubscribes.forEach(unsub => {
        try {
            if (typeof unsub === 'function') unsub();
        } catch (e) {}
    });
    firestoreUnsubscribes = [];
}

// ==========================================================================
// URDU TRANSLATION & TRANSLITERATION ENGINE
// ==========================================================================
const URDU_NAME_MAP = {
    // Districts & Tehsils & Circles
    "kotadu": "کوٹ ادو",
    "kot adu": "کوٹ ادو",
    "kot addu": "کوٹ ادو",
    "kot addu i": "کوٹ ادو 1",
    "kot addu 1": "کوٹ ادو 1",
    "kot adu i": "کوٹ ادو 1",
    "kot adu 1": "کوٹ ادو 1",
    "kot addu ii": "کوٹ ادو 2",
    "kot addu 2": "کوٹ ادو 2",
    "kot adu ii": "کوٹ ادو 2",
    "kot adu 2": "کوٹ ادو 2",
    "muzaffargarh": "مظفر گڑھ",
    "gujrat": "گجرات",
    "gurmani": "گرمانی",
    "sinawan": "سنانواں",
    "sanaawan": "سنانواں",
    "sananwan": "سنانواں",
    "daira deen panah": "دائرہ دین پناہ",
    "daera deen panah": "دائرہ دین پناہ",
    "dera deen panah": "دائرہ دین پناہ",
    "ddp": "دائرہ دین پناہ",
    "d g khan": "ڈیرہ غازی خان",
    "dera ghazi khan": "ڈیرہ غازی خان",
    "wbnkotaddu": "واصل باقی کوٹ ادو",
    "kharif": "خریف",
    "rabi": "ربیع",

    // Common Villages from Punjab Irrigation recovery sheets
    "jangla": "جنگلہ",
    "patti chakar khan": "پٹی چاکر خان",
    "tibbi nizam": "ٹبی نظام",
    "khar sharki": "کھار شرقی",
    "khar sharqi": "کھار شرقی",
    "khar gharbi": "کھار غربی",
    "khokhar": "کھوکھر",
    "ran": "ران",
    "bait uttara": "بیت اترا",
    "bakhar noon": "بکھر نون",
    "panwar janobi": "پنوار جنوبی",
    "panwar shumali": "پنوار شمالی",
    "rao bela gharbi": "راؤ بیلا غربی",
    "rao bela sharqi": "راؤ بیلا شرقی",
    "rao bela sharoi": "راؤ بیلا شرقی",
    "chukamir": "چک امیر",
    "chuk amir": "چک امیر",
    "downa": "ڈونا",
    "dona": "ڈونا",
    "mouza dona": "موضع ڈونا",
    "mouza donna": "موضع ڈونا",
    "bait malana": "بیت ملانہ",
    "verar abreend": "ورار ابریند",
    "alu rid": "عالو رڈ",
    "haji shah": "حاجی شاہ",
    "kahawar": "کہاوڑ",
    "verar sipra": "ورار سپرا",
    "bait ranujha": "بیت رانجھا",
    "bait sohni": "بیت سوہنی",
    "hans": "ہنس",
    "dibbi shah": "ڈبی شاہ",
    "budh": "بدھ",
    "chan wala": "چن والا",
    "chan wala (muzaffargarh)": "چن والا",
    "bhatti": "بھٹی",
    "bait khuwas wala": "بیت خواص والا",
    "sultan pur": "سلطان پور",
    "ali pur": "علی پور",
    "jatoi": "جتوئی",
    "mehmood kot": "محمود کوٹ",
    "sinawan": "سنانواں",
    "sanawan": "سنانواں",
    "rang pur": "رنگ پور",
    "shehr sultan": "شہر سلطان",
    "basira": "بصیرا",
    "roheelanwali": "روہیلانوالی",
    "khangarh": "خانگڑھ"
};

function transliterateWord(word) {
    if (!word) return "";
    let s = word.toLowerCase()
        .replace(/kh/g, "کھ")
        .replace(/gh/g, "غ")
        .replace(/sh/g, "ش")
        .replace(/ch/g, "چ")
        .replace(/th/g, "تھ")
        .replace(/bh/g, "بھ")
        .replace(/ph/g, "پھ")
        .replace(/dh/g, "دھ")
        .replace(/jh/g, "جھ")
        .replace(/rh/g, "ڑھ")
        .replace(/b/g, "ب")
        .replace(/p/g, "پ")
        .replace(/t/g, "ٹ")
        .replace(/j/g, "ج")
        .replace(/d/g, "ڈ")
        .replace(/r/g, "ر")
        .replace(/z/g, "ز")
        .replace(/s/g, "س")
        .replace(/k/g, "ک")
        .replace(/g/g, "گ")
        .replace(/l/g, "ل")
        .replace(/m/g, "م")
        .replace(/n/g, "ن")
        .replace(/w/g, "و")
        .replace(/v/g, "و")
        .replace(/h/g, "ہ")
        .replace(/y/g, "ی")
        .replace(/a/g, "ا")
        .replace(/i/g, "ی")
        .replace(/u/g, "و")
        .replace(/o/g, "و")
        .replace(/e/g, "ے");
    return s;
}

export function toUrduName(engStr, customUrdu = '') {
    if (customUrdu && String(customUrdu).trim()) {
        return String(customUrdu).trim();
    }
    if (!engStr) return "";
    const clean = String(engStr).trim();
    const lower = clean.toLowerCase();
    if (urduOverrides[lower]) {
        return urduOverrides[lower];
    }
    if (URDU_NAME_MAP[lower]) {
        return URDU_NAME_MAP[lower];
    }
    const parts = lower.split(/\s+/);
    const translatedParts = parts.map(p => urduOverrides[p] || URDU_NAME_MAP[p] || transliterateWord(p));
    return translatedParts.join(' ');
}

function getMouzaUrduName(m) {
    if (!m) return "";
    if (m.urduName && String(m.urduName).trim()) {
        return String(m.urduName).trim();
    }
    return toUrduName(m.village || "");
}

function syncUrduOverridesFromMouzas(uid = activeUid) {
    let changed = false;
    masterMouzas.forEach(m => {
        if (!m) return;
        if (m.village && m.urduName && String(m.urduName).trim()) {
            const k = String(m.village).trim().toLowerCase();
            const val = String(m.urduName).trim();
            if (urduOverrides[k] !== val) {
                urduOverrides[k] = val;
                changed = true;
            }
        }
        [
            [m.district, m.districtUrdu],
            [m.tehsil, m.tehsilUrdu],
            [m.revenueCircle, m.revenueCircleUrdu]
        ].forEach(([eng, urd]) => {
            if (eng && urd && String(urd).trim()) {
                const k = String(eng).trim().toLowerCase();
                const val = String(urd).trim();
                if (!urduOverrides[k]) {
                    urduOverrides[k] = val;
                    changed = true;
                }
            }
        });
    });
    if (changed && uid) {
        saveUserCache(uid, 'urdu_overrides', urduOverrides);
    }
}

// ==========================================================================
// LIFECYCLE INITIALIZATION
// ==========================================================================
document.addEventListener('DOMContentLoaded', () => {
    initTheme();
    purgeLegacyUnscopedStorage();
    applyWbPortalModeUI(activeWbMode);
    const isLoggedIn = localStorage.getItem('abiana_logged_in') === 'true';
    const cachedUid = localStorage.getItem('abiana_user_uid');
    if (isLoggedIn && cachedUid) {
        activeUid = cachedUid;
        loadCachedDataForUid(cachedUid);
    } else {
        resetPortalStateAndDOM();
    }
    applyMouzaDirLangButtons();
    setupAuth();
    setupWbEventListeners();
    setupWbSupportDonateSection();
    refreshAllUI();
});

function applyWbPortalModeUI(mode = activeWbMode) {
    const isAit = isAitMode(mode);

    document.title = isAit
        ? 'واصل باقی نویس پورٹل - اے آئی ٹی ریکوری سسٹم | AIT Recovery'
        : 'واصل باقی نویس پورٹل - ای آبیانہ ریکوری سسٹم | e-Abiana Pro';

    const brandBadge = document.getElementById('wbBrandModeBadge');
    if (brandBadge) {
        brandBadge.innerText = isAit ? 'AIT Recovery System' : 'e-Abiana System';
    }

    const activeBadge = document.getElementById('wbActiveModeBadge');
    if (activeBadge) {
        activeBadge.className = isAit
            ? 'badge bg-success px-3 py-2 fw-bold'
            : 'badge bg-primary px-3 py-2 fw-bold';
        activeBadge.innerText = isAit
            ? '🏛️ فعال سسٹم: AIT Recovery'
            : '💧 فعال سسٹم: e-Abiana';
    }

    const switcherBar = document.getElementById('wbModeSwitcherBar');
    if (switcherBar) {
        switcherBar.classList.toggle('border-success', isAit);
        switcherBar.classList.toggle('border-primary', !isAit);
    }

    const btnAbiana = document.getElementById('btnModeAbiana');
    const btnAit = document.getElementById('btnModeAit');
    if (btnAbiana && btnAit) {
        btnAbiana.className = isAit ? 'btn btn-outline-primary fw-bold px-3' : 'btn btn-primary fw-bold px-3';
        btnAit.className = isAit ? 'btn btn-success fw-bold px-3' : 'btn btn-outline-success fw-bold px-3';
    }

    const navAbiana = document.getElementById('navModeAbiana');
    const navAit = document.getElementById('navModeAit');
    if (navAbiana && navAit) {
        navAbiana.className = isAit ? 'btn btn-outline-light fw-bold px-2' : 'btn btn-light text-primary fw-bold px-2';
        navAit.className = isAit ? 'btn btn-light text-success fw-bold px-2' : 'btn btn-outline-light fw-bold px-2';
    }

    const authSub = document.getElementById('wbAuthSubtitle');
    if (authSub) {
        authSub.innerText = isAit
            ? 'محکمہ ریونیو - پنجاب اے آئی ٹی ریکوری و مینجمنٹ سسٹم (AIT Recovery)'
            : 'محکمہ انہار و آبپاشی - پنجاب ای-آبیانہ ریونیو و ریکوری سسٹم';
    }

    const masterTitle = document.getElementById('wbMasterTitle');
    if (masterTitle) {
        masterTitle.innerText = isAit
            ? '📥 AIT Recovery ماسٹر ایکسل اپلوڈ (Multi-Excel Master Upload)'
            : '📥 e-Abiana ماسٹر ایکسل اپلوڈ (Multi-Excel Master Upload)';
    }

    const masterSub = document.getElementById('wbMasterSubtitle');
    if (masterSub) {
        masterSub.innerText = isAit
            ? 'تمام موضع جات، ریونیو سرکلز، اور AIT Recovery ڈیمانڈ خودکار طور پر کلاؤڈ میں محفوظ ہو جائیں گے'
            : 'تمام موضع جات، ریونیو سرکلز، اور e-Abiana ڈیمانڈ خودکار طور پر کلاؤڈ میں محفوظ ہو جائیں گے';
    }

    const clearMasterBtn = document.getElementById('btnClearMasterData');
    if (clearMasterBtn) {
        clearMasterBtn.innerText = isAit
            ? '🗑️ AIT Recovery ماسٹر ڈیٹا صاف کریں'
            : '🗑️ e-Abiana ماسٹر ڈیٹا صاف کریں';
    }

    const importFromAbianaBtn = document.getElementById('btnImportFromAbianaToAit');
    if (importFromAbianaBtn) {
        importFromAbianaBtn.classList.toggle('d-none', !isAit);
    }

    const aitCompactBar = document.getElementById('aitCompactControlsBar');
    if (aitCompactBar) {
        aitCompactBar.classList.toggle('d-none', !isAit);
    }

    const aitSeeListBtn = document.getElementById('btnOpenAitTaxpayersList');
    if (aitSeeListBtn) {
        aitSeeListBtn.classList.toggle('d-none', !isAit);
    }

    const aitMissingListBtn = document.getElementById('btnOpenAitMissingList');
    if (aitMissingListBtn) {
        aitMissingListBtn.classList.toggle('d-none', !isAit);
    }

    const delReportCircleBtn = document.getElementById('btnDeleteReportCircle');
    if (delReportCircleBtn) {
        delReportCircleBtn.classList.toggle('d-none', !isAit);
    }
    if (typeof renderReportCirclePickerMenu === 'function') {
        renderReportCirclePickerMenu();
    }
    if (typeof syncReportCirclePickerButtonText === 'function') {
        syncReportCirclePickerButtonText();
    }

    const aitMouzaMatchBtn = document.getElementById('btnOpenAitMouzaMatch');
    if (aitMouzaMatchBtn) {
        aitMouzaMatchBtn.classList.toggle('d-none', !isAit);
    }

    // Keep e-Abiana duplicate button visible ONLY in e-Abiana mode; AIT uses ⚙️ Tools dropdown
    const aitCleanDupBtn = document.getElementById('btnCleanAitDuplicateUnassigned');
    if (aitCleanDupBtn) {
        aitCleanDupBtn.classList.toggle('d-none', isAit);
    }

    // Collapse manual CSV/Excel upload by default in AIT mode (available via secondary toggle link)
    const manualUploadRow = document.getElementById('wbManualExcelUploadRow');
    if (manualUploadRow) {
        manualUploadRow.classList.toggle('d-none', isAit);
    }
    const aitManualToggleRow = document.getElementById('aitManualUploadToggleRow');
    if (aitManualToggleRow) {
        aitManualToggleRow.classList.toggle('d-none', !isAit);
    }
    const toggleManualBtn = document.getElementById('btnToggleAitManualCsvUpload');
    if (toggleManualBtn) {
        toggleManualBtn.innerText = '📁 یا دستی CSV / Excel اپلوڈ کریں';
    }
    const dailyLedgerBtn = document.getElementById('btnOpenDailyLedgerModal');
    if (dailyLedgerBtn) {
        dailyLedgerBtn.classList.toggle('d-none', isAit);
    }

    const colsHint = document.getElementById('wbMasterColumnsHint');
    if (colsHint) {
        colsHint.innerText = isAit
            ? 'شیٹ کے کالمز: Division, District, Tehsil, WasilBaki, RevenueCircle Name, Village, Total AIT / Demand, Status, Year, Season'
            : 'شیٹ کے کالمز: Division, District, Tehsil, WasilBaki, RevenueCircle Name, Village, Total Abiana, Status, Year, Season';
    }

    const repGenTitle = document.getElementById('wbReportGeneratorTitle');
    if (repGenTitle) {
        repGenTitle.innerText = isAit
            ? '📑 خودکار AIT ریکوری رپورٹ (AIT Recovery Report)'
            : '📑 خودکار e-Abiana ریکوری رپورٹ جنریٹر (Automated Recovery Report)';
    }

    const repGenSub = document.getElementById('wbReportGeneratorSubtitle');
    if (repGenSub) {
        repGenSub.classList.toggle('d-none', isAit);
        if (!isAit) {
            repGenSub.innerText = 'قانونگوئی منتخب کر کے 1 صفحے پر مشتمل باضابطہ e-Abiana ریکوری رپورٹ تیار کریں';
        }
    }

    const formLabel = document.getElementById('wbFormNoLabel');
    if (formLabel) {
        formLabel.innerText = isAit
            ? 'فارم نمبر 43 (AIT Recovery)'
            : 'فارم نمبر 43 (محکمہ انہار - e-Abiana)';
    }

    const govDeptTitle = document.getElementById('repGovDeptTitle');
    if (govDeptTitle) {
        govDeptTitle.innerText = isAit
            ? 'حکومت پنجاب - اے آئی ٹی ریکوری (AIT Recovery)'
            : 'حکومت پنجاب - محکمہ انہار و آبپاشی';
    }

    const repHeading = document.getElementById('repHeadingTitle');
    if (repHeading) {
        const curYear = (document.getElementById('reportYearSelect')?.value || '2026').trim();
        const curSeason = normalizeSeasonValue(document.getElementById('reportSeasonSelect')?.value || 'Kharif', 'Kharif');
        const seasonUrdu = (curSeason === 'Kharif') ? 'خریف' : 'ربیع';
        repHeading.innerText = isAit
            ? `AIT Recovery وصولی و بقایا جات رپورٹ برائے سال ${curYear}`
            : `ای-آبیانہ وصولی و بقایا جات رپورٹ برائے سال ${curYear} فصل ${seasonUrdu}`;
    }

    // In AIT mode: hide Crop Season & Remission controls, and use CNIC Paid/Unpaid check wording
    const updateLabel = document.getElementById('reportUpdateExcelLabel');
    if (updateLabel) {
        updateLabel.innerText = isAit
            ? '📥 دستی AIT وصولی CSV / Excel اپلوڈ کریں:'
            : '📥 نئی سالانہ / وصولی کی ایکسل شیٹ اپلوڈ کریں (2 یا زائد فائلیں) - کل طلب اور وصولی رقم اپڈیٹ ہو گی:';
    }

    const updateBtn = document.getElementById('btnUpdateReportExcel');
    if (updateBtn) {
        updateBtn.innerText = isAit
            ? '🔄 CSV / Excel سے Paid / Unpaid اپڈیٹ کریں'
            : '🔄 سالانہ ڈیمانڈ اور وصولی اپڈیٹ کریں (Update Demand & Paid/Unpaid)';
    }

    const govFetchBtn = document.getElementById('btnWbFetchGovData');
    if (govFetchBtn && !wbGovFetchInFlight) {
        govFetchBtn.innerText = isAit
            ? '⚡ گورنمنٹ AIT پورٹل سے سنک کریں (Auto Fetch & Sync from Gov Site)'
            : '⚡ Auto Fetch from Gov Website (گورنمنٹ e-Abiana سائٹ سے خودکار ڈیٹا حاصل کریں)';
    }
    if (typeof setWbGovExtensionStatusAlert === 'function' && !wbGovFetchInFlight) {
        setWbGovExtensionStatusAlert('', 'info');
    }

    const seasonSel = document.getElementById('reportSeasonSelect');
    if (seasonSel && !isAit) {
        const savedSeason = localStorage.getItem(`abiana_wb_last_season_${mode}`);
        if (savedSeason === 'Kharif' || savedSeason === 'Rabi') {
            seasonSel.value = savedSeason;
        }
    }

    const seasonCol = document.getElementById('reportSeasonCol');
    if (seasonCol) seasonCol.classList.toggle('d-none', isAit);

    const remissionCol = document.getElementById('reportRemissionCol');
    if (remissionCol) remissionCol.classList.toggle('d-none', isAit);

    const circleCol = document.getElementById('reportCircleCol');
    if (circleCol) {
        circleCol.classList.toggle('col-md-4', !isAit);
        circleCol.classList.toggle('col-md-6', isAit);
    }
    const patwariCol = document.getElementById('reportPatwariCol');
    if (patwariCol) {
        patwariCol.classList.toggle('col-md-4', !isAit);
        patwariCol.classList.toggle('col-md-6', isAit);
    }
    const yearCol = document.getElementById('reportYearCol');
    if (yearCol) {
        yearCol.classList.toggle('col-md-2', !isAit);
        yearCol.classList.toggle('col-md-3', isAit);
    }
    const genBtnCol = document.getElementById('reportGenBtnCol');
    if (genBtnCol) {
        genBtnCol.classList.toggle('col-md-2', !isAit);
        genBtnCol.classList.toggle('col-md-3', isAit);
    }

    if (isAit) {
        document.getElementById('thRemissionCol')?.classList.add('d-none');
        document.getElementById('repRemissionBox')?.classList.add('d-none');
        sanitizeAitPersonModalDom();
    }
    ensureAitReportTablePersonsHeader(isAit);
    if (typeof renderAitReconciliationAndDuplicatePanels === 'function') {
        renderAitReconciliationAndDuplicatePanels();
    }
    if (typeof renderWbGovVerificationBanner === 'function') {
        renderWbGovVerificationBanner();
    }
}

function switchWbMode(newMode) {
    const normalized = (newMode === 'ait') ? 'ait' : 'abiana';
    if (normalized === activeWbMode) return;

    unsubscribeAllWbListeners();
    activeWbMode = normalized;
    try {
        localStorage.setItem('abiana_wb_mode', normalized);
        const url = new URL(window.location.href);
        url.searchParams.set('mode', normalized);
        window.history.replaceState(null, '', url.toString());
    } catch (e) {}

    ['searchMasterMouzasInput', 'searchAssignmentsInput', 'searchSubMouzasInput', 'searchRevenueCircleInAssign', 'searchPatwarCircleInAssign'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.value = '';
    });

    resetPortalStateAndDOM();
    applyWbPortalModeUI(activeWbMode);
    initializeReportDateDefaults({ refreshTodayIfStale: true });

    if (activeUid) {
        loadCachedDataForUid(activeUid);
    }
    refreshAllUI();

    if (currentUser && currentUser.uid) {
        attachUserFirestoreListeners(currentUser.uid);
    }
}

function initTheme() {
    const savedTheme = localStorage.getItem('abiana_theme') || 'light';
    document.documentElement.setAttribute('data-bs-theme', savedTheme);
    const toggleBtn = document.getElementById('themeToggleBtn');
    if (toggleBtn) {
        toggleBtn.innerText = savedTheme === 'dark' ? '☀️' : '🌙';
        toggleBtn.onclick = () => {
            const cur = document.documentElement.getAttribute('data-bs-theme') || 'light';
            const next = cur === 'dark' ? 'light' : 'dark';
            document.documentElement.setAttribute('data-bs-theme', next);
            localStorage.setItem('abiana_theme', next);
            toggleBtn.innerText = next === 'dark' ? '☀️' : '🌙';
        };
    }
}

function resetPortalStateAndDOM() {
    masterMouzas = [];
    patwarCircles = [];
    patwarMappings = [];
    urduOverrides = {};
    reportRemissions = {};
    deletedCircleIds = [];
    deletedMappingIds = [];
    currentEditingMappingId = null;
    currentEditingMasterIndex = -1;
    pendingAssignCircles = [];
    editModalPatwariName = '';
    editModalOriginalPatwariName = '';
    editPendingTransfer = null;
    aitTaxpayers = [];
    aitListViewMode = 'circle';
    aitListPage = 1;
    lastLoadedAitMetaUpdatedAt = '';
    aitKnownCloudPackCount = 0;
    currentAitReportRowDetails = [];
    activeAitReportRowIdx = -1;
    activeAitReportMouzaFilter = 'all';
    dailyRecoveryLedger = {};
    abianaChallanDates = {};
    lastGeneratedReportData = null;
    lastGeneratedStatementData = null;
    selectedPatwariReportKeys = new Set();
    lastGeneratedPatwariReports = [];
    patwariWiseAitMouzaDetails = [];
    updatePatwariSelectionBadges();
    aitGovSyncSnapshot = null;
    aitLastGovChallans = [];
    aitMissingFromDbList = [];
    aitExtraChallansForExistingDbList = [];
    pendingMissingGovSourceItem = null;
    aitExcludedCircles = [];
    currentMissingAitChallansList = [];
    wbGovDiffEntries = [];

    document.getElementById('statementContainer')?.classList.add('d-none');
    document.getElementById('patwariWiseReportContainer')?.classList.add('d-none');
    document.getElementById('reportContainer')?.classList.remove('d-none');
    document.getElementById('aitReconciliationWrapper')?.classList.add('d-none');
    document.getElementById('wbGovVerificationBanner')?.classList.add('d-none');
    document.getElementById('wbGovDiffDetailsBox')?.classList.add('d-none');

    const masterInput = document.getElementById('masterExcelFiles');
    if (masterInput) masterInput.value = '';
    const updateInput = document.getElementById('reportUpdateExcel');
    if (updateInput) updateInput.value = '';
    const aitExcelInput = document.getElementById('aitTaxpayerExcelInput');
    if (aitExcelInput) aitExcelInput.value = '';
    const aitSearchInput = document.getElementById('aitListSearchInput');
    if (aitSearchInput) aitSearchInput.value = '';
    const aitCircleFilter = document.getElementById('aitListCircleFilter');
    if (aitCircleFilter) aitCircleFilter.value = 'all';
    const aitMouzaFilter = document.getElementById('aitListMouzaFilter');
    if (aitMouzaFilter) aitMouzaFilter.value = 'all';

    const reportBody = document.getElementById('reportTableBody');
    if (reportBody) {
        reportBody.innerHTML = `<tr><td colspan="9" class="text-center py-4 text-muted">رپورٹ تیار کرنے کے لیے اوپر سے ریونیو سرکل منتخب کر کے بٹن دبائیں</td></tr>`;
    }
    const reportFoot = document.getElementById('reportTableFoot');
    if (reportFoot) reportFoot.innerHTML = '';

    ['repGrandDemand', 'repGrandPaid', 'repGrandRemission', 'repGrandUnpaid'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.innerText = '0';
    });
    const pctEl = document.getElementById('repGrandPct');
    if (pctEl) pctEl.innerText = '0%';
    ['repCircleName', 'repTehsilName', 'repDistrictName', 'repWasilBakiName', 'repGeneratedDate'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.innerText = '-';
    });

    refreshAllUI();
}

function loadCachedDataForUid(uid) {
    if (!uid) {
        masterMouzas = [];
        patwarCircles = [];
        patwarMappings = [];
        urduOverrides = {};
        reportRemissions = {};
        dailyRecoveryLedger = {};
        deletedCircleIds = [];
        deletedMappingIds = [];
        aitTaxpayers = [];
        aitGovSyncSnapshot = null;
        aitLastGovChallans = [];
        aitMissingFromDbList = [];
        aitExtraChallansForExistingDbList = [];
        pendingMissingGovSourceItem = null;
        aitExcludedCircles = [];
        currentMissingAitChallansList = [];
        return;
    }

    const co = localStorage.getItem(getUserStorageKey(uid, 'urdu_overrides'));
    try { urduOverrides = co ? (JSON.parse(co) || {}) : {}; } catch (e) { urduOverrides = {}; }
    if (!urduOverrides || typeof urduOverrides !== 'object') urduOverrides = {};

    const cr = localStorage.getItem(getUserStorageKey(uid, 'report_remissions'));
    try { reportRemissions = cr ? (JSON.parse(cr) || {}) : {}; } catch (e) { reportRemissions = {}; }
    if (!reportRemissions || typeof reportRemissions !== 'object') reportRemissions = {};

    const cl = localStorage.getItem(getUserStorageKey(uid, 'daily_ledger'));
    try { dailyRecoveryLedger = cl ? (JSON.parse(cl) || {}) : {}; } catch (e) { dailyRecoveryLedger = {}; }
    if (!dailyRecoveryLedger || typeof dailyRecoveryLedger !== 'object') dailyRecoveryLedger = {};

    const cac = localStorage.getItem(getUserStorageKey(uid, 'abiana_challan_dates', 'abiana'));
    try { abianaChallanDates = cac ? (JSON.parse(cac) || {}) : {}; } catch (e) { abianaChallanDates = {}; }
    if (!abianaChallanDates || typeof abianaChallanDates !== 'object') abianaChallanDates = {};

    const cm = localStorage.getItem(getUserStorageKey(uid, 'master_mouzas'));
    try { masterMouzas = cm ? JSON.parse(cm) : []; } catch (e) { masterMouzas = []; }
    if (!Array.isArray(masterMouzas)) masterMouzas = [];
    if (!isAitMode() && masterMouzas.length > 1) {
        masterMouzas = dedupeMasterMouzasArray(masterMouzas).list;
    }
    syncUrduOverridesFromMouzas(uid);

    const cc = localStorage.getItem(getUserStorageKey(uid, 'patwar_circles'));
    try { patwarCircles = cc ? JSON.parse(cc) : []; } catch (e) { patwarCircles = []; }
    if (!Array.isArray(patwarCircles)) patwarCircles = [];

    const cMap = localStorage.getItem(getUserStorageKey(uid, 'patwari_assignments'));
    try { patwarMappings = cMap ? JSON.parse(cMap) : []; } catch (e) { patwarMappings = []; }
    if (!Array.isArray(patwarMappings)) patwarMappings = [];

    try { deletedCircleIds = JSON.parse(localStorage.getItem(getUserStorageKey(uid, 'deleted_circles')) || '[]'); } catch (e) { deletedCircleIds = []; }
    if (!Array.isArray(deletedCircleIds)) deletedCircleIds = [];

    try { deletedMappingIds = JSON.parse(localStorage.getItem(getUserStorageKey(uid, 'deleted_mappings')) || '[]'); } catch (e) { deletedMappingIds = []; }
    if (!Array.isArray(deletedMappingIds)) deletedMappingIds = [];

    try {
        const ca = localStorage.getItem(getUserStorageKey(uid, 'taxpayers', 'ait'));
        aitTaxpayers = ca ? JSON.parse(ca) : [];
    } catch (e) {
        aitTaxpayers = [];
    }
    if (!Array.isArray(aitTaxpayers)) aitTaxpayers = [];

    try {
        const cs = localStorage.getItem(getUserStorageKey(uid, 'ait_gov_snapshot', 'ait'));
        aitGovSyncSnapshot = cs ? normalizeAitGovSyncSnapshot(JSON.parse(cs)) : null;
    } catch (e) {
        aitGovSyncSnapshot = null;
    }
    if (!aitGovSyncSnapshot || typeof aitGovSyncSnapshot !== 'object') {
        aitGovSyncSnapshot = null;
    }

    try {
        const call = localStorage.getItem(getUserStorageKey(uid, 'ait_gov_all_challans', 'ait'));
        aitLastGovChallans = call ? JSON.parse(call) : [];
    } catch (e) {
        aitLastGovChallans = [];
    }
    if (!Array.isArray(aitLastGovChallans)) aitLastGovChallans = [];

    try {
        const cex = localStorage.getItem(getUserStorageKey(uid, 'ait_excluded_circles', 'ait'));
        aitExcludedCircles = cex ? normalizeAitExcludedCirclesArray(JSON.parse(cex)) : [];
    } catch (e) {
        aitExcludedCircles = [];
    }

    if (isAitMode() && aitTaxpayers.length > 0) {
        const migFlagKey = `abiana_ait_dedup_done_${AIT_DEDUP_MIGRATION_VERSION}_${uid}`;
        let alreadyMigrated = false;
        try { alreadyMigrated = localStorage.getItem(migFlagKey) === '1'; } catch (e) {}
        if (!alreadyMigrated || hasDirtyAitDigitsOrDuplicates(aitTaxpayers)) {
            setTimeout(() => {
                if (activeUid === uid && isAitMode() && aitTaxpayers.length > 0 && !isAitAutoCleanRunning) {
                    cleanDuplicateUnassignedAitRecords({ saveToCloud: Boolean(currentUser), showAlert: false }).then(() => {
                        if (currentUser) {
                            try { localStorage.setItem(migFlagKey, '1'); } catch (e) {}
                        }
                    });
                }
            }, 80);
        }
    }
}

function saveDeletedIdsLocal(uid = activeUid) {
    if (!uid) return;
    saveUserCache(uid, 'deleted_circles', deletedCircleIds.slice(-200));
    saveUserCache(uid, 'deleted_mappings', deletedMappingIds.slice(-200));
}

async function syncUserBackupToCloud(targetMode = activeWbMode) {
    if (!db || !currentUser || targetMode !== activeWbMode) return;
    const uid = currentUser.uid;
    const nowIso = new Date().toISOString();
    const statePayload = {
        recoveryMode: targetMode,
        urduOverrides: urduOverrides || {},
        reportRemissions: reportRemissions || {},
        dailyRecoveryLedger: dailyRecoveryLedger || {},
        deletedCircleIds: deletedCircleIds.slice(-200),
        deletedMappingIds: deletedMappingIds.slice(-200),
        ...(isAitMode(targetMode) ? {
            aitGovSyncSnapshot: aitGovSyncSnapshot || null,
            aitExcludedCircles: normalizeAitExcludedCirclesArray(aitExcludedCircles)
        } : {}),
        updatedAt: nowIso
    };

    try {
        await setDoc(doc(db, "users", uid, "portal_state", getStateDocIdForMode(targetMode)), statePayload, { merge: true });
        if (!isAitMode(targetMode) && abianaChallanDates && Object.keys(abianaChallanDates).length > 0) {
            await setDoc(doc(db, "users", uid, "portal_state", "abiana_challans"), {
                recoveryMode: 'abiana',
                items: abianaChallanDates,
                updatedAt: nowIso
            }, { merge: true });
        }
    } catch (e) {
        console.warn("User portal_state sync warning:", e);
    }
}

function schedulePortalStateSync() {
    const modeAtSchedule = activeWbMode;
    if (cloudStateSyncTimer) clearTimeout(cloudStateSyncTimer);
    cloudStateSyncTimer = setTimeout(() => {
        syncUserBackupToCloud(modeAtSchedule);
    }, 500);
}

async function savePatwarCircleToCloud(circleObj, targetMode = activeWbMode) {
    if (!db || !currentUser || !circleObj || !circleObj.id) return;
    const uid = currentUser.uid;
    setCloudStatus("Saving... 🟡");
    try {
        await setDoc(doc(db, "users", uid, "patwar_circles", circleObj.id), {
            ...circleObj,
            recoveryMode: circleObj.recoveryMode || targetMode,
            userId: uid,
            updatedAt: new Date().toISOString()
        }, { merge: true });
    } catch (e) {
        console.warn("Firestore patwar_circles save warning:", e);
    }
    await syncUserBackupToCloud(targetMode);
    setCloudStatus("Cloud Synced 🟢");
}

async function deletePatwarCircleFromCloud(circleId, targetMode = activeWbMode) {
    if (!circleId) return;
    if (!deletedCircleIds.includes(circleId)) deletedCircleIds.push(circleId);
    saveDeletedIdsLocal(activeUid);
    if (!db || !currentUser) return;
    const uid = currentUser.uid;
    setCloudStatus("Saving... 🟡");
    try {
        await deleteDoc(doc(db, "users", uid, "patwar_circles", circleId));
    } catch (e) {
        console.warn("Firestore patwar_circles delete warning:", e);
    }
    await syncUserBackupToCloud(targetMode);
    setCloudStatus("Cloud Synced 🟢");
}

async function savePatwarMappingToCloud(mappingObj, targetMode = activeWbMode) {
    if (!db || !currentUser || !mappingObj || !mappingObj.id) return;
    const uid = currentUser.uid;
    setCloudStatus("Saving... 🟡");
    try {
        await setDoc(doc(db, "users", uid, "patwari_assignments", mappingObj.id), {
            ...mappingObj,
            recoveryMode: mappingObj.recoveryMode || targetMode,
            userId: uid,
            updatedAt: new Date().toISOString()
        }, { merge: true });
    } catch (e) {
        console.warn("Firestore patwari_assignments save warning:", e);
    }
    await syncUserBackupToCloud(targetMode);
    setCloudStatus("Cloud Synced 🟢");
}

async function deletePatwarMappingFromCloud(mappingId, targetMode = activeWbMode) {
    if (!mappingId) return;
    if (!deletedMappingIds.includes(mappingId)) deletedMappingIds.push(mappingId);
    saveDeletedIdsLocal(activeUid);
    if (!db || !currentUser) return;
    const uid = currentUser.uid;
    setCloudStatus("Saving... 🟡");
    try {
        await deleteDoc(doc(db, "users", uid, "patwari_assignments", mappingId));
    } catch (e) {
        console.warn("Firestore patwari_assignments delete warning:", e);
    }
    await syncUserBackupToCloud(targetMode);
    setCloudStatus("Cloud Synced 🟢");
}

function setCloudStatus(text) {
    const el = document.getElementById('wbCloudStatus');
    if (el) el.innerHTML = `<span class="status-dot"></span> ${text}`;
}

// ==========================================================================
// AUTHENTICATION MODULE (Strict Role Routing)
// ==========================================================================
let wbInteractiveAuthInProgress = false;
let wbMidnightTimer = null;
let wbMidnightWatchStarted = false;
const WB_INACTIVITY_TIMEOUT_MS = 60 * 60 * 1000;
let wbInactivityTimer = null;
let wbInactivityWatchStarted = false;
let wbLastActivityWriteTs = 0;

function getLocalYMD(dateInput = new Date()) {
    if (dateInput === null || dateInput === undefined || dateInput === '') {
        const now = new Date();
        return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
    }
    if (dateInput instanceof Date) {
        if (Number.isNaN(dateInput.getTime())) return '';
        return `${dateInput.getFullYear()}-${String(dateInput.getMonth() + 1).padStart(2, '0')}-${String(dateInput.getDate()).padStart(2, '0')}`;
    }
    if (typeof dateInput === 'string' || typeof dateInput === 'number') {
        return normalizeAitGovDateToIso(dateInput);
    }
    const now = new Date();
    return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
}

function getLocalDateKey(d = new Date()) {
    return getLocalYMD(d);
}

function isWbDailySessionExpired() {
    if (localStorage.getItem('abiana_daily_signout_notice') === '1') return true;
    const loginDate = localStorage.getItem('abiana_login_date');
    return Boolean(loginDate && loginDate !== getLocalDateKey());
}

function isWbInactivityExpired() {
    if (localStorage.getItem('abiana_inactivity_signout_notice') === '1') return true;
    const lastTs = Number(localStorage.getItem('abiana_last_activity_ts') || '0');
    return lastTs > 0 && (Date.now() - lastTs) >= WB_INACTIVITY_TIMEOUT_MS;
}

function touchWbActivityTimestamp(force = false) {
    if (wbInteractiveAuthInProgress) return;
    if (localStorage.getItem('abiana_logged_in') !== 'true' && !currentUser) return;
    const now = Date.now();
    if (!force && wbLastActivityWriteTs > 0 && (now - wbLastActivityWriteTs) < 10000) {
        return;
    }
    wbLastActivityWriteTs = now;
    try { localStorage.setItem('abiana_last_activity_ts', String(now)); } catch (e) {}
    if (wbInactivityTimer) clearTimeout(wbInactivityTimer);
    wbInactivityTimer = setTimeout(() => {
        if (!wbInteractiveAuthInProgress && (localStorage.getItem('abiana_logged_in') === 'true' || currentUser) && isWbInactivityExpired()) {
            performWbAutoSignOut('inactivity');
        }
    }, WB_INACTIVITY_TIMEOUT_MS + 1000);
}

async function performWbAutoSignOut(reason = 'daily') {
    unsubscribeAllWbListeners();
    if (wbInactivityTimer) {
        clearTimeout(wbInactivityTimer);
        wbInactivityTimer = null;
    }
    activeUid = null;
    currentUser = null;
    resetPortalStateAndDOM();
    clearAllUserDataStorage();
    localStorage.removeItem('abiana_logged_in');
    localStorage.removeItem('abiana_user_email');
    localStorage.removeItem('abiana_user_role');
    localStorage.removeItem('abiana_user_uid');
    localStorage.removeItem('abiana_login_date');
    localStorage.removeItem('abiana_last_activity_ts');
    if (reason === 'inactivity') {
        localStorage.removeItem('abiana_daily_signout_notice');
        localStorage.setItem('abiana_inactivity_signout_notice', '1');
    } else {
        localStorage.removeItem('abiana_inactivity_signout_notice');
        localStorage.setItem('abiana_daily_signout_notice', '1');
    }
    document.documentElement.classList.remove('auth-logged-in');
    document.documentElement.classList.add('auth-logged-out');
    document.getElementById('wbMainSection')?.classList.add('d-none');
    document.getElementById('wbNavbar')?.classList.add('d-none');
    try {
        await signOut(auth);
    } catch (e) {}
    window.location.replace('/');
}

function setupWbInactivityWatch() {
    touchWbActivityTimestamp(true);
    if (wbInactivityWatchStarted) return;
    wbInactivityWatchStarted = true;
    const onActivity = () => {
        if (wbInteractiveAuthInProgress) return;
        if (localStorage.getItem('abiana_logged_in') !== 'true' && !currentUser) return;
        if (isWbInactivityExpired()) {
            performWbAutoSignOut('inactivity');
            return;
        }
        touchWbActivityTimestamp(false);
    };
    ['mousemove', 'mousedown', 'keydown', 'scroll', 'touchstart', 'click'].forEach(evt => {
        document.addEventListener(evt, onActivity, { passive: true });
    });
}

function scheduleWbDailyMidnightSignOut() {
    if (wbMidnightTimer) {
        clearTimeout(wbMidnightTimer);
        wbMidnightTimer = null;
    }
    const now = new Date();
    const nextMidnight = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1, 0, 0, 1, 0);
    const delayMs = Math.max(1000, nextMidnight.getTime() - now.getTime());
    wbMidnightTimer = setTimeout(() => {
        if (localStorage.getItem('abiana_logged_in') === 'true' || currentUser) {
            performWbAutoSignOut('daily');
        } else {
            scheduleWbDailyMidnightSignOut();
        }
    }, delayMs);

    if (!wbMidnightWatchStarted) {
        wbMidnightWatchStarted = true;
        const checkExpiry = () => {
            if (wbInteractiveAuthInProgress) return;
            if (localStorage.getItem('abiana_logged_in') === 'true' || currentUser) {
                if (isWbDailySessionExpired()) {
                    performWbAutoSignOut('daily');
                } else if (isWbInactivityExpired()) {
                    performWbAutoSignOut('inactivity');
                }
            }
        };
        setInterval(checkExpiry, 30000);
        window.addEventListener('focus', checkExpiry);
        document.addEventListener('visibilitychange', () => {
            if (!document.hidden) checkExpiry();
        });
    }
}

function setupAuth() {
    if (localStorage.getItem('abiana_logged_in') === 'true') {
        if (isWbDailySessionExpired()) {
            performWbAutoSignOut('daily');
            return;
        }
        if (isWbInactivityExpired()) {
            performWbAutoSignOut('inactivity');
            return;
        }
    }

    const isLocalLoggedIn = localStorage.getItem('abiana_logged_in') === 'true';
    const cachedEmail = localStorage.getItem('abiana_user_email');
    const cachedRole = localStorage.getItem('abiana_user_role') || 'wasil_baki';

    if (!isLocalLoggedIn) {
        document.documentElement.classList.remove('auth-logged-in');
        document.documentElement.classList.add('auth-logged-out');
        document.getElementById('wbMainSection')?.classList.add('d-none');
        document.getElementById('wbNavbar')?.classList.add('d-none');
        window.location.replace('/');
        return;
    }

    if (cachedRole === 'patwari') {
        window.location.replace('/');
        return;
    }

    if (!localStorage.getItem('abiana_login_date')) {
        localStorage.setItem('abiana_login_date', getLocalDateKey());
    }
    scheduleWbDailyMidnightSignOut();
    setupWbInactivityWatch();

    document.documentElement.classList.add('auth-logged-in');
    document.documentElement.classList.remove('auth-logged-out');
    document.getElementById('wbMainSection')?.classList.remove('d-none');
    document.getElementById('wbAuthSection')?.classList.add('d-none');
    const emailEl = document.getElementById('wbUserEmailDisplay');
    if (emailEl && cachedEmail) {
        emailEl.innerText = `👤 ${cachedEmail}`;
        emailEl.classList.remove('d-none');
    }

    const tabLogin = document.getElementById('wbTabLogin');
    const tabSignup = document.getElementById('wbTabSignup');
    const form = document.getElementById('wbAuthForm');
    const emailInput = document.getElementById('wbAuthEmail');
    const pwdInput = document.getElementById('wbAuthPassword');
    const togglePwd = document.getElementById('wbTogglePassword');
    const btnSubmit = document.getElementById('wbBtnAuthSubmit');

    if (tabLogin && tabSignup) {
        tabLogin.onclick = () => {
            authMode = 'login';
            tabLogin.classList.add('active');
            tabSignup.classList.remove('active');
            if (btnSubmit) btnSubmit.innerText = "لاگ ان کریں / Sign In";
        };
        tabSignup.onclick = () => {
            authMode = 'signup';
            tabSignup.classList.add('active');
            tabLogin.classList.remove('active');
            if (btnSubmit) btnSubmit.innerText = "نیا اکاؤنٹ بنائیں / Create Account";
        };
    }

    if (togglePwd && pwdInput) {
        togglePwd.onclick = () => {
            const isP = pwdInput.type === 'password';
            pwdInput.type = isP ? 'text' : 'password';
            togglePwd.innerText = isP ? '👁️‍🗨️' : '👁️';
        };
    }

    if (form) {
        form.onsubmit = async (e) => {
            e.preventDefault();
            const email = (emailInput.value || '').trim();
            const password = pwdInput.value;
            const role = document.querySelector('input[name="wbRole"]:checked')?.value || 'wasil_baki';

            if (!email || !password) return showAuthAlert("ای میل اور پاس ورڈ درج کریں");

            setAuthLoading(true);
            try {
                wbInteractiveAuthInProgress = true;
                unsubscribeAllWbListeners();
                resetPortalStateAndDOM();
                clearAllUserDataStorage();
                localStorage.removeItem('abiana_daily_signout_notice');
                localStorage.removeItem('abiana_inactivity_signout_notice');
                localStorage.setItem('abiana_login_date', getLocalDateKey());
                localStorage.setItem('abiana_last_activity_ts', String(Date.now()));

                let userCred;
                if (authMode === 'login') {
                    userCred = await signInWithEmailAndPassword(auth, email, password);
                } else {
                    userCred = await createUserWithEmailAndPassword(auth, email, password);
                    await setDoc(doc(db, "users", userCred.user.uid, "profile", "account"), {
                        email: email,
                        role: role,
                        createdAt: new Date().toISOString(),
                        updatedAt: new Date().toISOString()
                    }, { merge: true });
                }

                activeUid = userCred.user.uid;
                currentUser = userCred.user;
                localStorage.setItem('abiana_logged_in', 'true');
                localStorage.setItem('abiana_login_date', getLocalDateKey());
                localStorage.setItem('abiana_last_activity_ts', String(Date.now()));
                localStorage.removeItem('abiana_daily_signout_notice');
                localStorage.removeItem('abiana_inactivity_signout_notice');
                localStorage.setItem('abiana_user_email', userCred.user.email);
                localStorage.setItem('abiana_user_role', role);
                localStorage.setItem('abiana_user_uid', userCred.user.uid);
                scheduleWbDailyMidnightSignOut();
                setupWbInactivityWatch();

                if (role === 'patwari') {
                    window.location.replace('/');
                    return;
                }

                document.documentElement.classList.add('auth-logged-in');
                document.documentElement.classList.remove('auth-logged-out');
                document.getElementById('wbMainSection')?.classList.remove('d-none');
                document.getElementById('wbAuthSection')?.classList.add('d-none');
                attachUserFirestoreListeners(userCred.user.uid);
            } catch (err) {
                console.error("Auth error:", err);
                showAuthAlert(err.message);
            } finally {
                wbInteractiveAuthInProgress = false;
                setAuthLoading(false);
            }
        };
    }

    // Forgot Password Modal Handlers
    const wbForgotBtn = document.getElementById('wbBtnForgotPassword');
    const fpModalEl = document.getElementById('forgotPasswordModal');
    const fpEmailInput = document.getElementById('fpEmailInput');
    const fpModalAlert = document.getElementById('fpModalAlert');
    const fpBtnSendReset = document.getElementById('fpBtnSendEmailReset');

    if (wbForgotBtn && fpModalEl) {
        wbForgotBtn.onclick = () => {
            if (fpModalAlert) fpModalAlert.classList.add('d-none');
            if (fpEmailInput && emailInput && emailInput.value.trim()) {
                fpEmailInput.value = emailInput.value.trim();
            }
            if (window.bootstrap && window.bootstrap.Modal) {
                const modal = window.bootstrap.Modal.getOrCreateInstance(fpModalEl);
                modal.show();
            }
        };
    }

    if (fpBtnSendReset) {
        fpBtnSendReset.onclick = async () => {
            const email = (fpEmailInput ? fpEmailInput.value : '').trim();
            if (!email || !email.includes('@')) {
                if (fpModalAlert) {
                    fpModalAlert.className = 'alert alert-danger py-2 small mb-3';
                    fpModalAlert.innerText = "براہ کرم درست ای میل ایڈریس درج کریں / Please enter a valid email address.";
                    fpModalAlert.classList.remove('d-none');
                }
                return;
            }

            const origText = fpBtnSendReset.innerText;
            fpBtnSendReset.disabled = true;
            fpBtnSendReset.innerText = "بھیجا جا رہا ہے... / Sending...";
            if (fpModalAlert) fpModalAlert.classList.add('d-none');

            try {
                await sendPasswordResetEmail(auth, email);
                if (fpModalAlert) {
                    fpModalAlert.className = 'alert alert-success py-2 small mb-3';
                    fpModalAlert.innerText = `✅ پاس ورڈ ری سیٹ لنک (${email}) پر بھیج دیا گیا ہے! براہ کرم اپنا Gmail ان باکس یا Spam فولڈر چیک کریں۔`;
                    fpModalAlert.classList.remove('d-none');
                }
            } catch (err) {
                console.error("Password reset error:", err);
                let msg = err.message;
                if (err.code === 'auth/user-not-found') {
                    msg = "اس ای میل پر کوئی اکاؤنٹ موجود نہیں ہے / No account found with this email.";
                } else if (err.code === 'auth/invalid-email') {
                    msg = "درست ای میل ایڈریس درج کریں / Invalid email address.";
                } else if (err.code === 'auth/too-many-requests') {
                    msg = "بہت زیادہ درخواستیں! براہ کرم کچھ دیر بعد دوبارہ کوشش کریں۔";
                }
                if (fpModalAlert) {
                    fpModalAlert.className = 'alert alert-danger py-2 small mb-3';
                    fpModalAlert.innerText = msg;
                    fpModalAlert.classList.remove('d-none');
                }
            } finally {
                fpBtnSendReset.disabled = false;
                fpBtnSendReset.innerText = origText;
            }
        };
    }

    const logoutBtn = document.getElementById('wbBtnLogout');
    if (logoutBtn) {
        logoutBtn.onclick = async () => {
            if (confirm("کیا آپ لاگ آؤٹ کرنا چاہتے ہیں؟")) {
                unsubscribeAllWbListeners();
                if (wbInactivityTimer) {
                    clearTimeout(wbInactivityTimer);
                    wbInactivityTimer = null;
                }
                activeUid = null;
                currentUser = null;
                resetPortalStateAndDOM();
                clearAllUserDataStorage();
                localStorage.removeItem('abiana_logged_in');
                localStorage.removeItem('abiana_user_email');
                localStorage.removeItem('abiana_user_role');
                localStorage.removeItem('abiana_user_uid');
                localStorage.removeItem('abiana_login_date');
                localStorage.removeItem('abiana_last_activity_ts');
                localStorage.removeItem('abiana_daily_signout_notice');
                localStorage.removeItem('abiana_inactivity_signout_notice');
                document.documentElement.classList.remove('auth-logged-in');
                document.documentElement.classList.add('auth-logged-out');
                document.getElementById('wbMainSection')?.classList.add('d-none');
                document.getElementById('wbNavbar')?.classList.add('d-none');
                try {
                    await signOut(auth);
                } catch(e) {}
                window.location.replace('/');
            }
        };
    }

    onAuthStateChanged(auth, async (user) => {
        if (user) {
            if (!wbInteractiveAuthInProgress) {
                if (isWbDailySessionExpired()) {
                    await performWbAutoSignOut('daily');
                    return;
                }
                if (isWbInactivityExpired()) {
                    await performWbAutoSignOut('inactivity');
                    return;
                }
            }
            if (activeUid && activeUid !== user.uid) {
                unsubscribeAllWbListeners();
                resetPortalStateAndDOM();
                clearAllUserDataStorage();
            }
            const uidChanged = activeUid !== user.uid;
            activeUid = user.uid;
            currentUser = user;
            if (uidChanged) {
                loadCachedDataForUid(user.uid);
                refreshAllUI();
            }

            localStorage.setItem('abiana_logged_in', 'true');
            if (!localStorage.getItem('abiana_login_date')) {
                localStorage.setItem('abiana_login_date', getLocalDateKey());
            }
            if (!localStorage.getItem('abiana_last_activity_ts')) {
                localStorage.setItem('abiana_last_activity_ts', String(Date.now()));
            }
            localStorage.setItem('abiana_user_email', user.email);
            localStorage.setItem('abiana_user_uid', user.uid);
            scheduleWbDailyMidnightSignOut();
            setupWbInactivityWatch();

            let role = localStorage.getItem('abiana_user_role') || 'wasil_baki';
            try {
                const profileSnap = await getDoc(doc(db, "users", user.uid, "profile", "account"));
                if (profileSnap.exists() && profileSnap.data().role) {
                    role = profileSnap.data().role;
                } else {
                    const legacyUserSnap = await getDoc(doc(db, "users", user.uid));
                    if (legacyUserSnap.exists() && legacyUserSnap.data().role) {
                        role = legacyUserSnap.data().role;
                    }
                    await setDoc(doc(db, "users", user.uid, "profile", "account"), {
                        email: user.email,
                        role: role,
                        createdAt: new Date().toISOString(),
                        updatedAt: new Date().toISOString()
                    }, { merge: true });
                }
            } catch(e) {}

            localStorage.setItem('abiana_user_role', role);
            if (role === 'patwari') {
                unsubscribeAllWbListeners();
                window.location.replace('/');
                return;
            }

            const emailEl = document.getElementById('wbUserEmailDisplay');
            if (emailEl) {
                emailEl.innerText = `👤 ${user.email}`;
                emailEl.classList.remove('d-none');
            }

            setCloudStatus("Cloud Synced 🟢");
            attachUserFirestoreListeners(user.uid);
        } else {
            unsubscribeAllWbListeners();
            activeUid = null;
            currentUser = null;
            resetPortalStateAndDOM();
            clearAllUserDataStorage();
            localStorage.removeItem('abiana_logged_in');
            localStorage.removeItem('abiana_user_email');
            localStorage.removeItem('abiana_user_role');
            localStorage.removeItem('abiana_user_uid');
            localStorage.removeItem('abiana_login_date');
            localStorage.removeItem('abiana_last_activity_ts');
            document.documentElement.classList.remove('auth-logged-in');
            document.documentElement.classList.add('auth-logged-out');
            document.getElementById('wbMainSection')?.classList.add('d-none');
            document.getElementById('wbNavbar')?.classList.add('d-none');
            window.location.replace('/');
        }
    });
}

function setAuthLoading(isLoading) {
    const btn = document.getElementById('wbBtnAuthSubmit');
    const spin = document.getElementById('wbAuthSpinner');
    if (btn) btn.disabled = isLoading;
    if (spin) spin.classList.toggle('d-none', !isLoading);
}

function showAuthAlert(msg) {
    const el = document.getElementById('wbAuthAlert');
    if (el) {
        el.innerText = msg;
        el.classList.remove('d-none');
    }
}

// ==========================================================================
// EVENT LISTENERS SETUP
// ==========================================================================
function setupWbEventListeners() {
    // 0. Dual Portal Mode Switchers (e-Abiana vs AIT Recovery)
    document.getElementById('btnModeAbiana')?.addEventListener('click', () => switchWbMode('abiana'));
    document.getElementById('btnModeAit')?.addEventListener('click', () => switchWbMode('ait'));
    document.getElementById('navModeAbiana')?.addEventListener('click', () => switchWbMode('abiana'));
    document.getElementById('navModeAit')?.addEventListener('click', () => switchWbMode('ait'));

    // 1. Master Excel Upload & Manual Add Mouza
    document.getElementById('btnImportMaster')?.addEventListener('click', handleMasterExcelUpload);
    document.getElementById('btnClearMasterData')?.addEventListener('click', handleClearMasterData);
    document.getElementById('btnImportFromAbianaToAit')?.addEventListener('click', handleImportFromAbianaToAit);
    document.getElementById('btnOpenManualAddMouza')?.addEventListener('click', openManualAddMouzaModal);
    document.getElementById('btnOpenManualAddMouzaDir')?.addEventListener('click', openManualAddMouzaModal);

    document.getElementById('addMouzaVillage')?.addEventListener('input', (e) => {
        if (!manualAddUrduTouched) {
            const urduEl = document.getElementById('addMouzaUrdu');
            if (urduEl) urduEl.value = toUrduName(e.target.value || '');
        }
    });
    document.getElementById('addMouzaUrdu')?.addEventListener('input', (e) => {
        manualAddUrduTouched = String(e.target.value || '').trim().length > 0;
    });
    document.getElementById('btnSaveManualMouza')?.addEventListener('click', () => handleSaveManualMouza(false));
    document.getElementById('btnSaveAndAddNextMouza')?.addEventListener('click', () => handleSaveManualMouza(true));
    document.getElementById('manualAddMouzaForm')?.addEventListener('submit', (e) => {
        e.preventDefault();
        handleSaveManualMouza(false);
    });
    document.getElementById('manualAddMouzaModal')?.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' && e.target && e.target.tagName !== 'TEXTAREA' && e.target.tagName !== 'BUTTON') {
            e.preventDefault();
            handleSaveManualMouza(false);
        }
    });

    // 2. Cascading Hierarchy Filters (District -> Tehsil -> Kanongoi)
    document.getElementById('filterDistrict')?.addEventListener('change', onFilterDistrictChange);
    document.getElementById('filterTehsil')?.addEventListener('change', onFilterTehsilChange);
    document.getElementById('filterRevenueCircle')?.addEventListener('change', onFilterCircleChange);
    document.getElementById('btnDeleteSelectedMasterCircle')?.addEventListener('click', () => {
        const c = document.getElementById('filterRevenueCircle')?.value || '';
        if (c && c !== 'all') {
            window.deleteMasterCircle(c);
        }
    });

    // 2b. Master Mouza Directory Search, Language Toggle & Edit Modal
    document.getElementById('searchMasterMouzasInput')?.addEventListener('input', renderMasterMouzasTable);
    document.getElementById('searchMasterMouzasInput')?.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
            e.preventDefault();
            renderMasterMouzasTable();
        }
    });
    document.getElementById('btnSearchMasterMouzas')?.addEventListener('click', renderMasterMouzasTable);
    document.getElementById('btnLangEng')?.addEventListener('click', () => setMouzaDirLang('eng'));
    document.getElementById('btnLangUrdu')?.addEventListener('click', () => setMouzaDirLang('urdu'));
    document.getElementById('btnSaveEditedMasterMouza')?.addEventListener('click', handleSaveEditedMasterMouza);
    document.getElementById('editMasterMouzaForm')?.addEventListener('submit', (e) => {
        e.preventDefault();
        handleSaveEditedMasterMouza();
    });
    document.getElementById('editMasterMouzaModal')?.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' && e.target && e.target.tagName !== 'TEXTAREA' && e.target.tagName !== 'BUTTON') {
            e.preventDefault();
            handleSaveEditedMasterMouza();
        }
    });

    // 2c. Bulk District / Tehsil Edit Modal
    document.getElementById('btnOpenBulkHierarchyEdit')?.addEventListener('click', openBulkHierarchyEditModal);
    document.getElementById('bulkOrigDistrict')?.addEventListener('change', () => onBulkOrigDistrictChange(false));
    document.getElementById('bulkOrigTehsil')?.addEventListener('change', () => updateBulkHierarchyMatchBadge());
    document.getElementById('btnApplyBulkHierarchyEdit')?.addEventListener('click', handleApplyBulkHierarchyEdit);

    // 3. Patwar Circle Creation & Edit Created Circle Modal
    document.getElementById('circleRevenueCircle')?.addEventListener('change', onCircleRevenueCircleChange);
    document.getElementById('mainMouzaSelect')?.addEventListener('change', onMainMouzaSelectChange);
    document.getElementById('searchSubMouzasInput')?.addEventListener('input', filterSubMouzaChips);
    document.getElementById('btnSelectAllCircleMouzas')?.addEventListener('click', () => toggleAllCircleMouzas(true));
    document.getElementById('btnDeselectAllCircleMouzas')?.addEventListener('click', () => toggleAllCircleMouzas(false));
    document.getElementById('createCircleForm')?.addEventListener('submit', handleSavePatwarCircle);

    document.getElementById('editCreatedCentralMouza')?.addEventListener('change', onEditCreatedCentralMouzaChange);
    document.getElementById('editCreatedCircleSearchInput')?.addEventListener('input', filterEditCreatedCircleChips);
    document.getElementById('btnEditCreatedSelectAll')?.addEventListener('click', () => toggleAllEditCreatedMouzas(true));
    document.getElementById('btnEditCreatedDeselectAll')?.addEventListener('click', () => toggleAllEditCreatedMouzas(false));
    document.getElementById('btnSaveEditedCreatedCircle')?.addEventListener('click', handleSaveEditedCreatedCircle);
    document.getElementById('editCreatedCircleForm')?.addEventListener('submit', (e) => {
        e.preventDefault();
        handleSaveEditedCreatedCircle();
    });

    // 4. Patwari Assignment
    document.getElementById('assignRevenueCircle')?.removeAttribute('required');
    document.getElementById('assignPatwarCircle')?.removeAttribute('required');
    document.getElementById('assignRevenueCircle')?.addEventListener('change', onAssignRevenueCircleChange);
    document.getElementById('searchRevenueCircleInAssign')?.addEventListener('input', (e) => {
        filterDropdownOptions('assignRevenueCircle', e.target.value);
    });
    document.getElementById('assignPatwarCircle')?.addEventListener('change', onAssignPatwarCircleChange);
    document.getElementById('searchPatwarCircleInAssign')?.addEventListener('input', (e) => {
        filterDropdownOptions('assignPatwarCircle', e.target.value);
    });
    document.getElementById('assignPatwariForm')?.addEventListener('submit', handleSavePatwariAssignment);
    document.getElementById('searchAssignmentsInput')?.addEventListener('input', (e) => {
        renderAssignmentsTable(e.target.value);
    });

    // 5. Edit Mapping Modal save & live filters
    document.getElementById('editRevenueCircle')?.addEventListener('change', renderEditModalAvailableCircles);
    document.getElementById('editSearchPatwarCircleInput')?.addEventListener('input', renderEditModalAvailableCircles);
    document.getElementById('editPatwariName')?.addEventListener('input', (e) => {
        editModalPatwariName = (e.target.value || '').trim();
        renderEditModalCurrentCircles();
        renderEditModalAvailableCircles();
        if (editPendingTransfer) renderEditTransferChoicePanel();
    });
    document.getElementById('btnSaveEditedMapping')?.addEventListener('click', handleSaveEditedMapping);
    document.getElementById('editMappingForm')?.addEventListener('submit', (e) => {
        e.preventDefault();
        handleSaveEditedMapping();
    });

    // 6. Reports Generation, Statements, Open Full Page & Daily Ledger
    initializeReportDateDefaults();
    updateReportScopeVisibility();
    setupWbGovExtensionBridge();
    document.getElementById('btnUpdateReportExcel')?.addEventListener('click', handleUpdateCollectionsExcel);
    document.getElementById('wbReportScope')?.addEventListener('change', (e) => {
        const nextScope = e.target?.value || 'circle';
        updateReportScopeVisibility();
        if (nextScope === 'patwari') {
            openPatwariSelectReportModal();
        }
    });
    setupPatwariWiseReportListeners();
    document.getElementById('repStatementDistrictSelect')?.addEventListener('change', populateStatementTehsilOptions);
    document.getElementById('reportCircleSelect')?.addEventListener('change', (e) => {
        const val = e.target?.value || '';
        syncReportCirclePickerButtonText();
        if (val === '__ALL_CIRCLES__') {
            const scopeEl = document.getElementById('wbReportScope');
            if (scopeEl) scopeEl.value = 'circle';
            updateReportScopeVisibility();
            handleOpenAllCirclesAndTehsilReport();
            return;
        }
        try { localStorage.setItem(`abiana_wb_last_circle_${activeWbMode}`, val); } catch (err) {}
        if ((document.getElementById('wbReportScope')?.value || 'circle') === 'circle' && val) {
            handleGenerateReport({ silent: true });
        }
    });
    setupWbSearchablePickerListeners();
    document.getElementById('btnDeleteReportCircle')?.addEventListener('click', handleDeleteSelectedReportCircle);
    document.getElementById('btnRestoreExcludedAitCircles')?.addEventListener('click', handleRestoreExcludedAitCircles);
    document.getElementById('btnOpenAitMissingList')?.addEventListener('click', openAitMissingFromGovModal);
    document.getElementById('btnClearAitMissingList')?.addEventListener('click', handleClearAitMissingList);
    document.getElementById('aitMissingStatusFilter')?.addEventListener('change', renderAitMissingFromGovTable);
    document.getElementById('aitMissingSearchInput')?.addEventListener('input', renderAitMissingFromGovTable);
    document.getElementById('aitPersonCircle')?.addEventListener('change', () => {
        syncAitPersonCirclePickerUi();
        renderAitPersonMouzaPickerList();
    });
    document.getElementById('reportYearSelect')?.addEventListener('change', (e) => {
        try { localStorage.setItem(`abiana_wb_last_year_${activeWbMode}`, e.target.value || '2026'); } catch (err) {}
        const sc = document.getElementById('wbReportScope')?.value || 'circle';
        if (sc === 'circle' && document.getElementById('reportCircleSelect')?.value) {
            handleGenerateReport({ silent: true });
        } else if (sc === 'patwari' && selectedPatwariReportKeys.size > 0) {
            handleGeneratePatwariWiseReports({ silent: true });
        }
    });
    document.getElementById('reportSeasonSelect')?.addEventListener('change', (e) => {
        try { localStorage.setItem(`abiana_wb_last_season_${activeWbMode}`, e.target.value || 'Kharif'); } catch (err) {}
        const sc = document.getElementById('wbReportScope')?.value || 'circle';
        if (sc === 'circle' && document.getElementById('reportCircleSelect')?.value) {
            handleGenerateReport({ silent: true });
        } else if (sc === 'patwari' && selectedPatwariReportKeys.size > 0) {
            handleGeneratePatwariWiseReports({ silent: true });
        }
    });
    ['repFromDate', 'repToDate', 'repTodayDate'].forEach(id => {
        document.getElementById(id)?.addEventListener('change', () => {
            if ((document.getElementById('wbReportScope')?.value || 'circle') === 'patwari' && selectedPatwariReportKeys.size > 0) {
                handleGeneratePatwariWiseReports({ silent: true });
            }
        });
    });
    document.getElementById('btnGenerateReport')?.addEventListener('click', () => {
        const scope = document.getElementById('wbReportScope')?.value || 'circle';
        if (scope === 'tehsil' || scope === 'district') {
            handleGenerateStatement(scope);
        } else if (scope === 'patwari') {
            if (selectedPatwariReportKeys.size === 0) {
                openPatwariSelectReportModal();
            } else {
                handleGeneratePatwariWiseReports();
            }
        } else {
            handleGenerateReport();
        }
    });
    document.getElementById('btnGenerateTehsilStatement')?.addEventListener('click', () => {
        const scopeEl = document.getElementById('wbReportScope');
        if (scopeEl) scopeEl.value = 'tehsil';
        updateReportScopeVisibility();
        handleGenerateStatement('tehsil');
    });
    document.getElementById('btnGenerateDistrictStatement')?.addEventListener('click', () => {
        const scopeEl = document.getElementById('wbReportScope');
        if (scopeEl) scopeEl.value = 'district';
        updateReportScopeVisibility();
        handleGenerateStatement('district');
    });
    document.getElementById('btnOpenDailyLedgerModal')?.addEventListener('click', openDailyLedgerModal);
    document.getElementById('btnToolOpenDailyLedger')?.addEventListener('click', openDailyLedgerModal);
    document.getElementById('btnToggleAitManualCsvUpload')?.addEventListener('click', () => {
        const row = document.getElementById('wbManualExcelUploadRow');
        const btn = document.getElementById('btnToggleAitManualCsvUpload');
        if (!row) return;
        const willShow = row.classList.contains('d-none');
        row.classList.toggle('d-none', !willShow);
        if (btn) {
            btn.innerText = willShow
                ? '▲ دستی CSV / Excel اپلوڈ بند کریں'
                : '📁 یا دستی CSV / Excel اپلوڈ کریں';
        }
    });
    document.getElementById('btnSaveLedgerEntry')?.addEventListener('click', handleSaveManualLedgerEntry);
    document.getElementById('ledgerCircleSelect')?.addEventListener('change', renderDailyLedgerTable);
    document.getElementById('ledgerStampMarkPrevious')?.addEventListener('change', (e) => {
        const dtInp = document.getElementById('ledgerStampTargetDate');
        if (dtInp) {
            dtInp.disabled = Boolean(e.target?.checked);
            if (dtInp.disabled) dtInp.value = '';
        }
    });
    document.getElementById('btnApplyStampPastDates')?.addEventListener('click', handleStampPastPaymentDatesFromExcel);

    document.getElementById('reportRemissionToggle')?.addEventListener('change', () => {
        const sc = document.getElementById('wbReportScope')?.value || 'circle';
        if (sc === 'patwari') {
            if (selectedPatwariReportKeys.size > 0) handleGeneratePatwariWiseReports({ silent: true });
            return;
        }
        handleGenerateReport();
    });
    document.getElementById('btnPrintReport')?.addEventListener('click', () => {
        const cleanup = () => {
            document.body.classList.remove('printing-circle-report');
            window.removeEventListener('afterprint', cleanup);
        };
        window.addEventListener('afterprint', cleanup);
        document.body.classList.add('printing-circle-report');
        window.print();
        setTimeout(cleanup, 1200);
    });
    document.getElementById('btnOpenFullPageReport')?.addEventListener('click', handleOpenFullPageReport);
    document.getElementById('btnExportReportExcel')?.addEventListener('click', handleExportReportExcel);

    document.getElementById('btnPrintStatement')?.addEventListener('click', () => {
        const cleanup = () => {
            document.body.classList.remove('printing-statement');
            window.removeEventListener('afterprint', cleanup);
        };
        window.addEventListener('afterprint', cleanup);
        document.body.classList.add('printing-statement');
        window.print();
        setTimeout(cleanup, 1200);
    });
    document.getElementById('btnOpenFullPageStatement')?.addEventListener('click', handleOpenFullPageStatement);
    document.getElementById('btnExportStatementExcel')?.addEventListener('click', handleExportStatementExcel);

    // 7. AIT Taxpayers Upload (Single-Button Picker), Manual Add & Circle/Mouza/Total List Viewer
    document.getElementById('btnUploadAitTaxpayers')?.addEventListener('click', () => {
        const inp = document.getElementById('aitTaxpayerExcelInput');
        if (!inp) return;
        inp.value = '';
        inp.click();
    });
    document.getElementById('aitTaxpayerExcelInput')?.addEventListener('change', (e) => {
        if (e.target?.files && e.target.files.length > 0) {
            handleUploadAitTaxpayers();
        }
    });
    document.getElementById('btnOpenAddAitPerson')?.addEventListener('click', () => openAddAitPersonModal());
    document.getElementById('btnAitListManualAdd')?.addEventListener('click', () => openAddAitPersonModal());
    document.getElementById('btnClearAitTaxpayers')?.addEventListener('click', handleClearAitTaxpayers);
    document.getElementById('btnOpenAitTaxpayersList')?.addEventListener('click', () => openAitTaxpayersListModal('circle'));
    document.getElementById('btnOpenAitMouzaMatch')?.addEventListener('click', openAitMouzaMatchModal);
    bindAitMouzaMatchControlListeners();

    document.getElementById('btnAitViewCircle')?.addEventListener('click', () => setAitListViewMode('circle'));
    document.getElementById('btnAitViewMouza')?.addEventListener('click', () => setAitListViewMode('mouza'));
    document.getElementById('btnAitViewTotal')?.addEventListener('click', () => setAitListViewMode('total'));
    document.getElementById('btnAitViewDupes')?.addEventListener('click', () => setAitListViewMode('dupes'));
    document.getElementById('btnPrintAitList')?.addEventListener('click', printCurrentAitTaxpayersList);
    document.getElementById('btnExportAitListExcel')?.addEventListener('click', handleExportAitListExcel);

    document.getElementById('btnPrintAitReportPersons')?.addEventListener('click', printActiveAitReportPersons);
    document.getElementById('btnExportAitReportPersonsExcel')?.addEventListener('click', exportActiveAitReportPersonsExcel);
    document.getElementById('aitReportPersonsStatusFilter')?.addEventListener('change', renderAitReportPersonsModalBody);
    document.getElementById('aitReportPersonsSearchInput')?.addEventListener('input', renderAitReportPersonsModalBody);

    document.getElementById('aitListCircleFilter')?.addEventListener('change', () => {
        aitListPage = 1;
        populateAitListFilterDropdowns();
        renderAitTaxpayersListContent();
    });
    document.getElementById('aitListMouzaFilter')?.addEventListener('change', () => {
        aitListPage = 1;
        renderAitTaxpayersListContent();
    });
    document.getElementById('aitListSearchInput')?.addEventListener('input', () => {
        aitListPage = 1;
        renderAitTaxpayersListContent();
    });
    document.getElementById('btnAitResetFilters')?.addEventListener('click', () => {
        const cEl = document.getElementById('aitListCircleFilter');
        const mEl = document.getElementById('aitListMouzaFilter');
        const sEl = document.getElementById('aitListSearchInput');
        if (cEl) cEl.value = 'all';
        if (mEl) mEl.value = 'all';
        if (sEl) sEl.value = '';
        aitListPage = 1;
        populateAitListFilterDropdowns();
        renderAitTaxpayersListContent();
    });
    document.getElementById('btnAitPrevPage')?.addEventListener('click', () => {
        if (aitListPage > 1) {
            aitListPage--;
            renderAitTaxpayersListContent();
        }
    });
    document.getElementById('btnAitNextPage')?.addEventListener('click', () => {
        aitListPage++;
        renderAitTaxpayersListContent();
    });

    document.getElementById('btnSaveAitPerson')?.addEventListener('click', () => handleSaveAitPerson(false));
    document.getElementById('btnSaveAndAddNextAitPerson')?.addEventListener('click', () => handleSaveAitPerson(true));
    document.getElementById('aitPersonForm')?.addEventListener('submit', (e) => {
        e.preventDefault();
        handleSaveAitPerson(false);
    });
    document.getElementById('aitPersonModal')?.addEventListener('hidden.bs.modal', () => {
        pendingMissingGovSourceItem = null;
        closeAllWbSearchablePickers();
        const personModalEl = document.getElementById('aitPersonModal');
        if (personModalEl) personModalEl.style.zIndex = '';
        const listModalEl = document.getElementById('aitTaxpayersListModal');
        const repModalEl = document.getElementById('aitReportPersonsModal');
        if ((listModalEl && listModalEl.classList.contains('show')) || (repModalEl && repModalEl.classList.contains('show'))) {
            document.body.classList.add('modal-open');
        }
    });
    document.getElementById('editAitMouzaCircleSelect')?.addEventListener('change', (e) => {
        const val = String(e.target?.value || '').trim();
        const inp = document.getElementById('editAitMouzaNewCircle');
        if (inp && val) inp.value = val;
    });
    document.getElementById('btnSaveEditedAitMouza')?.addEventListener('click', handleSaveEditedAitMouza);
    document.getElementById('editAitMouzaForm')?.addEventListener('submit', (e) => {
        e.preventDefault();
        handleSaveEditedAitMouza();
    });
    document.getElementById('editAitMouzaModal')?.addEventListener('hidden.bs.modal', () => {
        const mEl = document.getElementById('editAitMouzaModal');
        if (mEl) mEl.style.zIndex = '';
        const listModalEl = document.getElementById('aitTaxpayersListModal');
        if (listModalEl && listModalEl.classList.contains('show')) {
            document.body.classList.add('modal-open');
        }
    });
    bindMoveAitMouzaListeners();

    const handleCleanDuplicatesAction = async () => {
        if (isAitMode()) {
            await cleanDuplicateUnassignedAitRecords({ saveToCloud: true, showAlert: true });
        } else {
            await cleanDuplicateAbianaMasterRecords({ saveToCloud: true, showAlert: true });
        }
    };
    document.getElementById('btnCleanAitDuplicateUnassigned')?.addEventListener('click', handleCleanDuplicatesAction);
    document.getElementById('btnCleanAitDuplicatesTop')?.addEventListener('click', handleCleanDuplicatesAction);
    document.getElementById('btnShowGovSyncDiff')?.addEventListener('click', () => {
        if (typeof toggleGovSyncDiffDetails === 'function') {
            toggleGovSyncDiffDetails(true);
        }
    });
    document.getElementById('btnCloseGovSyncDiff')?.addEventListener('click', () => {
        if (typeof toggleGovSyncDiffDetails === 'function') {
            toggleGovSyncDiffDetails(false);
        }
    });
    document.getElementById('btnRefreshAitRecon')?.addEventListener('click', async () => {
        if (!isAitMode()) return;
        const unlocked = aitTaxpayers.filter(p => p && !isAitRecordUnassigned(p) && (!p.matchLocked || !p.matchedMouzaKey));
        let newlyResolved = 0;
        if (unlocked.length > 0 && (masterMouzas.length > 0 || patwarMappings.length > 0)) {
            newlyResolved = resolveAitTaxpayerLinks(unlocked);
        }
        await syncAitMouzaTotalsToMaster([], { skipReportRefresh: true });
        if (newlyResolved > 0) {
            await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
        }
        const stmtVisible = !document.getElementById('statementContainer')?.classList.contains('d-none');
        if (stmtVisible) {
            handleGenerateStatement();
        } else if (document.getElementById('reportCircleSelect')?.value) {
            handleGenerateReport({ silent: true });
        }
        renderAitReconciliationAndDuplicatePanels();
        renderAitModalIfOpen();
        const missingCnt = currentMissingAitChallansList.length;
        const dupCnt = getAitDuplicateCnicGroups().groups.length;
        alert(`✅ ری چیک اور موضع میچنگ مکمل!\nکل AIT افراد: ${aitTaxpayers.length.toLocaleString()}\nنئے میچ شدہ ریکارڈز: ${newlyResolved.toLocaleString()}\nڈبل شناختی کارڈ (2+ PSIDs): ${dupCnt.toLocaleString()}\nماسٹر لسٹ سے غیر میچ شدہ چالان: ${missingCnt.toLocaleString()}`);
    });
    document.getElementById('aitAssignCircleSelect')?.addEventListener('change', () => {
        populateAitAssignMouzaDropdown();
    });
    document.getElementById('btnSaveMissingAitAssign')?.addEventListener('click', handleSaveMissingAitAssign);
}

// ==========================================================================
// 1. MASTER EXCEL MERGE UPLOAD MODULE (Cumulative / Non-Overwriting)
// ==========================================================================
async function handleMasterExcelUpload() {
    const input = document.getElementById('masterExcelFiles');
    const files = input ? input.files : null;
    if (!files || files.length === 0) {
        return alert("براہ کرم ایک یا زائد ایکسل فائلیں منتخب کریں!");
    }

    const progressDiv = document.getElementById('masterImportProgress');
    const progressBar = progressDiv ? progressDiv.querySelector('.progress-bar') : null;
    if (progressDiv) progressDiv.classList.remove('d-none');
    if (progressBar) progressBar.style.width = '20%';

    let aggregatedRows = [];
    for (let i = 0; i < files.length; i++) {
        const file = files[i];
        try {
            const parsed = await parseUploadedSpreadsheetFile(file);
            if (parsed.rows && parsed.rows.length > 0) {
                aggregatedRows = aggregatedRows.concat(parsed.rows);
            }
        } catch (err) {
            console.error(`Error reading file ${file.name}:`, err);
        }
    }

    if (progressBar) progressBar.style.width = '55%';

    if (aggregatedRows.length === 0) {
        if (progressDiv) progressDiv.classList.add('d-none');
        return alert("فائلوں سے کوئی درست ڈیٹا نہیں مل سکا!");
    }

    // First clean any existing duplicate masterMouzas entries so previous circles/villages are canonical
    if (masterMouzas.length > 1) {
        masterMouzas = dedupeMasterMouzasArray(masterMouzas).list;
    }

    // Build map from existing masterMouzas so previous circles are PRESERVED cleanly without whitespace/case duplicates!
    const masterMap = new Map();
    const makeMasterCanonicalKey = (c, v, y, s) =>
        `${normalizeEngKey(c)}___${normalizeEngKey(v)}___${String(y || '2025').trim()}___${normalizeEngKey(normalizeSeasonValue(s, 'Kharif'))}`;

    masterMouzas.forEach(m => {
        const key = makeMasterCanonicalKey(m.revenueCircle, m.village, m.year, m.season);
        masterMap.set(key, { ...m });
    });

    const uploadMode = activeWbMode;
    let newOrUpdatedCount = 0;
    let skippedZeroOverwrites = 0;
    let prevMasterVillage = '';
    const batchTotalsMap = new Map();
    const dirtyMasterKeys = new Set();
    let abianaMasterChallansChanged = false;
    aggregatedRows.forEach(row => {
        const division = String(getExcelField(row, ['Division', 'ڈویژن']) || "Kotadu").trim();
        const district = String(getExcelField(row, ['District', 'ضلع']) || "Muzaffargarh").trim();
        const tehsil = String(getExcelField(row, ['Tehsil', 'تحصیل']) || "Kot Adu").trim();
        const wasilBaki = String(getExcelField(row, ['WasilBaki', 'Wasil Baqi', 'واصل باقی']) || "wbnkotaddu").trim();
        const circle = String(getExcelField(row, ['RevenueCircle Name', 'RevenueCircle', 'Revenue Circle', 'Circle Name', 'Circle', 'Qanungoi', 'Kanongoi', 'ریونیو سرکل', 'قانونگوئی'])).trim();
        let village = String(getExcelField(row, ['Village', 'Village Name', 'Mouza', 'Mouza Name', 'Mauza', 'موضع', 'گاؤں'])).trim();

        if (/^-+do-+$/i.test(village) || village === '"' || village === '〃') {
            village = prevMasterVillage;
        }
        if (!village || !circle) return;
        prevMasterVillage = village;

        const rawDemand = parseExcelAmount(getExcelField(row, ['Total AIT', 'TotalAIT', 'AIT', 'AIT Amount', 'AIT Demand', 'Total Tax', 'Tax', 'Total Abiana', 'TotalAbiana', 'Abiana', 'Total Demand', 'Demand', 'Amount', 'Total', 'کل اے آئی ٹی', 'کل ٹیکس', 'کل ابیانہ', 'کل رقم']) || 0);
        const status = classifyPaymentStatus(getExcelField(row, ['Status', 'Payment Status', 'Bill Status', 'اسٹیٹس', 'حالت']) || "UNPAID");
        const year = String(getExcelField(row, ['Year', 'Assessment Year', 'سال']) || "2026").trim();
        const season = normalizeSeasonValue(getExcelField(row, ['Season', 'Crop Season', 'Fasal', 'فصل']) || "Kharif", "Kharif");
        const rawPsidVal = getExcelField(row, ['psid', 'PSID', 'PSID No', 'Challan No', 'Challan', 'challanNo', 'Bill No', 'BillNo', 'چالان نمبر']);
        const rowPsidNorm = normalizePsidKey(rawPsidVal);
        const rowPsid = isRealPsidValue(rowPsidNorm) ? rowPsidNorm : '';
        const rowPayDateRaw = getExcelField(row, ['paymentDate', 'Payment Date', 'paidDate', 'Paid Date', 'Collection Date', 'collectionDate', 'Date', 'date', 'تاریخ']);
        const rowPaymentDate = normalizeAitStoredPaymentDate(rowPayDateRaw);

        const key = makeMasterCanonicalKey(circle, village, year, season);
        if (!batchTotalsMap.has(key)) {
            batchTotalsMap.set(key, {
                division,
                district,
                tehsil,
                wasilBaki,
                revenueCircle: circle,
                village,
                totalDemand: 0,
                paidAmount: 0,
                unpaidAmount: 0,
                hasPaidRow: false,
                hasUnpaidRow: false,
                year,
                season,
                recoveryMode: uploadMode
            });
        }

        const bm = batchTotalsMap.get(key);
        bm.totalDemand += rawDemand;
        const rowIsPaid = status.includes("PAID") && !status.includes("UNPAID");
        if (rowIsPaid) {
            bm.paidAmount += rawDemand;
            bm.hasPaidRow = true;
        } else {
            bm.unpaidAmount += rawDemand;
            bm.hasUnpaidRow = true;
        }

        if (!isAitMode(uploadMode) && rowPsid) {
            if (!abianaChallanDates || typeof abianaChallanDates !== 'object') abianaChallanDates = {};
            const lKey = makeLedgerKey(circle, year, season, uploadMode);
            const prevChallan = abianaChallanDates[rowPsid];
            if (rowIsPaid) {
                const preservedDate = prevChallan && prevChallan.status === 'PAID'
                    ? (normalizeAitStoredPaymentDate(prevChallan.d) || rowPaymentDate || 'PREVIOUS')
                    : (rowPaymentDate || 'PREVIOUS');
                abianaChallanDates[rowPsid] = {
                    lKey,
                    status: 'PAID',
                    d: preservedDate,
                    a: Math.round(rawDemand || Number(prevChallan?.a) || 0)
                };
            } else {
                abianaChallanDates[rowPsid] = {
                    lKey,
                    status: 'UNPAID',
                    d: '',
                    a: Math.round(rawDemand || Number(prevChallan?.a) || 0)
                };
            }
            abianaMasterChallansChanged = true;
        }
    });

    // Merge batchTotalsMap into masterMap without ever wiping existing positive data with 0s
    batchTotalsMap.forEach((bm, key) => {
        const incomingHasAmount = (bm.totalDemand > 0) || (bm.paidAmount > 0) || (bm.unpaidAmount > 0);
        if (!masterMap.has(key)) {
            masterMap.set(key, {
                division: bm.division,
                district: bm.district,
                tehsil: bm.tehsil,
                wasilBaki: bm.wasilBaki,
                revenueCircle: bm.revenueCircle,
                village: bm.village,
                totalDemand: bm.totalDemand,
                paidAmount: bm.paidAmount,
                unpaidAmount: bm.unpaidAmount,
                year: bm.year,
                season: bm.season,
                recoveryMode: uploadMode
            });
            dirtyMasterKeys.add(key);
            newOrUpdatedCount++;
            return;
        }

        const existingM = masterMap.get(key);
        const prevDemand = Number(existingM.totalDemand) || 0;
        const prevPaid = Number(existingM.paidAmount) || 0;
        const prevUnpaid = Number(existingM.unpaidAmount) || 0;
        const existingHasAmount = (prevDemand > 0) || (prevPaid > 0) || (prevUnpaid > 0);

        if (!incomingHasAmount && existingHasAmount) {
            // Never overwrite existing saved amounts with an empty/zero batch!
            skippedZeroOverwrites++;
            return;
        }

        if (bm.hasPaidRow && !bm.hasUnpaidRow) {
            // Paid-only partial upload: preserve existing demand and never lower existing paidAmount
            existingM.totalDemand = Math.max(prevDemand, bm.totalDemand, bm.paidAmount);
            existingM.paidAmount = Math.max(prevPaid, bm.paidAmount);
            existingM.unpaidAmount = Math.max(0, existingM.totalDemand - existingM.paidAmount);
        } else if (bm.hasUnpaidRow && !bm.hasPaidRow && prevPaid > 0) {
            // Unpaid/Demand-only re-upload: preserve existing paid recovery
            existingM.totalDemand = Math.max(prevDemand, bm.totalDemand, bm.unpaidAmount);
            existingM.paidAmount = Math.max(prevPaid, existingM.totalDemand - bm.unpaidAmount);
            existingM.unpaidAmount = Math.max(0, existingM.totalDemand - existingM.paidAmount);
        } else {
            existingM.totalDemand = bm.totalDemand > 0 ? bm.totalDemand : prevDemand;
            existingM.paidAmount = bm.paidAmount;
            existingM.unpaidAmount = bm.unpaidAmount > 0 ? bm.unpaidAmount : Math.max(0, existingM.totalDemand - existingM.paidAmount);
        }
        existingM.recoveryMode = uploadMode;
        dirtyMasterKeys.add(key);
        newOrUpdatedCount++;
    });

    masterMouzas = Array.from(masterMap.values());
    if (currentUser) {
        saveUserCache(currentUser.uid, 'master_mouzas', masterMouzas, uploadMode);
        if (abianaMasterChallansChanged) {
            saveUserCache(currentUser.uid, 'abiana_challan_dates', abianaChallanDates, 'abiana');
            schedulePortalStateSync();
        }
    }

    if (progressBar) progressBar.style.width = '85%';

    // Sync ONLY new/updated records under users/{uid}/master_mouzas (existing untouched circles stay intact)
    if (currentUser) {
        const uid = currentUser.uid;
        try {
            const dirtyList = masterMouzas.filter(m => dirtyMasterKeys.has(makeMasterCanonicalKey(m.revenueCircle, m.village, m.year, m.season)));
            const chunkSize = 300;
            for (let i = 0; i < dirtyList.length; i += chunkSize) {
                const chunk = dirtyList.slice(i, i + chunkSize);
                const batch = writeBatch(db);
                chunk.forEach(m => {
                    const docId = getMasterDocId(m, uploadMode);
                    batch.set(doc(db, "users", uid, "master_mouzas", docId), {
                        ...m,
                        recoveryMode: uploadMode,
                        userId: uid,
                        updatedAt: new Date().toISOString()
                    });
                });
                await batch.commit();
            }
            if (abianaMasterChallansChanged) {
                await syncUserBackupToCloud(uploadMode);
            }
        } catch(e) {
            console.warn("Firestore sync warning:", e);
        }
    }

    if (progressBar) progressBar.style.width = '100%';
    setTimeout(() => {
        if (progressDiv) progressDiv.classList.add('d-none');
    }, 400);

    refreshAllUI();
    const modeLabel = isAitMode(uploadMode) ? 'AIT Recovery' : 'e-Abiana';
    const protectedLine = skippedZeroOverwrites > 0 ? `\nمحفوظ پرانے ریکارڈز (زیرو اوور رائٹ روکا گیا): ${skippedZeroOverwrites}` : '';
    alert(`✅ ${modeLabel} ڈیٹا کامیابی سے امپورٹ ہو گیا! پرانے سرکلز محفوظ ہیں اور نئے سرکلز شامل کر دیے گئے ہیں۔${protectedLine}\nکل محفوظ شدہ سرکلز: ${getUniqueCircles().length}\nکل موضع جات: ${masterMouzas.length}`);
}

async function handleClearMasterData() {
    const clearMode = activeWbMode;
    const modeLabel = isAitMode(clearMode) ? 'AIT Recovery' : 'e-Abiana';
    if (!confirm(`⚠️ کیا آپ واقعی ${modeLabel} ماسٹر ایکسل فہرست صاف کرنا چاہتے ہیں؟ آپ کے تشکیل شدہ پٹوار سرکلز اور پٹواریوں کی تفویض بدستور کلاؤڈ میں محفوظ رہیں گی۔`)) return;
    masterMouzas = [];
    if (activeUid) removeUserCache(activeUid, 'master_mouzas', clearMode);
    if (currentUser) {
        const uid = currentUser.uid;
        try {
            const snap = await getDocs(collection(db, "users", uid, "master_mouzas"));
            const docs = snap.docs.filter(d => isDocForMode(d.id, d.data(), clearMode));
            for (let i = 0; i < docs.length; i += 300) {
                const batch = writeBatch(db);
                docs.slice(i, i + 300).forEach(d => batch.delete(d.ref));
                await batch.commit();
            }
        } catch (e) {
            console.warn("Clear master_mouzas warning:", e);
        }
    }
    refreshAllUI();
    alert(`${modeLabel} ماسٹر ایکسل فہرست صاف کر دی گئی۔ پٹوار سرکلز اور پٹواری ریکارڈ محفوظ ہیں۔`);
}

// ==========================================================================
// 2. CASCADING HIERARCHY FILTERING (District -> Tehsil -> Kanongoi Circle)
// ==========================================================================
function getUniqueDistricts() {
    return Array.from(new Set(masterMouzas.map(m => m.district || "Muzaffargarh"))).filter(Boolean).sort();
}

function getTehsilsForDistrict(dist) {
    const filtered = (dist === "all") ? masterMouzas : masterMouzas.filter(m => (m.district || "Muzaffargarh") === dist);
    return Array.from(new Set(filtered.map(m => m.tehsil || "Kot Adu"))).filter(Boolean).sort();
}

function getCirclesForTehsil(dist, teh) {
    let filtered = masterMouzas;
    if (dist !== "all") filtered = filtered.filter(m => (m.district || "Muzaffargarh") === dist);
    if (teh !== "all") filtered = filtered.filter(m => (m.tehsil || "Kot Adu") === teh);
    return Array.from(new Set(filtered.map(m => m.revenueCircle))).filter(Boolean).sort();
}

function populateHierarchyFilters() {
    const distSelect = document.getElementById('filterDistrict');
    const tehSelect = document.getElementById('filterTehsil');
    const circSelect = document.getElementById('filterRevenueCircle');
    if (!distSelect || !tehSelect || !circSelect) return;

    const prevDist = distSelect.value || 'all';
    const prevTeh = tehSelect.value || 'all';
    const prevCircle = circSelect.value || 'all';

    const districts = getUniqueDistricts();
    distSelect.innerHTML = '<option value="all">تمام اضلاع (All Districts)</option>' +
        districts.map(d => `<option value="${d}">${toUrduName(d)} (${d})</option>`).join('');

    if (prevDist !== 'all' && districts.includes(prevDist)) {
        distSelect.value = prevDist;
    }

    onFilterDistrictChange();

    if (prevTeh !== 'all' && Array.from(tehSelect.options).some(o => o.value === prevTeh)) {
        tehSelect.value = prevTeh;
        onFilterTehsilChange();
    }

    if (prevCircle !== 'all' && Array.from(circSelect.options).some(o => o.value === prevCircle)) {
        circSelect.value = prevCircle;
        renderMasterMouzasTable();
    }
}

function onFilterDistrictChange() {
    const dist = document.getElementById('filterDistrict')?.value || "all";
    const tehSelect = document.getElementById('filterTehsil');
    if (!tehSelect) return;

    const tehsils = getTehsilsForDistrict(dist);
    tehSelect.innerHTML = '<option value="all">تمام تحصیلیں (All Tehsils)</option>' +
        tehsils.map(t => `<option value="${t}">${toUrduName(t)} (${t})</option>`).join('');

    onFilterTehsilChange();
}

function onFilterTehsilChange() {
    const dist = document.getElementById('filterDistrict')?.value || "all";
    const teh = document.getElementById('filterTehsil')?.value || "all";
    const circSelect = document.getElementById('filterRevenueCircle');
    if (!circSelect) return;

    const circles = getCirclesForTehsil(dist, teh);
    circSelect.innerHTML = '<option value="all">تمام ریونیو سرکلز (All Circles)</option>' +
        circles.map(c => `<option value="${c}">${toUrduName(c)} (${c})</option>`).join('');

    renderMasterMouzasTable();
}

function onFilterCircleChange() {
    renderMasterMouzasTable();
}

function applyMouzaDirLangButtons() {
    const btnEng = document.getElementById('btnLangEng');
    const btnUrdu = document.getElementById('btnLangUrdu');
    if (!btnEng || !btnUrdu) return;
    if (mouzaDirLang === 'urdu') {
        btnUrdu.className = 'btn btn-primary fw-bold';
        btnEng.className = 'btn btn-outline-primary fw-bold';
    } else {
        btnEng.className = 'btn btn-primary fw-bold';
        btnUrdu.className = 'btn btn-outline-primary fw-bold';
    }
}

function setMouzaDirLang(lang) {
    mouzaDirLang = (lang === 'urdu') ? 'urdu' : 'eng';
    localStorage.setItem('abiana_mouza_dir_lang', mouzaDirLang);
    applyMouzaDirLangButtons();
    renderMasterMouzasTable();
}

function getUniqueMouzaEntries() {
    const seen = new Set();
    const result = [];
    masterMouzas.forEach((m, masterIdx) => {
        const k = `${normalizeEngKey(m.revenueCircle)}___${normalizeEngKey(m.village)}`;
        if (!seen.has(k)) {
            seen.add(k);
            result.push({ m, masterIdx });
        }
    });
    return result;
}

function getUniqueVillagesInCircle(revCircle) {
    const normC = normalizeEngKey(revCircle);
    const seen = new Set();
    const result = [];
    masterMouzas.forEach(m => {
        if (normalizeEngKey(m.revenueCircle) !== normC) return;
        const nv = normalizeEngKey(m.village);
        if (!seen.has(nv)) {
            seen.add(nv);
            result.push(m);
        }
    });
    return result;
}

function renderMasterMouzasTable() {
    const tbody = document.getElementById('masterMouzasTableBody');
    const countBadge = document.getElementById('filteredMouzasCount');
    if (!tbody) return;

    const dist = document.getElementById('filterDistrict')?.value || "all";
    const teh = document.getElementById('filterTehsil')?.value || "all";
    const circle = document.getElementById('filterRevenueCircle')?.value || "all";
    const searchTerm = (document.getElementById('searchMasterMouzasInput')?.value || "").toLowerCase().trim();

    const delCircleBtn = document.getElementById('btnDeleteSelectedMasterCircle');
    if (delCircleBtn) {
        delCircleBtn.classList.toggle('d-none', !circle || circle === 'all');
    }

    let list = getUniqueMouzaEntries();
    if (dist !== "all") list = list.filter(x => (x.m.district || "Muzaffargarh") === dist);
    if (teh !== "all") list = list.filter(x => (x.m.tehsil || "Kot Adu") === teh);
    if (circle !== "all") list = list.filter(x => x.m.revenueCircle === circle);

    if (searchTerm) {
        list = list.filter(({ m }) => {
            const uVillage = getMouzaUrduName(m).toLowerCase();
            const uCircle = toUrduName(m.revenueCircle).toLowerCase();
            const uDist = toUrduName(m.district || "Muzaffargarh").toLowerCase();
            const uTeh = toUrduName(m.tehsil || "Kot Adu").toLowerCase();
            const assignedMap = patwarMappings.find(map => map.revenueCircle === m.revenueCircle && map.mouzas.includes(m.village));
            const assignedCircle = patwarCircles.find(c => c.revenueCircle === m.revenueCircle && c.mouzas.includes(m.village));
            const hay = [
                m.village, uVillage,
                m.revenueCircle, uCircle,
                m.district, uDist,
                m.tehsil, uTeh,
                assignedMap ? `${assignedMap.patwariName} ${assignedMap.patwarCircle}` : '',
                assignedCircle ? assignedCircle.circleName : ''
            ].join(' ').toLowerCase();
            return hay.includes(searchTerm);
        });
    }

    if (countBadge) countBadge.innerText = `${list.length} موضع جات`;

    if (list.length === 0) {
        tbody.innerHTML = `<tr><td colspan="8" class="text-center py-4 text-muted">کوئی موضع موجود نہیں ہے۔ اوپر سے ایکسل فائل امپورٹ کریں۔</td></tr>`;
        return;
    }

    const isUrduMode = (mouzaDirLang === 'urdu');

    tbody.innerHTML = list.map(({ m, masterIdx }, idx) => {
        const assignedMap = patwarMappings.find(map => map.revenueCircle === m.revenueCircle && map.mouzas.includes(m.village));
        const assignedCircle = patwarCircles.find(c => c.revenueCircle === m.revenueCircle && c.mouzas.includes(m.village));

        let statusBadge = `<span class="badge bg-secondary-subtle text-secondary border">غیر تفویض شدہ</span>`;
        if (assignedMap) {
            statusBadge = `<span class="badge bg-success-subtle text-success border border-success">✓ ${assignedMap.patwariName} (${assignedMap.patwarCircle})</span>`;
        } else if (assignedCircle) {
            statusBadge = `<span class="badge bg-info-subtle text-info border border-info">${assignedCircle.circleName} (پٹواری باقی ہے)</span>`;
        }

        const distVal = m.district || 'Muzaffargarh';
        const tehVal = m.tehsil || 'Kot Adu';

        const distDisp = isUrduMode ? toUrduName(distVal, m.districtUrdu) : distVal;
        const tehDisp = isUrduMode ? toUrduName(tehVal, m.tehsilUrdu) : tehVal;
        const circleDisp = isUrduMode ? toUrduName(m.revenueCircle, m.revenueCircleUrdu) : m.revenueCircle;
        const urduVillage = getMouzaUrduName(m);

        return `
            <tr>
                <td>${idx + 1}</td>
                <td>${distDisp}</td>
                <td>${tehDisp}</td>
                <td class="fw-bold">${circleDisp}</td>
                <td class="fw-bold text-dark" dir="ltr">${m.village}</td>
                <td class="fw-bold text-primary">${urduVillage}</td>
                <td>${statusBadge}</td>
                <td>
                    <div class="d-inline-flex gap-1 justify-content-center align-items-center">
                        <button type="button" class="btn btn-sm btn-outline-primary py-0 px-2 fw-bold" onclick="window.openEditMasterMouzaModal(${masterIdx})" title="ترمیم (Edit)">
                            ✏️
                        </button>
                        <button type="button" class="btn btn-sm btn-outline-danger py-0 px-2 fw-bold" onclick="window.deleteMasterMouza(${masterIdx})" title="حذف کریں (Delete)">
                            🗑️
                        </button>
                    </div>
                </td>
            </tr>
        `;
    }).join('');
}

window.openEditMasterMouzaModal = (masterIdx) => {
    const m = masterMouzas[masterIdx];
    if (!m) return;

    const distVal = m.district || 'Muzaffargarh';
    const tehVal = m.tehsil || 'Kot Adu';
    const circVal = m.revenueCircle || '';
    const vilVal = m.village || '';

    currentEditingMasterIndex = masterIdx;
    document.getElementById('editMouzaDistrict').value = distVal;
    const distUrduEl = document.getElementById('editMouzaDistrictUrdu');
    if (distUrduEl) distUrduEl.value = toUrduName(distVal, m.districtUrdu);

    document.getElementById('editMouzaTehsil').value = tehVal;
    const tehUrduEl = document.getElementById('editMouzaTehsilUrdu');
    if (tehUrduEl) tehUrduEl.value = toUrduName(tehVal, m.tehsilUrdu);

    document.getElementById('editMouzaCircle').value = circVal;
    const circUrduEl = document.getElementById('editMouzaCircleUrdu');
    if (circUrduEl) circUrduEl.value = toUrduName(circVal, m.revenueCircleUrdu);

    document.getElementById('editMouzaVillage').value = vilVal;
    document.getElementById('editMouzaUrdu').value = getMouzaUrduName(m);

    const modalEl = document.getElementById('editMasterMouzaModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        const modal = window.bootstrap.Modal.getOrCreateInstance(modalEl);
        modal.show();
    }
};

async function handleSaveEditedMasterMouza() {
    if (currentEditingMasterIndex < 0 || !masterMouzas[currentEditingMasterIndex]) return;
    const m = masterMouzas[currentEditingMasterIndex];

    const newDistrict = (document.getElementById('editMouzaDistrict')?.value || '').trim();
    const newDistrictUrdu = (document.getElementById('editMouzaDistrictUrdu')?.value || '').trim();
    const newTehsil = (document.getElementById('editMouzaTehsil')?.value || '').trim();
    const newTehsilUrdu = (document.getElementById('editMouzaTehsilUrdu')?.value || '').trim();
    const newCircle = (document.getElementById('editMouzaCircle')?.value || '').trim();
    const newCircleUrdu = (document.getElementById('editMouzaCircleUrdu')?.value || '').trim();
    const newVillage = (document.getElementById('editMouzaVillage')?.value || '').trim();
    const newUrdu = (document.getElementById('editMouzaUrdu')?.value || '').trim();

    if (!newDistrict || !newTehsil || !newCircle || !newVillage) {
        return alert("ضلع، تحصیل، ریونیو سرکل اور نام موضع لازمی ہیں!");
    }

    const oldCircle = m.revenueCircle;
    const oldVillage = m.village;
    const editMode = activeWbMode;

    // Save Urdu overrides for District, Tehsil, Revenue Circle, and Mouza
    let overridesUpdated = false;
    if (newDistrictUrdu) {
        urduOverrides[newDistrict.toLowerCase()] = newDistrictUrdu;
        overridesUpdated = true;
    }
    if (newTehsilUrdu) {
        urduOverrides[newTehsil.toLowerCase()] = newTehsilUrdu;
        overridesUpdated = true;
    }
    if (newCircleUrdu) {
        urduOverrides[newCircle.toLowerCase()] = newCircleUrdu;
        overridesUpdated = true;
    }
    if (newUrdu) {
        urduOverrides[newVillage.toLowerCase()] = newUrdu;
        overridesUpdated = true;
    }
    if (overridesUpdated && activeUid) {
        saveUserCache(activeUid, 'urdu_overrides', urduOverrides, editMode);
    }

    // Update all annual records matching this (oldCircle, oldVillage) while preserving Demand/Paid/Unpaid/Year/Season
    const matchingRecords = masterMouzas.filter(rec =>
        normalizeEngKey(rec.revenueCircle) === normalizeEngKey(oldCircle) &&
        normalizeEngKey(rec.village) === normalizeEngKey(oldVillage)
    );
    const targetsToUpdate = matchingRecords.length > 0 ? matchingRecords : [m];
    const firestoreChanges = [];

    targetsToUpdate.forEach(rec => {
        const oldDocId = getMasterDocId(rec, editMode);
        rec.district = newDistrict;
        rec.tehsil = newTehsil;
        rec.revenueCircle = newCircle;
        rec.village = newVillage;
        if (newDistrictUrdu) rec.districtUrdu = newDistrictUrdu;
        else delete rec.districtUrdu;
        if (newTehsilUrdu) rec.tehsilUrdu = newTehsilUrdu;
        else delete rec.tehsilUrdu;
        if (newCircleUrdu) rec.revenueCircleUrdu = newCircleUrdu;
        else delete rec.revenueCircleUrdu;
        if (newUrdu) rec.urduName = newUrdu;
        else delete rec.urduName;
        rec.recoveryMode = editMode;
        const newDocId = getMasterDocId(rec, editMode);
        firestoreChanges.push({ rec, oldDocId, newDocId });
    });

    // Update linked Patwar Circles & Mappings if village or circle name was edited
    if (oldCircle !== newCircle || oldVillage !== newVillage) {
        let circlesChanged = false;
        patwarCircles.forEach(c => {
            if (c.revenueCircle === oldCircle) {
                if (c.centralMouza === oldVillage) {
                    c.centralMouza = newVillage;
                    c.circleName = `پٹوار سرکل ${getMouzaUrduName(m)}`;
                }
                if (Array.isArray(c.mouzas) && c.mouzas.includes(oldVillage)) {
                    c.mouzas = c.mouzas.map(v => v === oldVillage ? newVillage : v);
                    if (oldCircle !== newCircle) c.revenueCircle = newCircle;
                    circlesChanged = true;
                }
            }
        });
        if (circlesChanged) {
            if (activeUid) saveUserCache(activeUid, 'patwar_circles', patwarCircles, editMode);
            patwarCircles.filter(c => c.revenueCircle === newCircle || c.revenueCircle === oldCircle)
                .forEach(c => savePatwarCircleToCloud(c, editMode));
        }

        let mapsChanged = false;
        patwarMappings.forEach(map => {
            if (map.revenueCircle === oldCircle && Array.isArray(map.mouzas) && map.mouzas.includes(oldVillage)) {
                map.mouzas = map.mouzas.map(v => v === oldVillage ? newVillage : v);
                if (oldCircle !== newCircle) map.revenueCircle = newCircle;
                mapsChanged = true;
            }
        });
        if (mapsChanged) {
            if (activeUid) saveUserCache(activeUid, 'patwari_assignments', patwarMappings, editMode);
            patwarMappings.filter(map => map.revenueCircle === newCircle || map.revenueCircle === oldCircle)
                .forEach(map => savePatwarMappingToCloud(map, editMode));
        }
    }

    if (activeUid) saveUserCache(activeUid, 'master_mouzas', masterMouzas, editMode);

    if (currentUser) {
        const uid = currentUser.uid;
        try {
            for (const ch of firestoreChanges) {
                if (ch.oldDocId !== ch.newDocId) {
                    await deleteDoc(doc(db, "users", uid, "master_mouzas", ch.oldDocId)).catch(() => {});
                }
                await setDoc(doc(db, "users", uid, "master_mouzas", ch.newDocId), {
                    ...ch.rec,
                    recoveryMode: editMode,
                    userId: uid,
                    updatedAt: new Date().toISOString()
                });
            }
            await syncUserBackupToCloud(editMode);
        } catch (err) {
            console.warn("Firestore master mouza update warning:", err);
        }
    }

    const modalEl = document.getElementById('editMasterMouzaModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        const modal = window.bootstrap.Modal.getInstance(modalEl);
        if (modal) modal.hide();
    }

    currentEditingMasterIndex = -1;
    refreshAllUI();
    alert("✅ موضع، ضلع، تحصیل اور ریونیو سرکل کا ریکارڈ (مع اردو نام) کامیابی سے اپڈیٹ ہو گیا!");
}

window.deleteMasterMouza = async (masterIdx) => {
    const m = masterMouzas[masterIdx];
    if (!m) return;

    const delMode = activeWbMode;
    const modeLabel = isAitMode(delMode) ? 'AIT Recovery' : 'e-Abiana';
    const urduDisp = getMouzaUrduName(m);
    const normCircle = normalizeEngKey(m.revenueCircle);
    const normVillage = normalizeEngKey(m.village);

    if (!confirm(`⚠️ کیا آپ واقعی موضع "${m.village}" (${urduDisp}) — سرکل "${m.revenueCircle}" کو ${modeLabel} سے حذف (Delete) کرنا چاہتے ہیں؟`)) {
        return;
    }

    const removedRecords = masterMouzas.filter(rec =>
        normalizeEngKey(rec.revenueCircle) === normCircle &&
        normalizeEngKey(rec.village) === normVillage
    );
    const targetsToDelete = removedRecords.length > 0 ? removedRecords : [m];

    masterMouzas = masterMouzas.filter(rec =>
        !(normalizeEngKey(rec.revenueCircle) === normCircle && normalizeEngKey(rec.village) === normVillage)
    );

    if (activeUid) saveUserCache(activeUid, 'master_mouzas', masterMouzas, delMode);

    // Clean up deleted mouza from Patwar Circles in this Revenue Circle
    const updatedCirclesToSave = [];
    const emptiedCircleIds = [];
    let circlesModified = false;
    patwarCircles = patwarCircles.reduce((acc, c) => {
        if (normalizeEngKey(c.revenueCircle) === normCircle && Array.isArray(c.mouzas)) {
            const hadVillage = c.mouzas.some(v => normalizeEngKey(v) === normVillage);
            if (hadVillage) {
                circlesModified = true;
                const remaining = c.mouzas.filter(v => normalizeEngKey(v) !== normVillage);
                if (remaining.length === 0) {
                    if (c.id) emptiedCircleIds.push(c.id);
                    return acc;
                }
                c.mouzas = remaining;
                if (normalizeEngKey(c.centralMouza) === normVillage) {
                    c.centralMouza = remaining[0];
                    c.circleName = `پٹوار سرکل ${toUrduName(remaining[0])}`;
                }
                updatedCirclesToSave.push(c);
            }
        }
        acc.push(c);
        return acc;
    }, []);
    if (circlesModified && activeUid) {
        saveUserCache(activeUid, 'patwar_circles', patwarCircles, delMode);
    }

    // Clean up deleted mouza from Patwari Assignments in this Revenue Circle
    const updatedMappingsToSave = [];
    const emptiedMappingIds = [];
    let mappingsModified = false;
    patwarMappings = patwarMappings.reduce((acc, map) => {
        if (normalizeEngKey(map.revenueCircle) === normCircle && Array.isArray(map.mouzas)) {
            const hadVillage = map.mouzas.some(v => normalizeEngKey(v) === normVillage);
            if (hadVillage) {
                mappingsModified = true;
                const remaining = map.mouzas.filter(v => normalizeEngKey(v) !== normVillage);
                if (remaining.length === 0 || emptiedCircleIds.includes(map.circleId)) {
                    if (map.id) emptiedMappingIds.push(map.id);
                    return acc;
                }
                map.mouzas = remaining;
                updatedMappingsToSave.push(map);
            }
        } else if (map.circleId && emptiedCircleIds.includes(map.circleId)) {
            mappingsModified = true;
            if (map.id) emptiedMappingIds.push(map.id);
            return acc;
        }
        acc.push(map);
        return acc;
    }, []);
    if (mappingsModified && activeUid) {
        saveUserCache(activeUid, 'patwari_assignments', patwarMappings, delMode);
    }

    refreshAllUI();

    if (currentUser) {
        const uid = currentUser.uid;
        setCloudStatus("Saving... 🟡");
        try {
            const docIds = Array.from(new Set(targetsToDelete.map(rec => getMasterDocId(rec, delMode))));
            for (let i = 0; i < docIds.length; i += 300) {
                const batch = writeBatch(db);
                docIds.slice(i, i + 300).forEach(docId => {
                    batch.delete(doc(db, "users", uid, "master_mouzas", docId));
                });
                await batch.commit();
            }
            for (const c of updatedCirclesToSave) {
                await savePatwarCircleToCloud(c, delMode);
            }
            for (const cid of emptiedCircleIds) {
                await deletePatwarCircleFromCloud(cid, delMode);
            }
            for (const map of updatedMappingsToSave) {
                await savePatwarMappingToCloud(map, delMode);
            }
            for (const mid of emptiedMappingIds) {
                await deletePatwarMappingFromCloud(mid, delMode);
            }
            await syncUserBackupToCloud(delMode);
        } catch (err) {
            console.warn("Firestore master mouza delete warning:", err);
        }
        setCloudStatus("Cloud Synced 🟢");
    }
};

window.deleteMasterCircle = async (circleName) => {
    const targetCircle = String(circleName || '').trim();
    if (!targetCircle || targetCircle === 'all' || targetCircle === '__ALL_CIRCLES__') return;

    const delMode = activeWbMode;
    const aitActive = isAitMode(delMode);
    const modeLabel = aitActive ? 'AIT Recovery' : 'e-Abiana';
    const normCircle = normalizeEngKey(targetCircle);
    const matchingRecords = masterMouzas.filter(rec => normalizeEngKey(rec.revenueCircle) === normCircle);
    const removedCircleIds = patwarCircles
        .filter(c => normalizeEngKey(c.revenueCircle) === normCircle && c.id)
        .map(c => c.id);
    const removedMappingIds = patwarMappings
        .filter(map => normalizeEngKey(map.revenueCircle) === normCircle && map.id)
        .map(map => map.id);
    const matchingAitPersons = aitActive
        ? aitTaxpayers.filter(p => p && (normalizeEngKey(p.circle) === normCircle || normalizeEngKey(p.matchedCircle) === normCircle))
        : [];

    if (matchingRecords.length === 0 && removedCircleIds.length === 0 && removedMappingIds.length === 0 && matchingAitPersons.length === 0) {
        return;
    }

    const uniqueVillageCount = new Set(matchingRecords.map(r => normalizeEngKey(r.village))).size;
    const circleUrduDisp = toUrduName(targetCircle, matchingRecords.find(r => r.revenueCircleUrdu)?.revenueCircleUrdu || '');
    const aitLine = aitActive && matchingAitPersons.length > 0 ? `\n• AIT افراد: ${matchingAitPersons.length.toLocaleString()}` : '';

    if (!confirm(`⚠️ کیا آپ واقعی پورا ریونیو سرکل / قانونگوئی "${circleUrduDisp} (${targetCircle})" کو ${modeLabel} سے مکمل حذف کرنا چاہتے ہیں؟\n\nحذف ہونے والا ڈیٹا:\n• موضع جات: ${uniqueVillageCount.toLocaleString()}\n• پٹوار سرکل / تفویض: ${removedCircleIds.length} / ${removedMappingIds.length}${aitLine}`)) {
        return;
    }

    masterMouzas = masterMouzas.filter(rec => normalizeEngKey(rec.revenueCircle) !== normCircle);
    if (activeUid) saveUserCache(activeUid, 'master_mouzas', masterMouzas, delMode);

    patwarCircles = patwarCircles.filter(c => normalizeEngKey(c.revenueCircle) !== normCircle);
    if (activeUid) saveUserCache(activeUid, 'patwar_circles', patwarCircles, delMode);

    patwarMappings = patwarMappings.filter(map => normalizeEngKey(map.revenueCircle) !== normCircle);
    if (activeUid) saveUserCache(activeUid, 'patwari_assignments', patwarMappings, delMode);

    if (aitActive && matchingAitPersons.length > 0) {
        aitTaxpayers = aitTaxpayers.filter(p => !(p && (normalizeEngKey(p.circle) === normCircle || normalizeEngKey(p.matchedCircle) === normCircle)));
    }

    const ledgerPrefix = `${normCircle}___`;
    let ledgerPruned = false;
    Object.keys(dailyRecoveryLedger || {}).forEach(k => {
        if (k.startsWith(ledgerPrefix)) {
            delete dailyRecoveryLedger[k];
            ledgerPruned = true;
        }
    });
    if (ledgerPruned && activeUid) {
        saveUserCache(activeUid, 'daily_ledger', dailyRecoveryLedger, delMode);
    }

    const filterCircleEl = document.getElementById('filterRevenueCircle');
    if (filterCircleEl && normalizeEngKey(filterCircleEl.value) === normCircle) {
        filterCircleEl.value = 'all';
    }
    const repCircleEl = document.getElementById('reportCircleSelect');
    if (repCircleEl && normalizeEngKey(repCircleEl.value) === normCircle) {
        repCircleEl.value = '';
        try { localStorage.removeItem(`abiana_wb_last_circle_${delMode}`); } catch (err) {}
    }

    refreshAllUI();
    if (repCircleEl) {
        if (repCircleEl.value && repCircleEl.value !== '__ALL_CIRCLES__') {
            handleGenerateReport({ silent: true });
        } else {
            const tbody = document.getElementById('reportTableBody');
            const tfoot = document.getElementById('reportTableFoot');
            if (tbody) tbody.innerHTML = '<tr><td colspan="9" class="text-center py-4 text-muted">رپورٹ دیکھنے کے لیے اوپر سے قانونگوئی / ریونیو سرکل منتخب کریں۔</td></tr>';
            if (tfoot) tfoot.innerHTML = '';
        }
    }
    if (aitActive && typeof renderAitReconciliationAndDuplicatePanels === 'function') {
        renderAitReconciliationAndDuplicatePanels();
    }

    if (currentUser) {
        const uid = currentUser.uid;
        setCloudStatus("Saving... 🟡");
        try {
            const docIds = Array.from(new Set(matchingRecords.map(rec => getMasterDocId(rec, delMode))));
            for (let i = 0; i < docIds.length; i += 300) {
                const batch = writeBatch(db);
                docIds.slice(i, i + 300).forEach(docId => {
                    batch.delete(doc(db, "users", uid, "master_mouzas", docId));
                });
                await batch.commit();
            }
            for (const cid of removedCircleIds) {
                await deletePatwarCircleFromCloud(cid, delMode);
            }
            for (const mid of removedMappingIds) {
                await deletePatwarMappingFromCloud(mid, delMode);
            }
            if (aitActive && matchingAitPersons.length > 0) {
                await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true, keepCloudSavingStatus: true });
            }
            await syncUserBackupToCloud(delMode);
        } catch (err) {
            console.warn("Firestore master circle delete warning:", err);
        }
        setCloudStatus("Cloud Synced 🟢");
    } else if (aitActive && matchingAitPersons.length > 0) {
        await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
    }
};

function closeAllWbSearchablePickers(exceptMenuId = '') {
    [
        { menuId: 'reportCirclePickerMenu', btnId: 'reportCirclePickerBtn' },
        { menuId: 'aitPersonCirclePickerMenu', btnId: 'aitPersonCirclePickerBtn' },
        { menuId: 'aitPersonMouzaPickerMenu', btnId: 'aitPersonMouzaPickerBtn' }
    ].forEach(({ menuId, btnId }) => {
        if (exceptMenuId && menuId === exceptMenuId) return;
        const menuEl = document.getElementById(menuId);
        const btnEl = document.getElementById(btnId);
        if (menuEl) menuEl.classList.add('d-none');
        if (btnEl) btnEl.setAttribute('aria-expanded', 'false');
    });
}

function getExcludedAitCircleDisplayName(normCircle) {
    const nk = normalizeEngKey(normCircle);
    let found = '';
    for (const m of (masterMouzas || [])) {
        if (m && m.revenueCircle && normalizeEngKey(m.revenueCircle) === nk) {
            found = m.revenueCircle;
            break;
        }
    }
    if (!found) {
        for (const map of (patwarMappings || [])) {
            if (map && map.revenueCircle && normalizeEngKey(map.revenueCircle) === nk) {
                found = map.revenueCircle;
                break;
            }
        }
    }
    if (!found) {
        for (const pc of (patwarCircles || [])) {
            if (pc && pc.revenueCircle && normalizeEngKey(pc.revenueCircle) === nk) {
                found = pc.revenueCircle;
                break;
            }
        }
    }
    if (!found) {
        for (const p of (aitTaxpayers || [])) {
            const c = (p && (p.matchedCircle || p.circle)) || '';
            if (c && normalizeEngKey(c) === nk) {
                found = c;
                break;
            }
        }
    }
    const rawName = found || normCircle;
    const urduName = toUrduName(rawName);
    const label = (urduName && urduName.toLowerCase() !== rawName.toLowerCase())
        ? `${urduName} (${rawName})`
        : (urduName || rawName);
    return {
        normKey: nk,
        rawName,
        urduName,
        label,
        searchText: `${rawName} ${urduName} ${normalizeUrduMatchKey(urduName)} ${nk}`.toLowerCase()
    };
}

function syncReportCirclePickerButtonText() {
    const rSelect = document.getElementById('reportCircleSelect');
    const labelEl = document.getElementById('reportCirclePickerLabel');
    if (!rSelect || !labelEl) return;
    const val = (rSelect.value || '').trim();
    if (!val) {
        labelEl.innerText = '-- ریونیو سرکل منتخب کریں --';
        labelEl.classList.add('text-muted');
    } else if (val === '__ALL_CIRCLES__') {
        labelEl.innerText = '📚 تمام قانونگوئیاں + تحصیل رپورٹ (All Qanungoi + Tehsil)';
        labelEl.classList.remove('text-muted');
    } else {
        const u = toUrduName(val);
        labelEl.innerText = (u && u.toLowerCase() !== val.toLowerCase()) ? `${u} (${val})` : (u || val);
        labelEl.classList.remove('text-muted');
    }
}

function renderReportCirclePickerMenu() {
    const listEl = document.getElementById('reportCirclePickerList');
    const rSelect = document.getElementById('reportCircleSelect');
    if (!listEl) return;

    const aitActive = isAitMode();
    const reportCircles = aitActive ? getAitReportCircles() : getUniqueCircles();
    const curVal = (rSelect?.value || '').trim();
    const rawQuery = (document.getElementById('reportCirclePickerSearch')?.value || '').trim().toLowerCase();
    const urduQuery = normalizeUrduMatchKey(rawQuery);
    const matchesQuery = (text) => {
        if (!rawQuery) return true;
        const t = String(text || '').toLowerCase();
        return t.includes(rawQuery) || (urduQuery && normalizeUrduMatchKey(t).includes(urduQuery));
    };

    const parts = [];
    if (reportCircles.length > 0 && (!rawQuery || matchesQuery('تمام قانونگوئیاں تحصیل رپورٹ all qanungoi tehsil'))) {
        const allSelected = curVal === '__ALL_CIRCLES__' ? ' is-selected' : '';
        parts.push(`
            <div class="list-group-item wb-searchable-picker-item d-flex align-items-center justify-content-between gap-2${allSelected}" data-select-report-circle="__ALL_CIRCLES__">
                <span class="fw-bold text-primary text-truncate">📚 تمام قانونگوئیاں + تحصیل رپورٹ (All Qanungoi + Tehsil)</span>
            </div>
        `);
    }

    const filteredActive = reportCircles.filter(c => {
        const u = toUrduName(c);
        return matchesQuery(`${c} ${u}`);
    });

    if (filteredActive.length > 0) {
        filteredActive.forEach(c => {
            const u = toUrduName(c);
            const disp = (u && u.toLowerCase() !== c.toLowerCase()) ? `${u} (${c})` : (u || c);
            const isSel = curVal === c ? ' is-selected' : '';
            const delBtnHtml = aitActive
                ? `<button type="button" class="btn btn-outline-danger btn-sm fw-bold px-2 py-0 flex-shrink-0" data-delete-report-circle="${escHtml(c)}" title="صرف AIT رپورٹ فہرست سے حذف کریں">🗑️ حذف</button>`
                : '';
            parts.push(`
                <div class="list-group-item wb-searchable-picker-item d-flex align-items-center justify-content-between gap-2${isSel}" data-select-report-circle="${escHtml(c)}">
                    <span class="fw-bold text-truncate">${escHtml(disp)}</span>
                    ${delBtnHtml}
                </div>
            `);
        });
    } else if (!rawQuery) {
        parts.push('<div class="p-3 text-center text-muted small fw-bold">کوئی ریونیو سرکل موجود نہیں۔ اوپر "➕ Add" بٹن سے شامل کریں۔</div>');
    }

    if (aitActive && Array.isArray(aitExcludedCircles) && aitExcludedCircles.length > 0) {
        const excludedItems = aitExcludedCircles
            .map(nk => getExcludedAitCircleDisplayName(nk))
            .filter(ex => matchesQuery(`${ex.label} ${ex.searchText}`));
        if (excludedItems.length > 0) {
            const restoreAllBtn = excludedItems.length > 1
                ? `<button type="button" class="btn btn-link btn-sm p-0 fw-bold text-primary text-decoration-none" data-restore-all-report-circles="1">♻️ سب بحال کریں</button>`
                : '';
            parts.push(`
                <div class="px-2 py-1 bg-body-secondary border-top border-bottom d-flex align-items-center justify-content-between small fw-bold text-secondary">
                    <span>حذف شدہ سرکلز (دوبارہ شامل کریں):</span>
                    ${restoreAllBtn}
                </div>
            `);
            excludedItems.forEach(ex => {
                parts.push(`
                    <div class="list-group-item d-flex align-items-center justify-content-between gap-2 py-1 px-2 bg-body-tertiary">
                        <span class="small text-muted text-decoration-line-through fw-semibold text-truncate">${escHtml(ex.label)}</span>
                        <button type="button" class="btn btn-outline-success btn-sm fw-bold px-2 py-0 flex-shrink-0" data-restore-report-circle="${escHtml(ex.normKey)}" title="اس سرکل کو دوبارہ AIT فہرست میں شامل کریں">➕ Add</button>
                    </div>
                `);
            });
        }
    }

    if (parts.length === 0) {
        parts.push('<div class="p-3 text-center text-muted small fw-bold">تلاش کے مطابق کوئی سرکل نہیں ملا۔</div>');
    }

    listEl.innerHTML = parts.join('');
    syncReportCirclePickerButtonText();
}

function setupWbSearchablePickerListeners() {
    if (document.body && document.body.dataset.wbPickersBound === '1') return;
    if (document.body) document.body.dataset.wbPickersBound = '1';

    const repBtn = document.getElementById('reportCirclePickerBtn');
    const repMenu = document.getElementById('reportCirclePickerMenu');
    const repSearch = document.getElementById('reportCirclePickerSearch');
    const repList = document.getElementById('reportCirclePickerList');
    const repAddBtn = document.getElementById('btnAddInsideReportCircleMenu');

    repBtn?.addEventListener('click', (e) => {
        e.stopPropagation();
        if (!repMenu) return;
        const willOpen = repMenu.classList.contains('d-none');
        closeAllWbSearchablePickers(willOpen ? 'reportCirclePickerMenu' : '');
        if (willOpen) {
            if (repSearch) repSearch.value = '';
            renderReportCirclePickerMenu();
            repMenu.classList.remove('d-none');
            repBtn.setAttribute('aria-expanded', 'true');
            setTimeout(() => repSearch?.focus(), 15);
        } else {
            repMenu.classList.add('d-none');
            repBtn.setAttribute('aria-expanded', 'false');
        }
    });

    repSearch?.addEventListener('input', () => renderReportCirclePickerMenu());
    repSearch?.addEventListener('click', (e) => e.stopPropagation());

    repAddBtn?.addEventListener('click', (e) => {
        e.stopPropagation();
        closeAllWbSearchablePickers();
        openManualAddMouzaModal();
    });

    repList?.addEventListener('click', (e) => {
        const delBtn = e.target.closest('[data-delete-report-circle]');
        if (delBtn) {
            e.stopPropagation();
            const targetCircle = delBtn.getAttribute('data-delete-report-circle') || '';
            if (targetCircle) handleDeleteReportCircleByName(targetCircle);
            return;
        }
        const restoreBtn = e.target.closest('[data-restore-report-circle]');
        if (restoreBtn) {
            e.stopPropagation();
            const normKey = restoreBtn.getAttribute('data-restore-report-circle') || '';
            if (normKey) handleRestoreSingleExcludedAitCircle(normKey);
            return;
        }
        const restoreAllBtn = e.target.closest('[data-restore-all-report-circles]');
        if (restoreAllBtn) {
            e.stopPropagation();
            handleRestoreExcludedAitCircles();
            return;
        }
        const item = e.target.closest('[data-select-report-circle]');
        if (item) {
            e.stopPropagation();
            const circleVal = item.getAttribute('data-select-report-circle') || '';
            const rSelect = document.getElementById('reportCircleSelect');
            if (rSelect) {
                rSelect.value = circleVal;
                syncReportCirclePickerButtonText();
                closeAllWbSearchablePickers();
                rSelect.dispatchEvent(new Event('change', { bubbles: true }));
            }
        }
    });

    const pCircBtn = document.getElementById('aitPersonCirclePickerBtn');
    const pCircMenu = document.getElementById('aitPersonCirclePickerMenu');
    const pCircSearch = document.getElementById('aitPersonCircleSearchInput');
    const pCircList = document.getElementById('aitPersonCirclePickerList');

    pCircBtn?.addEventListener('click', (e) => {
        e.stopPropagation();
        if (!pCircMenu) return;
        const willOpen = pCircMenu.classList.contains('d-none');
        closeAllWbSearchablePickers(willOpen ? 'aitPersonCirclePickerMenu' : '');
        if (willOpen) {
            if (pCircSearch) pCircSearch.value = '';
            renderAitPersonCirclePickerList();
            pCircMenu.classList.remove('d-none');
            pCircBtn.setAttribute('aria-expanded', 'true');
            setTimeout(() => pCircSearch?.focus(), 15);
        } else {
            pCircMenu.classList.add('d-none');
            pCircBtn.setAttribute('aria-expanded', 'false');
        }
    });

    pCircSearch?.addEventListener('input', () => renderAitPersonCirclePickerList());
    pCircSearch?.addEventListener('click', (e) => e.stopPropagation());

    pCircList?.addEventListener('click', (e) => {
        const item = e.target.closest('[data-select-ait-circle]');
        if (!item) return;
        e.stopPropagation();
        const val = item.getAttribute('data-select-ait-circle') || '';
        setAitPersonCircleSelection(val);
        closeAllWbSearchablePickers();
    });

    const pMouzaBtn = document.getElementById('aitPersonMouzaPickerBtn');
    const pMouzaMenu = document.getElementById('aitPersonMouzaPickerMenu');
    const pMouzaSearch = document.getElementById('aitPersonMouzaSearchInput');
    const pMouzaList = document.getElementById('aitPersonMouzaPickerList');

    pMouzaBtn?.addEventListener('click', (e) => {
        e.stopPropagation();
        if (!pMouzaMenu) return;
        const willOpen = pMouzaMenu.classList.contains('d-none');
        closeAllWbSearchablePickers(willOpen ? 'aitPersonMouzaPickerMenu' : '');
        if (willOpen) {
            if (pMouzaSearch) pMouzaSearch.value = '';
            renderAitPersonMouzaPickerList();
            pMouzaMenu.classList.remove('d-none');
            pMouzaBtn.setAttribute('aria-expanded', 'true');
            setTimeout(() => pMouzaSearch?.focus(), 15);
        } else {
            pMouzaMenu.classList.add('d-none');
            pMouzaBtn.setAttribute('aria-expanded', 'false');
        }
    });

    pMouzaSearch?.addEventListener('input', () => renderAitPersonMouzaPickerList());
    pMouzaSearch?.addEventListener('click', (e) => e.stopPropagation());

    pMouzaList?.addEventListener('click', (e) => {
        const item = e.target.closest('[data-select-ait-mouza]');
        if (!item) return;
        e.stopPropagation();
        const val = item.getAttribute('data-select-ait-mouza') || '';
        setAitPersonMouzaSelection(val);
        closeAllWbSearchablePickers();
    });

    document.addEventListener('click', (e) => {
        if (!e.target.closest('.wb-searchable-picker')) {
            closeAllWbSearchablePickers();
        }
    });

    document.addEventListener('keydown', (e) => {
        if (e.key === 'Escape') {
            const anyOpen = ['reportCirclePickerMenu', 'aitPersonCirclePickerMenu', 'aitPersonMouzaPickerMenu']
                .some(id => {
                    const el = document.getElementById(id);
                    return el && !el.classList.contains('d-none');
                });
            if (anyOpen) {
                closeAllWbSearchablePickers();
                e.stopPropagation();
            }
        }
    });
}

async function handleDeleteReportCircleByName(circleName) {
    if (!isAitMode()) {
        return alert("یہ حذف بٹن صرف AIT Recovery سسٹم کے لیے ہے۔ e-Abiana یا ماسٹر فائل سے سرکل حذف نہیں کیا جا سکتا۔");
    }
    const circle = String(circleName || '').trim();
    if (!circle || circle === '__ALL_CIRCLES__') {
        return alert("براہ کرم حذف کرنے کے لیے کوئی ایک قانونگوئی / ریونیو سرکل منتخب کریں!");
    }
    const normCircle = normalizeEngKey(circle);
    if (!normCircle) return;
    const circleUrduDisp = toUrduName(circle);
    if (!confirm(`⚠️ کیا آپ واقعی قانونگوئی / سرکل "${circleUrduDisp} (${circle})" کو صرف AIT رپورٹ فہرست سے حذف کرنا چاہتے ہیں؟\n\n(آپ کا ماسٹر ایکسل / ماسٹر فائل اور e-Abiana کا ڈیٹا بالکل محفوظ رہے گا)`)) {
        return;
    }

    if (!aitExcludedCircles.includes(normCircle)) {
        aitExcludedCircles = [...aitExcludedCircles, normCircle];
    }
    if (activeUid) {
        saveUserCache(activeUid, 'ait_excluded_circles', aitExcludedCircles, 'ait');
    }

    const repCircleEl = document.getElementById('reportCircleSelect');
    if (repCircleEl && normalizeEngKey(repCircleEl.value) === normCircle) {
        repCircleEl.value = '';
        try { localStorage.removeItem('abiana_wb_last_circle_ait'); } catch (err) {}
    }

    refreshAllUI();
    if (repCircleEl) {
        if (repCircleEl.value && repCircleEl.value !== '__ALL_CIRCLES__') {
            handleGenerateReport({ silent: true });
        } else {
            const tbody = document.getElementById('reportTableBody');
            const tfoot = document.getElementById('reportTableFoot');
            if (tbody) tbody.innerHTML = '<tr><td colspan="9" class="text-center py-4 text-muted">رپورٹ دیکھنے کے لیے اوپر سے قانونگوئی / ریونیو سرکل منتخب کریں۔</td></tr>';
            if (tfoot) tfoot.innerHTML = '';
        }
    }

    if (currentUser) {
        setCloudStatus("Saving... 🟡");
        await syncUserBackupToCloud('ait');
        setCloudStatus("Cloud Synced 🟢");
    }
}

async function handleDeleteSelectedReportCircle() {
    const circle = (document.getElementById('reportCircleSelect')?.value || '').trim();
    return handleDeleteReportCircleByName(circle);
}

async function handleRestoreSingleExcludedAitCircle(normCircle) {
    if (!isAitMode()) return;
    const nk = normalizeEngKey(normCircle);
    if (!nk || !Array.isArray(aitExcludedCircles) || !aitExcludedCircles.includes(nk)) return;

    aitExcludedCircles = aitExcludedCircles.filter(c => normalizeEngKey(c) !== nk);
    if (activeUid) {
        saveUserCache(activeUid, 'ait_excluded_circles', aitExcludedCircles, 'ait');
    }
    refreshAllUI();

    const repCircleEl = document.getElementById('reportCircleSelect');
    if (repCircleEl) {
        const restoredOpt = Array.from(repCircleEl.options).find(opt => opt.value && opt.value !== '__ALL_CIRCLES__' && normalizeEngKey(opt.value) === nk);
        if (restoredOpt) {
            repCircleEl.value = restoredOpt.value;
            try { localStorage.setItem(`abiana_wb_last_circle_${activeWbMode}`, restoredOpt.value); } catch (err) {}
            syncReportCirclePickerButtonText();
            renderReportCirclePickerMenu();
            if ((document.getElementById('wbReportScope')?.value || 'circle') === 'circle') {
                handleGenerateReport({ silent: true });
            }
        }
    }

    if (currentUser) {
        setCloudStatus("Saving... 🟡");
        await syncUserBackupToCloud('ait');
        setCloudStatus("Cloud Synced 🟢");
    }
}

async function handleRestoreExcludedAitCircles() {
    if (!isAitMode()) return;
    if (!Array.isArray(aitExcludedCircles) || aitExcludedCircles.length === 0) {
        return alert("کوئی حذف شدہ AIT سرکل موجود نہیں ہے۔");
    }
    if (!confirm(`♻️ کیا آپ تمام ${aitExcludedCircles.length} حذف شدہ AIT سرکلز کو دوبارہ رپورٹ فہرست میں بحال کرنا چاہتے ہیں؟`)) {
        return;
    }
    aitExcludedCircles = [];
    if (activeUid) {
        saveUserCache(activeUid, 'ait_excluded_circles', aitExcludedCircles, 'ait');
    }
    refreshAllUI();
    if (currentUser) {
        setCloudStatus("Saving... 🟡");
        await syncUserBackupToCloud('ait');
        setCloudStatus("Cloud Synced 🟢");
    }
}

function populateManualAddDatalists() {
    const distList = document.getElementById('dlManualDistricts');
    const tehList = document.getElementById('dlManualTehsils');
    const circList = document.getElementById('dlManualCircles');

    const escOpt = (v) => String(v || '').replace(/"/g, '&quot;');
    if (distList) {
        distList.innerHTML = getUniqueDistricts().map(d => `<option value="${escOpt(d)}">`).join('');
    }
    if (tehList) {
        tehList.innerHTML = getTehsilsForDistrict('all').map(t => `<option value="${escOpt(t)}">`).join('');
    }
    if (circList) {
        circList.innerHTML = getUniqueCircles().map(c => `<option value="${escOpt(c)}">`).join('');
    }
}

function openManualAddMouzaModal() {
    populateManualAddDatalists();
    manualAddUrduTouched = false;

    const feedbackEl = document.getElementById('manualAddFeedback');
    if (feedbackEl) {
        feedbackEl.classList.add('d-none');
        feedbackEl.innerText = '';
    }

    const titleEl = document.getElementById('manualAddModalTitle');
    if (titleEl) {
        const modeLabel = isAitMode() ? 'AIT Recovery' : 'e-Abiana';
        titleEl.innerText = `➕ مینوئل ضلع / تحصیل / سرکل و موضع شامل کریں (${modeLabel})`;
    }

    const filterDist = document.getElementById('filterDistrict')?.value;
    const filterTeh = document.getElementById('filterTehsil')?.value;
    const filterCircle = document.getElementById('filterRevenueCircle')?.value;
    const sample = masterMouzas[0] || {};

    const distVal = (filterDist && filterDist !== 'all') ? filterDist : (sample.district || '');
    const tehVal = (filterTeh && filterTeh !== 'all') ? filterTeh : (sample.tehsil || '');
    const circVal = (filterCircle && filterCircle !== 'all') ? filterCircle : '';

    document.getElementById('addMouzaDistrict').value = distVal;
    document.getElementById('addMouzaTehsil').value = tehVal;
    document.getElementById('addMouzaCircle').value = circVal;
    document.getElementById('addMouzaVillage').value = '';
    document.getElementById('addMouzaUrdu').value = '';

    const modalEl = document.getElementById('manualAddMouzaModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        const modal = window.bootstrap.Modal.getOrCreateInstance(modalEl);
        modal.show();
        setTimeout(() => {
            if (!distVal) document.getElementById('addMouzaDistrict')?.focus();
            else if (!tehVal) document.getElementById('addMouzaTehsil')?.focus();
            else if (!circVal) document.getElementById('addMouzaCircle')?.focus();
            else document.getElementById('addMouzaVillage')?.focus();
        }, 250);
    }
}

async function handleSaveManualMouza(keepOpen = false) {
    const saveMode = activeWbMode;
    const modeLabel = isAitMode(saveMode) ? 'AIT Recovery' : 'e-Abiana';

    const district = (document.getElementById('addMouzaDistrict')?.value || '').trim();
    const tehsil = (document.getElementById('addMouzaTehsil')?.value || '').trim();
    const revenueCircle = (document.getElementById('addMouzaCircle')?.value || '').trim();
    let village = (document.getElementById('addMouzaVillage')?.value || '').trim();
    const urduInput = (document.getElementById('addMouzaUrdu')?.value || '').trim();
    const year = (document.getElementById('reportYearSelect')?.value || '2026').trim() || '2026';
    const season = normalizeSeasonValue(document.getElementById('reportSeasonSelect')?.value || 'Kharif', 'Kharif');

    if (!village && urduInput) {
        village = urduInput;
    }

    if (!district || !tehsil || !revenueCircle || !village) {
        return alert("ضلع، تحصیل، ریونیو سرکل اور نام موضع درج کرنا لازمی ہے!");
    }

    const existingIdx = masterMouzas.findIndex(m =>
        normalizeEngKey(m.revenueCircle) === normalizeEngKey(revenueCircle) &&
        normalizeEngKey(m.village) === normalizeEngKey(village)
    );

    const sample = masterMouzas[0] || {};
    const recordObj = existingIdx >= 0 ? {
        ...masterMouzas[existingIdx],
        district,
        tehsil,
        revenueCircle,
        village,
        ...(urduInput ? { urduName: urduInput } : {}),
        recoveryMode: saveMode
    } : {
        division: sample.division || "Kotadu",
        district,
        tehsil,
        wasilBaki: sample.wasilBaki || "wbnkotaddu",
        revenueCircle,
        village,
        ...(urduInput ? { urduName: urduInput } : {}),
        totalDemand: 0,
        paidAmount: 0,
        unpaidAmount: 0,
        year,
        season,
        recoveryMode: saveMode
    };

    if (existingIdx >= 0) {
        masterMouzas[existingIdx] = recordObj;
    } else {
        masterMouzas.push(recordObj);
    }

    if (urduInput) {
        urduOverrides[village.toLowerCase()] = urduInput;
        if (activeUid) saveUserCache(activeUid, 'urdu_overrides', urduOverrides, saveMode);
    }

    if (activeUid) saveUserCache(activeUid, 'master_mouzas', masterMouzas, saveMode);

    if (currentUser) {
        const uid = currentUser.uid;
        setCloudStatus("Saving... 🟡");
        try {
            const docId = getMasterDocId(recordObj, saveMode);
            await setDoc(doc(db, "users", uid, "master_mouzas", docId), {
                ...recordObj,
                recoveryMode: saveMode,
                userId: uid,
                updatedAt: new Date().toISOString()
            });
            await syncUserBackupToCloud(saveMode);
            setCloudStatus("Cloud Synced 🟢");
        } catch (err) {
            console.warn("Firestore manual mouza save warning:", err);
            setCloudStatus("Cloud Synced 🟢");
        }
    }

    refreshAllUI();
    populateManualAddDatalists();

    const dispUrdu = urduInput || toUrduName(village);
    if (keepOpen) {
        const feedbackEl = document.getElementById('manualAddFeedback');
        if (feedbackEl) {
            feedbackEl.innerText = `✅ [${modeLabel}] موضع "${dispUrdu} (${village})" کلاؤڈ میں محفوظ ہو گیا! اب اگلا موضع درج کریں۔`;
            feedbackEl.classList.remove('d-none');
        }
        document.getElementById('addMouzaVillage').value = '';
        document.getElementById('addMouzaUrdu').value = '';
        manualAddUrduTouched = false;
        document.getElementById('addMouzaVillage')?.focus();
    } else {
        const modalEl = document.getElementById('manualAddMouzaModal');
        if (modalEl && window.bootstrap && window.bootstrap.Modal) {
            const modal = window.bootstrap.Modal.getInstance(modalEl);
            if (modal) modal.hide();
        }
        alert(`✅ [${modeLabel}] موضع "${dispUrdu} (${village})" (${revenueCircle} - ${tehsil} - ${district}) کامیابی سے کلاؤڈ میں شامل ہو گیا!`);
    }
}

async function handleImportFromAbianaToAit() {
    if (!isAitMode()) return;
    const uid = activeUid || currentUser?.uid;
    if (!uid) {
        return alert("براہ کرم پہلے لاگ ان کریں!");
    }

    if (!confirm("📥 کیا آپ e-Abiana میں موجود تمام اضلاع، تحصیلیں، ریونیو سرکلز، موضع جات، پٹوار سرکلز اور پٹواری تقرری AIT Recovery میں امپورٹ کرنا چاہتے ہیں؟\n(AIT Recovery میں پہلے سے موجود رقم یا ریکارڈ محفوظ رہیں گے)")) {
        return;
    }

    const btn = document.getElementById('btnImportFromAbianaToAit');
    const origBtnText = btn ? btn.innerText : '';
    const progressDiv = document.getElementById('masterImportProgress');
    const progressBar = progressDiv ? progressDiv.querySelector('.progress-bar') : null;

    if (btn) {
        btn.disabled = true;
        btn.innerText = '⏳ e-Abiana سے امپورٹ ہو رہا ہے...';
    }
    if (progressDiv) progressDiv.classList.remove('d-none');
    if (progressBar) progressBar.style.width = '20%';

    try {
        let abianaMouzas = [];
        let abianaCircles = [];
        let abianaMappings = [];
        let abianaUrdu = {};
        let abianaDelCircles = new Set();
        let abianaDelMappings = new Set();

        // 1. Load cached e-Abiana state first
        try {
            const cm = localStorage.getItem(getUserStorageKey(uid, 'master_mouzas', 'abiana'));
            if (cm) abianaMouzas = JSON.parse(cm) || [];
        } catch (e) {}
        try {
            const cc = localStorage.getItem(getUserStorageKey(uid, 'patwar_circles', 'abiana'));
            if (cc) abianaCircles = JSON.parse(cc) || [];
        } catch (e) {}
        try {
            const cmap = localStorage.getItem(getUserStorageKey(uid, 'patwari_assignments', 'abiana'));
            if (cmap) abianaMappings = JSON.parse(cmap) || [];
        } catch (e) {}
        try {
            const cu = localStorage.getItem(getUserStorageKey(uid, 'urdu_overrides', 'abiana'));
            if (cu) abianaUrdu = JSON.parse(cu) || {};
        } catch (e) {}
        try {
            const dc = JSON.parse(localStorage.getItem(getUserStorageKey(uid, 'deleted_circles', 'abiana')) || '[]');
            if (Array.isArray(dc)) dc.forEach(id => abianaDelCircles.add(id));
        } catch (e) {}
        try {
            const dm = JSON.parse(localStorage.getItem(getUserStorageKey(uid, 'deleted_mappings', 'abiana')) || '[]');
            if (Array.isArray(dm)) dm.forEach(id => abianaDelMappings.add(id));
        } catch (e) {}

        // 2. Fetch canonical e-Abiana data from Firestore
        if (db && currentUser) {
            try {
                const stateSnap = await getDoc(doc(db, "users", uid, "portal_state", "main"));
                if (stateSnap.exists()) {
                    const sd = stateSnap.data() || {};
                    if (sd.urduOverrides && typeof sd.urduOverrides === 'object') {
                        abianaUrdu = { ...abianaUrdu, ...sd.urduOverrides };
                    }
                    if (Array.isArray(sd.deletedCircleIds)) {
                        sd.deletedCircleIds.forEach(id => abianaDelCircles.add(id));
                    }
                    if (Array.isArray(sd.deletedMappingIds)) {
                        sd.deletedMappingIds.forEach(id => abianaDelMappings.add(id));
                    }
                }

                const [mSnap, cSnap, aSnap] = await Promise.all([
                    getDocs(collection(db, "users", uid, "master_mouzas")),
                    getDocs(collection(db, "users", uid, "patwar_circles")),
                    getDocs(collection(db, "users", uid, "patwari_assignments"))
                ]);

                const cloudMouzas = [];
                mSnap.forEach(d => {
                    const data = d.data();
                    if (isDocForMode(d.id, data, 'abiana')) cloudMouzas.push(data);
                });
                if (cloudMouzas.length > 0) abianaMouzas = cloudMouzas;

                const cloudCircles = [];
                cSnap.forEach(d => {
                    const data = d.data();
                    if (!abianaDelCircles.has(d.id) && isDocForMode(d.id, data, 'abiana')) {
                        cloudCircles.push({ id: d.id, ...data });
                    }
                });
                if (cloudCircles.length > 0) abianaCircles = cloudCircles;

                const cloudMappings = [];
                aSnap.forEach(d => {
                    const data = d.data();
                    if (!abianaDelMappings.has(d.id) && isDocForMode(d.id, data, 'abiana')) {
                        cloudMappings.push({ id: d.id, ...data });
                    }
                });
                if (cloudMappings.length > 0) abianaMappings = cloudMappings;
            } catch (cloudErr) {
                console.warn("Firestore e-Abiana read warning:", cloudErr);
            }
        }

        if (progressBar) progressBar.style.width = '50%';

        if ((!abianaMouzas || abianaMouzas.length === 0) && (!abianaCircles || abianaCircles.length === 0)) {
            if (progressDiv) progressDiv.classList.add('d-none');
            return alert("e-Abiana میں کوئی موضع یا ڈیٹا موجود نہیں ملا! پہلے e-Abiana سسٹم میں ڈیٹا شامل کریں۔");
        }

        // Merge Urdu overrides without overwriting custom AIT Urdu names
        Object.keys(abianaUrdu || {}).forEach(k => {
            if (abianaUrdu[k] && !urduOverrides[k]) {
                urduOverrides[k] = abianaUrdu[k];
            }
        });

        // Deduplicate e-Abiana mouzas per unique (revenueCircle, village), picking latest year
        const uniqueSourceMouzas = new Map();
        (abianaMouzas || []).forEach(m => {
            if (!m || !m.revenueCircle || !m.village) return;
            const k = `${normalizeEngKey(m.revenueCircle)}___${normalizeEngKey(m.village)}`;
            const prev = uniqueSourceMouzas.get(k);
            if (!prev || String(m.year || '2025') >= String(prev.year || '2025')) {
                uniqueSourceMouzas.set(k, m);
            }
        });

        const existingAitVillageKeys = new Set(
            masterMouzas.map(m => `${normalizeEngKey(m.revenueCircle)}___${normalizeEngKey(m.village)}`)
        );

        const newlyAddedMouzas = [];
        uniqueSourceMouzas.forEach((src, k) => {
            if (existingAitVillageKeys.has(k)) return;
            const rec = {
                division: src.division || "Kotadu",
                district: src.district || "Muzaffargarh",
                tehsil: src.tehsil || "Kot Adu",
                wasilBaki: src.wasilBaki || "wbnkotaddu",
                revenueCircle: src.revenueCircle,
                village: src.village,
                ...(src.urduName ? { urduName: src.urduName } : {}),
                totalDemand: 0,
                paidAmount: 0,
                unpaidAmount: 0,
                year: String(src.year || document.getElementById('reportYearSelect')?.value || '2026').trim(),
                season: normalizeSeasonValue(src.season || document.getElementById('reportSeasonSelect')?.value || 'Kharif', 'Kharif'),
                recoveryMode: 'ait'
            };
            masterMouzas.push(rec);
            newlyAddedMouzas.push(rec);
            existingAitVillageKeys.add(k);
        });

        // Merge Patwar Circles cleanly (preserve existing AIT circles)
        const existingCircleMap = new Map();
        patwarCircles.forEach(c => {
            existingCircleMap.set(`${normalizeEngKey(c.revenueCircle)}___${normalizeEngKey(c.circleName)}`, c);
        });

        const newlyAddedCircles = [];
        const circleIdRemap = new Map();
        let tsSeed = Date.now();

        (abianaCircles || []).forEach((srcC, idx) => {
            if (!srcC || !srcC.revenueCircle || !srcC.circleName) return;
            const cKey = `${normalizeEngKey(srcC.revenueCircle)}___${normalizeEngKey(srcC.circleName)}`;
            if (existingCircleMap.has(cKey)) {
                circleIdRemap.set(srcC.id, existingCircleMap.get(cKey).id);
                return;
            }
            const newId = `ait_pcircle_${tsSeed + idx}`;
            const clonedCircle = {
                id: newId,
                recoveryMode: 'ait',
                revenueCircle: srcC.revenueCircle,
                circleName: srcC.circleName,
                centralMouza: srcC.centralMouza || '',
                mouzas: Array.isArray(srcC.mouzas) ? [...srcC.mouzas] : [],
                createdAt: new Date().toISOString(),
                updatedAt: new Date().toISOString()
            };
            patwarCircles.push(clonedCircle);
            newlyAddedCircles.push(clonedCircle);
            existingCircleMap.set(cKey, clonedCircle);
            if (srcC.id) circleIdRemap.set(srcC.id, newId);
        });

        // Merge Patwari Assignments cleanly (preserve existing AIT assignments)
        const existingMapKeys = new Set(
            patwarMappings.map(m => `${normalizeEngKey(m.revenueCircle)}___${normalizeEngKey(m.patwarCircle)}`)
        );
        const newlyAddedMappings = [];

        (abianaMappings || []).forEach((srcM, idx) => {
            if (!srcM || !srcM.revenueCircle || !srcM.patwarCircle) return;
            const mKey = `${normalizeEngKey(srcM.revenueCircle)}___${normalizeEngKey(srcM.patwarCircle)}`;
            if (existingMapKeys.has(mKey)) return;
            const mappedCircleId = (srcM.circleId && circleIdRemap.get(srcM.circleId))
                || existingCircleMap.get(mKey)?.id
                || `ait_pcircle_${tsSeed + 500 + idx}`;
            const clonedMap = {
                id: `ait_map_${tsSeed + idx}`,
                recoveryMode: 'ait',
                circleId: mappedCircleId,
                patwariName: srcM.patwariName || '',
                revenueCircle: srcM.revenueCircle,
                patwarCircle: srcM.patwarCircle,
                mouzas: Array.isArray(srcM.mouzas) ? [...srcM.mouzas] : [],
                createdAt: new Date().toISOString(),
                updatedAt: new Date().toISOString()
            };
            patwarMappings.push(clonedMap);
            newlyAddedMappings.push(clonedMap);
            existingMapKeys.add(mKey);
        });

        if (progressBar) progressBar.style.width = '75%';

        // Save caches locally for AIT mode
        saveUserCache(uid, 'urdu_overrides', urduOverrides, 'ait');
        saveUserCache(uid, 'master_mouzas', masterMouzas, 'ait');
        saveUserCache(uid, 'patwar_circles', patwarCircles, 'ait');
        saveUserCache(uid, 'patwari_assignments', patwarMappings, 'ait');

        // Persist newly imported AIT docs to Firestore
        if (db && currentUser) {
            setCloudStatus("Saving... 🟡");
            const ops = [];
            newlyAddedMouzas.forEach(m => {
                const docId = getMasterDocId(m, 'ait');
                ops.push({
                    ref: doc(db, "users", uid, "master_mouzas", docId),
                    data: { ...m, recoveryMode: 'ait', userId: uid, updatedAt: new Date().toISOString() }
                });
            });
            newlyAddedCircles.forEach(c => {
                ops.push({
                    ref: doc(db, "users", uid, "patwar_circles", c.id),
                    data: { ...c, recoveryMode: 'ait', userId: uid }
                });
            });
            newlyAddedMappings.forEach(m => {
                ops.push({
                    ref: doc(db, "users", uid, "patwari_assignments", m.id),
                    data: { ...m, recoveryMode: 'ait', userId: uid }
                });
            });

            for (let i = 0; i < ops.length; i += 300) {
                const batch = writeBatch(db);
                ops.slice(i, i + 300).forEach(op => batch.set(op.ref, op.data, { merge: true }));
                await batch.commit();
            }
            await syncUserBackupToCloud('ait');
            setCloudStatus("Cloud Synced 🟢");
        }

        if (progressBar) progressBar.style.width = '100%';
        refreshAllUI();
        populateManualAddDatalists();

        alert(
            `✅ e-Abiana سے تمام ڈیٹا کامیابی سے AIT Recovery میں امپورٹ ہو گیا!\n` +
            `نئے شامل شدہ موضع جات: ${newlyAddedMouzas.length} (کل: ${getUniqueMouzaEntries().length})\n` +
            `نئے پٹوار سرکلز: ${newlyAddedCircles.length}\n` +
            `نئی پٹواری تقرریاں: ${newlyAddedMappings.length}`
        );
    } catch (err) {
        console.error("Import from e-Abiana error:", err);
        alert("e-Abiana سے ڈیٹا امپورٹ کرنے میں خرابی آئی: " + (err?.message || err));
    } finally {
        if (btn) {
            btn.disabled = false;
            btn.innerText = origBtnText || '📥 e-Abiana سے امپورٹ کریں (Import from e-Abiana)';
        }
        setTimeout(() => {
            if (progressDiv) progressDiv.classList.add('d-none');
        }, 400);
    }
}

// ==========================================================================
// 3. PATWAR CIRCLE CREATION MODULE (Central Mouza Dropdown & Auto-Hide)
// ==========================================================================
function populateAllCircleDropdowns() {
    const circles = getUniqueCircles();

    // Circle Creation Form Dropdown
    const cSelect = document.getElementById('circleRevenueCircle');
    if (cSelect) {
        const cur = cSelect.value;
        cSelect.innerHTML = '<option value="">-- ریونیو سرکل منتخب کریں --</option>' +
            circles.map(c => `<option value="${c}">${toUrduName(c)} (${c})</option>`).join('');
        if (cur && circles.includes(cur)) {
            cSelect.value = cur;
        } else if (circles.length > 0) {
            cSelect.value = circles[0];
        } else {
            cSelect.value = '';
        }
        onCircleRevenueCircleChange();
    }

    // Patwari Assign Form Dropdown
    const aSelect = document.getElementById('assignRevenueCircle');
    if (aSelect) {
        const cur = aSelect.value;
        aSelect.innerHTML = '<option value="">-- ریونیو سرکل منتخب کریں --</option>' +
            circles.map(c => `<option value="${c}">${toUrduName(c)} (${c})</option>`).join('');
        if (cur && circles.includes(cur)) {
            aSelect.value = cur;
        } else if (circles.length > 0) {
            aSelect.value = circles[0];
        } else {
            aSelect.value = '';
        }
        onAssignRevenueCircleChange();
    }

    // Reports Dropdown (AIT mode respects aitExcludedCircles without touching Master File or e-Abiana)
    const rSelect = document.getElementById('reportCircleSelect');
    if (rSelect) {
        const reportCircles = isAitMode() ? getAitReportCircles() : circles;
        const cur = rSelect.value;
        const savedCircle = localStorage.getItem(`abiana_wb_last_circle_${activeWbMode}`) || '';
        rSelect.innerHTML = '<option value="">-- ریونیو سرکل منتخب کریں --</option>' +
            (reportCircles.length > 0 ? '<option value="__ALL_CIRCLES__">📚 تمام قانونگوئیاں + تحصیل رپورٹ (All Qanungoi + Tehsil)</option>' : '') +
            reportCircles.map(c => `<option value="${escHtml(c)}">${escHtml(toUrduName(c))} (${escHtml(c)})</option>`).join('');
        if (cur === '__ALL_CIRCLES__' && reportCircles.length > 0) rSelect.value = '__ALL_CIRCLES__';
        else if (cur && reportCircles.includes(cur)) rSelect.value = cur;
        else if (savedCircle && reportCircles.includes(savedCircle)) rSelect.value = savedCircle;
        else if (reportCircles.length > 0) rSelect.value = reportCircles[0];
        else rSelect.value = '';
        renderReportCirclePickerMenu();
    }
}

// Get set of all mouzas in this revenue circle that are ALREADY assigned to any circle
function getAssignedMouzasSet(revCircle) {
    const set = new Set();
    patwarCircles.filter(c => c.revenueCircle === revCircle).forEach(c => {
        (c.mouzas || []).forEach(v => set.add(v.toLowerCase()));
        if (c.centralMouza) set.add(c.centralMouza.toLowerCase());
    });
    return set;
}

function onCircleRevenueCircleChange() {
    const circle = document.getElementById('circleRevenueCircle')?.value;
    const mainSelect = document.getElementById('mainMouzaSelect');
    const container = document.getElementById('circleMouzasChips');
    if (!mainSelect || !container) return;

    if (!circle) {
        mainSelect.innerHTML = '<option value="">-- مرکزی موضع منتخب کریں --</option>';
        container.innerHTML = `<div class="p-3 text-center text-muted small">پہلے اوپر سے ریونیو سرکل منتخب کریں</div>`;
        updateCircleSelectionSummary();
        renderCreatedCirclesList();
        return;
    }

    const allVillagesInCircle = getUniqueVillagesInCircle(circle);
    const assignedSet = getAssignedMouzasSet(circle);

    // Filter out already assigned mouzas!
    // "jab is main say 1 dafa circle name or nichy sub mouza add kar lyn to is list say wo mouza or nichy add kiay gy sub mouza hide ho jayn"
    const availableVillages = allVillagesInCircle.filter(m => !assignedSet.has(m.village.toLowerCase()));

    // 1. Populate Central Mouza Dropdown with UNASSIGNED mouzas only!
    if (availableVillages.length === 0) {
        mainSelect.innerHTML = '<option value="">-- اس سرکل کے تمام موضع جات تفویض ہو چکے ہیں --</option>';
        container.innerHTML = `<div class="p-3 text-center text-muted">اس ریونیو سرکل کے تمام موضع جات پٹوار سرکلز میں شامل ہو چکے ہیں</div>`;
    } else {
        mainSelect.innerHTML = '<option value="">-- مرکزی موضع منتخب کریں --</option>' +
            availableVillages.map(v => `<option value="${v.village}">${toUrduName(v.village)} (${v.village})</option>`).join('');

        // 2. Populate Sub-Mouzas Container with UNASSIGNED mouzas only!
        renderSubMouzaChips(availableVillages);
    }

    updateCircleSelectionSummary();
    renderCreatedCirclesList();
}

function renderSubMouzaChips(availableVillages) {
    const container = document.getElementById('circleMouzasChips');
    if (!container) return;

    if (!availableVillages || availableVillages.length === 0) {
        container.innerHTML = `<div class="p-3 text-center text-muted">کوئی غیر تفویض شدہ موضع دستیاب نہیں ہے</div>`;
        return;
    }

    const selectedCentral = document.getElementById('mainMouzaSelect')?.value || "";

    container.innerHTML = availableVillages.map(m => {
        const isCentral = (m.village === selectedCentral);
        const urduName = toUrduName(m.village);

        return `
            <div class="mouza-chip-item mb-2" data-name="${urduName.toLowerCase()} ${m.village.toLowerCase()}">
                <label class="card p-2 border shadow-sm cursor-pointer d-flex flex-row align-items-center gap-2 hover-bg-light ${isCentral ? 'border-primary bg-primary-subtle' : ''}">
                    <input type="checkbox" class="form-check-input circle-mouza-checkbox" value="${m.village}" ${isCentral ? 'checked disabled' : ''}>
                    <div class="flex-grow-1">
                        <div class="fw-bold text-dark">${urduName} <small class="text-muted fw-normal">(${m.village})</small> ${isCentral ? '<span class="badge bg-primary ms-1">مرکزی موضع</span>' : ''}</div>
                    </div>
                </label>
            </div>
        `;
    }).join('');

    container.querySelectorAll('.circle-mouza-checkbox').forEach(chk => {
        chk.onchange = updateCircleSelectionSummary;
    });
}

function onMainMouzaSelectChange() {
    const circle = document.getElementById('circleRevenueCircle')?.value;
    if (!circle) return;

    const allVillagesInCircle = getUniqueVillagesInCircle(circle);
    const assignedSet = getAssignedMouzasSet(circle);
    const availableVillages = allVillagesInCircle.filter(m => !assignedSet.has(m.village.toLowerCase()));

    renderSubMouzaChips(availableVillages);
    updateCircleSelectionSummary();
}

function filterSubMouzaChips(e) {
    const term = (e.target.value || '').toLowerCase().trim();
    document.querySelectorAll('#circleMouzasChips .mouza-chip-item').forEach(el => {
        const text = el.dataset.name || el.innerText.toLowerCase();
        el.style.display = (!term || text.includes(term)) ? '' : 'none';
    });
}

function updateCircleSelectionSummary() {
    const checked = document.querySelectorAll('#circleMouzasChips .circle-mouza-checkbox:checked');
    const countEl = document.getElementById('circleSelectedCount');
    if (countEl) countEl.innerText = checked.length;
}

function toggleAllCircleMouzas(select) {
    document.querySelectorAll('#circleMouzasChips .circle-mouza-checkbox').forEach(chk => {
        if (!chk.disabled) chk.checked = select;
    });
    updateCircleSelectionSummary();
}

async function handleSavePatwarCircle(e) {
    e.preventDefault();
    const revCircle = (document.getElementById('circleRevenueCircle')?.value || '').trim();
    const centralMouza = (document.getElementById('mainMouzaSelect')?.value || '').trim();

    if (!revCircle || !centralMouza) {
        return alert("براہ کرم ریونیو سرکل اور مرکزی موضع منتخب کریں!");
    }

    const circleNameUrdu = `پٹوار سرکل ${toUrduName(centralMouza)}`;

    // Collect all checked sub-mouzas (including the central mouza)
    const checkedBoxes = document.querySelectorAll('#circleMouzasChips .circle-mouza-checkbox:checked');
    const selectedMouzas = Array.from(checkedBoxes).map(c => c.value);

    if (!selectedMouzas.includes(centralMouza)) {
        selectedMouzas.unshift(centralMouza);
    }

    const newCircleObj = {
        id: `${isAitMode() ? 'ait_pcircle' : 'pcircle'}_${Date.now()}`,
        recoveryMode: activeWbMode,
        revenueCircle: revCircle,
        circleName: circleNameUrdu,
        centralMouza: centralMouza,
        mouzas: selectedMouzas,
        createdAt: new Date().toISOString(),
        updatedAt: new Date().toISOString()
    };

    patwarCircles.push(newCircleObj);
    if (activeUid) saveUserCache(activeUid, 'patwar_circles', patwarCircles);
    savePatwarCircleToCloud(newCircleObj);

    // Reset and re-render so assigned mouzas DISAPPEAR from future choices!
    onCircleRevenueCircleChange();
    onAssignRevenueCircleChange();
    renderAssignmentsTable();
    renderMasterMouzasTable();

    alert(`✅ پٹوار سرکل "${circleNameUrdu}" (${selectedMouzas.length} موضع جات) مستقل طور پر آن لائن کلاؤڈ میں محفوظ ہو گیا!`);
}

// Render the live created circles list under Step A (unassigned circles only)
function renderCreatedCirclesList() {
    const revCircle = document.getElementById('circleRevenueCircle')?.value;
    const container = document.getElementById('createdCirclesList');
    const countBadge = document.getElementById('createdCirclesCount');
    if (!container) return;

    if (!revCircle) {
        container.innerHTML = `<div class="text-muted small text-center py-2">پہلے ریونیو سرکل منتخب کریں</div>`;
        if (countBadge) countBadge.innerText = "0";
        return;
    }

    const normRev = normalizeEngKey(revCircle);
    const mappingsInRev = patwarMappings.filter(m => normalizeEngKey(m.revenueCircle) === normRev);
    const assignedCircleKeys = new Set(mappingsInRev.map(m => normalizeEngKey(m.patwarCircle)));
    const assignedCircleIds = new Set(mappingsInRev.map(m => m.circleId).filter(Boolean));

    const allInRev = patwarCircles.filter(c => normalizeEngKey(c.revenueCircle) === normRev);
    const circlesInThisRev = allInRev.filter(c =>
        !assignedCircleKeys.has(normalizeEngKey(c.circleName)) &&
        (!c.id || !assignedCircleIds.has(c.id))
    );
    if (countBadge) countBadge.innerText = circlesInThisRev.length;

    if (circlesInThisRev.length === 0) {
        const emptyMsg = allInRev.length > 0
            ? 'اس ریونیو سرکل کے تمام تشکیل شدہ پٹوار سرکلز پٹواریوں کو تفویض ہو چکے ہیں'
            : 'اس ریونیو سرکل میں ابھی کوئی پٹوار سرکل نہیں بنا';
        container.innerHTML = `<div class="text-muted small text-center py-2">${emptyMsg}</div>`;
        return;
    }

    container.innerHTML = circlesInThisRev.map(c => {
        const urduMouzasList = c.mouzas.map(v => toUrduName(v)).join('، ');

        return `
            <div class="card p-2 border-primary shadow-sm bg-white">
                <div class="d-flex justify-content-between align-items-center">
                    <div>
                        <!-- Large Circle Title as requested -->
                        <div class="fw-bold fs-6 text-primary">${c.circleName}</div>
                        <!-- Small Sub-mouzas text as requested -->
                        <div class="small text-muted" style="font-size: 0.8rem;">
                            شامل موضع جات: <span class="text-dark fw-semibold">${urduMouzasList}</span>
                        </div>
                    </div>
                    <div class="d-flex gap-1">
                        <button type="button" class="btn btn-sm btn-outline-primary py-1 px-2 fw-bold" onclick="window.openEditCreatedCircleModal('${c.id}')" title="ترمیم کریں">
                            ✏️
                        </button>
                        <button type="button" class="btn btn-sm btn-outline-danger py-1 px-2 fw-bold" onclick="window.deleteCreatedCircle('${c.id}')" title="حذف کریں اور موضع جات آزاد کریں">
                            🗑️
                        </button>
                    </div>
                </div>
            </div>
        `;
    }).join('');
}

let editCreatedCircleAutoName = '';

function getAvailableVillagesForEditingCircle(circleObj) {
    const allInCircle = getUniqueVillagesInCircle(circleObj.revenueCircle);
    const assignedByOthers = new Set();
    patwarCircles
        .filter(c => c.revenueCircle === circleObj.revenueCircle && c.id !== circleObj.id)
        .forEach(c => {
            (c.mouzas || []).forEach(v => assignedByOthers.add(String(v).toLowerCase()));
            if (c.centralMouza) assignedByOthers.add(String(c.centralMouza).toLowerCase());
        });

    const available = allInCircle.filter(m => !assignedByOthers.has(m.village.toLowerCase()));
    const presentSet = new Set(available.map(m => m.village.toLowerCase()));
    (circleObj.mouzas || []).forEach(v => {
        if (v && !presentSet.has(v.toLowerCase())) {
            presentSet.add(v.toLowerCase());
            available.push({ village: v });
        }
    });
    return available;
}

function renderEditCreatedCircleMouzaChips(availableVillages, selectedMouzasSet, centralMouza) {
    const container = document.getElementById('editCreatedCircleMouzasChips');
    if (!container) return;

    if (!availableVillages || availableVillages.length === 0) {
        container.innerHTML = `<div class="p-3 text-center text-muted">کوئی موضع دستیاب نہیں ہے</div>`;
        updateEditCreatedCircleSelectedCount();
        return;
    }

    container.innerHTML = availableVillages.map(m => {
        const isCentral = (m.village === centralMouza);
        const isChecked = isCentral || selectedMouzasSet.has(m.village.toLowerCase());
        const urduName = toUrduName(m.village);
        return `
            <div class="mouza-chip-item mb-2" data-name="${escHtml(urduName.toLowerCase())} ${escHtml(m.village.toLowerCase())}">
                <label class="card p-2 border shadow-sm cursor-pointer d-flex flex-row align-items-center gap-2 hover-bg-light ${isCentral ? 'border-primary bg-primary-subtle' : ''}">
                    <input type="checkbox" class="form-check-input edit-created-mouza-checkbox" value="${escHtml(m.village)}" ${isChecked ? 'checked' : ''} ${isCentral ? 'disabled' : ''}>
                    <div class="flex-grow-1">
                        <div class="fw-bold text-dark">${escHtml(urduName)} <small class="text-muted fw-normal">(${escHtml(m.village)})</small> ${isCentral ? '<span class="badge bg-primary ms-1">مرکزی موضع</span>' : ''}</div>
                    </div>
                </label>
            </div>
        `;
    }).join('');

    container.querySelectorAll('.edit-created-mouza-checkbox').forEach(chk => {
        chk.onchange = updateEditCreatedCircleSelectedCount;
    });
    updateEditCreatedCircleSelectedCount();
}

function updateEditCreatedCircleSelectedCount() {
    const checked = document.querySelectorAll('#editCreatedCircleMouzasChips .edit-created-mouza-checkbox:checked');
    const countEl = document.getElementById('editCreatedCircleSelectedCount');
    if (countEl) countEl.innerText = String(checked.length);
}

function filterEditCreatedCircleChips(e) {
    const term = (e.target.value || '').toLowerCase().trim();
    document.querySelectorAll('#editCreatedCircleMouzasChips .mouza-chip-item').forEach(el => {
        const text = el.dataset.name || el.innerText.toLowerCase();
        el.style.display = (!term || text.includes(term)) ? '' : 'none';
    });
}

function toggleAllEditCreatedMouzas(select) {
    document.querySelectorAll('#editCreatedCircleMouzasChips .edit-created-mouza-checkbox').forEach(chk => {
        if (!chk.disabled) chk.checked = select;
    });
    updateEditCreatedCircleSelectedCount();
}

function onEditCreatedCentralMouzaChange() {
    const circleId = document.getElementById('editCreatedCircleId')?.value;
    const circleObj = patwarCircles.find(c => c.id === circleId);
    const centralSel = document.getElementById('editCreatedCentralMouza');
    const nameInp = document.getElementById('editCreatedCircleNameInput');
    if (!circleObj || !centralSel) return;

    const newCentral = centralSel.value;
    if (nameInp && (!nameInp.value.trim() || nameInp.value.trim() === editCreatedCircleAutoName)) {
        const nextAuto = `پٹوار سرکل ${toUrduName(newCentral)}`;
        nameInp.value = nextAuto;
        editCreatedCircleAutoName = nextAuto;
    }

    const currentlyChecked = new Set(
        Array.from(document.querySelectorAll('#editCreatedCircleMouzasChips .edit-created-mouza-checkbox:checked'))
            .map(chk => chk.value.toLowerCase())
    );
    const available = getAvailableVillagesForEditingCircle(circleObj);
    renderEditCreatedCircleMouzaChips(available, currentlyChecked, newCentral);
}

window.openEditCreatedCircleModal = (circleId) => {
    const circleObj = patwarCircles.find(c => c.id === circleId);
    if (!circleObj) return;

    const idEl = document.getElementById('editCreatedCircleId');
    const revEl = document.getElementById('editCreatedCircleRevDisplay');
    const centralSel = document.getElementById('editCreatedCentralMouza');
    const nameInp = document.getElementById('editCreatedCircleNameInput');
    const searchInp = document.getElementById('editCreatedCircleSearchInput');

    if (idEl) idEl.value = circleObj.id;
    if (revEl) revEl.innerText = `${toUrduName(circleObj.revenueCircle)} (${circleObj.revenueCircle})`;
    if (searchInp) searchInp.value = '';

    const available = getAvailableVillagesForEditingCircle(circleObj);
    const currentCentral = circleObj.centralMouza || (circleObj.mouzas && circleObj.mouzas[0]) || '';

    if (centralSel) {
        centralSel.innerHTML = available.map(v =>
            `<option value="${escHtml(v.village)}">${escHtml(toUrduName(v.village))} (${escHtml(v.village)})</option>`
        ).join('');
        if (currentCentral) centralSel.value = currentCentral;
    }

    const defaultAuto = currentCentral ? `پٹوار سرکل ${toUrduName(currentCentral)}` : '';
    editCreatedCircleAutoName = defaultAuto;
    if (nameInp) {
        nameInp.value = circleObj.circleName || defaultAuto;
    }

    const selectedSet = new Set((circleObj.mouzas || []).map(v => String(v).toLowerCase()));
    renderEditCreatedCircleMouzaChips(available, selectedSet, centralSel?.value || currentCentral);

    const modalEl = document.getElementById('editCreatedCircleModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        window.bootstrap.Modal.getOrCreateInstance(modalEl).show();
    }
};

async function handleSaveEditedCreatedCircle() {
    const circleId = document.getElementById('editCreatedCircleId')?.value;
    const circleObj = patwarCircles.find(c => c.id === circleId);
    if (!circleObj) return;

    const centralMouza = (document.getElementById('editCreatedCentralMouza')?.value || '').trim();
    const circleName = (document.getElementById('editCreatedCircleNameInput')?.value || '').trim();

    if (!centralMouza || !circleName) {
        return alert("براہ کرم مرکزی موضع اور پٹوار سرکل کا نام درج کریں!");
    }

    const checkedBoxes = document.querySelectorAll('#editCreatedCircleMouzasChips .edit-created-mouza-checkbox:checked');
    const selectedMouzas = Array.from(checkedBoxes).map(c => c.value);
    if (!selectedMouzas.includes(centralMouza)) {
        selectedMouzas.unshift(centralMouza);
    }

    const oldCircleName = circleObj.circleName;
    circleObj.centralMouza = centralMouza;
    circleObj.circleName = circleName;
    circleObj.mouzas = selectedMouzas;
    circleObj.updatedAt = new Date().toISOString();

    if (activeUid) saveUserCache(activeUid, 'patwar_circles', patwarCircles);
    await savePatwarCircleToCloud(circleObj);

    // Keep any matching assignment synced if one existed
    const linkedMappings = patwarMappings.filter(m =>
        m.circleId === circleObj.id ||
        (normalizeEngKey(m.revenueCircle) === normalizeEngKey(circleObj.revenueCircle) &&
         normalizeEngKey(m.patwarCircle) === normalizeEngKey(oldCircleName))
    );
    for (const lm of linkedMappings) {
        lm.patwarCircle = circleName;
        lm.mouzas = [...selectedMouzas];
        lm.updatedAt = circleObj.updatedAt;
        await savePatwarMappingToCloud(lm);
    }
    if (linkedMappings.length > 0 && activeUid) {
        saveUserCache(activeUid, 'patwari_assignments', patwarMappings);
    }

    onCircleRevenueCircleChange();
    onAssignRevenueCircleChange();
    renderAssignmentsTable();
    renderMasterMouzasTable();

    const modalEl = document.getElementById('editCreatedCircleModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        window.bootstrap.Modal.getOrCreateInstance(modalEl).hide();
    }
}

window.deleteCreatedCircle = async (circleId) => {
    const circle = patwarCircles.find(c => c.id === circleId);
    if (!circle) return;

    if (confirm(`کیا آپ پٹوار سرکل "${circle.circleName}" کو حذف کرنا چاہتے ہیں؟ اس کے تمام موضع جات دوبارہ فہرست میں شامل ہو جائیں گے۔`)) {
        // Also remove any assignment using this circle
        const removedMappings = patwarMappings.filter(m => m.patwarCircle === circle.circleName || m.circleId === circleId);
        patwarMappings = patwarMappings.filter(m => m.patwarCircle !== circle.circleName && m.circleId !== circleId);
        if (activeUid) saveUserCache(activeUid, 'patwari_assignments', patwarMappings);

        patwarCircles = patwarCircles.filter(c => c.id !== circleId);
        pendingAssignCircles = pendingAssignCircles.filter(c => c.circleId !== circleId);
        if (activeUid) saveUserCache(activeUid, 'patwar_circles', patwarCircles);

        for (const rm of removedMappings) {
            await deletePatwarMappingFromCloud(rm.id);
        }
        await deletePatwarCircleFromCloud(circleId);

        onCircleRevenueCircleChange();
        onAssignRevenueCircleChange();
        renderAssignmentsTable();
        renderMasterMouzasTable();
    }
};

// ==========================================================================
// 4. PATWARI ASSIGNMENT MODULE (No Duplicates & Instant Search)
// ==========================================================================
function prunePendingAssignCircles() {
    if (!Array.isArray(pendingAssignCircles)) {
        pendingAssignCircles = [];
        return;
    }
    const validIds = new Set(patwarCircles.map(c => c.id).filter(Boolean));
    const assignedIds = new Set(patwarMappings.map(m => m.circleId).filter(Boolean));
    const assignedKeys = new Set(
        patwarMappings.map(m => `${normalizeEngKey(m.revenueCircle)}___${normalizeEngKey(m.patwarCircle)}`)
    );
    pendingAssignCircles = pendingAssignCircles.filter(item => {
        if (!item) return false;
        if (item.circleId && !validIds.has(item.circleId)) return false;
        if (item.circleId && assignedIds.has(item.circleId)) return false;
        const k = `${normalizeEngKey(item.revenueCircle)}___${normalizeEngKey(item.patwarCircle)}`;
        return !assignedKeys.has(k);
    });
}

function renderPendingAssignCircles() {
    const detailsDiv = document.getElementById('assignCircleDetails');
    const assignBtn = document.getElementById('btnAssignPatwari');

    if (assignBtn) {
        if (pendingAssignCircles.length === 0) {
            assignBtn.innerText = '✅ پٹواری تعینات کریں (Assign Patwari)';
        } else if (pendingAssignCircles.length === 1) {
            assignBtn.innerText = '✅ پٹواری تعینات کریں (1 سرکل)';
        } else {
            assignBtn.innerText = `✅ پٹواری تعینات کریں (${pendingAssignCircles.length} سرکلز)`;
        }
    }

    if (!detailsDiv) return;

    if (pendingAssignCircles.length === 0) {
        detailsDiv.innerHTML = '';
        detailsDiv.classList.add('d-none');
        return;
    }

    const clearAllHtml = pendingAssignCircles.length > 1
        ? `<button type="button" class="btn btn-sm btn-outline-danger py-0 px-2 fw-bold" style="font-size: 0.72rem;" onclick="window.clearPendingAssignCircles()" title="سب ہٹائیں">🗑️ سب ہٹائیں</button>`
        : '';

    const itemsHtml = pendingAssignCircles.map((item, idx) => {
        const urduRev = toUrduName(item.revenueCircle);
        const mouzaCount = (item.mouzas || []).length;
        const urduMouzasTitle = (item.mouzas || []).map(v => toUrduName(v)).join('، ').replace(/"/g, '&quot;');
        return `
            <span class="badge bg-white text-dark border border-success d-inline-flex align-items-center gap-1 py-1 px-2 shadow-sm" title="شامل موضع جات: ${urduMouzasTitle}" style="font-size: 0.78rem; white-space: normal;">
                <span class="fw-bold text-success">${idx + 1}. ${item.patwarCircle}</span>
                <span class="text-muted">(${urduRev} • ${mouzaCount} موضع)</span>
                <button type="button" class="btn btn-sm p-0 px-1 text-danger fw-bold border-0 bg-transparent lh-1" onclick="window.removePendingAssignCircle(${idx})" title="ہٹائیں">✕</button>
            </span>
        `;
    }).join('');

    detailsDiv.innerHTML = `
        <div class="d-flex justify-content-between align-items-center mb-1">
            <span class="small fw-bold text-success">✅ منتخب شدہ (${pendingAssignCircles.length}):</span>
            ${clearAllHtml}
        </div>
        <div class="d-flex flex-wrap gap-1">${itemsHtml}</div>
    `;
    detailsDiv.className = 'p-2 mb-3 bg-success-subtle border border-success rounded';
    detailsDiv.classList.remove('d-none');
}

window.removePendingAssignCircle = (idx) => {
    if (idx < 0 || idx >= pendingAssignCircles.length) return;
    pendingAssignCircles.splice(idx, 1);
    onAssignRevenueCircleChange();
};

function clearPendingAssignCircles() {
    pendingAssignCircles = [];
    onAssignRevenueCircleChange();
}
window.clearPendingAssignCircles = clearPendingAssignCircles;

function onAssignRevenueCircleChange() {
    const revCircle = document.getElementById('assignRevenueCircle')?.value;
    const patwarSelect = document.getElementById('assignPatwarCircle');
    if (!patwarSelect) return;

    prunePendingAssignCircles();
    renderPendingAssignCircles();

    if (!revCircle) {
        patwarSelect.innerHTML = '<option value="">-- پٹوار سرکل منتخب کریں --</option>';
        return;
    }

    const normRev = normalizeEngKey(revCircle);
    const allCirclesInRev = patwarCircles.filter(c => normalizeEngKey(c.revenueCircle) === normRev);
    const mappingsInRev = patwarMappings.filter(m => normalizeEngKey(m.revenueCircle) === normRev);
    const assignedCircleNames = new Set(mappingsInRev.map(m => normalizeEngKey(m.patwarCircle)));
    const assignedCircleIds = new Set(mappingsInRev.map(m => m.circleId).filter(Boolean));
    const pendingCircleIds = new Set(pendingAssignCircles.map(p => p.circleId).filter(Boolean));
    const pendingCircleNamesInRev = new Set(
        pendingAssignCircles
            .filter(p => normalizeEngKey(p.revenueCircle) === normRev)
            .map(p => normalizeEngKey(p.patwarCircle))
    );

    const availableCircles = allCirclesInRev.filter(c =>
        !assignedCircleNames.has(normalizeEngKey(c.circleName)) &&
        (!c.id || !assignedCircleIds.has(c.id)) &&
        !pendingCircleNamesInRev.has(normalizeEngKey(c.circleName)) &&
        (!c.id || !pendingCircleIds.has(c.id))
    );

    if (availableCircles.length === 0) {
        const msg = pendingCircleNamesInRev.size > 0
            ? '-- اس سرکل کے تمام باقی پٹوار سرکلز نیچے منتخب ہو چکے ہیں --'
            : '-- تمام پٹوار سرکلز تفویض ہو چکے ہیں یا کوئی سرکل نہیں بنا --';
        patwarSelect.innerHTML = `<option value="">${msg}</option>`;
        return;
    }

    const placeholder = pendingAssignCircles.length > 0
        ? '-- مزید سرکل منتخب کریں (اختیاری) --'
        : '-- پٹوار سرکل منتخب کریں --';

    patwarSelect.innerHTML = `<option value="">${placeholder}</option>` +
        availableCircles.map(c => `<option value="${c.circleName}">${c.circleName} (${c.mouzas.length} موضع جات)</option>`).join('');

    const searchVal = document.getElementById('searchPatwarCircleInAssign')?.value || '';
    if (searchVal) filterDropdownOptions('assignPatwarCircle', searchVal);
}

function stageCircleForAssignment(revCircle, patwarCircleName) {
    if (!revCircle || !patwarCircleName) return false;
    const circleObj = patwarCircles.find(c =>
        normalizeEngKey(c.revenueCircle) === normalizeEngKey(revCircle) &&
        normalizeEngKey(c.circleName) === normalizeEngKey(patwarCircleName)
    );
    if (!circleObj) return false;

    const alreadyPending = pendingAssignCircles.some(p =>
        (circleObj.id && p.circleId === circleObj.id) ||
        (normalizeEngKey(p.revenueCircle) === normalizeEngKey(circleObj.revenueCircle) &&
         normalizeEngKey(p.patwarCircle) === normalizeEngKey(circleObj.circleName))
    );
    if (!alreadyPending) {
        pendingAssignCircles.push({
            circleId: circleObj.id,
            revenueCircle: circleObj.revenueCircle || revCircle,
            patwarCircle: circleObj.circleName,
            mouzas: Array.isArray(circleObj.mouzas) ? [...circleObj.mouzas] : []
        });
    }
    return true;
}

function onAssignPatwarCircleChange() {
    const revCircle = document.getElementById('assignRevenueCircle')?.value;
    const patwarCircleName = document.getElementById('assignPatwarCircle')?.value;
    if (!revCircle || !patwarCircleName) return;

    if (stageCircleForAssignment(revCircle, patwarCircleName)) {
        const searchPc = document.getElementById('searchPatwarCircleInAssign');
        if (searchPc) searchPc.value = '';
        onAssignRevenueCircleChange();
    }
}

async function handleSavePatwariAssignment(e) {
    e.preventDefault();
    const patwariName = (document.getElementById('patwariNameInput')?.value || '').trim();
    const revCircle = (document.getElementById('assignRevenueCircle')?.value || '').trim();
    const patwarCircle = (document.getElementById('assignPatwarCircle')?.value || '').trim();

    if (revCircle && patwarCircle) {
        stageCircleForAssignment(revCircle, patwarCircle);
    }
    prunePendingAssignCircles();

    if (!patwariName) {
        return alert("براہ کرم پٹواری کا نام درج کریں!");
    }
    if (pendingAssignCircles.length === 0) {
        return alert("براہ کرم کم از کم ایک پٹوار سرکل منتخب کریں!");
    }

    const assignMode = activeWbMode;
    const baseTs = Date.now();
    const nowIso = new Date().toISOString();
    const createdMappings = pendingAssignCircles.map((item, idx) => ({
        id: `${isAitMode(assignMode) ? 'ait_map' : 'map'}_${baseTs}_${idx}`,
        recoveryMode: assignMode,
        circleId: item.circleId,
        patwariName,
        revenueCircle: item.revenueCircle,
        patwarCircle: item.patwarCircle,
        mouzas: item.mouzas,
        createdAt: nowIso,
        updatedAt: nowIso
    }));

    patwarMappings.push(...createdMappings);
    if (activeUid) saveUserCache(activeUid, 'patwari_assignments', patwarMappings, assignMode);

    // Clear staged list & inputs immediately for responsive UX
    const nameEl = document.getElementById('patwariNameInput');
    if (nameEl) nameEl.value = '';
    const searchPc = document.getElementById('searchPatwarCircleInAssign');
    if (searchPc) searchPc.value = '';
    pendingAssignCircles = [];
    onAssignRevenueCircleChange();
    renderCreatedCirclesList();
    renderAssignmentsTable();
    renderMasterMouzasTable();

    if (db && currentUser) {
        const uid = currentUser.uid;
        setCloudStatus("Saving... 🟡");
        try {
            const batch = writeBatch(db);
            createdMappings.forEach(mappingObj => {
                batch.set(doc(db, "users", uid, "patwari_assignments", mappingObj.id), {
                    ...mappingObj,
                    recoveryMode: assignMode,
                    userId: uid,
                    updatedAt: nowIso
                }, { merge: true });
            });
            await batch.commit();
            await syncUserBackupToCloud(assignMode);
        } catch (err) {
            console.warn("Firestore multi patwari_assignments save warning:", err);
        }
        setCloudStatus("Cloud Synced 🟢");
    }

    if (createdMappings.length === 1) {
        alert(`✅ پٹواری "${patwariName}" اور پٹوار سرکل "${createdMappings[0].patwarCircle}" مستقل طور پر آن لائن کلاؤڈ میں محفوظ ہو گئے!`);
    } else {
        const namesList = createdMappings.map(m => m.patwarCircle).join('، ');
        alert(`✅ پٹواری "${patwariName}" کو ${createdMappings.length} پٹوار سرکلز (${namesList}) مستقل طور پر آن لائن کلاؤڈ میں تفویض ہو گئے!`);
    }
}

function getVisibleMouzasForMapping(map) {
    if (!map || !Array.isArray(map.mouzas)) return [];
    const hiddenSet = new Set(
        Array.isArray(map.hiddenMouzas) ? map.hiddenMouzas.map(v => normalizeEngKey(v)) : []
    );
    return map.mouzas.filter(v => !hiddenSet.has(normalizeEngKey(v)));
}

function isMouzaHiddenInMapping(map, village) {
    if (!map || !Array.isArray(map.hiddenMouzas)) return false;
    const nv = normalizeEngKey(village);
    return map.hiddenMouzas.some(v => normalizeEngKey(v) === nv);
}

function renderAssignmentsTable(searchTerm = "") {
    const tbody = document.getElementById('assignmentsTableBody');
    if (!tbody) return;

    // Group multiple Patwar Circles of the same Patwari into a single row
    const grouped = [];
    const groupByKey = new Map();
    patwarMappings.forEach(m => {
        const key = normalizeEngKey(m.patwariName) || m.id;
        if (!groupByKey.has(key)) {
            const grp = { patwariName: m.patwariName, maps: [] };
            groupByKey.set(key, grp);
            grouped.push(grp);
        }
        groupByKey.get(key).maps.push(m);
    });

    let list = grouped;
    if (searchTerm) {
        const term = searchTerm.toLowerCase().trim();
        list = grouped.filter(grp => {
            if (String(grp.patwariName || '').toLowerCase().includes(term)) return true;
            return grp.maps.some(m =>
                String(m.patwarCircle || '').toLowerCase().includes(term) ||
                String(m.revenueCircle || '').toLowerCase().includes(term) ||
                toUrduName(m.revenueCircle).toLowerCase().includes(term) ||
                (m.mouzas || []).some(v => String(v).toLowerCase().includes(term) || toUrduName(v).toLowerCase().includes(term))
            );
        });
    }

    if (list.length === 0) {
        tbody.innerHTML = `<tr><td colspan="6" class="text-center py-4 text-muted">کوئی پٹواری یا پٹوار سرکل تعینات نہیں ہے۔ اوپر فارم سے شامل کریں۔</td></tr>`;
        return;
    }

    tbody.innerHTML = list.map((grp, idx) => {
        const firstMap = grp.maps[0];
        const safeFirstId = String(firstMap.id || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/"/g, '&quot;');

        const uniqueRevCircles = [];
        const seenRev = new Set();
        grp.maps.forEach(m => {
            const nk = normalizeEngKey(m.revenueCircle);
            if (!seenRev.has(nk)) {
                seenRev.add(nk);
                uniqueRevCircles.push(toUrduName(m.revenueCircle));
            }
        });
        const urduCirclesHtml = uniqueRevCircles.join('، ');

        const patwarCirclesHtml = grp.maps.map(m =>
            `<div class="fw-bold ${grp.maps.length > 1 ? 'mb-1' : ''}">${m.patwarCircle}</div>`
        ).join('');

        const mouzasHtml = grp.maps.map(m => {
            const vis = getVisibleMouzasForMapping(m);
            const hiddenCount = Math.max(0, (m.mouzas || []).length - vis.length);
            const visText = vis.length > 0
                ? vis.map(v => toUrduName(v)).join('، ')
                : '<span class="text-danger">(تمام موضع جات مخفی)</span>';
            const hiddenNote = hiddenCount > 0
                ? ` <span class="badge bg-warning-subtle text-dark border border-warning" style="font-size:0.68rem;">${hiddenCount} مخفی</span>`
                : '';
            if (grp.maps.length > 1) {
                return `<div class="mb-1"><span class="text-primary fw-bold">${m.patwarCircle}:</span> ${visText}${hiddenNote}</div>`;
            }
            return `${visText}${hiddenNote}`;
        }).join('');

        const multiBadge = grp.maps.length > 1
            ? `<div class="mt-1"><span class="badge bg-info-subtle text-dark border" style="font-size:0.68rem;">${grp.maps.length} سرکلز</span></div>`
            : '';

        return `
            <tr>
                <td>${idx + 1}</td>
                <td class="fw-bold text-dark fs-6">${grp.patwariName}${multiBadge}</td>
                <td class="fw-bold text-primary">${urduCirclesHtml}</td>
                <td>${patwarCirclesHtml}</td>
                <td class="text-start">${mouzasHtml}</td>
                <td>
                    <div class="btn-group btn-group-sm">
                        <button type="button" class="btn btn-outline-primary py-0 px-2 fw-bold" onclick="window.openEditMappingModal('${safeFirstId}')" title="ترمیم">
                            ✏️ ترمیم
                        </button>
                        <button type="button" class="btn btn-outline-danger py-0 px-2 fw-bold" onclick="window.deletePatwariGroup('${safeFirstId}')" title="حذف">
                            🗑️
                        </button>
                    </div>
                </td>
            </tr>
        `;
    }).join('');
}

function findMappingForPatwarCircle(circleObj) {
    if (!circleObj) return null;
    return patwarMappings.find(m =>
        (circleObj.id && m.circleId === circleObj.id) ||
        (normalizeEngKey(m.revenueCircle) === normalizeEngKey(circleObj.revenueCircle) &&
         normalizeEngKey(m.patwarCircle) === normalizeEngKey(circleObj.circleName))
    ) || null;
}

function getEditModalCurrentMappings() {
    const targetName = normalizeEngKey(editModalOriginalPatwariName || editModalPatwariName);
    if (!targetName) {
        const single = patwarMappings.find(m => m.id === currentEditingMappingId);
        return single ? [single] : [];
    }
    return patwarMappings.filter(m =>
        normalizeEngKey(m.patwariName) === targetName ||
        (currentEditingMappingId && m.id === currentEditingMappingId)
    );
}

function showEditMappingBanner(htmlMsg, type = 'success') {
    const el = document.getElementById('editMappingStatusBanner');
    if (!el) return;
    if (!htmlMsg) {
        el.innerHTML = '';
        el.classList.add('d-none');
        return;
    }
    el.className = `alert alert-${type} py-2 small mb-3`;
    el.innerHTML = htmlMsg;
    el.classList.remove('d-none');
}

function renderEditModalCurrentCircles() {
    const container = document.getElementById('editCurrentPatwariCirclesContainer');
    const countBadge = document.getElementById('editCurrentCirclesCount');
    if (!container) return;

    const currentMaps = getEditModalCurrentMappings();
    if (countBadge) countBadge.innerText = String(currentMaps.length);

    if (currentMaps.length === 0) {
        container.innerHTML = `<div class="text-muted small text-center py-2">اس پٹواری کے پاس فی الحال کوئی پٹوار سرکل تفویض نہیں ہے۔ نیچے فہرست سے سرکل شامل کریں۔</div>`;
        return;
    }

    container.innerHTML = currentMaps.map(m => {
        const urduRev = toUrduName(m.revenueCircle);
        const safeId = String(m.id || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/"/g, '&quot;');
        const allMouzas = Array.isArray(m.mouzas) ? m.mouzas : [];
        const visibleCount = getVisibleMouzasForMapping(m).length;

        const mouzaCheckboxesHtml = allMouzas.map((v, mIdx) => {
            const isChecked = !isMouzaHiddenInMapping(m, v);
            const urduV = toUrduName(v);
            const safeV = String(v || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/"/g, '&quot;');
            const chkId = `chk_edit_vis_${String(m.id || 'm').replace(/[^a-zA-Z0-9_-]/g, '_')}_${mIdx}`;
            return `
                <div class="form-check form-check-inline mb-1 me-2 ${isChecked ? '' : 'opacity-75'}">
                    <input class="form-check-input" type="checkbox" id="${chkId}" ${isChecked ? 'checked' : ''} onchange="window.editModalToggleMouzaVisibility('${safeId}', '${safeV}', this.checked)">
                    <label class="form-check-label small fw-semibold ${isChecked ? 'text-dark' : 'text-decoration-line-through text-danger'}" for="${chkId}">
                        ${urduV}
                    </label>
                </div>
            `;
        }).join('');

        return `
            <div class="p-2 bg-white border border-primary-subtle rounded shadow-sm">
                <div class="d-flex justify-content-between align-items-center gap-2 pb-1 mb-1 border-bottom">
                    <div class="small fw-bold text-dark">
                        ${m.patwarCircle}
                        <span class="badge bg-primary-subtle text-primary border ms-1">${urduRev}</span>
                        <span class="badge ${visibleCount === allMouzas.length ? 'bg-success-subtle text-success' : 'bg-warning-subtle text-dark'} border ms-1">${visibleCount}/${allMouzas.length} موضع</span>
                    </div>
                    <button type="button" class="btn btn-sm btn-outline-danger py-0 px-2 fw-bold text-nowrap" onclick="window.editModalUnassignCircle('${safeId}')" title="اس پٹواری سے ہٹائیں">
                        🗑️ ہٹائیں
                    </button>
                </div>
                <div class="pt-1">
                    <div class="text-muted mb-1" style="font-size: 0.72rem;">☑️ جن موضع جات پر ٹک لگا ہے وہ رپورٹ میں آئیں گے — خشک/بند موضع کا ٹک ہٹا کر ہائیڈ کریں:</div>
                    <div class="d-flex flex-wrap">${mouzaCheckboxesHtml}</div>
                </div>
            </div>
        `;
    }).join('');
}

window.editModalToggleMouzaVisibility = async (mappingId, villageName, isVisible) => {
    const map = patwarMappings.find(m => m.id === mappingId);
    if (!map) return;

    const mode = activeWbMode;
    const normTarget = normalizeEngKey(villageName);
    const hiddenList = Array.isArray(map.hiddenMouzas) ? [...map.hiddenMouzas] : [];

    if (isVisible) {
        map.hiddenMouzas = hiddenList.filter(v => normalizeEngKey(v) !== normTarget);
    } else {
        if (!hiddenList.some(v => normalizeEngKey(v) === normTarget)) {
            hiddenList.push(villageName);
        }
        map.hiddenMouzas = hiddenList;
    }
    map.updatedAt = new Date().toISOString();

    if (activeUid) saveUserCache(activeUid, 'patwari_assignments', patwarMappings, mode);
    renderEditModalCurrentCircles();
    renderAssignmentsTable();

    const repCircleVal = document.getElementById('reportCircleSelect')?.value;
    if (repCircleVal) handleGenerateReport();

    await savePatwarMappingToCloud(map, mode);
};

function renderEditTransferChoicePanel() {
    const panel = document.getElementById('editTransferChoicePanel');
    if (!panel) return;
    if (!editPendingTransfer) {
        panel.innerHTML = '';
        panel.classList.add('d-none');
        return;
    }

    const activePatwari = editModalPatwariName || editModalOriginalPatwariName || 'اس پٹواری';
    const otherPatwari = editPendingTransfer.otherPatwariName || 'دوسرے پٹواری';
    const targetCircleName = editPendingTransfer.targetCircleName;

    // Collect currently empty/unassigned circles for Option 2 replacement dropdown
    const emptyCircles = patwarCircles.filter(c => !findMappingForPatwarCircle(c));
    const emptyOptionsHtml = emptyCircles.map(c => {
        const urduRev = toUrduName(c.revenueCircle);
        return `<option value="${c.id}">${c.circleName} (${urduRev} • ${(c.mouzas || []).length} موضع)</option>`;
    }).join('');

    const option2Html = emptyCircles.length > 0
        ? `
            <div class="mt-2 p-2 bg-white border rounded">
                <div class="small fw-bold text-primary mb-1">🔁 یا "${activePatwari}" کو یہ سرکل دیں اور "${otherPatwari}" کو دوسرا خالی سرکل دیں:</div>
                <div class="d-flex flex-wrap gap-2 align-items-center">
                    <select class="form-select form-select-sm fw-bold flex-grow-1" id="editTransferReplacementCircleSelect">
                        <option value="">-- "${otherPatwari}" کے لیے نیا پٹوار سرکل منتخب کریں --</option>
                        ${emptyOptionsHtml}
                    </select>
                    <button type="button" class="btn btn-sm btn-success fw-bold" onclick="window.editModalExecuteTransfer(true)">
                        ✅ دونوں تبدیلیاں محفوظ کریں
                    </button>
                </div>
            </div>
        `
        : `
            <div class="mt-2 p-2 bg-white border rounded small text-muted">
                💡 اس وقت کوئی خالی پٹوار سرکل موجود نہیں۔ آپ اوپر والے بٹن سے "${otherPatwari}" سے حذف کر کے "${activePatwari}" کو دے سکتے ہیں اور پھر "${otherPatwari}" کے لیے نیا سرکل منتخب کر سکتے ہیں۔
            </div>
        `;

    panel.innerHTML = `
        <div class="d-flex justify-content-between align-items-start gap-2 mb-2">
            <div class="small fw-bold text-dark">
                ⚠️ "${targetCircleName}" اس وقت پٹواری <span class="text-danger">"${otherPatwari}"</span> کے پاس ہے — آپ کیا کرنا چاہتے ہیں؟
            </div>
            <button type="button" class="btn btn-sm btn-outline-secondary py-0 px-2 fw-bold" onclick="window.editModalCancelTransfer()">✕ کینسل</button>
        </div>
        <div class="d-flex flex-wrap gap-2">
            <button type="button" class="btn btn-sm btn-danger fw-bold" onclick="window.editModalExecuteTransfer(false)">
                🗑️ "${otherPatwari}" سے حذف کر کے "${activePatwari}" کو دیں
            </button>
        </div>
        ${option2Html}
    `;
    panel.classList.remove('d-none');
}

function renderEditModalAvailableCircles() {
    const container = document.getElementById('editPatwarCirclesListContainer');
    if (!container) return;

    const selectedRev = document.getElementById('editRevenueCircle')?.value || 'all';
    const searchTerm = (document.getElementById('editSearchPatwarCircleInput')?.value || '').toLowerCase().trim();
    const activeNameKey = normalizeEngKey(editModalOriginalPatwariName || editModalPatwariName);
    const currentMaps = getEditModalCurrentMappings();
    const currentCircleIds = new Set(currentMaps.map(m => m.circleId).filter(Boolean));
    const currentCircleKeys = new Set(currentMaps.map(m => `${normalizeEngKey(m.revenueCircle)}___${normalizeEngKey(m.patwarCircle)}`));

    let list = patwarCircles.filter(c => {
        if (selectedRev !== 'all' && normalizeEngKey(c.revenueCircle) !== normalizeEngKey(selectedRev)) {
            return false;
        }
        const key = `${normalizeEngKey(c.revenueCircle)}___${normalizeEngKey(c.circleName)}`;
        if ((c.id && currentCircleIds.has(c.id)) || currentCircleKeys.has(key)) {
            return false;
        }
        const holder = findMappingForPatwarCircle(c);
        if (holder && activeNameKey && normalizeEngKey(holder.patwariName) === activeNameKey) {
            return false;
        }
        if (searchTerm) {
            const urduRev = toUrduName(c.revenueCircle).toLowerCase();
            const mouzasText = (c.mouzas || []).map(v => `${v} ${toUrduName(v)}`).join(' ').toLowerCase();
            const holderName = holder ? holder.patwariName.toLowerCase() : 'خالی empty';
            const hay = `${c.circleName} ${c.revenueCircle} ${urduRev} ${mouzasText} ${holderName}`.toLowerCase();
            if (!hay.includes(searchTerm)) return false;
        }
        return true;
    });

    // Sort empty/unassigned circles first so they are easy to spot
    list.sort((a, b) => {
        const ha = findMappingForPatwarCircle(a) ? 1 : 0;
        const hb = findMappingForPatwarCircle(b) ? 1 : 0;
        if (ha !== hb) return ha - hb;
        return String(a.circleName || '').localeCompare(String(b.circleName || ''));
    });

    if (list.length === 0) {
        container.innerHTML = `<div class="text-muted small text-center py-3">اس فلٹر میں مزید کوئی پٹوار سرکل موجود نہیں ہے۔</div>`;
        return;
    }

    container.innerHTML = list.map(c => {
        const holder = findMappingForPatwarCircle(c);
        const urduRev = toUrduName(c.revenueCircle);
        const urduMouzas = (c.mouzas || []).map(v => toUrduName(v)).join('، ');
        const safeCircleId = String(c.id || '').replace(/'/g, "\\'");

        if (!holder) {
            return `
                <div class="d-flex justify-content-between align-items-center gap-2 p-2 bg-white border border-success-subtle rounded">
                    <div class="small">
                        <div class="fw-bold text-dark">
                            ${c.circleName}
                            <span class="badge bg-success-subtle text-success border border-success ms-1">🟢 خالی (دستیاب)</span>
                            <span class="badge bg-light text-secondary border ms-1">${urduRev}</span>
                        </div>
                        <div class="text-muted" style="font-size: 0.76rem;">موضع جات: ${urduMouzas}</div>
                    </div>
                    <button type="button" class="btn btn-sm btn-success py-1 px-2 fw-bold text-nowrap" onclick="window.editModalAssignEmptyCircle('${safeCircleId}')">
                        ➕ شامل کریں
                    </button>
                </div>
            `;
        }

        const safeOtherId = String(holder.id || '').replace(/'/g, "\\'");
        return `
            <div class="d-flex justify-content-between align-items-center gap-2 p-2 bg-white border border-warning-subtle rounded">
                <div class="small">
                    <div class="fw-bold text-dark">
                        ${c.circleName}
                        <span class="badge bg-warning-subtle text-dark border border-warning ms-1">🟠 موجودہ پٹواری: ${holder.patwariName}</span>
                        <span class="badge bg-light text-secondary border ms-1">${urduRev}</span>
                    </div>
                    <div class="text-muted" style="font-size: 0.76rem;">موضع جات: ${urduMouzas}</div>
                </div>
                <button type="button" class="btn btn-sm btn-outline-warning text-dark py-1 px-2 fw-bold text-nowrap" onclick="window.editModalOpenTransfer('${safeCircleId}', '${safeOtherId}')">
                    🔄 اس کو دیں / تبدیل کریں
                </button>
            </div>
        `;
    }).join('');
}

window.openEditMappingModal = (id) => {
    const map = patwarMappings.find(m => m.id === id);
    if (!map) return;

    currentEditingMappingId = id;
    editModalPatwariName = map.patwariName || '';
    editModalOriginalPatwariName = map.patwariName || '';
    editPendingTransfer = null;

    document.getElementById('editMappingId').value = id;
    document.getElementById('editPatwariName').value = editModalPatwariName;

    const revSelect = document.getElementById('editRevenueCircle');
    if (revSelect) {
        const circles = Array.from(new Set([
            ...getUniqueCircles(),
            ...patwarCircles.map(c => c.revenueCircle).filter(Boolean)
        ])).sort();
        revSelect.innerHTML = '<option value="all">تمام قانونگوئی / ریونیو سرکلز</option>' +
            circles.map(c => `<option value="${c}">${toUrduName(c)} (${c})</option>`).join('');
        revSelect.value = circles.includes(map.revenueCircle) ? map.revenueCircle : 'all';
    }

    const searchEl = document.getElementById('editSearchPatwarCircleInput');
    if (searchEl) searchEl.value = '';
    showEditMappingBanner('');
    renderEditTransferChoicePanel();
    renderEditModalCurrentCircles();
    renderEditModalAvailableCircles();

    const modalEl = document.getElementById('editMappingModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        const modal = window.bootstrap.Modal.getOrCreateInstance(modalEl);
        modal.show();
    }
};

window.editModalAssignEmptyCircle = async (circleId) => {
    const circleObj = patwarCircles.find(c => c.id === circleId);
    if (!circleObj) return;

    const patwariName = (document.getElementById('editPatwariName')?.value || editModalPatwariName || '').trim();
    if (!patwariName) {
        return alert("براہ کرم پہلے اوپر نام پٹواری درج کریں!");
    }

    const existingHolder = findMappingForPatwarCircle(circleObj);
    if (existingHolder) {
        return window.editModalOpenTransfer(circleId, existingHolder.id);
    }

    const assignMode = activeWbMode;
    const nowIso = new Date().toISOString();
    const newMapping = {
        id: `${isAitMode(assignMode) ? 'ait_map' : 'map'}_${Date.now()}`,
        recoveryMode: assignMode,
        circleId: circleObj.id,
        patwariName,
        revenueCircle: circleObj.revenueCircle,
        patwarCircle: circleObj.circleName,
        mouzas: Array.isArray(circleObj.mouzas) ? [...circleObj.mouzas] : [],
        createdAt: nowIso,
        updatedAt: nowIso
    };

    patwarMappings.push(newMapping);
    currentEditingMappingId = newMapping.id;
    editModalOriginalPatwariName = patwariName;
    editModalPatwariName = patwariName;
    editPendingTransfer = null;

    if (activeUid) saveUserCache(activeUid, 'patwari_assignments', patwarMappings, assignMode);
    await savePatwarMappingToCloud(newMapping, assignMode);

    renderEditTransferChoicePanel();
    renderEditModalCurrentCircles();
    renderEditModalAvailableCircles();
    onAssignRevenueCircleChange();
    renderCreatedCirclesList();
    renderAssignmentsTable();
    renderMasterMouzasTable();
    showEditMappingBanner(`✅ پٹوار سرکل "${circleObj.circleName}" کامیابی سے پٹواری "${patwariName}" کو شامل کر دیا گیا!`);
};

window.editModalUnassignCircle = async (mappingId) => {
    const map = patwarMappings.find(m => m.id === mappingId);
    if (!map) return;

    const unassignMode = activeWbMode;
    patwarMappings = patwarMappings.filter(m => m.id !== mappingId);
    if (currentEditingMappingId === mappingId) {
        const remainingForPatwari = getEditModalCurrentMappings();
        currentEditingMappingId = remainingForPatwari[0]?.id || null;
    }

    if (activeUid) saveUserCache(activeUid, 'patwari_assignments', patwarMappings, unassignMode);
    await deletePatwarMappingFromCloud(mappingId, unassignMode);

    editPendingTransfer = null;
    renderEditTransferChoicePanel();
    renderEditModalCurrentCircles();
    renderEditModalAvailableCircles();
    onAssignRevenueCircleChange();
    renderCreatedCirclesList();
    renderAssignmentsTable();
    renderMasterMouzasTable();
    showEditMappingBanner(`🗑️ "${map.patwarCircle}" کو "${map.patwariName}" سے ہٹا دیا گیا، اب آپ کوئی اور سرکل شامل کر سکتے ہیں۔`, 'info');
};

window.editModalOpenTransfer = (circleId, otherMappingId) => {
    const circleObj = patwarCircles.find(c => c.id === circleId);
    const otherMap = patwarMappings.find(m => m.id === otherMappingId) || findMappingForPatwarCircle(circleObj);
    if (!circleObj || !otherMap) return;

    editPendingTransfer = {
        targetCircleId: circleObj.id,
        targetRevCircle: circleObj.revenueCircle,
        targetCircleName: circleObj.circleName,
        targetMouzas: Array.isArray(circleObj.mouzas) ? [...circleObj.mouzas] : [],
        otherMappingId: otherMap.id,
        otherPatwariName: otherMap.patwariName
    };
    renderEditTransferChoicePanel();
};

window.editModalCancelTransfer = () => {
    editPendingTransfer = null;
    renderEditTransferChoicePanel();
};

window.editModalSwitchToPatwari = (patwariName, preferredRevCircle = 'all') => {
    if (!patwariName) return;
    const matchMap = patwarMappings.find(m => normalizeEngKey(m.patwariName) === normalizeEngKey(patwariName));
    currentEditingMappingId = matchMap ? matchMap.id : null;
    editModalPatwariName = patwariName;
    editModalOriginalPatwariName = patwariName;
    editPendingTransfer = null;

    document.getElementById('editMappingId').value = currentEditingMappingId || '';
    document.getElementById('editPatwariName').value = patwariName;

    const revSelect = document.getElementById('editRevenueCircle');
    if (revSelect && preferredRevCircle && Array.from(revSelect.options).some(o => o.value === preferredRevCircle)) {
        revSelect.value = preferredRevCircle;
    }

    renderEditTransferChoicePanel();
    renderEditModalCurrentCircles();
    renderEditModalAvailableCircles();
    showEditMappingBanner(`👤 اب آپ پٹواری <strong>"${patwariName}"</strong> کے پٹوار سرکلز میں ترمیم یا نیا سرکل شامل کر رہے ہیں۔`, 'primary');
};

window.editModalExecuteTransfer = async (withReplacement = false) => {
    if (!editPendingTransfer) return;
    const { targetCircleId, targetRevCircle, targetCircleName, targetMouzas, otherMappingId, otherPatwariName } = editPendingTransfer;
    const activePatwari = (document.getElementById('editPatwariName')?.value || editModalPatwariName || '').trim();
    if (!activePatwari) {
        return alert("براہ کرم پہلے اوپر نام پٹواری درج کریں!");
    }

    const otherMap = patwarMappings.find(m => m.id === otherMappingId);
    const mode = activeWbMode;
    const nowIso = new Date().toISOString();
    const safeOtherPatwariJs = String(otherPatwariName || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/"/g, '&quot;');
    const safeRevJs = String(targetRevCircle || 'all').replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/"/g, '&quot;');

    if (withReplacement) {
        const repCircleId = document.getElementById('editTransferReplacementCircleSelect')?.value;
        if (!repCircleId) {
            return alert(`براہ کرم "${otherPatwariName}" کے لیے نیا پٹوار سرکل منتخب کریں!`);
        }
        const repCircleObj = patwarCircles.find(c => c.id === repCircleId);
        if (!repCircleObj) {
            return alert("منتخب کردہ متبادل پٹوار سرکل نہیں مل سکا!");
        }

        // 1. Assign target circle to activePatwari
        const newActiveMap = {
            id: `${isAitMode(mode) ? 'ait_map' : 'map'}_${Date.now()}_0`,
            recoveryMode: mode,
            circleId: targetCircleId,
            patwariName: activePatwari,
            revenueCircle: targetRevCircle,
            patwarCircle: targetCircleName,
            mouzas: targetMouzas,
            createdAt: nowIso,
            updatedAt: nowIso
        };
        patwarMappings.push(newActiveMap);
        currentEditingMappingId = newActiveMap.id;

        // 2. Update otherMap to repCircleObj (preserving otherPatwariName)
        let savedOtherMap = null;
        if (otherMap) {
            otherMap.circleId = repCircleObj.id;
            otherMap.revenueCircle = repCircleObj.revenueCircle;
            otherMap.patwarCircle = repCircleObj.circleName;
            otherMap.mouzas = Array.isArray(repCircleObj.mouzas) ? [...repCircleObj.mouzas] : [];
            otherMap.updatedAt = nowIso;
            savedOtherMap = otherMap;
        } else {
            savedOtherMap = {
                id: `${isAitMode(mode) ? 'ait_map' : 'map'}_${Date.now()}_1`,
                recoveryMode: mode,
                circleId: repCircleObj.id,
                patwariName: otherPatwariName,
                revenueCircle: repCircleObj.revenueCircle,
                patwarCircle: repCircleObj.circleName,
                mouzas: Array.isArray(repCircleObj.mouzas) ? [...repCircleObj.mouzas] : [],
                createdAt: nowIso,
                updatedAt: nowIso
            };
            patwarMappings.push(savedOtherMap);
        }

        if (activeUid) saveUserCache(activeUid, 'patwari_assignments', patwarMappings, mode);
        if (db && currentUser) {
            const uid = currentUser.uid;
            setCloudStatus("Saving... 🟡");
            try {
                const batch = writeBatch(db);
                batch.set(doc(db, "users", uid, "patwari_assignments", newActiveMap.id), {
                    ...newActiveMap, recoveryMode: mode, userId: uid, updatedAt: nowIso
                }, { merge: true });
                batch.set(doc(db, "users", uid, "patwari_assignments", savedOtherMap.id), {
                    ...savedOtherMap, recoveryMode: mode, userId: uid, updatedAt: nowIso
                }, { merge: true });
                await batch.commit();
                await syncUserBackupToCloud(mode);
            } catch (err) {
                console.warn("Firestore transfer swap warning:", err);
            }
            setCloudStatus("Cloud Synced 🟢");
        }

        editModalOriginalPatwariName = activePatwari;
        editModalPatwariName = activePatwari;
        editPendingTransfer = null;
        renderEditTransferChoicePanel();
        renderEditModalCurrentCircles();
        renderEditModalAvailableCircles();
        onAssignRevenueCircleChange();
        renderCreatedCirclesList();
        renderAssignmentsTable();
        renderMasterMouzasTable();

        showEditMappingBanner(`
            <div class="d-flex flex-wrap justify-content-between align-items-center gap-2">
                <span>✅ "${targetCircleName}" اب "${activePatwari}" کو مل گیا اور "${otherPatwariName}" کو "${repCircleObj.circleName}" دے دیا گیا!</span>
                <button type="button" class="btn btn-sm btn-outline-primary py-0 px-2 fw-bold" onclick="window.editModalSwitchToPatwari('${safeOtherPatwariJs}', '${safeRevJs}')">
                    👤 "${otherPatwariName}" کے سرکلز دیکھیں / مزید شامل کریں
                </button>
            </div>
        `);
        return;
    }

    // Choice 1: Remove from otherPatwari and assign to activePatwari
    if (otherMap) {
        patwarMappings = patwarMappings.filter(m => m.id !== otherMap.id);
    }
    const newActiveMap = {
        id: `${isAitMode(mode) ? 'ait_map' : 'map'}_${Date.now()}`,
        recoveryMode: mode,
        circleId: targetCircleId,
        patwariName: activePatwari,
        revenueCircle: targetRevCircle,
        patwarCircle: targetCircleName,
        mouzas: targetMouzas,
        createdAt: nowIso,
        updatedAt: nowIso
    };
    patwarMappings.push(newActiveMap);
    currentEditingMappingId = newActiveMap.id;
    editModalOriginalPatwariName = activePatwari;
    editModalPatwariName = activePatwari;
    editPendingTransfer = null;

    if (activeUid) saveUserCache(activeUid, 'patwari_assignments', patwarMappings, mode);
    if (otherMap) {
        await deletePatwarMappingFromCloud(otherMap.id, mode);
    }
    await savePatwarMappingToCloud(newActiveMap, mode);

    renderEditTransferChoicePanel();
    renderEditModalCurrentCircles();
    renderEditModalAvailableCircles();
    onAssignRevenueCircleChange();
    renderCreatedCirclesList();
    renderAssignmentsTable();
    renderMasterMouzasTable();

    showEditMappingBanner(`
        <div class="d-flex flex-wrap justify-content-between align-items-center gap-2">
            <span>✅ "${targetCircleName}" کو "${otherPatwariName}" سے حذف کر کے "${activePatwari}" کو دے دیا گیا!</span>
            <button type="button" class="btn btn-sm btn-primary py-0 px-2 fw-bold" onclick="window.editModalSwitchToPatwari('${safeOtherPatwariJs}', '${safeRevJs}')">
                👤 اب "${otherPatwariName}" کو نیا سرکل دیں
            </button>
        </div>
    `);
};

async function handleSaveEditedMapping() {
    const pName = (document.getElementById('editPatwariName')?.value || '').trim();
    if (!pName) {
        return alert("نام پٹواری لازمی ہے!");
    }

    const mode = activeWbMode;
    const currentMaps = getEditModalCurrentMappings();
    const nowIso = new Date().toISOString();

    if (currentMaps.length > 0 && normalizeEngKey(pName) !== normalizeEngKey(editModalOriginalPatwariName)) {
        currentMaps.forEach(m => {
            m.patwariName = pName;
            m.updatedAt = nowIso;
        });
        editModalOriginalPatwariName = pName;
        editModalPatwariName = pName;

        if (activeUid) saveUserCache(activeUid, 'patwari_assignments', patwarMappings, mode);
        if (db && currentUser) {
            const uid = currentUser.uid;
            setCloudStatus("Saving... 🟡");
            try {
                const batch = writeBatch(db);
                currentMaps.forEach(m => {
                    batch.set(doc(db, "users", uid, "patwari_assignments", m.id), {
                        ...m, recoveryMode: mode, userId: uid, updatedAt: nowIso
                    }, { merge: true });
                });
                await batch.commit();
                await syncUserBackupToCloud(mode);
            } catch (err) {
                console.warn("Firestore rename patwari warning:", err);
            }
            setCloudStatus("Cloud Synced 🟢");
        }
    }

    const modalEl = document.getElementById('editMappingModal');
    const modal = modalEl ? window.bootstrap?.Modal?.getInstance(modalEl) : null;
    if (modal) modal.hide();

    editPendingTransfer = null;
    renderCreatedCirclesList();
    renderAssignmentsTable();
    renderMasterMouzasTable();
}

window.deletePatwariGroup = async (firstMappingId) => {
    const firstMap = patwarMappings.find(m => m.id === firstMappingId);
    if (!firstMap) return;

    const pKey = normalizeEngKey(firstMap.patwariName);
    const matchingMaps = patwarMappings.filter(m =>
        pKey ? normalizeEngKey(m.patwariName) === pKey : m.id === firstMappingId
    );
    const delMode = activeWbMode;

    const confirmMsg = matchingMaps.length > 1
        ? `کیا آپ واقعی پٹواری "${firstMap.patwariName}" کے تمام ${matchingMaps.length} پٹوار سرکلز حذف کرنا چاہتے ہیں؟ یہ سب سرکلز دوبارہ دستیاب ہو جائیں گے۔`
        : `کیا آپ واقعی پٹواری "${firstMap.patwariName}" کی تقرری حذف کرنا چاہتے ہیں؟ پٹوار سرکل دوبارہ دستیاب ہو جائے گا۔`;

    if (!confirm(confirmMsg)) return;

    const removeIds = new Set(matchingMaps.map(m => m.id));
    patwarMappings = patwarMappings.filter(m => !removeIds.has(m.id));
    if (activeUid) saveUserCache(activeUid, 'patwari_assignments', patwarMappings, delMode);

    for (const rm of matchingMaps) {
        await deletePatwarMappingFromCloud(rm.id, delMode);
    }

    onAssignRevenueCircleChange();
    renderCreatedCirclesList();
    renderAssignmentsTable();
    renderMasterMouzasTable();
};

window.deleteMapping = async (id) => {
    const map = patwarMappings.find(m => m.id === id);
    if (!map) return;
    if (confirm(`کیا آپ واقعی پٹواری "${map.patwariName}" کی تقرری حذف کرنا چاہتے ہیں؟ پٹوار سرکل دوبارہ دستیاب ہو جائے گا۔`)) {
        patwarMappings = patwarMappings.filter(m => m.id !== id);
        if (activeUid) saveUserCache(activeUid, 'patwari_assignments', patwarMappings);
        await deletePatwarMappingFromCloud(id);
        onAssignRevenueCircleChange();
        renderCreatedCirclesList();
        renderAssignmentsTable();
        renderMasterMouzasTable();
    }
};

function filterDropdownOptions(selectId, term) {
    const select = document.getElementById(selectId);
    if (!select) return;
    const t = term.toLowerCase().trim();
    for (let i = 0; i < select.options.length; i++) {
        const opt = select.options[i];
        if (opt.value === "") continue;
        opt.style.display = opt.text.toLowerCase().includes(t) ? "" : "none";
    }
}

// ==========================================================================
// 5. AUTOMATED 1-PAGE RECOVERY REPORT GENERATOR
// ==========================================================================
function normalizeEngKey(str) {
    return String(str || '').trim().toLowerCase().replace(/\s+/g, ' ');
}

function stripMouzaPrefix(str) {
    return normalizeEngKey(str).replace(/^(mouza|mauza|moza)\s+/, '').trim();
}

function cleanHeaderToken(str) {
    return String(str || '')
        .replace(/[\u200B-\u200D\uFEFF]/g, '')
        .replace(/\u00A0/g, ' ')
        .trim()
        .toLowerCase()
        .replace(/[_-]+/g, ' ')
        .replace(/\s+/g, ' ');
}

function getExcelField(row, candidates) {
    if (!row || typeof row !== 'object') return '';
    for (let i = 0; i < candidates.length; i++) {
        if (row[candidates[i]] !== undefined && row[candidates[i]] !== null && String(row[candidates[i]]).trim() !== '') {
            return row[candidates[i]];
        }
    }
    const normalizedCandSet = new Set(candidates.map(c => cleanHeaderToken(c)));
    const compactCandSet = new Set(candidates.map(c => cleanHeaderToken(c).replace(/[\s.]+/g, '')).filter(Boolean));
    const keys = Object.keys(row);
    for (let k = 0; k < keys.length; k++) {
        const nk = cleanHeaderToken(keys[k]);
        if (normalizedCandSet.has(nk)) {
            const val = row[keys[k]];
            if (val !== undefined && val !== null && String(val).trim() !== '') {
                return val;
            }
        }
    }
    for (let k = 0; k < keys.length; k++) {
        const ck = cleanHeaderToken(keys[k]).replace(/[\s.]+/g, '');
        if (ck && compactCandSet.has(ck)) {
            const val = row[keys[k]];
            if (val !== undefined && val !== null && String(val).trim() !== '') {
                return val;
            }
        }
    }
    return '';
}

function fixSheetRef(sheet) {
    if (!sheet || typeof sheet !== 'object') return sheet;
    let maxR = 0, maxC = 0;
    let minR = Infinity, minC = Infinity;
    let cellCount = 0;
    const keys = Object.keys(sheet);
    for (let i = 0; i < keys.length; i++) {
        const k = keys[i];
        if (k[0] === '!' || !/^[A-Za-z]{1,3}\d+$/.test(k)) continue;
        try {
            const pos = XLSX.utils.decode_cell(k);
            if (pos && Number.isFinite(pos.r) && Number.isFinite(pos.c)) {
                cellCount++;
                if (pos.r < minR) minR = pos.r;
                if (pos.c < minC) minC = pos.c;
                if (pos.r > maxR) maxR = pos.r;
                if (pos.c > maxC) maxC = pos.c;
            }
        } catch (e) {}
    }
    if (cellCount > 0) {
        const computedRange = XLSX.utils.encode_range({ s: { r: minR, c: minC }, e: { r: maxR, c: maxC } });
        if (!sheet['!ref']) {
            sheet['!ref'] = computedRange;
        } else {
            try {
                const cur = XLSX.utils.decode_range(sheet['!ref']);
                const merged = {
                    s: { r: Math.min(cur.s.r, minR), c: Math.min(cur.s.c, minC) },
                    e: { r: Math.max(cur.e.r, maxR), c: Math.max(cur.e.c, maxC) }
                };
                sheet['!ref'] = XLSX.utils.encode_range(merged);
            } catch (e) {
                sheet['!ref'] = computedRange;
            }
        }
    }
    return sheet;
}

function aoaToRowObjectsWithMeta(aoa) {
    if (!Array.isArray(aoa) || aoa.length === 0) return { rows: [], score: 0 };
    const headerKeywords = new Set([
        'revenuecircle name', 'revenuecirclename', 'revenuecircle', 'revenue circle', 'circle name', 'circlename', 'circle', 'qanungoi', 'kanongoi',
        'village', 'village name', 'villagename', 'mouza', 'mouza name', 'mouzaname', 'mauza',
        'total abiana', 'totalabiana', 'abiana', 'total ait', 'totalait', 'ait', 'ait amount', 'ait demand', 'total tax', 'tax', 'total demand', 'totaldemand', 'demand', 'status', 'payment status', 'paymentstatus', 'bill status', 'billstatus',
        'paid amount', 'paidamount', 'unpaid amount', 'unpaidamount', 'division', 'district', 'tehsil',
        'wasilbaki', 'wasil baqi', 'lumberdar', 'paid by', 'paidby', 'year', 'season',
        'ریونیو سرکل', 'قانونگوئی', 'موضع', 'گاؤں', 'کل ابیانہ', 'کل اے آئی ٹی', 'کل ٹیکس', 'اسٹیٹس'
    ]);

    let headerRowIdx = -1;
    let bestScore = 0;
    const scanLimit = Math.min(aoa.length, 30);
    for (let r = 0; r < scanLimit; r++) {
        const row = aoa[r];
        if (!Array.isArray(row)) continue;
        let score = 0;
        for (let c = 0; c < row.length; c++) {
            const tok = cleanHeaderToken(row[c]);
            if (tok && headerKeywords.has(tok)) score++;
        }
        if (score > bestScore) {
            bestScore = score;
            headerRowIdx = r;
        }
    }

    if (headerRowIdx === -1) {
        headerRowIdx = aoa.findIndex(r => Array.isArray(r) && r.some(cell => String(cell ?? '').trim() !== ''));
        if (headerRowIdx === -1) return { rows: [], score: 0 };
    }

    const rawHeaders = aoa[headerRowIdx] || [];
    const headers = rawHeaders.map((h, idx) => {
        const cleaned = String(h ?? '').replace(/[\u200B-\u200D\uFEFF]/g, '').replace(/\u00A0/g, ' ').trim();
        return cleaned || `__COL_${idx}`;
    });

    const objects = [];
    for (let r = headerRowIdx + 1; r < aoa.length; r++) {
        const row = aoa[r];
        if (!Array.isArray(row)) continue;
        let hasValue = false;
        const obj = {};
        for (let c = 0; c < headers.length; c++) {
            const val = row[c] !== undefined && row[c] !== null ? row[c] : '';
            if (String(val).trim() !== '') hasValue = true;
            obj[headers[c]] = typeof val === 'string' ? val.replace(/\u00A0/g, ' ').trim() : val;
        }
        if (hasValue) objects.push(obj);
    }
    return { rows: objects, score: bestScore };
}

function decodeBufferSmart(bytes) {
    if (bytes.length >= 2 && bytes[0] === 0xFF && bytes[1] === 0xFE) {
        return new TextDecoder('utf-16le').decode(bytes);
    }
    if (bytes.length >= 2 && bytes[0] === 0xFE && bytes[1] === 0xFF) {
        return new TextDecoder('utf-16be').decode(bytes);
    }
    let nullOdd = 0;
    const sampleLen = Math.min(bytes.length, 200);
    for (let i = 1; i < sampleLen; i += 2) {
        if (bytes[i] === 0) nullOdd++;
    }
    if (sampleLen > 20 && nullOdd > sampleLen * 0.3) {
        return new TextDecoder('utf-16le').decode(bytes);
    }
    return new TextDecoder('utf-8').decode(bytes);
}

function decodeQuotedPrintableIfNeeded(text) {
    if (!/Content-Transfer-Encoding:\s*quoted-printable|=3D<|xmlns:x=3D/i.test(text.slice(0, 16384))) {
        return text;
    }
    return text
        .replace(/=\r?\n/g, '')
        .replace(/=([0-9A-Fa-f]{2})/g, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
}

function extractRowsViaHtmlRegex(htmlFragment) {
    const trMatches = htmlFragment.match(/<tr\b[^>]*>[\s\S]*?(?=<\/tr>|<tr\b|<\/table>|$)/gi);
    if (!trMatches || trMatches.length === 0) return { rows: [], score: 0 };

    const decoderEl = document.createElement('textarea');
    const decodeHtmlText = (raw) => {
        const noTags = raw
            .replace(/<br\s*\/?>/gi, ' ')
            .replace(/<[^>]+>/g, ' ');
        decoderEl.innerHTML = noTags;
        return (decoderEl.value || '')
            .replace(/\u00A0/g, ' ')
            .replace(/\s+/g, ' ')
            .trim();
    };

    const aoa = [];
    for (let i = 0; i < trMatches.length; i++) {
        const trHtml = trMatches[i];
        const cells = trHtml.match(/<(td|th)\b[^>]*>[\s\S]*?(?=<\/(?:td|th)>|<(?:td|th)\b|<\/tr>|$)/gi);
        if (!cells || cells.length === 0) continue;
        const rowArr = cells.map(cellHtml => {
            const inner = cellHtml.replace(/^<(?:td|th)\b[^>]*>/i, '').replace(/<\/(?:td|th)>\s*$/i, '');
            return decodeHtmlText(inner);
        });
        if (rowArr.some(v => v !== '')) aoa.push(rowArr);
    }
    return aoaToRowObjectsWithMeta(aoa);
}

function parseHtmlTablesToRows(htmlText) {
    let cleanedHtml = decodeQuotedPrintableIfNeeded(htmlText)
        .replace(/<br\s*\/?>/gi, ' ')
        .replace(/<(style|title|script|textarea)(\b[^>]*?)\/>/gi, '<$1$2></$1>');

    const extractFromDom = (htmlStr) => {
        const doc = new DOMParser().parseFromString(htmlStr, 'text/html');
        const tables = Array.from(doc.querySelectorAll('table'));
        const candidates = [];

        tables.forEach(table => {
            const directRows = Array.from(table.querySelectorAll('tr')).filter(tr => tr.closest('table') === table);
            const aoa = directRows.map(tr =>
                Array.from(tr.querySelectorAll('td, th'))
                    .filter(cell => cell.closest('tr') === tr)
                    .map(cell => (cell.textContent || '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim())
            ).filter(r => r.length > 0);
            const res = aoaToRowObjectsWithMeta(aoa);
            if (res.rows.length > 0) candidates.push(res);
        });

        const scored = candidates.filter(c => c.score > 0);
        if (scored.length > 0) {
            const bestScore = Math.max(...scored.map(c => c.score));
            const merged = [];
            scored.forEach(c => { if (c.score === bestScore || c.score >= 2) merged.push(...c.rows); });
            return { rows: merged, score: bestScore };
        }

        if (candidates.length > 0) {
            const mergedFallback = [];
            candidates.forEach(c => mergedFallback.push(...c.rows));
            return { rows: mergedFallback, score: 0 };
        }

        // Fallback if <tr> exists without a proper <table> container
        const looseTrs = Array.from(doc.querySelectorAll('tr'));
        if (looseTrs.length > 0) {
            const aoa = looseTrs.map(tr =>
                Array.from(tr.querySelectorAll('td, th'))
                    .filter(cell => cell.closest('tr') === tr)
                    .map(cell => (cell.textContent || '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim())
            ).filter(r => r.length > 0);
            const looseRes = aoaToRowObjectsWithMeta(aoa);
            if (looseRes.rows.length > 0) return looseRes;
        }
        return { rows: [], score: 0 };
    };

    let res = extractFromDom(cleanedHtml);
    if (res.rows.length > 0 && res.score >= 2) return res;

    // If unclosed <head>/<style>/<title>/<xml> swallowed the body, jump straight to <body>, <table>, or <tr>
    const bodyMatch = cleanedHtml.match(/<body\b[^>]*>[\s\S]*/i);
    const tableMatch = cleanedHtml.match(/<table\b[^>]*>[\s\S]*/i);
    const trMatch = cleanedHtml.match(/<tr\b[^>]*>[\s\S]*/i);
    const sliceCandidates = [bodyMatch?.[0], tableMatch?.[0], trMatch?.[0]].filter(Boolean);

    for (const frag of sliceCandidates) {
        const fragRes = extractFromDom(frag);
        if (fragRes.rows.length > 0 && fragRes.score >= res.score) {
            res = fragRes;
            if (res.score >= 2) return res;
        }
    }

    // Final raw regex fallback for malformed/XHTML-namespaced tables
    const regexSource = trMatch?.[0] || cleanedHtml;
    const regexRes = extractRowsViaHtmlRegex(regexSource);
    if (regexRes.rows.length > 0 && regexRes.score >= res.score) {
        return regexRes;
    }

    return res;
}

function parseXmlSpreadsheetToRows(xmlText) {
    const doc = new DOMParser().parseFromString(xmlText, 'text/xml');
    const worksheets = Array.from(doc.getElementsByTagNameNS('*', 'Worksheet'));
    const wsList = worksheets.length > 0 ? worksheets : Array.from(doc.querySelectorAll('Worksheet, Table'));
    const allRows = [];
    let bestScore = 0;

    const containers = wsList.length > 0 ? wsList : [doc];
    containers.forEach(ws => {
        const rowEls = Array.from(ws.getElementsByTagNameNS('*', 'Row'));
        const rows = rowEls.length > 0 ? rowEls : Array.from(ws.querySelectorAll('Row'));
        const aoa = [];
        rows.forEach(rowEl => {
            const cellEls = Array.from(rowEl.getElementsByTagNameNS('*', 'Cell'));
            const cells = cellEls.length > 0 ? cellEls : Array.from(rowEl.querySelectorAll('Cell'));
            const rowArr = [];
            let colIdx = 0;
            cells.forEach(cell => {
                const idxAttr = cell.getAttribute('ss:Index') || cell.getAttribute('Index');
                if (idxAttr) {
                    const target = parseInt(idxAttr, 10) - 1;
                    while (colIdx < target) { rowArr.push(''); colIdx++; }
                }
                const dataEl = cell.getElementsByTagNameNS('*', 'Data')[0] || cell.querySelector('Data');
                rowArr.push((dataEl ? dataEl.textContent : cell.textContent || '').trim());
                colIdx++;
            });
            if (rowArr.some(v => v !== '')) aoa.push(rowArr);
        });
        const res = aoaToRowObjectsWithMeta(aoa);
        if (res.score > bestScore) bestScore = res.score;
        if (res.rows.length > 0) allRows.push(...res.rows);
    });
    return { rows: allRows, score: bestScore };
}

function parseWorkbookSheetsToRows(wb) {
    const allRows = [];
    let bestScore = 0;
    if (wb && Array.isArray(wb.SheetNames)) {
        wb.SheetNames.forEach(sName => {
            const sheet = fixSheetRef(wb.Sheets[sName]);
            if (!sheet || !sheet['!ref']) return;
            const range = XLSX.utils.decode_range(sheet['!ref']);
            const aoa = [];
            for (let r = range.s.r; r <= range.e.r; r++) {
                const rowArr = [];
                for (let c = range.s.c; c <= range.e.c; c++) {
                    const addr = XLSX.utils.encode_cell({ r, c });
                    rowArr.push(getExactSheetCellDisplayText(sheet[addr]));
                }
                if (rowArr.some(v => v !== '')) aoa.push(rowArr);
            }
            const res = aoaToRowObjectsWithMeta(aoa);
            if (res.score > bestScore) bestScore = res.score;
            if (res.rows.length > 0) allRows.push(...res.rows);
        });
    }
    return { rows: allRows, score: bestScore };
}

async function parseUploadedSpreadsheetFile(file) {
    const buf = await file.arrayBuffer();
    const bytes = new Uint8Array(buf);
    let bestResult = { rows: [], score: -1 };
    let lastError = null;
    let decodedText = '';

    const isOle2Binary = bytes.length >= 4 && bytes[0] === 0xD0 && bytes[1] === 0xCF && bytes[2] === 0x11 && bytes[3] === 0xE0;
    const isZipBinary = bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4B && bytes[2] === 0x03 && bytes[3] === 0x04;

    // 1. If non-binary text wrapper (HTML-XLS, MHTML, XML Spreadsheet 2003), parse DOM first
    if (!isOle2Binary && !isZipBinary) {
        try {
            decodedText = decodeBufferSmart(bytes);
            const headSample = decodedText.slice(0, 16384);

            if (/<table|<html|<tr|<td|<th|<!doctype|MIME-Version:/i.test(headSample) || /<table|<tr/i.test(decodedText)) {
                const htmlRes = parseHtmlTablesToRows(decodedText);
                if (htmlRes.rows.length > 0 && htmlRes.score > bestResult.score) {
                    bestResult = htmlRes;
                    if (htmlRes.score >= 2) return { rows: htmlRes.rows, error: null };
                }
            }

            if (/<\?xml|<Workbook|<ss:Workbook|<Worksheet|<ss:Row|<Row\b/i.test(decodedText)) {
                const xmlRes = parseXmlSpreadsheetToRows(decodedText);
                if (xmlRes.rows.length > 0 && xmlRes.score > bestResult.score) {
                    bestResult = xmlRes;
                    if (xmlRes.score >= 2) return { rows: xmlRes.rows, error: null };
                }
            }
        } catch (textPreErr) {
            lastError = textPreErr;
        }
    }

    // 2. Try SheetJS binary/array parse (skip raw array parse on .csv text so UTF-8 Urdu isn't mangled as Latin-1)
    const isCsvTextFile = !isOle2Binary && !isZipBinary && (/\.csv$/i.test(String(file?.name || '')) || String(file?.type || '').toLowerCase().includes('csv'));
    if (!isCsvTextFile) {
        try {
            const wb = XLSX.read(bytes, { type: 'array' });
            const xlsxRes = parseWorkbookSheetsToRows(wb);
            if (xlsxRes.rows.length > 0 && xlsxRes.score >= bestResult.score) {
                bestResult = xlsxRes;
                if (xlsxRes.score >= 2) return { rows: xlsxRes.rows, error: null };
            }
        } catch (err) {
            lastError = lastError || err;
            console.warn(`SheetJS array parse warning for ${file.name}:`, err);
        }
    }

    // 3. Fallback: SheetJS string/text parse (CSV/TSV/semicolon/SYLK saved as .xls)
    if (!isOle2Binary && !isZipBinary) {
        try {
            const text = decodedText || decodeBufferSmart(bytes);
            const wbText = XLSX.read(text, { type: 'string' });
            const textRes = parseWorkbookSheetsToRows(wbText);
            if (textRes.rows.length > 0 && textRes.score > bestResult.score) {
                bestResult = textRes;
            }
        } catch (err2) {
            lastError = lastError || err2;
            console.warn(`Text fallback parse warning for ${file.name}:`, err2);
        }
    }

    const sigHex = Array.from(bytes.slice(0, 8)).map(b => b.toString(16).padStart(2, '0')).join(' ');
    const snippet = decodedText
        ? decodedText.replace(/\s+/g, ' ').slice(0, 140)
        : '';
    const diagErr = lastError || (bestResult.rows.length === 0 ? new Error(`0 rows parsed (${file.name}, ${bytes.length} bytes, sig: ${sigHex}${snippet ? `, head: ${snippet}` : ''})`) : null);
    return { rows: bestResult.rows, error: bestResult.rows.length > 0 ? null : diagErr };
}

function parseExcelAmount(val) {
    if (typeof val === 'number') return isFinite(val) ? val : 0;
    const cleaned = String(val || '0').replace(/,/g, '').replace(/[^\d.-]/g, '');
    const num = parseFloat(cleaned);
    return isFinite(num) ? num : 0;
}

function classifyPaymentStatus(statusRaw) {
    const s = String(statusRaw || '').toUpperCase().trim();
    if (!s) return 'UNPAID';
    if (s.includes('UNPAID') || s.includes('UN-PAID') || s.includes('NOT PAID') || s.includes('PENDING') || s.includes('DUE') || s.includes('بقایا') || s.includes('غیر ادا')) {
        return 'UNPAID';
    }
    if (s.includes('PAID') || s.includes('VERIFIED') || s.includes('COLLECTED') || s.includes('RECOVERED') || s.includes('SUCCESS') || s.includes('COMPLETE') || s.includes('ادا') || s.includes('وصول')) {
        return 'PAID';
    }
    return 'UNPAID';
}

function normalizeSeasonValue(rawSeason, fallback = 'Kharif') {
    const s = String(rawSeason || '').trim();
    if (!s) return fallback;
    const lower = s.toLowerCase();
    if (lower.includes('rabi') || s.includes('ربیع')) return 'Rabi';
    if (lower.includes('kharif') || s.includes('خریف')) return 'Kharif';
    return s;
}

function populateReportYearDropdown() {
    const yearSel = document.getElementById('reportYearSelect');
    if (!yearSel) return;
    const curVal = yearSel.value || '';
    const savedYear = localStorage.getItem(`abiana_wb_last_year_${activeWbMode}`) || '';
    const years = new Set(['2024', '2025', '2026', '2027']);
    masterMouzas.forEach(m => {
        if (m && m.year && String(m.year).trim()) years.add(String(m.year).trim());
    });
    const sorted = Array.from(years).sort();
    yearSel.innerHTML = sorted.map(y => `<option value="${y}">${y}</option>`).join('');

    const migKey = `abiana_wb_default_year_2026_${activeWbMode}`;
    let migrated = false;
    try { migrated = localStorage.getItem(migKey) === '1'; } catch (e) {}

    const yearsWithData = new Set();
    masterMouzas.forEach(m => {
        if (!m || !m.year || !String(m.year).trim()) return;
        const y = String(m.year).trim();
        if ((Number(m.totalDemand) || 0) > 0 || (Number(m.paidAmount) || 0) > 0 || (Number(m.unpaidAmount) || 0) > 0) {
            yearsWithData.add(y);
        }
    });

    let nextYear = '';
    if (savedYear && years.has(savedYear) && (yearsWithData.size === 0 || yearsWithData.has(savedYear))) {
        if (!migrated && savedYear === '2025' && yearsWithData.has('2026')) {
            nextYear = '2026';
            try {
                localStorage.setItem(migKey, '1');
                localStorage.setItem(`abiana_wb_last_year_${activeWbMode}`, '2026');
            } catch (e) {}
        } else {
            nextYear = savedYear;
            try { localStorage.setItem(migKey, '1'); } catch (e) {}
        }
    } else if (yearsWithData.size > 0) {
        if (yearsWithData.has('2026')) {
            nextYear = '2026';
        } else {
            const sortedDataYears = Array.from(yearsWithData).sort();
            nextYear = sortedDataYears[sortedDataYears.length - 1];
        }
    } else if (years.has('2026')) {
        nextYear = '2026';
        try { localStorage.setItem(migKey, '1'); } catch (e) {}
    } else if (curVal && years.has(curVal)) {
        nextYear = curVal;
    } else {
        nextYear = sorted[sorted.length - 1];
    }
    yearSel.value = nextYear;
}

function dedupeMasterMouzasArray(list = masterMouzas) {
    if (!Array.isArray(list) || list.length <= 1) {
        return { list: Array.isArray(list) ? list : [], removedCount: 0, droppedDocIds: [] };
    }
    const grouped = new Map();
    list.forEach(m => {
        if (!m || !m.revenueCircle || !m.village) return;
        const seasonNorm = normalizeEngKey(normalizeSeasonValue(m.season, 'Kharif'));
        const key = `${normalizeEngKey(m.revenueCircle)}___${normalizeEngKey(m.village)}___${String(m.year || '2025').trim()}___${seasonNorm}`;
        if (!grouped.has(key)) grouped.set(key, []);
        grouped.get(key).push(m);
    });

    const deduped = [];
    const droppedDocIds = [];
    let removedCount = 0;

    grouped.forEach(arr => {
        if (arr.length === 1) {
            deduped.push(arr[0]);
            return;
        }
        // Pick the best canonical record (prefer one with demand/paid > 0 and urdu metadata; never double-sum duplicates)
        const sorted = [...arr].sort((a, b) => {
            const sa = ((Number(a.totalDemand) || 0) > 0 ? 10 : 0) + ((Number(a.paidAmount) || 0) > 0 ? 5 : 0) + (a.urduName ? 2 : 0);
            const sb = ((Number(b.totalDemand) || 0) > 0 ? 10 : 0) + ((Number(b.paidAmount) || 0) > 0 ? 5 : 0) + (b.urduName ? 2 : 0);
            return sb - sa;
        });
        const keeper = { ...sorted[0] };
        const keeperDocId = getMasterDocId(keeper, keeper.recoveryMode || activeWbMode);
        for (let i = 1; i < sorted.length; i++) {
            const dup = sorted[i];
            if (!keeper.urduName && dup.urduName) keeper.urduName = dup.urduName;
            if (!keeper.districtUrdu && dup.districtUrdu) keeper.districtUrdu = dup.districtUrdu;
            if (!keeper.tehsilUrdu && dup.tehsilUrdu) keeper.tehsilUrdu = dup.tehsilUrdu;
            if (!keeper.revenueCircleUrdu && dup.revenueCircleUrdu) keeper.revenueCircleUrdu = dup.revenueCircleUrdu;
            if ((Number(keeper.totalDemand) || 0) <= 0 && (Number(dup.totalDemand) || 0) > 0) keeper.totalDemand = dup.totalDemand;
            if ((Number(keeper.paidAmount) || 0) <= 0 && (Number(dup.paidAmount) || 0) > 0) keeper.paidAmount = dup.paidAmount;
            if ((Number(keeper.unpaidAmount) || 0) <= 0 && (Number(dup.unpaidAmount) || 0) > 0) keeper.unpaidAmount = dup.unpaidAmount;
            const dupDocId = getMasterDocId(dup, dup.recoveryMode || activeWbMode);
            if (dupDocId && dupDocId !== keeperDocId) droppedDocIds.push(dupDocId);
            removedCount++;
        }
        deduped.push(keeper);
    });

    return { list: deduped, removedCount, droppedDocIds };
}

async function cleanDuplicateAbianaMasterRecords(options = {}) {
    const { saveToCloud = true, showAlert = false } = options;
    const mode = activeWbMode;
    const res = dedupeMasterMouzasArray(masterMouzas);
    if (res.removedCount > 0) {
        masterMouzas = res.list;
        if (activeUid) saveUserCache(activeUid, 'master_mouzas', masterMouzas, mode);
        if (saveToCloud && db && currentUser) {
            const uid = currentUser.uid;
            try {
                if (res.droppedDocIds.length > 0) {
                    for (let i = 0; i < res.droppedDocIds.length; i += 300) {
                        const batch = writeBatch(db);
                        res.droppedDocIds.slice(i, i + 300).forEach(docId => {
                            batch.delete(doc(db, "users", uid, "master_mouzas", docId));
                        });
                        await batch.commit();
                    }
                }
                const snap = await getDocs(collection(db, "users", uid, "master_mouzas"));
                const docs = snap.docs.filter(d => isDocForMode(d.id, d.data(), mode));
                const seenCanonical = new Map();
                const extraRefs = [];
                const scoreMasterDoc = (docSnap) => {
                    const dd = docSnap.data() || {};
                    const eId = getMasterDocId(dd, mode);
                    return ((Number(dd.totalDemand) || 0) > 0 ? 100 : 0)
                        + ((Number(dd.paidAmount) || 0) > 0 ? 50 : 0)
                        + ((Number(dd.unpaidAmount) || 0) > 0 ? 25 : 0)
                        + (docSnap.id === eId ? 5 : 0)
                        + (dd.urduName ? 2 : 0);
                };
                docs.forEach(d => {
                    const data = d.data() || {};
                    const key = `${normalizeEngKey(data.revenueCircle)}___${normalizeEngKey(data.village)}___${String(data.year || '2025').trim()}___${normalizeEngKey(normalizeSeasonValue(data.season, 'Kharif'))}`;
                    if (!seenCanonical.has(key)) {
                        seenCanonical.set(key, d);
                    } else {
                        const prevDoc = seenCanonical.get(key);
                        if (scoreMasterDoc(d) > scoreMasterDoc(prevDoc)) {
                            extraRefs.push(prevDoc.ref);
                            seenCanonical.set(key, d);
                        } else {
                            extraRefs.push(d.ref);
                        }
                    }
                });
                for (let i = 0; i < extraRefs.length; i += 300) {
                    const batch = writeBatch(db);
                    extraRefs.slice(i, i + 300).forEach(ref => batch.delete(ref));
                    await batch.commit();
                }
            } catch (e) {
                console.warn("Clean duplicate master_mouzas warning:", e);
            }
        }
        refreshAllUI();
        refreshActiveReportOrStatementIfVisible();
    }
    if (showAlert) {
        if (res.removedCount > 0) {
            alert(`✅ صفائی مکمل! حذف کیے گئے ڈبل موضع/سرکل ریکارڈز: ${res.removedCount.toLocaleString()}`);
        } else {
            alert(`✅ کوئی ڈبل ریکارڈ نہیں ملا! تمام ${masterMouzas.length.toLocaleString()} ریکارڈز صاف ہیں۔`);
        }
    }
    return res;
}

async function processWasilAbianaUpdateRowGroups(rowGroups, options = {}) {
    const selectedReportYear = (document.getElementById('reportYearSelect')?.value || '2026').trim();
    const selectedReportSeason = normalizeSeasonValue(document.getElementById('reportSeasonSelect')?.value || 'Kharif', 'Kharif');

    initializeReportDateDefaults({ refreshTodayIfStale: true });
    await cleanDuplicateAbianaMasterRecords({ saveToCloud: false, showAlert: false });

    const updateMode = activeWbMode;
    const syncTodayYMD = getLocalYMD(new Date());
    const beforePaidSnapshot = captureCirclePaidMap(updateMode);

    const aggMap = new Map();
    const seenSyncPsids = new Set();
    const seenKhataRowKeys = new Set();
    const circleExplicitPaidDates = new Map();
    const psidRowRecords = [];
    let totalRowsRead = 0;
    let duplicateRowsSkipped = 0;
    let batchHasPaid = false;
    let batchHasUnpaid = false;
    const excelExplicitYears = new Set();
    const excelExplicitSeasons = new Set();
    const parseErrors = Array.isArray(options.parseErrors) ? options.parseErrors.slice() : [];
    let sampleRowKeys = [];
    let sampleRowObj = null;
    let rawRowsCountSeen = 0;

    const resolveFallbackCircleForVillage = (villageName) => {
        const optCircle = String(options.fallbackCircle || '').trim();
        if (optCircle && !/^all$/i.test(optCircle)) return optCircle;
        const vNorm = normalizeEngKey(villageName);
        const vStrip = stripMouzaPrefix(villageName);
        if (vNorm && Array.isArray(masterMouzas) && masterMouzas.length > 0) {
            const matchedCircles = new Set();
            masterMouzas.forEach(m => {
                if (!m || !m.revenueCircle || !m.village) return;
                const mvNorm = normalizeEngKey(m.village);
                const mvStrip = stripMouzaPrefix(m.village);
                if (mvNorm === vNorm || (vStrip && mvStrip === vStrip)) {
                    matchedCircles.add(m.revenueCircle);
                }
            });
            if (matchedCircles.size === 1) {
                return Array.from(matchedCircles)[0];
            }
        }
        const selCircle = String(document.getElementById('reportCircleSelect')?.value || '').trim();
        if (selCircle && !/^all$/i.test(selCircle)) return selCircle;
        return '';
    };

    (rowGroups || []).forEach(grp => {
        const rows = (grp && Array.isArray(grp.rows)) ? grp.rows : [];
        if (rows.length === 0) return;
        rawRowsCountSeen += rows.length;

        if (sampleRowKeys.length === 0 && rows[0]) {
            sampleRowKeys = Object.keys(rows[0]).filter(k => !k.startsWith('__COL_'));
            sampleRowObj = rows[0];
        }

        let prevVillage = '';
        let prevCircle = '';
        rows.forEach(row => {
            if (!row || typeof row !== 'object') return;
            let village = String(getExcelField(row, ['village', 'Village', 'Village Name', 'VillageName', 'Mouza', 'Mouza Name', 'MouzaName', 'Mauza', 'موضع', 'گاؤں'])).trim();
            if (/^-+do-+$/i.test(village) || village === '"' || village === '〃') {
                village = prevVillage;
            }
            let circle = String(getExcelField(row, ['revenueCircle', 'RevenueCircle Name', 'RevenueCircleName', 'RevenueCircle', 'Revenue Circle', 'Circle Name', 'CircleName', 'Circle', 'Qanungoi', 'Kanongoi', 'ریونیو سرکل', 'قانونگوئی'])).trim();
            if (/^-+do-+$/i.test(circle) || circle === '"' || circle === '〃') {
                circle = prevCircle;
            }
            if (!circle && village) {
                circle = prevCircle || resolveFallbackCircleForVillage(village);
            }
            if (!village || !circle) return;
            prevVillage = village;
            prevCircle = circle;

            const rawPsidVal = getExcelField(row, ['psid', 'PSID', 'PSID No', 'Challan No', 'Challan', 'challanNo', 'Bill No', 'BillNo', 'چالان نمبر']);
            const rowPsidNorm = normalizePsidKey(rawPsidVal);
            const rowPsid = isRealPsidValue(rowPsidNorm) ? rowPsidNorm : '';
            if (rowPsid) {
                if (seenSyncPsids.has(rowPsid)) {
                    duplicateRowsSkipped++;
                    return;
                }
                seenSyncPsids.add(rowPsid);
            }

            const rawYear = String(getExcelField(row, ['year', 'Year', 'Assessment Year', 'سال'])).trim();
            const rawSeason = String(getExcelField(row, ['season', 'Season', 'Crop Season', 'Fasal', 'فصل'])).trim();
            const year = rawYear || selectedReportYear;
            const season = normalizeSeasonValue(rawSeason, selectedReportSeason);

            const khata = String(getExcelField(row, ['khata', 'Khata', 'Khata No', 'KhataNo', 'کھاتہ'])).trim();
            const lumberdar = String(getExcelField(row, ['lumberdar', 'Lumberdar', 'Lambardar', 'Lumberdar Name', 'نمبردار'])).trim();
            const srNo = String(getExcelField(row, ['srNo', 'Sr No', 'Sr.No', 'Sr.#', 'Sr#'])).trim();
            if (!rowPsid && (khata || (lumberdar && srNo))) {
                const khKey = `${normalizeEngKey(circle)}___${normalizeEngKey(village)}___${normalizeEngKey(year)}___${normalizeEngKey(season)}___${normalizeEngKey(khata)}___${normalizeEngKey(lumberdar)}___${normalizeEngKey(srNo)}`;
                if (seenKhataRowKeys.has(khKey)) {
                    duplicateRowsSkipped++;
                    return;
                }
                seenKhataRowKeys.add(khKey);
            }

            totalRowsRead++;
            if (rawYear) excelExplicitYears.add(rawYear);
            if (rawSeason) excelExplicitSeasons.add(season);

            const division = String(getExcelField(row, ['division', 'Division', 'ڈویژن'])).trim();
            const district = String(getExcelField(row, ['district', 'District', 'ضلع'])).trim();
            const tehsil = String(getExcelField(row, ['tehsil', 'Tehsil', 'تحصیل'])).trim();
            const wasilBaki = String(getExcelField(row, ['wasilBaqi', 'wasilBaki', 'WasilBaki', 'Wasil Baqi', 'واصل باقی'])).trim();

            const paidColRaw = getExcelField(row, ['paidAmount', 'Paid Amount', 'PaidAmount', 'Paid', 'Recovered', 'Collection', 'وصول شدہ']);
            const unpaidColRaw = getExcelField(row, ['unpaidAmount', 'Unpaid Amount', 'UnpaidAmount', 'Unpaid', 'Balance', 'Remaining', 'بقایا']);
            const statusRaw = getExcelField(row, ['status', 'Status', 'paymentStatus', 'Payment Status', 'Bill Status', 'اسٹیٹس', 'حالت']);
            const demandRaw = getExcelField(row, ['totalAbiana', 'Total Abiana', 'TotalAbiana', 'Abiana', 'totalAIT', 'Total AIT', 'TotalAIT', 'AIT', 'AIT Amount', 'AIT Demand', 'Total Tax', 'Tax', 'Total Demand', 'Demand', 'amount', 'Amount', 'Bill Amount', 'Total', 'کل اے آئی ٹی', 'کل ٹیکس', 'کل ابیانہ', 'کل رقم']);
            const paymentDateRaw = getExcelField(row, ['paymentDate', 'Payment Date', 'paidDate', 'Paid Date', 'Collection Date', 'collectionDate', 'Date', 'date', 'تاریخ']);
            const rowPaymentDate = normalizeAitGovDateToIso(paymentDateRaw);

            const normCircle = normalizeEngKey(circle);
            const normVillage = normalizeEngKey(village);
            const normYear = normalizeEngKey(year);
            const normSeason = normalizeEngKey(season);
            const key = `${normCircle}___${normVillage}___${normYear}___${normSeason}`;

            if (!aggMap.has(key)) {
                aggMap.set(key, {
                    circle,
                    village,
                    division,
                    district,
                    tehsil,
                    wasilBaki,
                    normCircle,
                    normVillage,
                    year,
                    season,
                    normYear,
                    normSeason,
                    demandSum: 0,
                    paidSum: 0,
                    unpaidSum: 0,
                    hasPaid: false,
                    hasUnpaid: false
                });
            }
            const entry = aggMap.get(key);

            let rowPaidVal = 0;
            let rowStatusClassified = '';
            if ((paidColRaw !== '' || unpaidColRaw !== '') && statusRaw === '') {
                const pVal = parseExcelAmount(paidColRaw);
                const dRowVal = demandRaw !== '' ? parseExcelAmount(demandRaw) : 0;
                const uVal = unpaidColRaw !== '' ? parseExcelAmount(unpaidColRaw) : (dRowVal > 0 ? Math.max(0, dRowVal - pVal) : 0);
                entry.demandSum += (dRowVal > 0 ? dRowVal : (pVal + uVal));
                if (pVal > 0 || paidColRaw !== '') {
                    entry.paidSum += pVal;
                    entry.hasPaid = true;
                    batchHasPaid = true;
                    rowPaidVal = pVal;
                    rowStatusClassified = pVal > 0 ? 'PAID' : 'UNPAID';
                }
                if (uVal > 0 || unpaidColRaw !== '' || dRowVal > 0) {
                    entry.unpaidSum += uVal;
                    entry.hasUnpaid = true;
                    batchHasUnpaid = true;
                    if (!rowStatusClassified && uVal > 0) rowStatusClassified = 'UNPAID';
                }
            } else {
                const rawDemand = parseExcelAmount(demandRaw);
                const status = classifyPaymentStatus(statusRaw);
                rowStatusClassified = status;
                entry.demandSum += rawDemand;
                if (status === 'PAID') {
                    entry.paidSum += rawDemand;
                    entry.hasPaid = true;
                    batchHasPaid = true;
                    rowPaidVal = rawDemand;
                } else {
                    entry.unpaidSum += rawDemand;
                    entry.hasUnpaid = true;
                    batchHasUnpaid = true;
                }
            }

            if (rowPsid) {
                psidRowRecords.push({
                    psid: rowPsid,
                    circle,
                    village,
                    year,
                    season,
                    status: rowStatusClassified || 'UNPAID',
                    amount: rowPaidVal || parseExcelAmount(demandRaw) || 0,
                    paymentDate: rowPaymentDate
                });
            } else if (rowPaymentDate && rowPaidVal > 0) {
                const cLKey = makeLedgerKey(circle, year, season, updateMode);
                if (!circleExplicitPaidDates.has(cLKey)) circleExplicitPaidDates.set(cLKey, {});
                const dtMap = circleExplicitPaidDates.get(cLKey);
                dtMap[rowPaymentDate] = (dtMap[rowPaymentDate] || 0) + rowPaidVal;
            }
        });
    });

    if (aggMap.size === 0) {
        let samplePreview = '';
        if (sampleRowObj && sampleRowKeys.length > 0) {
            const pairs = sampleRowKeys.slice(0, 14).map(k => {
                const v = sampleRowObj[k];
                const vs = (v === undefined || v === null) ? '' : String(v).replace(/\s+/g, ' ').trim();
                return `${k}=${vs ? `"${vs.slice(0, 28)}"` : '""'}`;
            });
            samplePreview = `\nقطاریں: ${rawRowsCountSeen} | پہلی قطار: ${pairs.join(', ')}`;
            console.warn('processWasilAbianaUpdateRowGroups aggMap empty (v10.7):', { rawRowsCountSeen, sampleRowKeys, sampleRowObj });
        }
        const extraInfo = parseErrors.length > 0
            ? `\nخرابی: ${parseErrors.join(' | ')}`
            : (sampleRowKeys.length > 0 ? `\nفائل میں موجود کالمز: ${sampleRowKeys.join(', ')}${samplePreview}` : '');
        const expectedAmtCol = isAitMode() ? 'Total AIT' : 'Total Abiana';
        const errMsg = `درست کالمز (RevenueCircle Name, Village, ${expectedAmtCol}, Status) نہیں ملے! (v10.7)${extraInfo}`;
        if (!options.suppressAlert) alert(errMsg);
        return { success: false, message: errMsg };
    }

    // Resolve all entries to (circle, village, year, season) records
    const resolvedUpdates = new Map();

    aggMap.forEach(entry => {
        const entryCircleUrdu = toUrduName(entry.circle);
        const entryVillageUrdu = toUrduName(entry.village);
        const entryVillageStripped = stripMouzaPrefix(entry.village);

        let matches = masterMouzas.filter(m =>
            normalizeEngKey(m.revenueCircle) === entry.normCircle &&
            normalizeEngKey(m.village) === entry.normVillage &&
            normalizeEngKey(m.year || '2025') === entry.normYear &&
            normalizeEngKey(normalizeSeasonValue(m.season, 'Kharif')) === entry.normSeason
        );

        if (matches.length === 0) {
            matches = masterMouzas.filter(m => {
                if (normalizeEngKey(m.year || '2025') !== entry.normYear) return false;
                if (normalizeEngKey(normalizeSeasonValue(m.season, 'Kharif')) !== entry.normSeason) return false;
                const sameCircle = normalizeEngKey(m.revenueCircle) === entry.normCircle || toUrduName(m.revenueCircle) === entryCircleUrdu;
                if (!sameCircle) return false;
                return stripMouzaPrefix(m.village) === entryVillageStripped || toUrduName(m.village) === entryVillageUrdu;
            });
        }

        if (matches.length === 0) {
            let base = masterMouzas.find(m =>
                normalizeEngKey(m.revenueCircle) === entry.normCircle &&
                normalizeEngKey(m.village) === entry.normVillage
            );
            if (!base) {
                base = masterMouzas.find(m => {
                    const sameCircle = normalizeEngKey(m.revenueCircle) === entry.normCircle || toUrduName(m.revenueCircle) === entryCircleUrdu;
                    if (!sameCircle) return false;
                    return stripMouzaPrefix(m.village) === entryVillageStripped || toUrduName(m.village) === entryVillageUrdu;
                });
            }

            const newAnnualRec = {
                division: base?.division || entry.division || "Kotadu",
                district: base?.district || entry.district || "Muzaffargarh",
                tehsil: base?.tehsil || entry.tehsil || "Kot Adu",
                wasilBaki: base?.wasilBaki || entry.wasilBaki || "wbnkotaddu",
                revenueCircle: base?.revenueCircle || entry.circle,
                village: base?.village || entry.village,
                ...(base?.urduName ? { urduName: base.urduName } : {}),
                totalDemand: 0,
                paidAmount: 0,
                unpaidAmount: 0,
                year: entry.year,
                season: entry.season
            };
            masterMouzas.push(newAnnualRec);
            matches = [newAnnualRec];
        }

        matches.forEach(match => {
            if (!resolvedUpdates.has(match)) {
                resolvedUpdates.set(match, { demandSum: 0, paidSum: 0, unpaidSum: 0, hasPaid: false, hasUnpaid: false });
            }
            const acc = resolvedUpdates.get(match);
            acc.demandSum += entry.demandSum;
            acc.paidSum += entry.paidSum;
            acc.unpaidSum += entry.unpaidSum;
            if (entry.hasPaid) acc.hasPaid = true;
            if (entry.hasUnpaid) acc.hasUnpaid = true;
        });
    });

    let updatedVillagesCount = 0;
    let totalFilteredDemand = 0;
    let totalFilteredPaid = 0;
    let totalFilteredUnpaid = 0;
    const matchedCirclesSet = new Set();
    const updatedMouzasForFirestore = [];

    resolvedUpdates.forEach((acc, match) => {
        const prevDemand = Number(match.totalDemand) || 0;
        const prevPaid = Number(match.paidAmount) || 0;
        const prevUnpaid = Number(match.unpaidAmount) || 0;
        const existingHasData = (prevDemand > 0) || (prevPaid > 0) || (prevUnpaid > 0);
        const incomingHasData = (acc.demandSum > 0) || (acc.paidSum > 0) || (acc.unpaidSum > 0);

        if (!incomingHasData && existingHasData) {
            // Protect existing saved data from being wiped to 0/0 by an empty or zero-amount update batch
            totalFilteredDemand += prevDemand;
            totalFilteredPaid += prevPaid;
            totalFilteredUnpaid += prevUnpaid;
            matchedCirclesSet.add(match.revenueCircle);
            return;
        }

        if (acc.hasPaid && acc.hasUnpaid) {
            // Complete village snapshot (both Paid & Unpaid rows present for this village)
            match.paidAmount = acc.paidSum;
            match.unpaidAmount = acc.unpaidSum;
            match.totalDemand = acc.demandSum > 0 ? acc.demandSum : (acc.paidSum + acc.unpaidSum);
        } else if (acc.hasPaid && !acc.hasUnpaid) {
            // Village only has Paid rows in this batch -> never lower existing demand or wipe existing paid history
            const nextDemand = Math.max(prevDemand, acc.demandSum, acc.paidSum);
            const nextPaid = Math.max(prevPaid, acc.paidSum);
            match.totalDemand = nextDemand;
            match.paidAmount = nextPaid;
            match.unpaidAmount = Math.max(0, nextDemand - nextPaid);
        } else if (acc.hasUnpaid && !acc.hasPaid) {
            // Village only has Unpaid rows in this batch -> preserve existing paid amount instead of wiping it to 0
            const nextDemand = Math.max(prevDemand, acc.demandSum, acc.unpaidSum);
            const nextPaid = Math.max(prevPaid, Math.max(0, nextDemand - acc.unpaidSum));
            match.totalDemand = nextDemand;
            match.paidAmount = nextPaid;
            match.unpaidAmount = Math.max(0, nextDemand - nextPaid);
        }

        updatedVillagesCount++;
        totalFilteredDemand += (Number(match.totalDemand) || 0);
        totalFilteredPaid += (Number(match.paidAmount) || 0);
        totalFilteredUnpaid += (Number(match.unpaidAmount) || 0);
        matchedCirclesSet.add(match.revenueCircle);
        updatedMouzasForFirestore.push(match);
    });

    const afterPaidSnapshot = captureCirclePaidMap(updateMode);
    let ledgerChanged = false;
    let abianaChallansChanged = false;

    if (!isAitMode(updateMode) && psidRowRecords.length > 0) {
        if (!abianaChallanDates || typeof abianaChallanDates !== 'object') abianaChallanDates = {};
        const hadTrackedByLedgerKey = new Set();
        Object.values(abianaChallanDates).forEach(rec => {
            if (rec && rec.lKey) hadTrackedByLedgerKey.add(rec.lKey);
        });

        const specificDeltasByLKey = new Map();
        psidRowRecords.forEach(pr => {
            const matchedMaster = masterMouzas.find(m =>
                normalizeEngKey(m.revenueCircle) === normalizeEngKey(pr.circle) &&
                normalizeEngKey(m.year || '2025') === normalizeEngKey(pr.year)
            );
            const canonCircle = matchedMaster?.revenueCircle || pr.circle;
            const lKey = makeLedgerKey(canonCircle, pr.year, pr.season, updateMode);
            const prev = abianaChallanDates[pr.psid] || null;
            const wasPaid = prev && prev.status === 'PAID';
            const isNowPaid = pr.status === 'PAID';
            const hadPriorForKey = hadTrackedByLedgerKey.has(lKey);

            if (wasPaid && isNowPaid) {
                // Already PAID -> lock & preserve existing paymentDate (including 'PREVIOUS') untouched!
                const lockedDate = normalizeAitStoredPaymentDate(prev.d);
                if (!lockedDate) {
                    prev.d = pr.paymentDate || 'PREVIOUS';
                    abianaChallansChanged = true;
                }
                return;
            }
            if (!wasPaid && isNowPaid) {
                if (prev || pr.paymentDate || !beforePaidSnapshot.get(lKey) || hadPriorForKey) {
                    const effDate = pr.paymentDate || syncTodayYMD;
                    abianaChallanDates[pr.psid] = {
                        lKey,
                        status: 'PAID',
                        d: effDate,
                        a: Math.round(pr.amount || 0)
                    };
                    abianaChallansChanged = true;
                    if (!specificDeltasByLKey.has(lKey)) specificDeltasByLKey.set(lKey, []);
                    specificDeltasByLKey.get(lKey).push({ date: effDate, delta: Math.round(pr.amount || 0) });
                } else {
                    // Baseline sync where circle already had historical paidAmount -> lock as PREVIOUS without overwriting Today
                    abianaChallanDates[pr.psid] = {
                        lKey,
                        status: 'PAID',
                        d: 'PREVIOUS',
                        a: Math.round(pr.amount || 0)
                    };
                    abianaChallansChanged = true;
                }
            } else if (wasPaid && !isNowPaid) {
                const prevDate = normalizeAitGovDateToIso(prev.d);
                const prevAmt = Math.round(Number(prev.a) || 0);
                abianaChallanDates[pr.psid] = {
                    lKey,
                    status: 'UNPAID',
                    d: '',
                    a: Math.round(pr.amount || prevAmt)
                };
                abianaChallansChanged = true;
                if (prevDate && prevAmt > 0) {
                    if (!specificDeltasByLKey.has(lKey)) specificDeltasByLKey.set(lKey, []);
                    specificDeltasByLKey.get(lKey).push({ date: prevDate, delta: -prevAmt });
                }
            } else if (!prev) {
                abianaChallanDates[pr.psid] = {
                    lKey,
                    status: 'UNPAID',
                    d: '',
                    a: Math.round(pr.amount || 0)
                };
                abianaChallansChanged = true;
            }
        });

        afterPaidSnapshot.forEach((afterVal, lKey) => {
            const beforeVal = beforePaidSnapshot.has(lKey) ? (beforePaidSnapshot.get(lKey) || 0) : 0;
            const totalDelta = Math.round(afterVal - beforeVal);
            const items = specificDeltasByLKey.get(lKey) || [];
            let appliedSpecific = 0;
            items.forEach(it => {
                if (!it.delta || !it.date) return;
                if (!dailyRecoveryLedger[lKey] || typeof dailyRecoveryLedger[lKey] !== 'object') {
                    dailyRecoveryLedger[lKey] = {};
                }
                const prevD = Number(dailyRecoveryLedger[lKey][it.date]) || 0;
                const nextD = Math.max(0, prevD + it.delta);
                if (nextD > 0) dailyRecoveryLedger[lKey][it.date] = nextD;
                else delete dailyRecoveryLedger[lKey][it.date];
                appliedSpecific += it.delta;
                ledgerChanged = true;
            });
            const remainder = totalDelta - appliedSpecific;
            if (remainder !== 0) {
                if (!dailyRecoveryLedger[lKey] || typeof dailyRecoveryLedger[lKey] !== 'object') {
                    dailyRecoveryLedger[lKey] = {};
                }
                const prevToday = Number(dailyRecoveryLedger[lKey][syncTodayYMD]) || 0;
                const nextToday = Math.max(0, prevToday + remainder);
                if (nextToday > 0) dailyRecoveryLedger[lKey][syncTodayYMD] = nextToday;
                else delete dailyRecoveryLedger[lKey][syncTodayYMD];
                ledgerChanged = true;
            }
        });
    } else if (circleExplicitPaidDates.size > 0) {
        // Rows carried explicit Payment Dates without PSIDs
        afterPaidSnapshot.forEach((afterVal, lKey) => {
            const beforeVal = beforePaidSnapshot.has(lKey) ? (beforePaidSnapshot.get(lKey) || 0) : 0;
            const totalDelta = Math.round(afterVal - beforeVal);
            if (totalDelta === 0) return;
            const dtMap = circleExplicitPaidDates.get(lKey);
            let applied = 0;
            if (dtMap && totalDelta > 0) {
                Object.entries(dtMap).forEach(([dt, val]) => {
                    const addAmt = Math.min(Math.max(0, totalDelta - applied), Math.round(Number(val) || 0));
                    if (addAmt <= 0) return;
                    if (!dailyRecoveryLedger[lKey] || typeof dailyRecoveryLedger[lKey] !== 'object') {
                        dailyRecoveryLedger[lKey] = {};
                    }
                    dailyRecoveryLedger[lKey][dt] = (Number(dailyRecoveryLedger[lKey][dt]) || 0) + addAmt;
                    applied += addAmt;
                    ledgerChanged = true;
                });
            }
            const remainder = totalDelta - applied;
            if (remainder !== 0) {
                if (!dailyRecoveryLedger[lKey] || typeof dailyRecoveryLedger[lKey] !== 'object') {
                    dailyRecoveryLedger[lKey] = {};
                }
                const nextAmt = Math.max(0, (Number(dailyRecoveryLedger[lKey][syncTodayYMD]) || 0) + remainder);
                if (nextAmt > 0) dailyRecoveryLedger[lKey][syncTodayYMD] = nextAmt;
                else delete dailyRecoveryLedger[lKey][syncTodayYMD];
                ledgerChanged = true;
            }
        });
    } else {
        ledgerChanged = recordCirclePaidDeltasIntoLedger(beforePaidSnapshot, afterPaidSnapshot, syncTodayYMD, updateMode);
    }

    if (ledgerChanged && activeUid) {
        saveUserCache(activeUid, 'daily_ledger', dailyRecoveryLedger, updateMode);
        schedulePortalStateSync();
    }
    if (abianaChallansChanged && activeUid) {
        saveUserCache(activeUid, 'abiana_challan_dates', abianaChallanDates, 'abiana');
        schedulePortalStateSync();
    }
    if (activeUid) saveUserCache(activeUid, 'master_mouzas', masterMouzas, updateMode);

    if (currentUser && (updatedMouzasForFirestore.length > 0 || ((ledgerChanged || abianaChallansChanged) && options.awaitCloudBackup))) {
        const uid = currentUser.uid;
        setCloudStatus("Saving... 🟡");
        try {
            const chunkSize = 300;
            const totalChunks = Math.max(1, Math.ceil(updatedMouzasForFirestore.length / chunkSize));
            for (let i = 0; i < updatedMouzasForFirestore.length; i += chunkSize) {
                const batchNo = Math.floor(i / chunkSize) + 1;
                if (typeof options.onProgress === 'function') {
                    const pct = 84 + Math.round((batchNo / totalChunks) * 11);
                    options.onProgress(pct, `☁️ موضع جات کلاؤڈ پر محفوظ ہو رہے ہیں (بیچ ${batchNo}/${totalChunks})...`);
                }
                const chunk = updatedMouzasForFirestore.slice(i, i + chunkSize);
                const batch = writeBatch(db);
                chunk.forEach(m => {
                    m.recoveryMode = updateMode;
                    const docId = getMasterDocId(m, updateMode);
                    batch.set(doc(db, "users", uid, "master_mouzas", docId), {
                        ...m,
                        recoveryMode: updateMode,
                        userId: uid,
                        updatedAt: new Date().toISOString()
                    });
                });
                await batch.commit();
            }
            if ((ledgerChanged || abianaChallansChanged) && options.awaitCloudBackup) {
                if (cloudStateSyncTimer) {
                    clearTimeout(cloudStateSyncTimer);
                    cloudStateSyncTimer = null;
                }
                if (typeof options.onProgress === 'function') {
                    options.onProgress(97, '☁️ روزانہ وصولی لیجر کلاؤڈ پر محفوظ ہو رہا ہے...');
                }
                await syncUserBackupToCloud(updateMode);
            }
        } catch (e) {
            console.warn("Firestore collection update sync warning:", e);
        }
        setCloudStatus("Cloud Synced 🟢");
    }

    refreshAllUI();

    const repYearSel = document.getElementById('reportYearSelect');
    if (repYearSel && totalFilteredDemand > 0 && excelExplicitYears.size === 1) {
        const uploadedYear = Array.from(excelExplicitYears)[0];
        if (!Array.from(repYearSel.options).some(o => o.value === uploadedYear)) {
            const opt = document.createElement('option');
            opt.value = uploadedYear;
            opt.text = uploadedYear;
            repYearSel.appendChild(opt);
        }
        repYearSel.value = uploadedYear;
        try { localStorage.setItem(`abiana_wb_last_year_${updateMode}`, uploadedYear); } catch (e) {}
    }

    const repSeasonSel = document.getElementById('reportSeasonSelect');
    if (repSeasonSel && totalFilteredDemand > 0 && excelExplicitSeasons.size === 1) {
        const uploadedSeason = Array.from(excelExplicitSeasons)[0];
        if (uploadedSeason === 'Kharif' || uploadedSeason === 'Rabi') {
            repSeasonSel.value = uploadedSeason;
            try { localStorage.setItem(`abiana_wb_last_season_${updateMode}`, uploadedSeason); } catch (e) {}
        }
    }

    if (document.getElementById('dailyLedgerModal')?.classList.contains('show')) {
        renderDailyLedgerTable();
    }
    refreshActiveReportOrStatementIfVisible({ matchedCircles: matchedCirclesSet });

    const sourceDesc = options.fromGovExtension
        ? `گورنمنٹ ویب سائٹ سے خودکار ڈیٹا (${(options.totalExpected || totalRowsRead).toLocaleString()} ریکارڈز)`
        : `انگریزی ایکسل فائلز (${(options.fileCount || rowGroups.length)})`;
    const dupLine = duplicateRowsSkipped > 0 ? `\nڈبل PSID/قطاریں نظر انداز: ${duplicateRowsSkipped.toLocaleString()}` : '';
    const summaryAlert = `✅ ${sourceDesc} سے نئی سالانہ ڈیمانڈ اور Paid/Unpaid فلٹر ہو کر اردو سسٹم میں شامل ہو گیا!\nکل ریکارڈز پڑھے گئے: ${totalRowsRead.toLocaleString()}${dupLine}\nمیچ اور اپڈیٹ شدہ موضع جات: ${updatedVillagesCount.toLocaleString()}\nکل ڈیمانڈ: ${totalFilteredDemand.toLocaleString()} | وصول شدہ: ${totalFilteredPaid.toLocaleString()} | بقایا: ${totalFilteredUnpaid.toLocaleString()}`;
    if (!options.suppressAlert) alert(summaryAlert);

    return {
        success: true,
        totalRowsRead,
        duplicateRowsSkipped,
        updatedVillagesCount,
        totalFilteredDemand,
        totalFilteredPaid,
        totalFilteredUnpaid,
        summaryAlert
    };
}

async function handleUpdateCollectionsExcel() {
    const input = document.getElementById('reportUpdateExcel');
    const files = input ? input.files : null;
    if (!files || files.length === 0) {
        return alert("براہ کرم نئی وصولی شیٹ منتخب کریں!");
    }

    const selectedReportYear = (document.getElementById('reportYearSelect')?.value || '2026').trim();

    if (isAitMode()) {
        const cnicCheckResult = await tryHandleAitCnicUpdateExcel(files, selectedReportYear);
        if (cnicCheckResult.handled) {
            if (input) input.value = '';
            return;
        }
    }

    const rowGroups = [];
    const parseErrors = [];

    for (let f = 0; f < files.length; f++) {
        const file = files[f];
        try {
            const parsed = await parseUploadedSpreadsheetFile(file);
            if (parsed.error && (!parsed.rows || parsed.rows.length === 0)) {
                parseErrors.push(`${file.name}: ${parsed.error.message || parsed.error}`);
            }
            if (parsed.rows && parsed.rows.length > 0) {
                rowGroups.push({ name: file.name, rows: parsed.rows });
            }
        } catch (e) {
            console.error("Error reading update file:", e);
            parseErrors.push(`${file.name}: ${e.message || e}`);
        }
    }

    await processWasilAbianaUpdateRowGroups(rowGroups, {
        fileCount: files.length,
        parseErrors
    });
}

function buildSingleCircleReportModel(circle, year, season, showRemission, options = {}) {
    const aitActive = isAitMode();
    const seasonUrdu = (season === 'Kharif') ? 'خریف' : 'ربیع';
    const urduCircle = toUrduName(circle);
    const deptTitle = aitActive
        ? 'حکومت پنجاب - اے آئی ٹی ریکوری (AIT Recovery)'
        : 'حکومت پنجاب - محکمہ انہار و آبپاشی';
    const headingTitle = aitActive
        ? `AIT Recovery وصولی و بقایا جات رپورٹ برائے سال ${year}`
        : `ای-آبیانہ وصولی و بقایا جات رپورٹ برائے سال ${year} فصل ${seasonUrdu}`;
    const formNoLabel = aitActive
        ? 'فارم نمبر 43 (AIT Recovery)'
        : 'فارم نمبر 43 (محکمہ انہار - e-Abiana)';
    const dateStr = new Date().toLocaleDateString('ur-PK');

    const normC = normalizeEngKey(circle);
    const normSeason = normalizeEngKey(season);
    const circleMasters = masterMouzas.filter(x => normalizeEngKey(x.revenueCircle) === normC);
    const sampleMouza = circleMasters[0] || masterMouzas[0] || {};
    const urduTehsil = toUrduName(sampleMouza.tehsil || "Kot Adu", sampleMouza.tehsilUrdu);
    const urduDistrict = toUrduName(sampleMouza.district || "Muzaffargarh", sampleMouza.districtUrdu);
    const urduWasilBaki = toUrduName(sampleMouza.wasilBaki || "wbnkotaddu");

    const circleMappings = patwarMappings.filter(m => normalizeEngKey(m.revenueCircle) === normC);

    const computeEmptyFallbackTotals = () => {
        let fbDemand = 0, fbPaid = 0, fbUnpaid = 0, fbPersons = 0;
        if (aitActive && aitTaxpayers.length > 0) {
            const directPersons = aitTaxpayers.filter(p => p && !isAitRecordUnassigned(p) &&
                normalizeEngKey(p.matchedCircle || p.circle || '') === normC);
            if (directPersons.length > 0) {
                fbPersons = directPersons.length;
                directPersons.forEach(p => {
                    const amt = Number(p.amount) || 0;
                    fbDemand += amt;
                    if (getAitPersonStatus(p) === 'PAID') fbPaid += amt;
                    else fbUnpaid += amt;
                });
            }
        }
        if (fbDemand <= 0) {
            const seenV = new Set();
            circleMasters.forEach(m => {
                if (!aitActive && String(m.year || '2026').trim() !== year) return;
                if (!aitActive && normalizeEngKey(normalizeSeasonValue(m.season, 'Kharif')) !== normSeason) return;
                if (aitActive) {
                    const vk = normalizeEngKey(m.village || '');
                    if (seenV.has(vk)) return;
                    seenV.add(vk);
                }
                fbDemand += (Number(m.totalDemand) || 0);
                fbPaid += (Number(m.paidAmount) || 0);
                fbUnpaid += (Number(m.unpaidAmount) || 0);
            });
        }
        return {
            grandDemand: fbDemand,
            grandPaid: fbPaid,
            grandUnpaid: fbUnpaid,
            grandRemission: 0,
            grandPersonsCount: fbPersons,
            overallPct: fbDemand > 0 ? Math.round((fbPaid / fbDemand) * 100) : 0
        };
    };

    if (circleMappings.length === 0) {
        const fb = computeEmptyFallbackTotals();
        return {
            mode: activeWbMode,
            aitActive,
            circle,
            urduCircle,
            tehsil: urduTehsil,
            district: urduDistrict,
            wasilBaki: urduWasilBaki,
            year,
            season,
            seasonUrdu,
            dateStr,
            deptTitle,
            headingTitle,
            formNoLabel,
            showRemission,
            rows: [],
            rowDetails: [],
            reportRowsHtml: [],
            emptyReason: 'اس ریونیو سرکل کے لیے کوئی پٹوار سرکل یا پٹواری تعینات نہیں ہے۔',
            ...fb
        };
    }

    const groupedPatwaris = [];
    const groupMap = new Map();
    circleMappings.forEach(map => {
        const pKey = normalizeEngKey(map.patwariName) || map.id;
        if (!groupMap.has(pKey)) {
            const grp = { patwariName: map.patwariName, mappings: [] };
            groupMap.set(pKey, grp);
            groupedPatwaris.push(grp);
        }
        groupMap.get(pKey).mappings.push(map);
    });

    const circleMastersByKey = new Map();
    circleMasters.forEach(x => {
        const k1 = normalizeEngKey(x.village);
        const k2 = stripMouzaPrefix(x.village);
        if (k1) {
            if (!circleMastersByKey.has(k1)) circleMastersByKey.set(k1, []);
            circleMastersByKey.get(k1).push(x);
        }
        if (k2 && k2 !== k1) {
            if (!circleMastersByKey.has(k2)) circleMastersByKey.set(k2, []);
            circleMastersByKey.get(k2).push(x);
        }
    });

    const aitPersonsByMouzaKey = new Map();
    if (aitActive) {
        if (!options.skipResolve) {
            const unlocked = aitTaxpayers.filter(p => p && p.mouza && !p.matchLocked);
            if (unlocked.length > 0 && (masterMouzas.length > 0 || patwarMappings.length > 0)) {
                resolveAitTaxpayerLinks(unlocked);
                saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
            }
        }
        for (let i = 0; i < aitTaxpayers.length; i++) {
            const p = aitTaxpayers[i];
            if (!p) continue;
            if (p.matchedCircle && normalizeEngKey(p.matchedCircle) !== normC) continue;
            const keys = Array.isArray(p.matchedMouzaKeys) && p.matchedMouzaKeys.length > 0
                ? p.matchedMouzaKeys
                : [p.matchedMouzaKey, p.matchedMouzaStrippedKey].filter(Boolean);
            for (let kIdx = 0; kIdx < keys.length; kIdx++) {
                const mk = keys[kIdx];
                if (!mk) continue;
                if (!aitPersonsByMouzaKey.has(mk)) aitPersonsByMouzaKey.set(mk, []);
                aitPersonsByMouzaKey.get(mk).push(p);
            }
        }
    }

    let grandDemand = 0, grandPaid = 0, grandUnpaid = 0, grandRemission = 0, grandPersonsCount = 0;
    let srNo = 0;
    const structuredReportRows = [];
    const rowDetails = [];

    const reportRowsHtml = groupedPatwaris.map((grp) => {
        const visibleCircleEntries = grp.mappings
            .map(map => ({ map, visibleMouzas: getVisibleMouzasForMapping(map) }))
            .filter(entry => entry.visibleMouzas.length > 0);

        if (visibleCircleEntries.length === 0) return '';

        srNo++;
        let mDemand = 0, mPaid = 0, mUnpaid = 0;
        const countedMouzaKeys = new Set();
        const mouzaMasterObjMap = new Map();
        const circlesLines = [];

        const circlesDisplayHtml = visibleCircleEntries.map(({ map, visibleMouzas }) => {
            visibleMouzas.forEach(v => {
                const normV = normalizeEngKey(v);
                const strippedV = stripMouzaPrefix(v);
                if (countedMouzaKeys.has(normV)) return;
                countedMouzaKeys.add(normV);

                let m = null;
                const exactCandidates = circleMastersByKey.get(normV) || circleMastersByKey.get(strippedV) || [];
                if (aitActive) {
                    const yearMatches = exactCandidates.filter(x => String(x.year || '2026').trim() === year);
                    if (yearMatches.length > 0) {
                        m = yearMatches.find(x => normalizeEngKey(normalizeSeasonValue(x.season, 'Kharif')) === normSeason) || yearMatches[0];
                    }
                    if (!m && exactCandidates.length > 0) {
                        m = exactCandidates[0];
                    }
                    if (!m && circleMasters.length > 0) {
                        let bestMaster = null;
                        let bestMasterScore = Infinity;
                        const vUrdu = toUrduName(v);
                        for (let i = 0; i < circleMasters.length; i++) {
                            const x = circleMasters[i];
                            const sc = Math.min(
                                scoreUrduMouzaSimilarity(v, x.village),
                                scoreUrduMouzaSimilarity(v, getMouzaUrduName(x)),
                                scoreUrduMouzaSimilarity(vUrdu, getMouzaUrduName(x))
                            );
                            if (Number.isFinite(sc)) {
                                const adjScore = sc + (String(x.year || '2026').trim() === year ? 0 : 0.05);
                                if (adjScore < bestMasterScore) {
                                    bestMasterScore = adjScore;
                                    bestMaster = x;
                                }
                            }
                        }
                        if (bestMaster) m = bestMaster;
                    }
                    if (m) mouzaMasterObjMap.set(normV, m);
                } else {
                    m = exactCandidates.find(x =>
                        String(x.year || '2026').trim() === year &&
                        normalizeEngKey(normalizeSeasonValue(x.season, 'Kharif')) === normSeason
                    ) || null;
                }
                if (m && !aitActive) {
                    mDemand += (Number(m.totalDemand) || 0);
                    mPaid += (Number(m.paidAmount) || 0);
                    mUnpaid += (Number(m.unpaidAmount) || 0);
                }
            });

            const urduMouzas = visibleMouzas.map(v => toUrduName(v)).join('، ');
            circlesLines.push(`${map.patwarCircle}: ${urduMouzas}`);
            return `<div class="${visibleCircleEntries.length > 1 ? 'mb-1' : ''}"><span class="fw-bold text-primary">${escHtml(map.patwarCircle)}:</span> <span class="text-muted">${escHtml(urduMouzas)}</span></div>`;
        }).join('');

        let aitPersonsColHtml = '';
        let rowPersonsCount = 0;
        if (aitActive) {
            const mouzaBreakdown = [];
            const seenMouzaKeys = new Set();
            const rowPersonSeen = new Set();
            const rowUniquePersons = [];

            visibleCircleEntries.forEach(({ map, visibleMouzas }) => {
                visibleMouzas.forEach(v => {
                    const normV = normalizeEngKey(v);
                    const strippedV = stripMouzaPrefix(v);
                    if (seenMouzaKeys.has(normV)) return;
                    seenMouzaKeys.add(normV);

                    const mObj = mouzaMasterObjMap.get(normV) || null;
                    const mouzaUrdu = mObj ? getMouzaUrduName(mObj) : toUrduName(v);
                    const rawList = aitPersonsByMouzaKey.get(normV) || aitPersonsByMouzaKey.get(strippedV) || [];
                    const persons = rawList.length > 1
                        ? rawList.filter((p, idx, arr) => arr.indexOf(p) === idx)
                        : rawList;
                    let mPersonDemand = 0;
                    let mPersonPaid = 0;
                    let mPersonUnpaid = 0;
                    persons.forEach(p => {
                        if (!rowPersonSeen.has(p.id)) {
                            rowPersonSeen.add(p.id);
                            rowUniquePersons.push(p);
                            const amt = Number(p.amount) || 0;
                            mPersonDemand += amt;
                            if (getAitPersonStatus(p) === 'PAID') {
                                mPersonPaid += amt;
                            } else {
                                mPersonUnpaid += amt;
                            }
                        }
                    });
                    if (mPersonDemand > 0) {
                        mDemand += mPersonDemand;
                        mPaid += mPersonPaid;
                        mUnpaid += mPersonUnpaid;
                    } else if (mObj) {
                        mDemand += (mObj.totalDemand || 0);
                        mPaid += (mObj.paidAmount || 0);
                        mUnpaid += (mObj.unpaidAmount || 0);
                    }
                    mouzaBreakdown.push({
                        mouzaKey: normV,
                        mouzaEng: v,
                        mouzaUrdu,
                        patwarCircle: map.patwarCircle,
                        persons
                    });
                });
            });

            const rowDetailIdx = rowDetails.length;
            rowDetails.push({
                patwariName: grp.patwariName,
                revenueCircle: circle,
                revenueCircleUrdu: urduCircle,
                patwarCirclesLabel: visibleCircleEntries.map(e => e.map.patwarCircle).join('، '),
                mouzas: mouzaBreakdown,
                totalUniquePersons: rowUniquePersons
            });
            rowPersonsCount = rowUniquePersons.length;
            grandPersonsCount += rowPersonsCount;

            aitPersonsColHtml = `
                <td class="col-ait-persons no-print">
                    <button type="button" class="btn ${rowPersonsCount > 0 ? 'btn-outline-success' : 'btn-outline-secondary'} btn-sm py-0 px-2 fw-bold"
                        onclick="window.openAitReportRowPersons(${rowDetailIdx})" title="موضع وائز افراد کی فہرست دیکھیں">
                        👥 ${rowPersonsCount.toLocaleString()}
                    </button>
                </td>
            `;
        }

        const remKey = `${normC}___${year}___${normSeason}___patwari___${normalizeEngKey(grp.patwariName)}`;
        const legacyRemKey = `${normC}___${year}___${normSeason}___${visibleCircleEntries[0].map.id}`;
        const rawRemVal = reportRemissions[remKey] !== undefined
            ? reportRemissions[remKey]
            : (grp.mappings.length === 1 ? reportRemissions[legacyRemKey] : 0);
        const remission = showRemission ? Math.max(0, Number(rawRemVal) || 0) : 0;
        const netUnpaid = Math.max(0, mDemand - mPaid - remission);
        const recoveryPct = mDemand > 0 ? Math.round((mPaid / mDemand) * 100) : 0;

        grandDemand += mDemand;
        grandPaid += mPaid;
        grandUnpaid += netUnpaid;
        grandRemission += remission;

        structuredReportRows.push({
            srNo,
            patwariName: grp.patwariName,
            circlesDisplayHtml,
            circlesLines,
            personsCount: rowPersonsCount,
            demand: mDemand,
            paid: mPaid,
            remKey,
            remission,
            unpaid: netUnpaid,
            pct: recoveryPct
        });

        return `
            <tr>
                <td class="col-sr fw-bold">${srNo}</td>
                <td class="col-patwari fw-bold text-dark">${escHtml(grp.patwariName)}</td>
                <td class="col-circle text-start">${circlesDisplayHtml}</td>
                ${aitPersonsColHtml}
                <td class="col-amount fw-bold">${mDemand.toLocaleString()}</td>
                <td class="col-amount text-success fw-bold">${mPaid.toLocaleString()}</td>
                ${showRemission ? `
                    <td class="col-remission text-warning fw-bold">
                        <input type="number" min="0" step="1" class="form-control form-control-sm text-center fw-bold text-warning-emphasis report-remission-input d-print-none" data-rem-key="${remKey}" data-demand="${mDemand}" data-paid="${mPaid}" value="${remission}" placeholder="0">
                        <span class="d-none d-print-inline report-remission-print">${remission.toLocaleString()}</span>
                    </td>
                ` : ''}
                <td class="col-amount text-danger fw-bold report-unpaid-cell">${netUnpaid.toLocaleString()}</td>
                <td class="col-pct fw-bold"><span class="badge ${recoveryPct >= 50 ? 'bg-success' : 'bg-warning text-dark'}">${recoveryPct}%</span></td>
            </tr>
        `;
    }).filter(Boolean);

    if (reportRowsHtml.length === 0) {
        const fb = computeEmptyFallbackTotals();
        return {
            mode: activeWbMode,
            aitActive,
            circle,
            urduCircle,
            tehsil: urduTehsil,
            district: urduDistrict,
            wasilBaki: urduWasilBaki,
            year,
            season,
            seasonUrdu,
            dateStr,
            deptTitle,
            headingTitle,
            formNoLabel,
            showRemission,
            rows: [],
            rowDetails: [],
            reportRowsHtml: [],
            emptyReason: 'اس ریونیو سرکل کے لیے کوئی فعال موضع یا پٹوار سرکل شامل نہیں ہے۔',
            ...fb
        };
    }

    const overallPct = grandDemand > 0 ? Math.round((grandPaid / grandDemand) * 100) : 0;
    return {
        mode: activeWbMode,
        aitActive,
        circle,
        urduCircle,
        tehsil: urduTehsil,
        district: urduDistrict,
        wasilBaki: urduWasilBaki,
        year,
        season,
        seasonUrdu,
        dateStr,
        deptTitle,
        headingTitle,
        formNoLabel,
        showRemission,
        rows: structuredReportRows,
        rowDetails,
        reportRowsHtml,
        emptyReason: '',
        grandDemand,
        grandPaid,
        grandRemission,
        grandUnpaid,
        grandPersonsCount,
        overallPct
    };
}

function handleGenerateReport(options = {}) {
    const circle = document.getElementById('reportCircleSelect')?.value;
    const year = (document.getElementById('reportYearSelect')?.value || "2026").trim();
    const season = normalizeSeasonValue(document.getElementById('reportSeasonSelect')?.value || "Kharif", "Kharif");
    const aitActive = isAitMode();
    const showRemission = !aitActive && (document.getElementById('reportRemissionToggle')?.checked || false);

    if (circle === '__ALL_CIRCLES__') {
        if (!options || !options.silent) {
            handleOpenAllCirclesAndTehsilReport();
        }
        return;
    }

    if (!circle) {
        if (!options || !options.silent) {
            alert("براہ کرم قانونگوئی / ریونیو سرکل منتخب کریں!");
        }
        return;
    }

    document.getElementById('statementContainer')?.classList.add('d-none');
    document.getElementById('reportContainer')?.classList.remove('d-none');

    const model = buildSingleCircleReportModel(circle, year, season, showRemission);

    // Header info (pure Urdu)
    document.getElementById('repHeadingTitle').innerText = model.headingTitle;
    document.getElementById('repCircleName').innerText = model.urduCircle;
    document.getElementById('repGeneratedDate').innerText = model.dateStr;
    document.getElementById('repTehsilName').innerText = model.tehsil;
    document.getElementById('repDistrictName').innerText = model.district;
    document.getElementById('repWasilBakiName').innerText = model.wasilBaki;

    const thRemission = document.getElementById('thRemissionCol');
    const remBox = document.getElementById('repRemissionBox');
    if (thRemission) thRemission.classList.toggle('d-none', !showRemission);
    if (remBox) remBox.classList.toggle('d-none', !showRemission);
    ensureAitReportTablePersonsHeader(aitActive);

    const tbody = document.getElementById('reportTableBody');
    const tfoot = document.getElementById('reportTableFoot');
    if (!tbody || !tfoot) return;

    currentAitReportRowDetails = model.rowDetails || [];
    lastGeneratedReportData = null;

    if (!model.reportRowsHtml || model.reportRowsHtml.length === 0) {
        tbody.innerHTML = `<tr><td colspan="9" class="text-center py-4 text-muted">${escHtml(model.emptyReason || 'اس ریونیو سرکل کے لیے کوئی پٹوار سرکل یا پٹواری تعینات نہیں ہے۔')}</td></tr>`;
        tfoot.innerHTML = '';
        document.getElementById('repGrandDemand').innerText = (model.grandDemand || 0).toLocaleString();
        document.getElementById('repGrandPaid').innerText = (model.grandPaid || 0).toLocaleString();
        if (document.getElementById('repGrandRemission')) document.getElementById('repGrandRemission').innerText = '0';
        document.getElementById('repGrandUnpaid').innerText = (model.grandUnpaid || 0).toLocaleString();
        document.getElementById('repGrandPct').innerText = `${model.overallPct || 0}%`;
        if (aitActive && typeof renderAitReconciliationAndDuplicatePanels === 'function') {
            renderAitReconciliationAndDuplicatePanels();
        }
        return;
    }

    tbody.innerHTML = model.reportRowsHtml.join('');
    // If active selection shows 0 demand but saved data exists under another year/season for this circle, show a clear hint without altering official totals
    if (!aitActive && (Number(model.grandDemand) || 0) <= 0) {
        const normSelC = normalizeEngKey(circle);
        const normSelSeason = normalizeEngKey(season);
        const otherPeriods = new Map();
        masterMouzas.forEach(x => {
            if (!x || normalizeEngKey(x.revenueCircle) !== normSelC) return;
            const dVal = Number(x.totalDemand) || 0;
            const pVal = Number(x.paidAmount) || 0;
            if (dVal <= 0 && pVal <= 0) return;
            const xy = String(x.year || '2026').trim();
            const xs = normalizeSeasonValue(x.season, 'Kharif');
            if (xy === year && normalizeEngKey(xs) === normSelSeason) return;
            const pk = `${xy}___${xs}`;
            if (!otherPeriods.has(pk)) otherPeriods.set(pk, { year: xy, season: xs, demand: 0, paid: 0 });
            const info = otherPeriods.get(pk);
            info.demand += dVal;
            info.paid += pVal;
        });
        if (otherPeriods.size > 0) {
            const itemsHtml = Array.from(otherPeriods.values()).map(info => {
                const sUrdu = info.season === 'Rabi' ? 'ربیع' : 'خریف';
                return `<button type="button" class="btn btn-sm btn-warning fw-bold mx-1 my-1 py-0 px-2" onclick="const y=document.getElementById('reportYearSelect');const s=document.getElementById('reportSeasonSelect');if(y){if(!Array.from(y.options).some(o=>o.value==='${escHtml(info.year)}')){const op=document.createElement('option');op.value='${escHtml(info.year)}';op.text='${escHtml(info.year)}';y.appendChild(op);}y.value='${escHtml(info.year)}';}if(s)s.value='${escHtml(info.season)}';try{localStorage.setItem('abiana_wb_last_year_${activeWbMode}','${escHtml(info.year)}');localStorage.setItem('abiana_wb_last_season_${activeWbMode}','${escHtml(info.season)}');}catch(e){}document.getElementById('btnGenerateReport')?.click();">${escHtml(info.year)} ${sUrdu} (ڈیمانڈ: ${info.demand.toLocaleString()})</button>`;
            }).join('');
            const colSpan = showRemission ? 8 : 7;
            tbody.innerHTML = `<tr class="table-warning no-print"><td colspan="${colSpan}" class="py-2 small fw-bold text-dark">ℹ️ ${escHtml(year)} (${escHtml(model.seasonUrdu)}) میں اس سرکل کا ڈیٹا 0 ہے۔ آپ کا محفوظ شدہ پرانا ڈیٹا یہاں موجود ہے — کلک کر کے کھولیں: ${itemsHtml}</td></tr>` + tbody.innerHTML;
        }
    }

    lastGeneratedReportData = {
        mode: model.mode,
        aitActive: model.aitActive,
        circle: model.circle,
        urduCircle: model.urduCircle,
        tehsil: model.tehsil,
        district: model.district,
        wasilBaki: model.wasilBaki,
        year: model.year,
        season: model.season,
        seasonUrdu: model.seasonUrdu,
        dateStr: model.dateStr,
        deptTitle: model.deptTitle,
        headingTitle: model.headingTitle,
        formNoLabel: model.formNoLabel,
        showRemission: model.showRemission,
        rows: model.rows,
        grandDemand: model.grandDemand,
        grandPaid: model.grandPaid,
        grandRemission: model.grandRemission,
        grandUnpaid: model.grandUnpaid,
        overallPct: model.overallPct
    };

    tfoot.innerHTML = `
        <tr class="table-secondary fw-bold">
            <td colspan="3" class="text-start pe-3">میزان کل</td>
            ${aitActive ? `<td class="col-ait-persons no-print">${model.grandPersonsCount.toLocaleString()}</td>` : ''}
            <td class="col-amount">${model.grandDemand.toLocaleString()}</td>
            <td class="col-amount text-success">${model.grandPaid.toLocaleString()}</td>
            ${showRemission ? `<td class="col-remission text-warning report-foot-remission">${model.grandRemission.toLocaleString()}</td>` : ''}
            <td class="col-amount text-danger report-foot-unpaid">${model.grandUnpaid.toLocaleString()}</td>
            <td class="col-pct">${model.overallPct}%</td>
        </tr>
    `;

    // Attach live input handlers for editable remission boxes
    if (showRemission) {
        tbody.querySelectorAll('.report-remission-input').forEach(inp => {
            inp.addEventListener('input', () => {
                const remKey = inp.dataset.remKey;
                const dem = parseFloat(inp.dataset.demand || '0') || 0;
                const paid = parseFloat(inp.dataset.paid || '0') || 0;
                const remVal = Math.max(0, parseFloat(inp.value) || 0);

                if (remKey) {
                    reportRemissions[remKey] = remVal;
                    if (activeUid) saveUserCache(activeUid, 'report_remissions', reportRemissions);
                    schedulePortalStateSync();
                }

                const tr = inp.closest('tr');
                if (tr) {
                    const printSpan = tr.querySelector('.report-remission-print');
                    if (printSpan) printSpan.innerText = remVal.toLocaleString();
                    const unpaidCell = tr.querySelector('.report-unpaid-cell');
                    if (unpaidCell) {
                        const rowUnpaid = Math.max(0, dem - paid - remVal);
                        unpaidCell.innerText = rowUnpaid.toLocaleString();
                    }
                }

                recalculateReportRemissionTotals();
            });
        });
    }

    // Summary Card updates
    document.getElementById('repGrandDemand').innerText = model.grandDemand.toLocaleString();
    document.getElementById('repGrandPaid').innerText = model.grandPaid.toLocaleString();
    if (document.getElementById('repGrandRemission')) document.getElementById('repGrandRemission').innerText = model.grandRemission.toLocaleString();
    document.getElementById('repGrandUnpaid').innerText = model.grandUnpaid.toLocaleString();
    document.getElementById('repGrandPct').innerText = `${model.overallPct}%`;

    if (aitActive && typeof renderAitReconciliationAndDuplicatePanels === 'function') {
        renderAitReconciliationAndDuplicatePanels();
    }
}

function recalculateReportRemissionTotals() {
    const tbody = document.getElementById('reportTableBody');
    if (!tbody) return;

    let totalRem = 0;
    let totalUnpaid = 0;

    tbody.querySelectorAll('.report-remission-input').forEach(inp => {
        const dem = parseFloat(inp.dataset.demand || '0') || 0;
        const paid = parseFloat(inp.dataset.paid || '0') || 0;
        const rem = Math.max(0, parseFloat(inp.value) || 0);
        totalRem += rem;
        totalUnpaid += Math.max(0, dem - paid - rem);
    });

    if (lastGeneratedReportData && Array.isArray(lastGeneratedReportData.rows)) {
        lastGeneratedReportData.rows.forEach(r => {
            const remVal = Math.max(0, Number(reportRemissions[r.remKey]) || 0);
            r.remission = remVal;
            r.unpaid = Math.max(0, r.demand - r.paid - remVal);
        });
        lastGeneratedReportData.grandRemission = totalRem;
        lastGeneratedReportData.grandUnpaid = totalUnpaid;
    }

    const footRem = document.querySelector('#reportTableFoot .report-foot-remission');
    const footUnpaid = document.querySelector('#reportTableFoot .report-foot-unpaid');
    if (footRem) footRem.innerText = totalRem.toLocaleString();
    if (footUnpaid) footUnpaid.innerText = totalUnpaid.toLocaleString();

    const sumRem = document.getElementById('repGrandRemission');
    const sumUnpaid = document.getElementById('repGrandUnpaid');
    if (sumRem) sumRem.innerText = totalRem.toLocaleString();
    if (sumUnpaid) sumUnpaid.innerText = totalUnpaid.toLocaleString();
}

function downloadBlobFile(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
        a.remove();
        URL.revokeObjectURL(url);
    }, 1500);
}

function openFullPageHtmlDocument(htmlContent) {
    const blob = new Blob([htmlContent], { type: 'text/html;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.target = '_blank';
    a.rel = 'noopener noreferrer';
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
        a.remove();
        URL.revokeObjectURL(url);
    }, 30000);
}

function handleOpenFullPageReport() {
    const circleVal = document.getElementById('reportCircleSelect')?.value;
    if (circleVal === '__ALL_CIRCLES__') {
        handleOpenAllCirclesAndTehsilReport();
        return;
    }
    const reportContainer = document.getElementById('reportContainer');
    const table = document.getElementById('reportMainTable');
    if (!reportContainer || !table) return;

    if (!lastGeneratedReportData || !lastGeneratedReportData.rows || lastGeneratedReportData.rows.length === 0) {
        if (!circleVal) return alert("پہلے رپورٹ تیار کریں!");
        handleGenerateReport();
        if (!lastGeneratedReportData || lastGeneratedReportData.rows.length === 0) return;
    }

    const d = lastGeneratedReportData;
    const clonedTable = table.cloneNode(true);
    clonedTable.querySelectorAll('.no-print').forEach(el => el.remove());
    clonedTable.querySelectorAll('.d-none').forEach(el => {
        if (!el.classList.contains('d-print-inline')) el.remove();
    });
    clonedTable.querySelectorAll('.report-remission-input').forEach(inp => {
        const val = Math.max(0, parseFloat(inp.value) || 0);
        const td = inp.closest('td');
        if (td) td.innerText = val.toLocaleString();
    });

    const fullHtml = `<!DOCTYPE html>
<html lang="ur" dir="rtl">
<head>
<meta charset="utf-8">
<title>${escHtml(d.headingTitle)} - ${escHtml(d.urduCircle)}</title>
<link href="https://fonts.googleapis.com/css2?family=Noto+Nastaliq+Urdu:wght@400;600;700&display=swap" rel="stylesheet">
<style>
  @page { size: A4 portrait; margin: 10mm; }
  body { font-family: 'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', serif; background: #fff; color: #111; margin: 0; padding: 18px 24px; direction: rtl; }
  .toolbar { display: flex; justify-content: center; gap: 12px; margin-bottom: 14px; }
  .btn-print { background: #198754; color: #fff; border: 0; padding: 8px 22px; font-size: 15px; font-weight: bold; border-radius: 6px; cursor: pointer; font-family: inherit; }
  .sheet { max-width: 1050px; margin: 0 auto; border: 2px solid #222; padding: 14px 18px; }
  .header-row { display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #222; padding-bottom: 8px; margin-bottom: 10px; }
  .header-center { text-align: center; }
  .header-center h2 { margin: 0; font-size: 22px; }
  .header-center h3 { margin: 2px 0 0; font-size: 18px; color: #1d4ed8; }
  .meta-bar { display: flex; flex-wrap: wrap; justify-content: center; gap: 22px; background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 6px; padding: 6px 12px; margin-bottom: 10px; font-size: 14px; }
  .summary-grid { display: flex; gap: 10px; margin-bottom: 12px; text-align: center; }
  .summary-box { flex: 1; border: 1px solid #cbd5e1; border-radius: 6px; padding: 6px; background: #fff; }
  .summary-box small { display: block; color: #475569; font-size: 12px; }
  .summary-box strong { font-size: 16px; }
  table { width: 100%; border-collapse: collapse; font-size: 14px; }
  th, td { border: 1px solid #1e293b; padding: 6px 8px; text-align: center; vertical-align: middle; }
  thead th { background: #e2e8f0; font-weight: bold; }
  tfoot td { background: #e2e8f0; font-weight: bold; }
  td.col-circle { text-align: right; line-height: 1.6; }
  .badge { font-weight: bold; }
  .sign-row { display: flex; justify-content: space-between; margin-top: 24px; font-size: 14px; font-weight: bold; }
  @media print { .no-print { display: none !important; } body { padding: 0; } .sheet { border: none; max-width: 100%; } }
</style>
</head>
<body>
  <div class="toolbar no-print">
    <button class="btn-print" onclick="window.print()">🖨️ پرنٹ کریں (Print Report)</button>
  </div>
  <div class="sheet">
    <div class="header-row">
      <div style="font-size:12px;font-weight:bold;">${escHtml(d.formNoLabel)}</div>
      <div class="header-center">
        <h2>${escHtml(d.deptTitle)}</h2>
        <h3>${escHtml(d.headingTitle)}</h3>
      </div>
      <div style="font-size:12px;font-weight:bold;">تاریخ اجرا: ${escHtml(d.dateStr)}</div>
    </div>
    <div class="meta-bar">
      <span><strong>قانونگوئی / سرکل:</strong> ${escHtml(d.urduCircle)}</span>
      <span><strong>تحصیل:</strong> ${escHtml(d.tehsil)}</span>
      <span><strong>ضلع:</strong> ${escHtml(d.district)}</span>
      <span><strong>واصل باقی:</strong> ${escHtml(d.wasilBaki)}</span>
    </div>
    <div class="summary-grid">
      <div class="summary-box"><small>کل ڈیمانڈ</small><strong>${d.grandDemand.toLocaleString()}</strong></div>
      <div class="summary-box"><small>وصول شدہ رقم</small><strong style="color:#15803d;">${d.grandPaid.toLocaleString()}</strong></div>
      ${d.showRemission ? `<div class="summary-box"><small>چھوٹ / ری مشن</small><strong style="color:#b45309;">${d.grandRemission.toLocaleString()}</strong></div>` : ''}
      <div class="summary-box"><small>بقایا رقم</small><strong style="color:#b91c1c;">${d.grandUnpaid.toLocaleString()}</strong></div>
      <div class="summary-box"><small>ریکوری فیصد</small><strong style="color:#1d4ed8;">${d.overallPct}%</strong></div>
    </div>
    <table>${clonedTable.innerHTML}</table>
    <div class="sign-row">
      <span>دستخط پٹواری / قانونگو</span>
      <span>دستخط واصل باقی نویس</span>
      <span>دستخط تحصیلدار / مجاز افسر</span>
    </div>
  </div>
</body>
</html>`;
    openFullPageHtmlDocument(fullHtml);
}

function handleOpenAllCirclesAndTehsilReport() {
    const circles = isAitMode() ? getAitReportCircles() : getUniqueCircles();
    if (circles.length === 0) {
        return alert("رپورٹ بنانے کے لیے کوئی قانونگوئی / ریونیو سرکل موجود نہیں ہے!");
    }

    initializeReportDateDefaults();
    const year = (document.getElementById('reportYearSelect')?.value || "2026").trim();
    const season = normalizeSeasonValue(document.getElementById('reportSeasonSelect')?.value || "Kharif", "Kharif");
    const aitActive = isAitMode();
    const showRemission = !aitActive && (document.getElementById('reportRemissionToggle')?.checked || false);

    if (aitActive) {
        const unlocked = aitTaxpayers.filter(p => p && p.mouza && !p.matchLocked);
        if (unlocked.length > 0 && (masterMouzas.length > 0 || patwarMappings.length > 0)) {
            resolveAitTaxpayerLinks(unlocked);
            saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
        }
    }

    const circleModels = circles.map(c => buildSingleCircleReportModel(c, year, season, showRemission, { skipResolve: true }));
    const fromDate = (document.getElementById('repFromDate')?.value || '').trim();
    const toDate = (document.getElementById('repToDate')?.value || '').trim();
    const todayDate = getActiveTodayDateKey();
    const selectedTehsil = document.getElementById('repStatementTehsilSelect')?.value || 'all';
    const tehsilModel = buildStatementModel('tehsil', year, season, 'all', selectedTehsil, fromDate, toDate, todayDate);

    const totalPages = circleModels.length + (tehsilModel ? 1 : 0);

    const renderPrintableCircleSheet = (d, pageIdx) => {
        const pageNo = pageIdx + 1;
        const pageId = `page_circle_${pageIdx}`;
        const isLastPage = !tehsilModel && pageIdx === circleModels.length - 1;
        const rowsHtml = (d.rows && d.rows.length > 0)
            ? d.rows.map(r => `
                <tr>
                    <td class="col-sr"><strong>${r.srNo}</strong></td>
                    <td class="col-patwari"><strong>${escHtml(r.patwariName)}</strong></td>
                    <td class="col-circle">${r.circlesDisplayHtml}</td>
                    <td><strong>${Number(r.demand || 0).toLocaleString()}</strong></td>
                    <td style="color:#15803d;"><strong>${Number(r.paid || 0).toLocaleString()}</strong></td>
                    ${d.showRemission ? `<td style="color:#b45309;"><strong>${Number(r.remission || 0).toLocaleString()}</strong></td>` : ''}
                    <td style="color:#b91c1c;"><strong>${Number(r.unpaid || 0).toLocaleString()}</strong></td>
                    <td><span class="badge">${r.pct}%</span></td>
                </tr>
            `).join('')
            : `<tr><td colspan="${d.showRemission ? 8 : 7}" style="padding:16px;color:#475569;">${escHtml(d.emptyReason || 'اس ریونیو سرکل کے لیے کوئی پٹوار سرکل یا پٹواری تعینات نہیں ہے۔')}</td></tr>`;

        const footHtml = (d.rows && d.rows.length > 0)
            ? `<tfoot>
                <tr>
                    <td colspan="3" style="text-align:right;padding-right:10px;">میزان کل</td>
                    <td>${d.grandDemand.toLocaleString()}</td>
                    <td style="color:#15803d;">${d.grandPaid.toLocaleString()}</td>
                    ${d.showRemission ? `<td style="color:#b45309;">${d.grandRemission.toLocaleString()}</td>` : ''}
                    <td style="color:#b91c1c;">${d.grandUnpaid.toLocaleString()}</td>
                    <td>${d.overallPct}%</td>
                </tr>
            </tfoot>`
            : '';

        return `
        <section id="${pageId}" class="report-page circle-page ${isLastPage ? 'last-page' : ''}">
          <div class="page-strip no-print">
            <span>📄 صفحہ ${pageNo} از ${totalPages} — <strong>${escHtml(d.urduCircle)} (${escHtml(d.circle)})</strong></span>
            <button type="button" class="btn-single-print" onclick="printSinglePage('${pageId}')">🖨️ صرف یہ صفحہ پرنٹ کریں</button>
          </div>
          <div class="sheet">
            <div class="header-row">
              <div style="font-size:12px;font-weight:bold;">${escHtml(d.formNoLabel)}</div>
              <div class="header-center">
                <h2>${escHtml(d.deptTitle)}</h2>
                <h3>${escHtml(d.headingTitle)}</h3>
              </div>
              <div style="font-size:12px;font-weight:bold;">تاریخ اجرا: ${escHtml(d.dateStr)}</div>
            </div>
            <div class="meta-bar">
              <span><strong>قانونگوئی / سرکل:</strong> ${escHtml(d.urduCircle)}</span>
              <span><strong>تحصیل:</strong> ${escHtml(d.tehsil)}</span>
              <span><strong>ضلع:</strong> ${escHtml(d.district)}</span>
              <span><strong>واصل باقی:</strong> ${escHtml(d.wasilBaki)}</span>
            </div>
            <div class="summary-grid">
              <div class="summary-box"><small>کل ڈیمانڈ</small><strong>${d.grandDemand.toLocaleString()}</strong></div>
              <div class="summary-box"><small>وصول شدہ رقم</small><strong style="color:#15803d;">${d.grandPaid.toLocaleString()}</strong></div>
              ${d.showRemission ? `<div class="summary-box"><small>چھوٹ / ری مشن</small><strong style="color:#b45309;">${d.grandRemission.toLocaleString()}</strong></div>` : ''}
              <div class="summary-box"><small>بقایا رقم</small><strong style="color:#b91c1c;">${d.grandUnpaid.toLocaleString()}</strong></div>
              <div class="summary-box"><small>ریکوری فیصد</small><strong style="color:#1d4ed8;">${d.overallPct}%</strong></div>
            </div>
            <table class="urdu-table">
              <thead>
                <tr>
                  <th style="width:45px;">نمبر شمار</th>
                  <th style="width:130px;">نام پٹواری</th>
                  <th>پٹوار سرکل و شامل موضع جات</th>
                  <th style="width:95px;">کل رقم / ڈیمانڈ</th>
                  <th style="width:95px;">وصول شدہ رقم</th>
                  ${d.showRemission ? '<th style="width:85px;">چھوٹ / ری مشن</th>' : ''}
                  <th style="width:95px;">بقایا رقم</th>
                  <th style="width:72px;">فیصد وصولی</th>
                </tr>
              </thead>
              <tbody>${rowsHtml}</tbody>
              ${footHtml}
            </table>
            <div class="sign-row">
              <span>دستخط پٹواری / قانونگو</span>
              <span>دستخط واصل باقی نویس</span>
              <span>دستخط تحصیلدار / مجاز افسر</span>
            </div>
          </div>
        </section>`;
    };

    const renderPrintableTehsilSection = (st) => {
        if (!st) return '';
        const bodyRows = st.rows.filter(r => r.type !== 'grand_total' && !(st.rows.length > 0 && st.rows[st.rows.length - 1] === r && r.type === 'tehsil_total'));
        const footRows = st.rows.filter(r => !bodyRows.includes(r));
        const toStmtRow = (r) => {
            const cls = r.type === 'grand_total'
                ? 'bor-row-grand-total'
                : (r.type === 'tehsil_total' ? 'bor-row-tehsil-total' : '');
            return `<tr class="${cls}">
                <td>${r.srNo !== '' ? r.srNo : ''}</td>
                <td>${escHtml(r.label)}</td>
                <td>${Number(r.demand || 0).toLocaleString()}</td>
                <td>${Number(r.prev || 0).toLocaleString()}</td>
                <td>${Number(r.range || 0).toLocaleString()}</td>
                <td>${Number(r.today || 0).toLocaleString()}</td>
                <td>${Number(r.total || 0).toLocaleString()}</td>
                <td>${Number(r.pct || 0)}</td>
                <td>${Number(r.balance || 0).toLocaleString()}</td>
            </tr>`;
        };
        return `
        <section id="page_tehsil" class="report-page tehsil-page last-page">
          <div class="page-strip no-print">
            <span>🏛️ صفحہ ${totalPages} از ${totalPages} — <strong>تحصیل اسٹیٹمنٹ (Tehsil Recovery Statement)</strong></span>
            <button type="button" class="btn-single-print" onclick="printSinglePage('page_tehsil')">🖨️ صرف یہ صفحہ پرنٹ کریں</button>
          </div>
          <div class="tehsil-sheet" dir="ltr">
            <h2>${escHtml(st.mainTitle)}</h2>
            <div class="sub">${escHtml(st.subTitle)}</div>
            <table class="bor-table">
              <thead>
                <tr>
                  <th style="width:58px;">Sr. No</th>
                  <th style="min-width:170px;">${escHtml(st.col2Header)}</th>
                  <th>NET<br>DEMAND</th>
                  <th>Previous<br>Recovery</th>
                  <th>${escHtml(st.rangeHeader).replace(/\n/g, '<br>')}</th>
                  <th>${escHtml(st.todayHeader).replace(/\n/g, '<br>')}</th>
                  <th>Total</th>
                  <th>%<br>RECOVERY<br>AGAINST<br>NET<br>DEMAND</th>
                  <th>BALANCE</th>
                </tr>
              </thead>
              <tbody>${bodyRows.map(toStmtRow).join('')}</tbody>
              <tfoot>${footRows.map(toStmtRow).join('')}</tfoot>
            </table>
          </div>
        </section>`;
    };

    const navLinksHtml = circleModels.map((d, idx) =>
        `<a class="nav-pill" href="#page_circle_${idx}">${idx + 1}. ${escHtml(d.urduCircle)}</a>`
    ).join('') + (tehsilModel ? `<a class="nav-pill nav-pill-tehsil" href="#page_tehsil">${totalPages}. تحصیل اسٹیٹمنٹ (Tehsil)</a>` : '');

    const firstHeading = circleModels[0]?.headingTitle || 'تمام قانونگوئیاں + تحصیل رپورٹ';
    const fullHtml = `<!DOCTYPE html>
<html lang="ur" dir="rtl">
<head>
<meta charset="utf-8">
<title>${escHtml(firstHeading)} — All Qanungoi + Tehsil Statement</title>
<link href="https://fonts.googleapis.com/css2?family=Noto+Nastaliq+Urdu:wght@400;600;700&display=swap" rel="stylesheet">
<style>
  @page { size: A4 portrait; margin: 10mm; }
  @page tehsilLandscape { size: A4 landscape; margin: 10mm; }
  * { box-sizing: border-box; }
  body { font-family: 'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', serif; background: #f1f5f9; color: #111; margin: 0; padding: 0 18px 28px; direction: rtl; }
  .sticky-toolbar { position: sticky; top: 0; z-index: 100; background: #0f172a; color: #fff; padding: 10px 16px; margin: 0 -18px 16px; box-shadow: 0 2px 10px rgba(0,0,0,0.2); }
  .toolbar-top { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px; margin-bottom: 8px; }
  .toolbar-title { font-size: 16px; font-weight: bold; }
  .btn-print-all { background: #16a34a; color: #fff; border: 0; padding: 8px 20px; font-size: 14px; font-weight: bold; border-radius: 6px; cursor: pointer; font-family: inherit; }
  .btn-print-all:hover { background: #15803d; }
  .nav-pills-wrap { display: flex; flex-wrap: wrap; gap: 6px; }
  .nav-pill { color: #e2e8f0; background: #1e293b; border: 1px solid #334155; padding: 3px 10px; border-radius: 5px; font-size: 12px; text-decoration: none; }
  .nav-pill:hover { background: #2563eb; color: #fff; }
  .nav-pill-tehsil { background: #065f46; border-color: #10b981; color: #fff; font-weight: bold; }
  .report-page { max-width: 1080px; margin: 0 auto 24px; background: #fff; border-radius: 8px; box-shadow: 0 2px 8px rgba(15,23,42,0.08); padding: 14px 18px 18px; page-break-after: always; break-after: page; }
  .report-page.last-page { page-break-after: auto; break-after: auto; }
  .tehsil-page { page: tehsilLandscape; }
  .page-strip { display: flex; justify-content: space-between; align-items: center; gap: 10px; background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 6px; padding: 6px 12px; margin-bottom: 10px; font-size: 13px; }
  .btn-single-print { background: #2563eb; color: #fff; border: 0; padding: 4px 12px; font-size: 12px; font-weight: bold; border-radius: 5px; cursor: pointer; font-family: inherit; }
  .btn-single-print:hover { background: #1d4ed8; }
  .sheet { border: 2px solid #222; padding: 14px 18px; background: #fff; }
  .header-row { display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #222; padding-bottom: 8px; margin-bottom: 10px; }
  .header-center { text-align: center; }
  .header-center h2 { margin: 0; font-size: 21px; }
  .header-center h3 { margin: 2px 0 0; font-size: 17px; color: #1d4ed8; }
  .meta-bar { display: flex; flex-wrap: wrap; justify-content: center; gap: 22px; background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 6px; padding: 6px 12px; margin-bottom: 10px; font-size: 14px; }
  .summary-grid { display: flex; gap: 10px; margin-bottom: 12px; text-align: center; }
  .summary-box { flex: 1; border: 1px solid #cbd5e1; border-radius: 6px; padding: 6px; background: #fff; }
  .summary-box small { display: block; color: #475569; font-size: 12px; }
  .summary-box strong { font-size: 16px; }
  table.urdu-table { width: 100%; border-collapse: collapse; font-size: 14px; }
  table.urdu-table th, table.urdu-table td { border: 1px solid #1e293b; padding: 6px 8px; text-align: center; vertical-align: middle; }
  table.urdu-table thead th { background: #e2e8f0; font-weight: bold; }
  table.urdu-table tfoot td { background: #e2e8f0; font-weight: bold; }
  table.urdu-table td.col-circle { text-align: right; line-height: 1.6; }
  .badge { font-weight: bold; }
  .sign-row { display: flex; justify-content: space-between; margin-top: 24px; font-size: 14px; font-weight: bold; }
  .tehsil-sheet { font-family: 'Times New Roman', Times, serif; color: #000; padding: 10px 6px; }
  .tehsil-sheet h2 { text-align: center; margin: 0 0 4px; font-size: 18px; font-weight: bold; }
  .tehsil-sheet .sub { text-align: center; margin: 0 0 12px; font-size: 12px; color: #333; }
  table.bor-table { width: 100%; border-collapse: collapse; font-size: 13px; }
  table.bor-table th, table.bor-table td { border: 1px solid #000; padding: 6px 8px; text-align: center; vertical-align: middle; }
  table.bor-table thead th { background: #b4b4b4; font-weight: bold; }
  tr.bor-row-tehsil-total td { background: #d9d9d9; font-weight: bold; }
  tr.bor-row-grand-total td { background: #bfbfbf; font-weight: bold; }
  @media print {
    .no-print { display: none !important; }
    body { background: #fff !important; padding: 0 !important; }
    .report-page { max-width: 100% !important; margin: 0 !important; padding: 0 !important; border: none !important; box-shadow: none !important; border-radius: 0 !important; }
    .sheet { border: 1.5px solid #000; }
    body.print-single-mode .report-page:not(.print-single-active) { display: none !important; }
    body.print-single-mode .report-page.print-single-active { page-break-after: auto !important; break-after: auto !important; }
  }
</style>
<script>
  function printAllPages() {
    document.body.classList.remove('print-single-mode');
    document.querySelectorAll('.print-single-active').forEach(el => el.classList.remove('print-single-active'));
    window.print();
  }
  function printSinglePage(pageId) {
    const target = document.getElementById(pageId);
    if (!target) return;
    document.querySelectorAll('.print-single-active').forEach(el => el.classList.remove('print-single-active'));
    target.classList.add('print-single-active');
    document.body.classList.add('print-single-mode');
    const cleanup = () => {
      document.body.classList.remove('print-single-mode');
      target.classList.remove('print-single-active');
      window.removeEventListener('afterprint', cleanup);
    };
    window.addEventListener('afterprint', cleanup);
    window.print();
    setTimeout(cleanup, 1500);
  }
</script>
</head>
<body>
  <div class="sticky-toolbar no-print">
    <div class="toolbar-top">
      <div class="toolbar-title">📚 تمام قانونگوئیاں + تحصیل اسٹیٹمنٹ (${circleModels.length} قانونگوئی${tehsilModel ? ' + 1 تحصیل صفحہ' : ''})</div>
      <button type="button" class="btn-print-all" onclick="printAllPages()">🖨️ تمام صفحات پرنٹ کریں (Print All Pages)</button>
    </div>
    <div class="nav-pills-wrap">${navLinksHtml}</div>
  </div>
  ${circleModels.map((m, idx) => renderPrintableCircleSheet(m, idx)).join('')}
  ${renderPrintableTehsilSection(tehsilModel)}
</body>
</html>`;

    openFullPageHtmlDocument(fullHtml);
}

async function handleExportReportExcel() {
    if (!lastGeneratedReportData || !lastGeneratedReportData.rows || lastGeneratedReportData.rows.length === 0) {
        const circleVal = document.getElementById('reportCircleSelect')?.value;
        if (!circleVal) return alert("براہ کرم پہلے رپورٹ تیار کریں!");
        handleGenerateReport();
        if (!lastGeneratedReportData || lastGeneratedReportData.rows.length === 0) return;
    }

    const d = lastGeneratedReportData;
    const filePrefix = d.aitActive ? `AIT_Recovery_Report_${d.circle}_${d.year}` : `e_Abiana_Recovery_Report_${d.circle}_${d.year}_${d.season}`;

    // Refresh live remission values if toggle is active
    if (d.showRemission) {
        recalculateReportRemissionTotals();
    }

    const ExcelJSRef = (typeof window !== 'undefined' && window.ExcelJS) ? window.ExcelJS : null;
    if (!ExcelJSRef) {
        const table = document.getElementById('reportMainTable');
        if (!table) return;
        const clonedTable = table.cloneNode(true);
        clonedTable.querySelectorAll('.no-print, .d-none').forEach(el => {
            if (!el.classList.contains('d-print-inline')) el.remove();
        });
        const wb = XLSX.utils.table_to_book(clonedTable, { sheet: "RecoveryReport" });
        XLSX.writeFile(wb, `${filePrefix}.xlsx`);
        return;
    }

    const wb = new ExcelJSRef.Workbook();
    wb.creator = 'Abiana Pro';
    const ws = wb.addWorksheet('RecoveryReport', {
        views: [{ rightToLeft: true }],
        pageSetup: {
            paperSize: 9,
            orientation: 'portrait',
            fitToPage: true,
            fitToWidth: 1,
            fitToHeight: 1
        }
    });

    const totalCols = d.showRemission ? 8 : 7;
    const endColLetter = String.fromCharCode(64 + totalCols);
    const URDU_FONT = 'Jameel Noori Nastaleeq';
    const thinBorder = {
        top: { style: 'thin', color: { argb: 'FF1E293B' } },
        left: { style: 'thin', color: { argb: 'FF1E293B' } },
        bottom: { style: 'thin', color: { argb: 'FF1E293B' } },
        right: { style: 'thin', color: { argb: 'FF1E293B' } }
    };

    const colWidths = d.showRemission
        ? [10, 22, 54, 18, 18, 16, 18, 14]
        : [10, 22, 56, 18, 18, 18, 14];
    ws.columns = colWidths.map(w => ({ width: w }));

    // Row 1: Dept Title
    ws.mergeCells(`A1:${endColLetter}1`);
    const r1 = ws.getRow(1);
    r1.getCell(1).value = d.deptTitle;
    r1.getCell(1).font = { name: URDU_FONT, size: 16, bold: true, color: { argb: 'FF0F172A' } };
    r1.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };
    r1.height = 30;

    // Row 2: Heading Title
    ws.mergeCells(`A2:${endColLetter}2`);
    const r2 = ws.getRow(2);
    r2.getCell(1).value = d.headingTitle;
    r2.getCell(1).font = { name: URDU_FONT, size: 14, bold: true, color: { argb: 'FF1D4ED8' } };
    r2.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };
    r2.height = 26;

    // Row 3: Meta strip
    ws.mergeCells(`A3:${endColLetter}3`);
    const r3 = ws.getRow(3);
    r3.getCell(1).value = `قانونگوئی / سرکل: ${d.urduCircle}   |   تحصیل: ${d.tehsil}   |   ضلع: ${d.district}   |   واصل باقی: ${d.wasilBaki}   |   تاریخ: ${d.dateStr}`;
    r3.getCell(1).font = { name: URDU_FONT, size: 12, bold: true, color: { argb: 'FF1E293B' } };
    r3.getCell(1).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    r3.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
    for (let c = 1; c <= totalCols; c++) {
        r3.getCell(c).border = thinBorder;
    }
    r3.height = 24;

    // Row 4: Table Column Headers (Remission strictly excluded when !d.showRemission)
    const headers = ['نمبر شمار', 'نام پٹواری', 'پٹوار سرکل و شامل موضع جات', 'کل رقم / ڈیمانڈ', 'وصول شدہ رقم'];
    if (d.showRemission) headers.push('چھوٹ / ری مشن');
    headers.push('بقایا رقم', 'فیصد وصولی');

    const headerRow = ws.getRow(4);
    headers.forEach((h, i) => {
        const cell = headerRow.getCell(i + 1);
        cell.value = h;
        cell.font = { name: URDU_FONT, size: 13, bold: true, color: { argb: 'FF0F172A' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E2EC' } };
        cell.border = thinBorder;
    });
    headerRow.height = 28;

    // Data Rows
    d.rows.forEach((rowObj, idx) => {
        const r = ws.getRow(5 + idx);
        const circlesText = (rowObj.circlesLines || []).join('\n');
        const vals = [
            rowObj.srNo,
            rowObj.patwariName,
            circlesText,
            Math.round(Number(rowObj.demand) || 0),
            Math.round(Number(rowObj.paid) || 0)
        ];
        if (d.showRemission) {
            vals.push(Math.round(Number(rowObj.remission) || 0));
        }
        vals.push(Math.round(Number(rowObj.unpaid) || 0));
        vals.push(Math.round(Number(rowObj.pct) || 0));

        const demandIdx = 4;
        const paidIdx = 5;
        const remIdx = d.showRemission ? 6 : -1;
        const unpaidIdx = d.showRemission ? 7 : 6;
        const pctIdx = totalCols;

        vals.forEach((v, colZeroIdx) => {
            const cIdx = colZeroIdx + 1;
            const cell = r.getCell(cIdx);
            cell.value = v;
            cell.border = thinBorder;
            if (cIdx === 3) {
                cell.font = { name: URDU_FONT, size: 12, color: { argb: 'FF0F172A' } };
                cell.alignment = { horizontal: 'right', vertical: 'middle', wrapText: true };
            } else if (cIdx === 2) {
                cell.font = { name: URDU_FONT, size: 13, bold: true, color: { argb: 'FF0F172A' } };
                cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
            } else if (cIdx === pctIdx) {
                cell.font = { name: URDU_FONT, size: 12, bold: true, color: { argb: 'FF0F172A' } };
                cell.alignment = { horizontal: 'center', vertical: 'middle' };
                cell.numFmt = '0"%"';
            } else if (cIdx >= demandIdx && cIdx <= unpaidIdx) {
                const fontColor = cIdx === paidIdx ? 'FF15803D' : (cIdx === unpaidIdx ? 'FFB91C1C' : (cIdx === remIdx ? 'FFB45309' : 'FF0F172A'));
                cell.font = { name: URDU_FONT, size: 12, bold: true, color: { argb: fontColor } };
                cell.alignment = { horizontal: 'center', vertical: 'middle' };
                cell.numFmt = '#,##0';
            } else {
                cell.font = { name: URDU_FONT, size: 12, bold: true, color: { argb: 'FF0F172A' } };
                cell.alignment = { horizontal: 'center', vertical: 'middle' };
            }
        });

        const explicitLines = Math.max(1, (rowObj.circlesLines || []).length);
        const charLines = (rowObj.circlesLines || []).reduce((acc, ln) => acc + Math.max(1, Math.ceil(String(ln).length / 46)), 0);
        r.height = Math.max(28, Math.max(explicitLines, charLines) * 22);
    });

    // Total Row (میزان کل)
    const totRowNum = 5 + d.rows.length;
    const totRow = ws.getRow(totRowNum);
    ws.mergeCells(`A${totRowNum}:C${totRowNum}`);
    totRow.getCell(1).value = 'میزان کل';
    totRow.getCell(4).value = Math.round(Number(d.grandDemand) || 0);
    totRow.getCell(5).value = Math.round(Number(d.grandPaid) || 0);
    if (d.showRemission) {
        totRow.getCell(6).value = Math.round(Number(d.grandRemission) || 0);
        totRow.getCell(7).value = Math.round(Number(d.grandUnpaid) || 0);
        totRow.getCell(8).value = Math.round(Number(d.overallPct) || 0);
    } else {
        totRow.getCell(6).value = Math.round(Number(d.grandUnpaid) || 0);
        totRow.getCell(7).value = Math.round(Number(d.overallPct) || 0);
    }

    for (let c = 1; c <= totalCols; c++) {
        const cell = totRow.getCell(c);
        cell.font = { name: URDU_FONT, size: 13, bold: true, color: { argb: 'FF0F172A' } };
        cell.alignment = { horizontal: c <= 3 ? 'right' : 'center', vertical: 'middle' };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
        cell.border = thinBorder;
        if (c >= 4 && c < totalCols) cell.numFmt = '#,##0';
        if (c === totalCols) cell.numFmt = '0"%"';
    }
    totRow.height = 28;

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    downloadBlobFile(blob, `${filePrefix}.xlsx`);
}

// ==========================================================================
// REFRESH & SYNC
// ==========================================================================
function getUniqueCircles() {
    return Array.from(new Set(masterMouzas.map(m => m.revenueCircle))).filter(Boolean).sort();
}

function refreshAllUI() {
    // 1. KPI Cards (4 summary cards: Districts, Tehsils, Revenue Circles, Unique Mouzas)
    const districts = getUniqueDistricts();
    const tehsils = getTehsilsForDistrict("all");
    const circles = getUniqueCircles();
    const uniqueMouzas = getUniqueMouzaEntries();

    const dEl = document.getElementById('mTotalDistricts');
    const tEl = document.getElementById('mTotalTehsils');
    const cEl = document.getElementById('mTotalCircles');
    const mEl = document.getElementById('mTotalMouzas');

    if (dEl) dEl.innerText = districts.length;
    if (tEl) tEl.innerText = tehsils.length;
    if (cEl) cEl.innerText = circles.length;
    if (mEl) mEl.innerText = uniqueMouzas.length;

    // 2. Hierarchy Filters
    populateHierarchyFilters();

    // 3. Dropdowns
    populateAllCircleDropdowns();
    populateReportYearDropdown();
    populateStatementHierarchySelects();

    // 4. Tables
    renderAssignmentsTable();
    renderCreatedCirclesList();

    // 5. AIT Taxpayers Summary Badges, Excluded Circles & Reconciliation Panels
    updateAitExcludedCirclesUi();
    updateAitTaxpayersBadges();
    if (typeof renderAitReconciliationAndDuplicatePanels === 'function') {
        renderAitReconciliationAndDuplicatePanels();
    }

    // 6. Auto-open default Circle report or refresh active statement so report view stays current
    maybeAutoOpenDefaultReport();
    const stmtContainer = document.getElementById('statementContainer');
    if (stmtContainer && !stmtContainer.classList.contains('d-none')) {
        refreshActiveReportOrStatementIfVisible();
    }
}

function refreshActiveReportOrStatementIfVisible(options = {}) {
    const stmtEl = document.getElementById('statementContainer');
    const stmtVisible = Boolean(stmtEl && !stmtEl.classList.contains('d-none'));
    const pwEl = document.getElementById('patwariWiseReportContainer');
    const pwVisible = Boolean(pwEl && !pwEl.classList.contains('d-none'));
    const scope = document.getElementById('wbReportScope')?.value || 'circle';
    if (scope === 'patwari' || pwVisible) {
        if (selectedPatwariReportKeys.size > 0) {
            handleGeneratePatwariWiseReports({ silent: true });
        }
        return;
    }
    if (stmtVisible) {
        const targetScope = (scope === 'tehsil' || scope === 'district')
            ? scope
            : (lastGeneratedStatementData?.scope || 'tehsil');
        handleGenerateStatement(targetScope, { silent: true });
        return;
    }
    const repCircleSel = document.getElementById('reportCircleSelect');
    if (repCircleSel) {
        if ((!repCircleSel.value || (options.matchedCircles && options.matchedCircles.size > 0 && !options.matchedCircles.has(repCircleSel.value))) && options.matchedCircles && options.matchedCircles.size > 0) {
            repCircleSel.value = Array.from(options.matchedCircles)[0];
            try { localStorage.setItem('abiana_wb_last_circle_ait', repCircleSel.value); } catch (e) {}
            syncReportCirclePickerButtonText();
        }
        if (repCircleSel.value) {
            handleGenerateReport({ silent: true });
        }
    }
}

function maybeAutoOpenDefaultReport() {
    const scopeSel = document.getElementById('wbReportScope');
    const scope = scopeSel ? scopeSel.value : 'circle';

    if (scope === 'patwari') {
        return;
    }

    if (scope === 'tehsil' || scope === 'district') {
        if (isAitMode() && masterMouzas.length > 0) {
            handleGenerateStatement(scope, { silent: true });
        }
        return;
    }

    const stmtContainer = document.getElementById('statementContainer');
    if (stmtContainer && !stmtContainer.classList.contains('d-none')) return;

    const repCircleSel = document.getElementById('reportCircleSelect');
    if (!repCircleSel || !repCircleSel.value) return;

    handleGenerateReport({ silent: true });
}

function attachUserFirestoreListeners(uid) {
    if (!db || !uid) return;
    unsubscribeAllWbListeners();

    const listenMode = activeWbMode;
    const masterCol = collection(db, "users", uid, "master_mouzas");
    const circlesCol = collection(db, "users", uid, "patwar_circles");
    const assignmentsCol = collection(db, "users", uid, "patwari_assignments");
    const stateDoc = doc(db, "users", uid, "portal_state", getStateDocIdForMode(listenMode));
    const aitMetaDoc = doc(db, "users", uid, "portal_state", "ait_taxpayers_meta");

    const unsubMaster = onSnapshot(masterCol, (snap) => {
        if (activeUid !== uid || activeWbMode !== listenMode) return;
        const list = [];
        snap.forEach(d => {
            const data = d.data();
            if (isDocForMode(d.id, data, listenMode)) {
                list.push(data);
            }
        });
        const deduped = (!isAitMode(listenMode) && list.length > 1)
            ? dedupeMasterMouzasArray(list).list
            : list;
        masterMouzas = deduped;
        syncUrduOverridesFromMouzas(uid);
        saveUserCache(uid, 'master_mouzas', masterMouzas, listenMode);
        setCloudStatus("Cloud Synced 🟢");
        refreshAllUI();
    }, (err) => {
        console.warn("master_mouzas listener warning:", err);
    });

    const unsubCircles = onSnapshot(circlesCol, (snap) => {
        if (activeUid !== uid || activeWbMode !== listenMode) return;
        const delSet = new Set(Array.isArray(deletedCircleIds) ? deletedCircleIds : []);
        const list = [];
        snap.forEach(d => {
            const data = d.data();
            if (!delSet.has(d.id) && isDocForMode(d.id, data, listenMode)) {
                list.push({ id: d.id, ...data });
            }
        });
        patwarCircles = list;
        saveUserCache(uid, 'patwar_circles', patwarCircles, listenMode);
        setCloudStatus("Cloud Synced 🟢");
        refreshAllUI();
    }, (err) => {
        console.warn("patwar_circles listener warning:", err);
    });

    const unsubAssignments = onSnapshot(assignmentsCol, (snap) => {
        if (activeUid !== uid || activeWbMode !== listenMode) return;
        const delSet = new Set(Array.isArray(deletedMappingIds) ? deletedMappingIds : []);
        const list = [];
        snap.forEach(d => {
            const data = d.data();
            if (!delSet.has(d.id) && isDocForMode(d.id, data, listenMode)) {
                list.push({ id: d.id, ...data });
            }
        });
        patwarMappings = list;
        saveUserCache(uid, 'patwari_assignments', patwarMappings, listenMode);
        setCloudStatus("Cloud Synced 🟢");
        refreshAllUI();
    }, (err) => {
        console.warn("patwari_assignments listener warning:", err);
    });

    const unsubState = onSnapshot(stateDoc, (snap) => {
        if (activeUid !== uid || activeWbMode !== listenMode) return;
        const stateData = snap.exists() ? (snap.data() || {}) : {};
        deletedCircleIds = Array.isArray(stateData.deletedCircleIds) ? stateData.deletedCircleIds : [];
        deletedMappingIds = Array.isArray(stateData.deletedMappingIds) ? stateData.deletedMappingIds : [];
        saveDeletedIdsLocal(uid);

        urduOverrides = (stateData.urduOverrides && typeof stateData.urduOverrides === 'object') ? stateData.urduOverrides : {};
        reportRemissions = (stateData.reportRemissions && typeof stateData.reportRemissions === 'object') ? stateData.reportRemissions : {};
        dailyRecoveryLedger = (stateData.dailyRecoveryLedger && typeof stateData.dailyRecoveryLedger === 'object') ? stateData.dailyRecoveryLedger : {};
        if (isAitMode(listenMode)) {
            if (stateData.aitGovSyncSnapshot && typeof stateData.aitGovSyncSnapshot === 'object') {
                aitGovSyncSnapshot = normalizeAitGovSyncSnapshot(stateData.aitGovSyncSnapshot);
                saveUserCache(uid, 'ait_gov_snapshot', aitGovSyncSnapshot, 'ait');
            } else if (stateData.aitGovSyncSnapshot === null) {
                aitGovSyncSnapshot = null;
                removeUserCache(uid, 'ait_gov_snapshot', 'ait');
            }
            if (Array.isArray(stateData.aitExcludedCircles)) {
                aitExcludedCircles = normalizeAitExcludedCirclesArray(stateData.aitExcludedCircles);
                saveUserCache(uid, 'ait_excluded_circles', aitExcludedCircles, 'ait');
            }
        }
        syncUrduOverridesFromMouzas(uid);
        saveUserCache(uid, 'urdu_overrides', urduOverrides, listenMode);
        saveUserCache(uid, 'report_remissions', reportRemissions, listenMode);
        saveUserCache(uid, 'daily_ledger', dailyRecoveryLedger, listenMode);

        const delCircles = new Set(deletedCircleIds);
        const delMappings = new Set(deletedMappingIds);
        patwarCircles = patwarCircles.filter(c => !c.id || !delCircles.has(c.id));
        patwarMappings = patwarMappings.filter(m => !m.id || !delMappings.has(m.id));
        refreshAllUI();
        if (isAitMode(listenMode) && document.getElementById('aitMissingFromGovModal')?.classList.contains('show')) {
            updateAitMissingListState();
            renderAitMissingFromGovTable();
        }
    }, (err) => {
        console.warn("portal_state listener warning:", err);
    });

    const unsubAitMeta = onSnapshot(aitMetaDoc, (snap) => {
        if (activeUid !== uid) return;
        if (!snap.exists()) {
            aitKnownCloudPackCount = 0;
            return;
        }
        const meta = snap.data() || {};
        aitKnownCloudPackCount = Number(meta.packCount) || 0;
        const metaUpdatedAt = String(meta.updatedAt || '');
        if (metaUpdatedAt && metaUpdatedAt === lastLoadedAitMetaUpdatedAt) {
            return;
        }
        lastLoadedAitMetaUpdatedAt = metaUpdatedAt;
        loadAitTaxpayersFromCloud(uid, aitKnownCloudPackCount);
    }, (err) => {
        console.warn("ait_taxpayers_meta listener warning:", err);
    });

    if (!isAitMode(listenMode)) {
        const abianaChallansDoc = doc(db, "users", uid, "portal_state", "abiana_challans");
        const unsubAbianaChallans = onSnapshot(abianaChallansDoc, (snap) => {
            if (activeUid !== uid || activeWbMode !== listenMode) return;
            const d = snap.exists() ? (snap.data() || {}) : {};
            abianaChallanDates = (d.items && typeof d.items === 'object') ? d.items : {};
            saveUserCache(uid, 'abiana_challan_dates', abianaChallanDates, 'abiana');
        }, (err) => {
            console.warn("abiana_challans listener warning:", err);
        });
        firestoreUnsubscribes.push(unsubAbianaChallans);
    }

    firestoreUnsubscribes.push(unsubMaster, unsubCircles, unsubAssignments, unsubState, unsubAitMeta);
}

// ==========================================================================
// 6. AIT TAXPAYERS MOUZA-WISE UPLOAD, MANUAL ADD & CIRCLE/MOUZA/TOTAL LIST
// ==========================================================================
function escHtml(str) {
    return String(str ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

function encodeAttrArg(str) {
    return encodeURIComponent(String(str ?? ''));
}

function getAitDuplicateCnicGroups(sourceList = aitTaxpayers) {
    const cnicGroups = new Map();
    (sourceList || []).forEach(p => {
        if (!p) return;
        const k = normalizeCnicKey(p.cnic);
        if (!k) return;
        const realP = isRealPsidValue(p.psid) ? normalizePsidKey(p.psid) : '';
        if (!realP) return;
        if (!cnicGroups.has(k)) cnicGroups.set(k, []);
        cnicGroups.get(k).push(p);
    });

    const groups = [];
    const dupPersonSet = new Set();
    cnicGroups.forEach((arr, cKey) => {
        const distinctPsids = new Set(arr.map(p => normalizePsidKey(p.psid)).filter(isRealPsidValue));
        if (distinctPsids.size >= 2) {
            groups.push({ cnicKey: cKey, items: arr, distinctCount: distinctPsids.size });
            arr.forEach(p => dupPersonSet.add(p));
        }
    });
    groups.sort((a, b) => a.cnicKey.localeCompare(b.cnicKey));
    return { groups, dupPersonSet };
}

function updateAitTaxpayersBadges() {
    const uniqueMouzasCount = new Set(
        aitTaxpayers.map(p => `${normalizeEngKey(p.circle)}___${normalizeEngKey(p.mouza)}`).filter(k => k !== '___')
    ).size;
    const totalCount = aitTaxpayers.length;
    const paidCount = aitTaxpayers.reduce((cnt, p) => cnt + (getAitPersonStatus(p) === 'PAID' ? 1 : 0), 0);
    const unpaidCount = Math.max(0, totalCount - paidCount);
    const dupCount = getAitDuplicateCnicGroups().groups.length;

    const compactPill = document.getElementById('aitCompactStatsPill');
    if (compactPill) {
        compactPill.innerText = `کل افراد: ${totalCount.toLocaleString()} | PAID: ${paidCount.toLocaleString()} | UNPAID: ${unpaidCount.toLocaleString()}`;
    }

    const statsBadge = document.getElementById('aitTaxpayersStatsBadge');
    if (statsBadge) {
        statsBadge.innerText = `کل افراد: ${totalCount.toLocaleString()} | موضع جات: ${uniqueMouzasCount}`;
    }

    const seeListBadge = document.getElementById('aitSeeListCountBadge');
    if (seeListBadge) {
        seeListBadge.innerText = totalCount.toLocaleString();
    }

    const modalHeaderBadge = document.getElementById('aitModalHeaderBadge');
    if (modalHeaderBadge) {
        modalHeaderBadge.innerText = `${totalCount.toLocaleString()} افراد`;
    }

    const modalDupesBadge = document.getElementById('aitModalDupesCountBadge');
    if (modalDupesBadge) {
        modalDupesBadge.innerText = dupCount.toLocaleString();
    }

    if (typeof updateAitMissingListState === 'function') {
        updateAitMissingListState();
    }
}

function getEffectiveGovChallansSourceList() {
    if (aitGovSyncSnapshot && aitGovSyncSnapshot.missingListCleared === true) {
        return [];
    }
    if (Array.isArray(aitLastGovChallans) && aitLastGovChallans.length > 0) {
        return aitLastGovChallans;
    }
    const snapMissing = Array.isArray(aitGovSyncSnapshot?.missingChallans) ? aitGovSyncSnapshot.missingChallans : [];
    const snapExtra = Array.isArray(aitGovSyncSnapshot?.extraChallans) ? aitGovSyncSnapshot.extraChallans : [];
    if (snapMissing.length > 0 || snapExtra.length > 0) {
        return [...snapMissing, ...snapExtra];
    }
    if (aitGovSyncSnapshot && Array.isArray(aitGovSyncSnapshot.paidChallans) && aitGovSyncSnapshot.paidChallans.length > 0) {
        return aitGovSyncSnapshot.paidChallans.map(x => ({ ...x, paymentStatus: 'PAID' }));
    }
    return [];
}

function getAitGovRowDismissKey(g) {
    if (!g || typeof g !== 'object') return '';
    const p = isRealPsidValue(g.psid) ? normalizePsidKey(g.psid) : '';
    if (p) return `PSID:${p}`;
    const ck = normalizeCnicKey(g.cnicKey || g.cnic);
    const amt = Math.round(Number(g.amount) || 0);
    if (ck) return `CNIC:${ck}__${amt}`;
    const np = normalizePersonNamePairKey(g.name, g.fatherName);
    if (np) return `NAME:${np}__${amt}`;
    return '';
}

function computeGovRowsDiffSplit(sourceGovList = null) {
    if (!sourceGovList && aitGovSyncSnapshot && aitGovSyncSnapshot.missingListCleared === true) {
        return { missing: [], extraChallans: [] };
    }
    const rawList = Array.isArray(sourceGovList) ? sourceGovList : getEffectiveGovChallansSourceList();
    if (!Array.isArray(rawList) || rawList.length === 0) {
        return { missing: [], extraChallans: [] };
    }

    const dismissedSet = new Set(
        Array.isArray(aitGovSyncSnapshot?.dismissedMissingKeys)
            ? aitGovSyncSnapshot.dismissedMissingKeys.map(k => String(k || '').trim()).filter(Boolean)
            : []
    );
    const aitByGovKey = new Map();
    const aitByPsid = new Map();
    const aitByCnic = new Map();
    const aitByNamePair = new Map();

    // Sort so records with valid assigned Mouza/Circle come first
    const orderedIdx = aitTaxpayers.map((_, i) => i).sort((a, b) => {
        const ua = isAitRecordUnassigned(aitTaxpayers[a]) ? 1 : 0;
        const ub = isAitRecordUnassigned(aitTaxpayers[b]) ? 1 : 0;
        return ua - ub;
    });

    orderedIdx.forEach(idx => {
        const p = aitTaxpayers[idx];
        if (!p) return;
        const gk = String(p.sourceGovKey || '').trim();
        if (gk && !aitByGovKey.has(gk)) aitByGovKey.set(gk, idx);
        const pk = isRealPsidValue(p.psid) ? normalizePsidKey(p.psid) : '';
        if (pk && !aitByPsid.has(pk)) aitByPsid.set(pk, idx);
        const ck = normalizeCnicKey(p.cnic);
        if (ck) {
            if (!aitByCnic.has(ck)) aitByCnic.set(ck, []);
            aitByCnic.get(ck).push(idx);
        }
        const np = normalizePersonNamePairKey(p.name, p.fatherName);
        if (np) {
            if (!aitByNamePair.has(np)) aitByNamePair.set(np, []);
            aitByNamePair.get(np).push(idx);
        }
    });

    const normalizedItems = rawList
        .filter(g => g && typeof g === 'object')
        .map((g, i) => {
            const gPsid = isRealPsidValue(g.psid) ? normalizePsidKey(g.psid) : '';
            const gCnic = cleanAitDigitIdText(g.cnic || g.cnicKey || '');
            const gCnicKey = normalizeCnicKey(gCnic || g.cnicKey || '');
            const gName = String(g.name || '').trim();
            const gFather = String(g.fatherName || '').trim();
            const gStatus = String(g.paymentStatus || g.status || '').toUpperCase() === 'PAID' ? 'PAID' : 'UNPAID';
            const baseItem = {
                _i: i,
                name: gName,
                fatherName: gFather,
                cnic: gCnic || gCnicKey || '',
                cnicKey: gCnicKey,
                psid: gPsid,
                taxYear: String(g.taxYear || '2026').trim(),
                paymentStatus: gStatus,
                paymentDate: gStatus === 'PAID' ? (normalizeAitStoredPaymentDate(g.paymentDate) || '') : '',
                amount: Math.round(Number(g.amount) || 0),
                mouzaHint: String(g.mouzaHint || g.mouza || '').trim(),
                circleHint: String(g.circleHint || g.circle || '').trim()
            };
            baseItem.govRowKey = getAitGovRowDismissKey(baseItem);
            return baseItem;
        });

    const matchedDbIndices = new Set();
    const matchedRowIndices = new Set();

    // Pass 0: Explicitly added or dismissed from Missing modal
    normalizedItems.forEach(item => {
        if (!item.govRowKey) return;
        if (dismissedSet.has(item.govRowKey)) {
            matchedRowIndices.add(item._i);
            return;
        }
        if (aitByGovKey.has(item.govRowKey)) {
            const idx = aitByGovKey.get(item.govRowKey);
            matchedDbIndices.add(idx);
            matchedRowIndices.add(item._i);
        }
    });

    // Pass 1: Strict exact PSID matches
    normalizedItems.forEach(item => {
        if (matchedRowIndices.has(item._i)) return;
        if (!item.psid || !aitByPsid.has(item.psid)) return;
        const idx = aitByPsid.get(item.psid);
        if (!matchedDbIndices.has(idx)) {
            matchedDbIndices.add(idx);
            matchedRowIndices.add(item._i);
        }
    });

    // Pass 2: Remaining rows by CNIC (unbound slot) or Name+FatherName fallback
    normalizedItems.forEach(item => {
        if (matchedRowIndices.has(item._i)) return;
        let foundIdx = -1;
        if (item.cnicKey && aitByCnic.has(item.cnicKey)) {
            const pool = aitByCnic.get(item.cnicKey);
            const unbound = pool.filter(idx => !matchedDbIndices.has(idx));
            if (unbound.length > 0) {
                foundIdx = unbound.find(idx => Math.round(Number(aitTaxpayers[idx]?.amount) || 0) === item.amount)
                    ?? unbound.find(idx => {
                        const pPsid = isRealPsidValue(aitTaxpayers[idx]?.psid) ? normalizePsidKey(aitTaxpayers[idx]?.psid) : '';
                        return !pPsid || !item.psid || pPsid === item.psid;
                    })
                    ?? unbound[0];
            }
        }
        if (foundIdx < 0) {
            const np = normalizePersonNamePairKey(item.name, item.fatherName);
            if (np && aitByNamePair.has(np)) {
                const pool = aitByNamePair.get(np);
                foundIdx = pool.find(idx => {
                    if (matchedDbIndices.has(idx)) return false;
                    return areCnicValuesCompatible(item.cnic, item.cnicKey, aitTaxpayers[idx]?.cnic);
                }) ?? -1;
            }
        }
        if (foundIdx >= 0) {
            matchedDbIndices.add(foundIdx);
            matchedRowIndices.add(item._i);
        }
    });

    // Pass 3: Separate 2nd/extra challans whose CNIC (or compatible Name+FatherName) ALREADY exists anywhere in DB
    const missing = [];
    const extraChallans = [];

    normalizedItems.forEach(item => {
        if (matchedRowIndices.has(item._i)) return;

        let existingPersonIdx = -1;
        if (item.cnicKey && aitByCnic.has(item.cnicKey)) {
            const pool = aitByCnic.get(item.cnicKey);
            if (pool.length > 0) {
                existingPersonIdx = pool[0];
            }
        }
        if (existingPersonIdx < 0) {
            const np = normalizePersonNamePairKey(item.name, item.fatherName);
            if (np && aitByNamePair.has(np)) {
                const pool = aitByNamePair.get(np);
                existingPersonIdx = pool.find(idx =>
                    areCnicValuesCompatible(item.cnic, item.cnicKey, aitTaxpayers[idx]?.cnic)
                ) ?? -1;
            }
        }

        if (existingPersonIdx >= 0) {
            const existingPerson = aitTaxpayers[existingPersonIdx] || {};
            const dbMouza = String(existingPerson.mouza || '').trim();
            const dbCircle = String(existingPerson.circle || '').trim();
            extraChallans.push({
                ...item,
                mouzaHint: (dbMouza && !isUnassignedMouzaOrCircle(dbMouza)) ? dbMouza : (dbMouza || item.mouzaHint || ''),
                circleHint: (dbCircle && !isUnassignedMouzaOrCircle(dbCircle)) ? dbCircle : (dbCircle || item.circleHint || ''),
                isExistingPersonExtraChallan: true
            });
        } else {
            missing.push(item);
        }
    });

    const sortRows = (arr) => {
        arr.sort((a, b) => {
            if (a.paymentStatus !== b.paymentStatus) return a.paymentStatus === 'PAID' ? -1 : 1;
            return a._i - b._i;
        });
        return arr.map((item, idx) => ({ ...item, _origIdx: idx }));
    };

    return {
        missing: sortRows(missing),
        extraChallans: sortRows(extraChallans)
    };
}

function computeMissingGovRowsAgainstDb(sourceGovList = null) {
    return computeGovRowsDiffSplit(sourceGovList).missing;
}

function updateAitMissingListState() {
    const split = computeGovRowsDiffSplit();
    aitMissingFromDbList = split.missing;
    aitExtraChallansForExistingDbList = split.extraChallans;
    const cnt = aitMissingFromDbList.length;
    if (
        aitGovSyncSnapshot &&
        typeof aitGovSyncSnapshot === 'object' &&
        (aitGovSyncSnapshot.missingListCleared === true || (Array.isArray(aitLastGovChallans) && aitLastGovChallans.length > 0) || Array.isArray(aitGovSyncSnapshot.missingChallans) || Array.isArray(aitGovSyncSnapshot.extraChallans))
    ) {
        const prevLen = Array.isArray(aitGovSyncSnapshot.missingChallans) ? aitGovSyncSnapshot.missingChallans.length : -1;
        const prevExtraLen = Array.isArray(aitGovSyncSnapshot.extraChallans) ? aitGovSyncSnapshot.extraChallans.length : -1;
        aitGovSyncSnapshot.missingChallans = aitMissingFromDbList.map(({ _i, _origIdx, govRowKey, isExistingPersonExtraChallan, ...rest }) => rest);
        aitGovSyncSnapshot.extraChallans = aitExtraChallansForExistingDbList.map(({ _i, _origIdx, govRowKey, isExistingPersonExtraChallan, ...rest }) => rest);
        if (activeUid && (prevLen !== aitGovSyncSnapshot.missingChallans.length || prevExtraLen !== aitGovSyncSnapshot.extraChallans.length)) {
            saveUserCache(activeUid, 'ait_gov_snapshot', aitGovSyncSnapshot, 'ait');
        }
    }
    const btnBadge = document.getElementById('aitMissingBtnCountBadge');
    if (btnBadge) {
        btnBadge.innerText = cnt.toLocaleString();
        btnBadge.classList.toggle('bg-danger', cnt > 0);
        btnBadge.classList.toggle('text-white', cnt > 0);
        btnBadge.classList.toggle('bg-dark', cnt === 0);
        btnBadge.classList.toggle('text-warning', cnt === 0);
    }
    if (document.getElementById('aitMissingFromGovModal')?.classList.contains('show')) {
        renderAitMissingFromGovTable();
    }
}

function renderAitMissingFromGovTable() {
    const tbody = document.getElementById('aitMissingModalTableBody');
    const summaryEl = document.getElementById('aitMissingModalSummaryText');
    const countBadge = document.getElementById('aitMissingModalCountBadge');
    if (!tbody) return;

    const statusFilter = document.getElementById('aitMissingStatusFilter')?.value || 'all';
    const isExtraMode = statusFilter === 'extra';
    const search = (document.getElementById('aitMissingSearchInput')?.value || '').trim().toLowerCase();
    const searchDigits = search.replace(/\D/g, '');

    const totalMissing = aitMissingFromDbList.length;
    const paidMissing = aitMissingFromDbList.filter(x => x.paymentStatus === 'PAID').length;
    const unpaidMissing = totalMissing - paidMissing;
    const totalExtra = aitExtraChallansForExistingDbList.length;
    const govTotal = (Array.isArray(aitLastGovChallans) && aitLastGovChallans.length > 0)
        ? aitLastGovChallans.length
        : (Number(aitGovSyncSnapshot?.totalParsed) || 0);

    if (countBadge) {
        countBadge.innerText = isExtraMode
            ? `${totalExtra.toLocaleString()} ڈبل/اضافی`
            : `${totalMissing.toLocaleString()} Missing`;
    }
    if (summaryEl) {
        if (govTotal === 0 && totalMissing === 0 && totalExtra === 0) {
            summaryEl.innerText = 'گورنمنٹ پورٹل سے موازنہ کرنے کے لیے پہلے Auto Fetch یا CSV اپلوڈ کریں۔';
        } else {
            summaryEl.innerText = `گورنمنٹ پورٹل: ${govTotal.toLocaleString()} | ہمارے ڈیٹا بیس: ${aitTaxpayers.length.toLocaleString()} | Missing (DB میں نہیں): ${totalMissing.toLocaleString()} (PAID: ${paidMissing.toLocaleString()} | UNPAID: ${unpaidMissing.toLocaleString()}) | ڈبل/اضافی چالان (پہلے سے DB میں موجود): ${totalExtra.toLocaleString()}`;
        }
    }

    const baseSourceList = isExtraMode ? aitExtraChallansForExistingDbList : aitMissingFromDbList;
    const filtered = baseSourceList.filter(item => {
        if (!isExtraMode && statusFilter !== 'all' && item.paymentStatus !== statusFilter) return false;
        if (search) {
            if (searchDigits.length >= 3 && (String(item.cnicKey || item.cnic).includes(searchDigits) || String(item.psid || '').includes(searchDigits))) {
                return true;
            }
            const hay = [item.name, item.fatherName, item.cnic, item.psid, item.taxYear, item.mouzaHint, item.circleHint].join(' ').toLowerCase();
            if (!hay.includes(search)) return false;
        }
        return true;
    });

    if (filtered.length === 0) {
        let emptyMsg = 'کوئی Missing ریکارڈ نہیں ہے — تمام افراد ڈیٹا بیس میں موجود ہیں! ✅';
        if (govTotal === 0 && totalMissing === 0 && totalExtra === 0) {
            emptyMsg = 'پہلے گورنمنٹ پورٹل سے سنک یا CSV اپلوڈ کریں تاکہ Missing افراد کی فہرست بن سکے۔';
        } else if (isExtraMode) {
            emptyMsg = 'کوئی اضافی یا ڈبل چالان ریکارڈ نہیں ہے۔ ✅';
        } else if (statusFilter === 'all' && totalMissing === 0 && totalExtra > 0) {
            emptyMsg = `تمام افراد ڈیٹا بیس میں موجود ہیں! ✅ (${totalExtra.toLocaleString()} ڈبل/اضافی چالان دیکھنے کے لیے اوپر فلٹر سے "ڈبل / اضافی چالان" منتخب کریں)`;
        }
        tbody.innerHTML = `<tr><td colspan="10" class="text-center py-4 text-muted fw-bold">${emptyMsg}</td></tr>`;
        return;
    }

    const listKindArg = isExtraMode ? 'extra' : 'missing';
    tbody.innerHTML = filtered.map((item, idx) => {
        const statusBadge = item.paymentStatus === 'PAID'
            ? '<span class="badge bg-success">PAID</span>'
            : '<span class="badge bg-danger-subtle text-danger border border-danger">UNPAID</span>';
        const hintLoc = [item.mouzaHint, item.circleHint].filter(Boolean).join(' / ') || 'غیر متعین';
        const hintHtml = isExtraMode
            ? `<span class="badge bg-info-subtle text-dark border border-info mb-1">DB میں موجود</span><br>${escHtml(hintLoc)}`
            : escHtml(hintLoc);
        return `
            <tr>
                <td class="fw-bold">${idx + 1}</td>
                <td class="fw-bold text-dark">${escHtml(item.name || '-')}</td>
                <td>${escHtml(item.fatherName || '-')}</td>
                <td dir="ltr" class="fw-bold">${escHtml(item.cnic || '-')}</td>
                <td dir="ltr" class="font-monospace">${escHtml(item.psid || '-')}</td>
                <td dir="ltr">${escHtml(item.taxYear || '2026')}</td>
                <td class="fw-bold text-primary">${Math.round(Number(item.amount) || 0).toLocaleString()}</td>
                <td>${statusBadge}</td>
                <td class="small text-muted">${hintHtml}</td>
                <td>
                    <button type="button" class="btn btn-success btn-sm fw-bold py-0 px-2" onclick="window.openAddMissingGovPersonModal(${item._origIdx}, '${listKindArg}')">
                        ➕ Add
                    </button>
                </td>
            </tr>
        `;
    }).join('');
}

function openAitMissingFromGovModal() {
    updateAitMissingListState();
    renderAitMissingFromGovTable();
    const modalEl = document.getElementById('aitMissingFromGovModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        window.bootstrap.Modal.getOrCreateInstance(modalEl).show();
    }
}

window.openAddMissingGovPersonModal = (origIdx, listKind = 'missing') => {
    const srcList = listKind === 'extra' ? aitExtraChallansForExistingDbList : aitMissingFromDbList;
    const item = Array.isArray(srcList) ? srcList[origIdx] : null;
    if (!item) return;
    openAddAitPersonModal({ prefillMissing: item, missingIdx: origIdx });
};

async function handleClearAitMissingList() {
    if (!confirm("کیا آپ اس Missing فہرست کو صاف (Clear) کرنا چاہتے ہیں؟\n\n(آپ کے محفوظ شدہ AIT ڈیٹا بیس یا رپورٹس پر کوئی اثر نہیں پڑے گا؛ صرف پرانی Missing فہرست خالی ہو جائے گی)")) {
        return;
    }
    aitLastGovChallans = [];
    aitMissingFromDbList = [];
    aitExtraChallansForExistingDbList = [];
    pendingMissingGovSourceItem = null;
    if (activeUid) {
        removeUserCache(activeUid, 'ait_gov_all_challans', 'ait');
    }
    if (!aitGovSyncSnapshot || typeof aitGovSyncSnapshot !== 'object') {
        aitGovSyncSnapshot = { paidChallans: [] };
    }
    aitGovSyncSnapshot.missingChallans = [];
    aitGovSyncSnapshot.extraChallans = [];
    aitGovSyncSnapshot.missingListCleared = true;
    aitGovSyncSnapshot.dismissedMissingKeys = [];
    if (activeUid) {
        saveUserCache(activeUid, 'ait_gov_snapshot', aitGovSyncSnapshot, 'ait');
    }
    const searchEl = document.getElementById('aitMissingSearchInput');
    if (searchEl) searchEl.value = '';
    const filterEl = document.getElementById('aitMissingStatusFilter');
    if (filterEl) filterEl.value = 'all';

    updateAitMissingListState();
    renderAitMissingFromGovTable();
    if (currentUser) {
        setCloudStatus("Saving... 🟡");
        await syncUserBackupToCloud('ait');
        setCloudStatus("Cloud Synced 🟢");
    }
}

async function loadAitTaxpayersFromCloud(uid, packCount) {
    if (!db || !uid) return;
    if (packCount <= 0) {
        aitTaxpayers = [];
        saveUserCache(uid, 'taxpayers', aitTaxpayers, 'ait');
        updateAitTaxpayersBadges();
        renderAitModalIfOpen();
        return;
    }

    try {
        const loaded = [];
        const batchReads = [];
        for (let i = 0; i < packCount; i++) {
            batchReads.push(getDoc(doc(db, "users", uid, "portal_state", `ait_taxpayers_p${i}`)));
        }
        const snaps = await Promise.all(batchReads);
        if (activeUid !== uid) return;
        snaps.forEach(s => {
            if (s.exists()) {
                const data = s.data() || {};
                if (Array.isArray(data.items)) {
                    loaded.push(...data.items);
                }
            }
        });
        aitTaxpayers = loaded;
        saveUserCache(uid, 'taxpayers', aitTaxpayers, 'ait');
        const migFlagKey = `abiana_ait_dedup_done_${AIT_DEDUP_MIGRATION_VERSION}_${uid}`;
        let alreadyMigrated = false;
        try { alreadyMigrated = localStorage.getItem(migFlagKey) === '1'; } catch (e) {}
        if (!isAitAutoCleanRunning && aitTaxpayers.length > 0 && (!alreadyMigrated || hasDirtyAitDigitsOrDuplicates(aitTaxpayers))) {
            const cleanRes = await cleanDuplicateUnassignedAitRecords({ saveToCloud: Boolean(currentUser), showAlert: false });
            try {
                if (currentUser && !cleanRes?.error) {
                    localStorage.setItem(migFlagKey, '1');
                }
            } catch (e) {}
        }
        updateAitTaxpayersBadges();
        renderAitModalIfOpen();
        if (typeof renderAitReconciliationAndDuplicatePanels === 'function') {
            renderAitReconciliationAndDuplicatePanels();
        }
        if (typeof renderWbGovVerificationBanner === 'function') {
            renderWbGovVerificationBanner();
        }
        if (isAitMode()) {
            refreshActiveReportOrStatementIfVisible();
            if (document.getElementById('dailyLedgerModal')?.classList.contains('show')) {
                renderDailyLedgerTable();
            }
        }
    } catch (err) {
        console.warn("Load AIT taxpayers packs warning:", err);
    }
}

async function saveAitTaxpayersToStorageAndCloud(options = {}) {
    if (activeUid) {
        saveUserCache(activeUid, 'taxpayers', aitTaxpayers, 'ait');
    }
    updateAitTaxpayersBadges();
    if (!options.skipReportRefresh && isAitMode() && document.getElementById('reportCircleSelect')?.value) {
        handleGenerateReport();
    }

    if (!db || !currentUser) return;
    const uid = currentUser.uid;
    const PACK_SIZE = 300;
    const packs = [];
    for (let i = 0; i < aitTaxpayers.length; i += PACK_SIZE) {
        packs.push(aitTaxpayers.slice(i, i + PACK_SIZE));
    }

    const nowIso = new Date().toISOString();
    lastLoadedAitMetaUpdatedAt = nowIso;
    const prevPackCount = aitKnownCloudPackCount;
    const newPackCount = packs.length;

    setCloudStatus("Saving... 🟡");
    try {
        const totalPacks = Math.max(1, packs.length);
        for (let i = 0; i < packs.length; i++) {
            if (typeof options.onProgress === 'function') {
                const pct = 80 + Math.round(((i + 1) / totalPacks) * 8);
                options.onProgress(pct, `☁️ AIT ریکارڈز کلاؤڈ پر محفوظ ہو رہے ہیں (پیکٹ ${i + 1}/${totalPacks})...`);
            }
            await setDoc(doc(db, "users", uid, "portal_state", `ait_taxpayers_p${i}`), {
                packIndex: i,
                recoveryMode: 'ait',
                items: packs[i],
                updatedAt: nowIso
            });
        }

        await setDoc(doc(db, "users", uid, "portal_state", "ait_taxpayers_meta"), {
            recoveryMode: 'ait',
            packCount: newPackCount,
            totalRecords: aitTaxpayers.length,
            updatedAt: nowIso
        });

        for (let i = newPackCount; i < prevPackCount; i++) {
            await deleteDoc(doc(db, "users", uid, "portal_state", `ait_taxpayers_p${i}`));
        }
        aitKnownCloudPackCount = newPackCount;
    } catch (err) {
        console.warn("Save AIT taxpayers packs warning:", err);
    }
    if (!options.keepCloudSavingStatus) {
        setCloudStatus("Cloud Synced 🟢");
    }
}

const cleanDigits = (v) => String(v ?? '').replace(/\D/g, '');

function unwrapExcelFormulaString(raw) {
    let s = String(raw ?? '').trim();
    if (!s) return '';
    if (/^=+\s*["'].*["']$/.test(s)) {
        s = s.replace(/^=+\s*["']/, '').replace(/["']$/, '').trim();
    } else if (/^=+\s*[\d\-\s]+$/.test(s)) {
        s = s.replace(/^=+\s*/, '').trim();
    }
    return s;
}

function getExactSheetCellDisplayText(cell) {
    if (!cell) return '';
    if (cell.f !== undefined && cell.f !== null) {
        const unwrappedFormula = unwrapExcelFormulaString('=' + String(cell.f).replace(/^=+/, ''));
        if (unwrappedFormula && (cell.v === undefined || cell.v === null || cell.v === '' || /^=/.test(String(cell.v)))) {
            return unwrappedFormula;
        }
    }
    if (cell.t === 's' || cell.t === 'str') {
        return unwrapExcelFormulaString(cell.v ?? '');
    }
    if (cell.w !== undefined && cell.w !== null) {
        const wStr = unwrapExcelFormulaString(cell.w);
        if (wStr && !/[eE][+-]?\d+/.test(wStr)) {
            return wStr;
        }
    }
    if (cell.v !== undefined && cell.v !== null) {
        if (typeof cell.v === 'number') {
            if (Number.isInteger(cell.v) || Math.abs(cell.v) >= 1e9) {
                return cell.v.toLocaleString('en-US', { useGrouping: false, maximumFractionDigits: 6 });
            }
            return String(cell.v);
        }
        return unwrapExcelFormulaString(cell.v);
    }
    return '';
}

function cleanAitDigitIdText(val) {
    let s = unwrapExcelFormulaString(val);
    if (!s || s === '-' || s === '—' || /^none$|^null$|^undefined$|^n\/?a$/i.test(s)) return '';
    if (/^\d+\.0+$/.test(s)) s = s.replace(/\.0+$/, '');
    if (/[*xX]/.test(s)) return s.trim();
    const digits = cleanDigits(s);
    if (digits.length >= 6) return digits;
    return s.trim();
}

function normalizeCnicKey(val) {
    const s = unwrapExcelFormulaString(val);
    if (!s || /[*xX]/.test(s)) return '';
    const digitsOnly = cleanDigits(s);
    if (digitsOnly.length >= 9) return digitsOnly;
    return '';
}

function normalizePsidKey(val) {
    const s = unwrapExcelFormulaString(val).replace(/^psid[\s:#\-]*/i, '');
    if (!s) return '';
    return cleanDigits(s);
}

function isRealPsidValue(val) {
    const p = normalizePsidKey(val);
    return Boolean(p && !/^0+$/.test(p));
}

function hasDirtyAitDigitsOrDuplicates(records) {
    if (!Array.isArray(records) || records.length === 0) return false;
    const seenPsids = new Set();
    const realCnicAmtSet = new Set();
    const emptyPsidCnicAmts = [];
    for (let i = 0; i < records.length; i++) {
        const p = records[i];
        if (!p) continue;
        const rawPsid = String(p.psid ?? '');
        const cleanP = isRealPsidValue(rawPsid) ? normalizePsidKey(rawPsid) : '';
        if (rawPsid && rawPsid !== cleanP) return true;
        const rawCnic = String(p.cnic ?? '');
        if (rawCnic && !/[*xX]/.test(rawCnic)) {
            const cleanC = cleanDigits(rawCnic);
            if (cleanC && rawCnic !== cleanC) return true;
        }
        if (/ڈبل چالان/.test(String(p.remarks || ''))) return true;
        if (cleanP) {
            if (seenPsids.has(cleanP)) return true;
            seenPsids.add(cleanP);
            const ck = normalizeCnicKey(p.cnic);
            const amt = Math.round(Number(p.amount) || 0);
            if (ck && amt > 0) realCnicAmtSet.add(`${ck}___${amt}`);
        } else {
            const ck = normalizeCnicKey(p.cnic);
            const amt = Math.round(Number(p.amount) || 0);
            if (ck && amt > 0) emptyPsidCnicAmts.push(`${ck}___${amt}`);
        }
    }
    for (let i = 0; i < emptyPsidCnicAmts.length; i++) {
        if (realCnicAmtSet.has(emptyPsidCnicAmts[i])) return true;
    }
    return false;
}

function normalizeGovChallanList(rawList, defaultStatus = '') {
    if (!Array.isArray(rawList)) return [];
    const dedupMap = new Map();
    rawList.forEach(item => {
        if (!item || typeof item !== 'object') return;
        const psid = isRealPsidValue(item.psid) ? normalizePsidKey(item.psid) : '';
        const cnic = cleanAitDigitIdText(item.cnic || item.cnicKey || '');
        const cnicKey = normalizeCnicKey(cnic || item.cnicKey || '');
        const amount = Math.round(Number(item.amount) || 0);
        const stRaw = String(item.paymentStatus || item.status || defaultStatus || 'PAID').toUpperCase();
        const paymentStatus = stRaw === 'PAID' ? 'PAID' : 'UNPAID';
        const key = psid
            ? `PSID___${psid}`
            : (cnicKey ? `CNIC___${cnicKey}___${amount}___${paymentStatus}` : `NAME___${normalizePersonNamePairKey(item.name, item.fatherName)}___${amount}___${paymentStatus}`);
        dedupMap.set(key, {
            ...item,
            psid,
            cnic: cnic || cnicKey || '',
            cnicKey,
            amount,
            paymentStatus,
            paymentDate: paymentStatus === 'PAID' ? (normalizeAitStoredPaymentDate(item.paymentDate) || '') : ''
        });
    });
    return Array.from(dedupMap.values());
}

function normalizeAitGovSyncSnapshot(snap) {
    if (!snap || typeof snap !== 'object') return null;
    const paidChallans = normalizeGovChallanList(snap.paidChallans, 'PAID');
    const missingChallans = Array.isArray(snap.missingChallans)
        ? normalizeGovChallanList(snap.missingChallans, 'UNPAID')
        : [];
    const totalPaidAmount = Math.round(paidChallans.reduce((s, x) => s + (Number(x.amount) || 0), 0));
    return {
        ...snap,
        paidChallans,
        missingChallans,
        totalPaidCount: paidChallans.length,
        totalPaidAmount
    };
}

function isAitUnassignedText(val) {
    const t = String(val ?? '').trim();
    if (!t || t === '-' || t === '—' || /^none$|^null$|^undefined$|^unassigned$/i.test(t)) return true;
    return t === 'غیر متعین موضع' || t === 'غیر متعین سرکل' || t.includes('غیر متعین');
}

function isAitRecordUnassigned(p) {
    if (!p) return true;
    return isAitUnassignedText(p.mouza) || isAitUnassignedText(p.circle);
}

function normalizePersonNamePairKey(name, fatherName) {
    const n = normalizeUrduMatchKey(name);
    const f = normalizeUrduMatchKey(fatherName);
    if (!n || !f) return '';
    return `${n}___${f}`;
}

function normalizeAitGovDateToIso(rawVal) {
    if (rawVal === null || rawVal === undefined || rawVal === '') return '';
    if (rawVal instanceof Date) {
        if (Number.isNaN(rawVal.getTime())) return '';
        return `${rawVal.getFullYear()}-${String(rawVal.getMonth() + 1).padStart(2, '0')}-${String(rawVal.getDate()).padStart(2, '0')}`;
    }
    if (typeof rawVal === 'number' && Number.isFinite(rawVal) && rawVal > 20000 && rawVal < 80000) {
        const utc = new Date(Math.round((rawVal - 25569) * 86400 * 1000));
        if (!Number.isNaN(utc.getTime())) {
            return `${utc.getUTCFullYear()}-${String(utc.getUTCMonth() + 1).padStart(2, '0')}-${String(utc.getUTCDate()).padStart(2, '0')}`;
        }
    }
    const s = String(rawVal).trim();
    if (!s || s === '-' || s === '—' || /^none$|^null$|^undefined$|^n\/?a$/i.test(s)) return '';

    // Full ISO timestamp with explicit timezone (Z or +/-HH:MM) -> convert cleanly into local calendar YYYY-MM-DD
    if (/^\d{4}-\d{2}-\d{2}T.*(?:Z|[+\-]\d{2}:?\d{2})$/i.test(s)) {
        const dt = new Date(s);
        if (!Number.isNaN(dt.getTime())) {
            return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
        }
    }

    // YYYY-MM-DD or YYYY/MM/DD or YYYY.MM.DD (date-only or naive local timestamp)
    const isoMatch = s.match(/^(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})(?:[T\s].*)?$/);
    if (isoMatch) {
        const y = Number(isoMatch[1]);
        const m = Number(isoMatch[2]);
        const d = Number(isoMatch[3]);
        if (y >= 1990 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
            return `${String(y).padStart(4, '0')}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
        }
    }

    // DD/MM/YYYY, DD.MM.YYYY, DD-MM-YYYY, or MM/DD/YYYY (auto-detects when middle part > 12)
    const dmyMatch = s.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})(?:\s.*)?$/);
    if (dmyMatch) {
        const p1 = Number(dmyMatch[1]);
        const p2 = Number(dmyMatch[2]);
        let y = Number(dmyMatch[3]);
        if (dmyMatch[3].length === 2) y += 2000;
        let d = p1;
        let m = p2;
        if (p2 > 12 && p1 >= 1 && p1 <= 12) {
            m = p1;
            d = p2;
        }
        if (y >= 1990 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
            return `${String(y).padStart(4, '0')}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
        }
    }

    // Named month formats e.g. "14 Dec 2026" or "Dec 14, 2026"
    if (/[a-zA-Z]{3}/.test(s)) {
        const parsed = new Date(s);
        if (!Number.isNaN(parsed.getTime())) {
            return `${parsed.getFullYear()}-${String(parsed.getMonth() + 1).padStart(2, '0')}-${String(parsed.getDate()).padStart(2, '0')}`;
        }
    }
    return '';
}

function normalizeDateToLocalYMD(rawVal) {
    return normalizeAitGovDateToIso(rawVal);
}

function normalizeAitStoredPaymentDate(rawVal) {
    if (rawVal === null || rawVal === undefined || rawVal === '') return '';
    const s = String(rawVal).trim();
    if (!s) return '';
    if (/^(?:prev|previous|سابقہ|سابقہ وصولی)$/i.test(s)) return 'PREVIOUS';
    return normalizeAitGovDateToIso(rawVal);
}

function areCnicValuesCompatible(rawRowCnic, rowCnicKey, candCnic) {
    const rowRaw = cleanAitDigitIdText(rawRowCnic || '');
    const candRaw = cleanAitDigitIdText(candCnic || '');
    const rowDigits = rowRaw.replace(/[^\d]/g, '');
    const candDigits = candRaw.replace(/[^\d]/g, '');

    if (!rowDigits || !candDigits) return true;

    const rowMasked = /[*xX]/.test(rowRaw) || rowDigits.length < 9;
    const candMasked = /[*xX]/.test(candRaw) || candDigits.length < 9;
    if (rowMasked || candMasked) {
        const checkMask = (maskedStr, fullDigits) => {
            const cleaned = maskedStr.replace(/[\s\-]/g, '');
            const chunks = cleaned.split(/[*xX]+/).map(c => c.replace(/[^\d]/g, '')).filter(Boolean);
            if (chunks.length === 0) return true;
            if (chunks.length === 1) return fullDigits.includes(chunks[0]);
            return fullDigits.startsWith(chunks[0]) && fullDigits.endsWith(chunks[chunks.length - 1]);
        };
        if (rowMasked && !candMasked) return checkMask(rowRaw, candDigits);
        if (candMasked && !rowMasked) return checkMask(candRaw, rowDigits);
        return true;
    }

    const rKey = rowCnicKey || normalizeCnicKey(rowRaw);
    const cKey = normalizeCnicKey(candRaw);
    if (!rKey || !cKey) return true;
    return rKey === cKey;
}

function resolveAitTaxpayerCircleForLedger(p, resolveCache = null) {
    if (!p || isAitRecordUnassigned(p)) return '';
    const raw = String(p.matchedCircle || p.circle || '').trim();
    if (!raw || isAitUnassignedText(raw)) return '';
    if (resolveCache && resolveCache.has(raw)) return resolveCache.get(raw);
    const found = findMatchingMasterCircleForName(raw) || raw;
    if (resolveCache) resolveCache.set(raw, found);
    return found;
}

function reconcileAitDailyLedgerFromTaxpayers() {
    if (!Array.isArray(aitTaxpayers) || aitTaxpayers.length === 0) return false;
    const yr = (document.getElementById('reportYearSelect')?.value || '2026').trim();
    const resolveCache = new Map();
    const rebuiltByKey = {};
    const paidCircleKeys = new Set();
    const emptyDatePaidByKey = {};

    aitTaxpayers.forEach(p => {
        if (!p || isAitRecordUnassigned(p) || getAitPersonStatus(p) !== 'PAID') return;
        const canonC = resolveAitTaxpayerCircleForLedger(p, resolveCache);
        if (!canonC) return;
        const amt = Math.round(Number(p.amount) || 0);
        if (amt <= 0) return;
        const lKey = makeLedgerKey(canonC, yr, 'all', 'ait');
        paidCircleKeys.add(lKey);
        const storedDt = normalizeAitStoredPaymentDate(p.paymentDate);
        if (storedDt === 'PREVIOUS') return;
        const dt = normalizeAitGovDateToIso(storedDt);
        if (!dt) {
            emptyDatePaidByKey[lKey] = (emptyDatePaidByKey[lKey] || 0) + amt;
            return;
        }
        if (!rebuiltByKey[lKey]) rebuiltByKey[lKey] = {};
        rebuiltByKey[lKey][dt] = (rebuiltByKey[lKey][dt] || 0) + amt;
    });

    if (!dailyRecoveryLedger || typeof dailyRecoveryLedger !== 'object') dailyRecoveryLedger = {};
    let changed = false;

    paidCircleKeys.forEach(lKey => {
        const nextDates = rebuiltByKey[lKey] || {};
        const prevDates = dailyRecoveryLedger[lKey] && typeof dailyRecoveryLedger[lKey] === 'object'
            ? dailyRecoveryLedger[lKey]
            : {};

        if ((emptyDatePaidByKey[lKey] || 0) === 0) {
            // All PAID taxpayers in this circle have explicit dates or PREVIOUS -> ledger should strictly match nextDates (removes stale today/ghost dates)
            const prevKeys = Object.keys(prevDates);
            const nextKeys = Object.keys(nextDates);
            const differs = prevKeys.length !== nextKeys.length || nextKeys.some(dt => prevDates[dt] !== nextDates[dt]);
            if (differs) {
                if (nextKeys.length > 0) {
                    dailyRecoveryLedger[lKey] = { ...nextDates };
                } else {
                    delete dailyRecoveryLedger[lKey];
                }
                changed = true;
            }
        } else {
            const merged = { ...prevDates };
            Object.keys(nextDates).forEach(dt => {
                if (merged[dt] !== nextDates[dt]) {
                    merged[dt] = nextDates[dt];
                    changed = true;
                }
            });
            if (Object.keys(merged).length > 0) {
                dailyRecoveryLedger[lKey] = merged;
            }
        }
    });

    if (changed && activeUid) {
        saveUserCache(activeUid, 'daily_ledger', dailyRecoveryLedger, 'ait');
    }
    return changed;
}

async function cleanDuplicateUnassignedAitRecords(options = {}) {
    const { saveToCloud = true, showAlert = false } = options;
    if (!Array.isArray(aitTaxpayers) || aitTaxpayers.length === 0) {
        if (showAlert) alert("صفائی کے لیے کوئی AIT ریکارڈ موجود نہیں ہے۔");
        return { changed: false, removedCount: 0, psidDupesRemoved: 0, exactDupesRemoved: 0, mergedCount: 0, reassignedCount: 0 };
    }
    if (isAitAutoCleanRunning) {
        return { changed: false, removedCount: 0, psidDupesRemoved: 0, exactDupesRemoved: 0, mergedCount: 0, reassignedCount: 0 };
    }

    isAitAutoCleanRunning = true;
    try {
        let normalizedFieldCount = 0;
        let psidDupesRemoved = 0;
        let exactDupesRemoved = 0;
        let unassignedDupesRemoved = 0;
        let mergedCount = 0;
        let reassignedCount = 0;

        // 0. Normalize snapshot, PSIDs, CNICs (strict digits-only), paymentDates & clear bogus legacy remarks
        if (aitGovSyncSnapshot && typeof aitGovSyncSnapshot === 'object') {
            aitGovSyncSnapshot = normalizeAitGovSyncSnapshot(aitGovSyncSnapshot);
        }

        aitTaxpayers.forEach(p => {
            if (!p) return;
            const rawP = String(p.psid ?? '');
            const normP = isRealPsidValue(rawP) ? normalizePsidKey(rawP) : '';
            if (rawP !== normP) {
                p.psid = normP;
                normalizedFieldCount++;
            }
            const rawC = String(p.cnic ?? '');
            const cleanC = cleanAitDigitIdText(rawC);
            if (rawC !== cleanC) {
                p.cnic = cleanC;
                normalizedFieldCount++;
            }
            if (/ڈبل چالان/.test(String(p.remarks || ''))) {
                p.remarks = '';
                normalizedFieldCount++;
            }
            if (p.isExtraChallanForCnic) {
                delete p.isExtraChallanForCnic;
                normalizedFieldCount++;
            }
            if (p.paymentDate) {
                const normDt = normalizeAitStoredPaymentDate(p.paymentDate);
                if (normDt !== p.paymentDate) {
                    p.paymentDate = normDt;
                    normalizedFieldCount++;
                }
            }
        });

        // Canonicalize unlocked real records first so Urdu vs English Mouza spellings share the same canonical key
        const unlockedForCanonical = aitTaxpayers.filter(p => p && !isAitRecordUnassigned(p) && (!p.matchLocked || !p.matchedMouzaKey));
        if (unlockedForCanonical.length > 0 && (masterMouzas.length > 0 || patwarMappings.length > 0)) {
            resolveAitTaxpayerLinks(unlockedForCanonical);
        }

        // Build set of (CNIC + Amount) pairs where the Gov portal genuinely has 2+ distinct PSIDs simultaneously
        const govDistinctPsidsByCnicAmt = new Map();
        const govAllPsidsSet = new Set();
        if (aitGovSyncSnapshot && Array.isArray(aitGovSyncSnapshot.paidChallans)) {
            aitGovSyncSnapshot.paidChallans.forEach(g => {
                const gp = isRealPsidValue(g.psid) ? normalizePsidKey(g.psid) : '';
                if (!gp) return;
                govAllPsidsSet.add(gp);
                const gCnic = normalizeCnicKey(g.cnicKey || g.cnic);
                const gAmt = Math.round(Number(g.amount) || 0);
                if (gCnic && gAmt > 0) {
                    const key = `${gCnic}___${gAmt}`;
                    if (!govDistinctPsidsByCnicAmt.has(key)) govDistinctPsidsByCnicAmt.set(key, new Set());
                    govDistinctPsidsByCnicAmt.get(key).add(gp);
                }
            });
        }

        const scoreAitRecord = (r) => {
            let s = 0;
            if (!isAitRecordUnassigned(r)) s += 1000;
            if (r.matchLocked && r.matchedMouzaKey) s += 200;
            const rPsid = isRealPsidValue(r.psid) ? normalizePsidKey(r.psid) : '';
            if (rPsid) {
                s += 80;
                if (govAllPsidsSet.has(rPsid)) s += 150;
                else if (/^4075\d+/.test(rPsid)) s += 50;
            }
            if (getAitPersonStatus(r) === 'PAID') s += 40;
            if (String(r.area || '').trim()) s += 15;
            if (String(r.caste || '').trim()) s += 10;
            if (String(r.type || '').trim()) s += 5;
            if (String(r.name || '').trim() && String(r.fatherName || '').trim()) s += 5;
            if ((Number(r.amount) || 0) > 0) s += 10;
            if (normalizeAitStoredPaymentDate(r.paymentDate)) s += 5;
            return s;
        };

        const sortDateKey = (v) => {
            const st = normalizeAitStoredPaymentDate(v);
            if (st === 'PREVIOUS') return '0000-00-00';
            return st || '9999-99-99';
        };

        const compareAitKeepOrder = (a, b) => {
            const diff = scoreAitRecord(b) - scoreAitRecord(a);
            if (diff !== 0) return diff;
            return sortDateKey(a.paymentDate).localeCompare(sortDateKey(b.paymentDate));
        };

        const pickEarliestDate = (dates) => {
            const valid = dates.map(d => normalizeAitStoredPaymentDate(d)).filter(Boolean);
            if (valid.includes('PREVIOUS')) return 'PREVIOUS';
            valid.sort();
            return valid.length > 0 ? valid[0] : '';
        };

        const mergeSourceIntoTarget = (target, src) => {
            const srcPsid = isRealPsidValue(src.psid) ? normalizePsidKey(src.psid) : '';
            const targetPsid = isRealPsidValue(target.psid) ? normalizePsidKey(target.psid) : '';
            if (srcPsid && (!targetPsid || (!govAllPsidsSet.has(targetPsid) && govAllPsidsSet.has(srcPsid)))) {
                target.psid = srcPsid;
            }
            const srcAmt = Number(src.amount) || 0;
            const targetAmt = Number(target.amount) || 0;
            const srcPaid = getAitPersonStatus(src) === 'PAID';
            const targetPaid = getAitPersonStatus(target) === 'PAID';
            if (srcAmt > 0 && (targetAmt <= 0 || (srcPaid && !targetPaid))) {
                target.amount = srcAmt;
            }
            if (srcPaid) {
                target.paymentStatus = 'PAID';
            }
            if (getAitPersonStatus(target) === 'PAID') {
                const earliest = pickEarliestDate([target.paymentDate, src.paymentDate]);
                if (earliest) target.paymentDate = earliest;
            }
            if (src.taxYear && (!target.taxYear || srcPaid)) target.taxYear = src.taxYear;
            if (src.name && !target.name) target.name = src.name;
            if (src.fatherName && !target.fatherName) target.fatherName = src.fatherName;
            const cleanSrcCnic = cleanAitDigitIdText(src.cnic);
            const cleanTgtCnic = cleanAitDigitIdText(target.cnic);
            if (cleanSrcCnic && (!cleanTgtCnic || (/[*xX]/.test(cleanTgtCnic) && !/[*xX]/.test(cleanSrcCnic)))) {
                target.cnic = cleanSrcCnic;
            }
            if (src.area && !target.area) target.area = src.area;
            if (src.caste && !target.caste) target.caste = src.caste;
            if (src.tehsil && !target.tehsil) target.tehsil = src.tehsil;
            if (src.type && !target.type) target.type = src.type;
            if (src.srNo && !target.srNo) target.srNo = src.srNo;
            if (isAitUnassignedText(target.circle) && !isAitUnassignedText(src.circle)) {
                target.circle = src.circle;
            }
            if (isAitUnassignedText(target.mouza) && !isAitUnassignedText(src.mouza)) {
                target.mouza = src.mouza;
            }
            if (!target.matchedMouzaKey && src.matchedMouzaKey) {
                target.matchedCircle = src.matchedCircle || '';
                target.matchedMouzaKey = src.matchedMouzaKey || '';
                target.matchedMouzaStrippedKey = src.matchedMouzaStrippedKey || '';
                target.matchedMouzaKeys = Array.isArray(src.matchedMouzaKeys) ? [...src.matchedMouzaKeys] : [];
                target.matchLocked = Boolean(src.matchLocked && src.matchedMouzaKey);
            }
        };

        // PASS 1: Collapse ALL duplicate records sharing the exact same normalized PSID (real + unassigned)
        const psidGroups = new Map();
        const noPsidList = [];
        aitTaxpayers.forEach(p => {
            if (!p) return;
            const pk = isRealPsidValue(p.psid) ? normalizePsidKey(p.psid) : '';
            if (pk) {
                if (!psidGroups.has(pk)) psidGroups.set(pk, []);
                psidGroups.get(pk).push(p);
            } else {
                noPsidList.push(p);
            }
        });

        const afterPsidDedup = [];
        psidGroups.forEach(group => {
            if (group.length === 1) {
                afterPsidDedup.push(group[0]);
                return;
            }
            const sorted = [...group].sort(compareAitKeepOrder);
            const keeper = sorted[0];
            for (let i = 1; i < sorted.length; i++) {
                mergeSourceIntoTarget(keeper, sorted[i]);
                psidDupesRemoved++;
                mergedCount++;
            }
            afterPsidDedup.push(keeper);
        });
        afterPsidDedup.push(...noPsidList);

        // PASS 2: Collapse exact duplicate (CNIC + Amount) records created by repeated syncs/uploads
        // Including any empty-PSID duplicate row where exact cleanDigits(cnic) + Amount already has a valid PSID row!
        const getCanonicalLocPair = (r) => {
            if (isAitRecordUnassigned(r)) return { c: '', m: '' };
            const rawC = r.matchedCircle || r.circle || '';
            const canonC = findMatchingMasterCircleForName(rawC) || normalizeAitCircleCanonicalName(rawC) || rawC;
            const cKey = normalizeEngKey(canonC);
            const mKey = r.matchedMouzaStrippedKey || r.matchedMouzaKey || stripMouzaPrefix(r.mouza) || normalizeUrduMatchKey(r.mouza);
            return { c: cKey, m: mKey };
        };

        const areSameOrCompatibleLocationForDup = (r1, r2) => {
            const l1 = getCanonicalLocPair(r1);
            const l2 = getCanonicalLocPair(r2);
            if (!l1.c || !l2.c) return false;
            if (l1.c !== l2.c) return false;
            if (l1.m && l2.m && l1.m === l2.m) return true;
            const sim = scoreUrduMouzaSimilarity(r1.mouza || l1.m, r2.mouza || l2.m);
            if (Number.isFinite(sim) && sim <= 1.25) return true;
            return false;
        };

        const shouldKeepDistinctDuplicateChallan = (k, cand) => {
            const kPsid = isRealPsidValue(k.psid) ? normalizePsidKey(k.psid) : '';
            const cPsid = isRealPsidValue(cand.psid) ? normalizePsidKey(cand.psid) : '';
            if (!kPsid || !cPsid || kPsid === cPsid) return false;
            const cnicKey = normalizeCnicKey(k.cnic) || normalizeCnicKey(cand.cnic);
            const amt = Math.round(Number(k.amount) || Number(cand.amount) || 0);
            if (!cnicKey || amt <= 0) return false;
            const govSet = govDistinctPsidsByCnicAmt.get(`${cnicKey}___${amt}`);
            return Boolean(govSet && govSet.size >= 2 && govSet.has(kPsid) && govSet.has(cPsid));
        };

        const realBucketsByPerson = new Map();
        const afterRealExactDedup = [];
        const unassignedAfterPsid = [];

        afterPsidDedup.forEach(r => {
            if (!r) return;
            if (isAitRecordUnassigned(r)) {
                unassignedAfterPsid.push(r);
                return;
            }
            const idKey = normalizeCnicKey(r.cnic) || normalizePersonNamePairKey(r.name, r.fatherName);
            if (!idKey) {
                afterRealExactDedup.push(r);
                return;
            }
            if (!realBucketsByPerson.has(idKey)) realBucketsByPerson.set(idKey, []);
            realBucketsByPerson.get(idKey).push(r);
        });

        realBucketsByPerson.forEach(group => {
            if (group.length === 1) {
                afterRealExactDedup.push(group[0]);
                return;
            }
            const byAmt = new Map();
            const zeroUnpaid = [];
            group.forEach(r => {
                const amt = Math.round(Number(r.amount) || 0);
                const rPsid = isRealPsidValue(r.psid) ? normalizePsidKey(r.psid) : '';
                if (amt === 0 && !rPsid && getAitPersonStatus(r) !== 'PAID') {
                    zeroUnpaid.push(r);
                    return;
                }
                if (!byAmt.has(amt)) byAmt.set(amt, []);
                byAmt.get(amt).push(r);
            });

            const survivorsForPerson = [];
            byAmt.forEach(amtGroup => {
                if (amtGroup.length === 1) {
                    survivorsForPerson.push(amtGroup[0]);
                    return;
                }
                const sorted = [...amtGroup].sort(compareAitKeepOrder);
                const kept = [];
                sorted.forEach(cand => {
                    const candPsid = isRealPsidValue(cand.psid) ? normalizePsidKey(cand.psid) : '';
                    const dupTarget = kept.find(k => {
                        const kPsid = isRealPsidValue(k.psid) ? normalizePsidKey(k.psid) : '';
                        // Any empty-PSID duplicate of exact same (CNIC + Amount) merges immediately into the PSID/master row
                        if (normalizeCnicKey(k.cnic) && normalizeCnicKey(k.cnic) === normalizeCnicKey(cand.cnic) && (!kPsid || !candPsid)) {
                            return true;
                        }
                        const sameLoc = areSameOrCompatibleLocationForDup(k, cand);
                        const sameNamePair = (
                            normalizePersonNamePairKey(k.name, k.fatherName) &&
                            normalizePersonNamePairKey(k.name, k.fatherName) === normalizePersonNamePairKey(cand.name, cand.fatherName)
                        );
                        if (!sameLoc && !sameNamePair) return false;
                        return !shouldKeepDistinctDuplicateChallan(k, cand);
                    });
                    if (dupTarget) {
                        mergeSourceIntoTarget(dupTarget, cand);
                        exactDupesRemoved++;
                        mergedCount++;
                    } else {
                        kept.push(cand);
                    }
                });
                survivorsForPerson.push(...kept);
            });

            if (zeroUnpaid.length > 0) {
                zeroUnpaid.forEach(z => {
                    const target = survivorsForPerson.find(s => areSameOrCompatibleLocationForDup(s, z)) || survivorsForPerson[0];
                    if (target) {
                        mergeSourceIntoTarget(target, z);
                        exactDupesRemoved++;
                        mergedCount++;
                    } else {
                        survivorsForPerson.push(z);
                    }
                });
            }

            afterRealExactDedup.push(...survivorsForPerson);
        });

        // PASS 3: Clean/merge unassigned records into real Mouza/Circle records
        const realRecords = afterRealExactDedup;
        const realByPsid = new Map();
        const realByCnic = new Map();
        const realByNamePair = new Map();

        const indexRealRecord = (r) => {
            const rPsid = isRealPsidValue(r.psid) ? normalizePsidKey(r.psid) : '';
            if (rPsid) {
                if (!realByPsid.has(rPsid)) realByPsid.set(rPsid, []);
                realByPsid.get(rPsid).push(r);
            }
            const rCnic = normalizeCnicKey(r.cnic);
            if (rCnic) {
                if (!realByCnic.has(rCnic)) realByCnic.set(rCnic, []);
                realByCnic.get(rCnic).push(r);
            }
            const rNamePair = normalizePersonNamePairKey(r.name, r.fatherName);
            if (rNamePair) {
                if (!realByNamePair.has(rNamePair)) realByNamePair.set(rNamePair, []);
                realByNamePair.get(rNamePair).push(r);
            }
        };
        realRecords.forEach(indexRealRecord);

        const keptUnassigned = [];
        const unassignedByKey = new Map();

        unassignedAfterPsid.forEach(u => {
            const uPsid = isRealPsidValue(u.psid) ? normalizePsidKey(u.psid) : '';
            const uCnic = normalizeCnicKey(u.cnic);
            const uNamePair = normalizePersonNamePairKey(u.name, u.fatherName);

            if (uPsid && realByPsid.has(uPsid)) {
                const target = realByPsid.get(uPsid)[0];
                mergeSourceIntoTarget(target, u);
                mergedCount++;
                unassignedDupesRemoved++;
                return;
            }

            let realPool = (uCnic && realByCnic.get(uCnic)) || null;
            if (!realPool && uNamePair && realByNamePair.has(uNamePair)) {
                const npPool = realByNamePair.get(uNamePair).filter(cand => {
                    const candCnic = normalizeCnicKey(cand.cnic);
                    return !uCnic || !candCnic || candCnic === uCnic;
                });
                if (npPool.length > 0) realPool = npPool;
            }

            if (realPool && realPool.length > 0) {
                const uAmt = Math.round(Number(u.amount) || 0);
                if (!uPsid) {
                    const prefTarget = realPool.find(r => getAitPersonStatus(r) !== 'PAID' && (uAmt <= 0 || Math.round(Number(r.amount) || 0) === uAmt))
                        || realPool.find(r => getAitPersonStatus(r) !== 'PAID')
                        || realPool.find(r => uAmt > 0 && Math.round(Number(r.amount) || 0) === uAmt)
                        || realPool[0];
                    mergeSourceIntoTarget(prefTarget, u);
                    mergedCount++;
                    unassignedDupesRemoved++;
                    return;
                }

                const compatSlot = realPool.find(r => getAitPersonStatus(r) !== 'PAID' && (uAmt <= 0 || Math.round(Number(r.amount) || 0) === uAmt))
                    || realPool.find(r => getAitPersonStatus(r) !== 'PAID')
                    || realPool.find(r => {
                        const rPsid = isRealPsidValue(r.psid) ? normalizePsidKey(r.psid) : '';
                        return !rPsid || rPsid === uPsid || (uAmt > 0 && Math.round(Number(r.amount) || 0) === uAmt);
                    });

                if (compatSlot) {
                    mergeSourceIntoTarget(compatSlot, u);
                    if (!realByPsid.has(uPsid)) realByPsid.set(uPsid, []);
                    if (!realByPsid.get(uPsid).includes(compatSlot)) realByPsid.get(uPsid).push(compatSlot);
                    mergedCount++;
                    unassignedDupesRemoved++;
                    return;
                }

                const tpl = realPool[0];
                u.mouza = tpl.mouza;
                u.circle = tpl.circle;
                u.tehsil = u.tehsil || tpl.tehsil || '';
                u.matchedCircle = tpl.matchedCircle || '';
                u.matchedMouzaKey = tpl.matchedMouzaKey || '';
                u.matchedMouzaStrippedKey = tpl.matchedMouzaStrippedKey || '';
                u.matchedMouzaKeys = Array.isArray(tpl.matchedMouzaKeys) ? [...tpl.matchedMouzaKeys] : [];
                u.matchLocked = Boolean(tpl.matchLocked && tpl.matchedMouzaKey);
                realRecords.push(u);
                indexRealRecord(u);
                reassignedCount++;
                return;
            }

            const dedupKey = uCnic || uNamePair;
            if (dedupKey) {
                const prevList = unassignedByKey.get(dedupKey) || [];
                const dupTarget = prevList.find(prev => !shouldKeepDistinctDuplicateChallan(prev, u));
                if (dupTarget) {
                    mergeSourceIntoTarget(dupTarget, u);
                    mergedCount++;
                    unassignedDupesRemoved++;
                    return;
                }
                prevList.push(u);
                unassignedByKey.set(dedupKey, prevList);
            }
            keptUnassigned.push(u);
        });

        const nextRecords = [...realRecords, ...keptUnassigned];

        // Mark genuinely distinct extra challans ONLY if 2+ unique real PSIDs share the same normalized CNIC
        const psidsPerCnic = new Map();
        nextRecords.forEach(r => {
            const ck = normalizeCnicKey(r?.cnic);
            const pk = isRealPsidValue(r?.psid) ? normalizePsidKey(r.psid) : '';
            if (ck && pk) {
                if (!psidsPerCnic.has(ck)) psidsPerCnic.set(ck, new Set());
                psidsPerCnic.get(ck).add(pk);
            }
        });
        const seenFirstForMulti = new Set();
        nextRecords.forEach(r => {
            const ck = normalizeCnicKey(r?.cnic);
            if (!ck) return;
            const set = psidsPerCnic.get(ck);
            if (set && set.size >= 2) {
                if (!seenFirstForMulti.has(ck)) {
                    seenFirstForMulti.add(ck);
                } else {
                    r.isExtraChallanForCnic = true;
                }
            }
        });

        const removedCount = psidDupesRemoved + exactDupesRemoved + unassignedDupesRemoved;
        const changed = (
            nextRecords.length !== aitTaxpayers.length ||
            removedCount > 0 ||
            mergedCount > 0 ||
            reassignedCount > 0 ||
            normalizedFieldCount > 0
        );

        if (changed) {
            aitTaxpayers = nextRecords;
            const ledgerReconciled = reconcileAitDailyLedgerFromTaxpayers();
            if (activeUid) {
                saveUserCache(activeUid, 'taxpayers', aitTaxpayers, 'ait');
                if (aitGovSyncSnapshot) saveUserCache(activeUid, 'ait_gov_snapshot', aitGovSyncSnapshot, 'ait');
                if (ledgerReconciled) saveUserCache(activeUid, 'daily_ledger', dailyRecoveryLedger, 'ait');
            }
            updateAitTaxpayersBadges();
            if (saveToCloud) {
                await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true, keepCloudSavingStatus: Boolean(currentUser) });
                await syncAitMouzaTotalsToMaster([], { skipReportRefresh: true, keepCloudSavingStatus: Boolean(currentUser) });
                if ((removedCount > 0 || ledgerReconciled || normalizedFieldCount > 0) && currentUser) {
                    await syncUserBackupToCloud('ait');
                }
                if (currentUser) setCloudStatus("Cloud Synced 🟢");
                renderAitModalIfOpen();
                if (isAitMode()) {
                    refreshActiveReportOrStatementIfVisible();
                }
                if (typeof renderAitReconciliationAndDuplicatePanels === 'function') {
                    renderAitReconciliationAndDuplicatePanels();
                }
                if (typeof renderWbGovVerificationBanner === 'function') {
                    renderWbGovVerificationBanner();
                }
            }
        }

        if (showAlert) {
            const totalNetDemand = aitTaxpayers.reduce((s, r) => s + (Number(r?.amount) || 0), 0);
            const totalPaidRec = aitTaxpayers.reduce((s, r) => s + (getAitPersonStatus(r) === 'PAID' ? (Number(r?.amount) || 0) : 0), 0);
            if (removedCount > 0 || reassignedCount > 0 || mergedCount > 0 || normalizedFieldCount > 0) {
                alert(`✅ صفائی مکمل!\nڈبل PSID ریکارڈز حذف: ${psidDupesRemoved.toLocaleString()}\nڈبل (CNIC + رقم + موضع) ریکارڈز حذف: ${exactDupesRemoved.toLocaleString()}\nڈبل غیر متعین ریکارڈز حذف: ${unassignedDupesRemoved.toLocaleString()}\nاصل موضع/سرکل میں منتقل چالان: ${reassignedCount.toLocaleString()}\nموجودہ کل AIT افراد: ${aitTaxpayers.length.toLocaleString()}\nصاف Net Demand: Rs. ${Math.round(totalNetDemand).toLocaleString()} | صاف Total Recovery: Rs. ${Math.round(totalPaidRec).toLocaleString()}`);
            } else {
                alert(`✅ کوئی ڈبل انٹری نہیں ملی! تمام ${aitTaxpayers.length.toLocaleString()} ریکارڈز صاف ہیں۔\nNet Demand: Rs. ${Math.round(totalNetDemand).toLocaleString()} | Total Recovery: Rs. ${Math.round(totalPaidRec).toLocaleString()}`);
            }
        }

        return { changed, removedCount, psidDupesRemoved, exactDupesRemoved, unassignedDupesRemoved, mergedCount, reassignedCount, normalizedFieldCount };
    } finally {
        isAitAutoCleanRunning = false;
    }
}

function scoreAitHeaderRow(rowArr) {
    if (!Array.isArray(rowArr)) return 0;
    const aitTokens = new Set([
        'name', 'نام', 'father name', 'fathername', 'fathers name', "father's name", 'ولدیت',
        'cnic', 'cnic no', 'cnic number', 'id card', 'شناختی کارڈ', 'شناختی کارڈ نمبر',
        'amount', 'رقم', 'total ait', 'ait', 'tax',
        'status', 'payment status', 'bill status', 'اسٹیٹس', 'paid amount', 'unpaid amount',
        'موضع', 'mouza', 'mouza name', 'village', 'village name',
        'قانون گوئی', 'قانونگوئی', 'kanongoi', 'qanungoi', 'circle', 'revenue circle', 'revenuecircle',
        'رقبہ', 'رقبہ (k m f)', 'area', 'قوم', 'caste', 'remarks', 'ریمارکس', 'type', 'قسم'
    ]);
    let score = 0;
    rowArr.forEach(cellVal => {
        const tok = cleanHeaderToken(cellVal).replace(/[()]/g, '').replace(/\s+/g, ' ').trim();
        if (!tok) return;
        if (aitTokens.has(tok) || tok.startsWith('رقبہ') || tok.startsWith('sr')) {
            score++;
        }
    });
    return score;
}

async function parseAitTaxpayerSpreadsheetFile(file, minHeaderScore = 3) {
    const buf = await file.arrayBuffer();
    const bytes = new Uint8Array(buf);
    const extractedRecords = [];
    let lastError = null;

    const extractFromAoa = (aoa) => {
        if (!Array.isArray(aoa) || aoa.length === 0) return [];
        let bestRowIdx = -1;
        let bestScore = 0;
        let detectedTehsil = '';

        const scanLimit = Math.min(aoa.length, 30);
        for (let r = 0; r < scanLimit; r++) {
            const row = aoa[r] || [];
            row.forEach(cellVal => {
                const txt = String(cellVal ?? '').trim();
                const tehMatch = txt.match(/tehsil\s*[:\-]\s*(.+)/i) || txt.match(/تحصیل\s*[:\-]\s*(.+)/);
                if (tehMatch && tehMatch[1]) {
                    detectedTehsil = tehMatch[1].trim();
                }
            });
            const sc = scoreAitHeaderRow(row);
            if (sc > bestScore) {
                bestScore = sc;
                bestRowIdx = r;
            }
        }

        if (bestRowIdx === -1 || bestScore < minHeaderScore) return [];

        const headers = (aoa[bestRowIdx] || []).map((h, idx) => {
            const cleaned = String(h ?? '').replace(/[\u200B-\u200D\uFEFF]/g, '').replace(/\u00A0/g, ' ').trim();
            return cleaned || `__COL_${idx}`;
        });

        const out = [];
        for (let r = bestRowIdx + 1; r < aoa.length; r++) {
            const row = aoa[r];
            if (!Array.isArray(row)) continue;
            const obj = {};
            let nonEmpty = false;
            for (let c = 0; c < headers.length; c++) {
                const v = row[c] !== undefined && row[c] !== null ? String(row[c]).replace(/\u00A0/g, ' ').trim() : '';
                if (v !== '') nonEmpty = true;
                obj[headers[c]] = v;
            }
            if (!nonEmpty) continue;
            out.push({ obj, detectedTehsil });
        }
        return out;
    };

    try {
        const isOle2Binary = bytes.length >= 4 && bytes[0] === 0xD0 && bytes[1] === 0xCF && bytes[2] === 0x11 && bytes[3] === 0xE0;
        const isZipBinary = bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4B && bytes[2] === 0x03 && bytes[3] === 0x04;
        const isCsvText = !isOle2Binary && !isZipBinary && (/\.csv$/i.test(String(file?.name || '')) || String(file?.type || '').toLowerCase().includes('csv'));
        const wb = isCsvText
            ? XLSX.read(decodeBufferSmart(bytes), { type: 'string' })
            : XLSX.read(bytes, { type: 'array' });
        if (wb && Array.isArray(wb.SheetNames)) {
            wb.SheetNames.forEach(sName => {
                const sheet = fixSheetRef(wb.Sheets[sName]);
                if (!sheet || !sheet['!ref']) return;
                const range = XLSX.utils.decode_range(sheet['!ref']);
                const aoa = [];
                for (let r = range.s.r; r <= range.e.r; r++) {
                    const rowArr = [];
                    let hasVal = false;
                    for (let c = range.s.c; c <= range.e.c; c++) {
                        const addr = XLSX.utils.encode_cell({ r, c });
                        const val = getExactSheetCellDisplayText(sheet[addr]);
                        if (val !== '') hasVal = true;
                        rowArr.push(val);
                    }
                    if (hasVal) aoa.push(rowArr);
                }
                const sheetRows = extractFromAoa(aoa);
                extractedRecords.push(...sheetRows);
            });
        }
    } catch (err) {
        lastError = err;
    }

    if (extractedRecords.length === 0) {
        try {
            const generic = await parseUploadedSpreadsheetFile(file);
            if (generic && Array.isArray(generic.rows) && generic.rows.length > 0) {
                generic.rows.forEach(obj => extractedRecords.push({ obj, detectedTehsil: '' }));
            } else if (generic && generic.error) {
                lastError = lastError || generic.error;
            }
        } catch (err2) {
            lastError = lastError || err2;
        }
    }

    return { records: extractedRecords, error: lastError };
}

function getAitField(row, exactCandidates, fuzzyMatchers = []) {
    const direct = getExcelField(row, exactCandidates);
    if (direct !== undefined && direct !== null && String(direct).trim() !== '') {
        return String(direct).trim();
    }
    if (fuzzyMatchers.length > 0) {
        const keys = Object.keys(row || {});
        for (let i = 0; i < keys.length; i++) {
            const kNorm = cleanHeaderToken(keys[i]);
            if (fuzzyMatchers.some(fn => fn(kNorm))) {
                const val = row[keys[i]];
                if (val !== undefined && val !== null && String(val).trim() !== '') {
                    return String(val).trim();
                }
            }
        }
    }
    return '';
}

async function handleUploadAitTaxpayers() {
    const input = document.getElementById('aitTaxpayerExcelInput');
    const files = input ? input.files : null;
    if (!files || files.length === 0) {
        return alert("براہ کرم AIT افراد کی ایکسل فائل منتخب کریں!");
    }

    // Clean any pre-existing duplicates before matching so uploads never double-count
    await cleanDuplicateUnassignedAitRecords({ saveToCloud: false, showAlert: false });

    const syncTodayYMD = getLocalYMD(new Date());
    const psidIndex = new Map();
    const cnicMouzaIndex = new Map();
    const compositeIndex = new Map();
    const cnicAllIndex = new Map();
    const namePairRealIndex = new Map();

    const rebuildUploadIndexes = () => {
        psidIndex.clear();
        cnicMouzaIndex.clear();
        compositeIndex.clear();
        cnicAllIndex.clear();
        namePairRealIndex.clear();
        // Index real records first so they always take precedence over any unassigned rows
        const orderedIndices = aitTaxpayers.map((_, i) => i).sort((a, b) => {
            const ua = isAitRecordUnassigned(aitTaxpayers[a]) ? 1 : 0;
            const ub = isAitRecordUnassigned(aitTaxpayers[b]) ? 1 : 0;
            return ua - ub;
        });
        orderedIndices.forEach(idx => {
            const p = aitTaxpayers[idx];
            if (!p) return;
            const psidKey = isRealPsidValue(p.psid) ? normalizePsidKey(p.psid) : '';
            if (psidKey && !psidIndex.has(psidKey)) {
                psidIndex.set(psidKey, idx);
            }
            const cnicKey = normalizeCnicKey(p.cnic);
            if (cnicKey) {
                const cmKey = `${normalizeEngKey(p.circle)}___${normalizeEngKey(p.mouza)}___${cnicKey}`;
                if (!cnicMouzaIndex.has(cmKey)) cnicMouzaIndex.set(cmKey, []);
                cnicMouzaIndex.get(cmKey).push(idx);
                if (!cnicAllIndex.has(cnicKey)) cnicAllIndex.set(cnicKey, []);
                cnicAllIndex.get(cnicKey).push(idx);
            }
            const compKey = `${normalizeEngKey(p.circle)}___${normalizeEngKey(p.mouza)}___${normalizeEngKey(p.name)}___${cnicKey}`;
            if (!compositeIndex.has(compKey)) compositeIndex.set(compKey, []);
            compositeIndex.get(compKey).push(idx);
            if (!isAitRecordUnassigned(p)) {
                const np = normalizePersonNamePairKey(p.name, p.fatherName);
                if (np) {
                    if (!namePairRealIndex.has(np)) namePairRealIndex.set(np, []);
                    namePairRealIndex.get(np).push(idx);
                }
            }
        });
    };
    rebuildUploadIndexes();

    let addedCount = 0;
    let updatedCount = 0;
    let totalRead = 0;
    const touchedPersons = [];
    const boundIndicesThisUpload = new Set();
    const parseErrors = [];

    for (let f = 0; f < files.length; f++) {
        const file = files[f];
        const { records, error } = await parseAitTaxpayerSpreadsheetFile(file);
        if (error && records.length === 0) {
            parseErrors.push(`${file.name}: ${error.message || error}`);
            continue;
        }

        let prevMouza = '';
        let prevCircle = '';

        records.forEach(({ obj, detectedTehsil }) => {
            const name = getAitField(obj, ['Name', 'Taxpayer Name', 'Person Name', 'نام']);
            const fatherName = getAitField(obj, ['Father Name', 'FatherName', "Father's Name", 'Fathers Name', 'ولدیت']);
            const cnic = cleanAitDigitIdText(getAitField(obj, ['CNIC', 'CNIC No', 'CNIC Number', 'شناختی کارڈ', 'شناختی کارڈ نمبر', 'ID Card'], [k => k.includes('cnic') || k.includes('شناختی')]));
            const rawPsid = normalizePsidKey(getAitField(obj, ['PSID', 'psid', 'PSID No', 'Challan No', 'Challan', 'challanNo', 'چالان نمبر'], [k => k.includes('psid') || k.includes('challan')]));
            const psid = isRealPsidValue(rawPsid) ? rawPsid : '';
            const taxYear = getAitField(obj, ['Tax Year', 'Fiscal Year', 'Year', 'سال']);
            const type = getAitField(obj, ['Type', 'Tax Type', 'قسم']);
            const amount = parseExcelAmount(getAitField(obj, ['Amount', 'Total AIT', 'AIT Amount', 'AIT', 'Tax', 'Total', 'Challan Amount', 'رقم']) || 0);
            let mouza = getAitField(obj, ['موضع', 'Mouza', 'Mouza Name', 'Mauza', 'Village', 'Village Name']);
            let circle = getAitField(obj, ['قانون گوئی', 'قانونگوئی', 'Kanongoi', 'Qanungoi', 'Circle', 'Revenue Circle', 'RevenueCircle', 'RevenueCircle Name', 'سرکل']);
            const area = getAitField(obj, ['رقبہ (K-M-F)', '(K-M-F) رقبہ', 'رقبہ', 'Area (K-M-F)', 'Area'], [k => k.includes('رقبہ') || k.includes('k m f') || k.startsWith('area')]);
            const caste = getAitField(obj, ['قوم', 'Caste', 'Qoum', 'Qaum']);
            const remarks = getAitField(obj, ['Remarks', 'Remark', 'ریمارکس']);
            const srNo = getAitField(obj, ['Sr.#', 'Sr#', 'Sr.No', 'Sr No', 'Sr', 'نمبر شمار'], [k => k.startsWith('sr')]);
            const tehsil = getAitField(obj, ['Tehsil', 'تحصیل']) || detectedTehsil || '';
            const statusRaw = getAitField(obj, ['Status', 'Payment Status', 'Bill Status', 'اسٹیٹس', 'حالت']);
            const rowStatus = statusRaw ? classifyPaymentStatus(statusRaw) : '';
            const rowPayDateRaw = getAitField(obj, ['paymentDate', 'Payment Date', 'paidDate', 'Paid Date', 'date', 'Date', 'تاریخ']);
            const rowPaymentDate = normalizeAitStoredPaymentDate(rowPayDateRaw);

            if (/^-+do-+$/i.test(mouza) || mouza === '"' || mouza === '〃') mouza = prevMouza;
            if (/^-+do-+$/i.test(circle) || circle === '"' || circle === '〃') circle = prevCircle;

            // Skip header repeats or Grand Total rows with no person identity
            if (!name && !cnic && !psid) return;
            if (cleanHeaderToken(name) === 'name' || /^(grand total|total|میزان)$/i.test(name.trim())) return;

            if (mouza && !isAitUnassignedText(mouza)) prevMouza = mouza;
            if (circle && !isAitUnassignedText(circle)) prevCircle = circle;

            totalRead++;
            const incomingHasRealCircle = Boolean(circle && !isAitUnassignedText(circle));
            const incomingHasRealMouza = Boolean(mouza && !isAitUnassignedText(mouza));
            const incomingIsUnassigned = !incomingHasRealCircle || !incomingHasRealMouza;

            let recCircle = incomingHasRealCircle ? circle : 'غیر متعین سرکل';
            let recMouza = incomingHasRealMouza ? mouza : 'غیر متعین موضع';

            const cnicKey = normalizeCnicKey(cnic);
            const namePair = normalizePersonNamePairKey(name, fatherName);
            const cmKey = cnicKey ? `${normalizeEngKey(recCircle)}___${normalizeEngKey(recMouza)}___${cnicKey}` : '';
            const compKey = `${normalizeEngKey(recCircle)}___${normalizeEngKey(recMouza)}___${normalizeEngKey(name)}___${cnicKey}`;

            let existingIdx = -1;
            if (psid && psidIndex.has(psid)) {
                existingIdx = psidIndex.get(psid);
            } else {
                let candidatePool = [];
                if (!incomingIsUnassigned) {
                    candidatePool = (cmKey && cnicMouzaIndex.has(cmKey))
                        ? [...cnicMouzaIndex.get(cmKey)]
                        : [...(compositeIndex.get(compKey) || [])];
                    // Also check all records for this CNIC whose Mouza/Circle matches via Urdu/English similarity or is unassigned
                    if (cnicKey && cnicAllIndex.has(cnicKey)) {
                        cnicAllIndex.get(cnicKey).forEach(idx => {
                            if (candidatePool.includes(idx)) return;
                            const cand = aitTaxpayers[idx];
                            if (!cand) return;
                            if (isAitRecordUnassigned(cand)) {
                                candidatePool.push(idx);
                                return;
                            }
                            const mouzaSim = Math.min(
                                scoreUrduMouzaSimilarity(cand.mouza, recMouza),
                                scoreUrduMouzaSimilarity(cand.matchedMouzaKey || '', recMouza)
                            );
                            if (Number.isFinite(mouzaSim) && mouzaSim <= 1.2) {
                                candidatePool.push(idx);
                            }
                        });
                    }
                    if (candidatePool.length === 0 && namePair && namePairRealIndex.has(namePair)) {
                        namePairRealIndex.get(namePair).forEach(idx => {
                            const cand = aitTaxpayers[idx];
                            if (!cand) return;
                            if (!areCnicValuesCompatible(cnic, cnicKey, cand.cnic)) return;
                            const mouzaSim = scoreUrduMouzaSimilarity(cand.mouza, recMouza);
                            if (Number.isFinite(mouzaSim) && mouzaSim <= 1.2) {
                                candidatePool.push(idx);
                            }
                        });
                    }
                } else {
                    // Incoming row lacks Mouza or Circle -> match existing REAL Mouza/Circle record by CNIC or Name+Father!
                    if (cnicKey && cnicAllIndex.has(cnicKey)) {
                        candidatePool = [...cnicAllIndex.get(cnicKey)];
                    } else if (namePair && namePairRealIndex.has(namePair)) {
                        candidatePool = namePairRealIndex.get(namePair).filter(idx => {
                            const candCnic = normalizeCnicKey(aitTaxpayers[idx]?.cnic);
                            return !cnicKey || !candCnic || candCnic === cnicKey;
                        });
                    }
                }

                // Prefer UNPAID empty-PSID slot first, then any empty-PSID or same-PSID unbound slot
                const sortedCandidates = [...candidatePool].sort((a, b) => {
                    const pa = aitTaxpayers[a];
                    const pb = aitTaxpayers[b];
                    const sa = (getAitPersonStatus(pa) !== 'PAID' ? 10 : 0) + (!isRealPsidValue(pa?.psid) ? 5 : 0);
                    const sb = (getAitPersonStatus(pb) !== 'PAID' ? 10 : 0) + (!isRealPsidValue(pb?.psid) ? 5 : 0);
                    return sb - sa;
                });

                for (let c = 0; c < sortedCandidates.length; c++) {
                    const idx = sortedCandidates[c];
                    if (boundIndicesThisUpload.has(idx)) continue;
                    const curPsid = isRealPsidValue(aitTaxpayers[idx]?.psid) ? normalizePsidKey(aitTaxpayers[idx]?.psid) : '';
                    if (!curPsid || !psid || curPsid === psid) {
                        existingIdx = idx;
                        break;
                    }
                }
            }

            if (existingIdx >= 0) {
                const existing = aitTaxpayers[existingIdx];
                boundIndicesThisUpload.add(existingIdx);
                const wasPaid = getAitPersonStatus(existing) === 'PAID';
                const nextStatus = rowStatus || existing.paymentStatus || 'UNPAID';
                const existingDate = normalizeAitStoredPaymentDate(existing.paymentDate);
                let nextPaymentDate = existingDate;
                if (nextStatus === 'PAID') {
                    if (wasPaid) {
                        // Already PAID -> lock & preserve existing paymentDate (including 'PREVIOUS') untouched!
                        nextPaymentDate = existingDate || rowPaymentDate || 'PREVIOUS';
                    } else {
                        // Master Excel PAID rows without explicit date belong in Previous Recovery ('PREVIOUS'), NEVER Today's date
                        nextPaymentDate = rowPaymentDate || 'PREVIOUS';
                    }
                } else if (rowStatus === 'UNPAID') {
                    nextPaymentDate = '';
                }

                const finalCircle = incomingHasRealCircle
                    ? circle
                    : (!isAitUnassignedText(existing.circle) ? existing.circle : 'غیر متعین سرکل');
                const finalMouza = incomingHasRealMouza
                    ? mouza
                    : (!isAitUnassignedText(existing.mouza) ? existing.mouza : 'غیر متعین موضع');
                const locationChanged = (
                    normalizeEngKey(finalCircle) !== normalizeEngKey(existing.circle) ||
                    normalizeEngKey(finalMouza) !== normalizeEngKey(existing.mouza)
                );

                aitTaxpayers[existingIdx] = {
                    ...existing,
                    srNo: srNo || existing.srNo || '',
                    name: name || existing.name || '',
                    fatherName: fatherName || existing.fatherName || '',
                    cnic: cnic || existing.cnic || '',
                    psid: psid || (isRealPsidValue(existing.psid) ? normalizePsidKey(existing.psid) : '') || '',
                    taxYear: taxYear || existing.taxYear || '',
                    type: type || existing.type || '',
                    amount: amount || existing.amount || 0,
                    mouza: finalMouza,
                    circle: finalCircle,
                    tehsil: tehsil || existing.tehsil || '',
                    area: area || existing.area || '',
                    caste: caste || existing.caste || '',
                    remarks: remarks || existing.remarks || '',
                    paymentStatus: nextStatus,
                    paymentDate: nextPaymentDate,
                    matchLocked: locationChanged ? false : Boolean(existing.matchLocked && existing.matchedMouzaKey)
                };
                if (psid) psidIndex.set(psid, existingIdx);
                touchedPersons.push(aitTaxpayers[existingIdx]);
                updatedCount++;
            } else {
                // If incoming lacks Mouza/Circle but person already exists in a real Mouza/Circle (with another PSID), inherit that real Mouza/Circle!
                let templateReal = null;
                if (incomingIsUnassigned) {
                    const realCands = (cnicKey && cnicAllIndex.has(cnicKey))
                        ? cnicAllIndex.get(cnicKey).filter(idx => !isAitRecordUnassigned(aitTaxpayers[idx]))
                        : ((namePair && namePairRealIndex.has(namePair)) ? namePairRealIndex.get(namePair) : []);
                    if (realCands.length > 0) {
                        templateReal = aitTaxpayers[realCands[0]];
                        recCircle = templateReal.circle;
                        recMouza = templateReal.mouza;
                    }
                }

                const initStatus = rowStatus || 'UNPAID';
                const newRec = {
                    id: `aitp_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`,
                    srNo,
                    name,
                    fatherName,
                    cnic,
                    psid,
                    taxYear,
                    type,
                    amount,
                    mouza: recMouza,
                    circle: recCircle,
                    tehsil: tehsil || templateReal?.tehsil || '',
                    area,
                    caste,
                    remarks,
                    paymentStatus: initStatus,
                    paymentDate: initStatus === 'PAID' ? (rowPaymentDate || 'PREVIOUS') : '',
                    matchedCircle: templateReal?.matchedCircle || '',
                    matchedMouzaKey: templateReal?.matchedMouzaKey || '',
                    matchedMouzaStrippedKey: templateReal?.matchedMouzaStrippedKey || '',
                    matchedMouzaKeys: Array.isArray(templateReal?.matchedMouzaKeys) ? [...templateReal.matchedMouzaKeys] : [],
                    matchLocked: Boolean(templateReal?.matchLocked && templateReal?.matchedMouzaKey)
                };
                const newIdx = aitTaxpayers.length;
                aitTaxpayers.push(newRec);
                boundIndicesThisUpload.add(newIdx);
                touchedPersons.push(newRec);
                if (psid) psidIndex.set(psid, newIdx);
                if (cnicKey) {
                    const effCmKey = `${normalizeEngKey(recCircle)}___${normalizeEngKey(recMouza)}___${cnicKey}`;
                    if (!cnicMouzaIndex.has(effCmKey)) cnicMouzaIndex.set(effCmKey, []);
                    cnicMouzaIndex.get(effCmKey).push(newIdx);
                    if (!cnicAllIndex.has(cnicKey)) cnicAllIndex.set(cnicKey, []);
                    cnicAllIndex.get(cnicKey).push(newIdx);
                }
                const effCompKey = `${normalizeEngKey(recCircle)}___${normalizeEngKey(recMouza)}___${normalizeEngKey(name)}___${cnicKey}`;
                if (!compositeIndex.has(effCompKey)) compositeIndex.set(effCompKey, []);
                compositeIndex.get(effCompKey).push(newIdx);
                if (!isAitRecordUnassigned(newRec) && namePair) {
                    if (!namePairRealIndex.has(namePair)) namePairRealIndex.set(namePair, []);
                    namePairRealIndex.get(namePair).push(newIdx);
                }
                addedCount++;
            }
        });
    }

    if (totalRead === 0) {
        const extra = parseErrors.length > 0 ? `\nخرابی: ${parseErrors.join(' | ')}` : '';
        return alert(`منتخب ایکسل فائل سے درست کالمز (Name, Father Name, CNIC, موضع، قانون گوئی) نہیں ملے!${extra}`);
    }

    if (input) input.value = '';
    await cleanDuplicateUnassignedAitRecords({ saveToCloud: false, showAlert: false });
    resolveAitTaxpayerLinks(touchedPersons.filter(p => aitTaxpayers.includes(p)));
    reconcileAitDailyLedgerFromTaxpayers();
    await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
    await syncAitMouzaTotalsToMaster();
    if (currentUser) await syncUserBackupToCloud('ait');
    renderAitModalIfOpen();
    refreshAitReportAndPersonsModalIfActive();
    refreshActiveReportOrStatementIfVisible();

    const uniqueMouzas = new Set(aitTaxpayers.map(p => `${normalizeEngKey(p.circle)}___${normalizeEngKey(p.mouza)}`)).size;
    alert(`✅ AIT افراد کی ایکسل شیٹ کامیابی سے اپلوڈ ہو گئی!\nپڑھے گئے ریکارڈز: ${totalRead}\nنئے شامل: ${addedCount} | اپڈیٹ شدہ: ${updatedCount}\nکل افراد: ${aitTaxpayers.length} | کل موضع جات: ${uniqueMouzas}`);
}

async function handleClearAitTaxpayers() {
    if (aitTaxpayers.length === 0) {
        return alert("AIT افراد کی فہرست پہلے سے خالی ہے۔");
    }
    if (!confirm(`⚠️ کیا آپ واقعی تمام ${aitTaxpayers.length.toLocaleString()} AIT افراد کا ڈیٹا حذف کرنا چاہتے ہیں؟`)) {
        return;
    }
    aitTaxpayers = [];
    aitGovSyncSnapshot = null;
    aitLastGovChallans = [];
    aitMissingFromDbList = [];
    aitExtraChallansForExistingDbList = [];
    pendingMissingGovSourceItem = null;
    currentMissingAitChallansList = [];
    if (activeUid) {
        removeUserCache(activeUid, 'ait_gov_snapshot', 'ait');
        removeUserCache(activeUid, 'ait_gov_all_challans', 'ait');
    }
    aitListPage = 1;
    await saveAitTaxpayersToStorageAndCloud();
    await syncUserBackupToCloud('ait');
    populateAitListFilterDropdowns();
    renderAitModalIfOpen();
    renderAitReconciliationAndDuplicatePanels();
    if (document.getElementById('aitMissingFromGovModal')?.classList.contains('show')) {
        renderAitMissingFromGovTable();
    }
    alert("تمام AIT افراد کی فہرست صاف کر دی گئی۔");
}

function getFilteredAitTaxpayers(ignoreMouza = false, ignoreCircle = false) {
    const circleFilter = ignoreCircle ? 'all' : (document.getElementById('aitListCircleFilter')?.value || 'all');
    const mouzaFilter = ignoreMouza ? 'all' : (document.getElementById('aitListMouzaFilter')?.value || 'all');
    const search = (document.getElementById('aitListSearchInput')?.value || '').trim().toLowerCase();
    const searchDigits = search.replace(/[^\d]/g, '');
    const isCnicLikeSearch = /^[\d\-\s]+$/.test(search) && searchDigits.length >= 3;
    const dupPersonSet = aitListViewMode === 'dupes' ? getAitDuplicateCnicGroups().dupPersonSet : null;

    return aitTaxpayers.filter(p => {
        if (dupPersonSet && !dupPersonSet.has(p)) return false;
        if (circleFilter !== 'all' && normalizeEngKey(p.circle) !== normalizeEngKey(circleFilter)) return false;
        if (mouzaFilter !== 'all' && normalizeEngKey(p.mouza) !== normalizeEngKey(mouzaFilter)) return false;
        if (search) {
            const pCnicKey = normalizeCnicKey(p.cnic);
            const pPsidKey = normalizePsidKey(p.psid).toLowerCase();
            if (isCnicLikeSearch && (pCnicKey.includes(searchDigits) || pPsidKey.includes(searchDigits))) return true;
            const hay = [
                p.name, p.fatherName, p.cnic, pCnicKey, p.psid, p.type,
                p.mouza, p.circle, p.tehsil, p.area, p.caste, p.remarks
            ].join(' ').toLowerCase();
            if (!hay.includes(search)) return false;
        }
        return true;
    });
}

function populateAitListFilterDropdowns() {
    const circleSel = document.getElementById('aitListCircleFilter');
    const mouzaSel = document.getElementById('aitListMouzaFilter');
    if (!circleSel || !mouzaSel) return;

    const prevCircle = circleSel.value || 'all';
    const prevMouza = mouzaSel.value || 'all';

    const circleNames = Array.from(new Set(aitTaxpayers.map(p => p.circle).filter(Boolean))).sort();
    circleSel.innerHTML = '<option value="all">تمام سرکلز / قانون گوئیاں</option>' +
        circleNames.map(c => `<option value="${escHtml(c)}">${escHtml(c)}</option>`).join('');
    if (prevCircle !== 'all' && circleNames.some(c => c === prevCircle)) {
        circleSel.value = prevCircle;
    } else {
        circleSel.value = 'all';
    }

    const activeCircle = circleSel.value;
    const mouzaSource = activeCircle === 'all'
        ? aitTaxpayers
        : aitTaxpayers.filter(p => normalizeEngKey(p.circle) === normalizeEngKey(activeCircle));
    const mouzaNames = Array.from(new Set(mouzaSource.map(p => p.mouza).filter(Boolean))).sort();
    mouzaSel.innerHTML = '<option value="all">تمام موضع جات</option>' +
        mouzaNames.map(m => `<option value="${escHtml(m)}">${escHtml(m)}</option>`).join('');
    if (prevMouza !== 'all' && mouzaNames.some(m => m === prevMouza)) {
        mouzaSel.value = prevMouza;
    } else {
        mouzaSel.value = 'all';
    }
}

function setAitListViewMode(mode) {
    aitListViewMode = (mode === 'mouza' || mode === 'total' || mode === 'dupes') ? mode : 'circle';
    aitListPage = 1;
    updateAitViewModeButtons();
    renderAitTaxpayersListContent();
}

function updateAitViewModeButtons() {
    const btnCircle = document.getElementById('btnAitViewCircle');
    const btnMouza = document.getElementById('btnAitViewMouza');
    const btnTotal = document.getElementById('btnAitViewTotal');
    const btnDupes = document.getElementById('btnAitViewDupes');
    if (btnCircle) btnCircle.className = aitListViewMode === 'circle' ? 'btn btn-success fw-bold px-3' : 'btn btn-outline-success fw-bold px-3';
    if (btnMouza) btnMouza.className = aitListViewMode === 'mouza' ? 'btn btn-success fw-bold px-3' : 'btn btn-outline-success fw-bold px-3';
    if (btnTotal) btnTotal.className = aitListViewMode === 'total' ? 'btn btn-success fw-bold px-3' : 'btn btn-outline-success fw-bold px-3';
    if (btnDupes) btnDupes.className = aitListViewMode === 'dupes' ? 'btn btn-warning text-dark fw-bold px-3' : 'btn btn-outline-warning text-dark fw-bold px-3';
}

function sanitizeAitListModalDom() {
    const statusSel = document.getElementById('aitListStatusFilter');
    if (statusSel) {
        const col = statusSel.closest('[class*="col-"]');
        if (col) col.remove();
        const searchCol = document.getElementById('aitListSearchInput')?.closest('[class*="col-"]');
        if (searchCol) searchCol.className = 'col-md-6';
    }
    if (!document.getElementById('btnPrintAitList')) {
        const exportBtn = document.getElementById('btnExportAitListExcel');
        if (exportBtn && exportBtn.parentElement) {
            const pBtn = document.createElement('button');
            pBtn.type = 'button';
            pBtn.id = 'btnPrintAitList';
            pBtn.className = 'btn btn-outline-success btn-sm fw-bold';
            pBtn.innerText = '🖨️ پرنٹ فہرست';
            pBtn.addEventListener('click', printCurrentAitTaxpayersList);
            exportBtn.parentElement.insertBefore(pBtn, exportBtn);
        }
    }
}

function openAitTaxpayersListModal(initialMode = 'circle') {
    sanitizeAitListModalDom();
    aitListViewMode = initialMode || 'circle';
    aitListPage = 1;
    populateAitListFilterDropdowns();
    updateAitTaxpayersBadges();
    updateAitViewModeButtons();
    renderAitTaxpayersListContent();
    const modalEl = document.getElementById('aitTaxpayersListModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        window.bootstrap.Modal.getOrCreateInstance(modalEl).show();
    }
}

function renderAitModalIfOpen() {
    updateAitTaxpayersBadges();
    const modalEl = document.getElementById('aitTaxpayersListModal');
    if (modalEl && modalEl.classList.contains('show')) {
        populateAitListFilterDropdowns();
        renderAitTaxpayersListContent();
    }
}

function renderAitTaxpayersListContent() {
    const container = document.getElementById('aitListContentContainer');
    const summaryText = document.getElementById('aitListSummaryText');
    const resetBtn = document.getElementById('btnAitResetFilters');
    const pagBar = document.getElementById('aitListPaginationBar');
    const pageInfo = document.getElementById('aitListPageInfo');
    if (!container) return;

    const circleFilter = document.getElementById('aitListCircleFilter')?.value || 'all';
    const mouzaFilter = document.getElementById('aitListMouzaFilter')?.value || 'all';
    const searchVal = (document.getElementById('aitListSearchInput')?.value || '').trim();

    if (resetBtn) {
        resetBtn.classList.toggle('d-none', circleFilter === 'all' && mouzaFilter === 'all' && !searchVal);
    }

    const filtered = getFilteredAitTaxpayers();
    const uniqueMouzas = new Set(filtered.map(p => `${normalizeEngKey(p.circle)}___${normalizeEngKey(p.mouza)}`)).size;
    const uniqueCircles = new Set(filtered.map(p => normalizeEngKey(p.circle))).size;

    if (summaryText) {
        summaryText.innerText = `سرکلز: ${uniqueCircles} | موضع جات: ${uniqueMouzas} | کل افراد: ${filtered.length.toLocaleString()}`;
    }

    if (filtered.length === 0) {
        if (pagBar) pagBar.classList.add('d-none');
        container.innerHTML = aitListViewMode === 'dupes'
            ? `<div class="text-center py-5 text-muted fw-bold">کوئی ڈبل شناختی کارڈ (2 یا زائد مختلف PSIDs والا) ریکارڈ نہیں ملا۔</div>`
            : `<div class="text-center py-5 text-muted fw-bold">کوئی AIT ریکارڈ موجود نہیں ہے۔ اوپر سے ایکسل فائل اپلوڈ کریں یا مینوئل بندہ شامل کریں۔</div>`;
        return;
    }

    if (aitListViewMode === 'dupes') {
        if (pagBar) pagBar.classList.add('d-none');
        const { groups: dupGroups } = getAitDuplicateCnicGroups(filtered);
        const totalDupAmount = filtered.reduce((s, p) => s + (Number(p.amount) || 0), 0);
        if (summaryText) {
            summaryText.innerText = `ڈبل شناختی کارڈ CNICs: ${dupGroups.length.toLocaleString()} | کل چالان: ${filtered.length.toLocaleString()} | کل رقم: ${Math.round(totalDupAmount).toLocaleString()}`;
        }
        let rowNum = 0;
        const rowsHtml = [];
        dupGroups.forEach(g => {
            g.items.forEach((p, gIdx) => {
                rowNum++;
                const st = getAitPersonStatus(p);
                const statusBadge = st === 'PAID'
                    ? '<span class="badge bg-success">PAID</span>'
                    : '<span class="badge bg-danger">UNPAID</span>';
                const locLabel = [p.mouza || '-', p.matchedCircle || p.circle || '-'].join(' / ');
                rowsHtml.push(`
                    <tr class="${gIdx === 0 ? 'table-light' : ''}">
                        <td class="fw-bold">${rowNum}</td>
                        <td class="fw-bold text-dark">${escHtml(p.name || '-')}</td>
                        <td>${escHtml(p.fatherName || '-')}</td>
                        <td dir="ltr" class="fw-bold">
                            ${escHtml(p.cnic || g.cnicKey)}
                            ${gIdx === 0 ? `<span class="badge bg-warning text-dark ms-1">${g.distinctCount} چالان</span>` : ''}
                        </td>
                        <td dir="ltr" class="font-monospace">${escHtml(p.psid || '-')}</td>
                        <td>${escHtml(locLabel)}</td>
                        <td class="fw-bold">${Math.round(Number(p.amount) || 0).toLocaleString()}</td>
                        <td>${statusBadge}</td>
                        <td>
                            <div class="d-inline-flex gap-1">
                                <button type="button" class="btn btn-outline-primary btn-sm py-0 px-2" onclick="window.openEditAitPersonModal('${encodeAttrArg(p.id)}')" title="ترمیم">✏️</button>
                                <button type="button" class="btn btn-outline-danger btn-sm py-0 px-2" onclick="window.deleteAitPerson('${encodeAttrArg(p.id)}')" title="حذف">🗑️</button>
                            </div>
                        </td>
                    </tr>
                `);
            });
        });

        container.innerHTML = `
            <div class="alert alert-warning py-2 px-3 small fw-bold mb-2">
                🔁 وہ افراد جن کے ایک ہی شناختی کارڈ پر 2 یا زائد مختلف PSID چالان موجود ہیں (رپورٹس میں ان کے تمام چالانوں کی رقم الگ الگ جمع کر کے شامل کی جاتی ہے):
            </div>
            <div class="table-responsive">
                <table class="table table-bordered table-hover table-sm align-middle text-center small mb-0">
                    <thead class="table-warning">
                        <tr>
                            <th style="width: 42px;">#</th>
                            <th>نام (Name)</th>
                            <th>ولدیت (Father Name)</th>
                            <th>CNIC</th>
                            <th>PSID</th>
                            <th>موضع / سرکل (Mouza / Circle)</th>
                            <th>رقم (Amount)</th>
                            <th>اسٹیٹس</th>
                            <th style="width: 90px;">ایکشنز</th>
                        </tr>
                    </thead>
                    <tbody>${rowsHtml.join('')}</tbody>
                </table>
            </div>
        `;
        return;
    }

    if (aitListViewMode === 'circle') {
        if (pagBar) pagBar.classList.add('d-none');
        const circleMap = new Map();
        filtered.forEach(p => {
            const cKey = normalizeEngKey(p.circle) || 'other';
            if (!circleMap.has(cKey)) {
                circleMap.set(cKey, {
                    circle: p.circle || 'غیر متعین سرکل',
                    mouzas: new Set(),
                    count: 0
                });
            }
            const g = circleMap.get(cKey);
            g.mouzas.add(normalizeEngKey(p.mouza));
            g.count++;
        });

        const circlesArr = Array.from(circleMap.values()).sort((a, b) => a.circle.localeCompare(b.circle));
        container.innerHTML = `
            <div class="table-responsive">
                <table class="table table-bordered table-hover table-sm align-middle text-center small mb-0">
                    <thead class="table-success">
                        <tr>
                            <th style="width:45px;">#</th>
                            <th>قانون گوئی / سرکل</th>
                            <th>کل موضع جات</th>
                            <th>کل افراد</th>
                            <th style="width:360px;">ایکشنز</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${circlesArr.map((c, idx) => `
                            <tr>
                                <td class="fw-bold">${idx + 1}</td>
                                <td class="fw-bold text-primary fs-6">${escHtml(c.circle)}</td>
                                <td><span class="badge bg-info-subtle text-dark border">${c.mouzas.size} موضع</span></td>
                                <td class="fw-bold">${c.count.toLocaleString()} افراد</td>
                                <td>
                                    <div class="d-inline-flex flex-wrap justify-content-center gap-1">
                                        <button type="button" class="btn btn-success btn-sm py-0 px-2 fw-bold" onclick="window.drillAitCircle('${encodeAttrArg(c.circle)}', 'mouza')">
                                            🏘️ موضع وائز دیکھیں
                                        </button>
                                        <button type="button" class="btn btn-outline-primary btn-sm py-0 px-2 fw-bold" onclick="window.drillAitCircle('${encodeAttrArg(c.circle)}', 'total')">
                                            👥 افراد دیکھیں
                                        </button>
                                        <button type="button" class="btn btn-outline-danger btn-sm py-0 px-2 fw-bold" onclick="window.deleteAitCircle('${encodeAttrArg(c.circle)}')" title="پورا سرکل اور اس کے تمام افراد حذف کریں">
                                            🗑️ سرکل حذف کریں
                                        </button>
                                    </div>
                                </td>
                            </tr>
                        `).join('')}
                    </tbody>
                </table>
            </div>
        `;
        return;
    }

    if (aitListViewMode === 'mouza') {
        if (pagBar) pagBar.classList.add('d-none');
        const mouzaMap = new Map();
        filtered.forEach(p => {
            const cName = p.circle || 'غیر متعین سرکل';
            const mName = p.mouza || 'غیر متعین موضع';
            const key = `${normalizeEngKey(cName)}___${normalizeEngKey(mName)}`;
            if (!mouzaMap.has(key)) {
                mouzaMap.set(key, {
                    circle: cName,
                    mouza: mName,
                    count: 0
                });
            }
            const g = mouzaMap.get(key);
            g.count++;
        });

        const mouzasArr = Array.from(mouzaMap.values()).sort((a, b) =>
            a.circle.localeCompare(b.circle) || a.mouza.localeCompare(b.mouza)
        );

        container.innerHTML = `
            <div class="table-responsive">
                <table class="table table-bordered table-hover table-sm align-middle text-center small mb-0">
                    <thead class="table-success">
                        <tr>
                            <th style="width:45px;">#</th>
                            <th>قانون گوئی / سرکل</th>
                            <th>نام موضع (Mouza)</th>
                            <th>کل افراد</th>
                            <th style="width:380px;">ایکشنز</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${mouzasArr.map((m, idx) => `
                            <tr>
                                <td class="fw-bold">${idx + 1}</td>
                                <td class="fw-bold text-primary">${escHtml(m.circle)}</td>
                                <td class="fw-bold text-dark fs-6">${escHtml(m.mouza)}</td>
                                <td class="fw-bold">${m.count.toLocaleString()} افراد</td>
                                <td>
                                    <div class="d-inline-flex flex-wrap justify-content-center gap-1">
                                        <button type="button" class="btn btn-primary btn-sm py-0 px-2 fw-bold" onclick="window.drillAitMouza('${encodeAttrArg(m.circle)}', '${encodeAttrArg(m.mouza)}')">
                                            👥 افراد دیکھیں
                                        </button>
                                        <button type="button" class="btn btn-outline-success btn-sm py-0 px-2 fw-bold" onclick="window.openMoveAitMouzaModal('${encodeAttrArg(m.circle)}', '${encodeAttrArg(m.mouza)}')" title="یہ موضع کسی دوسرے سرکل میں بھیجیں">
                                            📤 سرکل میں بھیجیں
                                        </button>
                                        <button type="button" class="btn btn-outline-primary btn-sm py-0 px-2 fw-bold" onclick="window.openEditAitMouzaModal('${encodeAttrArg(m.circle)}', '${encodeAttrArg(m.mouza)}')" title="موضع یا قانون گوئی میں ترمیم">
                                            ✏️ ترمیم
                                        </button>
                                        <button type="button" class="btn btn-outline-danger btn-sm py-0 px-2 fw-bold" onclick="window.deleteAitMouza('${encodeAttrArg(m.circle)}', '${encodeAttrArg(m.mouza)}')" title="پورا موضع حذف کریں">
                                            🗑️ پورا موضع حذف کریں
                                        </button>
                                    </div>
                                </td>
                            </tr>
                        `).join('')}
                    </tbody>
                </table>
            </div>
        `;
        return;
    }

    // View 3: Total List (Data-Only Persons Table with Pagination & Per-Person Edit/Delete)
    const totalPages = Math.max(1, Math.ceil(filtered.length / AIT_LIST_PAGE_SIZE));
    if (aitListPage > totalPages) aitListPage = totalPages;
    if (aitListPage < 1) aitListPage = 1;
    const startIdx = (aitListPage - 1) * AIT_LIST_PAGE_SIZE;
    const pageRows = filtered.slice(startIdx, startIdx + AIT_LIST_PAGE_SIZE);

    if (pagBar) {
        pagBar.classList.toggle('d-none', totalPages <= 1);
    }
    if (pageInfo) {
        pageInfo.innerText = `صفحہ ${aitListPage} از ${totalPages} (نمائش ${startIdx + 1} تا ${startIdx + pageRows.length} از کل ${filtered.length.toLocaleString()})`;
    }
    const prevBtn = document.getElementById('btnAitPrevPage');
    const nextBtn = document.getElementById('btnAitNextPage');
    if (prevBtn) prevBtn.disabled = aitListPage <= 1;
    if (nextBtn) nextBtn.disabled = aitListPage >= totalPages;

    container.innerHTML = `
        <div class="table-responsive">
            <table class="table table-bordered table-hover table-sm align-middle text-center small mb-0">
                <thead class="table-success">
                    <tr>
                        <th style="width:45px;">#</th>
                        <th>نام (Name)</th>
                        <th>ولدیت (Father Name)</th>
                        <th>CNIC</th>
                        <th>Type</th>
                        <th>موضع</th>
                        <th>قانون گوئی</th>
                        <th>رقبہ (K-M-F)</th>
                        <th>قوم</th>
                        <th>Remarks</th>
                        <th style="width:95px;">ایکشنز</th>
                    </tr>
                </thead>
                <tbody>
                    ${pageRows.map((p, i) => `
                        <tr>
                            <td class="fw-bold">${startIdx + i + 1}</td>
                            <td class="fw-bold text-dark">${escHtml(p.name || '-')}</td>
                            <td>${escHtml(p.fatherName || '-')}</td>
                            <td dir="ltr">${escHtml(p.cnic || '-')}</td>
                            <td>${escHtml(p.type || '-')}</td>
                            <td class="fw-bold">${escHtml(p.mouza || '-')}</td>
                            <td class="text-primary fw-bold">${escHtml(p.circle || '-')}</td>
                            <td dir="ltr">${escHtml(p.area || '-')}</td>
                            <td>${escHtml(p.caste || '-')}</td>
                            <td>${escHtml(p.remarks || '')}</td>
                            <td>
                                <div class="d-inline-flex gap-1">
                                    <button type="button" class="btn btn-outline-primary btn-sm py-0 px-2" onclick="window.openEditAitPersonModal('${encodeAttrArg(p.id)}')" title="ترمیم">
                                        ✏️
                                    </button>
                                    <button type="button" class="btn btn-outline-danger btn-sm py-0 px-2" onclick="window.deleteAitPerson('${encodeAttrArg(p.id)}')" title="حذف">
                                        🗑️
                                    </button>
                                </div>
                            </td>
                        </tr>
                    `).join('')}
                </tbody>
            </table>
        </div>
    `;
}

window.drillAitCircle = (encodedCircle, targetView = 'mouza') => {
    const circleName = decodeURIComponent(encodedCircle || '');
    const circleSel = document.getElementById('aitListCircleFilter');
    const mouzaSel = document.getElementById('aitListMouzaFilter');
    if (circleSel) circleSel.value = circleName || 'all';
    if (mouzaSel) mouzaSel.value = 'all';
    populateAitListFilterDropdowns();
    setAitListViewMode(targetView);
};

window.drillAitMouza = (encodedCircle, encodedMouza) => {
    const circleName = decodeURIComponent(encodedCircle || '');
    const mouzaName = decodeURIComponent(encodedMouza || '');
    const circleSel = document.getElementById('aitListCircleFilter');
    const mouzaSel = document.getElementById('aitListMouzaFilter');
    if (circleSel && circleName) circleSel.value = circleName;
    populateAitListFilterDropdowns();
    if (mouzaSel && mouzaName) mouzaSel.value = mouzaName;
    setAitListViewMode('total');
};

function getAvailableAitDestinationCircles() {
    const aitStats = new Map();
    aitTaxpayers.forEach(p => {
        if (!p) return;
        const c = String(p.circle || '').trim();
        if (!c || c === 'غیر متعین سرکل') return;
        if (!aitStats.has(c)) {
            aitStats.set(c, { circle: c, count: 0, mouzas: new Set(), source: 'ait' });
        }
        const entry = aitStats.get(c);
        entry.count++;
        if (p.mouza) entry.mouzas.add(normalizeEngKey(p.mouza));
    });

    const aitList = Array.from(aitStats.values())
        .map(e => ({
            value: e.circle,
            label: `${e.circle} (${e.count.toLocaleString()} افراد، ${e.mouzas.size} موضع)`,
            count: e.count,
            mouzaCount: e.mouzas.size,
            source: 'ait'
        }))
        .sort((a, b) => b.count - a.count || a.value.localeCompare(b.value, 'ur'));

    const aitNoSpaceSet = new Set(aitList.map(x => normalizeUrduPhoneticKey(x.value, true).replace(/\s+/g, '')));
    const masterExtras = [];
    getUniqueCircles().forEach(mc => {
        const canon = getCanonicalCircleUrdu(mc) || toUrduName(mc) || mc;
        if (!canon) return;
        const key = normalizeUrduPhoneticKey(canon, true).replace(/\s+/g, '');
        const alreadyHas = aitNoSpaceSet.has(key) || aitList.some(a => {
            const cands = [mc, getCanonicalCircleUrdu(mc), toUrduName(mc)].filter(Boolean);
            return doesRawCircleBelongToTarget(a.value, mc, cands);
        });
        if (!alreadyHas) {
            aitNoSpaceSet.add(key);
            masterExtras.push({
                value: canon,
                label: `${canon} (ماسٹر سرکل: ${mc})`,
                count: 0,
                mouzaCount: 0,
                source: 'master'
            });
        }
    });
    masterExtras.sort((a, b) => a.value.localeCompare(b.value, 'ur'));
    return [...aitList, ...masterExtras];
}

function resolveDominantExistingAitCircleForTarget(targetCircleOrName) {
    const raw = String(targetCircleOrName || '').trim();
    if (!raw) return '';
    const cands = new Set([raw]);
    const canon = getCanonicalCircleUrdu(raw);
    if (canon) cands.add(canon);
    const autoU = toUrduName(raw);
    if (autoU) cands.add(autoU);
    masterMouzas.forEach(m => {
        if (normalizeEngKey(m.revenueCircle) === normalizeEngKey(raw) && m.revenueCircleUrdu) {
            cands.add(String(m.revenueCircleUrdu).trim());
        }
    });
    const candArr = Array.from(cands);

    const counts = new Map();
    aitTaxpayers.forEach(p => {
        const pc = String(p?.circle || '').trim();
        if (!pc || pc === 'غیر متعین سرکل') return;
        if (doesRawCircleBelongToTarget(pc, raw, candArr)) {
            counts.set(pc, (counts.get(pc) || 0) + 1);
        }
    });
    if (counts.size > 0) {
        let best = '';
        let bestCnt = -1;
        counts.forEach((cnt, name) => {
            if (cnt > bestCnt) {
                bestCnt = cnt;
                best = name;
            }
        });
        if (best) return best;
    }
    return canon || autoU || raw;
}

window.openEditAitMouzaModal = (encodedCircle, encodedMouza) => {
    const circleName = decodeURIComponent(encodedCircle || '');
    const mouzaName = decodeURIComponent(encodedMouza || '');
    const normC = normalizeEngKey(circleName);
    const normM = normalizeEngKey(mouzaName);
    const matchingCount = aitTaxpayers.filter(p =>
        normalizeEngKey(p.circle) === normC && normalizeEngKey(p.mouza) === normM
    ).length;

    populateAitPersonDatalists();
    const editCircleSel = document.getElementById('editAitMouzaCircleSelect');
    if (editCircleSel) {
        const destCircles = getAvailableAitDestinationCircles();
        editCircleSel.innerHTML = `<option value="">-- موجودہ سرکل منتخب کریں --</option>` +
            destCircles.map(d => `<option value="${escHtml(d.value)}">${escHtml(d.label)}</option>`).join('');
        const matchedOpt = destCircles.find(d => d.value === circleName || normalizeEngKey(d.value) === normC);
        editCircleSel.value = matchedOpt ? matchedOpt.value : '';
    }
    document.getElementById('editAitMouzaOrigCircle').value = circleName;
    document.getElementById('editAitMouzaOrigMouza').value = mouzaName;
    document.getElementById('editAitMouzaNewCircle').value = circleName;
    document.getElementById('editAitMouzaNewName').value = mouzaName;
    const noteEl = document.getElementById('editAitMouzaCountNote');
    if (noteEl) noteEl.innerText = `اس موضع کے ${matchingCount.toLocaleString()} افراد کا ریکارڈ اپڈیٹ ہوگا۔`;

    const modalEl = document.getElementById('editAitMouzaModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        showStackedBootstrapModal(modalEl);
    }
};

async function handleSaveEditedAitMouza() {
    const origCircle = (document.getElementById('editAitMouzaOrigCircle')?.value || '').trim();
    const origMouza = (document.getElementById('editAitMouzaOrigMouza')?.value || '').trim();
    const newCircle = (document.getElementById('editAitMouzaNewCircle')?.value || '').trim();
    const newMouza = (document.getElementById('editAitMouzaNewName')?.value || '').trim();

    if (!newCircle || !newMouza) {
        return alert("قانون گوئی اور موضع کا نام درج کرنا ضروری ہے!");
    }

    const normC = normalizeEngKey(origCircle);
    const normM = normalizeEngKey(origMouza);
    const isOrigUnspec = !origCircle || origCircle === 'غیر متعین سرکل';
    const editedPersons = [];
    aitTaxpayers.forEach(p => {
        const pc = String(p.circle || '').trim();
        const cOk = isOrigUnspec ? (!pc || pc === 'غیر متعین سرکل') : (normalizeEngKey(pc) === normC);
        if (cOk && normalizeEngKey(p.mouza) === normM) {
            p.circle = newCircle;
            p.mouza = newMouza;
            p.matchLocked = false;
            editedPersons.push(p);
        }
    });

    if (editedPersons.length > 0) {
        resolveAitTaxpayerLinks(editedPersons);
        await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
        await syncAitMouzaTotalsToMaster();
        populateAitListFilterDropdowns();
        renderAitTaxpayersListContent();
        refreshAitReportAndPersonsModalIfActive();
    }

    const modalEl = document.getElementById('editAitMouzaModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        window.bootstrap.Modal.getOrCreateInstance(modalEl).hide();
    }
}

let pendingMoveAitMouzaIndices = null;
let pendingMoveAitMouzaSummaryLabel = '';

function bindMoveAitMouzaListeners() {
    const btn = document.getElementById('btnConfirmMoveAitMouza');
    if (btn && btn.dataset.moveBound !== '1') {
        btn.dataset.moveBound = '1';
        btn.addEventListener('click', handleConfirmMoveAitMouza);
    }
    const modalEl = document.getElementById('moveAitMouzaModal');
    if (modalEl && modalEl.dataset.moveHiddenBound !== '1') {
        modalEl.dataset.moveHiddenBound = '1';
        modalEl.addEventListener('hidden.bs.modal', () => {
            modalEl.style.zIndex = '';
            pendingMoveAitMouzaIndices = null;
            pendingMoveAitMouzaSummaryLabel = '';
            const listModalEl = document.getElementById('aitTaxpayersListModal');
            const matchModalEl = document.getElementById('aitMouzaMatchModal');
            if ((listModalEl && listModalEl.classList.contains('show')) || (matchModalEl && matchModalEl.classList.contains('show'))) {
                document.body.classList.add('modal-open');
            }
        });
    }
}

function ensureMoveAitMouzaDomReady() {
    const existing = document.getElementById('moveAitMouzaModal');
    if (existing && !document.getElementById('moveAitMouzaAutoHint')) {
        const sel = document.getElementById('moveAitMouzaTargetCircleSelect');
        if (sel && sel.parentElement) {
            const hint = document.createElement('div');
            hint.id = 'moveAitMouzaAutoHint';
            hint.className = 'small fw-bold text-success mt-1 d-none';
            sel.insertAdjacentElement('afterend', hint);
        }
    }
    if (!document.getElementById('moveAitMouzaModal')) {
        const wrap = document.createElement('div');
        wrap.innerHTML = `
            <div class="modal fade no-print" id="moveAitMouzaModal" tabindex="-1" aria-hidden="true">
                <div class="modal-dialog modal-dialog-centered">
                    <div class="modal-content">
                        <div class="modal-header bg-success text-white">
                            <h5 class="modal-title fw-bold">📤 موضع دوسرے سرکل میں بھیجیں (Send Mouza)</h5>
                            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal" aria-label="Close"></button>
                        </div>
                        <div class="modal-body">
                            <input type="hidden" id="moveAitMouzaOrigCircle">
                            <input type="hidden" id="moveAitMouzaOrigMouza">
                            <div class="p-2 mb-3 bg-light rounded border small">
                                <div class="mb-1"><strong>موضع (Mouza):</strong> <span class="text-dark fw-bold fs-6" id="moveAitMouzaNameLabel">-</span></div>
                                <div class="mb-1"><strong>موجودہ سرکل:</strong> <span class="text-primary fw-bold" id="moveAitMouzaFromCircleLabel">-</span></div>
                                <div><strong>کل افراد:</strong> <span class="badge bg-info text-dark fw-bold" id="moveAitMouzaCountLabel">0</span></div>
                            </div>
                            <div class="mb-3">
                                <label class="form-label small fw-bold text-dark">کس سرکل میں بھیجنا ہے؟ (مطلوبہ سرکل منتخب کریں):</label>
                                <select class="form-select form-select-sm fw-bold border-success" id="moveAitMouzaTargetCircleSelect">
                                    <option value="">-- سرکل منتخب کریں --</option>
                                </select>
                                <div class="small fw-bold text-success mt-1 d-none" id="moveAitMouzaAutoHint"></div>
                                <div class="form-text small text-muted">یہاں صرف موجودہ سرکلز دکھائے جا رہے ہیں تاکہ نیا الگ سرکل نہ بنے اور موضع براہِ راست اسی سرکل میں شامل ہو جائے۔</div>
                            </div>
                            <div class="form-check">
                                <input class="form-check-input" type="checkbox" id="moveAitMouzaAutoResolveCheck" checked>
                                <label class="form-check-label small fw-bold" for="moveAitMouzaAutoResolveCheck">
                                    نئے سرکل کی ماسٹر ڈائریکٹری سے خودکار میچنگ بھی اپڈیٹ کریں
                                </label>
                            </div>
                        </div>
                        <div class="modal-footer d-flex justify-content-between">
                            <button type="button" class="btn btn-secondary" data-bs-dismiss="modal">کینسل</button>
                            <button type="button" class="btn btn-success px-4 fw-bold" id="btnConfirmMoveAitMouza">📤 منتخب سرکل میں بھیجیں</button>
                        </div>
                    </div>
                </div>
            </div>
        `;
        document.body.appendChild(wrap.firstElementChild);
    }
    bindMoveAitMouzaListeners();
}

function findSuggestedMasterCircleForMouzas(mouzaNames, excludedRawCircles = []) {
    const names = (mouzaNames || []).map(s => String(s || '').trim()).filter(Boolean);
    if (names.length === 0) return null;
    const circles = getUniqueCircles();
    const exclArr = (excludedRawCircles || []).map(s => String(s || '').trim()).filter(Boolean);

    let bestCircle = '';
    let bestRank = Infinity;
    let bestOptName = '';

    for (let c = 0; c < circles.length; c++) {
        const mc = circles[c];
        const canon = getCanonicalCircleUrdu(mc);
        const autoU = toUrduName(mc);
        const cands = [mc, canon, autoU].filter(Boolean);
        const isExcluded = exclArr.some(ex =>
            ex && ex !== 'غیر متعین سرکل' && doesRawCircleBelongToTarget(ex, mc, cands)
        );
        if (isExcluded) continue;

        const opts = getMasterOptionsForCircle(mc);
        if (opts.length === 0) continue;

        for (let m = 0; m < names.length; m++) {
            const sug = suggestBestMasterOptionForAitMouza(names[m], opts);
            if (sug && sug.option && (sug.status === 'exact' || sug.rank <= 3)) {
                if (sug.rank < bestRank) {
                    bestRank = sug.rank;
                    bestCircle = mc;
                    bestOptName = sug.option.urduName || sug.option.village;
                }
            }
        }
    }

    if (!bestCircle) return null;
    const destCircleValue = resolveDominantExistingAitCircleForTarget(bestCircle);
    return { masterCircle: bestCircle, destCircleValue, matchedMouza: bestOptName };
}

function openMoveAitMouzaDialogWithData({ origCircle = '', origMouza = '', displayMouza = '', displayFromCircle = '', personCount = 0, explicitIndices = null, excludedCircles = [], candidateMouzas = [] }) {
    ensureMoveAitMouzaDomReady();
    pendingMoveAitMouzaIndices = Array.isArray(explicitIndices) ? [...explicitIndices] : null;
    pendingMoveAitMouzaSummaryLabel = displayMouza || origMouza || 'منتخب موضع جات';

    document.getElementById('moveAitMouzaOrigCircle').value = origCircle;
    document.getElementById('moveAitMouzaOrigMouza').value = origMouza;
    const nameLbl = document.getElementById('moveAitMouzaNameLabel');
    const fromLbl = document.getElementById('moveAitMouzaFromCircleLabel');
    const cntLbl = document.getElementById('moveAitMouzaCountLabel');
    if (nameLbl) nameLbl.innerText = displayMouza || origMouza || 'غیر متعین موضع';
    if (fromLbl) fromLbl.innerText = displayFromCircle || origCircle || 'غیر متعین سرکل';
    if (cntLbl) cntLbl.innerText = `${Number(personCount || 0).toLocaleString()} افراد`;

    const sel = document.getElementById('moveAitMouzaTargetCircleSelect');
    const hintEl = document.getElementById('moveAitMouzaAutoHint');
    if (hintEl) {
        hintEl.classList.add('d-none');
        hintEl.innerText = '';
    }

    const isSingleSameCircle = !Array.isArray(explicitIndices) || excludedCircles.length === 1;
    const singleCircleName = excludedCircles.length === 1 ? excludedCircles[0] : origCircle;
    const isOrigUnspec = !singleCircleName || singleCircleName === 'غیر متعین سرکل';

    if (sel) {
        const options = getAvailableAitDestinationCircles();
        sel.innerHTML = `<option value="">-- سرکل منتخب کریں --</option>` +
            options.map(opt => {
                const isSameExact = isSingleSameCircle && !isOrigUnspec && opt.value === singleCircleName;
                const tag = isSameExact ? ' (موجودہ سرکل)' : '';
                return `<option value="${escHtml(opt.value)}" ${isSameExact ? 'disabled' : ''}>${escHtml(opt.label + tag)}</option>`;
            }).join('');

        // 1. Check duplicate same-name merge (e.g. "کوٹ ادو 2" -> "کوٹ ادو2")
        const normNoSpace = singleCircleName ? normalizeUrduPhoneticKey(singleCircleName, true).replace(/\s+/g, '') : '';
        const sameNameMerge = (isSingleSameCircle && !isOrigUnspec && normNoSpace)
            ? options.find(opt =>
                opt.value !== singleCircleName &&
                normalizeUrduPhoneticKey(opt.value, true).replace(/\s+/g, '') === normNoSpace
            )
            : null;

        if (sameNameMerge) {
            sel.value = sameNameMerge.value;
        } else {
            // 2. Smart Master Directory lookup: auto-detect which other circle contains this mouza!
            const sug = findSuggestedMasterCircleForMouzas(candidateMouzas.length > 0 ? candidateMouzas : [origMouza], excludedCircles);
            if (sug && sug.destCircleValue && options.some(o => o.value === sug.destCircleValue)) {
                sel.value = sug.destCircleValue;
                if (hintEl) {
                    hintEl.innerText = `✨ ماسٹر ڈائریکٹری کے مطابق یہ موضع "${sug.destCircleValue}" سرکل میں موجود ہے (خودکار منتخب)۔`;
                    hintEl.classList.remove('d-none');
                }
            }
        }
    }

    const modalEl = document.getElementById('moveAitMouzaModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        showStackedBootstrapModal(modalEl);
    }
}

window.openMoveAitMouzaModal = (encodedCircle, encodedMouza) => {
    const circleName = decodeURIComponent(encodedCircle || '');
    const mouzaName = decodeURIComponent(encodedMouza || '');
    const normC = normalizeEngKey(circleName);
    const normM = normalizeEngKey(mouzaName);
    const isOrigUnspec = !circleName || circleName === 'غیر متعین سرکل';

    const matchingCount = aitTaxpayers.filter(p => {
        const pc = String(p?.circle || '').trim();
        const cOk = isOrigUnspec ? (!pc || pc === 'غیر متعین سرکل') : (normalizeEngKey(pc) === normC);
        return cOk && normalizeEngKey(p.mouza) === normM;
    }).length;

    openMoveAitMouzaDialogWithData({
        origCircle: circleName,
        origMouza: mouzaName,
        displayMouza: mouzaName || 'غیر متعین موضع',
        displayFromCircle: circleName || 'غیر متعین سرکل',
        personCount: matchingCount,
        explicitIndices: null,
        excludedCircles: [circleName],
        candidateMouzas: [mouzaName]
    });
};

function openMoveAitMouzaFromMatchRows(rows) {
    const validRows = (rows || []).filter(r => r && Array.isArray(r.indices) && r.indices.length > 0);
    if (validRows.length === 0) {
        return alert("براہ کرم کم از کم ایک موضع منتخب کریں جسے دوسرے سرکل میں بھیجنا ہے۔");
    }
    const allIndices = [];
    const circleSet = new Set();
    const mouzaNames = [];
    validRows.forEach(r => {
        r.indices.forEach(idx => allIndices.push(idx));
        if (r.rawCircle) circleSet.add(r.rawCircle);
        if (r.rawMouza) mouzaNames.push(r.rawMouza);
    });
    const circlesArr = Array.from(circleSet);
    const displayMouza = mouzaNames.length === 1
        ? mouzaNames[0]
        : `${mouzaNames.length} موضع جات (${mouzaNames.slice(0, 3).join('، ')}${mouzaNames.length > 3 ? '...' : ''})`;

    openMoveAitMouzaDialogWithData({
        origCircle: circlesArr.length === 1 ? circlesArr[0] : '',
        origMouza: mouzaNames.length === 1 ? mouzaNames[0] : '',
        displayMouza,
        displayFromCircle: circlesArr.join('، ') || 'غیر متعین سرکل',
        personCount: allIndices.length,
        explicitIndices: allIndices,
        excludedCircles: circlesArr,
        candidateMouzas: mouzaNames
    });
}

async function handleConfirmMoveAitMouza() {
    const origCircle = (document.getElementById('moveAitMouzaOrigCircle')?.value || '').trim();
    const origMouza = (document.getElementById('moveAitMouzaOrigMouza')?.value || '').trim();
    const destCircle = (document.getElementById('moveAitMouzaTargetCircleSelect')?.value || '').trim();
    const autoResolve = Boolean(document.getElementById('moveAitMouzaAutoResolveCheck')?.checked);

    if (!destCircle) {
        return alert("براہ کرم مطلوبہ سرکل منتخب کریں جس میں یہ موضع بھیجنا ہے۔");
    }

    const normC = normalizeEngKey(origCircle);
    const normM = normalizeEngKey(origMouza);
    const isOrigUnspec = !origCircle || origCircle === 'غیر متعین سرکل';
    const movedRecords = [];
    const summaryName = pendingMoveAitMouzaSummaryLabel || origMouza;

    if (Array.isArray(pendingMoveAitMouzaIndices) && pendingMoveAitMouzaIndices.length > 0) {
        pendingMoveAitMouzaIndices.forEach(pIdx => {
            const p = aitTaxpayers[pIdx];
            if (!p) return;
            p.circle = destCircle;
            p.matchedCircle = '';
            p.matchedMouzaKey = '';
            p.matchedMouzaStrippedKey = '';
            p.matchedMouzaKeys = [];
            p.matchLocked = false;
            movedRecords.push(p);
        });
    } else {
        aitTaxpayers.forEach(p => {
            if (!p) return;
            const pc = String(p.circle || '').trim();
            const cOk = isOrigUnspec ? (!pc || pc === 'غیر متعین سرکل') : (normalizeEngKey(pc) === normC);
            if (cOk && normalizeEngKey(p.mouza) === normM) {
                p.circle = destCircle;
                p.matchedCircle = '';
                p.matchedMouzaKey = '';
                p.matchedMouzaStrippedKey = '';
                p.matchedMouzaKeys = [];
                p.matchLocked = false;
                movedRecords.push(p);
            }
        });
    }

    if (movedRecords.length === 0) return;

    if (autoResolve) {
        resolveAitTaxpayerLinks(movedRecords);
    }
    movedRecords.forEach(p => { p.matchLocked = true; });

    await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
    await syncAitMouzaTotalsToMaster([], { skipReportRefresh: true });

    const circleSel = document.getElementById('aitListCircleFilter');
    if (circleSel && circleSel.value !== 'all' && !pendingMoveAitMouzaIndices) {
        const remainingInOld = aitTaxpayers.some(p => {
            const pc = String(p?.circle || '').trim();
            return isOrigUnspec ? (!pc || pc === 'غیر متعین سرکل') : (normalizeEngKey(pc) === normC);
        });
        if (!remainingInOld) {
            circleSel.value = 'all';
        }
    }

    populateAitListFilterDropdowns();
    renderAitModalIfOpen();
    refreshAitReportAndPersonsModalIfActive();

    const matchModalEl = document.getElementById('aitMouzaMatchModal');
    if (matchModalEl && matchModalEl.classList.contains('show')) {
        populateAitMouzaMatchCircleHelpers();
        renderAitMouzaMatchModalBody(true);
    }

    const modalEl = document.getElementById('moveAitMouzaModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        window.bootstrap.Modal.getOrCreateInstance(modalEl).hide();
    }
    alert(`✅ "${summaryName}" (${movedRecords.length.toLocaleString()} افراد) کامیابی سے "${destCircle}" سرکل میں منتقل کر دیا گیا!`);
}

window.deleteAitCircle = async (encodedCircle) => {
    const circleName = decodeURIComponent(encodedCircle || '');
    const normC = normalizeEngKey(circleName);
    const isUnspecified = !circleName || circleName === 'غیر متعین سرکل';

    const doesMatchPerson = (p) => {
        const pc = String(p?.circle || '').trim();
        if (isUnspecified) {
            return !pc || pc === 'غیر متعین سرکل';
        }
        return normalizeEngKey(pc) === normC;
    };

    const matchingPersons = aitTaxpayers.filter(doesMatchPerson);
    if (matchingPersons.length === 0) return;

    if (!confirm(`⚠️ کیا آپ واقعی پورا سرکل "${circleName}" اور اس کے تمام ${matchingPersons.length.toLocaleString()} AIT افراد کو حذف کرنا چاہتے ہیں؟`)) {
        return;
    }

    const zeroTouchMap = new Map();
    matchingPersons.forEach(p => {
        if (!p.mouza) return;
        const k = `${normalizeEngKey(p.circle)}___${normalizeEngKey(p.mouza)}`;
        if (!zeroTouchMap.has(k)) {
            zeroTouchMap.set(k, { circle: p.circle, mouza: p.mouza });
        }
    });

    aitTaxpayers = aitTaxpayers.filter(p => !doesMatchPerson(p));
    await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
    await syncAitMouzaTotalsToMaster(Array.from(zeroTouchMap.values()));

    const circleSel = document.getElementById('aitListCircleFilter');
    if (circleSel && circleSel.value !== 'all') {
        const selVal = String(circleSel.value || '').trim();
        if ((isUnspecified && (!selVal || selVal === 'غیر متعین سرکل')) || normalizeEngKey(selVal) === normC) {
            circleSel.value = 'all';
        }
    }
    populateAitListFilterDropdowns();
    renderAitTaxpayersListContent();
    refreshAitReportAndPersonsModalIfActive();
};

window.deleteAitMouza = async (encodedCircle, encodedMouza) => {
    const circleName = decodeURIComponent(encodedCircle || '');
    const mouzaName = decodeURIComponent(encodedMouza || '');
    const normC = normalizeEngKey(circleName);
    const normM = normalizeEngKey(mouzaName);

    const matchingCount = aitTaxpayers.filter(p =>
        normalizeEngKey(p.circle) === normC && normalizeEngKey(p.mouza) === normM
    ).length;

    if (matchingCount === 0) return;

    if (!confirm(`⚠️ کیا آپ واقعی پورا موضع "${mouzaName}" (قانون گوئی: ${circleName}) اور اس کے تمام ${matchingCount} افراد کو حذف کرنا چاہتے ہیں؟`)) {
        return;
    }

    aitTaxpayers = aitTaxpayers.filter(p =>
        !(normalizeEngKey(p.circle) === normC && normalizeEngKey(p.mouza) === normM)
    );
    await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
    await syncAitMouzaTotalsToMaster([{ circle: circleName, mouza: mouzaName }]);
    populateAitListFilterDropdowns();
    renderAitTaxpayersListContent();
    refreshAitReportAndPersonsModalIfActive();
};

window.deleteAitPerson = async (encodedId) => {
    const personId = decodeURIComponent(encodedId || '');
    const person = aitTaxpayers.find(p => p.id === personId);
    if (!person) return;

    if (!confirm(`⚠️ کیا آپ واقعی "${person.name || 'اس بندے'}" (موضع: ${person.mouza}) کا ریکارڈ حذف کرنا چاہتے ہیں؟`)) {
        return;
    }

    const zeroTouch = [{ circle: person.circle, mouza: person.mouza }];
    aitTaxpayers = aitTaxpayers.filter(p => p.id !== personId);
    await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
    await syncAitMouzaTotalsToMaster(zeroTouch);
    populateAitListFilterDropdowns();
    renderAitTaxpayersListContent();
    refreshAitReportAndPersonsModalIfActive();
};

function getAitDbCircleOptions() {
    const byKey = new Map();
    const registerCircle = (preferredVal, rawEngOrUrdu) => {
        const val = String(preferredVal || '').trim();
        const alt = String(rawEngOrUrdu || '').trim();
        if (!val || isAitUnassignedText(val)) return;
        const resolvedMaster = findMatchingMasterCircleForName(val) || findMatchingMasterCircleForName(alt) || '';
        const urduName = toUrduName(resolvedMaster || val) || val;
        const engCandidate = (resolvedMaster && /^[a-z0-9\s\-_./]+$/i.test(resolvedMaster))
            ? resolvedMaster
            : (/^[a-z0-9\s\-_./]+$/i.test(alt) ? alt : (/^[a-z0-9\s\-_./]+$/i.test(val) ? val : ''));
        const key = normalizeEngKey(resolvedMaster || alt || val) || normalizeUrduMatchKey(urduName);
        if (!key) return;
        if (!byKey.has(key)) {
            byKey.set(key, {
                key,
                value: val,
                urduName,
                engName: engCandidate
            });
        } else {
            const existing = byKey.get(key);
            if (!existing.engName && engCandidate) existing.engName = engCandidate;
            if (/^[a-z0-9\s\-_./]+$/i.test(existing.value) && !/^[a-z0-9\s\-_./]+$/i.test(val)) {
                existing.value = val;
            }
        }
    };

    aitTaxpayers.forEach(p => {
        if (p && p.circle && !isAitUnassignedText(p.circle)) {
            registerCircle(p.circle, p.matchedCircle || p.circle);
        }
    });
    masterMouzas.forEach(m => {
        if (m && m.revenueCircle) {
            registerCircle(toUrduName(m.revenueCircle) || m.revenueCircle, m.revenueCircle);
        }
    });
    patwarMappings.forEach(map => {
        if (map && map.revenueCircle) {
            registerCircle(toUrduName(map.revenueCircle) || map.revenueCircle, map.revenueCircle);
        }
    });
    patwarCircles.forEach(pc => {
        if (pc && pc.revenueCircle) {
            registerCircle(toUrduName(pc.revenueCircle) || pc.revenueCircle, pc.revenueCircle);
        }
    });

    return Array.from(byKey.values()).map(item => {
        const label = (item.engName && item.engName.toLowerCase() !== item.urduName.toLowerCase())
            ? `${item.urduName} (${item.engName})`
            : (item.urduName || item.value);
        return {
            ...item,
            label,
            searchText: `${item.value} ${item.urduName} ${item.engName} ${normalizeUrduMatchKey(item.urduName)} ${normalizeEngKey(item.engName || item.value)}`.toLowerCase()
        };
    }).sort((a, b) => a.label.localeCompare(b.label, 'ur'));
}

function getAitDbMouzaOptionsForCircle(circleVal = '') {
    const rawCircle = String(circleVal !== undefined && circleVal !== null ? circleVal : (document.getElementById('aitPersonCircle')?.value || '')).trim();
    const resolvedCircle = rawCircle ? (findMatchingMasterCircleForName(rawCircle) || rawCircle) : '';
    const normCircle = normalizeEngKey(resolvedCircle);
    const urduCircle = normalizeUrduMatchKey(toUrduName(resolvedCircle) || rawCircle);

    const circleMatches = (candCircle) => {
        if (!rawCircle) return true;
        const cStr = String(candCircle || '').trim();
        if (!cStr) return false;
        const cNorm = normalizeEngKey(findMatchingMasterCircleForName(cStr) || cStr);
        if (normCircle && cNorm && cNorm === normCircle) return true;
        const cUrdu = normalizeUrduMatchKey(toUrduName(cStr) || cStr);
        if (urduCircle && cUrdu && cUrdu === urduCircle) return true;
        return scoreUrduMouzaSimilarity(cStr, rawCircle) <= 2;
    };

    const collectMouzas = (ignoreCircleFilter = false) => {
        const byKey = new Map();
        const addMouza = (circleCandidate, preferredVal, rawEngOrUrdu) => {
            if (!ignoreCircleFilter && !circleMatches(circleCandidate)) return;
            const val = String(preferredVal || '').trim();
            const alt = String(rawEngOrUrdu || '').trim();
            if (!val || isAitUnassignedText(val)) return;
            const urduName = toUrduName(val) || toUrduName(alt) || val;
            const engCandidate = /^[a-z0-9\s\-_./]+$/i.test(alt) ? alt : (/^[a-z0-9\s\-_./]+$/i.test(val) ? val : '');
            const key = normalizeUrduMatchKey(urduName) || normalizeEngKey(alt || val);
            if (!key) return;
            if (!byKey.has(key)) {
                byKey.set(key, {
                    key,
                    value: val,
                    urduName,
                    engName: engCandidate
                });
            } else {
                const existing = byKey.get(key);
                if (!existing.engName && engCandidate) existing.engName = engCandidate;
                if (/^[a-z0-9\s\-_./]+$/i.test(existing.value) && !/^[a-z0-9\s\-_./]+$/i.test(val)) {
                    existing.value = val;
                }
            }
        };

        aitTaxpayers.forEach(p => {
            if (p && p.mouza && !isAitUnassignedText(p.mouza)) {
                addMouza(p.matchedCircle || p.circle, p.mouza, p.mouza);
            }
        });
        masterMouzas.forEach(m => {
            if (m && m.village) {
                addMouza(toUrduName(m.revenueCircle) || m.revenueCircle, getMouzaUrduName(m), m.village);
            }
        });
        patwarMappings.forEach(map => {
            (map.mouzas || []).forEach(v => {
                addMouza(toUrduName(map.revenueCircle) || map.revenueCircle, toUrduName(v) || v, v);
            });
        });
        patwarCircles.forEach(pc => {
            if (pc.centralMouza) {
                addMouza(toUrduName(pc.revenueCircle) || pc.revenueCircle, toUrduName(pc.centralMouza) || pc.centralMouza, pc.centralMouza);
            }
            (pc.mouzas || []).forEach(v => {
                addMouza(toUrduName(pc.revenueCircle) || pc.revenueCircle, toUrduName(v) || v, v);
            });
        });
        return byKey;
    };

    let map = collectMouzas(false);
    if (map.size === 0 && rawCircle) {
        map = collectMouzas(true);
    }

    return Array.from(map.values()).map(item => {
        const label = (item.engName && item.engName.toLowerCase() !== item.urduName.toLowerCase())
            ? `${item.urduName} (${item.engName})`
            : (item.urduName || item.value);
        return {
            ...item,
            label,
            searchText: `${item.value} ${item.urduName} ${item.engName} ${normalizeUrduMatchKey(item.urduName)} ${normalizeEngKey(item.engName || item.value)}`.toLowerCase()
        };
    }).sort((a, b) => a.label.localeCompare(b.label, 'ur'));
}

function findMatchingDbCircleOption(rawCircle) {
    const raw = String(rawCircle || '').trim();
    if (!raw || isAitUnassignedText(raw)) return '';
    const opts = getAitDbCircleOptions();
    const resolved = findMatchingMasterCircleForName(raw) || raw;
    const nk = normalizeEngKey(resolved) || normalizeEngKey(raw);
    const uk = normalizeUrduMatchKey(toUrduName(resolved) || raw);
    const found = opts.find(o =>
        o.value === raw ||
        normalizeUrduMatchKey(o.value) === uk ||
        normalizeUrduMatchKey(o.urduName) === uk ||
        (nk && (o.key === nk || normalizeEngKey(o.engName || o.value) === nk))
    );
    return found ? found.value : '';
}

function findMatchingDbMouzaOption(rawMouza, circleVal = '') {
    const raw = String(rawMouza || '').trim();
    if (!raw || isAitUnassignedText(raw)) return '';
    const opts = getAitDbMouzaOptionsForCircle(circleVal);
    const nk = normalizeEngKey(raw);
    const uk = normalizeUrduMatchKey(toUrduName(raw) || raw);
    const found = opts.find(o =>
        o.value === raw ||
        normalizeUrduMatchKey(o.value) === uk ||
        normalizeUrduMatchKey(o.urduName) === uk ||
        (nk && normalizeEngKey(o.engName || o.value) === nk)
    );
    return found ? found.value : '';
}

function syncAitPersonCirclePickerUi() {
    const hiddenEl = document.getElementById('aitPersonCircle');
    const labelEl = document.getElementById('aitPersonCirclePickerLabel');
    if (!hiddenEl || !labelEl) return;
    const val = (hiddenEl.value || '').trim();
    if (!val) {
        labelEl.innerText = '-- سرکل منتخب کریں --';
        labelEl.classList.add('text-muted');
        return;
    }
    const opts = getAitDbCircleOptions();
    const matched = opts.find(o => o.value === val || normalizeUrduMatchKey(o.value) === normalizeUrduMatchKey(val));
    labelEl.innerText = matched ? matched.label : (toUrduName(val) || val);
    labelEl.classList.remove('text-muted');
}

function syncAitPersonMouzaPickerUi() {
    const hiddenEl = document.getElementById('aitPersonMouza');
    const labelEl = document.getElementById('aitPersonMouzaPickerLabel');
    if (!hiddenEl || !labelEl) return;
    const val = (hiddenEl.value || '').trim();
    if (!val) {
        labelEl.innerText = '-- موضع منتخب کریں --';
        labelEl.classList.add('text-muted');
        return;
    }
    const circleVal = (document.getElementById('aitPersonCircle')?.value || '').trim();
    const opts = getAitDbMouzaOptionsForCircle(circleVal);
    const matched = opts.find(o => o.value === val || normalizeUrduMatchKey(o.value) === normalizeUrduMatchKey(val));
    labelEl.innerText = matched ? matched.label : (toUrduName(val) || val);
    labelEl.classList.remove('text-muted');
}

function renderAitPersonCirclePickerList() {
    const listEl = document.getElementById('aitPersonCirclePickerList');
    if (!listEl) return;
    const curVal = (document.getElementById('aitPersonCircle')?.value || '').trim();
    const rawQuery = (document.getElementById('aitPersonCircleSearchInput')?.value || '').trim().toLowerCase();
    const urduQuery = normalizeUrduMatchKey(rawQuery);
    const opts = getAitDbCircleOptions().filter(o => {
        if (!rawQuery) return true;
        return o.searchText.includes(rawQuery) || (urduQuery && normalizeUrduMatchKey(o.label).includes(urduQuery));
    });

    if (opts.length === 0) {
        listEl.innerHTML = '<div class="p-3 text-center text-muted small fw-bold">ڈیٹا بیس میں کوئی سرکل نہیں ملا۔</div>';
        return;
    }

    listEl.innerHTML = opts.map(o => {
        const isSel = curVal && (o.value === curVal || normalizeUrduMatchKey(o.value) === normalizeUrduMatchKey(curVal));
        return `
            <div class="list-group-item wb-searchable-picker-item d-flex align-items-center justify-content-between gap-2${isSel ? ' is-selected' : ''}" data-select-ait-circle="${escHtml(o.value)}">
                <span class="fw-bold text-truncate">${escHtml(o.label)}</span>
                ${isSel ? '<span class="badge bg-success-subtle text-success border">✓</span>' : ''}
            </div>
        `;
    }).join('');
}

function renderAitPersonMouzaPickerList() {
    const listEl = document.getElementById('aitPersonMouzaPickerList');
    if (!listEl) return;
    const circleVal = (document.getElementById('aitPersonCircle')?.value || '').trim();
    const curVal = (document.getElementById('aitPersonMouza')?.value || '').trim();
    const rawQuery = (document.getElementById('aitPersonMouzaSearchInput')?.value || '').trim().toLowerCase();
    const urduQuery = normalizeUrduMatchKey(rawQuery);

    const opts = getAitDbMouzaOptionsForCircle(circleVal).filter(o => {
        if (!rawQuery) return true;
        return o.searchText.includes(rawQuery) || (urduQuery && normalizeUrduMatchKey(o.label).includes(urduQuery));
    });

    if (opts.length === 0) {
        listEl.innerHTML = '<div class="p-3 text-center text-muted small fw-bold">ڈیٹا بیس میں کوئی موضع نہیں ملا۔</div>';
        return;
    }

    listEl.innerHTML = opts.map(o => {
        const isSel = curVal && (o.value === curVal || normalizeUrduMatchKey(o.value) === normalizeUrduMatchKey(curVal));
        return `
            <div class="list-group-item wb-searchable-picker-item d-flex align-items-center justify-content-between gap-2${isSel ? ' is-selected' : ''}" data-select-ait-mouza="${escHtml(o.value)}">
                <span class="fw-bold text-truncate">${escHtml(o.label)}</span>
                ${isSel ? '<span class="badge bg-success-subtle text-success border">✓</span>' : ''}
            </div>
        `;
    }).join('');
}

function setAitPersonCircleSelection(val, options = {}) {
    const hiddenEl = document.getElementById('aitPersonCircle');
    const mouzaHiddenEl = document.getElementById('aitPersonMouza');
    const cleanVal = String(val || '').trim();
    if (hiddenEl) hiddenEl.value = cleanVal;
    syncAitPersonCirclePickerUi();

    if (mouzaHiddenEl && !options.preserveMouza) {
        const curMouza = (mouzaHiddenEl.value || '').trim();
        if (curMouza) {
            const validMouza = findMatchingDbMouzaOption(curMouza, cleanVal);
            mouzaHiddenEl.value = validMouza || '';
        }
        syncAitPersonMouzaPickerUi();
    }
    renderAitPersonCirclePickerList();
    renderAitPersonMouzaPickerList();
}

function setAitPersonMouzaSelection(val) {
    const hiddenEl = document.getElementById('aitPersonMouza');
    if (hiddenEl) hiddenEl.value = String(val || '').trim();
    syncAitPersonMouzaPickerUi();
    renderAitPersonMouzaPickerList();
}

function populateAitPersonMouzaDatalistForCircle() {
    const dlMouzas = document.getElementById('dlAitMouzas');
    if (dlMouzas) {
        const rawCircle = (document.getElementById('aitPersonCircle')?.value || '').trim();
        const mouzaOpts = getAitDbMouzaOptionsForCircle(rawCircle);
        dlMouzas.innerHTML = mouzaOpts.map(m => `<option value="${escHtml(m.value)}">`).join('');
    }
    renderAitPersonMouzaPickerList();
    syncAitPersonMouzaPickerUi();
}

function populateAitPersonDatalists() {
    const dlCircles = document.getElementById('dlAitCircles');
    if (dlCircles) {
        dlCircles.innerHTML = getAitDbCircleOptions().map(c => `<option value="${escHtml(c.value)}">`).join('');
    }
    renderAitPersonCirclePickerList();
    syncAitPersonCirclePickerUi();
    populateAitPersonMouzaDatalistForCircle();
}

function sanitizeAitUploadCardDom() {
    // Legacy card retired into #aitCompactControlsBar
}

function sanitizeAitPersonModalDom() {
    ['aitPersonRemarks'].forEach(id => {
        const el = document.getElementById(id);
        if (el) {
            el.required = false;
            const col = el.closest('[class*="col-"]');
            if (col) col.remove();
        }
    });
    const formRow = document.querySelector('#aitPersonForm .row');
    if (formRow && !document.getElementById('aitPersonAmount')) {
        const amtCol = document.createElement('div');
        amtCol.className = 'col-md-6';
        amtCol.innerHTML = `
            <label class="form-label small fw-bold">رقم / ڈیمانڈ (Amount):</label>
            <input type="number" min="0" step="1" dir="ltr" class="form-control form-control-sm fw-bold" id="aitPersonAmount" placeholder="0">
        `;
        formRow.appendChild(amtCol);
    }
    if (formRow && !document.getElementById('aitPersonStatus')) {
        const stCol = document.createElement('div');
        stCol.className = 'col-md-6';
        stCol.innerHTML = `
            <label class="form-label small fw-bold">اسٹیٹس (Status):</label>
            <select class="form-select form-select-sm fw-bold" id="aitPersonStatus">
                <option value="UNPAID">❌ بقایا (UNPAID)</option>
                <option value="PAID">✅ وصول شدہ (PAID)</option>
            </select>
        `;
        formRow.appendChild(stCol);
    }
    if (formRow && !document.getElementById('aitPersonPaymentDate')) {
        const dtCol = document.createElement('div');
        dtCol.className = 'col-md-12';
        dtCol.innerHTML = `
            <label class="form-label small fw-bold">تاریخِ وصولی (Payment Date):</label>
            <div class="d-flex flex-wrap align-items-center gap-3">
                <input type="date" dir="ltr" class="form-control form-control-sm fw-bold" id="aitPersonPaymentDate" style="max-width: 190px;">
                <div class="form-check mb-0">
                    <input class="form-check-input" type="checkbox" id="aitPersonIsPrevious">
                    <label class="form-check-label small fw-bold" for="aitPersonIsPrevious">Previous (سابقہ وصولی)</label>
                </div>
            </div>
        `;
        formRow.appendChild(dtCol);
    }
    ['aitPersonCnic', 'aitPersonPsid', 'aitPersonTaxYear', 'aitPersonType', 'aitPersonArea', 'aitPersonCaste'].forEach(id => {
        const el = document.getElementById(id);
        const col = el ? el.closest('[class*="col-"]') : null;
        if (col) col.className = 'col-md-4';
    });
    ['aitPersonAmount', 'aitPersonStatus'].forEach(id => {
        const el = document.getElementById(id);
        const col = el ? el.closest('[class*="col-"]') : null;
        if (col) col.className = 'col-md-6';
    });
    const payDtCol = document.getElementById('aitPersonPaymentDate')?.closest('[class*="col-"]');
    if (payDtCol) payDtCol.className = 'col-md-12';

    const prevChk = document.getElementById('aitPersonIsPrevious');
    const dtInp = document.getElementById('aitPersonPaymentDate');
    const stSel = document.getElementById('aitPersonStatus');
    if (prevChk && !prevChk.dataset.bound) {
        prevChk.dataset.bound = '1';
        prevChk.addEventListener('change', () => {
            if (dtInp) {
                dtInp.disabled = Boolean(prevChk.checked);
                if (prevChk.checked) dtInp.value = '';
            }
        });
    }
    if (stSel && !stSel.dataset.dateBound) {
        stSel.dataset.dateBound = '1';
        stSel.addEventListener('change', () => {
            if (stSel.value === 'PAID') {
                if (prevChk && !prevChk.checked && dtInp && !dtInp.value) {
                    dtInp.value = getLocalYMD(new Date());
                }
            } else {
                if (prevChk) prevChk.checked = false;
                if (dtInp) {
                    dtInp.disabled = false;
                    dtInp.value = '';
                }
            }
        });
    }
}

function ensureAitReportTablePersonsHeader(aitActive) {
    const headerRow = document.querySelector('#reportMainTable thead tr');
    if (!headerRow) return;
    let th = document.getElementById('thAitPersonsCol');
    if (!th) {
        th = document.createElement('th');
        th.id = 'thAitPersonsCol';
        th.className = 'col-ait-persons no-print d-none';
        th.style.width = '78px';
        th.style.whiteSpace = 'nowrap';
        th.innerText = 'کل افراد';
        const circleTh = headerRow.querySelector('th.col-circle');
        if (circleTh) {
            circleTh.insertAdjacentElement('afterend', th);
        } else {
            headerRow.appendChild(th);
        }
    }
    th.classList.toggle('d-none', !aitActive);
}

function openAddAitPersonModal(options = {}) {
    sanitizeAitPersonModalDom();
    const prefill = options && options.prefillMissing ? options.prefillMissing : null;
    const missingIdx = Number.isInteger(options?.missingIdx) ? options.missingIdx : -1;
    pendingMissingGovSourceItem = prefill || null;
    const defaultYear = (document.getElementById('reportYearSelect')?.value || '2026').trim();

    document.getElementById('aitPersonEditId').value = '';
    const missingIdxEl = document.getElementById('aitPersonMissingSourceIdx');
    if (missingIdxEl) missingIdxEl.value = String(missingIdx);

    document.getElementById('aitPersonModalTitle').innerText = prefill
        ? '➕ Missing فرد ڈیٹا بیس میں شامل کریں (موضع / سرکل منتخب کریں)'
        : '➕ اے آئی ٹی (AIT) بندہ شامل کریں';
    const fb = document.getElementById('aitPersonFeedback');
    if (fb) fb.classList.add('d-none');

    const addNextBtn = document.getElementById('btnSaveAndAddNextAitPerson');
    if (addNextBtn) addNextBtn.classList.toggle('d-none', Boolean(prefill));

    const activeCircleFilter = document.getElementById('aitListCircleFilter')?.value || 'all';
    const activeMouzaFilter = document.getElementById('aitListMouzaFilter')?.value || 'all';

    let rawInitCircle = activeCircleFilter !== 'all' ? activeCircleFilter : '';
    if (prefill && prefill.circleHint) {
        rawInitCircle = findMatchingMasterCircleForName(prefill.circleHint) || prefill.circleHint;
    }
    const matchedInitCircle = findMatchingDbCircleOption(rawInitCircle);
    const rawInitMouza = prefill
        ? (prefill.mouzaHint || '')
        : (activeMouzaFilter !== 'all' ? activeMouzaFilter : '');
    const matchedInitMouza = findMatchingDbMouzaOption(rawInitMouza, matchedInitCircle);

    closeAllWbSearchablePickers();
    const circSearchInp = document.getElementById('aitPersonCircleSearchInput');
    const mouzaSearchInp = document.getElementById('aitPersonMouzaSearchInput');
    if (circSearchInp) circSearchInp.value = '';
    if (mouzaSearchInp) mouzaSearchInp.value = '';

    setAitPersonCircleSelection(matchedInitCircle, { preserveMouza: true });
    populateAitPersonDatalists();
    setAitPersonMouzaSelection(matchedInitMouza);
    document.getElementById('aitPersonTehsil').value = 'KOT ADDU';
    document.getElementById('aitPersonName').value = prefill ? (prefill.name || '') : '';
    document.getElementById('aitPersonFatherName').value = prefill ? (prefill.fatherName || '') : '';
    document.getElementById('aitPersonCnic').value = prefill ? (prefill.cnic || prefill.cnicKey || '') : '';

    const psidEl = document.getElementById('aitPersonPsid');
    if (psidEl) psidEl.value = prefill ? (prefill.psid || '') : '';
    const taxYrEl = document.getElementById('aitPersonTaxYear');
    if (taxYrEl) taxYrEl.value = prefill ? (prefill.taxYear || defaultYear) : defaultYear;

    document.getElementById('aitPersonType').value = 'Crop';
    document.getElementById('aitPersonArea').value = '';
    document.getElementById('aitPersonCaste').value = '';
    const amtEl = document.getElementById('aitPersonAmount');
    if (amtEl) amtEl.value = prefill && Number(prefill.amount) > 0 ? String(Math.round(Number(prefill.amount))) : '';
    const stEl = document.getElementById('aitPersonStatus');
    const initStatus = prefill ? (prefill.paymentStatus === 'PAID' ? 'PAID' : 'UNPAID') : 'UNPAID';
    if (stEl) stEl.value = initStatus;

    const dtEl = document.getElementById('aitPersonPaymentDate');
    const prevChk = document.getElementById('aitPersonIsPrevious');
    const prefillDate = prefill ? normalizeAitStoredPaymentDate(prefill.paymentDate) : '';
    if (prevChk && dtEl) {
        if (initStatus === 'PAID' && prefillDate === 'PREVIOUS') {
            prevChk.checked = true;
            dtEl.value = '';
            dtEl.disabled = true;
        } else {
            prevChk.checked = false;
            dtEl.disabled = false;
            dtEl.value = initStatus === 'PAID' ? (prefillDate || getLocalYMD(new Date())) : '';
        }
    }

    const modalEl = document.getElementById('aitPersonModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        showStackedBootstrapModal(modalEl);
    }
}

function showStackedBootstrapModal(modalEl) {
    if (!modalEl || !window.bootstrap || !window.bootstrap.Modal) return;
    const openCount = document.querySelectorAll('.modal.show').length;
    if (openCount > 0) {
        modalEl.style.zIndex = String(1065 + openCount * 10);
    }
    const inst = window.bootstrap.Modal.getOrCreateInstance(modalEl);
    inst.show();
    if (openCount > 0) {
        setTimeout(() => {
            const backdrops = document.querySelectorAll('.modal-backdrop');
            if (backdrops.length > 1) {
                backdrops[backdrops.length - 1].style.zIndex = String(1060 + openCount * 10);
            }
        }, 20);
    }
}

window.openEditAitPersonModal = (encodedId) => {
    sanitizeAitPersonModalDom();
    const personId = decodeURIComponent(encodedId || '');
    const person = aitTaxpayers.find(p => p.id === personId);
    if (!person) return;

    const defaultYear = (document.getElementById('reportYearSelect')?.value || '2026').trim();
    pendingMissingGovSourceItem = null;
    document.getElementById('aitPersonEditId').value = person.id;
    const missingIdxEl = document.getElementById('aitPersonMissingSourceIdx');
    if (missingIdxEl) missingIdxEl.value = '-1';
    document.getElementById('aitPersonModalTitle').innerText = '✏️ اے آئی ٹی (AIT) ریکارڈ میں ترمیم';
    const fb = document.getElementById('aitPersonFeedback');
    if (fb) fb.classList.add('d-none');

    const addNextBtn = document.getElementById('btnSaveAndAddNextAitPerson');
    if (addNextBtn) addNextBtn.classList.add('d-none');

    closeAllWbSearchablePickers();
    const circSearchInp = document.getElementById('aitPersonCircleSearchInput');
    const mouzaSearchInp = document.getElementById('aitPersonMouzaSearchInput');
    if (circSearchInp) circSearchInp.value = '';
    if (mouzaSearchInp) mouzaSearchInp.value = '';

    const matchedEditCircle = findMatchingDbCircleOption(person.circle || '') || (person.circle || '');
    const matchedEditMouza = findMatchingDbMouzaOption(person.mouza || '', matchedEditCircle) || (person.mouza || '');
    setAitPersonCircleSelection(matchedEditCircle, { preserveMouza: true });
    populateAitPersonDatalists();
    setAitPersonMouzaSelection(matchedEditMouza);
    document.getElementById('aitPersonTehsil').value = person.tehsil || 'KOT ADDU';
    document.getElementById('aitPersonName').value = person.name || '';
    document.getElementById('aitPersonFatherName').value = person.fatherName || '';
    document.getElementById('aitPersonCnic').value = person.cnic || '';
    const psidEl = document.getElementById('aitPersonPsid');
    if (psidEl) psidEl.value = isRealPsidValue(person.psid) ? normalizePsidKey(person.psid) : (person.psid || '');
    const taxYrEl = document.getElementById('aitPersonTaxYear');
    if (taxYrEl) taxYrEl.value = person.taxYear || defaultYear;
    document.getElementById('aitPersonType').value = person.type || '';
    document.getElementById('aitPersonArea').value = person.area || '';
    document.getElementById('aitPersonCaste').value = person.caste || '';
    const amtEl = document.getElementById('aitPersonAmount');
    if (amtEl) amtEl.value = String(Number(person.amount) || 0);
    const stEl = document.getElementById('aitPersonStatus');
    if (stEl) stEl.value = getAitPersonStatus(person);

    const storedDt = normalizeAitStoredPaymentDate(person.paymentDate);
    const dtEl = document.getElementById('aitPersonPaymentDate');
    const prevChk = document.getElementById('aitPersonIsPrevious');
    if (prevChk && dtEl) {
        if (storedDt === 'PREVIOUS') {
            prevChk.checked = true;
            dtEl.value = '';
            dtEl.disabled = true;
        } else {
            prevChk.checked = false;
            dtEl.disabled = false;
            dtEl.value = storedDt || '';
        }
    }

    const modalEl = document.getElementById('aitPersonModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        showStackedBootstrapModal(modalEl);
    }
};

async function handleSaveAitPerson(keepOpen = false) {
    const editId = (document.getElementById('aitPersonEditId')?.value || '').trim();
    const missingIdx = parseInt(document.getElementById('aitPersonMissingSourceIdx')?.value || '-1', 10);
    const rawCircleInput = (document.getElementById('aitPersonCircle')?.value || '').trim();
    const rawMouzaInput = (document.getElementById('aitPersonMouza')?.value || '').trim();
    const circle = findMatchingDbCircleOption(rawCircleInput);
    const mouza = circle ? findMatchingDbMouzaOption(rawMouzaInput, circle) : '';
    const tehsil = (document.getElementById('aitPersonTehsil')?.value || '').trim();
    const name = (document.getElementById('aitPersonName')?.value || '').trim();
    const fatherName = (document.getElementById('aitPersonFatherName')?.value || '').trim();
    const cnic = cleanAitDigitIdText(document.getElementById('aitPersonCnic')?.value || '');
    const rawPsidVal = (document.getElementById('aitPersonPsid')?.value || '').trim();
    const psid = isRealPsidValue(rawPsidVal) ? normalizePsidKey(rawPsidVal) : '';
    const yr = (document.getElementById('reportYearSelect')?.value || '2026').trim();
    const taxYear = (document.getElementById('aitPersonTaxYear')?.value || '').trim() || yr;
    const type = (document.getElementById('aitPersonType')?.value || '').trim();
    const area = (document.getElementById('aitPersonArea')?.value || '').trim();
    const caste = (document.getElementById('aitPersonCaste')?.value || '').trim();
    const rawAmt = document.getElementById('aitPersonAmount')?.value;
    const amount = Math.max(0, parseExcelAmount(rawAmt || 0));
    const paymentStatus = (document.getElementById('aitPersonStatus')?.value || 'UNPAID').toUpperCase() === 'PAID' ? 'PAID' : 'UNPAID';
    const isPrevChecked = Boolean(document.getElementById('aitPersonIsPrevious')?.checked);
    const inputIsoDate = normalizeAitGovDateToIso(document.getElementById('aitPersonPaymentDate')?.value || '');

    if (!circle || !mouza || !name) {
        return alert("براہ کرم ڈیٹا بیس فہرست سے قانون گوئی/سرکل اور موضع منتخب کریں، اور نام درج کریں!");
    }

    const sourceMissingItem = pendingMissingGovSourceItem
        || ((missingIdx >= 0 && Array.isArray(aitMissingFromDbList)) ? (aitMissingFromDbList[missingIdx] || null) : null);
    const isFromMissingFlow = Boolean(sourceMissingItem) || missingIdx >= 0;
    pendingMissingGovSourceItem = null;
    const sourceGovKey = sourceMissingItem ? getAitGovRowDismissKey(sourceMissingItem) : '';
    if (sourceGovKey) {
        if (!aitGovSyncSnapshot || typeof aitGovSyncSnapshot !== 'object') {
            aitGovSyncSnapshot = { paidChallans: [], missingChallans: [], extraChallans: [] };
        }
        const curDismissed = Array.isArray(aitGovSyncSnapshot.dismissedMissingKeys)
            ? aitGovSyncSnapshot.dismissedMissingKeys
            : [];
        if (!curDismissed.includes(sourceGovKey)) {
            aitGovSyncSnapshot.dismissedMissingKeys = [...curDismissed, sourceGovKey];
        }
    }

    const resolveCache = new Map();
    const todayKey = getLocalYMD(new Date());
    let savedPerson = null;
    if (editId) {
        const idx = aitTaxpayers.findIndex(p => p.id === editId);
        if (idx >= 0) {
            const prevPerson = aitTaxpayers[idx];
            const wasPaid = getAitPersonStatus(prevPerson) === 'PAID';
            const prevStoredDate = normalizeAitStoredPaymentDate(prevPerson.paymentDate);
            const prevIsoDate = normalizeAitGovDateToIso(prevStoredDate);
            const prevAmt = Math.round(Number(prevPerson.amount) || 0);

            let nextPaymentDate = '';
            if (paymentStatus === 'PAID') {
                if (isPrevChecked) {
                    nextPaymentDate = 'PREVIOUS';
                } else if (inputIsoDate) {
                    nextPaymentDate = inputIsoDate;
                } else if (wasPaid && prevStoredDate) {
                    nextPaymentDate = prevStoredDate;
                } else {
                    nextPaymentDate = todayKey;
                }
            }

            if (wasPaid && prevIsoDate && prevIsoDate !== nextPaymentDate && prevAmt > 0) {
                const oldCanonC = resolveAitTaxpayerCircleForLedger(prevPerson, resolveCache);
                if (oldCanonC) {
                    const oldLKey = makeLedgerKey(oldCanonC, yr, 'all', 'ait');
                    if (dailyRecoveryLedger[oldLKey] && dailyRecoveryLedger[oldLKey][prevIsoDate] !== undefined) {
                        const rem = Math.max(0, (Number(dailyRecoveryLedger[oldLKey][prevIsoDate]) || 0) - prevAmt);
                        if (rem > 0) dailyRecoveryLedger[oldLKey][prevIsoDate] = rem;
                        else delete dailyRecoveryLedger[oldLKey][prevIsoDate];
                    }
                }
            }

            aitTaxpayers[idx] = {
                ...prevPerson,
                circle, mouza, tehsil, name, fatherName, cnic, psid, taxYear, type, area, caste, amount, paymentStatus,
                paymentDate: nextPaymentDate,
                matchLocked: false
            };
            savedPerson = aitTaxpayers[idx];
        }
    } else {
        const newPayDate = paymentStatus === 'PAID'
            ? (isPrevChecked ? 'PREVIOUS' : (inputIsoDate || todayKey))
            : '';
        savedPerson = {
            id: `aitp_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`,
            srNo: '',
            circle, mouza, tehsil, name, fatherName, cnic, psid, taxYear, type, area, caste, amount, paymentStatus,
            paymentDate: newPayDate,
            remarks: isFromMissingFlow ? 'گورنمنٹ لسٹ سے شامل کردہ' : '',
            ...(sourceGovKey ? { sourceGovKey } : {}),
            matchLocked: false
        };
        aitTaxpayers.push(savedPerson);
    }

    if (savedPerson) {
        resolveAitTaxpayerLinks([savedPerson]);
    }
    const ledgerUpdated = reconcileAitDailyLedgerFromTaxpayers();

    // Update Missing list, local cache, badges, and UI IMMEDIATELY before slow cloud writes
    if (activeUid) {
        saveUserCache(activeUid, 'taxpayers', aitTaxpayers, 'ait');
        saveUserCache(activeUid, 'daily_ledger', dailyRecoveryLedger, 'ait');
        if (aitGovSyncSnapshot) saveUserCache(activeUid, 'ait_gov_snapshot', aitGovSyncSnapshot, 'ait');
    }
    updateAitTaxpayersBadges();
    renderAitModalIfOpen();
    if (document.getElementById('aitMissingFromGovModal')?.classList.contains('show')) {
        renderAitMissingFromGovTable();
    }
    if (typeof renderAitReconciliationAndDuplicatePanels === 'function') {
        renderAitReconciliationAndDuplicatePanels();
    }
    refreshAitReportAndPersonsModalIfActive();
    refreshActiveReportOrStatementIfVisible();
    if (document.getElementById('dailyLedgerModal')?.classList.contains('show')) {
        renderDailyLedgerTable();
    }

    if (keepOpen && !editId && !isFromMissingFlow) {
        const fb = document.getElementById('aitPersonFeedback');
        if (fb) {
            fb.innerText = `✅ "${name}" محفوظ ہو گیا! اب اگلا بندہ درج کریں۔`;
            fb.classList.remove('d-none');
        }
        document.getElementById('aitPersonName').value = '';
        document.getElementById('aitPersonFatherName').value = '';
        document.getElementById('aitPersonCnic').value = '';
        const psidEl = document.getElementById('aitPersonPsid');
        if (psidEl) psidEl.value = '';
        document.getElementById('aitPersonArea').value = '';
        document.getElementById('aitPersonCaste').value = '';
        const amtEl = document.getElementById('aitPersonAmount');
        if (amtEl) amtEl.value = '';
        const stEl = document.getElementById('aitPersonStatus');
        if (stEl) stEl.value = 'UNPAID';
        const dtEl = document.getElementById('aitPersonPaymentDate');
        if (dtEl) {
            dtEl.value = '';
            dtEl.disabled = false;
        }
        const prevChk = document.getElementById('aitPersonIsPrevious');
        if (prevChk) prevChk.checked = false;
        document.getElementById('aitPersonName').focus();
    } else {
        const modalEl = document.getElementById('aitPersonModal');
        if (modalEl && window.bootstrap && window.bootstrap.Modal) {
            window.bootstrap.Modal.getOrCreateInstance(modalEl).hide();
        }
    }

    await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
    await syncAitMouzaTotalsToMaster([], { skipReportRefresh: true });
    if (ledgerUpdated || activeUid || isFromMissingFlow) {
        schedulePortalStateSync();
    }
}

const _urduMatchCache = new Map();
const _urduPhoneticCache = new Map();
const _urduModifierCache = new Map();

function normalizeUrduMatchKey(str) {
    const raw = String(str || '');
    if (_urduMatchCache.has(raw)) return _urduMatchCache.get(raw);
    const res = raw
        .replace(/[\u200B-\u200F\u202A-\u202E\uFEFF]/g, '')
        .replace(/[\u064B-\u065F\u0670\u06D6-\u06ED]/g, '')
        .replace(/\u0640/g, '')
        .replace(/[آأإٱٲٳ]/g, 'ا')
        .replace(/[يئى]/g, 'ی')
        .replace(/[ك]/g, 'ک')
        .replace(/ہ|ھ|ة|ه|ۂ/g, 'ہ')
        .replace(/ؤ/g, 'و')
        .replace(/پتی|پٹی/g, 'پتی')
        .replace(/^(موضع|mouza|mauza|moza)\s+/i, '')
        .replace(/\s+/g, ' ')
        .trim()
        .toLowerCase();
    if (_urduMatchCache.size > 4000) _urduMatchCache.clear();
    _urduMatchCache.set(raw, res);
    return res;
}

const _numberSigCache = new Map();

function normalizeRomanAndDigitsForMatch(str) {
    let s = String(str || '')
        .replace(/[\u06F0-\u06F9]/g, ch => String(ch.charCodeAt(0) - 0x06F0))
        .replace(/[\u0660-\u0669]/g, ch => String(ch.charCodeAt(0) - 0x0660));
    const romanMap = { i: '1', ii: '2', iii: '3', iv: '4', v: '5', vi: '6', vii: '7', viii: '8', ix: '9', x: '10' };
    s = s.replace(/(^|[\s\-_/.,،()\[\]])(viii|vii|vi|iv|iii|ii|ix|i|x|v)(?=$|[\s\-_/.,،()\[\]])/gi, (m, p1, rom) => {
        const mapped = romanMap[rom.toLowerCase()];
        return mapped ? `${p1}${mapped}` : m;
    });
    const ordPairs = [
        ['awwal', '1'], ['awal', '1'], ['اول', '1'],
        ['doem', '2'], ['doam', '2'], ['dom', '2'], ['دوئم', '2'], ['دویم', '2'], ['دوم', '2'],
        ['soem', '3'], ['سوئم', '3'], ['سویم', '3'], ['سوم', '3'],
        ['chaharum', '4'], ['چہارم', '4'],
        ['panjam', '5'], ['پنجم', '5']
    ];
    ordPairs.forEach(([w, d]) => {
        const re = new RegExp(`(^|[\\s\\-_/.,،()\\[\\]])${w}(?=$|[\\s\\-_/.,،()\\[\\]])`, 'gi');
        s = s.replace(re, `$1${d}`);
    });
    return s;
}

function extractNumberSignature(str) {
    const raw = String(str || '').trim();
    if (!raw) return '';
    if (_numberSigCache.has(raw)) return _numberSigCache.get(raw);
    const norm = normalizeRomanAndDigitsForMatch(raw);
    const nums = norm.match(/\d+/g);
    const res = nums ? nums.map(n => String(parseInt(n, 10))).join('|') : '';
    if (_numberSigCache.size > 4000) _numberSigCache.clear();
    _numberSigCache.set(raw, res);
    return res;
}

function normalizeUrduPhoneticKey(str, stripAspirationHeh = false) {
    const norm = normalizeUrduMatchKey(str);
    const cacheKey = (stripAspirationHeh ? '1:' : '0:') + norm;
    if (_urduPhoneticCache.has(cacheKey)) return _urduPhoneticCache.get(cacheKey);
    let s = norm
        .replace(/[ٹتط]/g, 'ت')
        .replace(/[ڑر]/g, 'ر')
        .replace(/[ذزضظ]/g, 'ز')
        .replace(/[ثسص]/g, 'س')
        .replace(/[قک]/g, 'ک')
        .replace(/[ےی]/g, 'ی')
        .replace(/ع/g, 'ا')
        .replace(/(\S)ہ(?=\s|$)/g, '$1ا');
    if (stripAspirationHeh) {
        s = s.replace(/(\S)ہ+/g, '$1');
    }
    const res = s.replace(/\s+/g, ' ').trim();
    if (_urduPhoneticCache.size > 4000) _urduPhoneticCache.clear();
    _urduPhoneticCache.set(cacheKey, res);
    return res;
}

function extractMouzaModifiers(normStr) {
    const key = String(normStr || '');
    if (_urduModifierCache.has(key)) return _urduModifierCache.get(key);
    const tokens = normalizeUrduPhoneticKey(key)
        .replace(/[()،,;.\-_]/g, ' ')
        .split(/\s+/)
        .filter(Boolean);
    const mods = [];
    for (let i = 0; i < tokens.length; i++) {
        const t = tokens[i];
        const next = tokens[i + 1] || '';
        if ((t === 'غیر' || t === 'ghair' || t === 'gair') && (next === 'مستکل' || next === 'mustaqil' || next === 'mustakil')) {
            mods.push('غیرمستقل');
            i++;
            continue;
        }
        if (t === 'مستکل' || t === 'mustaqil' || t === 'mustakil') { mods.push('مستقل'); continue; }
        if (t === 'رکہ' || t === 'رک' || t === 'rakh') { mods.push('رکھ'); continue; }
        if (t === 'شرکی' || t === 'مشرکی' || t === 'sharqi' || t === 'sharki') { mods.push('شرقی'); continue; }
        if (t === 'غربی' || t === 'مغربی' || t === 'gharbi' || t === 'garbi') { mods.push('غربی'); continue; }
        if (t === 'شمالی' || t === 'shumali') { mods.push('شمالی'); continue; }
        if (t === 'جنوبی' || t === 'janobi' || t === 'janubi') { mods.push('جنوبی'); continue; }
        if (t === 'درمیانی' || t === 'darmiyani') { mods.push('درمیانی'); continue; }
        if (t === 'اول' || t === 'awwal' || t === 'awal' || t === '1' || t === 'i') { mods.push('اول'); continue; }
        if (t === 'دویم' || t === 'دوم' || t === 'doem' || t === 'doam' || t === 'dom' || t === '2' || t === 'ii') { mods.push('دوئم'); continue; }
        if (t === 'سویم' || t === 'سوم' || t === 'soem' || t === '3' || t === 'iii') { mods.push('سوئم'); continue; }
        if (t === 'چہارم' || t === '4' || t === 'iv') { mods.push('چہارم'); continue; }
        if (t === 'کلان' || t === 'کلاں' || t === 'kalan') { mods.push('کلاں'); continue; }
        if (t === 'خورد' || t === 'khurd') { mods.push('خورد'); continue; }
        if (t === 'چک' || t === 'chak') { mods.push('چک'); continue; }
    }
    const res = mods.sort().join('|');
    if (_urduModifierCache.size > 4000) _urduModifierCache.clear();
    _urduModifierCache.set(key, res);
    return res;
}

function urduLevenshteinDistance(a, b) {
    const la = a.length;
    const lb = b.length;
    if (la === 0) return lb;
    if (lb === 0) return la;
    const prev = new Array(lb + 1);
    const curr = new Array(lb + 1);
    for (let j = 0; j <= lb; j++) prev[j] = j;
    for (let i = 1; i <= la; i++) {
        curr[0] = i;
        const ca = a.charCodeAt(i - 1);
        for (let j = 1; j <= lb; j++) {
            const cost = ca === b.charCodeAt(j - 1) ? 0 : 1;
            curr[j] = Math.min(prev[j] + 1, curr[j - 1] + 1, prev[j - 1] + cost);
        }
        for (let j = 0; j <= lb; j++) prev[j] = curr[j];
    }
    return prev[lb];
}

function getSingleInsertedChar(longer, shorter) {
    if (longer.length !== shorter.length + 1) return null;
    let i = 0, j = 0, skipped = null;
    while (i < longer.length && j < shorter.length) {
        if (longer.charCodeAt(i) === shorter.charCodeAt(j)) {
            i++;
            j++;
        } else if (skipped === null) {
            skipped = longer[i];
            i++;
        } else {
            return null;
        }
    }
    if (skipped === null && i < longer.length) skipped = longer[i];
    return skipped;
}

const URDU_SOFT_NASAL_CHARS = new Set(['ن', 'ں', 'ا', 'و', 'ی', 'ہ']);

function scoreUrduMouzaSimilarity(candA, candB) {
    if (!candA || !candB) return Infinity;
    const engA = normalizeEngKey(candA);
    const engB = normalizeEngKey(candB);
    if (!engA || !engB) return Infinity;
    if (engA === engB || stripMouzaPrefix(candA) === stripMouzaPrefix(candB)) return 0;

    const uA = normalizeUrduMatchKey(candA);
    const uB = normalizeUrduMatchKey(candB);
    if (!uA || !uB) return Infinity;
    if (uA === uB) return 1;

    // Strict numeric / Roman / ordinal check (prevents 1 vs 2, I vs II, ML/150 vs ML/151)
    if (extractNumberSignature(candA) !== extractNumberSignature(candB)) return Infinity;

    // Require distinguishing modifiers (رکھ, مستقل/غیر مستقل, شرقی/غربی, اول/دوئم, etc.) to match
    if (extractMouzaModifiers(uA) !== extractMouzaModifiers(uB)) return Infinity;

    const pa = normalizeUrduPhoneticKey(uA, false);
    const pb = normalizeUrduPhoneticKey(uB, false);
    const paNoSpace = pa.replace(/\s+/g, '');
    const pbNoSpace = pb.replace(/\s+/g, '');
    if (pa === pb || paNoSpace === pbNoSpace) return 2;

    const paH = normalizeUrduPhoneticKey(uA, true);
    const pbH = normalizeUrduPhoneticKey(uB, true);
    const paHNoSpace = paH.replace(/\s+/g, '');
    const pbHNoSpace = pbH.replace(/\s+/g, '');
    if (Math.min(paHNoSpace.length, pbHNoSpace.length) >= 4 && (paH === pbH || paHNoSpace === pbHNoSpace)) {
        return 2.5;
    }

    const minLen = Math.min(paNoSpace.length, pbNoSpace.length);
    const maxLen = Math.max(paNoSpace.length, pbNoSpace.length);
    if (minLen >= 5 && maxLen - minLen === 1) {
        const longer = paNoSpace.length > pbNoSpace.length ? paNoSpace : pbNoSpace;
        const shorter = paNoSpace.length > pbNoSpace.length ? pbNoSpace : paNoSpace;
        const diffChar = getSingleInsertedChar(longer, shorter);
        if (diffChar !== null && (URDU_SOFT_NASAL_CHARS.has(diffChar) || minLen >= 7)) {
            return 3;
        }
    }

    if (minLen >= 6 && maxLen - minLen <= 2) {
        const dist = urduLevenshteinDistance(paNoSpace, pbNoSpace);
        if (dist === 1) return 3.5;
        if (dist === 2 && minLen >= 10) return 4;
    }

    return Infinity;
}

function createAitCircleMatchContext(revenueCircle, prefilteredCircleMasters = null, prefilteredCircleMappings = null) {
    const normC = normalizeEngKey(revenueCircle);
    const targetCircleCandidateSet = new Set();
    if (revenueCircle) targetCircleCandidateSet.add(revenueCircle);
    const urduC = toUrduName(revenueCircle);
    if (urduC) targetCircleCandidateSet.add(urduC);

    const otherCircleCandidateSet = new Set();
    const seenOtherCircleKeys = new Set();
    const circleMasters = prefilteredCircleMasters || masterMouzas.filter(m => normalizeEngKey(m.revenueCircle) === normC);

    circleMasters.forEach(m => {
        if (m.revenueCircleUrdu) targetCircleCandidateSet.add(m.revenueCircleUrdu);
    });

    masterMouzas.forEach(m => {
        const mc = normalizeEngKey(m.revenueCircle);
        if (!mc || mc === normC) return;
        const key = `${mc}___${m.revenueCircleUrdu || ''}`;
        if (seenOtherCircleKeys.has(key)) return;
        seenOtherCircleKeys.add(key);
        if (m.revenueCircle) {
            otherCircleCandidateSet.add(m.revenueCircle);
            const u = toUrduName(m.revenueCircle);
            if (u) otherCircleCandidateSet.add(u);
        }
        if (m.revenueCircleUrdu) otherCircleCandidateSet.add(m.revenueCircleUrdu);
    });

    const circleMouzaCandidateSet = new Set();
    circleMasters.forEach(m => {
        if (m.village) {
            circleMouzaCandidateSet.add(m.village);
            const u = toUrduName(m.village);
            if (u) circleMouzaCandidateSet.add(u);
        }
        if (m.urduName) circleMouzaCandidateSet.add(m.urduName);
    });
    const circleMaps = prefilteredCircleMappings || patwarMappings.filter(map => normalizeEngKey(map.revenueCircle) === normC);
    circleMaps.forEach(map => {
        (map.mouzas || []).forEach(v => {
            if (!v) return;
            circleMouzaCandidateSet.add(v);
            const u = toUrduName(v);
            if (u) circleMouzaCandidateSet.add(u);
        });
    });

    return {
        revenueCircle,
        normRevenueCircle: normC,
        targetCircleCandidates: Array.from(targetCircleCandidateSet),
        otherCircleCandidates: Array.from(otherCircleCandidateSet),
        circleMouzaCandidates: Array.from(circleMouzaCandidateSet),
        circleMatchCache: new Map(),
        bestInCircleCache: new Map(),
        mouzaPairCache: new Map()
    };
}

function doesAitCircleMatch(personCircle, ctx, extraCircleUrdu = '') {
    const pCircle = String(personCircle || '').trim();
    if (!pCircle || pCircle === 'غیر متعین سرکل') return true;
    const cacheKey = extraCircleUrdu ? `${pCircle}___${extraCircleUrdu}` : pCircle;
    if (ctx.circleMatchCache.has(cacheKey)) {
        return ctx.circleMatchCache.get(cacheKey);
    }

    let matched = false;
    for (let i = 0; i < ctx.targetCircleCandidates.length; i++) {
        if (scoreUrduMouzaSimilarity(ctx.targetCircleCandidates[i], pCircle) <= 2.5) {
            matched = true;
            break;
        }
    }
    if (!matched && extraCircleUrdu) {
        if (scoreUrduMouzaSimilarity(extraCircleUrdu, pCircle) <= 2.5) {
            matched = true;
        }
    }
    if (!matched) {
        let otherExists = false;
        for (let i = 0; i < ctx.otherCircleCandidates.length; i++) {
            if (scoreUrduMouzaSimilarity(ctx.otherCircleCandidates[i], pCircle) <= 2.5) {
                otherExists = true;
                break;
            }
        }
        matched = !otherExists;
    }

    ctx.circleMatchCache.set(cacheKey, matched);
    return matched;
}

function getBestCircleMouzaScoreInCircle(circleName, personMouza, ctx = null) {
    if (ctx) {
        const key = String(personMouza || '');
        if (ctx.bestInCircleCache.has(key)) return ctx.bestInCircleCache.get(key);
        let best = Infinity;
        const cands = ctx.circleMouzaCandidates;
        for (let i = 0; i < cands.length; i++) {
            const sc = scoreUrduMouzaSimilarity(personMouza, cands[i]);
            if (sc < best) best = sc;
        }
        ctx.bestInCircleCache.set(key, best);
        return best;
    }
    const normC = normalizeEngKey(circleName);
    let best = Infinity;
    const consider = (candidates) => {
        for (let i = 0; i < candidates.length; i++) {
            const c = candidates[i];
            if (!c) continue;
            const sc = scoreUrduMouzaSimilarity(personMouza, c);
            if (sc < best) best = sc;
        }
    };
    masterMouzas.forEach(m => {
        if (normalizeEngKey(m.revenueCircle) !== normC) return;
        consider([m.village, toUrduName(m.village), m.urduName]);
    });
    patwarMappings.forEach(map => {
        if (normalizeEngKey(map.revenueCircle) !== normC) return;
        (map.mouzas || []).forEach(v => {
            consider([v, toUrduName(v)]);
        });
    });
    return best;
}

function buildMasterLookupContext(targetYear) {
    const yearStr = String(targetYear || '2026').trim();
    const annotatedAll = masterMouzas.map(m => ({
        m,
        yearStr: String(m.year || '2026').trim(),
        normCircle: normalizeEngKey(m.revenueCircle),
        circleUrdu: toUrduName(m.revenueCircle),
        circleCustomUrdu: m.revenueCircleUrdu || '',
        mouzaUrdu: getMouzaUrduName(m)
    }));
    const annotatedSameYear = annotatedAll.filter(a => a.yearStr === yearStr);
    return { yearStr, annotatedAll, annotatedSameYear };
}

function findMasterRecordForAitMouza(aitCircle, aitMouza, targetYear, lookupCtx = null) {
    const ctx = lookupCtx || buildMasterLookupContext(targetYear);
    const normAitC = normalizeEngKey(aitCircle);
    const hasCircleFilter = Boolean(aitCircle && aitCircle !== 'غیر متعین سرکل');

    const matchCircleExact = (a) => {
        if (!hasCircleFilter) return true;
        if (a.normCircle === normAitC) return true;
        return Math.min(
            scoreUrduMouzaSimilarity(aitCircle, a.circleUrdu),
            a.circleCustomUrdu ? scoreUrduMouzaSimilarity(aitCircle, a.circleCustomUrdu) : Infinity
        ) <= 2.5;
    };
    const scoreMouza = (a) => Math.min(
        scoreUrduMouzaSimilarity(aitMouza, a.m.village),
        scoreUrduMouzaSimilarity(aitMouza, a.mouzaUrdu)
    );

    const pickBest = (records, maxAllowedScore) => {
        let bestRec = null;
        let bestScore = Infinity;
        for (let i = 0; i < records.length; i++) {
            const a = records[i];
            const sc = scoreMouza(a);
            if (sc <= maxAllowedScore && sc < bestScore) {
                bestScore = sc;
                bestRec = a.m;
            }
        }
        return bestRec;
    };

    const sameYearCircleRecords = ctx.annotatedSameYear.filter(matchCircleExact);
    let found = pickBest(sameYearCircleRecords, 1) || pickBest(sameYearCircleRecords, 4);
    if (found) return found;

    // Fallback: clone base mouza from another year if it exists
    const allCircleRecords = ctx.annotatedAll.filter(matchCircleExact);
    let base = pickBest(allCircleRecords, 1) || pickBest(allCircleRecords, 4);
    if (!base && hasCircleFilter) {
        const mouzaCandidates = ctx.annotatedAll.filter(a => scoreMouza(a) <= 1);
        const uniqueCircleKeys = new Set(mouzaCandidates.map(a => a.normCircle));
        if (uniqueCircleKeys.size === 1) {
            base = mouzaCandidates[0].m;
        }
    }
    if (base) {
        const normBaseC = normalizeEngKey(base.revenueCircle);
        const normBaseV = normalizeEngKey(base.village);
        const existingTarget = ctx.annotatedSameYear.find(a =>
            a.normCircle === normBaseC && normalizeEngKey(a.m.village) === normBaseV
        );
        if (existingTarget) return existingTarget.m;
        const cloned = {
            division: base.division || "Kotadu",
            district: base.district || "Muzaffargarh",
            tehsil: base.tehsil || "Kot Adu",
            wasilBaki: base.wasilBaki || "wbnkotaddu",
            revenueCircle: base.revenueCircle,
            village: base.village,
            ...(base.urduName ? { urduName: base.urduName } : {}),
            ...(base.revenueCircleUrdu ? { revenueCircleUrdu: base.revenueCircleUrdu } : {}),
            totalDemand: 0,
            paidAmount: 0,
            unpaidAmount: 0,
            year: ctx.yearStr,
            season: base.season || "Kharif",
            recoveryMode: 'ait'
        };
        masterMouzas.push(cloned);
        const ann = {
            m: cloned,
            yearStr: ctx.yearStr,
            normCircle: normBaseC,
            circleUrdu: toUrduName(cloned.revenueCircle),
            circleCustomUrdu: cloned.revenueCircleUrdu || '',
            mouzaUrdu: getMouzaUrduName(cloned)
        };
        ctx.annotatedAll.push(ann);
        ctx.annotatedSameYear.push(ann);
        return cloned;
    }

    return null;
}

function resolveAitTaxpayerLinks(recordsToResolve) {
    if (!Array.isArray(recordsToResolve) || recordsToResolve.length === 0) return 0;
    if (masterMouzas.length === 0 && patwarMappings.length === 0) return 0;

    const circleEntriesMap = new Map();

    const ensureCircleEntry = (rawCircle) => {
        const normC = normalizeEngKey(rawCircle);
        if (!normC) return null;
        if (!circleEntriesMap.has(normC)) {
            const candSet = new Set([rawCircle]);
            const u = toUrduName(rawCircle);
            if (u) candSet.add(u);
            circleEntriesMap.set(normC, {
                canonicalCircle: rawCircle,
                normCircle: normC,
                circleCandidates: candSet,
                mouzaMap: new Map()
            });
        }
        return circleEntriesMap.get(normC);
    };

    const addMouzaToCircleEntry = (cEntry, rawMouza, extraUrdu = '') => {
        if (!cEntry || !rawMouza) return;
        const normM = normalizeEngKey(rawMouza);
        const stripM = stripMouzaPrefix(rawMouza);
        if (!normM) return;
        let mEntry = cEntry.mouzaMap.get(normM) || (stripM ? cEntry.mouzaMap.get(stripM) : null);
        if (!mEntry) {
            mEntry = {
                normKey: normM,
                strippedKey: stripM || normM,
                keysSet: new Set([normM]),
                candidates: new Set()
            };
            cEntry.mouzaMap.set(normM, mEntry);
            if (stripM && stripM !== normM) {
                mEntry.keysSet.add(stripM);
                cEntry.mouzaMap.set(stripM, mEntry);
            }
        } else {
            mEntry.keysSet.add(normM);
            if (stripM) mEntry.keysSet.add(stripM);
        }
        mEntry.candidates.add(rawMouza);
        const u = toUrduName(rawMouza);
        if (u) mEntry.candidates.add(u);
        if (extraUrdu) mEntry.candidates.add(extraUrdu);
    };

    patwarMappings.forEach(map => {
        if (!map || !map.revenueCircle) return;
        const cEntry = ensureCircleEntry(map.revenueCircle);
        if (!cEntry) return;
        (map.mouzas || []).forEach(v => {
            if (v) addMouzaToCircleEntry(cEntry, v, '');
        });
    });

    masterMouzas.forEach(m => {
        if (!m || !m.revenueCircle) return;
        const cEntry = ensureCircleEntry(m.revenueCircle);
        if (!cEntry) return;
        if (m.revenueCircleUrdu) cEntry.circleCandidates.add(m.revenueCircleUrdu);
        if (m.village) addMouzaToCircleEntry(cEntry, m.village, m.urduName || '');
    });

    const circleEntries = Array.from(circleEntriesMap.values()).map(ce => {
        const uniqueMouzas = Array.from(new Set(ce.mouzaMap.values())).map(me => ({
            normKey: me.normKey,
            strippedKey: me.strippedKey,
            allKeys: Array.from(me.keysSet),
            candidates: Array.from(me.candidates)
        }));
        return {
            canonicalCircle: ce.canonicalCircle,
            normCircle: ce.normCircle,
            circleCandidates: Array.from(ce.circleCandidates),
            mouzas: uniqueMouzas
        };
    });

    if (circleEntries.length === 0) return 0;

    const pairResolutionCache = new Map();
    let resolvedCount = 0;

    for (let i = 0; i < recordsToResolve.length; i++) {
        const p = recordsToResolve[i];
        if (!p) continue;
        const pCircle = String(p.circle || '').trim();
        const pMouza = String(p.mouza || '').trim();
        if (!pMouza) {
            p.matchedCircle = '';
            p.matchedMouzaKey = '';
            p.matchedMouzaStrippedKey = '';
            p.matchedMouzaKeys = [];
            p.matchLocked = true;
            continue;
        }

        const cacheKey = `${pCircle}___${pMouza}`;
        let cached = pairResolutionCache.get(cacheKey);
        if (!cached) {
            const hasCircle = Boolean(pCircle && pCircle !== 'غیر متعین سرکل');
            const pCanonCircle = hasCircle ? normalizeAitCircleCanonicalName(pCircle) : '';
            let candidateCircles = circleEntries;
            if (hasCircle) {
                let bestCScore = Infinity;
                const scoredCircles = [];
                for (let c = 0; c < circleEntries.length; c++) {
                    const ce = circleEntries[c];
                    const ceCanon = normalizeAitCircleCanonicalName(ce.canonicalCircle);
                    if (pCanonCircle && ceCanon && normalizeEngKey(pCanonCircle) === normalizeEngKey(ceCanon)) {
                        bestCScore = 0;
                        scoredCircles.push({ ce, cScore: 0 });
                        continue;
                    }
                    let cScore = Infinity;
                    for (let k = 0; k < ce.circleCandidates.length; k++) {
                        const sc = scoreUrduMouzaSimilarity(ce.circleCandidates[k], pCircle);
                        if (sc < cScore) cScore = sc;
                    }
                    if (cScore <= 2.5) {
                        if (cScore < bestCScore) bestCScore = cScore;
                        scoredCircles.push({ ce, cScore });
                    }
                }
                if (scoredCircles.length > 0) {
                    const cutoff = bestCScore <= 1 ? 1 : bestCScore;
                    candidateCircles = scoredCircles.filter(x => x.cScore <= cutoff).map(x => x.ce);
                } else {
                    candidateCircles = circleEntries.length === 1 ? circleEntries : [];
                }
            }

            let bestMouza = null;
            let bestCircleName = '';
            let bestScore = Infinity;
            for (let c = 0; c < candidateCircles.length; c++) {
                const ce = candidateCircles[c];
                for (let m = 0; m < ce.mouzas.length; m++) {
                    const me = ce.mouzas[m];
                    let mScore = Infinity;
                    for (let k = 0; k < me.candidates.length; k++) {
                        const sc = scoreUrduMouzaSimilarity(me.candidates[k], pMouza);
                        if (sc < mScore) mScore = sc;
                    }
                    if (Number.isFinite(mScore) && mScore < bestScore) {
                        bestScore = mScore;
                        bestMouza = me;
                        bestCircleName = ce.canonicalCircle;
                    }
                }
            }

            cached = bestMouza
                ? {
                    matchedCircle: bestCircleName,
                    matchedMouzaKey: bestMouza.normKey,
                    matchedMouzaStrippedKey: bestMouza.strippedKey,
                    matchedMouzaKeys: bestMouza.allKeys
                }
                : { matchedCircle: '', matchedMouzaKey: '', matchedMouzaStrippedKey: '', matchedMouzaKeys: [] };
            pairResolutionCache.set(cacheKey, cached);
        }

        if (isAitRecordUnassigned(p)) {
            p.matchedCircle = '';
            p.matchedMouzaKey = '';
            p.matchedMouzaStrippedKey = '';
            p.matchedMouzaKeys = [];
            p.matchLocked = false;
            continue;
        }
        p.matchedCircle = cached.matchedCircle;
        p.matchedMouzaKey = cached.matchedMouzaKey;
        p.matchedMouzaStrippedKey = cached.matchedMouzaStrippedKey;
        p.matchedMouzaKeys = cached.matchedMouzaKeys;
        p.matchLocked = Boolean(cached.matchedMouzaKey);
        if (cached.matchedMouzaKey) resolvedCount++;
    }

    return resolvedCount;
}

async function syncAitMouzaTotalsToMaster(zeroTouchMouzas = [], options = {}) {
    if (!isAitMode()) return { updatedCount: 0, matchedCircles: new Set() };

    const targetYear = (document.getElementById('reportYearSelect')?.value || '2026').trim();
    const unlocked = aitTaxpayers.filter(p => p && p.mouza && !p.matchLocked);
    if (unlocked.length > 0 && (masterMouzas.length > 0 || patwarMappings.length > 0)) {
        resolveAitTaxpayerLinks(unlocked);
    }

    const agg = new Map();

    zeroTouchMouzas.forEach(item => {
        if (!item || !item.mouza) return;
        const k = `${normalizeUrduMatchKey(item.circle)}___${normalizeUrduMatchKey(item.mouza)}`;
        if (!agg.has(k)) {
            agg.set(k, { circle: item.circle, mouza: item.mouza, isPreMatched: false, demand: 0, paid: 0, unpaid: 0 });
        }
    });

    aitTaxpayers.forEach(p => {
        if (!p || !p.mouza || isAitRecordUnassigned(p)) return;
        const hasPreMatch = Boolean(p.matchLocked && p.matchedMouzaKey);
        const effCircle = hasPreMatch ? (p.matchedCircle || p.circle) : p.circle;
        const effMouza = hasPreMatch ? p.matchedMouzaKey : p.mouza;
        const k = hasPreMatch
            ? `LOCKED___${normalizeEngKey(effCircle)}___${effMouza}`
            : `${normalizeUrduMatchKey(effCircle)}___${normalizeUrduMatchKey(effMouza)}`;
        if (!agg.has(k)) {
            agg.set(k, { circle: effCircle, mouza: effMouza, isPreMatched: hasPreMatch, demand: 0, paid: 0, unpaid: 0 });
        }
        const entry = agg.get(k);
        const amt = Number(p.amount) || 0;
        entry.demand += amt;
        if (getAitPersonStatus(p) === 'PAID') {
            entry.paid += amt;
        } else {
            entry.unpaid += amt;
        }
    });

    const masterLookupCtx = buildMasterLookupContext(targetYear);
    const fastYearMap = new Map();
    const fastYearSiblingsMap = new Map();
    const fastAnyYearMap = new Map();
    const fastCircleRefMap = new Map();
    masterLookupCtx.annotatedSameYear.forEach(a => {
        const k1 = `${a.normCircle}___${normalizeEngKey(a.m.village)}`;
        const k2 = `${a.normCircle}___${stripMouzaPrefix(a.m.village)}`;
        if (!fastYearMap.has(k1)) fastYearMap.set(k1, a.m);
        if (k2 !== k1 && !fastYearMap.has(k2)) fastYearMap.set(k2, a.m);
        if (!fastYearSiblingsMap.has(k1)) fastYearSiblingsMap.set(k1, []);
        fastYearSiblingsMap.get(k1).push(a.m);
        if (!fastCircleRefMap.has(a.normCircle)) fastCircleRefMap.set(a.normCircle, a.m);
    });
    masterLookupCtx.annotatedAll.forEach(a => {
        const k1 = `${a.normCircle}___${normalizeEngKey(a.m.village)}`;
        const k2 = `${a.normCircle}___${stripMouzaPrefix(a.m.village)}`;
        if (!fastAnyYearMap.has(k1)) fastAnyYearMap.set(k1, a.m);
        if (k2 !== k1 && !fastAnyYearMap.has(k2)) fastAnyYearMap.set(k2, a.m);
        if (!fastCircleRefMap.has(a.normCircle)) fastCircleRefMap.set(a.normCircle, a.m);
    });

    const masterMatchTotals = new Map();

    agg.forEach(entry => {
        let match = null;
        if (entry.isPreMatched) {
            const directKey = `${normalizeEngKey(entry.circle)}___${entry.mouza}`;
            match = fastYearMap.get(directKey) || null;
            if (!match) {
                const base = fastAnyYearMap.get(directKey);
                if (base) {
                    match = {
                        division: base.division || "Kotadu",
                        district: base.district || "Muzaffargarh",
                        tehsil: base.tehsil || "Kot Adu",
                        wasilBaki: base.wasilBaki || "wbnkotaddu",
                        revenueCircle: base.revenueCircle,
                        village: base.village,
                        ...(base.urduName ? { urduName: base.urduName } : {}),
                        ...(base.revenueCircleUrdu ? { revenueCircleUrdu: base.revenueCircleUrdu } : {}),
                        totalDemand: 0,
                        paidAmount: 0,
                        unpaidAmount: 0,
                        year: masterLookupCtx.yearStr,
                        season: base.season || "Kharif",
                        recoveryMode: 'ait'
                    };
                    masterMouzas.push(match);
                    fastYearMap.set(directKey, match);
                }
            }
        }
        if (!match) {
            match = findMasterRecordForAitMouza(entry.circle, entry.mouza, targetYear, masterLookupCtx);
        }
        if (!match && !isAitUnassignedText(entry.circle) && !isAitUnassignedText(entry.mouza)) {
            const canonCircle = findMatchingMasterCircleForName(entry.circle);
            if (canonCircle) {
                const normCanonC = normalizeEngKey(canonCircle);
                const directAltKey = `${normCanonC}___${normalizeEngKey(entry.mouza)}`;
                match = fastYearMap.get(directAltKey) || null;
                if (!match) {
                    const circleRef = fastCircleRefMap.get(normCanonC);
                    match = {
                        division: circleRef?.division || "Kotadu",
                        district: circleRef?.district || "Muzaffargarh",
                        tehsil: circleRef?.tehsil || "Kot Adu",
                        wasilBaki: circleRef?.wasilBaki || "wbnkotaddu",
                        revenueCircle: canonCircle,
                        village: entry.mouza,
                        urduName: entry.mouza,
                        ...(circleRef?.revenueCircleUrdu ? { revenueCircleUrdu: circleRef.revenueCircleUrdu } : {}),
                        totalDemand: 0,
                        paidAmount: 0,
                        unpaidAmount: 0,
                        year: masterLookupCtx.yearStr,
                        season: circleRef?.season || "Kharif",
                        recoveryMode: 'ait'
                    };
                    masterMouzas.push(match);
                    fastYearMap.set(directAltKey, match);
                    if (!fastYearSiblingsMap.has(directAltKey)) fastYearSiblingsMap.set(directAltKey, [match]);
                }
            }
        }
        if (match) {
            if (!masterMatchTotals.has(match)) {
                masterMatchTotals.set(match, { demand: 0, paid: 0, unpaid: 0 });
            }
            const acc = masterMatchTotals.get(match);
            acc.demand += entry.demand;
            acc.paid += entry.paid;
            acc.unpaid += entry.unpaid;
        }
    });

    const updatedMouzas = [];
    const updatedSet = new Set();
    const matchedCircles = new Set();
    masterMatchTotals.forEach((acc, match) => {
        const siblingKey = `${normalizeEngKey(match.revenueCircle)}___${normalizeEngKey(match.village)}`;
        const siblings = fastYearSiblingsMap.get(siblingKey) || [match];
        siblings.forEach(sib => {
            sib.totalDemand = acc.demand;
            sib.paidAmount = acc.paid;
            sib.unpaidAmount = acc.unpaid;
            sib.recoveryMode = 'ait';
            if (!updatedSet.has(sib)) {
                updatedSet.add(sib);
                updatedMouzas.push(sib);
            }
        });
        if (!updatedSet.has(match)) {
            match.totalDemand = acc.demand;
            match.paidAmount = acc.paid;
            match.unpaidAmount = acc.unpaid;
            match.recoveryMode = 'ait';
            updatedSet.add(match);
            updatedMouzas.push(match);
        }
        if (match.revenueCircle) matchedCircles.add(match.revenueCircle);
    });

    if (updatedMouzas.length > 0) {
        if (activeUid) saveUserCache(activeUid, 'master_mouzas', masterMouzas, 'ait');
        if (currentUser) {
            const uid = currentUser.uid;
            setCloudStatus("Saving... 🟡");
            try {
                const totalChunks = Math.max(1, Math.ceil(updatedMouzas.length / 300));
                for (let i = 0; i < updatedMouzas.length; i += 300) {
                    const chunkIdx = Math.floor(i / 300) + 1;
                    if (typeof options.onProgress === 'function') {
                        const pct = 89 + Math.round((chunkIdx / totalChunks) * 6);
                        options.onProgress(pct, `☁️ موضع جات کے ٹوٹلز کلاؤڈ پر محفوظ ہو رہے ہیں (${chunkIdx}/${totalChunks})...`);
                    }
                    const chunk = updatedMouzas.slice(i, i + 300);
                    const batch = writeBatch(db);
                    chunk.forEach(m => {
                        const docId = getMasterDocId(m, 'ait');
                        batch.set(doc(db, "users", uid, "master_mouzas", docId), {
                            ...m,
                            recoveryMode: 'ait',
                            userId: uid,
                            updatedAt: new Date().toISOString()
                        });
                    });
                    await batch.commit();
                }
            } catch (e) {
                console.warn("AIT Master totals sync warning:", e);
            }
            if (!options.keepCloudSavingStatus) {
                setCloudStatus("Cloud Synced 🟢");
            }
        }
        refreshAllUI();
    }

    if (!options.skipReportRefresh) {
        const repCircleSel = document.getElementById('reportCircleSelect');
        if (repCircleSel && repCircleSel.value) {
            handleGenerateReport();
        }
    }

    return { updatedCount: updatedMouzas.length, matchedCircles };
}

async function processAitCnicStatusParsedRows(parsedRows, selectedReportYear, options = {}) {
    if (!Array.isArray(parsedRows) || parsedRows.length === 0) {
        return { handled: false };
    }

    if (aitTaxpayers.length === 0) {
        const msg = "⚠️ پہلے اوپر دیے گئے سیکشن سے موضع وائز AIT افراد (CNIC لسٹ) اپلوڈ کریں، تاکہ CNIC سے Paid / Unpaid چیک کیا جا سکے!";
        if (!options.suppressAlert) alert(msg);
        return { handled: true, error: true, message: msg };
    }

    initializeReportDateDefaults({ refreshTodayIfStale: true });

    // First auto-clean ALL duplicate PSID / duplicate (CNIC+Amount+Mouza) / unassigned rows so real records are cleanly targeted
    await cleanDuplicateUnassignedAitRecords({ saveToCloud: false, showAlert: false });

    const todayDateKey = getLocalYMD(new Date());
    const beforePaidSnapshot = captureCirclePaidMap('ait');

    const psidLookup = new Map();
    const cnicLookup = new Map();
    const namePairLookup = new Map();
    // Order real Mouza/Circle records FIRST so they are always claimed before any unassigned record
    const orderedLookupIndices = aitTaxpayers.map((_, i) => i).sort((a, b) => {
        const ua = isAitRecordUnassigned(aitTaxpayers[a]) ? 1 : 0;
        const ub = isAitRecordUnassigned(aitTaxpayers[b]) ? 1 : 0;
        return ua - ub;
    });
    orderedLookupIndices.forEach(idx => {
        const p = aitTaxpayers[idx];
        if (!p) return;
        const pPsid = isRealPsidValue(p.psid) ? normalizePsidKey(p.psid) : '';
        if (pPsid && !psidLookup.has(pPsid)) {
            psidLookup.set(pPsid, idx);
        }
        const k = normalizeCnicKey(p.cnic);
        if (k) {
            if (!cnicLookup.has(k)) cnicLookup.set(k, []);
            cnicLookup.get(k).push(idx);
        }
        const np = normalizePersonNamePairKey(p.name, p.fatherName);
        if (np) {
            if (!namePairLookup.has(np)) namePairLookup.set(np, []);
            namePairLookup.get(np).push(idx);
        }
    });

    // Deduplicate identical non-empty real PSIDs inside incoming rows (different PSIDs of same CNIC are preserved!)
    const seenSyncPsids = new Set();
    const dedupedRows = [];
    parsedRows.forEach(item => {
        const obj = item?.obj || {};
        const rawRowPsid = normalizePsidKey(getAitField(obj, ['psid', 'PSID', 'PSID No', 'Challan No', 'Challan', 'challanNo', 'چالان نمبر'], [k => k.includes('psid') || k.includes('challan')]));
        const rowPsid = isRealPsidValue(rawRowPsid) ? rawRowPsid : '';
        if (rowPsid) {
            if (seenSyncPsids.has(rowPsid)) return;
            seenSyncPsids.add(rowPsid);
        }
        dedupedRows.push({ ...item, rowPsid });
    });

    let matchedPaidCount = 0;
    let matchedUnpaidCount = 0;
    let unmatchedCnicCount = 0;
    let duplicateCnicAddedCount = 0;
    let matchedPaidAmount = 0;
    let matchedUnpaidAmount = 0;
    let govPaidAmountTotal = 0;
    let govUnpaidCount = 0;
    let govUnpaidAmount = 0;
    const govPaidChallans = [];
    const govAllChallans = [];
    const boundIndicesThisSync = new Set();
    const transitionedItems = [];

    const narrowByMouzaCircleName = (indices, rowMouza, rowCircle, rowNamePair) => {
        const realOnly = indices.filter(idx => !isAitRecordUnassigned(aitTaxpayers[idx]));
        let pool = realOnly.length > 0 ? realOnly : indices;

        if (rowMouza && pool.length > 1) {
            let bestScore = Infinity;
            const scored = pool.map(idx => {
                const sc = scoreUrduMouzaSimilarity(aitTaxpayers[idx].mouza, rowMouza);
                if (sc < bestScore) bestScore = sc;
                return { idx, sc };
            });
            if (Number.isFinite(bestScore)) {
                const cutoff = bestScore <= 1 ? 1 : bestScore;
                const mouzaMatched = scored.filter(s => s.sc <= cutoff).map(s => s.idx);
                if (mouzaMatched.length > 0) pool = mouzaMatched;
            }
        }
        if (rowCircle && pool.length > 1) {
            let bestCScore = Infinity;
            const scoredC = pool.map(idx => {
                const sc = scoreUrduMouzaSimilarity(aitTaxpayers[idx].circle, rowCircle);
                if (sc < bestCScore) bestCScore = sc;
                return { idx, sc };
            });
            if (Number.isFinite(bestCScore) && bestCScore <= 2.5) {
                const cutoff = bestCScore <= 1 ? 1 : bestCScore;
                const circleMatched = scoredC.filter(s => s.sc <= cutoff).map(s => s.idx);
                if (circleMatched.length > 0) pool = circleMatched;
            }
        }
        if (rowNamePair && pool.length > 1) {
            const nameMatched = pool.filter(idx => normalizePersonNamePairKey(aitTaxpayers[idx]?.name, aitTaxpayers[idx]?.fatherName) === rowNamePair);
            if (nameMatched.length > 0) pool = nameMatched;
        }
        return { pool, realOnly };
    };

    const pickUnboundSlot = (searchPool, rowPsid, rowAmount = 0) => {
        // Step B strict priority:
        // 1. Existing UNPAID row for this CNIC (prefer matching Amount, then empty-PSID, then first UNPAID row even if it held an older placeholder PSID!)
        // 2. Existing PAID row with NO PSID yet (so an earlier manual/Excel PAID row gets its PSID in-place without doubling)
        const targetAmt = Math.round(Number(rowAmount) || 0);
        const ranked = [];
        for (let i = 0; i < searchPool.length; i++) {
            const idx = searchPool[i];
            if (boundIndicesThisSync.has(idx)) continue;
            const rec = aitTaxpayers[idx];
            if (!rec) continue;
            const existingPsid = isRealPsidValue(rec.psid) ? normalizePsidKey(rec.psid) : '';
            const isUnpaid = getAitPersonStatus(rec) !== 'PAID';
            const recAmt = Math.round(Number(rec.amount) || 0);
            const amtMatches = targetAmt > 0 && recAmt > 0 && Math.abs(recAmt - targetAmt) <= 1;

            if (rowPsid && existingPsid === rowPsid) {
                ranked.push({ idx, score: 1000, order: i });
            } else if (isUnpaid) {
                // Claim UNPAID slot in-place regardless of whether its old PSID was empty or older
                const score = 200 + (amtMatches ? 100 : 0) + (!existingPsid ? 40 : 0) + (!isAitRecordUnassigned(rec) ? 20 : 0);
                ranked.push({ idx, score, order: i });
            } else if (!existingPsid) {
                const score = 60 + (amtMatches ? 40 : 0) + (!isAitRecordUnassigned(rec) ? 20 : 0);
                ranked.push({ idx, score, order: i });
            }
        }
        if (ranked.length === 0) return -1;
        ranked.sort((a, b) => (b.score - a.score) || (a.order - b.order));
        return ranked[0].idx;
    };

    const preparedRows = dedupedRows.map(({ obj, cnicKey, rowMouza, rowCircle, fileStatusHint, rowPsid }) => {
        const statusRaw = getAitField(obj, ['paymentStatus', 'Payment Status', 'status', 'Status', 'Bill Status', 'اسٹیٹس', 'حالت']);
        const paidRaw = getAitField(obj, ['paidAmount', 'Paid Amount', 'PaidAmount', 'Paid', 'Recovered', 'Collection', 'وصول شدہ']);
        const unpaidRaw = getAitField(obj, ['unpaidAmount', 'Unpaid Amount', 'UnpaidAmount', 'Unpaid', 'Balance', 'Remaining', 'بقایا']);
        const rowAmount = parseExcelAmount(getAitField(obj, ['amount', 'Amount', 'Total AIT', 'AIT Amount', 'AIT', 'Tax', 'Total', 'Challan Amount', 'رقم']) || 0);
        const rowName = getAitField(obj, ['name', 'Name', 'Taxpayer Name', 'Person Name', 'نام']);
        const rowFatherName = getAitField(obj, ['fatherName', 'Father Name', "Father's Name", 'Fathers Name', 'Father', 'ولدیت']);
        const rowNamePair = normalizePersonNamePairKey(rowName, rowFatherName);
        const rowCnicDisplay = cleanAitDigitIdText(getAitField(obj, ['cnic', 'CNIC', 'CNIC No', 'CNIC Number', 'شناختی کارڈ', 'شناختی کارڈ نمبر', 'ID Card'], [k => k.includes('cnic') || k.includes('شناختی')])) || cnicKey;
        const rowTaxYear = getAitField(obj, ['taxYear', 'Tax Year', 'Fiscal Year', 'Year', 'year', 'سال']) || String(selectedReportYear || '2026');
        const rowPaymentDateRaw = getAitField(obj, ['paymentDate', 'Payment Date', 'paidDate', 'Paid Date', 'Collection Date', 'collectionDate', 'date', 'Date', 'تاریخ']);
        const normalizedGovPaymentDate = normalizeAitGovDateToIso(rowPaymentDateRaw);

        let rowStatus = '';
        if (statusRaw !== '') {
            rowStatus = classifyPaymentStatus(statusRaw);
        } else if (paidRaw !== '' || unpaidRaw !== '') {
            const pVal = parseExcelAmount(paidRaw);
            const uVal = parseExcelAmount(unpaidRaw);
            rowStatus = (pVal > 0 && uVal <= 0) ? 'PAID' : 'UNPAID';
        } else if (fileStatusHint) {
            rowStatus = fileStatusHint;
        } else {
            rowStatus = 'PAID';
        }

        const challanSummary = {
            cnic: rowCnicDisplay,
            cnicKey,
            psid: rowPsid,
            name: rowName,
            fatherName: rowFatherName,
            taxYear: rowTaxYear,
            paymentStatus: rowStatus,
            paymentDate: rowStatus === 'PAID' ? (normalizedGovPaymentDate || '') : '',
            amount: rowAmount || 0,
            mouzaHint: rowMouza || '',
            circleHint: rowCircle || ''
        };
        govAllChallans.push(challanSummary);

        if (rowStatus === 'PAID') {
            govPaidAmountTotal += (rowAmount || 0);
            govPaidChallans.push(challanSummary);
        } else {
            govUnpaidCount++;
            govUnpaidAmount += (rowAmount || 0);
        }

        return {
            cnicKey,
            rowMouza,
            rowCircle,
            rowPsid,
            rowStatus,
            rowAmount,
            rowName,
            rowFatherName,
            rowNamePair,
            rowCnicDisplay,
            rowTaxYear,
            normalizedGovPaymentDate,
            _matched: false
        };
    });

    const applyMatchedPersonUpdate = (targetIdx, rItem) => {
        const {
            rowPsid, rowStatus, rowAmount, rowName, rowFatherName,
            rowCnicDisplay, rowTaxYear, normalizedGovPaymentDate
        } = rItem;
        const person = aitTaxpayers[targetIdx];
        const wasAlreadyPaid = getAitPersonStatus(person) === 'PAID';
        const prevAmount = Number(person.amount) || 0;
        const prevPaymentDate = normalizeAitStoredPaymentDate(person.paymentDate);
        const prevPsid = isRealPsidValue(person.psid) ? normalizePsidKey(person.psid) : '';

        boundIndicesThisSync.add(targetIdx);

        // If exact PSID already exists and is ALREADY PAID, lock & preserve existing paymentDate (including 'PREVIOUS') untouched!
        if (wasAlreadyPaid && rowStatus === 'PAID') {
            if (prevPaymentDate) {
                person.paymentDate = prevPaymentDate;
            } else if (normalizedGovPaymentDate) {
                person.paymentDate = normalizedGovPaymentDate;
            } else {
                person.paymentDate = 'PREVIOUS';
            }
            if (prevAmount <= 0 && rowAmount > 0) {
                person.amount = rowAmount;
                transitionedItems.push({ person, delta: Math.round(rowAmount), dateKey: person.paymentDate });
            }
            if (rowPsid && !isRealPsidValue(person.psid)) {
                person.psid = rowPsid;
                psidLookup.set(rowPsid, targetIdx);
            }
            if (rowTaxYear && !person.taxYear) person.taxYear = rowTaxYear;
            const effectiveAmt = Number(person.amount) || rowAmount || 0;
            matchedPaidCount++;
            matchedPaidAmount += effectiveAmt;
            return;
        }

        person.paymentStatus = rowStatus;
        // NEVER inflate Net Demand: update amount ONLY if existing amount was 0/missing
        if (prevAmount <= 0 && rowAmount > 0) {
            person.amount = rowAmount;
        }
        if (rowPsid) {
            if (prevPsid && prevPsid !== rowPsid && psidLookup.get(prevPsid) === targetIdx) {
                psidLookup.delete(prevPsid);
            }
            person.psid = rowPsid;
            psidLookup.set(rowPsid, targetIdx);
        }
        if (rowTaxYear) person.taxYear = rowTaxYear;
        if (rowName && !person.name) person.name = rowName;
        if (rowFatherName && !person.fatherName) person.fatherName = rowFatherName;
        if (rowCnicDisplay && !normalizeCnicKey(person.cnic)) {
            person.cnic = rowCnicDisplay;
            const newCnicKey = normalizeCnicKey(rowCnicDisplay);
            if (newCnicKey) {
                if (!cnicLookup.has(newCnicKey)) cnicLookup.set(newCnicKey, []);
                if (!cnicLookup.get(newCnicKey).includes(targetIdx)) {
                    cnicLookup.get(newCnicKey).push(targetIdx);
                }
            }
        }

        const effectiveAmt = Number(person.amount) || rowAmount || 0;

        if (!wasAlreadyPaid && rowStatus === 'PAID') {
            // UNPAID -> PAID transition: set paymentDate to Gov date or local Today YYYY-MM-DD
            const effectiveDate = normalizedGovPaymentDate || todayDateKey;
            person.paymentDate = effectiveDate;
            transitionedItems.push({ person, delta: effectiveAmt, dateKey: effectiveDate });
        } else if (wasAlreadyPaid && rowStatus === 'UNPAID') {
            person.paymentDate = '';
            transitionedItems.push({ person, delta: -prevAmount, dateKey: prevPaymentDate || todayDateKey });
        }

        if (rowStatus === 'PAID') {
            matchedPaidCount++;
            matchedPaidAmount += effectiveAmt;
        } else {
            matchedUnpaidCount++;
            matchedUnpaidAmount += effectiveAmt;
        }
    };

    // Pass 1 (Step A): Strict exact normalized PSID match FIRST across ALL incoming rows so no row steals another PSID's slot
    preparedRows.forEach(rItem => {
        if (!rItem.rowPsid || !psidLookup.has(rItem.rowPsid)) return;
        const targetIdx = psidLookup.get(rItem.rowPsid);
        if (targetIdx === undefined || boundIndicesThisSync.has(targetIdx)) return;
        rItem._matched = true;
        applyMatchedPersonUpdate(targetIdx, rItem);
    });

    // Pass 2: Match remaining rows cleanly by CNIC/Name (PAID rows first so PAID challans always claim UNPAID/empty slots before UNPAID rows bind them)
    const pass2OrderedRows = [
        ...preparedRows.filter(r => r.rowStatus === 'PAID'),
        ...preparedRows.filter(r => r.rowStatus !== 'PAID')
    ];
    pass2OrderedRows.forEach(rItem => {
        if (rItem._matched) return;
        const {
            cnicKey, rowMouza, rowCircle, rowPsid, rowStatus, rowAmount,
            rowName, rowFatherName, rowNamePair, rowCnicDisplay, rowTaxYear, normalizedGovPaymentDate
        } = rItem;

        // Step B: Normalized CNIC lookup — claim existing UNPAID (or empty-PSID) row in-place
        const candidateIndices = cnicKey ? cnicLookup.get(cnicKey) : null;
        if (candidateIndices && candidateIndices.length > 0) {
            const { pool, realOnly } = narrowByMouzaCircleName(candidateIndices, rowMouza, rowCircle, rowNamePair);
            const searchPool = Array.from(new Set([...pool, ...realOnly, ...candidateIndices]));
            const slotIdx = pickUnboundSlot(searchPool, rowPsid, rowAmount);

            if (slotIdx >= 0) {
                rItem._matched = true;
                applyMatchedPersonUpdate(slotIdx, rItem);
                return;
            }

            // Step C: ONLY add a 2nd challan if ALL existing rows for this CNIC are ALREADY PAID with DIFFERENT real PSIDs AND incoming row is PAID
            if (rowPsid && rowStatus === 'PAID') {
                const hasUnpaidRemainingForCnic = candidateIndices.some(idx => getAitPersonStatus(aitTaxpayers[idx]) !== 'PAID');
                const allExistingArePaidWithRealPsid = !hasUnpaidRemainingForCnic && candidateIndices.every(idx => {
                    const rec = aitTaxpayers[idx];
                    return rec && getAitPersonStatus(rec) === 'PAID' && isRealPsidValue(rec.psid) && normalizePsidKey(rec.psid) !== rowPsid;
                });
                if (allExistingArePaidWithRealPsid) {
                    const realTplIdx = searchPool.find(idx => !isAitRecordUnassigned(aitTaxpayers[idx]));
                    const template = aitTaxpayers[realTplIdx !== undefined ? realTplIdx : searchPool[0]];
                    if (template && !isAitRecordUnassigned(template)) {
                        const effectiveDate = normalizedGovPaymentDate || todayDateKey;
                        const newRec = {
                            id: `aitp_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`,
                            srNo: template.srNo || '',
                            name: rowName || template.name || '',
                            fatherName: rowFatherName || template.fatherName || '',
                            cnic: cleanAitDigitIdText(template.cnic || rowCnicDisplay || cnicKey),
                            psid: rowPsid,
                            taxYear: rowTaxYear || template.taxYear || '2026',
                            paymentDate: effectiveDate,
                            type: template.type || '',
                            amount: rowAmount || 0,
                            mouza: template.mouza,
                            circle: template.circle,
                            tehsil: template.tehsil || '',
                            area: template.area || '',
                            caste: template.caste || '',
                            remarks: '',
                            paymentStatus: 'PAID',
                            matchedCircle: template.matchedCircle || '',
                            matchedMouzaKey: template.matchedMouzaKey || '',
                            matchedMouzaStrippedKey: template.matchedMouzaStrippedKey || '',
                            matchedMouzaKeys: Array.isArray(template.matchedMouzaKeys) ? [...template.matchedMouzaKeys] : [],
                            matchLocked: Boolean(template.matchLocked && template.matchedMouzaKey),
                            isExtraChallanForCnic: true
                        };
                        const newIdx = aitTaxpayers.length;
                        aitTaxpayers.push(newRec);
                        boundIndicesThisSync.add(newIdx);
                        psidLookup.set(rowPsid, newIdx);
                        cnicLookup.get(cnicKey).push(newIdx);
                        duplicateCnicAddedCount++;
                        rItem._matched = true;

                        const effectiveAmt = Number(newRec.amount) || 0;
                        matchedPaidCount++;
                        matchedPaidAmount += effectiveAmt;
                        transitionedItems.push({ person: newRec, delta: effectiveAmt, dateKey: effectiveDate });
                        return;
                    }
                }
            }
        }

        // Step B/Fallback: Normalized Name + Father Name (when CNIC missing/masked/not matched)
        const nameCandidatesRaw = rowNamePair ? (namePairLookup.get(rowNamePair) || []) : [];
        const nameCandidates = nameCandidatesRaw.filter(idx =>
            !boundIndicesThisSync.has(idx) && areCnicValuesCompatible(rowCnicDisplay, cnicKey, aitTaxpayers[idx]?.cnic)
        );
        if (nameCandidates.length > 0) {
            const { pool, realOnly } = narrowByMouzaCircleName(nameCandidates, rowMouza, rowCircle, rowNamePair);
            const searchPool = Array.from(new Set([...pool, ...realOnly, ...nameCandidates]));
            const slotIdx = pickUnboundSlot(searchPool, rowPsid, rowAmount);
            if (slotIdx >= 0) {
                rItem._matched = true;
                applyMatchedPersonUpdate(slotIdx, rItem);
                return;
            }
        }

        // Step D: Missing from DB -> captured in govAllChallans & surfaced in Missing Add Modal
        unmatchedCnicCount++;
    });

    // Safeguard pass: ensure no Gov PAID row leaves a matching UNPAID DB record behind
    preparedRows.forEach(rItem => {
        if (rItem.rowStatus !== 'PAID' || rItem._matched) return;
        let fixIdx = -1;
        if (rItem.rowPsid && psidLookup.has(rItem.rowPsid)) {
            const pIdx = psidLookup.get(rItem.rowPsid);
            if (pIdx !== undefined && getAitPersonStatus(aitTaxpayers[pIdx]) !== 'PAID') {
                fixIdx = pIdx;
            }
        }
        if (fixIdx < 0 && rItem.cnicKey && cnicLookup.has(rItem.cnicKey)) {
            const allForCnic = cnicLookup.get(rItem.cnicKey);
            const unboundUnpaid = allForCnic.filter(idx =>
                !boundIndicesThisSync.has(idx) && getAitPersonStatus(aitTaxpayers[idx]) !== 'PAID'
            );
            const unpaidPool = unboundUnpaid.length > 0
                ? unboundUnpaid
                : allForCnic.filter(idx => {
                    const rec = aitTaxpayers[idx];
                    if (!rec || getAitPersonStatus(rec) === 'PAID') return false;
                    const recPsid = isRealPsidValue(rec.psid) ? normalizePsidKey(rec.psid) : '';
                    return !recPsid || !rItem.rowPsid || recPsid === rItem.rowPsid;
                });
            if (unpaidPool.length > 0) {
                fixIdx = unpaidPool.find(idx => Math.round(Number(aitTaxpayers[idx]?.amount) || 0) === Math.round(rItem.rowAmount || 0)) ?? unpaidPool[0];
            }
        }
        if (fixIdx < 0 && rItem.rowNamePair && namePairLookup.has(rItem.rowNamePair)) {
            const pool = namePairLookup.get(rItem.rowNamePair).filter(idx =>
                !boundIndicesThisSync.has(idx) &&
                getAitPersonStatus(aitTaxpayers[idx]) !== 'PAID' &&
                areCnicValuesCompatible(rItem.rowCnicDisplay, rItem.cnicKey, aitTaxpayers[idx]?.cnic)
            );
            if (pool.length > 0) {
                fixIdx = pool.find(idx => Math.round(Number(aitTaxpayers[idx]?.amount) || 0) === Math.round(rItem.rowAmount || 0)) ?? pool[0];
            }
        }
        if (fixIdx >= 0) {
            rItem._matched = true;
            applyMatchedPersonUpdate(fixIdx, rItem);
            return;
        }
        // If this Gov PAID challan has a distinct real PSID and its CNIC has a valid real DB record bound to a different UNPAID PSID, add as extra PAID challan
        if (rItem.rowPsid && rItem.cnicKey && cnicLookup.has(rItem.cnicKey)) {
            const candidates = cnicLookup.get(rItem.cnicKey);
            const tplIdx = candidates.find(idx => !isAitRecordUnassigned(aitTaxpayers[idx]));
            const template = tplIdx !== undefined ? aitTaxpayers[tplIdx] : null;
            if (template && !psidLookup.has(rItem.rowPsid)) {
                const effectiveDate = rItem.normalizedGovPaymentDate || todayDateKey;
                const newRec = {
                    id: `aitp_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`,
                    srNo: template.srNo || '',
                    name: rItem.rowName || template.name || '',
                    fatherName: rItem.rowFatherName || template.fatherName || '',
                    cnic: cleanAitDigitIdText(template.cnic || rItem.rowCnicDisplay || rItem.cnicKey),
                    psid: rItem.rowPsid,
                    taxYear: rItem.rowTaxYear || template.taxYear || '2026',
                    paymentDate: effectiveDate,
                    type: template.type || '',
                    amount: rItem.rowAmount || 0,
                    mouza: template.mouza,
                    circle: template.circle,
                    tehsil: template.tehsil || '',
                    area: template.area || '',
                    caste: template.caste || '',
                    remarks: '',
                    paymentStatus: 'PAID',
                    matchedCircle: template.matchedCircle || '',
                    matchedMouzaKey: template.matchedMouzaKey || '',
                    matchedMouzaStrippedKey: template.matchedMouzaStrippedKey || '',
                    matchedMouzaKeys: Array.isArray(template.matchedMouzaKeys) ? [...template.matchedMouzaKeys] : [],
                    matchLocked: Boolean(template.matchLocked && template.matchedMouzaKey),
                    isExtraChallanForCnic: true
                };
                const newIdx = aitTaxpayers.length;
                aitTaxpayers.push(newRec);
                boundIndicesThisSync.add(newIdx);
                psidLookup.set(rItem.rowPsid, newIdx);
                cnicLookup.get(rItem.cnicKey).push(newIdx);
                duplicateCnicAddedCount++;
                rItem._matched = true;
                const effectiveAmt = Number(newRec.amount) || 0;
                matchedPaidCount++;
                matchedPaidAmount += effectiveAmt;
                transitionedItems.push({ person: newRec, delta: effectiveAmt, dateKey: effectiveDate });
            }
        }
    });

    const rawRowsCount = Number(options.rawRowsCount) > 0 ? Number(options.rawRowsCount) : parsedRows.length;
    const expectedCount = Number(options.totalExpected) > 0 ? Number(options.totalExpected) : rawRowsCount;
    const isIncompleteFetch = expectedCount > 0 && rawRowsCount < expectedCount;

    const prevSnap = (aitGovSyncSnapshot && typeof aitGovSyncSnapshot === 'object') ? aitGovSyncSnapshot : null;
    const prevPaidChallans = Array.isArray(prevSnap?.paidChallans) ? prevSnap.paidChallans : [];

    let finalPaidChallans = govPaidChallans;
    let finalPaidAmt = govPaidAmountTotal;
    let finalTaxYear = String(selectedReportYear || prevSnap?.taxYear || '2026');

    if (govPaidChallans.length === 0 && prevPaidChallans.length > 0) {
        finalPaidChallans = prevPaidChallans;
        finalPaidAmt = Number(prevSnap.totalPaidAmount) || prevPaidChallans.reduce((s, x) => s + (Number(x.amount) || 0), 0);
    } else if (
        prevPaidChallans.length > 0 &&
        govPaidChallans.length > 0 &&
        (isIncompleteFetch || (prevPaidChallans.length >= 30 && govPaidChallans.length < prevPaidChallans.length * 0.5)) &&
        (!prevSnap?.taxYear || !selectedReportYear || String(prevSnap.taxYear) === String(selectedReportYear))
    ) {
        const mergedMap = new Map();
        const keyOf = (item) => {
            const p = isRealPsidValue(item.psid) ? normalizePsidKey(item.psid) : '';
            if (p) return `PSID___${p}`;
            const ck = normalizeCnicKey(item.cnicKey || item.cnic);
            if (ck) return `CNIC___${ck}___${Math.round(Number(item.amount) || 0)}`;
            return `NAME___${normalizePersonNamePairKey(item.name, item.fatherName)}___${Math.round(Number(item.amount) || 0)}`;
        };
        prevPaidChallans.forEach(x => mergedMap.set(keyOf(x), x));
        govPaidChallans.forEach(x => mergedMap.set(keyOf(x), x));
        finalPaidChallans = Array.from(mergedMap.values());
        finalPaidAmt = finalPaidChallans.reduce((s, x) => s + (Number(x.amount) || 0), 0);
    }

    if (govAllChallans.length > 0 && (!isIncompleteFetch || aitLastGovChallans.length === 0 || govAllChallans.length >= aitLastGovChallans.length)) {
        aitLastGovChallans = govAllChallans;
        if (activeUid) {
            saveUserCache(activeUid, 'ait_gov_all_challans', aitLastGovChallans, 'ait');
        }
    }
    if (aitGovSyncSnapshot && typeof aitGovSyncSnapshot === 'object') {
        aitGovSyncSnapshot.missingListCleared = false;
        aitGovSyncSnapshot.dismissedMissingKeys = [];
    }
    const diffSplit = computeGovRowsDiffSplit(aitLastGovChallans);
    aitMissingFromDbList = diffSplit.missing;
    aitExtraChallansForExistingDbList = diffSplit.extraChallans;

    aitGovSyncSnapshot = {
        syncedAt: new Date().toISOString(),
        taxYear: finalTaxYear,
        totalParsed: rawRowsCount,
        totalExpected: expectedCount,
        totalPaidCount: finalPaidChallans.length,
        totalPaidAmount: Math.round(finalPaidAmt),
        totalUnpaidCount: govUnpaidCount,
        totalUnpaidAmount: Math.round(govUnpaidAmount),
        paidChallans: finalPaidChallans,
        missingChallans: aitMissingFromDbList.map(({ _i, _origIdx, govRowKey, isExistingPersonExtraChallan, ...rest }) => rest),
        extraChallans: aitExtraChallansForExistingDbList.map(({ _i, _origIdx, govRowKey, isExistingPersonExtraChallan, ...rest }) => rest),
        missingListCleared: false,
        dismissedMissingKeys: []
    };
    if (activeUid) {
        saveUserCache(activeUid, 'ait_gov_snapshot', aitGovSyncSnapshot, 'ait');
    }

    // Resolve unlocked records first so matchedCircle / matchedMouzaKey are persisted to Cloud too
    const unlockedTaxpayers = aitTaxpayers.filter(p => p && p.mouza && !p.matchLocked);
    if (unlockedTaxpayers.length > 0 && (masterMouzas.length > 0 || patwarMappings.length > 0)) {
        resolveAitTaxpayerLinks(unlockedTaxpayers);
    }

    // Reconcile dailyRecoveryLedger directly from aitTaxpayers paymentDates
    const ledgerReconciled = reconcileAitDailyLedgerFromTaxpayers();

    await saveAitTaxpayersToStorageAndCloud({
        skipReportRefresh: true,
        keepCloudSavingStatus: true,
        onProgress: options.onProgress
    });
    const syncInfo = await syncAitMouzaTotalsToMaster([], {
        skipReportRefresh: true,
        keepCloudSavingStatus: true,
        onProgress: options.onProgress
    });

    const afterPaidSnapshot = captureCirclePaidMap('ait');
    const yr = (document.getElementById('reportYearSelect')?.value || '2026').trim();
    const resolveCache = new Map();
    const appliedByLedgerKey = new Map();
    let ledgerChanged = ledgerReconciled;

    transitionedItems.forEach(({ person, delta, dateKey }) => {
        const roundedDelta = Math.round(Number(delta) || 0);
        if (!roundedDelta || !dateKey) return;
        const canonC = resolveAitTaxpayerCircleForLedger(person, resolveCache);
        if (!canonC) return;
        const lKey = makeLedgerKey(canonC, yr, 'all', 'ait');
        appliedByLedgerKey.set(lKey, (appliedByLedgerKey.get(lKey) || 0) + roundedDelta);
    });

    // Only apply any delta not already accounted for by taxpayer-level paymentDates (e.g. amount adjustments without status change)
    afterPaidSnapshot.forEach((afterVal, lKey) => {
        const beforeVal = beforePaidSnapshot.has(lKey) ? (beforePaidSnapshot.get(lKey) || 0) : 0;
        const totalDelta = Math.round(afterVal - beforeVal);
        const alreadyApplied = Math.round(appliedByLedgerKey.get(lKey) || 0);
        const remainder = totalDelta - alreadyApplied;
        if (remainder === 0) return;
        if (!dailyRecoveryLedger[lKey] || typeof dailyRecoveryLedger[lKey] !== 'object') {
            dailyRecoveryLedger[lKey] = {};
        }
        const prevAmt = Number(dailyRecoveryLedger[lKey][todayDateKey]) || 0;
        const nextAmt = Math.max(0, prevAmt + remainder);
        if (nextAmt > 0) {
            dailyRecoveryLedger[lKey][todayDateKey] = nextAmt;
        } else {
            delete dailyRecoveryLedger[lKey][todayDateKey];
        }
        ledgerChanged = true;
    });

    if (ledgerChanged && activeUid) {
        saveUserCache(activeUid, 'daily_ledger', dailyRecoveryLedger, 'ait');
    }

    if (db && currentUser) {
        if (cloudStateSyncTimer) {
            clearTimeout(cloudStateSyncTimer);
            cloudStateSyncTimer = null;
        }
        if (ledgerChanged && typeof options.onProgress === 'function') {
            options.onProgress(97, '☁️ روزانہ وصولی لیجر کلاؤڈ پر محفوظ ہو رہا ہے...');
        } else if (typeof options.onProgress === 'function') {
            options.onProgress(97, '☁️ گورنمنٹ موازنہ ریکارڈ کلاؤڈ پر محفوظ ہو رہا ہے...');
        }
        await syncUserBackupToCloud('ait');
    }
    if (currentUser) {
        setCloudStatus("Cloud Synced 🟢");
    }
    renderAitModalIfOpen();
    updateAitTaxpayersBadges();
    if (document.getElementById('aitMissingFromGovModal')?.classList.contains('show')) {
        renderAitMissingFromGovTable();
    }
    if (document.getElementById('dailyLedgerModal')?.classList.contains('show')) {
        renderDailyLedgerTable();
    }

    refreshActiveReportOrStatementIfVisible({ matchedCircles: syncInfo.matchedCircles });
    if (document.getElementById('aitReportPersonsModal')?.classList.contains('show')) {
        refreshAitReportAndPersonsModalIfActive();
    }
    renderAitReconciliationAndDuplicatePanels();
    if (typeof renderWbGovVerificationBanner === 'function') {
        renderWbGovVerificationBanner({ autoOpenDiff: false });
    }

    const prefix = options.fromGovExtension
        ? `✅ گورنمنٹ AIT پورٹل سے Paid / Unpaid چیک مکمل ہو گیا (سال ${selectedReportYear})!`
        : `✅ شناختی کارڈ / نام سے AIT Paid / Unpaid چیک مکمل ہو گیا (سال ${selectedReportYear})!`;
    const incompleteWarn = isIncompleteFetch
        ? `⚠️ گورنمنٹ پورٹل سے صرف ${expectedCount.toLocaleString()} میں سے ${rawRowsCount.toLocaleString()} ریکارڈز حاصل ہوئے، برائے مہربانی ایکسٹینشن اپڈیٹ/ری لوڈ کریں۔\n`
        : '';
    const dupLine = duplicateCnicAddedCount > 0 ? `\nڈبل شناختی کارڈ اضافی چالان شامل: ${duplicateCnicAddedCount.toLocaleString()}` : '';
    const missingCount = Array.isArray(currentMissingAitChallansList) ? currentMissingAitChallansList.length : 0;
    const missingLine = missingCount > 0
        ? `\nنئے ادا شدہ چالان جو ماسٹر لسٹ میں نہیں: ${missingCount.toLocaleString()} (نیچے "Add & Assign Mouza/Circle" سے شامل کریں)`
        : '';
    const summaryAlert = `${incompleteWarn}${prefix}\nموصول شدہ ریکارڈز: ${rawRowsCount.toLocaleString()} / ${(expectedCount || rawRowsCount).toLocaleString()}\nوصول شدہ (PAID): ${matchedPaidCount.toLocaleString()} ریکارڈز (رقم: ${Math.round(matchedPaidAmount).toLocaleString()})\nبقایا (UNPAID): ${matchedUnpaidCount.toLocaleString()} ریکارڈز (رقم: ${Math.round(matchedUnpaidAmount).toLocaleString()})${dupLine}${unmatchedCnicCount > 0 ? `\nغیر میچ شدہ: ${unmatchedCnicCount.toLocaleString()}` : ''}${missingLine}\nاپڈیٹ شدہ موضع جات: ${syncInfo.updatedCount}`;
    if (!options.suppressAlert) alert(summaryAlert);

    return {
        handled: true,
        rawRowsCount,
        expectedCount,
        isIncompleteFetch,
        totalRead: rawRowsCount,
        matchedPaidCount,
        matchedUnpaidCount,
        unmatchedCnicCount,
        duplicateCnicAddedCount,
        matchedPaidAmount,
        matchedUnpaidAmount,
        updatedCount: syncInfo.updatedCount,
        summaryAlert
    };
}

async function tryHandleAitCnicUpdateExcel(files, selectedReportYear, options = {}) {
    const parsedRows = [];
    let hasCnicColumn = false;
    let totalRawRowsCount = 0;

    for (let f = 0; f < files.length; f++) {
        const file = files[f];
        const fileNameLower = String(file.name || '').toLowerCase();
        const fileStatusHint = (/\bunpaid\b|un-paid|بقایا/.test(fileNameLower))
            ? 'UNPAID'
            : ((/\bpaid\b|وصول|ادا/.test(fileNameLower)) ? 'PAID' : '');

        const { records } = await parseAitTaxpayerSpreadsheetFile(file, 1);
        let rowsToScan = records.map(r => r.obj);
        if (rowsToScan.length === 0) {
            const generic = await parseUploadedSpreadsheetFile(file);
            if (generic && Array.isArray(generic.rows)) {
                rowsToScan = generic.rows;
            }
        }
        totalRawRowsCount += rowsToScan.length;

        rowsToScan.forEach(obj => {
            const keys = Object.keys(obj || {});
            if (keys.some(k => {
                const tok = cleanHeaderToken(k);
                return tok === 'cnic' || tok === 'cnic no' || tok === 'cnic number' || tok === 'id card' || tok === 'شناختی کارڈ' || tok === 'شناختی کارڈ نمبر' || tok.includes('cnic') || tok.includes('شناختی');
            })) {
                hasCnicColumn = true;
            }
            const cnicRaw = getAitField(obj, ['cnic', 'CNIC', 'CNIC No', 'CNIC Number', 'شناختی کارڈ', 'شناختی کارڈ نمبر', 'ID Card'], [k => k.includes('cnic') || k.includes('شناختی')]);
            const cnicKey = normalizeCnicKey(cnicRaw);
            const psidRaw = normalizePsidKey(getAitField(obj, ['psid', 'PSID', 'PSID No', 'Challan No', 'Challan', 'challanNo', 'چالان نمبر'], [k => k.includes('psid') || k.includes('challan')]));
            const rowName = getAitField(obj, ['name', 'Name', 'Taxpayer Name', 'Person Name', 'نام']);
            const rowFatherName = getAitField(obj, ['fatherName', 'Father Name', "Father's Name", 'Fathers Name', 'Father', 'ولدیت']);
            if (!cnicKey && !psidRaw && !(rowName && rowFatherName)) return;
            if (psidRaw) hasCnicColumn = true;
            const rowMouza = getAitField(obj, ['موضع', 'mouza', 'Mouza', 'Mouza Name', 'Mauza', 'village', 'Village', 'Village Name']);
            const rowCircle = getAitField(obj, ['قانون گوئی', 'قانونگوئی', 'Kanongoi', 'Qanungoi', 'circle', 'Circle', 'Revenue Circle', 'RevenueCircle', 'RevenueCircle Name', 'سرکل']);
            parsedRows.push({ obj, cnicKey, rowMouza, rowCircle, fileStatusHint });
        });
    }

    if (!hasCnicColumn || parsedRows.length === 0) {
        return { handled: false };
    }

    return await processAitCnicStatusParsedRows(parsedRows, selectedReportYear, {
        ...options,
        rawRowsCount: totalRawRowsCount > 0 ? totalRawRowsCount : parsedRows.length
    });
}

function handleExportAitListExcel() {
    const filtered = getFilteredAitTaxpayers();
    if (filtered.length === 0) {
        return alert("ڈاؤنلوڈ کے لیے کوئی AIT ریکارڈ موجود نہیں ہے۔");
    }

    const rows = filtered.map((p, idx) => ({
        'Sr.#': p.srNo || (idx + 1),
        'Name': p.name || '',
        'Father Name': p.fatherName || '',
        'CNIC': p.cnic || '',
        'PSID': p.psid || '',
        'Amount': Number(p.amount) || 0,
        'Status': getAitPersonStatus(p),
        'Payment Date': p.paymentDate || '',
        'Type': p.type || '',
        'موضع': p.mouza || '',
        'قانون گوئی': p.circle || '',
        'رقبہ (K-M-F)': p.area || '',
        'قوم': p.caste || '',
        'Remarks': p.remarks || ''
    }));

    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, aitListViewMode === 'dupes' ? 'Duplicate_CNICs' : 'Filled_Tax_Data');
    const filePrefix = aitListViewMode === 'dupes' ? 'AIT_Duplicate_CNICs' : 'AIT_Taxpayers_List';
    XLSX.writeFile(wb, `${filePrefix}_${getLocalYMD(new Date())}.xlsx`);
}

function doesAitPersonMatchReportMouza(person, revenueCircle, mouzaEng, masterMouzaObj, ctx = null) {
    if (!person || !person.mouza) return false;

    if (ctx) {
        if (!doesAitCircleMatch(person.circle, ctx, masterMouzaObj?.revenueCircleUrdu || '')) {
            return false;
        }
        const targetKey = `${mouzaEng || ''}__${masterMouzaObj?.urduName || ''}`;
        const pairKey = `${targetKey}___${person.mouza}`;
        if (ctx.mouzaPairCache.has(pairKey)) {
            return ctx.mouzaPairCache.get(pairKey);
        }

        const targetMouzaCandidates = [mouzaEng, toUrduName(mouzaEng), masterMouzaObj?.urduName].filter(Boolean);
        let targetScore = Infinity;
        for (let i = 0; i < targetMouzaCandidates.length; i++) {
            const sc = scoreUrduMouzaSimilarity(targetMouzaCandidates[i], person.mouza);
            if (sc < targetScore) targetScore = sc;
        }
        let result = false;
        if (Number.isFinite(targetScore)) {
            if (targetScore <= 1) {
                result = true;
            } else {
                const bestInCircle = getBestCircleMouzaScoreInCircle(revenueCircle, person.mouza, ctx);
                result = targetScore <= bestInCircle;
            }
        }
        ctx.mouzaPairCache.set(pairKey, result);
        return result;
    }

    // Standalone path (without precomputed context)
    const pCircle = String(person.circle || '').trim();
    if (pCircle && pCircle !== 'غیر متعین سرکل') {
        const targetCircleCandidates = [revenueCircle, toUrduName(revenueCircle), masterMouzaObj?.revenueCircleUrdu].filter(Boolean);
        const circleMatched = targetCircleCandidates.some(cand => scoreUrduMouzaSimilarity(cand, pCircle) <= 2.5);
        if (!circleMatched) {
            const otherCircleExistsInMaster = masterMouzas.some(m =>
                normalizeEngKey(m.revenueCircle) !== normalizeEngKey(revenueCircle) &&
                (scoreUrduMouzaSimilarity(m.revenueCircle, pCircle) <= 2.5 ||
                 scoreUrduMouzaSimilarity(toUrduName(m.revenueCircle), pCircle) <= 2.5 ||
                 (m.revenueCircleUrdu && scoreUrduMouzaSimilarity(m.revenueCircleUrdu, pCircle) <= 2.5))
            );
            if (otherCircleExistsInMaster) return false;
        }
    }

    const targetMouzaCandidates = [mouzaEng, toUrduName(mouzaEng), masterMouzaObj?.urduName].filter(Boolean);
    let targetScore = Infinity;
    for (let i = 0; i < targetMouzaCandidates.length; i++) {
        const sc = scoreUrduMouzaSimilarity(targetMouzaCandidates[i], person.mouza);
        if (sc < targetScore) targetScore = sc;
    }
    if (!Number.isFinite(targetScore)) return false;

    if (targetScore <= 1) return true;

    const bestInCircle = getBestCircleMouzaScoreInCircle(revenueCircle, person.mouza);
    return targetScore <= bestInCircle;
}

function ensureAitReportPersonsDomReady() {
    if (!document.getElementById('aitPersonsDynamicPrintCss')) {
        const st = document.createElement('style');
        st.id = 'aitPersonsDynamicPrintCss';
        st.textContent = `
            #aitPersonsPrintSheet { display: none; }
            @media print {
                #aitPersonsPrintSheet { display: none !important; }
                html body.printing-ait-persons #wbMainSection,
                html.auth-logged-in body.printing-ait-persons #wbMainSection,
                body.printing-ait-persons .modal-backdrop,
                body.printing-ait-persons > *:not(#aitPersonsPrintSheet) { display: none !important; }
                body.printing-ait-persons #aitPersonsPrintSheet { display: block !important; width: 100% !important; background: #fff !important; color: #000 !important; }
                body.printing-ait-persons #aitPersonsPrintSheet table { width: 100% !important; border-collapse: collapse !important; margin-bottom: 10px !important; }
                body.printing-ait-persons #aitPersonsPrintSheet th,
                body.printing-ait-persons #aitPersonsPrintSheet td { display: table-cell !important; border: 1px solid #333 !important; padding: 4px 5px !important; font-size: 8.5pt !important; color: #000 !important; text-align: center !important; }
                body.printing-ait-persons #aitPersonsPrintSheet thead th { background: #e9ecef !important; font-weight: 700 !important; }
                body.printing-ait-persons .ait-print-header { text-align: center !important; border-bottom: 2px solid #000 !important; padding-bottom: 6px !important; margin-bottom: 8px !important; }
                body.printing-ait-persons .ait-print-mouza-header { background: #f1f5f9 !important; border: 1px solid #333 !important; padding: 4px 8px !important; margin-top: 8px !important; margin-bottom: 4px !important; font-weight: 700 !important; font-size: 9.5pt !important; page-break-after: avoid; }
            }
        `;
        document.head.appendChild(st);
    }

    if (!document.getElementById('aitPersonsPrintSheet')) {
        const sheet = document.createElement('div');
        sheet.id = 'aitPersonsPrintSheet';
        document.body.appendChild(sheet);
    }

    if (!document.getElementById('aitReportPersonsModal')) {
        const wrap = document.createElement('div');
        wrap.innerHTML = `
            <div class="modal fade no-print" id="aitReportPersonsModal" tabindex="-1" aria-hidden="true">
                <div class="modal-dialog modal-xl modal-dialog-scrollable">
                    <div class="modal-content">
                        <div class="modal-header bg-success text-white">
                            <div class="d-flex flex-wrap align-items-center gap-2">
                                <h5 class="modal-title fw-bold mb-0">👥 موضع وائز افراد کی تفصیل</h5>
                                <span class="badge bg-light text-success fw-bold" id="aitReportPersonsBadge">0 افراد</span>
                            </div>
                            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal" aria-label="Close"></button>
                        </div>
                        <div class="modal-body">
                            <div class="d-flex flex-wrap justify-content-between align-items-center gap-2 p-2 mb-2 bg-light rounded border">
                                <div class="small fw-bold text-dark" id="aitReportPersonsMeta">-</div>
                                <div class="d-flex flex-wrap gap-2">
                                    <button type="button" class="btn btn-success btn-sm fw-bold" id="btnPrintAitReportPersons">🖨️ پرنٹ فہرست (Print List)</button>
                                    <button type="button" class="btn btn-outline-primary btn-sm fw-bold" id="btnExportAitReportPersonsExcel">📊 ایکسل ڈاؤنلوڈ</button>
                                </div>
                            </div>
                            <div class="row g-2 align-items-center mb-2">
                                <div class="col-md-5">
                                    <div class="d-flex flex-wrap gap-1" id="aitReportPersonsMouzaTabs"></div>
                                </div>
                                <div class="col-md-3">
                                    <select class="form-select form-select-sm fw-bold border-success" id="aitReportPersonsStatusFilter">
                                        <option value="all">اسٹیٹس: تمام (All)</option>
                                        <option value="PAID">✅ وصول شدہ (PAID)</option>
                                        <option value="UNPAID">❌ بقایا (UNPAID)</option>
                                    </select>
                                </div>
                                <div class="col-md-4">
                                    <input type="text" class="form-control form-control-sm" id="aitReportPersonsSearchInput" autocomplete="off" placeholder="🔍 نام، ولدیت، CNIC یا قوم تلاش کریں...">
                                </div>
                            </div>
                            <div class="d-flex flex-wrap justify-content-between align-items-center gap-2 px-2 py-1 mb-2 bg-light rounded border small fw-bold" id="aitReportPersonsSummaryStrip">
                                <span id="aitReportPersonsSummaryText">-</span>
                            </div>
                            <div id="aitReportPersonsModalBody"></div>
                        </div>
                        <div class="modal-footer">
                            <button type="button" class="btn btn-secondary" data-bs-dismiss="modal">بند کریں</button>
                        </div>
                    </div>
                </div>
            </div>
        `;
        const modalNode = wrap.firstElementChild;
        document.body.appendChild(modalNode);
        document.getElementById('btnPrintAitReportPersons')?.addEventListener('click', printActiveAitReportPersons);
        document.getElementById('btnExportAitReportPersonsExcel')?.addEventListener('click', exportActiveAitReportPersonsExcel);
        document.getElementById('aitReportPersonsStatusFilter')?.addEventListener('change', renderAitReportPersonsModalBody);
        document.getElementById('aitReportPersonsSearchInput')?.addEventListener('input', renderAitReportPersonsModalBody);
    } else {
        // Self-heal cached HTML modal to inject Status Filter & Summary Strip if missing
        const tabsEl = document.getElementById('aitReportPersonsMouzaTabs');
        const searchEl = document.getElementById('aitReportPersonsSearchInput');
        if (!document.getElementById('aitReportPersonsStatusFilter') && tabsEl && searchEl) {
            const tabsCol = tabsEl.closest('[class*="col-"]');
            if (tabsCol) tabsCol.className = 'col-md-5';
            const searchCol = searchEl.closest('[class*="col-"]');
            if (searchCol && searchCol.parentElement) {
                const statusCol = document.createElement('div');
                statusCol.className = 'col-md-3';
                statusCol.innerHTML = `
                    <select class="form-select form-select-sm fw-bold border-success" id="aitReportPersonsStatusFilter">
                        <option value="all">اسٹیٹس: تمام (All)</option>
                        <option value="PAID">✅ وصول شدہ (PAID)</option>
                        <option value="UNPAID">❌ بقایا (UNPAID)</option>
                    </select>
                `;
                searchCol.parentElement.insertBefore(statusCol, searchCol);
                document.getElementById('aitReportPersonsStatusFilter')?.addEventListener('change', renderAitReportPersonsModalBody);
            }
        }
        const bodyEl = document.getElementById('aitReportPersonsModalBody');
        if (!document.getElementById('aitReportPersonsSummaryStrip') && bodyEl && bodyEl.parentElement) {
            const strip = document.createElement('div');
            strip.id = 'aitReportPersonsSummaryStrip';
            strip.className = 'd-flex flex-wrap justify-content-between align-items-center gap-2 px-2 py-1 mb-2 bg-light rounded border small fw-bold';
            strip.innerHTML = '<span id="aitReportPersonsSummaryText">-</span>';
            bodyEl.parentElement.insertBefore(strip, bodyEl);
        }
    }
}

function getAitPersonStatus(p) {
    return String(p?.paymentStatus || '').trim().toUpperCase() === 'PAID' ? 'PAID' : 'UNPAID';
}

window.openAitReportRowPersons = (rowIdx) => {
    ensureAitReportPersonsDomReady();
    const detail = currentAitReportRowDetails[rowIdx];
    if (!detail) return;
    activeAitReportRowIdx = rowIdx;
    activeAitReportMouzaFilter = 'all';

    const statusSel = document.getElementById('aitReportPersonsStatusFilter');
    if (statusSel) statusSel.value = 'all';

    const searchInp = document.getElementById('aitReportPersonsSearchInput');
    if (searchInp) searchInp.value = '';

    const metaEl = document.getElementById('aitReportPersonsMeta');
    if (metaEl) {
        metaEl.innerText = `نام پٹواری: ${detail.patwariName} | قانون گوئی / سرکل: ${detail.revenueCircleUrdu} | پٹوار سرکلز: ${detail.patwarCirclesLabel}`;
    }

    const tabsEl = document.getElementById('aitReportPersonsMouzaTabs');
    if (tabsEl) {
        const totalCnt = detail.totalUniquePersons.length;
        const allBtn = `<button type="button" class="btn btn-sm fw-bold btn-success" data-mouza-tab="all" onclick="window.setAitReportModalMouzaFilter('all')">تمام موضع جات (${totalCnt})</button>`;
        const mouzaBtns = detail.mouzas.map(m => `
            <button type="button" class="btn btn-sm fw-bold btn-outline-success" data-mouza-tab="${encodeAttrArg(m.mouzaKey)}" onclick="window.setAitReportModalMouzaFilter('${encodeAttrArg(m.mouzaKey)}')">
                ${escHtml(m.mouzaUrdu)} (${m.persons.length})
            </button>
        `).join('');
        tabsEl.innerHTML = allBtn + mouzaBtns;
    }

    renderAitReportPersonsModalBody();

    const modalEl = document.getElementById('aitReportPersonsModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        window.bootstrap.Modal.getOrCreateInstance(modalEl).show();
    }
};

window.setAitReportModalMouzaFilter = (encodedMouzaKey) => {
    activeAitReportMouzaFilter = decodeURIComponent(encodedMouzaKey || 'all') || 'all';
    const tabsEl = document.getElementById('aitReportPersonsMouzaTabs');
    if (tabsEl) {
        tabsEl.querySelectorAll('[data-mouza-tab]').forEach(btn => {
            const btnKey = decodeURIComponent(btn.dataset.mouzaTab || 'all');
            const active = btnKey === activeAitReportMouzaFilter;
            btn.classList.toggle('btn-success', active);
            btn.classList.toggle('btn-outline-success', !active);
        });
    }
    renderAitReportPersonsModalBody();
};

function getActiveAitReportFilteredGroups() {
    const detail = currentAitReportRowDetails[activeAitReportRowIdx];
    if (!detail) {
        return {
            detail: null,
            groups: [],
            totalVisible: 0,
            totalPaidCount: 0,
            totalUnpaidCount: 0,
            totalDemandAmt: 0,
            totalPaidAmt: 0,
            totalUnpaidAmt: 0
        };
    }

    const statusFilter = (document.getElementById('aitReportPersonsStatusFilter')?.value || 'all').trim();
    const search = (document.getElementById('aitReportPersonsSearchInput')?.value || '').trim().toLowerCase();
    const searchDigits = search.replace(/[^\d]/g, '');
    const isCnicLike = /^[\d\-\s]+$/.test(search) && searchDigits.length >= 3;

    const groups = [];
    let totalVisible = 0;
    let totalPaidCount = 0;
    let totalUnpaidCount = 0;
    let totalDemandAmt = 0;
    let totalPaidAmt = 0;
    let totalUnpaidAmt = 0;

    detail.mouzas.forEach(m => {
        if (activeAitReportMouzaFilter !== 'all' && m.mouzaKey !== activeAitReportMouzaFilter) return;

        let gPaidCount = 0;
        let gUnpaidCount = 0;
        let gDemandAmt = 0;
        let gPaidAmt = 0;
        let gUnpaidAmt = 0;

        const filteredPersons = m.persons.filter(p => {
            const st = getAitPersonStatus(p);
            if (statusFilter !== 'all' && st !== statusFilter) return false;
            if (search) {
                const cnicKey = normalizeCnicKey(p.cnic);
                if (isCnicLike && cnicKey.includes(searchDigits)) return true;
                const hay = [
                    p.name, p.fatherName, p.cnic, cnicKey, p.type, st,
                    p.area, p.caste, p.remarks, m.mouzaUrdu, m.mouzaEng
                ].join(' ').toLowerCase();
                if (!hay.includes(search)) return false;
            }
            return true;
        });

        filteredPersons.forEach(p => {
            const st = getAitPersonStatus(p);
            const amt = Number(p.amount) || 0;
            gDemandAmt += amt;
            totalDemandAmt += amt;
            if (st === 'PAID') {
                gPaidCount++;
                totalPaidCount++;
                gPaidAmt += amt;
                totalPaidAmt += amt;
            } else {
                gUnpaidCount++;
                totalUnpaidCount++;
                gUnpaidAmt += amt;
                totalUnpaidAmt += amt;
            }
        });

        totalVisible += filteredPersons.length;
        groups.push({
            mouzaUrdu: m.mouzaUrdu,
            mouzaEng: m.mouzaEng,
            patwarCircle: m.patwarCircle,
            paidCount: gPaidCount,
            unpaidCount: gUnpaidCount,
            demandAmt: gDemandAmt,
            paidAmt: gPaidAmt,
            unpaidAmt: gUnpaidAmt,
            persons: filteredPersons
        });
    });

    return {
        detail,
        groups,
        totalVisible,
        totalPaidCount,
        totalUnpaidCount,
        totalDemandAmt,
        totalPaidAmt,
        totalUnpaidAmt
    };
}

function renderAitReportPersonsModalBody() {
    const bodyEl = document.getElementById('aitReportPersonsModalBody');
    const badgeEl = document.getElementById('aitReportPersonsBadge');
    const summaryTextEl = document.getElementById('aitReportPersonsSummaryText');
    if (!bodyEl) return;

    const {
        detail,
        groups,
        totalVisible,
        totalPaidCount,
        totalUnpaidCount,
        totalDemandAmt,
        totalPaidAmt,
        totalUnpaidAmt
    } = getActiveAitReportFilteredGroups();
    if (!detail) {
        bodyEl.innerHTML = '';
        return;
    }

    if (badgeEl) {
        badgeEl.innerText = `${totalVisible.toLocaleString()} افراد`;
    }
    if (summaryTextEl) {
        summaryTextEl.innerHTML = `
            <span class="me-2">کل افراد: <span class="text-dark">${totalVisible.toLocaleString()}</span></span>
            <span class="me-2">| کل رقم: <span class="text-primary">${Math.round(totalDemandAmt).toLocaleString()}</span></span>
            <span class="me-2">| <span class="text-success">✅ وصول شدہ (PAID): ${totalPaidCount.toLocaleString()} (${Math.round(totalPaidAmt).toLocaleString()})</span></span>
            <span>| <span class="text-danger">❌ بقایا (UNPAID): ${totalUnpaidCount.toLocaleString()} (${Math.round(totalUnpaidAmt).toLocaleString()})</span></span>
        `;
    }

    if (totalVisible === 0) {
        bodyEl.innerHTML = `<div class="text-center py-4 text-muted fw-bold">اس موضع یا پٹواری کے لیے AIT افراد کا کوئی ریکارڈ نہیں ملا۔</div>`;
        return;
    }

    bodyEl.innerHTML = groups.filter(g => g.persons.length > 0).map(g => `
        <div class="mb-3 border rounded overflow-hidden">
            <div class="bg-success-subtle text-dark px-3 py-2 fw-bold d-flex flex-wrap justify-content-between align-items-center gap-2 border-bottom">
                <span>🏘️ موضع: ${escHtml(g.mouzaUrdu)} <small class="text-muted">(${escHtml(g.patwarCircle)})</small></span>
                <div class="d-flex flex-wrap align-items-center gap-1">
                    <span class="badge bg-success-subtle text-success border border-success">PAID: ${g.paidCount.toLocaleString()}</span>
                    <span class="badge bg-danger-subtle text-danger border border-danger">UNPAID: ${g.unpaidCount.toLocaleString()}</span>
                    <span class="badge bg-success">${g.persons.length.toLocaleString()} افراد</span>
                </div>
            </div>
            <div class="table-responsive">
                <table class="table table-bordered table-hover table-sm align-middle text-center small mb-0">
                    <thead class="table-light">
                        <tr>
                            <th style="width:45px;">#</th>
                            <th>نام (Name)</th>
                            <th>ولدیت (Father Name)</th>
                            <th>CNIC</th>
                            <th>Type</th>
                            <th>رقم (Amount)</th>
                            <th>اسٹیٹس (Status)</th>
                            <th>موضع</th>
                            <th>رقبہ (K-M-F)</th>
                            <th>قوم</th>
                            <th>Remarks</th>
                            <th class="no-print" style="width:92px;">ایکشنز</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${g.persons.map((p, idx) => {
                            const st = getAitPersonStatus(p);
                            const amt = Number(p.amount) || 0;
                            const badgeCls = st === 'PAID' ? 'bg-success' : 'bg-danger';
                            const storedPayDt = st === 'PAID' ? normalizeAitStoredPaymentDate(p.paymentDate) : '';
                            const payDtLabel = storedPayDt === 'PREVIOUS'
                                ? 'Previous'
                                : (storedPayDt ? formatDottedDate(storedPayDt, true) : '');
                            return `
                                <tr>
                                    <td class="fw-bold">${idx + 1}</td>
                                    <td class="fw-bold text-dark">${escHtml(p.name || '-')}</td>
                                    <td>${escHtml(p.fatherName || '-')}</td>
                                    <td dir="ltr">${escHtml(p.cnic || '-')}</td>
                                    <td>${escHtml(p.type || '-')}</td>
                                    <td class="fw-bold">${amt.toLocaleString()}</td>
                                    <td>
                                        <span class="badge ${badgeCls}">${st}</span>
                                        ${payDtLabel ? `<div class="text-muted" style="font-size:0.7rem;" dir="ltr">${escHtml(payDtLabel)}</div>` : ''}
                                    </td>
                                    <td class="fw-bold">${escHtml(p.mouza || g.mouzaUrdu)}</td>
                                    <td dir="ltr">${escHtml(p.area || '-')}</td>
                                    <td>${escHtml(p.caste || '-')}</td>
                                    <td>${escHtml(p.remarks || '')}</td>
                                    <td class="no-print">
                                        <div class="d-inline-flex gap-1">
                                            <button type="button" class="btn btn-outline-primary btn-sm py-0 px-2" onclick="window.openEditAitPersonModal('${encodeAttrArg(p.id)}')" title="ترمیم">
                                                ✏️
                                            </button>
                                            <button type="button" class="btn btn-outline-danger btn-sm py-0 px-2" onclick="window.deleteAitPerson('${encodeAttrArg(p.id)}')" title="حذف">
                                                🗑️
                                            </button>
                                        </div>
                                    </td>
                                </tr>
                            `;
                        }).join('')}
                    </tbody>
                </table>
            </div>
        </div>
    `).join('');
}

function refreshAitReportAndPersonsModalIfActive() {
    if (!isAitMode()) return;
    const prevRowIdx = activeAitReportRowIdx;
    const prevMouzaFilter = activeAitReportMouzaFilter;
    const repCircle = document.getElementById('reportCircleSelect')?.value;
    if (repCircle) {
        handleGenerateReport();
    }
    const modalEl = document.getElementById('aitReportPersonsModal');
    if (modalEl && modalEl.classList.contains('show') && prevRowIdx >= 0 && currentAitReportRowDetails[prevRowIdx]) {
        activeAitReportRowIdx = prevRowIdx;
        const detail = currentAitReportRowDetails[prevRowIdx];
        const hasPrevMouza = detail.mouzas.some(m => m.mouzaKey === prevMouzaFilter);
        activeAitReportMouzaFilter = hasPrevMouza ? prevMouzaFilter : 'all';

        const tabsEl = document.getElementById('aitReportPersonsMouzaTabs');
        if (tabsEl) {
            const totalCnt = detail.totalUniquePersons.length;
            const allBtn = `<button type="button" class="btn btn-sm fw-bold ${activeAitReportMouzaFilter === 'all' ? 'btn-success' : 'btn-outline-success'}" data-mouza-tab="all" onclick="window.setAitReportModalMouzaFilter('all')">تمام موضع جات (${totalCnt})</button>`;
            const mouzaBtns = detail.mouzas.map(m => {
                const isAct = activeAitReportMouzaFilter === m.mouzaKey;
                return `<button type="button" class="btn btn-sm fw-bold ${isAct ? 'btn-success' : 'btn-outline-success'}" data-mouza-tab="${encodeAttrArg(m.mouzaKey)}" onclick="window.setAitReportModalMouzaFilter('${encodeAttrArg(m.mouzaKey)}')">${escHtml(m.mouzaUrdu)} (${m.persons.length})</button>`;
            }).join('');
            tabsEl.innerHTML = allBtn + mouzaBtns;
        }
        renderAitReportPersonsModalBody();
    }
}

function printAitPersonsGroupedSheet({ title, subtitle, groups, includePaymentCols = false }) {
    ensureAitReportPersonsDomReady();
    const sheetEl = document.getElementById('aitPersonsPrintSheet');
    if (!sheetEl) return;

    const totalPersons = groups.reduce((sum, g) => sum + (g.persons?.length || 0), 0);
    if (totalPersons === 0) {
        return alert("پرنٹ کرنے کے لیے کوئی افراد موجود نہیں ہیں۔");
    }

    let paidCountAll = 0;
    let unpaidCountAll = 0;
    let paidAmtAll = 0;
    let unpaidAmtAll = 0;
    if (includePaymentCols) {
        groups.forEach(g => {
            (g.persons || []).forEach(p => {
                const amt = Number(p.amount) || 0;
                if (getAitPersonStatus(p) === 'PAID') {
                    paidCountAll++;
                    paidAmtAll += amt;
                } else {
                    unpaidCountAll++;
                    unpaidAmtAll += amt;
                }
            });
        });
    }

    const dateStr = new Date().toLocaleDateString('ur-PK');
    const paymentMetaLine = includePaymentCols
        ? ` | وصول شدہ (PAID): ${paidCountAll.toLocaleString()} (${Math.round(paidAmtAll).toLocaleString()}) | بقایا (UNPAID): ${unpaidCountAll.toLocaleString()} (${Math.round(unpaidAmtAll).toLocaleString()})`
        : '';

    sheetEl.innerHTML = `
        <div class="ait-print-header">
            <h4 class="fw-bold mb-1">${escHtml(title)}</h4>
            <div class="small fw-bold mb-1">${escHtml(subtitle)}</div>
            <div class="small">کل افراد: ${totalPersons.toLocaleString()}${escHtml(paymentMetaLine)} | تاریخ پرنٹ: ${escHtml(dateStr)}</div>
        </div>
        ${groups.filter(g => g.persons.length > 0).map(g => `
            <div class="mb-3">
                <div class="ait-print-mouza-header d-flex justify-content-between">
                    <span>موضع: ${escHtml(g.label)}</span>
                    <span>کل افراد: ${g.persons.length.toLocaleString()}${includePaymentCols ? ` | PAID: ${g.persons.filter(p => getAitPersonStatus(p) === 'PAID').length} | UNPAID: ${g.persons.filter(p => getAitPersonStatus(p) !== 'PAID').length}` : ''}</span>
                </div>
                <table>
                    <thead>
                        <tr>
                            <th style="width:36px;">#</th>
                            <th>نام (Name)</th>
                            <th>ولدیت (Father Name)</th>
                            <th>CNIC</th>
                            <th>Type</th>
                            ${includePaymentCols ? '<th>رقم (Amount)</th><th>اسٹیٹس</th>' : ''}
                            <th>موضع</th>
                            <th>قانون گوئی</th>
                            <th>رقبہ (K-M-F)</th>
                            <th>قوم</th>
                            <th>Remarks</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${g.persons.map((p, idx) => `
                            <tr>
                                <td>${idx + 1}</td>
                                <td class="fw-bold">${escHtml(p.name || '-')}</td>
                                <td>${escHtml(p.fatherName || '-')}</td>
                                <td dir="ltr">${escHtml(p.cnic || '-')}</td>
                                <td>${escHtml(p.type || '-')}</td>
                                ${includePaymentCols ? `<td class="fw-bold">${(Number(p.amount) || 0).toLocaleString()}</td><td class="fw-bold">${getAitPersonStatus(p)}</td>` : ''}
                                <td>${escHtml(p.mouza || '-')}</td>
                                <td>${escHtml(p.circle || '-')}</td>
                                <td dir="ltr">${escHtml(p.area || '-')}</td>
                                <td>${escHtml(p.caste || '-')}</td>
                                <td>${escHtml(p.remarks || '')}</td>
                            </tr>
                        `).join('')}
                    </tbody>
                </table>
            </div>
        `).join('')}
    `;

    const cleanup = () => {
        document.body.classList.remove('printing-ait-persons');
        window.removeEventListener('afterprint', cleanup);
    };
    window.addEventListener('afterprint', cleanup);
    document.body.classList.add('printing-ait-persons');
    window.print();
    setTimeout(cleanup, 1200);
}

function printActiveAitReportPersons() {
    const { detail, groups, totalVisible } = getActiveAitReportFilteredGroups();
    if (!detail || totalVisible === 0) {
        return alert("پرنٹ کرنے کے لیے کوئی افراد موجود نہیں ہیں۔");
    }

    const statusFilter = document.getElementById('aitReportPersonsStatusFilter')?.value || 'all';
    const statusLabel = statusFilter === 'all' ? 'تمام (PAID + UNPAID)' : statusFilter;

    printAitPersonsGroupedSheet({
        title: `فہرست افراد اے آئی ٹی (AIT) — پٹواری: ${detail.patwariName}`,
        subtitle: `قانون گوئی / سرکل: ${detail.revenueCircleUrdu} | پٹوار سرکلز: ${detail.patwarCirclesLabel} | اسٹیٹس: ${statusLabel}`,
        groups: groups.map(g => ({
            label: `${g.mouzaUrdu} (${g.patwarCircle})`,
            persons: g.persons
        })),
        includePaymentCols: true
    });
}

function printCurrentAitTaxpayersList() {
    const filtered = getFilteredAitTaxpayers();
    if (filtered.length === 0) {
        return alert("پرنٹ کرنے کے لیے کوئی AIT ریکارڈ موجود نہیں ہے۔");
    }

    const byMouza = new Map();
    filtered.forEach(p => {
        const key = `${p.circle || 'غیر متعین سرکل'}___${p.mouza || 'غیر متعین موضع'}`;
        if (!byMouza.has(key)) {
            byMouza.set(key, {
                label: `${p.mouza || 'غیر متعین موضع'} (قانون گوئی: ${p.circle || 'غیر متعین سرکل'})`,
                persons: []
            });
        }
        byMouza.get(key).persons.push(p);
    });

    const cFilter = document.getElementById('aitListCircleFilter')?.value || 'all';
    const mFilter = document.getElementById('aitListMouzaFilter')?.value || 'all';

    printAitPersonsGroupedSheet({
        title: 'اے آئی ٹی (AIT) موضع وائز افراد کی فہرست',
        subtitle: `قانون گوئی: ${cFilter === 'all' ? 'تمام' : cFilter} | موضع: ${mFilter === 'all' ? 'تمام' : mFilter}`,
        groups: Array.from(byMouza.values()),
        includePaymentCols: false
    });
}

function exportActiveAitReportPersonsExcel() {
    const { detail, groups, totalVisible } = getActiveAitReportFilteredGroups();
    if (!detail || totalVisible === 0) {
        return alert("ڈاؤنلوڈ کے لیے کوئی افراد موجود نہیں ہیں۔");
    }

    const rows = [];
    let seq = 1;
    groups.forEach(g => {
        g.persons.forEach(p => {
            rows.push({
                'Sr.#': seq++,
                'Name': p.name || '',
                'Father Name': p.fatherName || '',
                'CNIC': p.cnic || '',
                'Type': p.type || '',
                'Amount': Number(p.amount) || 0,
                'Status': getAitPersonStatus(p),
                'موضع': p.mouza || g.mouzaUrdu || '',
                'پٹوار سرکل': g.patwarCircle || '',
                'قانون گوئی': p.circle || detail.revenueCircleUrdu || '',
                'رقبہ (K-M-F)': p.area || '',
                'قوم': p.caste || '',
                'Remarks': p.remarks || ''
            });
        });
    });

    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'AIT_Persons');
    XLSX.writeFile(wb, `AIT_Persons_${detail.patwariName}_${getLocalYMD(new Date())}.xlsx`);
}

// ==========================================================================
// AIT MOUZA MATCH & SPELLING REPAIR TOOL (From Master Directory)
// ==========================================================================
let currentAitMouzaMatchRows = [];
let currentAitMouzaMatchMasterOpts = [];
let currentAitMouzaMatchTargetCircle = '';
let currentAitMouzaMatchFilterKey = '';
let currentAitMouzaMatchCanonicalUrdu = '';

function toCrossScriptSkeleton(str) {
    const s = normalizeUrduMatchKey(normalizeRomanAndDigitsForMatch(str || ''));
    if (!s) return '';
    if (/[\u0600-\u06FF]/.test(s)) {
        return normalizeUrduPhoneticKey(s, true)
            .replace(/آ|أ|إ|ا|و|ی|ے|ہ|ح|ع|ئ|ء/g, '')
            .replace(/ب/g, 'b')
            .replace(/پ/g, 'p')
            .replace(/ت/g, 't')
            .replace(/ج/g, 'j')
            .replace(/چ/g, 'c')
            .replace(/خ/g, 'k')
            .replace(/د/g, 'd')
            .replace(/ر/g, 'r')
            .replace(/ز|ژ/g, 'z')
            .replace(/س/g, 's')
            .replace(/ش/g, 'x')
            .replace(/غ/g, 'g')
            .replace(/ف/g, 'f')
            .replace(/ق|ک/g, 'k')
            .replace(/گ/g, 'g')
            .replace(/ل/g, 'l')
            .replace(/م/g, 'm')
            .replace(/ن|ں/g, 'n')
            .replace(/[^a-z0-9]/g, '')
            .replace(/([a-z])\1+/g, '$1');
    }
    return s.toLowerCase()
        .replace(/kh/g, 'k')
        .replace(/gh/g, 'g')
        .replace(/sh/g, 'x')
        .replace(/ch/g, 'c')
        .replace(/th/g, 't')
        .replace(/bh/g, 'b')
        .replace(/ph/g, 'p')
        .replace(/dh/g, 'd')
        .replace(/jh/g, 'j')
        .replace(/rh/g, 'r')
        .replace(/q/g, 'k')
        .replace(/v|w/g, 'w')
        .replace(/[aeiouhyw]/g, '')
        .replace(/[^a-z0-9]/g, '')
        .replace(/([a-z])\1+/g, '$1');
}

const AIT_CIRCLE_CANONICAL_DEFS = [
    {
        canonical: 'Daira Deen Panah',
        urdu: 'دائرہ دین پناہ',
        aliases: ['daira deen panah', 'daera deen panah', 'dera deen panah', 'ddp', 'دائرہ دین پناہ', 'دائره دین پناه', 'دائرہ دینپناہ']
    },
    {
        canonical: 'Gujrat',
        urdu: 'گجرات',
        aliases: ['gujrat', 'گجرات']
    },
    {
        canonical: 'Gurmani',
        urdu: 'گرمانی',
        aliases: ['gurmani', 'گرمانی']
    },
    {
        canonical: 'Kot Addu I',
        urdu: 'کوٹ ادو 1',
        aliases: ['kot addu i', 'kot addu 1', 'kot adu i', 'kot adu 1', 'kotaddu1', 'kotaddui', 'kotadu1', 'kotadui', 'کوٹ ادو 1', 'کوٹ ادو1', 'کوٹ ادو اول', 'کوٹ ادواول']
    },
    {
        canonical: 'Kot Addu II',
        urdu: 'کوٹ ادو 2',
        aliases: ['kot addu ii', 'kot addu 2', 'kot adu ii', 'kot adu 2', 'kotaddu2', 'kotadduii', 'kotadu2', 'kotaduii', 'کوٹ ادو 2', 'کوٹ ادو2', 'کوٹ ادو دوئم', 'کوٹ ادودوئم']
    },
    {
        canonical: 'Sinawan',
        urdu: 'سنانواں',
        aliases: ['sinawan', 'sanaawan', 'sananwan', 'سنانواں', 'سنا نواں', 'سناوان', 'سنا نوان']
    }
];

function normalizeAitCircleCanonicalName(rawCircle) {
    const raw = String(rawCircle || '').trim();
    if (!raw || isAitUnassignedText(raw)) return '';
    const eng = normalizeEngKey(raw);
    const urd = normalizeUrduMatchKey(raw);
    const urdNoSpace = urd.replace(/\s+/g, '');

    for (let i = 0; i < AIT_CIRCLE_CANONICAL_DEFS.length; i++) {
        const def = AIT_CIRCLE_CANONICAL_DEFS[i];
        if (normalizeEngKey(def.canonical) === eng || normalizeUrduMatchKey(def.urdu) === urd) {
            return def.canonical;
        }
        for (let j = 0; j < def.aliases.length; j++) {
            const al = def.aliases[j];
            if (normalizeEngKey(al) === eng || (urd && normalizeUrduMatchKey(al) === urd) || (urdNoSpace && normalizeUrduMatchKey(al).replace(/\s+/g, '') === urdNoSpace)) {
                return def.canonical;
            }
        }
    }
    return raw;
}

function getCanonicalCircleUrdu(targetCircle) {
    const normC = normalizeEngKey(targetCircle);
    if (!normC) return '';
    const canonEng = normalizeAitCircleCanonicalName(targetCircle);
    const normCanon = normalizeEngKey(canonEng);
    for (let i = 0; i < AIT_CIRCLE_CANONICAL_DEFS.length; i++) {
        if (normalizeEngKey(AIT_CIRCLE_CANONICAL_DEFS[i].canonical) === normCanon) {
            return AIT_CIRCLE_CANONICAL_DEFS[i].urdu;
        }
    }
    for (let i = 0; i < masterMouzas.length; i++) {
        const m = masterMouzas[i];
        if (normalizeEngKey(m.revenueCircle) === normC && m.revenueCircleUrdu && String(m.revenueCircleUrdu).trim()) {
            return String(m.revenueCircleUrdu).trim();
        }
    }
    const lower = String(canonEng || targetCircle || '').trim().toLowerCase();
    if (urduOverrides[lower]) return urduOverrides[lower];
    if (URDU_NAME_MAP[lower]) return URDU_NAME_MAP[lower];
    return '';
}

function doesRawCircleBelongToTarget(rawCircle, targetCircle, circleCandidates) {
    const pc = String(rawCircle || '').trim();
    if (!pc || pc === 'غیر متعین سرکل') return false;
    if (normalizeEngKey(pc) === normalizeEngKey(targetCircle)) return true;

    const canonRaw = normalizeAitCircleCanonicalName(pc);
    const canonTarget = normalizeAitCircleCanonicalName(targetCircle);
    if (canonRaw && canonTarget && normalizeEngKey(canonRaw) === normalizeEngKey(canonTarget)) {
        return true;
    }

    const rawNumSig = extractNumberSignature(pc);
    const targetNumSigs = new Set(
        [targetCircle, ...(circleCandidates || [])]
            .filter(Boolean)
            .map(c => extractNumberSignature(c))
    );
    const hasAnyTargetSig = Array.from(targetNumSigs).some(Boolean);
    if ((rawNumSig || hasAnyTargetSig) && !targetNumSigs.has(rawNumSig)) {
        return false;
    }

    for (let i = 0; i < circleCandidates.length; i++) {
        const cand = circleCandidates[i];
        if (!cand) continue;
        if (scoreUrduMouzaSimilarity(cand, pc) <= 2.5) return true;
    }

    const skA = toCrossScriptSkeleton(pc);
    if (skA.length >= 4) {
        for (let i = 0; i < circleCandidates.length; i++) {
            const cand = circleCandidates[i];
            if (!cand) continue;
            if (extractNumberSignature(cand) !== rawNumSig) continue;
            const skB = toCrossScriptSkeleton(cand);
            if (skB.length >= 4) {
                const dist = urduLevenshteinDistance(skA, skB);
                const maxLen = Math.max(skA.length, skB.length);
                if (dist <= 1 || (maxLen >= 6 && dist <= 2)) return true;
            }
        }
    }
    return false;
}

function getMasterOptionsForCircle(targetCircle) {
    const normC = normalizeEngKey(targetCircle);
    const byKey = new Map();

    masterMouzas.forEach(m => {
        if (!m || normalizeEngKey(m.revenueCircle) !== normC) return;
        const k = normalizeEngKey(m.village);
        if (!k) return;
        const urdu = getMouzaUrduName(m);
        const existing = byKey.get(k);
        if (!existing || (!existing.hasExplicitUrdu && m.urduName && String(m.urduName).trim())) {
            byKey.set(k, {
                normKey: k,
                strippedKey: stripMouzaPrefix(m.village),
                village: m.village,
                urduName: urdu,
                hasExplicitUrdu: Boolean(m.urduName && String(m.urduName).trim()),
                revenueCircle: m.revenueCircle,
                revenueCircleUrdu: m.revenueCircleUrdu || '',
                phoneticNoSpace: normalizeUrduPhoneticKey(urdu, true).replace(/\s+/g, ''),
                skeletonUrdu: toCrossScriptSkeleton(urdu),
                skeletonEng: toCrossScriptSkeleton(m.village),
                modifiers: extractMouzaModifiers(urdu || m.village),
                numSig: extractNumberSignature(urdu || m.village)
            });
        }
    });

    patwarMappings.forEach(map => {
        if (!map || normalizeEngKey(map.revenueCircle) !== normC) return;
        (map.mouzas || []).forEach(v => {
            const k = normalizeEngKey(v);
            if (!k || byKey.has(k)) return;
            const urdu = toUrduName(v);
            byKey.set(k, {
                normKey: k,
                strippedKey: stripMouzaPrefix(v),
                village: v,
                urduName: urdu,
                hasExplicitUrdu: false,
                revenueCircle: map.revenueCircle,
                revenueCircleUrdu: '',
                phoneticNoSpace: normalizeUrduPhoneticKey(urdu, true).replace(/\s+/g, ''),
                skeletonUrdu: toCrossScriptSkeleton(urdu),
                skeletonEng: toCrossScriptSkeleton(v),
                modifiers: extractMouzaModifiers(urdu || v),
                numSig: extractNumberSignature(urdu || v)
            });
        });
    });

    patwarCircles.forEach(c => {
        if (!c || normalizeEngKey(c.revenueCircle) !== normC) return;
        (c.mouzas || []).forEach(v => {
            const k = normalizeEngKey(v);
            if (!k || byKey.has(k)) return;
            const urdu = toUrduName(v);
            byKey.set(k, {
                normKey: k,
                strippedKey: stripMouzaPrefix(v),
                village: v,
                urduName: urdu,
                hasExplicitUrdu: false,
                revenueCircle: c.revenueCircle,
                revenueCircleUrdu: '',
                phoneticNoSpace: normalizeUrduPhoneticKey(urdu, true).replace(/\s+/g, ''),
                skeletonUrdu: toCrossScriptSkeleton(urdu),
                skeletonEng: toCrossScriptSkeleton(v),
                modifiers: extractMouzaModifiers(urdu || v),
                numSig: extractNumberSignature(urdu || v)
            });
        });
    });

    return Array.from(byKey.values()).sort((a, b) => a.urduName.localeCompare(b.urduName, 'ur'));
}

function suggestBestMasterOptionForAitMouza(rawMouza, masterOpts) {
    if (!rawMouza || masterOpts.length === 0) {
        return { option: null, status: 'unmatched', rank: Infinity };
    }

    const rawTrim = String(rawMouza).trim();
    const rawNormUrdu = normalizeUrduMatchKey(rawTrim);
    const rawEngKey = normalizeEngKey(rawTrim);

    // Handle comma/newline-combined cell values too (e.g. "ہنجرائی غیر مستقل شرقی، مبہ مستقل غربی")
    const parts = rawTrim.split(/[،,;/\n]+/).map(s => s.trim()).filter(Boolean);
    const candidatesToTest = parts.length > 1 ? [rawTrim, ...parts] : [rawTrim];

    // 1. Exact check against Master Urdu / English
    for (let i = 0; i < masterOpts.length; i++) {
        const opt = masterOpts[i];
        const optNormUrdu = normalizeUrduMatchKey(opt.urduName);
        if (
            (rawNormUrdu && optNormUrdu && rawNormUrdu === optNormUrdu) ||
            (rawEngKey && (rawEngKey === opt.normKey || rawEngKey === opt.strippedKey))
        ) {
            return { option: opt, status: 'exact', rank: 0 };
        }
    }

    // 2. Fuzzy & cross-script ranking across candidates
    let bestOpt = null;
    let bestRank = Infinity;

    for (let cIdx = 0; cIdx < candidatesToTest.length; cIdx++) {
        const candStr = candidatesToTest[cIdx];
        const candFixed = candStr.replace(/غیرمستقل/g, 'غیر مستقل');
        const candMod = extractMouzaModifiers(candFixed);
        const candNumSig = extractNumberSignature(candFixed);
        const candPhon = normalizeUrduPhoneticKey(candFixed, true).replace(/\s+/g, '');
        const candSk = toCrossScriptSkeleton(candFixed);

        for (let i = 0; i < masterOpts.length; i++) {
            const opt = masterOpts[i];
            const optNumSig = opt.numSig !== undefined ? opt.numSig : extractNumberSignature(opt.urduName || opt.village);
            if ((candNumSig || optNumSig) && candNumSig !== optNumSig) continue;

            const sc = Math.min(
                scoreUrduMouzaSimilarity(candFixed, opt.urduName),
                scoreUrduMouzaSimilarity(candFixed, opt.village)
            );
            if (Number.isFinite(sc)) {
                if (sc < bestRank) {
                    bestRank = sc;
                    bestOpt = opt;
                }
                continue;
            }

            const modMatch = (candMod === opt.modifiers);
            const bothHaveMods = Boolean(candMod && opt.modifiers);
            // Never cross-match incompatible explicit modifiers (e.g. شرقی vs غربی or مستقل vs غیر مستقل)
            if (bothHaveMods && !modMatch) continue;

            let bestSim = 0;
            if (candPhon && opt.phoneticNoSpace) {
                const distP = urduLevenshteinDistance(candPhon, opt.phoneticNoSpace);
                const maxP = Math.max(candPhon.length, opt.phoneticNoSpace.length);
                if (maxP > 0) bestSim = Math.max(bestSim, 1 - (distP / maxP));
            }
            [opt.skeletonUrdu, opt.skeletonEng].forEach(optSk => {
                if (candSk.length >= 3 && optSk.length >= 3) {
                    const distS = urduLevenshteinDistance(candSk, optSk);
                    const maxS = Math.max(candSk.length, optSk.length);
                    if (maxS > 0) bestSim = Math.max(bestSim, 1 - (distS / maxS));
                }
            });

            const minThreshold = modMatch ? 0.56 : 0.72;
            if (bestSim >= minThreshold) {
                const penalty = modMatch ? 0 : 4.0;
                const rank = 5 + ((1 - bestSim) * 10) + penalty;
                if (rank < bestRank) {
                    bestRank = rank;
                    bestOpt = opt;
                }
            }
        }
    }

    if (bestOpt) {
        return { option: bestOpt, status: 'suggested', rank: bestRank };
    }
    return { option: null, status: 'unmatched', rank: Infinity };
}

function getAitMouzaMatchModalInnerMarkup() {
    return `
        <div class="modal fade no-print" id="aitMouzaMatchModal" tabindex="-1" aria-hidden="true">
            <div class="modal-dialog modal-xl modal-dialog-scrollable">
                <div class="modal-content">
                    <div class="modal-header bg-primary text-white">
                        <div class="d-flex flex-wrap align-items-center gap-2">
                            <h5 class="modal-title fw-bold mb-0">🔗 موضع میچنگ و درستی (ماسٹر ڈائریکٹری سے)</h5>
                            <span class="badge bg-light text-primary fw-bold" id="aitMouzaMatchSummaryBadge">0 گروپس</span>
                        </div>
                        <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal" aria-label="Close"></button>
                    </div>
                    <div class="modal-body">
                        <div class="alert alert-info py-2 small mb-2">
                            یہ ٹول منتخب <strong>1. قانونگوئی / ریونیو سرکل</strong> اور <strong>📋 موضع جات کی فہرست (Master Directory)</strong> کے اصل ناموں سے AIT فہرست کے موضع جات کا موازنہ کر کے چھوٹی موٹی املا یا اسپیس کی غلطیاں درست اور میچ کرتا ہے۔
                        </div>
                        <div class="row g-2 align-items-end mb-2 p-2 bg-light rounded border">
                            <div class="col-md-4">
                                <label class="form-label small fw-bold mb-1">1. ماسٹر قانونگوئی / ریونیو سرکل (میچ کے لیے):</label>
                                <select class="form-select form-select-sm fw-bold border-primary" id="aitMatchCircleSelect">
                                    <option value="">-- ریونیو سرکل منتخب کریں --</option>
                                </select>
                            </div>
                            <div class="col-md-4">
                                <label class="form-label small fw-bold mb-1">2. AIT فہرست کا سرکل فلٹر:</label>
                                <select class="form-select form-select-sm fw-bold border-info" id="aitMatchSourceCircleFilter">
                                    <option value="auto">خودکار: صرف منتخب سرکل سے میچ ہونے والے</option>
                                </select>
                            </div>
                            <div class="col-md-4 d-flex flex-column gap-1">
                                <div class="form-check mb-0">
                                    <input class="form-check-input" type="checkbox" id="aitMatchIncludeUnspecified">
                                    <label class="form-check-label small fw-bold" for="aitMatchIncludeUnspecified">
                                        غیر متعین سرکل کے موضع جات بھی شامل کریں
                                    </label>
                                </div>
                                <div class="d-flex align-items-center justify-content-between gap-2">
                                    <div class="form-check mb-0">
                                        <input class="form-check-input" type="checkbox" id="aitMatchOnlyPending">
                                        <label class="form-check-label small fw-bold" for="aitMatchOnlyPending">
                                            صرف تصحیح طلب / غیر میچ دکھائیں
                                        </label>
                                    </div>
                                    <button type="button" class="btn btn-outline-primary btn-sm fw-bold text-nowrap" id="btnRefreshAitMouzaSuggestions">
                                        🔄 آٹو میچ اسکین
                                    </button>
                                </div>
                            </div>
                        </div>
                        <div class="row g-2 align-items-end mb-2 p-2 bg-warning-subtle rounded border border-warning">
                            <div class="col-md-5">
                                <label class="form-label small fw-bold mb-1 text-dark">📤 موضع دوسرے سرکل میں بھیجیں (منتخب سرکل چنیں):</label>
                                <select class="form-select form-select-sm fw-bold border-warning" id="aitMatchMoveToCircleSelect">
                                    <option value="">-- سرکل منتخب کریں --</option>
                                </select>
                            </div>
                            <div class="col-md-4">
                                <div class="form-check mt-2">
                                    <input class="form-check-input" type="checkbox" id="aitMatchApplyCircleMove">
                                    <label class="form-check-label small fw-bold text-dark" for="aitMatchApplyCircleMove">
                                        موضع محفوظ کرتے وقت بھی منتخب سرکل میں بھیجیں
                                    </label>
                                </div>
                            </div>
                            <div class="col-md-3 text-end">
                                <button type="button" class="btn btn-warning btn-sm w-100 fw-bold text-dark border-dark-subtle" id="btnApplyAitCircleMoveOnly">
                                    📤 منتخب موضع اس سرکل میں بھیجیں
                                </button>
                            </div>
                        </div>
                        <div class="d-flex flex-wrap justify-content-between align-items-center gap-2 p-2 mb-2 bg-white rounded border small fw-bold" id="aitMouzaMatchStatsBar">
                            <span id="aitMouzaMatchStatsText">-</span>
                            <div class="btn-group btn-group-sm">
                                <button type="button" class="btn btn-outline-success fw-bold py-0" id="btnAitMatchSelectAllReady">☑️ تمام منتخب کریں</button>
                                <button type="button" class="btn btn-outline-secondary fw-bold py-0" id="btnAitMatchDeselectAll">☐ سب ہٹائیں</button>
                            </div>
                        </div>
                        <div id="aitMouzaMatchTableContainer"></div>
                    </div>
                    <div class="modal-footer d-flex flex-wrap justify-content-between gap-2">
                        <span class="small fw-bold text-muted" id="aitMouzaMatchSelectedCountText">تبدیلی کے لیے منتخب: 0</span>
                        <div class="d-flex flex-wrap gap-2">
                            <button type="button" class="btn btn-secondary" data-bs-dismiss="modal">بند کریں</button>
                            <button type="button" class="btn btn-warning px-3 fw-bold text-dark border-dark-subtle" id="btnFooterMoveAitMouza">
                                📤 منتخب دوسرے سرکل میں بھیجیں
                            </button>
                            <button type="button" class="btn btn-success px-4 fw-bold" id="btnApplyAitMouzaMatches">
                                ✅ منتخب موضع جات درست اور محفوظ کریں
                            </button>
                        </div>
                    </div>
                </div>
            </div>
        </div>
    `;
}

function bindAitMouzaMatchControlListeners() {
    const bindOnce = (id, event, fn) => {
        const el = document.getElementById(id);
        if (!el || el.dataset.aitMatchBound === '1') return;
        el.dataset.aitMatchBound = '1';
        el.addEventListener(event, fn);
    };
    bindOnce('aitMatchCircleSelect', 'change', () => {
        syncMoveToCircleSelectToSelectedTarget();
        renderAitMouzaMatchModalBody(true);
    });
    bindOnce('aitMatchSourceCircleFilter', 'change', () => renderAitMouzaMatchModalBody(true));
    bindOnce('aitMatchIncludeUnspecified', 'change', () => renderAitMouzaMatchModalBody(true));
    bindOnce('aitMatchOnlyPending', 'change', () => renderAitMouzaMatchModalBody(false));
    bindOnce('btnRefreshAitMouzaSuggestions', 'click', () => renderAitMouzaMatchModalBody(true));
    bindOnce('btnAitMatchSelectAllReady', 'click', () => toggleAllAitMouzaMatchSelections(true));
    bindOnce('btnAitMatchDeselectAll', 'click', () => toggleAllAitMouzaMatchSelections(false));
    bindOnce('btnFooterMoveAitMouza', 'click', () => {
        const selectedRows = currentAitMouzaMatchRows.filter(r => r.checked);
        openMoveAitMouzaFromMatchRows(selectedRows);
    });
    bindOnce('btnApplyAitMouzaMatches', 'click', handleApplyAitMouzaMatches);
    bindOnce('btnApplyAitCircleMoveOnly', 'click', handleApplyAitCircleMoveOnly);
}

function ensureAitMouzaMatchDomReady() {
    const existing = document.getElementById('aitMouzaMatchModal');
    if (existing && (!document.getElementById('aitMatchSourceCircleFilter') || !document.getElementById('aitMatchMoveToCircleSelect') || !document.getElementById('btnFooterMoveAitMouza'))) {
        existing.remove();
    }
    if (!document.getElementById('aitMouzaMatchModal')) {
        const wrap = document.createElement('div');
        wrap.innerHTML = getAitMouzaMatchModalInnerMarkup();
        document.body.appendChild(wrap.firstElementChild);
    }
    bindAitMouzaMatchControlListeners();
}

function syncMoveToCircleSelectToSelectedTarget() {
    const targetCircle = (document.getElementById('aitMatchCircleSelect')?.value || '').trim();
    const moveSel = document.getElementById('aitMatchMoveToCircleSelect');
    if (!moveSel) return;
    if (!targetCircle) {
        moveSel.value = '';
        return;
    }
    const dominantExisting = resolveDominantExistingAitCircleForTarget(targetCircle);
    const hasOpt = Array.from(moveSel.options).some(o => o.value === dominantExisting);
    moveSel.value = hasOpt ? dominantExisting : '';
}

function populateAitMouzaMatchCircleHelpers() {
    const sourceFilterSel = document.getElementById('aitMatchSourceCircleFilter');
    const moveSel = document.getElementById('aitMatchMoveToCircleSelect');

    if (sourceFilterSel) {
        const prevVal = sourceFilterSel.value || 'auto';
        const counts = new Map();
        aitTaxpayers.forEach(p => {
            if (!p) return;
            const disp = String(p.circle || '').trim() || 'غیر متعین سرکل';
            counts.set(disp, (counts.get(disp) || 0) + 1);
        });
        const sortedCircles = Array.from(counts.entries()).sort((a, b) => a[0].localeCompare(b[0], 'ur'));
        sourceFilterSel.innerHTML =
            `<option value="auto">خودکار: صرف منتخب سرکل سے میچ ہونے والے</option>` +
            `<option value="__all__">تمام AIT سرکلز دکھائیں (${aitTaxpayers.length.toLocaleString()} افراد)</option>` +
            sortedCircles.map(([name, cnt]) => `<option value="${escHtml(name)}">${escHtml(name)} (${cnt.toLocaleString()} افراد)</option>`).join('');
        if (prevVal === 'auto' || prevVal === '__all__' || counts.has(prevVal)) {
            sourceFilterSel.value = prevVal;
        } else {
            sourceFilterSel.value = 'auto';
        }
    }

    if (moveSel) {
        const prevMoveVal = moveSel.value || '';
        const options = getAvailableAitDestinationCircles();
        moveSel.innerHTML = `<option value="">-- سرکل منتخب کریں --</option>` +
            options.map(opt => `<option value="${escHtml(opt.value)}">${escHtml(opt.label)}</option>`).join('');
        if (prevMoveVal && options.some(o => o.value === prevMoveVal)) {
            moveSel.value = prevMoveVal;
        }
    }
}

function openAitMouzaMatchModal() {
    ensureAitMouzaMatchDomReady();

    const circleSel = document.getElementById('aitMatchCircleSelect');
    const reportSel = document.getElementById('reportCircleSelect');
    const circles = getUniqueCircles();

    if (circleSel) {
        const preferred = (reportSel && reportSel.value) ? reportSel.value : (circles[0] || '');
        circleSel.innerHTML = `<option value="">-- ریونیو سرکل منتخب کریں --</option>` +
            circles.map(c => {
                const canonical = getCanonicalCircleUrdu(c);
                const disp = canonical || toUrduName(c);
                const label = (disp && disp !== c) ? `${disp} (${c})` : c;
                return `<option value="${escHtml(c)}">${escHtml(label)}</option>`;
            }).join('');
        if (preferred && circles.includes(preferred)) {
            circleSel.value = preferred;
        }
    }

    populateAitMouzaMatchCircleHelpers();
    syncMoveToCircleSelectToSelectedTarget();

    const unspecChk = document.getElementById('aitMatchIncludeUnspecified');
    if (unspecChk) {
        const hasUnspec = aitTaxpayers.some(p => !p.circle || p.circle === 'غیر متعین سرکل');
        if (hasUnspec && aitTaxpayers.every(p => !p.circle || p.circle === 'غیر متعین سرکل')) {
            unspecChk.checked = true;
        }
    }

    renderAitMouzaMatchModalBody(true);

    const modalEl = document.getElementById('aitMouzaMatchModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        window.bootstrap.Modal.getOrCreateInstance(modalEl).show();
    }
}

function renderAitMouzaMatchModalBody(recomputeSuggestions = true) {
    const container = document.getElementById('aitMouzaMatchTableContainer');
    const badgeEl = document.getElementById('aitMouzaMatchSummaryBadge');
    const statsEl = document.getElementById('aitMouzaMatchStatsText');
    const targetCircle = (document.getElementById('aitMatchCircleSelect')?.value || '').trim();
    const sourceCircleFilter = (document.getElementById('aitMatchSourceCircleFilter')?.value || 'auto').trim();
    const includeUnspecified = Boolean(document.getElementById('aitMatchIncludeUnspecified')?.checked);
    const onlyPending = Boolean(document.getElementById('aitMatchOnlyPending')?.checked);

    if (!container) return;

    if (aitTaxpayers.length === 0) {
        currentAitMouzaMatchRows = [];
        currentAitMouzaMatchMasterOpts = [];
        currentAitMouzaMatchFilterKey = '';
        if (badgeEl) badgeEl.innerText = '0 گروپس';
        if (statsEl) statsEl.innerText = 'AIT فہرست خالی ہے۔';
        updateAitMouzaMatchSelectedCount();
        container.innerHTML = `<div class="text-center py-4 text-muted fw-bold">کوئی AIT ٹیکس دہندگان موجود نہیں ہیں۔ پہلے AIT ایکسل اپلوڈ کریں یا مینوئل شامل کریں۔</div>`;
        return;
    }

    if (!targetCircle) {
        currentAitMouzaMatchRows = [];
        currentAitMouzaMatchMasterOpts = [];
        currentAitMouzaMatchFilterKey = '';
        if (badgeEl) badgeEl.innerText = '0 گروپس';
        if (statsEl) statsEl.innerText = 'پہلے قانونگوئی / ریونیو سرکل منتخب کریں۔';
        updateAitMouzaMatchSelectedCount();
        container.innerHTML = `<div class="text-center py-4 text-muted fw-bold">براہ کرم اوپر سے 1. ماسٹر قانونگوئی / ریونیو سرکل منتخب کریں۔</div>`;
        return;
    }

    const filterKey = `${targetCircle}|||${sourceCircleFilter}|||${includeUnspecified ? 1 : 0}`;
    if (recomputeSuggestions || currentAitMouzaMatchTargetCircle !== targetCircle || currentAitMouzaMatchFilterKey !== filterKey) {
        currentAitMouzaMatchTargetCircle = targetCircle;
        currentAitMouzaMatchFilterKey = filterKey;
        currentAitMouzaMatchMasterOpts = getMasterOptionsForCircle(targetCircle);
        currentAitMouzaMatchCanonicalUrdu = getCanonicalCircleUrdu(targetCircle);

        const circleCandSet = new Set([targetCircle]);
        const autoU = toUrduName(targetCircle);
        if (autoU) circleCandSet.add(autoU);
        if (currentAitMouzaMatchCanonicalUrdu) circleCandSet.add(currentAitMouzaMatchCanonicalUrdu);
        masterMouzas.forEach(m => {
            if (normalizeEngKey(m.revenueCircle) === normalizeEngKey(targetCircle) && m.revenueCircleUrdu) {
                circleCandSet.add(m.revenueCircleUrdu);
            }
        });
        const circleCandidates = Array.from(circleCandSet);

        const groupMap = new Map();
        const circleNameFreq = new Map();

        aitTaxpayers.forEach((p, idx) => {
            if (!p) return;
            const pc = String(p.circle || '').trim();
            const isUnspec = !pc || pc === 'غیر متعین سرکل';
            const dispCircle = pc || 'غیر متعین سرکل';

            let circleOk = false;
            if (sourceCircleFilter === '__all__') {
                circleOk = true;
            } else if (sourceCircleFilter !== 'auto') {
                circleOk = (dispCircle === sourceCircleFilter);
            } else {
                circleOk = isUnspec ? includeUnspecified : doesRawCircleBelongToTarget(pc, targetCircle, circleCandidates);
            }
            if (!circleOk) return;

            if (!isUnspec && /[\u0600-\u06FF]/.test(pc)) {
                circleNameFreq.set(pc, (circleNameFreq.get(pc) || 0) + 1);
            }

            const dispMouza = String(p.mouza || '').trim() || 'غیر متعین موضع';
            const gKey = `${normalizeEngKey(dispCircle)}___${normalizeEngKey(dispMouza)}`;
            if (!groupMap.has(gKey)) {
                groupMap.set(gKey, {
                    key: gKey,
                    rawCircle: dispCircle,
                    rawMouza: dispMouza,
                    isUnspecified: isUnspec,
                    indices: []
                });
            }
            groupMap.get(gKey).indices.push(idx);
        });

        if (!currentAitMouzaMatchCanonicalUrdu && circleNameFreq.size > 0) {
            let topUrdu = '';
            let topCnt = -1;
            circleNameFreq.forEach((cnt, name) => {
                if (cnt > topCnt) {
                    topCnt = cnt;
                    topUrdu = name;
                }
            });
            currentAitMouzaMatchCanonicalUrdu = topUrdu;
        }

        currentAitMouzaMatchRows = Array.from(groupMap.values())
            .sort((a, b) => (a.isUnspecified === b.isUnspecified ? a.rawMouza.localeCompare(b.rawMouza, 'ur') : (a.isUnspecified ? 1 : -1)))
            .map(g => {
                const suggestion = suggestBestMasterOptionForAitMouza(g.rawMouza, currentAitMouzaMatchMasterOpts);
                const selectedMasterKey = suggestion.option ? suggestion.option.normKey : '';
                const needsCircleOrLockFix = Boolean(
                    g.isUnspecified ||
                    g.indices.some(i => {
                        const rec = aitTaxpayers[i];
                        return !rec.matchLocked || normalizeEngKey(rec.matchedCircle) !== normalizeEngKey(targetCircle) || rec.matchedMouzaKey !== selectedMasterKey;
                    })
                );
                const autoChecked = Boolean(selectedMasterKey && (suggestion.status !== 'exact' || needsCircleOrLockFix));
                return {
                    ...g,
                    status: suggestion.status,
                    selectedMasterKey,
                    checked: autoChecked
                };
            });
    }

    if (currentAitMouzaMatchMasterOpts.length === 0) {
        if (badgeEl) badgeEl.innerText = '0 ماسٹر موضع';
        if (statsEl) statsEl.innerText = 'اس سرکل کے لیے ماسٹر ڈائریکٹری میں کوئی موضع موجود نہیں ہے۔';
        updateAitMouzaMatchSelectedCount();
        container.innerHTML = `<div class="text-center py-4 text-danger fw-bold">منتخب سرکل "${escHtml(targetCircle)}" کے لیے 📋 موضع جات کی فہرست (Master Directory) میں کوئی موضع موجود نہیں ہے۔ پہلے ماسٹر ایکسل یا مینوئل موضع شامل کریں۔</div>`;
        return;
    }

    const totalGroups = currentAitMouzaMatchRows.length;
    const totalPersons = currentAitMouzaMatchRows.reduce((s, r) => s + r.indices.length, 0);
    const exactCount = currentAitMouzaMatchRows.filter(r => r.status === 'exact').length;
    const suggestedCount = currentAitMouzaMatchRows.filter(r => r.status === 'suggested').length;
    const unmatchedCount = currentAitMouzaMatchRows.filter(r => r.status === 'unmatched').length;

    if (badgeEl) badgeEl.innerText = `${totalGroups} گروپس (${totalPersons.toLocaleString()} افراد)`;
    if (statsEl) {
        statsEl.innerHTML = `
            <span class="me-2">ماسٹر موضع جات: <span class="text-primary">${currentAitMouzaMatchMasterOpts.length}</span></span>
            <span class="me-2">| <span class="text-success">✅ مکمل میچ: ${exactCount}</span></span>
            <span class="me-2">| <span class="text-warning-emphasis">✨ تجویز کردہ: ${suggestedCount}</span></span>
            <span>| <span class="text-danger">⚠️ غیر میچ: ${unmatchedCount}</span></span>
        `;
    }

    const visibleRows = currentAitMouzaMatchRows
        .map((r, idx) => ({ r, idx }))
        .filter(({ r }) => !onlyPending || r.status !== 'exact' || r.checked);

    updateAitMouzaMatchSelectedCount();

    if (totalGroups === 0) {
        container.innerHTML = `<div class="text-center py-4 text-muted fw-bold">منتخب فلٹر کے تحت کوئی ریکارڈ نہیں ملا۔ اگر آپ کسی دوسرے سرکل کے موضع جات دیکھ کر دوسرے سرکل میں بھیجنا چاہتے ہیں تو اوپر "2. AIT فہرست کا سرکل فلٹر" سے مطلوبہ سرکل یا "تمام AIT سرکلز" منتخب کریں۔</div>`;
        return;
    }

    if (visibleRows.length === 0) {
        container.innerHTML = `<div class="text-center py-4 text-success fw-bold">✅ اس سرکل کے تمام موضع جات پہلے سے ماسٹر ڈائریکٹری کے ساتھ مکمل میچ ہیں!</div>`;
        return;
    }

    const buildOptionsHtml = (selectedKey) => {
        return `<option value="">-- تبدیلی نہ کریں (Skip) --</option>` +
            currentAitMouzaMatchMasterOpts.map(opt => {
                const label = opt.urduName && normalizeEngKey(opt.urduName) !== opt.normKey
                    ? `${opt.urduName} (${opt.village})`
                    : opt.urduName || opt.village;
                return `<option value="${escHtml(opt.normKey)}" ${opt.normKey === selectedKey ? 'selected' : ''}>${escHtml(label)}</option>`;
            }).join('');
    };

    container.innerHTML = `
        <div class="table-responsive">
            <table class="table table-bordered table-hover table-sm align-middle text-center small mb-0">
                <thead class="table-primary">
                    <tr>
                        <th style="width:40px;">#</th>
                        <th style="width:65px;">منتخب کریں</th>
                        <th>AIT سرکل</th>
                        <th>AIT فہرست میں نام موضع</th>
                        <th>افراد</th>
                        <th>اسٹیٹس</th>
                        <th style="min-width:230px;">ماسٹر ڈائریکٹری کا اصل موضع</th>
                        <th style="width:95px;">سرکل منتقلی</th>
                    </tr>
                </thead>
                <tbody>
                    ${visibleRows.map(({ r, idx }, dispIdx) => {
                        let statusBadge = '<span class="badge bg-danger">⚠️ غیر میچ</span>';
                        if (r.status === 'exact') {
                            statusBadge = '<span class="badge bg-success">✅ مکمل میچ</span>';
                        } else if (r.status === 'suggested') {
                            statusBadge = '<span class="badge bg-warning text-dark">✨ تجویز کردہ</span>';
                        }
                        return `
                            <tr class="${r.checked ? 'table-success-subtle' : ''}">
                                <td class="fw-bold">${dispIdx + 1}</td>
                                <td>
                                    <input type="checkbox" class="form-check-input ait-match-row-check" data-row-idx="${idx}" ${r.checked ? 'checked' : ''}>
                                </td>
                                <td class="fw-bold ${r.isUnspecified ? 'text-danger' : 'text-primary'}">${escHtml(r.rawCircle)}</td>
                                <td class="fw-bold text-dark fs-6">${escHtml(r.rawMouza)}</td>
                                <td class="fw-bold">${r.indices.length.toLocaleString()}</td>
                                <td>${statusBadge}</td>
                                <td>
                                    <select class="form-select form-select-sm fw-bold border-primary ait-match-row-select" data-row-idx="${idx}">
                                        ${buildOptionsHtml(r.selectedMasterKey)}
                                    </select>
                                </td>
                                <td>
                                    <button type="button" class="btn btn-outline-warning text-dark btn-sm py-0 px-2 fw-bold text-nowrap ait-match-row-move-btn" data-row-idx="${idx}" title="یہ موضع کسی دوسرے سرکل میں بھیجیں">
                                        📤 بھیجیں
                                    </button>
                                </td>
                            </tr>
                        `;
                    }).join('')}
                </tbody>
            </table>
        </div>
    `;

    container.querySelectorAll('.ait-match-row-select').forEach(sel => {
        sel.addEventListener('change', () => {
            const idx = parseInt(sel.dataset.rowIdx || '-1', 10);
            const row = currentAitMouzaMatchRows[idx];
            if (!row) return;
            row.selectedMasterKey = sel.value || '';
            row.checked = Boolean(row.selectedMasterKey);
            const chk = container.querySelector(`.ait-match-row-check[data-row-idx="${idx}"]`);
            if (chk) {
                chk.checked = row.checked;
                chk.closest('tr')?.classList.toggle('table-success-subtle', row.checked);
            }
            updateAitMouzaMatchSelectedCount();
        });
    });

    container.querySelectorAll('.ait-match-row-check').forEach(chk => {
        chk.addEventListener('change', () => {
            const idx = parseInt(chk.dataset.rowIdx || '-1', 10);
            const row = currentAitMouzaMatchRows[idx];
            if (!row) return;
            row.checked = Boolean(chk.checked);
            chk.closest('tr')?.classList.toggle('table-success-subtle', row.checked);
            updateAitMouzaMatchSelectedCount();
        });
    });

    container.querySelectorAll('.ait-match-row-move-btn').forEach(btn => {
        btn.addEventListener('click', () => {
            const idx = parseInt(btn.dataset.rowIdx || '-1', 10);
            const row = currentAitMouzaMatchRows[idx];
            if (!row) return;
            openMoveAitMouzaFromMatchRows([row]);
        });
    });
}

function updateAitMouzaMatchSelectedCount() {
    const el = document.getElementById('aitMouzaMatchSelectedCountText');
    if (!el) return;
    const selectedAll = currentAitMouzaMatchRows.filter(r => r.checked);
    const mouzaReady = selectedAll.filter(r => r.selectedMasterKey);
    const personsCount = selectedAll.reduce((s, r) => s + r.indices.length, 0);
    el.innerText = `منتخب گروپس: ${selectedAll.length} (${personsCount.toLocaleString()} افراد) | موضع میچ منتخب: ${mouzaReady.length}`;
}

function toggleAllAitMouzaMatchSelections(checked) {
    const onlyPending = Boolean(document.getElementById('aitMatchOnlyPending')?.checked);
    currentAitMouzaMatchRows.forEach(r => {
        if (!checked) {
            r.checked = false;
            return;
        }
        const isVisible = !onlyPending || r.status !== 'exact' || r.checked;
        if (isVisible) r.checked = true;
    });
    const container = document.getElementById('aitMouzaMatchTableContainer');
    if (container) {
        container.querySelectorAll('.ait-match-row-check').forEach(chk => {
            const idx = parseInt(chk.dataset.rowIdx || '-1', 10);
            const row = currentAitMouzaMatchRows[idx];
            const isChecked = Boolean(row && row.checked);
            chk.checked = isChecked;
            chk.closest('tr')?.classList.toggle('table-success-subtle', isChecked);
        });
    }
    updateAitMouzaMatchSelectedCount();
}

function findMatchingMasterCircleForName(circleName) {
    const raw = String(circleName || '').trim();
    if (!raw || raw === 'غیر متعین سرکل') return '';
    const canonRaw = normalizeAitCircleCanonicalName(raw);
    const normCanonRaw = normalizeEngKey(canonRaw);
    const circles = getUniqueCircles();
    for (let i = 0; i < circles.length; i++) {
        const mc = circles[i];
        const canonMc = normalizeAitCircleCanonicalName(mc);
        if (normCanonRaw && normalizeEngKey(canonMc) === normCanonRaw) return mc;
    }
    for (let i = 0; i < circles.length; i++) {
        const mc = circles[i];
        const canonU = getCanonicalCircleUrdu(mc);
        const autoU = toUrduName(mc);
        const cands = [mc, canonU, autoU].filter(Boolean);
        if (doesRawCircleBelongToTarget(raw, mc, cands)) return mc;
    }
    return '';
}

async function handleApplyAitCircleMoveOnly() {
    const selEl = document.getElementById('aitMatchMoveToCircleSelect');
    const destCircle = String(selEl?.value || '').trim();
    if (!destCircle) {
        selEl?.focus();
        return alert("براہ کرم فہرست سے مطلوبہ سرکل منتخب کریں جس میں یہ موضع بھیجنا ہے۔");
    }

    const selectedRows = currentAitMouzaMatchRows.filter(r => r.checked);
    if (selectedRows.length === 0) {
        return alert("براہ کرم کم از کم ایک موضع (checkbox) منتخب کریں جسے دوسرے سرکل میں بھیجنا ہے۔");
    }

    const matchingMasterCircle = findMatchingMasterCircleForName(destCircle);
    const touchedRecords = [];

    selectedRows.forEach(row => {
        row.indices.forEach(pIdx => {
            const p = aitTaxpayers[pIdx];
            if (!p) return;
            p.circle = destCircle;
            p.matchedCircle = '';
            p.matchedMouzaKey = '';
            p.matchedMouzaStrippedKey = '';
            p.matchedMouzaKeys = [];
            p.matchLocked = false;
            touchedRecords.push(p);
        });
    });

    if (touchedRecords.length === 0) return;

    if (matchingMasterCircle) {
        resolveAitTaxpayerLinks(touchedRecords);
    }
    touchedRecords.forEach(p => { p.matchLocked = true; });

    await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
    await syncAitMouzaTotalsToMaster([], { skipReportRefresh: true });

    populateAitListFilterDropdowns();
    renderAitModalIfOpen();

    const repCircleSel = document.getElementById('reportCircleSelect');
    if (repCircleSel) {
        if (matchingMasterCircle && !repCircleSel.value) {
            repCircleSel.value = matchingMasterCircle;
        }
        if (repCircleSel.value) {
            handleGenerateReport();
        }
    }

    populateAitMouzaMatchCircleHelpers();
    renderAitMouzaMatchModalBody(true);
    alert(`✅ ${selectedRows.length} موضع جات (${touchedRecords.length.toLocaleString()} افراد) کامیابی سے "${destCircle}" سرکل میں بھیج دیے گئے!`);
}

async function handleApplyAitMouzaMatches() {
    const moveChecked = Boolean(document.getElementById('aitMatchApplyCircleMove')?.checked);
    const destMoveCircle = String(document.getElementById('aitMatchMoveToCircleSelect')?.value || '').trim();
    const useExplicitMove = Boolean(moveChecked && destMoveCircle);

    const selectedRows = currentAitMouzaMatchRows.filter(r => r.checked && (r.selectedMasterKey || useExplicitMove));
    if (selectedRows.length === 0) {
        return alert("براہ کرم کم از کم ایک موضع منتخب کریں جس کے آگے ماسٹر ڈائریکٹری کا صحیح موضع چنا گیا ہو (یا سرکل منتقلی کا آپشن آن کریں)۔");
    }

    const optByKey = new Map(currentAitMouzaMatchMasterOpts.map(o => [o.normKey, o]));
    const targetCircle = currentAitMouzaMatchTargetCircle;
    const dominantExistingCircle = resolveDominantExistingAitCircleForTarget(targetCircle);
    const moveMasterCircle = useExplicitMove ? findMatchingMasterCircleForName(destMoveCircle) : '';
    const moveTouchesDifferentCircle = Boolean(useExplicitMove && moveMasterCircle !== targetCircle);

    let updatedGroups = 0;
    let updatedPersons = 0;
    const recordsToReResolve = [];

    selectedRows.forEach(row => {
        const opt = row.selectedMasterKey ? optByKey.get(row.selectedMasterKey) : null;
        if (!opt && !useExplicitMove) return;

        updatedGroups++;
        const officialUrduMouza = opt ? (opt.urduName || opt.village) : '';
        const lockedKeys = opt ? Array.from(new Set([opt.normKey, opt.strippedKey].filter(Boolean))) : [];

        row.indices.forEach(pIdx => {
            const p = aitTaxpayers[pIdx];
            if (!p) return;

            if (opt) {
                p.mouza = officialUrduMouza;
            }

            if (useExplicitMove) {
                p.circle = destMoveCircle;
            } else if (!p.circle || p.circle === 'غیر متعین سرکل') {
                p.circle = dominantExistingCircle || currentAitMouzaMatchCanonicalUrdu || toUrduName(targetCircle) || targetCircle;
            } else if (dominantExistingCircle && doesRawCircleBelongToTarget(p.circle, targetCircle, [targetCircle, currentAitMouzaMatchCanonicalUrdu, dominantExistingCircle].filter(Boolean))) {
                p.circle = dominantExistingCircle;
            }

            if (opt && !moveTouchesDifferentCircle) {
                p.matchedCircle = targetCircle;
                p.matchedMouzaKey = opt.normKey;
                p.matchedMouzaStrippedKey = opt.strippedKey;
                p.matchedMouzaKeys = lockedKeys;
                p.matchLocked = true;
            } else {
                p.matchedCircle = '';
                p.matchedMouzaKey = '';
                p.matchedMouzaStrippedKey = '';
                p.matchedMouzaKeys = [];
                p.matchLocked = false;
                recordsToReResolve.push(p);
            }
            updatedPersons++;
        });
    });

    if (updatedPersons === 0) return;

    if (recordsToReResolve.length > 0) {
        if (moveMasterCircle) {
            resolveAitTaxpayerLinks(recordsToReResolve);
        }
        recordsToReResolve.forEach(p => { p.matchLocked = true; });
    }

    await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
    await syncAitMouzaTotalsToMaster([], { skipReportRefresh: true });

    populateAitListFilterDropdowns();
    renderAitModalIfOpen();

    const repCircleSel = document.getElementById('reportCircleSelect');
    if (repCircleSel) {
        if (!repCircleSel.value && targetCircle) {
            repCircleSel.value = targetCircle;
        }
        if (repCircleSel.value) {
            handleGenerateReport();
        }
    }

    populateAitMouzaMatchCircleHelpers();
    renderAitMouzaMatchModalBody(true);
    alert(`✅ ${updatedGroups} موضع جات (${updatedPersons.toLocaleString()} افراد) کامیابی سے محفوظ ہو گئے!`);
}

// ==========================================================================
// 7. DAILY RECOVERY LEDGER, TEHSIL / DISTRICT BOR STATEMENTS & BULK EDIT
// ==========================================================================
function getActiveTodayDateKey() {
    const val = (document.getElementById('repTodayDate')?.value || '').trim();
    const norm = normalizeAitGovDateToIso(val);
    return norm || getLocalYMD(new Date());
}

function initializeReportDateDefaults(options = {}) {
    const now = new Date();
    const todayStr = getLocalYMD(now);
    const firstOfMonth = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-01`;
    const yest = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 1);
    const yesterdayStr = (yest.getMonth() === now.getMonth() && yest.getFullYear() === now.getFullYear())
        ? getLocalYMD(yest)
        : firstOfMonth;

    const fromEl = document.getElementById('repFromDate');
    const toEl = document.getElementById('repToDate');
    const todayEl = document.getElementById('repTodayDate');
    if (fromEl && !fromEl.value) fromEl.value = firstOfMonth;
    if (toEl && (!toEl.value || (options.refreshTodayIfStale && toEl.dataset.autoDate && toEl.value === toEl.dataset.autoDate))) {
        toEl.value = yesterdayStr;
        toEl.dataset.autoDate = yesterdayStr;
    }
    if (todayEl && (!todayEl.value || (options.refreshTodayIfStale && todayEl.dataset.autoDate && todayEl.value === todayEl.dataset.autoDate))) {
        todayEl.value = todayStr;
        todayEl.dataset.autoDate = todayStr;
    }
}

function formatDottedDate(isoDateStr, twoDigitYear = false) {
    if (!isoDateStr || !/^\d{4}-\d{2}-\d{2}$/.test(isoDateStr)) return String(isoDateStr || '-');
    const [y, m, d] = isoDateStr.split('-');
    return `${d}.${m}.${twoDigitYear ? y.slice(2) : y}`;
}

function makeLedgerKey(circleName, year, season, mode = activeWbMode) {
    const normC = normalizeEngKey(circleName);
    const yr = String(year || '2026').trim();
    const normS = isAitMode(mode) ? 'all' : normalizeEngKey(normalizeSeasonValue(season, 'Kharif'));
    return `${normC}___${yr}___${normS}`;
}

function captureCirclePaidMap(mode = activeWbMode) {
    const map = new Map();
    const ait = isAitMode(mode);
    const yr = (document.getElementById('reportYearSelect')?.value || '2026').trim();
    if (ait && aitTaxpayers.length > 0) {
        const resolveCache = new Map();
        aitTaxpayers.forEach(p => {
            if (!p || getAitPersonStatus(p) !== 'PAID') return;
            const c = resolveAitTaxpayerCircleForLedger(p, resolveCache);
            if (!c) return;
            const key = makeLedgerKey(c, yr, 'all', 'ait');
            map.set(key, (map.get(key) || 0) + (Number(p.amount) || 0));
        });
        const seenMasterFallback = new Set();
        masterMouzas.forEach(m => {
            if (!m || !m.revenueCircle) return;
            const key = makeLedgerKey(m.revenueCircle, yr, 'all', 'ait');
            if (map.has(key)) return;
            const vk = `${key}___${normalizeEngKey(m.village || '')}`;
            if (seenMasterFallback.has(vk)) return;
            seenMasterFallback.add(vk);
            map.set(key, (map.get(key) || 0) + (Number(m.paidAmount) || 0));
        });
        return map;
    }

    masterMouzas.forEach(m => {
        if (!m || !m.revenueCircle) return;
        const key = makeLedgerKey(m.revenueCircle, m.year || '2026', m.season || 'Kharif', mode);
        map.set(key, (map.get(key) || 0) + (Number(m.paidAmount) || 0));
    });
    return map;
}

function recordCirclePaidDeltasIntoLedger(beforeMap, afterMap, dateKey = getActiveTodayDateKey(), mode = activeWbMode) {
    const validIsoDate = normalizeAitGovDateToIso(dateKey);
    if (!afterMap || !validIsoDate) return false;
    let changed = false;
    afterMap.forEach((afterVal, key) => {
        const beforeVal = beforeMap.has(key) ? (beforeMap.get(key) || 0) : 0;
        const delta = Math.round(afterVal - beforeVal);
        if (delta === 0) return;
        if (!dailyRecoveryLedger[key] || typeof dailyRecoveryLedger[key] !== 'object') {
            dailyRecoveryLedger[key] = {};
        }
        const prevDateAmt = Number(dailyRecoveryLedger[key][validIsoDate]) || 0;
        const nextAmt = Math.max(0, prevDateAmt + delta);
        if (nextAmt > 0) {
            dailyRecoveryLedger[key][validIsoDate] = nextAmt;
        } else {
            delete dailyRecoveryLedger[key][validIsoDate];
        }
        changed = true;
    });
    if (changed) {
        if (activeUid) saveUserCache(activeUid, 'daily_ledger', dailyRecoveryLedger, mode);
        schedulePortalStateSync();
    }
    return changed;
}

function getAitTaxpayerPaidSummaryForCircle(circleName) {
    const byDate = {};
    let previousTotal = 0;
    let datedTotal = 0;
    let paidTotal = 0;
    const normC = normalizeEngKey(normalizeAitCircleCanonicalName(circleName) || circleName);
    if (!normC || !Array.isArray(aitTaxpayers) || aitTaxpayers.length === 0) {
        return { byDate, previousTotal, datedTotal, paidTotal };
    }
    const resolveCache = new Map();
    aitTaxpayers.forEach(p => {
        if (!p || isAitRecordUnassigned(p) || getAitPersonStatus(p) !== 'PAID') return;
        const canonC = resolveAitTaxpayerCircleForLedger(p, resolveCache);
        const normCanon = canonC ? normalizeEngKey(normalizeAitCircleCanonicalName(canonC) || canonC) : '';
        if (!normCanon || normCanon !== normC) return;
        const amt = Number(p.amount) || 0;
        paidTotal += amt;
        const storedDt = normalizeAitStoredPaymentDate(p.paymentDate);
        if (storedDt === 'PREVIOUS') {
            previousTotal += amt;
            return;
        }
        const dt = normalizeAitGovDateToIso(storedDt);
        if (!dt) return;
        byDate[dt] = (byDate[dt] || 0) + amt;
        datedTotal += amt;
    });
    return { byDate, previousTotal, datedTotal, paidTotal };
}

function getAitTaxpayerPaidByDateForCircle(circleName) {
    return getAitTaxpayerPaidSummaryForCircle(circleName).byDate;
}

function getCircleDateBreakdown(circleName, year, season, totalPaid, fromDate, toDate, todayDate) {
    const normC = normalizeEngKey(circleName);
    const yr = String(year || '2026').trim();
    const ait = isAitMode();
    const primaryKey = makeLedgerKey(circleName, yr, season);

    const todayYMD = normalizeAitGovDateToIso(todayDate) || getLocalYMD(new Date());
    const fromYMD = normalizeAitGovDateToIso(fromDate) || '';
    const cappedPaid = Math.max(0, Math.round(Number(totalPaid) || 0));

    const ledgerByDate = {};
    const collectDates = (entry) => {
        if (!entry || typeof entry !== 'object') return;
        Object.keys(entry).forEach(dt => {
            const normDt = normalizeAitGovDateToIso(dt);
            if (!normDt) return;
            ledgerByDate[normDt] = (ledgerByDate[normDt] || 0) + (Number(entry[dt]) || 0);
        });
    };

    if (ait) {
        const prefix = `${normC}___${yr}___`;
        Object.keys(dailyRecoveryLedger || {}).forEach(k => {
            if (k.startsWith(prefix)) collectDates(dailyRecoveryLedger[k]);
        });
    } else {
        collectDates(dailyRecoveryLedger[primaryKey]);
    }

    let rawToday = 0;
    let rawRange = 0;

    if (ait && aitTaxpayers.length > 0) {
        // Compute strictly from PAID AIT taxpayer challans' paymentDate (YYYY-MM-DD vs PREVIOUS)
        const taxpayerSummary = getAitTaxpayerPaidSummaryForCircle(circleName);
        const taxpayerByDate = taxpayerSummary.byDate;
        Object.keys(taxpayerByDate).forEach(dt => {
            const amt = Math.max(0, Number(taxpayerByDate[dt]) || 0);
            if (dt === todayYMD) {
                rawToday += amt;
            } else if (fromYMD && dt >= fromYMD && dt < todayYMD) {
                rawRange += amt;
            }
        });

        // Allow non-overlapping manual daily ledger dates ONLY up to truly undated PAID balance (excluding PREVIOUS records!)
        const trulyUndatedPool = Math.max(0, cappedPaid - Math.round(taxpayerSummary.datedTotal) - Math.round(taxpayerSummary.previousTotal));
        if (trulyUndatedPool > 0) {
            let extraLedgerToday = 0;
            let extraLedgerRange = 0;
            Object.keys(ledgerByDate).forEach(dt => {
                if (taxpayerByDate[dt] !== undefined) return;
                const amt = Math.max(0, Number(ledgerByDate[dt]) || 0);
                if (dt === todayYMD) extraLedgerToday += amt;
                else if (fromYMD && dt >= fromYMD && dt < todayYMD) extraLedgerRange += amt;
            });
            const addToday = Math.min(trulyUndatedPool, Math.round(extraLedgerToday));
            const addRange = Math.min(Math.max(0, trulyUndatedPool - addToday), Math.round(extraLedgerRange));
            rawToday += addToday;
            rawRange += addRange;
        }
    } else {
        Object.keys(ledgerByDate).forEach(dt => {
            const amt = Math.max(0, Number(ledgerByDate[dt]) || 0);
            if (dt === todayYMD) {
                rawToday += amt;
            } else if (fromYMD && dt >= fromYMD && dt < todayYMD) {
                rawRange += amt;
            }
        });
    }

    const todayRec = Math.min(cappedPaid, Math.round(rawToday));
    const rangeRec = Math.min(Math.max(0, cappedPaid - todayRec), Math.round(rawRange));
    const previousRec = Math.max(0, cappedPaid - todayRec - rangeRec);

    return {
        previousRec,
        rangeRec,
        todayRec,
        totalRec: cappedPaid
    };
}

function updateReportScopeVisibility() {
    const scope = document.getElementById('wbReportScope')?.value || 'circle';
    const isStatement = (scope === 'tehsil' || scope === 'district');
    const isPatwari = (scope === 'patwari');

    document.getElementById('reportCircleCol')?.classList.toggle('d-none', isStatement || isPatwari);
    document.getElementById('reportPatwariCol')?.classList.toggle('d-none', !isPatwari);
    document.getElementById('repDistrictFilterCol')?.classList.toggle('d-none', !isStatement);
    document.getElementById('repTehsilFilterCol')?.classList.toggle('d-none', scope !== 'tehsil');
    document.getElementById('repStatementTitleRow')?.classList.toggle('d-none', !isStatement);

    const remCol = document.getElementById('reportRemissionCol');
    if (remCol) remCol.classList.toggle('d-none', isAitMode() || isStatement);

    if (isPatwari) {
        document.getElementById('statementContainer')?.classList.add('d-none');
        document.getElementById('reportContainer')?.classList.add('d-none');
        document.getElementById('patwariWiseReportContainer')?.classList.remove('d-none');
        updatePatwariSelectionBadges();
    } else if (!isStatement) {
        document.getElementById('statementContainer')?.classList.add('d-none');
        document.getElementById('patwariWiseReportContainer')?.classList.add('d-none');
        document.getElementById('reportContainer')?.classList.remove('d-none');
    } else {
        document.getElementById('patwariWiseReportContainer')?.classList.add('d-none');
    }
}

function populateStatementHierarchySelects() {
    const distSel = document.getElementById('repStatementDistrictSelect');
    const tehSel = document.getElementById('repStatementTehsilSelect');
    if (!distSel || !tehSel) return;

    const prevDist = distSel.value || 'all';
    const districts = getUniqueDistricts();
    distSel.innerHTML = '<option value="all">تمام اضلاع (All)</option>' +
        districts.map(d => `<option value="${escHtml(d)}">${escHtml(d)}</option>`).join('');
    distSel.value = (prevDist !== 'all' && districts.includes(prevDist)) ? prevDist : 'all';

    populateStatementTehsilOptions();
}

function populateStatementTehsilOptions() {
    const dist = document.getElementById('repStatementDistrictSelect')?.value || 'all';
    const tehSel = document.getElementById('repStatementTehsilSelect');
    if (!tehSel) return;

    const prevTeh = tehSel.value || 'all';
    const tehsils = getTehsilsForDistrict(dist);
    tehSel.innerHTML = '<option value="all">تمام تحصیلیں (All)</option>' +
        tehsils.map(t => `<option value="${escHtml(t)}">${escHtml(t)}</option>`).join('');
    tehSel.value = (prevTeh !== 'all' && tehsils.includes(prevTeh)) ? prevTeh : 'all';
}

function buildStatementModel(scope, year, season, selectedDist, selectedTehsil, fromDate, toDate, todayDate) {
    const aitActive = isAitMode();

    // Aggregate per (District, Tehsil, RevenueCircle)
    const circleAgg = new Map();
    const seenVillagePerCircle = new Set();

    masterMouzas.forEach(m => {
        if (!m || !m.revenueCircle) return;
        const displayCircle = aitActive
            ? (normalizeAitCircleCanonicalName(m.revenueCircle) || m.revenueCircle)
            : m.revenueCircle;
        if (aitActive && (isAitCircleExcluded(m.revenueCircle) || isAitCircleExcluded(displayCircle))) return;

        const mDist = m.district || 'Muzaffargarh';
        const mTeh = m.tehsil || 'Kot Adu';
        if (selectedDist !== 'all' && normalizeEngKey(mDist) !== normalizeEngKey(selectedDist)) return;
        if (scope === 'tehsil' && selectedTehsil !== 'all' && normalizeEngKey(mTeh) !== normalizeEngKey(selectedTehsil)) return;
        if (!aitActive && String(m.year || '2026').trim() !== year) return;
        if (!aitActive && normalizeEngKey(normalizeSeasonValue(m.season, 'Kharif')) !== normalizeEngKey(season)) return;

        // Avoid double-counting same village across years/seasons in AIT mode
        if (aitActive) {
            const vk = `${normalizeEngKey(mDist)}___${normalizeEngKey(mTeh)}___${normalizeEngKey(displayCircle)}___${normalizeEngKey(m.village)}`;
            if (seenVillagePerCircle.has(vk)) return;
            seenVillagePerCircle.add(vk);
        }

        const cKey = `${normalizeEngKey(mDist)}___${normalizeEngKey(mTeh)}___${normalizeEngKey(displayCircle)}`;
        if (!circleAgg.has(cKey)) {
            circleAgg.set(cKey, {
                district: mDist,
                tehsil: mTeh,
                revenueCircle: displayCircle,
                demand: 0,
                paid: 0,
                unpaid: 0
            });
        }
        const entry = circleAgg.get(cKey);
        entry.demand += (Number(m.totalDemand) || 0);
        entry.paid += (Number(m.paidAmount) || 0);
        entry.unpaid += (Number(m.unpaidAmount) || 0);
    });

    // In AIT mode, aggregate ALL non-unassigned aitTaxpayers directly by their canonical Master Revenue Circle
    if (aitActive && aitTaxpayers.length > 0) {
        const circleResolveCache = new Map();
        const resolveCanonCircle = (raw) => {
            const key = String(raw || '').trim();
            if (!key || isAitUnassignedText(key)) return '';
            if (circleResolveCache.has(key)) return circleResolveCache.get(key);
            const found = findMatchingMasterCircleForName(key) || '';
            const unified = found ? (normalizeAitCircleCanonicalName(found) || found) : '';
            circleResolveCache.set(key, unified);
            return unified;
        };

        const aitCircleDirect = new Map();
        aitTaxpayers.forEach(p => {
            if (!p || isAitRecordUnassigned(p)) return;
            const canonC = resolveCanonCircle(p.matchedCircle || p.circle || '');
            if (!canonC || isAitCircleExcluded(canonC)) return;
            const nc = normalizeEngKey(canonC);
            if (!aitCircleDirect.has(nc)) aitCircleDirect.set(nc, { demand: 0, paid: 0 });
            const f = aitCircleDirect.get(nc);
            const amt = Number(p.amount) || 0;
            f.demand += amt;
            if (getAitPersonStatus(p) === 'PAID') f.paid += amt;
        });

        masterMouzas.forEach(m => {
            if (!m || !m.revenueCircle) return;
            const displayCircle = normalizeAitCircleCanonicalName(m.revenueCircle) || m.revenueCircle;
            if (isAitCircleExcluded(m.revenueCircle) || isAitCircleExcluded(displayCircle)) return;
            const mDist = m.district || 'Muzaffargarh';
            const mTeh = m.tehsil || 'Kot Adu';
            if (selectedDist !== 'all' && normalizeEngKey(mDist) !== normalizeEngKey(selectedDist)) return;
            if (scope === 'tehsil' && selectedTehsil !== 'all' && normalizeEngKey(mTeh) !== normalizeEngKey(selectedTehsil)) return;
            const nc = normalizeEngKey(displayCircle);
            const cKey = `${normalizeEngKey(mDist)}___${normalizeEngKey(mTeh)}___${nc}`;
            if (!circleAgg.has(cKey) && aitCircleDirect.has(nc)) {
                circleAgg.set(cKey, {
                    district: mDist,
                    tehsil: mTeh,
                    revenueCircle: displayCircle,
                    demand: 0,
                    paid: 0,
                    unpaid: 0
                });
            }
        });

        circleAgg.forEach(entry => {
            const direct = aitCircleDirect.get(normalizeEngKey(entry.revenueCircle));
            if (direct && direct.demand > 0) {
                entry.demand = direct.demand;
                entry.paid = direct.paid;
                entry.unpaid = Math.max(0, direct.demand - direct.paid);
            }
        });
    }

    if (circleAgg.size === 0) return null;

    const tehsilGroupsMap = new Map();
    circleAgg.forEach(item => {
        const tk = `${item.district}___${item.tehsil}`;
        if (!tehsilGroupsMap.has(tk)) {
            tehsilGroupsMap.set(tk, {
                district: item.district,
                tehsil: item.tehsil,
                circles: []
            });
        }
        tehsilGroupsMap.get(tk).circles.push(item);
    });

    const tehsilGroups = Array.from(tehsilGroupsMap.values()).sort((a, b) =>
        a.district.localeCompare(b.district) || a.tehsil.localeCompare(b.tehsil)
    );

    const rows = [];
    let grand = { demand: 0, prev: 0, range: 0, today: 0, total: 0, balance: 0 };

    tehsilGroups.forEach(tg => {
        tg.circles.sort((a, b) => a.revenueCircle.localeCompare(b.revenueCircle));
        const tTot = { demand: 0, prev: 0, range: 0, today: 0, total: 0, balance: 0 };
        let sr = 0;

        tg.circles.forEach(c => {
            sr++;
            const demand = Math.round(c.demand);
            const totalPaid = Math.round(c.paid);
            const bd = getCircleDateBreakdown(c.revenueCircle, year, season, totalPaid, fromDate, toDate, todayDate);
            const balance = Math.max(0, demand - bd.totalRec);
            const pct = demand > 0 ? Math.round((bd.totalRec / demand) * 100) : 0;

            rows.push({
                type: 'data',
                srNo: sr,
                district: tg.district,
                tehsil: tg.tehsil,
                label: c.revenueCircle,
                demand,
                prev: bd.previousRec,
                range: bd.rangeRec,
                today: bd.todayRec,
                total: bd.totalRec,
                pct,
                balance
            });

            tTot.demand += demand;
            tTot.prev += bd.previousRec;
            tTot.range += bd.rangeRec;
            tTot.today += bd.todayRec;
            tTot.total += bd.totalRec;
            tTot.balance += balance;
        });

        const tPct = tTot.demand > 0 ? Math.round((tTot.total / tTot.demand) * 100) : 0;
        const totalLabel = tehsilGroups.length > 1 ? `Total Tehsil ${tg.tehsil}` : 'Total Tehsil';
        rows.push({
            type: 'tehsil_total',
            srNo: '',
            label: totalLabel,
            ...tTot,
            pct: tPct
        });

        grand.demand += tTot.demand;
        grand.prev += tTot.prev;
        grand.range += tTot.range;
        grand.today += tTot.today;
        grand.total += tTot.total;
        grand.balance += tTot.balance;
    });

    const grandPct = grand.demand > 0 ? Math.round((grand.total / grand.demand) * 100) : 0;
    const includeGrandRow = (scope === 'district' || tehsilGroups.length > 1);
    if (includeGrandRow) {
        const distLabel = selectedDist !== 'all'
            ? `Total District ${selectedDist}`
            : 'Grand Total (District)';
        rows.push({
            type: 'grand_total',
            srNo: '',
            label: distLabel,
            ...grand,
            pct: grandPct
        });
    }

    const customHeading = (document.getElementById('repStatementTitleInput')?.value || '').trim();
    const scopeText = scope === 'district'
        ? (selectedDist === 'all' ? 'DISTRICT RECOVERY STATEMENT' : `DISTRICT ${selectedDist.toUpperCase()} RECOVERY STATEMENT`)
        : (selectedTehsil === 'all' ? 'TEHSIL RECOVERY STATEMENT' : `TEHSIL ${selectedTehsil.toUpperCase()} RECOVERY STATEMENT`);
    const autoTitle = aitActive
        ? `AIT ${scopeText} — YEAR ${year}`
        : `E-ABIANA ${scopeText} — ${season.toUpperCase()} ${year}`;
    const mainTitle = customHeading || autoTitle;

    const fromDotted = formatDottedDate(fromDate);
    const toDotted = formatDottedDate(toDate);
    const todayShortDotted = formatDottedDate(todayDate, true);
    const todayFullDotted = formatDottedDate(todayDate, false);
    const rangeHeader = (fromDate && toDate && fromDate !== toDate)
        ? `Recovery from\n${fromDotted}\nto ${toDotted}`
        : `Recovery dated\n${fromDotted || toDotted}`;
    const todayHeader = `Today Recovery\nDATED:\n${todayShortDotted}`;
    const col2Header = scope === 'district' ? 'TEHSIL / CIRCLE' : 'TEHSIL';
    const subTitle = `District: ${selectedDist === 'all' ? 'All' : selectedDist} | Tehsil: ${scope === 'tehsil' ? (selectedTehsil === 'all' ? 'All' : selectedTehsil) : 'All Tehsils'} | Report Date: ${todayFullDotted}`;

    return {
        scope,
        aitActive,
        year,
        season,
        selectedDist,
        selectedTehsil,
        fromDate,
        toDate,
        todayDate,
        mainTitle,
        subTitle,
        col2Header,
        rangeHeader,
        todayHeader,
        todayFullDotted,
        rows
    };
}

function handleGenerateStatement(forceScope = null, options = {}) {
    const scopeEl = document.getElementById('wbReportScope');
    const scope = forceScope || (scopeEl?.value || 'tehsil');
    if (scope !== 'tehsil' && scope !== 'district') {
        handleGenerateReport(options);
        return;
    }

    initializeReportDateDefaults();
    const year = (document.getElementById('reportYearSelect')?.value || '2026').trim();
    const season = normalizeSeasonValue(document.getElementById('reportSeasonSelect')?.value || 'Kharif', 'Kharif');
    const aitActive = isAitMode();
    const selectedDist = document.getElementById('repStatementDistrictSelect')?.value || 'all';
    const selectedTehsil = scope === 'tehsil'
        ? (document.getElementById('repStatementTehsilSelect')?.value || 'all')
        : 'all';

    const fromDate = (document.getElementById('repFromDate')?.value || '').trim();
    const toDate = (document.getElementById('repToDate')?.value || '').trim();
    const todayDate = getActiveTodayDateKey();

    const stModel = buildStatementModel(scope, year, season, selectedDist, selectedTehsil, fromDate, toDate, todayDate);
    if (!stModel) {
        if (!options || !options.silent) {
            alert(`منتخب کردہ سال (${year})${aitActive ? '' : ` فصل (${season})`} اور فلٹر کے لیے کوئی ڈیٹا موجود نہیں ہے!`);
        }
        return;
    }

    lastGeneratedStatementData = stModel;
    renderStatementTable(lastGeneratedStatementData);
    document.getElementById('reportContainer')?.classList.add('d-none');
    document.getElementById('statementContainer')?.classList.remove('d-none');
    if (aitActive && typeof renderAitReconciliationAndDuplicatePanels === 'function') {
        renderAitReconciliationAndDuplicatePanels();
    }
}

function renderStatementTable(stData) {
    const titleEl = document.getElementById('stmtMainTitle');
    const subEl = document.getElementById('stmtSubTitle');
    const thead = document.getElementById('statementTableHead');
    const tbody = document.getElementById('statementTableBody');
    const tfoot = document.getElementById('statementTableFoot');
    if (!thead || !tbody || !tfoot) return;

    if (titleEl) titleEl.innerText = stData.mainTitle;
    if (subEl) subEl.innerText = stData.subTitle;

    thead.innerHTML = `
        <tr>
            <th style="width: 58px;">Sr. No</th>
            <th style="min-width: 170px;">${escHtml(stData.col2Header)}</th>
            <th>NET<br>DEMAND</th>
            <th>Previous<br>Recovery</th>
            <th>${escHtml(stData.rangeHeader).replace(/\n/g, '<br>')}</th>
            <th>${escHtml(stData.todayHeader).replace(/\n/g, '<br>')}</th>
            <th>Total</th>
            <th>%<br>RECOVERY<br>AGAINST<br>NET<br>DEMAND</th>
            <th>BALANCE</th>
        </tr>
    `;

    const bodyRows = stData.rows.filter(r => r.type !== 'grand_total' && !(stData.rows.length > 0 && stData.rows[stData.rows.length - 1] === r && r.type === 'tehsil_total'));
    const footRows = stData.rows.filter(r => !bodyRows.includes(r));

    const toRowHtml = (r) => {
        const cls = r.type === 'grand_total'
            ? 'bor-row-grand-total'
            : (r.type === 'tehsil_total' ? 'bor-row-tehsil-total' : '');
        return `
            <tr class="${cls}">
                <td>${r.srNo !== '' ? r.srNo : ''}</td>
                <td>${escHtml(r.label)}</td>
                <td>${Number(r.demand || 0).toLocaleString()}</td>
                <td>${Number(r.prev || 0).toLocaleString()}</td>
                <td>${Number(r.range || 0).toLocaleString()}</td>
                <td>${Number(r.today || 0).toLocaleString()}</td>
                <td>${Number(r.total || 0).toLocaleString()}</td>
                <td>${Number(r.pct || 0)}</td>
                <td>${Number(r.balance || 0).toLocaleString()}</td>
            </tr>
        `;
    };

    tbody.innerHTML = bodyRows.map(toRowHtml).join('');
    tfoot.innerHTML = footRows.map(toRowHtml).join('');
}

function handleOpenFullPageStatement() {
    if (!lastGeneratedStatementData) {
        return alert("پہلے تحصیل یا ضلعی اسٹیٹمنٹ تیار کریں!");
    }
    const st = lastGeneratedStatementData;
    const table = document.getElementById('statementMainTable');
    if (!table) return;

    const fullHtml = `<!DOCTYPE html>
<html lang="en" dir="ltr">
<head>
<meta charset="utf-8">
<title>${escHtml(st.mainTitle)}</title>
<style>
  @page { size: A4 landscape; margin: 10mm; }
  body { font-family: 'Times New Roman', Times, serif; background: #fff; color: #000; margin: 0; padding: 20px 26px; direction: ltr; }
  .toolbar { display: flex; justify-content: center; margin-bottom: 14px; }
  .btn-print { background: #198754; color: #fff; border: 0; padding: 8px 22px; font-size: 14px; font-weight: bold; border-radius: 6px; cursor: pointer; font-family: sans-serif; }
  h2 { text-align: center; margin: 0 0 4px; font-size: 18px; font-weight: bold; }
  .sub { text-align: center; margin: 0 0 12px; font-size: 12px; color: #333; }
  table { width: 100%; border-collapse: collapse; font-size: 13px; }
  th, td { border: 1px solid #000; padding: 6px 8px; text-align: center; vertical-align: middle; }
  thead th { background: #b4b4b4; font-weight: bold; }
  tr.bor-row-tehsil-total td { background: #d9d9d9; font-weight: bold; }
  tr.bor-row-grand-total td { background: #bfbfbf; font-weight: bold; }
  @media print { .no-print { display: none !important; } body { padding: 0; } }
</style>
</head>
<body>
  <div class="toolbar no-print">
    <button class="btn-print" onclick="window.print()">Print Statement</button>
  </div>
  <h2>${escHtml(st.mainTitle)}</h2>
  <div class="sub">${escHtml(st.subTitle)}</div>
  <table>${table.innerHTML}</table>
</body>
</html>`;
    openFullPageHtmlDocument(fullHtml);
}

async function handleExportStatementExcel() {
    if (!lastGeneratedStatementData) {
        return alert("پہلے تحصیل یا ضلعی اسٹیٹمنٹ تیار کریں!");
    }
    const st = lastGeneratedStatementData;
    const areaTag = (st.scope === 'tehsil' && st.selectedTehsil !== 'all')
        ? st.selectedTehsil.replace(/\s+/g, '')
        : ((st.selectedDist !== 'all') ? st.selectedDist.replace(/\s+/g, '') : st.scope);
    const fileName = `Daily_Recovery-${areaTag}-${st.todayFullDotted}.xlsx`;

    const ExcelJSRef = (typeof window !== 'undefined' && window.ExcelJS) ? window.ExcelJS : null;
    if (!ExcelJSRef) {
        const table = document.getElementById('statementMainTable');
        if (!table) return;
        const wb = XLSX.utils.table_to_book(table, { sheet: st.aitActive ? 'AIT Statement' : 'Abiana Statement' });
        XLSX.writeFile(wb, fileName);
        return;
    }

    const wb = new ExcelJSRef.Workbook();
    wb.creator = 'Abiana Pro';
    const sheetLabel = st.aitActive ? `AIT ${st.year}` : `${st.season} ${st.year}`;
    const ws = wb.addWorksheet(sheetLabel, {
        pageSetup: {
            paperSize: 9,
            orientation: 'landscape',
            fitToPage: true,
            fitToWidth: 1,
            fitToHeight: 1
        }
    });

    const FONT_NAME = 'Times New Roman';
    const thinBlack = {
        top: { style: 'thin', color: { argb: 'FF000000' } },
        left: { style: 'thin', color: { argb: 'FF000000' } },
        bottom: { style: 'thin', color: { argb: 'FF000000' } },
        right: { style: 'thin', color: { argb: 'FF000000' } }
    };

    ws.columns = [
        { width: 9 },
        { width: 24 },
        { width: 15 },
        { width: 16 },
        { width: 18 },
        { width: 18 },
        { width: 15 },
        { width: 18 },
        { width: 16 }
    ];

    // Row 1: Main BOR Title
    ws.mergeCells('A1:I1');
    const r1 = ws.getRow(1);
    r1.getCell(1).value = st.mainTitle;
    r1.getCell(1).font = { name: FONT_NAME, size: 13, bold: true, color: { argb: 'FF000000' } };
    r1.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };
    r1.height = 24;

    // Row 2: Column Headers (#B4B4B4 gray fill, bold, centered wrapText)
    const headers = [
        'Sr. No',
        st.col2Header,
        'NET\nDEMAND',
        'Previous\nRecovery',
        st.rangeHeader,
        st.todayHeader,
        'Total',
        '%\nRECOVERY\nAGAINST\nNET\nDEMAND',
        'BALANCE'
    ];
    const hRow = ws.getRow(2);
    headers.forEach((h, idx) => {
        const cell = hRow.getCell(idx + 1);
        cell.value = h;
        cell.font = { name: FONT_NAME, size: 11, bold: true, color: { argb: 'FF000000' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFB4B4B4' } };
        cell.border = thinBlack;
    });
    hRow.height = 68;

    // Data, Tehsil Total, and District/Grand Total Rows
    st.rows.forEach((rObj, idx) => {
        const r = ws.getRow(3 + idx);
        const vals = [
            rObj.srNo !== '' ? Number(rObj.srNo) : '',
            rObj.label,
            Number(rObj.demand || 0),
            Number(rObj.prev || 0),
            Number(rObj.range || 0),
            Number(rObj.today || 0),
            Number(rObj.total || 0),
            Number(rObj.pct || 0),
            Number(rObj.balance || 0)
        ];

        const isGrand = rObj.type === 'grand_total';
        const isTehsil = rObj.type === 'tehsil_total';
        const bgArgb = isGrand ? 'FFBFBFBF' : (isTehsil ? 'FFD9D9D9' : null);

        vals.forEach((v, colZero) => {
            const cIdx = colZero + 1;
            const cell = r.getCell(cIdx);
            cell.value = v;
            cell.font = { name: FONT_NAME, size: 11, bold: isGrand || isTehsil, color: { argb: 'FF000000' } };
            cell.alignment = { horizontal: 'center', vertical: 'middle' };
            cell.border = thinBlack;
            if (bgArgb) {
                cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bgArgb } };
            }
            if (cIdx >= 3 && cIdx !== 8) {
                cell.numFmt = '#,##0';
            } else if (cIdx === 8) {
                cell.numFmt = '0';
            }
        });
        r.height = 22;
    });

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    downloadBlobFile(blob, fileName);
}

// ==========================================================================
// DAILY RECOVERY LEDGER MODAL
// ==========================================================================
function openDailyLedgerModal() {
    const cSel = document.getElementById('ledgerCircleSelect');
    const dtInp = document.getElementById('ledgerEntryDate');
    const amtInp = document.getElementById('ledgerEntryAmount');
    const stampFile = document.getElementById('ledgerStampExcelInput');
    const stampDt = document.getElementById('ledgerStampTargetDate');
    const stampPrev = document.getElementById('ledgerStampMarkPrevious');
    const stampFb = document.getElementById('ledgerStampFeedback');
    if (cSel) {
        const circles = getUniqueCircles();
        cSel.innerHTML = circles.map(c => `<option value="${escHtml(c)}">${escHtml(toUrduName(c))} (${escHtml(c)})</option>`).join('');
        const activeRepCircle = document.getElementById('reportCircleSelect')?.value || '';
        if (activeRepCircle && circles.includes(activeRepCircle)) {
            cSel.value = activeRepCircle;
        }
    }
    if (dtInp && !dtInp.value) dtInp.value = getActiveTodayDateKey();
    if (amtInp) amtInp.value = '';
    if (stampFile) stampFile.value = '';
    if (stampPrev) stampPrev.checked = false;
    if (stampDt) stampDt.disabled = false;
    if (stampFb) {
        stampFb.classList.add('d-none');
        stampFb.innerText = '';
    }
    renderDailyLedgerTable();

    const modalEl = document.getElementById('dailyLedgerModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        window.bootstrap.Modal.getOrCreateInstance(modalEl).show();
    }
}

function renderDailyLedgerTable() {
    const container = document.getElementById('dailyLedgerTableContainer');
    const circle = document.getElementById('ledgerCircleSelect')?.value || '';
    if (!container) return;

    const year = (document.getElementById('reportYearSelect')?.value || '2026').trim();
    const season = normalizeSeasonValue(document.getElementById('reportSeasonSelect')?.value || 'Kharif', 'Kharif');

    if (!circle) {
        container.innerHTML = `<div class="text-center py-3 text-muted small">کوئی ریونیو سرکل دستیاب نہیں ہے۔</div>`;
        return;
    }

    const normC = normalizeEngKey(circle);
    const lKey = makeLedgerKey(circle, year, season);
    const dateAmtMap = {};

    if (isAitMode()) {
        const prefix = `${normC}___${year}___`;
        Object.keys(dailyRecoveryLedger || {}).forEach(k => {
            if (k.startsWith(prefix) && dailyRecoveryLedger[k]) {
                Object.entries(dailyRecoveryLedger[k]).forEach(([dt, val]) => {
                    const normDt = normalizeAitGovDateToIso(dt);
                    if (normDt) {
                        dateAmtMap[normDt] = (dateAmtMap[normDt] || 0) + (Number(val) || 0);
                    }
                });
            }
        });
        const taxpayerByDate = getAitTaxpayerPaidByDateForCircle(circle);
        Object.entries(taxpayerByDate).forEach(([dt, val]) => {
            const normDt = normalizeAitGovDateToIso(dt);
            if (normDt) {
                dateAmtMap[normDt] = Math.max(Number(dateAmtMap[normDt]) || 0, Number(val) || 0);
            }
        });
    } else if (dailyRecoveryLedger[lKey]) {
        Object.entries(dailyRecoveryLedger[lKey]).forEach(([dt, val]) => {
            const normDt = normalizeAitGovDateToIso(dt);
            if (normDt) {
                dateAmtMap[normDt] = (dateAmtMap[normDt] || 0) + (Number(val) || 0);
            }
        });
    }

    let circlePaidTotal = 0;
    if (isAitMode() && aitTaxpayers.length > 0) {
        circlePaidTotal = getAitTaxpayerPaidSummaryForCircle(circle).paidTotal;
    } else {
        masterMouzas.forEach(m => {
            if (!m) return;
            if (normalizeEngKey(m.revenueCircle) !== normC) return;
            if (String(m.year || '2026').trim() !== year) return;
            if (!isAitMode() && normalizeEngKey(normalizeSeasonValue(m.season, 'Kharif')) !== normalizeEngKey(season)) return;
            circlePaidTotal += (Number(m.paidAmount) || 0);
        });
    }
    const fromDateVal = document.getElementById('repFromDate')?.value || '';
    const toDateVal = document.getElementById('repToDate')?.value || '';
    const todayDateVal = getActiveTodayDateKey();
    const bd = getCircleDateBreakdown(circle, year, season, circlePaidTotal, fromDateVal, toDateVal, todayDateVal);
    const summaryStripHtml = `
        <div class="d-flex flex-wrap gap-2 justify-content-between align-items-center bg-light border rounded px-2 py-2 mb-2 small fw-bold">
            <span class="text-secondary">سابقہ (Previous): <strong class="text-dark">${bd.previousRec.toLocaleString()}</strong></span>
            <span class="text-primary">درمیانی (Range): <strong>${bd.rangeRec.toLocaleString()}</strong></span>
            <span class="text-success">آج (${escHtml(formatDottedDate(todayDateVal, true))}): <strong>${bd.todayRec.toLocaleString()}</strong></span>
            <span class="text-dark">کل وصولی: <strong>${bd.totalRec.toLocaleString()}</strong></span>
        </div>
    `;

    const dates = Object.keys(dateAmtMap).sort((a, b) => b.localeCompare(a));
    if (dates.length === 0) {
        container.innerHTML = `${summaryStripHtml}<div class="text-center py-3 text-muted small fw-bold">اس سرکل (${escHtml(circle)}) کی کوئی تاریخ وار وصولی درج نہیں ہے — تمام موجودہ وصولی "Previous Recovery" شمار ہوگی۔</div>`;
        return;
    }

    container.innerHTML = `
        ${summaryStripHtml}
        <table class="table table-bordered table-sm align-middle text-center small mb-0">
            <thead class="table-success">
                <tr>
                    <th>#</th>
                    <th>تاریخ (Date)</th>
                    <th>وصولی رقم (Amount)</th>
                    <th>ایکشن</th>
                </tr>
            </thead>
            <tbody>
                ${dates.map((dt, idx) => `
                    <tr>
                        <td class="fw-bold">${idx + 1}</td>
                        <td dir="ltr" class="fw-bold">${escHtml(dt)} (${formatDottedDate(dt)})</td>
                        <td class="fw-bold text-success">${Math.round(dateAmtMap[dt]).toLocaleString()}</td>
                        <td>
                            <button type="button" class="btn btn-outline-danger btn-sm py-0 px-2" onclick="window.deleteDailyLedgerEntry('${encodeAttrArg(lKey)}', '${encodeAttrArg(dt)}')">🗑️</button>
                        </td>
                    </tr>
                `).join('')}
            </tbody>
        </table>
    `;
}

function handleSaveManualLedgerEntry() {
    const circle = (document.getElementById('ledgerCircleSelect')?.value || '').trim();
    const dt = (document.getElementById('ledgerEntryDate')?.value || '').trim();
    const amt = Math.max(0, Math.round(parseFloat(document.getElementById('ledgerEntryAmount')?.value || '0') || 0));
    const year = (document.getElementById('reportYearSelect')?.value || '2026').trim();
    const season = normalizeSeasonValue(document.getElementById('reportSeasonSelect')?.value || 'Kharif', 'Kharif');

    if (!circle || !/^\d{4}-\d{2}-\d{2}$/.test(dt)) {
        return alert("براہ کرم سرکل اور درست تاریخ منتخب کریں!");
    }

    const lKey = makeLedgerKey(circle, year, season);
    if (!dailyRecoveryLedger[lKey] || typeof dailyRecoveryLedger[lKey] !== 'object') {
        dailyRecoveryLedger[lKey] = {};
    }
    if (amt > 0) {
        dailyRecoveryLedger[lKey][dt] = amt;
    } else {
        delete dailyRecoveryLedger[lKey][dt];
    }

    if (activeUid) saveUserCache(activeUid, 'daily_ledger', dailyRecoveryLedger);
    schedulePortalStateSync();
    document.getElementById('ledgerEntryAmount').value = '';
    renderDailyLedgerTable();

    const scope = document.getElementById('wbReportScope')?.value || 'circle';
    if ((scope === 'tehsil' || scope === 'district') && !document.getElementById('statementContainer')?.classList.contains('d-none')) {
        handleGenerateStatement(scope, { silent: true });
    }
}

async function handleStampPastPaymentDatesFromExcel() {
    const fileInp = document.getElementById('ledgerStampExcelInput');
    const dtInp = document.getElementById('ledgerStampTargetDate');
    const prevChk = document.getElementById('ledgerStampMarkPrevious');
    const fb = document.getElementById('ledgerStampFeedback');
    const btn = document.getElementById('btnApplyStampPastDates');

    const files = fileInp ? fileInp.files : null;
    if (!files || files.length === 0) {
        return alert("براہ کرم پچھلی تاریخ کا Paid ایکسل / CSV فائل منتخب کریں!");
    }

    const markPrevious = Boolean(prevChk?.checked);
    const targetIsoDate = markPrevious ? '' : normalizeAitGovDateToIso(dtInp?.value || '');
    if (!markPrevious && !targetIsoDate) {
        return alert("براہ کرم ہدف تاریخ (Target Date) منتخب کریں یا 'Mark as Previous Recovery' پر نشان لگائیں!");
    }
    const targetDateVal = markPrevious ? 'PREVIOUS' : targetIsoDate;

    const showFeedback = (msg, isError = false) => {
        if (!fb) return;
        fb.innerText = msg;
        fb.classList.remove('d-none', 'text-danger', 'text-success', 'text-dark');
        fb.classList.add(isError ? 'text-danger' : 'text-success');
    };

    if (btn) btn.disabled = true;
    try {
        const parsedRows = [];
        for (let f = 0; f < files.length; f++) {
            const file = files[f];
            let rowsToScan = [];
            try {
                const { records } = await parseAitTaxpayerSpreadsheetFile(file, 1);
                rowsToScan = (records || []).map(r => r.obj).filter(Boolean);
            } catch (e) {}
            if (rowsToScan.length === 0) {
                const generic = await parseUploadedSpreadsheetFile(file);
                if (generic && Array.isArray(generic.rows)) {
                    rowsToScan = generic.rows;
                }
            }
            rowsToScan.forEach(obj => parsedRows.push(obj));
        }

        if (parsedRows.length === 0) {
            showFeedback("⚠️ منتخب فائل سے کوئی ریکارڈ نہیں پڑھا جا سکا۔", true);
            return;
        }

        const yr = (document.getElementById('reportYearSelect')?.value || '2026').trim();
        const defaultSeason = normalizeSeasonValue(document.getElementById('reportSeasonSelect')?.value || 'Kharif', 'Kharif');
        const resolveCache = new Map();
        let totalRowsScanned = 0;
        let matchedCount = 0;
        let matchedAmount = 0;
        let unmatchedCount = 0;
        let skippedUnpaidCount = 0;

        if (isAitMode()) {
            const paidByPsid = new Map();
            const paidByCnic = new Map();
            aitTaxpayers.forEach((p, idx) => {
                if (!p || getAitPersonStatus(p) !== 'PAID') return;
                const pk = isRealPsidValue(p.psid) ? normalizePsidKey(p.psid) : '';
                if (pk) {
                    if (!paidByPsid.has(pk)) paidByPsid.set(pk, []);
                    paidByPsid.get(pk).push(idx);
                }
                const ck = normalizeCnicKey(p.cnic);
                if (ck) {
                    if (!paidByCnic.has(ck)) paidByCnic.set(ck, []);
                    paidByCnic.get(ck).push(idx);
                }
            });

            const stampedIdxSet = new Set();
            const touchedPsidSet = new Set();
            const touchedCnicSet = new Set();

            parsedRows.forEach(obj => {
                const rowPsidRaw = normalizePsidKey(getAitField(obj, ['psid', 'PSID', 'PSID No', 'Challan No', 'Challan', 'challanNo', 'چالان نمبر'], [k => k.includes('psid') || k.includes('challan')]));
                const rowPsid = isRealPsidValue(rowPsidRaw) ? rowPsidRaw : '';
                const rowCnicKey = normalizeCnicKey(getAitField(obj, ['cnic', 'CNIC', 'CNIC No', 'CNIC Number', 'شناختی کارڈ', 'شناختی کارڈ نمبر', 'ID Card'], [k => k.includes('cnic') || k.includes('شناختی')]));
                if (!rowPsid && !rowCnicKey) return;

                totalRowsScanned++;
                const statusRaw = getAitField(obj, ['paymentStatus', 'Payment Status', 'status', 'Status', 'Bill Status', 'اسٹیٹس', 'حالت']);
                const paidRaw = getAitField(obj, ['paidAmount', 'Paid Amount', 'PaidAmount', 'Paid', 'Recovered', 'Collection', 'وصول شدہ']);
                const unpaidRaw = getAitField(obj, ['unpaidAmount', 'Unpaid Amount', 'UnpaidAmount', 'Unpaid', 'Balance', 'Remaining', 'بقایا']);
                if (statusRaw !== '') {
                    if (classifyPaymentStatus(statusRaw) !== 'PAID') {
                        skippedUnpaidCount++;
                        return;
                    }
                } else if (paidRaw !== '' || unpaidRaw !== '') {
                    const pVal = parseExcelAmount(paidRaw);
                    const uVal = parseExcelAmount(unpaidRaw);
                    if (pVal <= 0 || uVal > 0) {
                        skippedUnpaidCount++;
                        return;
                    }
                }

                const rowAmount = Math.round(parseExcelAmount(getAitField(obj, ['amount', 'Amount', 'Total AIT', 'AIT Amount', 'AIT', 'Tax', 'Total', 'Challan Amount', 'رقم']) || 0));

                let matchedIndices = [];
                if (rowPsid && paidByPsid.has(rowPsid)) {
                    const idx = paidByPsid.get(rowPsid).find(i => !stampedIdxSet.has(i));
                    if (idx !== undefined) matchedIndices = [idx];
                }
                if (matchedIndices.length === 0 && rowCnicKey && paidByCnic.has(rowCnicKey)) {
                    const pool = paidByCnic.get(rowCnicKey).filter(i => !stampedIdxSet.has(i));
                    if (pool.length > 0) {
                        if (rowAmount > 0) {
                            const exactAmt = pool.find(i => Math.abs((Number(aitTaxpayers[i]?.amount) || 0) - rowAmount) <= 1);
                            matchedIndices = [exactAmt !== undefined ? exactAmt : pool[0]];
                        } else {
                            matchedIndices = [pool[0]];
                        }
                    }
                }

                if (matchedIndices.length === 0) {
                    unmatchedCount++;
                    return;
                }

                matchedIndices.forEach(targetIdx => {
                    const person = aitTaxpayers[targetIdx];
                    stampedIdxSet.add(targetIdx);
                    const oldIso = normalizeAitGovDateToIso(person.paymentDate);
                    const amt = Math.round(Number(person.amount) || 0);
                    const canonC = resolveAitTaxpayerCircleForLedger(person, resolveCache);
                    if (oldIso && oldIso !== targetDateVal && canonC && amt > 0) {
                        const lKey = makeLedgerKey(canonC, yr, 'all', 'ait');
                        if (dailyRecoveryLedger[lKey] && dailyRecoveryLedger[lKey][oldIso] !== undefined) {
                            const rem = Math.max(0, (Number(dailyRecoveryLedger[lKey][oldIso]) || 0) - amt);
                            if (rem > 0) dailyRecoveryLedger[lKey][oldIso] = rem;
                            else delete dailyRecoveryLedger[lKey][oldIso];
                        }
                    }
                    person.paymentDate = targetDateVal;
                    if (isRealPsidValue(person.psid)) touchedPsidSet.add(normalizePsidKey(person.psid));
                    if (normalizeCnicKey(person.cnic)) touchedCnicSet.add(normalizeCnicKey(person.cnic));
                    matchedCount++;
                    matchedAmount += amt;
                });
            });

            if (aitGovSyncSnapshot && Array.isArray(aitGovSyncSnapshot.paidChallans)) {
                aitGovSyncSnapshot.paidChallans.forEach(item => {
                    if (!item) return;
                    const gp = isRealPsidValue(item.psid) ? normalizePsidKey(item.psid) : '';
                    const gc = normalizeCnicKey(item.cnicKey || item.cnic);
                    if ((gp && touchedPsidSet.has(gp)) || (gc && touchedCnicSet.has(gc))) {
                        item.paymentDate = targetDateVal;
                    }
                });
                if (activeUid) saveUserCache(activeUid, 'ait_gov_snapshot', aitGovSyncSnapshot, 'ait');
            }

            reconcileAitDailyLedgerFromTaxpayers();
            if (activeUid) saveUserCache(activeUid, 'daily_ledger', dailyRecoveryLedger, 'ait');
            await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true, keepCloudSavingStatus: true });
            if (currentUser) {
                await syncUserBackupToCloud('ait');
                setCloudStatus("Cloud Synced 🟢");
            }
        } else {
            // e-Abiana mode: stamp tracked abianaChallanDates PSIDs or circle-level Paid amounts cleanly
            if (!abianaChallanDates || typeof abianaChallanDates !== 'object') abianaChallanDates = {};
            const todayKey = getActiveTodayDateKey();
            const fallbackCircleDeltas = new Map();
            let abianaChanged = false;

            parsedRows.forEach(obj => {
                const rawPsidVal = getExcelField(obj, ['psid', 'PSID', 'PSID No', 'Challan No', 'Challan', 'challanNo', 'Bill No', 'BillNo', 'چالان نمبر']);
                const rowPsidNorm = normalizePsidKey(rawPsidVal);
                const rowPsid = isRealPsidValue(rowPsidNorm) ? rowPsidNorm : '';
                const statusRaw = getExcelField(obj, ['status', 'Status', 'paymentStatus', 'Payment Status', 'Bill Status', 'اسٹیٹس', 'حالت']);
                const paidRaw = getExcelField(obj, ['paidAmount', 'Paid Amount', 'PaidAmount', 'Paid', 'Recovered', 'Collection', 'وصول شدہ']);
                const demandRaw = getExcelField(obj, ['totalAbiana', 'Total Abiana', 'TotalAbiana', 'Abiana', 'Total Demand', 'Demand', 'amount', 'Amount', 'Total', 'کل ابیانہ', 'کل رقم']);
                const circle = String(getExcelField(obj, ['revenueCircle', 'RevenueCircle Name', 'RevenueCircleName', 'RevenueCircle', 'Revenue Circle', 'Circle Name', 'Circle', 'ریونیو سرکل'])).trim();
                const year = String(getExcelField(obj, ['year', 'Year', 'Assessment Year', 'سال']) || yr).trim();
                const season = normalizeSeasonValue(getExcelField(obj, ['season', 'Season', 'Crop Season', 'Fasal', 'فصل']) || defaultSeason, defaultSeason);

                if (statusRaw !== '' && classifyPaymentStatus(statusRaw) !== 'PAID') {
                    skippedUnpaidCount++;
                    return;
                }
                const rowAmt = Math.round(parseExcelAmount(paidRaw !== '' ? paidRaw : demandRaw) || 0);

                if (rowPsid && abianaChallanDates[rowPsid] && abianaChallanDates[rowPsid].status === 'PAID') {
                    totalRowsScanned++;
                    const rec = abianaChallanDates[rowPsid];
                    const oldIso = normalizeAitGovDateToIso(rec.d);
                    const amt = Math.round(Number(rec.a) || rowAmt || 0);
                    if (oldIso && oldIso !== targetDateVal && rec.lKey && amt > 0) {
                        if (dailyRecoveryLedger[rec.lKey] && dailyRecoveryLedger[rec.lKey][oldIso] !== undefined) {
                            const rem = Math.max(0, (Number(dailyRecoveryLedger[rec.lKey][oldIso]) || 0) - amt);
                            if (rem > 0) dailyRecoveryLedger[rec.lKey][oldIso] = rem;
                            else delete dailyRecoveryLedger[rec.lKey][oldIso];
                        }
                    }
                    rec.d = targetDateVal;
                    if (!markPrevious && rec.lKey && amt > 0 && oldIso !== targetDateVal) {
                        if (!dailyRecoveryLedger[rec.lKey] || typeof dailyRecoveryLedger[rec.lKey] !== 'object') {
                            dailyRecoveryLedger[rec.lKey] = {};
                        }
                        dailyRecoveryLedger[rec.lKey][targetDateVal] = (Number(dailyRecoveryLedger[rec.lKey][targetDateVal]) || 0) + amt;
                    }
                    abianaChanged = true;
                    matchedCount++;
                    matchedAmount += amt;
                } else if (circle && rowAmt > 0) {
                    totalRowsScanned++;
                    const matchedMaster = masterMouzas.find(m =>
                        normalizeEngKey(m.revenueCircle) === normalizeEngKey(circle) &&
                        normalizeEngKey(m.year || '2025') === normalizeEngKey(year)
                    );
                    const canonC = matchedMaster?.revenueCircle || circle;
                    const lKey = makeLedgerKey(canonC, year, season, 'abiana');
                    fallbackCircleDeltas.set(lKey, (fallbackCircleDeltas.get(lKey) || 0) + rowAmt);
                    if (rowPsid) {
                        abianaChallanDates[rowPsid] = { lKey, status: 'PAID', d: targetDateVal, a: rowAmt };
                        abianaChanged = true;
                    }
                    matchedCount++;
                    matchedAmount += rowAmt;
                } else if (rowPsid) {
                    totalRowsScanned++;
                    unmatchedCount++;
                }
            });

            fallbackCircleDeltas.forEach((amt, lKey) => {
                if (!dailyRecoveryLedger[lKey] || typeof dailyRecoveryLedger[lKey] !== 'object') {
                    dailyRecoveryLedger[lKey] = {};
                }
                if (todayKey !== targetDateVal && dailyRecoveryLedger[lKey][todayKey] !== undefined) {
                    const rem = Math.max(0, (Number(dailyRecoveryLedger[lKey][todayKey]) || 0) - amt);
                    if (rem > 0) dailyRecoveryLedger[lKey][todayKey] = rem;
                    else delete dailyRecoveryLedger[lKey][todayKey];
                }
                if (!markPrevious) {
                    dailyRecoveryLedger[lKey][targetDateVal] = (Number(dailyRecoveryLedger[lKey][targetDateVal]) || 0) + amt;
                }
            });

            if (activeUid) {
                saveUserCache(activeUid, 'daily_ledger', dailyRecoveryLedger, 'abiana');
                if (abianaChanged) saveUserCache(activeUid, 'abiana_challan_dates', abianaChallanDates, 'abiana');
            }
            if (currentUser) {
                await syncUserBackupToCloud('abiana');
                setCloudStatus("Cloud Synced 🟢");
            }
        }

        if (fileInp) fileInp.value = '';
        renderDailyLedgerTable();
        refreshActiveReportOrStatementIfVisible();
        if (document.getElementById('aitReportPersonsModal')?.classList.contains('show')) {
            refreshAitReportAndPersonsModalIfActive();
        }
        renderAitModalIfOpen();

        const targetLabel = markPrevious ? 'Previous Recovery (سابقہ وصولی)' : `${targetIsoDate} (${formatDottedDate(targetIsoDate)})`;
        const extraUnmatched = unmatchedCount > 0 ? ` | غیر میچ: ${unmatchedCount.toLocaleString()}` : '';
        const extraUnpaid = skippedUnpaidCount > 0 ? ` | نظرانداز (Unpaid): ${skippedUnpaidCount.toLocaleString()}` : '';
        showFeedback(
            `✅ ${matchedCount.toLocaleString()} ادا شدہ چالانز (${Math.round(matchedAmount).toLocaleString()} روپے) کامیابی سے "${targetLabel}" پر سیٹ ہو گئے!${extraUnmatched}${extraUnpaid}`,
            matchedCount === 0
        );
    } catch (err) {
        console.error('Stamp past payment dates error:', err);
        showFeedback(`❌ خرابی: ${err?.message || err}`, true);
    } finally {
        if (btn) btn.disabled = false;
    }
}

window.deleteDailyLedgerEntry = async (encKey, encDate) => {
    const lKey = decodeURIComponent(encKey || '');
    const dt = decodeURIComponent(encDate || '');
    if (!dt) return;
    if (dailyRecoveryLedger[lKey]) {
        delete dailyRecoveryLedger[lKey][dt];
    }
    if (isAitMode()) {
        const parts = lKey.split('___');
        const targetNormCircle = parts[0] || '';
        const prefix = `${targetNormCircle}___${parts[1]}___`;
        Object.keys(dailyRecoveryLedger || {}).forEach(k => {
            if (k.startsWith(prefix) && dailyRecoveryLedger[k]) {
                delete dailyRecoveryLedger[k][dt];
            }
        });
        let clearedAnyDate = false;
        const resolveCache = new Map();
        aitTaxpayers.forEach(p => {
            if (!p || isAitRecordUnassigned(p)) return;
            if (normalizeAitGovDateToIso(p.paymentDate) !== dt) return;
            const canonC = resolveAitTaxpayerCircleForLedger(p, resolveCache);
            if (canonC && normalizeEngKey(canonC) === targetNormCircle) {
                p.paymentDate = 'PREVIOUS';
                clearedAnyDate = true;
            }
        });
        if (clearedAnyDate) {
            await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true, keepCloudSavingStatus: true });
        }
    }
    if (activeUid) saveUserCache(activeUid, 'daily_ledger', dailyRecoveryLedger);
    schedulePortalStateSync();
    renderDailyLedgerTable();
    refreshActiveReportOrStatementIfVisible();
};

// ==========================================================================
// BULK EDIT DISTRICT / TEHSIL / REVENUE CIRCLE MODAL
// ==========================================================================
function openBulkHierarchyEditModal() {
    const distSel = document.getElementById('bulkOrigDistrict');
    if (!distSel) return;

    const districts = getUniqueDistricts();
    distSel.innerHTML = '<option value="all">تمام اضلاع (All)</option>' +
        districts.map(d => `<option value="${escHtml(d)}">${escHtml(d)} (${escHtml(toUrduName(d))})</option>`).join('');

    const curDist = document.getElementById('filterDistrict')?.value || 'all';
    distSel.value = (curDist !== 'all' && districts.includes(curDist)) ? curDist : 'all';

    onBulkOrigDistrictChange(true);

    ['bulkNewDistrict', 'bulkNewDistrictUrdu', 'bulkNewTehsil', 'bulkNewTehsilUrdu'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.value = '';
    });

    const modalEl = document.getElementById('bulkEditHierarchyModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        window.bootstrap.Modal.getOrCreateInstance(modalEl).show();
    }
}

function onBulkOrigDistrictChange(trySyncFilters = false) {
    const dist = document.getElementById('bulkOrigDistrict')?.value || 'all';
    const tehSel = document.getElementById('bulkOrigTehsil');
    if (!tehSel) return;

    const tehsils = getTehsilsForDistrict(dist);
    tehSel.innerHTML = '<option value="all">تمام تحصیلیں (All)</option>' +
        tehsils.map(t => `<option value="${escHtml(t)}">${escHtml(t)} (${escHtml(toUrduName(t))})</option>`).join('');

    const curTeh = (trySyncFilters === true) ? (document.getElementById('filterTehsil')?.value || 'all') : 'all';
    tehSel.value = (curTeh !== 'all' && tehsils.includes(curTeh)) ? curTeh : 'all';
    updateBulkHierarchyMatchBadge();
}

function getBulkMatchedMasterRecords() {
    const dist = document.getElementById('bulkOrigDistrict')?.value || 'all';
    const teh = document.getElementById('bulkOrigTehsil')?.value || 'all';
    return masterMouzas.filter(m => {
        if (!m) return false;
        if (dist !== 'all' && (m.district || 'Muzaffargarh') !== dist) return false;
        if (teh !== 'all' && (m.tehsil || 'Kot Adu') !== teh) return false;
        return true;
    });
}

function updateBulkHierarchyMatchBadge() {
    const badge = document.getElementById('bulkMatchedMouzasCountBadge');
    if (!badge) return;
    const matched = getBulkMatchedMasterRecords();
    const uniqueVillages = new Set(matched.map(m => `${normalizeEngKey(m.revenueCircle)}___${normalizeEngKey(m.village)}`)).size;
    badge.innerText = `متاثر ہونے والے ریکارڈز: ${matched.length} (${uniqueVillages} موضع جات)`;
}

async function handleApplyBulkHierarchyEdit() {
    const targets = getBulkMatchedMasterRecords();
    if (targets.length === 0) {
        return alert("منتخب ضلع یا تحصیل کے تحت کوئی ریکارڈ موجود نہیں ہے!");
    }

    const newDist = (document.getElementById('bulkNewDistrict')?.value || '').trim();
    const newDistUrdu = (document.getElementById('bulkNewDistrictUrdu')?.value || '').trim();
    const newTeh = (document.getElementById('bulkNewTehsil')?.value || '').trim();
    const newTehUrdu = (document.getElementById('bulkNewTehsilUrdu')?.value || '').trim();

    if (!newDist && !newDistUrdu && !newTeh && !newTehUrdu) {
        return alert("براہ کرم نیا ضلع یا تحصیل کا نام (انگریزی یا اردو) درج کریں!");
    }

    const editMode = activeWbMode;
    const firestoreChanges = [];

    targets.forEach(rec => {
        const prevDist = rec.district || 'Muzaffargarh';
        const prevTeh = rec.tehsil || 'Kot Adu';

        if (newDist) {
            rec.district = newDist;
            if (!newDistUrdu && normalizeEngKey(prevDist) !== normalizeEngKey(newDist)) {
                delete rec.districtUrdu;
            }
        }
        if (newDistUrdu) {
            rec.districtUrdu = newDistUrdu;
            urduOverrides[String(rec.district || 'Muzaffargarh').trim().toLowerCase()] = newDistUrdu;
        }
        if (newTeh) {
            rec.tehsil = newTeh;
            if (!newTehUrdu && normalizeEngKey(prevTeh) !== normalizeEngKey(newTeh)) {
                delete rec.tehsilUrdu;
            }
        }
        if (newTehUrdu) {
            rec.tehsilUrdu = newTehUrdu;
            urduOverrides[String(rec.tehsil || 'Kot Adu').trim().toLowerCase()] = newTehUrdu;
        }
        rec.recoveryMode = editMode;
        const docId = getMasterDocId(rec, editMode);
        firestoreChanges.push({ rec, docId });
    });

    if (activeUid) {
        saveUserCache(activeUid, 'master_mouzas', masterMouzas, editMode);
        saveUserCache(activeUid, 'urdu_overrides', urduOverrides, editMode);
    }

    if (currentUser) {
        const uid = currentUser.uid;
        setCloudStatus("Saving... 🟡");
        try {
            for (let i = 0; i < firestoreChanges.length; i += 300) {
                const batch = writeBatch(db);
                firestoreChanges.slice(i, i + 300).forEach(ch => {
                    batch.set(doc(db, "users", uid, "master_mouzas", ch.docId), {
                        ...ch.rec,
                        recoveryMode: editMode,
                        userId: uid,
                        updatedAt: new Date().toISOString()
                    }, { merge: true });
                });
                await batch.commit();
            }
            await syncUserBackupToCloud(editMode);
        } catch (err) {
            console.warn("Bulk district/tehsil update cloud sync warning:", err);
        }
        setCloudStatus("Cloud Synced 🟢");
    }

    const modalEl = document.getElementById('bulkEditHierarchyModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        window.bootstrap.Modal.getInstance(modalEl)?.hide();
    }

    refreshAllUI();
    alert(`✅ ${targets.length} ریکارڈز میں ضلع / تحصیل کا نام کامیابی سے تبدیل ہو گیا! باقی تمام ڈیٹا مکمل محفوظ ہے۔`);
}

// ==========================================================================
// GOV PORTAL CHROME EXTENSION BRIDGE (wasil_baki.html - e-Abiana & AIT)
// ==========================================================================
const WB_EXTENSION_STORE_URL = 'https://chromewebstore.google.com/detail/abiana-pro-gov-sync-helpe/dpedliaaadhoanbieochfjjpcfnfikea?authuser=0&hl=en';
let wbIsExtensionInstalled = false;
let wbExtensionBridgeBound = false;
let wbGovFetchInFlight = false;
let wbGovFetchTimeoutId = null;
let wbGovProgressIntervalId = null;
let wbGovProgressHideTimerId = null;
let wbGovProgressPct = 0;
let wbGovProgressStartAt = 0;

function restoreWbGovFetchBtnLabel() {
    const btn = document.getElementById('btnWbFetchGovData');
    if (!btn) return;
    btn.innerText = isAitMode()
        ? '⚡ Auto Fetch from Gov Website (گورنمنٹ AIT پورٹل سے خودکار ڈیٹا حاصل کریں)'
        : '⚡ Auto Fetch from Gov Website (گورنمنٹ e-Abiana سائٹ سے خودکار ڈیٹا حاصل کریں)';
}

function renderWbGovProgressUI(pct, text, isComplete = false) {
    const loadingBox = document.getElementById('wbGovExtLoadingBox');
    const bar = document.getElementById('wbGovExtProgressBar');
    const textEl = document.getElementById('wbGovExtLoadingText');
    const metaEl = document.getElementById('wbGovExtProgressMeta');
    const spinner = document.getElementById('wbGovExtSpinner');
    if (!loadingBox) return;

    const clamped = Math.max(0, Math.min(100, Math.round(Number(pct) || 0)));
    wbGovProgressPct = clamped;
    loadingBox.classList.remove('d-none');
    loadingBox.classList.toggle('is-complete', !!isComplete);

    if (bar) {
        bar.style.width = `${clamped}%`;
        bar.classList.toggle('progress-bar-animated', !isComplete);
        bar.classList.toggle('progress-bar-striped', !isComplete);
    }
    if (spinner) {
        spinner.classList.toggle('d-none', !!isComplete);
    }
    if (textEl && text) {
        textEl.innerText = text;
    }
    if (metaEl) {
        if (isComplete) {
            metaEl.className = 'small fw-bold text-success';
            metaEl.innerText = '100% ✓';
        } else {
            const elapsedSec = wbGovProgressStartAt > 0
                ? Math.max(1, Math.floor((Date.now() - wbGovProgressStartAt) / 1000))
                : 0;
            metaEl.className = 'small fw-bold text-primary';
            metaEl.innerText = elapsedSec > 0 ? `${clamped}% • ${elapsedSec}s` : `${clamped}%`;
        }
    }
}

function startWbGovProgressTicker() {
    if (wbGovProgressIntervalId) {
        clearInterval(wbGovProgressIntervalId);
        wbGovProgressIntervalId = null;
    }
    if (wbGovProgressHideTimerId) {
        clearTimeout(wbGovProgressHideTimerId);
        wbGovProgressHideTimerId = null;
    }
    wbGovProgressStartAt = Date.now();
    wbGovProgressPct = 10;

    const initialMsg = isAitMode()
        ? '⏳ گورنمنٹ AIT پورٹل سے ڈیٹا اٹھایا جا رہا ہے اور ریکارڈز اپڈیٹ ہو رہے ہیں...'
        : '⏳ گورنمنٹ e-Abiana پورٹل سے ڈیٹا اٹھایا جا رہا ہے اور ریکارڈز اپڈیٹ ہو رہے ہیں...';
    renderWbGovProgressUI(10, initialMsg, false);

    wbGovProgressIntervalId = setInterval(() => {
        if (!wbGovFetchInFlight) return;
        const nextPct = wbGovProgressPct < 76
            ? Math.min(76, wbGovProgressPct + (wbGovProgressPct < 40 ? 4 : 2))
            : wbGovProgressPct;
        renderWbGovProgressUI(nextPct, null, false);
    }, 450);
}

function advanceWbGovProgress(pct, text) {
    const targetPct = Math.max(wbGovProgressPct, Math.min(96, Number(pct) || wbGovProgressPct));
    renderWbGovProgressUI(targetPct, text, false);
}

function stopWbGovProgress(isSuccess, completeText = '') {
    if (wbGovProgressIntervalId) {
        clearInterval(wbGovProgressIntervalId);
        wbGovProgressIntervalId = null;
    }
    wbGovFetchInFlight = false;
    const btn = document.getElementById('btnWbFetchGovData');
    if (btn) {
        btn.disabled = false;
        restoreWbGovFetchBtnLabel();
    }

    const loadingBox = document.getElementById('wbGovExtLoadingBox');
    if (!loadingBox) return;

    if (isSuccess) {
        renderWbGovProgressUI(100, completeText || '✅ تمام ریکارڈز کامیابی سے اپڈیٹ ہو گئے ہیں!', true);
        if (wbGovProgressHideTimerId) clearTimeout(wbGovProgressHideTimerId);
        wbGovProgressHideTimerId = setTimeout(() => {
            wbGovProgressHideTimerId = null;
            if (!wbGovFetchInFlight) {
                loadingBox.classList.add('d-none');
                loadingBox.classList.remove('is-complete');
            }
        }, 4500);
    } else {
        loadingBox.classList.add('d-none');
        loadingBox.classList.remove('is-complete');
    }
}

function scheduleWbGovFetchTimeout() {
    if (wbGovFetchTimeoutId) {
        clearTimeout(wbGovFetchTimeoutId);
    }
    wbGovFetchTimeoutId = setTimeout(() => {
        wbGovFetchTimeoutId = null;
        if (!wbGovFetchInFlight) return;
        stopWbGovProgress(false);
        const timeoutMsg = isAitMode()
            ? "گورنمنٹ AIT پورٹل سے مقررہ وقت میں جواب موصول نہیں ہوا۔ براہ کرم یقینی بنائیں کہ ایکسٹینشن فعال ہے اور AIT پورٹل کا صفحہ کھلا ہوا ہے۔"
            : "گورنمنٹ e-Abiana پورٹل سے مقررہ وقت میں جواب موصول نہیں ہوا۔ براہ کرم یقینی بنائیں کہ ایکسٹینشن فعال ہے اور LumberdarRecovery صفحہ کھلا ہوا ہے۔";
        setWbGovExtensionStatusAlert(timeoutMsg, 'warning');
        alert(timeoutMsg);
    }, 30000);
}

function setWbGovExtensionStatusAlert(text, variant = 'info') {
    const alertEl = document.getElementById('wbGovExtStatusAlert');
    if (!alertEl) return;
    if (!text) {
        alertEl.className = 'alert py-2 px-3 small fw-semibold mb-0 d-none';
        alertEl.innerText = '';
        return;
    }
    alertEl.className = `alert alert-${variant} py-2 px-3 small fw-semibold mb-0`;
    alertEl.style.whiteSpace = 'pre-line';
    alertEl.innerText = text;
}

function setWbGovFetchLoadingState(isLoading) {
    wbGovFetchInFlight = !!isLoading;
    const btn = document.getElementById('btnWbFetchGovData');
    if (btn) {
        btn.disabled = !!isLoading;
        if (isLoading) {
            btn.innerText = '⏳ گورنمنٹ پورٹل سے ڈیٹا اپڈیٹ ہو رہا ہے... براہ کرم انتظار کریں';
        } else {
            restoreWbGovFetchBtnLabel();
        }
    }
    if (isLoading) {
        startWbGovProgressTicker();
    } else {
        stopWbGovProgress(false);
    }
}

function updateWbGovExtensionBridgeUI() {
    const notInstalledView = document.getElementById('wbGovExtNotInstalledView');
    const installedView = document.getElementById('wbGovExtInstalledView');
    const installLink = document.getElementById('btnWbInstallGovExtension');
    const badge = document.getElementById('wbGovExtBadge');

    if (installLink) installLink.href = WB_EXTENSION_STORE_URL;
    if (notInstalledView) notInstalledView.classList.toggle('d-none', wbIsExtensionInstalled);
    if (installedView) installedView.classList.toggle('d-none', !wbIsExtensionInstalled);
    if (badge) {
        if (wbIsExtensionInstalled) {
            badge.className = 'badge bg-success-subtle text-success border border-success';
            badge.innerText = 'Extension Active ✓';
        } else {
            badge.className = 'badge bg-warning-subtle text-warning-emphasis border';
            badge.innerText = 'Extension Required';
        }
    }
}

function wbBase64ToFile(base64Str, fileName = 'gov_recovery.xlsx') {
    const cleanBase64 = String(base64Str || '').replace(/^data:[^;]+;base64,/, '').replace(/\s+/g, '');
    const binaryStr = atob(cleanBase64);
    const bytes = new Uint8Array(binaryStr.length);
    for (let i = 0; i < binaryStr.length; i++) {
        bytes[i] = binaryStr.charCodeAt(i);
    }
    const safeName = String(fileName || 'gov_recovery.xlsx').trim() || 'gov_recovery.xlsx';
    const lowerName = safeName.toLowerCase();
    const mimeType = lowerName.endsWith('.csv')
        ? 'text/csv'
        : lowerName.endsWith('.xls')
            ? 'application/vnd.ms-excel'
            : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    return new File([bytes], safeName, { type: mimeType });
}

async function handleWbGovExtensionMessage(event) {
    const msg = event && event.data;
    if (!msg || typeof msg !== 'object') return;

    if (msg.type === 'ABIANA_EXT_PONG') {
        wbIsExtensionInstalled = true;
        updateWbGovExtensionBridgeUI();
        return;
    }

    if (msg.type === 'ABIANA_GOV_DATA_PROGRESS' || msg.type === 'ABIANA_FETCH_PROGRESS') {
        const expectedTarget = isAitMode() ? 'WASIL_AIT' : 'WASIL_ABIANA';
        if (msg.target && msg.target !== expectedTarget) return;
        if (!wbGovFetchInFlight) return;
        scheduleWbGovFetchTimeout();
        let nextPct = wbGovProgressPct + 3;
        if (typeof msg.percent === 'number' && isFinite(msg.percent)) {
            nextPct = Math.round(12 + (Math.max(0, Math.min(100, msg.percent)) * 0.66));
        } else if (Number(msg.total) > 0 && Number(msg.current) >= 0) {
            nextPct = Math.round(12 + (Math.min(1, Number(msg.current) / Number(msg.total)) * 66));
        }
        const liveText = msg.message
            ? `⏳ ${msg.message}`
            : (Number(msg.count || msg.fetchedCount) > 0
                ? `⏳ گورنمنٹ پورٹل سے ${Number(msg.count || msg.fetchedCount).toLocaleString()} ریکارڈز حاصل ہو گئے، مزید ڈیٹا اپڈیٹ ہو رہا ہے...`
                : null);
        advanceWbGovProgress(Math.min(78, nextPct), liveText);
        return;
    }

    if (msg.type === 'ABIANA_GOV_DATA_RESULT') {
        const expectedTarget = isAitMode() ? 'WASIL_AIT' : 'WASIL_ABIANA';
        if (msg.target && msg.target !== expectedTarget) return;

        if (wbGovFetchTimeoutId) {
            clearTimeout(wbGovFetchTimeoutId);
            wbGovFetchTimeoutId = null;
        }

        if (msg.success !== true) {
            stopWbGovProgress(false);
            const errMsg = (msg.errorCode === 'NO_GOV_TAB')
                ? (isAitMode()
                    ? "برائے مہربانی دوسرے ٹیب میں ait.punjab.gov.pk کا Challans صفحہ کھولیں، پھر دوبارہ کوشش کریں۔"
                    : "برائے مہربانی دوسرے ٹیب میں eabiana-irrigation.punjab.gov.pk کا LumberdarRecovery صفحہ کھول کر Search/Filter دبائیں، پھر دوبارہ کوشش کریں۔")
                : (msg.message || "گورنمنٹ پورٹل سے ڈیٹا حاصل کرنے میں خرابی پیش آئی۔");
            setWbGovExtensionStatusAlert(errMsg, 'danger');
            alert(errMsg);
            return;
        }

        const selectedReportYear = (document.getElementById('reportYearSelect')?.value || '2026').trim();
        let finalAlertText = '';
        let finalAlertVariant = 'success';
        let errorAlertText = '';

        try {
            if (isAitMode()) {
                advanceWbGovProgress(78, '🔄 گورنمنٹ AIT پورٹل سے ڈیٹا موصول ہو گیا — کلاؤڈ پر محفوظ ہو رہا ہے...');
                let parsedRows = [];
                let rawRowsCount = 0;
                const portalExpectedCount = Number(msg.totalExpected) > 0 ? Number(msg.totalExpected) : 0;

                const formatHonestAitExtensionAlert = (resObj) => {
                    const receivedCount = Number(resObj?.rawRowsCount ?? parsedRows.length) || 0;
                    const expectedCount = portalExpectedCount > 0
                        ? portalExpectedCount
                        : (Number(resObj?.expectedCount) || receivedCount);
                    const isIncomplete = expectedCount > 0 && receivedCount < expectedCount;
                    const incompleteMsg = isIncomplete
                        ? `⚠️ گورنمنٹ پورٹل سے صرف ${expectedCount.toLocaleString()} میں سے ${receivedCount.toLocaleString()} ریکارڈز حاصل ہوئے، برائے مہربانی ایکسٹینشن اپڈیٹ/ری لوڈ کریں۔\n`
                        : '';
                    if (resObj && resObj.error) {
                        return {
                            variant: isIncomplete ? 'danger' : 'warning',
                            text: `${incompleteMsg}${resObj.message}`
                        };
                    }
                    const dupTxt = (resObj?.duplicateCnicAddedCount || 0) > 0 ? ` | ڈبل چالان: ${resObj.duplicateCnicAddedCount}` : '';
                    const unmTxt = (resObj?.unmatchedCnicCount || 0) > 0 ? ` | غیر میچ: ${resObj.unmatchedCnicCount}` : '';
                    const missingCnt = Array.isArray(currentMissingAitChallansList) ? currentMissingAitChallansList.length : 0;
                    const missingLine = missingCnt > 0
                        ? `\n⚠️ نئے ادا شدہ چالان جو ماسٹر لسٹ میں نہیں: ${missingCnt.toLocaleString()} (نیچے "Add & Assign Mouza/Circle" بٹن سے شامل کریں)`
                        : '';
                    return {
                        variant: isIncomplete ? 'danger' : 'success',
                        text: `${incompleteMsg}${isIncomplete ? '⚠️' : '✅'} گورنمنٹ AIT پورٹل سنک مکمل! موصول شدہ ریکارڈز: ${receivedCount.toLocaleString()} / ${(expectedCount || receivedCount).toLocaleString()} | PAID: ${(resObj?.matchedPaidCount || 0).toLocaleString()} | UNPAID: ${(resObj?.matchedUnpaidCount || 0).toLocaleString()}${dupTxt}${unmTxt} | موضع جات: ${resObj?.updatedCount || 0}${missingLine}`
                    };
                };

                if (Array.isArray(msg.rows)) {
                    rawRowsCount = msg.rows.length;
                    msg.rows.forEach(obj => {
                        const cnicRaw = getAitField(obj, ['cnic', 'CNIC', 'CNIC No', 'CNIC Number', 'شناختی کارڈ', 'شناختی کارڈ نمبر', 'ID Card'], [k => k.includes('cnic') || k.includes('شناختی')]);
                        const cnicKey = normalizeCnicKey(cnicRaw);
                        const psidRaw = normalizePsidKey(getAitField(obj, ['psid', 'PSID', 'PSID No', 'Challan No', 'Challan', 'challanNo', 'چالان نمبر'], [k => k.includes('psid') || k.includes('challan')]));
                        const rowName = getAitField(obj, ['name', 'Name', 'Taxpayer Name', 'Person Name', 'نام']);
                        const rowFatherName = getAitField(obj, ['fatherName', 'Father Name', "Father's Name", 'Fathers Name', 'Father', 'ولدیت']);
                        if (!cnicKey && !psidRaw && !(rowName && rowFatherName)) return;
                        const rowMouza = getAitField(obj, ['موضع', 'mouza', 'Mouza', 'Mouza Name', 'Mauza', 'village', 'Village', 'Village Name']);
                        const rowCircle = getAitField(obj, ['قانون گوئی', 'قانونگوئی', 'Kanongoi', 'Qanungoi', 'circle', 'Circle', 'Revenue Circle', 'RevenueCircle', 'RevenueCircle Name', 'سرکل']);
                        parsedRows.push({ obj, cnicKey, rowMouza, rowCircle, fileStatusHint: '' });
                    });
                }

                if (parsedRows.length === 0 && !Array.isArray(msg.rows)) {
                    let aitFile = null;
                    if (msg.csvText) {
                        aitFile = new File([String(msg.csvText)], msg.fileName || 'ait_challans.csv', { type: 'text/csv' });
                    } else if (msg.fileBase64) {
                        aitFile = wbBase64ToFile(msg.fileBase64, msg.fileName || 'ait_challans.xlsx');
                    }
                    if (aitFile) {
                        advanceWbGovProgress(80, '📥 گورنمنٹ AIT فائل موصول ہو گئی — چیک اور کلاؤڈ پر محفوظ ہو رہا ہے...');
                        const res = await tryHandleAitCnicUpdateExcel([aitFile], selectedReportYear, {
                            fromGovExtension: true,
                            suppressAlert: true,
                            awaitCloudBackup: true,
                            totalExpected: portalExpectedCount,
                            onProgress: (pct, txt) => advanceWbGovProgress(pct, txt)
                        });
                        if (res && res.handled) {
                            const formatted = formatHonestAitExtensionAlert(res);
                            finalAlertVariant = formatted.variant;
                            finalAlertText = formatted.text;
                            return;
                        }
                    }
                }

                if (parsedRows.length === 0) {
                    if (portalExpectedCount > 0) {
                        throw new Error(`گورنمنٹ پورٹل سے صرف ${portalExpectedCount.toLocaleString()} میں سے ${rawRowsCount.toLocaleString()} ریکارڈز حاصل ہوئے، برائے مہربانی ایکسٹینشن اپڈیٹ/ری لوڈ کریں۔`);
                    }
                    throw new Error("گورنمنٹ AIT پورٹل سے کوئی درست CNIC / PSID / نام ریکارڈ موصول نہیں ہوا۔");
                }

                advanceWbGovProgress(80, `☁️ ${rawRowsCount.toLocaleString()} AIT ریکارڈز موصول — کلاؤڈ پر محفوظ ہو رہے ہیں...`);
                const res = await processAitCnicStatusParsedRows(parsedRows, selectedReportYear, {
                    fromGovExtension: true,
                    suppressAlert: true,
                    awaitCloudBackup: true,
                    rawRowsCount,
                    totalExpected: portalExpectedCount || rawRowsCount,
                    onProgress: (pct, txt) => advanceWbGovProgress(pct, txt)
                });
                const formatted = formatHonestAitExtensionAlert(res);
                finalAlertVariant = formatted.variant;
                const isIncomplete = (portalExpectedCount > 0 ? portalExpectedCount : (Number(res?.expectedCount) || rawRowsCount)) > (Number(res?.rawRowsCount ?? parsedRows.length) || 0);
                // Show #wbGovExtStatusAlert in AIT mode ONLY on error or incomplete fetch; crisp single summary lives in #wbGovVerificationBanner
                finalAlertText = (isIncomplete || res?.error) ? formatted.text : '';
            } else {
                // e-Abiana Wasil Baqi Mode (LumberdarRecovery.aspx)
                advanceWbGovProgress(78, '🔄 گورنمنٹ e-Abiana پورٹل سے ڈیٹا موصول ہو گیا — کلاؤڈ پر محفوظ ہو رہا ہے...');
                const candidateGroups = [];
                if (Array.isArray(msg.rows) && msg.rows.length > 0) {
                    if (Array.isArray(msg.rows[0])) {
                        const aoaRes = aoaToRowObjectsWithMeta(msg.rows);
                        if (aoaRes && Array.isArray(aoaRes.rows) && aoaRes.rows.length > 0) {
                            candidateGroups.push([{ name: msg.fileName || 'Gov_LumberdarRecovery', rows: aoaRes.rows }]);
                        }
                    } else {
                        const objRows = msg.rows.filter(r => r && typeof r === 'object');
                        if (objRows.length > 0) {
                            candidateGroups.push([{ name: msg.fileName || 'Gov_LumberdarRecovery', rows: objRows }]);
                        }
                    }
                }
                if (msg.csvText) {
                    const abianaCsvFile = new File([String(msg.csvText)], msg.fileName || 'lumberdar_recovery.csv', { type: 'text/csv' });
                    const parsed = await parseUploadedSpreadsheetFile(abianaCsvFile);
                    if (parsed && Array.isArray(parsed.rows) && parsed.rows.length > 0) {
                        candidateGroups.push([{ name: abianaCsvFile.name, rows: parsed.rows }]);
                    }
                }
                if (msg.fileBase64) {
                    const abianaFile = wbBase64ToFile(msg.fileBase64, msg.fileName || 'lumberdar_recovery.xlsx');
                    const parsed = await parseUploadedSpreadsheetFile(abianaFile);
                    if (parsed && Array.isArray(parsed.rows) && parsed.rows.length > 0) {
                        candidateGroups.push([{ name: abianaFile.name, rows: parsed.rows }]);
                    }
                }
                const rawHtmlPayload = msg.html || msg.tableHtml || '';
                if (rawHtmlPayload && typeof parseHtmlTablesToRows === 'function') {
                    const htmlParsed = parseHtmlTablesToRows(String(rawHtmlPayload));
                    if (htmlParsed && Array.isArray(htmlParsed.rows) && htmlParsed.rows.length > 0) {
                        candidateGroups.push([{ name: 'Gov_HTML_Table', rows: htmlParsed.rows }]);
                    }
                }

                if (candidateGroups.length === 0) {
                    throw new Error("گورنمنٹ e-Abiana پورٹل سے کوئی ریکارڈ موصول نہیں ہوا۔");
                }

                const fallbackCircle = String(msg.revenueCircle || msg.circle || msg.filterCircle || '').trim();
                let res = null;
                for (let gIdx = 0; gIdx < candidateGroups.length; gIdx++) {
                    const rowGroups = candidateGroups[gIdx];
                    const receivedRowCount = rowGroups.reduce((sum, g) => sum + ((g && Array.isArray(g.rows)) ? g.rows.length : 0), 0);
                    advanceWbGovProgress(82, `☁️ ${(msg.totalExpected || receivedRowCount).toLocaleString()} e-Abiana ریکارڈز کلاؤڈ پر محفوظ ہو رہے ہیں...`);
                    const attempt = await processWasilAbianaUpdateRowGroups(rowGroups, {
                        fromGovExtension: true,
                        suppressAlert: true,
                        awaitCloudBackup: true,
                        fallbackCircle,
                        totalExpected: msg.totalExpected || receivedRowCount,
                        onProgress: (pct, txt) => advanceWbGovProgress(pct, txt)
                    });
                    res = attempt;
                    if (attempt && attempt.success) break;
                }

                if (res && res.success) {
                    const expectedCnt = Number(msg.totalExpected) > 0 ? Number(msg.totalExpected) : res.totalRowsRead;
                    const isPartial = expectedCnt > res.totalRowsRead && res.totalRowsRead > 0;
                    finalAlertVariant = isPartial ? 'warning' : 'success';
                    finalAlertText = isPartial
                        ? `⚠️ گورنمنٹ e-Abiana پورٹل پر کل ${expectedCnt.toLocaleString()} ریکارڈز تھے لیکن ${res.totalRowsRead.toLocaleString()} موصول ہوئے — موضع جات اپڈیٹ: ${res.updatedVillagesCount.toLocaleString()} | ڈیمانڈ: ${res.totalFilteredDemand.toLocaleString()} | وصول: ${res.totalFilteredPaid.toLocaleString()}`
                        : `✅ گورنمنٹ e-Abiana سنک مکمل! ریکارڈز: ${res.totalRowsRead.toLocaleString()} | موضع جات اپڈیٹ: ${res.updatedVillagesCount.toLocaleString()} | ڈیمانڈ: ${res.totalFilteredDemand.toLocaleString()} | وصول: ${res.totalFilteredPaid.toLocaleString()}`;
                } else {
                    finalAlertVariant = 'danger';
                    finalAlertText = (res && res.message) || "ڈیٹا اپڈیٹ نہیں ہو سکا۔";
                }
            }
        } catch (err) {
            console.error('Wasil Baqi Gov fetch sync error:', err);
            errorAlertText = "گورنمنٹ پورٹل ڈیٹا پراسیس کرنے میں خرابی: " + (err?.message || err);
            finalAlertVariant = 'danger';
            finalAlertText = errorAlertText;
        } finally {
            stopWbGovProgress(false);
            if (finalAlertText) {
                setWbGovExtensionStatusAlert(finalAlertText, finalAlertVariant);
            } else {
                setWbGovExtensionStatusAlert('', 'info');
            }
            if (errorAlertText) {
                alert(errorAlertText);
            }
        }
    }
}

function handleWbFetchFromGovSite() {
    if (!currentUser) return alert("پہلے لاگ ان کریں / Please log in first.");
    if (wbGovFetchInFlight) return;

    const target = isAitMode() ? 'WASIL_AIT' : 'WASIL_ABIANA';
    setWbGovExtensionStatusAlert('', 'info');
    setWbGovFetchLoadingState(true);
    scheduleWbGovFetchTimeout();

    window.postMessage({ type: 'ABIANA_FETCH_GOV_DATA', target }, '*');
}

function setupWbGovExtensionBridge() {
    const box = document.getElementById('wbGovAutoFetchBox');
    if (!box) return;

    const btnFetch = document.getElementById('btnWbFetchGovData');
    if (btnFetch) {
        btnFetch.onclick = handleWbFetchFromGovSite;
    }
    const installLink = document.getElementById('btnWbInstallGovExtension');
    if (installLink) {
        installLink.href = WB_EXTENSION_STORE_URL;
    }

    if (!wbExtensionBridgeBound) {
        wbExtensionBridgeBound = true;
        window.addEventListener('message', handleWbGovExtensionMessage);
        window.addEventListener('focus', () => {
            window.postMessage({ type: 'ABIANA_EXT_PING' }, '*');
        });
    }

    updateWbGovExtensionBridgeUI();
    window.postMessage({ type: 'ABIANA_EXT_PING' }, '*');
    setTimeout(() => {
        if (!wbIsExtensionInstalled) {
            window.postMessage({ type: 'ABIANA_EXT_PING' }, '*');
        }
    }, 1000);
}

function setupWbSupportDonateSection() {
    const card = document.getElementById('supportDonateCard');
    const btnHide = document.getElementById('btnHideSupportCard');
    const btnNavbar = document.getElementById('btnNavbarSupport');
    const toast = document.getElementById('supportCopyToast');
    const STORAGE_KEY = 'abiana_support_card_hidden';

    if (card) {
        const isHidden = localStorage.getItem(STORAGE_KEY) === '1';
        card.classList.toggle('d-none', isHidden);
    }

    if (btnHide && card && !btnHide.dataset.bound) {
        btnHide.dataset.bound = '1';
        btnHide.onclick = () => {
            card.classList.add('d-none');
            try { localStorage.setItem(STORAGE_KEY, '1'); } catch (e) {}
        };
    }

    if (btnNavbar && card && !btnNavbar.dataset.bound) {
        btnNavbar.dataset.bound = '1';
        btnNavbar.onclick = () => {
            try { localStorage.removeItem(STORAGE_KEY); } catch (e) {}
            card.classList.remove('d-none');
            card.classList.add('support-card-highlight');
            setTimeout(() => card.classList.remove('support-card-highlight'), 1400);
            try { card.scrollIntoView({ behavior: 'smooth', block: 'center' }); } catch (e) {}
        };
    }

    document.querySelectorAll('.btn-copy-support').forEach(btn => {
        if (btn.dataset.bound) return;
        btn.dataset.bound = '1';
        btn.onclick = async () => {
            const targetId = btn.getAttribute('data-copy-target');
            const valEl = targetId ? document.getElementById(targetId) : null;
            const textToCopy = valEl ? valEl.innerText.trim() : '';
            if (!textToCopy) return;

            let copied = false;
            try {
                if (navigator.clipboard && navigator.clipboard.writeText) {
                    await navigator.clipboard.writeText(textToCopy);
                    copied = true;
                }
            } catch (e) {}

            if (!copied) {
                try {
                    const ta = document.createElement('textarea');
                    ta.value = textToCopy;
                    ta.setAttribute('readonly', '');
                    ta.style.position = 'fixed';
                    ta.style.opacity = '0';
                    document.body.appendChild(ta);
                    ta.select();
                    copied = document.execCommand('copy');
                    ta.remove();
                } catch (e) {}
            }

            if (copied) {
                const origHtml = btn.innerHTML;
                btn.innerText = '✓ Copied!';
                btn.classList.add('active');
                if (toast) {
                    toast.innerText = `✓ کاپی ہو گیا! (${textToCopy})`;
                    toast.classList.remove('d-none');
                }
                setTimeout(() => {
                    btn.innerHTML = origHtml;
                    btn.classList.remove('active');
                    if (toast) toast.classList.add('d-none');
                }, 2200);
            }
        };
    });
}

// ==========================================================================
// 11. AIT RECONCILIATION, MISSING PAID CHALLANS & DUPLICATE CNIC PANELS
// ==========================================================================
function computeAitReportIncludedSummaryAndSets() {
    const stmtEl = document.getElementById('statementContainer');
    const stmtVisible = Boolean(stmtEl && !stmtEl.classList.contains('d-none') && lastGeneratedStatementData && lastGeneratedStatementData.aitActive);
    const useYear = stmtVisible
        ? lastGeneratedStatementData.year
        : (document.getElementById('reportYearSelect')?.value || '2026').trim();
    const useDist = stmtVisible ? (lastGeneratedStatementData.selectedDist || 'all') : 'all';
    const useTehsil = stmtVisible && lastGeneratedStatementData.scope === 'tehsil'
        ? (lastGeneratedStatementData.selectedTehsil || 'all')
        : 'all';

    const allCirclesSet = new Set();
    const filteredCircleAgg = new Map();
    const filteredCircleNames = new Set();
    const seenAll = new Set();
    const seenFiltered = new Set();

    masterMouzas.forEach(m => {
        if (!m || !m.revenueCircle) return;
        const canonDisplayC = normalizeAitCircleCanonicalName(m.revenueCircle) || m.revenueCircle;
        if (isAitCircleExcluded(m.revenueCircle) || isAitCircleExcluded(canonDisplayC)) return;
        const mDist = m.district || 'Muzaffargarh';
        const mTeh = m.tehsil || 'Kot Adu';
        const normC = normalizeEngKey(m.revenueCircle);
        allCirclesSet.add(normC);

        if (useDist !== 'all' && normalizeEngKey(mDist) !== normalizeEngKey(useDist)) return;
        if (useTehsil !== 'all' && normalizeEngKey(mTeh) !== normalizeEngKey(useTehsil)) return;
        filteredCircleNames.add(normC);

        const cKey = `${normalizeEngKey(mDist)}___${normalizeEngKey(mTeh)}___${normC}`;
        if (!filteredCircleAgg.has(cKey)) {
            filteredCircleAgg.set(cKey, { revenueCircle: m.revenueCircle, demand: 0, paid: 0 });
        }

        const normV = normalizeEngKey(m.village || '');
        const allKey = `${normalizeEngKey(mDist)}___${normalizeEngKey(mTeh)}___${normC}___${normV}`;
        if (seenFiltered.has(allKey)) return;
        seenFiltered.add(allKey);
        seenAll.add(allKey);

        const acc = filteredCircleAgg.get(cKey);
        acc.demand += (Number(m.totalDemand) || 0);
        acc.paid += (Number(m.paidAmount) || 0);
    });

    const circleResolveCache = new Map();
    const resolveCanonCircle = (raw) => {
        const key = String(raw || '').trim();
        if (!key || isAitUnassignedText(key)) return '';
        if (circleResolveCache.has(key)) return circleResolveCache.get(key);
        const found = findMatchingMasterCircleForName(key) || '';
        circleResolveCache.set(key, found);
        return found;
    };

    const aitCircleDirect = new Map();
    let includedPaidCount = 0;
    const paidStatusMap = new Map();

    aitTaxpayers.forEach(p => {
        if (!p) return;
        const isPaid = getAitPersonStatus(p) === 'PAID';
        const hasValidLoc = !isAitRecordUnassigned(p);
        const canonC = hasValidLoc ? resolveCanonCircle(p.matchedCircle || p.circle || '') : '';
        const excluded = Boolean(canonC && isAitCircleExcluded(canonC));
        const normCanonC = (canonC && !excluded) ? normalizeEngKey(canonC) : '';

        if (normCanonC) {
            if (!aitCircleDirect.has(normCanonC)) aitCircleDirect.set(normCanonC, { demand: 0, paid: 0 });
            const f = aitCircleDirect.get(normCanonC);
            const amt = Number(p.amount) || 0;
            f.demand += amt;
            if (isPaid) f.paid += amt;
        }

        const inAny = Boolean(normCanonC && allCirclesSet.has(normCanonC));
        const inFiltered = Boolean(normCanonC && filteredCircleNames.has(normCanonC));
        if (isPaid && inFiltered) {
            includedPaidCount++;
        }
        paidStatusMap.set(p, { inAny, inFiltered, isPaid, canonCircle: canonC });
    });

    let reportPaidAmount = 0;
    const countedDirectCircles = new Set();
    filteredCircleAgg.forEach(entry => {
        const nc = normalizeEngKey(entry.revenueCircle);
        const direct = aitCircleDirect.get(nc);
        if (direct && direct.demand > 0) {
            if (!countedDirectCircles.has(nc)) {
                countedDirectCircles.add(nc);
                reportPaidAmount += direct.paid;
            }
            return;
        }
        reportPaidAmount += entry.paid;
    });

    return {
        useYear,
        useDist,
        useTehsil,
        reportPaidAmount: Math.round(reportPaidAmount),
        includedPaidCount,
        paidStatusMap,
        isFilteredSubScope: (useDist !== 'all' || useTehsil !== 'all')
    };
}

function renderAitReconciliationAndDuplicatePanels() {
    updateAitTaxpayersBadges();
    const wrapper = document.getElementById('aitReconciliationWrapper');
    if (!wrapper) return;

    if (!isAitMode()) {
        wrapper.classList.add('d-none');
        return;
    }

    const {
        useYear,
        paidStatusMap
    } = computeAitReportIncludedSummaryAndSets();

    // Build Missing / Unmatched / Unassigned Paid Challans list (ONLY genuinely not in any Mouza/Circle)
    const missingList = [];
    const aitByPsid = new Map();
    const aitByCnic = new Map();
    const aitByNamePair = new Map();
    const orderedReconIndices = aitTaxpayers.map((_, i) => i).sort((a, b) => {
        const ua = isAitRecordUnassigned(aitTaxpayers[a]) ? 1 : 0;
        const ub = isAitRecordUnassigned(aitTaxpayers[b]) ? 1 : 0;
        return ua - ub;
    });
    orderedReconIndices.forEach(idx => {
        const p = aitTaxpayers[idx];
        if (!p) return;
        const psidKey = isRealPsidValue(p.psid) ? normalizePsidKey(p.psid) : '';
        if (psidKey && !aitByPsid.has(psidKey)) aitByPsid.set(psidKey, idx);
        const cKey = normalizeCnicKey(p.cnic);
        if (cKey) {
            if (!aitByCnic.has(cKey)) aitByCnic.set(cKey, []);
            aitByCnic.get(cKey).push(idx);
        }
        const npKey = normalizePersonNamePairKey(p.name, p.fatherName);
        if (npKey) {
            if (!aitByNamePair.has(npKey)) aitByNamePair.set(npKey, []);
            aitByNamePair.get(npKey).push(idx);
        }
    });

    const matchedAitIndicesFromGov = new Set();
    const hasGovSnapshot = Boolean(aitGovSyncSnapshot && Array.isArray(aitGovSyncSnapshot.paidChallans));

    if (hasGovSnapshot) {
        aitGovSyncSnapshot.paidChallans.forEach(g => {
            const gPsid = isRealPsidValue(g.psid) ? normalizePsidKey(g.psid) : '';
            const gCnicKey = normalizeCnicKey(g.cnicKey || g.cnic);
            const gNamePair = normalizePersonNamePairKey(g.name, g.fatherName);
            let matchedIdx = -1;

            if (gPsid && aitByPsid.has(gPsid) && !matchedAitIndicesFromGov.has(aitByPsid.get(gPsid))) {
                matchedIdx = aitByPsid.get(gPsid);
            } else if (gCnicKey && aitByCnic.has(gCnicKey)) {
                const pool = aitByCnic.get(gCnicKey);
                for (let i = 0; i < pool.length; i++) {
                    const idx = pool[i];
                    if (matchedAitIndicesFromGov.has(idx)) continue;
                    const pPsid = isRealPsidValue(aitTaxpayers[idx]?.psid) ? normalizePsidKey(aitTaxpayers[idx]?.psid) : '';
                    if (!pPsid || !gPsid || pPsid === gPsid) {
                        matchedIdx = idx;
                        break;
                    }
                }
            } else if (gNamePair && aitByNamePair.has(gNamePair)) {
                const pool = aitByNamePair.get(gNamePair);
                for (let i = 0; i < pool.length; i++) {
                    const idx = pool[i];
                    if (matchedAitIndicesFromGov.has(idx)) continue;
                    if (!areCnicValuesCompatible(g.cnic, gCnicKey, aitTaxpayers[idx]?.cnic)) continue;
                    const pPsid = isRealPsidValue(aitTaxpayers[idx]?.psid) ? normalizePsidKey(aitTaxpayers[idx]?.psid) : '';
                    if (!pPsid || !gPsid || pPsid === gPsid) {
                        matchedIdx = idx;
                        break;
                    }
                }
            }

            if (matchedIdx < 0) {
                missingList.push({
                    name: g.name || '',
                    fatherName: g.fatherName || '',
                    cnic: g.cnic || gCnicKey || '',
                    cnicKey: gCnicKey,
                    psid: gPsid,
                    taxYear: g.taxYear || useYear,
                    paymentDate: normalizeAitStoredPaymentDate(g.paymentDate) || '',
                    amount: Number(g.amount) || 0,
                    mouzaHint: g.mouzaHint || '',
                    circleHint: g.circleHint || '',
                    reason: 'ماسٹر لسٹ میں موجود نہیں (Not in Master List)',
                    actionMode: 'add',
                    taxpayerId: ''
                });
            } else {
                matchedAitIndicesFromGov.add(matchedIdx);
                const person = aitTaxpayers[matchedIdx];
                const flags = paidStatusMap.get(person) || { inAny: false };
                if (!flags.inAny) {
                    missingList.push({
                        name: person.name || g.name || '',
                        fatherName: person.fatherName || g.fatherName || '',
                        cnic: person.cnic || g.cnic || gCnicKey || '',
                        cnicKey: gCnicKey,
                        psid: gPsid || normalizePsidKey(person.psid),
                        taxYear: g.taxYear || person.taxYear || useYear,
                        paymentDate: normalizeAitStoredPaymentDate(g.paymentDate) || normalizeAitStoredPaymentDate(person.paymentDate) || '',
                        amount: Number(person.amount) || Number(g.amount) || 0,
                        mouzaHint: person.mouza || g.mouzaHint || '',
                        circleHint: person.circle || g.circleHint || '',
                        reason: 'موضع یا سرکل تفویض نہیں (Circle/Mouza Not Assigned)',
                        actionMode: 'assign',
                        taxpayerId: person.id
                    });
                }
            }
        });
    }

    // Also include any Paid taxpayer in aitTaxpayers not covered above that has no valid Mouza/Circle in masterMouzas
    aitTaxpayers.forEach((p, idx) => {
        if (matchedAitIndicesFromGov.has(idx)) return;
        const flags = paidStatusMap.get(p);
        if (!flags || !flags.isPaid) return;
        if (!flags.inAny) {
            missingList.push({
                name: p.name || '',
                fatherName: p.fatherName || '',
                cnic: p.cnic || '',
                cnicKey: normalizeCnicKey(p.cnic),
                psid: normalizePsidKey(p.psid),
                taxYear: p.taxYear || useYear,
                paymentDate: normalizeAitStoredPaymentDate(p.paymentDate) || '',
                amount: Number(p.amount) || 0,
                mouzaHint: p.mouza || '',
                circleHint: p.circle || '',
                reason: 'موضع یا سرکل تفویض نہیں (Circle/Mouza Not Assigned)',
                actionMode: 'assign',
                taxpayerId: p.id
            });
        }
    });

    currentMissingAitChallansList = missingList;

    // Keep "Missing from Master List" alert hidden unless count > 0
    const missingCard = document.getElementById('aitMissingChallansCard');
    const missingBadge = document.getElementById('aitMissingChallansSummaryBadge');
    const missingTbody = document.getElementById('aitMissingChallansTableBody');
    if (missingList.length === 0) {
        wrapper.classList.add('d-none');
        if (missingCard) missingCard.classList.add('d-none');
        if (missingTbody) missingTbody.innerHTML = '';
    } else {
        wrapper.classList.remove('d-none');
        if (missingCard && missingTbody) {
            missingCard.classList.remove('d-none');
            const totalMissingAmt = missingList.reduce((sum, x) => sum + (Number(x.amount) || 0), 0);
            if (missingBadge) {
                missingBadge.innerText = `${missingList.length.toLocaleString()} چالان | رقم: ${Math.round(totalMissingAmt).toLocaleString()}`;
            }
            missingTbody.innerHTML = missingList.map((item, idx) => `
                <tr>
                    <td class="fw-bold">${idx + 1}</td>
                    <td class="fw-bold text-dark">${escHtml(item.name || '-')}</td>
                    <td>${escHtml(item.fatherName || '-')}</td>
                    <td dir="ltr" class="fw-bold">${escHtml(item.cnic || '-')}</td>
                    <td dir="ltr" class="font-monospace">${escHtml(item.psid || '-')}</td>
                    <td>${escHtml(item.taxYear || '-')}</td>
                    <td class="fw-bold text-success">${Math.round(Number(item.amount) || 0).toLocaleString()}</td>
                    <td><span class="badge bg-warning-subtle text-dark border border-warning">${escHtml(item.reason)}</span></td>
                    <td>
                        <button type="button" class="btn btn-success btn-sm py-0 px-2 fw-bold" onclick="window.openAitAssignMissingModal(${idx})">
                            ➕ Add &amp; Assign Mouza/Circle
                        </button>
                    </td>
                </tr>
            `).join('');
        }
    }

    if (typeof renderWbGovVerificationBanner === 'function') {
        renderWbGovVerificationBanner();
    }
}

function getActiveAitReportTotalAndIncludedSets() {
    const stmtEl = document.getElementById('statementContainer');
    const repEl = document.getElementById('reportContainer');
    const stmtVisible = Boolean(stmtEl && !stmtEl.classList.contains('d-none') && lastGeneratedStatementData && lastGeneratedStatementData.aitActive);
    const repVisible = Boolean(repEl && !repEl.classList.contains('d-none') && lastGeneratedReportData && lastGeneratedReportData.aitActive);

    const summary = computeAitReportIncludedSummaryAndSets();
    let reportTotalRecovery = summary.reportPaidAmount;
    let scopeMode = 'all';
    let activeCircleKey = '';

    if (stmtVisible) {
        const dataRows = (lastGeneratedStatementData.rows || []).filter(r => r.type === 'data');
        if (dataRows.length > 0) {
            reportTotalRecovery = Math.round(dataRows.reduce((s, r) => s + (Number(r.total) || 0), 0));
        }
        scopeMode = lastGeneratedStatementData.scope || 'tehsil';
    } else if (repVisible && lastGeneratedReportData.circle) {
        reportTotalRecovery = Math.round(Number(lastGeneratedReportData.grandPaid) || 0);
        scopeMode = 'circle';
        activeCircleKey = normalizeEngKey(lastGeneratedReportData.circle);
    }

    return {
        ...summary,
        reportTotalRecovery,
        scopeMode,
        activeCircleKey
    };
}

function computeAllCirclesAitPaidSummary() {
    const allCirclesSet = new Set();
    const masterCircleAgg = new Map();
    const seenMasterVillage = new Set();

    masterMouzas.forEach(m => {
        if (!m || !m.revenueCircle) return;
        const canonDisplayC = normalizeAitCircleCanonicalName(m.revenueCircle) || m.revenueCircle;
        if (isAitCircleExcluded(m.revenueCircle) || isAitCircleExcluded(canonDisplayC)) return;
        const mDist = m.district || 'Muzaffargarh';
        const mTeh = m.tehsil || 'Kot Adu';
        const normC = normalizeEngKey(canonDisplayC);
        allCirclesSet.add(normC);

        const cKey = `${normalizeEngKey(mDist)}___${normalizeEngKey(mTeh)}___${normC}`;
        if (!masterCircleAgg.has(cKey)) {
            masterCircleAgg.set(cKey, { normC, demand: 0, paid: 0 });
        }

        const normV = normalizeEngKey(m.village || '');
        const vk = `${cKey}___${normV}`;
        if (seenMasterVillage.has(vk)) return;
        seenMasterVillage.add(vk);

        const acc = masterCircleAgg.get(cKey);
        acc.demand += (Number(m.totalDemand) || 0);
        acc.paid += (Number(m.paidAmount) || 0);
    });

    const circleResolveCache = new Map();
    const resolveCanonCircle = (raw) => {
        const key = String(raw || '').trim();
        if (!key || isAitUnassignedText(key)) return '';
        if (circleResolveCache.has(key)) return circleResolveCache.get(key);
        const found = findMatchingMasterCircleForName(key) || '';
        circleResolveCache.set(key, found);
        return found;
    };

    const aitCircleDirect = new Map();
    const paidStatusMap = new Map();

    aitTaxpayers.forEach(p => {
        if (!p) return;
        const isPaid = getAitPersonStatus(p) === 'PAID';
        const hasValidLoc = !isAitRecordUnassigned(p);
        const canonC = hasValidLoc ? resolveCanonCircle(p.matchedCircle || p.circle || '') : '';
        const normCanonC = (canonC && !isAitCircleExcluded(canonC))
            ? normalizeEngKey(normalizeAitCircleCanonicalName(canonC) || canonC)
            : '';

        if (normCanonC) {
            if (!aitCircleDirect.has(normCanonC)) aitCircleDirect.set(normCanonC, { demand: 0, paid: 0 });
            const f = aitCircleDirect.get(normCanonC);
            const amt = Number(p.amount) || 0;
            f.demand += amt;
            if (isPaid) f.paid += amt;
        }

        const inAny = Boolean(normCanonC && allCirclesSet.has(normCanonC));
        paidStatusMap.set(p, { inAny, isPaid, canonCircle: canonC });
    });

    let allCirclesPaidSum = 0;
    const countedDirectCircles = new Set();
    masterCircleAgg.forEach(entry => {
        const direct = aitCircleDirect.get(entry.normC);
        if (direct && direct.demand > 0) {
            if (!countedDirectCircles.has(entry.normC)) {
                countedDirectCircles.add(entry.normC);
                allCirclesPaidSum += direct.paid;
            }
            return;
        }
        allCirclesPaidSum += entry.paid;
    });

    // Include any valid resolved circles present in aitTaxpayers not covered above
    aitCircleDirect.forEach((f, normC) => {
        if (!countedDirectCircles.has(normC) && allCirclesSet.has(normC)) {
            countedDirectCircles.add(normC);
            allCirclesPaidSum += f.paid;
        }
    });

    return {
        allCirclesPaidSum: Math.round(allCirclesPaidSum),
        paidStatusMap
    };
}

function computeGovSyncVerificationReport() {
    if (!isAitMode() || !aitGovSyncSnapshot || typeof aitGovSyncSnapshot !== 'object') {
        return null;
    }

    const cleanSnap = normalizeAitGovSyncSnapshot(aitGovSyncSnapshot);
    const fetchedRows = Array.isArray(cleanSnap?.paidChallans) ? cleanSnap.paidChallans : [];
    const fetchedCount = Number(cleanSnap?.totalParsed) || fetchedRows.length;
    const totalExpected = Number(cleanSnap?.totalExpected) || fetchedCount;
    const fetchedPaidSum = Math.round(
        Number(cleanSnap?.totalPaidAmount) ||
        fetchedRows.reduce((s, r) => s + (Number(r.amount) || 0), 0)
    );

    const { allCirclesPaidSum, paidStatusMap } = computeAllCirclesAitPaidSummary();

    const aitByPsid = new Map();
    const aitByCnic = new Map();
    const aitByNamePair = new Map();
    const orderedIdx = aitTaxpayers.map((_, i) => i).sort((a, b) => {
        const ua = isAitRecordUnassigned(aitTaxpayers[a]) ? 1 : 0;
        const ub = isAitRecordUnassigned(aitTaxpayers[b]) ? 1 : 0;
        return ua - ub;
    });
    orderedIdx.forEach(idx => {
        const p = aitTaxpayers[idx];
        if (!p) return;
        const pk = isRealPsidValue(p.psid) ? normalizePsidKey(p.psid) : '';
        if (pk && !aitByPsid.has(pk)) aitByPsid.set(pk, idx);
        const ck = normalizeCnicKey(p.cnic);
        if (ck) {
            if (!aitByCnic.has(ck)) aitByCnic.set(ck, []);
            aitByCnic.get(ck).push(idx);
        }
        const np = normalizePersonNamePairKey(p.name, p.fatherName);
        if (np) {
            if (!aitByNamePair.has(np)) aitByNamePair.set(np, []);
            aitByNamePair.get(np).push(idx);
        }
    });

    const matchedIndices = new Set();
    const diffList = [];

    fetchedRows.forEach(g => {
        const gPsid = isRealPsidValue(g.psid) ? normalizePsidKey(g.psid) : '';
        const gCnicKey = normalizeCnicKey(g.cnicKey || g.cnic);
        const gNamePair = normalizePersonNamePairKey(g.name, g.fatherName);
        const gAmt = Math.round(Number(g.amount) || 0);
        let matchedIdx = -1;

        if (gPsid && aitByPsid.has(gPsid) && !matchedIndices.has(aitByPsid.get(gPsid))) {
            matchedIdx = aitByPsid.get(gPsid);
        } else if (gCnicKey && aitByCnic.has(gCnicKey)) {
            const pool = aitByCnic.get(gCnicKey);
            matchedIdx = pool.find(idx => !matchedIndices.has(idx) && Math.round(Number(aitTaxpayers[idx]?.amount) || 0) === gAmt)
                ?? pool.find(idx => !matchedIndices.has(idx))
                ?? -1;
        } else if (gNamePair && aitByNamePair.has(gNamePair)) {
            const pool = aitByNamePair.get(gNamePair);
            matchedIdx = pool.find(idx => !matchedIndices.has(idx) && areCnicValuesCompatible(g.cnic, gCnicKey, aitTaxpayers[idx]?.cnic)) ?? -1;
        }

        if (matchedIdx < 0) {
            diffList.push({
                name: [g.name, g.fatherName].filter(Boolean).join(' / ') || '-',
                cnic: g.cnic || gCnicKey || '-',
                psid: gPsid || '-',
                amount: gAmt,
                location: [g.mouzaHint, g.circleHint].filter(Boolean).join(' / ') || 'غیر متعین',
                reason: 'ماسٹر لسٹ میں موجود نہیں (Not in Master List)'
            });
            return;
        }

        matchedIndices.add(matchedIdx);
        const p = aitTaxpayers[matchedIdx];
        const flags = paidStatusMap.get(p) || { inAny: false, canonCircle: '' };
        const pAmt = Math.round(Number(p.amount) || 0);
        const pLoc = [p.mouza || g.mouzaHint, flags.canonCircle || p.circle || g.circleHint].filter(Boolean).join(' / ') || 'غیر متعین';

        // Compare across ALL Tehsil circles combined — NEVER flag valid challans belonging to another valid circle!
        if (!flags.inAny || isAitRecordUnassigned(p)) {
            diffList.push({
                name: [p.name || g.name, p.fatherName || g.fatherName].filter(Boolean).join(' / ') || '-',
                cnic: p.cnic || g.cnic || gCnicKey || '-',
                psid: gPsid || normalizePsidKey(p.psid) || '-',
                amount: gAmt,
                location: pLoc,
                reason: 'موضع یا سرکل تفویض نہیں (Circle/Mouza Not Assigned)'
            });
            return;
        }

        if (getAitPersonStatus(p) !== 'PAID') {
            diffList.push({
                name: [p.name || g.name, p.fatherName || g.fatherName].filter(Boolean).join(' / ') || '-',
                cnic: p.cnic || g.cnic || gCnicKey || '-',
                psid: gPsid || normalizePsidKey(p.psid) || '-',
                amount: gAmt,
                location: pLoc,
                reason: 'سسٹم میں ابھی تک UNPAID ہے',
                canMarkPaid: true,
                taxpayerId: p.id,
                govChallan: g
            });
            return;
        }

        if (pAmt !== gAmt) {
            diffList.push({
                name: [p.name || g.name, p.fatherName || g.fatherName].filter(Boolean).join(' / ') || '-',
                cnic: p.cnic || g.cnic || gCnicKey || '-',
                psid: gPsid || normalizePsidKey(p.psid) || '-',
                amount: gAmt,
                location: pLoc,
                reason: `رقم کا فرق: پورٹل Rs. ${gAmt.toLocaleString()} بمقابلہ سسٹم Rs. ${pAmt.toLocaleString()}`
            });
        }
    });

    // Detect extra PAID records across ALL Tehsil circles ONLY if combined total exceeds Gov portal sum
    if (fetchedPaidSum !== allCirclesPaidSum) {
        aitTaxpayers.forEach((p, idx) => {
            if (!p || matchedIndices.has(idx)) return;
            if (getAitPersonStatus(p) !== 'PAID') return;
            const flags = paidStatusMap.get(p);
            if (!flags || !flags.inAny || isAitRecordUnassigned(p)) return;
            const pAmt = Math.round(Number(p.amount) || 0);
            if (pAmt <= 0) return;
            diffList.push({
                name: [p.name, p.fatherName].filter(Boolean).join(' / ') || '-',
                cnic: p.cnic || '-',
                psid: normalizePsidKey(p.psid) || '-',
                amount: pAmt,
                location: [p.mouza, flags.canonCircle || p.circle].filter(Boolean).join(' / ') || '-',
                reason: 'سسٹم میں اضافی PAID ریکارڈ (حالیہ گورنمنٹ فہرست میں نہیں یا ڈبل)'
            });
        });
    }

    return {
        fetchedCount,
        totalExpected,
        fetchedPaidCount: fetchedRows.length,
        fetchedPaidSum,
        allCirclesPaidSum,
        diffAmount: allCirclesPaidSum - fetchedPaidSum,
        diffList
    };
}

function toggleGovSyncDiffDetails(forceState = null) {
    const box = document.getElementById('wbGovDiffDetailsBox');
    if (!box) return;
    const shouldShow = (forceState === null) ? box.classList.contains('d-none') : Boolean(forceState);
    box.classList.toggle('d-none', !shouldShow);
    if (shouldShow) {
        try { box.scrollIntoView({ behavior: 'smooth', block: 'nearest' }); } catch (e) {}
    }
}

function renderWbGovVerificationBanner(options = {}) {
    const banner = document.getElementById('wbGovVerificationBanner');
    const summaryEl = document.getElementById('wbGovVerificationSummaryText');
    const diffBadge = document.getElementById('wbGovVerificationDiffBadge');
    const diffBtn = document.getElementById('btnShowGovSyncDiff');
    const diffHeader = document.getElementById('wbGovDiffDetailsHeader');
    const diffTbody = document.getElementById('wbGovDiffDetailsTableBody');
    const diffBox = document.getElementById('wbGovDiffDetailsBox');

    if (!banner || !summaryEl) return;

    const report = computeGovSyncVerificationReport();
    if (!report) {
        banner.classList.add('d-none');
        if (diffBox) diffBox.classList.add('d-none');
        wbGovDiffEntries = [];
        return;
    }

    banner.classList.remove('d-none');
    const isExactMatch = (report.fetchedPaidSum === report.allCirclesPaidSum) && report.diffList.length === 0;
    const isIncomplete = report.totalExpected > 0 && report.fetchedCount < report.totalExpected;
    const leadIcon = (isExactMatch && !isIncomplete) ? '✅' : '⚠️';

    summaryEl.innerText = `${leadIcon} سنک مکمل! گورنمنٹ پورٹل: ${report.fetchedCount.toLocaleString()}/${report.totalExpected.toLocaleString()} | کل PAID: ${report.fetchedPaidCount.toLocaleString()} (Rs. ${report.fetchedPaidSum.toLocaleString()}) | تمام سرکلز ٹوٹل: Rs. ${report.allCirclesPaidSum.toLocaleString()}`;

    banner.classList.toggle('border-success', isExactMatch && !isIncomplete);
    banner.classList.toggle('border-danger', !isExactMatch || isIncomplete);

    wbGovDiffEntries = report.diffList;

    if (diffBadge) {
        diffBadge.classList.remove('d-none');
        if (isExactMatch) {
            diffBadge.className = 'badge bg-success-subtle text-success border border-success';
            diffBadge.innerText = '✓ 100% برابر';
        } else {
            const absDiff = Math.abs(report.diffAmount);
            const signLabel = report.diffAmount > 0 ? `+Rs. ${absDiff.toLocaleString()} زیادہ` : (report.diffAmount < 0 ? `-Rs. ${absDiff.toLocaleString()} کم` : `${report.diffList.length} غیر میچ`);
            diffBadge.className = 'badge bg-danger-subtle text-danger border border-danger';
            diffBadge.innerText = `فرق: ${signLabel}`;
        }
    }

    if (diffBtn) {
        diffBtn.classList.toggle('d-none', isExactMatch);
    }

    const fixableCount = report.diffList.filter(d => d.canMarkPaid).length;
    if (diffHeader) {
        const fixAllBtnHtml = fixableCount > 0
            ? ` <button type="button" class="btn btn-success btn-sm fw-bold py-0 px-2 ms-2" onclick="window.applyGovPaidToUnpaidDiffs()">⚡ سسٹم میں Paid اپڈیٹ کریں (${fixableCount})</button>`
            : '';
        diffHeader.innerHTML = `کل فرق والے ریکارڈز: ${report.diffList.length.toLocaleString()} | فرق رقم: Rs. ${Math.abs(report.diffAmount).toLocaleString()}${fixAllBtnHtml}`;
    }

    if (diffTbody) {
        if (report.diffList.length === 0) {
            diffTbody.innerHTML = '<tr><td colspan="7" class="text-success fw-bold py-2">کوئی فرق نہیں — تمام ریکارڈز 100% میچ ہیں۔</td></tr>';
        } else {
            diffTbody.innerHTML = report.diffList.map((item, idx) => `
                <tr>
                    <td class="fw-bold">${idx + 1}</td>
                    <td class="fw-bold text-dark">${escHtml(item.name)}</td>
                    <td dir="ltr">${escHtml(item.cnic)}</td>
                    <td dir="ltr" class="font-monospace">${escHtml(item.psid)}</td>
                    <td class="fw-bold text-danger">Rs. ${Math.round(Number(item.amount) || 0).toLocaleString()}</td>
                    <td>${escHtml(item.location)}</td>
                    <td>
                        <span class="badge bg-warning-subtle text-dark border border-warning text-wrap">${escHtml(item.reason)}</span>
                        ${item.canMarkPaid ? `<button type="button" class="btn btn-success btn-sm fw-bold py-0 px-2 mt-1" onclick="window.applyGovPaidToUnpaidDiffs(${idx})">✅ Paid کریں</button>` : ''}
                    </td>
                </tr>
            `).join('');
        }
    }

    if (isExactMatch && diffBox) {
        diffBox.classList.add('d-none');
    } else if (options.autoOpenDiff && !isExactMatch && diffBox) {
        diffBox.classList.remove('d-none');
    }
}

window.applyGovPaidToUnpaidDiffs = async (singleIdx = null) => {
    const entries = Array.isArray(wbGovDiffEntries) ? wbGovDiffEntries : [];
    const targets = (singleIdx !== null && singleIdx !== undefined)
        ? (entries[singleIdx] && entries[singleIdx].canMarkPaid ? [entries[singleIdx]] : [])
        : entries.filter(e => e && e.canMarkPaid);
    if (targets.length === 0) return;

    const todayKey = getLocalYMD(new Date());
    let updated = 0;
    targets.forEach(entry => {
        const p = aitTaxpayers.find(x => x && x.id === entry.taxpayerId);
        if (!p || getAitPersonStatus(p) === 'PAID') return;
        const g = entry.govChallan || {};
        const gPsid = isRealPsidValue(g.psid) ? normalizePsidKey(g.psid) : '';
        const gDate = normalizeAitStoredPaymentDate(g.paymentDate) || todayKey;
        p.paymentStatus = 'PAID';
        p.paymentDate = gDate;
        if (gPsid) p.psid = gPsid;
        if ((Number(p.amount) || 0) <= 0 && Number(g.amount) > 0) {
            p.amount = Math.round(Number(g.amount));
        }
        updated++;
    });
    if (updated === 0) return;

    reconcileAitDailyLedgerFromTaxpayers();
    updateAitTaxpayersBadges();
    renderAitModalIfOpen();
    renderWbGovVerificationBanner();
    refreshActiveReportOrStatementIfVisible();
    if (document.getElementById('aitReportPersonsModal')?.classList.contains('show')) {
        refreshAitReportAndPersonsModalIfActive();
    }
    if (typeof renderAitReconciliationAndDuplicatePanels === 'function') {
        renderAitReconciliationAndDuplicatePanels();
    }

    await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
    await syncAitMouzaTotalsToMaster([], { skipReportRefresh: true });
    await syncUserBackupToCloud('ait');
};

function populateAitAssignMouzaDropdown(preferredMouzaHint = '') {
    const circleSel = document.getElementById('aitAssignCircleSelect');
    const mouzaSel = document.getElementById('aitAssignMouzaSelect');
    if (!circleSel || !mouzaSel) return;

    const selectedCircle = circleSel.value || '';
    const normC = normalizeEngKey(selectedCircle);

    const mouzasMap = new Map();
    masterMouzas.forEach(m => {
        if (!m || !m.village || normalizeEngKey(m.revenueCircle) !== normC) return;
        const nk = normalizeEngKey(m.village);
        if (!mouzasMap.has(nk)) {
            mouzasMap.set(nk, {
                village: m.village,
                urdu: getMouzaUrduName(m)
            });
        }
    });
    patwarMappings.forEach(map => {
        if (!map || normalizeEngKey(map.revenueCircle) !== normC) return;
        (map.mouzas || []).forEach(v => {
            if (!v) return;
            const nk = normalizeEngKey(v);
            if (!mouzasMap.has(nk)) {
                mouzasMap.set(nk, {
                    village: v,
                    urdu: toUrduName(v)
                });
            }
        });
    });

    const list = Array.from(mouzasMap.values()).sort((a, b) => a.village.localeCompare(b.village));
    if (list.length === 0) {
        mouzaSel.innerHTML = '<option value="">اس سرکل میں کوئی موضع موجود نہیں</option>';
        return;
    }

    mouzaSel.innerHTML = list.map(m =>
        `<option value="${escHtml(m.village)}">${escHtml(m.urdu)} (${escHtml(m.village)})</option>`
    ).join('');

    if (preferredMouzaHint) {
        let bestVal = '';
        let bestSc = Infinity;
        list.forEach(m => {
            const sc = Math.min(
                scoreUrduMouzaSimilarity(m.village, preferredMouzaHint),
                scoreUrduMouzaSimilarity(m.urdu, preferredMouzaHint)
            );
            if (sc < bestSc) {
                bestSc = sc;
                bestVal = m.village;
            }
        });
        if (bestVal && bestSc <= 1.5) {
            mouzaSel.value = bestVal;
        }
    }
}

window.openAitAssignMissingModal = (missingIdx) => {
    const item = currentMissingAitChallansList[missingIdx];
    if (!item) return;

    const circlesSet = new Set();
    masterMouzas.forEach(m => { if (m && m.revenueCircle) circlesSet.add(m.revenueCircle); });
    patwarMappings.forEach(map => { if (map && map.revenueCircle) circlesSet.add(map.revenueCircle); });
    const circles = Array.from(circlesSet).sort((a, b) => a.localeCompare(b));

    if (circles.length === 0) {
        return alert("پہلے ماسٹر ایکسل سے کم از کم ایک ریونیو سرکل اور موضع اپلوڈ کریں!");
    }

    const idxEl = document.getElementById('aitAssignMissingIndex');
    const cnicEl = document.getElementById('aitAssignCnicDisplay');
    const psidEl = document.getElementById('aitAssignPsidDisplay');
    const yearEl = document.getElementById('aitAssignYearDisplay');
    const nameEl = document.getElementById('aitAssignNameInput');
    const fatherEl = document.getElementById('aitAssignFatherInput');
    const amtEl = document.getElementById('aitAssignAmountInput');
    const circleSel = document.getElementById('aitAssignCircleSelect');

    if (idxEl) idxEl.value = String(missingIdx);
    if (cnicEl) cnicEl.innerText = item.cnic || item.cnicKey || '-';
    if (psidEl) psidEl.innerText = item.psid || '-';
    if (yearEl) yearEl.innerText = item.taxYear || '-';
    if (nameEl) nameEl.value = item.name || '';
    if (fatherEl) fatherEl.value = item.fatherName || '';
    if (amtEl) amtEl.value = String(Math.round(Number(item.amount) || 0));

    if (circleSel) {
        circleSel.innerHTML = circles.map(c =>
            `<option value="${escHtml(c)}">${escHtml(toUrduName(c))} (${escHtml(c)})</option>`
        ).join('');

        let chosenCircle = circles[0];
        if (item.circleHint) {
            let bestSc = Infinity;
            circles.forEach(c => {
                const sc = Math.min(
                    scoreUrduMouzaSimilarity(c, item.circleHint),
                    scoreUrduMouzaSimilarity(toUrduName(c), item.circleHint)
                );
                if (sc < bestSc) {
                    bestSc = sc;
                    chosenCircle = c;
                }
            });
            if (bestSc > 2.5) {
                const repSelVal = document.getElementById('reportCircleSelect')?.value;
                if (repSelVal && circles.includes(repSelVal)) chosenCircle = repSelVal;
            }
        } else {
            const repSelVal = document.getElementById('reportCircleSelect')?.value;
            if (repSelVal && circles.includes(repSelVal)) chosenCircle = repSelVal;
        }
        circleSel.value = chosenCircle;
    }

    populateAitAssignMouzaDropdown(item.mouzaHint || '');

    const modalEl = document.getElementById('aitAssignMissingModal');
    if (modalEl && window.bootstrap) {
        bootstrap.Modal.getOrCreateInstance(modalEl).show();
    }
};

async function handleSaveMissingAitAssign() {
    const missingIdx = parseInt(document.getElementById('aitAssignMissingIndex')?.value || '-1', 10);
    const item = currentMissingAitChallansList[missingIdx];
    if (!item) return;

    const selectedCircle = (document.getElementById('aitAssignCircleSelect')?.value || '').trim();
    const selectedMouza = (document.getElementById('aitAssignMouzaSelect')?.value || '').trim();
    const name = (document.getElementById('aitAssignNameInput')?.value || '').trim();
    const fatherName = (document.getElementById('aitAssignFatherInput')?.value || '').trim();
    const amount = Math.max(0, Number(document.getElementById('aitAssignAmountInput')?.value || '0') || 0);

    if (!selectedCircle || !selectedMouza) {
        return alert("براہ کرم ریونیو سرکل اور موضع دونوں منتخب کریں!");
    }

    const normCircle = normalizeEngKey(selectedCircle);
    const normMouza = normalizeEngKey(selectedMouza);
    const stripMouza = stripMouzaPrefix(selectedMouza);
    const matchedKeys = Array.from(new Set([normMouza, stripMouza].filter(Boolean)));
    const masterEntry = masterMouzas.find(m =>
        normalizeEngKey(m.revenueCircle) === normCircle && normalizeEngKey(m.village) === normMouza
    );

    const beforePaidSnapshot = captureCirclePaidMap('ait');
    const todayDateKey = getLocalYMD(new Date());
    const existingIdx = item.taxpayerId
        ? aitTaxpayers.findIndex(p => p && p.id === item.taxpayerId)
        : -1;
    const existingPerson = existingIdx >= 0 ? aitTaxpayers[existingIdx] : null;
    const effectiveDate = normalizeAitStoredPaymentDate(item.paymentDate)
        || normalizeAitStoredPaymentDate(existingPerson?.paymentDate)
        || todayDateKey;

    const cleanItemPsid = isRealPsidValue(item.psid) ? normalizePsidKey(item.psid) : '';
    const cleanItemCnic = cleanAitDigitIdText(item.cnic || item.cnicKey || '');
    const sourceGovKey = getAitGovRowDismissKey(item);
    if (sourceGovKey) {
        if (!aitGovSyncSnapshot || typeof aitGovSyncSnapshot !== 'object') {
            aitGovSyncSnapshot = { paidChallans: [], missingChallans: [] };
        }
        const curDismissed = Array.isArray(aitGovSyncSnapshot.dismissedMissingKeys)
            ? aitGovSyncSnapshot.dismissedMissingKeys
            : [];
        if (!curDismissed.includes(sourceGovKey)) {
            aitGovSyncSnapshot.dismissedMissingKeys = [...curDismissed, sourceGovKey];
        }
    }

    if (existingIdx >= 0) {
        const person = aitTaxpayers[existingIdx];
        const cleanPersonPsid = isRealPsidValue(person.psid) ? normalizePsidKey(person.psid) : '';
        aitTaxpayers[existingIdx] = {
            ...person,
            name: name || person.name || '',
            fatherName: fatherName || person.fatherName || '',
            cnic: cleanAitDigitIdText(person.cnic) || cleanItemCnic,
            amount: amount || Number(person.amount) || 0,
            circle: selectedCircle,
            mouza: selectedMouza,
            tehsil: masterEntry?.tehsil || person.tehsil || '',
            psid: cleanItemPsid || cleanPersonPsid || '',
            taxYear: item.taxYear || person.taxYear || '',
            paymentDate: effectiveDate,
            paymentStatus: 'PAID',
            ...(sourceGovKey ? { sourceGovKey } : {}),
            matchedCircle: selectedCircle,
            matchedMouzaKey: normMouza,
            matchedMouzaStrippedKey: stripMouza || normMouza,
            matchedMouzaKeys: matchedKeys,
            matchLocked: true
        };
    } else {
        aitTaxpayers.push({
            id: `aitp_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`,
            srNo: '',
            name: name || item.name || '',
            fatherName: fatherName || item.fatherName || '',
            cnic: cleanItemCnic,
            psid: cleanItemPsid,
            taxYear: item.taxYear || '',
            paymentDate: effectiveDate,
            type: '',
            amount,
            mouza: selectedMouza,
            circle: selectedCircle,
            tehsil: masterEntry?.tehsil || '',
            area: '',
            caste: '',
            remarks: 'گورنمنٹ لسٹ سے شامل کردہ',
            ...(sourceGovKey ? { sourceGovKey } : {}),
            paymentStatus: 'PAID',
            matchedCircle: selectedCircle,
            matchedMouzaKey: normMouza,
            matchedMouzaStrippedKey: stripMouza || normMouza,
            matchedMouzaKeys: matchedKeys,
            matchLocked: true
        });
    }

    const modalEl = document.getElementById('aitAssignMissingModal');
    if (modalEl && window.bootstrap) {
        bootstrap.Modal.getInstance(modalEl)?.hide();
    }

    await cleanDuplicateUnassignedAitRecords({ saveToCloud: false, showAlert: false });
    updateAitTaxpayersBadges();
    if (document.getElementById('aitMissingFromGovModal')?.classList.contains('show')) {
        renderAitMissingFromGovTable();
    }
    await saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true, keepCloudSavingStatus: true });
    await syncAitMouzaTotalsToMaster([], { skipReportRefresh: true, keepCloudSavingStatus: true });
    recordCirclePaidDeltasIntoLedger(beforePaidSnapshot, captureCirclePaidMap('ait'), effectiveDate, 'ait');
    await syncUserBackupToCloud('ait');
    setCloudStatus("Cloud Synced 🟢");

    renderAitModalIfOpen();
    if (document.getElementById('dailyLedgerModal')?.classList.contains('show')) {
        renderDailyLedgerTable();
    }
    refreshActiveReportOrStatementIfVisible();
    if (document.getElementById('aitReportPersonsModal')?.classList.contains('show')) {
        refreshAitReportAndPersonsModalIfActive();
    }
    renderAitReconciliationAndDuplicatePanels();
}

// ==========================================================================
// 12. PATWARI WISE -> PER MOUZA SEPARATE FORM 43 REPORTS
// ==========================================================================
function pwToStringArray(val) {
    if (Array.isArray(val)) {
        return val.map(v => String(v || '').trim()).filter(Boolean);
    }
    if (typeof val === 'string') {
        const trimmed = val.trim();
        if (!trimmed) return [];
        if (trimmed.includes(',') || trimmed.includes('،') || trimmed.includes('\n')) {
            return trimmed.split(/[,،\n]+/).map(s => s.trim()).filter(Boolean);
        }
        return [trimmed];
    }
    return [];
}

function pwStripCirclePrefix(str) {
    return normalizeUrduMatchKey(str)
        .replace(/^(پٹوار\s*سرکل|patwar\s*circle|circle)\s+/i, '')
        .replace(/\s+/g, ' ')
        .trim();
}

function pwStripLeadingMouzaPrefix(str) {
    return String(str || '')
        .replace(/[\u200B-\u200F\u202A-\u202E\uFEFF]/g, '')
        .replace(/^(موضع|mouza|mauza|moza)\s+/i, '')
        .replace(/\s+/g, ' ')
        .trim();
}

function pwNormalizePatwariKey(str) {
    const raw = String(str || '').replace(/[\u200B-\u200F\u202A-\u202E\uFEFF]/g, '').trim();
    if (!raw) return '';
    return normalizeUrduMatchKey(raw) || normalizeEngKey(raw);
}

function pwFoldEnglishVariant(str) {
    return pwStripLeadingMouzaPrefix(str)
        .replace(/\bclasra\b/gi, 'kalasra')
        .replace(/\bklasra\b/gi, 'kalasra')
        .replace(/\bthatha\b/gi, 'thatta')
        .replace(/\bdande\b/gi, 'danday')
        .replace(/\bbait\b/gi, 'bet')
        .replace(/\bmehes[ae]r\b/gi, 'mahsar')
        .replace(/\bmehs[ae]r\b/gi, 'mahsar')
        .replace(/\bmah[ae]?s[ae]r\b/gi, 'mahsar')
        .replace(/ph/gi, 'f')
        .replace(/q/gi, 'k')
        .replace(/c(?=[aourl]|\b)/gi, 'k');
}

function pwNormalizeEnglishPhonetic(str) {
    const s = pwFoldEnglishVariant(str)
        .toLowerCase()
        .replace(/[^a-z0-9\s]/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();
    if (!s || !/[a-z]/.test(s)) return '';
    return s
        .replace(/\bwal[ae]h?\b/g, 'wala')
        .replace(/ck/g, 'k')
        .replace(/c/g, 's')
        .replace(/ee/g, 'i')
        .replace(/oo/g, 'u')
        .replace(/aa/g, 'a')
        .replace(/ay/g, 'e')
        .replace(/ai/g, 'e')
        .replace(/ey/g, 'e')
        .replace(/([a-z])\1+/g, '$1')
        .replace(/\s+/g, '')
        .trim();
}

function pwConsonantSkeleton(str) {
    return normalizeUrduPhoneticKey(str, true)
        .replace(/[ڈد]/g, 'د')
        .replace(/[اآیوےہ\s\-_.,()،]+/g, '')
        .trim();
}

function pwScoreMouzaMatch(nameA, nameB, urduHintA = '', urduHintB = '') {
    const allA = [nameA, urduHintA].map(v => String(v || '').trim()).filter(Boolean);
    const allB = [nameB, urduHintB].map(v => String(v || '').trim()).filter(Boolean);
    if (allA.length === 0 || allB.length === 0) return Infinity;

    // 1. Exact English or prefix-stripped English match
    for (let i = 0; i < allA.length; i++) {
        const engA = normalizeEngKey(allA[i]);
        const stA = stripMouzaPrefix(allA[i]);
        for (let j = 0; j < allB.length; j++) {
            const engB = normalizeEngKey(allB[j]);
            const stB = stripMouzaPrefix(allB[j]);
            if (engA && engB && (engA === engB || (stA && stA === stB))) return 0;
        }
    }

    // Hard safety guard: keep distinct modifiers (e.g. Rakh Danday Wala vs Danday Wala, Kalan vs Khurd) and numbers separate
    const getMod = (arr) => {
        for (let i = 0; i < arr.length; i++) {
            const m = extractMouzaModifiers(normalizeUrduMatchKey(arr[i]));
            if (m) return m;
        }
        return '';
    };
    if (getMod(allA) !== getMod(allB)) return Infinity;

    const getNum = (arr) => {
        for (let i = 0; i < arr.length; i++) {
            const n = extractNumberSignature(arr[i]);
            if (n) return n;
        }
        return '';
    };
    if (getNum(allA) !== getNum(allB)) return Infinity;

    // 2. Exact Urdu normalized key match
    for (let i = 0; i < allA.length; i++) {
        const uA = normalizeUrduMatchKey(allA[i]);
        if (!uA) continue;
        for (let j = 0; j < allB.length; j++) {
            const uB = normalizeUrduMatchKey(allB[j]);
            if (uB && uA === uB) return 0.5;
        }
    }

    // 3. Phonetic English match (e.g., "Dogar Kalasra" vs "Dogar Clasra", "Thatta Gurmani" vs "Thatha Gurmani")
    for (let i = 0; i < allA.length; i++) {
        const pA = pwNormalizeEnglishPhonetic(allA[i]);
        if (!pA || pA.length < 3) continue;
        for (let j = 0; j < allB.length; j++) {
            const pB = pwNormalizeEnglishPhonetic(allB[j]);
            if (pB && pA === pB) return 1;
        }
    }

    // 4. Urdu & transliterated similarity (handles Urdu <-> English like "Dogar Kalasra" <-> "ڈوگر کلاسرہ")
    const urduCandsA = new Set(allA);
    allA.forEach(x => {
        if (/[a-z]/i.test(x)) {
            const u1 = toUrduName(x);
            const u2 = toUrduName(pwFoldEnglishVariant(x));
            if (u1) urduCandsA.add(u1);
            if (u2) urduCandsA.add(u2);
        }
    });
    const urduCandsB = new Set(allB);
    allB.forEach(x => {
        if (/[a-z]/i.test(x)) {
            const u1 = toUrduName(x);
            const u2 = toUrduName(pwFoldEnglishVariant(x));
            if (u1) urduCandsB.add(u1);
            if (u2) urduCandsB.add(u2);
        }
    });

    let best = Infinity;
    urduCandsA.forEach(ca => {
        urduCandsB.forEach(cb => {
            const sc = scoreUrduMouzaSimilarity(ca, cb);
            if (sc < best) best = sc;
        });
    });

    // 5. Small English phonetic edit distance
    if (!Number.isFinite(best)) {
        for (let i = 0; i < allA.length; i++) {
            const pA = pwNormalizeEnglishPhonetic(allA[i]);
            if (!pA || pA.length < 7) continue;
            for (let j = 0; j < allB.length; j++) {
                const pB = pwNormalizeEnglishPhonetic(allB[j]);
                if (!pB || pB.length < 7 || Math.abs(pA.length - pB.length) > 2) continue;
                const dist = urduLevenshteinDistance(pA, pB);
                const minLen = Math.min(pA.length, pB.length);
                if (dist === 1 || (dist === 2 && minLen >= 11)) {
                    best = Math.min(best, 3.5 + dist * 0.25);
                }
            }
        }
    }

    // 6. Cross-script consonant skeleton fallback (e.g. English transliteration vs Urdu spelling)
    if (!Number.isFinite(best)) {
        const sAs = Array.from(urduCandsA).map(pwConsonantSkeleton).filter(x => x.length >= 5);
        const sBs = Array.from(urduCandsB).map(pwConsonantSkeleton).filter(x => x.length >= 5);
        for (let i = 0; i < sAs.length; i++) {
            for (let j = 0; j < sBs.length; j++) {
                if (sAs[i] === sBs[j]) {
                    best = Math.min(best, 4.5);
                }
            }
        }
    }

    return best;
}

function pwIsSameRevenueCircle(circleA, circleB, urduHintA = '', urduHintB = '') {
    if ((!circleA && !urduHintA) || (!circleB && !urduHintB)) return false;
    const na = normalizeEngKey(circleA);
    const nb = normalizeEngKey(circleB);
    if (na && nb && na === nb) return true;
    const sc = pwScoreMouzaMatch(circleA, circleB, urduHintA, urduHintB);
    return Number.isFinite(sc) && sc <= 4.5;
}

function pwFindLinkedPatwarCircles(map) {
    const allCircles = Array.isArray(patwarCircles) ? patwarCircles : [];
    const primary = [];
    const centralFallback = [];
    const seenIds = new Set();

    const mapCircleId = String(map?.circleId || '').trim();
    const mapPcRaw = String(map?.patwarCircle || '').trim();
    const mapPcKey = pwStripCirclePrefix(mapPcRaw);
    const mapRcRaw = String(map?.revenueCircle || '').trim();
    const mapMouzas = pwToStringArray(map?.mouzas);

    const pushUnique = (arr, c) => {
        if (!c) return;
        const cid = c.id || `${normalizeEngKey(c.revenueCircle)}___${normalizeEngKey(c.circleName)}`;
        if (seenIds.has(cid)) return;
        seenIds.add(cid);
        arr.push(c);
    };

    allCircles.forEach(c => {
        if (!c) return;
        if (mapCircleId && c.id && c.id === mapCircleId) {
            pushUnique(primary, c);
            return;
        }
        const sameRc = !mapRcRaw || !c.revenueCircle || pwIsSameRevenueCircle(mapRcRaw, c.revenueCircle);
        if (!sameRc) return;

        const cNameRaw = String(c.circleName || '').trim();
        const cNameKey = pwStripCirclePrefix(cNameRaw);
        const cCentral = String(c.centralMouza || '').trim();

        if (mapPcRaw && cNameRaw) {
            if (
                normalizeEngKey(mapPcRaw) === normalizeEngKey(cNameRaw) ||
                (mapPcKey && cNameKey && mapPcKey === cNameKey) ||
                Number.isFinite(pwScoreMouzaMatch(mapPcKey || mapPcRaw, cNameKey || cNameRaw))
            ) {
                pushUnique(primary, c);
                return;
            }
        }
        if (cCentral && mapPcKey && Number.isFinite(pwScoreMouzaMatch(mapPcKey, cCentral))) {
            pushUnique(centralFallback, c);
            return;
        }
        if (cCentral && mapMouzas.some(mv => Number.isFinite(pwScoreMouzaMatch(mv, cCentral)))) {
            pushUnique(centralFallback, c);
        }
    });

    return primary.length > 0 ? primary : centralFallback;
}

function pwAddUniqueMouzaEntry(grp, rc, pc, village, mapId) {
    const vTrim = String(village || '').trim();
    if (!vTrim) return;
    const rcTrim = String(rc || '').trim();
    const pcTrim = String(pc || '').trim();

    const existing = grp.mouzaEntries.find(me => {
        const sameCircle = !rcTrim || !me.revenueCircle || pwIsSameRevenueCircle(me.revenueCircle, rcTrim);
        if (!sameCircle) return false;
        return Number.isFinite(pwScoreMouzaMatch(me.village, vTrim, toUrduName(me.village), toUrduName(vTrim)));
    });

    if (existing) {
        if (!existing.revenueCircle && rcTrim) existing.revenueCircle = rcTrim;
        if (!existing.patwarCircle && pcTrim) existing.patwarCircle = pcTrim;
        return;
    }

    grp.mouzaEntries.push({
        revenueCircle: rcTrim,
        patwarCircle: pcTrim,
        village: vTrim,
        mapId: mapId || ''
    });
}

function getGroupedPatwarisForReportPicker() {
    const grouped = [];
    const byKey = new Map();
    const allMasters = Array.isArray(masterMouzas) ? masterMouzas : [];

    (Array.isArray(patwarMappings) ? patwarMappings : []).forEach(map => {
        if (!map) return;
        const pName = String(map.patwariName || '').trim();
        const key = pwNormalizePatwariKey(pName) || String(map.id || '');
        if (!key) return;
        if (!byKey.has(key)) {
            const grp = {
                key,
                patwariName: pName || map.patwarCircle || 'نامعلوم پٹواری',
                maps: [],
                revenueCircles: [],
                revCircleKeys: new Set(),
                patwarCircles: [],
                patwarCircleKeys: new Set(),
                mouzaEntries: []
            };
            byKey.set(key, grp);
            grouped.push(grp);
        }
        const grp = byKey.get(key);
        grp.maps.push(map);

        const linkedCircles = pwFindLinkedPatwarCircles(map);
        const rc = String(map.revenueCircle || linkedCircles[0]?.revenueCircle || '').trim();
        const rcKey = pwNormalizePatwariKey(rc);
        if (rc && !grp.revCircleKeys.has(rcKey)) {
            grp.revCircleKeys.add(rcKey);
            grp.revenueCircles.push(rc);
        }

        const pc = String(map.patwarCircle || linkedCircles[0]?.circleName || '').trim();
        const pcKey = pwStripCirclePrefix(pc) || normalizeEngKey(pc);
        if (pc && !grp.patwarCircleKeys.has(pcKey)) {
            grp.patwarCircleKeys.add(pcKey);
            grp.patwarCircles.push(pc);
        }

        // 1. Collect all mouzas stored directly on the assignment
        pwToStringArray(map.mouzas).forEach(v => {
            pwAddUniqueMouzaEntry(grp, rc, pc, v, map.id);
        });

        // 2. Union ALL mouzas from linked Module 2 Patwar Circle(s) (prevents stale/incomplete assignment snapshots)
        linkedCircles.forEach(cObj => {
            const cRc = String(cObj.revenueCircle || rc || '').trim();
            const cPc = String(cObj.circleName || pc || '').trim();
            const cRcKey = pwNormalizePatwariKey(cRc);
            if (cRc && !grp.revCircleKeys.has(cRcKey)) {
                grp.revCircleKeys.add(cRcKey);
                grp.revenueCircles.push(cRc);
            }
            const cPcKey = pwStripCirclePrefix(cPc) || normalizeEngKey(cPc);
            if (cPc && !grp.patwarCircleKeys.has(cPcKey)) {
                grp.patwarCircleKeys.add(cPcKey);
                grp.patwarCircles.push(cPc);
            }
            if (cObj.centralMouza) {
                pwAddUniqueMouzaEntry(grp, cRc, cPc, cObj.centralMouza, map.id);
            }
            pwToStringArray(cObj.mouzas).forEach(v => {
                pwAddUniqueMouzaEntry(grp, cRc, cPc, v, map.id);
            });
        });

        // 3. Also include any fetched/uploaded Abiana/AIT masterMouzas row tagged with this Patwar Circle or Patwari
        if (allMasters.length > 0 && (pc || pName)) {
            allMasters.forEach(m => {
                if (!m || !m.village) return;
                const mRc = String(m.revenueCircle || rc || '').trim();
                const mPc = String(m.patwarCircle || '').trim();
                const mPat = String(m.patwariName || '').trim();
                const matchesPatwari = mPat && pwNormalizePatwariKey(mPat) === key;
                const matchesCircle = mPc && pc &&
                    (!rc || !mRc || pwIsSameRevenueCircle(rc, mRc, '', m.revenueCircleUrdu)) &&
                    (pwStripCirclePrefix(mPc) === pwStripCirclePrefix(pc) ||
                     Number.isFinite(pwScoreMouzaMatch(pwStripCirclePrefix(mPc), pwStripCirclePrefix(pc))));
                if (matchesPatwari || matchesCircle) {
                    pwAddUniqueMouzaEntry(grp, mRc || rc, mPc || pc, m.village, map.id);
                }
            });
        }
    });

    grouped.sort((a, b) => a.patwariName.localeCompare(b.patwariName, 'ur'));
    return grouped;
}

function updatePatwariSelectionBadges() {
    const validKeys = new Set(getGroupedPatwarisForReportPicker().map(g => g.key));
    Array.from(selectedPatwariReportKeys).forEach(k => {
        if (!validKeys.has(k)) selectedPatwariReportKeys.delete(k);
    });
    const cnt = selectedPatwariReportKeys.size;
    const mainBadge = document.getElementById('pwSelectedCountBadge');
    if (mainBadge) mainBadge.innerText = cnt.toLocaleString();
    const modalBadge = document.getElementById('pwModalSelectedBadge');
    if (modalBadge) modalBadge.innerText = `${cnt.toLocaleString()} منتخب`;
}

function getFilteredPatwarisForModal() {
    const all = getGroupedPatwarisForReportPicker();
    const term = String(document.getElementById('pwReportSearchInput')?.value || '').toLowerCase().trim();
    if (!term) return all;
    return all.filter(g => {
        if (g.patwariName.toLowerCase().includes(term)) return true;
        if (g.revenueCircles.some(rc => rc.toLowerCase().includes(term) || toUrduName(rc).toLowerCase().includes(term))) return true;
        if (g.patwarCircles.some(pc => pc.toLowerCase().includes(term))) return true;
        if (g.mouzaEntries.some(me => me.village.toLowerCase().includes(term) || toUrduName(me.village).toLowerCase().includes(term))) return true;
        return false;
    });
}

function renderPatwariSelectModalList() {
    const tbody = document.getElementById('pwSelectModalTableBody');
    if (!tbody) return;
    updatePatwariSelectionBadges();

    const list = getFilteredPatwarisForModal();
    if (list.length === 0) {
        tbody.innerHTML = '<tr><td colspan="7" class="text-center py-4 text-muted">کوئی پٹواری نہیں ملا۔ پہلے ماڈیول "2. پٹوار سرکلز و پٹواری تقرری" میں پٹواری تعینات کریں یا تلاش تبدیل کریں۔</td></tr>';
        return;
    }

    tbody.innerHTML = list.map((g, idx) => {
        const checked = selectedPatwariReportKeys.has(g.key);
        const revUrdu = g.revenueCircles.map(rc => toUrduName(rc)).join('، ') || '-';
        const patwarCirclesTxt = g.patwarCircles.join('، ') || '-';
        const mouzaPreview = g.mouzaEntries.length > 0
            ? g.mouzaEntries.slice(0, 6).map(me => toUrduName(me.village)).join('، ') + (g.mouzaEntries.length > 6 ? ` ... (+${g.mouzaEntries.length - 6})` : '')
            : '<span class="text-danger">کوئی فعال موضع نہیں</span>';
        const safeKey = escHtml(g.key);
        return `
            <tr class="pw-row-clickable ${checked ? 'pw-row-selected' : ''}" data-pw-row-key="${safeKey}">
                <td>
                    <input type="checkbox" class="form-check-input pw-select-checkbox border-primary" data-pw-key="${safeKey}" ${checked ? 'checked' : ''} style="cursor:pointer;">
                </td>
                <td class="fw-bold">${idx + 1}</td>
                <td class="fw-bold text-dark">${escHtml(g.patwariName)}</td>
                <td><span class="fw-semibold text-primary">${escHtml(revUrdu)}</span></td>
                <td class="fw-semibold">${escHtml(patwarCirclesTxt)}</td>
                <td><span class="badge ${g.mouzaEntries.length > 0 ? 'bg-success' : 'bg-secondary'}">${g.mouzaEntries.length}</span></td>
                <td class="text-start text-muted">${g.mouzaEntries.length > 0 ? escHtml(mouzaPreview) : mouzaPreview}</td>
            </tr>
        `;
    }).join('');
}

function openPatwariSelectReportModal() {
    const searchInp = document.getElementById('pwReportSearchInput');
    if (searchInp) searchInp.value = '';
    renderPatwariSelectModalList();
    const modalEl = document.getElementById('patwariSelectReportModal');
    if (modalEl && window.bootstrap) {
        bootstrap.Modal.getOrCreateInstance(modalEl).show();
    }
}

function setupPatwariWiseReportListeners() {
    document.getElementById('btnOpenPatwariSelectModal')?.addEventListener('click', openPatwariSelectReportModal);
    document.getElementById('btnPwChangePatwaris')?.addEventListener('click', openPatwariSelectReportModal);
    document.getElementById('pwReportSearchInput')?.addEventListener('input', renderPatwariSelectModalList);

    document.getElementById('btnPwSelectAll')?.addEventListener('click', () => {
        getFilteredPatwarisForModal().forEach(g => selectedPatwariReportKeys.add(g.key));
        renderPatwariSelectModalList();
    });

    document.getElementById('btnPwClearAll')?.addEventListener('click', () => {
        const term = String(document.getElementById('pwReportSearchInput')?.value || '').trim();
        if (term) {
            getFilteredPatwarisForModal().forEach(g => selectedPatwariReportKeys.delete(g.key));
        } else {
            selectedPatwariReportKeys.clear();
        }
        renderPatwariSelectModalList();
    });

    document.getElementById('pwSelectModalTableBody')?.addEventListener('click', (e) => {
        const cb = e.target.closest('.pw-select-checkbox');
        if (cb) {
            const key = cb.getAttribute('data-pw-key') || '';
            if (key) {
                if (cb.checked) selectedPatwariReportKeys.add(key);
                else selectedPatwariReportKeys.delete(key);
                cb.closest('tr')?.classList.toggle('pw-row-selected', cb.checked);
                updatePatwariSelectionBadges();
            }
            return;
        }
        const tr = e.target.closest('tr[data-pw-row-key]');
        if (!tr) return;
        const key = tr.getAttribute('data-pw-row-key') || '';
        const box = tr.querySelector('.pw-select-checkbox');
        if (!key || !box) return;
        box.checked = !box.checked;
        if (box.checked) selectedPatwariReportKeys.add(key);
        else selectedPatwariReportKeys.delete(key);
        tr.classList.toggle('pw-row-selected', box.checked);
        updatePatwariSelectionBadges();
    });

    document.getElementById('btnPwGenerateSelectedReports')?.addEventListener('click', () => {
        if (selectedPatwariReportKeys.size === 0) {
            alert("براہ کرم کم از کم ایک پٹواری منتخب کریں!");
            return;
        }
        const modalEl = document.getElementById('patwariSelectReportModal');
        if (modalEl && window.bootstrap) {
            bootstrap.Modal.getInstance(modalEl)?.hide();
        }
        handleGeneratePatwariWiseReports();
    });

    document.getElementById('btnPrintAllPatwariReports')?.addEventListener('click', printAllPatwariWiseReports);
    document.getElementById('btnOpenFullPagePatwariReports')?.addEventListener('click', handleOpenFullPagePatwariReports);
}

function formatUrduDateDisplay(isoDate) {
    const clean = normalizeAitGovDateToIso(isoDate);
    if (!clean) return '-';
    return formatDottedDate(clean, false);
}

function pwFindBestMatchingMasters(candidates, village, vUrdu) {
    if (!Array.isArray(candidates) || candidates.length === 0) return { bestRows: [], bestScore: Infinity };
    let bestScore = Infinity;
    const scored = [];
    for (let i = 0; i < candidates.length; i++) {
        const x = candidates[i];
        const sc = pwScoreMouzaMatch(village, x.village, vUrdu, getMouzaUrduName(x));
        if (Number.isFinite(sc)) {
            scored.push({ x, sc });
            if (sc < bestScore) bestScore = sc;
        }
    }
    if (!Number.isFinite(bestScore)) return { bestRows: [], bestScore: Infinity };
    // Keep all rows matching the winning canonical village (e.g. split rows or spelling variants of the same village)
    const winner = scored.find(s => s.sc === bestScore)?.x;
    const winnerUrdu = winner ? getMouzaUrduName(winner) : vUrdu;
    const bestRows = scored
        .filter(s =>
            s.sc <= bestScore + 0.01 ||
            (winner && Number.isFinite(pwScoreMouzaMatch(winner.village, s.x.village, winnerUrdu, getMouzaUrduName(s.x))))
        )
        .map(s => s.x);
    return { bestRows, bestScore };
}

function buildPatwariMouzaReportModel(patwariGrp, mouzaEntry, year, season, fromDate, toDate, todayDate, showRemission) {
    const aitActive = isAitMode();
    const seasonUrdu = (season === 'Kharif') ? 'خریف' : 'ربیع';
    const circle = mouzaEntry.revenueCircle || '';
    const normC = normalizeEngKey(circle);
    const urduCircleHint = toUrduName(circle);
    const normSeason = normalizeEngKey(season);
    const village = mouzaEntry.village || '';
    const vUrdu = toUrduName(village);
    const normV = normalizeEngKey(village);

    const allMasters = Array.isArray(masterMouzas) ? masterMouzas : [];
    const circleMasters = circle
        ? allMasters.filter(x => x && pwIsSameRevenueCircle(x.revenueCircle, circle, x.revenueCircleUrdu, urduCircleHint))
        : allMasters;

    let mObj = null;
    let matchedMasters = [];

    if (aitActive) {
        const yearMatches = circleMasters.filter(x => String(x.year || '2026').trim() === year);
        const yearSeasonMatches = yearMatches.filter(x => normalizeEngKey(normalizeSeasonValue(x.season, 'Kharif')) === normSeason);

        let hit = pwFindBestMatchingMasters(yearSeasonMatches, village, vUrdu);
        if (hit.bestRows.length === 0) hit = pwFindBestMatchingMasters(yearMatches, village, vUrdu);
        if (hit.bestRows.length === 0) hit = pwFindBestMatchingMasters(circleMasters, village, vUrdu);
        if (hit.bestRows.length === 0 && circleMasters !== allMasters) {
            const strictCross = pwFindBestMatchingMasters(allMasters, village, vUrdu);
            if (strictCross.bestScore <= 1) hit = strictCross;
        }
        matchedMasters = hit.bestRows;
        mObj = matchedMasters[0] || null;
    } else {
        const yearSeasonInCircle = circleMasters.filter(x =>
            String(x.year || '2026').trim() === year &&
            normalizeEngKey(normalizeSeasonValue(x.season, 'Kharif')) === normSeason
        );
        let hit = pwFindBestMatchingMasters(yearSeasonInCircle, village, vUrdu);
        // Safe cross-circle fallback only when the village is not found in the assigned circle
        if (hit.bestRows.length === 0 && circleMasters !== allMasters) {
            const yearSeasonAll = allMasters.filter(x =>
                x &&
                String(x.year || '2026').trim() === year &&
                normalizeEngKey(normalizeSeasonValue(x.season, 'Kharif')) === normSeason
            );
            const crossHit = pwFindBestMatchingMasters(yearSeasonAll, village, vUrdu);
            if (crossHit.bestRows.length > 0 && crossHit.bestScore <= 1) {
                const uniqueCircles = new Set(crossHit.bestRows.map(r => pwNormalizePatwariKey(r.revenueCircle)));
                if (uniqueCircles.size === 1) {
                    hit = crossHit;
                }
            }
        }
        matchedMasters = hit.bestRows;
        mObj = matchedMasters[0] || null;
    }

    const sampleMouza = mObj || circleMasters[0] || allMasters[0] || {};
    const urduCircle = toUrduName(circle, sampleMouza.revenueCircleUrdu);
    const urduMouza = mObj ? getMouzaUrduName(mObj) : toUrduName(village);
    const urduTehsil = toUrduName(sampleMouza.tehsil || 'Kot Adu', sampleMouza.tehsilUrdu);
    const urduDistrict = toUrduName(sampleMouza.district || 'Muzaffargarh', sampleMouza.districtUrdu);
    const urduWasilBaki = toUrduName(sampleMouza.wasilBaki || 'wbnkotaddu');
    const deptTitle = aitActive
        ? 'حکومت پنجاب - اے آئی ٹی ریکوری (AIT Recovery)'
        : 'حکومت پنجاب - محکمہ انہار و آبپاشی';
    const headingTitle = aitActive
        ? `AIT Recovery پٹواری وائز موضع رپورٹ برائے سال ${year}`
        : `ای-آبیانہ پٹواری وائز موضع رپورٹ برائے سال ${year} فصل ${seasonUrdu}`;
    const formNoLabel = aitActive
        ? 'فارم نمبر 43 (AIT Recovery)'
        : 'فارم نمبر 43 (محکمہ انہار - e-Abiana)';
    const dateStr = new Date().toLocaleDateString('ur-PK');

    let demand = 0;
    let paid = 0;
    let persons = [];
    let periodBreakdown = null;

    if (aitActive) {
        const seenPid = new Set();
        const todayYMD = normalizeAitGovDateToIso(todayDate) || getLocalYMD(new Date());
        const fromYMD = normalizeAitGovDateToIso(fromDate) || '';
        const toYMD = normalizeAitGovDateToIso(toDate) || '';
        let rangePaid = 0;
        let todayPaid = 0;
        let prevPaid = 0;

        const targetNames = new Set([village]);
        if (mObj?.village) targetNames.add(mObj.village);
        matchedMasters.forEach(mm => {
            if (mm?.village) targetNames.add(mm.village);
        });
        const targetUrdu = (mObj ? getMouzaUrduName(mObj) : '') || vUrdu;

        for (let i = 0; i < aitTaxpayers.length; i++) {
            const p = aitTaxpayers[i];
            if (!p || seenPid.has(p.id)) continue;
            if (p.matchedCircle && circle && !pwIsSameRevenueCircle(p.matchedCircle, circle, '', urduCircleHint)) continue;
            const keys = Array.isArray(p.matchedMouzaKeys) && p.matchedMouzaKeys.length > 0
                ? p.matchedMouzaKeys
                : [p.matchedMouzaKey, p.matchedMouzaStrippedKey].filter(Boolean);
            const candNames = [...keys, p.mouza].filter(Boolean);
            let matchesMouza = false;
            for (let cIdx = 0; cIdx < candNames.length && !matchesMouza; cIdx++) {
                const cn = candNames[cIdx];
                for (const tn of targetNames) {
                    if (Number.isFinite(pwScoreMouzaMatch(cn, tn, '', targetUrdu))) {
                        matchesMouza = true;
                        break;
                    }
                }
            }
            if (!matchesMouza) continue;
            seenPid.add(p.id);
            persons.push(p);
            const amt = Number(p.amount) || 0;
            demand += amt;
            if (getAitPersonStatus(p) === 'PAID') {
                paid += amt;
                const storedDt = normalizeAitStoredPaymentDate(p.paymentDate);
                const isoDt = normalizeAitGovDateToIso(storedDt);
                if (isoDt === todayYMD) {
                    todayPaid += amt;
                } else if (fromYMD && isoDt && isoDt >= fromYMD && (!toYMD || isoDt <= toYMD) && isoDt < todayYMD) {
                    rangePaid += amt;
                } else {
                    prevPaid += amt;
                }
            }
        }

        if (demand <= 0 && matchedMasters.length > 0) {
            matchedMasters.forEach(mm => {
                demand += Number(mm.totalDemand) || 0;
                paid += Number(mm.paidAmount) || 0;
            });
            prevPaid = paid;
        }
        periodBreakdown = { prevPaid: Math.round(prevPaid), rangePaid: Math.round(rangePaid), todayPaid: Math.round(todayPaid) };
    } else if (matchedMasters.length > 0) {
        matchedMasters.forEach(mm => {
            demand += Number(mm.totalDemand) || 0;
            paid += Number(mm.paidAmount) || 0;
        });
    }

    const remKey = `${normC}___${year}___${normSeason}___patwari_mouza___${patwariGrp.key}___${normV}`;
    const remission = showRemission ? Math.max(0, Number(reportRemissions[remKey]) || 0) : 0;
    const unpaid = Math.max(0, demand - paid - remission);
    const pct = demand > 0 ? Math.round((paid / demand) * 100) : 0;

    return {
        aitActive,
        patwariKey: patwariGrp.key,
        patwariName: patwariGrp.patwariName,
        patwarCircle: mouzaEntry.patwarCircle || '-',
        revenueCircle: circle,
        urduCircle,
        village,
        urduMouza,
        tehsil: urduTehsil,
        district: urduDistrict,
        wasilBaki: urduWasilBaki,
        year,
        season,
        seasonUrdu,
        fromDate,
        toDate,
        todayDate,
        fromDisplay: formatUrduDateDisplay(fromDate),
        toDisplay: formatUrduDateDisplay(toDate),
        todayDisplay: formatUrduDateDisplay(todayDate),
        dateStr,
        deptTitle,
        headingTitle,
        formNoLabel,
        showRemission,
        remKey,
        demand,
        paid,
        remission,
        unpaid,
        pct,
        personsCount: persons.length,
        persons,
        periodBreakdown
    };
}

function buildPatwariCombinedReportModel(patwariGrp, year, season, fromDate, toDate, todayDate, showRemission) {
    const aitActive = isAitMode();
    const seasonUrdu = (season === 'Kharif') ? 'خریف' : 'ربیع';
    const mouzaEntries = Array.isArray(patwariGrp?.mouzaEntries) ? patwariGrp.mouzaEntries : [];

    const rows = mouzaEntries.map(me =>
        buildPatwariMouzaReportModel(patwariGrp, me, year, season, fromDate, toDate, todayDate, showRemission)
    );

    const firstRow = rows[0] || null;
    const allMasters = Array.isArray(masterMouzas) ? masterMouzas : [];
    const fallbackCircle = patwariGrp.revenueCircles?.[0] || '';
    const fallbackSample = allMasters.find(x => x && fallbackCircle && pwIsSameRevenueCircle(x.revenueCircle, fallbackCircle, x.revenueCircleUrdu, toUrduName(fallbackCircle)))
        || allMasters[0]
        || {};

    const uniqueUrduCircles = [];
    const seenCircleKeys = new Set();
    const addCircleLabel = (rawCircle, customUrdu = '') => {
        const label = toUrduName(rawCircle, customUrdu);
        if (!label) return;
        const ck = pwNormalizePatwariKey(label);
        if (ck && !seenCircleKeys.has(ck)) {
            seenCircleKeys.add(ck);
            uniqueUrduCircles.push(label);
        }
    };
    rows.forEach(r => addCircleLabel(r.revenueCircle, r.urduCircle));
    if (uniqueUrduCircles.length === 0) {
        (patwariGrp.revenueCircles || []).forEach(rc => addCircleLabel(rc));
    }
    const urduCirclesLabel = uniqueUrduCircles.join('، ') || '-';

    const uniqueTehsils = [];
    const seenTehsils = new Set();
    const uniqueDistricts = [];
    const seenDistricts = new Set();
    const uniqueWasilBakis = [];
    const seenWasilBakis = new Set();
    const pushUniq = (arr, set, val) => {
        const v = String(val || '').trim();
        if (!v) return;
        const k = pwNormalizePatwariKey(v);
        if (!set.has(k)) {
            set.add(k);
            arr.push(v);
        }
    };
    rows.forEach(r => {
        pushUniq(uniqueTehsils, seenTehsils, r.tehsil);
        pushUniq(uniqueDistricts, seenDistricts, r.district);
        pushUniq(uniqueWasilBakis, seenWasilBakis, r.wasilBaki);
    });

    const tehsil = uniqueTehsils.join('، ') || toUrduName(fallbackSample.tehsil || 'Kot Adu', fallbackSample.tehsilUrdu);
    const district = uniqueDistricts.join('، ') || toUrduName(fallbackSample.district || 'Muzaffargarh', fallbackSample.districtUrdu);
    const wasilBaki = uniqueWasilBakis.join('، ') || toUrduName(fallbackSample.wasilBaki || 'wbnkotaddu');

    const deptTitle = firstRow?.deptTitle || (aitActive
        ? 'حکومت پنجاب - اے آئی ٹی ریکوری (AIT Recovery)'
        : 'حکومت پنجاب - محکمہ انہار و آبپاشی');
    const headingTitle = firstRow?.headingTitle || (aitActive
        ? `AIT Recovery پٹواری وائز موضع رپورٹ برائے سال ${year}`
        : `ای-آبیانہ پٹواری وائز موضع رپورٹ برائے سال ${year} فصل ${seasonUrdu}`);
    const formNoLabel = firstRow?.formNoLabel || (aitActive
        ? 'فارم نمبر 43 (AIT Recovery)'
        : 'فارم نمبر 43 (محکمہ انہار - e-Abiana)');
    const dateStr = firstRow?.dateStr || new Date().toLocaleDateString('ur-PK');

    let demand = 0;
    let paid = 0;
    let remission = 0;
    let unpaid = 0;
    const uniquePersons = [];
    const seenPersonIds = new Set();
    let prevPaid = 0;
    let rangePaid = 0;
    let todayPaid = 0;

    rows.forEach(r => {
        demand += Number(r.demand) || 0;
        paid += Number(r.paid) || 0;
        remission += Number(r.remission) || 0;
        unpaid += Math.max(0, (Number(r.demand) || 0) - (Number(r.paid) || 0) - (Number(r.remission) || 0));
        if (aitActive && Array.isArray(r.persons)) {
            r.persons.forEach(p => {
                if (!p || seenPersonIds.has(p.id)) return;
                seenPersonIds.add(p.id);
                uniquePersons.push(p);
            });
        }
        if (aitActive && r.periodBreakdown) {
            prevPaid += Number(r.periodBreakdown.prevPaid) || 0;
            rangePaid += Number(r.periodBreakdown.rangePaid) || 0;
            todayPaid += Number(r.periodBreakdown.todayPaid) || 0;
        }
    });

    const pct = demand > 0 ? Math.round((paid / demand) * 100) : 0;
    const periodBreakdown = aitActive
        ? { prevPaid: Math.round(prevPaid), rangePaid: Math.round(rangePaid), todayPaid: Math.round(todayPaid) }
        : null;

    return {
        aitActive,
        patwariKey: patwariGrp.key,
        patwariName: patwariGrp.patwariName,
        mouzaCount: rows.length,
        urduCircle: urduCirclesLabel,
        tehsil,
        district,
        wasilBaki,
        year,
        season,
        seasonUrdu,
        fromDate,
        toDate,
        todayDate,
        fromDisplay: formatUrduDateDisplay(fromDate),
        toDisplay: formatUrduDateDisplay(toDate),
        todayDisplay: formatUrduDateDisplay(todayDate),
        dateStr,
        deptTitle,
        headingTitle,
        formNoLabel,
        showRemission,
        rows,
        demand,
        paid,
        remission,
        unpaid,
        pct,
        personsCount: uniquePersons.length,
        totalUniquePersons: uniquePersons,
        periodBreakdown
    };
}

function handleGeneratePatwariWiseReports(options = {}) {
    initializeReportDateDefaults();
    const allGrouped = getGroupedPatwarisForReportPicker();
    const selectedGroups = allGrouped.filter(g => selectedPatwariReportKeys.has(g.key));

    if (selectedGroups.length === 0) {
        if (!options || !options.silent) {
            openPatwariSelectReportModal();
        }
        return;
    }

    const year = (document.getElementById('reportYearSelect')?.value || '2026').trim();
    const season = normalizeSeasonValue(document.getElementById('reportSeasonSelect')?.value || 'Kharif', 'Kharif');
    const fromDate = (document.getElementById('repFromDate')?.value || '').trim();
    const toDate = (document.getElementById('repToDate')?.value || '').trim();
    const todayDate = getActiveTodayDateKey();
    const aitActive = isAitMode();
    const showRemission = !aitActive && (document.getElementById('reportRemissionToggle')?.checked || false);

    if (aitActive) {
        const unlocked = aitTaxpayers.filter(p => p && p.mouza && !p.matchLocked);
        if (unlocked.length > 0 && (masterMouzas.length > 0 || patwarMappings.length > 0)) {
            resolveAitTaxpayerLinks(unlocked);
            saveAitTaxpayersToStorageAndCloud({ skipReportRefresh: true });
        }
    }

    const models = selectedGroups.map(pGrp =>
        buildPatwariCombinedReportModel(pGrp, year, season, fromDate, toDate, todayDate, showRemission)
    );

    lastGeneratedPatwariReports = models;
    patwariWiseAitMouzaDetails = models.map(pm => ({
        patwariName: pm.patwariName,
        revenueCircle: pm.rows[0]?.revenueCircle || '',
        revenueCircleUrdu: pm.urduCircle,
        patwarCirclesLabel: Array.from(new Set(pm.rows.map(r => r.patwarCircle).filter(Boolean))).join('، ') || '-',
        mouzas: pm.rows.map(r => ({
            mouzaKey: normalizeEngKey(r.village),
            mouzaEng: r.village,
            mouzaUrdu: r.urduMouza,
            patwarCircle: r.patwarCircle,
            persons: r.persons
        })),
        totalUniquePersons: pm.totalUniquePersons
    }));

    document.getElementById('reportContainer')?.classList.add('d-none');
    document.getElementById('statementContainer')?.classList.add('d-none');
    document.getElementById('patwariWiseReportContainer')?.classList.remove('d-none');

    renderPatwariWiseReports(models, selectedGroups.length);
}

function renderPatwariWiseReports(models, selectedPatwariCount) {
    const listEl = document.getElementById('patwariWiseReportsList');
    const summaryEl = document.getElementById('pwReportsSummaryText');
    if (!listEl) return;

    const totalPages = models.length;
    const totalMouzas = models.reduce((sum, pm) => sum + (pm.mouzaCount || 0), 0);
    if (summaryEl) {
        summaryEl.innerText = `منتخب پٹواری: ${selectedPatwariCount.toLocaleString()} (کل صفحات: ${totalPages.toLocaleString()}) | کل موضع جات: ${totalMouzas.toLocaleString()}`;
    }

    if (totalPages === 0) {
        listEl.innerHTML = '<div class="official-report-card p-4 text-center text-muted shadow-sm">منتخب کردہ پٹواریوں کے لیے کوئی ڈیٹا دستیاب نہیں ہے۔ براہ کرم ماڈیول 2 میں موضع جات چیک کریں۔</div>';
        return;
    }

    listEl.innerHTML = models.map((pm, pIdx) => {
        const showRem = pm.showRemission;
        const aitCol = pm.aitActive
            ? `<th class="no-print" style="width:82px;">کل افراد</th>`
            : '';
        const periodHtml = pm.periodBreakdown
            ? `<div class="pw-date-period-bar d-flex flex-wrap justify-content-center gap-3 px-2 py-1 mb-3 small fw-semibold">
                    <span><strong>سابقہ وصولی (Previous):</strong> ${pm.periodBreakdown.prevPaid.toLocaleString()}</span>
                    <span><strong>تاریخ ${escHtml(pm.fromDisplay)} تا ${escHtml(pm.toDisplay)}:</strong> ${pm.periodBreakdown.rangePaid.toLocaleString()}</span>
                    <span><strong>آج (${escHtml(pm.todayDisplay)}):</strong> <span class="text-success fw-bold">${pm.periodBreakdown.todayPaid.toLocaleString()}</span></span>
               </div>`
            : '';
        const seasonMeta = pm.aitActive
            ? `<span><strong>سال:</strong> ${escHtml(pm.year)}</span>`
            : `<span><strong>سال / فصل:</strong> ${escHtml(pm.year)} (${escHtml(pm.seasonUrdu)})</span>`;

        const totalCols = 4 + (pm.aitActive ? 1 : 0) + 4 + (showRem ? 1 : 0);
        const rowsHtml = pm.rows.length > 0
            ? pm.rows.map((r, rIdx) => {
                const aitTd = pm.aitActive
                    ? `<td class="no-print">
                            <button type="button" class="btn ${r.personsCount > 0 ? 'btn-outline-success' : 'btn-outline-secondary'} btn-sm py-0 px-2 fw-bold" onclick="window.openAitPatwariMouzaPersons(${pIdx}, ${rIdx})">
                                👥 ${r.personsCount.toLocaleString()}
                            </button>
                       </td>`
                    : '';
                return `
                    <tr>
                        <td class="fw-bold">${rIdx + 1}</td>
                        <td class="fw-bold text-dark">${escHtml(r.patwariName)}</td>
                        <td class="fw-semibold text-primary">${escHtml(r.patwarCircle)}</td>
                        <td class="fw-bold">${escHtml(r.urduMouza)} <small class="text-muted d-block">${escHtml(r.village)}</small></td>
                        ${aitTd}
                        <td class="fw-bold">${r.demand.toLocaleString()}</td>
                        <td class="text-success fw-bold">${r.paid.toLocaleString()}</td>
                        ${showRem ? `
                        <td class="text-warning fw-bold">
                            <input type="number" min="0" step="1" class="form-control form-control-sm text-center fw-bold text-warning-emphasis pw-remission-input d-print-none" data-pw-pidx="${pIdx}" data-pw-ridx="${rIdx}" value="${r.remission}" placeholder="0">
                            <span class="d-none d-print-inline" id="pw_rem_print_${pIdx}_${rIdx}">${r.remission.toLocaleString()}</span>
                        </td>` : ''}
                        <td class="text-danger fw-bold" id="pw_unpaid_cell_${pIdx}_${rIdx}">${r.unpaid.toLocaleString()}</td>
                        <td class="fw-bold"><span class="badge ${r.pct >= 50 ? 'bg-success' : 'bg-warning text-dark'}">${r.pct}%</span></td>
                    </tr>`;
            }).join('')
            : `<tr><td colspan="${totalCols}" class="text-muted py-3">اس پٹواری کے لیے کوئی فعال موضع تفویض نہیں ہے۔</td></tr>`;

        return `
        <section class="official-report-card pw-mouza-page p-4 shadow-sm mb-4" id="pw_mouza_page_${pIdx}" data-pw-report-idx="${pIdx}">
            <div class="pw-mouza-strip d-flex flex-wrap justify-content-between align-items-center gap-2 px-3 py-2 mb-3 no-print">
                <span class="small fw-bold">
                    📄 صفحہ ${pIdx + 1} از ${totalPages} — پٹواری: <span class="text-primary">${escHtml(pm.patwariName)}</span> | کل موضع جات: <span class="text-success">${pm.mouzaCount.toLocaleString()}</span>
                </span>
                <button type="button" class="btn btn-outline-success btn-sm fw-bold py-0 px-3" onclick="window.printSinglePatwariMouzaReport(${pIdx})">
                    🖨️ صرف یہ پٹواری پرنٹ کریں
                </button>
            </div>

            <div class="gov-report-header text-center pb-2 mb-3 border-bottom border-2 border-dark">
                <div class="d-flex justify-content-between align-items-center mb-1 flex-wrap gap-2">
                    <div class="text-start">
                        <small class="fw-bold text-muted">${escHtml(pm.formNoLabel)}</small>
                    </div>
                    <div>
                        <h4 class="fw-bold text-dark mb-0">${escHtml(pm.deptTitle)}</h4>
                        <h5 class="fw-bold text-primary mb-0">${escHtml(pm.headingTitle)}</h5>
                    </div>
                    <div class="text-end">
                        <small class="fw-bold text-muted">تاریخ اجرا: ${escHtml(pm.dateStr)}</small>
                    </div>
                </div>

                <div class="d-flex flex-wrap justify-content-center gap-3 mt-2 report-meta-box p-2 bg-light rounded border small">
                    <span><strong>نام پٹواری:</strong> <span class="text-primary fw-bold">${escHtml(pm.patwariName)}</span></span>
                    <span><strong>کل موزہ جات:</strong> <span class="text-success fw-bold">${pm.mouzaCount.toLocaleString()}</span></span>
                    <span><strong>قانونگوئی / سرکل:</strong> ${escHtml(pm.urduCircle)}</span>
                    ${seasonMeta}
                    <span><strong>تاریخ از:</strong> ${escHtml(pm.fromDisplay)}</span>
                    <span><strong>تاریخ تا:</strong> ${escHtml(pm.toDisplay)}</span>
                    <span><strong>تحصیل:</strong> ${escHtml(pm.tehsil)}</span>
                    <span><strong>ضلع:</strong> ${escHtml(pm.district)}</span>
                    <span><strong>واصل باقی:</strong> ${escHtml(pm.wasilBaki)}</span>
                </div>
            </div>

            <div class="row g-2 mb-3 text-center report-summary-row">
                <div class="col">
                    <div class="p-2 border rounded bg-white">
                        <small class="text-muted d-block">کل ڈیمانڈ</small>
                        <span class="fw-bold text-dark fs-6">${pm.demand.toLocaleString()}</span>
                    </div>
                </div>
                <div class="col">
                    <div class="p-2 border rounded bg-white">
                        <small class="text-muted d-block">وصول شدہ رقم</small>
                        <span class="fw-bold text-success fs-6">${pm.paid.toLocaleString()}</span>
                    </div>
                </div>
                ${showRem ? `
                <div class="col">
                    <div class="p-2 border rounded bg-white">
                        <small class="text-muted d-block">چھوٹ / ری مشن</small>
                        <span class="fw-bold text-warning fs-6" id="pw_rem_summary_${pIdx}">${pm.remission.toLocaleString()}</span>
                    </div>
                </div>` : ''}
                <div class="col">
                    <div class="p-2 border rounded bg-white">
                        <small class="text-muted d-block">بقایا رقم</small>
                        <span class="fw-bold text-danger fs-6" id="pw_unpaid_summary_${pIdx}">${pm.unpaid.toLocaleString()}</span>
                    </div>
                </div>
                <div class="col">
                    <div class="p-2 border rounded bg-white">
                        <small class="text-muted d-block">ریکوری فیصد</small>
                        <span class="fw-bold text-primary fs-6">${pm.pct}%</span>
                    </div>
                </div>
            </div>

            ${periodHtml}

            <div class="table-responsive">
                <table class="table table-bordered table-sm align-middle text-center small mb-3 border-dark pw-mouza-table">
                    <thead class="table-light border-dark">
                        <tr>
                            <th style="width:45px;">نمبر شمار</th>
                            <th style="width:130px;">نام پٹواری</th>
                            <th style="width:130px;">پٹوار سرکل</th>
                            <th>نام موضع</th>
                            ${aitCol}
                            <th style="width:98px;">کل رقم / ڈیمانڈ</th>
                            <th style="width:98px;">وصول شدہ رقم</th>
                            ${showRem ? '<th style="width:88px;">چھوٹ / ری مشن</th>' : ''}
                            <th style="width:98px;">بقایا رقم</th>
                            <th style="width:70px;">فیصد وصولی</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${rowsHtml}
                    </tbody>
                    <tfoot class="table-secondary fw-bold border-dark">
                        <tr>
                            <td colspan="4" class="text-start pe-3">میزان کل</td>
                            ${pm.aitActive ? `<td class="no-print"><button type="button" class="btn btn-sm btn-link p-0 fw-bold text-dark text-decoration-none" onclick="window.openAitPatwariMouzaPersons(${pIdx})">${pm.personsCount.toLocaleString()}</button></td>` : ''}
                            <td>${pm.demand.toLocaleString()}</td>
                            <td class="text-success">${pm.paid.toLocaleString()}</td>
                            ${showRem ? `<td class="text-warning" id="pw_rem_foot_${pIdx}">${pm.remission.toLocaleString()}</td>` : ''}
                            <td class="text-danger" id="pw_unpaid_foot_${pIdx}">${pm.unpaid.toLocaleString()}</td>
                            <td>${pm.pct}%</td>
                        </tr>
                    </tfoot>
                </table>
            </div>

            <div class="report-signature-block d-flex justify-content-between mt-4 pt-3 small fw-bold">
                <span class="signature-line">دستخط پٹواری / قانونگو</span>
                <span class="signature-line">دستخط واصل باقی نویس</span>
                <span class="signature-line">دستخط تحصیلدار / مجاز افسر</span>
            </div>
        </section>`;
    }).join('');

    listEl.querySelectorAll('.pw-remission-input').forEach(inp => {
        inp.addEventListener('input', () => {
            const pIdx = Number(inp.dataset.pwPidx);
            const rIdx = Number(inp.dataset.pwRidx);
            const pm = Number.isFinite(pIdx) ? lastGeneratedPatwariReports[pIdx] : null;
            const row = pm && Number.isFinite(rIdx) ? pm.rows?.[rIdx] : null;
            if (!pm || !row) return;

            const remVal = Math.max(0, parseFloat(inp.value) || 0);
            row.remission = remVal;
            row.unpaid = Math.max(0, row.demand - row.paid - remVal);

            reportRemissions[row.remKey] = remVal;
            if (activeUid) saveUserCache(activeUid, 'report_remissions', reportRemissions);
            schedulePortalStateSync();

            pm.remission = pm.rows.reduce((s, r) => s + (Number(r.remission) || 0), 0);
            pm.unpaid = pm.rows.reduce((s, r) => s + Math.max(0, (Number(r.demand) || 0) - (Number(r.paid) || 0) - (Number(r.remission) || 0)), 0);

            const remPrint = document.getElementById(`pw_rem_print_${pIdx}_${rIdx}`);
            const unpCell = document.getElementById(`pw_unpaid_cell_${pIdx}_${rIdx}`);
            const remSum = document.getElementById(`pw_rem_summary_${pIdx}`);
            const remFoot = document.getElementById(`pw_rem_foot_${pIdx}`);
            const unpSum = document.getElementById(`pw_unpaid_summary_${pIdx}`);
            const unpFoot = document.getElementById(`pw_unpaid_foot_${pIdx}`);
            if (remPrint) remPrint.innerText = remVal.toLocaleString();
            if (unpCell) unpCell.innerText = row.unpaid.toLocaleString();
            if (remSum) remSum.innerText = pm.remission.toLocaleString();
            if (remFoot) remFoot.innerText = pm.remission.toLocaleString();
            if (unpSum) unpSum.innerText = pm.unpaid.toLocaleString();
            if (unpFoot) unpFoot.innerText = pm.unpaid.toLocaleString();
        });
    });
}

function printAllPatwariWiseReports() {
    if (!lastGeneratedPatwariReports || lastGeneratedPatwariReports.length === 0) {
        alert("پہلے پٹواری وائز رپورٹس تیار کریں!");
        return;
    }
    const cleanup = () => {
        document.body.classList.remove('printing-patwari-report', 'printing-patwari-single');
        document.querySelectorAll('.pw-print-single-target').forEach(el => el.classList.remove('pw-print-single-target'));
        window.removeEventListener('afterprint', cleanup);
    };
    window.addEventListener('afterprint', cleanup);
    document.body.classList.remove('printing-circle-report', 'printing-statement', 'printing-patwari-single');
    document.body.classList.add('printing-patwari-report');
    window.print();
    setTimeout(cleanup, 1200);
}

window.printSinglePatwariMouzaReport = function(idx) {
    const target = document.getElementById(`pw_mouza_page_${idx}`);
    if (!target) return;
    const cleanup = () => {
        document.body.classList.remove('printing-patwari-report', 'printing-patwari-single');
        target.classList.remove('pw-print-single-target');
        window.removeEventListener('afterprint', cleanup);
    };
    window.addEventListener('afterprint', cleanup);
    document.querySelectorAll('.pw-print-single-target').forEach(el => el.classList.remove('pw-print-single-target'));
    document.body.classList.remove('printing-circle-report', 'printing-statement');
    document.body.classList.add('printing-patwari-report', 'printing-patwari-single');
    target.classList.add('pw-print-single-target');
    window.print();
    setTimeout(cleanup, 1200);
};

window.openAitPatwariMouzaPersons = function(pIdx, rIdx = null) {
    const patDetail = patwariWiseAitMouzaDetails[pIdx];
    if (!patDetail) return;
    let detail = patDetail;
    if (rIdx !== null && Number.isFinite(Number(rIdx)) && patDetail.mouzas?.[rIdx]) {
        const mItem = patDetail.mouzas[rIdx];
        detail = {
            ...patDetail,
            patwarCirclesLabel: mItem.patwarCircle || patDetail.patwarCirclesLabel,
            mouzas: [mItem],
            totalUniquePersons: mItem.persons || []
        };
    }
    const origDetails = currentAitReportRowDetails;
    currentAitReportRowDetails = [detail];
    if (typeof window.openAitReportRowPersons === 'function') {
        window.openAitReportRowPersons(0);
    }
    setTimeout(() => { currentAitReportRowDetails = origDetails; }, 100);
};

function handleOpenFullPagePatwariReports() {
    if (!lastGeneratedPatwariReports || lastGeneratedPatwariReports.length === 0) {
        alert("پہلے پٹواری وائز موضع رپورٹس تیار کریں!");
        return;
    }

    const totalPages = lastGeneratedPatwariReports.length;
    const navHtml = lastGeneratedPatwariReports.map((pm, i) =>
        `<a class="nav-pill" href="#pw_page_${i}">${i + 1}. ${escHtml(pm.patwariName)} (${pm.mouzaCount} موضع)</a>`
    ).join('');

    const pagesHtml = lastGeneratedPatwariReports.map((pm, i) => {
        const isLast = i === totalPages - 1;
        const seasonMeta = pm.aitActive
            ? `<span><strong>سال:</strong> ${escHtml(pm.year)}</span>`
            : `<span><strong>سال / فصل:</strong> ${escHtml(pm.year)} (${escHtml(pm.seasonUrdu)})</span>`;
        const periodHtml = pm.periodBreakdown
            ? `<div class="period-bar">
                    <span><strong>سابقہ وصولی:</strong> ${pm.periodBreakdown.prevPaid.toLocaleString()}</span>
                    <span><strong>تاریخ ${escHtml(pm.fromDisplay)} تا ${escHtml(pm.toDisplay)}:</strong> ${pm.periodBreakdown.rangePaid.toLocaleString()}</span>
                    <span><strong>آج (${escHtml(pm.todayDisplay)}):</strong> <strong style="color:#15803d;">${pm.periodBreakdown.todayPaid.toLocaleString()}</strong></span>
               </div>`
            : '';
        const colCount = 8 + (pm.showRemission ? 1 : 0);
        const rowsHtml = pm.rows.length > 0
            ? pm.rows.map((r, rIdx) => `
                <tr>
                  <td><strong>${rIdx + 1}</strong></td>
                  <td><strong>${escHtml(r.patwariName)}</strong></td>
                  <td>${escHtml(r.patwarCircle)}</td>
                  <td><strong>${escHtml(r.urduMouza)}</strong><div style="font-size:11px;color:#475569;">${escHtml(r.village)}</div></td>
                  <td><strong>${r.demand.toLocaleString()}</strong></td>
                  <td style="color:#15803d;"><strong>${r.paid.toLocaleString()}</strong></td>
                  ${pm.showRemission ? `<td style="color:#b45309;"><strong>${r.remission.toLocaleString()}</strong></td>` : ''}
                  <td style="color:#b91c1c;"><strong>${r.unpaid.toLocaleString()}</strong></td>
                  <td><span class="badge">${r.pct}%</span></td>
                </tr>`).join('')
            : `<tr><td colspan="${colCount}" style="color:#64748b;padding:12px;">اس پٹواری کے لیے کوئی فعال موضع تفویض نہیں ہے۔</td></tr>`;

        return `
        <section id="pw_page_${i}" class="report-page ${isLast ? 'last-page' : ''}">
          <div class="page-strip no-print">
            <span>📄 صفحہ ${i + 1} از ${totalPages} — <strong>${escHtml(pm.patwariName)}</strong> | کل موضع جات: <strong>${pm.mouzaCount.toLocaleString()}</strong></span>
            <button type="button" class="btn-single-print" onclick="printSinglePage('pw_page_${i}')">🖨️ صرف یہ پٹواری پرنٹ کریں</button>
          </div>
          <div class="sheet">
            <div class="header-row">
              <div style="font-size:12px;font-weight:bold;">${escHtml(pm.formNoLabel)}</div>
              <div class="header-center">
                <h2>${escHtml(pm.deptTitle)}</h2>
                <h3>${escHtml(pm.headingTitle)}</h3>
              </div>
              <div style="font-size:12px;font-weight:bold;">تاریخ اجرا: ${escHtml(pm.dateStr)}</div>
            </div>
            <div class="meta-bar">
              <span><strong>نام پٹواری:</strong> ${escHtml(pm.patwariName)}</span>
              <span><strong>کل موزہ جات:</strong> ${pm.mouzaCount.toLocaleString()}</span>
              <span><strong>قانونگوئی / سرکل:</strong> ${escHtml(pm.urduCircle)}</span>
              ${seasonMeta}
              <span><strong>تاریخ از:</strong> ${escHtml(pm.fromDisplay)}</span>
              <span><strong>تاریخ تا:</strong> ${escHtml(pm.toDisplay)}</span>
              <span><strong>تحصیل:</strong> ${escHtml(pm.tehsil)}</span>
              <span><strong>ضلع:</strong> ${escHtml(pm.district)}</span>
              <span><strong>واصل باقی:</strong> ${escHtml(pm.wasilBaki)}</span>
            </div>
            <div class="summary-grid">
              <div class="summary-box"><small>کل ڈیمانڈ</small><strong>${pm.demand.toLocaleString()}</strong></div>
              <div class="summary-box"><small>وصول شدہ رقم</small><strong style="color:#15803d;">${pm.paid.toLocaleString()}</strong></div>
              ${pm.showRemission ? `<div class="summary-box"><small>چھوٹ / ری مشن</small><strong style="color:#b45309;">${pm.remission.toLocaleString()}</strong></div>` : ''}
              <div class="summary-box"><small>بقایا رقم</small><strong style="color:#b91c1c;">${pm.unpaid.toLocaleString()}</strong></div>
              <div class="summary-box"><small>ریکوری فیصد</small><strong style="color:#1d4ed8;">${pm.pct}%</strong></div>
            </div>
            ${periodHtml}
            <table class="urdu-table">
              <thead>
                <tr>
                  <th style="width:45px;">نمبر شمار</th>
                  <th style="width:130px;">نام پٹواری</th>
                  <th style="width:130px;">پٹوار سرکل</th>
                  <th>نام موضع</th>
                  <th style="width:100px;">کل رقم / ڈیمانڈ</th>
                  <th style="width:100px;">وصول شدہ رقم</th>
                  ${pm.showRemission ? '<th style="width:90px;">چھوٹ / ری مشن</th>' : ''}
                  <th style="width:100px;">بقایا رقم</th>
                  <th style="width:72px;">فیصد وصولی</th>
                </tr>
              </thead>
              <tbody>
                ${rowsHtml}
              </tbody>
              <tfoot>
                <tr>
                  <td colspan="4" style="text-align:right;padding-right:10px;">میزان کل</td>
                  <td>${pm.demand.toLocaleString()}</td>
                  <td style="color:#15803d;">${pm.paid.toLocaleString()}</td>
                  ${pm.showRemission ? `<td style="color:#b45309;">${pm.remission.toLocaleString()}</td>` : ''}
                  <td style="color:#b91c1c;">${pm.unpaid.toLocaleString()}</td>
                  <td>${pm.pct}%</td>
                </tr>
              </tfoot>
            </table>
            <div class="sign-row">
              <span>دستخط پٹواری / قانونگو</span>
              <span>دستخط واصل باقی نویس</span>
              <span>دستخط تحصیلدار / مجاز افسر</span>
            </div>
          </div>
        </section>`;
    }).join('');

    const fullHtml = `<!DOCTYPE html>
<html lang="ur" dir="rtl">
<head>
<meta charset="utf-8">
<title>پٹواری وائز رپورٹس (${totalPages} صفحات)</title>
<link href="https://fonts.googleapis.com/css2?family=Noto+Nastaliq+Urdu:wght@400;600;700&display=swap" rel="stylesheet">
<style>
  @page { size: A4 portrait; margin: 10mm; }
  body { font-family: 'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', serif; background: #f1f5f9; color: #111; margin: 0; padding: 14px; direction: rtl; }
  .toolbar { position: sticky; top: 0; z-index: 20; background: #fff; border: 1px solid #cbd5e1; border-radius: 10px; padding: 10px 14px; margin: 0 auto 14px; max-width: 1080px; box-shadow: 0 4px 12px rgba(0,0,0,0.08); }
  .toolbar-top { display: flex; flex-wrap: wrap; justify-content: center; gap: 10px; margin-bottom: 8px; }
  .btn-print { background: #198754; color: #fff; border: 0; padding: 8px 20px; font-size: 14px; font-weight: bold; border-radius: 6px; cursor: pointer; font-family: inherit; }
  .btn-single-print { background: #0d6efd; color: #fff; border: 0; padding: 5px 14px; font-size: 13px; font-weight: bold; border-radius: 6px; cursor: pointer; font-family: inherit; }
  .nav-pills { display: flex; flex-wrap: wrap; justify-content: center; gap: 6px; }
  .nav-pill { text-decoration: none; background: #eff6ff; color: #1d4ed8; border: 1px solid #bfdbfe; border-radius: 999px; padding: 2px 10px; font-size: 12px; font-weight: bold; }
  .report-page { max-width: 1080px; margin: 0 auto 18px; background: #fff; border-radius: 8px; box-shadow: 0 2px 8px rgba(0,0,0,0.06); padding: 12px 16px; page-break-after: always; break-after: page; }
  .report-page.last-page { page-break-after: auto; break-after: auto; }
  .page-strip { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 8px; background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 6px; padding: 6px 12px; margin-bottom: 10px; font-size: 13px; }
  .sheet { border: 2px solid #222; padding: 14px 18px; }
  .header-row { display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #222; padding-bottom: 8px; margin-bottom: 10px; }
  .header-center { text-align: center; }
  .header-center h2 { margin: 0; font-size: 21px; }
  .header-center h3 { margin: 2px 0 0; font-size: 17px; color: #1d4ed8; }
  .meta-bar { display: flex; flex-wrap: wrap; justify-content: center; gap: 14px; background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 6px; padding: 6px 12px; margin-bottom: 10px; font-size: 13px; }
  .summary-grid { display: flex; gap: 10px; margin-bottom: 12px; text-align: center; }
  .summary-box { flex: 1; border: 1px solid #cbd5e1; border-radius: 6px; padding: 6px; background: #fff; }
  .summary-box small { display: block; color: #475569; font-size: 12px; }
  .summary-box strong { font-size: 16px; }
  .period-bar { display: flex; flex-wrap: wrap; justify-content: center; gap: 18px; background: #f8fafc; border: 1px dashed #cbd5e1; border-radius: 6px; padding: 5px 10px; margin-bottom: 10px; font-size: 12.5px; }
  table.urdu-table { width: 100%; border-collapse: collapse; font-size: 14px; }
  table.urdu-table th, table.urdu-table td { border: 1px solid #1e293b; padding: 7px 8px; text-align: center; vertical-align: middle; }
  table.urdu-table thead th, table.urdu-table tfoot td { background: #e2e8f0; font-weight: bold; }
  .sign-row { display: flex; justify-content: space-between; margin-top: 28px; font-size: 14px; font-weight: bold; }
  @media print {
    .no-print { display: none !important; }
    body { background: #fff; padding: 0; }
    .report-page { box-shadow: none; border-radius: 0; margin: 0; padding: 0; max-width: 100%; }
    .sheet { border: none; padding: 0; }
    body.single-print-mode .report-page { display: none !important; }
    body.single-print-mode .report-page.print-target { display: block !important; page-break-after: auto; break-after: auto; }
  }
</style>
</head>
<body>
  <div class="toolbar no-print">
    <div class="toolbar-top">
      <button type="button" class="btn-print" onclick="printAllPages()">🖨️ تمام ${totalPages} پٹواری رپورٹس پرنٹ کریں</button>
    </div>
    <div class="nav-pills">${navHtml}</div>
  </div>
  ${pagesHtml}
  <script>
    function printAllPages() {
      document.body.classList.remove('single-print-mode');
      document.querySelectorAll('.print-target').forEach(el => el.classList.remove('print-target'));
      window.print();
    }
    function printSinglePage(pageId) {
      var target = document.getElementById(pageId);
      if (!target) return;
      document.querySelectorAll('.print-target').forEach(el => el.classList.remove('print-target'));
      target.classList.add('print-target');
      document.body.classList.add('single-print-mode');
      var cleanup = function() {
        document.body.classList.remove('single-print-mode');
        target.classList.remove('print-target');
        window.removeEventListener('afterprint', cleanup);
      };
      window.addEventListener('afterprint', cleanup);
      window.print();
      setTimeout(cleanup, 1200);
    }
  <\/script>
</body>
</html>`;

    openFullPageHtmlDocument(fullHtml);
}


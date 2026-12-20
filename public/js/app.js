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
    addDoc, 
    updateDoc, 
    deleteDoc, 
    writeBatch,
    onSnapshot
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";
import { initWasilBakiModule, cleanupWasilBakiModule } from "./wasil_baki.js";
import {
    saveOriginalPdfToVault,
    getPdfRecordForBill,
    renderOriginalPdfPage,
    indexAndSaveAttachedPdf,
    clearUserPdfsFromVault,
    savePendingUploadToVault,
    getPendingUploadFromVault,
    clearPendingUploadFromVault,
    syncPdfRecordToCloud,
    syncUnsyncedLocalPdfsToCloud,
    normalizePsid
} from "./pdf_vault.js?v=6.6";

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
let cloudBillData = [];
let pendingUploadMeta = null;
let billData = [];
let historyStack = [];
let redoStack = [];
let currentSort = { col: '', dir: 'asc' };
let authMode = 'login';
let mMismatchList = [];
let recentlyAddedKhataIds = new Set();
let showingOnlyRecentlyAdded = false;
let showingOnlyExtractorDuplicates = false;
let showingOnlyMgmtDuplicates = false;
let extractorStatusFilter = 'all';
let selectedExtractorMouza = 'all';
let selectedManagementMouza = 'all';
let selectedPatwariLang = (localStorage.getItem('abiana_patwari_lang') === 'urdu') ? 'urdu' : 'eng';
let urduTranslationCache = {};
let urduTranslationGen = 0;
let urduTranslationInFlight = false;
let urduTranslationPending = false;
let packDocsStore = {};
let initialCloudBillsLoaded = false;
let isCloudWriteInProgress = false;

const PACK_BATCH_SIZE = 50;
const DEFAULT_TABLE_LIMIT = 500;
let extractorDisplayLimit = DEFAULT_TABLE_LIMIT;
let mgmtDisplayLimit = DEFAULT_TABLE_LIMIT;

function normalizePsidKey(psid) {
    const s = String(psid == null ? '' : psid).replace(/\s+/g, '').trim();
    if (!s || s === 'N/A' || s === '—') return '';
    return s;
}

function getBillDedupeKey(bill) {
    const p = normalizePsidKey(bill && bill.psid);
    if (p) return `psid:${p}`;
    const k = String((bill && bill.khata) || '').trim().toLowerCase();
    const n = String((bill && bill.name) || '').trim().toLowerCase();
    const a = String((bill && bill.amount) || '').trim();
    return `sig:${k}|${n}|${a}`;
}

function buildExistingPsidSet() {
    const set = new Set();
    for (let i = 0; i < cloudBillData.length; i++) {
        const key = normalizePsidKey(cloudBillData[i].psid);
        if (key) set.add(key);
    }
    return set;
}

function updateResumeUploadBanner() {
    const box = document.getElementById('resumeUploadBox');
    const summaryEl = document.getElementById('resumeUploadSummary');
    const btnResume = document.getElementById('btnResumeUpload');
    if (!box) return;

    const remaining = (pendingUploadMeta && Array.isArray(pendingUploadMeta.remainingBills))
        ? pendingUploadMeta.remainingBills
        : [];

    if (isCloudWriteInProgress || remaining.length === 0) {
        box.classList.add('d-none');
        return;
    }

    const total = Number(pendingUploadMeta.totalCount) || (pendingUploadMeta.bills ? pendingUploadMeta.bills.length : remaining.length);
    const done = Math.max(0, total - remaining.length);
    const mouzaTxt = pendingUploadMeta.mouza ? ` (${pendingUploadMeta.mouza})` : '';

    if (summaryEl) {
        summaryEl.innerText = `⚠️ کلاؤڈ اپلوڈ باقی ہے${mouzaTxt}: ${done.toLocaleString()} / ${total.toLocaleString()} محفوظ ہو گئے، ${remaining.length.toLocaleString()} بل باقی ہیں`;
    }
    if (btnResume) {
        btnResume.innerText = `🔄 Upload Again (${remaining.length.toLocaleString()} باقی اپلوڈ کریں)`;
        btnResume.disabled = false;
    }
    box.classList.remove('d-none');
}

function rebuildMergedBillData() {
    const cloudKeys = new Set();
    for (let i = 0; i < cloudBillData.length; i++) {
        cloudKeys.add(getBillDedupeKey(cloudBillData[i]));
    }

    let remaining = [];
    if (pendingUploadMeta && Array.isArray(pendingUploadMeta.bills) && pendingUploadMeta.bills.length > 0) {
        remaining = pendingUploadMeta.bills.filter(b => !cloudKeys.has(getBillDedupeKey(b)));
        pendingUploadMeta.remainingBills = remaining;
        if (remaining.length === 0) {
            const uidToClear = pendingUploadMeta.uid || activeUid;
            pendingUploadMeta = null;
            if (uidToClear) clearPendingUploadFromVault(uidToClear);
        }
    }

    if (remaining.length > 0) {
        const pendingRows = remaining.map((b, idx) => ({
            ...b,
            id: '',
            _pendingCloud: true,
            _pendingIdx: idx
        }));
        billData = cloudBillData.concat(pendingRows);
    } else {
        billData = cloudBillData.slice();
    }

    updateResumeUploadBanner();
}

function sanitizeBillForStorage(bill) {
    return {
        psid: String(bill.psid || 'N/A').trim(),
        khata: String(bill.khata || 'N/A').trim(),
        name: String(bill.name || 'N/A').trim(),
        father: String(bill.father || 'N/A').trim(),
        qaum: String(bill.qaum || '').trim(),
        amount: String(bill.amount || '0').trim(),
        late: String(bill.late || '0').trim(),
        area: String(bill.area || '').trim(),
        mouza: String(bill.mouza || 'N/A').trim(),
        season: String(bill.season || '').trim(),
        year: String(bill.year || '').trim(),
        dueDate: String(bill.dueDate || '').trim(),
        status: String(bill.status || 'UNPAID').toUpperCase(),
        pdfId: bill.pdfId ? String(bill.pdfId) : '',
        pageNumber: Number.isInteger(bill.pageNumber) ? bill.pageNumber : 0,
        updatedAt: bill.updatedAt || new Date().toISOString()
    };
}

function getUserBillsCacheKey(uid) {
    return uid ? `abiana_u_${uid}_cached_bills` : null;
}

function getUserSelectedMouzaKey(uid) {
    return uid ? `abiana_u_${uid}_selected_mouza` : null;
}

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
            if (parsed && typeof parsed === 'object') {
                urduTranslationCache = parsed;
            }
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

function normalizePatwariEnglishSpellings(text) {
    let s = normalizeTranslationKey(text);
    if (!s) return '';
    // Clean common Patwari spelling quirks so dictionary + Google Translate produce pure Urdu
    s = s.replace(/\bBaks[h]?\b/gi, 'Bakhsh');
    s = s.replace(/\bBukhsh\b/gi, 'Bakhsh');
    s = s.replace(/\bGulam\b/gi, 'Ghulam');
    s = s.replace(/\bEll?ahi\b/gi, 'Elahi');
    s = s.replace(/\bZaeer\b/gi, 'Zaheer');
    s = s.replace(/\bAhamad\b/gi, 'Ahmad');
    s = s.replace(/\bMuhamad\b/gi, 'Muhammad');
    s = s.replace(/\bMohamad\b/gi, 'Muhammad');
    s = s.replace(/\bHader\b/gi, 'Haider');
    s = s.replace(/\bHakem\b/gi, 'Hakeem');
    s = s.replace(/\bShabeer\b/gi, 'Shabbir');
    s = s.replace(/\bBasheer\b/gi, 'Bashir');
    s = s.replace(/\bNazeer\b/gi, 'Nazeer');
    s = s.replace(/\bAmeer\b/gi, 'Amir');
    return s;
}

function expandPatwariAbbreviations(rawText) {
    let s = normalizeTranslationKey(rawText);
    if (!s) return '';
    // Replace dots with space cleanly so dots never split multi-line translation batches
    s = s.replace(/\./g, ' ').replace(/\s+/g, ' ').trim();
    // Relationship abbreviations commonly used in Punjab Abiana sheets
    s = s.replace(/\bW\s*\/\s*O\b/gi, 'Wife of');
    s = s.replace(/\bWo\b/gi, 'Wife of');
    s = s.replace(/\bWd\s*\/\s*O\b/gi, 'Widow of');
    s = s.replace(/\bWdo\b/gi, 'Widow of');
    s = s.replace(/\bD\s*\/\s*O\b/gi, 'Daughter of');
    s = s.replace(/\bDo\b/gi, 'Daughter of');
    s = s.replace(/\bS\s*\/\s*O\b/gi, 'Son of');
    s = s.replace(/\bSo\b/gi, 'Son of');
    // Common name & title abbreviations
    s = s.replace(/\b(M|Mohd|Md|Muhd|Mhd|Muhamad|Mohamad)\b/gi, 'Muhammad');
    s = s.replace(/\b(Gh|Ghlm|Gulam)\b/gi, 'Ghulam');
    s = s.replace(/\bMst\b/gi, 'Musamat');
    s = s.replace(/\bBb\b/gi, 'Bibi');
    s = s.replace(/\b(Ahmd|Ahamad)\b/gi, 'Ahmad');
    s = s.replace(/\bHuss\b/gi, 'Hussain');
    s = s.replace(/\bHsn\b/gi, 'Hassan');
    s = s.replace(/\b(Bux|Baksh|Baks|Bukhsh)\b/gi, 'Bakhsh');
    s = s.replace(/\bRehm\b/gi, 'Rehman');
    s = s.replace(/\bKhl\b/gi, 'Khaliq');
    s = s.replace(/\bEtc\b/gi, 'etc');
    s = normalizePatwariEnglishSpellings(s);
    return s.replace(/\s+/g, ' ').trim();
}

const URDU_WORD_DICTIONARY = {
    'muhammad': 'محمد', 'muhamad': 'محمد', 'mohammad': 'محمد', 'mohamad': 'محمد', 'mahmood': 'محمود', 'mehmood': 'محمود',
    'ahmad': 'احمد', 'ahamad': 'احمد', 'ahmed': 'احمد', 'ali': 'علی', 'hussain': 'حسین', 'husain': 'حسین',
    'hassan': 'حسن', 'hasan': 'حسن', 'ghulam': 'غلام', 'gulam': 'غلام', 'abdul': 'عبدال', 'allah': 'اللہ',
    'ditta': 'دتا', 'rasheed': 'رشید', 'rashid': 'رشید', 'ramzan': 'رمضان', 'arshad': 'ارشد', 'ashraf': 'اشرف',
    'akbar': 'اکبر', 'akber': 'اکبر', 'abbas': 'عباس', 'iqbal': 'اقبال', 'irshad': 'ارشاد', 'ikhlash': 'اخلاص', 'ikhlas': 'اخلاص',
    'rasool': 'رسول', 'rasul': 'رسول', 'bakhsh': 'بخش', 'baksh': 'بخش', 'bux': 'بخش', 'bukhsh': 'بخش',
    'sadiq': 'صادق', 'sadeeq': 'صادق', 'saddique': 'صدیق', 'shafi': 'شفیع', 'shafiq': 'شفیق', 'farooq': 'فاروق', 'tariq': 'طارق',
    'sajjad': 'سجاد', 'sajad': 'سجاد', 'altaf': 'الطاف', 'nawaz': 'نواز', 'sarwar': 'سرور', 'sarwer': 'سرور',
    'mushtaq': 'مشتاق', 'mulazim': 'ملازم', 'faqeer': 'فقیر', 'faqir': 'فقیر', 'naveed': 'نوید', 'akhtar': 'اختر',
    'shehzada': 'شہزادہ', 'shahzada': 'شہزادہ', 'khaliq': 'خالق', 'aziz': 'عزیز', 'yousaf': 'یوسف', 'yousef': 'یوسف', 'yousuf': 'یوسف',
    'imran': 'عمران', 'kamran': 'کامران', 'zafar': 'ظفر', 'zaffar': 'ظفر', 'imtiaz': 'امتیاز', 'imteyaz': 'امتیاز', 'naeem': 'نعیم', 'ullah': 'اللہ',
    'wahid': 'واحد', 'faiz': 'فیض', 'peer': 'پیر', 'pir': 'پیر', 'saeed': 'سعید', 'saheed': 'سعید', 'raza': 'رضا', 'azhar': 'اظہر', 'athar': 'اطہر',
    'muneer': 'منیر', 'munir': 'منیر', 'rana': 'رانا', 'mai': 'مائی', 'bibi': 'بی بی', 'asad': 'اسد', 'nawab': 'نواب',
    'musamat': 'مسمات', 'ruqiya': 'رقیہ', 'ruqaiya': 'رقیہ', 'razia': 'رضیہ', 'hajran': 'ہاجراں',
    'majeed': 'مجید', 'majid': 'مجید', 'khalid': 'خالد', 'zahid': 'زاہد', 'shahid': 'شاہد', 'afzal': 'افضل', 'ghafoor': 'غفور',
    'aslam': 'اسلم', 'akram': 'اکرم', 'azram': 'اعظم', 'azam': 'اعظم', 'anwar': 'انور', 'asghar': 'اصغر', 'ashfaq': 'اشفاق',
    'ayub': 'ایوب', 'ayaz': 'ایاز', 'babu': 'بابو', 'bashir': 'بشیر', 'basheer': 'بشیر', 'bilal': 'بلال',
    'fayyaz': 'فیاض', 'fiaz': 'فیاض', 'fida': 'فدا', 'haider': 'حیدر', 'hader': 'حیدر', 'haq': 'حق',
    'haroon': 'ہارون', 'hayat': 'حیات', 'ibrahim': 'ابراہیم', 'idrees': 'ادریس', 'ijaz': 'اعجاز', 'ilyas': 'الیاس', 'inam': 'انعام',
    'ismail': 'اسماعیل', 'javed': 'جاوید', 'javaid': 'جاوید', 'karim': 'کریم', 'kareem': 'کریم',
    'khadim': 'خادم', 'khizar': 'خضر', 'khuda': 'خدا', 'latif': 'لطیف', 'lateef': 'لطیف',
    'liaqat': 'لیاقت', 'maqbool': 'مقبول', 'manzoor': 'منظور', 'mazhar': 'مظہر', 'mukhtar': 'مختار',
    'mumtaz': 'ممتاز', 'murid': 'مرید', 'mureed': 'مرید', 'nazar': 'نظر', 'nazir': 'نذیر', 'nazeer': 'نذیر',
    'nisar': 'نثار', 'noor': 'نور', 'qadar': 'قادر', 'qadir': 'قادر', 'qasim': 'قاسم', 'rab': 'رب',
    'rafiq': 'رفیق', 'rafique': 'رفیق', 'rahim': 'رحیم', 'raheem': 'رحیم', 'rehman': 'رحمان', 'rahman': 'رحمان',
    'riaz': 'ریاض', 'riyaz': 'ریاض', 'sagheer': 'صغیر', 'saghir': 'صغیر', 'saleem': 'سلیم', 'salim': 'سلیم',
    'shabbir': 'شبیر', 'shabeer': 'شبیر', 'shabir': 'شبیر', 'shafqat': 'شفقت', 'shakoor': 'شکور', 'shareef': 'شریف', 'sharif': 'شریف',
    'siddique': 'صدیق', 'siddiq': 'صدیق', 'sultan': 'سلطان', 'tahir': 'طاہر', 'talib': 'طالب',
    'umar': 'عمر', 'umer': 'عمر', 'usman': 'عثمان', 'waheed': 'وحید', 'wali': 'ولی',
    'waseem': 'وسیم', 'wasaya': 'وسایا', 'yasin': 'یاسین', 'yaseen': 'یاسین', 'zahoor': 'ظہور',
    'zubair': 'زبیر', 'atta': 'عطا', 'ur': 'ال', 'din': 'دین', 'deen': 'دین', 'khan': 'خان',
    'malik': 'ملک', 'chaudhry': 'چوہدری', 'choudhary': 'چوہدری', 'sardar': 'سردار', 'mian': 'میاں',
    'syed': 'سید', 'shah': 'شاہ', 'haji': 'حاجی', 'lal': 'لال', 'mahi': 'ماہی', 'fazal': 'فضل',
    'sher': 'شیر', 'gul': 'گل', 'jan': 'جان', 'bakht': 'بخت', 'kausar': 'کوثر', 'fatima': 'فاطمہ',
    'khadija': 'خدیجہ', 'aisha': 'عائشہ', 'zainab': 'زینب', 'sakina': 'سکینہ', 'sughra': 'صغریٰ',
    'kulsom': 'کلثوم', 'kalsoom': 'کلثوم', 'nasreen': 'نسرین', 'parveen': 'پروین', 'shamim': 'شمیم',
    'wife': 'زوجہ', 'daughter': 'دختر', 'son': 'ولد', 'widow': 'بیوہ', 'of': '', 'etc': 'وغیرہ',
    'sipra': 'سپرا', 'chandia': 'چانڈیہ', 'chandi': 'چانڈیہ', 'chandio': 'چانڈیہ', 'noon': 'نون', 'non': 'نون',
    'ranujh': 'رانوجھ', 'ranujha': 'رانوجھا', 'hanjra': 'ہنجرا', 'machi': 'ماچھی', 'machhi': 'ماچھی', 'kharl': 'کھرل', 'kharal': 'کھرل',
    'barhoyi': 'بڑہوئی', 'barohi': 'بڑہوئی', 'brohi': 'بڑوہی', 'sohrani': 'سوہرانی', 'surani': 'سوہرانی', 'soorani': 'سوہرانی',
    'pitafi': 'پتافی', 'patafi': 'پتافی', 'ghallu': 'گھلو', 'esran': 'اسران', 'sohla': 'سوہلہ', 'verar': 'ویرڑ',
    'bakhar': 'بکھر', 'ghaskori': 'گھسکوڑی', 'gishkori': 'گشکوڑی', 'gishkauri': 'گشکوڑی', 'saoman': 'ساؤمن', 'gut': 'گٹ', 'angr': 'انگر',
    // Extended Punjab & Saraiki castes (قومیں), surnames & honorifics
    'awan': 'اعوان', 'jatt': 'جٹ', 'jat': 'جٹ', 'jutt': 'جٹ', 'arain': 'آرائیں', 'arayen': 'آرائیں', 'araien': 'آرائیں',
    'gujjar': 'گجر', 'gujar': 'گجر',
    'rajput': 'راجپوت', 'rajpoot': 'راجپوت', 'bhatti': 'بھٹی', 'bhati': 'بھٹی', 'qureshi': 'قریشی', 'quraishi': 'قریشی', 'hashmi': 'ہاشمی', 'hashemi': 'ہاشمی',
    'gill': 'گل', 'sidhu': 'سدھو', 'sandhu': 'سندھو', 'warraich': 'وڑائچ', 'cheema': 'چیمہ', 'chattha': 'چٹھہ', 'chatha': 'چٹھہ',
    'tarar': 'تارڑ', 'gondal': 'گوندل', 'ranjha': 'رانجھا', 'kalyar': 'کلیار', 'sial': 'سیال', 'syal': 'سیال', 'siyal': 'سیال',
    'langah': 'لنگاہ', 'joya': 'جوئیہ', 'wattoo': 'وٹو', 'bhutta': 'بھٹہ', 'khokhar': 'کھوکھر', 'khokher': 'کھوکھر', 'khakwani': 'خاکوانی',
    'tareen': 'ترین', 'niazi': 'نیازی', 'niaz': 'نیاز', 'pathan': 'پٹھان', 'baloch': 'بلوچ', 'balouch': 'بلوچ', 'rind': 'رند',
    'leghari': 'لغاری', 'laghari': 'لغاری', 'mazari': 'مزاری', 'buzdar': 'بزدار', 'bozdar': 'بزدار', 'khosa': 'کھوسہ',
    'lond': 'لوند', 'lund': 'لوند', 'qaisrani': 'قیصرانی', 'qasirani': 'قیصرانی', 'marri': 'مری', 'bugti': 'بگٹی',
    'lashari': 'لاشارى', 'gabol': 'گبول', 'korai': 'کورائی', 'gopang': 'گوپانگ', 'mastoi': 'مستوئی', 'jatoi': 'جتوئی',
    'talpur': 'تالپور', 'channar': 'چنڑ', 'chanar': 'چنڑ', 'mahar': 'مہر', 'mahr': 'مہر', 'mehr': 'مہر', 'mehar': 'مہر',
    'abbasi': 'عباسی', 'ansari': 'انصاری', 'sheikh': 'شیخ', 'shaikh': 'شیخ', 'mughal': 'مغل', 'mirza': 'مرزا',
    'baig': 'بیگ', 'chughtai': 'چغتائی', 'kamboh': 'کمبوہ', 'meo': 'میو', 'kashmiri': 'کشمیری', 'butt': 'بٹ',
    'dar': 'ڈار', 'lone': 'لون', 'wani': 'وانی', 'mir': 'میر', 'qazi': 'قاضی', 'kazi': 'قاضی', 'mufti': 'مفتی',
    'pirzada': 'پیرزادہ', 'makhdoom': 'مخدوم', 'gilani': 'گیلانی', 'gillani': 'گیلانی', 'bokhari': 'بخاری', 'bukhari': 'بخاری',
    'naqvi': 'نقوی', 'kazmi': 'کاظمی', 'zaidi': 'زیدی', 'jafri': 'جعفری', 'rizvi': 'رضوی', 'gardezi': 'گردیزی', 'gardazi': 'گردیزی',
    'chishti': 'چشتی', 'farooqi': 'فاروقی', 'siddiqui': 'صدیقی', 'usmani': 'عثمانی', 'alvi': 'علوی', 'dogar': 'ڈوگر',
    'lodhi': 'لودھی', 'yousafzai': 'یوسفزئی', 'afridi': 'آفریدی', 'khattak': 'خٹک', 'bangash': 'بنگش', 'waziri': 'وزیری',
    'durrani': 'درانی', 'panwar': 'پنوار', 'solangi': 'سولنگی', 'mallah': 'ملاح', 'mohana': 'موہانہ', 'mohanna': 'موہانہ', 'bhutto': 'بھٹو',
    'jamali': 'جمالی', 'mengal': 'مینگل', 'chohan': 'چوہان', 'chauhan': 'چوہان', 'rathore': 'راٹھور', 'sahu': 'ساہو',
    'dhillon': 'ڈھلوں', 'bajwa': 'باجوہ', 'ghuman': 'گھمن', 'virk': 'ورک', 'randhawa': 'رندھاوا', 'tiwana': 'ٹوانہ',
    'dahar': 'ڈاہر', 'lali': 'لالی', 'khichi': 'کھچی', 'daultana': 'دولتانہ', 'sargana': 'سرگانہ', 'hiraj': 'ہراج',
    'lakhwera': 'لکھیرا', 'bodla': 'بودلہ', 'maneka': 'مانیکا', 'qadri': 'قادری', 'uttara': 'اترا', 'uttra': 'اترا', 'utara': 'اترا',
    'malana': 'ملانہ', 'mallana': 'ملانہ', 'kuhawar': 'کہاوڑ', 'kahawar': 'کہاوڑ', 'dona': 'ڈونا', 'hans': 'ہنس', 'mirani': 'میرانی',
    'chadhar': 'چدھڑ', 'chaddhar': 'چدھڑ', 'wains': 'وینس', 'waince': 'وینس', 'grewal': 'گریوال', 'kulachi': 'کلاچی',
    'dasti': 'دستی', 'dreshak': 'دریشک', 'khetran': 'کھیتران', 'gorchani': 'گورچانی', 'nutkani': 'نٹکانی', 'kaloi': 'کلوئی',
    'malghani': 'ملغانی', 'magsi': 'مگسی', 'ghauri': 'غوری', 'ghori': 'غوری', 'janjua': 'جنجوعہ', 'ghakhar': 'گکھڑ',
    'satti': 'ستی', 'kiani': 'کیانی', 'tanoli': 'تنولی', 'raja': 'راجہ', 'rao': 'راؤ', 'babar': 'بابر', 'shirazi': 'شیرازی',
    'khawaja': 'خواجہ', 'khwaja': 'خواجہ', 'kumhar': 'کمہار', 'tarkhan': 'ترکھان', 'lohar': 'لوہار', 'julaha': 'جولاہا',
    'darzi': 'درزی', 'dhobi': 'دھوبی', 'kasai': 'قصائی', 'qasai': 'قصائی', 'nai': 'نائی', 'mochi': 'موچی',
    // Additional common Pakistani personal & father names
    'khatoon': 'خاتون', 'begum': 'بیگم', 'sultana': 'سلطانہ', 'perveen': 'پروین', 'shahnaz': 'شہناز', 'shehnaz': 'شہناز',
    'farzana': 'فرزانہ', 'rizwana': 'رضوانہ', 'yasmin': 'یاسمین', 'yasmeen': 'یاسمین', 'shabnam': 'شبنم', 'tahira': 'طاہرہ',
    'zahida': 'زاہدہ', 'abida': 'عابدہ', 'hamida': 'حمیدہ', 'rashida': 'رشیدہ', 'sajida': 'ساجدہ', 'majida': 'ماجدہ',
    'khalida': 'خالدہ', 'jamila': 'جمیلہ', 'samina': 'ثمینہ', 'naseem': 'نسیم', 'nasim': 'نسیم', 'tasleem': 'تسلیم',
    'salma': 'سلمیٰ', 'azra': 'عذرا', 'bushra': 'بشریٰ', 'nighat': 'نگہت', 'rubina': 'روبینہ', 'sadia': 'سعدیہ',
    'nadia': 'نادیہ', 'fouzia': 'فوزیہ', 'shazia': 'شازیہ', 'nazia': 'نازیہ', 'asia': 'آسیہ', 'asifa': 'آصفہ',
    'amjad': 'امجد', 'atif': 'عاطف', 'daud': 'داؤد', 'dawood': 'داؤد', 'ejaz': 'اعجاز', 'faisal': 'فیصل', 'farhan': 'فرحان',
    'ghaffar': 'غفار', 'ghafar': 'غفار', 'ghani': 'غنی', 'gulzar': 'گلزار', 'habib': 'حبیب', 'hameed': 'حمید', 'hamid': 'حمید',
    'hanif': 'حنیف', 'hashim': 'ہاشم', 'hakeem': 'حکیم', 'hakem': 'حکیم', 'hakim': 'حکیم',
    'iftikhar': 'افتخار', 'ihsan': 'احسان', 'ehsan': 'احسان', 'ikram': 'اکرام',
    'ilahi': 'الٰہی', 'elahi': 'الٰہی', 'ellahi': 'الٰہی', 'irfan': 'عرفان', 'ishaq': 'اسحاق', 'ishtiaq': 'اشتیاق', 'sikandar': 'سکندر',
    'jabbar': 'جبار', 'jafar': 'جعفر', 'jaffar': 'جعفر', 'jalal': 'جلال', 'jalil': 'جلیل', 'jamil': 'جمیل', 'jameel': 'جمیل',
    'jahangir': 'جہانگیر', 'kabir': 'کبیر', 'kabeer': 'کبیر', 'qaiser': 'قیصر', 'kaleem': 'کلیم', 'kamal': 'کمال',
    'kashif': 'کاشف', 'kazim': 'کاظم', 'khair': 'خیر', 'khalil': 'خلیل', 'khurram': 'خرم', 'khurshid': 'خورشید',
    'luqman': 'لقمان', 'mehboob': 'محبوب', 'mahboob': 'محبوب', 'mansoor': 'منصور', 'maqsood': 'مقصود', 'masood': 'مسعود',
    'matloob': 'مطلوب', 'mubarak': 'مبارک', 'mubashir': 'مبشر', 'mudassar': 'مدثر', 'mujahid': 'مجاہد', 'munawar': 'منور',
    'murtaza': 'مرتضیٰ', 'musa': 'موسیٰ', 'mustafa': 'مصطفیٰ', 'muzammil': 'مزمل', 'nadeem': 'ندیم', 'nafees': 'نفیس',
    'nasir': 'ناصر', 'naseer': 'نصیر', 'nauman': 'نعمان', 'noman': 'نعمان', 'niamat': 'نعمت', 'pervez': 'پرویز',
    'qamar': 'قمر', 'qurban': 'قربان', 'rafi': 'رفیع', 'rahat': 'راحت', 'raees': 'رئیس', 'rauf': 'رؤف',
    'razzaq': 'رزاق', 'rehan': 'ریحان', 'rehmat': 'رحمت', 'rizwan': 'رضوان', 'roshan': 'روشن', 'saad': 'سعد',
    'sabir': 'صابر', 'safdar': 'صفدر', 'saif': 'سیف', 'sajid': 'ساجد', 'salamat': 'سلامت', 'salman': 'سلمان',
    'sami': 'سمیع', 'sanaullah': 'ثناءاللہ', 'saqib': 'ثاقب', 'sarfraz': 'سرفراز', 'sattar': 'ستار', 'shahbaz': 'شہباز', 'shahnawaz': 'شہنواز',
    'shaheen': 'شاہین', 'shahzad': 'شہزاد', 'shakeel': 'شکیل', 'shakir': 'شاکر', 'shams': 'شمس', 'shaukat': 'شوکت', 'shokat': 'شوکت',
    'shiraz': 'شیراز', 'shoaib': 'شعیب', 'sibtain': 'سبطین', 'sohail': 'سہیل', 'subhan': 'سبحان', 'suleman': 'سلیمان',
    'taj': 'تاج', 'tanveer': 'تنویر', 'tanvir': 'تنویر', 'tauqeer': 'توقیر', 'tayyab': 'طیب', 'tufail': 'طفیل',
    'ubaid': 'عبید', 'usama': 'اسامہ', 'uzair': 'عزیر', 'waqar': 'وقار', 'waqas': 'وقاص', 'waris': 'وارث',
    'wazir': 'وزیر', 'yahya': 'یحییٰ', 'yaqoob': 'یعقوب', 'yaqub': 'یعقوب', 'younas': 'یونس', 'younis': 'یونس',
    'zaheer': 'ظہیر', 'zaeer': 'ظہیر', 'zahir': 'ظاہر', 'zakir': 'ذاکر', 'zaman': 'زمان', 'zeeshan': 'ذیشان', 'zulfiqar': 'ذوالفقار',
    'amir': 'امیر', 'ameer': 'امیر', 'zahoor': 'ظہور', 'shabeer': 'شبیر'
};

function transliterateWordFallback(word) {
    if (!word) return '';
    const lower = word.toLowerCase();
    if (Object.prototype.hasOwnProperty.call(URDU_WORD_DICTIONARY, lower)) {
        return URDU_WORD_DICTIONARY[lower];
    }
    if (!/[a-zA-Z]/.test(word)) return word;
    let w = lower;
    let out = '';
    let i = 0;
    while (i < w.length) {
        const two = w.slice(i, i + 2);
        const ch = w[i];
        if (two === 'sh') { out += 'ش'; i += 2; continue; }
        if (two === 'ch') { out += 'چ'; i += 2; continue; }
        if (two === 'kh') { out += 'خ'; i += 2; continue; }
        if (two === 'gh') { out += 'غ'; i += 2; continue; }
        if (two === 'th') { out += 'تھ'; i += 2; continue; }
        if (two === 'ph') { out += 'ف'; i += 2; continue; }
        if (two === 'dh') { out += 'دھ'; i += 2; continue; }
        if (two === 'bh') { out += 'بھ'; i += 2; continue; }
        if (two === 'ee' || two === 'ea') { out += 'ی'; i += 2; continue; }
        if (two === 'oo' || two === 'ou') { out += 'و'; i += 2; continue; }
        if (two === 'ai' || two === 'ay') { out += 'ی'; i += 2; continue; }
        if (two === 'aa') { out += 'ا'; i += 2; continue; }
        switch (ch) {
            case 'a': out += (i === 0 ? 'ا' : 'ا'); break;
            case 'b': out += 'ب'; break;
            case 'c': out += 'ک'; break;
            case 'd': out += 'د'; break;
            case 'e': out += (i === 0 ? 'ا' : 'ی'); break;
            case 'f': out += 'ف'; break;
            case 'g': out += 'گ'; break;
            case 'h': out += 'ہ'; break;
            case 'i': out += (i === 0 ? 'ا' : 'ی'); break;
            case 'j': out += 'ج'; break;
            case 'k': out += 'ک'; break;
            case 'l': out += 'ل'; break;
            case 'm': out += 'م'; break;
            case 'n': out += 'ن'; break;
            case 'o': out += 'و'; break;
            case 'p': out += 'پ'; break;
            case 'q': out += 'ق'; break;
            case 'r': out += 'ر'; break;
            case 's': out += 'س'; break;
            case 't': out += 'ت'; break;
            case 'u': out += (i === 0 ? 'ع' : 'و'); break;
            case 'v': case 'w': out += 'و'; break;
            case 'x': out += 'کس'; break;
            case 'y': out += 'ی'; break;
            case 'z': out += 'ز'; break;
            default: out += ch;
        }
        i++;
    }
    return out;
}

function fallbackToUrduName(rawText) {
    const expanded = expandPatwariAbbreviations(rawText);
    if (!expanded) return '';
    if (isUrduScriptText(expanded)) return expanded;
    const words = expanded.split(/\s+/);
    const mapped = words.map(w => transliterateWordFallback(w)).filter(Boolean);
    return mapped.join(' ').replace(/عبدال\s+/g, 'عبدال').trim() || expanded;
}

function cleanTranslatedUrduOutput(text) {
    return String(text || '')
        .replace(/[۔.]+$/g, '')
        .replace(/\s+/g, ' ')
        .trim();
}

function getCachedUrduOnly(rawText) {
    const key = normalizeTranslationKey(rawText);
    if (!key || key === 'N/A' || key === '-') return '';
    if (isUrduScriptText(key)) return key;
    return urduTranslationCache[key] || '';
}

function tryExactDictionaryUrdu(rawText) {
    const expanded = expandPatwariAbbreviations(rawText);
    if (!expanded) return '';
    if (isUrduScriptText(expanded)) return expanded;
    const words = expanded.split(/\s+/).filter(Boolean);
    if (words.length === 0) return '';
    const mapped = [];
    for (let i = 0; i < words.length; i++) {
        const lower = words[i].toLowerCase();
        if (!Object.prototype.hasOwnProperty.call(URDU_WORD_DICTIONARY, lower)) {
            return '';
        }
        const u = URDU_WORD_DICTIONARY[lower];
        if (u) mapped.push(u);
    }
    return mapped.join(' ').replace(/عبدال\s+/g, 'عبدال').trim();
}

function getDisplayUrdu(rawText) {
    const key = normalizeTranslationKey(rawText);
    if (!key) return '';
    if (key === 'N/A' || key === '-') return key;
    if (isUrduScriptText(key)) return key;
    const exactDict = tryExactDictionaryUrdu(key);
    if (exactDict) return exactDict;
    if (urduTranslationCache[key]) return urduTranslationCache[key];
    return fallbackToUrduName(key);
}

async function fetchGoogleTranslateBatch(lines) {
    if (!lines || lines.length === 0) return [];
    const prepared = lines.map(line => expandPatwariAbbreviations(line) || line);
    const joined = prepared.join('\n');
    const url = `https://translate.googleapis.com/translate_a/single?client=gtx&sl=en&tl=ur&dt=t&q=${encodeURIComponent(joined)}`;
    const res = await fetch(url);
    if (!res.ok) throw new Error(`Translate HTTP ${res.status}`);
    const data = await res.json();
    let translatedWhole = '';
    if (Array.isArray(data) && Array.isArray(data[0])) {
        translatedWhole = data[0].map(seg => (seg && seg[0]) ? seg[0] : '').join('');
    }
    const outLines = translatedWhole.split('\n').map(cleanTranslatedUrduOutput);
    if (outLines.length === lines.length) {
        return outLines;
    }
    // Split recursively if Google merged/split any newline boundary
    if (lines.length === 1) {
        return [cleanTranslatedUrduOutput(translatedWhole) || fallbackToUrduName(lines[0])];
    }
    const mid = Math.ceil(lines.length / 2);
    const left = await fetchGoogleTranslateBatch(lines.slice(0, mid));
    const right = await fetchGoogleTranslateBatch(lines.slice(mid));
    return left.concat(right);
}

async function translatePhrasesToPureUrdu(phrases) {
    const resultMap = new Map();
    const toTranslate = [];
    const seen = new Set();

    (phrases || []).forEach(raw => {
        const key = normalizeTranslationKey(raw);
        if (!key || key === 'N/A' || key === '-') {
            resultMap.set(raw, '');
            return;
        }
        if (isUrduScriptText(key) || !/[A-Za-z]/.test(key)) {
            resultMap.set(key, key);
            return;
        }
        const dictHit = tryExactDictionaryUrdu(key);
        if (dictHit) {
            urduTranslationCache[key] = dictHit;
            resultMap.set(key, dictHit);
            return;
        }
        if (urduTranslationCache[key]) {
            resultMap.set(key, urduTranslationCache[key]);
            return;
        }
        if (!seen.has(key)) {
            seen.add(key);
            toTranslate.push(key);
        }
    });

    if (toTranslate.length > 0) {
        const chunkSize = 25;
        for (let i = 0; i < toTranslate.length; i += chunkSize) {
            const batch = toTranslate.slice(i, i + chunkSize);
            try {
                const translated = await fetchGoogleTranslateBatch(batch);
                batch.forEach((origKey, idx) => {
                    const out = cleanTranslatedUrduOutput(translated[idx]) || fallbackToUrduName(origKey);
                    urduTranslationCache[origKey] = out;
                    resultMap.set(origKey, out);
                });
            } catch (e) {
                batch.forEach(origKey => {
                    const fb = fallbackToUrduName(origKey);
                    resultMap.set(origKey, fb);
                });
            }
        }
        saveUserUrduCache(activeUid);
    }

    return resultMap;
}

async function translatePatwariNamesInBackground() {
    if (selectedPatwariLang !== 'urdu') return;
    if (!billData || billData.length === 0) return;

    const myGen = urduTranslationGen;
    const priorityScope = isManagementPage ? selectedManagementMouza : selectedExtractorMouza;

    const seen = new Set();
    const uncached = [];
    const addCandidate = (val) => {
        const key = normalizeTranslationKey(val);
        if (!key || key === 'N/A' || key === '-' || seen.has(key)) return;
        if (isUrduScriptText(key) || !/[A-Za-z]/.test(key)) return;
        if (urduTranslationCache[key]) return;
        seen.add(key);
        uncached.push(key);
    };

    // Prioritize currently visible Mouza rows first
    const orderedBills = (priorityScope && priorityScope !== 'all')
        ? billData.filter(b => getBillMouza(b) === priorityScope).concat(billData.filter(b => getBillMouza(b) !== priorityScope))
        : billData;

    orderedBills.forEach(b => {
        addCandidate(b.mouza);
        addCandidate(b.name);
        addCandidate(b.father);
        addCandidate(b.qaum);
    });

    if (uncached.length === 0) return;
    if (urduTranslationInFlight) {
        urduTranslationPending = true;
        return;
    }

    urduTranslationInFlight = true;
    urduTranslationPending = false;
    try {
        // Build chunks of up to 25 lines and ~1300 characters max
        const chunks = [];
        let current = [];
        let charCount = 0;
        for (const item of uncached) {
            const expandedLen = expandPatwariAbbreviations(item).length + 1;
            if (current.length >= 25 || (current.length > 0 && charCount + expandedLen > 1300)) {
                chunks.push(current);
                current = [];
                charCount = 0;
            }
            current.push(item);
            charCount += expandedLen;
        }
        if (current.length > 0) chunks.push(current);

        let chunkIdx = 0;
        const worker = async () => {
            while (chunkIdx < chunks.length) {
                if (myGen !== urduTranslationGen || selectedPatwariLang !== 'urdu') return;
                const batch = chunks[chunkIdx++];
                try {
                    const translated = await fetchGoogleTranslateBatch(batch);
                    if (myGen !== urduTranslationGen) return;
                    let changed = false;
                    batch.forEach((origKey, idx) => {
                        const out = cleanTranslatedUrduOutput(translated[idx]);
                        if (out) {
                            urduTranslationCache[origKey] = out;
                            changed = true;
                        }
                    });
                    if (changed && selectedPatwariLang === 'urdu' && myGen === urduTranslationGen) {
                        saveUserUrduCache(activeUid);
                        populateMouzaDropdowns();
                        const activeEl = document.activeElement;
                        const activeCellMeta = (activeEl && activeEl.classList && activeEl.classList.contains('edit-cell'))
                            ? {
                                id: activeEl.dataset.id || '',
                                rowIdx: activeEl.dataset.rowIdx || '',
                                key: activeEl.dataset.key || ''
                            }
                            : null;
                        renderCurrentPageTable(billData);
                        if (activeCellMeta && activeCellMeta.key) {
                            const tbody = document.getElementById('tableBody');
                            const selector = activeCellMeta.rowIdx !== ''
                                ? `.edit-cell[data-row-idx="${activeCellMeta.rowIdx}"][data-key="${activeCellMeta.key}"]`
                                : `.edit-cell[data-id="${activeCellMeta.id}"][data-key="${activeCellMeta.key}"]`;
                            const targetCell = tbody?.querySelector(selector);
                            if (targetCell) {
                                targetCell.focus();
                                try {
                                    const r = document.createRange();
                                    r.selectNodeContents(targetCell);
                                    r.collapse(false);
                                    const s = window.getSelection();
                                    if (s) { s.removeAllRanges(); s.addRange(r); }
                                } catch (err) {}
                            }
                        }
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

function renderMouzaDropdownMenu(menuEl, labelEl, currentScope, mouzas, mouzaCounts, totalCount, isUrdu) {
    if (labelEl) {
        if (!currentScope || currentScope === 'all') {
            labelEl.innerText = isUrdu
                ? `تمام مواضعات (${totalCount.toLocaleString()})`
                : `تمام مواضعات (All Mouzas - ${totalCount.toLocaleString()})`;
        } else {
            const cnt = mouzaCounts[currentScope] || 0;
            const disp = isUrdu ? getDisplayUrdu(currentScope) : currentScope;
            labelEl.innerText = `${disp} (${cnt.toLocaleString()})`;
        }
    }

    if (!menuEl) return;
    const allLabel = isUrdu
        ? `تمام مواضعات (${totalCount.toLocaleString()})`
        : `تمام مواضعات (All Mouzas - ${totalCount.toLocaleString()})`;
    const allActive = (!currentScope || currentScope === 'all') ? 'active' : '';

    let html = `
        <li>
            <div class="mouza-menu-row">
                <button type="button" class="dropdown-item mouza-menu-select fw-bold small ${allActive}" data-mouza="all">${escapeBillHtml(allLabel)}</button>
            </div>
        </li>
    `;

    if (mouzas.length > 0) {
        html += '<li><hr class="dropdown-divider my-1"></li>';
        html += mouzas.map(m => {
            const count = mouzaCounts[m] || 0;
            const disp = isUrdu ? getDisplayUrdu(m) : m;
            const safeVal = escapeBillHtml(m);
            const activeCls = (currentScope === m) ? 'active' : '';
            return `
                <li>
                    <div class="mouza-menu-row">
                        <button type="button" class="dropdown-item mouza-menu-select small fw-semibold ${activeCls}" data-mouza="${safeVal}">${escapeBillHtml(disp)} (${count.toLocaleString()})</button>
                        <button type="button" class="btn btn-sm btn-outline-danger border-0 py-0 px-2 btn-delete-mouza" data-delete-mouza="${safeVal}" title="${isUrdu ? 'اس موضع کا تمام ڈیٹا ڈیلیٹ کریں' : 'Delete this Mouza'}">🗑️</button>
                    </div>
                </li>
            `;
        }).join('');
    }

    menuEl.innerHTML = html;
}

function populateMouzaDropdowns() {
    const mouzaCounts = {};
    for (let i = 0; i < billData.length; i++) {
        const m = getBillMouza(billData[i]);
        if (m) mouzaCounts[m] = (mouzaCounts[m] || 0) + 1;
    }
    const mouzas = Object.keys(mouzaCounts).sort((a, b) => a.localeCompare(b));
    const savedKey = getUserSelectedMouzaKey(activeUid);
    const storedMouza = savedKey ? sessionStorage.getItem(savedKey) : null;
    const isUrdu = (selectedPatwariLang === 'urdu');

    if (selectedExtractorMouza === 'all' && storedMouza && mouzas.includes(storedMouza)) {
        selectedExtractorMouza = storedMouza;
    }
    if (selectedExtractorMouza !== 'all' && !mouzas.includes(selectedExtractorMouza)) {
        selectedExtractorMouza = 'all';
    }

    const extMenu = document.getElementById('mouzaFilterMenu');
    const extLabel = document.getElementById('mouzaFilterLabel');
    if (extMenu || extLabel) {
        renderMouzaDropdownMenu(extMenu, extLabel, selectedExtractorMouza, mouzas, mouzaCounts, billData.length, isUrdu);
    }

    if (selectedManagementMouza === 'all' && storedMouza && mouzas.includes(storedMouza)) {
        selectedManagementMouza = storedMouza;
    }
    if (selectedManagementMouza !== 'all' && !mouzas.includes(selectedManagementMouza)) {
        selectedManagementMouza = 'all';
    }

    const mgmtMenu = document.getElementById('mMouzaFilterMenu');
    const mgmtLabel = document.getElementById('mMouzaFilterLabel');
    if (mgmtMenu || mgmtLabel) {
        renderMouzaDropdownMenu(mgmtMenu, mgmtLabel, selectedManagementMouza, mouzas, mouzaCounts, billData.length, isUrdu);
    }
}

function getMouzaScopedExtractorBills() {
    if (!selectedExtractorMouza || selectedExtractorMouza === 'all') return billData;
    return billData.filter(b => getBillMouza(b) === selectedExtractorMouza);
}

function normalizePersonDupeToken(val) {
    return String(val == null ? '' : val)
        .replace(/[\u200B-\u200F\uFEFF\u064B-\u065F\u0670]/g, '')
        .replace(/ي/g, 'ی')
        .replace(/ك/g, 'ک')
        .replace(/عبدال\s+/g, 'عبدال')
        .replace(/[.,،\-_\/\\()\[\]{}'"`]+/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
        .toLowerCase();
}

function getCanonPersonDupeField(val) {
    const raw = String(val == null ? '' : val).trim();
    if (!raw || raw === 'N/A' || raw === '-' || raw === '—') return '';
    if (/[A-Za-z]/.test(raw)) {
        const urduHit = getCachedUrduOnly(raw) || tryExactDictionaryUrdu(raw);
        if (urduHit) return normalizePersonDupeToken(urduHit);
        return normalizePersonDupeToken(expandPatwariAbbreviations(raw) || raw);
    }
    return normalizePersonDupeToken(raw);
}

function getExtractorPersonSignature(bill) {
    if (!bill) return '';
    const nameKey = getCanonPersonDupeField(bill.name);
    if (!nameKey) return '';

    const fatherKey = getCanonPersonDupeField(bill.father).replace(/^(?:ولد|s\/o|w\/o|d\/o)\s+/i, '').trim();
    const qaumKey = getCanonPersonDupeField(bill.qaum);
    let parentQaumKey = '';
    if (fatherKey && qaumKey) {
        parentQaumKey = (fatherKey === qaumKey || fatherKey.endsWith(' ' + qaumKey))
            ? fatherKey
            : `${fatherKey} ${qaumKey}`;
    } else {
        parentQaumKey = fatherKey || qaumKey;
    }

    if (!parentQaumKey) return '';
    return `${nameKey}||${parentQaumKey}`;
}

function getExtractorDuplicatePersonInfo(scopedBills) {
    const groups = new Map();
    const personKeyByBill = new Map();
    const duplicateBills = new Set();
    const list = Array.isArray(scopedBills) ? scopedBills : [];

    for (let i = 0; i < list.length; i++) {
        const bill = list[i];
        const sig = getExtractorPersonSignature(bill);
        if (!sig) continue;
        personKeyByBill.set(bill, sig);
        let arr = groups.get(sig);
        if (!arr) {
            arr = [];
            groups.set(sig, arr);
        }
        arr.push(bill);
    }

    let groupCount = 0;
    let rowCount = 0;
    groups.forEach((arr) => {
        if (arr.length >= 2) {
            groupCount++;
            rowCount += arr.length;
            for (let i = 0; i < arr.length; i++) {
                duplicateBills.add(arr[i]);
            }
        }
    });

    return { duplicateBills, personKeyByBill, groupCount, rowCount };
}

function updateExtractorDupesFilterBanner(dupeInfo) {
    const banner = document.getElementById('extractorDupesFilterBanner');
    const textEl = document.getElementById('extractorDupesFilterText');
    const clearBtn = document.getElementById('btnClearExtractorDupesFilter');
    if (!banner) return;

    const info = dupeInfo || getExtractorDuplicatePersonInfo(getMouzaScopedExtractorBills());
    const active = showingOnlyExtractorDuplicates && info.rowCount > 0;
    banner.classList.toggle('d-none', !active);
    banner.classList.toggle('d-flex', active);

    const isUrdu = (selectedPatwariLang === 'urdu');
    if (active && textEl) {
        textEl.innerText = isUrdu
            ? `🔁 ڈپلیکیٹ فلٹر فعال: ${info.rowCount.toLocaleString()} ریکارڈز (${info.groupCount.toLocaleString()} افراد — نام، ولدیت اور قوم یکساں)`
            : `🔁 Duplicates Filter Active: ${info.rowCount.toLocaleString()} records (${info.groupCount.toLocaleString()} people with same Name, Father & Qaum)`;
    }
    if (clearBtn) {
        clearBtn.innerText = isUrdu ? 'تمام ریکارڈز دکھائیں' : 'Show All Records';
    }
}

function toggleExtractorDuplicatesFilter() {
    const scoped = getMouzaScopedExtractorBills();
    const info = getExtractorDuplicatePersonInfo(scoped);
    if (!showingOnlyExtractorDuplicates && info.rowCount === 0) return;

    showingOnlyExtractorDuplicates = !showingOnlyExtractorDuplicates;
    extractorDisplayLimit = showingOnlyExtractorDuplicates
        ? Math.max(DEFAULT_TABLE_LIMIT, info.rowCount)
        : DEFAULT_TABLE_LIMIT;
    renderExtractorTable(getFilteredExtractorBills(), showingOnlyExtractorDuplicates);
}

function clearExtractorDuplicatesFilter() {
    if (!showingOnlyExtractorDuplicates) return;
    showingOnlyExtractorDuplicates = false;
    extractorDisplayLimit = DEFAULT_TABLE_LIMIT;
    renderExtractorTable(getFilteredExtractorBills());
}

function updateExtractorStatusFilterBanner() {
    const banner = document.getElementById('extractorStatusFilterBanner');
    const textEl = document.getElementById('extractorStatusFilterText');
    const clearBtn = document.getElementById('btnClearExtractorStatusFilter');
    if (!banner) return;

    const active = (extractorStatusFilter === 'paid' || extractorStatusFilter === 'unpaid');
    banner.classList.toggle('d-none', !active);
    banner.classList.toggle('d-flex', active);

    const isUrdu = (selectedPatwariLang === 'urdu');
    if (active && textEl) {
        if (extractorStatusFilter === 'paid') {
            textEl.innerText = isUrdu
                ? '✅ صرف ادا شدہ (Paid) بلز دکھائے جا رہے ہیں'
                : '✅ Showing Paid Bills Only';
        } else {
            textEl.innerText = isUrdu
                ? '⏳ صرف غیر ادا شدہ (Unpaid) بلز دکھائے جا رہے ہیں'
                : '⏳ Showing Unpaid Bills Only';
        }
    }
    if (clearBtn) {
        clearBtn.innerText = isUrdu ? 'تمام ریکارڈز دکھائیں' : 'Show All Records';
    }
}

function toggleExtractorStatusFilter(targetStatus) {
    extractorStatusFilter = (extractorStatusFilter === targetStatus) ? 'all' : targetStatus;
    extractorDisplayLimit = DEFAULT_TABLE_LIMIT;
    renderExtractorTable(getFilteredExtractorBills());
}

function clearAllExtractorDashboardFilters() {
    if (!showingOnlyExtractorDuplicates && extractorStatusFilter === 'all') return;
    showingOnlyExtractorDuplicates = false;
    extractorStatusFilter = 'all';
    extractorDisplayLimit = DEFAULT_TABLE_LIMIT;
    renderExtractorTable(getFilteredExtractorBills());
}

function getFilteredExtractorBills() {
    const tableSearch = document.getElementById('tableSearch');
    const term = (tableSearch ? tableSearch.value : '').toLowerCase().trim();
    const scoped = getMouzaScopedExtractorBills();
    let list = scoped;

    if (showingOnlyExtractorDuplicates) {
        const dupeInfo = getExtractorDuplicatePersonInfo(scoped);
        if (dupeInfo.rowCount === 0) {
            showingOnlyExtractorDuplicates = false;
        } else {
            const dupRows = scoped.filter(b => dupeInfo.duplicateBills.has(b));
            const orderMap = new Map();
            let nextOrder = 0;
            dupRows.forEach(b => {
                const pk = dupeInfo.personKeyByBill.get(b) || '';
                if (!orderMap.has(pk)) orderMap.set(pk, nextOrder++);
            });
            list = dupRows.slice().sort((a, b) => {
                const oa = orderMap.get(dupeInfo.personKeyByBill.get(a) || '') ?? 0;
                const ob = orderMap.get(dupeInfo.personKeyByBill.get(b) || '') ?? 0;
                return oa - ob;
            });
        }
    }

    if (extractorStatusFilter === 'paid' || extractorStatusFilter === 'unpaid') {
        list = list.filter(b => ((b.status || 'UNPAID').toLowerCase() === extractorStatusFilter));
    }

    if (!term) return list;
    return list.filter(b =>
        (b.name && b.name.toLowerCase().includes(term)) ||
        (b.name && getCachedUrduOnly(b.name).toLowerCase().includes(term)) ||
        (b.khata && String(b.khata).toLowerCase().includes(term)) ||
        (b.psid && String(b.psid).includes(term)) ||
        (b.father && b.father.toLowerCase().includes(term)) ||
        (b.father && getCachedUrduOnly(b.father).toLowerCase().includes(term)) ||
        (b.qaum && b.qaum.toLowerCase().includes(term)) ||
        (b.qaum && getCachedUrduOnly(b.qaum).toLowerCase().includes(term)) ||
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
    const raw = String(areaVal == null ? '' : areaVal)
        .replace(/[۰-۹]/g, d => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)))
        .replace(/[٠-٩]/g, d => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
        .trim();
    if (!raw || raw === '—') return '';
    return raw
        .replace(/ایکڑز?/g, 'Acre')
        .replace(/کنالز?/g, 'Kanal')
        .replace(/مرل(?:ہ|ے|وں)?/g, 'Marla')
        .replace(/سرسائی(?:اں)?/g, 'Sarsai')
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

function formatTotalKanalMarla(totalMarlas, isUrdu) {
    const rounded = Math.max(0, Math.round((Number(totalMarlas) || 0) * 100) / 100);
    let kanals = Math.floor(rounded / 20);
    let marlas = Math.round((rounded - kanals * 20) * 100) / 100;
    if (marlas >= 20) {
        kanals += Math.floor(marlas / 20);
        marlas = Math.round((marlas % 20) * 100) / 100;
    }
    const kText = kanals.toLocaleString();
    const mText = Number.isInteger(marlas) ? marlas.toLocaleString() : String(marlas);
    return isUrdu
        ? `${kText} کنال، ${mText} مرلہ`
        : `${kText} Kanal, ${mText} Marla`;
}

function formatTotalAcreKanalMarla(totalMarlas, isUrdu) {
    const rounded = Math.max(0, Math.round((Number(totalMarlas) || 0) * 100) / 100);
    // 8 Kanals = 1 Acre, 20 Marlas = 1 Kanal => 160 Marlas = 1 Acre
    let acres = Math.floor(rounded / 160);
    let remAfterAcres = Math.round((rounded - acres * 160) * 100) / 100;
    let kanals = Math.floor(remAfterAcres / 20);
    let marlas = Math.round((remAfterAcres - kanals * 20) * 100) / 100;
    if (marlas >= 20) {
        kanals += Math.floor(marlas / 20);
        marlas = Math.round((marlas % 20) * 100) / 100;
    }
    if (kanals >= 8) {
        acres += Math.floor(kanals / 8);
        kanals = kanals % 8;
    }
    const decimalAcres = (rounded / 160).toFixed(2).replace(/\.00$/, '').replace(/(\.\d)0$/, '$1');
    const aText = acres.toLocaleString();
    const kText = kanals.toLocaleString();
    const mText = Number.isInteger(marlas) ? marlas.toLocaleString() : String(marlas);

    return isUrdu
        ? `${aText} ایکڑ، ${kText} کنال، ${mText} مرلہ (${decimalAcres} ایکڑ)`
        : `${aText} Acre, ${kText} Kanal, ${mText} Marla (${decimalAcres} Acres)`;
}

function getMouzaScopedManagementBills() {
    if (!selectedManagementMouza || selectedManagementMouza === 'all') return billData;
    return billData.filter(b => getBillMouza(b) === selectedManagementMouza);
}

function updateMgmtDupesFilterBanner(dupeInfo) {
    const banner = document.getElementById('mgmtDupesFilterBanner');
    const textEl = document.getElementById('mgmtDupesFilterText');
    const clearBtn = document.getElementById('btnClearMgmtDupesFilter');
    if (!banner) return;

    const base = (showingOnlyRecentlyAdded && recentlyAddedKhataIds.size > 0)
        ? billData.filter(b => recentlyAddedKhataIds.has(b.id))
        : getMouzaScopedManagementBills();
    const info = dupeInfo || getExtractorDuplicatePersonInfo(base);
    const active = showingOnlyMgmtDuplicates && info.rowCount > 0;
    banner.classList.toggle('d-none', !active);
    banner.classList.toggle('d-flex', active);

    const isUrdu = (selectedPatwariLang === 'urdu');
    if (active && textEl) {
        textEl.innerText = isUrdu
            ? `🔁 ڈپلیکیٹ فلٹر فعال: ${info.rowCount.toLocaleString()} ریکارڈز (${info.groupCount.toLocaleString()} افراد — نام، ولدیت اور قوم یکساں)`
            : `🔁 Duplicates Filter Active: ${info.rowCount.toLocaleString()} records (${info.groupCount.toLocaleString()} people with same Name, Father & Qaum)`;
    }
    if (clearBtn) {
        clearBtn.innerText = isUrdu ? 'تمام ریکارڈز دکھائیں' : 'Show All Records';
    }
}

function toggleMgmtDuplicatesFilter() {
    const base = (showingOnlyRecentlyAdded && recentlyAddedKhataIds.size > 0)
        ? billData.filter(b => recentlyAddedKhataIds.has(b.id))
        : getMouzaScopedManagementBills();
    const info = getExtractorDuplicatePersonInfo(base);
    if (!showingOnlyMgmtDuplicates && info.rowCount === 0) return;

    showingOnlyMgmtDuplicates = !showingOnlyMgmtDuplicates;
    mgmtDisplayLimit = showingOnlyMgmtDuplicates
        ? Math.max(DEFAULT_TABLE_LIMIT, info.rowCount)
        : DEFAULT_TABLE_LIMIT;
    renderManagementTable(getFilteredManagementBills(), showingOnlyMgmtDuplicates);
}

function clearMgmtDuplicatesFilter() {
    if (!showingOnlyMgmtDuplicates) return;
    showingOnlyMgmtDuplicates = false;
    mgmtDisplayLimit = DEFAULT_TABLE_LIMIT;
    renderManagementTable(getFilteredManagementBills());
}

function getFilteredManagementBills() {
    const mSearchInput = document.getElementById('mSearchInput');
    const mStatusFilter = document.getElementById('mStatusFilter');
    const term = (mSearchInput ? mSearchInput.value : '').toLowerCase().trim();
    const stat = mStatusFilter ? mStatusFilter.value : 'all';

    if (showingOnlyRecentlyAdded && recentlyAddedKhataIds.size === 0) {
        showingOnlyRecentlyAdded = false;
    }

    let baseList = showingOnlyRecentlyAdded
        ? billData.filter(b => recentlyAddedKhataIds.has(b.id))
        : getMouzaScopedManagementBills();

    if (showingOnlyMgmtDuplicates) {
        const dupeInfo = getExtractorDuplicatePersonInfo(baseList);
        if (dupeInfo.rowCount === 0) {
            showingOnlyMgmtDuplicates = false;
        } else {
            const dupRows = baseList.filter(b => dupeInfo.duplicateBills.has(b));
            const orderMap = new Map();
            let nextOrder = 0;
            dupRows.forEach(b => {
                const pk = dupeInfo.personKeyByBill.get(b) || '';
                if (!orderMap.has(pk)) orderMap.set(pk, nextOrder++);
            });
            baseList = dupRows.slice().sort((a, b) => {
                const oa = orderMap.get(dupeInfo.personKeyByBill.get(a) || '') ?? 0;
                const ob = orderMap.get(dupeInfo.personKeyByBill.get(b) || '') ?? 0;
                return oa - ob;
            });
        }
    }

    return baseList.filter(b => {
        const st = (b.status || 'UNPAID').toLowerCase();
        const matchesStat = (stat === 'all' || st === stat);
        if (!matchesStat) return false;
        if (!term) return true;
        return (
            (b.name && b.name.toLowerCase().includes(term)) ||
            (b.name && getCachedUrduOnly(b.name).toLowerCase().includes(term)) ||
            (b.father && b.father.toLowerCase().includes(term)) ||
            (b.father && getCachedUrduOnly(b.father).toLowerCase().includes(term)) ||
            (b.qaum && b.qaum.toLowerCase().includes(term)) ||
            (b.qaum && getCachedUrduOnly(b.qaum).toLowerCase().includes(term)) ||
            (b.psid && String(b.psid).toLowerCase().includes(term)) ||
            (b.khata && String(b.khata).toLowerCase().includes(term)) ||
            (b.mouza && String(b.mouza).toLowerCase().includes(term)) ||
            (b.mouza && getCachedUrduOnly(b.mouza).toLowerCase().includes(term))
        );
    });
}

function purgeLegacyGlobalStorage() {
    [
        'abiana_master_data',
        'abiana_master_mouzas',
        'abiana_patwar_circles',
        'abiana_patwar_mappings',
        'abiana_urdu_overrides',
        'abiana_report_remissions',
        'abiana_deleted_circles',
        'abiana_deleted_mappings'
    ].forEach(k => {
        try { localStorage.removeItem(k); } catch (e) {}
    });
    try { sessionStorage.removeItem('abiana_cached_bills'); } catch (e) {}
}

function clearNonThemeUserStorage() {
    purgeLegacyGlobalStorage();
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

function unsubscribeBillsListener() {
    if (typeof billsUnsubscribe === 'function') {
        try { billsUnsubscribe(); } catch (e) {}
    }
    billsUnsubscribe = null;
}

function resetAppSessionState() {
    unsubscribeBillsListener();
    if (isManagementPage) {
        try { cleanupWasilBakiModule(); } catch (e) {}
    }
    urduTranslationGen++;
    urduTranslationInFlight = false;
    urduTranslationCache = {};
    packDocsStore = {};
    initialCloudBillsLoaded = false;
    isCloudWriteInProgress = false;
    lastAutoPdfSyncUid = null;
    cloudBillData = [];
    pendingUploadMeta = null;
    billData = [];
    historyStack = [];
    redoStack = [];
    mMismatchList = [];
    selectedExtractorMouza = 'all';
    selectedManagementMouza = 'all';
    extractorDisplayLimit = DEFAULT_TABLE_LIMIT;
    mgmtDisplayLimit = DEFAULT_TABLE_LIMIT;
    updateResumeUploadBanner();
    populateMouzaDropdowns();
    renderCurrentPageTable([]);
    updateMismatchUI();
    updateUndoRedoButtons();
}

// Column definitions for Extractor table (SR, Consumer Name, Father Name, Qaum, PSID, Khata, Within, After, Area, Action, View Bill)
const columns = [
    { id: 'name', label: 'Consumer Name', urduLabel: 'نام کھاتہ دار', index: 2, visible: true },
    { id: 'father', label: 'Father Name', urduLabel: 'ولدیت', index: 3, visible: true },
    { id: 'qaum', label: 'Qaum', urduLabel: 'قوم', index: 4, visible: (localStorage.getItem('abiana_show_qaum_col') === 'true') },
    { id: 'psid', label: 'PSID', urduLabel: 'PSID نمبر', index: 5, visible: true },
    { id: 'khata', label: 'Khata', urduLabel: 'کھاتہ نمبر', index: 6, visible: true },
    { id: 'amount', label: 'Within', urduLabel: 'مقررہ تاریخ تک', index: 7, visible: true },
    { id: 'late', label: 'After', urduLabel: 'بعد از تاریخ', index: 8, visible: true },
    { id: 'area', label: 'Area', urduLabel: 'رقبہ', index: 9, visible: (localStorage.getItem('abiana_show_area_col') === 'true') }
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

function setQaumColumnVisible(show) {
    const isVisible = !!show;
    const qaumCol = columns.find(c => c.id === 'qaum');
    if (qaumCol) qaumCol.visible = isVisible;
    try { localStorage.setItem('abiana_show_qaum_col', isVisible ? 'true' : 'false'); } catch (e) {}

    const topChk = document.getElementById('topToggleQaumCol');
    if (topChk) topChk.checked = isVisible;
    const sideChk = document.getElementById('chk_qaum');
    if (sideChk) sideChk.checked = isVisible;

    applyColumnVisibility();
}

let isExtractorPage = false;
let isManagementPage = false;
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
    if (reportHeader) {
        reportHeader.setAttribute('dir', isUrdu ? 'rtl' : 'ltr');
    }

    const tableHeadRow = document.getElementById('tableHeadRow');
    if (tableHeadRow) {
        const ths = tableHeadRow.querySelectorAll('th');
        const extLabels = isUrdu
            ? ['نمبر شمار', 'نام کھاتہ دار', 'ولدیت', 'قوم', 'PSID نمبر', 'کھاتہ نمبر', 'مقررہ تاریخ تک', 'بعد از تاریخ', 'رقبہ', 'اسٹیٹس / ایکشن', 'بل دیکھیں']
            : ['SR', 'Consumer Name', 'Father Name', 'Qaum', 'PSID Number', 'Khata No', 'Within Due', 'After Due', 'Area', 'Action', 'View Bill'];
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
    if (mReportHeader) {
        mReportHeader.setAttribute('dir', isUrdu ? 'rtl' : 'ltr');
    }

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

    const qaumCol = columns.find(c => c.id === 'qaum');
    const topQaumChk = document.getElementById('topToggleQaumCol');
    const topQaumLbl = document.getElementById('topToggleQaumLabel');
    if (topQaumLbl) topQaumLbl.innerText = isUrdu ? 'قوم' : 'Qaum';
    if (topQaumChk) {
        topQaumChk.checked = !!(qaumCol && qaumCol.visible);
        if (!topQaumChk.dataset.bound) {
            topQaumChk.dataset.bound = '1';
            topQaumChk.onchange = (e) => setQaumColumnVisible(e.target.checked);
        }
    }
    applyColumnVisibility();
    updateDashboard();
    updateManagementDashboard();
}

// ==========================================================================
// LIFECYCLE INITIALIZATION
// ==========================================================================
document.addEventListener('DOMContentLoaded', () => {
    isExtractorPage = !!document.getElementById('dropZone') || !!document.getElementById('pdfInput');
    isManagementPage = !!document.getElementById('mExcelFile') || !!document.getElementById('mTableBody') || !!document.getElementById('managementTabs');

    initTheme();
    applyPatwariLanguageUI();
    setupSupportDonateSection();
    setupAuth();

    if (isExtractorPage) {
        setupExtractorPage();
    }

    if (isManagementPage) {
        setupManagementPage();
        const cachedRole = localStorage.getItem('abiana_user_role') || 'wasil_baki';
        if (cachedRole === 'wasil_baki') {
            initWasilBakiModule(db, currentUser ? currentUser.uid : null);
        }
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
let interactiveAuthInProgress = false;
let midnightAutoSignOutTimer = null;
let midnightCheckIntervalStarted = false;
const INACTIVITY_TIMEOUT_MS = 60 * 60 * 1000;
let inactivityWatchStarted = false;
let lastActivityWriteTs = 0;

function getLocalDateKey(d = new Date()) {
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function touchUserActivityTimestamp(force = false) {
    if (localStorage.getItem('abiana_logged_in') !== 'true' && !currentUser) return;
    const now = Date.now();
    if (!force && (now - lastActivityWriteTs) < 15000) return;
    lastActivityWriteTs = now;
    try { localStorage.setItem('abiana_last_activity_ts', String(now)); } catch (e) {}
}

function isDailySessionExpired() {
    if (localStorage.getItem('abiana_daily_signout_notice') === '1') return true;
    const loginDate = localStorage.getItem('abiana_login_date');
    return Boolean(loginDate && loginDate !== getLocalDateKey());
}

function isInactivitySessionExpired() {
    if (localStorage.getItem('abiana_inactivity_signout_notice') === '1') return true;
    const lastTs = Number(localStorage.getItem('abiana_last_activity_ts') || '0');
    return Boolean(lastTs > 0 && (Date.now() - lastTs) >= INACTIVITY_TIMEOUT_MS);
}

function showDailySignOutNoticeIfNeeded() {
    if (localStorage.getItem('abiana_inactivity_signout_notice') === '1') {
        localStorage.removeItem('abiana_inactivity_signout_notice');
        showAuthAlert("⏰ 1 گھنٹے تک ویب سائٹ استعمال نہ کرنے کی وجہ سے آٹو لاگ آؤٹ ہو گیا ہے — براہ کرم اپنا ای میل اور پاس ورڈ درج کر کے دوبارہ Sign In کریں۔", "warning");
        return;
    }
    if (localStorage.getItem('abiana_daily_signout_notice') === '1') {
        localStorage.removeItem('abiana_daily_signout_notice');
        showAuthAlert("🌙 روزانہ رات 12 بجے آٹو سائن آؤٹ ہو گیا ہے — براہ کرم آج کے کام کے لیے دوبارہ لاگ ان کریں۔", "warning");
    }
}

async function performAutoSignOut(noticeType = 'daily') {
    activeUid = null;
    currentUser = null;
    resetAppSessionState();
    clearNonThemeUserStorage();
    localStorage.removeItem('abiana_logged_in');
    localStorage.removeItem('abiana_user_email');
    localStorage.removeItem('abiana_user_role');
    localStorage.removeItem('abiana_user_uid');
    localStorage.removeItem('abiana_login_date');
    localStorage.removeItem('abiana_last_activity_ts');
    if (noticeType === 'inactivity') {
        localStorage.removeItem('abiana_daily_signout_notice');
        localStorage.setItem('abiana_inactivity_signout_notice', '1');
    } else {
        localStorage.removeItem('abiana_inactivity_signout_notice');
        localStorage.setItem('abiana_daily_signout_notice', '1');
    }
    document.documentElement.classList.remove('auth-logged-in');
    document.documentElement.classList.add('auth-logged-out');
    applyRoleUI('patwari');
    try {
        await signOut(auth);
    } catch (e) {}
    if (isManagementPage || (window.location.pathname !== '/' && window.location.pathname !== '' && !window.location.pathname.endsWith('/index.html'))) {
        window.location.replace('/');
    } else {
        showDailySignOutNoticeIfNeeded();
    }
}

async function performDailyAutoSignOut() {
    return performAutoSignOut('daily');
}

function setupInactivityAutoLogout() {
    if (inactivityWatchStarted) return;
    inactivityWatchStarted = true;

    const recordActivity = () => {
        if (interactiveAuthInProgress) return;
        if (localStorage.getItem('abiana_logged_in') !== 'true' && !currentUser) return;
        if (isInactivitySessionExpired()) {
            performAutoSignOut('inactivity');
            return;
        }
        touchUserActivityTimestamp(false);
    };

    ['pointerdown', 'keydown', 'mousemove', 'scroll', 'touchstart'].forEach(evt => {
        window.addEventListener(evt, recordActivity, { passive: true });
    });

    const checkInactivity = () => {
        if (interactiveAuthInProgress) return;
        if ((localStorage.getItem('abiana_logged_in') === 'true' || currentUser) && isInactivitySessionExpired()) {
            performAutoSignOut('inactivity');
        }
    };
    setInterval(checkInactivity, 30000);
    window.addEventListener('focus', checkInactivity);
    document.addEventListener('visibilitychange', () => {
        if (!document.hidden) checkInactivity();
    });
}

function scheduleDailyMidnightSignOut() {
    if (midnightAutoSignOutTimer) {
        clearTimeout(midnightAutoSignOutTimer);
        midnightAutoSignOutTimer = null;
    }
    const now = new Date();
    const nextMidnight = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1, 0, 0, 1, 0);
    const delayMs = Math.max(1000, nextMidnight.getTime() - now.getTime());
    midnightAutoSignOutTimer = setTimeout(() => {
        if (localStorage.getItem('abiana_logged_in') === 'true' || currentUser) {
            performDailyAutoSignOut();
        } else {
            scheduleDailyMidnightSignOut();
        }
    }, delayMs);

    if (!midnightCheckIntervalStarted) {
        midnightCheckIntervalStarted = true;
        const checkIfCrossedMidnight = () => {
            if (interactiveAuthInProgress) return;
            if ((localStorage.getItem('abiana_logged_in') === 'true' || currentUser) && isDailySessionExpired()) {
                performDailyAutoSignOut();
            }
        };
        setInterval(checkIfCrossedMidnight, 30000);
        window.addEventListener('focus', checkIfCrossedMidnight);
        document.addEventListener('visibilitychange', () => {
            if (!document.hidden) checkIfCrossedMidnight();
        });
    }
}

function setupAuth() {
    purgeLegacyGlobalStorage();

    if (localStorage.getItem('abiana_logged_in') === 'true' && isDailySessionExpired()) {
        localStorage.removeItem('abiana_logged_in');
        localStorage.removeItem('abiana_user_email');
        localStorage.removeItem('abiana_user_role');
        localStorage.removeItem('abiana_user_uid');
        localStorage.removeItem('abiana_login_date');
        localStorage.removeItem('abiana_last_activity_ts');
        localStorage.setItem('abiana_daily_signout_notice', '1');
    } else if (localStorage.getItem('abiana_logged_in') === 'true' && isInactivitySessionExpired()) {
        localStorage.removeItem('abiana_logged_in');
        localStorage.removeItem('abiana_user_email');
        localStorage.removeItem('abiana_user_role');
        localStorage.removeItem('abiana_user_uid');
        localStorage.removeItem('abiana_login_date');
        localStorage.removeItem('abiana_last_activity_ts');
        localStorage.setItem('abiana_inactivity_signout_notice', '1');
    }

    // Fast Instant Local Session Hydration (strictly scoped by cached UID)
    const isLocalLoggedIn = localStorage.getItem('abiana_logged_in') === 'true';
    const cachedEmail = localStorage.getItem('abiana_user_email');
    const cachedUid = localStorage.getItem('abiana_user_uid');
    const cachedRole = localStorage.getItem('abiana_user_role') || (document.getElementById('mAuthForm') ? 'wasil_baki' : 'patwari');

    // Apply role UI immediately
    applyRoleUI(cachedRole);
    scheduleDailyMidnightSignOut();
    setupInactivityAutoLogout();
    if (!isLocalLoggedIn) {
        showDailySignOutNoticeIfNeeded();
    } else {
        touchUserActivityTimestamp(true);
    }

    if (isLocalLoggedIn && cachedUid) {
        activeUid = cachedUid;
        loadUserUrduCache(cachedUid);
        document.documentElement.classList.add('auth-logged-in');
        document.documentElement.classList.remove('auth-logged-out');
        if (cachedEmail) {
            document.querySelectorAll('#userEmailDisplay, #mUserEmailDisplay').forEach(el => {
                el.innerText = `👤 ${cachedEmail}`;
                el.classList.remove('d-none');
            });
            document.querySelectorAll('#btnLogout, #mBtnLogout').forEach(btn => {
                btn.classList.remove('d-none');
            });
        }
        const cacheKey = getUserBillsCacheKey(cachedUid);
        const cachedBills = cacheKey ? sessionStorage.getItem(cacheKey) : null;
        if (cachedBills) {
            try {
                cloudBillData = JSON.parse(cachedBills) || [];
                rebuildMergedBillData();
                populateMouzaDropdowns();
                renderCurrentPageTable(billData);
                if (selectedPatwariLang === 'urdu') translatePatwariNamesInBackground();
            } catch (e) {}
        }
        getPendingUploadFromVault(cachedUid).then((pending) => {
            if (activeUid !== cachedUid || !pending || !Array.isArray(pending.bills) || pending.bills.length === 0) return;
            pendingUploadMeta = pending;
            rebuildMergedBillData();
            populateMouzaDropdowns();
            renderCurrentPageTable(billData);
            if (selectedPatwariLang === 'urdu') translatePatwariNamesInBackground();
        }).catch(() => {});
    } else {
        document.documentElement.classList.remove('auth-logged-in');
        document.documentElement.classList.add('auth-logged-out');
    }

    // Role radio button listeners
    document.querySelectorAll('input[name="authRole"], input[name="mAuthRole"]').forEach(radio => {
        radio.addEventListener('change', (e) => {
            const role = e.target.value;
            localStorage.setItem('abiana_user_role', role);
            applyRoleUI(role);
        });
    });

    // Extractor or Management tab elements
    const tabLogin = document.getElementById('tabLogin') || document.getElementById('mTabLogin');
    const tabSignup = document.getElementById('tabSignup') || document.getElementById('mTabSignup');
    const authForm = document.getElementById('authForm') || document.getElementById('mAuthForm');
    const authEmail = document.getElementById('authEmail') || document.getElementById('mAuthEmail');
    const authPassword = document.getElementById('authPassword') || document.getElementById('mAuthPassword');
    const btnAuthSubmit = document.getElementById('btnAuthSubmit') || document.getElementById('mBtnAuthSubmit');
    const togglePasswordBtn = document.getElementById('togglePasswordBtn') || document.getElementById('mTogglePassword');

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

            // Get selected role from active radio
            const roleRadio = document.querySelector('input[name="authRole"]:checked') || document.querySelector('input[name="mAuthRole"]:checked');
            let selectedRole = roleRadio ? roleRadio.value : (localStorage.getItem('abiana_user_role') || 'patwari');

            if (!email || !password) {
                showAuthAlert("براہ کرم ای میل اور پاس ورڈ درج کریں / Enter email and password", "danger");
                return;
            }

            setAuthLoading(true);
            hideAuthAlert();

            try {
                interactiveAuthInProgress = true;
                resetAppSessionState();
                clearNonThemeUserStorage();
                localStorage.removeItem('abiana_daily_signout_notice');
                localStorage.removeItem('abiana_inactivity_signout_notice');
                localStorage.setItem('abiana_login_date', getLocalDateKey());
                localStorage.setItem('abiana_last_activity_ts', String(Date.now()));

                let userCred;
                if (authMode === 'login') {
                    userCred = await signInWithEmailAndPassword(auth, email, password);
                    try {
                        const profileSnap = await getDoc(doc(db, "users", userCred.user.uid, "profile", "account"));
                        if (profileSnap.exists() && profileSnap.data().role) {
                            selectedRole = profileSnap.data().role;
                        } else {
                            const legacyUserSnap = await getDoc(doc(db, "users", userCred.user.uid));
                            if (legacyUserSnap.exists() && legacyUserSnap.data().role) {
                                selectedRole = legacyUserSnap.data().role;
                            }
                            await setDoc(doc(db, "users", userCred.user.uid, "profile", "account"), {
                                email: email,
                                role: selectedRole,
                                updatedAt: new Date().toISOString()
                            }, { merge: true });
                        }
                    } catch(err) {
                        console.warn("Could not query user profile doc:", err);
                    }
                } else {
                    userCred = await createUserWithEmailAndPassword(auth, email, password);
                    try {
                        await setDoc(doc(db, "users", userCred.user.uid, "profile", "account"), {
                            email: email,
                            role: selectedRole,
                            createdAt: new Date().toISOString(),
                            updatedAt: new Date().toISOString()
                        }, { merge: true });
                    } catch(err) {
                        console.warn("Could not create user profile:", err);
                    }
                }

                if (userCred && userCred.user) {
                    activeUid = userCred.user.uid;
                    currentUser = userCred.user;
                    localStorage.setItem('abiana_logged_in', 'true');
                    localStorage.setItem('abiana_login_date', getLocalDateKey());
                    localStorage.setItem('abiana_last_activity_ts', String(Date.now()));
                    localStorage.removeItem('abiana_daily_signout_notice');
                    localStorage.removeItem('abiana_inactivity_signout_notice');
                    localStorage.setItem('abiana_user_email', userCred.user.email);
                    localStorage.setItem('abiana_user_role', selectedRole);
                    localStorage.setItem('abiana_user_uid', userCred.user.uid);
                    document.documentElement.classList.add('auth-logged-in');
                    document.documentElement.classList.remove('auth-logged-out');
                    scheduleDailyMidnightSignOut();

                    applyRoleUI(selectedRole);

                    if (isManagementPage && selectedRole === 'wasil_baki') {
                        initWasilBakiModule(db, userCred.user.uid);
                    }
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
                interactiveAuthInProgress = false;
                setAuthLoading(false);
            }
        };
    }

    // Forgot Password Modal Handlers
    const forgotPwdBtn = document.getElementById('btnForgotPassword') || document.getElementById('mBtnForgotPassword');
    const fpModalEl = document.getElementById('forgotPasswordModal');
    const fpEmailInput = document.getElementById('fpEmailInput');
    const fpModalAlert = document.getElementById('fpModalAlert');
    const fpBtnSendReset = document.getElementById('fpBtnSendEmailReset');

    if (forgotPwdBtn && fpModalEl) {
        forgotPwdBtn.onclick = () => {
            if (fpModalAlert) fpModalAlert.classList.add('d-none');
            if (fpEmailInput && authEmail && authEmail.value.trim()) {
                fpEmailInput.value = authEmail.value.trim();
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

    const logoutBtns = document.querySelectorAll('#btnLogout, #mBtnLogout');
    logoutBtns.forEach(btn => {
        btn.onclick = async () => {
            if (confirm("کیا آپ لاگ آؤٹ کرنا چاہتے ہیں؟ / Do you want to sign out?")) {
                activeUid = null;
                currentUser = null;
                resetAppSessionState();
                clearNonThemeUserStorage();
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
                applyRoleUI('patwari');
                try {
                    await signOut(auth);
                } catch(e) {}
                if (window.location.pathname !== '/' && window.location.pathname !== '') {
                    window.location.replace('/');
                }
            }
        };
    });

    // Observer for session (Strict Per-Account Listener Isolation)
    onAuthStateChanged(auth, async (user) => {
        const userEmailDisplays = document.querySelectorAll('#userEmailDisplay, #mUserEmailDisplay');
        const activeLogoutBtns = document.querySelectorAll('#btnLogout, #mBtnLogout');

        if (user) {
            if (!interactiveAuthInProgress && isDailySessionExpired()) {
                await performDailyAutoSignOut();
                return;
            }
            if (!interactiveAuthInProgress && isInactivitySessionExpired()) {
                await performAutoSignOut('inactivity');
                return;
            }
            if (activeUid && activeUid !== user.uid) {
                resetAppSessionState();
                clearNonThemeUserStorage();
            }
            activeUid = user.uid;
            currentUser = user;
            loadUserUrduCache(user.uid);
            localStorage.setItem('abiana_logged_in', 'true');
            if (!localStorage.getItem('abiana_login_date')) {
                localStorage.setItem('abiana_login_date', getLocalDateKey());
            }
            if (!localStorage.getItem('abiana_last_activity_ts')) {
                localStorage.setItem('abiana_last_activity_ts', String(Date.now()));
            }
            localStorage.setItem('abiana_user_email', user.email);
            localStorage.setItem('abiana_user_uid', user.uid);
            scheduleDailyMidnightSignOut();
            touchUserActivityTimestamp(true);
            document.documentElement.classList.add('auth-logged-in');
            document.documentElement.classList.remove('auth-logged-out');

            userEmailDisplays.forEach(el => {
                el.innerText = `👤 ${user.email}`;
                el.classList.remove('d-none');
            });
            activeLogoutBtns.forEach(btn => btn.classList.remove('d-none'));

            // Fetch and enforce user role from users/{uid}/profile/account
            let role = localStorage.getItem('abiana_user_role') || 'patwari';
            try {
                const profileSnap = await getDoc(doc(db, "users", user.uid, "profile", "account"));
                if (profileSnap.exists() && profileSnap.data().role) {
                    role = profileSnap.data().role;
                } else {
                    const legacySnap = await getDoc(doc(db, "users", user.uid));
                    if (legacySnap.exists() && legacySnap.data().role) {
                        role = legacySnap.data().role;
                    }
                    await setDoc(doc(db, "users", user.uid, "profile", "account"), {
                        email: user.email,
                        role: role,
                        createdAt: new Date().toISOString(),
                        updatedAt: new Date().toISOString()
                    }, { merge: true });
                }
            } catch(e) {
                console.warn("User role fetch error:", e);
            }

            localStorage.setItem('abiana_user_role', role);
            applyRoleUI(role);

            // If on management page and user is Wasil Baki, initialize module with user.uid
            if (isManagementPage && role === 'wasil_baki') {
                try {
                    await initWasilBakiModule(db, user.uid);
                } catch(e) {
                    console.warn("Wasil Baki module error:", e);
                }
            }

            setCloudStatus("Cloud Synced 🟢");
            loadBillsFromFirestore(user.uid);
        } else {
            activeUid = null;
            currentUser = null;
            resetAppSessionState();
            clearNonThemeUserStorage();

            localStorage.removeItem('abiana_logged_in');
            localStorage.removeItem('abiana_user_email');
            localStorage.removeItem('abiana_user_role');
            localStorage.removeItem('abiana_user_uid');
            document.documentElement.classList.remove('auth-logged-in');
            document.documentElement.classList.add('auth-logged-out');

            activeLogoutBtns.forEach(btn => btn.classList.add('d-none'));
            userEmailDisplays.forEach(el => {
                el.innerText = '';
                el.classList.add('d-none');
            });

            applyRoleUI('patwari');
            if (isManagementPage || (window.location.pathname !== '/' && window.location.pathname !== '' && !window.location.pathname.endsWith('/index.html'))) {
                window.location.replace('/');
            }
        }
    });
}

function applyRoleUI(role) {
    const isWasilBaki = (role === 'wasil_baki');

    // If user is authenticated as Wasil Baki on Patwari pages, redirect to dedicated Wasil Baki portal
    const isLocalLoggedIn = localStorage.getItem('abiana_logged_in') === 'true';
    if (isWasilBaki && isLocalLoggedIn && !window.location.pathname.includes('wasil_baki')) {
        window.location.replace('wasil_baki.html');
        return;
    }

    // 1. Sync Role Radio buttons
    const rolePatwariRadio = document.getElementById('rolePatwari');
    const roleWasilBakiRadio = document.getElementById('roleWasilBaki');
    if (rolePatwariRadio && roleWasilBakiRadio) {
        if (isWasilBaki) roleWasilBakiRadio.checked = true;
        else rolePatwariRadio.checked = true;
    }

    const mRolePatwariRadio = document.getElementById('mRolePatwari');
    const mRoleWasilBakiRadio = document.getElementById('mRoleWasilBaki');
    if (mRolePatwariRadio && mRoleWasilBakiRadio) {
        if (isWasilBaki) mRoleWasilBakiRadio.checked = true;
        else mRolePatwariRadio.checked = true;
    }

    // 2. Role Badges in Navbar
    const userRoleBadge = document.getElementById('userRoleBadge');
    if (userRoleBadge) {
        userRoleBadge.className = isWasilBaki ? 'badge bg-warning text-dark fw-bold px-2 py-1' : 'badge bg-success text-white fw-bold px-2 py-1';
        userRoleBadge.innerHTML = isWasilBaki ? '👑 واصل باقی نویس' : '🌾 پٹواری';
        userRoleBadge.classList.remove('d-none');
    }

    const mUserRoleBadge = document.getElementById('mUserRoleBadge');
    if (mUserRoleBadge) {
        mUserRoleBadge.className = isWasilBaki ? 'badge bg-warning text-dark fw-bold px-2 py-1' : 'badge bg-success text-white fw-bold px-2 py-1';
        mUserRoleBadge.innerHTML = isWasilBaki ? '👑 واصل باقی نویس' : '🌾 پٹواری';
        mUserRoleBadge.classList.remove('d-none');
    }

    // 3. Extractor page protection (index.html)
    // Wasil Baki Nawees has NO access to PDF extractor
    const wasilBakiNotice = document.getElementById('wasilBakiNotice');
    const extractorWorkspaceRow = document.getElementById('extractorWorkspaceRow');
    const navLinkExtractor = document.getElementById('navLinkExtractor');

    if (wasilBakiNotice && extractorWorkspaceRow) {
        if (isWasilBaki) {
            wasilBakiNotice.classList.remove('d-none');
            extractorWorkspaceRow.classList.add('d-none');
            if (navLinkExtractor) navLinkExtractor.classList.add('d-none');
        } else {
            wasilBakiNotice.classList.add('d-none');
            extractorWorkspaceRow.classList.remove('d-none');
            if (navLinkExtractor) navLinkExtractor.classList.remove('d-none');
        }
    }

    // 4. Management page navigation link
    const mNavLinkExtractor = document.getElementById('mNavLinkExtractor');
    if (mNavLinkExtractor) {
        if (isWasilBaki) {
            mNavLinkExtractor.classList.add('d-none');
        } else {
            mNavLinkExtractor.classList.remove('d-none');
        }
    }

    // 5. Toggle Wasil Baki specific tabs and panes in Management page
    document.querySelectorAll('.wasil-baki-only').forEach(el => {
        if (isWasilBaki) {
            el.classList.remove('d-none');
        } else {
            el.classList.add('d-none');
        }
    });

    // If Patwari on management.html, ensure first tab is active
    if (!isWasilBaki) {
        const tabStatus = document.getElementById('tab-status-sync');
        if (tabStatus && window.bootstrap && window.bootstrap.Tab) {
            const bTab = new bootstrap.Tab(tabStatus);
            bTab.show();
        }
    }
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
function toFirestoreValue(val) {
    if (val === null || val === undefined) return { nullValue: null };
    if (typeof val === 'boolean') return { booleanValue: val };
    if (typeof val === 'number') {
        return Number.isInteger(val) ? { integerValue: String(val) } : { doubleValue: val };
    }
    if (typeof val === 'string') return { stringValue: val };
    if (Array.isArray(val)) {
        return { arrayValue: { values: val.map(toFirestoreValue) } };
    }
    if (typeof val === 'object') {
        const fields = {};
        Object.keys(val).forEach(k => {
            fields[k] = toFirestoreValue(val[k]);
        });
        return { mapValue: { fields } };
    }
    return { stringValue: String(val) };
}

function toFirestoreFields(obj) {
    const fields = {};
    Object.keys(obj).forEach(k => {
        fields[k] = toFirestoreValue(obj[k]);
    });
    return fields;
}

async function writeFirestoreCollectionDocFast(uid, collectionName, docId, payload, timeoutMs = 12000) {
    if (!currentUser) throw new Error("User signed out");
    const url = `https://firestore.googleapis.com/v1/projects/${firebaseConfig.projectId}/databases/(default)/documents/users/${encodeURIComponent(uid)}/${encodeURIComponent(collectionName)}/${encodeURIComponent(docId)}`;

    const attemptRest = async (forceRefresh = false) => {
        const token = await currentUser.getIdToken(forceRefresh);
        const controller = new AbortController();
        const timer = setTimeout(() => controller.abort(), timeoutMs);
        try {
            const res = await fetch(url, {
                method: 'PATCH',
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({ fields: toFirestoreFields(payload) }),
                signal: controller.signal
            });
            if (res.status === 401 && !forceRefresh) {
                clearTimeout(timer);
                return attemptRest(true);
            }
            if (!res.ok) {
                const errTxt = await res.text().catch(() => '');
                throw new Error(`HTTP ${res.status} ${errTxt.slice(0, 120)}`);
            }
            return true;
        } finally {
            clearTimeout(timer);
        }
    };

    try {
        return await attemptRest(false);
    } catch (restErr) {
        // Fallback once to SDK setDoc with strict timeout so it never hangs forever
        const docRef = doc(db, "users", uid, collectionName, docId);
        await Promise.race([
            setDoc(docRef, payload),
            new Promise((_, reject) => setTimeout(() => reject(restErr || new Error("Cloud write timeout")), timeoutMs))
        ]);
        return true;
    }
}

async function writeFirestoreDocFast(uid, docId, payload, timeoutMs = 12000) {
    return writeFirestoreCollectionDocFast(uid, "abiana_bills", docId, payload, timeoutMs);
}

function getPdfCloudContext(uid) {
    const targetUid = uid || (currentUser && currentUser.uid) || activeUid;
    if (!targetUid || !db) return null;
    return {
        uid: targetUid,
        db,
        collection,
        doc,
        getDoc,
        getDocs,
        setDoc,
        deleteDoc,
        writeDocFast: (col, id, payload, ms) => writeFirestoreCollectionDocFast(targetUid, col, id, payload, ms)
    };
}

function getMouzaAliases(mouza) {
    const raw = String(mouza || '').trim();
    if (!raw || raw === 'N/A') return [];
    const list = [raw];
    try {
        const cached = getCachedUrduOnly(raw);
        if (cached) list.push(cached);
        const fb = fallbackToUrduName(raw);
        if (fb) list.push(fb);
    } catch (e) {}
    return Array.from(new Set(list.filter(Boolean)));
}

let lastAutoPdfSyncUid = null;
function triggerBackgroundLocalPdfSync(uid) {
    if (!uid || !currentUser || currentUser.uid !== uid) return;
    if (lastAutoPdfSyncUid === uid) return;
    lastAutoPdfSyncUid = uid;
    setTimeout(() => {
        if (activeUid !== uid || !currentUser) return;
        const ctx = getPdfCloudContext(uid);
        if (ctx) {
            syncUnsyncedLocalPdfsToCloud(ctx).catch(() => {});
        }
    }, 1500);
}

async function hydratePendingUploadForUser(uid) {
    if (!uid) return;
    try {
        const pending = await getPendingUploadFromVault(uid);
        if (activeUid !== uid) return;
        pendingUploadMeta = (pending && Array.isArray(pending.bills) && pending.bills.length > 0) ? pending : null;
        rebuildMergedBillData();
        populateMouzaDropdowns();
        renderCurrentPageTable(billData);
    } catch (e) {}
}

function loadBillsFromFirestore(uid) {
    if (!uid) return;
    unsubscribeBillsListener();
    initialCloudBillsLoaded = false;
    setCloudStatus("Fetching Cloud Data...");
    hydratePendingUploadForUser(uid);

    const colRef = collection(db, "users", uid, "abiana_bills");
    billsUnsubscribe = onSnapshot(colRef, async (querySnapshot) => {
        if (activeUid !== uid) return;
        if (isCloudWriteInProgress) return;

        const nextCloud = [];
        const nextPackStore = {};
        querySnapshot.forEach((docSnap) => {
            const data = docSnap.data();
            if (data && data.__pack === true && Array.isArray(data.bills)) {
                nextPackStore[docSnap.id] = {
                    mouza: data.mouza || '',
                    bills: data.bills
                };
                for (let idx = 0; idx < data.bills.length; idx++) {
                    nextCloud.push({
                        ...data.bills[idx],
                        id: `${docSnap.id}::${idx}`,
                        _packDocId: docSnap.id,
                        _packIdx: idx
                    });
                }
            } else {
                nextCloud.push({
                    id: docSnap.id,
                    ...data
                });
            }
        });

        cloudBillData = nextCloud;
        packDocsStore = nextPackStore;
        initialCloudBillsLoaded = true;

        if (!pendingUploadMeta) {
            try {
                const pending = await getPendingUploadFromVault(uid);
                if (activeUid !== uid) return;
                if (pending && Array.isArray(pending.bills) && pending.bills.length > 0) {
                    pendingUploadMeta = pending;
                }
            } catch (e) {}
        }

        rebuildMergedBillData();
        recordHistorySnapshot();
        const cacheKey = getUserBillsCacheKey(uid);
        if (cacheKey) {
            try { sessionStorage.setItem(cacheKey, JSON.stringify(cloudBillData)); } catch (e) {}
        }
        populateMouzaDropdowns();
        renderCurrentPageTable(billData);
        if (selectedPatwariLang === 'urdu') {
            translatePatwariNamesInBackground();
        }
        setCloudStatus(pendingUploadMeta && pendingUploadMeta.remainingBills && pendingUploadMeta.remainingBills.length > 0
            ? "Upload Pending ⚠️"
            : "Cloud Synced 🟢");
        triggerBackgroundLocalPdfSync(uid);
    }, (err) => {
        console.error("Firestore Load Error:", err);
        setCloudStatus("Sync Error ⚠️");
    });
}

async function fetchExistingPsidSetFromCloud(uid) {
    const set = buildExistingPsidSet();
    if (initialCloudBillsLoaded || !uid) return set;

    try {
        const snap = await getDocs(collection(db, "users", uid, "abiana_bills"));
        snap.forEach((docSnap) => {
            const d = docSnap.data();
            if (d && d.__pack === true && Array.isArray(d.bills)) {
                d.bills.forEach(b => {
                    const k = normalizePsidKey(b.psid);
                    if (k) set.add(k);
                });
            } else if (d) {
                const k = normalizePsidKey(d.psid);
                if (k) set.add(k);
            }
        });
    } catch (e) {
        console.warn("Cloud PSID precheck fallback:", e);
    }
    return set;
}

async function uploadBillPacketsToCloud(billsToUpload, uid, meta) {
    if (!billsToUpload || billsToUpload.length === 0 || !uid) return;

    const statusTextEl = document.getElementById('extractStatusText');
    const mainProgress = document.getElementById('mainProgress');
    const progressBar = mainProgress ? mainProgress.querySelector('.progress-bar') : null;
    const btnProcess = document.getElementById('btnProcess');
    const btnResume = document.getElementById('btnResumeUpload');

    isCloudWriteInProgress = true;
    updateResumeUploadBanner();
    if (btnProcess) btnProcess.disabled = true;
    if (btnResume) btnResume.disabled = true;
    if (mainProgress) mainProgress.classList.remove('d-none');

    const totalTarget = Number(meta && meta.totalCount) || billsToUpload.length;
    const baseDone = Math.max(0, totalTarget - billsToUpload.length);
    const startPct = Math.max(3, Math.round((baseDone / totalTarget) * 100));
    if (progressBar) progressBar.style.width = `${startPct}%`;
    if (statusTextEl) {
        statusTextEl.classList.remove('d-none');
        statusTextEl.innerText = `☁️ کلاؤڈ پر جا رہے ہیں: ${baseDone.toLocaleString()} / ${totalTarget.toLocaleString()} بل (${startPct}%)`;
    }
    setCloudStatus(`Saving ${billsToUpload.length.toLocaleString()} bills...`);

    const groupedByMouza = {};
    for (let i = 0; i < billsToUpload.length; i++) {
        const b = billsToUpload[i];
        const mKey = getBillMouza(b) || 'N/A';
        if (!groupedByMouza[mKey]) groupedByMouza[mKey] = [];
        groupedByMouza[mKey].push(b);
    }

    const packPayloads = [];
    const nowIso = new Date().toISOString();
    const batchUidPrefix = `pack_${Date.now().toString(36)}`;
    let pSeq = 0;

    Object.keys(groupedByMouza).forEach(mKey => {
        const list = groupedByMouza[mKey];
        for (let i = 0; i < list.length; i += PACK_BATCH_SIZE) {
            const slice = list.slice(i, i + PACK_BATCH_SIZE);
            const docId = `${batchUidPrefix}_${pSeq++}_${Math.random().toString(36).slice(2, 6)}`;
            packPayloads.push({
                docId,
                payload: {
                    __pack: true,
                    mouza: mKey,
                    count: slice.length,
                    bills: slice,
                    updatedAt: nowIso
                }
            });
        }
    });

    let savedThisRun = 0;
    let nextIdx = 0;
    let firstFatalErr = null;
    const UPLOAD_CONCURRENCY = Math.min(4, Math.max(1, packPayloads.length));

    const writePacketWithRetry = async (item) => {
        let lastErr = null;
        for (let attempt = 0; attempt < 2; attempt++) {
            if (firstFatalErr) throw firstFatalErr;
            try {
                await writeFirestoreDocFast(uid, item.docId, item.payload, 12000);
                return;
            } catch (err) {
                lastErr = err;
                await new Promise(r => setTimeout(r, 300));
            }
        }
        throw lastErr || new Error("Network timeout");
    };

    const worker = async () => {
        while (!firstFatalErr) {
            const idx = nextIdx++;
            if (idx >= packPayloads.length) break;
            const item = packPayloads[idx];
            try {
                await writePacketWithRetry(item);
            } catch (err) {
                if (!firstFatalErr) firstFatalErr = err;
                break;
            }

            // Record completed packet locally immediately so progress & dashboard update live
            packDocsStore[item.docId] = {
                mouza: item.payload.mouza,
                bills: item.payload.bills
            };
            for (let k = 0; k < item.payload.bills.length; k++) {
                cloudBillData.push({
                    ...item.payload.bills[k],
                    id: `${item.docId}::${k}`,
                    _packDocId: item.docId,
                    _packIdx: k
                });
            }
            savedThisRun += item.payload.count;

            const currentTotalDone = Math.min(totalTarget, baseDone + savedThisRun);
            const pct = Math.max(4, Math.min(100, Math.round((currentTotalDone / totalTarget) * 100)));
            if (progressBar) progressBar.style.width = `${pct}%`;
            if (statusTextEl) {
                statusTextEl.innerText = `☁️ کلاؤڈ پر محفوظ ہو گئے: ${currentTotalDone.toLocaleString()} / ${totalTarget.toLocaleString()} بل (${pct}%)`;
            }
            setCloudStatus(`Uploading ${currentTotalDone.toLocaleString()}/${totalTarget.toLocaleString()}...`);
        }
    };

    try {
        await Promise.all(Array.from({ length: UPLOAD_CONCURRENCY }, () => worker()));

        const firstMouza = getBillMouza(billsToUpload[0]) || (meta && meta.mouza);
        if (firstMouza) {
            selectedExtractorMouza = firstMouza;
            selectedManagementMouza = firstMouza;
            extractorDisplayLimit = DEFAULT_TABLE_LIMIT;
            mgmtDisplayLimit = DEFAULT_TABLE_LIMIT;
            const savedKey = getUserSelectedMouzaKey(uid);
            if (savedKey) {
                try { sessionStorage.setItem(savedKey, firstMouza); } catch (e) {}
            }
        }

        if (firstFatalErr) {
            throw firstFatalErr;
        }

        // 100% uploaded — clear pending queue from IndexedDB
        pendingUploadMeta = null;
        await clearPendingUploadFromVault(uid);
        isCloudWriteInProgress = false;
        rebuildMergedBillData();
        recordHistorySnapshot();
        const cacheKey = getUserBillsCacheKey(uid);
        if (cacheKey) {
            try { sessionStorage.setItem(cacheKey, JSON.stringify(cloudBillData)); } catch (e) {}
        }
        populateMouzaDropdowns();
        renderCurrentPageTable(billData);
        if (selectedPatwariLang === 'urdu') {
            translatePatwariNamesInBackground();
        }
        setCloudStatus("Cloud Synced 🟢");
        return { completed: true, savedThisRun, totalTarget };
    } catch (err) {
        console.warn("Cloud upload interrupted:", err);
        isCloudWriteInProgress = false;
        rebuildMergedBillData();
        populateMouzaDropdowns();
        renderCurrentPageTable(billData);
        const remLen = (pendingUploadMeta && pendingUploadMeta.remainingBills) ? pendingUploadMeta.remainingBills.length : 0;
        setCloudStatus(remLen > 0 ? "Upload Pending ⚠️" : "Error Saving ⚠️");
        return { completed: false, savedThisRun, remaining: remLen, error: err };
    } finally {
        isCloudWriteInProgress = false;
        if (btnProcess) btnProcess.disabled = false;
        if (btnResume) btnResume.disabled = false;
        if (mainProgress) mainProgress.classList.add('d-none');
        if (progressBar) progressBar.style.width = '0%';
        if (statusTextEl) statusTextEl.classList.add('d-none');
        updateResumeUploadBanner();
    }
}

async function saveBillsToFirestore(newBills, uid, metaInfo = {}) {
    if (!newBills || newBills.length === 0 || !uid) return;
    setCloudStatus("Checking Duplicates...");
    const statusTextEl = document.getElementById('extractStatusText');
    if (statusTextEl) {
        statusTextEl.classList.remove('d-none');
        statusTextEl.innerText = "🔍 PSID ڈپلیکیٹ چیک کیا جا رہا ہے...";
    }

    const existingPsids = await fetchExistingPsidSetFromCloud(uid);
    const batchSeenPsids = new Set();
    const uniqueBills = [];
    let skippedExisting = 0;
    let skippedIntraPdf = 0;

    for (let i = 0; i < newBills.length; i++) {
        const raw = newBills[i];
        const pKey = normalizePsidKey(raw.psid);
        if (pKey) {
            if (existingPsids.has(pKey)) {
                skippedExisting++;
                continue;
            }
            if (batchSeenPsids.has(pKey)) {
                skippedIntraPdf++;
                continue;
            }
            batchSeenPsids.add(pKey);
        }
        uniqueBills.push(sanitizeBillForStorage(raw));
    }

    if (uniqueBills.length === 0) {
        setCloudStatus("Cloud Synced 🟢");
        if (statusTextEl) statusTextEl.classList.add('d-none');
        alert(`⚠️ تمام ${newBills.length.toLocaleString()} بلوں کے PSID پہلے سے موجود ہیں!\nڈپلیکیٹ اپلوڈ روک دیا گیا ہے — کوئی نیا ریکارڈ شامل نہیں ہوا۔`);
        return;
    }

    const firstMouza = getBillMouza(uniqueBills[0]) || metaInfo.mouza || '';
    const record = {
        uid,
        fileName: metaInfo.fileName || 'Abiana_Bills.pdf',
        mouza: firstMouza,
        totalCount: uniqueBills.length,
        bills: uniqueBills,
        savedAt: new Date().toISOString()
    };

    try {
        await savePendingUploadToVault(uid, record);
    } catch (e) {
        console.warn("Pending vault save error:", e);
    }
    pendingUploadMeta = record;
    if (firstMouza) {
        selectedExtractorMouza = firstMouza;
        selectedManagementMouza = firstMouza;
        extractorDisplayLimit = DEFAULT_TABLE_LIMIT;
        mgmtDisplayLimit = DEFAULT_TABLE_LIMIT;
    }
    rebuildMergedBillData();
    populateMouzaDropdowns();
    renderCurrentPageTable(billData);

    const outcome = await uploadBillPacketsToCloud(uniqueBills, uid, pendingUploadMeta);
    const mouzaNote = firstMouza ? ` (موضع: ${firstMouza})` : '';
    const totalSkipped = skippedExisting + skippedIntraPdf;
    const dupeNote = totalSkipped > 0
        ? `\n🚫 ڈپلیکیٹ PSID فلٹر: ${totalSkipped.toLocaleString()} پہلے سے موجود بل چھوڑ دیے گئے۔`
        : '';

    if (outcome && outcome.completed) {
        alert(`✅ کلاؤڈ ڈیٹا بیس میں ${uniqueBills.length.toLocaleString()} نئے ریکارڈ${mouzaNote} کامیابی سے محفوظ ہو گئے!${dupeNote}\nSaved ${uniqueBills.length.toLocaleString()} new records to Cloud Firestore.`);
    } else if (outcome) {
        alert(`⚠️ کلاؤڈ پر ${outcome.savedThisRun.toLocaleString()} بل محفوظ ہو گئے، باقی ${outcome.remaining.toLocaleString()} بل رک گئے ہیں۔\nتمام ${uniqueBills.length.toLocaleString()} بلز محفوظ ہیں — بائیں طرف "🔄 Upload Again" دبا کر وہیں سے اپلوڈ مکمل کریں!`);
    }
}

async function backfillPdfLinksOnBills(pdfId, psidPageMap, psidAreaMap, uid) {
    if (!pdfId || !psidPageMap || !uid || !billData || billData.length === 0) return 0;

    const normalizedMap = {};
    Object.keys(psidPageMap).forEach(k => {
        const nk = normalizePsid(k);
        if (nk && psidPageMap[k]) normalizedMap[nk] = psidPageMap[k];
    });
    const normalizedAreaMap = {};
    if (psidAreaMap) {
        Object.keys(psidAreaMap).forEach(k => {
            const nk = normalizePsid(k);
            if (nk && psidAreaMap[k]) normalizedAreaMap[nk] = psidAreaMap[k];
        });
    }

    const legacyUpdates = [];
    const touchedPackIds = new Set();
    let pendingChanged = false;
    let linkedCount = 0;
    const nowIso = new Date().toISOString();

    billData.forEach(b => {
        const p = normalizePsid(b.psid);
        const mappedPage = p ? normalizedMap[p] : 0;
        if (!mappedPage) return;

        let newArea = null;
        if ((!b.area || b.area === 'N/A' || b.area === '—') && normalizedAreaMap[p]) {
            newArea = normalizedAreaMap[p];
        }

        const needsUpdate = (b.pdfId !== pdfId) || (Number(b.pageNumber) !== mappedPage) || !!newArea;
        if (!needsUpdate) return;

        b.pdfId = pdfId;
        b.pageNumber = mappedPage;
        if (newArea) b.area = newArea;
        linkedCount++;

        if (b._pendingCloud) {
            pendingChanged = true;
        } else if (b._packDocId && packDocsStore[b._packDocId]) {
            const pBills = packDocsStore[b._packDocId].bills;
            if (pBills[b._packIdx]) {
                pBills[b._packIdx] = {
                    ...pBills[b._packIdx],
                    pdfId,
                    pageNumber: mappedPage,
                    ...(newArea ? { area: newArea } : {}),
                    updatedAt: nowIso
                };
                touchedPackIds.add(b._packDocId);
            }
        } else if (b.id) {
            const patch = { id: b.id, pdfId, pageNumber: mappedPage };
            if (newArea) patch.area = newArea;
            legacyUpdates.push(patch);
        }
    });

    if (pendingChanged && pendingUploadMeta && Array.isArray(pendingUploadMeta.bills)) {
        pendingUploadMeta.bills.forEach(pb => {
            const p = normalizePsid(pb.psid);
            const mappedPage = p ? normalizedMap[p] : 0;
            if (mappedPage) {
                pb.pdfId = pdfId;
                pb.pageNumber = mappedPage;
                if ((!pb.area || pb.area === 'N/A' || pb.area === '—') && normalizedAreaMap[p]) {
                    pb.area = normalizedAreaMap[p];
                }
            }
        });
        await savePendingUploadToVault(uid, pendingUploadMeta).catch(() => {});
    }

    const ops = [];
    legacyUpdates.forEach(u => ops.push({ type: 'legacy', ...u }));
    touchedPackIds.forEach(pid => {
        if (packDocsStore[pid]) ops.push({ type: 'pack', id: pid, bills: packDocsStore[pid].bills });
    });

    if (ops.length > 0) {
        const chunkSize = 150;
        for (let i = 0; i < ops.length; i += chunkSize) {
            const batch = writeBatch(db);
            ops.slice(i, i + chunkSize).forEach(op => {
                const ref = doc(db, "users", uid, "abiana_bills", op.id);
                if (op.type === 'pack') {
                    batch.update(ref, { bills: op.bills, updatedAt: nowIso });
                } else {
                    const fields = { pdfId: op.pdfId, pageNumber: op.pageNumber, updatedAt: nowIso };
                    if (op.area) fields.area = op.area;
                    batch.update(ref, fields);
                }
            });
            await batch.commit();
        }
    }

    const cacheKey = getUserBillsCacheKey(uid);
    if (cacheKey && linkedCount > 0) {
        try { sessionStorage.setItem(cacheKey, JSON.stringify(cloudBillData)); } catch (e) {}
    }
    return linkedCount;
}

async function resumePendingUpload() {
    if (!currentUser || !activeUid) return alert("پہلے لاگ ان کریں / Please log in first.");
    const cloudCtx = getPdfCloudContext(activeUid);
    if (cloudCtx) {
        syncUnsyncedLocalPdfsToCloud(cloudCtx).catch(() => {});
    }
    if (!pendingUploadMeta || !Array.isArray(pendingUploadMeta.remainingBills) || pendingUploadMeta.remainingBills.length === 0) {
        updateResumeUploadBanner();
        return alert("تمام بلز پہلے ہی کلاؤڈ پر محفوظ ہو چکے ہیں!");
    }

    const toUpload = pendingUploadMeta.remainingBills.slice();
    const outcome = await uploadBillPacketsToCloud(toUpload, activeUid, pendingUploadMeta);
    if (outcome && outcome.completed) {
        alert(`✅ تمام باقی ${toUpload.length.toLocaleString()} بلز بھی کامیابی سے کلاؤڈ پر محفوظ ہو گئے!`);
    } else if (outcome) {
        alert(`⚠️ ${outcome.savedThisRun.toLocaleString()} مزید بل کلاؤڈ پر چلے گئے، ${outcome.remaining.toLocaleString()} بل ابھی باقی ہیں۔\nدوبارہ "🔄 Upload Again" دبا کر جاری رکھیں۔`);
    }
}

async function updateBillCell(docId, key, value, rowIdx = -1) {
    if (!currentUser) return;
    const item = (docId ? billData.find(b => b.id === docId) : null)
        || (rowIdx >= 0 && lastRenderedExtractorBills[rowIdx] ? lastRenderedExtractorBills[rowIdx] : null);
    if (!item) return;

    setCloudStatus("Updating...");
    const nowIso = new Date().toISOString();
    try {
        item[key] = value;
        item.updatedAt = nowIso;

        if (item._pendingCloud) {
            if (pendingUploadMeta && Array.isArray(pendingUploadMeta.bills)) {
                const dKey = getBillDedupeKey(item);
                const pItem = pendingUploadMeta.bills.find(b => getBillDedupeKey(b) === dKey)
                    || (Number.isInteger(item._pendingIdx) ? pendingUploadMeta.bills[item._pendingIdx] : null);
                if (pItem) {
                    pItem[key] = value;
                    pItem.updatedAt = nowIso;
                }
                await savePendingUploadToVault(currentUser.uid, pendingUploadMeta);
            }
            updateDashboard();
            setCloudStatus("Cloud Synced 🟢");
            return;
        }

        if (item._packDocId && packDocsStore[item._packDocId]) {
            const pack = packDocsStore[item._packDocId];
            const updatedBills = pack.bills.slice();
            if (updatedBills[item._packIdx]) {
                updatedBills[item._packIdx] = {
                    ...updatedBills[item._packIdx],
                    [key]: value,
                    updatedAt: nowIso
                };
            }
            pack.bills = updatedBills;
            const cItem = cloudBillData.find(b => b.id === item.id);
            if (cItem) {
                cItem[key] = value;
                cItem.updatedAt = nowIso;
            }
            const docRef = doc(db, "users", currentUser.uid, "abiana_bills", item._packDocId);
            await updateDoc(docRef, {
                bills: updatedBills,
                updatedAt: nowIso
            });
        } else if (item.id || docId) {
            const targetId = item.id || docId;
            const docRef = doc(db, "users", currentUser.uid, "abiana_bills", targetId);
            await updateDoc(docRef, {
                [key]: value,
                updatedAt: nowIso
            });
            const cItem = cloudBillData.find(b => b.id === targetId);
            if (cItem) {
                cItem[key] = value;
                cItem.updatedAt = nowIso;
            }
        }

        const cacheKey = getUserBillsCacheKey(currentUser.uid);
        if (cacheKey) {
            try { sessionStorage.setItem(cacheKey, JSON.stringify(cloudBillData)); } catch (e) {}
        }
        updateDashboard();
        if (selectedPatwariLang === 'urdu' && key === 'qaum' && value && /[A-Za-z]/.test(value)) {
            translatePatwariNamesInBackground();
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
    if (!confirm("کیا آپ واقعی یہ ریکارڈ ڈیلیٹ کرنا چاہتے ہیں؟ / Delete this record?")) return;

    recordHistorySnapshot();
    setCloudStatus("Deleting...");
    try {
        const realIdx = docId ? billData.findIndex(b => b.id === docId) : idx;
        const item = realIdx !== -1 ? billData[realIdx] : null;

        if (item && item._pendingCloud) {
            const dKey = getBillDedupeKey(item);
            if (pendingUploadMeta && Array.isArray(pendingUploadMeta.bills)) {
                pendingUploadMeta.bills = pendingUploadMeta.bills.filter(b => getBillDedupeKey(b) !== dKey);
                if (pendingUploadMeta.bills.length === 0) {
                    pendingUploadMeta = null;
                    await clearPendingUploadFromVault(currentUser.uid);
                } else {
                    await savePendingUploadToVault(currentUser.uid, pendingUploadMeta);
                }
            }
            rebuildMergedBillData();
            populateMouzaDropdowns();
            renderCurrentPageTable(billData);
            setCloudStatus("Cloud Synced 🟢");
            return;
        }

        if (item && item._packDocId && packDocsStore[item._packDocId]) {
            const packId = item._packDocId;
            const pack = packDocsStore[packId];
            const remaining = pack.bills.filter((_, k) => k !== item._packIdx);
            const docRef = doc(db, "users", currentUser.uid, "abiana_bills", packId);
            if (remaining.length === 0) {
                delete packDocsStore[packId];
                await deleteDoc(docRef);
            } else {
                pack.bills = remaining;
                await updateDoc(docRef, {
                    bills: remaining,
                    count: remaining.length,
                    updatedAt: new Date().toISOString()
                });
            }
            const cIdx = cloudBillData.findIndex(b => b.id === docId);
            if (cIdx !== -1) {
                cloudBillData.splice(cIdx, 1);
                let newPackIdx = 0;
                cloudBillData.forEach(b => {
                    if (b._packDocId === packId) {
                        b._packIdx = newPackIdx;
                        b.id = `${packId}::${newPackIdx}`;
                        newPackIdx++;
                    }
                });
            }
        } else {
            if (docId) {
                const docRef = doc(db, "users", currentUser.uid, "abiana_bills", docId);
                await deleteDoc(docRef);
            }
            const cIdx = docId ? cloudBillData.findIndex(b => b.id === docId) : -1;
            if (cIdx !== -1) cloudBillData.splice(cIdx, 1);
        }

        rebuildMergedBillData();
        populateMouzaDropdowns();
        renderCurrentPageTable(billData);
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

    const activeScope = mouzaScope || (isManagementPage ? selectedManagementMouza : selectedExtractorMouza) || 'all';
    const targets = (activeScope && activeScope !== 'all')
        ? billData.filter(b => getBillMouza(b) === activeScope)
        : billData;

    if (targets.length === 0) return alert("اس موضع میں کوئی ڈیٹا موجود نہیں ہے / No data to clear.");

    const confirmMsg = (activeScope && activeScope !== 'all')
        ? `⚠️ تنبیہ: کیا آپ موضع "${activeScope}" کے تمام ${targets.length.toLocaleString()} ریکارڈ کلاؤڈ سے صاف کرنا چاہتے ہیں؟\nWARNING: Delete all ${targets.length.toLocaleString()} records for Mouza "${activeScope}" from Cloud Firestore?`
        : `⚠️ تنبیہ: کیا آپ کلاؤڈ سے تمام ${targets.length.toLocaleString()} ریکارڈ صاف کرنا چاہتے ہیں؟\nWARNING: Are you sure you want to delete ALL records from Cloud Firestore?`;

    if (!confirm(confirmMsg)) return;

    recordHistorySnapshot();
    setCloudStatus("Clearing Cloud...");
    try {
        const legacyDocIds = [];
        const packRemovalIndices = {};

        targets.forEach(b => {
            if (b._pendingCloud) return;
            if (b._packDocId) {
                if (!packRemovalIndices[b._packDocId]) packRemovalIndices[b._packDocId] = new Set();
                packRemovalIndices[b._packDocId].add(b._packIdx);
            } else if (b.id) {
                legacyDocIds.push(b.id);
            }
        });

        const ops = [];
        legacyDocIds.forEach(id => {
            ops.push({ type: 'delete', id });
        });

        Object.keys(packRemovalIndices).forEach(packId => {
            const pack = packDocsStore[packId];
            const removedSet = packRemovalIndices[packId];
            if (!pack || !Array.isArray(pack.bills) || removedSet.size >= pack.bills.length || activeScope === 'all') {
                ops.push({ type: 'delete', id: packId });
            } else {
                const kept = pack.bills.filter((_, idx) => !removedSet.has(idx));
                if (kept.length === 0) {
                    ops.push({ type: 'delete', id: packId });
                } else {
                    ops.push({ type: 'update', id: packId, bills: kept });
                }
            }
        });

        const chunkSize = 200;
        for (let i = 0; i < ops.length; i += chunkSize) {
            const chunk = ops.slice(i, i + chunkSize);
            const batch = writeBatch(db);
            chunk.forEach(op => {
                const ref = doc(db, "users", currentUser.uid, "abiana_bills", op.id);
                if (op.type === 'delete') {
                    batch.delete(ref);
                } else {
                    batch.update(ref, {
                        bills: op.bills,
                        count: op.bills.length,
                        updatedAt: new Date().toISOString()
                    });
                }
            });
            await batch.commit();
        }

        if (activeScope && activeScope !== 'all') {
            const removedIds = new Set(targets.filter(t => t.id).map(t => t.id));
            cloudBillData = cloudBillData.filter(b => !removedIds.has(b.id));
            if (pendingUploadMeta && Array.isArray(pendingUploadMeta.bills)) {
                pendingUploadMeta.bills = pendingUploadMeta.bills.filter(b => getBillMouza(b) !== activeScope);
                if (pendingUploadMeta.bills.length === 0) {
                    pendingUploadMeta = null;
                    await clearPendingUploadFromVault(currentUser.uid);
                } else {
                    await savePendingUploadToVault(currentUser.uid, pendingUploadMeta);
                }
            }
            if (selectedExtractorMouza === activeScope) selectedExtractorMouza = 'all';
            if (selectedManagementMouza === activeScope) selectedManagementMouza = 'all';
        } else {
            cloudBillData = [];
            packDocsStore = {};
            pendingUploadMeta = null;
            await clearPendingUploadFromVault(currentUser.uid);
            selectedExtractorMouza = 'all';
            selectedManagementMouza = 'all';
        }

        rebuildMergedBillData();

        const cacheKey = getUserBillsCacheKey(currentUser.uid);
        if (cacheKey) {
            try {
                if (cloudBillData.length === 0) sessionStorage.removeItem(cacheKey);
                else sessionStorage.setItem(cacheKey, JSON.stringify(cloudBillData));
            } catch (e) {}
        }
        try {
            const keepPdfIds = [];
            if (activeScope && activeScope !== 'all') {
                cloudBillData.forEach(b => { if (b.pdfId) keepPdfIds.push(b.pdfId); });
                if (pendingUploadMeta && Array.isArray(pendingUploadMeta.bills)) {
                    pendingUploadMeta.bills.forEach(b => { if (b.pdfId) keepPdfIds.push(b.pdfId); });
                }
            }
            await clearUserPdfsFromVault(currentUser.uid, activeScope, {
                mouzaAliases: activeScope && activeScope !== 'all' ? getMouzaAliases(activeScope) : [],
                keepPdfIds,
                cloudCtx: getPdfCloudContext(currentUser.uid)
            });
        } catch (e) {}
        extractorDisplayLimit = DEFAULT_TABLE_LIMIT;
        mgmtDisplayLimit = DEFAULT_TABLE_LIMIT;
        populateMouzaDropdowns();
        renderCurrentPageTable(billData);
        setCloudStatus("Cloud Synced 🟢");
        alert(activeScope && activeScope !== 'all'
            ? `موضع "${activeScope}" کے ریکارڈ صاف کر دیے گئے ہیں / Records cleared for Mouza "${activeScope}".`
            : "تمام کلاؤڈ ریکارڈ صاف کر دیے گئے ہیں / All records cleared from Cloud.");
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

function getDominantBillPeriodMeta(bills) {
    const list = Array.isArray(bills) ? bills : [];
    const pick = (field) => {
        const counts = {};
        for (let i = 0; i < list.length; i++) {
            const v = String((list[i] && list[i][field]) || '').trim();
            if (v) counts[v] = (counts[v] || 0) + 1;
        }
        return Object.keys(counts).sort((a, b) => counts[b] - counts[a])[0] || '';
    };
    const seasonRaw = pick('season');
    let season = seasonRaw;
    if (/^kharif$/i.test(seasonRaw)) season = 'Kharif';
    else if (/^rabi$/i.test(seasonRaw)) season = 'Rabi';
    else if (seasonRaw === 'خریف') season = 'Kharif';
    else if (seasonRaw === 'ربیع') season = 'Rabi';
    return {
        season,
        year: pick('year'),
        dueDate: pick('dueDate')
    };
}

function formatBillPeriodMetaLine(meta, isUrdu) {
    const parts = [];
    if (meta.season) {
        const sText = isUrdu
            ? (meta.season === 'Kharif' ? 'خریف' : (meta.season === 'Rabi' ? 'ربیع' : meta.season))
            : meta.season;
        parts.push(isUrdu ? `فصل: ${sText}` : `Season: ${sText}`);
    }
    if (meta.year) {
        parts.push(isUrdu ? `سال: ${meta.year}` : `Year: ${meta.year}`);
    }
    if (meta.dueDate) {
        parts.push(isUrdu ? `بل جمع کروانے کی آخری تاریخ: ${meta.dueDate}` : `Due Date: ${meta.dueDate}`);
    }
    return parts.join(' | ');
}

const MANUAL_PERIOD_KEYS = {
    season: 'abiana_manual_report_season',
    year: 'abiana_manual_report_year',
    dueDate: 'abiana_manual_report_due_date'
};

function formatManualDateToDisplay(rawVal) {
    const s = String(rawVal || '').trim();
    if (!s) return '';
    const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (iso) return `${iso[3]}/${iso[2]}/${iso[1]}`;
    const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
    if (dmy) return `${dmy[1].padStart(2, '0')}/${dmy[2].padStart(2, '0')}/${dmy[3]}`;
    return s;
}

function readManualPeriodMeta() {
    try {
        return {
            season: String(localStorage.getItem(MANUAL_PERIOD_KEYS.season) || '').trim(),
            year: String(localStorage.getItem(MANUAL_PERIOD_KEYS.year) || '').trim(),
            dueDateRaw: String(localStorage.getItem(MANUAL_PERIOD_KEYS.dueDate) || '').trim()
        };
    } catch (e) {
        return { season: '', year: '', dueDateRaw: '' };
    }
}

function writeManualPeriodMeta(patch) {
    try {
        if ('season' in patch) {
            const v = String(patch.season || '').trim();
            if (v) localStorage.setItem(MANUAL_PERIOD_KEYS.season, v);
            else localStorage.removeItem(MANUAL_PERIOD_KEYS.season);
        }
        if ('year' in patch) {
            const v = String(patch.year || '').trim();
            if (v) localStorage.setItem(MANUAL_PERIOD_KEYS.year, v);
            else localStorage.removeItem(MANUAL_PERIOD_KEYS.year);
        }
        if ('dueDateRaw' in patch) {
            const v = String(patch.dueDateRaw || '').trim();
            if (v) localStorage.setItem(MANUAL_PERIOD_KEYS.dueDate, v);
            else localStorage.removeItem(MANUAL_PERIOD_KEYS.dueDate);
        }
    } catch (e) {}
}

function getEffectiveBillPeriodMeta(bills) {
    const autoMeta = getDominantBillPeriodMeta(bills);
    const manual = readManualPeriodMeta();
    const manualDue = formatManualDateToDisplay(manual.dueDateRaw);
    return {
        season: manual.season || autoMeta.season || '',
        year: manual.year || autoMeta.year || '',
        dueDate: manualDue || autoMeta.dueDate || ''
    };
}

function setupManualPeriodMetaControls() {
    const seasonSel = document.getElementById('manualReportSeason');
    const yearInp = document.getElementById('manualReportYear');
    const dueInp = document.getElementById('manualReportDueDate');
    const clearBtn = document.getElementById('btnClearManualReportMeta');
    if (!seasonSel && !yearInp && !dueInp) return;

    const stored = readManualPeriodMeta();
    if (seasonSel) {
        seasonSel.value = stored.season;
        if (!seasonSel.dataset.bound) {
            seasonSel.dataset.bound = '1';
            seasonSel.addEventListener('change', () => {
                writeManualPeriodMeta({ season: seasonSel.value });
                updateReportMouzaHeaders();
            });
        }
    }
    if (yearInp) {
        yearInp.value = stored.year;
        if (!yearInp.dataset.bound) {
            yearInp.dataset.bound = '1';
            yearInp.addEventListener('input', () => {
                const cleaned = yearInp.value.replace(/\D/g, '').slice(0, 4);
                if (yearInp.value !== cleaned) yearInp.value = cleaned;
                writeManualPeriodMeta({ year: cleaned });
                updateReportMouzaHeaders();
            });
        }
    }
    if (dueInp) {
        dueInp.value = stored.dueDateRaw;
        if (!dueInp.dataset.bound) {
            dueInp.dataset.bound = '1';
            dueInp.addEventListener('change', () => {
                writeManualPeriodMeta({ dueDateRaw: dueInp.value });
                updateReportMouzaHeaders();
            });
            dueInp.addEventListener('input', () => {
                writeManualPeriodMeta({ dueDateRaw: dueInp.value });
                updateReportMouzaHeaders();
            });
        }
    }
    if (clearBtn && !clearBtn.dataset.bound) {
        clearBtn.dataset.bound = '1';
        clearBtn.addEventListener('click', () => {
            writeManualPeriodMeta({ season: '', year: '', dueDateRaw: '' });
            if (seasonSel) seasonSel.value = '';
            if (yearInp) yearInp.value = '';
            if (dueInp) dueInp.value = '';
            updateReportMouzaHeaders();
        });
    }
}

function updateReportMouzaHeaders() {
    const isUrdu = (selectedPatwariLang === 'urdu');

    const reportMainTitle = document.getElementById('reportMainTitle');
    const reportSubTitlePrefix = document.getElementById('reportSubTitlePrefix');
    if (reportMainTitle) {
        reportMainTitle.innerText = isUrdu ? 'پنجاب ابیانہ کلیکشن سسٹم' : 'Punjab Abiana Collection System';
    }
    if (reportSubTitlePrefix) {
        reportSubTitlePrefix.innerText = isUrdu ? 'تفصیلی ریکوری و کھاتہ داران رپورٹ | تاریخ:' : 'Detailed Recovery & Consumer Report | Date:';
    }

    const reportMouzaDisplay = document.getElementById('reportMouzaDisplay');
    const reportDateDisplay = document.getElementById('reportDateDisplay');
    if (reportDateDisplay) {
        reportDateDisplay.innerText = new Date().toLocaleDateString('en-GB');
    }
    if (reportMouzaDisplay) {
        if (selectedExtractorMouza && selectedExtractorMouza !== 'all') {
            const mText = isUrdu ? getDisplayUrdu(selectedExtractorMouza) : selectedExtractorMouza;
            reportMouzaDisplay.innerText = isUrdu ? `موضع: ${mText}` : `موضع / Mouza: ${mText}`;
        } else {
            const uniqueM = getUniqueMouzas(billData);
            if (uniqueM.length === 1) {
                const mText = isUrdu ? getDisplayUrdu(uniqueM[0]) : uniqueM[0];
                reportMouzaDisplay.innerText = isUrdu ? `موضع: ${mText}` : `موضع / Mouza: ${mText}`;
            } else if (uniqueM.length > 1) {
                reportMouzaDisplay.innerText = isUrdu ? `تمام مواضعات (${uniqueM.length})` : `تمام مواضعات / All Mouzas (${uniqueM.length})`;
            } else {
                reportMouzaDisplay.innerText = '';
            }
        }
    }

    const reportPeriodMeta = document.getElementById('reportPeriodMeta');
    if (reportPeriodMeta) {
        const extBills = getFilteredExtractorBills();
        const extMeta = getEffectiveBillPeriodMeta(extBills);
        const extLine = formatBillPeriodMetaLine(extMeta, isUrdu);
        reportPeriodMeta.innerText = extLine;
        reportPeriodMeta.classList.toggle('d-none', !extLine);
    }

    const mReportMainTitle = document.getElementById('mReportMainTitle');
    const mReportSubTitlePrefix = document.getElementById('mReportSubTitlePrefix');
    if (mReportMainTitle) {
        mReportMainTitle.innerText = isUrdu ? 'پنجاب ابیانہ کلیکشن سسٹم' : 'Punjab Abiana Collection System';
    }
    if (mReportSubTitlePrefix) {
        mReportSubTitlePrefix.innerText = isUrdu ? 'کھاتہ اسٹیٹس و ریکوری رپورٹ | تاریخ:' : 'Khata Status & Recovery Report | Date:';
    }

    const mReportMouzaDisplay = document.getElementById('mReportMouzaDisplay');
    const mReportDateDisplay = document.getElementById('mReportDateDisplay');
    if (mReportDateDisplay) {
        mReportDateDisplay.innerText = new Date().toLocaleDateString('en-GB');
    }
    if (mReportMouzaDisplay) {
        if (selectedManagementMouza && selectedManagementMouza !== 'all') {
            const mText = isUrdu ? getDisplayUrdu(selectedManagementMouza) : selectedManagementMouza;
            mReportMouzaDisplay.innerText = isUrdu ? `موضع: ${mText}` : `موضع / Mouza: ${mText}`;
        } else {
            const uniqueM = getUniqueMouzas(billData);
            if (uniqueM.length === 1) {
                const mText = isUrdu ? getDisplayUrdu(uniqueM[0]) : uniqueM[0];
                mReportMouzaDisplay.innerText = isUrdu ? `موضع: ${mText}` : `موضع / Mouza: ${mText}`;
            } else if (uniqueM.length > 1) {
                mReportMouzaDisplay.innerText = isUrdu ? `تمام مواضعات (${uniqueM.length})` : `تمام مواضعات / All Mouzas (${uniqueM.length})`;
            } else {
                mReportMouzaDisplay.innerText = '';
            }
        }
    }

    const mReportPeriodMeta = document.getElementById('mReportPeriodMeta');
    if (mReportPeriodMeta) {
        const mgmtBills = (typeof getFilteredManagementBills === 'function') ? getFilteredManagementBills() : billData;
        const mgmtMeta = getEffectiveBillPeriodMeta(mgmtBills);
        const mgmtLine = formatBillPeriodMetaLine(mgmtMeta, isUrdu);
        mReportPeriodMeta.innerText = mgmtLine;
        mReportPeriodMeta.classList.toggle('d-none', !mgmtLine);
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
    const dropZoneDefault = document.getElementById('dropZoneDefault');
    const dropZoneSelected = document.getElementById('dropZoneSelected');
    const selectedPdfName = document.getElementById('selectedPdfName');
    const selectedPdfMeta = document.getElementById('selectedPdfMeta');
    const extractStatusText = document.getElementById('extractStatusText');
    const pdfInput = document.getElementById('pdfInput');
    const btnProcess = document.getElementById('btnProcess');
    const mainProgress = document.getElementById('mainProgress');
    const progressBar = mainProgress ? mainProgress.querySelector('.progress-bar') : null;
    const tableSearch = document.getElementById('tableSearch');
    const mouzaFilterBtn = document.getElementById('mouzaFilterBtn');
    const mouzaFilterMenu = document.getElementById('mouzaFilterMenu');
    const langFilter = document.getElementById('langFilter');
    const exportExcel = document.getElementById('exportExcel');
    const makeReport = document.getElementById('makeReport');
    const btnPrintReceivingParchi = document.getElementById('btnPrintReceivingParchi');
    const btnClear = document.getElementById('btnClear');
    const btnUndo = document.getElementById('btnUndo');
    const btnRedo = document.getElementById('btnRedo');

    const showSelectedPdfFeedback = (file) => {
        if (!file) return;
        const sizeMB = file.size / (1024 * 1024);
        const sizeText = sizeMB >= 1 ? `${sizeMB.toFixed(2)} MB` : `${Math.max(1, Math.round(file.size / 1024))} KB`;
        if (dropZone) dropZone.classList.add('drop-zone-selected');
        if (dropZoneDefault) dropZoneDefault.classList.add('d-none');
        if (dropZoneSelected) dropZoneSelected.classList.remove('d-none');
        if (selectedPdfName) selectedPdfName.innerText = file.name;
        if (selectedPdfMeta) selectedPdfMeta.innerText = `فائل سائز: ${sizeText} | ڈیٹا نکالنے کے لیے تیار`;
        if (extractStatusText) {
            extractStatusText.classList.remove('d-none');
            extractStatusText.innerText = `✅ منتخب شدہ: ${file.name}`;
        }
        if (btnProcess) btnProcess.disabled = false;
    };

    applyPatwariLanguageUI();
    renderColumnToggles();
    populateMouzaDropdowns();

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
                try {
                    pdfInput.files = e.dataTransfer.files;
                } catch (err) {}
                showSelectedPdfFeedback(e.dataTransfer.files[0]);
            }
        });

        pdfInput.onchange = () => {
            if (pdfInput.files && pdfInput.files.length > 0) {
                showSelectedPdfFeedback(pdfInput.files[0]);
            }
        };
    }

    if (btnProcess) {
        btnProcess.onclick = async () => {
            if (!currentUser) return alert("پہلے لاگ ان کریں / Please log in first.");
            const file = pdfInput && pdfInput.files ? pdfInput.files[0] : null;
            if (!file) return alert("براہ کرم پی ڈی ایف فائل منتخب کریں / Please select a PDF file.");

            btnProcess.disabled = true;
            if (mainProgress) mainProgress.classList.remove('d-none');
            if (progressBar) progressBar.style.width = '2%';
            if (extractStatusText) {
                extractStatusText.classList.remove('d-none');
                extractStatusText.innerText = "⚡ پی ڈی ایف لوڈ ہو رہی ہے...";
            }
            setCloudStatus("Processing PDF...");

            try {
                const results = await window.ExtractionService.processPDF(file);
                if (results && results.length > 0) {
                    let savedPdfRec = null;
                    if (results._pdfMeta && results._pdfMeta.arrayBuffer) {
                        try {
                            setCloudStatus("Saving Original PDF...");
                            if (extractStatusText) {
                                extractStatusText.innerText = "📎 اصل PDF محفوظ کی جا رہی ہے...";
                            }
                            savedPdfRec = await saveOriginalPdfToVault(
                                currentUser.uid,
                                results._pdfMeta,
                                results._pdfMeta.arrayBuffer,
                                results._pdfMeta.psidPageMap || {},
                                { cloudSynced: false }
                            ).catch(() => null);
                            const pdfRecForCloud = savedPdfRec || {
                                pdfId: results._pdfMeta.pdfId,
                                legacyPdfIds: results._pdfMeta.legacyPdfIds || [],
                                fileName: results._pdfMeta.fileName || file.name,
                                mouza: results._pdfMeta.mouza || '',
                                mouzas: results._pdfMeta.mouzas || [],
                                numPages: results._pdfMeta.numPages || results.length,
                                psidPageMap: results._pdfMeta.psidPageMap || {},
                                data: results._pdfMeta.arrayBuffer
                            };
                            if (extractStatusText) {
                                extractStatusText.innerText = "☁️ اصل PDF کلاؤڈ پر محفوظ ہو رہی ہے... 0%";
                            }
                            await syncPdfRecordToCloud(
                                getPdfCloudContext(currentUser.uid),
                                pdfRecForCloud,
                                (pct) => {
                                    if (extractStatusText) {
                                        extractStatusText.innerText = `☁️ اصل PDF کلاؤڈ پر محفوظ ہو رہی ہے... ${pct}%`;
                                    }
                                    if (progressBar) progressBar.style.width = `${pct}%`;
                                }
                            );
                        } catch (pdfErr) {
                            console.warn("Could not store original PDF:", pdfErr);
                        } finally {
                            results._pdfMeta.arrayBuffer = null;
                        }
                    }
                    await saveBillsToFirestore(results, currentUser.uid, {
                        fileName: file.name,
                        mouza: results._pdfMeta ? results._pdfMeta.mouza : ''
                    });
                    // Backfill PDF link onto any existing cloud bills that skipped duplicate insertion
                    if (results._pdfMeta && results._pdfMeta.pdfId && results._pdfMeta.psidPageMap) {
                        await backfillPdfLinksOnBills(
                            results._pdfMeta.pdfId,
                            results._pdfMeta.psidPageMap,
                            null,
                            currentUser.uid
                        ).catch(() => {});
                    }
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
                if (extractStatusText) extractStatusText.classList.add('d-none');
                updateResumeUploadBanner();
            }
        };
    }

    const btnResumeUpload = document.getElementById('btnResumeUpload');
    if (btnResumeUpload) {
        btnResumeUpload.onclick = () => resumePendingUpload();
    }

    const btnDiscardPending = document.getElementById('btnDiscardPending');
    if (btnDiscardPending) {
        btnDiscardPending.onclick = async () => {
            if (!confirm("کیا آپ باقی بچے بلوں کی زیرِ التوا اپلوڈ فہرست ہٹانا چاہتے ہیں؟ / Discard pending upload queue?")) return;
            pendingUploadMeta = null;
            if (activeUid) await clearPendingUploadFromVault(activeUid);
            rebuildMergedBillData();
            populateMouzaDropdowns();
            renderCurrentPageTable(billData);
            setCloudStatus("Cloud Synced 🟢");
        };
    }

    window.addEventListener('extractionProgress', (e) => {
        const detail = e.detail;
        const pct = (typeof detail === 'object' && detail !== null) ? (detail.pct || 0) : (Number(detail) || 0);
        if (progressBar) {
            progressBar.style.width = `${pct}%`;
        }
        if (extractStatusText) {
            extractStatusText.classList.remove('d-none');
            if (typeof detail === 'object' && detail !== null && detail.total) {
                extractStatusText.innerText = `⚡ ڈیٹا نکالا جا رہا ہے: ${detail.current.toLocaleString()} / ${detail.total.toLocaleString()} (${pct}%)`;
            } else {
                extractStatusText.innerText = `⚡ پراسیسنگ: ${pct}%`;
            }
        }
    });

    if (mouzaFilterMenu) {
        mouzaFilterMenu.onclick = async (e) => {
            const delBtn = e.target.closest('[data-delete-mouza]');
            if (delBtn) {
                e.preventDefault();
                e.stopPropagation();
                const targetMouza = delBtn.getAttribute('data-delete-mouza');
                if (mouzaFilterBtn && window.bootstrap && window.bootstrap.Dropdown) {
                    const dd = window.bootstrap.Dropdown.getInstance(mouzaFilterBtn);
                    if (dd) dd.hide();
                }
                if (targetMouza) {
                    await clearAllBills(targetMouza);
                }
                return;
            }

            const selBtn = e.target.closest('[data-mouza]');
            if (selBtn) {
                e.preventDefault();
                selectedExtractorMouza = selBtn.getAttribute('data-mouza') || 'all';
                showingOnlyExtractorDuplicates = false;
                extractorStatusFilter = 'all';
                extractorDisplayLimit = DEFAULT_TABLE_LIMIT;
                const savedKey = getUserSelectedMouzaKey(activeUid);
                if (savedKey) {
                    try { sessionStorage.setItem(savedKey, selectedExtractorMouza); } catch (err) {}
                }
                populateMouzaDropdowns();
                renderExtractorTable(getFilteredExtractorBills());
                if (mouzaFilterBtn && window.bootstrap && window.bootstrap.Dropdown) {
                    const dd = window.bootstrap.Dropdown.getInstance(mouzaFilterBtn);
                    if (dd) dd.hide();
                }
                if (selectedPatwariLang === 'urdu') {
                    translatePatwariNamesInBackground();
                }
            }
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
            if (selectedPatwariLang === 'urdu') {
                translatePatwariNamesInBackground();
            }
        };
    }

    if (tableSearch) {
        tableSearch.oninput = () => {
            extractorDisplayLimit = DEFAULT_TABLE_LIMIT;
            renderExtractorTable(getFilteredExtractorBills());
        };
    }

    const btnFilterDupes = document.getElementById('btnFilterDupes');
    if (btnFilterDupes && !btnFilterDupes.dataset.bound) {
        btnFilterDupes.dataset.bound = '1';
        btnFilterDupes.onclick = () => toggleExtractorDuplicatesFilter();
        btnFilterDupes.onkeydown = (e) => {
            if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                toggleExtractorDuplicatesFilter();
            }
        };
    }

    const btnFilterAllExt = document.getElementById('btnFilterAllExtractor');
    if (btnFilterAllExt && !btnFilterAllExt.dataset.bound) {
        btnFilterAllExt.dataset.bound = '1';
        btnFilterAllExt.onclick = () => clearAllExtractorDashboardFilters();
        btnFilterAllExt.onkeydown = (e) => {
            if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                clearAllExtractorDashboardFilters();
            }
        };
    }

    const btnFilterPaidExt = document.getElementById('btnFilterPaidExtractor');
    if (btnFilterPaidExt && !btnFilterPaidExt.dataset.bound) {
        btnFilterPaidExt.dataset.bound = '1';
        btnFilterPaidExt.onclick = () => toggleExtractorStatusFilter('paid');
        btnFilterPaidExt.onkeydown = (e) => {
            if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                toggleExtractorStatusFilter('paid');
            }
        };
    }

    const btnFilterUnpaidExt = document.getElementById('btnFilterUnpaidExtractor');
    if (btnFilterUnpaidExt && !btnFilterUnpaidExt.dataset.bound) {
        btnFilterUnpaidExt.dataset.bound = '1';
        btnFilterUnpaidExt.onclick = () => toggleExtractorStatusFilter('unpaid');
        btnFilterUnpaidExt.onkeydown = (e) => {
            if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                toggleExtractorStatusFilter('unpaid');
            }
        };
    }

    const btnClearDupesFilter = document.getElementById('btnClearExtractorDupesFilter');
    if (btnClearDupesFilter && !btnClearDupesFilter.dataset.bound) {
        btnClearDupesFilter.dataset.bound = '1';
        btnClearDupesFilter.onclick = () => clearExtractorDuplicatesFilter();
    }

    const btnClearStatusFilter = document.getElementById('btnClearExtractorStatusFilter');
    if (btnClearStatusFilter && !btnClearStatusFilter.dataset.bound) {
        btnClearStatusFilter.dataset.bound = '1';
        btnClearStatusFilter.onclick = () => {
            extractorStatusFilter = 'all';
            extractorDisplayLimit = DEFAULT_TABLE_LIMIT;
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
            const list = (lastRenderedExtractorBills && lastRenderedExtractorBills.length > 0)
                ? lastRenderedExtractorBills
                : getFilteredExtractorBills();

            if (!list || list.length === 0) {
                return alert("برآمد کرنے کے لیے کوئی ڈیٹا نہیں ہے / No data to export.");
            }

            const isUrdu = (selectedPatwariLang === 'urdu');
            const isVis = (id) => {
                const c = columns.find(col => col.id === id);
                return c ? !!c.visible : true;
            };

            const headerRow = [isUrdu ? 'نمبر شمار' : 'SR'];
            if (isVis('name')) headerRow.push(isUrdu ? 'نام کھاتہ دار' : 'Consumer Name');
            if (isVis('father')) headerRow.push(isUrdu ? 'ولدیت' : 'Father Name');
            if (isVis('qaum')) headerRow.push(isUrdu ? 'قوم' : 'Qaum');
            if (isVis('psid')) headerRow.push(isUrdu ? 'PSID نمبر' : 'PSID Number');
            if (isVis('khata')) headerRow.push(isUrdu ? 'کھاتہ نمبر' : 'Khata No');
            if (isVis('amount')) headerRow.push(isUrdu ? 'مقررہ تاریخ تک' : 'Within Due');
            if (isVis('late')) headerRow.push(isUrdu ? 'بعد از تاریخ' : 'After Due');
            if (isVis('area')) headerRow.push(isUrdu ? 'رقبہ' : 'Area');

            const periodMeta = getEffectiveBillPeriodMeta(list);
            const periodText = formatBillPeriodMetaLine(periodMeta, isUrdu);
            const dateStr = new Date().toLocaleDateString('en-GB');
            let mouzaHeading = '';
            if (selectedExtractorMouza && selectedExtractorMouza !== 'all') {
                const mText = isUrdu ? getDisplayUrdu(selectedExtractorMouza) : selectedExtractorMouza;
                mouzaHeading = isUrdu ? `موضع: ${mText}` : `Mouza: ${mText}`;
            } else {
                const uniqueM = getUniqueMouzas(list);
                if (uniqueM.length === 1) {
                    const mText = isUrdu ? getDisplayUrdu(uniqueM[0]) : uniqueM[0];
                    mouzaHeading = isUrdu ? `موضع: ${mText}` : `Mouza: ${mText}`;
                } else if (uniqueM.length > 1) {
                    mouzaHeading = isUrdu ? `تمام مواضعات (${uniqueM.length})` : `All Mouzas (${uniqueM.length})`;
                }
            }

            const titleRow = [isUrdu ? 'پنجاب ابیانہ کلیکشن سسٹم' : 'Punjab Abiana Collection System'];
            const mouzaRow = [mouzaHeading || (isUrdu ? 'تفصیلی ریکوری و کھاتہ داران رپورٹ' : 'Detailed Recovery & Consumer Report')];
            const metaParts = [];
            if (periodText) metaParts.push(periodText);
            metaParts.push(isUrdu ? `تاریخ رپورٹ: ${dateStr}` : `Report Date: ${dateStr}`);
            const metaRow = [metaParts.join(' | ')];

            const excelData = [titleRow, mouzaRow, metaRow, [], headerRow];
            for (let i = 0; i < list.length; i++) {
                const b = list[i];
                const row = [i + 1];
                if (isVis('name')) row.push(isUrdu ? getDisplayUrdu(b.name || '') : (b.name || ''));
                if (isVis('father')) row.push(isUrdu ? getDisplayUrdu(b.father || '') : (b.father || ''));
                if (isVis('qaum')) row.push(isUrdu ? getDisplayUrdu(b.qaum || '') : (b.qaum || ''));
                if (isVis('psid')) {
                    const p = String(b.psid || '');
                    row.push((p.length > 10 || /^\d{11,}$/.test(p)) ? { v: p, t: 's' } : p);
                }
                if (isVis('khata')) row.push(b.khata || '');
                if (isVis('amount')) row.push(b.amount || '0');
                if (isVis('late')) row.push(b.late || '0');
                if (isVis('area')) row.push(formatDisplayArea(b.area || '', isUrdu));
                excelData.push(row);
            }

            const ws = XLSX.utils.aoa_to_sheet(excelData);
            const lastColIdx = Math.max(0, headerRow.length - 1);
            ws['!merges'] = [
                { s: { r: 0, c: 0 }, e: { r: 0, c: lastColIdx } },
                { s: { r: 1, c: 0 }, e: { r: 1, c: lastColIdx } },
                { s: { r: 2, c: 0 }, e: { r: 2, c: lastColIdx } }
            ];
            if (isUrdu) {
                ws['!views'] = [{ RTL: true }];
            }
            const wb = XLSX.utils.book_new();
            const sheetLabel = (selectedExtractorMouza && selectedExtractorMouza !== 'all')
                ? selectedExtractorMouza.replace(/[\\/?*[\]:]/g, '').slice(0, 31) || "AbianaData"
                : "AbianaData";
            XLSX.utils.book_append_sheet(wb, ws, sheetLabel);
            const filePrefix = (selectedExtractorMouza && selectedExtractorMouza !== 'all')
                ? `Abiana_${selectedExtractorMouza.replace(/\s+/g, '_')}`
                : 'Abiana_Sheet';
            XLSX.writeFile(wb, `${filePrefix}_${Date.now()}.xlsx`);
        };
    }

    if (makeReport) {
        makeReport.onclick = () => {
            updateReportMouzaHeaders();
            const filtered = getFilteredExtractorBills();
            if (filtered.length > extractorDisplayLimit) {
                renderExtractorTable(filtered, true);
                window.addEventListener('afterprint', () => {
                    renderExtractorTable(getFilteredExtractorBills());
                }, { once: true });
            }
            window.print();
        };
    }

    if (btnPrintReceivingParchi) {
        btnPrintReceivingParchi.onclick = () => openReceivingParchiModal();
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
    setupManualPeriodMetaControls();
}

function renderExtractorTable(data, forceShowAll = false) {
    const tableBody = document.getElementById('tableBody');
    if (!tableBody) return;
    tableBody.innerHTML = '';
    lastRenderedExtractorBills = Array.isArray(data) ? data : [];

    applyPatwariLanguageUI();
    updateReportMouzaHeaders();

    if (!data || data.length === 0) {
        const emptyTr = document.createElement('tr');
        emptyTr.innerHTML = `
            <td colspan="11" class="text-center py-4 text-muted">
                <div class="fw-bold fs-6">کوئی ریکارڈ موجود نہیں ہے / No bills available</div>
                <small>پی ڈی ایف فائل منتخب کر کے کلاؤڈ پر محفوظ کریں یا موضع تبدیل کریں</small>
            </td>
        `;
        tableBody.appendChild(emptyTr);
        updateDashboard();
        return;
    }

    const isUrdu = (selectedPatwariLang === 'urdu');
    const limit = forceShowAll ? data.length : Math.min(data.length, extractorDisplayLimit);
    const frag = document.createDocumentFragment();

    for (let i = 0; i < limit; i++) {
        const b = data[i];
        const tr = document.createElement('tr');
        const st = (b.status || 'UNPAID').toUpperCase();
        const badgeClass = (st === 'PAID') ? 'badge-paid' : 'badge-unpaid';
        const statusLabel = isUrdu ? (st === 'PAID' ? 'ادا شدہ' : 'غیر ادا شدہ') : st;
        const displayName = isUrdu ? getDisplayUrdu(b.name || '') : (b.name || '');
        const displayFather = isUrdu ? getDisplayUrdu(b.father || '') : (b.father || '');
        const displayQaum = b.qaum ? (isUrdu ? getDisplayUrdu(b.qaum) : b.qaum) : '';
        const displayArea = formatDisplayArea(b.area || '', isUrdu);
        const psidHtml = isUrdu ? `<span class="psid-ltr">${escapeBillHtml(b.psid || '')}</span>` : escapeBillHtml(b.psid || '');

        tr.innerHTML = `
            <td>${i + 1}</td>
            <td contenteditable="true" class="edit-cell fw-bold" data-id="${escapeBillHtml(b.id || '')}" data-row-idx="${i}" data-key="name">${escapeBillHtml(displayName)}</td>
            <td contenteditable="true" class="edit-cell" data-id="${escapeBillHtml(b.id || '')}" data-row-idx="${i}" data-key="father">${escapeBillHtml(displayFather)}</td>
            <td contenteditable="true" class="edit-cell col-qaum fw-semibold" data-id="${escapeBillHtml(b.id || '')}" data-row-idx="${i}" data-key="qaum">${escapeBillHtml(displayQaum)}</td>
            <td contenteditable="true" class="edit-cell col-psid" data-id="${escapeBillHtml(b.id || '')}" data-row-idx="${i}" data-key="psid">${psidHtml}</td>
            <td contenteditable="true" class="edit-cell col-khata" data-id="${escapeBillHtml(b.id || '')}" data-row-idx="${i}" data-key="khata">${escapeBillHtml(b.khata || '')}</td>
            <td contenteditable="true" class="edit-cell col-within text-primary fw-bold" data-id="${escapeBillHtml(b.id || '')}" data-row-idx="${i}" data-key="amount">${escapeBillHtml(b.amount || '0')}</td>
            <td contenteditable="true" class="edit-cell col-after text-danger fw-bold" data-id="${escapeBillHtml(b.id || '')}" data-row-idx="${i}" data-key="late">${escapeBillHtml(b.late || '0')}</td>
            <td contenteditable="true" class="edit-cell col-area fw-semibold" data-id="${escapeBillHtml(b.id || '')}" data-row-idx="${i}" data-key="area">${escapeBillHtml(displayArea)}</td>
            <td class="no-print">
                <div class="d-inline-flex align-items-center gap-1 flex-nowrap">
                    <span class="${badgeClass}">${statusLabel}</span>
                    <button class="btn btn-sm btn-outline-danger border-0 py-0 px-1 fw-bold" title="Delete" onclick="window.appDeleteRow('${escapeBillHtml(b.id || '')}', ${i})">×</button>
                </div>
            </td>
            <td class="no-print">
                <button type="button" class="btn btn-sm btn-primary fw-bold btn-view-bill" onclick="window.openBillViewModal('${escapeBillHtml(b.id || '')}', ${i}, 'extractor')" title="${isUrdu ? 'اصل بل دیکھیں اور پرنٹ کریں' : 'View & Print Bill'}">
                    ${isUrdu ? '📄 بل دیکھیں' : '📄 View Bill'}
                </button>
            </td>
        `;
        frag.appendChild(tr);
    }

    if (data.length > limit) {
        const rem = data.length - limit;
        const step = Math.min(DEFAULT_TABLE_LIMIT, rem);
        const moreTr = document.createElement('tr');
        moreTr.className = 'no-print load-more-row table-light';
        moreTr.innerHTML = `
            <td colspan="11" class="text-center py-3">
                <span class="fw-bold me-2">${isUrdu ? `دکھائے گئے: ${limit.toLocaleString()} از ${data.length.toLocaleString()} بلز` : `Showing ${limit.toLocaleString()} of ${data.length.toLocaleString()} bills`}</span>
                <button type="button" class="btn btn-sm btn-outline-primary fw-bold me-1" id="btnExtShowMore">${isUrdu ? `مزید ${step} دیکھیں` : `Show +${step}`}</button>
                <button type="button" class="btn btn-sm btn-primary fw-bold" id="btnExtShowAll">${isUrdu ? `تمام دیکھیں (${data.length.toLocaleString()})` : `Show All (${data.length.toLocaleString()})`}</button>
            </td>
        `;
        frag.appendChild(moreTr);
    }

    tableBody.appendChild(frag);

    const btnMore = document.getElementById('btnExtShowMore');
    if (btnMore) {
        btnMore.onclick = () => {
            extractorDisplayLimit += DEFAULT_TABLE_LIMIT;
            renderExtractorTable(lastRenderedExtractorBills);
        };
    }
    const btnAll = document.getElementById('btnExtShowAll');
    if (btnAll) {
        btnAll.onclick = () => {
            extractorDisplayLimit = lastRenderedExtractorBills.length;
            renderExtractorTable(lastRenderedExtractorBills, true);
        };
    }

    if (!tableBody.dataset.editDelegated) {
        tableBody.dataset.editDelegated = '1';
        tableBody.addEventListener('focusin', (e) => {
            const cell = e.target.closest('.edit-cell');
            if (cell && cell.dataset.initial === undefined) {
                cell.dataset.initial = cell.innerText.trim();
            }
        });
        tableBody.addEventListener('focusout', (e) => {
            const cell = e.target.closest('.edit-cell');
            if (!cell) return;
            const docId = cell.dataset.id || '';
            const rowIdx = Number(cell.dataset.rowIdx ?? -1);
            const key = cell.dataset.key;
            let val = cell.innerText.trim();
            const initial = (cell.dataset.initial || '').trim();
            if ((docId || rowIdx >= 0) && val !== initial) {
                cell.dataset.initial = val;
                if (key === 'area') val = normalizeAreaForStorage(val);
                updateBillCell(docId, key, val, rowIdx);
            }
        });
        const moveCaretToCellEnd = (el) => {
            try {
                const range = document.createRange();
                range.selectNodeContents(el);
                range.collapse(false);
                const sel = window.getSelection();
                if (sel) {
                    sel.removeAllRanges();
                    sel.addRange(range);
                }
            } catch (err) {}
        };
        const findVerticalEditCell = (currentCell, step) => {
            const key = currentCell?.dataset?.key;
            let tr = currentCell?.closest('tr');
            if (!key || !tr) return null;
            while (tr) {
                tr = step > 0 ? tr.nextElementSibling : tr.previousElementSibling;
                if (!tr) break;
                const candidate = tr.querySelector(`.edit-cell[data-key="${key}"]`);
                if (candidate) return candidate;
            }
            return null;
        };
        tableBody.addEventListener('keydown', (e) => {
            const cell = e.target.closest ? e.target.closest('.edit-cell') : null;
            if (!cell) return;
            const key = cell.dataset.key || '';

            if (key === 'qaum' && (e.key === 'Tab' || e.key === 'Enter' || e.key === 'ArrowDown' || e.key === 'ArrowUp')) {
                e.preventDefault();
                const step = ((e.key === 'Tab' && e.shiftKey) || e.key === 'ArrowUp') ? -1 : 1;
                const nextCell = findVerticalEditCell(cell, step);
                if (nextCell) {
                    nextCell.focus();
                    moveCaretToCellEnd(nextCell);
                    try { nextCell.scrollIntoView({ block: 'nearest', behavior: 'smooth' }); } catch (err) {}
                } else {
                    cell.blur();
                }
                return;
            }

            if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
                const step = (e.key === 'ArrowUp') ? -1 : 1;
                const nextCell = findVerticalEditCell(cell, step);
                if (nextCell) {
                    e.preventDefault();
                    nextCell.focus();
                    moveCaretToCellEnd(nextCell);
                    try { nextCell.scrollIntoView({ block: 'nearest', behavior: 'smooth' }); } catch (err) {}
                }
                return;
            }

            if (e.key === 'Enter') {
                e.preventDefault();
                cell.blur();
            }
        });
    }

    applyColumnVisibility();
    updateDashboard();
}

window.appDeleteRow = (docId, idx) => {
    deleteBill(docId, idx);
};

function computeDashboardMetrics(scopedBills) {
    const list = Array.isArray(scopedBills) ? scopedBills : [];
    let totalAmount = 0;
    let paidAmount = 0;
    let paidCount = 0;
    let totalMarlas = 0;

    for (let i = 0; i < list.length; i++) {
        const b = list[i];
        const amt = parseFloat(String(b.amount || '0').replace(/,/g, '')) || 0;
        totalAmount += amt;
        if ((b.status || '').toUpperCase() === 'PAID') {
            paidCount++;
            paidAmount += amt;
        }
        totalMarlas += parseAreaToMarlas(b.area);
    }

    const totalCount = list.length;
    const unpaidCount = totalCount - paidCount;
    const unpaidAmount = Math.max(0, totalAmount - paidAmount);
    const recoveryPct = totalCount > 0
        ? Number(((paidCount / totalCount) * 100).toFixed(1))
        : 0;
    const dupeInfo = getExtractorDuplicatePersonInfo(list);

    return {
        totalCount,
        paidCount,
        unpaidCount,
        recoveryPct,
        totalAmount,
        paidAmount,
        unpaidAmount,
        totalMarlas,
        dupeInfo
    };
}

function applyUnifiedDashboardValues(cfg) {
    const {
        scopedBills,
        ids,
        dupesActive,
        activeStatusFilter
    } = cfg;

    const metrics = computeDashboardMetrics(scopedBills);
    const isUrdu = (selectedPatwariLang === 'urdu');

    const totalEl = document.getElementById(ids.total);
    const totalLbl = document.getElementById(ids.totalLabel);
    const paidEl = document.getElementById(ids.paid);
    const paidLbl = document.getElementById(ids.paidLabel);
    const unpaidEl = document.getElementById(ids.unpaid);
    const unpaidLbl = document.getElementById(ids.unpaidLabel);
    const recoveryEl = document.getElementById(ids.recovery);
    const recoveryLbl = document.getElementById(ids.recoveryLabel);
    const amountEl = document.getElementById(ids.amount);
    const amountLbl = document.getElementById(ids.amountLabel);
    const amountBreakEl = document.getElementById(ids.amountBreakdown);
    const areaEl = document.getElementById(ids.area);
    const areaLbl = document.getElementById(ids.areaLabel);
    const acresEl = document.getElementById(ids.acres);
    const dupesEl = document.getElementById(ids.dupes);
    const dupesLbl = document.getElementById(ids.dupesLabel);
    const dupesSubEl = document.getElementById(ids.dupesSub);
    const dupesHintEl = document.getElementById(ids.dupesHint);
    const btnDupes = document.getElementById(ids.btnDupes);
    const btnPaid = document.getElementById(ids.btnPaid);
    const btnUnpaid = document.getElementById(ids.btnUnpaid);

    if (totalLbl) totalLbl.innerText = isUrdu ? 'کل بلز (Total Bills)' : 'Total Bills';
    if (totalEl) totalEl.innerText = metrics.totalCount.toLocaleString();

    if (paidLbl) paidLbl.innerText = isUrdu ? 'ادائیگی شدہ' : 'Paid';
    if (paidEl) paidEl.innerText = metrics.paidCount.toLocaleString();

    if (unpaidLbl) unpaidLbl.innerText = isUrdu ? 'بقایا / غیر ادا' : 'Unpaid';
    if (unpaidEl) unpaidEl.innerText = metrics.unpaidCount.toLocaleString();

    if (recoveryLbl) recoveryLbl.innerText = isUrdu ? 'ریکوری فیصد' : 'Recovery %';
    if (recoveryEl) recoveryEl.innerText = `${metrics.recoveryPct}%`;

    if (amountLbl) amountLbl.innerText = isUrdu ? 'کل رقم (مقررہ تاریخ تک)' : 'Total Collection (Within)';
    if (amountEl) amountEl.innerText = "PKR " + metrics.totalAmount.toLocaleString();
    if (amountBreakEl) {
        if (metrics.totalAmount > 0) {
            amountBreakEl.innerText = isUrdu
                ? `وصول شدہ: PKR ${metrics.paidAmount.toLocaleString()} | بقایا: PKR ${metrics.unpaidAmount.toLocaleString()}`
                : `Paid: PKR ${metrics.paidAmount.toLocaleString()} | Unpaid: PKR ${metrics.unpaidAmount.toLocaleString()}`;
            amountBreakEl.classList.remove('d-none');
        } else {
            amountBreakEl.innerText = '';
            amountBreakEl.classList.add('d-none');
        }
    }

    if (areaLbl) areaLbl.innerText = isUrdu ? 'کل رقبہ (Total Area)' : 'Total Area (Raqba)';
    if (areaEl) {
        areaEl.setAttribute('dir', isUrdu ? 'rtl' : 'ltr');
        areaEl.innerText = formatTotalKanalMarla(metrics.totalMarlas, isUrdu);
    }
    if (acresEl) {
        acresEl.setAttribute('dir', isUrdu ? 'rtl' : 'ltr');
        acresEl.innerText = formatTotalAcreKanalMarla(metrics.totalMarlas, isUrdu);
    }

    if (dupesLbl) dupesLbl.innerText = isUrdu ? 'ڈپلیکیٹس (Duplicates)' : 'Duplicates';
    if (dupesEl) dupesEl.innerText = metrics.dupeInfo.rowCount.toLocaleString();
    if (dupesSubEl) {
        if (metrics.dupeInfo.groupCount > 0) {
            dupesSubEl.innerText = isUrdu
                ? `(${metrics.dupeInfo.groupCount.toLocaleString()} افراد)`
                : `(${metrics.dupeInfo.groupCount.toLocaleString()} people)`;
            dupesSubEl.classList.remove('d-none');
        } else {
            dupesSubEl.innerText = '';
            dupesSubEl.classList.add('d-none');
        }
    }

    const dupesFilterOn = !!(dupesActive && metrics.dupeInfo.rowCount > 0);
    if (dupesHintEl) {
        dupesHintEl.classList.toggle('d-none', metrics.dupeInfo.rowCount === 0);
        dupesHintEl.innerText = dupesFilterOn
            ? (isUrdu ? 'تمام دکھائیں' : 'Show All')
            : (isUrdu ? 'فلٹر' : 'Filter');
    }

    if (btnDupes) {
        btnDupes.classList.toggle('has-dupes', metrics.dupeInfo.rowCount > 0);
        btnDupes.classList.toggle('active', dupesFilterOn);
        btnDupes.setAttribute('aria-pressed', String(dupesFilterOn));
    }

    if (btnPaid) {
        const isPaidActive = activeStatusFilter === 'paid';
        btnPaid.classList.toggle('active', isPaidActive);
        btnPaid.setAttribute('aria-pressed', String(isPaidActive));
    }
    if (btnUnpaid) {
        const isUnpaidActive = activeStatusFilter === 'unpaid';
        btnUnpaid.classList.toggle('active', isUnpaidActive);
        btnUnpaid.setAttribute('aria-pressed', String(isUnpaidActive));
    }

    return metrics;
}

function updateDashboard() {
    if (!document.getElementById('statTotal')) return;
    const scoped = getMouzaScopedExtractorBills();
    const preDupe = getExtractorDuplicatePersonInfo(scoped);
    if (showingOnlyExtractorDuplicates && preDupe.rowCount === 0) {
        showingOnlyExtractorDuplicates = false;
    }

    const metrics = applyUnifiedDashboardValues({
        scopedBills: scoped,
        dupesActive: showingOnlyExtractorDuplicates,
        activeStatusFilter: extractorStatusFilter,
        ids: {
            total: 'statTotal',
            totalLabel: 'statTotalLabel',
            paid: 'statPaid',
            paidLabel: 'statPaidLabel',
            unpaid: 'statUnpaid',
            unpaidLabel: 'statUnpaidLabel',
            recovery: 'statRecovery',
            recoveryLabel: 'statRecoveryLabel',
            amount: 'statTotalAmount',
            amountLabel: 'statTotalAmountLabel',
            amountBreakdown: 'statAmountBreakdown',
            area: 'statTotalArea',
            areaLabel: 'statTotalAreaLabel',
            acres: 'statTotalAcres',
            dupes: 'statDupes',
            dupesLabel: 'statDupesLabel',
            dupesSub: 'statDupesSub',
            dupesHint: 'statDupesFilterHint',
            btnDupes: 'btnFilterDupes',
            btnPaid: 'btnFilterPaidExtractor',
            btnUnpaid: 'btnFilterUnpaidExtractor'
        }
    });

    updateExtractorDupesFilterBanner(metrics.dupeInfo);
    updateExtractorStatusFilterBanner();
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
            if (e.target.dataset.id === 'qaum') {
                setQaumColumnVisible(e.target.checked);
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
        const cells = document.querySelectorAll(`#mainTable tbody tr:not(.load-more-row) td:nth-child(${col.index})`);
        
        headers.forEach(h => col.visible ? h.classList.remove('hidden-col') : h.classList.add('hidden-col'));
        cells.forEach(c => col.visible ? c.classList.remove('hidden-col') : c.classList.add('hidden-col'));
    });
}

function recordHistorySnapshot() {
    try {
        historyStack.push(JSON.stringify(billData));
        const maxHistory = billData.length > 2000 ? 10 : 40;
        while (historyStack.length > maxHistory) historyStack.shift();
        redoStack = [];
    } catch (e) {}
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
    const mMouzaFilterBtn = document.getElementById('mMouzaFilterBtn');
    const mMouzaFilterMenu = document.getElementById('mMouzaFilterMenu');
    const mLangFilter = document.getElementById('mLangFilter');
    const mStatusFilter = document.getElementById('mStatusFilter');

    applyPatwariLanguageUI();
    populateMouzaDropdowns();
    setupGovExtensionBridge();
    setupManualPeriodMetaControls();

    if (btnProcessExcel) btnProcessExcel.onclick = () => processExcelFile(null);
    if (mSearchInput) {
        mSearchInput.oninput = () => {
            mgmtDisplayLimit = DEFAULT_TABLE_LIMIT;
            mFilter();
        };
    }
    if (mStatusFilter) {
        mStatusFilter.onchange = () => {
            mgmtDisplayLimit = DEFAULT_TABLE_LIMIT;
            mFilter();
        };
    }
    if (mMouzaFilterMenu) {
        mMouzaFilterMenu.onclick = async (e) => {
            const delBtn = e.target.closest('[data-delete-mouza]');
            if (delBtn) {
                e.preventDefault();
                e.stopPropagation();
                const targetMouza = delBtn.getAttribute('data-delete-mouza');
                if (mMouzaFilterBtn && window.bootstrap && window.bootstrap.Dropdown) {
                    const dd = window.bootstrap.Dropdown.getInstance(mMouzaFilterBtn);
                    if (dd) dd.hide();
                }
                if (targetMouza) {
                    await clearAllBills(targetMouza);
                }
                return;
            }

            const selBtn = e.target.closest('[data-mouza]');
            if (selBtn) {
                e.preventDefault();
                selectedManagementMouza = selBtn.getAttribute('data-mouza') || 'all';
                showingOnlyRecentlyAdded = false;
                showingOnlyMgmtDuplicates = false;
                updateAddedKhatasFilterBanner();
                mgmtDisplayLimit = DEFAULT_TABLE_LIMIT;
                const savedKey = getUserSelectedMouzaKey(activeUid);
                if (savedKey) {
                    try { sessionStorage.setItem(savedKey, selectedManagementMouza); } catch (err) {}
                }
                populateMouzaDropdowns();
                mFilter();
                if (mMouzaFilterBtn && window.bootstrap && window.bootstrap.Dropdown) {
                    const dd = window.bootstrap.Dropdown.getInstance(mMouzaFilterBtn);
                    if (dd) dd.hide();
                }
                if (selectedPatwariLang === 'urdu') {
                    translatePatwariNamesInBackground();
                }
            }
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
            if (selectedPatwariLang === 'urdu') {
                translatePatwariNamesInBackground();
            }
        };
    }

    const btnFilterDupesMgmt = document.getElementById('btnFilterDupesMgmt');
    if (btnFilterDupesMgmt && !btnFilterDupesMgmt.dataset.bound) {
        btnFilterDupesMgmt.dataset.bound = '1';
        btnFilterDupesMgmt.onclick = () => toggleMgmtDuplicatesFilter();
        btnFilterDupesMgmt.onkeydown = (e) => {
            if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                toggleMgmtDuplicatesFilter();
            }
        };
    }

    const btnClearMgmtDupes = document.getElementById('btnClearMgmtDupesFilter');
    if (btnClearMgmtDupes && !btnClearMgmtDupes.dataset.bound) {
        btnClearMgmtDupes.dataset.bound = '1';
        btnClearMgmtDupes.onclick = () => clearMgmtDuplicatesFilter();
    }

    const btnFilterAllMgmt = document.getElementById('btnFilterAllMgmt');
    if (btnFilterAllMgmt && !btnFilterAllMgmt.dataset.bound) {
        btnFilterAllMgmt.dataset.bound = '1';
        const resetMgmtView = () => {
            showingOnlyMgmtDuplicates = false;
            showingOnlyRecentlyAdded = false;
            if (mStatusFilter) mStatusFilter.value = 'all';
            mgmtDisplayLimit = DEFAULT_TABLE_LIMIT;
            updateAddedKhatasFilterBanner();
            mFilter();
        };
        btnFilterAllMgmt.onclick = resetMgmtView;
        btnFilterAllMgmt.onkeydown = (e) => {
            if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                resetMgmtView();
            }
        };
    }

    const btnFilterPaidMgmt = document.getElementById('btnFilterPaidMgmt');
    if (btnFilterPaidMgmt && !btnFilterPaidMgmt.dataset.bound) {
        btnFilterPaidMgmt.dataset.bound = '1';
        const togglePaidMgmt = () => {
            if (!mStatusFilter) return;
            mStatusFilter.value = (mStatusFilter.value === 'paid') ? 'all' : 'paid';
            mgmtDisplayLimit = DEFAULT_TABLE_LIMIT;
            mFilter();
        };
        btnFilterPaidMgmt.onclick = togglePaidMgmt;
        btnFilterPaidMgmt.onkeydown = (e) => {
            if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                togglePaidMgmt();
            }
        };
    }

    const btnFilterUnpaidMgmt = document.getElementById('btnFilterUnpaidMgmt');
    if (btnFilterUnpaidMgmt && !btnFilterUnpaidMgmt.dataset.bound) {
        btnFilterUnpaidMgmt.dataset.bound = '1';
        const toggleUnpaidMgmt = () => {
            if (!mStatusFilter) return;
            mStatusFilter.value = (mStatusFilter.value === 'unpaid') ? 'all' : 'unpaid';
            mgmtDisplayLimit = DEFAULT_TABLE_LIMIT;
            mFilter();
        };
        btnFilterUnpaidMgmt.onclick = toggleUnpaidMgmt;
        btnFilterUnpaidMgmt.onkeydown = (e) => {
            if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                toggleUnpaidMgmt();
            }
        };
    }
}

function cleanVal(val) {
    if (val === undefined || val === null) return "";
    let s = String(val).trim();
    if (!s) return "";
    if (s.endsWith('.0')) s = s.substring(0, s.length - 2);
    return s.replace(/^0+/, '') || "0";
}

// ==========================================================================
// GOV PORTAL CHROME EXTENSION BRIDGE (management.html)
// ==========================================================================
const EXTENSION_STORE_URL = 'https://chromewebstore.google.com/detail/abiana-pro-gov-sync-helpe/dpedliaaadhoanbieochfjjpcfnfikea?authuser=0&hl=en';
let isExtensionInstalled = false;
let govExtensionBridgeBound = false;
let govFetchInFlight = false;
let govFetchTimeoutId = null;
let govProgressIntervalId = null;
let govProgressHideTimerId = null;
let govProgressPct = 0;
let govProgressStartAt = 0;
const GOV_FETCH_DEFAULT_BTN_TEXT = '⚡ Fetch & Sync from Gov Site (گورنمنٹ سائٹ سے براہِ راست سنک کریں)';

function renderGovProgressUI(pct, text, isComplete = false) {
    const loadingBox = document.getElementById('govExtLoadingBox');
    const bar = document.getElementById('govExtProgressBar');
    const textEl = document.getElementById('govExtLoadingText');
    const metaEl = document.getElementById('govExtProgressMeta');
    const spinner = document.getElementById('govExtSpinner');
    if (!loadingBox) return;

    const clamped = Math.max(0, Math.min(100, Math.round(Number(pct) || 0)));
    govProgressPct = clamped;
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
            const elapsedSec = govProgressStartAt > 0
                ? Math.max(1, Math.floor((Date.now() - govProgressStartAt) / 1000))
                : 0;
            metaEl.className = 'small fw-bold text-primary';
            metaEl.innerText = elapsedSec > 0 ? `${clamped}% • ${elapsedSec}s` : `${clamped}%`;
        }
    }
}

function startGovProgressTicker() {
    if (govProgressIntervalId) {
        clearInterval(govProgressIntervalId);
        govProgressIntervalId = null;
    }
    if (govProgressHideTimerId) {
        clearTimeout(govProgressHideTimerId);
        govProgressHideTimerId = null;
    }
    govProgressStartAt = Date.now();
    govProgressPct = 10;
    renderGovProgressUI(10, '⏳ گورنمنٹ پورٹل سے ڈیٹا اٹھایا جا رہا ہے اور کلاؤڈ اپڈیٹ ہو رہا ہے...', false);

    govProgressIntervalId = setInterval(() => {
        if (!govFetchInFlight) return;
        const nextPct = govProgressPct < 76
            ? Math.min(76, govProgressPct + (govProgressPct < 40 ? 4 : 2))
            : govProgressPct;
        renderGovProgressUI(nextPct, null, false);
    }, 450);
}

function advanceGovProgress(pct, text) {
    const targetPct = Math.max(govProgressPct, Math.min(96, Number(pct) || govProgressPct));
    renderGovProgressUI(targetPct, text, false);
}

function stopGovProgress(isSuccess, completeText = '') {
    if (govProgressIntervalId) {
        clearInterval(govProgressIntervalId);
        govProgressIntervalId = null;
    }
    govFetchInFlight = false;
    const btn = document.getElementById('btnFetchSyncGovData');
    if (btn) {
        btn.disabled = false;
        btn.innerText = GOV_FETCH_DEFAULT_BTN_TEXT;
    }

    const loadingBox = document.getElementById('govExtLoadingBox');
    if (!loadingBox) return;

    if (isSuccess) {
        renderGovProgressUI(100, completeText || '✅ تمام ریکارڈز کامیابی سے اپڈیٹ ہو گئے ہیں!', true);
        if (govProgressHideTimerId) clearTimeout(govProgressHideTimerId);
        govProgressHideTimerId = setTimeout(() => {
            govProgressHideTimerId = null;
            if (!govFetchInFlight) {
                loadingBox.classList.add('d-none');
                loadingBox.classList.remove('is-complete');
            }
        }, 4500);
    } else {
        loadingBox.classList.add('d-none');
        loadingBox.classList.remove('is-complete');
    }
}

function scheduleGovFetchTimeout() {
    if (govFetchTimeoutId) {
        clearTimeout(govFetchTimeoutId);
    }
    govFetchTimeoutId = setTimeout(() => {
        govFetchTimeoutId = null;
        if (!govFetchInFlight) return;
        stopGovProgress(false);
        const timeoutMsg = "گورنمنٹ پورٹل سے مقررہ وقت میں جواب موصول نہیں ہوا۔ براہ کرم یقینی بنائیں کہ ایکسٹینشن فعال ہے اور گورنمنٹ پورٹل کا Recovery صفحہ کھلا ہوا ہے۔";
        setGovExtensionStatusAlert(timeoutMsg, 'warning');
        alert(timeoutMsg);
    }, 30000);
}

function setGovExtensionStatusAlert(text, variant = 'info') {
    const alertEl = document.getElementById('govExtStatusAlert');
    if (!alertEl) return;
    if (!text) {
        alertEl.className = 'alert py-2 px-3 small fw-semibold mt-2 mb-0 d-none';
        alertEl.innerText = '';
        return;
    }
    alertEl.className = `alert alert-${variant} py-2 px-3 small fw-semibold mt-2 mb-0`;
    alertEl.innerText = text;
}

function setGovFetchLoadingState(isLoading) {
    govFetchInFlight = !!isLoading;
    const btn = document.getElementById('btnFetchSyncGovData');
    if (btn) {
        btn.disabled = !!isLoading;
        btn.innerText = isLoading
            ? '⏳ گورنمنٹ پورٹل سے ڈیٹا اپڈیٹ ہو رہا ہے... براہ کرم انتظار کریں'
            : GOV_FETCH_DEFAULT_BTN_TEXT;
    }
    if (isLoading) {
        startGovProgressTicker();
    } else {
        stopGovProgress(false);
    }
}

function updateGovExtensionBridgeUI() {
    const notInstalledView = document.getElementById('govExtNotInstalledView');
    const installedView = document.getElementById('govExtInstalledView');
    const installLink = document.getElementById('btnInstallGovExtension');
    const badge = document.getElementById('govExtBadge');

    if (installLink) {
        installLink.href = EXTENSION_STORE_URL;
    }
    if (notInstalledView) {
        notInstalledView.classList.toggle('d-none', isExtensionInstalled);
    }
    if (installedView) {
        installedView.classList.toggle('d-none', !isExtensionInstalled);
    }
    if (badge) {
        if (isExtensionInstalled) {
            badge.className = 'badge bg-success-subtle text-success border border-success align-self-start align-self-md-center';
            badge.innerText = 'Extension Active ✓';
        } else {
            badge.className = 'badge bg-warning-subtle text-warning-emphasis border align-self-start align-self-md-center';
            badge.innerText = 'Extension Required';
        }
    }
}

function base64ToExcelFile(base64Str, fileName = 'gov_recovery.xlsx') {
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

function classifyPatwariStatusValue(statusRaw) {
    const statusEx = String(statusRaw || '').toUpperCase().trim();
    if (!statusEx) return 'UNPAID';
    if (statusEx.includes('UNPAID') || statusEx.includes('UN-PAID') || statusEx.includes('NOT PAID') || statusEx.includes('PENDING') || statusEx.includes('DUE') || statusEx.includes('غیر ادا') || statusEx.includes('بقایا')) {
        return 'UNPAID';
    }
    if (statusEx.includes('PAID') || statusEx.includes('COLLECTED') || statusEx.includes('RECOVERED') || statusEx.includes('ADA') || statusEx.includes('ادا')) {
        return 'PAID';
    }
    return 'UNPAID';
}

function normalizePatwariAmountValue(rawVal) {
    if (typeof rawVal === 'number') return isFinite(rawVal) ? String(Math.round(rawVal)) : '0';
    const cleaned = String(rawVal || '0').replace(/,/g, '').replace(/[^\d.-]/g, '');
    const num = parseFloat(cleaned);
    return isFinite(num) ? String(Math.round(num)) : '0';
}

function getNormalizedRecordField(obj, candidateKeys) {
    if (!obj || typeof obj !== 'object') return '';
    const map = new Map();
    Object.keys(obj).forEach(k => {
        map.set(k.toLowerCase().replace(/[^a-z0-9\u0600-\u06FF]/g, ''), obj[k]);
    });
    for (let i = 0; i < candidateKeys.length; i++) {
        const keyNorm = String(candidateKeys[i]).toLowerCase().replace(/[^a-z0-9\u0600-\u06FF]/g, '');
        if (map.has(keyNorm)) {
            const val = map.get(keyNorm);
            if (val !== undefined && val !== null && String(val).trim() !== '') {
                return String(val).trim();
            }
        }
    }
    return '';
}

function normalizeGovJsonRow(rowObj) {
    if (!rowObj || typeof rowObj !== 'object') return null;
    const khataRaw = getNormalizedRecordField(rowObj, ['khataNo', 'khata', 'khata_no', 'Khata No.', 'Khata No', 'Khata']);
    const khata = cleanVal(khataRaw);
    if (!khata || /^(khata|total|grand|sr)$/i.test(khata)) return null;

    const statusRaw = getNormalizedRecordField(rowObj, ['status', 'Status', 'paymentStatus', 'Payment Status', 'billStatus']);
    const status = classifyPatwariStatusValue(statusRaw);
    const occupier = getNormalizedRecordField(rowObj, ['occupier', 'Occupier', 'name', 'Name', 'consumerName', 'Consumer Name']);
    const parentage = getNormalizedRecordField(rowObj, ['parentage', 'Parentage', 'fatherName', 'Father Name', 'father', 'Father']);
    const village = getNormalizedRecordField(rowObj, ['village', 'Village', 'mouza', 'Mouza', 'villageName']);
    const paidThrough = getNormalizedRecordField(rowObj, ['paidThrough', 'Paid Through', 'psid', 'PSID', 'challanNo']);

    const netReceivable = getNormalizedRecordField(rowObj, ['netReceivableAfterDues', 'netReceivable', 'Net Receivable']);
    const currentAbiana = getNormalizedRecordField(rowObj, ['currentAbiana', 'Current Abiana', 'abiana']);
    const outstanding = getNormalizedRecordField(rowObj, ['outstandingAmount', 'Outstanding Amount', 'outstanding']);
    const prevDues = getNormalizedRecordField(rowObj, ['previousDues', 'Previous Dues']);
    const genericAmt = getNormalizedRecordField(rowObj, ['amount', 'Amount', 'total', 'Total']);

    let chosenAmt = '0';
    for (const cand of [netReceivable, currentAbiana, genericAmt, outstanding, prevDues]) {
        const parsed = normalizePatwariAmountValue(cand);
        if (Number(parsed) > 0) {
            chosenAmt = parsed;
            break;
        }
    }
    if (chosenAmt === '0') {
        chosenAmt = normalizePatwariAmountValue(netReceivable || currentAbiana || genericAmt || outstanding || prevDues || '0');
    }

    return {
        khata,
        status,
        occupier,
        parentage,
        village,
        paidThrough,
        amount: chosenAmt
    };
}

function extractPatwariRecordsFromWorkbookAoa(rows) {
    if (!Array.isArray(rows) || rows.length === 0) return [];
    let headerIdx = -1;
    let colKhata = -1;
    let colStatus = -1;
    let colOccupier = -1;
    let colParentage = -1;
    let colVillage = -1;
    let colAmount = -1;
    let colPaidThrough = -1;

    const cleanTok = (v) => String(v || '').toLowerCase().replace(/[^a-z0-9\u0600-\u06FF]+/g, ' ').trim();

    const maxScan = Math.min(rows.length, 6);
    for (let r = 0; r < maxScan; r++) {
        const row = rows[r];
        if (!Array.isArray(row)) continue;
        let foundKhata = -1;
        let foundStatus = -1;
        row.forEach((cell, cIdx) => {
            const tok = cleanTok(cell);
            if (!tok) return;
            if (foundKhata < 0 && (tok === 'khata no' || tok === 'khata' || tok.includes('khata no') || tok.includes('کھاتہ'))) {
                foundKhata = cIdx;
            }
            if (foundStatus < 0 && (tok === 'status' || tok === 'payment status' || tok === 'bill status' || tok.includes('اسٹیٹس'))) {
                foundStatus = cIdx;
            }
        });
        if (foundKhata >= 0 || foundStatus >= 0) {
            headerIdx = r;
            row.forEach((cell, cIdx) => {
                const tok = cleanTok(cell);
                if (!tok) return;
                if (colKhata < 0 && (tok === 'khata no' || tok === 'khata' || tok.includes('khata'))) colKhata = cIdx;
                if (colStatus < 0 && (tok === 'status' || tok === 'payment status' || tok === 'bill status' || tok.includes('اسٹیٹس'))) colStatus = cIdx;
                if (colOccupier < 0 && (tok === 'occupier' || tok === 'consumer' || tok === 'consumer name' || tok === 'name' || tok === 'نام')) colOccupier = cIdx;
                if (colParentage < 0 && (tok === 'parentage' || tok === 'father name' || tok === 'father' || tok.includes('ولدیت'))) colParentage = cIdx;
                if (colVillage < 0 && (tok === 'village' || tok === 'village name' || tok === 'mouza' || tok === 'mauza' || tok === 'موضع')) colVillage = cIdx;
                if (colPaidThrough < 0 && (tok.includes('paid through') || tok === 'psid')) colPaidThrough = cIdx;
                if (tok === 'net receivable after dues' || tok === 'net receivable') colAmount = cIdx;
                else if (colAmount < 0 && (tok === 'current abiana' || tok === 'amount' || tok === 'outstanding amount')) colAmount = cIdx;
            });
            break;
        }
    }

    // Fallback to standard Column D (index 3) and Column O (index 14) if headers missing
    const startRow = headerIdx >= 0 ? headerIdx + 1 : 1;
    if (colKhata < 0) colKhata = 3;
    if (colStatus < 0) colStatus = 14;
    if (colVillage < 0) colVillage = 1;
    if (colOccupier < 0) colOccupier = (colKhata === 2 ? 3 : 4);
    if (colParentage < 0) colParentage = (colKhata === 2 ? 4 : 5);
    if (colPaidThrough < 0) colPaidThrough = 12;

    const extracted = [];
    for (let i = startRow; i < rows.length; i++) {
        const row = rows[i];
        if (!Array.isArray(row) || row.length < 3) continue;

        let khataEx = cleanVal(row[colKhata]);
        if (!khataEx && headerIdx < 0 && row[2] !== undefined) {
            khataEx = cleanVal(row[2]);
        }
        if (!khataEx || /^(khata|total|grand|sr)/i.test(khataEx)) continue;

        const statusRaw = row[colStatus] !== undefined ? row[colStatus] : '';
        const status = classifyPatwariStatusValue(statusRaw);
        const occupier = colOccupier >= 0 && row[colOccupier] !== undefined ? String(row[colOccupier] || '').trim() : '';
        const parentage = colParentage >= 0 && row[colParentage] !== undefined ? String(row[colParentage] || '').trim() : '';
        const village = colVillage >= 0 && row[colVillage] !== undefined ? String(row[colVillage] || '').trim() : '';
        const paidThrough = colPaidThrough >= 0 && row[colPaidThrough] !== undefined ? String(row[colPaidThrough] || '').trim() : '';
        let amount = '0';
        const amtCandidates = [
            colAmount >= 0 ? row[colAmount] : '',
            row[10],
            row[6],
            row[13],
            row[5]
        ];
        for (const cand of amtCandidates) {
            const p = normalizePatwariAmountValue(cand);
            if (Number(p) > 0) {
                amount = p;
                break;
            }
        }

        extracted.push({
            khata: khataEx,
            status,
            occupier,
            parentage,
            village,
            paidThrough,
            amount
        });
    }
    return extracted;
}

async function syncPatwariRecoveryRecords(normalizedRecords, options = {}) {
    if (!currentUser) {
        alert("پہلے لاگ ان کریں / Please log in first.");
        return null;
    }

    const scopedBills = getMouzaScopedManagementBills();
    const khataMap = new Map();
    scopedBills.forEach(item => {
        const k = cleanVal(item.khata);
        if (k) {
            if (!khataMap.has(k)) khataMap.set(k, []);
            khataMap.get(k).push(item);
        }
    });

    let matchedRecords = 0;
    let updates = 0;
    mMismatchList = [];
    recentlyAddedKhataIds.clear();
    showingOnlyRecentlyAdded = false;
    const seenMissingKeys = new Set();
    const legacyUpdates = [];
    const touchedPackIds = new Set();
    const nowIso = new Date().toISOString();

    for (let i = 0; i < normalizedRecords.length; i++) {
        const rec = normalizedRecords[i];
        if (!rec || !rec.khata) continue;

        const khataEx = rec.khata;
        const finalStatus = rec.status === 'PAID' ? 'PAID' : 'UNPAID';

        let matches = khataMap.get(khataEx);
        if (matches && matches.length > 1 && (!selectedManagementMouza || selectedManagementMouza === 'all') && rec.village) {
            const vLower = rec.village.toLowerCase().replace(/[^a-z0-9]/g, '');
            const filteredMatches = matches.filter(m => {
                const mLower = String(getBillMouza(m) || '').toLowerCase().replace(/[^a-z0-9]/g, '');
                return mLower && (mLower === vLower || mLower.includes(vLower) || vLower.includes(mLower));
            });
            if (filteredMatches.length > 0) matches = filteredMatches;
        }

        if (matches && matches.length > 0) {
            matchedRecords++;
            matches.forEach(match => {
                if ((match.status || 'UNPAID').toUpperCase() !== finalStatus) {
                    match.status = finalStatus;
                    match.updatedAt = nowIso;
                    if (match._packDocId && packDocsStore[match._packDocId]) {
                        const pBills = packDocsStore[match._packDocId].bills;
                        if (pBills[match._packIdx]) {
                            pBills[match._packIdx] = {
                                ...pBills[match._packIdx],
                                status: finalStatus,
                                updatedAt: nowIso
                            };
                            touchedPackIds.add(match._packDocId);
                        }
                    } else if (match.id) {
                        legacyUpdates.push({ id: match.id, status: finalStatus });
                    }
                    updates++;
                }
            });
        } else {
            const missKey = `${khataEx}___${String(rec.village || '').toLowerCase().trim()}`;
            if (!seenMissingKeys.has(missKey)) {
                seenMissingKeys.add(missKey);
                mMismatchList.push({
                    Khata: khataEx,
                    Name: rec.occupier || '',
                    Father: rec.parentage || '',
                    Amount: rec.amount || '0',
                    Status: finalStatus,
                    Village: rec.village || '',
                    PaidThrough: rec.paidThrough || ''
                });
            }
        }
    }

    const ops = [];
    legacyUpdates.forEach(u => ops.push({ type: 'legacy', id: u.id, status: u.status }));
    touchedPackIds.forEach(pid => {
        if (packDocsStore[pid]) {
            ops.push({ type: 'pack', id: pid, bills: packDocsStore[pid].bills });
        }
    });

    if (ops.length > 0) {
        setCloudStatus("Updating Cloud Records...");
        const chunkSize = 150;
        const totalChunks = Math.max(1, Math.ceil(ops.length / chunkSize));
        for (let i = 0; i < ops.length; i += chunkSize) {
            const batchNo = Math.floor(i / chunkSize) + 1;
            if (typeof options.onProgress === 'function') {
                const pct = 82 + Math.round((batchNo / totalChunks) * 15);
                options.onProgress(pct, `☁️ کھاتہ جات کلاؤڈ پر محفوظ ہو رہے ہیں (بیچ ${batchNo}/${totalChunks})...`);
            }
            const chunk = ops.slice(i, i + chunkSize);
            const batch = writeBatch(db);
            chunk.forEach(op => {
                const docRef = doc(db, "users", currentUser.uid, "abiana_bills", op.id);
                if (op.type === 'pack') {
                    batch.update(docRef, {
                        bills: op.bills,
                        updatedAt: nowIso
                    });
                } else {
                    batch.update(docRef, {
                        status: op.status,
                        updatedAt: nowIso
                    });
                }
            });
            await batch.commit();
        }
    }

    const totalFetched = Number(options.totalExpected) > 0 ? Number(options.totalExpected) : normalizedRecords.length;
    recordHistorySnapshot();
    renderManagementTable(getFilteredManagementBills());
    updateMismatchUI();
    updateAddedKhatasFilterBanner();
    setCloudStatus("Cloud Connected 🟢");

    const msgSummary = options.fromGovExtension
        ? `✅ گورنمنٹ سائٹ سے سنکرونائزیشن مکمل!\nکل حاصل شدہ ریکارڈز: ${totalFetched.toLocaleString()}\nمیچ شدہ کھاتہ جات: ${matchedRecords.toLocaleString()} (اسٹیٹس اپڈیٹ: ${updates.toLocaleString()})\nڈیٹا بیس میں موجود نہیں (Missing): ${mMismatchList.length.toLocaleString()}`
        : `✅ سنکرونائزیشن مکمل ہو گئی!\nپڑھے گئے ریکارڈز: ${totalFetched.toLocaleString()}\nمیچ شدہ: ${matchedRecords.toLocaleString()} | اسٹیٹس اپڈیٹ: ${updates.toLocaleString()}\nMismatched (کھاتہ نہ ملا): ${mMismatchList.length.toLocaleString()}`;
    if (!options.suppressAlert) alert(msgSummary);
    return {
        totalFetched,
        matched: matchedRecords,
        updates,
        mismatched: mMismatchList.length
    };
}

async function handleGovExtensionMessage(event) {
    const msg = event && event.data;
    if (!msg || typeof msg !== 'object') return;

    if (msg.type === 'ABIANA_EXT_PONG') {
        isExtensionInstalled = true;
        updateGovExtensionBridgeUI();
        return;
    }

    if (msg.type === 'ABIANA_GOV_DATA_PROGRESS' || msg.type === 'ABIANA_FETCH_PROGRESS') {
        if (msg.target && msg.target !== 'PATWARI_ABIANA') return;
        if (!govFetchInFlight) return;
        scheduleGovFetchTimeout();
        let nextPct = govProgressPct + 3;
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
        advanceGovProgress(Math.min(78, nextPct), liveText);
        return;
    }

    if (msg.type === 'ABIANA_GOV_DATA_RESULT') {
        if (msg.target && msg.target !== 'PATWARI_ABIANA') return;

        if (govFetchTimeoutId) {
            clearTimeout(govFetchTimeoutId);
            govFetchTimeoutId = null;
        }

        if (msg.success === true && Array.isArray(msg.rows) && msg.rows.length > 0) {
            let finalAlertText = '';
            let finalAlertVariant = 'success';
            let errorAlertText = '';
            try {
                advanceGovProgress(78, '🔄 گورنمنٹ پورٹل سے ڈیٹا موصول ہو گیا — کھاتہ جات میچ اور کلاؤڈ پر محفوظ ہو رہے ہیں...');
                const normalizedRows = msg.rows.map(normalizeGovJsonRow).filter(Boolean);
                if (normalizedRows.length === 0) {
                    throw new Error("گورنمنٹ پورٹل سے کوئی درست کھاتہ ریکارڈ نہیں ملا۔");
                }
                advanceGovProgress(82, `☁️ ${normalizedRows.length.toLocaleString()} ریکارڈز موصول — کلاؤڈ پر محفوظ ہو رہے ہیں...`);
                const syncResult = await syncPatwariRecoveryRecords(normalizedRows, {
                    fromGovExtension: true,
                    suppressAlert: true,
                    totalExpected: msg.totalExpected || normalizedRows.length,
                    onProgress: (pct, txt) => advanceGovProgress(pct, txt)
                });
                if (syncResult) {
                    finalAlertVariant = 'success';
                    finalAlertText = `✅ گورنمنٹ سائٹ سے سنک مکمل! حاصل شدہ: ${syncResult.totalFetched.toLocaleString()} | میچ شدہ: ${syncResult.matched.toLocaleString()} (اپڈیٹ: ${syncResult.updates.toLocaleString()}) | کھاتہ نہ ملا: ${syncResult.mismatched.toLocaleString()}`;
                }
            } catch (err) {
                console.error('Gov extension rows sync error:', err);
                errorAlertText = "گورنمنٹ پورٹل کے ریکارڈز پراسیس کرنے میں خرابی: " + (err?.message || err);
                finalAlertVariant = 'danger';
                finalAlertText = errorAlertText;
            } finally {
                stopGovProgress(false);
                if (finalAlertText) {
                    setGovExtensionStatusAlert(finalAlertText, finalAlertVariant);
                }
                if (errorAlertText) {
                    alert(errorAlertText);
                }
            }
            return;
        }

        if (msg.success === true && msg.fileBase64) {
            let finalAlertText = '';
            let finalAlertVariant = 'success';
            let errorAlertText = '';
            try {
                advanceGovProgress(80, '☁️ گورنمنٹ پورٹل کی فائل موصول — کھاتہ جات کلاؤڈ پر محفوظ ہو رہے ہیں...');
                const govFile = base64ToExcelFile(msg.fileBase64, msg.fileName || 'gov_recovery.xlsx');
                const syncResult = await processExcelFile(govFile, {
                    fromGovExtension: true,
                    suppressAlert: true,
                    totalExpected: msg.totalExpected,
                    onProgress: (pct, txt) => advanceGovProgress(pct, txt)
                });
                if (syncResult && typeof syncResult.updates === 'number') {
                    finalAlertVariant = 'success';
                    finalAlertText = `✅ گورنمنٹ سائٹ سے سنک مکمل! حاصل شدہ: ${(syncResult.totalFetched || 0).toLocaleString()} | میچ شدہ: ${(syncResult.matched || 0).toLocaleString()} (اپڈیٹ: ${syncResult.updates.toLocaleString()}) | کھاتہ نہ ملا: ${(syncResult.mismatched || 0).toLocaleString()}`;
                }
            } catch (err) {
                console.error('Gov extension file sync error:', err);
                errorAlertText = "گورنمنٹ پورٹل کی فائل پراسیس کرنے میں خرابی: " + (err?.message || err);
                finalAlertVariant = 'danger';
                finalAlertText = errorAlertText;
            } finally {
                stopGovProgress(false);
                if (finalAlertText) {
                    setGovExtensionStatusAlert(finalAlertText, finalAlertVariant);
                }
                if (errorAlertText) {
                    alert(errorAlertText);
                }
            }
            return;
        }

        stopGovProgress(false);
        const errMsg = (msg.errorCode === 'NO_GOV_TAB')
            ? "برائے مہربانی دوسرے ٹیب میں eabiana-irrigation.punjab.gov.pk کا Recovery صفحہ کھول کر Year, Season اور Village منتخب کر کے Filter دبائیں، پھر دوبارہ کوشش کریں۔"
            : (msg.message || "گورنمنٹ پورٹل سے ڈیٹا حاصل کرنے میں خرابی پیش آئی۔");
        setGovExtensionStatusAlert(errMsg, 'danger');
        alert(errMsg);
    }
}

function handleFetchSyncFromGovSite() {
    if (!currentUser) return alert("پہلے لاگ ان کریں / Please log in first.");
    if (govFetchInFlight) return;

    setGovExtensionStatusAlert('', 'info');
    setGovFetchLoadingState(true);
    scheduleGovFetchTimeout();

    window.postMessage({ type: 'ABIANA_FETCH_GOV_DATA', target: 'PATWARI_ABIANA' }, '*');
}

function setupGovExtensionBridge() {
    const card = document.getElementById('govAutoFetchCard');
    if (!card) return;

    const btnFetch = document.getElementById('btnFetchSyncGovData');
    if (btnFetch) {
        btnFetch.onclick = handleFetchSyncFromGovSite;
    }
    const installLink = document.getElementById('btnInstallGovExtension');
    if (installLink) {
        installLink.href = EXTENSION_STORE_URL;
    }

    if (!govExtensionBridgeBound) {
        govExtensionBridgeBound = true;
        window.addEventListener('message', handleGovExtensionMessage);
        window.addEventListener('focus', () => {
            window.postMessage({ type: 'ABIANA_EXT_PING' }, '*');
        });
    }

    updateGovExtensionBridgeUI();
    window.postMessage({ type: 'ABIANA_EXT_PING' }, '*');
    setTimeout(() => {
        if (!isExtensionInstalled) {
            window.postMessage({ type: 'ABIANA_EXT_PING' }, '*');
        }
    }, 1000);
}

async function processExcelFile(providedFile = null, options = {}) {
    if (!currentUser) {
        alert("پہلے لاگ ان کریں / Please log in first.");
        return null;
    }
    const mExcelFile = document.getElementById('mExcelFile');
    const excelSyncProgress = document.getElementById('excelSyncProgress');
    const customFile = (providedFile && typeof providedFile.arrayBuffer === 'function') ? providedFile : null;
    const file = customFile || (mExcelFile ? mExcelFile.files[0] : null);
    if (!file) {
        alert("براہ کرم ایکسل فائل منتخب کریں / Select Excel file!");
        return null;
    }

    if (excelSyncProgress) excelSyncProgress.classList.remove('d-none');
    setCloudStatus("Reading Excel...");

    try {
        const buffer = await file.arrayBuffer();
        const data = new Uint8Array(buffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
        const normalizedRecords = extractPatwariRecordsFromWorkbookAoa(rows);
        return await syncPatwariRecoveryRecords(normalizedRecords, options);
    } catch (err) {
        console.error("Excel process error:", err);
        alert("ایکسل فائل پراسیس کرنے میں خرابی / Error processing Excel file: " + err.message);
        return null;
    } finally {
        if (excelSyncProgress) excelSyncProgress.classList.add('d-none');
        setCloudStatus("Cloud Connected 🟢");
    }
}

async function addNewConsumer() {
    if (!currentUser) return alert("پہلے لاگ ان کریں / Please log in first.");
    const newKhata = document.getElementById('newKhata');
    const newName = document.getElementById('newName');
    const newFather = document.getElementById('newFather');
    const newQaum = document.getElementById('newQaum');
    const newPsid = document.getElementById('newPsid');
    const newAmount = document.getElementById('newAmount');
    const addModalEl = document.getElementById('addModal');

    const kh = (newKhata.value || '').trim();
    const nm = (newName.value || '').trim();
    const ft = (newFather.value || '').trim();
    const qm = (newQaum?.value || '').trim();
    const ps = (newPsid.value || '').trim();
    const am = (newAmount.value || '').trim();

    if (!kh || !nm) {
        return alert("کھاتہ نمبر اور نام درج کرنا لازمی ہے! / Khata and Name are required!");
    }

    const pKey = normalizePsidKey(ps);
    if (pKey && buildExistingPsidSet().has(pKey)) {
        return alert(`⚠️ یہ PSID نمبر (${pKey}) پہلے سے موجود ہے!\nڈپلیکیٹ اندراج کی اجازت نہیں ہے۔`);
    }

    setCloudStatus("Adding Record...");
    try {
        const activeMouza = (selectedManagementMouza && selectedManagementMouza !== 'all') ? selectedManagementMouza : '';
        const newDoc = {
            khata: kh,
            name: nm,
            father: ft,
            qaum: qm,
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
        if (newQaum) newQaum.value = '';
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

function renderManagementTable(data, forceShowAll = false) {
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
    const limit = forceShowAll ? data.length : Math.min(data.length, mgmtDisplayLimit);
    const frag = document.createDocumentFragment();

    for (let i = 0; i < limit; i++) {
        const item = data[i];
        const tr = document.createElement('tr');
        const st = (item.status || 'UNPAID').toUpperCase();
        tr.setAttribute('data-paid', st.toLowerCase());
        const badge = (st === 'PAID') ? 'badge-paid' : 'badge-unpaid';
        const statusLabel = isUrdu ? (st === 'PAID' ? 'ادا شدہ' : 'غیر ادا شدہ') : st;
        const displayName = isUrdu ? getDisplayUrdu(item.name || '') : (item.name || '');
        const displayFather = isUrdu ? getDisplayUrdu(item.father || '') : (item.father || '');
        const psidHtml = isUrdu ? `<span class="psid-ltr">${escapeBillHtml(item.psid || '')}</span>` : escapeBillHtml(item.psid || '');

        tr.innerHTML = `
            <td>${i + 1}</td>
            <td class="fw-bold">${escapeBillHtml(displayName)}</td>
            <td>${escapeBillHtml(displayFather)}</td>
            <td class="small">${psidHtml}</td>
            <td class="fw-bold">${escapeBillHtml(item.khata || '')}</td>
            <td class="text-primary fw-bold">${escapeBillHtml(item.amount || '0')}</td>
            <td><span class="${badge}">${statusLabel}</span></td>
            <td class="no-print">
                <div class="d-inline-flex align-items-center gap-1">
                    <button type="button" class="btn btn-sm btn-outline-primary border-0 py-0 px-1 fw-bold" title="${isUrdu ? 'ترمیم' : 'Edit'}" onclick="window.openEditConsumerModal('${escapeBillHtml(item.id || '')}', ${i})">✏️</button>
                    <button type="button" class="btn btn-sm btn-outline-danger border-0 py-0 px-1 fw-bold" title="${isUrdu ? 'حذف' : 'Delete'}" onclick="window.mDeleteRow('${escapeBillHtml(item.id || '')}', ${i})">×</button>
                </div>
            </td>
            <td class="no-print">
                <button type="button" class="btn btn-sm btn-primary fw-bold btn-view-bill" onclick="window.openBillViewModal('${escapeBillHtml(item.id || '')}', ${i}, 'management')" title="${isUrdu ? 'اصل بل دیکھیں اور پرنٹ کریں' : 'View & Print Bill'}">
                    ${isUrdu ? '📄 بل دیکھیں' : '📄 View Bill'}
                </button>
            </td>
        `;
        frag.appendChild(tr);
    }

    if (data.length > limit) {
        const rem = data.length - limit;
        const step = Math.min(DEFAULT_TABLE_LIMIT, rem);
        const moreTr = document.createElement('tr');
        moreTr.className = 'no-print load-more-row table-light';
        moreTr.innerHTML = `
            <td colspan="9" class="text-center py-3">
                <span class="fw-bold me-2">${isUrdu ? `دکھائے گئے: ${limit.toLocaleString()} از ${data.length.toLocaleString()} بلز` : `Showing ${limit.toLocaleString()} of ${data.length.toLocaleString()} bills`}</span>
                <button type="button" class="btn btn-sm btn-outline-primary fw-bold me-1" id="btnMgmtShowMore">${isUrdu ? `مزید ${step} دیکھیں` : `Show +${step}`}</button>
                <button type="button" class="btn btn-sm btn-primary fw-bold" id="btnMgmtShowAll">${isUrdu ? `تمام دیکھیں (${data.length.toLocaleString()})` : `Show All (${data.length.toLocaleString()})`}</button>
            </td>
        `;
        frag.appendChild(moreTr);
    }

    mTableBody.appendChild(frag);

    const btnMore = document.getElementById('btnMgmtShowMore');
    if (btnMore) {
        btnMore.onclick = () => {
            mgmtDisplayLimit += DEFAULT_TABLE_LIMIT;
            renderManagementTable(lastRenderedManagementBills);
        };
    }
    const btnAll = document.getElementById('btnMgmtShowAll');
    if (btnAll) {
        btnAll.onclick = () => {
            mgmtDisplayLimit = lastRenderedManagementBills.length;
            renderManagementTable(lastRenderedManagementBills, true);
        };
    }

    updateManagementDashboard();
}

window.mDeleteRow = (id, idx) => {
    deleteBill(id, idx);
};

window.openEditConsumerModal = (docId, rowIdx) => {
    const item = (docId ? billData.find(b => b.id === docId) : null) || lastRenderedManagementBills[rowIdx];
    if (!item) return;

    document.getElementById('editConsumerDocId').value = item.id || '';
    document.getElementById('editConsumerRowIdx').value = String(rowIdx ?? '');
    document.getElementById('editConsumerKhata').value = item.khata || '';
    document.getElementById('editConsumerName').value = item.name || '';
    document.getElementById('editConsumerFather').value = item.father || '';
    const qaumEl = document.getElementById('editConsumerQaum');
    if (qaumEl) qaumEl.value = item.qaum || '';
    document.getElementById('editConsumerPsid').value = item.psid || '';
    document.getElementById('editConsumerAmount').value = item.amount || '0';
    document.getElementById('editConsumerStatus').value = (item.status || 'UNPAID').toUpperCase() === 'PAID' ? 'PAID' : 'UNPAID';

    const modalEl = document.getElementById('editConsumerModal');
    if (modalEl && window.bootstrap && window.bootstrap.Modal) {
        window.bootstrap.Modal.getOrCreateInstance(modalEl).show();
    }
};

async function saveEditedConsumer() {
    if (!currentUser) return alert("پہلے لاگ ان کریں / Please log in first.");

    const docId = (document.getElementById('editConsumerDocId')?.value || '').trim();
    const rowIdx = Number(document.getElementById('editConsumerRowIdx')?.value);
    const kh = (document.getElementById('editConsumerKhata')?.value || '').trim();
    const nm = (document.getElementById('editConsumerName')?.value || '').trim();
    const ft = (document.getElementById('editConsumerFather')?.value || '').trim();
    const qm = (document.getElementById('editConsumerQaum')?.value || '').trim();
    const ps = (document.getElementById('editConsumerPsid')?.value || '').trim();
    const am = (document.getElementById('editConsumerAmount')?.value || '').trim() || '0';
    const st = (document.getElementById('editConsumerStatus')?.value || 'UNPAID').toUpperCase() === 'PAID' ? 'PAID' : 'UNPAID';

    if (!kh || !nm) {
        return alert("کھاتہ نمبر اور نام درج کرنا لازمی ہے! / Khata and Name are required!");
    }

    const item = (docId ? billData.find(b => b.id === docId) : null) || (!Number.isNaN(rowIdx) ? lastRenderedManagementBills[rowIdx] : null);
    if (!item) return;

    const pKey = normalizePsidKey(ps);
    const origKey = normalizePsidKey(item.psid || '');
    if (pKey && pKey !== origKey && buildExistingPsidSet().has(pKey)) {
        return alert(`⚠️ یہ PSID نمبر (${pKey}) پہلے سے موجود ہے!\nڈپلیکیٹ اندراج کی اجازت نہیں ہے۔`);
    }

    recordHistorySnapshot();
    setCloudStatus("Updating...");
    const nowIso = new Date().toISOString();
    const patch = {
        khata: kh,
        name: nm,
        father: ft,
        qaum: qm,
        psid: ps,
        amount: am,
        status: st,
        updatedAt: nowIso
    };

    try {
        Object.assign(item, patch);

        if (item._pendingCloud) {
            if (pendingUploadMeta && Array.isArray(pendingUploadMeta.bills)) {
                const pItem = pendingUploadMeta.bills.find(b => b.id === item.id);
                if (pItem) Object.assign(pItem, patch);
                await savePendingUploadToVault(currentUser.uid, pendingUploadMeta);
            }
        } else if (item._packDocId && packDocsStore[item._packDocId]) {
            const pack = packDocsStore[item._packDocId];
            const updatedBills = pack.bills.slice();
            if (updatedBills[item._packIdx]) {
                updatedBills[item._packIdx] = {
                    ...updatedBills[item._packIdx],
                    ...patch
                };
            }
            pack.bills = updatedBills;
            const cItem = cloudBillData.find(b => b.id === item.id);
            if (cItem) Object.assign(cItem, patch);
            const docRef = doc(db, "users", currentUser.uid, "abiana_bills", item._packDocId);
            await updateDoc(docRef, {
                bills: updatedBills,
                updatedAt: nowIso
            });
        } else if (item.id) {
            const cItem = cloudBillData.find(b => b.id === item.id);
            if (cItem) Object.assign(cItem, patch);
            const docRef = doc(db, "users", currentUser.uid, "abiana_bills", item.id);
            await updateDoc(docRef, patch);
        }

        rebuildMergedBillData();
        renderManagementTable(getFilteredManagementBills());
        setCloudStatus("Cloud Synced 🟢");

        const modalEl = document.getElementById('editConsumerModal');
        if (modalEl && window.bootstrap && window.bootstrap.Modal) {
            window.bootstrap.Modal.getOrCreateInstance(modalEl).hide();
        }
    } catch (err) {
        console.error("Edit consumer error:", err);
        setCloudStatus("Error Saving ⚠️");
        alert("تبدیلی محفوظ نہیں ہو سکی / Could not save update: " + err.message);
    }
}

function updateManagementDashboard() {
    if (!document.getElementById('mStatTotal')) return;
    const scoped = getMouzaScopedManagementBills();
    const preDupe = getExtractorDuplicatePersonInfo(scoped);
    if (showingOnlyMgmtDuplicates && preDupe.rowCount === 0) {
        showingOnlyMgmtDuplicates = false;
    }

    const mStatusFilter = document.getElementById('mStatusFilter');
    const activeStatus = mStatusFilter ? mStatusFilter.value : 'all';

    const metrics = applyUnifiedDashboardValues({
        scopedBills: scoped,
        dupesActive: showingOnlyMgmtDuplicates,
        activeStatusFilter: activeStatus,
        ids: {
            total: 'mStatTotal',
            totalLabel: 'mStatTotalLabel',
            paid: 'mStatPaid',
            paidLabel: 'mStatPaidLabel',
            unpaid: 'mStatUnpaid',
            unpaidLabel: 'mStatUnpaidLabel',
            recovery: 'mStatRecovery',
            recoveryLabel: 'mStatRecoveryLabel',
            amount: 'mStatAmount',
            amountLabel: 'mStatAmountLabel',
            amountBreakdown: 'mStatAmountBreakdown',
            area: 'mStatTotalArea',
            areaLabel: 'mStatTotalAreaLabel',
            acres: 'mStatTotalAcres',
            dupes: 'mStatDupes',
            dupesLabel: 'mStatDupesLabel',
            dupesSub: 'mStatDupesSub',
            dupesHint: 'mStatDupesFilterHint',
            btnDupes: 'btnFilterDupesMgmt',
            btnPaid: 'btnFilterPaidMgmt',
            btnUnpaid: 'btnFilterUnpaidMgmt'
        }
    });

    updateMgmtDupesFilterBanner(metrics.dupeInfo);
}

function mFilter() {
    renderManagementTable(getFilteredManagementBills());
}

function updateAddedKhatasFilterBanner() {
    const banner = document.getElementById('addedKhatasFilterBanner');
    if (!banner) return;
    const active = showingOnlyRecentlyAdded && recentlyAddedKhataIds.size > 0;
    banner.classList.toggle('d-none', !active);
    banner.classList.toggle('d-flex', active);
}

function updateMismatchUI() {
    const mismatchCard = document.getElementById('mismatchCard');
    const mismatchCount = document.getElementById('mismatchCount');
    const titleHeading = document.getElementById('mismatchTitleHeading');
    const descText = document.getElementById('mismatchDescText');
    const previewList = document.getElementById('mismatchPreviewList');
    const btnAdd = document.getElementById('btnAddMissingKhatas');
    const btnViewAdded = document.getElementById('btnViewAddedKhatas');
    const btnDownload = document.getElementById('btnDownloadMismatches');
    if (!mismatchCard) return;

    const hasMismatches = mMismatchList.length > 0;
    const hasAdded = recentlyAddedKhataIds.size > 0;

    if (!hasMismatches && !hasAdded) {
        mismatchCard.classList.add('d-none');
        return;
    }

    mismatchCard.classList.remove('d-none');

    if (hasMismatches) {
        if (titleHeading) {
            titleHeading.innerHTML = `⚠️ <span id="mismatchCount">${mMismatchList.length}</span> Missing Khatas (کھاتے موجود نہیں)`;
        } else if (mismatchCount) {
            mismatchCount.innerText = mMismatchList.length;
        }
        if (descText) {
            descText.innerText = "وہ کھاتے جو گورنمنٹ کی سائٹ پر ہیں لیکن آپ کے ڈیٹا بیس میں موجود نہیں، کیا آپ انہیں ایڈ کرنا چاہتے ہیں؟";
        }
        if (previewList) {
            previewList.classList.remove('d-none');
            const previewItems = mMismatchList.slice(0, 60);
            previewList.innerHTML = previewItems.map((m, idx) => {
                const stBadge = m.Status === 'PAID'
                    ? '<span class="badge bg-success-subtle text-success">PAID</span>'
                    : '<span class="badge bg-danger-subtle text-danger">UNPAID</span>';
                const nm = escapeBillHtml(m.Name || '-');
                const ft = escapeBillHtml(m.Father || '-');
                const kh = escapeBillHtml(m.Khata || '-');
                const amt = escapeBillHtml(m.Amount || '0');
                return `<div class="border-bottom py-1 ${idx === previewItems.length - 1 ? 'border-bottom-0' : ''}">
                    <div class="d-flex justify-content-between align-items-center gap-1">
                        <span class="fw-bold text-primary">کھاتہ #${kh}</span>
                        <span>${stBadge} <strong class="ms-1">Rs. ${amt}</strong></span>
                    </div>
                    <div class="text-dark fw-semibold text-truncate">${nm}</div>
                    <div class="text-muted text-truncate" style="font-size: 0.72rem;">ولدیت: ${ft}</div>
                </div>`;
            }).join('') + (mMismatchList.length > 60 ? `<div class="text-center text-muted pt-1 fw-bold">+${mMismatchList.length - 60} مزید کھاتے...</div>` : '');
        }
        if (btnAdd) {
            btnAdd.classList.remove('d-none');
            btnAdd.disabled = false;
            btnAdd.innerText = `➕ Add Missing Khatas (ایڈ کریں - ${mMismatchList.length})`;
        }
        if (btnDownload) btnDownload.classList.remove('d-none');
    } else {
        if (titleHeading) {
            titleHeading.innerHTML = `✅ ${recentlyAddedKhataIds.size} نئے کھاتے شامل ہو گئے`;
        }
        if (descText) {
            descText.innerText = "تمام غائب کھاتے اردو ناموں کے ساتھ کلاؤڈ ڈیٹا بیس میں شامل کر دیے گئے ہیں۔";
        }
        if (previewList) previewList.classList.add('d-none');
        if (btnAdd) btnAdd.classList.add('d-none');
        if (btnDownload) btnDownload.classList.add('d-none');
    }

    if (btnViewAdded) {
        btnViewAdded.classList.toggle('d-none', !hasAdded);
    }
}

async function addMissingKhatasToCloud() {
    if (!currentUser) return alert("پہلے لاگ ان کریں / Please log in first.");
    if (!mMismatchList || mMismatchList.length === 0) {
        return alert("ایڈ کرنے کے لیے کوئی نیا کھاتہ موجود نہیں ہے۔");
    }

    const btnAdd = document.getElementById('btnAddMissingKhatas');
    if (btnAdd) {
        btnAdd.disabled = true;
        btnAdd.innerText = "⏳ اردو ترجمہ اور کلاؤڈ محفوظ ہو رہا ہے...";
    }
    setCloudStatus("Translating & Saving...");

    try {
        const phrases = [];
        mMismatchList.forEach(item => {
            if (item.Name) phrases.push(item.Name);
            if (item.Father) phrases.push(item.Father);
        });
        const urduMap = await translatePhrasesToPureUrdu(phrases);

        const resolveUrdu = (rawVal) => {
            const key = normalizeTranslationKey(rawVal);
            if (!key || key === 'N/A' || key === '-') return '';
            return urduMap.get(key) || getDisplayUrdu(key) || key;
        };

        const activeMouza = (selectedManagementMouza && selectedManagementMouza !== 'all') ? selectedManagementMouza : '';
        const existingPsids = buildExistingPsidSet();
        const existingKhataByMouza = new Set();
        billData.forEach(b => {
            const k = cleanVal(b.khata);
            const m = String(getBillMouza(b) || '').toLowerCase().trim();
            if (k) existingKhataByMouza.add(`${m}___${k}`);
        });

        const nowIso = new Date().toISOString();
        const billsToInsert = [];

        mMismatchList.forEach(item => {
            const targetMouza = activeMouza || String(item.Village || '').trim() || 'N/A';
            const normMouzaKey = targetMouza.toLowerCase().trim();
            const khKey = cleanVal(item.Khata);
            if (!khKey || existingKhataByMouza.has(`${normMouzaKey}___${khKey}`)) return;

            const psidKey = normalizePsidKey(item.PaidThrough);
            if (psidKey && existingPsids.has(psidKey)) return;
            if (psidKey) existingPsids.add(psidKey);
            existingKhataByMouza.add(`${normMouzaKey}___${khKey}`);

            const pureUrduName = resolveUrdu(item.Name) || item.Name || 'نامعلوم';
            const pureUrduFather = resolveUrdu(item.Father) || item.Father || '';

            billsToInsert.push(sanitizeBillForStorage({
                khata: item.Khata,
                name: pureUrduName,
                father: pureUrduFather,
                qaum: '',
                psid: psidKey || '',
                amount: String(normalizePatwariAmountValue(item.Amount || '0')),
                mouza: targetMouza,
                status: item.Status === 'PAID' ? 'PAID' : 'UNPAID',
                source: 'gov_sync_missing',
                createdAt: nowIso,
                updatedAt: nowIso
            }));
        });

        if (billsToInsert.length === 0) {
            mMismatchList = [];
            updateMismatchUI();
            setCloudStatus("Cloud Connected 🟢");
            return alert("یہ کھاتے پہلے سے ڈیٹا بیس میں موجود ہیں۔");
        }

        // Group into compact pack documents per Mouza (matches Cloud Extractor & Pack architecture)
        const groupedByMouza = {};
        billsToInsert.forEach(b => {
            const mk = getBillMouza(b) || 'N/A';
            if (!groupedByMouza[mk]) groupedByMouza[mk] = [];
            groupedByMouza[mk].push(b);
        });

        recentlyAddedKhataIds.clear();
        const batchPrefix = `pack_gov_${Date.now().toString(36)}`;
        let seq = 0;

        for (const mk of Object.keys(groupedByMouza)) {
            const list = groupedByMouza[mk];
            for (let i = 0; i < list.length; i += PACK_BATCH_SIZE) {
                const slice = list.slice(i, i + PACK_BATCH_SIZE);
                const docId = `${batchPrefix}_${seq++}_${Math.random().toString(36).slice(2, 6)}`;
                const payload = {
                    __pack: true,
                    mouza: mk,
                    count: slice.length,
                    bills: slice,
                    updatedAt: nowIso
                };
                await writeFirestoreDocFast(currentUser.uid, docId, payload, 15000);
                packDocsStore[docId] = { mouza: mk, bills: slice };
                slice.forEach((billObj, idx) => {
                    const synthesizedId = `${docId}::${idx}`;
                    recentlyAddedKhataIds.add(synthesizedId);
                    cloudBillData.push({
                        ...billObj,
                        id: synthesizedId,
                        _packDocId: docId,
                        _packIdx: idx
                    });
                });
            }
        }

        mMismatchList = [];
        rebuildMergedBillData();
        const cacheKey = getUserBillsCacheKey(currentUser.uid);
        if (cacheKey) {
            try { sessionStorage.setItem(cacheKey, JSON.stringify(cloudBillData)); } catch (e) {}
        }
        populateMouzaDropdowns();
        recordHistorySnapshot();
        renderManagementTable(getFilteredManagementBills());
        updateMismatchUI();
        setCloudStatus("Cloud Connected 🟢");

        alert(`✅ ${billsToInsert.length.toLocaleString()} نئے کھاتے خالص اردو ناموں کے ساتھ کلاؤڈ ڈیٹا بیس میں شامل ہو گئے!\nاب آپ "ایڈ کیے گئے کھاتے لسٹ میں کھولیں" پر کلک کر کے انہیں فوراً ترمیم (Edit) کر سکتے ہیں۔`);
    } catch (err) {
        console.error("Add missing khatas error:", err);
        setCloudStatus("Error Saving ⚠️");
        alert("غائب کھاتے شامل کرنے میں خرابی: " + (err?.message || err));
        updateMismatchUI();
    }
}

function viewRecentlyAddedKhatasInTable() {
    if (recentlyAddedKhataIds.size === 0) {
        return alert("ابھی کوئی نیا کھاتہ ایڈ نہیں کیا گیا ہے۔");
    }
    showingOnlyRecentlyAdded = true;
    const mSearchInput = document.getElementById('mSearchInput');
    const mStatusFilter = document.getElementById('mStatusFilter');
    if (mSearchInput) mSearchInput.value = '';
    if (mStatusFilter) mStatusFilter.value = 'all';

    mgmtDisplayLimit = Math.max(DEFAULT_TABLE_LIMIT, recentlyAddedKhataIds.size);
    updateAddedKhatasFilterBanner();
    renderManagementTable(getFilteredManagementBills(), true);

    const wrapper = document.getElementById('mgmtTableWrapper');
    if (wrapper) {
        wrapper.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
}

function clearRecentlyAddedKhatasFilter() {
    showingOnlyRecentlyAdded = false;
    updateAddedKhatasFilterBanner();
    renderManagementTable(getFilteredManagementBills());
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
            const nowIso = new Date().toISOString();
            const ops = [];
            const touchedPacks = new Set();

            billData.forEach(b => {
                if (b._packDocId && packDocsStore[b._packDocId]) {
                    const pBills = packDocsStore[b._packDocId].bills;
                    if (pBills[b._packIdx]) {
                        pBills[b._packIdx].status = b.status || 'UNPAID';
                        pBills[b._packIdx].updatedAt = nowIso;
                        touchedPacks.add(b._packDocId);
                    }
                } else if (b.id) {
                    ops.push({ type: 'legacy', id: b.id, status: b.status || 'UNPAID' });
                }
            });
            touchedPacks.forEach(pid => {
                ops.push({ type: 'pack', id: pid, bills: packDocsStore[pid].bills });
            });

            const chunkSize = 150;
            for (let i = 0; i < ops.length; i += chunkSize) {
                const batch = writeBatch(db);
                ops.slice(i, i + chunkSize).forEach(op => {
                    const docRef = doc(db, "users", currentUser.uid, "abiana_bills", op.id);
                    if (op.type === 'pack') {
                        batch.update(docRef, { bills: op.bills, updatedAt: nowIso });
                    } else {
                        batch.update(docRef, { status: op.status, updatedAt: nowIso });
                    }
                });
                await batch.commit();
            }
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
            await saveBillsToFirestore(imported, currentUser.uid);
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
                        ${bill.qaum ? `
                        <tr>
                            <th>${isUrdu ? 'قوم' : 'Qaum'}</th>
                            <td>${escapeBillHtml(isUrdu ? getDisplayUrdu(bill.qaum) : bill.qaum)}</td>
                        </tr>` : ''}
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
                <div class="fw-bold" id="modalPdfLinkStatus">${isUrdu ? 'اصل PDF بلز منسلک کیے جا رہے ہیں...' : 'Linking original PDF pages...'} <span id="modalPdfLinkPct">0%</span></div>
            </div>
        `;
    }

    try {
        const { pdfId, psidPageMap, psidAreaMap, pdfRecord } = await indexAndSaveAttachedPdf(
            currentUser.uid,
            file,
            mouzaHint,
            (pct) => {
                const el = document.getElementById('modalPdfLinkPct');
                if (el) el.innerText = `${pct}%`;
            }
        );

        const statusEl = document.getElementById('modalPdfLinkStatus');
        if (pdfRecord) {
            if (statusEl) {
                statusEl.innerHTML = `${isUrdu ? '☁️ اصل PDF کلاؤڈ پر محفوظ ہو رہی ہے...' : '☁️ Saving original PDF to Cloud...'} <span id="modalPdfLinkPct">0%</span>`;
            }
            await syncPdfRecordToCloud(
                getPdfCloudContext(currentUser.uid),
                pdfRecord,
                (pct) => {
                    const el = document.getElementById('modalPdfLinkPct');
                    if (el) el.innerText = `${pct}%`;
                }
            );
        }

        if (statusEl) {
            statusEl.innerText = isUrdu ? '🔗 تمام کھاتوں سے جوڑا جا رہا ہے...' : '🔗 Linking all matching bills...';
        }
        await backfillPdfLinksOnBills(pdfId, psidPageMap, psidAreaMap, currentUser.uid);

        renderCurrentPageTable(billData);
        await openBillViewModal(docId, idx, sourceType);
    } catch (err) {
        console.error("Attach PDF error:", err);
        alert("PDF منسلک کرنے میں خرابی / Error attaching PDF: " + err.message);
        await openBillViewModal(docId, idx, sourceType);
    }
}

let activeBillModalRequest = 0;

function renderBillPdfImageView(container, bill, renderedPdf, isUrdu, docId, idx, sourceType) {
    const slipHtml = buildBillSlipHtml(bill, isUrdu);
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
}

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
            <span class="fw-bold" id="billModalLoadStatus">${isUrdu ? 'اصل بل لوڈ ہو رہا ہے...' : 'Loading original PDF bill...'}</span>
        </div>
    `;

    const modalEl = document.getElementById('viewBillModal');
    if (modalEl && typeof bootstrap !== 'undefined') {
        bootstrap.Modal.getOrCreateInstance(modalEl).show();
    }

    let pdfRecord = null;
    let renderedPdf = null;
    try {
        const mouza = getBillMouza(bill);
        pdfRecord = await getPdfRecordForBill(uid, bill, mouza, {
            mouzaAliases: getMouzaAliases(mouza),
            cloudCtx: getPdfCloudContext(uid),
            onCloudProgress: (pct) => {
                if (reqId !== activeBillModalRequest) return;
                const stEl = document.getElementById('billModalLoadStatus');
                if (stEl) {
                    stEl.innerText = isUrdu
                        ? `☁️ کلاؤڈ سے اصل PDF ڈاؤنلوڈ ہو رہی ہے... ${pct}%`
                        : `☁️ Downloading original PDF from Cloud... ${pct}%`;
                }
            }
        });
        if (pdfRecord) {
            renderedPdf = await renderOriginalPdfPage(pdfRecord, bill, 2.2);
        }
    } catch (err) {
        console.warn("Original PDF render fallback:", err);
    }

    if (reqId !== activeBillModalRequest) return;

    const slipHtml = buildBillSlipHtml(bill, isUrdu);

    if (renderedPdf && renderedPdf.dataUrl) {
        renderBillPdfImageView(container, bill, renderedPdf, isUrdu, docId, idx, sourceType);
    } else if (pdfRecord) {
        const totalPages = pdfRecord.numPages || '?';
        container.innerHTML = `
            <div class="no-print alert alert-warning d-flex flex-wrap justify-content-between align-items-center gap-2 py-2 px-3 mb-2">
                <div class="small fw-semibold">
                    ${isUrdu
                        ? `📄 اس موضع کی اصل PDF (${escapeBillHtml(pdfRecord.fileName)}) پہلے سے محفوظ ہے، مگر اس کھاتہ کا صفحہ خودکار میچ نہیں ہو سکا۔`
                        : `📄 Original PDF (${escapeBillHtml(pdfRecord.fileName)}) is already saved, but this consumer's page could not auto-match.`}
                </div>
                <div class="d-flex align-items-center gap-2 flex-wrap">
                    <div class="input-group input-group-sm" style="width: 155px;">
                        <input type="number" min="1" max="${totalPages}" id="manualPdfPageInput" class="form-control" placeholder="${isUrdu ? `صفحہ (1-${totalPages})` : `Page (1-${totalPages})`}">
                        <button type="button" class="btn btn-primary fw-bold" id="btnOpenManualPdfPage">${isUrdu ? 'کھولیں' : 'Open'}</button>
                    </div>
                    <button type="button" class="btn btn-outline-primary btn-sm fw-bold" id="btnAttachOriginalPdf">
                        ${isUrdu ? '📎 دوسری PDF منسلک کریں' : '📎 Attach Other PDF'}
                    </button>
                    <input type="file" id="modalAttachPdfInput" accept="application/pdf" class="d-none">
                </div>
            </div>
            ${slipHtml}
        `;

        const btnOpenPage = document.getElementById('btnOpenManualPdfPage');
        const pageInp = document.getElementById('manualPdfPageInput');
        if (btnOpenPage && pageInp) {
            btnOpenPage.onclick = async () => {
                const chosen = parseInt(pageInp.value, 10);
                if (!chosen || chosen < 1) return;
                const manualRender = await renderOriginalPdfPage(pdfRecord, bill, 2.2, chosen).catch(() => null);
                if (manualRender && manualRender.dataUrl) {
                    renderBillPdfImageView(container, bill, manualRender, isUrdu, docId, idx, sourceType);
                }
            };
        }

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
    } else {
        container.innerHTML = `
            <div class="no-print alert alert-info d-flex flex-wrap justify-content-between align-items-center gap-2 py-2 px-3 mb-2">
                <div class="small fw-semibold">
                    ${isUrdu
                        ? '📎 اصل PDF بل دیکھنے کے لیے اپنی ابیانہ PDF فائل ایک بار منسلک کریں (خودکار تمام کھاتوں اور کلاؤڈ سے جڑ جائے گی):'
                        : '📎 Attach your Abiana PDF file once to view & print the original PDF bill page for all consumers (saves to Cloud):'}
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
    const filtered = getFilteredManagementBills();
    if (filtered.length > mgmtDisplayLimit) {
        renderManagementTable(filtered, true);
        window.addEventListener('afterprint', () => {
            renderManagementTable(getFilteredManagementBills());
        }, { once: true });
    }
    window.print();
};

// Global window attachments
window.addNewConsumer = addNewConsumer;
window.saveEditedConsumer = saveEditedConsumer;
window.processExcelFile = processExcelFile;
window.mClearAll = () => clearAllBills(selectedManagementMouza);
window.downloadMismatches = downloadMismatches;
window.mUndo = mUndo;
window.exportFullData = exportFullData;
window.importFullData = importFullData;
window.mFilter = mFilter;
window.applyRoleUI = applyRoleUI;
window.openBillViewModal = openBillViewModal;

function setupSupportDonateSection() {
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
// =================================================================
// RECEIVING PARCHI PRINT FEATURE (Traditional Urdu Slip A4 Grid)
// =================================================================
const PARCHI_STORAGE_KEYS = {
    season: 'abiana_parchi_season',
    year: 'abiana_parchi_year',
    tehsilDistrict: 'abiana_parchi_tehsil_district',
    slipsPerPage: 'abiana_parchi_slips_per_page'
};
const VALID_PARCHI_PER_PAGE = [10, 12, 15, 16, 18, 20];

function readReceivingParchiStoredSettings() {
    const defaultYear = String(new Date().getFullYear());
    let season = 'ربیع';
    let year = defaultYear;
    let tehsilDistrict = '';
    let slipsPerPage = 12;
    try {
        const s = localStorage.getItem(PARCHI_STORAGE_KEYS.season);
        if (s === 'ربیع' || s === 'خریف') season = s;
        const y = localStorage.getItem(PARCHI_STORAGE_KEYS.year);
        if (y && y.trim()) year = y.trim();
        const td = localStorage.getItem(PARCHI_STORAGE_KEYS.tehsilDistrict);
        if (td !== null) tehsilDistrict = td.trim();
        const spp = parseInt(localStorage.getItem(PARCHI_STORAGE_KEYS.slipsPerPage) || '12', 10);
        if (VALID_PARCHI_PER_PAGE.includes(spp)) slipsPerPage = spp;
    } catch (e) {}
    return { season, year, tehsilDistrict, slipsPerPage };
}

function saveReceivingParchiSettingsFromModal() {
    const season = (document.getElementById('parchiSeasonSelect')?.value === 'خریف') ? 'خریف' : 'ربیع';
    const year = (document.getElementById('parchiYearInput')?.value || String(new Date().getFullYear())).trim();
    const tehsilDistrict = (document.getElementById('parchiTehsilDistrictInput')?.value || '').trim();
    const mouzaOverride = (document.getElementById('parchiMouzaOverrideInput')?.value || '').trim();
    const rawSpp = parseInt(document.getElementById('parchiSlipsPerPageSelect')?.value || '12', 10);
    const slipsPerPage = VALID_PARCHI_PER_PAGE.includes(rawSpp) ? rawSpp : 12;
    const checkedFilter = document.querySelector('input[name="parchiRecordFilter"]:checked');
    const recordFilter = checkedFilter ? checkedFilter.value : 'current';

    try {
        localStorage.setItem(PARCHI_STORAGE_KEYS.season, season);
        localStorage.setItem(PARCHI_STORAGE_KEYS.year, year);
        localStorage.setItem(PARCHI_STORAGE_KEYS.tehsilDistrict, tehsilDistrict);
        localStorage.setItem(PARCHI_STORAGE_KEYS.slipsPerPage, String(slipsPerPage));
    } catch (e) {}

    return { season, year, tehsilDistrict, mouzaOverride, slipsPerPage, recordFilter };
}

function getOrderedReceivingParchiBills(recordFilter = 'current') {
    const base = getFilteredExtractorBills();
    if (!Array.isArray(base)) return [];
    if (recordFilter === 'unpaid') {
        return base.filter(b => ((b.status || 'UNPAID').toUpperCase() !== 'PAID'));
    }
    if (recordFilter === 'paid') {
        return base.filter(b => ((b.status || 'UNPAID').toUpperCase() === 'PAID'));
    }
    return base.slice();
}

function formatParchiHeaderText(settings, mouzaText) {
    const season = settings.season || 'ربیع';
    const year = settings.year || String(new Date().getFullYear());
    const mouzaClean = (mouzaText || '').trim();
    const tdClean = (settings.tehsilDistrict || '').trim();
    const parts = [`ای بل فصل ${season} ${year}`];
    if (mouzaClean) parts.push(`واقع ${mouzaClean}`);
    if (tdClean) parts.push(tdClean);
    return `${parts.join(' ')}۔`;
}

function updateReceivingParchiModalSummary() {
    const settings = saveReceivingParchiSettingsFromModal();
    const bills = getOrderedReceivingParchiBills(settings.recordFilter);
    const totalSlips = bills.length;
    const totalPages = totalSlips > 0 ? Math.ceil(totalSlips / settings.slipsPerPage) : 0;

    const badge = document.getElementById('parchiSummaryBadge');
    if (badge) {
        badge.innerText = `کل پرچیاں: ${totalSlips.toLocaleString()} | A4 صفحات: ${totalPages.toLocaleString()}`;
    }

    let sampleMouza = settings.mouzaOverride;
    if (!sampleMouza) {
        if (selectedExtractorMouza && selectedExtractorMouza !== 'all') {
            sampleMouza = getDisplayUrdu(selectedExtractorMouza);
        } else if (bills.length > 0) {
            const firstM = getBillMouza(bills[0]);
            sampleMouza = firstM ? getDisplayUrdu(firstM) : '';
        }
    }
    const headerPreview = document.getElementById('parchiHeaderPreviewBox');
    if (headerPreview) {
        headerPreview.innerText = formatParchiHeaderText(settings, sampleMouza || 'نام موضع');
    }

    const notice = document.getElementById('parchiStatusNotice');
    if (notice) {
        if (totalSlips === 0) {
            notice.innerText = 'منتخب فلٹر کے تحت کوئی بل موجود نہیں ہے۔';
            notice.classList.remove('d-none');
        } else {
            notice.classList.add('d-none');
        }
    }
}

function setParchiModalBusy(isBusy, labelText = '') {
    const btnPrint = document.getElementById('btnExecutePrintReceivingParchi');
    const btnPrev = document.getElementById('btnPreviewReceivingParchiFullPage');
    const notice = document.getElementById('parchiStatusNotice');
    if (btnPrint) {
        if (!btnPrint.dataset.origHtml) btnPrint.dataset.origHtml = btnPrint.innerHTML;
        btnPrint.disabled = isBusy;
        btnPrint.innerHTML = isBusy ? (labelText || '⏳ اردو ترجمہ ہو رہا ہے...') : btnPrint.dataset.origHtml;
    }
    if (btnPrev) btnPrev.disabled = isBusy;
    if (notice) {
        if (isBusy && labelText) {
            notice.innerText = labelText;
            notice.classList.remove('d-none');
        } else if (!isBusy) {
            notice.classList.add('d-none');
        }
    }
}

async function ensureParchiBillsTranslatedToUrdu(bills, settings) {
    const candidates = [];
    const seen = new Set();
    const pushIfNeedsUrdu = (rawVal) => {
        const key = normalizeTranslationKey(rawVal);
        if (!key || key === 'N/A' || key === '-' || seen.has(key)) return;
        if (isUrduScriptText(key) || !/[A-Za-z]/.test(key)) return;
        if (tryExactDictionaryUrdu(key) || urduTranslationCache[key]) return;
        seen.add(key);
        candidates.push(key);
    };

    bills.forEach(b => {
        pushIfNeedsUrdu(b.name);
        pushIfNeedsUrdu(b.father);
        if (!settings.mouzaOverride) {
            pushIfNeedsUrdu(getBillMouza(b));
        }
    });
    if (settings.mouzaOverride) {
        pushIfNeedsUrdu(settings.mouzaOverride);
    }

    if (candidates.length > 0 && typeof translatePhrasesToPureUrdu === 'function') {
        await translatePhrasesToPureUrdu(candidates);
    }
}

function getParchiAmountInt(rawVal) {
    const num = parseInt(normalizePatwariAmountValue(rawVal || '0'), 10);
    return isFinite(num) && num > 0 ? num : 0;
}

function buildReceivingParchiCardHtml(bill, settings) {
    const rawMouza = settings.mouzaOverride || getBillMouza(bill) || '';
    const urduMouza = rawMouza ? getDisplayUrdu(rawMouza) : '';
    const urduName = bill.name ? getDisplayUrdu(bill.name) : '—';
    const urduFather = bill.father ? getDisplayUrdu(bill.father) : '—';
    const khataText = String(bill.khata || '—').trim() || '—';

    const withinNum = getParchiAmountInt(bill.amount);
    const lateRawNum = getParchiAmountInt(bill.late);
    const afterNum = lateRawNum > 0 ? lateRawNum : withinNum;
    const surchargeNum = Math.max(0, afterNum - withinNum);

    const headerText = formatParchiHeaderText(settings, urduMouza);

    return `
        <div class="parchi-card" dir="rtl">
            <div class="parchi-header">${escapeBillHtml(headerText)}</div>
            <div class="parchi-rows">
                <div class="parchi-row">
                    <span class="parchi-label">نام:</span>
                    <span class="parchi-val">${escapeBillHtml(urduName)}</span>
                </div>
                <div class="parchi-row">
                    <span class="parchi-label">ولدیت:</span>
                    <span class="parchi-val">${escapeBillHtml(urduFather)}</span>
                </div>
                <div class="parchi-row">
                    <span class="parchi-label">کھاتہ نمبر:</span>
                    <span class="parchi-val"><span class="parchi-num">${escapeBillHtml(khataText)}</span></span>
                </div>
                <div class="parchi-row">
                    <span class="parchi-label">موجودہ آبیانہ:</span>
                    <span class="parchi-val"><span class="parchi-num">${withinNum.toLocaleString('en-US')}/-</span> <span class="parchi-unit">روپے</span></span>
                </div>
                <div class="parchi-row">
                    <span class="parchi-label">جرمانہ:</span>
                    <span class="parchi-val"><span class="parchi-num">${surchargeNum.toLocaleString('en-US')}/-</span> <span class="parchi-unit">روپے</span></span>
                </div>
                <div class="parchi-row">
                    <span class="parchi-label">بعد از تاریخ:</span>
                    <span class="parchi-val"><span class="parchi-num">${afterNum.toLocaleString('en-US')}/-</span> <span class="parchi-unit">روپے</span></span>
                </div>
            </div>
            <div class="parchi-footer">
                <span>دستخط: ................</span>
                <span>تاریخ وصولی: ................</span>
            </div>
        </div>
    `;
}

function buildReceivingParchiPagesHtml(bills, settings, addPreviewShadow = false) {
    const perPage = VALID_PARCHI_PER_PAGE.includes(settings.slipsPerPage) ? settings.slipsPerPage : 12;
    const pages = [];
    for (let i = 0; i < bills.length; i += perPage) {
        const chunk = bills.slice(i, i + perPage);
        const cardsHtml = chunk.map(b => buildReceivingParchiCardHtml(b, settings));
        // Pad last page grid cells invisibly so every card keeps uniform exact cell height
        while (cardsHtml.length < perPage) {
            cardsHtml.push('<div class="parchi-card parchi-card-empty" aria-hidden="true"></div>');
        }
        pages.push(`
            <div class="parchi-a4-page parchi-grid-${perPage}${addPreviewShadow ? ' parchi-preview-page-shadow' : ''}">
                ${cardsHtml.join('')}
            </div>
        `);
    }
    return pages.join('');
}

async function prepareReceivingParchisForOutput() {
    const settings = saveReceivingParchiSettingsFromModal();
    const bills = getOrderedReceivingParchiBills(settings.recordFilter);
    if (!bills || bills.length === 0) {
        alert('پرنٹ کرنے کے لیے کوئی بل موجود نہیں ہے!');
        return null;
    }
    setParchiModalBusy(true, '⏳ نام، ولدیت اور موضع خالص اردو میں تبدیل ہو رہے ہیں...');
    try {
        await ensureParchiBillsTranslatedToUrdu(bills, settings);
    } finally {
        setParchiModalBusy(false);
    }
    return { settings, bills };
}

function triggerReceivingParchiPrint(pagesHtml) {
    const sheet = document.getElementById('receivingParchiPrintSheet');
    if (!sheet) return;
    sheet.innerHTML = pagesHtml;

    const modalEl = document.getElementById('receivingParchiModal');
    const modalInst = (modalEl && window.bootstrap) ? bootstrap.Modal.getInstance(modalEl) : null;
    if (modalInst) modalInst.hide();

    const prevModalEl = document.getElementById('receivingParchiPreviewModal');
    const prevModalInst = (prevModalEl && window.bootstrap) ? bootstrap.Modal.getInstance(prevModalEl) : null;
    if (prevModalInst) prevModalInst.hide();

    const runPrint = () => {
        document.body.classList.add('printing-receiving-parchi');
        const cleanup = () => {
            document.body.classList.remove('printing-receiving-parchi');
            sheet.innerHTML = '';
        };
        window.addEventListener('afterprint', cleanup, { once: true });
        setTimeout(() => {
            window.print();
            setTimeout(cleanup, 1500);
        }, 80);
    };

    // Slight delay so Bootstrap modal backdrop finishes clearing cleanly
    setTimeout(runPrint, modalInst || prevModalInst ? 220 : 40);
}

async function handleExecutePrintReceivingParchi() {
    const prepared = await prepareReceivingParchisForOutput();
    if (!prepared) return;
    const pagesHtml = buildReceivingParchiPagesHtml(prepared.bills, prepared.settings, false);
    triggerReceivingParchiPrint(pagesHtml);
}

async function handlePreviewReceivingParchiFullPage() {
    const prepared = await prepareReceivingParchisForOutput();
    if (!prepared) return;
    const pagesHtml = buildReceivingParchiPagesHtml(prepared.bills, prepared.settings, true);
    const totalPages = Math.ceil(prepared.bills.length / prepared.settings.slipsPerPage);

    const standaloneHtml = `<!DOCTYPE html>
<html lang="ur" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>ریسیونگ پرچی پری ویو — ${escapeBillHtml(prepared.settings.season)} ${escapeBillHtml(prepared.settings.year)}</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Noto+Nastaliq+Urdu:wght@400;600;700&display=swap" rel="stylesheet">
<style>
  * { box-sizing: border-box; }
  body { margin: 0; padding: 14px; background: #e5e7eb; color: #000; font-family: 'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', serif; }
  .preview-bar { max-width: 206mm; margin: 0 auto 14px auto; padding: 10px 16px; background: #1e293b; color: #fff; border-radius: 8px; display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px; font-family: 'Segoe UI', Tahoma, sans-serif; }
  .preview-bar button { background: #facc15; color: #111827; border: none; border-radius: 6px; padding: 7px 16px; font-weight: 700; cursor: pointer; font-size: 14px; }
  .preview-bar button:hover { background: #eab308; }
  .parchi-a4-page { width: 200mm; height: 286mm; margin: 0 auto 14px auto; background: #fff; display: grid; gap: 2mm; overflow: hidden; page-break-after: always; break-after: page; }
  .parchi-a4-page:last-child { page-break-after: auto; break-after: auto; }
  .parchi-preview-page-shadow { box-shadow: 0 4px 16px rgba(0,0,0,0.22); padding: 3mm; width: 206mm; height: 292mm; }
  .parchi-grid-10 { grid-template-columns: repeat(2, 1fr); grid-template-rows: repeat(5, 1fr); }
  .parchi-grid-12 { grid-template-columns: repeat(2, 1fr); grid-template-rows: repeat(6, 1fr); }
  .parchi-grid-15 { grid-template-columns: repeat(3, 1fr); grid-template-rows: repeat(5, 1fr); }
  .parchi-grid-16 { grid-template-columns: repeat(2, 1fr); grid-template-rows: repeat(8, 1fr); }
  .parchi-grid-18 { grid-template-columns: repeat(3, 1fr); grid-template-rows: repeat(6, 1fr); }
  .parchi-grid-20 { grid-template-columns: repeat(4, 1fr); grid-template-rows: repeat(5, 1fr); }
  .parchi-card { direction: rtl; font-family: 'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', serif; border: 1px dashed #444; background: #fff; color: #000; padding: 2mm 2.8mm; display: flex; flex-direction: column; justify-content: space-between; overflow: hidden; break-inside: avoid; page-break-inside: avoid; text-align: right; }
  .parchi-card-empty { visibility: hidden; border: none; }
  .parchi-header { text-align: center; font-weight: 700; border-bottom: 1px solid #222; padding-bottom: 0.9mm; margin-bottom: 0.8mm; line-height: 1.55; }
  .parchi-rows { flex: 1 1 auto; display: flex; flex-direction: column; justify-content: space-evenly; min-height: 0; }
  .parchi-row { display: flex; align-items: baseline; justify-content: flex-start; gap: 1.2mm; line-height: 1.45; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .parchi-label { font-weight: 700; flex-shrink: 0; }
  .parchi-val { font-weight: 600; overflow: hidden; text-overflow: ellipsis; min-width: 0; }
  .parchi-num { direction: ltr; unicode-bidi: isolate; display: inline-block; font-family: Arial, 'Segoe UI', Tahoma, sans-serif; font-weight: 700; }
  .parchi-unit { font-family: 'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', serif; font-weight: 700; }
  .parchi-footer { display: flex; align-items: baseline; justify-content: space-between; gap: 2mm; border-top: 0.6px dotted #888; padding-top: 0.8mm; margin-top: 0.6mm; font-weight: 700; line-height: 1.35; white-space: nowrap; }
  .parchi-grid-10 .parchi-card { padding: 2.6mm 3.5mm; }
  .parchi-grid-10 .parchi-header { font-size: 9.8pt; line-height: 1.6; }
  .parchi-grid-10 .parchi-row { font-size: 9.2pt; line-height: 1.5; }
  .parchi-grid-10 .parchi-num { font-size: 8.8pt; }
  .parchi-grid-10 .parchi-footer { font-size: 8.8pt; }
  .parchi-grid-12 .parchi-card { padding: 1.9mm 3mm; }
  .parchi-grid-12 .parchi-header { font-size: 8.8pt; line-height: 1.5; padding-bottom: 0.6mm; margin-bottom: 0.5mm; }
  .parchi-grid-12 .parchi-row { font-size: 8.2pt; line-height: 1.36; }
  .parchi-grid-12 .parchi-num { font-size: 8pt; }
  .parchi-grid-12 .parchi-footer { font-size: 7.9pt; padding-top: 0.6mm; margin-top: 0.4mm; }
  .parchi-grid-15 .parchi-card { padding: 1.8mm 2.2mm; }
  .parchi-grid-15 .parchi-header { font-size: 7.6pt; line-height: 1.48; }
  .parchi-grid-15 .parchi-row { font-size: 7.5pt; line-height: 1.42; }
  .parchi-grid-15 .parchi-num { font-size: 7.2pt; }
  .parchi-grid-15 .parchi-footer { font-size: 7pt; gap: 1mm; }
  .parchi-grid-16 .parchi-card { padding: 1.3mm 2.5mm; }
  .parchi-grid-16 .parchi-header { font-size: 7.7pt; line-height: 1.38; padding-bottom: 0.4mm; margin-bottom: 0.4mm; }
  .parchi-grid-16 .parchi-rows { display: grid; grid-template-columns: 1.15fr 1fr; column-gap: 2.5mm; row-gap: 0.3mm; align-content: center; }
  .parchi-grid-16 .parchi-row { font-size: 7.3pt; line-height: 1.28; }
  .parchi-grid-16 .parchi-num { font-size: 7pt; }
  .parchi-grid-16 .parchi-footer { font-size: 7pt; padding-top: 0.4mm; margin-top: 0.3mm; }
  .parchi-grid-18 .parchi-card { padding: 1.4mm 2mm; }
  .parchi-grid-18 .parchi-header { font-size: 7pt; line-height: 1.4; padding-bottom: 0.4mm; margin-bottom: 0.4mm; }
  .parchi-grid-18 .parchi-row { font-size: 6.9pt; line-height: 1.32; }
  .parchi-grid-18 .parchi-num { font-size: 6.7pt; }
  .parchi-grid-18 .parchi-footer { font-size: 6.5pt; padding-top: 0.4mm; margin-top: 0.3mm; gap: 1mm; }
  .parchi-grid-20 .parchi-card { padding: 1.3mm 1.6mm; }
  .parchi-grid-20 .parchi-header { font-size: 6.2pt; line-height: 1.4; padding-bottom: 0.4mm; margin-bottom: 0.4mm; }
  .parchi-grid-20 .parchi-row { font-size: 6.2pt; line-height: 1.38; gap: 0.8mm; }
  .parchi-grid-20 .parchi-num { font-size: 6pt; }
  .parchi-grid-20 .parchi-footer { font-size: 5.7pt; padding-top: 0.4mm; margin-top: 0.3mm; gap: 0.6mm; }
  @media print {
    @page { size: A4 portrait; margin: 5mm; }
    body { padding: 0; background: #fff; }
    .preview-bar { display: none !important; }
    .parchi-a4-page { margin: 0 !important; padding: 0 !important; width: 200mm !important; height: 286mm !important; box-shadow: none !important; }
  }
</style>
</head>
<body>
  <div class="preview-bar">
    <div><strong>ریسیونگ پرچی پری ویو</strong> — کل پرچیاں: ${prepared.bills.length.toLocaleString()} | A4 صفحات: ${totalPages.toLocaleString()} | فی صفحہ: ${prepared.settings.slipsPerPage}</div>
    <button type="button" onclick="window.print()">🖨️ پرنٹ کریں / Print (Ctrl+P)</button>
  </div>
  ${pagesHtml}
</body>
</html>`;

    let openedTab = false;
    try {
        const blob = new Blob([standaloneHtml], { type: 'text/html;charset=utf-8' });
        const blobUrl = URL.createObjectURL(blob);
        const win = window.open(blobUrl, '_blank');
        if (win) {
            openedTab = true;
            setTimeout(() => { try { URL.revokeObjectURL(blobUrl); } catch (e) {} }, 60000);
        } else {
            URL.revokeObjectURL(blobUrl);
        }
    } catch (e) {
        openedTab = false;
    }

    if (!openedTab) {
        // Fallback embedded preview modal (e.g. inside popup-blocked/sandboxed iframes)
        const prevBody = document.getElementById('receivingParchiPreviewBody');
        const prevModalEl = document.getElementById('receivingParchiPreviewModal');
        const settingsModalEl = document.getElementById('receivingParchiModal');
        if (prevBody) {
            prevBody.innerHTML = `<div class="overflow-auto">${pagesHtml}</div>`;
        }
        const btnPrintPrev = document.getElementById('btnPrintFromParchiPreviewModal');
        if (btnPrintPrev) {
            btnPrintPrev.onclick = () => {
                const printPages = buildReceivingParchiPagesHtml(prepared.bills, prepared.settings, false);
                triggerReceivingParchiPrint(printPages);
            };
        }
        if (settingsModalEl && window.bootstrap) {
            const sm = bootstrap.Modal.getInstance(settingsModalEl);
            if (sm) sm.hide();
        }
        if (prevModalEl && window.bootstrap) {
            bootstrap.Modal.getOrCreateInstance(prevModalEl).show();
        }
    }
}

function bindReceivingParchiModalEvents() {
    const modalEl = document.getElementById('receivingParchiModal');
    if (!modalEl || modalEl.dataset.bound === '1') return;
    modalEl.dataset.bound = '1';

    ['parchiSeasonSelect', 'parchiYearInput', 'parchiTehsilDistrictInput', 'parchiMouzaOverrideInput', 'parchiSlipsPerPageSelect'].forEach(id => {
        const el = document.getElementById(id);
        if (!el) return;
        el.addEventListener('input', updateReceivingParchiModalSummary);
        el.addEventListener('change', updateReceivingParchiModalSummary);
    });
    modalEl.querySelectorAll('input[name="parchiRecordFilter"]').forEach(radio => {
        radio.addEventListener('change', updateReceivingParchiModalSummary);
    });

    const btnPrint = document.getElementById('btnExecutePrintReceivingParchi');
    if (btnPrint) btnPrint.onclick = () => handleExecutePrintReceivingParchi();

    const btnPrev = document.getElementById('btnPreviewReceivingParchiFullPage');
    if (btnPrev) btnPrev.onclick = () => handlePreviewReceivingParchiFullPage();
}

function openReceivingParchiModal() {
    const modalEl = document.getElementById('receivingParchiModal');
    if (!modalEl) return;

    const stored = readReceivingParchiStoredSettings();
    const seasonSel = document.getElementById('parchiSeasonSelect');
    const yearInp = document.getElementById('parchiYearInput');
    const tdInp = document.getElementById('parchiTehsilDistrictInput');
    const mouzaInp = document.getElementById('parchiMouzaOverrideInput');
    const sppSel = document.getElementById('parchiSlipsPerPageSelect');

    const currentBills = getFilteredExtractorBills();
    const billPeriodMeta = getEffectiveBillPeriodMeta(currentBills);
    const hasSavedSeason = (() => { try { return !!localStorage.getItem(PARCHI_STORAGE_KEYS.season); } catch (e) { return false; } })();
    const hasSavedYear = (() => { try { return !!localStorage.getItem(PARCHI_STORAGE_KEYS.year); } catch (e) { return false; } })();

    if (seasonSel) {
        if (!hasSavedSeason && billPeriodMeta.season) {
            seasonSel.value = billPeriodMeta.season === 'Kharif' ? 'خریف' : 'ربیع';
        } else {
            seasonSel.value = stored.season;
        }
    }
    if (yearInp) {
        yearInp.value = (!hasSavedYear && billPeriodMeta.year) ? billPeriodMeta.year : stored.year;
    }
    if (tdInp) tdInp.value = stored.tehsilDistrict;
    if (sppSel) sppSel.value = String(stored.slipsPerPage);

    // Auto-fill Mouza override in Urdu if a specific Mouza is selected; leave blank for All Mouzas so per-bill Mouza is used
    if (mouzaInp) {
        if (selectedExtractorMouza && selectedExtractorMouza !== 'all') {
            mouzaInp.value = getDisplayUrdu(selectedExtractorMouza) || selectedExtractorMouza;
        } else {
            const uniqueMouzas = Array.from(new Set(currentBills.map(b => getBillMouza(b)).filter(Boolean)));
            mouzaInp.value = uniqueMouzas.length === 1 ? (getDisplayUrdu(uniqueMouzas[0]) || uniqueMouzas[0]) : '';
        }
    }

    const radioCurrent = document.getElementById('parchiFilterCurrent');
    if (radioCurrent) radioCurrent.checked = true;

    bindReceivingParchiModalEvents();
    updateReceivingParchiModalSummary();

    if (window.bootstrap && bootstrap.Modal) {
        bootstrap.Modal.getOrCreateInstance(modalEl).show();
    }
}

window.printSingleBill = printSingleBill;
window.openReceivingParchiModal = openReceivingParchiModal;
window.addMissingKhatasToCloud = addMissingKhatasToCloud;
window.viewRecentlyAddedKhatasInTable = viewRecentlyAddedKhatasInTable;
window.clearRecentlyAddedKhatasFilter = clearRecentlyAddedKhatasFilter;



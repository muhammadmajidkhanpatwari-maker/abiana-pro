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
    onAuthStateChanged, 
    signOut,
    sendPasswordResetEmail
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js";
import { 
    getFirestore, 
    collection, 
    doc, 
    setDoc, 
    getDoc,
    getDocs,
    deleteDoc,
    writeBatch 
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";
import { initPhoneAndRecovery, updateVerifyPhoneButtonUI } from "./phone_recovery.js";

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

// State - Clean Slate (Zero Dummy Names)
let currentUser = null;
let masterMouzas = [];
let patwarCircles = [];
let patwarMappings = [];
let remissionMap = {};
let manualUrduMap = {};
let mouzaLangMode = 'en'; // 'en' | 'ur'
let currentFilteredMasterMouzas = [];
let lastReportData = null;
let authMode = 'login';
let currentEditingMappingId = null;
let currentEditingMouzaMasterIdx = -1;
let isPhoneRecoveryInProgress = false;

const ADSTERRA_SMARTLINK_URL = "https://araplhn.org/4/efc5a3e687f204fd9eace60139353a93";

function triggerAdsterraSmartlink(force = false) {
    try {
        if (!force) {
            const last = parseInt(sessionStorage.getItem('abiana_smartlink_ts') || '0', 10);
            if (Date.now() - last < 45000) return;
        }
        sessionStorage.setItem('abiana_smartlink_ts', String(Date.now()));
        const link = document.createElement('a');
        link.href = ADSTERRA_SMARTLINK_URL;
        link.target = '_blank';
        link.rel = 'noopener noreferrer';
        link.style.display = 'none';
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
    } catch (e) {
        // Ignore popup restrictions so login/navigation never fails
    }
}

// ==========================================================================
// URDU TRANSLATION & TRANSLITERATION ENGINE
// ==========================================================================
const URDU_NAME_MAP = {
    // Districts & Tehsils & Circles
    "kotadu": "کوٹ ادو",
    "kot adu": "کوٹ ادو",
    "muzaffargarh": "مظفر گڑھ",
    "gujrat": "گجرات",
    "gurmani": "گرمانی",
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

function escapeHtml(str) {
    return String(str ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

function getManualUrdu(engName) {
    if (!engName) return "";
    const key = String(engName).trim().toLowerCase();
    return (manualUrduMap[key] || "").trim();
}

function getMouzaDisplayName(engName) {
    const clean = String(engName || "").trim();
    if (!clean) return "";
    if (mouzaLangMode === 'ur') {
        const manual = getManualUrdu(clean);
        if (manual) return manual;
    }
    return clean;
}

function getListSeparator() {
    return mouzaLangMode === 'ur' ? '، ' : ', ';
}

export function toUrduName(engStr) {
    if (!engStr) return "";
    return getMouzaDisplayName(engStr);
}

function updateLangToggleButtons() {
    const btnEng = document.getElementById('btnLangEng');
    const btnUrdu = document.getElementById('btnLangUrdu');
    if (btnEng) {
        btnEng.classList.toggle('btn-primary', mouzaLangMode === 'en');
        btnEng.classList.toggle('btn-outline-primary', mouzaLangMode !== 'en');
    }
    if (btnUrdu) {
        btnUrdu.classList.toggle('btn-primary', mouzaLangMode === 'ur');
        btnUrdu.classList.toggle('btn-outline-primary', mouzaLangMode !== 'ur');
    }
}

function setMouzaLanguage(lang) {
    mouzaLangMode = (lang === 'ur') ? 'ur' : 'en';
    localStorage.setItem('abiana_mouza_lang', mouzaLangMode);
    updateLangToggleButtons();
    refreshLanguageDependentUI();
}

function refreshLanguageDependentUI() {
    renderMasterMouzasTable();
    onCircleRevenueCircleChange(true);
    onAssignRevenueCircleChange(true);
    const assignSearch = document.getElementById('searchAssignmentsInput')?.value || '';
    renderAssignmentsTable(assignSearch);
    if (lastReportData) {
        handleGenerateReport();
    }
}

// ==========================================================================
// LIFECYCLE INITIALIZATION
// ==========================================================================
document.addEventListener('DOMContentLoaded', () => {
    initTheme();
    loadCachedData();
    updateLangToggleButtons();
    clearAutofilledSearch();
    setupAuth();
    setupWbEventListeners();
    refreshAllUI();
    setTimeout(clearAutofilledSearch, 300);
    setTimeout(clearAutofilledSearch, 1000);
});

function clearAutofilledSearch() {
    const searchEl = document.getElementById('searchMasterMouzasInput');
    if (!searchEl) return;
    const val = (searchEl.value || '').trim().toLowerCase();
    const cachedEmail = (localStorage.getItem('abiana_user_email') || '').trim().toLowerCase();
    if (val && (val === cachedEmail || val.includes('@gmail.com') || val.includes('@'))) {
        searchEl.value = '';
        renderMasterMouzasTable();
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

function loadCachedData() {
    const cm = localStorage.getItem('abiana_master_mouzas');
    if (cm) {
        try { masterMouzas = JSON.parse(cm); } catch(e){}
    }
    if (!Array.isArray(masterMouzas)) masterMouzas = [];

    const cc = localStorage.getItem('abiana_patwar_circles');
    if (cc) {
        try { patwarCircles = JSON.parse(cc); } catch(e){}
    }
    if (!Array.isArray(patwarCircles)) patwarCircles = [];

    const cMap = localStorage.getItem('abiana_patwar_mappings');
    if (cMap) {
        try { patwarMappings = JSON.parse(cMap); } catch(e){}
    }
    if (!Array.isArray(patwarMappings)) patwarMappings = [];

    const cRem = localStorage.getItem('abiana_remissions');
    if (cRem) {
        try { remissionMap = JSON.parse(cRem); } catch(e){}
    }
    if (!remissionMap || typeof remissionMap !== 'object') remissionMap = {};

    const cUrdu = localStorage.getItem('abiana_manual_urdu_names');
    if (cUrdu) {
        try { manualUrduMap = JSON.parse(cUrdu); } catch(e){}
    }
    if (!manualUrduMap || typeof manualUrduMap !== 'object') manualUrduMap = {};

    const savedLang = localStorage.getItem('abiana_mouza_lang');
    mouzaLangMode = (savedLang === 'ur') ? 'ur' : 'en';
}

function setCloudStatus(text) {
    const el = document.getElementById('wbCloudStatus');
    if (el) el.innerHTML = `<span class="status-dot"></span> ${text}`;
}

// ==========================================================================
// AUTHENTICATION MODULE (Strict Role Routing)
// ==========================================================================
function setupAuth() {
    const isLocalLoggedIn = localStorage.getItem('abiana_logged_in') === 'true';
    const cachedEmail = localStorage.getItem('abiana_user_email');
    const cachedRole = localStorage.getItem('abiana_user_role') || 'wasil_baki';

    if (isLocalLoggedIn && cachedRole === 'patwari') {
        window.location.replace('index.html');
        return;
    }

    if (isLocalLoggedIn) {
        document.documentElement.classList.add('auth-logged-in');
        document.documentElement.classList.remove('auth-logged-out');
        document.getElementById('wbMainSection')?.classList.remove('d-none');
        document.getElementById('wbAuthSection')?.classList.add('d-none');
        const emailEl = document.getElementById('wbUserEmailDisplay');
        if (emailEl && cachedEmail) {
            emailEl.innerText = `👤 ${cachedEmail}`;
            emailEl.classList.remove('d-none');
        }
    } else {
        document.documentElement.classList.remove('auth-logged-in');
        document.documentElement.classList.add('auth-logged-out');
        document.getElementById('wbMainSection')?.classList.add('d-none');
        document.getElementById('wbAuthSection')?.classList.remove('d-none');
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
            hideAuthAlert();
            if (btnSubmit) btnSubmit.innerText = "لاگ ان کریں / Sign In";
        };
        tabSignup.onclick = () => {
            authMode = 'signup';
            tabSignup.classList.add('active');
            tabLogin.classList.remove('active');
            hideAuthAlert();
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

    initPhoneAndRecovery({
        auth,
        db,
        verifyBtnId: 'wbBtnVerifyPhone',
        forgotBtnId: 'wbBtnForgotPassword',
        loginEmailInputId: 'wbAuthEmail',
        onLoginScreenMessage: (msg, type) => showAuthAlert(msg, type),
        onRecoveryStateChange: (active) => { isPhoneRecoveryInProgress = active; }
    });

    if (form) {
        form.onsubmit = async (e) => {
            e.preventDefault();
            const email = (emailInput.value || '').trim();
            const password = pwdInput.value;
            const role = document.querySelector('input[name="wbRole"]:checked')?.value || 'wasil_baki';

            if (!email || !password) return showAuthAlert("ای میل اور پاس ورڈ درج کریں", "danger");

            // Trigger Adsterra Smartlink synchronously on user submit gesture while Firebase login proceeds
            triggerAdsterraSmartlink(true);

            setAuthLoading(true);
            hideAuthAlert();
            try {
                let userCred;
                if (authMode === 'login') {
                    userCred = await signInWithEmailAndPassword(auth, email, password);
                } else {
                    userCred = await createUserWithEmailAndPassword(auth, email, password);
                    await setDoc(doc(db, "users", userCred.user.uid), {
                        email: email,
                        role: role,
                        createdAt: new Date().toISOString()
                    }, { merge: true });
                }

                localStorage.setItem('abiana_logged_in', 'true');
                localStorage.setItem('abiana_user_email', userCred.user.email);
                localStorage.setItem('abiana_user_role', role);

                if (role === 'patwari') {
                    window.location.replace('index.html');
                    return;
                }

                document.documentElement.classList.add('auth-logged-in');
                document.documentElement.classList.remove('auth-logged-out');
                document.getElementById('wbMainSection')?.classList.remove('d-none');
                document.getElementById('wbAuthSection')?.classList.add('d-none');
                clearAutofilledSearch();
                setTimeout(clearAutofilledSearch, 300);
                refreshAllUI();
                syncFromFirestore();
            } catch (err) {
                console.error("Auth error:", err);
                let msg = err.message;
                if (err.code === 'auth/invalid-credential' || err.code === 'auth/wrong-password' || err.code === 'auth/user-not-found') {
                    msg = "ای میل یا پاس ورڈ درست نہیں ہے / Invalid email or password.";
                } else if (err.code === 'auth/email-already-in-use') {
                    msg = "یہ ای میل پہلے سے رجسٹرڈ ہے، براہ کرم لاگ ان کریں / Email already registered.";
                }
                showAuthAlert(msg, "danger");
            } finally {
                setAuthLoading(false);
            }
        };
    }

    const applyLoggedOutUI = () => {
        currentUser = null;
        localStorage.removeItem('abiana_logged_in');
        localStorage.removeItem('abiana_user_email');
        localStorage.removeItem('abiana_user_role');
        document.documentElement.classList.remove('auth-logged-in');
        document.documentElement.classList.add('auth-logged-out');
        document.getElementById('wbMainSection')?.classList.add('d-none');
        document.getElementById('wbAuthSection')?.classList.remove('d-none');
        const emailEl = document.getElementById('wbUserEmailDisplay');
        if (emailEl) {
            emailEl.innerText = '';
            emailEl.classList.add('d-none');
        }
    };

    const logoutBtn = document.getElementById('wbBtnLogout');
    if (logoutBtn) {
        logoutBtn.onclick = async () => {
            if (confirm("کیا آپ لاگ آؤٹ کرنا چاہتے ہیں؟")) {
                applyLoggedOutUI();
                await signOut(auth);
            }
        };
    }

    onAuthStateChanged(auth, async (user) => {
        if (isPhoneRecoveryInProgress) return;
        const verifyBtn = document.getElementById('wbBtnVerifyPhone');

        if (user) {
            currentUser = user;
            localStorage.setItem('abiana_logged_in', 'true');
            localStorage.setItem('abiana_user_email', user.email || '');

            let role = localStorage.getItem('abiana_user_role') || 'wasil_baki';
            let savedPhone = localStorage.getItem(`abiana_user_phone_${user.uid}`) || '';
            try {
                const uDoc = await getDoc(doc(db, "users", user.uid));
                if (uDoc.exists()) {
                    const data = uDoc.data();
                    if (data.role) role = data.role;
                    if (data.phoneNumber) {
                        savedPhone = data.phoneNumber;
                        localStorage.setItem(`abiana_user_phone_${user.uid}`, savedPhone);
                    }
                }
            } catch(e) {}

            localStorage.setItem('abiana_user_role', role);
            if (role === 'patwari') {
                window.location.replace('index.html');
                return;
            }

            document.documentElement.classList.add('auth-logged-in');
            document.documentElement.classList.remove('auth-logged-out');
            document.getElementById('wbMainSection')?.classList.remove('d-none');
            document.getElementById('wbAuthSection')?.classList.add('d-none');

            updateVerifyPhoneButtonUI(verifyBtn, user, savedPhone);

            const emailEl = document.getElementById('wbUserEmailDisplay');
            if (emailEl) {
                emailEl.innerText = `👤 ${user.email || user.phoneNumber || ''}`;
                emailEl.classList.remove('d-none');
            }

            setCloudStatus("Cloud Synced 🟢");
            syncFromFirestore();
        } else {
            updateVerifyPhoneButtonUI(verifyBtn, null, '');
            applyLoggedOutUI();
        }
    });
}

function setAuthLoading(isLoading) {
    const btn = document.getElementById('wbBtnAuthSubmit');
    const spin = document.getElementById('wbAuthSpinner');
    if (btn) btn.disabled = isLoading;
    if (spin) spin.classList.toggle('d-none', !isLoading);
}

function showAuthAlert(msg, type = "danger") {
    const el = document.getElementById('wbAuthAlert');
    if (el) {
        el.className = `alert alert-${type} py-2 small mb-3`;
        el.innerText = msg;
        el.classList.remove('d-none');
    }
}

function hideAuthAlert() {
    const el = document.getElementById('wbAuthAlert');
    if (el) el.classList.add('d-none');
}

// ==========================================================================
// EVENT LISTENERS SETUP
// ==========================================================================
function setupWbEventListeners() {
    // 1. Master Excel Upload
    document.getElementById('btnImportMaster')?.addEventListener('click', handleMasterExcelUpload);
    document.getElementById('btnClearMasterData')?.addEventListener('click', handleClearMasterData);

    // 2. Cascading Hierarchy Filters (District -> Tehsil -> Kanongoi)
    document.getElementById('filterDistrict')?.addEventListener('change', onFilterDistrictChange);
    document.getElementById('filterTehsil')?.addEventListener('change', onFilterTehsilChange);
    document.getElementById('filterRevenueCircle')?.addEventListener('change', onFilterCircleChange);
    document.getElementById('searchMasterMouzasInput')?.addEventListener('input', renderMasterMouzasTable);
    document.getElementById('searchMasterMouzasInput')?.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
            e.preventDefault();
            renderMasterMouzasTable();
        }
    });
    document.getElementById('btnSearchMasterMouzas')?.addEventListener('click', renderMasterMouzasTable);
    document.getElementById('btnLangEng')?.addEventListener('click', () => setMouzaLanguage('en'));
    document.getElementById('btnLangUrdu')?.addEventListener('click', () => setMouzaLanguage('ur'));

    // Edit Master Mouza Modal Save & Live Unpaid Calc
    document.getElementById('btnSaveEditedMasterMouza')?.addEventListener('click', handleSaveEditedMasterMouza);
    const recalcModalUnpaid = () => {
        const d = parseFloat(document.getElementById('editMouzaDemand')?.value || '0') || 0;
        const p = parseFloat(document.getElementById('editMouzaPaid')?.value || '0') || 0;
        const uEl = document.getElementById('editMouzaUnpaid');
        if (uEl) uEl.value = Math.max(0, d - p);
    };
    document.getElementById('editMouzaDemand')?.addEventListener('input', recalcModalUnpaid);
    document.getElementById('editMouzaPaid')?.addEventListener('input', recalcModalUnpaid);

    // 3. Patwar Circle Creation
    document.getElementById('circleRevenueCircle')?.addEventListener('change', () => onCircleRevenueCircleChange(false));
    document.getElementById('mainMouzaSelect')?.addEventListener('change', onMainMouzaSelectChange);
    document.getElementById('searchSubMouzasInput')?.addEventListener('input', filterSubMouzaChips);
    document.getElementById('btnSelectAllCircleMouzas')?.addEventListener('click', () => toggleAllCircleMouzas(true));
    document.getElementById('btnDeselectAllCircleMouzas')?.addEventListener('click', () => toggleAllCircleMouzas(false));
    document.getElementById('createCircleForm')?.addEventListener('submit', handleSavePatwarCircle);

    // 4. Patwari Assignment
    document.getElementById('assignRevenueCircle')?.addEventListener('change', () => onAssignRevenueCircleChange(false));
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

    // 5. Edit Mapping Modal save
    document.getElementById('btnSaveEditedMapping')?.addEventListener('click', handleSaveEditedMapping);

    // 6. Reports Generation & Updating
    document.getElementById('btnUpdateReportExcel')?.addEventListener('click', handleUpdateCollectionsExcel);
    document.getElementById('btnGenerateReport')?.addEventListener('click', handleGenerateReport);
    document.getElementById('reportRemissionToggle')?.addEventListener('change', handleGenerateReport);
    document.getElementById('btnPrintReport')?.addEventListener('click', () => window.print());
    document.getElementById('btnExportReportExcel')?.addEventListener('click', handleExportReportExcel);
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
            const buf = await file.arrayBuffer();
            const wb = XLSX.read(new Uint8Array(buf), { type: 'array' });
            const sheet = wb.Sheets[wb.SheetNames[0]];
            const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
            if (rows && rows.length > 0) {
                aggregatedRows = aggregatedRows.concat(rows);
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

    // Build map from existing masterMouzas so previous circles are PRESERVED!
    const masterMap = new Map();
    masterMouzas.forEach(m => {
        const key = `${m.revenueCircle}___${m.village}___${m.year || '2025'}___${m.season || 'Kharif'}`.toLowerCase();
        masterMap.set(key, { ...m });
    });

    let newOrUpdatedCount = 0;
    aggregatedRows.forEach(row => {
        const division = String(row['Division'] || row['ڈویژن'] || "Kotadu").trim();
        const district = String(row['District'] || row['ضلع'] || "Muzaffargarh").trim();
        const tehsil = String(row['Tehsil'] || row['تحصیل'] || "Kot Adu").trim();
        const wasilBaki = String(row['WasilBaki'] || row['Wasil Baqi'] || row['واصل باقی'] || "wbnkotaddu").trim();
        const circle = String(row['RevenueCircle Name'] || row['RevenueCircle'] || row['ریونیو سرکل'] || row['قانونگوئی'] || "").trim();
        const village = String(row['Village'] || row['Mouza'] || row['موضع'] || row['گاؤں'] || "").trim();

        if (!village || !circle) return;

        const rawDemand = parseFloat(String(row['Total Abiana'] || row['TotalAbiana'] || row['Demand'] || row['کل ابیانہ'] || "0").replace(/,/g, '')) || 0;
        const status = String(row['Status'] || row['اسٹیٹس'] || "UNPAID").toUpperCase().trim();
        const year = String(row['Year'] || row['سال'] || "2025").trim();
        const season = String(row['Season'] || row['Crop Season'] || row['فصل'] || "Kharif").trim();

        const key = `${circle}___${village}___${year}___${season}`.toLowerCase();

        if (!masterMap.has(key)) {
            masterMap.set(key, {
                division,
                district,
                tehsil,
                wasilBaki,
                revenueCircle: circle,
                village,
                totalDemand: 0,
                paidAmount: 0,
                unpaidAmount: 0,
                year,
                season
            });
            newOrUpdatedCount++;
        }

        const m = masterMap.get(key);
        m.totalDemand += rawDemand;
        if (status.includes("PAID") && !status.includes("UNPAID")) {
            m.paidAmount += rawDemand;
        } else {
            m.unpaidAmount += rawDemand;
        }
    });

    masterMouzas = Array.from(masterMap.values());
    localStorage.setItem('abiana_master_mouzas', JSON.stringify(masterMouzas));

    if (progressBar) progressBar.style.width = '85%';

    // Sync cumulative records to Firestore
    if (currentUser) {
        try {
            const chunkSize = 300;
            for (let i = 0; i < masterMouzas.length; i += chunkSize) {
                const chunk = masterMouzas.slice(i, i + chunkSize);
                const batch = writeBatch(db);
                chunk.forEach(m => {
                    const docId = `${m.revenueCircle}_${m.village}_${m.year}_${m.season}`.replace(/[\/\s]/g, '_');
                    batch.set(doc(db, "master_mouzas", docId), {
                        ...m,
                        updatedAt: new Date().toISOString()
                    });
                });
                await batch.commit();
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
    alert(`✅ ڈیٹا کامیابی سے امپورٹ ہو گیا! پرانے سرکلز محفوظ ہیں اور نئے سرکلز شامل کر دیے گئے ہیں۔\nکل محفوظ شدہ سرکلز: ${getUniqueCircles().length}\nکل موضع جات: ${masterMouzas.length}`);
}

function handleClearMasterData() {
    if (!confirm("⚠️ کیا آپ واقعی تمام ماسٹر ڈیٹا صاف کرنا چاہتے ہیں؟ اس سے تمام اپلوڈ کردہ سرکلز اور موضع جات صاف ہو جائیں گے۔")) return;
    masterMouzas = [];
    patwarCircles = [];
    patwarMappings = [];
    localStorage.removeItem('abiana_master_mouzas');
    localStorage.removeItem('abiana_patwar_circles');
    localStorage.removeItem('abiana_patwar_mappings');
    refreshAllUI();
    alert("تمام ڈیٹا صاف کر دیا گیا۔");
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

    const prevDist = distSelect.value || "all";
    const districts = getUniqueDistricts();
    distSelect.innerHTML = '<option value="all">تمام اضلاع (All Districts)</option>' +
        districts.map(d => `<option value="${escapeHtml(d)}">${escapeHtml(d)}</option>`).join('');
    distSelect.value = (prevDist !== "all" && districts.includes(prevDist)) ? prevDist : "all";

    onFilterDistrictChange(true);
}

function onFilterDistrictChange(preserveChild = false) {
    const dist = document.getElementById('filterDistrict')?.value || "all";
    const tehSelect = document.getElementById('filterTehsil');
    if (!tehSelect) return;

    const prevTeh = preserveChild ? (tehSelect.value || "all") : "all";
    const tehsils = getTehsilsForDistrict(dist);
    tehSelect.innerHTML = '<option value="all">تمام تحصیلیں (All Tehsils)</option>' +
        tehsils.map(t => `<option value="${escapeHtml(t)}">${escapeHtml(t)}</option>`).join('');
    tehSelect.value = (prevTeh !== "all" && tehsils.includes(prevTeh)) ? prevTeh : "all";

    onFilterTehsilChange(preserveChild);
}

function onFilterTehsilChange(preserveChild = false) {
    const dist = document.getElementById('filterDistrict')?.value || "all";
    const teh = document.getElementById('filterTehsil')?.value || "all";
    const circSelect = document.getElementById('filterRevenueCircle');
    if (!circSelect) return;

    const prevCircle = preserveChild ? (circSelect.value || "all") : "all";
    const circles = getCirclesForTehsil(dist, teh);
    circSelect.innerHTML = '<option value="all">تمام ریونیو سرکلز (All Circles)</option>' +
        circles.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('');
    circSelect.value = (prevCircle !== "all" && circles.includes(prevCircle)) ? prevCircle : "all";

    renderMasterMouzasTable();
}

function onFilterCircleChange() {
    renderMasterMouzasTable();
}

window.openUrduEditor = (idx) => {
    const m = currentFilteredMasterMouzas[idx];
    if (!m) return;

    const viewEl = document.getElementById(`urduView_${idx}`);
    const editEl = document.getElementById(`urduEdit_${idx}`);
    const inputEl = document.getElementById(`urduInput_${idx}`);
    if (viewEl) viewEl.classList.add('d-none');
    if (editEl) editEl.classList.remove('d-none');
    if (inputEl) {
        inputEl.value = getManualUrdu(m.village);
        inputEl.focus();
        inputEl.select();
        inputEl.onkeydown = (e) => {
            if (e.key === 'Enter') {
                e.preventDefault();
                window.saveUrduName(idx);
            } else if (e.key === 'Escape') {
                window.cancelUrduEditor(idx);
            }
        };
    }
};

window.cancelUrduEditor = (idx) => {
    const viewEl = document.getElementById(`urduView_${idx}`);
    const editEl = document.getElementById(`urduEdit_${idx}`);
    if (editEl) editEl.classList.add('d-none');
    if (viewEl) viewEl.classList.remove('d-none');
};

window.saveUrduName = async (idx) => {
    const m = currentFilteredMasterMouzas[idx];
    if (!m) return;

    const inputEl = document.getElementById(`urduInput_${idx}`);
    const val = (inputEl ? inputEl.value : '').trim();
    const key = m.village.trim().toLowerCase();

    if (val) {
        manualUrduMap[key] = val;
    } else {
        delete manualUrduMap[key];
    }

    localStorage.setItem('abiana_manual_urdu_names', JSON.stringify(manualUrduMap));

    if (currentUser) {
        try {
            await setDoc(doc(db, "users", currentUser.uid, "settings", "urdu_names"), {
                names: manualUrduMap,
                updatedAt: new Date().toISOString()
            }, { merge: true });
        } catch (e) {
            console.warn("Urdu names Firestore sync warning:", e);
        }
    }

    refreshLanguageDependentUI();
};

window.openEditMouzaModal = (idx) => {
    const m = currentFilteredMasterMouzas[idx];
    if (!m) return;
    currentEditingMouzaMasterIdx = masterMouzas.indexOf(m);
    if (currentEditingMouzaMasterIdx < 0) return;

    document.getElementById('editMouzaDistrict').value = m.district || 'Muzaffargarh';
    document.getElementById('editMouzaTehsil').value = m.tehsil || 'Kot Adu';
    document.getElementById('editMouzaCircle').value = m.revenueCircle || '';
    document.getElementById('editMouzaVillage').value = m.village || '';
    document.getElementById('editMouzaUrdu').value = getManualUrdu(m.village);
    document.getElementById('editMouzaDemand').value = m.totalDemand || 0;
    document.getElementById('editMouzaPaid').value = m.paidAmount || 0;
    document.getElementById('editMouzaUnpaid').value = m.unpaidAmount || 0;
    document.getElementById('editMouzaYear').value = m.year || '2025';
    document.getElementById('editMouzaSeason').value = m.season || 'Kharif';

    const modal = new bootstrap.Modal(document.getElementById('editMasterMouzaModal'));
    modal.show();
};

async function handleSaveEditedMasterMouza() {
    if (currentEditingMouzaMasterIdx < 0 || !masterMouzas[currentEditingMouzaMasterIdx]) return;
    const m = masterMouzas[currentEditingMouzaMasterIdx];

    const newDist = (document.getElementById('editMouzaDistrict')?.value || '').trim() || 'Muzaffargarh';
    const newTeh = (document.getElementById('editMouzaTehsil')?.value || '').trim() || 'Kot Adu';
    const newCircle = (document.getElementById('editMouzaCircle')?.value || '').trim();
    const newVillage = (document.getElementById('editMouzaVillage')?.value || '').trim();
    const newUrdu = (document.getElementById('editMouzaUrdu')?.value || '').trim();
    const newDemand = parseFloat(document.getElementById('editMouzaDemand')?.value || '0') || 0;
    const newPaid = parseFloat(document.getElementById('editMouzaPaid')?.value || '0') || 0;
    const newUnpaid = parseFloat(document.getElementById('editMouzaUnpaid')?.value || '0') || 0;
    const newYear = (document.getElementById('editMouzaYear')?.value || '').trim() || '2025';
    const newSeason = document.getElementById('editMouzaSeason')?.value || 'Kharif';

    if (!newCircle || !newVillage) {
        return alert("ریونیو سرکل اور موضع کا نام درج کرنا لازمی ہے!");
    }

    const oldCircle = m.revenueCircle;
    const oldVillage = m.village;
    const oldDocId = m._docId || `${m.revenueCircle}_${m.village}_${m.year || '2025'}_${m.season || 'Kharif'}`.replace(/[\/\s]/g, '_');

    m.district = newDist;
    m.tehsil = newTeh;
    m.revenueCircle = newCircle;
    m.village = newVillage;
    m.totalDemand = newDemand;
    m.paidAmount = newPaid;
    m.unpaidAmount = newUnpaid;
    m.year = newYear;
    m.season = newSeason;

    const newDocId = `${m.revenueCircle}_${m.village}_${m.year}_${m.season}`.replace(/[\/\s]/g, '_');
    m._docId = newDocId;

    localStorage.setItem('abiana_master_mouzas', JSON.stringify(masterMouzas));

    // Update manual Urdu map
    const oldUrduKey = oldVillage.trim().toLowerCase();
    const newUrduKey = newVillage.trim().toLowerCase();
    if (oldUrduKey !== newUrduKey) {
        delete manualUrduMap[oldUrduKey];
    }
    if (newUrdu) {
        manualUrduMap[newUrduKey] = newUrdu;
    } else {
        delete manualUrduMap[newUrduKey];
    }
    localStorage.setItem('abiana_manual_urdu_names', JSON.stringify(manualUrduMap));

    // Update Patwar Circles & Patwari Mappings if village/circle renamed
    if (oldVillage !== newVillage || oldCircle !== newCircle) {
        let circlesChanged = false;
        patwarCircles.forEach(c => {
            if (c.revenueCircle === oldCircle) {
                if (c.mouzas.includes(oldVillage)) {
                    c.mouzas = c.mouzas.map(v => v === oldVillage ? newVillage : v);
                    if (c.centralMouza === oldVillage) c.centralMouza = newVillage;
                    if (c.circleName === oldVillage) c.circleName = newVillage;
                    if (oldCircle !== newCircle) c.revenueCircle = newCircle;
                    circlesChanged = true;
                }
            }
        });
        if (circlesChanged) localStorage.setItem('abiana_patwar_circles', JSON.stringify(patwarCircles));

        let mappingsChanged = false;
        patwarMappings.forEach(map => {
            if (map.revenueCircle === oldCircle && map.mouzas.includes(oldVillage)) {
                map.mouzas = map.mouzas.map(v => v === oldVillage ? newVillage : v);
                if (map.patwarCircle === oldVillage) map.patwarCircle = newVillage;
                if (oldCircle !== newCircle) map.revenueCircle = newCircle;
                mappingsChanged = true;
            }
        });
        if (mappingsChanged) localStorage.setItem('abiana_patwar_mappings', JSON.stringify(patwarMappings));
    }

    if (currentUser) {
        try {
            if (oldDocId !== newDocId) {
                await deleteDoc(doc(db, "master_mouzas", oldDocId));
            }
            const { _docId, ...payload } = m;
            await setDoc(doc(db, "master_mouzas", newDocId), {
                ...payload,
                updatedAt: new Date().toISOString()
            });
            await setDoc(doc(db, "users", currentUser.uid, "settings", "urdu_names"), {
                names: manualUrduMap,
                updatedAt: new Date().toISOString()
            }, { merge: true });
        } catch (e) {
            console.warn("Firestore edit mouza warning:", e);
        }
    }

    const modalEl = document.getElementById('editMasterMouzaModal');
    const modal = bootstrap.Modal.getInstance(modalEl);
    if (modal) modal.hide();

    refreshAllUI();
    if (lastReportData) handleGenerateReport();
}

window.deleteMasterMouza = async (idx) => {
    const m = currentFilteredMasterMouzas[idx];
    if (!m) return;

    if (!confirm(`کیا آپ واقعی موضع "${m.village}" (${m.revenueCircle}) کو حذف کرنا چاہتے ہیں؟`)) return;

    const docId = m._docId || `${m.revenueCircle}_${m.village}_${m.year || '2025'}_${m.season || 'Kharif'}`.replace(/[\/\s]/g, '_');

    const masterIdx = masterMouzas.indexOf(m);
    if (masterIdx >= 0) {
        masterMouzas.splice(masterIdx, 1);
    } else {
        masterMouzas = masterMouzas.filter(x => !(x.revenueCircle === m.revenueCircle && x.village === m.village && x.year === m.year && x.season === m.season));
    }
    localStorage.setItem('abiana_master_mouzas', JSON.stringify(masterMouzas));

    // Clean references in patwarCircles & patwarMappings if no other record for same village+circle exists
    const stillExists = masterMouzas.some(x => x.revenueCircle === m.revenueCircle && x.village === m.village);
    if (!stillExists) {
        patwarCircles = patwarCircles.map(c => {
            if (c.revenueCircle === m.revenueCircle) {
                c.mouzas = c.mouzas.filter(v => v !== m.village);
            }
            return c;
        }).filter(c => c.mouzas.length > 0);
        localStorage.setItem('abiana_patwar_circles', JSON.stringify(patwarCircles));

        patwarMappings = patwarMappings.map(map => {
            if (map.revenueCircle === m.revenueCircle) {
                map.mouzas = map.mouzas.filter(v => v !== m.village);
            }
            return map;
        }).filter(map => map.mouzas.length > 0);
        localStorage.setItem('abiana_patwar_mappings', JSON.stringify(patwarMappings));
    }

    if (currentUser) {
        try {
            await deleteDoc(doc(db, "master_mouzas", docId));
        } catch (e) {
            console.warn("Firestore delete mouza warning:", e);
        }
    }

    refreshAllUI();
    if (lastReportData) handleGenerateReport();
};

function renderMasterMouzasTable() {
    const tbody = document.getElementById('masterMouzasTableBody');
    const countBadge = document.getElementById('filteredMouzasCount');
    if (!tbody) return;

    const dist = document.getElementById('filterDistrict')?.value || "all";
    const teh = document.getElementById('filterTehsil')?.value || "all";
    const circle = document.getElementById('filterRevenueCircle')?.value || "all";
    const searchTerm = (document.getElementById('searchMasterMouzasInput')?.value || "").toLowerCase().trim();

    let list = masterMouzas;
    if (dist !== "all") list = list.filter(m => (m.district || "Muzaffargarh") === dist);
    if (teh !== "all") list = list.filter(m => (m.tehsil || "Kot Adu") === teh);
    if (circle !== "all") list = list.filter(m => m.revenueCircle === circle);

    if (searchTerm) {
        list = list.filter(m => {
            const eng = (m.village || "").toLowerCase();
            const ur = getManualUrdu(m.village).toLowerCase();
            const rc = (m.revenueCircle || "").toLowerCase();
            const th = (m.tehsil || "").toLowerCase();
            const ds = (m.district || "").toLowerCase();
            return eng.includes(searchTerm) || ur.includes(searchTerm) || rc.includes(searchTerm) || th.includes(searchTerm) || ds.includes(searchTerm);
        });
    }

    currentFilteredMasterMouzas = list;

    if (countBadge) countBadge.innerText = `${list.length} موضع جات`;

    if (list.length === 0) {
        tbody.innerHTML = `<tr><td colspan="12" class="text-center py-4 text-muted">کوئی موضع نہیں ملا۔</td></tr>`;
        return;
    }

    tbody.innerHTML = list.map((m, idx) => {
        const assignedMap = patwarMappings.find(map => map.revenueCircle === m.revenueCircle && map.mouzas.includes(m.village));
        const assignedCircle = patwarCircles.find(c => c.revenueCircle === m.revenueCircle && c.mouzas.includes(m.village));

        let statusBadge = `<span class="badge bg-secondary-subtle text-secondary border">غیر تفویض</span>`;
        if (assignedMap) {
            statusBadge = `<span class="badge bg-success-subtle text-success border border-success">✓ ${escapeHtml(assignedMap.patwariName)} (${escapeHtml(getMouzaDisplayName(assignedMap.patwarCircle))})</span>`;
        } else if (assignedCircle) {
            statusBadge = `<span class="badge bg-info-subtle text-info border border-info">${escapeHtml(getMouzaDisplayName(assignedCircle.circleName))}</span>`;
        }

        const savedUrdu = getManualUrdu(m.village);
        const urduCellContent = savedUrdu
            ? `<div class="d-flex align-items-center justify-content-center gap-1" id="urduView_${idx}">
                   <span class="fw-bold text-success">${escapeHtml(savedUrdu)}</span>
                   <button type="button" class="btn btn-sm btn-outline-primary py-0 px-1" onclick="window.openUrduEditor(${idx})" title="اردو نام تبدیل کریں">✏️</button>
               </div>`
            : `<div class="d-flex align-items-center justify-content-center" id="urduView_${idx}">
                   <button type="button" class="btn btn-sm btn-outline-primary py-0 px-1 fw-bold" onclick="window.openUrduEditor(${idx})">➕ Add Urdu</button>
               </div>`;

        return `
            <tr>
                <td>${idx + 1}</td>
                <td>${escapeHtml(m.district || 'Muzaffargarh')}</td>
                <td>${escapeHtml(m.tehsil || 'Kot Adu')}</td>
                <td class="fw-bold">${escapeHtml(m.revenueCircle)}</td>
                <td class="fw-bold text-primary">${escapeHtml(m.village)}</td>
                <td>
                    ${urduCellContent}
                    <div class="input-group input-group-sm d-none" id="urduEdit_${idx}" style="min-width: 140px;">
                        <input type="text" dir="rtl" class="form-control form-control-sm fw-bold" id="urduInput_${idx}" placeholder="اردو نام...">
                        <button type="button" class="btn btn-success btn-sm px-1 fw-bold" onclick="window.saveUrduName(${idx})" title="Save">✓</button>
                        <button type="button" class="btn btn-outline-secondary btn-sm px-1" onclick="window.cancelUrduEditor(${idx})" title="Cancel">✕</button>
                    </div>
                </td>
                <td class="fw-bold text-nowrap">${(m.totalDemand || 0).toLocaleString()}</td>
                <td class="text-success fw-bold text-nowrap">${(m.paidAmount || 0).toLocaleString()}</td>
                <td class="text-danger fw-bold text-nowrap">${(m.unpaidAmount || 0).toLocaleString()}</td>
                <td><span class="badge bg-light text-dark">${escapeHtml(m.year || '2025')} (${escapeHtml(m.season || 'Kharif')})</span></td>
                <td>${statusBadge}</td>
                <td class="text-nowrap">
                    <div class="btn-group btn-group-sm">
                        <button type="button" class="btn btn-outline-primary py-0 px-1 fw-bold" onclick="window.openEditMouzaModal(${idx})" title="ترمیم (Edit)">✏️</button>
                        <button type="button" class="btn btn-outline-danger py-0 px-1 fw-bold" onclick="window.deleteMasterMouza(${idx})" title="حذف (Delete)">🗑️</button>
                    </div>
                </td>
            </tr>
        `;
    }).join('');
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
            circles.map(c => `<option value="${c}">${c}</option>`).join('');
        if (cur && circles.includes(cur)) cSelect.value = cur;
        else if (circles.length > 0) {
            cSelect.value = circles[0];
            onCircleRevenueCircleChange();
        }
    }

    // Patwari Assign Form Dropdown
    const aSelect = document.getElementById('assignRevenueCircle');
    if (aSelect) {
        const cur = aSelect.value;
        aSelect.innerHTML = '<option value="">-- ریونیو سرکل منتخب کریں --</option>' +
            circles.map(c => `<option value="${c}">${c}</option>`).join('');
        if (cur && circles.includes(cur)) aSelect.value = cur;
        else if (circles.length > 0) {
            aSelect.value = circles[0];
            onAssignRevenueCircleChange();
        }
    }

    // Reports Dropdown
    const rSelect = document.getElementById('reportCircleSelect');
    if (rSelect) {
        const cur = rSelect.value;
        rSelect.innerHTML = '<option value="">-- ریونیو سرکل منتخب کریں --</option>' +
            circles.map(c => `<option value="${c}">${c}</option>`).join('');
        if (cur && circles.includes(cur)) rSelect.value = cur;
        else if (circles.length > 0) rSelect.value = circles[0];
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

function onCircleRevenueCircleChange(preserveSelection = false) {
    const circle = document.getElementById('circleRevenueCircle')?.value;
    const mainSelect = document.getElementById('mainMouzaSelect');
    const container = document.getElementById('circleMouzasChips');
    if (!circle || !mainSelect || !container) return;

    const prevMain = preserveSelection ? mainSelect.value : "";
    const prevChecked = preserveSelection
        ? new Set(Array.from(document.querySelectorAll('#circleMouzasChips .circle-mouza-checkbox:checked')).map(c => c.value))
        : null;

    const allVillagesInCircle = masterMouzas.filter(m => m.revenueCircle === circle);
    const assignedSet = getAssignedMouzasSet(circle);

    // Filter out already assigned mouzas!
    const availableVillages = allVillagesInCircle.filter(m => !assignedSet.has(m.village.toLowerCase()));

    // 1. Populate Central Mouza Dropdown with UNASSIGNED mouzas only!
    if (availableVillages.length === 0) {
        mainSelect.innerHTML = '<option value="">-- اس سرکل کے تمام موضع جات تفویض ہو چکے ہیں --</option>';
        container.innerHTML = `<div class="p-3 text-center text-muted">اس ریونیو سرکل کے تمام موضع جات پٹوار سرکلز میں شامل ہو چکے ہیں</div>`;
    } else {
        mainSelect.innerHTML = '<option value="">-- مرکزی موضع منتخب کریں --</option>' +
            availableVillages.map(v => `<option value="${escapeHtml(v.village)}">${escapeHtml(getMouzaDisplayName(v.village))}</option>`).join('');
        if (prevMain && availableVillages.some(v => v.village === prevMain)) {
            mainSelect.value = prevMain;
        }

        // 2. Populate Sub-Mouzas Container with UNASSIGNED mouzas only!
        renderSubMouzaChips(availableVillages, prevChecked);
    }

    updateCircleSelectionSummary();
    renderCreatedCirclesList();
}

function renderSubMouzaChips(availableVillages, prevChecked = null) {
    const container = document.getElementById('circleMouzasChips');
    if (!container) return;

    if (!availableVillages || availableVillages.length === 0) {
        container.innerHTML = `<div class="p-3 text-center text-muted">کوئی غیر تفویض شدہ موضع دستیاب نہیں ہے</div>`;
        return;
    }

    const selectedCentral = document.getElementById('mainMouzaSelect')?.value || "";

    container.innerHTML = availableVillages.map(m => {
        const isCentral = (m.village === selectedCentral);
        const isChecked = isCentral || (prevChecked ? prevChecked.has(m.village) : false);
        const displayName = getMouzaDisplayName(m.village);
        const manualUrdu = getManualUrdu(m.village);
        const searchData = `${m.village} ${manualUrdu}`.toLowerCase().trim();

        return `
            <div class="mouza-chip-item mb-2" data-name="${escapeHtml(searchData)}">
                <label class="card p-2 border shadow-sm cursor-pointer d-flex flex-row align-items-center gap-2 hover-bg-light ${isCentral ? 'border-primary bg-primary-subtle' : ''}">
                    <input type="checkbox" class="form-check-input circle-mouza-checkbox" value="${escapeHtml(m.village)}" data-demand="${m.totalDemand || 0}" ${isChecked ? 'checked' : ''} ${isCentral ? 'disabled' : ''}>
                    <div class="flex-grow-1">
                        <div class="fw-bold text-dark">${escapeHtml(displayName)} ${isCentral ? '<span class="badge bg-primary ms-1">مرکزی موضع</span>' : ''}</div>
                        <small class="text-primary fw-semibold">طلب: PKR ${(m.totalDemand || 0).toLocaleString()}</small>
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

    const prevChecked = new Set(Array.from(document.querySelectorAll('#circleMouzasChips .circle-mouza-checkbox:checked')).map(c => c.value));
    const allVillagesInCircle = masterMouzas.filter(m => m.revenueCircle === circle);
    const assignedSet = getAssignedMouzasSet(circle);
    const availableVillages = allVillagesInCircle.filter(m => !assignedSet.has(m.village.toLowerCase()));

    renderSubMouzaChips(availableVillages, prevChecked);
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
    const demandEl = document.getElementById('circleSelectedDemand');

    let sum = 0;
    checked.forEach(chk => {
        sum += parseFloat(chk.dataset.demand || '0') || 0;
    });

    if (countEl) countEl.innerText = checked.length;
    if (demandEl) demandEl.innerText = "PKR " + sum.toLocaleString();
}

function toggleAllCircleMouzas(select) {
    document.querySelectorAll('#circleMouzasChips .circle-mouza-checkbox').forEach(chk => {
        if (!chk.disabled) chk.checked = select;
    });
    updateCircleSelectionSummary();
}

function handleSavePatwarCircle(e) {
    e.preventDefault();
    const revCircle = (document.getElementById('circleRevenueCircle')?.value || '').trim();
    const centralMouza = (document.getElementById('mainMouzaSelect')?.value || '').trim();

    if (!revCircle || !centralMouza) {
        return alert("براہ کرم ریونیو سرکل اور مرکزی موضع منتخب کریں!");
    }

    const circleName = centralMouza;

    // Collect all checked sub-mouzas (including the central mouza)
    const checkedBoxes = document.querySelectorAll('#circleMouzasChips .circle-mouza-checkbox:checked');
    const selectedMouzas = Array.from(checkedBoxes).map(c => c.value);

    if (!selectedMouzas.includes(centralMouza)) {
        selectedMouzas.unshift(centralMouza);
    }

    const newCircleObj = {
        id: `pcircle_${Date.now()}`,
        revenueCircle: revCircle,
        circleName: circleName,
        centralMouza: centralMouza,
        mouzas: selectedMouzas,
        createdAt: new Date().toISOString()
    };

    patwarCircles.push(newCircleObj);
    localStorage.setItem('abiana_patwar_circles', JSON.stringify(patwarCircles));

    // Reset and re-render so assigned mouzas DISAPPEAR from future choices!
    onCircleRevenueCircleChange();
    onAssignRevenueCircleChange();
    renderAssignmentsTable();
    renderMasterMouzasTable();

    alert(`✅ پٹوار سرکل "${circleName}" (${selectedMouzas.length} موضع جات) کامیابی سے بن گیا! نیچے باکس میں شامل کر دیا گیا ہے۔`);
}

// Render the live created circles list under Step A (ONLY unassigned patwar circles!)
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

    const assignedCircleNames = new Set(
        patwarMappings
            .filter(m => m.revenueCircle === revCircle)
            .map(m => m.patwarCircle)
    );
    const circlesInThisRev = patwarCircles.filter(
        c => c.revenueCircle === revCircle && !assignedCircleNames.has(c.circleName)
    );
    if (countBadge) countBadge.innerText = circlesInThisRev.length;

    if (circlesInThisRev.length === 0) {
        container.innerHTML = `<div class="text-muted small text-center py-2">اس ریونیو سرکل میں کوئی غیر تفویض شدہ پٹوار سرکل باقی نہیں ہے</div>`;
        return;
    }

    container.innerHTML = circlesInThisRev.map(c => {
        let totalDemand = 0;
        c.mouzas.forEach(v => {
            const m = masterMouzas.find(x => x.revenueCircle === revCircle && x.village === v);
            if (m) totalDemand += (m.totalDemand || 0);
        });

        const sep = getListSeparator();
        const circleDisplay = getMouzaDisplayName(c.centralMouza || c.circleName);
        const mouzasList = c.mouzas.map(v => getMouzaDisplayName(v)).join(sep);

        return `
            <div class="card p-2 border-primary shadow-sm bg-white">
                <div class="d-flex justify-content-between align-items-center">
                    <div>
                        <div class="fw-bold fs-6 text-primary">${escapeHtml(circleDisplay)}</div>
                        <div class="small text-muted" style="font-size: 0.8rem;">
                            شامل موضع جات: <span class="text-dark fw-semibold">${escapeHtml(mouzasList)}</span>
                        </div>
                        <small class="badge bg-light text-primary border">کل طلب: PKR ${totalDemand.toLocaleString()}</small>
                    </div>
                    <div>
                        <button type="button" class="btn btn-sm btn-outline-danger py-1 px-2 fw-bold" onclick="window.deleteCreatedCircle('${c.id}')" title="حذف کریں اور موضع جات آزاد کریں">
                            🗑️
                        </button>
                    </div>
                </div>
            </div>
        `;
    }).join('');
}

window.deleteCreatedCircle = (circleId) => {
    const circle = patwarCircles.find(c => c.id === circleId);
    if (!circle) return;

    if (confirm(`کیا آپ پٹوار سرکل "${getMouzaDisplayName(circle.circleName)}" کو حذف کرنا چاہتے ہیں؟ اس کے تمام موضع جات دوبارہ فہرست میں شامل ہو جائیں گے۔`)) {
        // Also remove any assignment using this circle
        patwarMappings = patwarMappings.filter(m => !(m.revenueCircle === circle.revenueCircle && m.patwarCircle === circle.circleName));
        localStorage.setItem('abiana_patwar_mappings', JSON.stringify(patwarMappings));

        patwarCircles = patwarCircles.filter(c => c.id !== circleId);
        localStorage.setItem('abiana_patwar_circles', JSON.stringify(patwarCircles));

        onCircleRevenueCircleChange();
        onAssignRevenueCircleChange();
        renderAssignmentsTable();
        renderMasterMouzasTable();
    }
};

// ==========================================================================
// 4. PATWARI ASSIGNMENT MODULE (No Duplicates & Instant Search)
// ==========================================================================
function onAssignRevenueCircleChange(preserveSelection = false) {
    const revCircle = document.getElementById('assignRevenueCircle')?.value;
    const patwarSelect = document.getElementById('assignPatwarCircle');
    const detailsDiv = document.getElementById('assignCircleDetails');
    if (!patwarSelect) return;

    const prevPatwar = preserveSelection ? patwarSelect.value : "";

    if (!revCircle) {
        patwarSelect.innerHTML = '<option value="">-- پٹوار سرکل منتخب کریں --</option>';
        if (detailsDiv) detailsDiv.classList.add('d-none');
        return;
    }

    const allCirclesInRev = patwarCircles.filter(c => c.revenueCircle === revCircle);
    const assignedCircleNames = new Set(
        patwarMappings
            .filter(m => m.revenueCircle === revCircle)
            .map(m => m.patwarCircle)
    );
    const availableCircles = allCirclesInRev.filter(c => !assignedCircleNames.has(c.circleName));

    if (availableCircles.length === 0) {
        patwarSelect.innerHTML = '<option value="">-- تمام پٹوار سرکلز تفویض ہو چکے ہیں یا کوئی سرکل نہیں بنا --</option>';
        if (detailsDiv) detailsDiv.classList.add('d-none');
        return;
    }

    patwarSelect.innerHTML = '<option value="">-- پٹوار سرکل منتخب کریں --</option>' +
        availableCircles.map(c => `<option value="${escapeHtml(c.circleName)}">${escapeHtml(getMouzaDisplayName(c.centralMouza || c.circleName))} (${c.mouzas.length} موضع جات)</option>`).join('');

    if (prevPatwar && availableCircles.some(c => c.circleName === prevPatwar)) {
        patwarSelect.value = prevPatwar;
        onAssignPatwarCircleChange();
    } else if (detailsDiv) {
        detailsDiv.classList.add('d-none');
    }
}

function onAssignPatwarCircleChange() {
    const revCircle = document.getElementById('assignRevenueCircle')?.value;
    const patwarCircleName = document.getElementById('assignPatwarCircle')?.value;
    const detailsDiv = document.getElementById('assignCircleDetails');
    const listSpan = document.getElementById('assignCircleMouzasList');
    const demandSpan = document.getElementById('assignCircleDemand');

    if (!patwarCircleName || !detailsDiv) return;

    const circleObj = patwarCircles.find(c => c.revenueCircle === revCircle && c.circleName === patwarCircleName);
    if (circleObj) {
        let demand = 0;
        circleObj.mouzas.forEach(v => {
            const m = masterMouzas.find(x => x.revenueCircle === revCircle && x.village === v);
            if (m) demand += (m.totalDemand || 0);
        });

        const mouzasList = circleObj.mouzas.map(v => getMouzaDisplayName(v)).join(getListSeparator());
        if (listSpan) listSpan.innerText = mouzasList;
        if (demandSpan) demandSpan.innerText = "PKR " + demand.toLocaleString();
        detailsDiv.classList.remove('d-none');
    } else {
        detailsDiv.classList.add('d-none');
    }
}

function handleSavePatwariAssignment(e) {
    e.preventDefault();
    const patwariName = (document.getElementById('patwariNameInput')?.value || '').trim();
    const revCircle = (document.getElementById('assignRevenueCircle')?.value || '').trim();
    const patwarCircle = (document.getElementById('assignPatwarCircle')?.value || '').trim();

    if (!patwariName || !revCircle || !patwarCircle) {
        return alert("نام پٹواری، ریونیو سرکل اور پٹوار سرکل کا انتخاب لازمی ہے!");
    }

    const circleObj = patwarCircles.find(c => c.revenueCircle === revCircle && c.circleName === patwarCircle);
    if (!circleObj) {
        return alert("منتخب پٹوار سرکل نہیں مل سکا!");
    }

    const mappingId = `map_${Date.now()}`;
    const newMapping = {
        id: mappingId,
        patwariName,
        revenueCircle: revCircle,
        patwarCircle,
        mouzas: circleObj.mouzas,
        createdAt: new Date().toISOString()
    };

    patwarMappings.push(newMapping);
    localStorage.setItem('abiana_patwar_mappings', JSON.stringify(patwarMappings));

    // Reset inputs
    document.getElementById('patwariNameInput').value = '';
    onAssignRevenueCircleChange();
    renderCreatedCirclesList();
    renderAssignmentsTable();
    renderMasterMouzasTable();

    alert(`✅ پٹواری "${patwariName}" کو پٹوار سرکل "${patwarCircle}" کامیابی سے تفویض کر دیا گیا!`);
}

function renderAssignmentsTable(searchTerm = "") {
    const tbody = document.getElementById('assignmentsTableBody');
    if (!tbody) return;

    let list = patwarMappings;
    if (searchTerm) {
        const term = searchTerm.toLowerCase().trim();
        list = list.filter(m => 
            m.patwariName.toLowerCase().includes(term) ||
            m.patwarCircle.toLowerCase().includes(term) ||
            getManualUrdu(m.patwarCircle).toLowerCase().includes(term) ||
            m.revenueCircle.toLowerCase().includes(term) ||
            m.mouzas.some(v => v.toLowerCase().includes(term) || getManualUrdu(v).toLowerCase().includes(term))
        );
    }

    if (list.length === 0) {
        tbody.innerHTML = `<tr><td colspan="9" class="text-center py-4 text-muted">کوئی پٹواری یا پٹوار سرکل تعینات نہیں ہے۔ اوپر فارم سے شامل کریں۔</td></tr>`;
        return;
    }

    const sep = getListSeparator();
    tbody.innerHTML = list.map((m, idx) => {
        let demand = 0, paid = 0, unpaid = 0;
        m.mouzas.forEach(v => {
            const item = masterMouzas.find(x => x.revenueCircle === m.revenueCircle && x.village === v);
            if (item) {
                demand += (item.totalDemand || 0);
                paid += (item.paidAmount || 0);
                unpaid += (item.unpaidAmount || 0);
            }
        });

        const patwarCircleDisplay = getMouzaDisplayName(m.patwarCircle);
        const mouzasList = m.mouzas.map(v => getMouzaDisplayName(v)).join(sep);

        return `
            <tr>
                <td>${idx + 1}</td>
                <td class="fw-bold text-dark fs-6">${escapeHtml(m.patwariName)}</td>
                <td class="fw-bold text-primary">${escapeHtml(m.revenueCircle)}</td>
                <td class="fw-bold">${escapeHtml(patwarCircleDisplay)}</td>
                <td class="text-start">${escapeHtml(mouzasList)}</td>
                <td class="fw-bold">PKR ${demand.toLocaleString()}</td>
                <td class="text-success fw-bold">PKR ${paid.toLocaleString()}</td>
                <td class="text-danger fw-bold">PKR ${unpaid.toLocaleString()}</td>
                <td>
                    <div class="btn-group btn-group-sm">
                        <button type="button" class="btn btn-outline-primary py-0 px-2 fw-bold" onclick="window.openEditMappingModal('${m.id}')" title="ترمیم">
                            ✏️ ترمیم
                        </button>
                        <button type="button" class="btn btn-outline-danger py-0 px-2 fw-bold" onclick="window.deleteMapping('${m.id}')" title="حذف">
                            🗑️
                        </button>
                    </div>
                </td>
            </tr>
        `;
    }).join('');
}

window.openEditMappingModal = (id) => {
    const map = patwarMappings.find(m => m.id === id);
    if (!map) return;

    currentEditingMappingId = id;
    document.getElementById('editMappingId').value = id;
    document.getElementById('editPatwariName').value = map.patwariName;
    document.getElementById('editRevenueCircle').value = map.revenueCircle;
    document.getElementById('editPatwarCircle').value = map.patwarCircle;

    const container = document.getElementById('editMouzaChipsContainer');
    const villages = masterMouzas.filter(m => m.revenueCircle === map.revenueCircle);

    container.innerHTML = villages.map((v, vIdx) => {
        const isChecked = map.mouzas.includes(v.village);
        return `
            <div class="form-check form-check-inline small mb-1">
                <input class="form-check-input edit-mouza-chk" type="checkbox" value="${escapeHtml(v.village)}" id="chk_edit_${vIdx}" ${isChecked ? 'checked' : ''}>
                <label class="form-check-label fw-bold" for="chk_edit_${vIdx}">${escapeHtml(getMouzaDisplayName(v.village))}</label>
            </div>
        `;
    }).join('');

    const modal = new bootstrap.Modal(document.getElementById('editMappingModal'));
    modal.show();
};

function handleSaveEditedMapping() {
    if (!currentEditingMappingId) return;
    const map = patwarMappings.find(m => m.id === currentEditingMappingId);
    if (!map) return;

    const pName = document.getElementById('editPatwariName')?.value.trim();
    const pCircle = document.getElementById('editPatwarCircle')?.value.trim();

    const checked = Array.from(document.querySelectorAll('#editMouzaChipsContainer .edit-mouza-chk:checked')).map(c => c.value);
    if (!pName || !pCircle || checked.length === 0) {
        return alert("نام، پٹوار سرکل اور کم از کم ایک موضع لازمی ہے!");
    }

    const oldCircleName = map.patwarCircle;
    map.patwariName = pName;
    map.patwarCircle = pCircle;
    map.mouzas = checked;

    const cObj = patwarCircles.find(c => c.revenueCircle === map.revenueCircle && c.circleName === oldCircleName);
    if (cObj) {
        cObj.circleName = pCircle;
        cObj.mouzas = checked;
        localStorage.setItem('abiana_patwar_circles', JSON.stringify(patwarCircles));
    }

    localStorage.setItem('abiana_patwar_mappings', JSON.stringify(patwarMappings));

    const modalEl = document.getElementById('editMappingModal');
    const modal = bootstrap.Modal.getInstance(modalEl);
    if (modal) modal.hide();

    renderCreatedCirclesList();
    renderAssignmentsTable();
    renderMasterMouzasTable();
    alert("ترمیم کامیابی سے محفوظ ہو گئی!");
}

window.deleteMapping = (id) => {
    const map = patwarMappings.find(m => m.id === id);
    if (!map) return;
    if (confirm(`کیا آپ واقعی پٹواری "${map.patwariName}" کی تقرری حذف کرنا چاہتے ہیں؟ پٹوار سرکل دوبارہ دستیاب ہو جائے گا۔`)) {
        patwarMappings = patwarMappings.filter(m => m.id !== id);
        localStorage.setItem('abiana_patwar_mappings', JSON.stringify(patwarMappings));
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
async function handleUpdateCollectionsExcel() {
    const input = document.getElementById('reportUpdateExcel');
    const files = input ? input.files : null;
    if (!files || files.length === 0) {
        return alert("براہ کرم نئی وصولی شیٹ منتخب کریں!");
    }

    let updatedCount = 0;
    for (let f = 0; f < files.length; f++) {
        const file = files[f];
        try {
            const buf = await file.arrayBuffer();
            const wb = XLSX.read(new Uint8Array(buf), { type: 'array' });
            const sheet = wb.Sheets[wb.SheetNames[0]];
            const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });

            rows.forEach(row => {
                const circle = String(row['RevenueCircle Name'] || row['RevenueCircle'] || "").trim();
                const village = String(row['Village'] || row['Mouza'] || "").trim();
                const rawDemand = parseFloat(String(row['Total Abiana'] || "0").replace(/,/g, '')) || 0;
                const status = String(row['Status'] || "UNPAID").toUpperCase().trim();

                if (!village || !circle) return;

                const match = masterMouzas.find(m => 
                    m.revenueCircle.toLowerCase() === circle.toLowerCase() && 
                    m.village.toLowerCase() === village.toLowerCase()
                );

                if (match) {
                    if (status.includes("PAID") && !status.includes("UNPAID")) {
                        match.paidAmount = rawDemand;
                        match.unpaidAmount = 0;
                    } else {
                        match.paidAmount = 0;
                        match.unpaidAmount = rawDemand;
                    }
                    updatedCount++;
                }
            });
        } catch(e) {
            console.error("Error reading update file:", e);
        }
    }

    localStorage.setItem('abiana_master_mouzas', JSON.stringify(masterMouzas));
    refreshAllUI();
    handleGenerateReport();
    alert(`✅ وصولی رقم کامیابی سے اپڈیٹ ہو گئی! (${updatedCount} ریکارڈز اپڈیٹ ہوئے)`);
}

window.editRowRemission = (remKey, idx) => {
    const viewEl = document.getElementById(`remView_${idx}`);
    const editEl = document.getElementById(`remEdit_${idx}`);
    const inputEl = document.getElementById(`remInput_${idx}`);
    if (viewEl) viewEl.classList.add('d-none');
    if (editEl) editEl.classList.remove('d-none');
    if (inputEl) {
        inputEl.focus();
        inputEl.select();
        inputEl.onkeydown = (e) => {
            if (e.key === 'Enter') {
                e.preventDefault();
                window.saveRowRemission(remKey, idx);
            } else if (e.key === 'Escape') {
                if (editEl) editEl.classList.add('d-none');
                if (viewEl) viewEl.classList.remove('d-none');
            }
        };
    }
};

window.saveRowRemission = (remKey, idx) => {
    const inputEl = document.getElementById(`remInput_${idx}`);
    const raw = parseFloat(inputEl ? inputEl.value : '0');
    const val = isNaN(raw) || raw < 0 ? 0 : raw;
    remissionMap[remKey] = val;
    localStorage.setItem('abiana_remissions', JSON.stringify(remissionMap));
    handleGenerateReport();
};

function handleGenerateReport() {
    const circle = document.getElementById('reportCircleSelect')?.value;
    const year = document.getElementById('reportYearSelect')?.value || "2025";
    const season = document.getElementById('reportSeasonSelect')?.value || "Kharif";
    const showRemission = document.getElementById('reportRemissionToggle')?.checked || false;

    if (!circle) {
        return alert("براہ کرم قانونگوئی / ریونیو سرکل منتخب کریں!");
    }

    const seasonUrdu = (season === 'Kharif') ? 'خریف' : 'ربیع';

    // Header info (Original English data names)
    document.getElementById('repHeadingTitle').innerText = `آبیانہ وصولی و بقایا جات رپورٹ برائے سال ${year} فصل ${seasonUrdu}`;
    document.getElementById('repCircleName').innerText = circle;
    document.getElementById('repGeneratedDate').innerText = new Date().toLocaleDateString('en-GB');

    const sampleMouza = masterMouzas.find(m => m.revenueCircle === circle) || masterMouzas[0] || {};
    document.getElementById('repTehsilName').innerText = sampleMouza.tehsil || "Kot Adu";
    document.getElementById('repDistrictName').innerText = sampleMouza.district || "Muzaffargarh";
    document.getElementById('repWasilBakiName').innerText = sampleMouza.wasilBaki || "wbnkotaddu";

    // Toggle Remission Column
    const thRemission = document.getElementById('thRemissionCol');
    const remBox = document.getElementById('repRemissionBox');
    if (thRemission) thRemission.classList.toggle('d-none', !showRemission);
    if (remBox) remBox.classList.toggle('d-none', !showRemission);

    const circleMappings = patwarMappings.filter(m => m.revenueCircle === circle);

    const tbody = document.getElementById('reportTableBody');
    const tfoot = document.getElementById('reportTableFoot');
    if (!tbody || !tfoot) return;

    if (circleMappings.length === 0) {
        tbody.innerHTML = `<tr><td colspan="8" class="text-center py-4 text-muted">اس ریونیو سرکل کے لیے کوئی پٹوار سرکل یا پٹواری تعینات نہیں ہے۔</td></tr>`;
        tfoot.innerHTML = '';
        lastReportData = null;
        return;
    }

    let grandDemand = 0, grandPaid = 0, grandUnpaid = 0, grandRemission = 0;
    const exportRows = [];

    tbody.innerHTML = circleMappings.map((map, idx) => {
        let mDemand = 0, mPaid = 0, mUnpaid = 0;

        map.mouzas.forEach(v => {
            const m = masterMouzas.find(x => x.revenueCircle === circle && x.village === v);
            if (m) {
                mDemand += (m.totalDemand || 0);
                mPaid += (m.paidAmount || 0);
                mUnpaid += (m.unpaidAmount || 0);
            }
        });

        const remKey = `${circle}___${year}___${season}___${map.id}`;
        const remission = showRemission ? (parseFloat(remissionMap[remKey]) || 0) : 0;
        const netUnpaid = Math.max(0, mDemand - mPaid - remission);
        const recoveryPct = mDemand > 0 ? Math.round((mPaid / mDemand) * 100) : 0;

        grandDemand += mDemand;
        grandPaid += mPaid;
        grandUnpaid += netUnpaid;
        grandRemission += remission;

        const patwarCircleDisplay = getMouzaDisplayName(map.patwarCircle);
        const circleObj = patwarCircles.find(c => c.revenueCircle === circle && c.circleName === map.patwarCircle);
        const centralKey = (circleObj?.centralMouza || map.patwarCircle || '').trim().toLowerCase();
        const patwarCircleKey = String(map.patwarCircle || '').trim().toLowerCase();
        const patwarCircleDispKey = patwarCircleDisplay.trim().toLowerCase();

        const subMouzas = map.mouzas.filter(v => {
            const vClean = String(v || '').trim().toLowerCase();
            if (!vClean) return false;
            if (vClean === centralKey || vClean === patwarCircleKey) return false;
            if (getMouzaDisplayName(v).trim().toLowerCase() === patwarCircleDispKey) return false;
            return true;
        });
        const mouzasText = subMouzas.map(v => getMouzaDisplayName(v)).join(getListSeparator());
        const combinedCircleAndMouzas = mouzasText ? `${patwarCircleDisplay}: ${mouzasText}` : patwarCircleDisplay;

        exportRows.push({
            sr: idx + 1,
            patwariName: map.patwariName,
            circleAndMouzas: combinedCircleAndMouzas,
            demand: mDemand,
            paid: mPaid,
            remission: remission,
            unpaid: netUnpaid,
            pct: `${recoveryPct}%`
        });

        const remissionCell = showRemission ? `
            <td class="text-warning fw-bold">
                <div class="d-flex align-items-center justify-content-center gap-1" id="remView_${idx}">
                    <span>PKR ${remission.toLocaleString()}</span>
                    <button type="button" class="btn btn-sm btn-outline-primary py-0 px-2 no-print" onclick="window.editRowRemission('${remKey}', ${idx})" title="چھوٹ درج کریں / Edit">
                        ✏️ Edit
                    </button>
                </div>
                <div class="input-group input-group-sm d-none no-print" id="remEdit_${idx}" style="min-width: 130px;">
                    <input type="number" min="0" step="1" class="form-control form-control-sm text-center fw-bold" id="remInput_${idx}" value="${remission}">
                    <button type="button" class="btn btn-success btn-sm px-2 fw-bold" onclick="window.saveRowRemission('${remKey}', ${idx})" title="Save">✓</button>
                </div>
            </td>
        ` : '';

        return `
            <tr>
                <td class="fw-bold">${idx + 1}</td>
                <td class="fw-bold text-dark fs-6">${escapeHtml(map.patwariName)}</td>
                <td class="text-start">
                    <span class="fw-bold text-primary">${escapeHtml(patwarCircleDisplay)}${mouzasText ? ': ' : ''}</span>${mouzasText ? `<span class="text-muted">${escapeHtml(mouzasText)}</span>` : ''}
                </td>
                <td class="fw-bold">PKR ${mDemand.toLocaleString()}</td>
                <td class="text-success fw-bold">PKR ${mPaid.toLocaleString()}</td>
                ${remissionCell}
                <td class="text-danger fw-bold">PKR ${netUnpaid.toLocaleString()}</td>
                <td class="fw-bold"><span class="badge ${recoveryPct >= 50 ? 'bg-success' : 'bg-warning text-dark'}">${recoveryPct}%</span></td>
            </tr>
        `;
    }).join('');

    const overallPct = grandDemand > 0 ? Math.round((grandPaid / grandDemand) * 100) : 0;

    tfoot.innerHTML = `
        <tr class="table-dark fs-6">
            <td colspan="3" class="text-start pe-3">میزان کل (Grand Total)</td>
            <td>PKR ${grandDemand.toLocaleString()}</td>
            <td class="text-success">PKR ${grandPaid.toLocaleString()}</td>
            ${showRemission ? `<td class="text-warning">PKR ${grandRemission.toLocaleString()}</td>` : ''}
            <td class="text-danger">PKR ${grandUnpaid.toLocaleString()}</td>
            <td>${overallPct}%</td>
        </tr>
    `;

    lastReportData = {
        circle,
        year,
        season,
        showRemission,
        rows: exportRows,
        grandDemand,
        grandPaid,
        grandRemission,
        grandUnpaid,
        overallPct
    };

    // Summary Card updates
    document.getElementById('repGrandDemand').innerText = "PKR " + grandDemand.toLocaleString();
    document.getElementById('repGrandPaid').innerText = "PKR " + grandPaid.toLocaleString();
    if (document.getElementById('repGrandRemission')) document.getElementById('repGrandRemission').innerText = "PKR " + grandRemission.toLocaleString();
    document.getElementById('repGrandUnpaid').innerText = "PKR " + grandUnpaid.toLocaleString();
    document.getElementById('repGrandPct').innerText = `${overallPct}%`;
}

function handleExportReportExcel() {
    if (!lastReportData || !lastReportData.rows || lastReportData.rows.length === 0) {
        return alert("پہلے رپورٹ تیار کریں!");
    }

    const d = lastReportData;
    const aoa = [
        ["حکومت پنجاب - محکمہ انہار و آبپاشی"],
        [`آبیانہ وصولی و بقایا جات رپورٹ | ریونیو سرکل: ${d.circle} | سال: ${d.year} | فصل: ${d.season}`],
        [],
        [
            "نمبر شمار",
            "نام پٹواری",
            "پٹوار سرکل و شامل موضع جات",
            "کل رقم / ڈیمانڈ (PKR)",
            "وصول شدہ رقم (PKR)",
            ...(d.showRemission ? ["چھوٹ / ری مشن (PKR)"] : []),
            "بقایا رقم (PKR)",
            "فیصد وصولی"
        ]
    ];

    d.rows.forEach(r => {
        aoa.push([
            r.sr,
            r.patwariName,
            r.circleAndMouzas,
            r.demand,
            r.paid,
            ...(d.showRemission ? [r.remission] : []),
            r.unpaid,
            r.pct
        ]);
    });

    aoa.push([
        "میزان کل",
        "-",
        "-",
        d.grandDemand,
        d.grandPaid,
        ...(d.showRemission ? [d.grandRemission] : []),
        d.grandUnpaid,
        `${d.overallPct}%`
    ]);

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "RecoveryReport");
    XLSX.writeFile(wb, `Abiana_Recovery_Report_${d.circle}_${d.year}_${d.season}.xlsx`);
}

// ==========================================================================
// REFRESH & SYNC
// ==========================================================================
function getUniqueCircles() {
    return Array.from(new Set(masterMouzas.map(m => m.revenueCircle))).filter(Boolean).sort();
}

function refreshAllUI() {
    // 1. KPI Cards
    const districts = getUniqueDistricts();
    const tehsils = getTehsilsForDistrict("all");
    const circles = getUniqueCircles();

    let totalDemand = 0, totalPaid = 0;
    masterMouzas.forEach(m => {
        totalDemand += (m.totalDemand || 0);
        totalPaid += (m.paidAmount || 0);
    });

    const dEl = document.getElementById('mTotalDistricts');
    const tEl = document.getElementById('mTotalTehsils');
    const cEl = document.getElementById('mTotalCircles');
    const mEl = document.getElementById('mTotalMouzas');
    const demEl = document.getElementById('mTotalMasterDemand');
    const pEl = document.getElementById('mTotalMasterPaid');

    if (dEl) dEl.innerText = districts.length;
    if (tEl) tEl.innerText = tehsils.length;
    if (cEl) cEl.innerText = circles.length;
    if (mEl) mEl.innerText = masterMouzas.length;
    if (demEl) demEl.innerText = "PKR " + totalDemand.toLocaleString();
    if (pEl) pEl.innerText = "PKR " + totalPaid.toLocaleString();

    // 2. Hierarchy Filters
    populateHierarchyFilters();

    // 3. Dropdowns
    populateAllCircleDropdowns();

    // 4. Tables
    renderAssignmentsTable();
    renderCreatedCirclesList();
}

async function syncFromFirestore() {
    if (!db) return;
    try {
        if (currentUser) {
            try {
                const urduDoc = await getDoc(doc(db, "users", currentUser.uid, "settings", "urdu_names"));
                if (urduDoc.exists() && urduDoc.data().names && typeof urduDoc.data().names === 'object') {
                    manualUrduMap = { ...urduDoc.data().names, ...manualUrduMap };
                    localStorage.setItem('abiana_manual_urdu_names', JSON.stringify(manualUrduMap));
                }
            } catch (ue) {
                console.warn("Urdu names Firestore fetch warning:", ue);
            }
        }

        const snap = await getDocs(collection(db, "master_mouzas"));
        if (!snap.empty) {
            const list = [];
            snap.forEach(d => list.push({ ...d.data(), _docId: d.id }));
            masterMouzas = list;
            localStorage.setItem('abiana_master_mouzas', JSON.stringify(masterMouzas));
            refreshAllUI();
        } else {
            refreshLanguageDependentUI();
        }
    } catch(e) {
        console.warn("Firestore sync warning:", e);
    }
}

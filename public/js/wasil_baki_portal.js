/**
 * ABIANA PRO - Wasil Baki Nawees Dedicated Portal Controller
 * Pure Static Vanilla JS + Firebase SDK Modular CDN
 * 
 * Modules:
 * 1. Multi-Excel Master Hierarchy Upload (Division, District, Tehsil, WasilBaki, RevenueCircle, Village, Demand, Status, Year, Season)
 * 2. Cascading Hierarchy Filters (District -> Tehsil -> Kanongoi / Revenue Circle)
 * 3. Patwar Circle Creator & Sub-Mouzas Mapping
 * 4. Patwari Assignment (with Search & No-Duplicate Circles)
 * 5. Automated 1-Page Official Recovery Reports with Remission Toggle & Excel Export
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
    getDoc,
    getDocs, 
    deleteDoc, 
    writeBatch 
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

// State
let currentUser = null;
let masterMouzas = [];
let patwarCircles = [];
let patwarMappings = [];
let authMode = 'login';
let currentEditingMappingId = null;

// Official Punjab Irrigation Sample Data (Kot Adu / Muzaffargarh / Gujrat circle)
const DEFAULT_SAMPLE_MOUZAS = [
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Ran", totalDemand: 769920, paidAmount: 598204, unpaidAmount: 171716, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Bait Uttara", totalDemand: 572109, paidAmount: 0, unpaidAmount: 572109, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Bakhar Noon", totalDemand: 577240, paidAmount: 0, unpaidAmount: 577240, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Panwar Janobi", totalDemand: 95404, paidAmount: 0, unpaidAmount: 95404, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Rao Bela Gharbi", totalDemand: 1386986, paidAmount: 927154, unpaidAmount: 459832, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Chukamir", totalDemand: 307730, paidAmount: 307730, unpaidAmount: 0, year: "2025", season: "Kharif" },
    { division: "Muzaffargarh", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Downa", totalDemand: 831772, paidAmount: 564087, unpaidAmount: 267685, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Bait Malana", totalDemand: 536985, paidAmount: 0, unpaidAmount: 536985, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Verar Abreend", totalDemand: 617747, paidAmount: 0, unpaidAmount: 617747, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Alu Rid", totalDemand: 2727682, paidAmount: 0, unpaidAmount: 2727682, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Haji Shah", totalDemand: 485341, paidAmount: 394187, unpaidAmount: 91154, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Kahawar", totalDemand: 1604856, paidAmount: 1604856, unpaidAmount: 0, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Verar Sipra", totalDemand: 350924, paidAmount: 205643, unpaidAmount: 145281, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Bait Ranujha", totalDemand: 2622133, paidAmount: 1468177, unpaidAmount: 1153956, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Mouza Dona", totalDemand: 1020926, paidAmount: 0, unpaidAmount: 1020926, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Bait Sohni", totalDemand: 3094895, paidAmount: 1886117, unpaidAmount: 1208778, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Hans", totalDemand: 208361, paidAmount: 0, unpaidAmount: 208361, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Panwar Shumali", totalDemand: 1204719, paidAmount: 1204719, unpaidAmount: 0, year: "2025", season: "Kharif" },
    { division: "Kotadu", district: "Muzaffargarh", tehsil: "Kot Adu", wasilBaki: "wbnkotaddu", revenueCircle: "Gujrat", village: "Dibbi Shah", totalDemand: 1057813, paidAmount: 1057813, unpaidAmount: 0, year: "2025", season: "Kharif" }
];

// Initial Patwar Circles Sample
const DEFAULT_SAMPLE_CIRCLES = [
    { id: "circle_ran", revenueCircle: "Gujrat", circleName: "پٹوار سرکل ران", mouzas: ["Ran", "Bait Uttara", "Bakhar Noon"] },
    { id: "circle_raobela", revenueCircle: "Gujrat", circleName: "پٹوار سرکل راؤ بیلا", mouzas: ["Rao Bela Gharbi", "Chukamir", "Downa"] },
    { id: "circle_hajishah", revenueCircle: "Gujrat", circleName: "پٹوار سرکل حاجی شاہ", mouzas: ["Haji Shah", "Kahawar", "Verar Sipra"] },
    { id: "circle_baitranujha", revenueCircle: "Gujrat", circleName: "پٹوار سرکل بیت رانجھا", mouzas: ["Bait Ranujha", "Mouza Dona", "Bait Sohni"] }
];

// Initial Patwari Mappings Sample
const DEFAULT_SAMPLE_MAPPINGS = [
    { id: "map_1", patwariName: "محمد ماجد خان پٹواری", patwariPhone: "0300-7382910", revenueCircle: "Gujrat", patwarCircle: "پٹوار سرکل ران", mouzas: ["Ran", "Bait Uttara", "Bakhar Noon"] },
    { id: "map_2", patwariName: "ملک اسلم پٹواری", patwariPhone: "0301-4455667", revenueCircle: "Gujrat", patwarCircle: "پٹوار سرکل راؤ بیلا", mouzas: ["Rao Bela Gharbi", "Chukamir", "Downa"] }
];

// ==========================================================================
// LIFECYCLE INITIALIZATION
// ==========================================================================
document.addEventListener('DOMContentLoaded', () => {
    initTheme();
    loadCachedData();
    setupAuth();
    setupWbEventListeners();
    refreshAllUI();
});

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
    if (!masterMouzas || masterMouzas.length === 0) {
        masterMouzas = DEFAULT_SAMPLE_MOUZAS;
        localStorage.setItem('abiana_master_mouzas', JSON.stringify(masterMouzas));
    }

    const cc = localStorage.getItem('abiana_patwar_circles');
    if (cc) {
        try { patwarCircles = JSON.parse(cc); } catch(e){}
    }
    if (!patwarCircles || patwarCircles.length === 0) {
        patwarCircles = DEFAULT_SAMPLE_CIRCLES;
        localStorage.setItem('abiana_patwar_circles', JSON.stringify(patwarCircles));
    }

    const cMap = localStorage.getItem('abiana_patwar_mappings');
    if (cMap) {
        try { patwarMappings = JSON.parse(cMap); } catch(e){}
    }
    if (!patwarMappings || patwarMappings.length === 0) {
        patwarMappings = DEFAULT_SAMPLE_MAPPINGS;
        localStorage.setItem('abiana_patwar_mappings', JSON.stringify(patwarMappings));
    }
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
                refreshAllUI();
                syncFromFirestore();
            } catch (err) {
                console.error("Auth error:", err);
                showAuthAlert(err.message);
            } finally {
                setAuthLoading(false);
            }
        };
    }

    const logoutBtn = document.getElementById('wbBtnLogout');
    if (logoutBtn) {
        logoutBtn.onclick = async () => {
            if (confirm("کیا آپ لاگ آؤٹ کرنا چاہتے ہیں؟")) {
                localStorage.removeItem('abiana_logged_in');
                localStorage.removeItem('abiana_user_email');
                localStorage.removeItem('abiana_user_role');
                document.documentElement.classList.remove('auth-logged-in');
                document.documentElement.classList.add('auth-logged-out');
                document.getElementById('wbMainSection')?.classList.add('d-none');
                document.getElementById('wbAuthSection')?.classList.remove('d-none');
                await signOut(auth);
            }
        };
    }

    onAuthStateChanged(auth, async (user) => {
        if (user) {
            currentUser = user;
            localStorage.setItem('abiana_logged_in', 'true');
            localStorage.setItem('abiana_user_email', user.email);

            let role = localStorage.getItem('abiana_user_role') || 'wasil_baki';
            try {
                const uDoc = await getDoc(doc(db, "users", user.uid));
                if (uDoc.exists() && uDoc.data().role) {
                    role = uDoc.data().role;
                }
            } catch(e) {}

            localStorage.setItem('abiana_user_role', role);
            if (role === 'patwari') {
                window.location.replace('index.html');
                return;
            }

            const emailEl = document.getElementById('wbUserEmailDisplay');
            if (emailEl) {
                emailEl.innerText = `👤 ${user.email}`;
                emailEl.classList.remove('d-none');
            }

            setCloudStatus("Cloud Synced 🟢");
            syncFromFirestore();
        } else {
            currentUser = null;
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
// EVENT LISTENERS & SETUP
// ==========================================================================
function setupWbEventListeners() {
    // 1. Master Excel Upload
    document.getElementById('btnImportMaster')?.addEventListener('click', handleMasterExcelUpload);
    document.getElementById('btnClearMasterData')?.addEventListener('click', handleClearMasterData);

    // 2. Cascading Hierarchy Filters (District -> Tehsil -> Kanongoi)
    document.getElementById('filterDistrict')?.addEventListener('change', onFilterDistrictChange);
    document.getElementById('filterTehsil')?.addEventListener('change', onFilterTehsilChange);
    document.getElementById('filterRevenueCircle')?.addEventListener('change', onFilterCircleChange);

    // 3. Patwar Circle Creation
    document.getElementById('circleRevenueCircle')?.addEventListener('change', onCircleRevenueCircleChange);
    document.getElementById('quickMainMouzaSelect')?.addEventListener('change', (e) => {
        const val = e.target.value;
        if (val) {
            document.getElementById('circleNameInput').value = `پٹوار سرکل ${val}`;
        }
    });
    document.getElementById('btnSelectAllCircleMouzas')?.addEventListener('click', () => toggleAllCircleMouzas(true));
    document.getElementById('btnDeselectAllCircleMouzas')?.addEventListener('click', () => toggleAllCircleMouzas(false));
    document.getElementById('createCircleForm')?.addEventListener('submit', handleSavePatwarCircle);

    // 4. Patwari Assignment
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
// 1. MASTER EXCEL UPLOAD MODULE (1 or 5+ Files Aggregator)
// ==========================================================================
async function handleMasterExcelUpload() {
    const input = document.getElementById('masterExcelFiles');
    const files = input ? input.files : null;
    if (!files || files.length === 0) {
        return alert("براہ کرم ایک یا 5 سے زائد ایکسل فائلیں منتخب کریں!");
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

    const mouzaMap = new Map();
    aggregatedRows.forEach(row => {
        const division = String(row['Division'] || row['ڈویژن'] || "Kotadu").trim();
        const district = String(row['District'] || row['ضلع'] || "Muzaffargarh").trim();
        const tehsil = String(row['Tehsil'] || row['تحصیل'] || "Kot Adu").trim();
        const wasilBaki = String(row['WasilBaki'] || row['Wasil Baqi'] || row['واصل باقی'] || "wbnkotaddu").trim();
        const circle = String(row['RevenueCircle Name'] || row['RevenueCircle'] || row['ریونیو سرکل'] || row['قانونگوئی'] || "Gujrat").trim();
        const village = String(row['Village'] || row['Mouza'] || row['موضع'] || row['گاؤں'] || "").trim();

        if (!village || !circle) return;

        const rawDemand = parseFloat(String(row['Total Abiana'] || row['TotalAbiana'] || row['Demand'] || row['کل ابیانہ'] || "0").replace(/,/g, '')) || 0;
        const status = String(row['Status'] || row['اسٹیٹس'] || "UNPAID").toUpperCase().trim();
        const year = String(row['Year'] || row['سال'] || "2025").trim();
        const season = String(row['Season'] || row['Crop Season'] || row['فصل'] || "Kharif").trim();

        const key = `${circle}___${village}___${year}___${season}`.toLowerCase();
        if (!mouzaMap.has(key)) {
            mouzaMap.set(key, {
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
        }

        const m = mouzaMap.get(key);
        m.totalDemand += rawDemand;
        if (status.includes("PAID") && !status.includes("UNPAID")) {
            m.paidAmount += rawDemand;
        } else {
            m.unpaidAmount += rawDemand;
        }
    });

    const parsed = Array.from(mouzaMap.values());
    if (parsed.length === 0) {
        if (progressDiv) progressDiv.classList.add('d-none');
        return alert("فائلوں میں کالمز (Division, District, Tehsil, RevenueCircle Name, Village, Total Abiana) درست نہیں ہیں۔");
    }

    masterMouzas = parsed;
    localStorage.setItem('abiana_master_mouzas', JSON.stringify(masterMouzas));

    if (progressBar) progressBar.style.width = '85%';

    // Sync to Firestore
    if (currentUser) {
        try {
            const chunkSize = 350;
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
    alert(`✅ ${files.length} ایکسل فائلیں کلاؤڈ پر کامیابی سے امپورٹ ہو گئیں!\nکل موضع جات: ${masterMouzas.length}\nکل ریونیو سرکلز: ${getUniqueCircles().length}`);
}

function handleClearMasterData() {
    if (!confirm("کیا آپ واقعی تمام ماسٹر ڈیٹا صاف کرنا چاہتے ہیں؟")) return;
    masterMouzas = [];
    localStorage.removeItem('abiana_master_mouzas');
    refreshAllUI();
    alert("ماسٹر ڈیٹا صاف کر دیا گیا۔");
}

// ==========================================================================
// 2. CASCADING HIERARCHY FILTERING (District -> Tehsil -> Kanongoi Circle)
// ==========================================================================
function getUniqueDistricts() {
    return Array.from(new Set(masterMouzas.map(m => m.district || "Muzaffargarh"))).sort();
}

function getTehsilsForDistrict(dist) {
    const filtered = (dist === "all") ? masterMouzas : masterMouzas.filter(m => (m.district || "Muzaffargarh") === dist);
    return Array.from(new Set(filtered.map(m => m.tehsil || "Kot Adu"))).sort();
}

function getCirclesForTehsil(dist, teh) {
    let filtered = masterMouzas;
    if (dist !== "all") filtered = filtered.filter(m => (m.district || "Muzaffargarh") === dist);
    if (teh !== "all") filtered = filtered.filter(m => (m.tehsil || "Kot Adu") === teh);
    return Array.from(new Set(filtered.map(m => m.revenueCircle || "Gujrat"))).sort();
}

function populateHierarchyFilters() {
    const distSelect = document.getElementById('filterDistrict');
    const tehSelect = document.getElementById('filterTehsil');
    const circSelect = document.getElementById('filterRevenueCircle');
    if (!distSelect || !tehSelect || !circSelect) return;

    const districts = getUniqueDistricts();
    distSelect.innerHTML = '<option value="all">تمام اضلاع (All Districts)</option>' +
        districts.map(d => `<option value="${d}">${d}</option>`).join('');

    onFilterDistrictChange();
}

function onFilterDistrictChange() {
    const dist = document.getElementById('filterDistrict')?.value || "all";
    const tehSelect = document.getElementById('filterTehsil');
    if (!tehSelect) return;

    const tehsils = getTehsilsForDistrict(dist);
    tehSelect.innerHTML = '<option value="all">تمام تحصیلیں (All Tehsils)</option>' +
        tehsils.map(t => `<option value="${t}">${t}</option>`).join('');

    onFilterTehsilChange();
}

function onFilterTehsilChange() {
    const dist = document.getElementById('filterDistrict')?.value || "all";
    const teh = document.getElementById('filterTehsil')?.value || "all";
    const circSelect = document.getElementById('filterRevenueCircle');
    if (!circSelect) return;

    const circles = getCirclesForTehsil(dist, teh);
    circSelect.innerHTML = '<option value="all">تمام ریونیو سرکلز (All Circles)</option>' +
        circles.map(c => `<option value="${c}">${c}</option>`).join('');

    renderMasterMouzasTable();
}

function onFilterCircleChange() {
    renderMasterMouzasTable();
}

function renderMasterMouzasTable() {
    const tbody = document.getElementById('masterMouzasTableBody');
    const countBadge = document.getElementById('filteredMouzasCount');
    if (!tbody) return;

    const dist = document.getElementById('filterDistrict')?.value || "all";
    const teh = document.getElementById('filterTehsil')?.value || "all";
    const circle = document.getElementById('filterRevenueCircle')?.value || "all";

    let list = masterMouzas;
    if (dist !== "all") list = list.filter(m => (m.district || "Muzaffargarh") === dist);
    if (teh !== "all") list = list.filter(m => (m.tehsil || "Kot Adu") === teh);
    if (circle !== "all") list = list.filter(m => m.revenueCircle === circle);

    if (countBadge) countBadge.innerText = `${list.length} موضع جات`;

    if (list.length === 0) {
        tbody.innerHTML = `<tr><td colspan="10" class="text-center py-4 text-muted">کوئی ریکارڈ نہیں ملا۔</td></tr>`;
        return;
    }

    tbody.innerHTML = list.map((m, idx) => {
        const assignedMap = patwarMappings.find(map => map.revenueCircle === m.revenueCircle && map.mouzas.includes(m.village));
        const assignedCircle = patwarCircles.find(c => c.revenueCircle === m.revenueCircle && c.mouzas.includes(m.village));

        let statusBadge = `<span class="badge bg-secondary-subtle text-secondary border">غیر تفویض شدہ (Unassigned)</span>`;
        if (assignedMap) {
            statusBadge = `<span class="badge bg-success-subtle text-success border border-success">✓ ${assignedMap.patwariName} (${assignedMap.patwarCircle})</span>`;
        } else if (assignedCircle) {
            statusBadge = `<span class="badge bg-info-subtle text-info border border-info">${assignedCircle.circleName} (پٹواری باقی ہے)</span>`;
        }

        return `
            <tr>
                <td>${idx + 1}</td>
                <td>${m.district || 'Muzaffargarh'}</td>
                <td>${m.tehsil || 'Kot Adu'}</td>
                <td class="fw-bold">${m.revenueCircle}</td>
                <td class="fw-bold text-primary">${m.village}</td>
                <td class="fw-bold">PKR ${(m.totalDemand || 0).toLocaleString()}</td>
                <td class="text-success fw-bold">PKR ${(m.paidAmount || 0).toLocaleString()}</td>
                <td class="text-danger fw-bold">PKR ${(m.unpaidAmount || 0).toLocaleString()}</td>
                <td><span class="badge bg-light text-dark">${m.year || '2025'} (${m.season || 'Kharif'})</span></td>
                <td>${statusBadge}</td>
            </tr>
        `;
    }).join('');
}

// ==========================================================================
// 3. PATWAR CIRCLE CREATION MODULE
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

function onCircleRevenueCircleChange() {
    const circle = document.getElementById('circleRevenueCircle')?.value;
    const container = document.getElementById('circleMouzasChips');
    const quickMain = document.getElementById('quickMainMouzaSelect');
    if (!circle || !container) return;

    const villagesInCircle = masterMouzas.filter(m => m.revenueCircle === circle);

    if (quickMain) {
        quickMain.innerHTML = '<option value="">یا مرکزی موضع چنیں</option>' +
            villagesInCircle.map(v => `<option value="${v.village}">${v.village}</option>`).join('');
    }

    if (villagesInCircle.length === 0) {
        container.innerHTML = `<div class="p-3 text-center text-muted">اس سرکل میں کوئی موضع موجود نہیں ہے</div>`;
        return;
    }

    container.innerHTML = villagesInCircle.map(m => {
        const alreadyInCircle = patwarCircles.find(c => c.revenueCircle === circle && c.mouzas.includes(m.village));

        return `
            <div class="mouza-chip-item mb-2">
                <label class="card p-2 border shadow-sm cursor-pointer d-flex flex-row align-items-center gap-2 hover-bg-light ${alreadyInCircle ? 'border-warning bg-warning-subtle' : ''}">
                    <input type="checkbox" class="form-check-input circle-mouza-checkbox" value="${m.village}" data-demand="${m.totalDemand || 0}">
                    <div class="flex-grow-1">
                        <div class="fw-bold text-dark">${m.village}</div>
                        <small class="text-primary fw-semibold">طلب: PKR ${(m.totalDemand || 0).toLocaleString()}</small>
                        ${alreadyInCircle ? `<small class="badge bg-warning text-dark ms-2">شامل برائے: ${alreadyInCircle.circleName}</small>` : ''}
                    </div>
                </label>
            </div>
        `;
    }).join('');

    updateCircleSelectionSummary();

    container.querySelectorAll('.circle-mouza-checkbox').forEach(chk => {
        chk.onchange = updateCircleSelectionSummary;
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
        chk.checked = select;
    });
    updateCircleSelectionSummary();
}

function handleSavePatwarCircle(e) {
    e.preventDefault();
    const revCircle = (document.getElementById('circleRevenueCircle')?.value || '').trim();
    const circleName = (document.getElementById('circleNameInput')?.value || '').trim();

    if (!revCircle || !circleName) {
        return alert("ریونیو سرکل اور پٹوار سرکل کا نام درج کریں!");
    }

    const checkedBoxes = document.querySelectorAll('#circleMouzasChips .circle-mouza-checkbox:checked');
    const selectedMouzas = Array.from(checkedBoxes).map(c => c.value);

    if (selectedMouzas.length === 0) {
        return alert("براہ کرم پٹوار سرکل کے لیے کم از کم ایک موضع منتخب کریں!");
    }

    // Check if circle with same name exists in this revCircle
    const existingIdx = patwarCircles.findIndex(c => c.revenueCircle === revCircle && c.circleName.toLowerCase() === circleName.toLowerCase());
    const newCircleObj = {
        id: existingIdx >= 0 ? patwarCircles[existingIdx].id : `pcircle_${Date.now()}`,
        revenueCircle: revCircle,
        circleName: circleName,
        mouzas: selectedMouzas,
        createdAt: new Date().toISOString()
    };

    if (existingIdx >= 0) {
        patwarCircles[existingIdx] = newCircleObj;
    } else {
        patwarCircles.push(newCircleObj);
    }

    localStorage.setItem('abiana_patwar_circles', JSON.stringify(patwarCircles));

    // Reset inputs
    document.getElementById('circleNameInput').value = '';
    toggleAllCircleMouzas(false);

    onAssignRevenueCircleChange();
    renderAssignmentsTable();
    renderMasterMouzasTable();

    alert(`✅ پٹوار سرکل "${circleName}" (${selectedMouzas.length} موضع جات) کامیابی سے تشکیل پا گیا!`);
}

// ==========================================================================
// 4. PATWARI ASSIGNMENT MODULE (No Duplicates & Instant Search)
// ==========================================================================
function onAssignRevenueCircleChange() {
    const revCircle = document.getElementById('assignRevenueCircle')?.value;
    const patwarSelect = document.getElementById('assignPatwarCircle');
    const detailsDiv = document.getElementById('assignCircleDetails');
    if (!patwarSelect) return;

    if (!revCircle) {
        patwarSelect.innerHTML = '<option value="">-- پٹوار سرکل منتخب کریں --</option>';
        if (detailsDiv) detailsDiv.classList.add('d-none');
        return;
    }

    // Get created patwar circles under this revenue circle
    const allCirclesInRev = patwarCircles.filter(c => c.revenueCircle === revCircle);

    // Filter out circles that are ALREADY assigned to any Patwari!
    // "jo patwar circle add ho jay wo phr dobara show na ho"
    const assignedCircleNames = new Set(patwarMappings.map(m => m.patwarCircle));
    const availableCircles = allCirclesInRev.filter(c => !assignedCircleNames.has(c.circleName));

    if (availableCircles.length === 0) {
        patwarSelect.innerHTML = '<option value="">-- تمام پٹوار سرکلز تفویض ہو چکے ہیں --</option>';
        if (detailsDiv) detailsDiv.classList.add('d-none');
        return;
    }

    patwarSelect.innerHTML = '<option value="">-- پٹوار سرکل منتخب کریں --</option>' +
        availableCircles.map(c => `<option value="${c.circleName}">${c.circleName} (${c.mouzas.length} موضع جات)</option>`).join('');

    if (detailsDiv) detailsDiv.classList.add('d-none');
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

        if (listSpan) listSpan.innerText = circleObj.mouzas.join('، ');
        if (demandSpan) demandSpan.innerText = "PKR " + demand.toLocaleString();
        detailsDiv.classList.remove('d-none');
    } else {
        detailsDiv.classList.add('d-none');
    }
}

function handleSavePatwariAssignment(e) {
    e.preventDefault();
    const patwariName = (document.getElementById('patwariNameInput')?.value || '').trim();
    const patwariPhone = (document.getElementById('patwariPhoneInput')?.value || '').trim();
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
        patwariPhone,
        revenueCircle: revCircle,
        patwarCircle,
        mouzas: circleObj.mouzas,
        createdAt: new Date().toISOString()
    };

    patwarMappings.push(newMapping);
    localStorage.setItem('abiana_patwar_mappings', JSON.stringify(patwarMappings));

    // Reset inputs
    document.getElementById('patwariNameInput').value = '';
    document.getElementById('patwariPhoneInput').value = '';
    onAssignRevenueCircleChange();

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
            m.revenueCircle.toLowerCase().includes(term) ||
            m.mouzas.some(v => v.toLowerCase().includes(term))
        );
    }

    if (list.length === 0) {
        tbody.innerHTML = `<tr><td colspan="10" class="text-center py-4 text-muted">کوئی ریکارڈ نہیں ملا۔</td></tr>`;
        return;
    }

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

        return `
            <tr>
                <td>${idx + 1}</td>
                <td class="fw-bold text-dark">${m.patwariName}</td>
                <td>${m.patwariPhone || '-'}</td>
                <td class="fw-bold text-primary">${m.revenueCircle}</td>
                <td class="fw-bold">${m.patwarCircle}</td>
                <td class="text-start">${m.mouzas.join('، ')}</td>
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
    document.getElementById('editPatwariPhone').value = map.patwariPhone || '';
    document.getElementById('editRevenueCircle').value = map.revenueCircle;
    document.getElementById('editPatwarCircle').value = map.patwarCircle;

    const container = document.getElementById('editMouzaChipsContainer');
    const villages = masterMouzas.filter(m => m.revenueCircle === map.revenueCircle);

    container.innerHTML = villages.map(v => {
        const isChecked = map.mouzas.includes(v.village);
        return `
            <div class="form-check form-check-inline small mb-1">
                <input class="form-check-input edit-mouza-chk" type="checkbox" value="${v.village}" id="chk_edit_${v.village}" ${isChecked ? 'checked' : ''}>
                <label class="form-check-label" for="chk_edit_${v.village}">${v.village}</label>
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
    const pPhone = document.getElementById('editPatwariPhone')?.value.trim();
    const pCircle = document.getElementById('editPatwarCircle')?.value.trim();

    const checked = Array.from(document.querySelectorAll('#editMouzaChipsContainer .edit-mouza-chk:checked')).map(c => c.value);
    if (!pName || !pCircle || checked.length === 0) {
        return alert("نام، پٹوار سرکل اور کم از کم ایک موضع لازمی ہے!");
    }

    map.patwariName = pName;
    map.patwariPhone = pPhone;
    map.patwarCircle = pCircle;
    map.mouzas = checked;

    // Also update in patwarCircles
    const cObj = patwarCircles.find(c => c.revenueCircle === map.revenueCircle && c.circleName === map.patwarCircle);
    if (cObj) {
        cObj.mouzas = checked;
        localStorage.setItem('abiana_patwar_circles', JSON.stringify(patwarCircles));
    }

    localStorage.setItem('abiana_patwar_mappings', JSON.stringify(patwarMappings));

    const modalEl = document.getElementById('editMappingModal');
    const modal = bootstrap.Modal.getInstance(modalEl);
    if (modal) modal.hide();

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

function handleGenerateReport() {
    const circle = document.getElementById('reportCircleSelect')?.value;
    const year = document.getElementById('reportYearSelect')?.value || "2025";
    const season = document.getElementById('reportSeasonSelect')?.value || "Kharif";
    const showRemission = document.getElementById('reportRemissionToggle')?.checked || false;

    if (!circle) {
        return alert("براہ کرم قانونگوئی / ریونیو سرکل منتخب کریں!");
    }

    const seasonUrdu = (season === 'Kharif') ? 'خریف' : 'ربیع';

    // Header info
    document.getElementById('repHeadingTitle').innerText = `آبیانہ وصولی و بقایا جات رپورٹ برائے سال ${year} فصل ${seasonUrdu}`;
    document.getElementById('repCircleName').innerText = circle;
    document.getElementById('repGeneratedDate').innerText = new Date().toLocaleDateString('ur-PK');

    const sampleMouza = masterMouzas.find(m => m.revenueCircle === circle) || masterMouzas[0] || {};
    document.getElementById('repTehsilName').innerText = sampleMouza.tehsil || "Kot Adu";
    document.getElementById('repDistrictName').innerText = sampleMouza.district || "Muzaffargarh";
    document.getElementById('repWasilBakiName').innerText = sampleMouza.wasilBaki || "wbnkotaddu";

    // Toggle Remission Column
    const thRemission = document.getElementById('thRemissionCol');
    const remBox = document.getElementById('repRemissionBox');
    if (thRemission) thRemission.classList.toggle('d-none', !showRemission);
    if (remBox) remBox.classList.toggle('d-none', !showRemission);

    // Get mappings for this circle
    const circleMappings = patwarMappings.filter(m => m.revenueCircle === circle);

    const tbody = document.getElementById('reportTableBody');
    const tfoot = document.getElementById('reportTableFoot');
    if (!tbody || !tfoot) return;

    if (circleMappings.length === 0) {
        tbody.innerHTML = `<tr><td colspan="8" class="text-center py-4 text-muted">اس ریونیو سرکل کے لیے کوئی پٹوار سرکل یا پٹواری تعینات نہیں ہے۔</td></tr>`;
        tfoot.innerHTML = '';
        return;
    }

    let grandDemand = 0, grandPaid = 0, grandUnpaid = 0, grandRemission = 0;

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

        // Remission is optional (0 by default unless specified)
        const remission = 0;
        const netUnpaid = Math.max(0, mDemand - mPaid - remission);
        const recoveryPct = mDemand > 0 ? Math.round((mPaid / mDemand) * 100) : 0;

        grandDemand += mDemand;
        grandPaid += mPaid;
        grandUnpaid += netUnpaid;
        grandRemission += remission;

        return `
            <tr>
                <td class="fw-bold">${idx + 1}</td>
                <td class="fw-bold text-dark">${map.patwariName}</td>
                <td class="text-start">
                    <span class="fw-bold text-primary">${map.patwarCircle}:</span> 
                    <span class="text-muted">${map.mouzas.join('، ')}</span>
                </td>
                <td class="fw-bold">PKR ${mDemand.toLocaleString()}</td>
                <td class="text-success fw-bold">PKR ${mPaid.toLocaleString()}</td>
                ${showRemission ? `<td class="text-warning fw-bold">PKR ${remission.toLocaleString()}</td>` : ''}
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

    // Summary Card updates
    document.getElementById('repGrandDemand').innerText = "PKR " + grandDemand.toLocaleString();
    document.getElementById('repGrandPaid').innerText = "PKR " + grandPaid.toLocaleString();
    if (document.getElementById('repGrandRemission')) document.getElementById('repGrandRemission').innerText = "PKR " + grandRemission.toLocaleString();
    document.getElementById('repGrandUnpaid').innerText = "PKR " + grandUnpaid.toLocaleString();
    document.getElementById('repGrandPct').innerText = `${overallPct}%`;
}

function handleExportReportExcel() {
    const table = document.getElementById('reportMainTable');
    if (!table) return;

    const circle = document.getElementById('reportCircleSelect')?.value || "Gujrat";
    const year = document.getElementById('reportYearSelect')?.value || "2025";
    const season = document.getElementById('reportSeasonSelect')?.value || "Kharif";

    const wb = XLSX.utils.table_to_book(table, { sheet: "RecoveryReport" });
    XLSX.writeFile(wb, `Abiana_Recovery_Report_${circle}_${year}_${season}.xlsx`);
}

// ==========================================================================
// REFRESH & SYNC
// ==========================================================================
function getUniqueCircles() {
    return Array.from(new Set(masterMouzas.map(m => m.revenueCircle || "Gujrat"))).sort();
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
}

async function syncFromFirestore() {
    if (!db) return;
    try {
        const snap = await getDocs(collection(db, "master_mouzas"));
        if (!snap.empty) {
            const list = [];
            snap.forEach(d => list.push(d.data()));
            masterMouzas = list;
            localStorage.setItem('abiana_master_mouzas', JSON.stringify(masterMouzas));
            refreshAllUI();
        }
    } catch(e) {
        console.warn("Firestore sync warning:", e);
    }
}

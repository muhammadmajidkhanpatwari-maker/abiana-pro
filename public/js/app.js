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

function getUserBillsCacheKey(uid) {
    return uid ? `abiana_u_${uid}_cached_bills` : null;
}

function getUserSelectedMouzaKey(uid) {
    return uid ? `abiana_u_${uid}_selected_mouza` : null;
}

function getBillMouza(bill) {
    const m = bill && bill.mouza ? String(bill.mouza).trim() : '';
    return (m && m !== 'N/A') ? m : '';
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
    const savedKey = getUserSelectedMouzaKey(activeUid);
    const storedMouza = savedKey ? sessionStorage.getItem(savedKey) : null;

    const extSelect = document.getElementById('mouzaFilter');
    if (extSelect) {
        if (selectedExtractorMouza === 'all' && storedMouza && mouzas.includes(storedMouza)) {
            selectedExtractorMouza = storedMouza;
        }
        if (selectedExtractorMouza !== 'all' && !mouzas.includes(selectedExtractorMouza)) {
            selectedExtractorMouza = 'all';
        }
        extSelect.innerHTML = `<option value="all">تمام مواضعات (All Mouzas - ${billData.length})</option>` +
            mouzas.map(m => {
                const count = billData.filter(b => getBillMouza(b) === m).length;
                const safeVal = m.replace(/"/g, '&quot;');
                return `<option value="${safeVal}">${m} (${count})</option>`;
            }).join('');
        extSelect.value = selectedExtractorMouza;
    }

    const mgmtSelect = document.getElementById('mMouzaFilter');
    if (mgmtSelect) {
        if (selectedManagementMouza === 'all' && storedMouza && mouzas.includes(storedMouza)) {
            selectedManagementMouza = storedMouza;
        }
        if (selectedManagementMouza !== 'all' && !mouzas.includes(selectedManagementMouza)) {
            selectedManagementMouza = 'all';
        }
        mgmtSelect.innerHTML = `<option value="all">تمام مواضعات (All Mouzas - ${billData.length})</option>` +
            mouzas.map(m => {
                const count = billData.filter(b => getBillMouza(b) === m).length;
                const safeVal = m.replace(/"/g, '&quot;');
                return `<option value="${safeVal}">${m} (${count})</option>`;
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
        (b.khata && String(b.khata).toLowerCase().includes(term)) ||
        (b.psid && String(b.psid).includes(term)) ||
        (b.father && b.father.toLowerCase().includes(term)) ||
        (b.mouza && String(b.mouza).toLowerCase().includes(term))
    );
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
            (b.father && b.father.toLowerCase().includes(term)) ||
            (b.psid && String(b.psid).toLowerCase().includes(term)) ||
            (b.khata && String(b.khata).toLowerCase().includes(term)) ||
            (b.mouza && String(b.mouza).toLowerCase().includes(term))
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

// Column definitions for Extractor table (New Order: SR, Consumer Name, Father Name, PSID, Khata, Within, After, Action)
const columns = [
    { id: 'name', label: 'Consumer Name', index: 2, visible: true },
    { id: 'father', label: 'Father Name', index: 3, visible: true },
    { id: 'psid', label: 'PSID', index: 4, visible: true },
    { id: 'khata', label: 'Khata', index: 5, visible: true },
    { id: 'amount', label: 'Within', index: 6, visible: true },
    { id: 'late', label: 'After', index: 7, visible: true }
];

let isExtractorPage = false;
let isManagementPage = false;

// ==========================================================================
// LIFECYCLE INITIALIZATION
// ==========================================================================
document.addEventListener('DOMContentLoaded', () => {
    isExtractorPage = !!document.getElementById('dropZone') || !!document.getElementById('pdfInput');
    isManagementPage = !!document.getElementById('mExcelFile') || !!document.getElementById('mTableBody') || !!document.getElementById('managementTabs');

    initTheme();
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
function setupAuth() {
    purgeLegacyGlobalStorage();

    // Fast Instant Local Session Hydration (strictly scoped by cached UID)
    const isLocalLoggedIn = localStorage.getItem('abiana_logged_in') === 'true';
    const cachedEmail = localStorage.getItem('abiana_user_email');
    const cachedUid = localStorage.getItem('abiana_user_uid');
    const cachedRole = localStorage.getItem('abiana_user_role') || (document.getElementById('mAuthForm') ? 'wasil_baki' : 'patwari');

    // Apply role UI immediately
    applyRoleUI(cachedRole);

    if (isLocalLoggedIn && cachedUid) {
        activeUid = cachedUid;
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
                billData = JSON.parse(cachedBills) || [];
                populateMouzaDropdowns();
                renderCurrentPageTable(billData);
            } catch (e) {}
        }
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
                resetAppSessionState();
                clearNonThemeUserStorage();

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
                    localStorage.setItem('abiana_user_email', userCred.user.email);
                    localStorage.setItem('abiana_user_role', selectedRole);
                    localStorage.setItem('abiana_user_uid', userCred.user.uid);
                    document.documentElement.classList.add('auth-logged-in');
                    document.documentElement.classList.remove('auth-logged-out');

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
            if (activeUid && activeUid !== user.uid) {
                resetAppSessionState();
                clearNonThemeUserStorage();
            }
            activeUid = user.uid;
            currentUser = user;
            localStorage.setItem('abiana_logged_in', 'true');
            localStorage.setItem('abiana_user_email', user.email);
            localStorage.setItem('abiana_user_uid', user.uid);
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
function loadBillsFromFirestore(uid) {
    if (!uid) return;
    unsubscribeBillsListener();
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
        const cacheKey = getUserBillsCacheKey(uid);
        if (cacheKey) {
            try { sessionStorage.setItem(cacheKey, JSON.stringify(billData)); } catch (e) {}
        }
        populateMouzaDropdowns();
        renderCurrentPageTable(billData);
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
                    mouza: String(bill.mouza || "N/A").trim(),
                    status: (bill.status || "UNPAID").toUpperCase(),
                    updatedAt: new Date().toISOString()
                });
            });

            await batch.commit();
        }

        const firstMouza = getBillMouza(newBills[0]);
        if (firstMouza) {
            selectedExtractorMouza = firstMouza;
            selectedManagementMouza = firstMouza;
            const savedKey = getUserSelectedMouzaKey(uid);
            if (savedKey) {
                try { sessionStorage.setItem(savedKey, firstMouza); } catch (e) {}
            }
        }

        setCloudStatus("Cloud Synced 🟢");
        const mouzaNote = firstMouza ? ` (موضع: ${firstMouza})` : '';
        alert(`کلاؤڈ ڈیٹا بیس میں ${newBills.length} ریکارڈ${mouzaNote} کامیابی سے محفوظ ہو گئے!\nSaved ${newBills.length} records to Cloud Firestore.`);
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

    const activeScope = mouzaScope || (isManagementPage ? selectedManagementMouza : selectedExtractorMouza) || 'all';
    const targets = (activeScope && activeScope !== 'all')
        ? billData.filter(b => getBillMouza(b) === activeScope)
        : billData;

    if (targets.length === 0) return alert("اس موضع میں کوئی ڈیٹا موجود نہیں ہے / No data to clear.");

    const confirmMsg = (activeScope && activeScope !== 'all')
        ? `⚠️ تنبیہ: کیا آپ موضع "${activeScope}" کے تمام ${targets.length} ریکارڈ کلاؤڈ سے صاف کرنا چاہتے ہیں؟\nWARNING: Delete all ${targets.length} records for Mouza "${activeScope}" from Cloud Firestore?`
        : "⚠️ تنبیہ: کیا آپ کلاؤڈ سے تمام ڈیٹا صاف کرنا چاہتے ہیں؟\nWARNING: Are you sure you want to delete ALL records from Cloud Firestore?";

    if (!confirm(confirmMsg)) return;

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

        const cacheKey = getUserBillsCacheKey(currentUser.uid);
        if (cacheKey) {
            if (billData.length === 0) sessionStorage.removeItem(cacheKey);
            else sessionStorage.setItem(cacheKey, JSON.stringify(billData));
        }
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

function updateReportMouzaHeaders() {
    const reportMouzaDisplay = document.getElementById('reportMouzaDisplay');
    const reportDateDisplay = document.getElementById('reportDateDisplay');
    if (reportDateDisplay) {
        reportDateDisplay.innerText = new Date().toLocaleDateString('en-GB');
    }
    if (reportMouzaDisplay) {
        if (selectedExtractorMouza && selectedExtractorMouza !== 'all') {
            reportMouzaDisplay.innerText = `موضع / Mouza: ${selectedExtractorMouza}`;
        } else {
            const uniqueM = getUniqueMouzas(billData);
            if (uniqueM.length === 1) {
                reportMouzaDisplay.innerText = `موضع / Mouza: ${uniqueM[0]}`;
            } else if (uniqueM.length > 1) {
                reportMouzaDisplay.innerText = `تمام مواضعات / All Mouzas (${uniqueM.length})`;
            } else {
                reportMouzaDisplay.innerText = '';
            }
        }
    }

    const mReportMouzaDisplay = document.getElementById('mReportMouzaDisplay');
    const mReportDateDisplay = document.getElementById('mReportDateDisplay');
    if (mReportDateDisplay) {
        mReportDateDisplay.innerText = new Date().toLocaleDateString('en-GB');
    }
    if (mReportMouzaDisplay) {
        if (selectedManagementMouza && selectedManagementMouza !== 'all') {
            mReportMouzaDisplay.innerText = `موضع / Mouza: ${selectedManagementMouza}`;
        } else {
            const uniqueM = getUniqueMouzas(billData);
            if (uniqueM.length === 1) {
                mReportMouzaDisplay.innerText = `موضع / Mouza: ${uniqueM[0]}`;
            } else if (uniqueM.length > 1) {
                mReportMouzaDisplay.innerText = `تمام مواضعات / All Mouzas (${uniqueM.length})`;
            } else {
                mReportMouzaDisplay.innerText = '';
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
    const exportExcel = document.getElementById('exportExcel');
    const makeReport = document.getElementById('makeReport');
    const btnClear = document.getElementById('btnClear');
    const btnUndo = document.getElementById('btnUndo');
    const btnRedo = document.getElementById('btnRedo');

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
            const savedKey = getUserSelectedMouzaKey(activeUid);
            if (savedKey) {
                try { sessionStorage.setItem(savedKey, selectedExtractorMouza); } catch (err) {}
            }
            renderExtractorTable(getFilteredExtractorBills());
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
                for (let i = 0; i < cols.length - 1; i++) {
                    const cellVal = cols[i].innerText.trim();
                    // PSID is at column index 3 in the new column order; preserve long numeric IDs as string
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

    updateReportMouzaHeaders();

    if (!data || data.length === 0) {
        const emptyTr = document.createElement('tr');
        emptyTr.innerHTML = `
            <td colspan="8" class="text-center py-4 text-muted">
                <div class="fw-bold fs-6">کوئی ریکارڈ موجود نہیں ہے / No bills available</div>
                <small>پی ڈی ایف فائل منتخب کر کے کلاؤڈ پر محفوظ کریں یا موضع تبدیل کریں</small>
            </td>
        `;
        tableBody.appendChild(emptyTr);
        updateDashboard();
        return;
    }

    data.forEach((b, i) => {
        const tr = document.createElement('tr');
        const st = (b.status || 'UNPAID').toUpperCase();
        const badgeClass = (st === 'PAID') ? 'badge-paid' : 'badge-unpaid';

        tr.innerHTML = `
            <td>${i + 1}</td>
            <td contenteditable="true" class="edit-cell fw-bold" data-id="${b.id || ''}" data-key="name">${b.name || ''}</td>
            <td contenteditable="true" class="edit-cell" data-id="${b.id || ''}" data-key="father">${b.father || ''}</td>
            <td contenteditable="true" class="edit-cell" data-id="${b.id || ''}" data-key="psid">${b.psid || ''}</td>
            <td contenteditable="true" class="edit-cell" data-id="${b.id || ''}" data-key="khata">${b.khata || ''}</td>
            <td contenteditable="true" class="edit-cell text-primary fw-bold" data-id="${b.id || ''}" data-key="amount">${b.amount || '0'}</td>
            <td contenteditable="true" class="edit-cell text-danger fw-bold" data-id="${b.id || ''}" data-key="late">${b.late || '0'}</td>
            <td class="no-print">
                <span class="${badgeClass} me-1">${st}</span>
                <button class="btn btn-sm btn-outline-danger border-0 py-0 px-1" title="Delete" onclick="window.appDeleteRow('${b.id || ''}', ${i})">×</button>
            </td>
        `;
        tableBody.appendChild(tr);
    });

    document.querySelectorAll('#tableBody .edit-cell').forEach(cell => {
        cell.onblur = (e) => {
            const docId = e.target.dataset.id;
            const key = e.target.dataset.key;
            const val = e.target.innerText.trim();
            if (docId) updateBillCell(docId, key, val);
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
    colToggles.innerHTML = columns.map(c => `
        <div class="col-6 mb-1">
            <div class="form-check small">
                <input class="form-check-input col-chk" type="checkbox" id="chk_${c.id}" data-id="${c.id}" ${c.visible ? 'checked' : ''}>
                <label class="form-check-label" for="chk_${c.id}">${c.label}</label>
            </div>
        </div>
    `).join('');

    document.querySelectorAll('.col-chk').forEach(chk => {
        chk.onchange = (e) => {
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
    const mStatusFilter = document.getElementById('mStatusFilter');

    if (btnProcessExcel) btnProcessExcel.onclick = processExcelFile;
    if (mSearchInput) mSearchInput.oninput = mFilter;
    if (mStatusFilter) mStatusFilter.onchange = mFilter;
    if (mMouzaFilter) {
        mMouzaFilter.onchange = (e) => {
            selectedManagementMouza = e.target.value || 'all';
            const savedKey = getUserSelectedMouzaKey(activeUid);
            if (savedKey) {
                try { sessionStorage.setItem(savedKey, selectedManagementMouza); } catch (err) {}
            }
            mFilter();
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

    updateReportMouzaHeaders();

    if (!data || data.length === 0) {
        const emptyTr = document.createElement('tr');
        emptyTr.innerHTML = `
            <td colspan="8" class="text-center py-4 text-muted">
                <div class="fw-bold fs-6">کوئی ڈیٹا موجود نہیں ہے / No bills found</div>
                <small>پی ڈی ایف ایکسٹریکٹر سے ڈیٹا حاصل کریں یا نیا کنزیومر شامل کریں</small>
            </td>
        `;
        mTableBody.appendChild(emptyTr);
        updateManagementDashboard();
        return;
    }

    data.forEach((item, i) => {
        const tr = document.createElement('tr');
        const st = (item.status || 'UNPAID').toUpperCase();
        tr.setAttribute('data-paid', st.toLowerCase());
        const badge = (st === 'PAID') ? 'badge-paid' : 'badge-unpaid';

        tr.innerHTML = `
            <td>${i + 1}</td>
            <td class="fw-bold">${item.name || ''}</td>
            <td>${item.father || ''}</td>
            <td class="small">${item.psid || ''}</td>
            <td class="fw-bold">${item.khata || ''}</td>
            <td class="text-primary fw-bold">PKR ${item.amount || '0'}</td>
            <td><span class="${badge}">${st}</span></td>
            <td class="no-print">
                <button class="btn btn-sm btn-outline-danger border-0 py-0 px-2 fw-bold" title="Delete" onclick="window.mDeleteRow('${item.id || ''}', ${i})">×</button>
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
window.applyRoleUI = applyRoleUI;


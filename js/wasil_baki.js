/**
 * ABIANA PRO - Wasil Baki Nawees & Master Hierarchy Module
 * 
 * Features:
 * 1. Multi-Excel Master Hierarchy Upload (Division, District, Tehsil, WasilBaki, RevenueCircle, Village, Demand, Status, Year, Season)
 * 2. Patwar Circle & Mouza Mapping (Zero Duplicates, Reassignment & Edit)
 * 3. Automated 1-Page Official Recovery Report Generation with Remission Toggle
 * 4. Firestore Cloud Sync + Fast Local Storage Caching
 */

import { 
    collection, 
    doc, 
    setDoc, 
    getDocs, 
    deleteDoc, 
    writeBatch 
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";

// Module State
let firestoreDb = null;
let currentUserId = null;
let masterMouzas = [];
let patwarMappings = [];
let editingMappingId = null;
let remissionMap = {};

// Initial sample data matching user's official Excel sheet (Muzaffargarh / Kot Adu / Gujrat circle)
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

export async function initWasilBakiModule(db, uid) {
    firestoreDb = db;
    currentUserId = uid;

    // Load from local cache for instant 0ms render
    const cachedMouzas = localStorage.getItem('abiana_master_mouzas');
    if (cachedMouzas) {
        try { masterMouzas = JSON.parse(cachedMouzas); } catch(e){}
    }
    if (!masterMouzas || masterMouzas.length === 0) {
        masterMouzas = DEFAULT_SAMPLE_MOUZAS;
        localStorage.setItem('abiana_master_mouzas', JSON.stringify(masterMouzas));
    }

    const cachedMappings = localStorage.getItem('abiana_patwar_mappings');
    if (cachedMappings) {
        try { patwarMappings = JSON.parse(cachedMappings); } catch(e){}
    }

    const cachedRemissions = localStorage.getItem('abiana_remissions');
    if (cachedRemissions) {
        try { remissionMap = JSON.parse(cachedRemissions); } catch(e){}
    }
    if (!remissionMap || typeof remissionMap !== 'object') remissionMap = {};

    setupEventListeners();
    updateMasterDashboardUI();
    populateRevenueCirclesDropdowns();
    renderMasterMouzasTable();
    renderPatwarMappingsTable();

    // Sync from Firestore in background
    if (firestoreDb && currentUserId) {
        syncFromFirestore();
    }
}

function setupEventListeners() {
    // 1. Master Excel Upload
    const btnImportMaster = document.getElementById('btnImportMaster');
    if (btnImportMaster) {
        btnImportMaster.onclick = handleMasterExcelUpload;
    }

    // 2. Clear Master Data
    const btnClearMasterData = document.getElementById('btnClearMasterData');
    if (btnClearMasterData) {
        btnClearMasterData.onclick = clearMasterData;
    }

    // 3. Circle selection in Mapping form
    const mapRevenueCircle = document.getElementById('mapRevenueCircle');
    if (mapRevenueCircle) {
        mapRevenueCircle.onchange = renderMouzaSelectionChips;
    }

    // 4. Mouza search filter
    const mouzaSearchInput = document.getElementById('mouzaSearchInput');
    if (mouzaSearchInput) {
        mouzaSearchInput.oninput = filterMouzaChips;
    }

    // 5. Select All / Deselect All Mouzas
    const btnSelectAllMouzas = document.getElementById('btnSelectAllMouzas');
    if (btnSelectAllMouzas) {
        btnSelectAllMouzas.onclick = () => toggleSelectAllMouzas(true);
    }
    const btnDeselectAllMouzas = document.getElementById('btnDeselectAllMouzas');
    if (btnDeselectAllMouzas) {
        btnDeselectAllMouzas.onclick = () => toggleSelectAllMouzas(false);
    }

    // 6. Save Mapping form
    const mappingForm = document.getElementById('patwarMappingForm');
    if (mappingForm) {
        mappingForm.onsubmit = handleSavePatwarMapping;
    }

    const btnResetMappingForm = document.getElementById('btnResetMappingForm');
    if (btnResetMappingForm) {
        btnResetMappingForm.onclick = resetMappingForm;
    }

    // 7. Search in Mappings Directory
    const searchMappingsInput = document.getElementById('searchMappingsInput');
    if (searchMappingsInput) {
        searchMappingsInput.oninput = (e) => {
            const term = e.target.value.toLowerCase().trim();
            renderPatwarMappingsTable(term);
        };
    }

    // 8. Recovery Report Generator
    const btnGenerateReport = document.getElementById('btnGenerateReport');
    if (btnGenerateReport) {
        btnGenerateReport.onclick = generateRecoveryReport;
    }

    const reportRemissionToggle = document.getElementById('reportRemissionToggle');
    if (reportRemissionToggle) {
        reportRemissionToggle.onchange = generateRecoveryReport;
    }

    const btnPrintReport = document.getElementById('btnPrintReport');
    if (btnPrintReport) {
        btnPrintReport.onclick = () => window.print();
    }

    const btnExportReportExcel = document.getElementById('btnExportReportExcel');
    if (btnExportReportExcel) {
        btnExportReportExcel.onclick = exportReportToExcel;
    }
}

// ==========================================================================
// 1. MASTER EXCEL UPLOAD MODULE
// ==========================================================================
async function handleMasterExcelUpload() {
    const fileInput = document.getElementById('masterExcelFiles');
    const files = fileInput ? fileInput.files : null;
    if (!files || files.length === 0) {
        return alert("براہ کرم ایک یا زائد ایکسل فائلیں منتخب کریں!\nPlease select one or more master Excel files.");
    }

    const progressDiv = document.getElementById('masterImportProgress');
    const progressBar = progressDiv ? progressDiv.querySelector('.progress-bar') : null;
    if (progressDiv) progressDiv.classList.remove('d-none');
    if (progressBar) progressBar.style.width = '20%';

    let aggregatedRows = [];

    for (let f = 0; f < files.length; f++) {
        const file = files[f];
        try {
            const buffer = await file.arrayBuffer();
            const workbook = XLSX.read(new Uint8Array(buffer), { type: 'array' });
            const sheet = workbook.Sheets[workbook.SheetNames[0]];
            const jsonRows = XLSX.utils.sheet_to_json(sheet, { defval: "" });

            if (jsonRows && jsonRows.length > 0) {
                aggregatedRows = aggregatedRows.concat(jsonRows);
            }
        } catch (err) {
            console.error(`Error reading ${file.name}:`, err);
        }
    }

    if (progressBar) progressBar.style.width = '60%';

    if (aggregatedRows.length === 0) {
        if (progressDiv) progressDiv.classList.add('d-none');
        return alert("منتخب کردہ فائلوں سے ڈیٹا نہیں مل سکا!\nNo valid rows found in Excel files.");
    }

    // Process & Aggregate unique villages under each Revenue Circle
    // Handles various column headers: RevenueCircle Name / RevenueCircle, Village / Mouza, Total Abiana / Demand, Status, Year, Season
    const mouzaMap = new Map();

    aggregatedRows.forEach(row => {
        const division = String(row['Division'] || row['ڈویژن'] || "Kotadu").trim();
        const district = String(row['District'] || row['ضلع'] || "Muzaffargarh").trim();
        const tehsil = String(row['Tehsil'] || row['تحصیل'] || "Kot Adu").trim();
        const wasilBaki = String(row['WasilBaki'] || row['Wasil Baqi'] || row['واصل باقی'] || "wbnkotaddu").trim();
        
        const circle = String(row['RevenueCircle Name'] || row['RevenueCircle'] || row['Revenue Circle'] || row['ریونیو سرکل'] || row['قانونگوئی'] || "Gujrat").trim();
        const village = String(row['Village'] || row['Village Name'] || row['Mouza'] || row['موضع'] || row['گاؤں'] || "").trim();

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

    const parsedMouzas = Array.from(mouzaMap.values());
    if (parsedMouzas.length === 0) {
        if (progressDiv) progressDiv.classList.add('d-none');
        return alert("درست کالمز نہیں ملے۔ براہ کرم تصویر کے مطابق کالمز (Division, RevenueCircle Name, Village, Total Abiana) چیک کریں۔");
    }

    masterMouzas = parsedMouzas;
    localStorage.setItem('abiana_master_mouzas', JSON.stringify(masterMouzas));

    if (progressBar) progressBar.style.width = '85%';

    // Sync to Firestore
    if (firestoreDb && currentUserId) {
        try {
            const chunkSize = 350;
            for (let i = 0; i < masterMouzas.length; i += chunkSize) {
                const chunk = masterMouzas.slice(i, i + chunkSize);
                const batch = writeBatch(firestoreDb);
                chunk.forEach(m => {
                    const docId = `${m.revenueCircle}_${m.village}_${m.year}_${m.season}`.replace(/[\/\s]/g, '_');
                    const ref = doc(firestoreDb, "master_mouzas", docId);
                    batch.set(ref, {
                        ...m,
                        uploadedBy: currentUserId,
                        updatedAt: new Date().toISOString()
                    });
                });
                await batch.commit();
            }
        } catch (err) {
            console.warn("Firestore master sync warning:", err);
        }
    }

    if (progressBar) progressBar.style.width = '100%';
    setTimeout(() => {
        if (progressDiv) progressDiv.classList.add('d-none');
    }, 400);

    updateMasterDashboardUI();
    populateRevenueCirclesDropdowns();
    renderMasterMouzasTable();
    renderMouzaSelectionChips();

    alert(`✅ ماسٹر ایکسل کامیابی سے امپورٹ ہو گیا!\nکل موضع جات: ${masterMouzas.length}\nکل ریونیو سرکلز: ${getUniqueCircles().length}`);
}

function clearMasterData() {
    if (!confirm("کیا آپ واقعی تمام ماسٹر ڈیٹا صاف کرنا چاہتے ہیں؟\nAre you sure you want to clear master hierarchy data?")) return;
    masterMouzas = [];
    localStorage.removeItem('abiana_master_mouzas');
    updateMasterDashboardUI();
    populateRevenueCirclesDropdowns();
    renderMasterMouzasTable();
    renderMouzaSelectionChips();
    alert("ماسٹر ڈیٹا صاف کر دیا گیا۔");
}

function getUniqueCircles() {
    const set = new Set();
    masterMouzas.forEach(m => {
        if (m.revenueCircle) set.add(m.revenueCircle);
    });
    return Array.from(set).sort();
}

function populateRevenueCirclesDropdowns() {
    const circles = getUniqueCircles();
    
    // Mapping circle select
    const mapSelect = document.getElementById('mapRevenueCircle');
    if (mapSelect) {
        const curVal = mapSelect.value;
        mapSelect.innerHTML = '<option value="">-- ریونیو سرکل / قانونگوئی منتخب کریں --</option>' +
            circles.map(c => `<option value="${c}">${c}</option>`).join('');
        if (curVal && circles.includes(curVal)) mapSelect.value = curVal;
        else if (circles.length > 0) mapSelect.value = circles[0];
    }

    // Reports circle select
    const reportSelect = document.getElementById('reportRevenueCircle');
    if (reportSelect) {
        const curVal = reportSelect.value;
        reportSelect.innerHTML = '<option value="">-- ریونیو سرکل منتخب کریں --</option>' +
            circles.map(c => `<option value="${c}">${c}</option>`).join('');
        if (curVal && circles.includes(curVal)) reportSelect.value = curVal;
        else if (circles.length > 0) reportSelect.value = circles[0];
    }

    // Master filter circle select
    const filterSelect = document.getElementById('masterCircleFilter');
    if (filterSelect) {
        filterSelect.innerHTML = '<option value="all">تمام ریونیو سرکلز (All Circles)</option>' +
            circles.map(c => `<option value="${c}">${c}</option>`).join('');
    }
}

function updateMasterDashboardUI() {
    const totalCirclesEl = document.getElementById('mTotalCircles');
    const totalMouzasEl = document.getElementById('mTotalMouzas');
    const totalMasterDemandEl = document.getElementById('mTotalMasterDemand');
    const totalMasterPaidEl = document.getElementById('mTotalMasterPaid');

    const circles = getUniqueCircles();
    let totalDemand = 0;
    let totalPaid = 0;

    masterMouzas.forEach(m => {
        totalDemand += (m.totalDemand || 0);
        totalPaid += (m.paidAmount || 0);
    });

    if (totalCirclesEl) totalCirclesEl.innerText = circles.length;
    if (totalMouzasEl) totalMouzasEl.innerText = masterMouzas.length;
    if (totalMasterDemandEl) totalMasterDemandEl.innerText = "PKR " + totalDemand.toLocaleString();
    if (totalMasterPaidEl) totalMasterPaidEl.innerText = "PKR " + totalPaid.toLocaleString();
}

function renderMasterMouzasTable(filterCircle = "all") {
    const tbody = document.getElementById('masterMouzasTableBody');
    if (!tbody) return;
    tbody.innerHTML = '';

    const list = filterCircle === "all" ? masterMouzas : masterMouzas.filter(m => m.revenueCircle === filterCircle);

    if (list.length === 0) {
        tbody.innerHTML = `<tr><td colspan="9" class="text-center py-4 text-muted">کوئی ریکارڈ موجود نہیں ہے۔ ایکسل فائل امپورٹ کریں۔</td></tr>`;
        return;
    }

    list.forEach((m, idx) => {
        const assigned = patwarMappings.find(map => map.revenueCircle === m.revenueCircle && map.mouzas.includes(m.village));
        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td>${idx + 1}</td>
            <td class="fw-bold">${m.revenueCircle}</td>
            <td class="fw-bold text-primary">${m.village}</td>
            <td>${m.tehsil || '-'}</td>
            <td>${m.district || '-'}</td>
            <td class="fw-bold">PKR ${(m.totalDemand || 0).toLocaleString()}</td>
            <td class="text-success fw-bold">PKR ${(m.paidAmount || 0).toLocaleString()}</td>
            <td><span class="badge bg-light text-dark">${m.year || '2025'} (${m.season || 'Kharif'})</span></td>
            <td>
                ${assigned ? 
                    `<span class="badge bg-success-subtle text-success border border-success">✓ ${assigned.patwariName} (${assigned.patwarCircle})</span>` : 
                    `<span class="badge bg-secondary-subtle text-secondary border">غیر تفویض شدہ (Unassigned)</span>`
                }
            </td>
        `;
        tbody.appendChild(tr);
    });
}

// ==========================================================================
// 2. PATWAR CIRCLE & MOUZA MAPPING MODULE (Zero Duplicates & Reassignment)
// ==========================================================================
function renderMouzaSelectionChips() {
    const circleSelect = document.getElementById('mapRevenueCircle');
    const container = document.getElementById('mouzaChipsContainer');
    if (!circleSelect || !container) return;

    const selectedCircle = circleSelect.value;
    if (!selectedCircle) {
        container.innerHTML = `<div class="p-3 text-center text-muted">پہلے اوپر سے ریونیو سرکل منتخب کریں</div>`;
        return;
    }

    // Get all villages under this circle
    const villagesInCircle = masterMouzas.filter(m => m.revenueCircle === selectedCircle);

    if (villagesInCircle.length === 0) {
        container.innerHTML = `<div class="p-3 text-center text-muted">اس ریونیو سرکل کے تحت کوئی موضع موجود نہیں ہے</div>`;
        return;
    }

    // Get currently edited mapping's mouzas if in edit mode
    const currentEditingMapping = editingMappingId ? patwarMappings.find(p => p.id === editingMappingId) : null;
    const currentEditingMouzas = currentEditingMapping ? (currentEditingMapping.mouzas || []) : [];

    container.innerHTML = villagesInCircle.map(m => {
        // Check if assigned to another patwar circle
        const assignedToOther = patwarMappings.find(map => 
            map.revenueCircle === selectedCircle && 
            map.id !== editingMappingId && 
            map.mouzas.includes(m.village)
        );

        const isChecked = currentEditingMouzas.includes(m.village);

        if (assignedToOther) {
            return `
                <div class="mouza-chip-wrapper col-md-4 col-sm-6 mb-2">
                    <div class="card p-2 border-warning bg-warning-subtle d-flex flex-row justify-content-between align-items-center">
                        <div>
                            <span class="fw-bold">${m.village}</span>
                            <div class="small text-muted">طلب: PKR ${(m.totalDemand || 0).toLocaleString()}</div>
                            <small class="badge bg-warning text-dark">تفویض شدہ: ${assignedToOther.patwariName} (${assignedToOther.patwarCircle})</small>
                        </div>
                        <button type="button" class="btn btn-outline-dark btn-sm py-0 px-2 fw-bold" onclick="window.reassignMouzaToCurrent('${m.village}')" title="Reassign to this circle">
                            تبدیل ✏️
                        </button>
                    </div>
                </div>
            `;
        }

        return `
            <div class="mouza-chip-wrapper col-md-4 col-sm-6 mb-2">
                <label class="card p-2 border shadow-sm cursor-pointer d-flex flex-row align-items-center gap-2 hover-bg-light">
                    <input type="checkbox" class="form-check-input mouza-checkbox" value="${m.village}" data-demand="${m.totalDemand || 0}" ${isChecked ? 'checked' : ''}>
                    <div class="flex-grow-1">
                        <div class="fw-bold text-dark">${m.village}</div>
                        <small class="text-primary fw-semibold">PKR ${(m.totalDemand || 0).toLocaleString()}</small>
                    </div>
                </label>
            </div>
        `;
    }).join('');

    updateSelectedMouzasSummary();

    // Attach change listener to checkboxes
    container.querySelectorAll('.mouza-checkbox').forEach(chk => {
        chk.onchange = updateSelectedMouzasSummary;
    });
}

function updateSelectedMouzasSummary() {
    const checked = document.querySelectorAll('#mouzaChipsContainer .mouza-checkbox:checked');
    const summaryCount = document.getElementById('selectedMouzasCount');
    const summaryDemand = document.getElementById('selectedMouzasDemand');

    let sum = 0;
    checked.forEach(chk => {
        sum += parseFloat(chk.dataset.demand || '0') || 0;
    });

    if (summaryCount) summaryCount.innerText = checked.length;
    if (summaryDemand) summaryDemand.innerText = "PKR " + sum.toLocaleString();
}

function toggleSelectAllMouzas(select) {
    const checkboxes = document.querySelectorAll('#mouzaChipsContainer .mouza-checkbox');
    checkboxes.forEach(chk => chk.checked = select);
    updateSelectedMouzasSummary();
}

function filterMouzaChips() {
    const term = (document.getElementById('mouzaSearchInput')?.value || '').toLowerCase().trim();
    document.querySelectorAll('#mouzaChipsContainer .mouza-chip-wrapper').forEach(wrapper => {
        const text = wrapper.innerText.toLowerCase();
        wrapper.style.display = (!term || text.includes(term)) ? '' : 'none';
    });
}

window.reassignMouzaToCurrent = (villageName) => {
    // Remove village from other mapping
    const circle = document.getElementById('mapRevenueCircle')?.value;
    const other = patwarMappings.find(map => map.revenueCircle === circle && map.mouzas.includes(villageName));
    if (other) {
        if (confirm(`کیا آپ موضع "${villageName}" کو پٹواری "${other.patwariName}" سے ہٹا کر اس حلقے میں شامل کرنا چاہتے ہیں؟`)) {
            other.mouzas = other.mouzas.filter(v => v !== villageName);
            saveMappingsToStorage();
            renderMouzaSelectionChips();
            // Automatically select it
            setTimeout(() => {
                const targetChk = document.querySelector(`#mouzaChipsContainer input[value="${villageName}"]`);
                if (targetChk) {
                    targetChk.checked = true;
                    updateSelectedMouzasSummary();
                }
            }, 100);
        }
    }
};

async function handleSavePatwarMapping(e) {
    e.preventDefault();
    const circle = (document.getElementById('mapRevenueCircle')?.value || '').trim();
    const patwarCircle = (document.getElementById('mapPatwarCircleName')?.value || '').trim();
    const patwariName = (document.getElementById('mapPatwariName')?.value || '').trim();

    if (!circle) return alert("براہ کرم ریونیو سرکل منتخب کریں!");
    if (!patwarCircle) return alert("براہ کرم پٹوار سرکل کا نام درج کریں!");
    if (!patwariName) return alert("براہ کرم پٹواری کا نام درج کریں!");

    const selectedCheckboxes = document.querySelectorAll('#mouzaChipsContainer .mouza-checkbox:checked');
    const selectedMouzas = Array.from(selectedCheckboxes).map(c => c.value);

    if (selectedMouzas.length === 0) {
        return alert("براہ کرم کم از کم ایک موضع منتخب کریں!");
    }

    // Calculate total demand & collections for these mouzas
    let demand = 0, paid = 0, unpaid = 0;
    selectedMouzas.forEach(v => {
        const item = masterMouzas.find(m => m.revenueCircle === circle && m.village === v);
        if (item) {
            demand += (item.totalDemand || 0);
            paid += (item.paidAmount || 0);
            unpaid += (item.unpaidAmount || 0);
        }
    });

    const mappingId = editingMappingId || `mapping_${Date.now()}`;
    const newMapping = {
        id: mappingId,
        revenueCircle: circle,
        patwarCircle,
        patwariName,
        mouzas: selectedMouzas,
        totalDemand: demand,
        totalPaid: paid,
        totalUnpaid: unpaid,
        updatedAt: new Date().toISOString()
    };

    if (editingMappingId) {
        const idx = patwarMappings.findIndex(p => p.id === editingMappingId);
        if (idx !== -1) patwarMappings[idx] = newMapping;
        else patwarMappings.push(newMapping);
    } else {
        patwarMappings.push(newMapping);
    }

    saveMappingsToStorage();

    // Firestore Sync
    if (firestoreDb && currentUserId) {
        try {
            await setDoc(doc(firestoreDb, "patwar_mappings", mappingId), {
                ...newMapping,
                userId: currentUserId
            });
        } catch (err) {
            console.warn("Firestore mapping save warning:", err);
        }
    }

    alert(`✅ پٹوار سرکل "${patwarCircle}" کی میپنگ محفوظ ہو گئی!`);
    resetMappingForm();
    renderPatwarMappingsTable();
    renderMasterMouzasTable();
}

function resetMappingForm() {
    editingMappingId = null;
    const form = document.getElementById('patwarMappingForm');
    if (form) form.reset();
    const btnSubmit = document.getElementById('btnSubmitMapping');
    if (btnSubmit) btnSubmit.innerText = "💾 Save Patwar Circle Mapping";
    renderMouzaSelectionChips();
}

function saveMappingsToStorage() {
    localStorage.setItem('abiana_patwar_mappings', JSON.stringify(patwarMappings));
}

function renderPatwarMappingsTable(searchTerm = "") {
    const tbody = document.getElementById('patwarMappingsTableBody');
    if (!tbody) return;
    tbody.innerHTML = '';

    const filtered = patwarMappings.filter(m => {
        if (!searchTerm) return true;
        const text = `${m.revenueCircle} ${m.patwarCircle} ${m.patwariName} ${m.mouzas.join(' ')}`.toLowerCase();
        return text.includes(searchTerm);
    });

    if (filtered.length === 0) {
        tbody.innerHTML = `<tr><td colspan="7" class="text-center py-4 text-muted">کوئی پٹوار سرکل میپنگ موجود نہیں ہے۔ نیا سرکل شامل کریں۔</td></tr>`;
        return;
    }

    filtered.forEach((map, idx) => {
        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td>${idx + 1}</td>
            <td class="fw-bold">${map.revenueCircle}</td>
            <td class="fw-bold text-primary">${map.patwarCircle}</td>
            <td>
                <div class="fw-bold text-dark">👤 ${map.patwariName}</div>
            </td>
            <td>
                <div class="d-flex flex-wrap gap-1">
                    ${map.mouzas.map(v => `<span class="badge bg-primary-subtle text-primary border">${v}</span>`).join('')}
                </div>
                <small class="text-muted mt-1 d-block">${map.mouzas.length} موضع جات</small>
            </td>
            <td class="fw-bold text-dark">PKR ${(map.totalDemand || 0).toLocaleString()}</td>
            <td class="no-print">
                <button class="btn btn-sm btn-outline-primary py-0 px-2 me-1" onclick="window.editPatwarMapping('${map.id}')">✏️ Edit</button>
                <button class="btn btn-sm btn-outline-danger py-0 px-2" onclick="window.deletePatwarMapping('${map.id}')">🗑️ Delete</button>
            </td>
        `;
        tbody.appendChild(tr);
    });
}

window.editPatwarMapping = (id) => {
    const item = patwarMappings.find(p => p.id === id);
    if (!item) return;

    editingMappingId = id;
    const circleSelect = document.getElementById('mapRevenueCircle');
    const circleName = document.getElementById('mapPatwarCircleName');
    const patwariName = document.getElementById('mapPatwariName');
    const btnSubmit = document.getElementById('btnSubmitMapping');

    if (circleSelect) circleSelect.value = item.revenueCircle;
    if (circleName) circleName.value = item.patwarCircle;
    if (patwariName) patwariName.value = item.patwariName;
    if (btnSubmit) btnSubmit.innerText = "✏️ Update Patwar Circle Mapping";

    renderMouzaSelectionChips();
    // Scroll to form
    document.getElementById('patwarMappingForm')?.scrollIntoView({ behavior: 'smooth' });
};

window.deletePatwarMapping = async (id) => {
    const item = patwarMappings.find(p => p.id === id);
    if (!item) return;

    if (!confirm(`کیا آپ واقعی پٹوار سرکل "${item.patwarCircle}" کی میپنگ حذف کرنا چاہتے ہیں؟`)) return;

    patwarMappings = patwarMappings.filter(p => p.id !== id);
    saveMappingsToStorage();

    if (firestoreDb && currentUserId) {
        try {
            await deleteDoc(doc(firestoreDb, "patwar_mappings", id));
        } catch(e){}
    }

    renderPatwarMappingsTable();
    renderMasterMouzasTable();
    renderMouzaSelectionChips();
    alert("میپنگ کامیابی سے حذف کر دی گئی۔");
};

// ==========================================================================
// 3. AUTOMATED RECOVERY REPORT GENERATOR MODULE (1-Page Printable)
// ==========================================================================
let currentGeneratedReportData = null;

function generateRecoveryReport() {
    const circleSelect = document.getElementById('reportRevenueCircle');
    const yearSelect = document.getElementById('reportYear');
    const seasonSelect = document.getElementById('reportSeason');
    const remissionToggle = document.getElementById('reportRemissionToggle');

    const selectedCircle = (circleSelect?.value || '').trim();
    const selectedYear = (yearSelect?.value || '2025').trim();
    const selectedSeason = (seasonSelect?.value || 'Kharif').trim();
    const showRemission = remissionToggle ? remissionToggle.checked : false;

    if (!selectedCircle) {
        return alert("براہ کرم رپورٹ جنریٹ کرنے کے لیے ریونیو سرکل منتخب کریں!");
    }

    // Filter mappings in this revenue circle
    const circleMappings = patwarMappings.filter(m => m.revenueCircle === selectedCircle);

    // Calculate aggregated stats per patwari circle
    const reportRows = [];
    let grandDemand = 0;
    let grandPaid = 0;
    let grandUnpaid = 0;
    let grandRemission = 0;

    circleMappings.forEach((map, idx) => {
        let pDemand = 0;
        let pPaid = 0;
        let pUnpaid = 0;

        map.mouzas.forEach(villageName => {
            const m = masterMouzas.find(item => item.revenueCircle === selectedCircle && item.village === villageName);
            if (m) {
                pDemand += (m.totalDemand || 0);
                pPaid += (m.paidAmount || 0);
                pUnpaid += (m.unpaidAmount || 0);
            }
        });

        const remKey = `${selectedCircle}___${selectedYear}___${selectedSeason}___${map.id}`;
        const pRemission = showRemission ? (parseFloat(remissionMap[remKey]) || 0) : 0;
        const netUnpaid = Math.max(0, pDemand - pPaid - pRemission);
        const recoveryPct = pDemand > 0 ? ((pPaid / pDemand) * 100).toFixed(1) : "0.0";

        grandDemand += pDemand;
        grandPaid += pPaid;
        grandUnpaid += netUnpaid;
        grandRemission += pRemission;

        reportRows.push({
            sr: idx + 1,
            remKey,
            patwariName: map.patwariName,
            patwarCircle: map.patwarCircle,
            mouzasList: map.mouzas.join(', '),
            mouzaCount: map.mouzas.length,
            demand: pDemand,
            paid: pPaid,
            unpaid: netUnpaid,
            remission: pRemission,
            recoveryPct: `${recoveryPct}%`
        });
    });

    // Check for any unmapped mouzas in this circle
    const mappedMouzasSet = new Set();
    circleMappings.forEach(m => m.mouzas.forEach(v => mappedMouzasSet.add(v)));
    const unmappedMouzas = masterMouzas.filter(m => m.revenueCircle === selectedCircle && !mappedMouzasSet.has(m.village));

    if (unmappedMouzas.length > 0) {
        let uDemand = 0, uPaid = 0, uUnpaid = 0;
        unmappedMouzas.forEach(m => {
            uDemand += (m.totalDemand || 0);
            uPaid += (m.paidAmount || 0);
            uUnpaid += (m.unpaidAmount || 0);
        });
        const uPct = uDemand > 0 ? ((uPaid / uDemand) * 100).toFixed(1) : "0.0";
        grandDemand += uDemand;
        grandPaid += uPaid;
        grandUnpaid += uUnpaid;

        reportRows.push({
            sr: reportRows.length + 1,
            patwariName: "غیر تفویض شدہ (Unassigned)",
            patwarCircle: "دیگر موضع جات",
            mouzasList: unmappedMouzas.map(m => m.village).join('، '),
            mouzaCount: unmappedMouzas.length,
            demand: uDemand,
            paid: uPaid,
            unpaid: uUnpaid,
            remission: 0,
            recoveryPct: `${uPct}%`
        });
    }

    const overallPct = grandDemand > 0 ? ((grandPaid / grandDemand) * 100).toFixed(1) : "0.0";

    currentGeneratedReportData = {
        circle: selectedCircle,
        year: selectedYear,
        season: selectedSeason,
        showRemission,
        rows: reportRows,
        grandDemand,
        grandPaid,
        grandUnpaid,
        grandRemission,
        overallPct
    };

    renderReportView(currentGeneratedReportData);
}

function renderReportView(data) {
    const reportCard = document.getElementById('reportOutputCard');
    const reportTable = document.getElementById('printableReportTable');
    if (!reportCard || !reportTable) return;

    reportCard.classList.remove('d-none');

    // Header info
    document.getElementById('repHeaderCircle').innerText = data.circle;
    document.getElementById('repHeaderYear').innerText = data.year;
    document.getElementById('repHeaderSeason').innerText = data.season;
    document.getElementById('repHeaderDate').innerText = new Date().toLocaleDateString('ur-PK', { year: 'numeric', month: 'long', day: 'numeric' });

    // Table Header
    const thead = reportTable.querySelector('thead');
    thead.innerHTML = `
        <tr class="table-primary text-center align-middle">
            <th style="width: 45px;">نمبر شمار</th>
            <th style="width: 140px;">نام پٹواری</th>
            <th>پٹوار سرکل و موضع جات</th>
            <th style="width: 110px;">کل طلب (PKR)</th>
            <th style="width: 110px;">کل وصولی (PKR)</th>
            ${data.showRemission ? '<th style="width: 120px;">چھوٹ / ری مشن (PKR)</th>' : ''}
            <th style="width: 110px;">بقایا جات (PKR)</th>
            <th style="width: 85px;">شرح وصولی</th>
        </tr>
    `;

    // Table Body
    const tbody = reportTable.querySelector('tbody');
    tbody.innerHTML = '';

    data.rows.forEach((r, idx) => {
        const tr = document.createElement('tr');
        tr.className = "align-middle";
        const remKey = r.remKey || `${data.circle}___${data.year}___${data.season}___row_${idx}`;
        const remCell = data.showRemission ? `
            <td class="text-end text-warning fw-bold">
                <div class="d-flex align-items-center justify-content-end gap-1" id="wbRepRemView_${idx}">
                    <span>${r.remission.toLocaleString()}</span>
                    <button type="button" class="btn btn-sm btn-outline-primary py-0 px-2 no-print" onclick="window.editWasilRemission('${remKey}', ${idx})">✏️ Edit</button>
                </div>
                <div class="input-group input-group-sm d-none no-print" id="wbRepRemEdit_${idx}" style="min-width: 120px;">
                    <input type="number" min="0" step="1" class="form-control form-control-sm text-center fw-bold" id="wbRepRemInput_${idx}" value="${r.remission}">
                    <button type="button" class="btn btn-success btn-sm px-2 fw-bold" onclick="window.saveWasilRemission('${remKey}', ${idx})">✓</button>
                </div>
            </td>
        ` : '';
        tr.innerHTML = `
            <td class="text-center">${r.sr}</td>
            <td class="fw-bold">${r.patwariName}</td>
            <td>
                <span class="fw-bold text-primary">${r.patwarCircle}:</span>
                <span class="small text-muted">${r.mouzasList}</span>
            </td>
            <td class="text-end fw-bold">${r.demand.toLocaleString()}</td>
            <td class="text-end text-success fw-bold">${r.paid.toLocaleString()}</td>
            ${remCell}
            <td class="text-end text-danger fw-bold">${r.unpaid.toLocaleString()}</td>
            <td class="text-center fw-bold badge-cell"><span class="badge ${parseFloat(r.recoveryPct) >= 50 ? 'bg-success' : 'bg-warning text-dark'}">${r.recoveryPct}</span></td>
        `;
        tbody.appendChild(tr);
    });

    // Grand Total Row in Table Footer
    const tfoot = reportTable.querySelector('tfoot');
    tfoot.innerHTML = `
        <tr class="table-dark fw-bold text-white align-middle">
            <td colspan="3" class="text-center fs-6">مجموعی میزان (Grand Total)</td>
            <td class="text-end fs-6">PKR ${data.grandDemand.toLocaleString()}</td>
            <td class="text-end fs-6 text-success-light">PKR ${data.grandPaid.toLocaleString()}</td>
            ${data.showRemission ? `<td class="text-end">PKR ${data.grandRemission.toLocaleString()}</td>` : ''}
            <td class="text-end fs-6 text-danger-light">PKR ${data.grandUnpaid.toLocaleString()}</td>
            <td class="text-center fs-6">${data.overallPct}%</td>
        </tr>
    `;

    // Scroll smoothly to report
    reportCard.scrollIntoView({ behavior: 'smooth' });
}

window.editWasilRemission = (remKey, idx) => {
    const viewEl = document.getElementById(`wbRepRemView_${idx}`);
    const editEl = document.getElementById(`wbRepRemEdit_${idx}`);
    const inputEl = document.getElementById(`wbRepRemInput_${idx}`);
    if (viewEl) viewEl.classList.add('d-none');
    if (editEl) editEl.classList.remove('d-none');
    if (inputEl) {
        inputEl.focus();
        inputEl.select();
        inputEl.onkeydown = (e) => {
            if (e.key === 'Enter') {
                e.preventDefault();
                window.saveWasilRemission(remKey, idx);
            } else if (e.key === 'Escape') {
                if (editEl) editEl.classList.add('d-none');
                if (viewEl) viewEl.classList.remove('d-none');
            }
        };
    }
};

window.saveWasilRemission = (remKey, idx) => {
    const inputEl = document.getElementById(`wbRepRemInput_${idx}`);
    const raw = parseFloat(inputEl ? inputEl.value : '0');
    const val = isNaN(raw) || raw < 0 ? 0 : raw;
    remissionMap[remKey] = val;
    localStorage.setItem('abiana_remissions', JSON.stringify(remissionMap));
    generateRecoveryReport();
};

function exportReportToExcel() {
    if (!currentGeneratedReportData || !currentGeneratedReportData.rows) {
        return alert("پہلے رپورٹ جنریٹ کریں!");
    }

    const d = currentGeneratedReportData;
    const excelRows = [
        ["حکومت پنجاب - محکمہ انہار و آبپاشی (PUNJAB IRRIGATION DEPARTMENT)"],
        [`گوشوارہ وصولیابی ابیانہ برائے ریونیو سرکل: ${d.circle} | سال: ${d.year} | فصل: ${d.season}`],
        [""],
        [
            "نمبر شمار",
            "نام پٹواری",
            "پٹوار سرکل و موضع جات",
            "کل طلب (PKR)",
            "کل وصولی (PKR)",
            ...(d.showRemission ? ["چھوٹ / ری مشن (PKR)"] : []),
            "بقایا جات (PKR)",
            "شرح وصولی (%)"
        ]
    ];

    d.rows.forEach(r => {
        excelRows.push([
            r.sr,
            r.patwariName,
            `${r.patwarCircle}: ${r.mouzasList}`,
            r.demand,
            r.paid,
            ...(d.showRemission ? [r.remission] : []),
            r.unpaid,
            r.recoveryPct
        ]);
    });

    excelRows.push([
        "میزان",
        "-",
        "-",
        d.grandDemand,
        d.grandPaid,
        ...(d.showRemission ? [d.grandRemission] : []),
        d.grandUnpaid,
        `${d.overallPct}%`
    ]);

    const ws = XLSX.utils.aoa_to_sheet(excelRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "RecoveryReport");
    XLSX.writeFile(wb, `Recovery_Report_${d.circle}_${d.year}_${d.season}.xlsx`);
}

async function syncFromFirestore() {
    try {
        // Load master mouzas
        const mouzasSnap = await getDocs(collection(firestoreDb, "master_mouzas"));
        if (!mouzasSnap.empty) {
            const loaded = [];
            mouzasSnap.forEach(d => loaded.push(d.data()));
            masterMouzas = loaded;
            localStorage.setItem('abiana_master_mouzas', JSON.stringify(masterMouzas));
            updateMasterDashboardUI();
            populateRevenueCirclesDropdowns();
            renderMasterMouzasTable();
        }

        // Load mappings
        const mappingsSnap = await getDocs(collection(firestoreDb, "patwar_mappings"));
        if (!mappingsSnap.empty) {
            const loadedMaps = [];
            mappingsSnap.forEach(d => loadedMaps.push({ id: d.id, ...d.data() }));
            patwarMappings = loadedMaps;
            localStorage.setItem('abiana_patwar_mappings', JSON.stringify(patwarMappings));
            renderPatwarMappingsTable();
            renderMasterMouzasTable();
        }
    } catch(e) {
        console.warn("Firestore sync warning:", e);
    }
}

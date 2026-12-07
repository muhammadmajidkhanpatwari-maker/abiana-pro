/**
 * ABIANA PRO v3.8 - Extractor Controller
 */
document.addEventListener('DOMContentLoaded', () => {
    // PDF.js worker setup
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

    let billData = [];
    let history = [];
    let currentSort = { col: '', dir: 'asc' };

    const columns = [
        { id: 'psid', label: 'PSID', index: 2, visible: true },
        { id: 'khata', label: 'Khata', index: 3, visible: true },
        { id: 'name', label: 'Name', index: 4, visible: true },
        { id: 'father', label: 'Father', index: 5, visible: true },
        { id: 'amount', label: 'Within', index: 6, visible: true },
        { id: 'late', label: 'After', index: 7, visible: true }
    ];

    const elements = {
        pdfInput: document.getElementById('pdfInput'),
        btnProcess: document.getElementById('btnProcess'),
        tableBody: document.getElementById('tableBody'),
        tableSearch: document.getElementById('tableSearch'),
        colToggles: document.getElementById('columnToggles'),
        statTotal: document.getElementById('statTotal'),
        statTotalAmount: document.getElementById('statTotalAmount'),
        statDupes: document.getElementById('statDupes'),
        btnManage: document.getElementById('btnManageStatus'),
        progressBar: document.querySelector('#mainProgress .progress-bar')
    };

    // --- 1. DATA PERSISTENCE & LINKING ---
    function saveState() {
        // یہ ڈیٹا براؤزر کی میموری میں محفوظ ہو رہا ہے تاکہ مینجمنٹ پیج اسے پڑھ سکے
        localStorage.setItem('abiana_master_data', JSON.stringify(billData));
        
        // انڈو ہسٹری
        history.push(JSON.stringify(billData));
        if (history.length > 30) history.shift();
    }

    // مینجمنٹ پیج کھولنے کا بٹن
    if (elements.btnManage) {
        elements.btnManage.onclick = () => {
            if (billData.length > 0) {
                saveState();
                window.open('management.html', '_blank');
            } else {
                alert("پہلے پی ڈی ایف سے ڈیٹا نکالیں!");
            }
        };
    }

    // --- 2. EXTRACTION LOGIC ---
    elements.btnProcess.onclick = async () => {
        document.getElementById('mainProgress').classList.remove('d-none');
        try {
            const res = await ExtractionService.processPDF(elements.pdfInput.files[0]);
            billData = [...billData, ...res];
            renderTable(billData);
            updateDashboard();
            saveState();
        } catch (e) {
            alert("Error: " + e.message);
        } finally {
            document.getElementById('mainProgress').classList.add('d-none');
        }
    };

    // --- 3. UI RENDERING ---
    function renderTable(data) {
        elements.tableBody.innerHTML = '';
        data.forEach((b, i) => {
            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td>${i + 1}</td>
                <td contenteditable="true" class="edit-cell" data-idx="${i}" data-key="psid">${b.psid}</td>
                <td contenteditable="true" class="edit-cell" data-idx="${i}" data-key="khata">${b.khata}</td>
                <td contenteditable="true" class="edit-cell fw-bold" data-idx="${i}" data-key="name">${b.name}</td>
                <td contenteditable="true" class="edit-cell" data-idx="${i}" data-key="father">${b.father}</td>
                <td contenteditable="true" class="edit-cell text-primary fw-bold" data-idx="${i}" data-key="amount">${b.amount}</td>
                <td contenteditable="true" class="edit-cell text-danger fw-bold" data-idx="${i}" data-key="late">${b.late}</td>
                <td><button class="btn btn-sm btn-outline-danger" onclick="deleteRow(${i})">×</button></td>
            `;
            elements.tableBody.appendChild(tr);
        });
        applyColumnVisibility();
    }

    function updateDashboard() {
        const total = billData.length;
        let sum = 0, dupes = 0;
        const psids = new Set();
        billData.forEach(b => {
            sum += parseFloat(String(b.amount).replace(/,/g, '')) || 0;
            if (psids.has(b.psid)) dupes++; psids.add(b.psid);
        });
        if(elements.statTotal) elements.statTotal.innerText = total;
        if(elements.statTotalAmount) elements.statTotalAmount.innerText = sum.toLocaleString();
        if(elements.statDupes) elements.statDupes.innerText = dupes;
    }

    // --- 4. COLUMN & FILTER TOOLS ---
    function renderColumnToggles() {
        elements.colToggles.innerHTML = columns.map(c => `
            <div class="col-6 mb-1"><div class="form-check small">
            <input class="form-check-input col-chk" type="checkbox" data-id="${c.id}" ${c.visible?'checked':''}>
            <label class="form-check-label">${c.label}</label></div></div>
        `).join('');
        document.querySelectorAll('.col-chk').forEach(chk => {
            chk.onchange = (e) => {
                const col = columns.find(c => c.id === e.target.dataset.id);
                col.visible = e.target.checked;
                applyColumnVisibility();
            };
        });
    }

    function applyColumnVisibility() {
        columns.forEach(col => {
            const cells = document.querySelectorAll(`th[data-col="${col.id}"], td:nth-child(${col.index})`);
            cells.forEach(c => col.visible ? c.classList.remove('hidden-col') : c.classList.add('hidden-col'));
        });
    }

    // SR, PSID, Khata, Name وغیرہ پر کلک کر کے ترتیب دیں
    document.querySelectorAll('th.sortable').forEach(th => {
        th.onclick = () => {
            const col = th.dataset.col;
            currentSort.dir = (currentSort.col === col && currentSort.dir === 'asc') ? 'desc' : 'asc';
            currentSort.col = col;
            billData.sort((a, b) => {
                let vA = a[col], vB = b[col];
                if(['amount', 'late', 'khata'].includes(col)) {
                    vA = parseFloat(String(vA).replace(/,/g,'')) || 0;
                    vB = parseFloat(String(vB).replace(/,/g,'')) || 0;
                }
                return currentSort.dir === 'asc' ? (vA > vB ? 1 : -1) : (vA < vB ? 1 : -1);
            });
            renderTable(billData);
        };
    });

    // --- 5. EVENTS & UTILS ---
    window.deleteRow = (i) => {
        if(confirm("ریکارڈ ڈیلیٹ کریں؟")) {
            billData.splice(i, 1); renderTable(billData); updateDashboard(); saveState();
        }
    };

    elements.tableSearch.oninput = (e) => {
        const term = e.target.value.toLowerCase();
        const filtered = billData.filter(b => Object.values(b).some(v => String(v).toLowerCase().includes(term)));
        renderTable(filtered);
    };

    document.getElementById('btnUndo').onclick = () => {
        if (history.length > 1) {
            history.pop();
            billData = JSON.parse(history[history.length - 1]);
            renderTable(billData); updateDashboard();
        }
    };

    document.getElementById('btnClear').onclick = () => {
        if(confirm("تمام ڈیٹا صاف کریں؟")) {
            billData = []; renderTable([]); updateDashboard(); saveState();
        }
    };

    window.addEventListener('extractionProgress', (e) => elements.progressBar.style.width = e.detail + '%');
    elements.pdfInput.onchange = () => elements.btnProcess.disabled = false;

    // Load Local Memory
    const saved = localStorage.getItem('abiana_master_data');
    if (saved) { billData = JSON.parse(saved); history.push(saved); renderTable(billData); updateDashboard(); }
    renderColumnToggles();
});
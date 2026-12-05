/**
 * ABIANA PRO - Original PDF Vault (IndexedDB + High-DPI PDF.js Page Renderer)
 * Stores uploaded original Punjab Abiana PDFs per user in IndexedDB
 * and renders exact individual consumer pages for viewing & printing.
 */

const PDF_VAULT_DB_NAME = 'AbianaPdfVault';
const PDF_VAULT_DB_VERSION = 2;
const PDF_VAULT_STORE = 'pdfs';
const PENDING_UPLOAD_STORE = 'pending_uploads';

// In-memory cache of parsed PDF.js documents so repeated views are instantaneous
const loadedPdfDocs = new Map();
// In-memory cache of rendered page PNG data URLs (`${key}::p${page}`)
const renderedPageCache = new Map();

export function ensurePdfJsWorker() {
    if (typeof pdfjsLib !== 'undefined' && !pdfjsLib.GlobalWorkerOptions.workerSrc) {
        pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    }
}

export function buildPdfId(file) {
    const cleanName = String((file && file.name) || 'abiana')
        .replace(/[^a-zA-Z0-9]/g, '')
        .slice(0, 24) || 'abiana';
    const size = (file && file.size) ? file.size : 0;
    const mtime = (file && file.lastModified) ? file.lastModified : 0;
    return `pdf_${size}_${mtime}_${cleanName}`;
}

function openVaultDB() {
    return new Promise((resolve, reject) => {
        if (typeof indexedDB === 'undefined') {
            reject(new Error('IndexedDB is not supported in this browser.'));
            return;
        }
        const req = indexedDB.open(PDF_VAULT_DB_NAME, PDF_VAULT_DB_VERSION);
        req.onupgradeneeded = (e) => {
            const db = e.target.result;
            if (!db.objectStoreNames.contains(PDF_VAULT_STORE)) {
                const store = db.createObjectStore(PDF_VAULT_STORE, { keyPath: 'key' });
                store.createIndex('uid', 'uid', { unique: false });
            }
            if (!db.objectStoreNames.contains(PENDING_UPLOAD_STORE)) {
                db.createObjectStore(PENDING_UPLOAD_STORE, { keyPath: 'uid' });
            }
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error || new Error('Failed to open PDF vault.'));
    });
}

export async function saveOriginalPdfToVault(uid, pdfMeta, arrayBuffer, psidPageMap = {}) {
    if (!uid || !pdfMeta || !pdfMeta.pdfId || !arrayBuffer) return null;
    const db = await openVaultDB();
    const key = `${uid}::${pdfMeta.pdfId}`;
    // Store an independent copy so transfers never corrupt caller buffer
    const safeBytes = arrayBuffer instanceof ArrayBuffer
        ? arrayBuffer.slice(0)
        : (arrayBuffer.buffer ? arrayBuffer.buffer.slice(0) : arrayBuffer);

    const record = {
        key,
        uid,
        pdfId: pdfMeta.pdfId,
        fileName: pdfMeta.fileName || 'Abiana_Bills.pdf',
        mouza: String(pdfMeta.mouza || '').trim(),
        numPages: pdfMeta.numPages || 0,
        psidPageMap: psidPageMap || {},
        data: safeBytes,
        savedAt: new Date().toISOString()
    };

    return new Promise((resolve, reject) => {
        const tx = db.transaction(PDF_VAULT_STORE, 'readwrite');
        const store = tx.objectStore(PDF_VAULT_STORE);
        store.put(record);
        tx.oncomplete = () => {
            loadedPdfDocs.delete(key);
            // Clear cached page renders for this key
            for (const cKey of Array.from(renderedPageCache.keys())) {
                if (cKey.startsWith(key + '::')) renderedPageCache.delete(cKey);
            }
            resolve(record);
        };
        tx.onerror = () => reject(tx.error || new Error('Failed to save PDF to vault.'));
    });
}

export async function getAllUserPdfsFromVault(uid) {
    if (!uid) return [];
    const db = await openVaultDB();
    return new Promise((resolve, reject) => {
        const tx = db.transaction(PDF_VAULT_STORE, 'readonly');
        const store = tx.objectStore(PDF_VAULT_STORE);
        const idx = store.index('uid');
        const req = idx.getAll(uid);
        req.onsuccess = () => resolve(req.result || []);
        req.onerror = () => reject(req.error || new Error('Failed to read PDF vault.'));
    });
}

export async function getPdfRecordForBill(uid, bill, mouzaHint = '') {
    if (!uid) return null;
    const db = await openVaultDB();

    if (bill && bill.pdfId) {
        const exactKey = `${uid}::${bill.pdfId}`;
        const exact = await new Promise((resolve) => {
            const tx = db.transaction(PDF_VAULT_STORE, 'readonly');
            const req = tx.objectStore(PDF_VAULT_STORE).get(exactKey);
            req.onsuccess = () => resolve(req.result || null);
            req.onerror = () => resolve(null);
        });
        if (exact && exact.data) return exact;
    }

    const all = await getAllUserPdfsFromVault(uid);
    if (!all || all.length === 0) return null;

    const cleanPsid = bill && bill.psid ? String(bill.psid).trim() : '';
    if (cleanPsid && cleanPsid !== 'N/A') {
        const byPsid = all.find(r => r.psidPageMap && r.psidPageMap[cleanPsid]);
        if (byPsid) return byPsid;
    }

    const normMouza = String(mouzaHint || (bill && bill.mouza) || '').trim().toLowerCase();
    if (normMouza && normMouza !== 'n/a') {
        const byMouza = all.find(r => String(r.mouza || '').trim().toLowerCase() === normMouza);
        if (byMouza) return byMouza;
    }

    if (all.length === 1) return all[0];
    return null;
}

export async function clearUserPdfsFromVault(uid, mouzaScope = null) {
    if (!uid) return;
    const all = await getAllUserPdfsFromVault(uid);
    if (!all || all.length === 0) return;

    const normScope = (mouzaScope && mouzaScope !== 'all') ? String(mouzaScope).trim().toLowerCase() : null;
    const db = await openVaultDB();
    return new Promise((resolve) => {
        const tx = db.transaction(PDF_VAULT_STORE, 'readwrite');
        const store = tx.objectStore(PDF_VAULT_STORE);
        all.forEach(rec => {
            if (!normScope || String(rec.mouza || '').trim().toLowerCase() === normScope) {
                store.delete(rec.key);
                loadedPdfDocs.delete(rec.key);
            }
        });
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
    });
}

async function getLoadedPdfDocument(pdfRecord) {
    ensurePdfJsWorker();
    if (typeof pdfjsLib === 'undefined') {
        throw new Error('PDF.js library not loaded.');
    }
    if (loadedPdfDocs.has(pdfRecord.key)) {
        return loadedPdfDocs.get(pdfRecord.key);
    }
    const raw = pdfRecord.data;
    const bytes = raw instanceof ArrayBuffer
        ? new Uint8Array(raw.slice(0))
        : new Uint8Array(raw);
    const pdfDoc = await pdfjsLib.getDocument({ data: bytes }).promise;
    loadedPdfDocs.set(pdfRecord.key, pdfDoc);
    return pdfDoc;
}

async function resolvePageNumberForBill(pdfDoc, pdfRecord, bill) {
    const cleanPsid = bill && bill.psid ? String(bill.psid).trim() : '';
    const map = pdfRecord.psidPageMap || {};

    if (cleanPsid && map[cleanPsid] >= 1 && map[cleanPsid] <= pdfDoc.numPages) {
        return map[cleanPsid];
    }

    const explicitPage = Number(bill && bill.pageNumber);
    if (Number.isInteger(explicitPage) && explicitPage >= 1 && explicitPage <= pdfDoc.numPages) {
        return explicitPage;
    }

    // Fallback: scan PDF pages for this PSID and cache results
    if (cleanPsid && /^\d{10,}$/.test(cleanPsid)) {
        for (let p = 1; p <= pdfDoc.numPages; p++) {
            const page = await pdfDoc.getPage(p);
            const txt = await page.getTextContent();
            const joined = txt.items.map(it => it.str).join(' ');
            const match17 = joined.match(/\b\d{17}\b/);
            if (match17 && match17[0]) {
                map[match17[0]] = p;
            }
            if (joined.includes(cleanPsid)) {
                pdfRecord.psidPageMap = map;
                try {
                    const db = await openVaultDB();
                    const tx = db.transaction(PDF_VAULT_STORE, 'readwrite');
                    tx.objectStore(PDF_VAULT_STORE).put(pdfRecord);
                } catch (e) {}
                return p;
            }
        }
    }
    return null;
}

export async function renderOriginalPdfPage(pdfRecord, bill, scale = 2.2) {
    if (!pdfRecord || !pdfRecord.data) return null;
    const pdfDoc = await getLoadedPdfDocument(pdfRecord);
    const pageNumber = await resolvePageNumberForBill(pdfDoc, pdfRecord, bill);
    if (!pageNumber) return null;

    const cacheKey = `${pdfRecord.key}::p${pageNumber}::s${scale}`;
    if (renderedPageCache.has(cacheKey)) {
        return {
            dataUrl: renderedPageCache.get(cacheKey),
            pageNumber,
            numPages: pdfDoc.numPages,
            fileName: pdfRecord.fileName || 'Abiana_Bills.pdf'
        };
    }

    const page = await pdfDoc.getPage(pageNumber);
    const viewport = page.getViewport({ scale });
    const canvas = document.createElement('canvas');
    const ctx = canvas.getContext('2d');
    canvas.width = Math.floor(viewport.width);
    canvas.height = Math.floor(viewport.height);

    // Ensure crisp white paper background for viewing & printing
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    await page.render({ canvasContext: ctx, viewport }).promise;
    const dataUrl = canvas.toDataURL('image/png');

    // Keep cache bounded so memory stays light across 700+ bills
    if (renderedPageCache.size > 30) {
        const firstKey = renderedPageCache.keys().next().value;
        renderedPageCache.delete(firstKey);
    }
    renderedPageCache.set(cacheKey, dataUrl);

    return {
        dataUrl,
        pageNumber,
        numPages: pdfDoc.numPages,
        fileName: pdfRecord.fileName || 'Abiana_Bills.pdf'
    };
}

export async function indexAndSaveAttachedPdf(uid, file, mouzaHint = '', onProgress = null) {
    if (!uid || !file) throw new Error('Missing user or file');
    ensurePdfJsWorker();
    if (typeof pdfjsLib === 'undefined') {
        throw new Error('PDF.js library is still loading. Please try again.');
    }

    const arrayBuffer = await file.arrayBuffer();
    const pdfDoc = await pdfjsLib.getDocument({ data: new Uint8Array(arrayBuffer.slice(0)) }).promise;
    const pdfId = buildPdfId(file);
    const psidPageMap = {};
    const psidAreaMap = {};
    const areaRegex = /Total\s*Area\s*:?\s*(\d+(?:\.\d+)?\s*(?:Acres?|Kanals?|Marlas?|Sarsai)(?:\s*,?\s*\d+(?:\.\d+)?\s*(?:Acres?|Kanals?|Marlas?|Sarsai))*)/i;
    const fallbackAreaRegex = /(\d+(?:\.\d+)?\s*Kanals?\s*,?\s*\d+(?:\.\d+)?\s*Marlas?)/i;

    for (let i = 1; i <= pdfDoc.numPages; i++) {
        const page = await pdfDoc.getPage(i);
        const text = await page.getTextContent();
        const rawText = text.items.map(it => it.str).join(' ');
        const psidMatch = rawText.match(/\b\d{17}\b/) || rawText.match(/\d{17}/);
        if (psidMatch && psidMatch[0]) {
            const pKey = psidMatch[0];
            psidPageMap[pKey] = i;
            const aMatch = rawText.match(areaRegex) || rawText.match(fallbackAreaRegex);
            if (aMatch && aMatch[1]) {
                psidAreaMap[pKey] = aMatch[1].replace(/\s*,\s*/g, ', ').replace(/\s+/g, ' ').trim();
            }
        }
        if (typeof onProgress === 'function' && (i % 10 === 0 || i === pdfDoc.numPages)) {
            onProgress(Math.round((i / pdfDoc.numPages) * 100), i, pdfDoc.numPages);
        }
    }

    const pdfRecord = await saveOriginalPdfToVault(
        uid,
        {
            pdfId,
            fileName: file.name,
            mouza: mouzaHint,
            numPages: pdfDoc.numPages
        },
        arrayBuffer,
        psidPageMap
    );

    return { pdfId, numPages: pdfDoc.numPages, psidPageMap, psidAreaMap, pdfRecord };
}

export async function savePendingUploadToVault(uid, pendingData) {
    if (!uid || !pendingData) return null;
    const db = await openVaultDB();
    const record = {
        uid,
        fileName: pendingData.fileName || 'Abiana_Bills.pdf',
        mouza: pendingData.mouza || '',
        totalCount: Number(pendingData.totalCount) || (Array.isArray(pendingData.bills) ? pendingData.bills.length : 0),
        bills: Array.isArray(pendingData.bills) ? pendingData.bills : [],
        savedAt: pendingData.savedAt || new Date().toISOString()
    };
    return new Promise((resolve, reject) => {
        const tx = db.transaction(PENDING_UPLOAD_STORE, 'readwrite');
        tx.objectStore(PENDING_UPLOAD_STORE).put(record);
        tx.oncomplete = () => resolve(record);
        tx.onerror = () => reject(tx.error || new Error('Failed to save pending upload.'));
    });
}

export async function getPendingUploadFromVault(uid) {
    if (!uid) return null;
    try {
        const db = await openVaultDB();
        return new Promise((resolve) => {
            const tx = db.transaction(PENDING_UPLOAD_STORE, 'readonly');
            const req = tx.objectStore(PENDING_UPLOAD_STORE).get(uid);
            req.onsuccess = () => resolve(req.result || null);
            req.onerror = () => resolve(null);
        });
    } catch (e) {
        return null;
    }
}

export async function clearPendingUploadFromVault(uid) {
    if (!uid) return;
    try {
        const db = await openVaultDB();
        return new Promise((resolve) => {
            const tx = db.transaction(PENDING_UPLOAD_STORE, 'readwrite');
            tx.objectStore(PENDING_UPLOAD_STORE).delete(uid);
            tx.oncomplete = () => resolve();
            tx.onerror = () => resolve();
        });
    } catch (e) {}
}

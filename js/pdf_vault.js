/**
 * ABIANA PRO - Original PDF Vault (IndexedDB + Firestore Cloud Chunk Sync + High-DPI Renderer)
 * Stores uploaded original Punjab Abiana PDFs locally in IndexedDB AND syncs compressed chunks
 * to Firestore (users/{uid}/abiana_pdfs & users/{uid}/abiana_pdf_chunks) so PDFs never need
 * to be re-attached across sessions, browsers, or devices.
 */

const PDF_VAULT_DB_NAME = 'AbianaPdfVault';
const PDF_VAULT_DB_VERSION = 2;
const PDF_VAULT_STORE = 'pdfs';
const PENDING_UPLOAD_STORE = 'pending_uploads';

const CHUNK_RAW_BYTES = 480000; // Multiple of 3 -> 640,000 base64 ASCII chars (< 1 MiB Firestore limit)
const CLOUD_CONCURRENCY = 4;

// In-memory caches
const loadedPdfDocs = new Map();
const renderedPageCache = new Map();
const inFlightCloudUploads = new Map();
const inFlightCloudDownloads = new Map();

export function ensurePdfJsWorker() {
    if (typeof pdfjsLib !== 'undefined' && !pdfjsLib.GlobalWorkerOptions.workerSrc) {
        pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    }
}

export function normalizePsid(psid) {
    const s = String(psid == null ? '' : psid).replace(/\s+/g, '').trim();
    if (!s || s === 'N/A' || s === '—') return '';
    return s;
}

export function extractPsidFromRawText(rawText) {
    const s = String(rawText || '');
    const direct = s.match(/(?:^|\D)(\d{17})(?=\D|$)/);
    if (direct && direct[1]) return direct[1];
    const spaced = s.match(/(?:^|[^\d])((?:\d[ \t\u00A0]?){16}\d)(?=[^\d]|$)/);
    if (spaced && spaced[1]) {
        const digits = spaced[1].replace(/\D/g, '');
        if (digits.length === 17) return digits;
    }
    const fallback = s.match(/\b\d{17}\b/) || s.match(/\d{17}/);
    return fallback ? fallback[0] : '';
}

export function normalizeMouzaToken(name) {
    const s = String(name == null ? '' : name)
        .replace(/[\u200B-\u200D\uFEFF]/g, '')
        .replace(/[\s_\-.,/\\()]+/g, '')
        .trim()
        .toLowerCase();
    if (!s || s === 'na' || s === 'n/a' || s === 'general') return '';
    return s;
}

export function buildPdfId(file) {
    const cleanName = String((file && file.name) || 'abiana')
        .replace(/[^a-zA-Z0-9]/g, '')
        .slice(0, 24) || 'abiana';
    const size = (file && file.size) ? file.size : 0;
    const mtime = (file && file.lastModified) ? file.lastModified : 0;
    return `pdf_${size}_${mtime}_${cleanName}`;
}

export async function computePdfContentId(arrayBuffer, file = null) {
    const byteLen = arrayBuffer ? arrayBuffer.byteLength : ((file && file.size) || 0);
    try {
        if (typeof crypto !== 'undefined' && crypto.subtle && typeof crypto.subtle.digest === 'function' && arrayBuffer) {
            const hashBuf = await crypto.subtle.digest('SHA-256', arrayBuffer);
            const hashBytes = new Uint8Array(hashBuf);
            let hex = '';
            for (let i = 0; i < 12; i++) {
                hex += hashBytes[i].toString(16).padStart(2, '0');
            }
            return `pdf_sha_${hex}_${byteLen}`;
        }
    } catch (e) {}

    const bytes = arrayBuffer ? new Uint8Array(arrayBuffer) : new Uint8Array(0);
    let h1 = 2166136261 >>> 0;
    const step = Math.max(1, Math.floor(bytes.length / 4096));
    for (let i = 0; i < bytes.length; i += step) {
        h1 ^= bytes[i];
        h1 = Math.imul(h1, 16777619) >>> 0;
    }
    return `pdf_fp_${h1.toString(16)}_${byteLen}`;
}

function uint8ToBase64(bytes) {
    const CHUNK = 0x8000;
    const parts = [];
    for (let i = 0; i < bytes.length; i += CHUNK) {
        parts.push(String.fromCharCode.apply(null, bytes.subarray(i, i + CHUNK)));
    }
    return btoa(parts.join(''));
}

function base64ToUint8(b64) {
    const bin = atob(b64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) {
        out[i] = bin.charCodeAt(i);
    }
    return out;
}

async function compressBufferForCloud(arrayBuffer) {
    const rawBytes = arrayBuffer instanceof ArrayBuffer
        ? new Uint8Array(arrayBuffer)
        : new Uint8Array(arrayBuffer.buffer || arrayBuffer);

    if (typeof CompressionStream !== 'undefined') {
        try {
            const cs = new CompressionStream('gzip');
            const stream = new Blob([rawBytes]).stream().pipeThrough(cs);
            const compressedBuf = await new Response(stream).arrayBuffer();
            const compressedBytes = new Uint8Array(compressedBuf);
            if (compressedBytes.length > 0 && compressedBytes.length < rawBytes.length * 0.96) {
                return {
                    bytes: compressedBytes,
                    encoding: 'gzip',
                    originalLength: rawBytes.length,
                    compressedLength: compressedBytes.length
                };
            }
        } catch (e) {
            console.warn('Gzip compression fallback to raw:', e);
        }
    }

    return {
        bytes: rawBytes,
        encoding: 'raw',
        originalLength: rawBytes.length,
        compressedLength: rawBytes.length
    };
}

async function decompressBufferFromCloud(bytes, encoding) {
    if (encoding === 'gzip' && typeof DecompressionStream !== 'undefined') {
        const ds = new DecompressionStream('gzip');
        const stream = new Blob([bytes]).stream().pipeThrough(ds);
        return await new Response(stream).arrayBuffer();
    }
    return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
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

function getRecordIdSet(rec) {
    const ids = new Set();
    if (rec && rec.pdfId) ids.add(String(rec.pdfId));
    if (rec && Array.isArray(rec.legacyPdfIds)) {
        rec.legacyPdfIds.forEach(id => {
            if (id) ids.add(String(id));
        });
    }
    return ids;
}

function doesRecordMatchMouza(rec, mouzaCandidates = []) {
    if (!rec || !mouzaCandidates || mouzaCandidates.length === 0) return false;
    const candTokens = new Set(mouzaCandidates.map(normalizeMouzaToken).filter(Boolean));
    if (candTokens.size === 0) return false;

    const recTokens = [];
    if (rec.mouza) recTokens.push(normalizeMouzaToken(rec.mouza));
    if (Array.isArray(rec.mouzas)) {
        rec.mouzas.forEach(m => recTokens.push(normalizeMouzaToken(m)));
    }
    return recTokens.some(t => t && candTokens.has(t));
}

function mergeStringArrays(a, b) {
    const set = new Set();
    (Array.isArray(a) ? a : []).forEach(v => { if (v) set.add(String(v)); });
    (Array.isArray(b) ? b : []).forEach(v => { if (v) set.add(String(v)); });
    return Array.from(set);
}

export async function saveOriginalPdfToVault(uid, pdfMeta, arrayBuffer, psidPageMap = {}, extraOpts = {}) {
    if (!uid || !pdfMeta || !pdfMeta.pdfId || !arrayBuffer) return null;
    const db = await openVaultDB();
    const key = `${uid}::${pdfMeta.pdfId}`;
    const safeBytes = arrayBuffer instanceof ArrayBuffer
        ? arrayBuffer.slice(0)
        : (arrayBuffer.buffer ? arrayBuffer.buffer.slice(0) : arrayBuffer);

    let existing = null;
    try {
        existing = await new Promise((resolve) => {
            const tx = db.transaction(PDF_VAULT_STORE, 'readonly');
            const req = tx.objectStore(PDF_VAULT_STORE).get(key);
            req.onsuccess = () => resolve(req.result || null);
            req.onerror = () => resolve(null);
        });
    } catch (e) {}

    const mergedMap = {
        ...((existing && existing.psidPageMap) || {}),
        ...(psidPageMap || {})
    };
    const mergedLegacyIds = mergeStringArrays(
        existing && existing.legacyPdfIds,
        pdfMeta.legacyPdfIds
    );
    const mergedMouzas = mergeStringArrays(
        existing && existing.mouzas,
        [pdfMeta.mouza, ...(Array.isArray(pdfMeta.mouzas) ? pdfMeta.mouzas : [])]
    );

    const record = {
        key,
        uid,
        pdfId: pdfMeta.pdfId,
        legacyPdfIds: mergedLegacyIds,
        fileName: pdfMeta.fileName || (existing && existing.fileName) || 'Abiana_Bills.pdf',
        mouza: String(pdfMeta.mouza || (existing && existing.mouza) || '').trim(),
        mouzas: mergedMouzas,
        numPages: pdfMeta.numPages || (existing && existing.numPages) || 0,
        psidPageMap: mergedMap,
        data: safeBytes,
        cloudSynced: typeof extraOpts.cloudSynced === 'boolean'
            ? extraOpts.cloudSynced
            : !!(existing && existing.cloudSynced),
        savedAt: new Date().toISOString()
    };

    return new Promise((resolve, reject) => {
        const tx = db.transaction(PDF_VAULT_STORE, 'readwrite');
        const store = tx.objectStore(PDF_VAULT_STORE);
        store.put(record);
        tx.oncomplete = () => {
            loadedPdfDocs.delete(key);
            for (const cKey of Array.from(renderedPageCache.keys())) {
                if (cKey.startsWith(key + '::')) renderedPageCache.delete(cKey);
            }
            resolve(record);
        };
        tx.onerror = () => reject(tx.error || new Error('Failed to save PDF to vault.'));
    });
}

async function updateLocalPdfRecordFields(record, patch) {
    if (!record || !record.key) return;
    Object.assign(record, patch);
    try {
        const db = await openVaultDB();
        await new Promise((resolve) => {
            const tx = db.transaction(PDF_VAULT_STORE, 'readwrite');
            tx.objectStore(PDF_VAULT_STORE).put(record);
            tx.oncomplete = () => resolve();
            tx.onerror = () => resolve();
        });
    } catch (e) {}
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

function getPsidPageFromMap(map, cleanPsid) {
    if (!map || !cleanPsid) return 0;
    if (map[cleanPsid] >= 1) return map[cleanPsid];
    const keys = Object.keys(map);
    for (let i = 0; i < keys.length; i++) {
        if (normalizePsid(keys[i]) === cleanPsid && map[keys[i]] >= 1) {
            return map[keys[i]];
        }
    }
    return 0;
}

function findMatchingMetadataRecord(records, bill, mouzaCandidates = []) {
    if (!records || records.length === 0) return null;

    const billPdfId = bill && bill.pdfId ? String(bill.pdfId).trim() : '';
    if (billPdfId) {
        const byExactId = records.find(r => getRecordIdSet(r).has(billPdfId));
        if (byExactId) return byExactId;
    }

    const cleanPsid = normalizePsid(bill && bill.psid);
    if (cleanPsid) {
        const byPsid = records.find(r => getPsidPageFromMap(r.psidPageMap, cleanPsid) >= 1);
        if (byPsid) return byPsid;
    }

    if (mouzaCandidates && mouzaCandidates.length > 0) {
        const byMouza = records.find(r => doesRecordMatchMouza(r, mouzaCandidates));
        if (byMouza) return byMouza;
    }

    if (records.length === 1) return records[0];
    return null;
}

// ==========================================================================
// FIRESTORE CLOUD SYNC (Chunked & Gzip-Compressed PDFs)
// ==========================================================================
function parsePsidMapJson(jsonStr) {
    if (!jsonStr || typeof jsonStr !== 'string') return {};
    try {
        const parsed = JSON.parse(jsonStr);
        return (parsed && typeof parsed === 'object') ? parsed : {};
    } catch (e) {
        return {};
    }
}

export async function syncPdfRecordToCloud(cloudCtx, pdfRecord, onProgress = null) {
    if (!cloudCtx || !cloudCtx.db || !cloudCtx.uid || !pdfRecord || !pdfRecord.data) {
        return false;
    }
    const { uid, db, doc, getDoc, writeDocFast } = cloudCtx;
    const pdfId = pdfRecord.pdfId;
    if (!pdfId) return false;

    const flightKey = `${uid}::${pdfId}`;
    if (inFlightCloudUploads.has(flightKey)) {
        return inFlightCloudUploads.get(flightKey);
    }

    const run = async () => {
        try {
            const metaRef = doc(db, 'users', uid, 'abiana_pdfs', pdfId);
            let existingMeta = null;
            try {
                const snap = await getDoc(metaRef);
                if (snap.exists()) existingMeta = snap.data();
            } catch (e) {}

            // Already uploaded cleanly to cloud
            if (existingMeta && existingMeta.complete === true && Number(existingMeta.chunkCount) > 0) {
                const cloudMap = parsePsidMapJson(existingMeta.psidPageMapJson);
                const mergedMap = { ...cloudMap, ...(pdfRecord.psidPageMap || {}) };
                const mergedLegacy = mergeStringArrays(existingMeta.legacyPdfIds, pdfRecord.legacyPdfIds);
                const mergedMouzas = mergeStringArrays(existingMeta.mouzas, [pdfRecord.mouza, ...(pdfRecord.mouzas || [])]);

                const needsMetaMerge =
                    Object.keys(mergedMap).length > Object.keys(cloudMap).length ||
                    mergedLegacy.length > (existingMeta.legacyPdfIds || []).length ||
                    mergedMouzas.length > (existingMeta.mouzas || []).length;

                if (needsMetaMerge) {
                    const mapJson = JSON.stringify(mergedMap);
                    await writeDocFast('abiana_pdfs', pdfId, {
                        ...existingMeta,
                        legacyPdfIds: mergedLegacy,
                        mouzas: mergedMouzas,
                        ...(mapJson.length <= 700000 ? { psidPageMapJson: mapJson } : {}),
                        updatedAt: new Date().toISOString()
                    }, 12000).catch(() => {});
                }

                await updateLocalPdfRecordFields(pdfRecord, {
                    cloudSynced: true,
                    psidPageMap: mergedMap,
                    legacyPdfIds: mergedLegacy,
                    mouzas: mergedMouzas
                });
                if (typeof onProgress === 'function') onProgress(100);
                return true;
            }

            if (typeof onProgress === 'function') onProgress(5);
            const compressed = await compressBufferForCloud(pdfRecord.data);
            const totalChunks = Math.max(1, Math.ceil(compressed.bytes.length / CHUNK_RAW_BYTES));
            const mapJson = JSON.stringify(pdfRecord.psidPageMap || {});
            const nowIso = new Date().toISOString();

            const metaPayload = {
                pdfId,
                legacyPdfIds: mergeStringArrays([], pdfRecord.legacyPdfIds),
                fileName: pdfRecord.fileName || 'Abiana_Bills.pdf',
                mouza: String(pdfRecord.mouza || '').trim(),
                mouzas: mergeStringArrays([], [pdfRecord.mouza, ...(pdfRecord.mouzas || [])]),
                numPages: Number(pdfRecord.numPages) || 0,
                encoding: compressed.encoding,
                originalLength: compressed.originalLength,
                compressedLength: compressed.compressedLength,
                chunkCount: totalChunks,
                psidPageMapJson: mapJson.length <= 700000 ? mapJson : '{}',
                complete: false,
                updatedAt: nowIso
            };

            await writeDocFast('abiana_pdfs', pdfId, metaPayload, 12000);

            const canResumeChunks = !!(
                existingMeta &&
                existingMeta.complete === false &&
                Number(existingMeta.compressedLength) === compressed.compressedLength &&
                Number(existingMeta.chunkCount) === totalChunks
            );

            let nextChunkIdx = 0;
            let doneChunks = 0;

            const chunkWorker = async () => {
                while (true) {
                    const idx = nextChunkIdx++;
                    if (idx >= totalChunks) break;
                    const chunkDocId = `${pdfId}__c${idx}`;

                    let skip = false;
                    if (canResumeChunks) {
                        try {
                            const cSnap = await getDoc(doc(db, 'users', uid, 'abiana_pdf_chunks', chunkDocId));
                            if (cSnap.exists() && cSnap.data() && typeof cSnap.data().data === 'string' && cSnap.data().data.length > 0) {
                                skip = true;
                            }
                        } catch (e) {}
                    }

                    if (!skip) {
                        const start = idx * CHUNK_RAW_BYTES;
                        const end = Math.min(compressed.bytes.length, start + CHUNK_RAW_BYTES);
                        const slice = compressed.bytes.subarray(start, end);
                        const b64 = uint8ToBase64(slice);
                        await writeDocFast('abiana_pdf_chunks', chunkDocId, {
                            pdfId,
                            idx,
                            data: b64
                        }, 18000);
                    }

                    doneChunks++;
                    if (typeof onProgress === 'function') {
                        const pct = Math.min(98, Math.max(8, Math.round((doneChunks / totalChunks) * 95)));
                        onProgress(pct);
                    }
                }
            };

            const workers = Math.min(CLOUD_CONCURRENCY, totalChunks);
            await Promise.all(Array.from({ length: workers }, () => chunkWorker()));

            // Finalize as complete only after all chunks succeeded
            await writeDocFast('abiana_pdfs', pdfId, {
                ...metaPayload,
                complete: true,
                updatedAt: new Date().toISOString()
            }, 12000);

            await updateLocalPdfRecordFields(pdfRecord, { cloudSynced: true });
            if (typeof onProgress === 'function') onProgress(100);
            return true;
        } catch (err) {
            console.warn('Cloud PDF sync interrupted (will retry automatically):', err);
            return false;
        } finally {
            inFlightCloudUploads.delete(flightKey);
        }
    };

    const promise = run();
    inFlightCloudUploads.set(flightKey, promise);
    return promise;
}

export async function syncUnsyncedLocalPdfsToCloud(cloudCtx) {
    if (!cloudCtx || !cloudCtx.uid || !cloudCtx.db) return 0;
    const allLocal = await getAllUserPdfsFromVault(cloudCtx.uid);
    if (!allLocal || allLocal.length === 0) return 0;

    let syncedCount = 0;
    for (let i = 0; i < allLocal.length; i++) {
        let rec = allLocal[i];
        if (!rec || !rec.data) continue;

        // Migrate pre-update local records (pdf_size_mtime_name) to deterministic content hash ID
        if (!String(rec.pdfId || '').startsWith('pdf_sha_') && !String(rec.pdfId || '').startsWith('pdf_fp_')) {
            try {
                const oldPdfId = rec.pdfId;
                const newPdfId = await computePdfContentId(rec.data);
                if (newPdfId && newPdfId !== oldPdfId) {
                    const upgraded = await saveOriginalPdfToVault(
                        cloudCtx.uid,
                        {
                            pdfId: newPdfId,
                            legacyPdfIds: mergeStringArrays(rec.legacyPdfIds, [oldPdfId]),
                            fileName: rec.fileName,
                            mouza: rec.mouza,
                            mouzas: rec.mouzas,
                            numPages: rec.numPages
                        },
                        rec.data,
                        rec.psidPageMap || {},
                        { cloudSynced: !!rec.cloudSynced }
                    );
                    if (upgraded) rec = upgraded;
                }
            } catch (e) {}
        }

        if (rec.cloudSynced !== true) {
            const ok = await syncPdfRecordToCloud(cloudCtx, rec);
            if (ok) syncedCount++;
        }
    }
    return syncedCount;
}

async function listCloudPdfMetas(cloudCtx) {
    if (!cloudCtx || !cloudCtx.uid || !cloudCtx.db) return [];
    const { uid, db, collection, getDocs } = cloudCtx;
    try {
        const snap = await getDocs(collection(db, 'users', uid, 'abiana_pdfs'));
        const list = [];
        snap.forEach((docSnap) => {
            const d = docSnap.data();
            if (d && d.complete === true && Number(d.chunkCount) > 0) {
                list.push({
                    pdfId: d.pdfId || docSnap.id,
                    legacyPdfIds: Array.isArray(d.legacyPdfIds) ? d.legacyPdfIds : [],
                    fileName: d.fileName || 'Abiana_Bills.pdf',
                    mouza: d.mouza || '',
                    mouzas: Array.isArray(d.mouzas) ? d.mouzas : [],
                    numPages: Number(d.numPages) || 0,
                    encoding: d.encoding || 'raw',
                    originalLength: Number(d.originalLength) || 0,
                    compressedLength: Number(d.compressedLength) || 0,
                    chunkCount: Number(d.chunkCount) || 0,
                    psidPageMap: parsePsidMapJson(d.psidPageMapJson)
                });
            }
        });
        return list;
    } catch (err) {
        console.warn('Could not query cloud PDF metadata:', err);
        return [];
    }
}

async function fetchCloudPdfToLocalVault(cloudCtx, meta, onProgress = null) {
    if (!cloudCtx || !cloudCtx.uid || !cloudCtx.db || !meta || !meta.pdfId) return null;
    const { uid, db, doc, getDoc } = cloudCtx;
    const pdfId = meta.pdfId;
    const flightKey = `${uid}::${pdfId}`;

    if (inFlightCloudDownloads.has(flightKey)) {
        return inFlightCloudDownloads.get(flightKey);
    }

    const run = async () => {
        try {
            const totalChunks = Number(meta.chunkCount) || 0;
            if (totalChunks <= 0) return null;

            const chunkParts = new Array(totalChunks);
            let nextIdx = 0;
            let doneChunks = 0;

            const worker = async () => {
                while (true) {
                    const idx = nextIdx++;
                    if (idx >= totalChunks) break;
                    const chunkRef = doc(db, 'users', uid, 'abiana_pdf_chunks', `${pdfId}__c${idx}`);
                    const snap = await getDoc(chunkRef);
                    if (!snap.exists() || !snap.data() || !snap.data().data) {
                        throw new Error(`Missing cloud PDF chunk ${idx}`);
                    }
                    chunkParts[idx] = base64ToUint8(snap.data().data);
                    doneChunks++;
                    if (typeof onProgress === 'function') {
                        onProgress(Math.min(95, Math.max(5, Math.round((doneChunks / totalChunks) * 95))));
                    }
                }
            };

            const workers = Math.min(CLOUD_CONCURRENCY, totalChunks);
            await Promise.all(Array.from({ length: workers }, () => worker()));

            const totalLen = chunkParts.reduce((acc, part) => acc + (part ? part.length : 0), 0);
            const combined = new Uint8Array(totalLen);
            let offset = 0;
            for (let i = 0; i < chunkParts.length; i++) {
                combined.set(chunkParts[i], offset);
                offset += chunkParts[i].length;
            }

            const rawBuffer = await decompressBufferFromCloud(combined, meta.encoding);
            const saved = await saveOriginalPdfToVault(
                uid,
                {
                    pdfId,
                    legacyPdfIds: meta.legacyPdfIds || [],
                    fileName: meta.fileName,
                    mouza: meta.mouza,
                    mouzas: meta.mouzas || [],
                    numPages: meta.numPages
                },
                rawBuffer,
                meta.psidPageMap || {},
                { cloudSynced: true }
            );
            if (typeof onProgress === 'function') onProgress(100);
            return saved;
        } catch (err) {
            console.warn('Cloud PDF download failed:', err);
            return null;
        } finally {
            inFlightCloudDownloads.delete(flightKey);
        }
    };

    const promise = run();
    inFlightCloudDownloads.set(flightKey, promise);
    return promise;
}

// ==========================================================================
// SMART LOCAL + CLOUD LOOKUP & PAGE RESOLUTION
// ==========================================================================
export async function getPdfRecordForBill(uid, bill, mouzaHint = '', options = {}) {
    if (!uid) return null;
    const mouzaCandidates = [
        mouzaHint,
        bill && bill.mouza,
        ...(Array.isArray(options.mouzaAliases) ? options.mouzaAliases : [])
    ].filter(Boolean);

    const allLocal = await getAllUserPdfsFromVault(uid);
    const localMatch = findMatchingMetadataRecord(allLocal, bill, mouzaCandidates);
    if (localMatch && localMatch.data) {
        return localMatch;
    }

    // If multiple local PDFs exist and metadata didn't match, scan unmapped local PDFs by PSID
    const cleanPsid = normalizePsid(bill && bill.psid);
    if (allLocal && allLocal.length > 1 && cleanPsid) {
        for (let i = 0; i < allLocal.length; i++) {
            const candidate = allLocal[i];
            if (!candidate || !candidate.data) continue;
            try {
                const pdfDoc = await getLoadedPdfDocument(candidate);
                const pageNum = await resolvePageNumberForBill(pdfDoc, candidate, bill);
                if (pageNum) return candidate;
            } catch (e) {}
        }
    }

    // Check Firestore cloud PDFs if not found locally
    if (options.cloudCtx) {
        const cloudMetas = await listCloudPdfMetas(options.cloudCtx);
        if (cloudMetas.length > 0) {
            const localPdfIds = new Set(allLocal.map(r => r.pdfId));
            const cloudMatch = findMatchingMetadataRecord(cloudMetas, bill, mouzaCandidates);
            if (cloudMatch && !localPdfIds.has(cloudMatch.pdfId)) {
                const downloaded = await fetchCloudPdfToLocalVault(
                    options.cloudCtx,
                    cloudMatch,
                    options.onCloudProgress || null
                );
                if (downloaded && downloaded.data) return downloaded;
            }

            // Last-resort check: download remaining un-cached cloud PDFs (up to 3) if PSID was unindexed
            if (cleanPsid) {
                const remaining = cloudMetas.filter(m => !localPdfIds.has(m.pdfId)).slice(0, 3);
                for (let i = 0; i < remaining.length; i++) {
                    const downloaded = await fetchCloudPdfToLocalVault(
                        options.cloudCtx,
                        remaining[i],
                        options.onCloudProgress || null
                    );
                    if (downloaded && downloaded.data) {
                        try {
                            const pdfDoc = await getLoadedPdfDocument(downloaded);
                            const pageNum = await resolvePageNumberForBill(pdfDoc, downloaded, bill);
                            if (pageNum) return downloaded;
                        } catch (e) {}
                    }
                }
            }
        }
    }

    return null;
}

export async function clearUserPdfsFromVault(uid, mouzaScope = null, options = {}) {
    if (!uid) return;
    const all = await getAllUserPdfsFromVault(uid);
    const normScope = (mouzaScope && mouzaScope !== 'all') ? normalizeMouzaToken(mouzaScope) : null;
    const scopeCandidates = [mouzaScope, ...(Array.isArray(options.mouzaAliases) ? options.mouzaAliases : [])].filter(Boolean);
    const keepIds = new Set(Array.isArray(options.keepPdfIds) ? options.keepPdfIds.map(String) : []);
    const deletedPdfIds = [];

    if (all && all.length > 0) {
        const db = await openVaultDB();
        await new Promise((resolve) => {
            const tx = db.transaction(PDF_VAULT_STORE, 'readwrite');
            const store = tx.objectStore(PDF_VAULT_STORE);
            all.forEach(rec => {
                const shouldKeep = keepIds.size > 0 && Array.from(getRecordIdSet(rec)).some(id => keepIds.has(id));
                if (!shouldKeep && (!normScope || doesRecordMatchMouza(rec, scopeCandidates))) {
                    store.delete(rec.key);
                    loadedPdfDocs.delete(rec.key);
                    deletedPdfIds.push(rec.pdfId);
                }
            });
            tx.oncomplete = () => resolve();
            tx.onerror = () => resolve();
        });
    }

    // Also delete matching cloud PDF metadata & chunks if cloudCtx is provided
    if (options.cloudCtx && options.cloudCtx.db) {
        const cloudMetas = await listCloudPdfMetas(options.cloudCtx);
        const { db: fsDb, doc, deleteDoc } = options.cloudCtx;
        for (let i = 0; i < cloudMetas.length; i++) {
            const m = cloudMetas[i];
            const shouldKeep = keepIds.size > 0 && Array.from(getRecordIdSet(m)).some(id => keepIds.has(id));
            if (shouldKeep) continue;
            if (!normScope || doesRecordMatchMouza(m, scopeCandidates) || deletedPdfIds.includes(m.pdfId)) {
                await deleteDoc(doc(fsDb, 'users', uid, 'abiana_pdfs', m.pdfId)).catch(() => {});
                for (let c = 0; c < (m.chunkCount || 0); c++) {
                    await deleteDoc(doc(fsDb, 'users', uid, 'abiana_pdf_chunks', `${m.pdfId}__c${c}`)).catch(() => {});
                }
            }
        }
    }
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

function pageMatchesKhataAndName(joinedText, bill) {
    if (!bill) return false;
    const khata = String(bill.khata || '').replace(/^0+/, '').trim();
    const name = String(bill.name || '').trim().toLowerCase();
    if (!khata || khata === 'N/A' || !name || name === 'n/a') return false;
    const khataHit = new RegExp(`(?:^|\\D)0*${khata.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?:\\D|$)`).test(joinedText);
    if (!khataHit) return false;
    const firstWord = name.split(/\s+/).find(w => w.length >= 3);
    if (!firstWord) return true;
    return joinedText.toLowerCase().includes(firstWord);
}

export async function resolvePageNumberForBill(pdfDoc, pdfRecord, bill) {
    const cleanPsid = normalizePsid(bill && bill.psid);
    const map = pdfRecord.psidPageMap || {};

    const mappedPage = getPsidPageFromMap(map, cleanPsid);
    if (mappedPage >= 1 && mappedPage <= pdfDoc.numPages) {
        return mappedPage;
    }

    const explicitPage = Number(bill && bill.pageNumber);
    const billPdfId = bill && bill.pdfId ? String(bill.pdfId).trim() : '';
    const recordIds = getRecordIdSet(pdfRecord);
    if (
        Number.isInteger(explicitPage) &&
        explicitPage >= 1 &&
        explicitPage <= pdfDoc.numPages &&
        (!billPdfId || recordIds.has(billPdfId))
    ) {
        return explicitPage;
    }

    // Fallback: scan PDF pages for PSID (including space-split digits) or Khata+Name
    let updated = false;
    for (let p = 1; p <= pdfDoc.numPages; p++) {
        const page = await pdfDoc.getPage(p);
        const txt = await page.getTextContent();
        const joined = txt.items.map(it => it.str).join(' ');
        const compactDigits = joined.replace(/\s+/g, '');

        const extractedPsid = extractPsidFromRawText(joined);
        if (extractedPsid && !map[extractedPsid]) {
            map[extractedPsid] = p;
            updated = true;
        }

        const psidMatched = cleanPsid && (joined.includes(cleanPsid) || compactDigits.includes(cleanPsid));
        const khataMatched = !cleanPsid && pageMatchesKhataAndName(joined, bill);

        if (psidMatched || khataMatched) {
            if (cleanPsid) {
                map[cleanPsid] = p;
                updated = true;
            }
            if (updated) {
                pdfRecord.psidPageMap = map;
                await updateLocalPdfRecordFields(pdfRecord, { psidPageMap: map });
            }
            return p;
        }
    }

    if (updated) {
        await updateLocalPdfRecordFields(pdfRecord, { psidPageMap: map });
    }
    return null;
}

export async function renderOriginalPdfPage(pdfRecord, bill, scale = 2.2, explicitPageOverride = null) {
    if (!pdfRecord || !pdfRecord.data) return null;
    const pdfDoc = await getLoadedPdfDocument(pdfRecord);
    const pageNumber = (
        Number.isInteger(explicitPageOverride) &&
        explicitPageOverride >= 1 &&
        explicitPageOverride <= pdfDoc.numPages
    )
        ? explicitPageOverride
        : await resolvePageNumberForBill(pdfDoc, pdfRecord, bill);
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

    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    await page.render({ canvasContext: ctx, viewport }).promise;
    const dataUrl = canvas.toDataURL('image/png');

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
    const legacyPdfId = buildPdfId(file);
    const pdfId = await computePdfContentId(arrayBuffer, file);
    const psidPageMap = {};
    const psidAreaMap = {};
    const areaRegex = /Total\s*Area\s*:?\s*(\d+(?:\.\d+)?\s*(?:Acres?|Kanals?|Marlas?|Sarsai)(?:\s*,?\s*\d+(?:\.\d+)?\s*(?:Acres?|Kanals?|Marlas?|Sarsai))*)/i;
    const fallbackAreaRegex = /(\d+(?:\.\d+)?\s*Kanals?\s*,?\s*\d+(?:\.\d+)?\s*Marlas?)/i;

    for (let i = 1; i <= pdfDoc.numPages; i++) {
        const page = await pdfDoc.getPage(i);
        const text = await page.getTextContent();
        const rawText = text.items.map(it => it.str).join(' ');
        const pKey = extractPsidFromRawText(rawText);
        if (pKey) {
            psidPageMap[pKey] = i;
            const aMatch = rawText.match(areaRegex) || rawText.match(fallbackAreaRegex);
            if (aMatch && aMatch[1]) {
                psidAreaMap[pKey] = aMatch[1].replace(/\s*,\s*/g, ', ').replace(/\s+/g, ' ').trim();
            }
        }
        try { if (typeof page.cleanup === 'function') page.cleanup(); } catch (e) {}
        if (typeof onProgress === 'function' && (i % 10 === 0 || i === pdfDoc.numPages)) {
            onProgress(Math.round((i / pdfDoc.numPages) * 100), i, pdfDoc.numPages);
        }
    }

    const pdfRecord = await saveOriginalPdfToVault(
        uid,
        {
            pdfId,
            legacyPdfIds: legacyPdfId !== pdfId ? [legacyPdfId] : [],
            fileName: file.name,
            mouza: mouzaHint,
            mouzas: mouzaHint ? [mouzaHint] : [],
            numPages: pdfDoc.numPages
        },
        arrayBuffer,
        psidPageMap,
        { cloudSynced: false }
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

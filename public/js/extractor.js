/**
 * ABIANA PRO - High Performance PDF Extraction Service
 * Specialised for Punjab Irrigation Abiana Water Rate Bills
 */

class ExtractionEngine {
    constructor(items) {
        this.items = items;
        this.lines = this.groupRows(items);
        this.rawText = items.map(i => i.str).join(" ");
    }

    groupRows(items) {
        const rows = {};
        items.forEach(it => {
            const y = Math.round(it.transform[5] / 8) * 8;
            if (!rows[y]) rows[y] = [];
            rows[y].push({ text: it.str.trim(), x: it.transform[4], w: it.width, y: it.transform[5] });
        });
        return Object.keys(rows)
            .sort((a, b) => b - a)
            .map(y => rows[y].sort((a, b) => a.x - b.x));
    }

    clusterLineColumns(line) {
        return this.clusterLineWithBoxes(line).map(c => c.text);
    }

    clusterLineWithBoxes(line) {
        const items = (line || []).filter(el => el.text && el.text.trim().length > 0);
        if (items.length === 0) return [];
        const cols = [];
        let current = items[0].text.trim();
        let xStart = items[0].x;
        let prevEnd = items[0].x + (items[0].w || 0);

        for (let i = 1; i < items.length; i++) {
            const it = items[i];
            const prev = items[i - 1];
            const gap = it.x - prevEnd;
            const isNewCol = (prev.w > 0) ? (gap > 14) : ((it.x - prev.x) > 55);
            if (isNewCol) {
                cols.push({ text: current.replace(/\s+/g, ' ').trim(), xStart, xEnd: prevEnd });
                current = it.text.trim();
                xStart = it.x;
            } else {
                current += ' ' + it.text.trim();
            }
            prevEnd = Math.max(prevEnd, it.x + (it.w || 0));
        }
        if (current) {
            cols.push({ text: current.replace(/\s+/g, ' ').trim(), xStart, xEnd: prevEnd });
        }
        return cols;
    }

    isValidMouza(txt) {
        const s = String(txt || '').replace(/\s+/g, ' ').trim();
        if (!s || s === 'N/A') return false;
        // Reject dates like 07/01/2026 or 12-05-2026
        if (/^\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}$/.test(s)) return false;
        // Reject season strings like Kharif 2025 or Rabi 2026
        if (/\b(kharif|rabi)\b/i.test(s)) return false;
        // Reject generic header/status/currency keywords
        if (/^(paid|unpaid|pkr|rs\.?|total|within|after|due|amount|status|date|psid|khata|name|father|bill|no\.?)$/i.test(s)) return false;
        // Must contain at least one letter (e.g. Sanawan, Chak 542, 123/TDA) OR Chak slash format (e.g. 123/4-L)
        const hasLetters = /[A-Za-z\u0600-\u06FF]/.test(s);
        const isChakCode = /^\d{1,4}[\/-]\d{1,3}[A-Za-z0-9-]*$/.test(s);
        if (!hasLetters && !isChakCode) return false;
        return true;
    }

    extractMouza(base) {
        const maxScan = Math.min(base + 8, this.lines.length - 1);
        const isSeason = (txt) => /\b(kharif|rabi)\b/i.test(txt || '');

        // Locate Line 1 (row right below PSID containing outlet/code digits like 00003822 | Division | Tehsil)
        let line1Idx = -1;
        for (let r = base + 1; r <= Math.min(base + 3, maxScan); r++) {
            const cols = this.clusterLineWithBoxes(this.lines[r]);
            if (cols.length >= 2 && /^\d{3,}$/.test(cols[0].text.replace(/\s+/g, ''))) {
                line1Idx = r;
                break;
            }
        }
        if (line1Idx === -1 && base + 1 < this.lines.length) {
            line1Idx = base + 1;
        }

        // Get Column 3 X-start from Line 1 if it has >= 3 columns (works for any District/Tehsil)
        let col3StartX = null;
        if (line1Idx !== -1 && this.lines[line1Idx]) {
            const l1Cols = this.clusterLineWithBoxes(this.lines[line1Idx]);
            if (l1Cols.length >= 3) {
                col3StartX = l1Cols[l1Cols.length - 1].xStart;
            }
        }

        // Locate Season row (e.g. Kharif 2025 / Rabi 2025) below Line 1
        let seasonIdx = -1;
        for (let r = (line1Idx !== -1 ? line1Idx + 1 : base + 2); r <= maxScan; r++) {
            const cols = this.clusterLineWithBoxes(this.lines[r]);
            if (cols.some(c => isSeason(c.text))) {
                seasonIdx = r;
                break;
            }
        }

        // 1. Primary extraction: scan "dosri line" strictly between Line 1 and Season row
        const startRow = (line1Idx !== -1) ? (line1Idx + 1) : (base + 2);
        const endRow = (seasonIdx !== -1) ? (seasonIdx - 1) : Math.min(startRow + 1, this.lines.length - 1);

        for (let r = startRow; r <= endRow; r++) {
            const rowItems = this.lines[r];
            if (!rowItems || rowItems.length === 0) continue;
            const cols = this.clusterLineWithBoxes(rowItems);

            // Standard 3+ column row: [Consumer Name, District, Mouza] (last column is Mouza regardless of District name)
            if (cols.length >= 3 && !/^\d+$/.test(cols[0].text)) {
                const cand = cols[cols.length - 1].text;
                if (this.isValidMouza(cand)) {
                    return cand;
                }
            }

            // Wrapped Name line: Consumer Name may split onto 2 lines leaving District+Mouza or Mouza aligned with Column 3
            if (col3StartX !== null) {
                const alignedCols = cols.filter(c => Math.abs(c.xStart - col3StartX) <= 35 || c.xStart >= col3StartX - 20);
                if (alignedCols.length > 0) {
                    const cand = alignedCols.map(c => c.text).join(' ').replace(/\s+/g, ' ').trim();
                    if (this.isValidMouza(cand)) {
                        return cand;
                    }
                }
            }
        }

        // 2. Fallback: look directly at row (base + 2) if 3+ columns and above Season row
        if (base + 2 < this.lines.length && (seasonIdx === -1 || base + 2 < seasonIdx)) {
            const b2Cols = this.clusterLineWithBoxes(this.lines[base + 2]);
            if (b2Cols.length >= 3 && !/^\d+$/.test(b2Cols[0].text)) {
                const cand = b2Cols[b2Cols.length - 1].text;
                if (this.isValidMouza(cand)) return cand;
            }
        }

        // 3. Fallback: explicit Mouza/Village label if present
        const mouzaIdx = this.items.findIndex(it =>
            it.str.includes("موضع") ||
            it.str.toLowerCase().includes("mouza") ||
            it.str.toLowerCase().includes("village")
        );
        if (mouzaIdx !== -1 && this.items[mouzaIdx + 1]) {
            const val = this.items[mouzaIdx + 1].str.trim();
            if (this.isValidMouza(val)) return val;
        }

        return "N/A";
    }

    extractPsidFromRawText(rawText) {
        const s = String(rawText || '');
        const direct = s.match(/(?:^|\D)(\d{17})(?=\D|$)/);
        if (direct && direct[1]) return direct[1];
        // Handle PDF.js splitting a 17-digit PSID across adjacent text spans with spaces
        const spaced = s.match(/(?:^|[^\d])((?:\d[ \t\u00A0]?){16}\d)(?=[^\d]|$)/);
        if (spaced && spaced[1]) {
            const digits = spaced[1].replace(/\D/g, '');
            if (digits.length === 17) return digits;
        }
        const fallback = s.match(/\b\d{17}\b/) || s.match(/\d{17}/);
        return fallback ? fallback[0] : '';
    }

    parse() {
        // 1. Extract 17-digit PSID (including space-split PDF.js spans)
        const psid = this.extractPsidFromRawText(this.rawText) || "N/A";

        // 2. Identify base anchor row containing PSID
        let base = -1;
        if (psid !== "N/A") {
            base = this.lines.findIndex(l => l.some(i => i.text.includes(psid)));
            if (base === -1) {
                base = this.lines.findIndex(l => l.map(i => i.text).join('').replace(/\s+/g, '').includes(psid));
            }
        }
        if (base === -1) base = 1;

        // 2b. Extract Mouza name from top header row 2 (3rd column after Name & District)
        const mouzaName = this.extractMouza(base);

        // 2c. Extract Total Area (e.g. "24 Kanal, 0 Marla")
        const totalArea = this.extractArea();

        // 2d. Extract Season (Kharif/Rabi), Year, and Due/Last Date
        const seasonYear = this.extractSeasonAndYear();
        const dueDate = this.extractDueDate();

        // 3. Extract text elements on left side of bill (Khata, Name, Father)
        const left = [];
        for (let i = base + 1; i < this.lines.length; i++) {
            const it = this.lines[i].find(el => el.x < 140 && el.text.length > 0);
            if (it && !left.includes(it.text)) {
                left.push(it.text);
            }
        }

        // 4. Extract monetary amounts (digits between 2 and 7 characters)
        const nums = this.items
            .map(i => i.str.replace(/,/g, '').trim())
            .filter(s => /^\d+$/.test(s) && s.length >= 2 && s.length <= 7);

        // Name, Father, Khata extraction with intelligent fallbacks
        let consumerName = "N/A";
        let fatherName = "N/A";
        let khataNo = "N/A";

        // Match against Urdu/English labels if available
        const nameIdx = this.items.findIndex(it => it.str.includes("نام") || it.str.toLowerCase().includes("name"));
        if (nameIdx !== -1 && this.items[nameIdx + 1]) {
            consumerName = this.items[nameIdx + 1].str.trim() || left[1] || "N/A";
        } else if (left.length > 1) {
            consumerName = left[1];
        }

        const fatherIdx = this.items.findIndex(it => it.str.includes("ولدیت") || it.str.toLowerCase().includes("father"));
        if (fatherIdx !== -1 && this.items[fatherIdx + 1]) {
            fatherName = this.items[fatherIdx + 1].str.trim() || left[2] || "N/A";
        } else if (left.length > 2) {
            fatherName = left[2];
        }

        const khataIdx = this.items.findIndex(it => it.str.includes("کھاتہ") || it.str.toLowerCase().includes("khata"));
        if (khataIdx !== -1 && this.items[khataIdx + 1]) {
            khataNo = this.items[khataIdx + 1].str.trim() || left[3] || "N/A";
        } else if (left.length > 3) {
            khataNo = left[3];
        }

        // Clean values
        const cleanKhata = (khataNo !== "N/A" ? khataNo : (left[3] || "N/A")).replace(/^0+/, '') || "N/A";

        return {
            psid: psid,
            khata: cleanKhata,
            name: consumerName !== "N/A" ? consumerName : (left[1] || "N/A"),
            father: fatherName !== "N/A" ? fatherName : (left[2] || "N/A"),
            amount: nums.length >= 2 ? nums[nums.length - 2] : (nums[0] || "0"),
            late: nums.length >= 1 ? nums[nums.length - 1] : "0",
            area: totalArea || "",
            mouza: mouzaName || "N/A",
            season: seasonYear.season || "",
            year: seasonYear.year || "",
            dueDate: dueDate || "",
            status: "UNPAID"
        };
    }

    extractArea() {
        const areaUnitRegex = /(\d+(?:\.\d+)?\s*(?:Acres?|Kanals?|Marlas?|Sarsai)(?:\s*,?\s*\d+(?:\.\d+)?\s*(?:Acres?|Kanals?|Marlas?|Sarsai))*)/i;

        // 1. Scan Y-grouped lines for "Total Area"
        for (let r = 0; r < this.lines.length; r++) {
            const line = this.lines[r];
            if (!line || line.length === 0) continue;
            const lineJoined = line.map(it => it.text).join(' ').replace(/\s+/g, ' ').trim();
            if (/total\s*area/i.test(lineJoined)) {
                const afterLabel = lineJoined.replace(/^.*?total\s*area\s*:?\s*/i, '').trim();
                const m = afterLabel.match(areaUnitRegex);
                if (m && m[1]) {
                    return m[1].replace(/\s*,\s*/g, ', ').replace(/\s+/g, ' ').trim();
                }
                if (r + 1 < this.lines.length) {
                    const nextJoined = this.lines[r + 1].map(it => it.text).join(' ').replace(/\s+/g, ' ').trim();
                    const mNext = nextJoined.match(areaUnitRegex);
                    if (mNext && mNext[1]) {
                        return mNext[1].replace(/\s*,\s*/g, ', ').replace(/\s+/g, ' ').trim();
                    }
                }
            }
        }

        // 2. Fallback: scan rawText right after "Total Area"
        const rawMatch = this.rawText.match(/Total\s*Area\s*:?\s*(\d+(?:\.\d+)?\s*(?:Acres?|Kanals?|Marlas?|Sarsai)(?:\s*,?\s*\d+(?:\.\d+)?\s*(?:Acres?|Kanals?|Marlas?|Sarsai))*)/i);
        if (rawMatch && rawMatch[1]) {
            return rawMatch[1].replace(/\s*,\s*/g, ', ').replace(/\s+/g, ' ').trim();
        }

        // 3. Fallback: Kanal & Marla pattern anywhere on bill
        const fallbackUnit = this.rawText.match(/(\d+(?:\.\d+)?\s*Kanals?\s*,?\s*\d+(?:\.\d+)?\s*Marlas?)/i);
        if (fallbackUnit && fallbackUnit[1]) {
            return fallbackUnit[1].replace(/\s*,\s*/g, ', ').replace(/\s+/g, ' ').trim();
        }

        return "";
    }

    normalizeExtractedDate(rawStr) {
        const s = String(rawStr || '').trim();
        if (!s) return "";
        // DD/MM/YYYY or DD-MM-YYYY
        let m = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{2,4})$/);
        if (m) {
            const d = m[1].padStart(2, '0');
            const mo = m[2].padStart(2, '0');
            const yr = m[3].length === 2 ? `20${m[3]}` : m[3];
            const dNum = parseInt(d, 10), mNum = parseInt(mo, 10);
            if (dNum >= 1 && dNum <= 31 && mNum >= 1 && mNum <= 12) {
                return `${d}/${mo}/${yr}`;
            }
        }
        // YYYY-MM-DD or YYYY/MM/DD
        m = s.match(/^(20\d{2})[\/-](\d{1,2})[\/-](\d{1,2})$/);
        if (m) {
            const yr = m[1], mo = m[2].padStart(2, '0'), d = m[3].padStart(2, '0');
            return `${d}/${mo}/${yr}`;
        }
        // DD Mon YYYY (e.g. 07 Jan 2026 or 7 January, 2026)
        const months = { jan:'01', feb:'02', mar:'03', apr:'04', may:'05', jun:'06', jul:'07', aug:'08', sep:'09', oct:'10', nov:'11', dec:'12' };
        m = s.match(/^(\d{1,2})\s+([A-Za-z]{3,9})[a-z]*\s*,?\s*(20\d{2})$/);
        if (m) {
            const mo = months[m[2].slice(0, 3).toLowerCase()];
            if (mo) return `${m[1].padStart(2, '0')}/${mo}/${m[3]}`;
        }
        return "";
    }

    extractSeasonAndYear() {
        const patterns = [
            /\b(kharif|rabi)\b\s*[-–\/,]?\s*(20\d{2})/i,
            /(20\d{2})\s*[-–\/,]?\s*\b(kharif|rabi)\b/i,
            /(خریف|ربیع)\s*[-–\/,]?\s*(20\d{2})/,
            /(20\d{2})\s*[-–\/,]?\s*(خریف|ربیع)/
        ];
        const normSeason = (tok) => {
            const t = String(tok || '').toLowerCase();
            if (t === 'rabi' || t === 'ربیع') return 'Rabi';
            if (t === 'kharif' || t === 'خریف') return 'Kharif';
            return '';
        };

        for (let r = 0; r < this.lines.length; r++) {
            const lineTxt = (this.lines[r] || []).map(it => it.text).join(' ').replace(/\s+/g, ' ').trim();
            if (!lineTxt) continue;
            for (const rx of patterns) {
                const m = lineTxt.match(rx);
                if (m) {
                    const isFirstYear = /^20\d{2}$/.test(m[1]);
                    return {
                        season: normSeason(isFirstYear ? m[2] : m[1]),
                        year: isFirstYear ? m[1] : m[2]
                    };
                }
            }
        }
        for (const rx of patterns) {
            const m = this.rawText.match(rx);
            if (m) {
                const isFirstYear = /^20\d{2}$/.test(m[1]);
                return {
                    season: normSeason(isFirstYear ? m[2] : m[1]),
                    year: isFirstYear ? m[1] : m[2]
                };
            }
        }
        return { season: "", year: "" };
    }

    extractDueDate() {
        const dateRx = /(\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}|20\d{2}[\/-]\d{1,2}[\/-]\d{1,2}|\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s*,?\s*20\d{2})/i;
        const labelRx = /(?:within\s+due\s*(?:date)?|due\s*date|last\s*date|payable\s*(?:by|upto|before|within)|valid\s*(?:upto|till)|آخری\s*تاریخ|مقررہ\s*تاریخ)/i;
        const excludeRx = /(?:issue\s*date|print\s*date|bill\s*date|generation\s*date|generated\s*on)/i;

        // 1. Explicit labeled due/last date (same line or immediately adjacent line)
        for (let r = 0; r < this.lines.length; r++) {
            const lineTxt = (this.lines[r] || []).map(it => it.text).join(' ').replace(/\s+/g, ' ').trim();
            if (!lineTxt || !labelRx.test(lineTxt)) continue;
            const after = lineTxt.split(labelRx).slice(1).join(' ');
            const mAfter = after.match(dateRx);
            if (mAfter) {
                const norm = this.normalizeExtractedDate(mAfter[1]);
                if (norm) return norm;
            }
            const mSame = lineTxt.match(dateRx);
            if (mSame && !excludeRx.test(lineTxt)) {
                const norm = this.normalizeExtractedDate(mSame[1]);
                if (norm) return norm;
            }
            if (r + 1 < this.lines.length) {
                const nextTxt = (this.lines[r + 1] || []).map(it => it.text).join(' ').replace(/\s+/g, ' ').trim();
                const mNext = nextTxt.match(dateRx);
                if (mNext) {
                    const norm = this.normalizeExtractedDate(mNext[1]);
                    if (norm) return norm;
                }
            }
        }

        // 2. Fallback: rawText right after due/last date label
        const rawLabelMatch = this.rawText.match(/(?:within\s+due\s*(?:date)?|due\s*date|last\s*date|payable\s*(?:by|upto|before|within)|آخری\s*تاریخ|مقررہ\s*تاریخ)\s*:?\s*(\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}|20\d{2}[\/-]\d{1,2}[\/-]\d{1,2}|\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s*,?\s*20\d{2})/i);
        if (rawLabelMatch && rawLabelMatch[1]) {
            const norm = this.normalizeExtractedDate(rawLabelMatch[1]);
            if (norm) return norm;
        }

        return "";
    }
}

const ExtractionService = {
    async computePdfContentId(arrayBuffer, file) {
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
        // Deterministic fallback hash over sampled bytes if crypto.subtle unavailable
        const bytes = arrayBuffer ? new Uint8Array(arrayBuffer) : new Uint8Array(0);
        let h1 = 2166136261 >>> 0;
        const step = Math.max(1, Math.floor(bytes.length / 4096));
        for (let i = 0; i < bytes.length; i += step) {
            h1 ^= bytes[i];
            h1 = Math.imul(h1, 16777619) >>> 0;
        }
        return `pdf_fp_${h1.toString(16)}_${byteLen}`;
    },

    async processPDF(file) {
        if (!file) throw new Error("No PDF file provided!");
        const arrayBuffer = await file.arrayBuffer();
        const cleanName = String(file.name || 'abiana').replace(/[^a-zA-Z0-9]/g, '').slice(0, 24) || 'abiana';
        const legacyPdfId = `pdf_${file.size || 0}_${file.lastModified || 0}_${cleanName}`;
        const pdfId = await this.computePdfContentId(arrayBuffer, file);
        
        // Ensure pdfjsLib worker is configured
        if (typeof pdfjsLib !== 'undefined' && !pdfjsLib.GlobalWorkerOptions.workerSrc) {
            pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
        }

        const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(arrayBuffer.slice(0)) }).promise;
        const totalPages = pdf.numPages;
        const results = new Array(totalPages);
        const psidPageMap = {};
        const batchStamp = Date.now();

        let nextPage = 1;
        let completedPages = 0;
        let lastReportedPct = -1;
        const concurrency = Math.min(12, Math.max(1, totalPages));

        const worker = async () => {
            while (true) {
                const pageNum = nextPage++;
                if (pageNum > totalPages) break;

                const page = await pdf.getPage(pageNum);
                const text = await page.getTextContent();
                const engine = new ExtractionEngine(text.items);
                const parsed = engine.parse();
                try { if (typeof page.cleanup === 'function') page.cleanup(); } catch (e) {}

                parsed._tempId = `bill_${batchStamp}_${pageNum}`;
                parsed.pdfId = pdfId;
                parsed.pageNumber = pageNum;
                if (parsed.psid && parsed.psid !== 'N/A') {
                    psidPageMap[parsed.psid] = pageNum;
                }
                results[pageNum - 1] = parsed;

                completedPages++;
                const pct = Math.round((completedPages / totalPages) * 100);
                if (pct !== lastReportedPct || completedPages === totalPages) {
                    lastReportedPct = pct;
                    window.dispatchEvent(new CustomEvent('extractionProgress', {
                        detail: { pct, current: completedPages, total: totalPages }
                    }));
                }
            }
        };

        await Promise.all(Array.from({ length: concurrency }, () => worker()));

        // Determine dominant extracted mouza across pages (only from valid non-numeric mouzas)
        const mouzaCounts = {};
        const dummyEngine = new ExtractionEngine([]);
        for (let i = 0; i < results.length; i++) {
            const r = results[i];
            if (dummyEngine.isValidMouza(r.mouza)) {
                mouzaCounts[r.mouza] = (mouzaCounts[r.mouza] || 0) + 1;
            } else {
                r.mouza = "N/A";
            }
        }
        const sortedMouzas = Object.keys(mouzaCounts).sort((a, b) => mouzaCounts[b] - mouzaCounts[a]);
        const fallbackMouza = sortedMouzas[0] || file.name.replace(/\.pdf$/i, '').replace(/[_-]+/g, ' ').trim() || "General";

        for (let i = 0; i < results.length; i++) {
            const r = results[i];
            if (!r.mouza || r.mouza === "N/A") {
                r.mouza = fallbackMouza;
            }
        }

        const countField = (key) => {
            const map = {};
            for (let i = 0; i < results.length; i++) {
                const v = String(results[i][key] || '').trim();
                if (v) map[v] = (map[v] || 0) + 1;
            }
            return Object.keys(map).sort((a, b) => map[b] - map[a])[0] || '';
        };
        const dominantSeason = countField('season');
        const dominantYear = countField('year');
        const dominantDueDate = countField('dueDate');
        for (let i = 0; i < results.length; i++) {
            if (!results[i].season && dominantSeason) results[i].season = dominantSeason;
            if (!results[i].year && dominantYear) results[i].year = dominantYear;
            if (!results[i].dueDate && dominantDueDate) results[i].dueDate = dominantDueDate;
        }

        results._pdfMeta = {
            pdfId,
            legacyPdfIds: legacyPdfId !== pdfId ? [legacyPdfId] : [],
            fileName: file.name,
            fileSize: file.size || 0,
            numPages: totalPages,
            mouza: fallbackMouza,
            mouzas: sortedMouzas.length > 0 ? sortedMouzas : [fallbackMouza],
            season: dominantSeason,
            year: dominantYear,
            dueDate: dominantDueDate,
            arrayBuffer,
            psidPageMap
        };

        return results;
    }
};

// Export to window
window.ExtractionService = ExtractionService;
window.ExtractionEngine = ExtractionEngine;

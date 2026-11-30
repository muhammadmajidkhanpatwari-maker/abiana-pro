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

    parse() {
        // 1. Extract 17-digit PSID
        const psidMatch = this.rawText.match(/\b\d{17}\b/) || this.rawText.match(/\d{17}/);
        const psid = psidMatch ? psidMatch[0] : "N/A";

        // 2. Identify base anchor row containing PSID
        let base = this.lines.findIndex(l => l.some(i => i.text.includes(psid)));
        if (base === -1) base = 1;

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
            status: "UNPAID"
        };
    }
}

const ExtractionService = {
    async processPDF(file) {
        if (!file) throw new Error("No PDF file provided!");
        const arrayBuffer = await file.arrayBuffer();
        
        // Ensure pdfjsLib worker is configured
        if (typeof pdfjsLib !== 'undefined' && !pdfjsLib.GlobalWorkerOptions.workerSrc) {
            pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
        }

        const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
        const results = [];

        for (let i = 1; i <= pdf.numPages; i++) {
            const page = await pdf.getPage(i);
            const text = await page.getTextContent();
            const engine = new ExtractionEngine(text.items);
            const parsed = engine.parse();
            
            // Generate temporary client ID if needed
            parsed._tempId = `bill_${Date.now()}_${i}`;
            results.push(parsed);

            // Dispatch progress event
            const progress = Math.round((i / pdf.numPages) * 100);
            window.dispatchEvent(new CustomEvent('extractionProgress', { detail: progress }));
        }

        return results;
    }
};

// Export to window
window.ExtractionService = ExtractionService;
window.ExtractionEngine = ExtractionEngine;

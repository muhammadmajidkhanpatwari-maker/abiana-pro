class Rect {
    constructor(x, y, w, h, text) {
        this.x = x; this.y = y; this.w = w; this.h = h;
        this.text = text ? text.trim() : "";
        this.cx = x + w / 2; this.cy = y + h / 2;
    }
}

class SpatialIndex {
    constructor(items) {
        this.elements = items.map(item => new Rect(item.transform[4], item.transform[5], item.width, item.height, item.str))
            .filter(el => el.text.length > 0);
    }
    findAnchor(keywords) {
        return this.elements.find(el => keywords.some(k => el.text.includes(k)));
    }
    findToRightOf(anchor, maxDist = 300) {
        if (!anchor) return null;
        return this.elements.filter(el => el !== anchor && Math.abs(el.cy - anchor.cy) < 10 && el.x > anchor.x && el.x < anchor.x + maxDist)
            .sort((a, b) => a.x - b.x);
    }
}

class ExtractionEngine {
    constructor(items) {
        this.index = new SpatialIndex(items);
        this.rawText = items.map(i => i.str).join(" ");
    }
    parse() {
        const data = {
            psid: this.extractPSID(),
            name: this.extractField(["نام", "Name"], 250),
            fatherName: this.extractField(["ولدیت", "Father"], 250),
            noShumar: this.extractField(["شمار", "Sr"], 100),
            khataNo: this.extractField(["کھاتہ", "Khata"], 100),
            area: this.extractField(["رقبہ", "Area"], 100),
            dueDate: this.extractDate(),
            amount: this.extractField(["قبل از", "Within"], 150),
            lateAmount: this.extractField(["بعد از", "After"], 150)
        };
        data.isValid = data.psid.length === 17;
        return data;
    }
    extractPSID() {
        const match = this.rawText.match(/\d{17}/);
        return match ? match[0] : "N/A";
    }
    extractField(labels, dist) {
        const anchor = this.index.findAnchor(labels);
        const res = this.index.findToRightOf(anchor, dist);
        return res && res.length > 0 ? res.map(r => r.text).join(" ") : "N/A";
    }
    extractDate() {
        const match = this.rawText.match(/\d{2}[\/-]\d{2}[\/-]\d{4}/);
        return match ? match[0] : "N/A";
    }
}

const ExtractionService = {
    async processPDF(file) {
        const arrayBuffer = await file.arrayBuffer();
        const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
        const results = [];
        for (let i = 1; i <= pdf.numPages; i++) {
            const page = await pdf.getPage(i);
            const text = await page.getTextContent();
            const engine = new ExtractionEngine(text.items);
            results.push(engine.parse());
            window.dispatchEvent(new CustomEvent('extractionProgress', { detail: Math.round((i/pdf.numPages)*100) }));
        }
        return results;
    }
};
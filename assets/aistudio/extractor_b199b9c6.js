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
            rows[y].push({ text: it.str.trim(), x: it.transform[4] });
        });
        return Object.keys(rows).sort((a, b) => b - a).map(y => rows[y].sort((a, b) => a.x - b.x));
    }
    parse() {
        const psidM = this.rawText.match(/\d{17}/);
        const psid = psidM ? psidM[0] : "N/A";
        let base = this.lines.findIndex(l => l.some(i => i.text.includes(psid)));
        if (base === -1) base = 1;
        const left = [];
        for (let i = base + 1; i < this.lines.length; i++) {
            const it = this.lines[i].find(el => el.x < 120 && el.text.length > 0);
            if (it) left.push(it.text);
        }
        const nums = this.items.map(i => i.str.replace(/,/g,'').trim()).filter(s => /^\d+$/.test(s) && s.length >= 2 && s.length <= 6);
        return {
            psid: psid,
            khata: left[3] || "N/A",
            name: left[1] || "N/A",
            father: left[2] || "N/A",
            amount: nums[nums.length - 2] || "0",
            late: nums[nums.length - 1] || "0"
        };
    }
}
const ExtractionService = {
    async processPDF(file) {
        const buf = await file.arrayBuffer();
        const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
        const results = [];
        for (let i = 1; i <= pdf.numPages; i++) {
            const page = await pdf.getPage(i);
            const text = await page.getTextContent();
            results.push(new ExtractionEngine(text.items).parse());
            window.dispatchEvent(new CustomEvent('extractionProgress', { detail: Math.round((i/pdf.numPages)*100) }));
        }
        return results;
    }
};
/**
 * Export Logic using SheetJS
 */
const ExportService = {
    exportToExcel(data) {
        const worksheet = XLSX.utils.json_to_sheet(data);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, "Bills");
        XLSX.writeFile(workbook, `Abiana_Bills_${Date.now()}.xlsx`);
    },

    exportToCSV(data) {
        const worksheet = XLSX.utils.json_to_sheet(data);
        const csv = XLSX.utils.sheet_to_csv(worksheet);
        const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
        const link = document.createElement("a");
        link.href = URL.createObjectURL(blob);
        link.download = `Abiana_Export.csv`;
        link.click();
    },

    printTable() {
        window.print();
    }
};
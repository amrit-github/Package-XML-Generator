const XLSX = require("xlsx");
const fs = require("fs");

// ===== CONFIG =====
const excelFile = "deployment_tracker.xlsx"; // Your Excel file path
const componentCol = "Component Name";       // Exact column header
const typeCol = "Component Type";            // Exact column header
const outputFile = "package.xml";            // Output XML file
const apiVersion = "59.0";                   // Salesforce API version
// ==================

// Read the Excel file
const workbook = XLSX.readFile(excelFile);
const sheetName = workbook.SheetNames[0];
const sheet = workbook.Sheets[sheetName];
const rows = XLSX.utils.sheet_to_json(sheet);

// Group by component type
const grouped = {};
rows.forEach(row => {
    const type = row[typeCol];
    const name = row[componentCol];

    if (!type || !name) return; // skip blank rows

    if (!grouped[type]) {
        grouped[type] = new Set();
    }
    grouped[type].add(name);
});

// Build XML
let xml = `<?xml version="1.0" encoding="UTF-8"?>\n`;
xml += `<Package xmlns="http://soap.sforce.com/2006/04/metadata">\n`;

Object.keys(grouped).forEach(type => {
    xml += `    <types>\n`;
    [...grouped[type]].sort().forEach(member => {
        xml += `        <members>${member}</members>\n`;
    });
    xml += `        <name>${type}</name>\n`;
    xml += `    </types>\n`;
});

xml += `    <version>${apiVersion}</version>\n`;
xml += `</Package>`;

// Write to file
fs.writeFileSync(outputFile, xml, "utf8");

console.log(`✅ package.xml generated: ${outputFile}`);
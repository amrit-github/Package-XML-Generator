const XLSX = require("xlsx");
const fs = require("fs");

// ===== CONFIG =====
const excelFile = "deployment_tracker.xlsx"; // Your Excel file path
const componentCol = "Component Name";       // Column name in Excel
const typeCol = "Component Type";            // Column name in Excel
const jiraCol = "Jira Id";                   // Column name in Excel
const apiVersion = "59.0";                   // Salesforce API version
// ==================

// Read the Excel file
const workbook = XLSX.readFile(excelFile);
const sheetName = workbook.SheetNames[0];
const sheet = workbook.Sheets[sheetName];
const rows = XLSX.utils.sheet_to_json(sheet);

// Group data by Jira Id
const jiraGroups = {};
rows.forEach(row => {
    const jiraId = row[jiraCol];
    const type = row[typeCol];
    const name = row[componentCol];

    if (!jiraId || !type || !name) return;

    if (!jiraGroups[jiraId]) {
        jiraGroups[jiraId] = {};
    }
    if (!jiraGroups[jiraId][type]) {
        jiraGroups[jiraId][type] = new Set();
    }
    jiraGroups[jiraId][type].add(name);
});

// Generate package.xml for each Jira Id
Object.keys(jiraGroups).forEach(jiraId => {
    let xml = `<?xml version="1.0" encoding="UTF-8"?>\n`;
    xml += `<Package xmlns="http://soap.sforce.com/2006/04/metadata">\n`;

    Object.keys(jiraGroups[jiraId]).forEach(type => {
        xml += `    <types>\n`;
        [...jiraGroups[jiraId][type]].sort().forEach(member => {
            xml += `        <members>${member}</members>\n`;
        });
        xml += `        <name>${type}</name>\n`;
        xml += `    </types>\n`;
    });

    xml += `    <version>${apiVersion}</version>\n`;
    xml += `</Package>`;

    const outputFile = `package_${jiraId}.xml`;
    fs.writeFileSync(outputFile, xml, "utf8");
    console.log(`✅ Generated: ${outputFile}`);
});

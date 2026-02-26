const ExcelJS = require('exceljs');
const path = require('path');

async function analyze(filePath) {
    console.log(`\n\n=== Analyzing: ${path.basename(filePath)} ===`);
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(filePath);

    workbook.eachSheet((sheet, id) => {
        console.log(`\nSheet: ${sheet.name} (ID: ${id})`);
        // Just print the first 20 rows and 20 columns to get a feel of the layout
        for (let r = 1; r <= Math.min(sheet.rowCount, 20); r++) {
            const row = sheet.getRow(r);
            if (!row.hasValues) continue;

            let rowStr = `R${r}: `;
            row.eachCell((cell, colNumber) => {
                if (colNumber > 20) return;
                let val = cell.value;
                if (val && typeof val === 'object' && val.formula) {
                    val = `[FORMULA: ${val.formula}]`;
                }
                rowStr += `(C${colNumber}) ${val} | `;
            });
            console.log(rowStr);
        }
    });
}

async function main() {
    await analyze('/Users/lokeshluffy/Desktop/Excel-Filler/Docty-Healthcare/dynamic_test.xlsx');
    await analyze('/Users/lokeshluffy/Desktop/Excel-Filler/unit-economics/JS_Calculated_Unit_Economics.xlsx');
}

main().catch(console.error);

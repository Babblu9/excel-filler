const ExcelJS = require('exceljs');
const path = require('path');

async function search(filePath, keywords) {
    console.log(`\n\n=== Searching in: ${path.basename(filePath)} ===`);
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(filePath);

    workbook.eachSheet((sheet) => {
        sheet.eachRow((row, r) => {
            row.eachCell((cell, c) => {
                let val = cell.value;
                if (!val) return;
                let strVal = val.toString().toLowerCase();
                if (typeof val === 'object' && val.formula) {
                    strVal += ' ' + val.formula.toLowerCase();
                    if (val.result) strVal += ' ' + val.result.toString().toLowerCase();
                }

                for (let k of keywords) {
                    if (strVal.includes(k.toLowerCase())) {
                        console.log(`Match [${k}] -> Sheet: ${sheet.name} | Cell: ${cell.address} | Value: ${JSON.stringify(val)}`);
                    }
                }
            });
        });
    });
}

async function main() {
    await search('/Users/lokeshluffy/Desktop/Excel-Filler/Docty-Healthcare/templates/docty_base.xlsx', ['tax', '25.17', 'interest', 'discounting']);
    await search('/Users/lokeshluffy/Desktop/Excel-Filler/Docty-Healthcare/templates/unit_economics_base.xlsx', ['leads', 'spend', 'conversion', 'salary']);
}

main().catch(console.error);

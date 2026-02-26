import ExcelJS from 'exceljs';
import path from 'path';
import { doctyDriverMap } from './driverMap';

export async function generateDoctyExcel(data) {
    const { services, expenses, branches } = data;

    // Load base template
    const templatePath = path.join(process.cwd(), 'templates', 'docty_base.xlsx');
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(templatePath);

    // 1. Inject Global Drivers
    if (branches) {
        const [sheetName, cellName] = doctyDriverMap.branches.split('!');
        const sheet = workbook.getWorksheet(sheetName);
        if (sheet) {
            sheet.getCell(cellName).value = branches.initial !== undefined ? branches.initial : 5;
        }
    }

    // 2. Inject Services
    const rMap = doctyDriverMap.services;
    const revSheet = workbook.getWorksheet(rMap.sheet);
    if (revSheet && services && services.length > 0) {
        let rRowIdx = rMap.startRow;

        for (const service of services) {
            if (!service.active) continue;
            if (rRowIdx > rMap.maxRows) break;

            revSheet.getCell(`${rMap.columns.name}${rRowIdx}`).value = service.name;

            // Formula Injection
            if (service.unitType === 'per_day') {
                // e.g. =20*30*H7
                const baseFormula = `${service.unitsPerDay}*${service.workingDays}*H7`;
                revSheet.getCell(`${rMap.columns.baseUnits}${rRowIdx}`).value = { formula: baseFormula };
            } else {
                // e.g. =300*H7 (we assume fixed monthly scales per branch like unit formulas did)
                const baseFormula = `${service.unitsPerMonth || service.baseUnits}*H7`;
                revSheet.getCell(`${rMap.columns.baseUnits}${rRowIdx}`).value = { formula: baseFormula };
            }

            revSheet.getCell(`${rMap.columns.price}${rRowIdx}`).value = service.price;
            rRowIdx++;
        }

        // Clear remaining rows to prevent phantom calculations
        for (let i = rRowIdx; i <= rMap.maxRows; i++) {
            revSheet.getCell(`${rMap.columns.name}${i}`).value = null;
            revSheet.getCell(`${rMap.columns.baseUnits}${i}`).value = null;
            revSheet.getCell(`${rMap.columns.price}${i}`).value = null;
        }
    }

    // 3. Inject Expenses
    const eMap = doctyDriverMap.expenses;
    const expSheet = workbook.getWorksheet(eMap.sheet);
    if (expSheet && expenses && expenses.length > 0) {
        let eRowIdx = eMap.startRow;

        for (const expense of expenses) {
            if (!expense.active) continue;
            if (eRowIdx > eMap.maxRows) break;

            expSheet.getCell(`${eMap.columns.name}${eRowIdx}`).value = expense.name;
            expSheet.getCell(`${eMap.columns.monthlyCost}${eRowIdx}`).value = expense.monthlyCost;
            eRowIdx++;
        }

        // Clear remaining rows
        for (let i = eRowIdx; i <= eMap.maxRows; i++) {
            expSheet.getCell(`${eMap.columns.name}${i}`).value = null;
            expSheet.getCell(`${eMap.columns.monthlyCost}${i}`).value = null;
        }
    }

    // Note: We leave formulas exactly as they are. Excel will recalculate on open.

    // Return output as buffer for HTTP response
    return await workbook.xlsx.writeBuffer();
}

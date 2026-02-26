import ExcelJS from 'exceljs';
import path from 'path';
import { unitEconDriverMap } from './driverMap';

export async function generateUnitEconExcel(data) {
    const { monthlyMarketingSpend, roles, products } = data;

    // Load base template
    const templatePath = path.join(process.cwd(), 'templates', 'unit_economics_base.xlsx');
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(templatePath);

    // 1. Inject Roles (Salaries)
    const rMap = unitEconDriverMap.roles;
    const rolesSheet = workbook.getWorksheet(rMap.sheet);
    if (rolesSheet && roles && roles.length > 0) {
        let rRowIdx = rMap.startRow;

        for (const role of roles) {
            if (rRowIdx > rMap.maxRows) break;

            rolesSheet.getCell(`${rMap.columns.name}${rRowIdx}`).value = role.name;
            // Inject identical salary to min, max, avg so formulas (like Rate Card) that average them don't break
            rolesSheet.getCell(`${rMap.columns.minSalary}${rRowIdx}`).value = role.salary;
            rolesSheet.getCell(`${rMap.columns.maxSalary}${rRowIdx}`).value = role.salary;
            rolesSheet.getCell(`${rMap.columns.avgSalary}${rRowIdx}`).value = role.salary;

            rRowIdx++;
        }

        // Clear remaining roles to prevent phantom calculations
        for (let i = rRowIdx; i <= rMap.maxRows; i++) {
            rolesSheet.getCell(`${rMap.columns.name}${i}`).value = null;
            rolesSheet.getCell(`${rMap.columns.minSalary}${i}`).value = null;
            rolesSheet.getCell(`${rMap.columns.maxSalary}${i}`).value = null;
            rolesSheet.getCell(`${rMap.columns.avgSalary}${i}`).value = null;
        }
    }

    // 2. Inject Marketing Spend
    const mMap = unitEconDriverMap.marketing;
    const mktSheet = workbook.getWorksheet(mMap.sheet);
    if (mktSheet && monthlyMarketingSpend !== undefined) {
        // Since frontend only gives total spend, inject into the first channel (e.g. Google Ads)
        // and 0 out the rest so the total matches without breaking the formula structure.
        mktSheet.getCell(`${mMap.columns.spend}${mMap.startRow}`).value = monthlyMarketingSpend;

        for (let i = mMap.startRow + 1; i <= mMap.maxRows; i++) {
            mktSheet.getCell(`${mMap.columns.spend}${i}`).value = 0;
        }
    }

    // Note: The frontend uses highly collapsed inputs for products (just high-level metrics like CAC, LTV)
    // while the template derives these via complex workflows across 'Master Product Matrix', 
    // 'Product Costing', etc. To preserve mathematical integrity per user request, we DO NOT 
    // forcefully overwrite the computed metrics cells (like LTV or Sale Price). Instead, we 
    // rely on the template's own matrix computation. For full accuracy, the frontend would 
    // need to capture matrix-level variables (e.g. Hours per role per product).

    // Return output as buffer for HTTP response
    return await workbook.xlsx.writeBuffer();
}

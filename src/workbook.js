import ExcelJS from 'exceljs';
import { eraYear, matchText, SOURCE } from './source.js';

const RETAIL = '【小売電気事業者】';
const DISTRIBUTION = '【一般送配電事業者】';
const UNIT = 't-CO2/kWh';
const { Error: CellError, Formula, Merge } = ExcelJS.ValueType;

function cellText(cell) {
    const master = cell.master;
    return master.value == null ? '' : master.text.trim();
}

function rowLabels(row) {
    const labels = new Map();
    row.eachCell((cell, column) => {
        if (cell.type !== Merge && cellText(cell)) labels.set(matchText(cellText(cell)), column);
    });
    return labels;
}

function workbookError(file, detail) {
    return new Error(`Workbook for submission year ${file.submissionYear} (${file.revision ?? 'unversioned'}): ${detail}`);
}

function findSections(sheet, file) {
    const retail = [];
    const distribution = [];
    sheet.eachRow((row, number) => {
        const labels = rowLabels(row);
        if (labels.has(RETAIL)) retail.push(number);
        if (labels.has(DISTRIBUTION)) distribution.push(number);
    });
    if (retail.length !== 1 || distribution.length !== 1 || retail[0] >= distribution[0]) {
        throw workbookError(file, 'unrecognized layout; expected the retail and distribution supplier tables.');
    }
    return { retail: retail[0], distribution: distribution[0] };
}

function readFiscalYears(sheet, end, file) {
    const notes = [];
    for (let number = 1; number < end; number++) notes.push(...rowLabels(sheet.getRow(number)).keys());
    const text = notes.join('\n');
    const base = /電気事業者別排出係数[^]*?[-‐–—−]\s*(令和|平成|R|H)\.?\s*(元|\d+)\s*年度実績/u.exec(text);
    const menu = /メニュー別(?:排出)?係数は\s*(令和|平成)\s*(元|\d+)\s*年度実績/u.exec(text);
    const baseYear = base && eraYear(base[1], base[2]);
    const menuYear = menu && eraYear(menu[1], menu[2]);
    if (!baseYear || !menuYear || baseYear > menuYear || menuYear >= file.submissionYear) {
        throw workbookError(file, 'unrecognized performance fiscal year in the title or menu note.');
    }
    return { baseYear, menuYear };
}

function matchesUnit(row, column) {
    return matchText(cellText(row.getCell(column))) === `(${UNIT.toUpperCase()})`;
}

function readColumns(sheet, start, end, retail, file) {
    const codeLabel = retail ? '登録番号' : '番号';
    const table = retail ? 'retail' : 'distribution';
    for (let number = start + 1; number < end; number++) {
        const row = sheet.getRow(number);
        const labels = rowLabels(row);
        const code = labels.get(codeLabel);
        const name = labels.get('電気事業者名');
        if (!code || !name) continue;

        let basic = labels.get('基礎排出係数');
        const adjustedLabel = labels.get('調整後排出係数');
        if (!adjustedLabel) break;
        let menu = labels.get('メニュー名');
        const mergedAdjusted = row.getCell(adjustedLabel + 1).master === row.getCell(adjustedLabel);
        let units = number + 1;
        while (units < end && !rowLabels(sheet.getRow(units)).size) units++;
        if (units >= end) break;
        const unitRow = sheet.getRow(units);
        const mergedUnit = unitRow.getCell(adjustedLabel + 1).master === unitRow.getCell(adjustedLabel);

        // The 2023 rev4 distribution table omits the heading and unit over its basic values.
        const omittedBasic = !retail && file.submissionYear === 2023 && file.revision === 'rev4'
            && !basic && !menu && mergedAdjusted && adjustedLabel === name + 2
            && !cellText(row.getCell(name + 1)) && !cellText(unitRow.getCell(name + 1));
        if (omittedBasic) basic = name + 1;

        // The 2024 rev10 distribution table keeps values to the right of its unmerged adjusted heading.
        const offsetAdjusted = !retail && file.submissionYear === 2024 && file.revision === 'rev10'
            && basic === adjustedLabel - 1 && !menu && !mergedAdjusted && !mergedUnit
            && !cellText(row.getCell(adjustedLabel + 1)) && !cellText(unitRow.getCell(adjustedLabel + 1));
        if (!basic || (!omittedBasic && !matchesUnit(unitRow, basic)) || !matchesUnit(unitRow, adjustedLabel)
            || mergedAdjusted !== mergedUnit || (mergedAdjusted && menu)) break;

        const adjusted = adjustedLabel + Number(mergedAdjusted || offsetAdjusted);
        if (retail && mergedAdjusted) menu = adjustedLabel;
        if (retail && !menu) break;
        return {
            first: units + 1, code, name, basic, adjusted, menu,
            supplierBasic: retail && mergedAdjusted,
            emptyColumn: !retail && adjusted !== adjustedLabel ? adjustedLabel : null,
        };
    }
    throw workbookError(file, `unrecognized ${table} headers or factor units.`);
}

function readFactor(cell, file) {
    const master = cell.master;
    const value = master.value;
    if (value == null) return null;
    // ExcelJS's formula value object drops falsy results. The result getter preserves zero.
    if (master.type === Formula && Number.isFinite(master.result)) return master.result;
    if (typeof value === 'number' && Number.isFinite(value)) return value;

    const text = matchText(cellText(master));
    if (master.type !== CellError && master.type !== Formula) {
        if (!text || /^[-‐‑‒–—―−]+$/u.test(text)) return null;
        const number = /^[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:E[+-]?\d+)?(?=\s*※?$)/u.exec(text);
        if (number && Number.isFinite(Number(number[0]))) return Number(number[0]);
    }
    throw workbookError(file, `unrecognized factor value at cell ${cell.address}.`);
}

function readTable(sheet, start, end, retail, file, { baseYear, menuYear }) {
    const columns = readColumns(sheet, start, end, retail, file);
    const records = [];
    const keys = new Set();
    for (let number = columns.first; number < end; number++) {
        const row = sheet.getRow(number);
        const codeCell = row.getCell(columns.code);
        const code = cellText(codeCell);
        const supplierName = cellText(row.getCell(columns.name));
        const basic = row.getCell(columns.basic);
        const adjusted = row.getCell(columns.adjusted);
        const menuName = columns.menu ? cellText(row.getCell(columns.menu)) || null : null;
        if (!retail && !code) {
            if (supplierName === '代替値' || rowLabels(row).has('特定排出者が調達した非化石証書利用に係る情報')) break;
            if ([...rowLabels(row).keys()].some((label) => label.startsWith(`${DISTRIBUTION}の係数は`))) continue;
        }
        if (!code && !supplierName && !menuName && !cellText(basic) && !cellText(adjusted)) continue;
        const validCode = (retail ? /^[A-Z]\d{4,}$/ : /^\d+$/).test(matchText(code));
        if (!validCode || !supplierName || (columns.emptyColumn && cellText(row.getCell(columns.emptyColumn)))) {
            throw workbookError(file, `unrecognized supplier row at row ${number}.`);
        }

        const supplierCode = retail ? code : null;
        const menuFiscalYear = menuName && !/^\(参考(?:値)?\)/u.test(matchText(menuName)) ? menuYear : baseYear;
        function add(factorType, cell, menu, performanceFiscalYear) {
            const key = JSON.stringify([supplierCode ?? supplierName, menu, factorType]);
            if (keys.has(key)) throw workbookError(file, `duplicate supplier and menu factor at row ${number}.`);
            keys.add(key);
            records.push({ ...file, performanceFiscalYear, supplierCode, supplierName, menuName: menu,
                factorType, factor: readFactor(cell, file), unit: UNIT, source: SOURCE });
        }

        if (!columns.supplierBasic) add('basic', basic, menuName, menuFiscalYear);
        else if (codeCell.master.row === number) add('basic', basic, null, baseYear);
        else if (basic.master.row === number && cellText(basic)) {
            throw workbookError(file, `unexpected second supplier-wide basic factor at row ${number}.`);
        }
        add('adjusted', adjusted, menuName, menuFiscalYear);
    }
    if (!records.length) throw workbookError(file, `no supplier rows in the ${retail ? 'retail' : 'distribution'} table.`);
    return records;
}

export async function parseWorkbook(bytes, file) {
    const workbook = new ExcelJS.Workbook();
    try {
        await workbook.xlsx.load(bytes);
    } catch {
        throw workbookError(file, 'unable to read the published XLSX file.');
    }
    const sheets = workbook.worksheets.filter((sheet) => sheet.state === 'visible');
    if (sheets.length !== 1) throw workbookError(file, 'unrecognized layout; expected one visible worksheet.');
    const [sheet] = sheets;
    const { retail, distribution } = findSections(sheet, file);
    const years = readFiscalYears(sheet, retail, file);
    return [
        ...readTable(sheet, retail, distribution, true, file, years),
        ...readTable(sheet, distribution, sheet.rowCount + 1, false, file, years),
    ];
}

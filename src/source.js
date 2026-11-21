import { load } from 'cheerio';

export const INDEX_URL = 'https://policies.env.go.jp/earth/ghg-santeikohyo/calc.html';
export const SOURCE = '出典：環境省・経済産業省「電気事業者別排出係数」。加工：jp-electricity-emission-factors';

const DOWNLOAD_DIR = '/earth/ghg-santeikohyo/files/calc/';
const FILENAME = /^(r|h)(\d{2,4})(?:_denki)?_coefficient(?:_rev(\d+))?\.xlsx$/i;
const FACTOR_TYPES = ['basic', 'adjusted'];
const CORPORATE_DESIGNATION = /株式会社|有限会社|合同会社|合資会社|合名会社|\(\s*[株有同資名]\s*\)/gu;
const MAX_SUPPLIER_SUGGESTIONS = 5;

export function matchText(value) {
    return value.normalize('NFKC').trim().toUpperCase();
}

function matchSupplierName(value) {
    return matchText(value).replace(CORPORATE_DESIGNATION, (designation, offset, name) => (
        offset === 0 || offset + designation.length === name.length ? '' : designation
    )).trim();
}

export function eraYear(era, value) {
    const year = value === '元' ? 1 : Number(value);
    if (!Number.isSafeInteger(year) || year < 1) return null;
    if (era === '令和' || era.toUpperCase() === 'R') return 2018 + year;
    if ((era === '平成' || era.toUpperCase() === 'H') && year <= 31) return 1988 + year;
    return null;
}

export function discoverWorkbooks(html) {
    const $ = load(html);
    const section = $('#denki_list');
    if (section.length !== 1) throw new Error('Official index layout changed: the electricity supplier section is missing or repeated.');
    const candidates = new Map();

    for (const link of section.find('a[href]')) {
        const href = $(link).attr('href').trim();
        if (!/\.xlsx(?:[?#]|$)/i.test(href)) continue;

        const url = new URL(href, INDEX_URL);
        const filename = url.pathname.slice(DOWNLOAD_DIR.length);
        const fileMatch = FILENAME.exec(filename);
        if (url.origin !== new URL(INDEX_URL).origin || url.username || url.password
            || !url.pathname.startsWith(DOWNLOAD_DIR) || !fileMatch || url.search || url.hash) {
            throw new Error('Official index layout changed: unexpected electricity workbook URL.');
        }

        const label = matchText($(link).text());
        const heading = /^(令和|平成)\s*(元|\d+)\s*年(?:度)?\s*提出用/.exec(label);
        const submissionYear = eraYear(fileMatch[1], fileMatch[2]);
        if (!heading || !submissionYear || submissionYear !== eraYear(heading[1], heading[2])) {
            throw new Error('Official index layout changed: electricity workbook submission year does not match its link label.');
        }

        const revision = fileMatch[3] === undefined ? null : `rev${fileMatch[3]}`;
        const revisionOrder = Number(fileMatch[3] ?? 0);
        const current = candidates.get(submissionYear);
        if (current && revisionOrder === current.revisionOrder && current.sourceUrl !== url.href) {
            throw new Error(`Official index lists conflicting workbook links for submission year ${submissionYear}.`);
        }
        if (!current || revisionOrder > current.revisionOrder) {
            candidates.set(submissionYear, { submissionYear, sourceUrl: url.href, revision, revisionOrder });
        }
    }

    if (!candidates.size) throw new Error('Official index contains no electricity supplier XLSX links.');
    return Array.from(candidates.values(), ({ submissionYear, sourceUrl, revision }) => ({ submissionYear, sourceUrl, revision }))
        .sort((a, b) => b.submissionYear - a.submissionYear);
}

function inputList(input, key, accepts, description, transform = (value) => value) {
    const values = input[key];
    if (values === undefined) return [];
    if (!Array.isArray(values) || Array.from(values).some((value) => !accepts(value))) {
        throw new Error(`${key} must be an array of ${description}.`);
    }
    return [...new Set(values.map(transform))];
}

export function parseInput(input) {
    if (!input || typeof input !== 'object' || Array.isArray(input)) throw new Error('Input must be a JSON object.');
    const submissionYears = inputList(input, 'submissionYears',
        (year) => Number.isInteger(year) && year >= 1900 && year <= 9999, 'Gregorian years as integers');
    const supplierNames = inputList(input, 'supplierNames',
        (name) => typeof name === 'string' && Boolean(matchSupplierName(name)),
        'non-empty supplier names with more than a corporate designation', matchSupplierName);
    const supplierCodes = inputList(input, 'supplierCodes',
        (code) => typeof code === 'string' && /^[A-Z]\d{4,}$/.test(matchText(code)), 'retail registration codes such as A0002', matchText);
    const factorTypes = inputList(input, 'factorTypes', (type) => FACTOR_TYPES.includes(type), 'basic or adjusted strings');
    return { submissionYears, supplierNames, supplierCodes, factorTypes: factorTypes.length ? factorTypes : FACTOR_TYPES };
}

export function selectWorkbooks(files, years) {
    if (!years.length) return [files[0]];
    const byYear = new Map(files.map((file) => [file.submissionYear, file]));
    return years.map((year) => {
        if (!byYear.has(year)) {
            throw new Error(`No official XLSX for submission year ${year}. Available years: ${[...byYear.keys()].join(', ')}.`);
        }
        return byYear.get(year);
    });
}

export function filterRecords(records, { supplierNames, supplierCodes, factorTypes }) {
    return records.filter(({ supplierName, supplierCode, factorType }) => {
        if (!factorTypes.includes(factorType)) return false;
        if (supplierCodes.length && (supplierCode === null || !supplierCodes.includes(matchText(supplierCode)))) return false;
        if (!supplierNames.length) return true;
        const name = matchSupplierName(supplierName);
        return supplierNames.some((query) => name.includes(query));
    });
}

export function suggestSupplierNames(records, supplierNames) {
    if (!supplierNames.length) return [];
    const suggestions = new Map();
    for (const { supplierName } of records) {
        const name = matchSupplierName(supplierName);
        if (!name || suggestions.has(name)) continue;
        // A longer query can contain a published name even if it matched no record.
        if (supplierNames.some((query) => name.includes(query) || query.includes(name))) {
            suggestions.set(name, supplierName);
            if (suggestions.size === MAX_SUPPLIER_SUGGESTIONS) break;
        }
    }
    return [...suggestions.values()];
}

export function sanitize(message) {
    return String(message)
        .replace(/(?<![A-Za-z0-9])[A-Za-z]:[\\/][^\s'"`)]*/g, '<path>')
        .replace(/\/(?:home|Users|root|tmp|var|usr)\/[^\s'"`)]*/g, '<path>')
        .split(/\r?\n/, 1)[0];
}

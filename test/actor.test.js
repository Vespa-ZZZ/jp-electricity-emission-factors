import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import ExcelJS from 'exceljs';
import { runActor } from '../src/run.js';
import { discoverWorkbooks, filterRecords, INDEX_URL, parseInput, sanitize, suggestSupplierNames } from '../src/source.js';
import { parseWorkbook } from '../src/workbook.js';

const html = await readFile(new URL('./fixtures/calc.html', import.meta.url), 'utf8');
const [latest, , oldOffset, oldOmitted, oldMerged] = discoverWorkbooks(html);
const UNIT_LABEL = '(t-CO₂/kWh)';

// A compact workbook reproducing the published headers, merged cells and annual notes.
function fixtureWorkbook(file, { newHeading = '基礎排出係数', distributionLayout = 'separate' } = {}) {
    const modern = file.submissionYear >= 2025;
    const book = new ExcelJS.Workbook();
    const sheet = book.addWorksheet('係数一覧');
    const base = file.submissionYear - 2020;
    sheet.getCell('B2').value = `電気事業者別排出係数 －R${base}年度実績－`;
    sheet.getCell('B4').value = `メニュー別排出係数は令和${base + 1}年度実績の係数です。`;
    sheet.getCell('B6').value = '【小売電気事業者】';
    if (modern) {
        sheet.getRow(8).values = [null, '登録番号', '電気事業者名', 'メニュー名', newHeading, '調整後排出係数'];
        sheet.getRow(10).values = [null, null, null, null, UNIT_LABEL, UNIT_LABEL];
        sheet.getRow(11).values = [null, 'A0002', 'イーレックス(株)', null, '0.000422※', 0.000422];
        sheet.getRow(12).values = [null, 'A9999', 'テスト電力（株）', 'メニューＡ（残差）', { formula: '1-1', result: 0 }, '－'];
        sheet.getRow(13).values = [null, null, null, '（参考）事業者全体', 0.0001, null];
        sheet.mergeCells('B12:B13');
        sheet.mergeCells('C12:C13');
    } else {
        sheet.getRow(8).values = [null, '登録番号', '電気事業者名', newHeading, '調整後排出係数'];
        sheet.getRow(10).values = [null, null, null, UNIT_LABEL, UNIT_LABEL];
        sheet.mergeCells('E8:F8');
        sheet.mergeCells('E10:F10');
        sheet.getRow(11).values = [null, 'A9999', 'テスト電力（株）', 0.0004, 'メニューＡ（残差）', 0];
        sheet.getRow(12).values = [null, null, null, null, '(参考値)事業者全体', 0.0005];
        sheet.mergeCells('B11:B12');
        sheet.mergeCells('C11:C12');
        sheet.mergeCells('D11:D12');
    }

    sheet.getCell('B15').value = '【一般送配電事業者】';
    const omittedBasic = distributionLayout === 'omitted';
    const legacy = distributionLayout !== 'separate';
    sheet.getRow(16).values = [null, '番号', '電気事業者名', omittedBasic ? null : '基礎排出係数',
        legacy ? '調整後排出係数' : null, legacy ? null : '調整後排出係数'];
    sheet.getRow(17).values = [null, null, null, omittedBasic ? null : UNIT_LABEL,
        legacy ? UNIT_LABEL : null, legacy ? null : UNIT_LABEL];
    if (distributionLayout === 'merged' || omittedBasic) {
        sheet.mergeCells('E16:F16');
        sheet.mergeCells('E17:F17');
    }
    sheet.getRow(18).values = [null, 1, 'テスト送配電(株)', 0.0003, null, 0.0002];
    sheet.getRow(19).values = [null, null, '代替値', 0.0005];
    return book.xlsx.writeBuffer();
}

function harness() {
    const values = new Map();
    const rows = [];
    const sleeps = [];
    const warnings = [];
    const cache = {
        getValue: async (key) => values.get(key),
        setValue: async (key, value) => values.set(key, value),
    };
    const actor = {
        openKeyValueStore: async () => cache,
        pushData: async (batch) => rows.push(...batch),
    };
    const options = { actor, sleep: async (ms) => sleeps.push(ms), warn: (message) => warnings.push(message) };
    return { options, rows, sleeps, values, warnings };
}

test('discovers only the electricity XLSX files and chooses the highest numeric revision', () => {
    const withEarlierRevision = html.replace('r06_denki_coefficient_rev10.xlsx', 'r06_denki_coefficient_rev9.xlsx')
        .replace('令和６年提出用（Excel:198KB）</a>', '令和６年提出用（Excel）</a>'
            + '<a href="/earth/ghg-santeikohyo/files/calc/r06_denki_coefficient_rev10.xlsx">令和６年提出用</a>');
    assert.deepEqual(discoverWorkbooks(withEarlierRevision).map(({ submissionYear, revision }) => [submissionYear, revision]),
        [[2026, 'rev4'], [2025, 'rev4'], [2024, 'rev10'], [2023, 'rev4'], [2022, 'rev4']]);
    assert.throws(() => discoverWorkbooks(html.replace('令和８年提出用（Excel:120KB）', '令和９年提出用（Excel:120KB）')), /does not match/);
    assert.throws(() => discoverWorkbooks(html.replace('files/calc/r08_denki_coefficient_rev4.xlsx', 'https://example.org/r08_denki_coefficient_rev4.xlsx')), /unexpected.*URL/);
    assert.throws(() => discoverWorkbooks('<p>Unknown index</p>'), /index layout changed/);
});

test('validates lists and normalizes filters without changing output labels', () => {
    const parsed = parseInput({ submissionYears: [2026, 2026], supplierCodes: [' ａ０００２ '], factorTypes: [] });
    assert.deepEqual(parsed.submissionYears, [2026]);
    assert.deepEqual(parsed.supplierCodes, ['A0002']);
    assert.deepEqual(parsed.factorTypes, ['basic', 'adjusted']);
    assert.throws(() => parseInput({ submissionYears: ['2026'] }), /submissionYears/);
    assert.throws(() => parseInput({ supplierCodes: ['2'] }), /supplierCodes/);
    assert.throws(() => parseInput({ supplierNames: [' '] }), /supplierNames/);
    assert.throws(() => parseInput({ supplierNames: ['㈱'] }), /supplierNames/);
    assert.throws(() => parseInput({ factorTypes: ['other'] }), /factorTypes/);
});

test('matches partial supplier names across corporate designations and NFKC variants', () => {
    const supplier = { supplierName: '東京電力エナジーパートナー（株）', supplierCode: 'A0001', factorType: 'basic' };
    const distributor = { supplierName: '（有）ＡＢＣ送配電', supplierCode: null, factorType: 'basic' };
    const other = { supplierName: 'テスト株式会社電力', supplierCode: 'A0002', factorType: 'basic' };
    const records = [supplier, distributor, other];
    for (const query of ['電力エナジー', '東京電力エナジーパートナー',
        '東京電力エナジーパートナー株式会社', '㈱ 東京電力エナジーパートナー']) {
        assert.deepEqual(filterRecords(records, parseInput({ supplierNames: [query] })), [supplier]);
    }
    assert.deepEqual(filterRecords(records, parseInput({ supplierNames: ['イーレックス', 'ａｂｃ 有限会社'] })), [distributor]);
    assert.deepEqual(filterRecords(records, parseInput({ supplierNames: ['テスト電力'] })), []);
});

test('limits suggestions to five distinct published names despite repeated rows and spelling variants', () => {
    const names = ['(株)テスト電力Ａ', 'テスト電力A株式会社', 'テスト電力Ｂ', 'テスト電力Ｃ',
        'テスト電力Ｄ', 'テスト電力Ｅ', 'テスト電力Ｆ'];
    const records = names.flatMap((supplierName) => [{ supplierName }, { supplierName }]);
    const { supplierNames } = parseInput({ supplierNames: ['テスト電力'] });
    assert.deepEqual(suggestSupplierNames(records, supplierNames), [names[0], ...names.slice(2, 6)]);
});

test('reads shifted headers, inherited supplier cells, real zero, missing values and fiscal years', async () => {
    const rows = await parseWorkbook(await fixtureWorkbook(latest), latest);
    const { supplierName, factor, revision, sourceUrl, source, unit } = rows[0];
    assert.equal(supplierName, 'イーレックス(株)');
    assert.equal(factor, 0.000422);
    assert.equal(revision, 'rev4');
    assert.equal(sourceUrl, latest.sourceUrl);
    assert.match(source, /環境省・経済産業省.*加工.*jp-electricity-emission-factors/);
    assert.equal(unit, 't-CO2/kWh');
    assert.deepEqual(rows.filter((row) => row.supplierCode === 'A9999').map((row) => (
        [row.menuName, row.factorType, row.factor, row.performanceFiscalYear]
    )), [
        ['メニューＡ（残差）', 'basic', 0, 2025],
        ['メニューＡ（残差）', 'adjusted', null, 2025],
        ['（参考）事業者全体', 'basic', 0.0001, 2024],
        ['（参考）事業者全体', 'adjusted', null, 2024],
    ]);
    assert.deepEqual(rows.filter((row) => row.supplierCode === null).map((row) => row.factor), [0.0003, 0.0002]);
    assert.equal(rows.length, 8);
});

test('keeps legacy basic factors supplier-wide and handles older distribution headers', async () => {
    for (const [file, distributionLayout] of [[oldOffset, 'offset'], [oldOmitted, 'omitted'], [oldMerged, 'merged']]) {
        const rows = await parseWorkbook(await fixtureWorkbook(file, { distributionLayout }), file);
        assert.deepEqual(rows.map(({ menuName, factorType, factor, performanceFiscalYear }) => (
            [menuName, factorType, factor, performanceFiscalYear]
        )), [
            [null, 'basic', 0.0004, file.submissionYear - 2],
            ['メニューＡ（残差）', 'adjusted', 0, file.submissionYear - 1],
            ['(参考値)事業者全体', 'adjusted', 0.0005, file.submissionYear - 2],
            [null, 'basic', 0.0003, file.submissionYear - 2],
            [null, 'adjusted', 0.0002, file.submissionYear - 2],
        ]);
    }
});

test('rejects unknown headers and corrupt workbooks with a year-specific message', async () => {
    await assert.rejects(parseWorkbook(await fixtureWorkbook(latest, { newHeading: '未知の係数' }), latest),
        /2026.*unrecognized retail headers/);
    await assert.rejects(parseWorkbook(Buffer.from('not a workbook'), latest), /2026.*unable to read/);
    assert.equal(sanitize('Cannot read /tmp/local/input.xlsx\n    at internal stack'), 'Cannot read <path>');
});

test('requests only the latest year by default and reuses validated data on HTTP 304', async () => {
    const { options, rows, sleeps, values, warnings } = harness();
    const bytes = await fixtureWorkbook(latest);
    const urls = [];
    const modified = 'Wed, 19 Aug 2026 10:00:00 GMT';
    options.fetchImpl = async (url, { headers, redirect }) => {
        urls.push(url);
        assert.equal(redirect, 'manual');
        const responseHeaders = { ETag: '"fixture"', 'Last-Modified': modified };
        if (urls.length > 2) {
            assert.equal(headers['If-None-Match'], '"fixture"');
            assert.equal(headers['If-Modified-Since'], modified);
            return new Response(null, { status: 304 });
        }
        return new Response(url === INDEX_URL ? html : bytes, { headers: responseHeaders });
    };
    assert.equal(await runActor({}, options), 8);
    assert.equal(values.size, 2);
    assert.equal(await runActor({ supplierNames: ['株式会社テスト電'], supplierCodes: ['ａ９９９９'], factorTypes: ['adjusted'] }, options), 2);
    assert.deepEqual(urls, [INDEX_URL, latest.sourceUrl, INDEX_URL, latest.sourceUrl]);
    assert.deepEqual(sleeps, [2200, 2200]);
    assert.ok(rows.slice(-2).every((row) => row.supplierName === 'テスト電力（株）' && row.factorType === 'adjusted'));
    assert.deepEqual(warnings, []);
});

test('warns on zero rows and suggests names from the loaded workbooks when available', async () => {
    const bytes = await fixtureWorkbook(latest);
    for (const [input, suggestion] of [
        [{ supplierNames: ['テスト電力旧社名'] }, ' Possible supplier names: テスト電力（株）.'],
        [{ supplierNames: ['テスト電'], supplierCodes: ['A0002'] }, ' Possible supplier names: テスト電力（株）.'],
        [{ supplierNames: ['存在しない事業者'] }, ''],
        [{ supplierCodes: ['A9998'] }, ''],
    ]) {
        const { options, rows, warnings } = harness();
        const urls = [];
        options.fetchImpl = async (url) => {
            urls.push(url);
            return new Response(url === INDEX_URL ? html : bytes);
        };
        assert.equal(await runActor(input, options), 0);
        assert.deepEqual(rows, []);
        assert.deepEqual(warnings, [`No supplier factors matched the input filters.${suggestion}`]);
        assert.deepEqual(urls, [INDEX_URL, latest.sourceUrl]);
    }
});

test('backs off on transient failures and honors Retry-After before the next request', async () => {
    const { options, sleeps, warnings } = harness();
    const bytes = await fixtureWorkbook(latest);
    const urls = [];
    options.fetchImpl = async (url) => {
        urls.push(url);
        if (urls.length === 1) throw new TypeError('test failure');
        if (urls.length === 2) return new Response(null, { status: 429, headers: { 'Retry-After': '15' } });
        return new Response(url === INDEX_URL ? html : bytes);
    };
    assert.equal(await runActor({}, options), 8);
    assert.deepEqual(urls, [INDEX_URL, INDEX_URL, INDEX_URL, latest.sourceUrl]);
    assert.deepEqual(sleeps, [4400, 15_000, 2200]);
    assert.equal(warnings.length, 2);
});

test('fetches each requested year once and combines its matching factors', async () => {
    const { options, rows, sleeps } = harness();
    const currentBytes = await fixtureWorkbook(latest);
    const oldBytes = await fixtureWorkbook(oldOffset, { distributionLayout: 'offset' });
    const urls = [];
    options.fetchImpl = async (url) => {
        urls.push(url);
        if (url === INDEX_URL) return new Response(html);
        return new Response(url === latest.sourceUrl ? currentBytes : oldBytes);
    };
    const input = { submissionYears: [2024, 2026, 2024], supplierCodes: ['A9999'], factorTypes: ['basic'] };
    assert.equal(await runActor(input, options), 3);
    assert.deepEqual(urls, [INDEX_URL, oldOffset.sourceUrl, latest.sourceUrl]);
    assert.deepEqual(sleeps, [2200, 2200]);
    assert.deepEqual(rows.map((row) => [row.submissionYear, row.factor]), [[2024, 0.0004], [2026, 0], [2026, 0.0001]]);
});

test('stops at three attempts for 503 and never retries a forbidden response', async () => {
    for (const [status, expectedWaits] of [[503, [4400, 8800]], [403, []], [302, []]]) {
        const { options, rows, sleeps } = harness();
        options.fetchImpl = async () => new Response(null, { status });
        await assert.rejects(runActor({}, options), new RegExp(`HTTP ${status}`));
        assert.deepEqual(sleeps, expectedWaits);
        assert.deepEqual(rows, []);
    }
});

test('reports unavailable submission years without fetching any workbook', async () => {
    const { options, sleeps } = harness();
    options.fetchImpl = async (url) => {
        assert.equal(url, INDEX_URL);
        return new Response(html);
    };
    await assert.rejects(runActor({ submissionYears: [2026, 2021] }, options), /2021.*Available years: 2026, 2025, 2024, 2023, 2022/);
    assert.deepEqual(sleeps, []);
});

test('prechecks the dataset item budget and allows non-PPE output', async () => {
    const bytes = await fixtureWorkbook(latest);
    for (const [isPayPerEvent, budget] of [[true, 1], [true, 0], [false, 0]]) {
        const configureActor = (actor, records) => {
            actor.getChargingManager = () => ({
                getPricingInfo: () => ({ isPayPerEvent }),
                calculateMaxEventChargeCountWithinLimit(event) {
                    assert.equal(event, 'apify-default-dataset-item');
                    return budget - records.length;
                },
            });
        };
        const { options, rows } = harness();
        let summary;
        options.actor.setValue = async (_, value) => { summary = value; };
        configureActor(options.actor, rows);
        options.fetchImpl = async (url) => new Response(url === INDEX_URL ? html : bytes);
        const expected = isPayPerEvent ? budget : 8;
        assert.equal(await runActor({}, options), expected);
        assert.equal(rows.length, expected);
        assert.equal(summary?.stopReason, isPayPerEvent ? 'spendingLimit' : undefined);
    }
});

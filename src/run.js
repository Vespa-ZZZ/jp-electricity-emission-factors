import { setTimeout as delay } from 'node:timers/promises';
import { pushDataWithinLimit } from './charging.js';
import {
    discoverWorkbooks, filterRecords, INDEX_URL, parseInput, sanitize, selectWorkbooks, suggestSupplierNames,
} from './source.js';
import { parseWorkbook } from './workbook.js';

const REQUEST_INTERVAL_MS = 2200;
const MAX_ATTEMPTS = 3;
const DATASET_BATCH_SIZE = 500;
const CACHE_NAME = 'jp-electricity-emission-factors-cache';

function retryAfterMs(response) {
    const header = response?.headers.get('retry-after');
    if (!header) return 0;
    if (/^\d+$/.test(header)) return Number(header) * 1000;
    return Math.max(0, Date.parse(header) - Date.now()) || 0;
}

function makeLoader({ cache, fetchImpl, sleep, warn }) {
    let hasRequested = false;
    return async ({ url, key, accept, parse }) => {
        const cached = await cache.getValue(key);
        const headers = { Accept: accept, 'User-Agent': 'jp-electricity-emission-factors-actor/1.0' };
        if (cached?.url === url && Array.isArray(cached.data) && cached.data.length) {
            if (cached.etag) headers['If-None-Match'] = cached.etag;
            if (cached.lastModified) headers['If-Modified-Since'] = cached.lastModified;
        }

        let waitMs = REQUEST_INTERVAL_MS;
        for (let attempt = 1; attempt <= MAX_ATTEMPTS; attempt++) {
            if (hasRequested) await sleep(waitMs);
            hasRequested = true;
            let response;
            let bytes;
            let error;
            try {
                response = await fetchImpl(url, { headers, redirect: 'manual', signal: AbortSignal.timeout(30_000) });
                if (response.ok) bytes = Buffer.from(await response.arrayBuffer());
                else await response.body?.cancel().catch(() => {});
            } catch (cause) {
                const detail = cause?.cause?.code ?? cause?.message ?? 'unknown error';
                error = new Error(sanitize(`Network error fetching ${url}: ${detail}`));
            }

            if (!error && response.status === 304 && (headers['If-None-Match'] || headers['If-Modified-Since'])) {
                return cached.data;
            }
            if (!error && response.ok) {
                const data = await parse(bytes);
                const etag = response.headers.get('etag');
                const lastModified = response.headers.get('last-modified');
                if (etag || lastModified) await cache.setValue(key, { url, etag, lastModified, data });
                else if (cached) await cache.setValue(key, null);
                return data;
            }

            const status = response?.status;
            const retryable = !response || response.ok || status === 429 || (status >= 500 && status < 600);
            error ??= new Error(`Failed to fetch ${url} (HTTP ${status}).`);
            waitMs = Math.max(REQUEST_INTERVAL_MS * 2 ** attempt, retryAfterMs(response));
            if (!retryable || attempt === MAX_ATTEMPTS || waitMs > 2_147_483_647) throw error;
            warn(`${error.message} Retrying in ${waitMs} ms.`);
        }
    };
}

export async function runActor(input, { actor, fetchImpl = fetch, sleep = delay, warn = () => {} }) {
    const options = parseInput(input);
    const cache = await actor.openKeyValueStore(CACHE_NAME);
    const load = makeLoader({ cache, fetchImpl, sleep, warn });
    const files = await load({
        url: INDEX_URL, key: 'index-v1', accept: 'text/html',
        parse: (bytes) => discoverWorkbooks(bytes.toString('utf8')),
    });
    const records = [];
    for (const file of selectWorkbooks(files, options.submissionYears)) {
        const workbookRecords = await load({
            url: file.sourceUrl, key: `workbook-v1-${file.submissionYear}-${file.revision ?? 'original'}`,
            accept: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            parse: (bytes) => parseWorkbook(bytes, file),
        });
        records.push(...workbookRecords);
    }

    const rows = filterRecords(records, options);
    if (!rows.length) {
        const suggestions = suggestSupplierNames(records, options.supplierNames);
        const detail = suggestions.length ? ` Possible supplier names: ${suggestions.join(', ')}.` : '';
        warn(sanitize(`No supplier factors matched the input filters.${detail}`));
    }
    let pushed = 0;
    for (let i = 0; i < rows.length; i += DATASET_BATCH_SIZE) {
        const batch = rows.slice(i, i + DATASET_BATCH_SIZE);
        const result = await pushDataWithinLimit(actor, batch);
        if (result?.eventChargeLimitReached) {
            pushed += result.chargedCount;
            warn('Pay-per-event charge limit reached. Stopping dataset output.');
            await actor.setValue?.('RUN_SUMMARY', { pushed, stopReason: 'spendingLimit' });
            break;
        }
        pushed += batch.length;
    }
    return pushed;
}

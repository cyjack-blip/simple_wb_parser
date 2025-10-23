/**
 * WB парсер для Google Sheets + подробное логгирование.
 * Лог в лист "log" (буфер + авто-флаш) и в Logger.
 *
 * Запуск: WB_Run()
 * Настройки внутри WB_Run().
 */

// ========= НАСТРОЙКИ ЗАПУСКА =========

let exactMatchUrl, cardUrl;

try {
    const props = PropertiesService.getScriptProperties();
    exactMatchUrl = props.getProperty('EXACT_URL');
    cardUrl = props.getProperty('CARD_URL');
    if (!exactMatchUrl || !cardUrl) throw new Error('EXACT_URL или CARD_URL не найден.');
} catch (e) {
    Logger.log(e.message);
    throw e;
}

function WB_Run() {
    const cfg = {
        query: 'перчатки нитриловые', // поисковая фраза
        pages: 1,               // сколько страниц пагинации опрашивать
        pauseMs: 250,           // пауза между HTTP запросами, мс
        writeChunkSize: 200,    // размер блока записи строк в лист
        clearBefore: true,      // очищать листы exactmatch/card перед записью
        maxRunMs: 5 * 60 * 1000,// 5 минут
        log: {
            toSheet: true,        // писать лог в лист "log"
            toConsole: true,      // дублировать в Logger
            flushSize: 50         // флашить лог в лист каждые N записей
        }
    };
    WB_RunWithConfig(cfg);
}

// ========= ГЛОБАЛЬНЫЕ =========
var LOGGER = null;

// ========= ОСНОВА =========
function WB_RunWithConfig(cfg) {
    const started = Date.now();
    const ss = SpreadsheetApp.getActive();

    // init logger
    LOGGER = createLogger_(ss, cfg.log);
    const runId = LOGGER.runId;

    LOGGER.info('RUN_START', { runId, cfg: scrubCfgForLog_(cfg) });

    const shSearch = ensureSheet_(ss, 'exactmatch');
    const shCard = ensureSheet_(ss, 'card');

    if (cfg.clearBefore) {
        LOGGER.info('CLEAR_SHEETS', { sheets: ['exactmatch','card'] });
        shSearch.clearContents();
        shCard.clearContents();
    }

    const searchHeaders = [
        'id','brand','brandId','name','entity','supplier','supplierId',
        'pics','rating','reviewRating','feedbacks','subjectId','subjectParentId',
        'volume','totalQuantity','price_basic','price_product','price_total',
        'colors','sizesCount','optionId_first','wh','time1','time2','dtype','dist',
        'root','promoTextCard','promoTextCat'
    ];
    const cardHeaders = [
        'id','brand','brandId','name','entity','supplier','supplierId',
        'pics','rating','reviewRating','feedbacks','subjectId','subjectParentId',
        'totalQuantity','weight','price_basic','price_product','price_total',
        'colors','promotions','promotions_count','wh','time1','time2','dtype','dist'
    ];
    writeHeadersOnce_(shSearch, searchHeaders);
    writeHeadersOnce_(shCard, cardHeaders);

    const ids = [];
    let searchBuffer = [];
    const stat = {
        pagesTried: 0, pagesOk: 0,
        productsFound: 0, ids: 0,
        cardRequests: 0, cardOk: 0, cardRows: 0,
        writes: { exact: 0, card: 0, log: 0 }
    };

    // -------- Часть 1. Поиск --------
    for (let page = 1; page <= cfg.pages; page++) {
        if (Date.now() - started > cfg.maxRunMs) {
            LOGGER.warn('TIME_LIMIT_REACHED_SEARCH', { pagePlanned: page, maxRunMs: cfg.maxRunMs });
            break;
        }
        stat.pagesTried++;
        const url = buildExactMatchUrl_(cfg.query, 100, page);
        LOGGER.info('FETCH_SEARCH_PAGE', { page, qs: qsOnly_(url) });

        const json = fetchJson_(url);
        Utilities.sleep(cfg.pauseMs);
        LOGGER.info('SLEEP', { pauseMs: cfg.pauseMs });

        if (!json || !json.data || !Array.isArray(json.data.products)) {
            LOGGER.warn('SEARCH_PAGE_EMPTY_OR_INVALID', { page });
            continue;
        }
        stat.pagesOk++;
        const prods = json.data.products;
        LOGGER.info('SEARCH_PAGE_OK', { page, count: prods.length });

        for (const p of prods) {
            ids.push(p.id);
            stat.ids++;
            stat.productsFound++;
            searchBuffer.push(mapExactRow_(p));
            if (searchBuffer.length >= cfg.writeChunkSize) {
                appendRows_(shSearch, searchBuffer);
                stat.writes.exact += searchBuffer.length;
                LOGGER.info('WRITE_CHUNK_SEARCH', { rows: searchBuffer.length, sheet: 'exactmatch' });
                searchBuffer = [];
            }
        }
    }
    if (searchBuffer.length) {
        appendRows_(shSearch, searchBuffer);
        stat.writes.exact += searchBuffer.length;
        LOGGER.info('WRITE_REST_SEARCH', { rows: searchBuffer.length, sheet: 'exactmatch' });
    }

    LOGGER.info('SEARCH_SUMMARY', {
        pagesTried: stat.pagesTried, pagesOk: stat.pagesOk,
        productsFound: stat.productsFound, idsCollected: stat.ids
    });

    // -------- Часть 2. Карточки --------
    let cardBuffer = [];
    for (const id of ids) {
        if (Date.now() - started > cfg.maxRunMs) {
            LOGGER.warn('TIME_LIMIT_REACHED_CARD', { processed: stat.cardRequests, maxRunMs: cfg.maxRunMs });
            break;
        }
        stat.cardRequests++;
        const url = buildCardUrl_(id);
        LOGGER.info('FETCH_CARD', { id, qs: qsOnly_(url) });

        const json = fetchJson_(url);
        Utilities.sleep(cfg.pauseMs);
        LOGGER.info('SLEEP', { pauseMs: cfg.pauseMs });

        if (!json || !json.data || !Array.isArray(json.data.products)) {
            LOGGER.warn('CARD_EMPTY_OR_INVALID', { id });
            continue;
        }
        stat.cardOk++;
        for (const p of json.data.products) {
            cardBuffer.push(mapCardRow_(p));
            stat.cardRows++;
            if (cardBuffer.length >= cfg.writeChunkSize) {
                appendRows_(shCard, cardBuffer);
                stat.writes.card += cardBuffer.length;
                LOGGER.info('WRITE_CHUNK_CARD', { rows: cardBuffer.length, sheet: 'card' });
                cardBuffer = [];
            }
        }
    }
    if (cardBuffer.length) {
        appendRows_(shCard, cardBuffer);
        stat.writes.card += cardBuffer.length;
        LOGGER.info('WRITE_REST_CARD', { rows: cardBuffer.length, sheet: 'card' });
    }

    // -------- Завершение --------
    LOGGER.info('RUN_END', {
        durationMs: Date.now() - started,
        stats: stat
    });
    LOGGER.flush(true); // финальный флаш
}

// ========= МАППИНГ СТРОК =========
function mapExactRow_(p) {
    const firstSize = (p.sizes && p.sizes[0]) || {};
    const price = firstSize.price || {};
    const colors = Array.isArray(p.colors) ? p.colors.map(c => c.name).join(', ') : '';
    return [
        safe(p.id), safe(p.brand), safe(p.brandId), safe(p.name), safe(p.entity),
        safe(p.supplier), safe(p.supplierId), safe(p.pics), safe(p.rating),
        safe(p.reviewRating ?? p.nmReviewRating), safe(p.feedbacks ?? p.nmFeedbacks),
        safe(p.subjectId), safe(p.subjectParentId), safe(p.volume),
        safe(p.totalQuantity), safe(price.basic), safe(price.product), safe(price.total),
        colors, safe((p.sizes || []).length), safe(firstSize.optionId),
        safe(p.wh), safe(p.time1), safe(p.time2), safe(p.dtype), safe(p.dist),
        safe(p.root), safe(p.promoTextCard), safe(p.promoTextCat)
    ];
}

function mapCardRow_(p) {
    const firstSize = (p.sizes && p.sizes[0]) || {};
    const price = firstSize.price || {};
    const colors = Array.isArray(p.colors) ? p.colors.map(c => c.name).join(', ') : '';
    const promotions = Array.isArray(p.promotions) ? p.promotions.join(',') : '';
    return [
        safe(p.id), safe(p.brand), safe(p.brandId), safe(p.name), safe(p.entity),
        safe(p.supplier), safe(p.supplierId), safe(p.pics), safe(p.rating),
        safe(p.reviewRating ?? p.nmReviewRating), safe(p.feedbacks ?? p.nmFeedbacks),
        safe(p.subjectId), safe(p.subjectParentId), safe(p.totalQuantity),
        safe(p.weight), safe(price.basic), safe(price.product), safe(price.total),
        colors, promotions, Array.isArray(p.promotions) ? p.promotions.length : '',
        safe(p.wh), safe(p.time1), safe(p.time2), safe(p.dtype), safe(p.dist)
    ];
}

// ========= URL СБОРКА =========
function buildExactMatchUrl_(query, limit, page) {
    const base = exactMatchUrl;
    const params = [
        'query=' + encodeURIComponent(query),
        'curr=rub',
        'dest=-1257786',
        'resultset=catalog',
        'sort=popular',
        'suppressSpellcheck=false',
        'limit=' + Number(limit || 100),
        'page=' + Number(page || 1)
    ];
    return base + '?' + params.join('&');
}

function buildCardUrl_(nm) {
    const base = cardUrl;
    const params = [
        'appType=1',
        'curr=rub',
        'dest=12358268',
        'hide_dtype=11',
        'ab_testing=false',
        'nm=' + encodeURIComponent(nm)
    ];
    return base + '?' + params.join('&');
}

// ========= HTTP JSON + ЛОГ =========
function fetchJson_(url) {
    const t0 = Date.now();
    try {
        const res = UrlFetchApp.fetch(url, {
            method: 'get',
            muteHttpExceptions: true,
            headers: { 'User-Agent': 'Mozilla/5.0 (AppsScript)' }
        });
        const ms = Date.now() - t0;
        const code = res.getResponseCode();
        const txt = res.getContentText('utf-8');
        LOGGER && LOGGER.info('HTTP_RESPONSE', {
            qs: qsOnly_(url), code, ms, bytes: txt ? txt.length : 0
        });
        if (code !== 200) return null;
        return JSON.parse(txt);
    } catch (e) {
        LOGGER && LOGGER.error('HTTP_ERROR', { qs: qsOnly_(url), error: String(e) });
        return null;
    }
}


// ========= SHEETS УТИЛИТЫ =========
function ensureSheet_(ss, name) {
    const s = ss.getSheetByName(name) || ss.insertSheet(name);
    LOGGER && LOGGER.info('ENSURE_SHEET', { name });
    return s;
}

function writeHeadersOnce_(sheet, headers) {
    const range = sheet.getRange(1, 1, 1, headers.length);
    const values = range.getValues();
    const hasHeaders = values[0].some(v => v !== '');
    if (!hasHeaders) {
        range.setValues([headers]);
        LOGGER && LOGGER.info('WRITE_HEADERS', { sheet: sheet.getName(), columns: headers.length });
    }
}

function appendRows_(sheet, rows) {
    if (!rows.length) return;
    const startRow = sheet.getLastRow() + 1;
    const startCol = 1;
    const width = rows[0].length;
    const range = sheet.getRange(startRow, startCol, rows.length, width);
    range.setValues(rows);
    LOGGER && LOGGER.info('APPEND_ROWS', {
        sheet: sheet.getName(), rows: rows.length, cols: width, startRow
    });
}

function safe(v) {
    if (v === null || v === undefined) return '';
    if (Array.isArray(v) || typeof v === 'object') return JSON.stringify(v);
    return v;
}

// ========= ЛОГГЕР =========
function createLogger_(ss, opts) {
    const cfg = Object.assign({ toSheet: true, toConsole: true, flushSize: 50 }, opts || {});
    const sheet = cfg.toSheet ? (ss.getSheetByName('log') || ss.insertSheet('log')) : null;
    if (sheet && sheet.getLastRow() === 0) {
        sheet.getRange(1,1,1,6).setValues([['timestamp','runId','level','event','message','ctx']]);
    }
    const tz = Session.getScriptTimeZone() || 'GMT';
    const runId = 'run-' + Utilities.formatDate(new Date(), tz, 'yyyyMMdd-HHmmss');

    const state = { buffer: [], line: sheet ? sheet.getLastRow() : 0 };

    function nowStr_() { return Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss.SSS'); }

    function push_(level, event, payload) {
        const ts = nowStr_();
        const msg = (payload && payload.message) ? String(payload.message) : '';
        const ctx = payload ? JSON.stringify(payload) : '';
        if (cfg.toConsole) Logger.log(`[${level}] ${event} | ${msg} | ${ctx}`);
        if (cfg.toSheet && sheet) {
            state.buffer.push([ts, runId, level, event, msg, ctx]);
            if (state.buffer.length >= cfg.flushSize) flush_(false);
        }
    }

    function flush_(force) {
        if (!cfg.toSheet || !sheet) return;
        if (!state.buffer.length) return;
        const rows = state.buffer.splice(0, state.buffer.length);
        const startRow = sheet.getLastRow() + 1;
        sheet.getRange(startRow, 1, rows.length, 6).setValues(rows);
        state.line += rows.length;
    }

    return {
        runId: runId,
        info: function(event, payload) { push_('INFO', event, payload); },
        warn: function(event, payload) { push_('WARN', event, payload); },
        error: function(event, payload) { push_('ERROR', event, payload); },
        flush: function(force) { flush_(force); }
    };
}

// убрать "тяжелые" поля из конфига перед логом
function scrubCfgForLog_(cfg) {
    const c = JSON.parse(JSON.stringify(cfg));
    // ничего критичного, просто лаконичнее
    return c;
}

function qsOnly_(url) {
    var i = url.indexOf('?');
    return i >= 0 ? url.substring(i) : '';
}

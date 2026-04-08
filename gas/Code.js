/**
 * Entry point for time-driven trigger / manual run.
 */
function runStocksUpdate() {
  const cfg = getConfig_();
  if (cfg.debug) {
    Logger.log('[runStocksUpdate] start %s', new Date().toISOString());
  }
  updateStocksAeBr_(cfg);
  if (cfg.debug) {
    Logger.log('[runStocksUpdate] done  %s', new Date().toISOString());
  }
}

/**
 * Quick network / DNS diagnostics from Apps Script runtime.
 * Run manually and inspect logs in Executions.
 */
function runNetworkDiag() {
  const urls = [
    'https://www.google.com/generate_204',
    'https://example.com/',
    'https://api.ipify.org?format=json',
    // Stats service is used for warehouse leftovers report (/api/v1/supplier/stocks)
    'https://statistics-api.wildberries.ru/ping',
    'https://statistics-api.wildberries.ru/api/v1/supplier/stocks?dateFrom=2019-06-20',
  ];
  Logger.log('[net] diag start %s', new Date().toISOString());
  for (const url of urls) {
    const r = tryFetch_(url, { timeout: 15000, muteHttpExceptions: true });
    Logger.log('[net] %s -> ok=%s code=%s err=%s', url, r.ok, r.code, r.err || '');
  }
  Logger.log('[net] diag done %s', new Date().toISOString());
}

/**
 * "Last chance" обход DNS WB:
 * 1) Берём A-записи через DNS-over-HTTPS (dns.google).
 * 2) Пробуем ходить по IP, подставляя Host header и отключая проверку TLS.
 *
 * Важно: это хак. Может не работать из-за SNI/маршрутизации/CDN.
 */
function runWbLastChanceIpDiag() {
  const cfg = getConfig_();
  const ss = SpreadsheetApp.getActive();
  const tokens = loadWbTokens_(ss, cfg);
  Logger.log('[wb-ip] diag start %s tokensFound=%s', new Date().toISOString(), tokens.length);
  if (!tokens.length) {
    Logger.log('[wb-ip] no tokens found; will still test connectivity without Authorization');
  }

  const domains = [
    'statistics-api.wildberries.ru'
  ];

  for (const domain of domains) {
    const ips = resolveAOverDoh_(domain);
    Logger.log('[wb-ip] %s A=%s', domain, JSON.stringify(ips));
    for (const ip of ips) {
      // Try ping-ish endpoint first (may 404 but should connect).
      const url1 = 'https://' + ip + '/ping';
      const r1 = tryFetch_(url1, {
        method: 'get',
        headers: { Host: domain },
        validateHttpsCertificates: false,
        muteHttpExceptions: true,
        followRedirects: true,
        timeout: 15000
      });
      Logger.log('[wb-ip] https://%s/ping Host=%s -> ok=%s code=%s err=%s', ip, domain, r1.ok, r1.code, r1.err || '');

      // Try the stocks endpoint (likely needs auth).
      const url2 = 'https://' + ip + '/api/v3/stocks?skip=0&take=1';
      const headers = { Host: domain };
      if (tokens[0]) headers.Authorization = tokens[0];
      const r2 = tryFetch_(url2, {
        method: 'get',
        headers,
        validateHttpsCertificates: false,
        muteHttpExceptions: true,
        followRedirects: true,
        timeout: 20000
      });
      Logger.log('[wb-ip] https://%s/api/v3/stocks Host=%s -> ok=%s code=%s err=%s', ip, domain, r2.ok, r2.code, r2.err || '');
    }
  }

  Logger.log('[wb-ip] diag done %s', new Date().toISOString());
}

/**
 * Updates ONLY AE:BR on sheet "Анализ1".
 *
 * Layout expected:
 * - Row 1 (AE:BR): totals by warehouse (will be overwritten)
 * - Row 2 (AE:BR): warehouse names (will be overwritten)
 * - Row 3..: product rows. nmId is in column B.
 */
function updateStocksAeBr_(cfg) {
  const t0 = Date.now();
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(cfg.analysisSheetName);
  if (!sheet) throw new Error('Sheet not found: ' + cfg.analysisSheetName);

  const lastRow = sheet.getLastRow();
  if (cfg.debug) {
    Logger.log('[stocks] sheet=%s lastRow=%s dataStartRow=%s nmIdCol=%s stocksStartCol=%s maxWarehouses=%s maxRowsPerRun=%s',
      cfg.analysisSheetName, lastRow, cfg.dataStartRow, cfg.nmIdCol, cfg.stocksStartCol, cfg.maxWarehouses, cfg.maxRowsPerRun);
  }
  if (lastRow < cfg.dataStartRow) return;

  let nmIdCol = cfg.nmIdCol;
  if (cfg.nmIdColAuto) {
    nmIdCol = detectNmIdColumn_(sheet, cfg, lastRow);
    if (cfg.debug) Logger.log('[stocks] nmIdCol auto-detected -> %s', nmIdCol);
  }

  const nmIdRange = sheet.getRange(cfg.dataStartRow, nmIdCol, lastRow - cfg.dataStartRow + 1, 1);
  const nmIdsRaw = nmIdRange.getValues().map(r => r[0]);
  if (cfg.debug) {
    const sampleN = Math.min(20, nmIdsRaw.length);
    const sample = [];
    for (let i = 0; i < sampleN; i++) {
      const v = nmIdsRaw[i];
      sample.push({ i, row: cfg.dataStartRow + i, t: typeof v, v: v });
    }
    Logger.log('[stocks] nmId sample col=%s (first %s): %s', nmIdCol, sampleN, JSON.stringify(sample));
  }

  const rowInfos = [];
  for (let i = 0; i < nmIdsRaw.length; i++) {
    const v = nmIdsRaw[i];
    const nmId = typeof v === 'number'
      ? Math.trunc(v)
      : parseInt(String(v || '').replace(/\u00A0/g, ' ').trim(), 10); // handle NBSP
    if (!nmId || !Number.isFinite(nmId)) continue;
    rowInfos.push({ row: cfg.dataStartRow + i, nmId });
  }
  if (cfg.debug) {
    Logger.log('[stocks] nmIdsRaw=%s validRowInfos=%s firstValid=%s lastValid=%s',
      nmIdsRaw.length,
      rowInfos.length,
      rowInfos.length ? JSON.stringify(rowInfos[0]) : 'null',
      rowInfos.length ? JSON.stringify(rowInfos[rowInfos.length - 1]) : 'null'
    );
  }
  if (rowInfos.length === 0) {
    throw new Error(
      'No valid nmId found. Check cfg.nmIdCol / sheet layout. ' +
      'Current nmIdCol=' + nmIdCol + ', dataStartRow=' + cfg.dataStartRow +
      '. See log line "[stocks] nmId sample".'
    );
  }

  const props = PropertiesService.getDocumentProperties();
  const checkpointKey = 'stocks_checkpoint_row';
  const checkpointRow = parseInt(props.getProperty(checkpointKey) || '', 10);
  if (cfg.debug) {
    Logger.log('[stocks] checkpointRow=%s', checkpointRow || null);
  }

  const startIdx = (checkpointRow && Number.isFinite(checkpointRow))
    ? Math.max(0, rowInfos.findIndex(x => x.row >= checkpointRow))
    : 0;

  const batch = rowInfos.slice(startIdx, startIdx + cfg.maxRowsPerRun);
  if (cfg.debug) {
    Logger.log('[stocks] startIdx=%s batchSize=%s batchFirst=%s batchLast=%s',
      startIdx,
      batch.length,
      batch.length ? JSON.stringify(batch[0]) : 'null',
      batch.length ? JSON.stringify(batch[batch.length - 1]) : 'null'
    );
  }
  if (batch.length === 0) {
    props.deleteProperty(checkpointKey);
    return;
  }

  const tokenValues = loadWbTokens_(ss, cfg);
  if (cfg.debug) {
    Logger.log('[stocks] tokensFound=%s variablesSheet=%s tokenKeys=%s',
      tokenValues.length, cfg.variablesSheetName, JSON.stringify(cfg.tokenKeys));
  }
  if (tokenValues.length === 0) throw new Error('No WB tokens found on sheet: ' + cfg.variablesSheetName);

  const stocks = fetchStocksByNmId_(tokenValues, cfg);
  if (cfg.debug) {
    Logger.log('[stocks] fetched: byNmId=%s byWarehouse=%s',
      stocks.byNmId ? stocks.byNmId.size : null,
      stocks.byWarehouse ? stocks.byWarehouse.size : null
    );
  }

  const warehousesSorted = computeWarehouseOrder_(stocks, cfg.maxWarehouses);
  const whIndex = new Map();
  warehousesSorted.forEach((w, idx) => whIndex.set(w, idx));
  if (cfg.debug) {
    Logger.log('[stocks] warehousesSorted=%s top5=%s',
      warehousesSorted.length,
      JSON.stringify(warehousesSorted.slice(0, 5))
    );
  }

  const dataWidth = cfg.maxWarehouses;
  const rowCount = batch.length;
  const values = Array.from({ length: rowCount }, () => Array.from({ length: dataWidth }, () => 0));

  for (let i = 0; i < batch.length; i++) {
    const nmId = batch[i].nmId;
    const items = stocks.byNmId.get(nmId);
    if (!items) continue;
    for (const it of items) {
      const idx = whIndex.get(it.wh);
      if (idx === undefined) continue;
      values[i][idx] += it.qty;
    }
  }

  const totals = Array.from({ length: dataWidth }, () => 0);
  for (const [nmId, items] of stocks.byNmId.entries()) {
    for (const it of items) {
      const idx = whIndex.get(it.wh);
      if (idx === undefined) continue;
      totals[idx] += it.qty;
    }
  }

  const namesRow = warehousesSorted.slice(0, dataWidth);
  // Pad headers to full width so setValues() matches AE:BR width even when warehouses < maxWarehouses.
  while (namesRow.length < dataWidth) namesRow.push('');

  // Write ONLY AE:BR.
  // - Headers are global (row 1 and 2).
  // - Values are for the batch rows only.
  const stocksStartCol = cfg.stocksStartCol;
  if (cfg.debug) {
    Logger.log('[stocks] write ranges: totals=row1 col=%s width=%s; names=row2 col=%s width=%s; values=row=%s..%s col=%s width=%s',
      stocksStartCol, dataWidth,
      stocksStartCol, dataWidth,
      batch[0].row, batch[0].row + rowCount - 1,
      stocksStartCol, dataWidth
    );
  }
  sheet.getRange(1, stocksStartCol, 1, dataWidth).setValues([totals]);
  sheet.getRange(2, stocksStartCol, 1, dataWidth).setValues([namesRow]);
  sheet.getRange(batch[0].row, stocksStartCol, rowCount, dataWidth).setValues(values);

  const nextRow = batch[batch.length - 1].row + 1;
  if (nextRow <= rowInfos[rowInfos.length - 1].row) {
    props.setProperty(checkpointKey, String(nextRow));
    if (cfg.debug) Logger.log('[stocks] checkpoint set -> %s', nextRow);
  } else {
    props.deleteProperty(checkpointKey);
    if (cfg.debug) Logger.log('[stocks] checkpoint cleared (done)');
  }

  if (cfg.debug) {
    Logger.log('[stocks] done in %sms', Date.now() - t0);
  }
}

function getConfig_() {
  return {
    debug: true,
    analysisSheetName: 'Анализ1',
    variablesSheetName: 'Переменные',

    // nmId: column B
    nmIdCol: 2,
    nmIdColAuto: true,
    nmIdSearchMaxCol: 30,
    nmIdDetectSampleRows: 60,
    nmIdMinDigits: 5,
    dataStartRow: 3,

    // AE..BR
    stocksStartCol: 31,
    maxWarehouses: 40,

    // speed/limits: update in chunks to stay under 360s
    maxRowsPerRun: 250,

    // WB tokens (prefer fixed cells for your sheet layout).
    // Example: H1 and H6 on sheet "Переменные".
    tokenCellsA1: ['H1', 'H6'],
    // Fallback (original behavior): search keys on "Переменные" (col A -> col B)
    tokenKeys: ['WB_TOKEN_1', 'WB_TOKEN_2'],

    // WB API (warehouse leftovers report)
    // docs: https://dev.wildberries.ru/en/openapi/reports (Warehouse /api/v1/supplier/stocks)
    // Note: marked Deprecated in docs, but returns exactly the fields we need: warehouseName + nmId + quantity.
    apiBases: ['https://statistics-api.wildberries.ru'],
    stocksPath: '/api/v1/supplier/stocks',
    stocksDateFrom: '2019-06-20',
    fetchTimeoutMs: 20000,
    fetchRetries: 3,
    fetchRetryBaseSleepMs: 750,
    // If set, stocks будут браться через прокси (Python/Cloud), потому что в GAS у WB DNS может не работать.
    // Пример: 'https://<your-host>/wb/stocks'
    wbProxyUrl: '',
    cacheSeconds: 600
  };
}

function detectNmIdColumn_(sheet, cfg, lastRow) {
  const maxCol = Math.max(1, cfg.nmIdSearchMaxCol || cfg.nmIdCol || 2);
  const sampleRows = Math.max(10, cfg.nmIdDetectSampleRows || 60);
  const rowCount = Math.min(sampleRows, Math.max(0, lastRow - cfg.dataStartRow + 1));
  if (rowCount <= 0) return cfg.nmIdCol;

  const range = sheet.getRange(cfg.dataStartRow, 1, rowCount, maxCol);
  const values = range.getValues();

  const minDigits = Math.max(1, cfg.nmIdMinDigits || 5);
  let bestCol = null;
  let bestScore = 0;
  let bestSample = null;

  for (let c = 0; c < maxCol; c++) {
    let score = 0;
    let first = null;
    for (let r = 0; r < values.length; r++) {
      const v = values[r][c];
      const n = typeof v === 'number'
        ? Math.trunc(v)
        : parseInt(String(v || '').replace(/\u00A0/g, ' ').trim(), 10);
      if (!n || !Number.isFinite(n)) continue;
      if (String(Math.abs(n)).length < minDigits) continue;
      score++;
      if (!first) first = { row: cfg.dataStartRow + r, v: v };
    }
    if (score > bestScore) {
      bestScore = score;
      bestCol = c + 1;
      bestSample = first;
    }
  }

  if (cfg.debug) {
    Logger.log('[stocks] nmId detect: scannedCols=1..%s scannedRows=%s bestCol=%s bestScore=%s bestSample=%s',
      maxCol, rowCount, bestCol, bestScore, bestSample ? JSON.stringify(bestSample) : 'null');
  }

  // Require at least a few hits, otherwise it's probably not nmId.
  if (!bestCol || bestScore < 3) return cfg.nmIdCol;
  return bestCol;
}

function loadWbTokens_(ss, cfg) {
  const sh = ss.getSheetByName(cfg.variablesSheetName);
  if (!sh) throw new Error('Sheet not found: ' + cfg.variablesSheetName);

  // 1) Fixed cells mode (e.g. H1 / H6).
  const cells = Array.isArray(cfg.tokenCellsA1) ? cfg.tokenCellsA1 : [];
  if (cells.length) {
    const tokens = [];
    for (const a1 of cells) {
      const v = sh.getRange(String(a1)).getValue();
      const t = String(v || '').trim();
      if (t) tokens.push(t);
    }
    if (cfg.debug) Logger.log('[stocks] tokens: mode=cells cells=%s tokensFound=%s', JSON.stringify(cells), tokens.length);
    if (tokens.length) return tokens;
  }

  // 2) Key->value table mode in A:B (original behavior).
  const lr = sh.getLastRow();
  if (lr < 1) return [];

  const range = sh.getRange(1, 1, lr, 2).getValues();
  const map = new Map();
  for (const [k, v] of range) {
    const key = String(k || '').trim();
    if (!key) continue;
    map.set(key, String(v || '').trim());
  }

  const tokens = [];
  for (const k of (cfg.tokenKeys || [])) {
    const t = map.get(k);
    if (t) tokens.push(t);
  }
  if (cfg.debug) Logger.log('[stocks] tokens: mode=kv keys=%s tokensFound=%s', JSON.stringify(cfg.tokenKeys || []), tokens.length);
  return tokens;
}

function fetchStocksByNmId_(tokens, cfg) {
  const cache = CacheService.getDocumentCache();
  const cacheKey = 'wb_stocks_v3_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, tokens.join('|')));
  const cached = cache.get(cacheKey);
  if (cached) {
    if (cfg.debug) Logger.log('[wb] cache hit key=%s bytes=%s', cacheKey, cached.length);
    const parsed = JSON.parse(cached);
    return reviveStocks_(parsed);
  }
  if (cfg.debug) Logger.log('[wb] cache miss key=%s', cacheKey);

  // Proxy mode (recommended if WB DNS is broken in Apps Script).
  if (cfg.wbProxyUrl) {
    const url = String(cfg.wbProxyUrl).trim();
    if (cfg.debug) Logger.log('[wb] proxy POST %s', url);
    const resp = UrlFetchApp.fetch(url, {
      method: 'post',
      muteHttpExceptions: true,
      contentType: 'application/json',
      payload: JSON.stringify({
        tokens,
        stocksPath: cfg.stocksPath,
        pageSize: cfg.pageSize,
        apiBases: cfg.apiBases
      }),
      timeout: cfg.fetchTimeoutMs
    });
    const code = resp.getResponseCode();
    const body = resp.getContentText();
    if (code !== 200) {
      throw new Error('WB proxy error ' + code + ': ' + body.slice(0, 500));
    }
    const json = JSON.parse(body);
    // Expect same shape as serializeStocks_() output: { byNmId: [[nmId,[{wh,qty},...]],...], byWarehouse: [[wh,sum],...] }
    const revived = reviveStocks_(json);
    cache.put(cacheKey, JSON.stringify(serializeStocks_(revived)), cfg.cacheSeconds);
    return revived;
  }

  const apiBases = Array.isArray(cfg.apiBases) && cfg.apiBases.length ? cfg.apiBases : [cfg.apiBase].filter(Boolean);
  if (!apiBases.length) throw new Error('WB API base URL not configured (cfg.apiBases/cfg.apiBase)');

  const byNmId = new Map();
  const byWarehouse = new Map();

  // New endpoint: statistics-api /api/v1/supplier/stocks?dateFrom=...
  if (cfg.stocksPath === '/api/v1/supplier/stocks') {
    const dateFrom = String(cfg.stocksDateFrom || '2019-06-20').trim();
    const base = apiBases[0].replace(/\/+$/, '');
    const url = base + cfg.stocksPath + '?dateFrom=' + encodeURIComponent(dateFrom);
    for (const token of tokens) {
      let resp = null;
      let lastErr = null;
      for (let attempt = 0; attempt <= (cfg.fetchRetries || 0); attempt++) {
        try {
          if (cfg.debug) Logger.log('[wb] GET %s (attempt %s/%s)', url, attempt + 1, (cfg.fetchRetries || 0) + 1);
          resp = UrlFetchApp.fetch(url, {
            method: 'get',
            muteHttpExceptions: true,
            headers: { Authorization: token },
            followRedirects: true,
            validateHttpsCertificates: true,
            timeout: cfg.fetchTimeoutMs
          });
          lastErr = null;
          break;
        } catch (e) {
          lastErr = e;
          const msg = String((e && e.message) ? e.message : e);
          if (cfg.debug) Logger.log('[wb] fetch error: %s', msg);
          const transient = /DNS error|socket|timed out|Timeout|Internal error/i.test(msg);
          if (!transient || attempt >= (cfg.fetchRetries || 0)) break;
          Utilities.sleep((cfg.fetchRetryBaseSleepMs || 500) * Math.pow(2, attempt));
        }
      }
      if (!resp) {
        throw new Error('WB fetch failed. Last error: ' + String(lastErr && lastErr.message ? lastErr.message : lastErr));
      }
      const code = resp.getResponseCode();
      const text = resp.getContentText();
      if (code !== 200) {
        throw new Error('WB API error ' + code + ': ' + text.slice(0, 500));
      }
      const items = JSON.parse(text);
      if (cfg.debug) Logger.log('[wb] items=%s', Array.isArray(items) ? items.length : 'non-array');
      const arr = Array.isArray(items) ? items : [];
      for (const it of arr) {
        const nmId = it.nmId || it.nmID || it.nmid;
        if (!nmId) continue;
        const wh = String(it.warehouseName || it.warehouse || it.warehouse_name || '').trim() || 'UNKNOWN';
        const qty = Number(it.quantity || it.qty || it.amount || 0) || 0;
        if (qty === 0) continue;

        const n = typeof nmId === 'number' ? Math.trunc(nmId) : parseInt(String(nmId), 10);
        if (!n || !Number.isFinite(n)) continue;

        if (!byNmId.has(n)) byNmId.set(n, []);
        byNmId.get(n).push({ wh, qty });
        byWarehouse.set(wh, (byWarehouse.get(wh) || 0) + qty);
      }
      break; // if first token worked, stop
    }

    const result = { byNmId, byWarehouse };
    cache.put(cacheKey, JSON.stringify(serializeStocks_(result)), cfg.cacheSeconds);
    return result;
  }

  for (const token of tokens) {
    let skip = 0;
    while (true) {
      const qs = '?skip=' + skip + '&take=' + cfg.pageSize;
      let resp = null;
      let lastErr = null;

      for (const base of apiBases) {
        const url = base + cfg.stocksPath + qs;
        for (let attempt = 0; attempt <= (cfg.fetchRetries || 0); attempt++) {
          try {
            if (cfg.debug) Logger.log('[wb] GET %s (attempt %s/%s)', url, attempt + 1, (cfg.fetchRetries || 0) + 1);
            resp = UrlFetchApp.fetch(url, {
              method: 'get',
              muteHttpExceptions: true,
              headers: { Authorization: token },
              followRedirects: true,
              validateHttpsCertificates: true,
              // Apps Script uses "timeout" in ms.
              timeout: cfg.fetchTimeoutMs
            });
            lastErr = null;
            break;
          } catch (e) {
            lastErr = e;
            const msg = String((e && e.message) ? e.message : e);
            if (cfg.debug) Logger.log('[wb] fetch error: %s', msg);
            // Retry only for transient network/DNS-ish failures.
            const transient = /DNS error|Exception: DNS|Service invoked too many times|socket|timed out|Timeout|Internal error/i.test(msg);
            if (!transient || attempt >= (cfg.fetchRetries || 0)) break;
            Utilities.sleep((cfg.fetchRetryBaseSleepMs || 500) * Math.pow(2, attempt));
          }
        }
        if (resp) break;
      }

      if (!resp) {
        throw new Error('WB fetch failed for all apiBases. Last error: ' + String(lastErr && lastErr.message ? lastErr.message : lastErr));
      }

      const code = resp.getResponseCode();
      if (code !== 200) {
        throw new Error('WB API error ' + code + ': ' + resp.getContentText().slice(0, 500));
      }

      const json = JSON.parse(resp.getContentText());
      const items = Array.isArray(json.stocks) ? json.stocks : (Array.isArray(json) ? json : []);
      if (cfg.debug) Logger.log('[wb] page skip=%s items=%s', skip, items.length);
      if (!items.length) break;

      for (const it of items) {
        const nmId = it.nmId || it.nmID || it.nmid;
        if (!nmId) continue;
        const wh = String(it.warehouseName || it.warehouse || it.warehouse_name || '').trim() || 'UNKNOWN';
        const qty = Number(it.quantity || it.qty || it.amount || 0) || 0;
        if (qty === 0) continue;

        const n = typeof nmId === 'number' ? Math.trunc(nmId) : parseInt(String(nmId), 10);
        if (!n || !Number.isFinite(n)) continue;

        if (!byNmId.has(n)) byNmId.set(n, []);
        byNmId.get(n).push({ wh, qty });

        byWarehouse.set(wh, (byWarehouse.get(wh) || 0) + qty);
      }

      skip += items.length;
      if (items.length < cfg.pageSize) break;
    }
  }

  const result = { byNmId, byWarehouse };
  cache.put(cacheKey, JSON.stringify(serializeStocks_(result)), cfg.cacheSeconds);
  return result;
}

function tryFetch_(url, params) {
  try {
    const resp = UrlFetchApp.fetch(url, params || {});
    return { ok: true, code: resp.getResponseCode(), len: resp.getContentText().length };
  } catch (e) {
    const msg = String((e && e.message) ? e.message : e);
    return { ok: false, code: null, err: msg };
  }
}

function resolveAOverDoh_(domain) {
  const providers = [
    {
      name: 'google',
      url: 'https://dns.google/resolve?name=' + encodeURIComponent(domain) + '&type=A',
      params: { muteHttpExceptions: true, timeout: 15000 }
    },
    {
      name: 'cloudflare',
      url: 'https://cloudflare-dns.com/dns-query?name=' + encodeURIComponent(domain) + '&type=A',
      params: { muteHttpExceptions: true, timeout: 15000, headers: { accept: 'application/dns-json' } }
    }
  ];

  let lastInfo = null;
  for (const p of providers) {
    try {
      const resp = UrlFetchApp.fetch(p.url, p.params);
      const code = resp.getResponseCode();
      const body = resp.getContentText();
      if (code !== 200) {
        Logger.log('[wb-ip] doh %s non-200 code=%s body=%s', p.name, code, String(body || '').slice(0, 200));
        lastInfo = { provider: p.name, code, body: String(body || '').slice(0, 200) };
        continue;
      }
      const json = JSON.parse(body);
      const ans = Array.isArray(json.Answer) ? json.Answer : [];
      const ips = [];
      for (const a of ans) {
        if (a && a.type === 1 && typeof a.data === 'string') ips.push(a.data);
      }
      const uniq = Array.from(new Set(ips));
      if (uniq.length) return uniq;
      Logger.log('[wb-ip] doh %s ok but empty Answer; keys=%s', p.name, JSON.stringify(Object.keys(json || {})));
      lastInfo = { provider: p.name, code: 200, body: String(body || '').slice(0, 200) };
    } catch (e) {
      const msg = String((e && e.message) ? e.message : e);
      Logger.log('[wb-ip] doh %s exception: %s', p.name, msg);
      lastInfo = { provider: p.name, err: msg };
    }
  }

  if (lastInfo) {
    Logger.log('[wb-ip] doh failed for %s last=%s', domain, JSON.stringify(lastInfo));
  }
  return [];
}

function computeWarehouseOrder_(stocks, maxWarehouses) {
  const entries = Array.from(stocks.byWarehouse.entries());
  entries.sort((a, b) => (b[1] - a[1]) || String(a[0]).localeCompare(String(b[0])));
  return entries.slice(0, maxWarehouses).map(e => e[0]);
}

function serializeStocks_(stocks) {
  return {
    byNmId: Array.from(stocks.byNmId.entries()),
    byWarehouse: Array.from(stocks.byWarehouse.entries())
  };
}

function reviveStocks_(obj) {
  return {
    byNmId: new Map(obj.byNmId || []),
    byWarehouse: new Map(obj.byWarehouse || [])
  };
}


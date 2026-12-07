/**
 * Uniform sales report generator (制服販售明細表產生器)
 *
 * 用途：把 Google 表單「運動服及校服預購單」的回應，自動整理成
 *       跟紙本一樣格式的「販售明細表」，外加「尺寸統計」給廠商備貨用。
 *
 * 安裝方式：見同資料夾的 README.md
 */

// ============================================================
// 設定區：只需要改這裡
// ============================================================
const CONFIG = {
  // 表單回應所在的工作表名稱（Google 表單連結試算表後預設叫「表單回應 1」）
  RESPONSE_SHEET: '表單回應 1',
  // 產出的工作表名稱（每次產生會整張覆蓋）
  OUTPUT_SHEET: '販售明細表',
  SIZE_SHEET: '尺寸統計',
  // 選用：現場購買、換貨等手動紀錄，欄位：班級｜座號｜姓名｜品項｜尺寸｜數量
  EXTRA_SHEET: '現場換貨',
  // 表單上申請「更換尺寸」的清單
  EXCHANGE_SHEET: '換貨申請',

  // 販售日期（顯示在標題），留空則用今天
  SALE_DATE: '',

  // 品項：name 顯示名稱、price 單價、keywords 用來比對表單題目的關鍵字
  PRODUCTS: [
    // 對應表單方格題：桃紅 T-shirt / 短袖運動上衣 / 運動短褲 / 長袖運動上衣 / 運動長褲
    { name: '桃T', price: 220, keywords: ['桃紅', '桃T'] },
    { name: '短T', price: 240, keywords: ['短袖', '短T'] },
    { name: '短褲', price: 180, keywords: ['短褲'] },
    { name: '長T', price: 260, keywords: ['長袖', '長T'] },
    { name: '長褲', price: 250, keywords: ['長褲'] },
  ],

  // 基本資料欄位的關鍵字
  FIELD_KEYWORDS: {
    className: ['班級'],
    seat: ['座號'],
    name: ['姓名'],
    phone: ['電話'],
    // 表單「更換尺寸」區段的兩題（自由填寫，無法自動換算，另列清單人工處理）
    exchangeFrom: ['原購買'],
    exchangeTo: ['欲更換'],
  },
};

// ============================================================
// 選單
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('制服販售')
    .addItem('產生販售明細表', 'generateReport')
    .addItem('建立「現場換貨」空白表', 'createExtraSheet')
    .addToUi();
}

// ============================================================
// 主流程（只有這裡會碰 SpreadsheetApp）
// ============================================================
function generateReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const src = ss.getSheetByName(CONFIG.RESPONSE_SHEET);
  if (!src) throw new Error('找不到工作表：' + CONFIG.RESPONSE_SHEET);

  const values = src.getDataRange().getDisplayValues();
  const headers = values[0];
  const map = parseHeaders(headers, CONFIG);
  const orders = dedupeOrders(buildOrders(values.slice(1), map, CONFIG));

  // 合併手動紀錄（現場、換貨）
  const extraSheet = ss.getSheetByName(CONFIG.EXTRA_SHEET);
  const extras = extraSheet
    ? buildExtraOrders(extraSheet.getDataRange().getDisplayValues().slice(1), CONFIG)
    : [];

  const all = sortOrders(orders).concat(extras);
  const dateText = CONFIG.SALE_DATE || toRocDate(new Date());

  writeReport(ss, all, dateText);
  writeSizeSummary(ss, all);
  const exchanges = buildExchangeRequests(values.slice(1), map);
  writeExchangeRequests(ss, exchanges);

  SpreadsheetApp.getUi().alert(
    '完成！\n表單訂單 ' + orders.length + ' 筆、手動紀錄 ' + extras.length +
    ' 筆\n總金額 $' + grandTotal(all).toLocaleString() +
    (exchanges.length ? '\n\n⚠️ 另有 ' + exchanges.length + ' 筆換貨申請，請看「' + CONFIG.EXCHANGE_SHEET + '」' : '')
  );
}

function createExtraSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName(CONFIG.EXTRA_SHEET)) {
    SpreadsheetApp.getUi().alert('已存在「' + CONFIG.EXTRA_SHEET + '」');
    return;
  }
  const sh = ss.insertSheet(CONFIG.EXTRA_SHEET);
  sh.getRange(1, 1, 4, 6).setValues([
    ['班級', '座號', '姓名', '品項', '尺寸', '數量'],
    ['現場', '', '', '長T', '135', 1],
    ['換貨', '', '', '長T', '135', -1],
    ['換貨', '', '', '長褲', '135', 1],
  ]);
  sh.setFrozenRows(1);
}

// ============================================================
// 純邏輯（不依賴 Google API，可在 Node.js 測試）
// ============================================================

/**
 * 解析表單標題列，找出每一欄代表什麼。
 * 支援兩種常見表單設計：
 *  A. 方格題：「桃T [105]」→ 該格填數量（一題就能訂多個尺寸）
 *  B. 分開兩題：「桃T 尺寸」+「桃T 數量」（可有第二組「尺寸2」「數量2」）
 */
function parseHeaders(headers, config) {
  const map = { className: -1, seat: -1, name: -1, phone: -1, exchangeFrom: -1, exchangeTo: -1, grid: [], pairs: {} };

  headers.forEach(function (raw, col) {
    const h = String(raw).replace(/\s+/g, '');
    const product = matchProduct(h, config.PRODUCTS);

    if (product) {
      const bracket = h.match(/\[(.+?)\]/);
      if (bracket) {
        // A. 方格題
        map.grid.push({ col: col, product: product.name, size: bracket[1].replace(/[^\d]/g, '') || bracket[1] });
        return;
      }
      // B. 尺寸/數量 分開兩題（依出現順序配對）
      const p = map.pairs[product.name] || (map.pairs[product.name] = { sizeCols: [], qtyCols: [] });
      if (h.indexOf('尺寸') >= 0 || h.indexOf('size') >= 0) { p.sizeCols.push(col); return; }
      if (h.indexOf('數量') >= 0 || h.indexOf('件數') >= 0) { p.qtyCols.push(col); return; }
    }

    // 基本資料欄（只取第一個符合的欄位）
    Object.keys(config.FIELD_KEYWORDS).forEach(function (key) {
      if (map[key] === -1 && config.FIELD_KEYWORDS[key].some(function (k) { return h.indexOf(k) >= 0; })) {
        map[key] = col;
      }
    });
  });

  if (map.name === -1) throw new Error('找不到「姓名」欄位，請檢查 CONFIG.FIELD_KEYWORDS');
  if (map.grid.length === 0 && Object.keys(map.pairs).length === 0) {
    throw new Error('找不到任何品項欄位，請檢查 CONFIG.PRODUCTS 的 keywords');
  }
  return map;
}

function matchProduct(header, products) {
  for (var i = 0; i < products.length; i++) {
    if (products[i].keywords.some(function (k) { return header.indexOf(k) >= 0; })) return products[i];
  }
  return null;
}

/** 把「1件」「2」「三」之類轉成數字，空白回傳 0 */
function toQty(v) {
  const s = String(v == null ? '' : v).trim();
  if (!s) return 0;
  const zh = { '一': 1, '二': 2, '兩': 2, '三': 3, '四': 4, '五': 5 };
  if (zh[s[0]]) return zh[s[0]];
  const m = s.match(/-?\d+/);
  return m ? Number(m[0]) : 0;
}

/** 每列回應 → { className, seat, name, items: { 桃T: [{size, qty}] } } */
function buildOrders(rows, map, config) {
  const orders = [];
  rows.forEach(function (r) {
    const name = String(r[map.name] || '').trim();
    if (!name) return;
    const order = {
      className: map.className >= 0 ? String(r[map.className]).trim() : '',
      seat: map.seat >= 0 ? (String(r[map.seat]).replace(/[^\d]/g, '') || String(r[map.seat]).trim()) : '',
      name: name,
      items: {},
    };

    map.grid.forEach(function (g) {
      const qty = toQty(r[g.col]);
      if (qty) addItem(order, g.product, g.size, qty);
    });

    Object.keys(map.pairs).forEach(function (product) {
      const p = map.pairs[product];
      p.sizeCols.forEach(function (sc, i) {
        const size = String(r[sc] || '').replace(/[^\d]/g, '');
        if (!size) return;
        // 沒有數量欄時，有選尺寸就當 1 件
        const qty = p.qtyCols[i] !== undefined ? toQty(r[p.qtyCols[i]]) : 1;
        if (qty) addItem(order, product, size, qty);
      });
    });

    if (Object.keys(order.items).length) orders.push(order);
  });
  return orders;
}

function addItem(order, product, size, qty) {
  const list = order.items[product] || (order.items[product] = []);
  const same = list.filter(function (x) { return x.size === size; })[0];
  if (same) same.qty += qty; else list.push({ size: size, qty: qty });
}

/** 同一位學生重複填寫 → 以最後一筆為準（表單說明的規則） */
function dedupeOrders(orders) {
  const byKey = {};
  const keys = [];
  orders.forEach(function (o) {
    const key = [o.className, String(o.seat).replace(/[^\d]/g, ''), o.name.replace(/\s+/g, '')].join('|');
    if (!(key in byKey)) keys.push(key);
    byKey[key] = o;
  });
  return keys.map(function (k) { return byKey[k]; });
}

/** 手動紀錄：每列一個品項，同班級+座號+姓名的列合併成一筆 */
function buildExtraOrders(rows, config) {
  const orders = [];
  const index = {};
  rows.forEach(function (r, rowIdx) {
    const product = String(r[3] || '').trim();
    const qty = toQty(r[5]);
    if (!product || !qty) return;
    const isExchange = String(r[0]).indexOf('換貨') >= 0;
    // 換貨每列獨立顯示，其他同人合併
    const key = isExchange ? 'ex' + rowIdx : [r[0], r[1], r[2]].join('|');
    var order = index[key];
    if (!order) {
      order = { className: String(r[0]).trim(), seat: String(r[1]).trim(), name: String(r[2]).trim(), items: {} };
      index[key] = order;
      orders.push(order);
    }
    addItem(order, product, String(r[4] || '').trim(), qty);
  });
  // 換貨列要把同一組的「退」「換」放一起：相鄰兩列同為換貨時合併
  return mergeAdjacentExchanges(orders);
}

function mergeAdjacentExchanges(orders) {
  const out = [];
  orders.forEach(function (o) {
    const prev = out[out.length - 1];
    const isEx = o.className.indexOf('換貨') >= 0;
    if (isEx && prev && prev.className.indexOf('換貨') >= 0 && !prev._closed) {
      Object.keys(o.items).forEach(function (p) {
        o.items[p].forEach(function (it) { addItem(prev, p, it.size, it.qty); });
      });
      prev._closed = true;
    } else {
      out.push(o);
    }
  });
  out.forEach(function (o) { delete o._closed; });
  return out;
}

function sortOrders(orders) {
  return orders.slice().sort(function (a, b) {
    const c = (parseInt(a.className, 10) || 9999) - (parseInt(b.className, 10) || 9999);
    if (c) return c;
    return (parseInt(a.seat, 10) || 999) - (parseInt(b.seat, 10) || 999);
  });
}

function orderTotal(order, config) {
  config = config || CONFIG;
  return config.PRODUCTS.reduce(function (sum, p) {
    return sum + (order.items[p.name] || []).reduce(function (s, it) { return s + it.qty * p.price; }, 0);
  }, 0);
}

function grandTotal(orders, config) {
  return orders.reduce(function (s, o) { return s + orderTotal(o, config); }, 0);
}

/**
 * 把訂單攤成表格列：一位學生若某品項有多個尺寸，就佔多列
 * 回傳 { rows: 2D array, blocks: [{start, height}] }
 */
function layoutRows(orders, config) {
  config = config || CONFIG;
  const rows = [];
  const blocks = [];
  orders.forEach(function (o) {
    const height = Math.max(1, Math.max.apply(null, config.PRODUCTS.map(function (p) {
      return (o.items[p.name] || []).length;
    })));
    blocks.push({ start: rows.length, height: height });
    for (var i = 0; i < height; i++) {
      const row = i === 0 ? [o.className, o.seat, o.name] : ['', '', ''];
      config.PRODUCTS.forEach(function (p) {
        const it = (o.items[p.name] || [])[i];
        row.push(it ? it.size : '', it ? it.qty : '');
      });
      row.push(i === 0 ? orderTotal(o, config) : '');
      rows.push(row);
    }
  });
  return { rows: rows, blocks: blocks };
}

function productTotals(orders, config) {
  config = config || CONFIG;
  return config.PRODUCTS.map(function (p) {
    return orders.reduce(function (s, o) {
      return s + (o.items[p.name] || []).reduce(function (a, it) { return a + it.qty; }, 0);
    }, 0);
  });
}

/** 品項 × 尺寸 件數（給廠商備貨） */
function sizeSummary(orders, config) {
  config = config || CONFIG;
  const sizes = {};
  const table = {};
  orders.forEach(function (o) {
    config.PRODUCTS.forEach(function (p) {
      (o.items[p.name] || []).forEach(function (it) {
        if (!it.size) return;
        sizes[it.size] = true;
        const k = p.name + '|' + it.size;
        table[k] = (table[k] || 0) + it.qty;
      });
    });
  });
  const sizeList = Object.keys(sizes).sort(function (a, b) { return Number(a) - Number(b); });
  return {
    sizes: sizeList,
    rows: config.PRODUCTS.map(function (p) {
      return [p.name].concat(sizeList.map(function (s) { return table[p.name + '|' + s] || 0; }));
    }),
  };
}

/** 表單上選「更換尺寸」的人：原文照列，給人工判斷（填寫格式不一，不自動換算） */
function buildExchangeRequests(rows, map) {
  if (map.exchangeFrom < 0 && map.exchangeTo < 0) return [];
  const get = function (r, c) { return c >= 0 ? String(r[c] || '').trim() : ''; };
  const list = [];
  rows.forEach(function (r) {
    const from = get(r, map.exchangeFrom), to = get(r, map.exchangeTo);
    if (!from && !to) return;
    list.push([get(r, map.className), get(r, map.seat), get(r, map.name), get(r, map.phone), from, to]);
  });
  return list;
}

function toRocDate(d) {
  return (d.getFullYear() - 1911) + '年' + (d.getMonth() + 1) + '月' + d.getDate() + '日';
}

// ============================================================
// 寫入與排版
// ============================================================
function writeReport(ss, orders, dateText) {
  const P = CONFIG.PRODUCTS;
  const totalCols = 3 + P.length * 2 + 1;
  var sh = ss.getSheetByName(CONFIG.OUTPUT_SHEET);
  if (sh) sh.clear(); else sh = ss.insertSheet(CONFIG.OUTPUT_SHEET);
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();

  // 標題
  sh.getRange(1, 1, 1, totalCols).merge().setValue(dateText);
  sh.getRange(2, 1, 1, totalCols).merge().setValue('販售明細表');
  sh.getRange(1, 1, 2, totalCols).setHorizontalAlignment('center').setFontSize(16);

  // 三層表頭：品名 / 單價 / 尺寸數量
  const H = 4;
  ['班級', '座號', '姓名'].forEach(function (t, i) { sh.getRange(H, i + 1, 3, 1).merge().setValue(t); });
  P.forEach(function (p, i) {
    const c = 4 + i * 2;
    sh.getRange(H, c, 1, 2).merge().setValue(p.name);
    sh.getRange(H + 1, c, 1, 2).merge().setValue(p.price);
    sh.getRange(H + 2, c, 1, 2).setValues([['尺寸', '數量']]);
  });
  sh.getRange(H, totalCols, 3, 1).merge().setValue('總金額');

  // 資料
  const body = layoutRows(orders);
  const start = H + 3;
  if (body.rows.length) {
    sh.getRange(start, 1, body.rows.length, totalCols).setValues(body.rows);
    body.blocks.forEach(function (b, idx) {
      const r = start + b.start;
      if (b.height > 1) {
        [1, 2, 3, totalCols].forEach(function (c) { sh.getRange(r, c, b.height, 1).merge(); });
      }
      if (idx % 2 === 0) sh.getRange(r, 1, b.height, totalCols).setBackground('#d9d9d9');
    });
  }

  // 合計列
  const totalRow = start + body.rows.length;
  const totals = productTotals(orders);
  const line = ['', '', ''];
  totals.forEach(function (t) { line.push('', t); });
  line.push(grandTotal(orders));
  sh.getRange(totalRow, 1, 1, totalCols).setValues([line]).setBackground('#ffff00');

  // 格式
  const all = sh.getRange(H, 1, totalRow - H + 1, totalCols);
  all.setHorizontalAlignment('center').setVerticalAlignment('middle')
     .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(start, totalCols, body.rows.length + 1, 1).setNumberFormat('$#,##0;-$#,##0');
  sh.setColumnWidths(1, totalCols, 60);
}

function writeSizeSummary(ss, orders) {
  var sh = ss.getSheetByName(CONFIG.SIZE_SHEET);
  if (sh) sh.clear(); else sh = ss.insertSheet(CONFIG.SIZE_SHEET);
  const s = sizeSummary(orders);
  const header = ['品項'].concat(s.sizes, ['合計']);
  const rows = s.rows.map(function (r) {
    return r.concat([r.slice(1).reduce(function (a, b) { return a + b; }, 0)]);
  });
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#d9d9d9');
  sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  sh.getRange(1, 1, rows.length + 1, header.length).setHorizontalAlignment('center')
    .setBorder(true, true, true, true, true, true);
}

function writeExchangeRequests(ss, list) {
  var sh = ss.getSheetByName(CONFIG.EXCHANGE_SHEET);
  if (sh) sh.clear(); else sh = ss.insertSheet(CONFIG.EXCHANGE_SHEET);
  const header = ['班級', '座號', '姓名', '電話', '原購買資訊', '欲更換', '已處理'];
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#d9d9d9');
  if (list.length) {
    sh.getRange(2, 1, list.length, 6).setValues(list);
    sh.getRange(2, 7, list.length, 1).insertCheckboxes();
  }
  sh.setFrozenRows(1);
}

// Node.js 測試用（Apps Script 環境沒有 module，這段不會執行）
if (typeof module !== 'undefined') {
  module.exports = { CONFIG, parseHeaders, buildOrders, dedupeOrders, buildExtraOrders, sortOrders,
    orderTotal, grandTotal, layoutRows, productTotals, sizeSummary, toQty, buildExchangeRequests };
}

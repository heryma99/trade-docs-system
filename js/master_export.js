/* L8 主数据导出（收发货人 / 申报信息）→ xlsx
 *
 * 设计要点（v1.9.31）：
 *  ① 表头与既有「批量导入」解析别名严格对齐
 *     - 收发货人：parser.PARTY_FIELD_ALIASES（名称/公司/仓库代码/地址/城市/州/邮编/国家/电话/联系人/邮箱）
 *     - 申报信息：ui.js 的 aliases（SKU/款式编码/…/申报单价/币种/…/是否带电/是否带磁）
 *     → 导出的 xlsx 可被系统自己重新导入（导出 → Excel 改 → 粘回），形成闭环。
 *  ② 参考列（导入器不识别，导回时忽略）：原币申报价 / 销售价(美国站) / 销售链接
 *     —— 收发货人的 税号/VAT号/EORI/备注 同理（导入器不识别，导回需人工补）。
 *  ③ 数值型字段保持 number（不转字符串），Excel 内可直接求和/透视。
 */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) module.exports = factory(root);
  else { root.TD = root.TD || {}; root.TD.masterExport = factory(root); }
})(typeof self !== 'undefined' ? self : this, function (root) {
  'use strict';

  /** 取 ExcelJS：浏览器端由 vendor/exceljs.min.js 提供全局；Node 端可显式注入 */
  var _excelJSOverride = null;
  function exceljs() {
    if (_excelJSOverride) return _excelJSOverride;
    if (root && root.ExcelJS) return root.ExcelJS;
    if (typeof ExcelJS !== 'undefined') return ExcelJS;
    if (typeof require === 'function') { try { return require('exceljs'); } catch (e) { /* noop */ } }
    return null;
  }
  /** 显式注入 ExcelJS（Node 端测试用；浏览器端不需要） */
  function setExcelJS(lib) { _excelJSOverride = lib || null; }

  var PARTY_TYPE_NAME = {
    shipper: '发货人 SHIPPER',
    consignee: '收货人 CONSIGNEE',
    notify: '通知人 NOTIFY'
  };

  /* 收发货人导出列
     ★ 前 11 列表头与 parser.PARTY_FIELD_ALIASES 一致 → 可粘回「批量导入」
       后 4 列供核对/归档，导入器不识别 */
  var PARTY_COLS = [
    { key: '__type', header: '类型', width: 18 },
    { key: 'name', header: '名称', width: 36 },
    { key: 'company', header: '公司', width: 26 },
    { key: 'warehouseCode', header: '仓库代码', width: 12 },
    { key: 'address', header: '地址', width: 46 },
    { key: 'city', header: '城市', width: 14 },
    { key: 'state', header: '州', width: 10 },
    { key: 'zip', header: '邮编', width: 10 },
    { key: 'country', header: '国家', width: 8 },
    { key: 'tel', header: '电话', width: 16 },
    { key: 'contact', header: '联系人', width: 12 },
    { key: 'email', header: '邮箱', width: 26 },
    { key: 'taxNo', header: '税号', width: 16 },
    { key: 'vatNo', header: 'VAT号', width: 16 },
    { key: 'eori', header: 'EORI', width: 16 },
    { key: 'remark', header: '备注', width: 28 }
  ];

  /* 申报信息导出列
     ★ 主字段表头与导入别名一致 → 可导回
       参考列：原币申报价 / 销售价(美国站) / 销售链接（导入器忽略） */
  var DECLARE_COLS = [
    { key: 'sku', header: 'SKU', width: 14 },
    { key: 'styleCode', header: '款式编码', width: 14 },
    { key: 'goodsName', header: '商品名称', width: 34 },
    { key: 'shortName', header: '商品简称', width: 30 },
    { key: 'nameCn', header: '中文品名', width: 14 },
    { key: 'nameEn', header: '英文品名', width: 20 },
    { key: 'hsCode', header: 'HS编码', width: 14 },
    { key: 'declarePrice', header: '申报单价', width: 11, fmt: '0.00' },
    { key: 'currency', header: '币种', width: 8 },
    { key: 'declarePriceRaw', header: '原币申报价', width: 12, fmt: '0.00' },
    { key: 'purchasePriceCny', header: '采购单价CNY', width: 13, fmt: '0.00' },
    { key: 'purchasePriceCnyTax', header: '采购单价含税CNY', width: 15, fmt: '0.00' },
    { key: 'material', header: '材质', width: 22 },
    // v1.9.34：新增 4 列（申报材质/材质名/成份/规格）——「申报信息」页原表列，导入器已支持同名别名
    { key: 'declMaterial', header: '申报材质', width: 24 },
    { key: 'materialName', header: '材质名', width: 14 },
    { key: 'composition', header: '成份', width: 26 },
    { key: 'spec', header: '规格', width: 16 },
    { key: 'soleMaterial', header: '鞋底材质', width: 14 },
    { key: 'usage', header: '用途', width: 12 },
    { key: 'brand', header: '品牌', width: 12 },
    { key: 'category', header: '分类', width: 14 },
    { key: 'model', header: '型号', width: 14 },
    { key: 'nw', header: '净重', width: 9, fmt: '0.000' },
    { key: 'gw', header: '毛重', width: 9, fmt: '0.000' },
    { key: 'unit', header: '单位', width: 8 },
    { key: 'origin', header: '原产地', width: 10 },
    { key: 'electrified', header: '是否带电', width: 10 },
    { key: 'magnetic', header: '是否带磁', width: 10 },
    { key: 'usPrice', header: '销售价(美国站)', width: 14, fmt: '0.00' },
    { key: 'usLink', header: '销售链接', width: 44 }
  ];

  function colLetter(n) {
    var s = '';
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - 1 - m) / 26; }
    return s;
  }

  /** 单表构建：冻结首行 + 表头样式 + 自动筛选 + 列宽 + 数字格式 */
  function buildSheet(wb, sheetName, cols, rows) {
    var ws = wb.addWorksheet(sheetName);
    var head = ws.addRow(cols.map(function (c) { return c.header; }));
    head.font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } };
    head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2F5597' } };
    head.alignment = { vertical: 'middle', horizontal: 'center' };
    head.height = 20;
    cols.forEach(function (c, i) {
      var col = ws.getColumn(i + 1);
      col.width = c.width || 14;
      if (c.fmt) col.numFmt = c.fmt;
    });
    rows.forEach(function (r) {
      var line = ws.addRow(cols.map(function (c) {
        var v = r ? r[c.key] : '';
        // 空值（null / undefined / 空串）一律写成真正的空单元格（null）——
        // 写成 '' 会被 Excel 当作文本，SUM 虽忽略但「是否为空」判断失真，空单元格才正确。
        if (v === null || v === undefined || v === '') return null;
        return v;
      }));
      line.alignment = { vertical: 'middle' };
    });
    ws.views = [{ state: 'frozen', ySplit: 1 }];
    ws.autoFilter = 'A1:' + colLetter(cols.length) + '1';
    return ws;
  }

  /** 收发货人 → workbook（单表「收发货人」，含类型列；类型分组排序） */
  function buildPartiesWorkbook(parties) {
    var ExcelJS = exceljs();
    if (!ExcelJS) throw new Error('ExcelJS 未加载，无法导出');
    var order = { shipper: 0, consignee: 1, notify: 2 };
    var list = (parties || []).slice().sort(function (a, b) {
      var t = (order[a.type] === undefined ? 9 : order[a.type]) - (order[b.type] === undefined ? 9 : order[b.type]);
      if (t) return t;
      return String(a.name || '').localeCompare(String(b.name || ''));
    });
    var wb = new ExcelJS.Workbook();
    wb.creator = '贸易单证系统';
    buildSheet(wb, '收发货人', PARTY_COLS, list.map(function (p) {
      var o = {};
      PARTY_COLS.forEach(function (c) {
        if (c.key === '__type') o.__type = PARTY_TYPE_NAME[p.type] || p.type || '';
        else o[c.key] = p[c.key];
      });
      return o;
    }));
    return wb;
  }

  /** 申报信息 → workbook（单表「申报信息」）；rows 为已组装好的行对象 */
  function buildDeclaresWorkbook(rows) {
    var ExcelJS = exceljs();
    if (!ExcelJS) throw new Error('ExcelJS 未加载，无法导出');
    var wb = new ExcelJS.Workbook();
    wb.creator = '贸易单证系统';
    buildSheet(wb, '申报信息', DECLARE_COLS, rows || []);
    return wb;
  }

  function today() {
    var d = new Date();
    function p(n) { return (n < 10 ? '0' : '') + n; }
    return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
  }

  return {
    PARTY_COLS: PARTY_COLS,
    DECLARE_COLS: DECLARE_COLS,
    PARTY_TYPE_NAME: PARTY_TYPE_NAME,
    buildSheet: buildSheet,
    buildPartiesWorkbook: buildPartiesWorkbook,
    buildDeclaresWorkbook: buildDeclaresWorkbook,
    setExcelJS: setExcelJS,
    today: today
  };
});

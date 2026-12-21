/* ASN 自动填值引擎（v1.9.33）
 * 输入：订单 orders + 装箱 packing + 申报主数据 declareMap + 表头字段 head + 发货/收货人
 * 输出：写入模板后的 ExcelJS Workbook
 *
 * 映射规则（用户 2026-12-11 拍板）：
 *  - 表头区 R5-R23：系统有来源则写，无来源留空，模板预填值保留
 *  - 明细区 R26 起：按「装箱行」逐行展开（一行一 SKU/规格）
 *  - Z 申报要素 = 材质｜用途｜品牌｜型号
 *  - AF/AG 毛净重 = 装箱行 F/G（总净重/总毛重）优先，主数据 nw/gw×qty 兜底
 *  - 系统无来源列（板号/板数/混装编号/组合标识/赠品/手册备案序号/单耗版本/料件号）留空
 */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) module.exports = factory();
  else { root.TD = root.TD || {}; root.TD.asnEngine = factory(); }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var _excelJSOverride = null;
  function exceljs() {
    if (_excelJSOverride) return _excelJSOverride;
    if (typeof ExcelJS !== 'undefined') return ExcelJS;
    if (typeof require === 'function') { try { return require('exceljs'); } catch (e) {} }
    return null;
  }
  function setExcelJS(lib) { _excelJSOverride = lib || null; }

  // 明细 44 列（A..AR）写入顺序 —— 与模板 R25 表头一一对应
  var DETAIL_COLS = ['A','B','C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R','S','T','U','V','W','X','Y','Z','AA','AB','AC','AD','AE','AF','AG','AH','AI','AJ','AK','AL','AM','AN','AO','AP','AQ','AR'];
  var DETAIL_START_ROW = 26;

  function num(v) { var n = Number(v); return isNaN(n) ? 0 : n; }
  function s(v) { return v == null ? '' : String(v).trim(); }

  /** 从装箱数据提取明细行（复用真实装箱表的列语义） */
  function packLines(packing) {
    var rows = (packing && packing.rows) || [];
    var out = [];
    rows.forEach(function (r) {
      // 表头/合计行过滤：必须有型号/款号(J)且数量(B)为数字
      var sku = s(r.J);
      if (!sku || /^(型号|DESC|Description|款号)/i.test(sku)) return;
      if (!r.B && r.B !== 0) return;
      out.push({
        nameCn: s(r.A), qty: num(r.B), ctns: num(r.C),
        nwEach: num(r.D), gwEach: num(r.E),
        nwTotal: num(r.F), gwTotal: num(r.G), volume: num(r.H),
        usage: s(r.I), sku: sku, brand: s(r.K), material: s(r.L),
        dims: s(r.M), brandType: s(r.N)
      });
    });
    return out;
  }

  /** 单条明细 → 44 列值数组 */
  function detailRow(ctx, line, idx, totalCtns) {
    var d = ctx.declareMap[line.sku] || {};
    var h = ctx.head || {};
    var v = {};
    v.A = idx + 1;
    v.B = h.so || ctx.orderNo || '';
    v.C = totalCtns ? (totalCtns + '箱') : '';
    v.D = s(ctx.shipper && (ctx.shipper.company || ctx.shipper.name));
    v.E = h.po || '';
    v.F = s(d.styleCode || line.sku);
    v.G = h.warehouse || 'WAREHOUSE';
    v.H = h.pod || '';
    v.I = line.ctns || '';
    v.J = line.ctns ? Math.round(line.qty / line.ctns * 100) / 100 : '';
    v.K = line.qty;
    v.L = line.qty;
    // M/N/T/U/V/AI/AJ/AK 系统无来源 → 留空
    var dm = String(line.dims || '').split(/[xX*×]/).map(num);
    v.O = dm[0] || ''; v.P = dm[1] || ''; v.Q = dm[2] || '';
    v.R = line.volume || '';
    v.S = 'CTN';
    v.W = s(d.hsCode);
    // X 商检代码 系统无来源 → 留空（用户拍板）
    v.Y = s(line.nameCn || d.nameCn);
    v.Z = [s(d.declMaterial || d.material || d.composition || line.material), s(d.usage || line.usage), s(d.brand || line.brand), s(d.model || line.sku)]
      .filter(Boolean).join('｜');
    v.AA = line.qty;
    v.AB = s(d.unit || '个');
    v.AC = num(d.declarePrice);
    v.AD = Math.round(line.qty * num(d.declarePrice) * 100) / 100;
    v.AE = s(d.currency || 'USD');
    // AF/AG 毛净重：装箱行总重优先，主数据单件×数量兜底
    v.AF = line.gwTotal || (num(d.gw) * line.qty) || '';
    v.AG = line.nwTotal || (num(d.nw) * line.qty) || '';
    v.AH = h.destCountry || '';
    // AL/AH 用户拍板：origin 主数据，境内货源地缺省'广州其他'
    v.AL = s(d.origin) || '中国';
    v.AM = s(d.originPlace) || '广州其他';
    // AN-AQ 规则：与申报单位相同或为 kg 时可不填 → 留空
    v.AR = h.boxPrefix ? (h.boxPrefix + '-' + (idx + 1)) : '';
    return DETAIL_COLS.map(function (c) { return v[c] === undefined ? null : v[c]; });
  }

  /** 表头区写入（只写有来源的格，模板预填值不动） */
  function writeHead(ws, ctx) {
    var h = ctx.head || {}, sh = ctx.shipper || {}, cn = ctx.consignee || {};
    var map = {
      C5: h.exportDate, D5: h.preparer, F5: sh.tel,
      C6: sh.name, E6: sh.taxNo, G6: sh.eori, C7: sh.tel, G7: sh.address,
      C8: cn.name, E8: cn.code, C9: sh.company, E9: sh.taxNo, G9: sh.eori,
      C10: cn.name, E10: cn.address, C11: cn.tel,
      E12: h.supervision, E13: h.dutyNature, F12: h.contractNo, F13: h.contractDate,
      E14: h.incoterms, F14: h.contractPlace, B14: h.manualNo,
      E15: h.dutyMode, F15: h.crd, D16: h.tradeCountry, F16: h.invoiceNo,
      B17: h.containerNo, E17: h.containerType, F17: h.vessel,
      F18: h.blNo, B20: h.freight, F20: h.marks, B21: h.insurance, B22: h.misc,
      C23: h.relationConfirm, E23: h.priceConfirm, G23: h.royaltyConfirm
    };
    Object.keys(map).forEach(function (addr) {
      var val = map[addr];
      if (val !== undefined && val !== null && String(val).trim() !== '') ws.getCell(addr).value = val;
    });
  }

  /** 主入口：把数据填入模板 workbook */
  function fill(wb, ctx) {
    var ExcelJS = exceljs();
    if (!ExcelJS) throw new Error('ExcelJS 未加载');
    var ws = wb.getWorksheet('报关资料与ASN') || wb.worksheets[0];
    writeHead(ws, ctx);
    var lines = packLines(ctx.packing);
    var pk = ctx.packing && ctx.packing.totals ? ctx.packing.totals : {};
    var totalCtns = pk.boxCount || lines.reduce(function (a, b) { return a + b.ctns; }, 0);
    lines.forEach(function (line, i) {
      var row = DETAIL_START_ROW + i;
      var vals = detailRow(ctx, line, i, totalCtns);
      DETAIL_COLS.forEach(function (c, ci) {
        var v = vals[ci];
        ws.getCell(c + row).value = (v === null || v === '') ? null : v;
      });
    });
    return { detailRows: lines.length, headWritten: Object.keys(ctx.head || {}).length };
  }

  return { fill: fill, packLines: packLines, detailRow: detailRow, DETAIL_COLS: DETAIL_COLS, DETAIL_START_ROW: DETAIL_START_ROW, setExcelJS: setExcelJS };
});

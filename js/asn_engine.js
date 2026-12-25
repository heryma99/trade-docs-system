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
    /* v1.9.67：装箱清单实体存的是 parsePacking 的 boxes【对象数组】（非二维行）——
       原先只读 rows → 选中装箱清单也解析出 0 行（用户反馈「有装箱清单却没识别」根因）。
       此处兼容两种形态；对象分支额外带出 ASOS 专列（YAT/MDA/Territory/ITEM）与箱号。 */
    if (!rows.length && packing && packing.boxes && packing.boxes.length) rows = packing.boxes;
    var out = [];
    /* v1.9.67 三种输入形态判定：
       ① 二维行数组 [ [A,B,…], … ]（Excel 行）
       ② 旧式键名对象数组 {A,B,C…,J:款号}（历史测试/聚水潭行）
       ③ 新式语义对象数组 {sku,qty,boxNo,asosItem…}（parsePacking 的 boxes）
       仅当含语义键且无 J 键时按 ③ 处理，避免抢走 ② */
    var isSemantic = !!(rows.length && rows[0] && typeof rows[0] === 'object' && !Array.isArray(rows[0]) &&
      (rows[0].sku !== undefined || rows[0].qty !== undefined) && rows[0].J === undefined);
    if (isSemantic) {
      rows.forEach(function (b) {
        var sku = s(b.sku);
        if (!sku || /^(型号|DESC|Description|款号)/i.test(sku)) return;
        var q = num(b.qty);
        if (!q && q !== 0) return;
        var spec = s(b.boxSpec);
        var dims = spec || ((b.length || b.width || b.height)
          ? [b.length, b.width, b.height].filter(function (v) { return v !== undefined && v !== null && v !== ''; }).join('*') : '');
        out.push({
          nameCn: s(b.name), qty: q, ctns: num(b.ctns) || 0,
          nwEach: num(b.nw), gwEach: 0,
          nwTotal: num(b.nwTotal) || 0,
          gwTotal: num(b.gwTotal) || 0,
          boxGw: num(b.gw) || 0,   // v1.9.67：装箱清单毛重是【箱级】属性 → 引擎按件数分摊到 ITEM 行
          volume: (b.volumeIsWeight ? 0 : num(b.volume)) || 0,
          usage: s(b.usage), sku: sku, brand: s(b.brand), material: s(b.material),
          dims: dims, boxNo: s(b.boxNo), orderNo: s(b.orderNo),
          asosItem: s(b.asosItem), asosSo: s(b.asosSo), asosPo: s(b.asosPo), asosTerr: s(b.asosTerr),
          _src: 'packing'
        });
      });
      return out;
    }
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
  /* v1.9.62 ASOS 谷仓入库格式（用户 2026-12-25 提供空白+已填版实证拍板）：
   *  - 版式识别：首 sheet A1==='报关单行号' → asos（21 列 A-U，数据行第 5 行起，表头 1-4 行模板自带不写）
   *  - 映射：B=head.so（手填 YAX 入库号）｜C=head.po（订单 PO 直取）｜D=head.territory 默认 FC01
   *          E=asos_item_data.js 的 SKU→ASOS ITEM 编码（无映射留空，不编造）
   *          A=报关品名行号（按申报中文品名分组出现顺序编号）
   *          H=qty｜I=ctns｜K/L=装箱行总净/毛重优先，主数据单件×数量兜底｜M/N/O=箱规｜P=体积(缺省按箱规换算)｜Q='CTN'
   *          F 混装编号/G 混板编号/J 板数/R 备品/S 拆装编号/T EDI/U 月结 = 系统无来源，留空（用户拍板）
   */
  function detectLayout(wb) {
    try {
      var ws0 = wb.worksheets && wb.worksheets[0];
      if (ws0 && s(ws0.getCell('A1').value) === '报关单行号') return 'asos';
    } catch (e) {}
    return 'kyyt012';
  }
  function asosItemOf(sku) {
    try {
      var g = typeof self !== 'undefined' ? self : (typeof globalThis !== 'undefined' ? globalThis : null);
      var m = g && g.TD && g.TD.asosItemData;
      return m ? s(m[sku]) : '';
    } catch (e) { return ''; }
  }
  /* v1.9.64：抽取 ASOS 行计算供「导出前映射预览」复用（与 fillAsos 严格同源，禁止双份逻辑漂移） */
  function asosRows(ctx) {
    var h = ctx.head || {};
    var lines = packLines(ctx.packing);
    /* v1.9.67 箱级语义（对齐已填版实证）：箱级信息（箱数/尺寸/体积）只写每箱首行，
       箱规与箱毛重在同箱行间继承；箱毛重按件数分摊到 ITEM 行（清单只给箱毛重） */
    var gmap = {};
    lines.forEach(function (ln, i) {
      var k = (ln.orderNo || '') + '/' + (ln.boxNo || '');
      if (!gmap[k]) gmap[k] = { first: i, qty: 0, gw: 0, dims: '' };
      var g = gmap[k];
      g.qty += num(ln.qty);
      if (!g.gw && num(ln.gwTotal)) g.gw = num(ln.gwTotal);
      if (!g.gw && num(ln.boxGw)) g.gw = num(ln.boxGw);
      if (!g.dims && ln.dims) g.dims = ln.dims;
      ln._g = k; ln._first = (g.first === i);
    });
    /* v1.9.67 修正：箱总量/箱毛重/箱规必须在【统计完成后再回填】——
       否则每行拿到的是「累计到本行」的件数（5/5、4/4），分摊结果等于原箱毛重 */
    lines.forEach(function (ln) {
      var g = gmap[ln._g] || { qty: 0, gw: 0, dims: '' };
      ln._boxQty = g.qty; ln._boxGw = g.gw; ln._boxDims = g.dims;
    });
    var grp = {}, nextGrp = 1, unmapped = 0;
    var rows = lines.map(function (ln) {
      var d = ctx.declareMap[ln.sku] || {};
      var key = s(d.nameCn) || s(ln.nameCn) || ln.sku;
      if (!grp[key]) grp[key] = nextGrp++;
      var dm = String(ln._boxDims || ln.dims || '').split(/[xX*×]/).map(num);
      var cbm = (dm[0] && dm[1] && dm[2]) ? Math.round(dm[0] * dm[1] * dm[2] / 100) / 10000 : '';
      var vol = ln.volume || cbm || '';
      /* v1.9.67 字段优先级：装箱清单自带（YAT/MDA/Territory/SKU 列） > 向导表头 > 兜底 */
      var so = ln.asosSo || s(h.so) || s(ctx.orderNo) || '';
      var po = ln.asosPo || s(h.po) || '';
      var terr = ln.asosTerr || s(h.territory) || 'FC01';
      var item = ln.asosItem || '';
      var itemKey = item ? '装箱清单SKU列' : '';
      if (!item) {
        item = asosItemOf(ln.sku) || '';
        itemKey = item ? ('SKU:' + ln.sku) : '';
      }
      if (!item) {
        /* v1.9.65 用户拍板：ITEM=SKU，有时也写款号——SKU 键查不到就按款号（styleCode）映射；
           仅用于 ITEM 编码（款式级），净毛重/品名仍按 SKU 精确匹配，防同款不同尺码互相污染 */
        var _st = s(d.styleCode);
        if (_st && _st !== ln.sku) { item = asosItemOf(_st); if (item) itemKey = '款号:' + _st; }
      }
      if (!item && s(d.asosItemCode)) { item = s(d.asosItemCode); itemKey = '主数据字段'; }
      if (!item) unmapped++;
      /* 重量：净重取主数据单件×数量；毛重优先装箱清单行值，否则按箱毛重分摊，再否则主数据兜底 */
      var gwVal = num(ln.gwTotal);
      if (!gwVal && ln._boxGw && ln._boxQty) gwVal = Math.round(ln._boxGw * (num(ln.qty) / ln._boxQty) * 1000) / 1000;
      if (!gwVal && d.gw) gwVal = Math.round(d.gw * num(ln.qty) * 1000) / 1000;
      var nwVal = num(ln.nwTotal);
      if (!nwVal && d.nw) nwVal = Math.round(d.nw * num(ln.qty) * 1000) / 1000;
      /* v1.9.70 用户拍板：混装编号 F = 内部订单号-箱号（同箱多行共用），字母大写、编号唯一；
         与箱级信息「只在 F 组首行填箱数/尺寸/体积」的已填版规律严格同源 */
      var mixNo = (ln.orderNo && ln.boxNo)
        ? (s(ln.orderNo).toUpperCase() + '-' + s(ln.boxNo).toUpperCase()) : '';
      return { sku: ln.sku, nameCn: key, item: item, itemKey: itemKey,
        cells: { A: grp[key], B: so, C: po, D: terr, E: item, F: mixNo, G: '',
          H: num(ln.qty) || '', I: ln._first ? (num(ln.ctns) || 1) : '', J: '',
          K: nwVal || '', L: gwVal || '',
          M: ln._first ? (dm[0] || '') : '', N: ln._first ? (dm[1] || '') : '', O: ln._first ? (dm[2] || '') : '',
          P: ln._first ? (vol || '') : '', Q: 'CTN',
          R: '', S: '', T: '', U: '' } };
    });
    return { rows: rows, so: s(h.so), po: s(h.po), terr: s(h.territory) || 'FC01', unmapped: unmapped };
  }
  function fillAsos(ws, ctx) {
    var P = asosRows(ctx);
    P.rows.forEach(function (row, i) {
      var r = 5 + i;
      Object.keys(row.cells).forEach(function (c) {
        var v = row.cells[c];
        if (v !== '' && v !== null && v !== undefined) ws.getCell(c + r).value = v;
      });
    });
    return { detailRows: P.rows.length };
  }

  function fill(wb, ctx) {
    var ExcelJS = exceljs();
    if (!ExcelJS) throw new Error('ExcelJS 未加载');
    var ws = wb.getWorksheet('报关资料与ASN') || wb.worksheets[0];
    if (detectLayout(wb) === 'asos') return fillAsos(ws, ctx);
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

  return { fill: fill, packLines: packLines, detailRow: detailRow, DETAIL_COLS: DETAIL_COLS, DETAIL_START_ROW: DETAIL_START_ROW, setExcelJS: setExcelJS, detectLayout: detectLayout, fillAsos: fillAsos, asosRows: asosRows };
});

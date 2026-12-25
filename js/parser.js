/* L3 解析层：表头自动检测 + 别名词典列映射（源忠实：不造数据，剔空行） */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) module.exports = factory();
  else { root.TD = root.TD || {}; root.TD.parser = factory(); }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // ---------- 别名词典 ----------
  var JST_ALIASES = {
    orderNo:  ['内部单号', '内部订单号', '订单号', '聚水潭单号', '线上单号', 'ERP单号', '单号'],
    onlineNo: ['线上订单号', '网店订单号', '平台单号'],
    sku:      ['商家编码', '商品编码', 'SKU', 'sku', '规格编码', '商家SKU'],
    name:     ['商品名称', '品名', '货品名称', '名称'],
    qty:      ['数量', '下单数量', '销售数量'],
    price:    ['单价', '销售单价', '标准单价'],
    amount:   ['金额', '总金额', '销售金额', '应收金额'],
    buyer:    ['买家昵称', '客户名称', '买家', '客户', '分销商'],
    receiver: ['收货人', '收件人', '收货人姓名'],
    address:  ['收货地址', '地址', '详细地址'],
    country:  ['国家', '国家地区', '收货国家'],
    phone:    ['电话', '手机', '联系电话', '收货人电话'],
    shop:     ['店铺', '店铺名称', 'shop']
  };

  var PACKING_ALIASES = {
    boxNo:   ['箱号', '箱唛号', 'CTN NO', 'CARTON NO', 'Carton No', '箱子编号', 'NO.', '序号箱号'],
    orderNo: ['聚水潭单号', '内部单号', '订单号', '内部订单号', 'ERP单号', '关联单号', '单号'],
    sku:     ['商家编码', 'SKU', 'sku', '商品编码', '货号', '规格编码', '款号'],
    name:    ['商品名称', '品名', '英文品名', '货品名称', 'DESCRIPTION', 'Description'],
    qty:     ['数量', '装箱数量', 'QTY', 'Qty', 'PCS', '件数'],
    nw:      ['净重', '净重KG', 'N.W', 'N.W.', 'NW', 'N.W(KG)', '净重(KG)', '净重（KG）', '净重(kg)', '净重（kg）'],
    gw:      ['重量', '毛重', '毛重KG', 'G.W', 'G.W.', 'GW', 'G.W(KG)', '毛重(KG)', '毛重（KG）', '毛重(kg)', '毛重（kg）'],
    length:  ['长', '长CM', 'L', '长(CM)', '长（CM）', '长cm'],
    width:   ['宽', '宽CM', 'W', '宽(CM)', '宽（CM）', '宽cm'],
    height:  ['高', '高CM', 'H', '高(CM)', '高（CM）', '高cm'],
    volume:  ['体积', '体积CBM', 'CBM', '体积(CBM)', '立方', '方数', '体积重', '体积重(kg)', '体积重（kg）', '体积重KG'],
    boxSpec: ['纸箱规格', '箱规', '外箱规格', '纸箱尺寸', '外箱尺寸'],
    boxWeight: ['包装箱重量（千克）', '包装箱重量', '纸箱重量', '箱皮重', '箱重', 'boxWeight', 'Box Weight', 'Carton Weight', 'Tare Weight'],
    /* v1.9.67 ASOS 谷仓入库格式装箱清单专列（与 ASN 表头一一对应）：
       YAT***=S/O 入库单号｜MDA或ASN=P/O#｜目的国=Territory code（实际填仓库代码 FC01/FC04）｜SKU=ITEM#（ASOS 商品码） */
    asosSo: ['YAT***', 'YAT', 'YAT单号', '入库单号', '仓库入库单'],
    asosPo: ['MDA或ASN', 'MDA或ASN号', 'MDA', 'ASN单号'],
    asosTerr: ['目的国', 'TERRITORY CODE', 'TERRITORY', '仓库代码'],
    asosItem: ['ITEM#', 'ITEM NO', 'ITEM', 'ITEM CODE', 'SKU']
  };

  // ---------- 工具 ----------
  function cellText(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'object') {
      if (v.richText) return v.richText.map(function (t) { return t.text; }).join('');
      if (v.result !== undefined) return cellText(v.result);
      if (v.text !== undefined) return String(v.text);
      if (v instanceof Date) return v.toISOString().slice(0, 10);
      if (v.hyperlink) return String(v.text || v.hyperlink);
      return String(v);
    }
    return String(v);
  }
  function norm(s) { return cellText(s).replace(/\s+/g, '').replace(/[（(].*?[)）]/g, function (m) { return m; }); }
  function toNum(v) {
    var s = cellText(v).replace(/[,，\s]/g, '');
    if (s === '') return 0;
    var n = parseFloat(s);
    return isNaN(n) ? 0 : n;
  }

  /** ExcelJS worksheet → 二维数组（1-based转0-based，值已文本/原样保留） */
  function sheetToRows(ws) {
    var rows = [];
    ws.eachRow({ includeEmpty: true }, function (row, rowNumber) {
      var arr = [];
      row.eachCell({ includeEmpty: true }, function (cell, colNumber) {
        arr[colNumber - 1] = cell.value;
      });
      rows[rowNumber - 1] = arr;
    });
    for (var i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
    return rows;
  }

  /** 表头自动检测：扫前maxScan行，命中别名最多的行为表头行 */
  function scanHeader(rows, aliases, minHits, maxScan) {
    minHits = minHits || 2; maxScan = maxScan || 15;
    var best = { headerRow: -1, colMap: {}, hits: 0 };
    var keys = Object.keys(aliases);
    for (var r = 0; r < Math.min(rows.length, maxScan); r++) {
      var colMap = {}, hits = 0;
      for (var c = 0; c < (rows[r] || []).length; c++) {
        var t = norm(rows[r][c]);
        if (!t) continue;
        for (var k = 0; k < keys.length; k++) {
          var key = keys[k];
          if (colMap[key] !== undefined) continue;
          var al = aliases[key];
          for (var a = 0; a < al.length; a++) {
            if (t === al[a].replace(/\s+/g, '') || t.toUpperCase() === al[a].toUpperCase()) {
              colMap[key] = c; hits++; break;
            }
          }
        }
      }
      if (hits > best.hits) best = { headerRow: r, colMap: colMap, hits: hits };
    }
    if (best.hits < minHits) return null;
    return best;
  }

  /** 解析聚水潭订单导出：按 orderNo 聚合，明细行合并 */
  function parseJstOrders(rows) {
    var h = scanHeader(rows, JST_ALIASES, 3);
    if (!h) throw new Error('未识别到聚水潭订单表头（至少需含订单号/商家编码/数量等3列）');
    var cm = h.colMap;
    if (cm.orderNo === undefined) throw new Error('缺少订单号列');
    if (cm.sku === undefined) throw new Error('缺少商家编码/SKU列');
    if (cm.qty === undefined) throw new Error('缺少数量列');
    var map = {}, order;
    var lastNo = ''; // 合并单元格续行沿用上一单号
    for (var r = h.headerRow + 1; r < rows.length; r++) {
      var row = rows[r] || [];
      var no = cellText(row[cm.orderNo]).trim();
      var sku = cellText(row[cm.sku]).trim();
      var qty = toNum(row[cm.qty]);
      if (!no && !sku) continue;           // 空行剔除
      if (!no) no = lastNo;                // 续行
      if (!no || !sku || qty <= 0) continue; // 源忠实：无单号/无SKU/0数量剔除
      lastNo = no;
      order = map[no];
      if (!order) {
        order = map[no] = {
          orderNo: no, source: 'jst_import', items: [],
          buyer: cellText(row[cm.buyer] !== undefined ? row[cm.buyer] : '').trim(),
          receiver: cm.receiver !== undefined ? cellText(row[cm.receiver]).trim() : '',
          address: cm.address !== undefined ? cellText(row[cm.address]).trim() : '',
          country: cm.country !== undefined ? cellText(row[cm.country]).trim() : '',
          phone: cm.phone !== undefined ? cellText(row[cm.phone]).trim() : '',
          onlineNo: cm.onlineNo !== undefined ? cellText(row[cm.onlineNo]).trim() : ''
        };
      }
      var item = { sku: sku, qty: qty };
      if (cm.name !== undefined) item.name = cellText(row[cm.name]).trim();
      if (cm.price !== undefined) item.price = toNum(row[cm.price]);
      if (cm.amount !== undefined) item.amount = toNum(row[cm.amount]);
      // 同SKU合并
      var exist = null;
      for (var i = 0; i < order.items.length; i++) if (order.items[i].sku === sku && (order.items[i].price || 0) === (item.price || 0)) { exist = order.items[i]; break; }
      if (exist) { exist.qty += qty; exist.amount = (exist.amount || 0) + (item.amount || 0); }
      else order.items.push(item);
    }
    var list = Object.keys(map).map(function (k) { return map[k]; });
    if (!list.length) throw new Error('文件中没有有效订单行');
    return list;
  }

  /** 从「纸箱规格」字符串提取三个数字（如 58*38*37 / 60*30*40.5） */
  function parseBoxSpec(s) {
    var nums = cellText(s).match(/[\d.]+/g);
    if (!nums || nums.length < 3) return null;
    var vals = [];
    for (var i = 0; i < nums.length && vals.length < 3; i++) {
      var n = parseFloat(nums[i]);
      if (!isNaN(n) && n > 0) vals.push(n);
    }
    if (vals.length < 3) return null;
    return { length: vals[0], width: vals[1], height: vals[2] };
  }

  /** 解析装箱清单：逐箱行，源忠实（不造箱号，空行剔除，箱号续行沿用） */
  function parsePacking(rows, opts) {
    opts = opts || {};
    // v2026-08-09：净重自动算数据源 — 优先级：源文件 nw → 行/箱 boxWeight → box_specs[sku].weight → 固定值
    var boxSpecLib = opts.boxSpecLib || (typeof window !== 'undefined' && window.BOX_SPECS) || {};
    var fixedBoxWeight = +opts.fixedBoxWeight || 0;
    var h = scanHeader(rows, PACKING_ALIASES, 2);
    if (!h) throw new Error('未识别到装箱清单表头（至少需含箱号/SKU/数量等2列）');
    var cm = h.colMap;
    if (cm.sku === undefined) throw new Error('缺少SKU列');
    if (cm.qty === undefined) throw new Error('缺少数量列');
    // v2026-11-09 聚水潭简洁格式适配：表头仅命中 订单号/SKU/数量（箱号/重量/纸箱规格/体积重列无表头），
    // 按数据特征自动补列——三重特征校验（尺寸模式列强特征 + 小整数箱号列 + 数值重量列）防误伤，
    // 未命中全部特征时不做任何补全（纯 SKU 清单行为不变）
    var _gcFormat = false;
    if (cm.sku !== undefined && cm.qty !== undefined && cm.orderNo !== undefined &&
        cm.boxNo === undefined && cm.gw === undefined && cm.boxSpec === undefined && cm.volume === undefined) {
      var _maxC = 0;
      rows.slice(h.headerRow + 1, h.headerRow + 31).forEach(function (r) { _maxC = Math.max(_maxC, (r || []).length); });
      var _cand = {};
      for (var _c = 0; _c < _maxC; _c++) {
        if (_c === cm.sku || _c === cm.qty || _c === cm.orderNo) continue;
        _cand[_c] = { int: 0, num: 0, dim: 0, total: 0 };
      }
      rows.slice(h.headerRow + 1, h.headerRow + 31).forEach(function (r) {
        for (var _c in _cand) {
          var _v = cellText((r || [])[_c]).trim();
          if (!_v) continue;
          _cand[_c].total++;
          if (/^\d{1,3}$/.test(_v)) _cand[_c].int++;
          if (/^\d+(\.\d+)?$/.test(_v)) _cand[_c].num++;
          if (/^[\d.]+\s*[*×xX]\s*[\d.]+\s*[*×xX]\s*[\d.]+$/.test(_v)) _cand[_c].dim++;
        }
      });
      var _dimCol = -1;
      for (var _c in _cand) if (_cand[_c].dim >= 2 && (_dimCol === -1 || +_c < _dimCol)) _dimCol = +_c;
      if (_dimCol >= 0) {
        for (var _c = _dimCol - 1; _c >= 0; _c--) { // 箱号：尺寸列左侧最近的小整数列
          if (_cand[_c] && _cand[_c].total >= 2 && _cand[_c].int >= _cand[_c].total * 0.6) { cm.boxNo = +_c; break; }
        }
        for (var _c = _dimCol - 1; _c >= 0; _c--) { // 重量：尺寸列左侧最近的数值列（排除箱号列）
          if (_cand[_c] && _cand[_c].total >= 2 && _cand[_c].num >= _cand[_c].total * 0.6 && _c !== cm.boxNo) { cm.gw = +_c; break; }
        }
        for (var _c = _dimCol + 1; _c < _maxC; _c++) { // 体积重：尺寸列右侧最近的数值列
          if (_cand[_c] && _cand[_c].total >= 2 && _cand[_c].num >= _cand[_c].total * 0.6) { cm.volume = +_c; break; }
        }
        if (cm.gw !== undefined) cm.boxSpec = _dimCol;
        _gcFormat = true;
      }
    }
    var boxes = [], lastBox = '', lastNo = '';
    var lastAsosSo = '', lastAsosPo = '', lastAsosTerr = '', lastAsosItem = '';
    var seenBoxKey = {}; // 净重 fallback 用的「箱首行」标记（同箱 boxWeight 只减一次）
    for (var r = h.headerRow + 1; r < rows.length; r++) {
      var row = rows[r] || [];
      var sku = cellText(row[cm.sku]).trim();
      var qty = toNum(row[cm.qty]);
      var boxNo = cm.boxNo !== undefined ? cellText(row[cm.boxNo]).trim() : '';
      var orderNo = cm.orderNo !== undefined ? cellText(row[cm.orderNo]).trim() : '';
      // 合计行/空行剔除
      if (!sku) continue;
      if (/^(合计|总计|TOTAL|Total)/.test(sku)) continue;
      if (qty <= 0) continue;
      if (!boxNo) boxNo = lastBox; else lastBox = boxNo;
      if (!orderNo) orderNo = lastNo; else lastNo = orderNo;
      var b = { boxNo: boxNo, orderNo: orderNo, sku: sku, qty: qty };
      if (cm.name !== undefined) b.name = cellText(row[cm.name]).trim();
      if (cm.nw !== undefined) b.nw = toNum(row[cm.nw]);
      if (cm.gw !== undefined) b.gw = toNum(row[cm.gw]);
      if (cm.boxWeight !== undefined) b.boxWeight = toNum(row[cm.boxWeight]);
      // v2026-08-09：净重自动算 — 同箱首行用 (gw − boxWeight) 算 nw，后续行不重复减（兼容现有 totalNw 按行累加）
      if (!b.nw && b.gw) {
        var boxKey = String(orderNo == null ? '' : orderNo) + '/' + String(boxNo == null ? '' : boxNo).trim();
        if (!seenBoxKey[boxKey]) {
          var bw = b.boxWeight || (boxSpecLib[sku] || {}).weight || fixedBoxWeight;
          if (bw) {
            b.boxWeight = +bw;
            b.nw = Math.max(0, b.gw - b.boxWeight);
            seenBoxKey[boxKey] = 1;
          }
        }
      }
      if (cm.length !== undefined) b.length = toNum(row[cm.length]);
      if (cm.width !== undefined) b.width = toNum(row[cm.width]);
      if (cm.height !== undefined) b.height = toNum(row[cm.height]);
      if (cm.volume !== undefined) b.volume = toNum(row[cm.volume]);
      /* v1.9.67：ASOS 装箱清单的「体积重」列单位是 kg（= 长×宽×高/6000），不是 CBM——
         标记出来供引擎按箱规换算 CBM，避免把 13.59 当成 CBM 写进 ASN */
      if (cm.volume !== undefined) {
        var _vh = norm((rows[h.headerRow] || [])[cm.volume]);
        if (/体积重/.test(_vh)) b.volumeIsWeight = true;
      }
      /* v1.9.67：ASOS 谷仓入库格式专列（YAT/MDA/目的国/SKU）逐行带出，空则沿用上一行同列 */
      if (cm.asosSo !== undefined) { var _aso = cellText(row[cm.asosSo]).trim(); if (_aso) b.asosSo = _aso; else if (lastAsosSo) b.asosSo = lastAsosSo; else b.asosSo = ''; if (_aso) lastAsosSo = _aso; }
      if (cm.asosPo !== undefined) { var _apo = cellText(row[cm.asosPo]).trim(); if (_apo) b.asosPo = _apo; else if (lastAsosPo) b.asosPo = lastAsosPo; else b.asosPo = ''; if (_apo) lastAsosPo = _apo; }
      if (cm.asosTerr !== undefined) { var _att = cellText(row[cm.asosTerr]).trim(); if (_att) b.asosTerr = _att; else if (lastAsosTerr) b.asosTerr = lastAsosTerr; else b.asosTerr = ''; if (_att) lastAsosTerr = _att; }
      if (cm.asosItem !== undefined) { var _ait = cellText(row[cm.asosItem]).trim(); if (_ait) b.asosItem = _ait; else if (lastAsosItem) b.asosItem = lastAsosItem; else b.asosItem = ''; if (_ait) lastAsosItem = _ait; }
      if (cm.boxSpec !== undefined) b.boxSpec = cellText(row[cm.boxSpec]).trim();
      // 尺寸列缺失时，尝试从「纸箱规格」解析
      if ((!b.length || !b.width || !b.height) && b.boxSpec) {
        var spec = parseBoxSpec(b.boxSpec);
        if (spec) {
          if (!b.length) b.length = spec.length;
          if (!b.width) b.width = spec.width;
          if (!b.height) b.height = spec.height;
        }
      }
      // 体积列缺失时，用尺寸计算 CBM
      if ((b.volume === undefined || b.volume === 0) && b.length && b.width && b.height) {
        b.volume = Math.round(b.length * b.width * b.height / 1000000 * 10000) / 10000;
      }
      boxes.push(b);
    }
    if (!boxes.length) throw new Error('装箱清单中没有有效数据行');
    // v2026-11-09 简洁格式首箱箱号省略：开头连续空箱号行归属其后第一个非空箱号（仅简洁格式启用，不改变其他格式行为）
    if (_gcFormat && boxes[0] && !boxes[0].boxNo) {
      var _fb = '';
      for (var _i = 0; _i < boxes.length; _i++) { if (boxes[_i].boxNo) { _fb = boxes[_i].boxNo; break; } }
      if (_fb) { for (var _i = 0; _i < boxes.length; _i++) { if (boxes[_i].boxNo) break; boxes[_i].boxNo = _fb; } }
    }
    // v1.4.52：混装去重——毛重/体积/体积重是「箱」级属性，按唯一箱号只计一次，避免同箱多SKU重复累加
    var orderNos = {}, boxNos = {}, totalQty = 0, totalNw = 0, totalGw = 0, totalVol = 0, totalVolW = 0;
    var seenBox = {};
    boxes.forEach(function (b) {
      if (b.orderNo) orderNos[b.orderNo] = 1;
      var boxKey = String(b.orderNo == null ? '' : b.orderNo) + '/' + String(b.boxNo == null ? '' : b.boxNo).trim(); // v1.4.54：复合键，跨订单同箱号(1978182/1 与 1978183/1)不再误合并
      if (b.boxNo) boxNos[boxKey] = 1;
      totalQty += b.qty; totalNw += b.nw || 0;
      if (boxKey !== '/' && seenBox[boxKey]) return;   // 同一(订单/箱号)已在前面计过箱级重量/体积，跳过
      if (boxKey !== '/') seenBox[boxKey] = 1;
      totalGw += b.gw || 0;
      var L = Number(b.length) || 0, W = Number(b.width) || 0, H = Number(b.height) || 0;
      if (L && W && H) { totalVol += L * W * H / 1000000; totalVolW += L * W * H / 6000; }
      else { totalVol += Number(b.volume) || 0; totalVolW += Number(b.volumeWeight) || 0; }
    });
    return {
      boxes: boxes,
      orderNos: Object.keys(orderNos),
      totals: {
        boxCount: Object.keys(boxNos).length || boxes.length,
        qty: totalQty,
        nw: Math.round(totalNw * 1000) / 1000,
        gw: Math.round(totalGw * 1000) / 1000,
        volume: Math.round(totalVol * 10000) / 10000,
        volumeWeight: Math.round(totalVolW * 1000) / 1000
      }
    };
  }

  /** 简单内容hash（防重复导入） */
  function hashRows(rows) {
    var s = '';
    for (var r = 0; r < rows.length; r++) s += (rows[r] || []).map(cellText).join('|') + '\n';
    var h = 5381;
    for (var i = 0; i < s.length; i++) { h = ((h << 5) + h + s.charCodeAt(i)) | 0; }
    return 'h' + (h >>> 0).toString(36) + '_' + s.length;
  }

  // ---------- v1.6.39 收发货人批量导入解析 ----------
  // 两种模式自动识别：①表头模式（首行含别名词，tab 分隔）②多行文本块模式（名称↵街道↵城市 州 邮编↵国家↵电话）
  // 源忠实：不造数据——识别不了的行进 errors，由预览界面人工修正。
  var PARTY_FIELD_ALIASES = {
    name: ['名称', '客户名称', '收货人', '收货人名称', '收件人', '客户', 'name', 'Name', 'NAME'],
    company: ['公司', '公司名称', 'company', 'Company'],
    warehouseCode: ['仓库代码', '仓库编码', '仓库编号', 'DC编号', 'DC', 'Warehouse', 'WarehouseCode', 'warehouse code'],
    address: ['地址', '街道地址', '详细地址', '收货地址', 'address', 'Address', 'ADDRESS', 'Street', 'Street Address'],
    city: ['城市', 'city', 'City'],
    state: ['州', '省', '州/省', 'state', 'State', 'Province'],
    zip: ['邮编', '邮政编码', 'zip', 'Zip', 'ZIP', 'Postal Code', 'ZipCode'],
    country: ['国家', '国家地区', 'country', 'Country'],
    tel: ['电话', '联系电话', 'tel', 'Tel', 'TEL', 'Phone', 'phone', 'Telephone'],
    contact: ['联系人', 'contact', 'Contact'],
    email: ['邮箱', 'email', 'Email', 'E-mail']
  };
  var PARTY_STREET_RE = /^[0-9]+\s|(\b(RD|ST|STREET|DR|DRIVE|BLVD|BOULEVARD|COURT|CT|LANE|LN|WAY|AVENUE|AVE|HWY|PIKE|SUITE|STE|PARKWAY|CIR|TRL|TER)\b)/;
  var PARTY_CSZ_RE = /^([A-Za-z .'\-#&]+?)[ ,]+([A-Z]{2})[ ,]+(\d{5})(-\d{4})?\s*$/;
  var PARTY_COUNTRY_RE = /^(US|USA|U\.S\.?|UNITED STATES|美国)\s*$/i;
  var PARTY_TEL_RE = /^\+?[0-9(][0-9()\-. ]{5,}[0-9)]$/;
  var PARTY_SHIPTO_RE = /^ship\s*to\s*[:：]?\s*#?([0-9]+)\s*$/i;
  var PARTY_DC_RE = /\b(DC|FC|WH|仓库)\s*#?\s*([0-9]{2,6})\b/i;

  function _partyClassifyLine(line) {
    var t = line.trim();
    if (!t) return { k: 'blank' };
    if (PARTY_SHIPTO_RE.test(t)) return { k: 'shipto', code: t.match(PARTY_SHIPTO_RE)[1] };
    if (PARTY_COUNTRY_RE.test(t)) return { k: 'country', v: 'US' };
    if (PARTY_TEL_RE.test(t) && !/[A-Za-z]{3,}/.test(t)) return { k: 'tel', v: t };
    var csz = t.match(PARTY_CSZ_RE);
    if (csz) return { k: 'csz', city: csz[1].trim(), state: csz[2], zip: csz[3] };
    if (PARTY_STREET_RE.test(t) && t.length <= 80) return { k: 'street', v: t };
    return { k: 'name', v: t };
  }

  function parsePartyImport(text) {
    var raw = String(text || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
    if (!raw) return { mode: 'empty', rows: [], errors: ['内容为空'] };
    var lines = raw.split('\n');
    var first = lines[0] || '';
    function splitLine(line, d) {
      if (d === '\t') return line.split('\t');
      var out = [], cur2 = '', q = false;
      for (var i2 = 0; i2 < line.length; i2++) {
        var ch = line[i2];
        if (q) { if (ch === '"') { if (line[i2 + 1] === '"') { cur2 += '"'; i2++; } else q = false; } else cur2 += ch; }
        else if (ch === '"') q = true;
        else if (ch === ',') { out.push(cur2); cur2 = ''; }
        else cur2 += ch;
      }
      out.push(cur2);
      return out;
    }
    function pickDelim(line) {
      var cands = line.indexOf('\t') >= 0 ? ['\t'] : [];
      if (line.indexOf(',') >= 0) cands.push(',');
      for (var d = 0; d < cands.length; d++) {
        var heads = splitLine(line, cands[d]).map(function (s) { return s.trim(); });
        var hit = heads.filter(function (h) {
          return Object.keys(PARTY_FIELD_ALIASES).some(function (f) { return PARTY_FIELD_ALIASES[f].indexOf(h) >= 0; });
        }).length;
        if (hit >= 2) return cands[d];
      }
      return null;
    }
    var delim = pickDelim(first);
    if (delim) {
      var cols = splitLine(first, delim).map(function (s) { return s.trim(); });
      var colMap = {};
      cols.forEach(function (h, ci) {
        Object.keys(PARTY_FIELD_ALIASES).some(function (f) {
          if (PARTY_FIELD_ALIASES[f].indexOf(h) >= 0) { colMap[f] = ci; return true; }
          return false;
        });
      });
      var rows = [], errors = [];
      for (var li = 1; li < lines.length; li++) {
        if (!lines[li].trim()) continue;
        var cells = splitLine(lines[li], delim);
        var o = {};
        Object.keys(colMap).forEach(function (f) { o[f] = (cells[colMap[f]] || '').trim(); });
        if (!o.name) { errors.push('第 ' + (li + 1) + ' 行缺名称'); continue; }
        rows.push(o);
      }
      return { mode: 'header', rows: rows, errors: errors };
    }
    var blocks = [], cur = null;
    function flush() { if (cur && cur.name) blocks.push(cur); cur = null; }
    for (var i = 0; i < lines.length; i++) {
      var c = _partyClassifyLine(lines[i]);
      if (c.k === 'blank') continue;
      if (c.k === 'shipto') { flush(); cur = cur || { name: '', warehouseCode: c.code }; if (!cur.warehouseCode) cur.warehouseCode = c.code; continue; }
      if (c.k === 'name') {
        var dc = c.v.match(PARTY_DC_RE);
        if (!dc) dc = c.v.match(/^(?:[A-Za-z .&'-]+?)\s+(\d{2,6})\s+(?:DISTRIBUTION|DC|FC)\b/i);   // BELK 744 DISTRIBUTION CENTER 形态
        if (cur && cur.name) flush();
        if (!cur) cur = { name: '', warehouseCode: '' };
        if (!cur.name) cur.name = c.v;
        else if (c.v.length > cur.name.length) cur.name = c.v;
        if (dc && !cur.warehouseCode) cur.warehouseCode = dc[2] || dc[1];
        continue;
      }
      if (!cur) cur = { name: '', warehouseCode: '' };
      if (c.k === 'street' && !cur.address) cur.address = c.v;
      else if (c.k === 'csz') { if (!cur.city) { cur.city = c.city; cur.state = c.state; cur.zip = c.zip; } }
      else if (c.k === 'country') { cur.country = 'US'; }
      else if (c.k === 'tel') { if (!cur.tel) cur.tel = c.v; }
      else if (!cur.address) cur.address = c.v;
    }
    flush();
    var out = [], errs = [];
    blocks.forEach(function (b, bi) {
      if (!b.name) { errs.push('第 ' + (bi + 1) + ' 块缺名称（地址: ' + (b.address || '?') + '）'); return; }
      out.push(b);
    });
    return { mode: 'block', rows: out, errors: errs };
  }

  return {
    JST_ALIASES: JST_ALIASES,
    PACKING_ALIASES: PACKING_ALIASES,
    cellText: cellText,
    toNum: toNum,
    sheetToRows: sheetToRows,
    scanHeader: scanHeader,
    parseJstOrders: parseJstOrders,
    parsePacking: parsePacking,
    parsePartyImport: parsePartyImport,
    hashRows: hashRows
  };
});

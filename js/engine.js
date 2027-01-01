/* L5 生成引擎：数据组装 + ExcelJS模板占位符填充（{{field}} / {{items.xxx}} 明细行复制） */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) module.exports = factory();
  else { root.TD = root.TD || {}; root.TD.engine = factory(); }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var PH_RE = /\{\{\s*([A-Za-z0-9_.]+)\s*\}\}/g;

  // 取单元格纯文本（富文本合并为字符串；数字/其他类型返回 ''，调用方需自行处理数字）
  function cellString(cell) {
    var v = cell && cell.value;
    return (v && v.richText) ? v.richText.map(function (t) { return t.text; }).join('') : (typeof v === 'string' ? v : '');
  }

  /** 模板明细表头别名词典：把模板里真实列名映射到数据字段 */
  var HEADER_ALIASES = {
    no:      ['NO.', 'NO', '序号', '#', '项次'],
    orderNo: ['订单号', 'ORDER NO.', 'ORDER NO', 'ORDERNO', 'PO NO', 'PO NUMBER', '客户订单号'], // v1.6.62 通用申报要素模板：仓库用订单号列
    boxNo:   ['CTNR NO', 'CTNR NO.', 'CTNRNO', 'CTNR', 'CARTON NO', 'CARTON#', '箱号', 'CARTON', 'CTN#', '货箱编号', 'FBA箱号'],
    boxCount:['CTNS', 'CARTONS', '箱数', '件数', 'TYPES OF PKG', 'TYPESOFPKG', 'NO. AND TYPES OF PKG'],
    sku:     ['SKU', '款号', '商品编码', '商家编码', '货号', '规格编码', 'MODEL NO', 'MODELNO'],
    model:   ['MODEL', '型号', 'MODEL NO.', 'MODEL NO'],
    nameEn:  ['DESCRIPTION', 'DESCRIPTION OF GOODS', 'GOODS DESCRIPTION', '英文品名', '品名(英文)', '品名'],
    nameCn:  ['中文品名', '品名(中文)', '商品名称', '中文名称'],
    hsCode:  ['HS CODE', 'HSCODE', 'HS编码', '海关编码', 'TARIFF CODE'],
    qty:     ['QTY', '数量', '件数', 'PCS', 'QUANTITY', 'TOTAL QUANTITY'],
    unit:    ['UNIT', '单位', 'UOM'],
    price:   ['UNIT PRICE', '单价', 'PRICE', 'DECLARED VALUE', '采购价格', '采购价'],
    amount:  ['AMOUNT', '金额', 'TOTAL', 'TOTAL AMOUNT', 'TOTAL PRICE', '总申报价值', '申报价值', '申报总价/USD', '申报总价'],
    nw:      ['N.W', 'N.W.', 'NW', 'NET WEIGHT', '净重'],
    gw:      ['G.W', 'G.W.', 'GW', 'GROSS WEIGHT', '毛重', '货箱重量'], // v1.5.40 货箱重量=毛重（用户要求全模板通用）
    singleGw:['SINGLE GW', 'PER CTN G.W', 'WEIGHT/CTN', '单箱重量', '单箱毛重', 'WEIGHT PER CTN', '单箱重', '单箱重(KG)'],
    volume:  ['CBM', 'M3', 'VOL', 'MEAS', '体积', '尺码', 'MEAS\'T'],
    material:['MATERIAL', '材质', '质地', '成份', '成分'],
    usage:   ['用途', 'USE', 'USAGE', '用途说明', 'PURPOSE'],
    brand:   ['BRAND', '品牌'],
    origin:  ['ORIGIN', '原产地', '原产国', '产地', 'COUNTRY OF ORIGIN'],
    destCountry: ['目的国', '目的国家', 'DEST COUNTRY', 'DESTINATION', '目的港'], // v1.5.28 明细列头「目的国」→ items.destCountry（数据来自目的港国家）
    tradeCountry: ['贸易国', '贸易国（地区）', '贸易国家', 'TRADING COUNTRY', 'TRADE COUNTRY'], // v1.5.31 明细列头「贸易国（地区）」→ items.tradeCountry（=收货人国家中文名）
    tradeTerm: ['成交方式', '贸易条款', '成交条件', 'INCOTERMS', 'TRADE TERMS'], // v1.5.29 明细列头「成交方式 CIF/FOB」→ items.tradeTerm（=meta.incoterms）
    brandType: ['品牌类型', 'BRAND TYPE', '品牌类型（海关申报）'], // v1.5.32 明细列头「品牌类型」→ items.brandType（有品牌=4 境外品牌-其他）
    exportPrefer: ['出口享惠情况', '享惠情况', 'EXPORT PREFERENCE'], // v1.5.32 明细列头「出口享惠情况」→ items.exportPrefer（按目的国协定自动）
    dims: ['箱规', '装箱尺寸', '外箱尺寸', 'BOX SIZE', 'CARTON SIZE'], // 装箱尺寸（来自装箱单长宽高）
    productDims: ['产品尺寸', '尺寸', 'SIZE', 'DIMENSION', 'DIMS', '规格尺寸', '长×宽×高', '规格'], // v1.5.33 产品本身尺寸（SKU_DIMS，来源 JW PEI G Unit Q列「长高宽cm」）
    // v1.4.43 海运类模板「长/宽/高/产品图片/产品性质/备注」等 per-item 字段
    // 注意：alias 不再放单字母 'L'/'W'/'H'（normalizeHeader 去空格后会被任意含该字母的词误命中）
    lengthCm:['LENGTH', 'L(CM)', '长', '长CM'],
    widthCm: ['WIDTH',  'W(CM)', '宽', '宽CM'],
    heightCm:['HEIGHT', 'H(CM)', '高', '高CM'],
    imageUrl:['IMAGE', 'PHOTO', 'PICTURE', '图片', '产品图片', '商品图片'],
    // v1.4.48：中运通达等模板中英双语表头「Purpose(用途)/产品电池类型/是否带电(Y/N)/是否带磁(Y/N)/
    //          产品销售价格/图片链接/单个产品净重/币种」此前因 alias 缺失而整列空（已被 scanTemplate 兜底选中
    //          为明细表头，但列未映射任何字段 → 不写值）。补齐下列中英别名。
    productNature:['NATURE', 'PRODUCT NATURE', '性质', '产品性质'],
    batteryType:['BATTERY TYPE', 'POWERED', '电池类型', '产品电池类型', '电池'],
    electrified:['ELECTRIFIED', '是否带电', '带电(Y/N)', '带电'],
    magnetic:['MAGNETIC', '是否带磁', '带磁(Y/N)', '带磁'],
    productPrice:['产品价格', '产品销售价格', '产品销售价', '销售价格', '销售价', '零售价', 'RETAIL PRICE', 'SALE PRICE', 'UNIT PRICE'],
    productLink:['产品链接', '产品销售链接', '图片链接', '商品链接', '销售链接', 'LINK', 'URL', 'PRODUCT LINK'],
    singleNw:['单个产品净重', '单品净重', 'NET WT/PC', 'NET WEIGHT/PC'],
    currency:['CURRENCY', '币种', '货币'],
    remark:  ['REMARK', 'NOTES', 'NOTE', '备注', '说明'],
    // v1.6.62 通用申报要素模板：鞋底材质独立列（此前被 material 的'材质'子串吞掉填成主数据材质）
    soleMaterial: ['鞋底材质', 'SOLE MATERIAL']
  };

  function normalizeHeader(s) {
    return String(s || '').replace(/\s+/g, '').replace(/[（(].*?[)）]/g, '').replace(/[*※]+$/, '').toUpperCase();
  }
  function matchHeaderAlias(s) {
    var ns = normalizeHeader(s);
    if (!ns) return null;
    var keys = Object.keys(HEADER_ALIASES);
    var best = null, bestLen = 0;
    for (var i = 0; i < keys.length; i++) {
      var al = HEADER_ALIASES[keys[i]];
      for (var j = 0; j < al.length; j++) {
        var a = normalizeHeader(al[j]);
        if (!a) continue;
        // 完全匹配优先级最高，立刻返回
        if (ns === a) return keys[i];
        // 子串匹配时，只接受以单词边界开头/结尾的，避免 "UNIT PRICE" 被 "UNIT" 截胡
        var hit = ns.indexOf(a) >= 0 || a.indexOf(ns) >= 0;
        if (hit && a.length > bestLen) { best = keys[i]; bestLen = a.length; }
      }
    }
    return best;
  }

  function getPath(obj, path) {
    var parts = String(path).split('.');
    var cur = obj;
    for (var i = 0; i < parts.length; i++) {
      if (cur === null || cur === undefined) return undefined;
      cur = cur[parts[i]];
    }
    return cur;
  }
  function round(n, d) { var p = Math.pow(10, d); return Math.round((Number(n) || 0) * p) / p; }

  // v1.5.29 原产国显示：CN/CHN/CHINA → 「中国」（用户发票明细「原产国」列要求显示中文），空值也默认中国
  function _originLabel(v) {
    var s = String(v === undefined || v === null ? '' : v).trim().toUpperCase();
    if (!s || s === 'CN' || s === 'CHN' || s === 'CHINA' || s === 'CHINESE' || s === 'P.R.C') return '中国';
    return v;
  }

  // v1.5.31 目的港（pod）→ 目的国（中文国家名）。
  // 报关术语纠正：贸易国（地区）=收货人国家；目的国（运抵国）=目的港所在国家，与收货人无关。
  // pod 形式如 'US' / 'USLAX' / 'NEW YORK US' / '香港 HONG KONG HK'——取国家码（前2字母大写）查表，未命中原样返回。
  var _POD_COUNTRY = {
    US:'美国', USA:'美国', AMERICA:'美国',
    UK:'英国', GB:'英国', ENGLAND:'英国',
    CA:'加拿大', CANADA:'加拿大',
    AU:'澳大利亚', AUSTRALIA:'澳大利亚', NZ:'新西兰',
    HK:'中国香港', HONGKONG:'中国香港', 'HONG KONG':'中国香港', MO:'中国澳门', MACAU:'中国澳门', TW:'中国台湾', TAIWAN:'中国台湾', CHINA:'中国', CN:'中国', PRC:'中国',
    JP:'日本', JAPAN:'日本', KR:'韩国', KOREA:'韩国', KP:'朝鲜', MN:'蒙古', TH:'泰国', THAILAND:'泰国', VN:'越南', VIETNAM:'越南', MY:'马来西亚', MALAYSIA:'马来西亚',
    SG:'新加坡', SINGAPORE:'新加坡', ID:'印度尼西亚', INDONESIA:'印度尼西亚', PH:'菲律宾', PHILIPPINES:'菲律宾', MM:'缅甸', BURMA:'缅甸', KH:'柬埔寨', LA:'老挝', BN:'文莱',
    IN:'印度', INDIA:'印度', PK:'巴基斯坦', BD:'孟加拉', LK:'斯里兰卡', NP:'尼泊尔',
    DE:'德国', GERMANY:'德国', FR:'法国', FRANCE:'法国', IT:'意大利', ITALY:'意大利', ES:'西班牙', SPAIN:'西班牙', PT:'葡萄牙', NL:'荷兰', NETHERLANDS:'荷兰', BE:'比利时',
    AT:'奥地利', CH:'瑞士', SWITZERLAND:'瑞士', SE:'瑞典', NO:'挪威', DK:'丹麦', FI:'芬兰', PL:'波兰',
    CZ:'捷克', HU:'匈牙利', GR:'希腊', IE:'爱尔兰', RU:'俄罗斯', RUSSIA:'俄罗斯', UA:'乌克兰', TR:'土耳其', TURKEY:'土耳其',
    AE:'阿联酋', SA:'沙特阿拉伯', IL:'以色列', EG:'埃及', EGYPT:'埃及', ZA:'南非', KE:'肯尼亚',
    MX:'墨西哥', MEXICO:'墨西哥', BR:'巴西', BRAZIL:'巴西', AR:'阿根廷', CL:'智利', CO:'哥伦比亚', PE:'秘鲁',
    MA:'摩洛哥', NG:'尼日利亚', ET:'埃塞俄比亚'
  };
  function _podCountry(pod) {
    var p = String(pod === undefined || pod === null ? '' : pod).toUpperCase().trim();
    if (!p) return '';
    // v1.5.31：从 pod 中提取所有大写单词（如 'SHENZHEN CHINA' → ['SHENZHEN','CHINA']），按顺序查表（优先匹配末尾词）
    var words = p.match(/\b[A-Z]{2,}\b/g) || [];
    // 倒序匹配：优先匹配 pod 末尾的国家词（'SHENZHEN CHINA' → CHINA；'NEW YORK US' → US；'HONG KONG HK' → HK）
    for (var i = words.length - 1; i >= 0; i--) {
      var w = words[i];
      if (_POD_COUNTRY[w]) return _POD_COUNTRY[w];
      // 截前2字母作为国家码兜底（USLAX→US）
      var cc2 = w.slice(0, 2);
      if (_POD_COUNTRY[cc2]) return _POD_COUNTRY[cc2];
    }
    return pod || '';
  }

  // v1.5.32 出口享惠情况：按目的国（中文名）匹配中国签署的自贸协定。未命中默认「无」。
  // 说明：享惠需目的国与中国签有协定且货物符合原产地规则，系统仅按目的国给出申报建议，declareMap 显式值优先。
  var _EXPORT_PREFER = {
    '美国':'无','英国':'无','德国':'无','法国':'无','意大利':'无','西班牙':'无','葡萄牙':'无','荷兰':'无','比利时':'无',
    '奥地利':'无','瑞士':'无','瑞典':'无','挪威':'无','丹麦':'无','芬兰':'无','波兰':'无','捷克':'无','匈牙利':'无',
    '希腊':'无','爱尔兰':'无','俄罗斯':'无','乌克兰':'无','土耳其':'无','阿联酋':'无','沙特阿拉伯':'无','以色列':'无',
    '埃及':'无','南非':'无','肯尼亚':'无','墨西哥':'无','巴西':'无','阿根廷':'无','哥伦比亚':'无','印度':'无','尼泊尔':'无',
    '加拿大':'无','中国台湾':'无','朝鲜':'无','蒙古':'无','摩洛哥':'无','尼日利亚':'无','埃塞俄比亚':'无',
    '智利':'中国-智利自贸协定','秘鲁':'中国-秘鲁自贸协定','巴基斯坦':'中国-巴基斯坦自贸协定',
    '孟加拉':'亚太贸易协定','斯里兰卡':'亚太贸易协定','老挝':'亚太贸易协定',
    '澳大利亚':'中国-澳大利亚自贸协定','新西兰':'中国-新西兰自贸协定',
    '中国香港':'CEPA','中国澳门':'CEPA',
    '日本':'RCEP','韩国':'中国-韩国自贸协定',
    '泰国':'中国-东盟自贸区','越南':'中国-东盟自贸区','马来西亚':'中国-东盟自贸区','印度尼西亚':'中国-东盟自贸区',
    '菲律宾':'中国-东盟自贸区','缅甸':'中国-东盟自贸区','柬埔寨':'中国-东盟自贸区','文莱':'中国-东盟自贸区',
    '新加坡':'中国-新加坡自贸协定'
  };
  function _exportPreferLabel(destCountry) {
    var s = String(destCountry === undefined || destCountry === null ? '' : destCountry).trim();
    if (!s) return '';
    return _EXPORT_PREFER[s] !== undefined ? _EXPORT_PREFER[s] : '无';
  }

  /** 金额大写（美元英文） */
  function amountInWords(n, currency) {
    currency = currency || 'USD';
    var ones = ['', 'ONE', 'TWO', 'THREE', 'FOUR', 'FIVE', 'SIX', 'SEVEN', 'EIGHT', 'NINE', 'TEN', 'ELEVEN', 'TWELVE', 'THIRTEEN', 'FOURTEEN', 'FIFTEEN', 'SIXTEEN', 'SEVENTEEN', 'EIGHTEEN', 'NINETEEN'];
    var tens = ['', '', 'TWENTY', 'THIRTY', 'FORTY', 'FIFTY', 'SIXTY', 'SEVENTY', 'EIGHTY', 'NINETY'];
    function three(num) {
      var s = '';
      if (num >= 100) { s += ones[Math.floor(num / 100)] + ' HUNDRED'; num %= 100; if (num) s += ' AND '; }
      if (num >= 20) { s += tens[Math.floor(num / 10)]; num %= 10; if (num) s += '-' + ones[num]; }
      else if (num > 0) s += ones[num];
      return s;
    }
    var int = Math.floor(Math.abs(n)), cents = Math.round((Math.abs(n) - int) * 100);
    if (int === 0 && cents === 0) return 'ZERO ' + currency;
    var parts = [], units = ['', ' THOUSAND', ' MILLION', ' BILLION'], ui = 0;
    while (int > 0) { var seg = int % 1000; if (seg) parts.unshift(three(seg) + units[ui]); int = Math.floor(int / 1000); ui++; }
    var s = 'SAY ' + (currency === 'USD' ? 'US DOLLARS ' : currency + ' ') + (parts.join(' ') || 'ZERO');
    s += cents ? ' AND CENTS ' + three(cents) + ' ONLY' : ' ONLY';
    return s;
  }

  /**
   * 组装单证数据：orders(多单合并) + packing + meta(表头字段) + parties + declareMap
   * 返回统一 data：header字段 + items[] + totals
   */
  function buildDocData(opts) {
    var orders = opts.orders || [], packing = opts.packing || null;
    var meta = opts.meta || {}, shipper = opts.shipper || {}, consignee = opts.consignee || {}, notify = opts.notify || null;
    var declareMap = opts.declareMap || {};

    // v1.6.51 递延申报价逆算（用户需求：仅导出时应用，主数据申报价永不改写）
    //   数据源=独立价格表 window.SKU_PRICES（js/price_data.js，Shopify 分国别抓价）
    //   取价=目的国站点优先(opts.deferSrc==='dest')，无则回退美国主站(标记 FB:)，再无则 price=0（UI 层拦截）
    //   币种：站点价非 USD 时按 opts.fx 当日汇率折算，再乘 opts.deferRate 比例
    var _deferMissing = [];
    var _CN2CC = { '美国': 'US', '英国': 'GB', '德国': 'DE', '法国': 'FR', '意大利': 'IT', '西班牙': 'ES', '荷兰': 'NL', '比利时': 'BE', '波兰': 'PL', '瑞典': 'SE', '捷克': 'CZ', '奥地利': 'AT', '爱尔兰': 'IE', '葡萄牙': 'PT', '加拿大': 'CA', '澳大利亚': 'AU', '日本': 'JP', '阿联酋': 'AE', '沙特阿拉伯': 'SA' };
    function _deferPriceOf(sku) {
      var key = String(sku).trim();
      var SP = window.SKU_PRICES || {};
      var rec = SP[key] || SP[key.toUpperCase()];
      if (!rec || !rec.prices) { if (_deferMissing.indexOf(key) < 0) _deferMissing.push(key); return 0; }
      var _dc = String(destCountry || '').trim();
      var code = (opts.deferSrc === 'US') ? 'US'
        : (_CN2CC[_dc] || (/^[A-Za-z]{2}$/.test(_dc) ? _dc.toUpperCase() : null) || 'US');
      var entry = rec.prices[code];
      if (!entry && opts.deferSrc !== 'US') { entry = rec.prices['US']; if (_deferMissing.indexOf('FB:' + key) < 0) _deferMissing.push('FB:' + key); }
      if (!entry) { if (_deferMissing.indexOf(key) < 0) _deferMissing.push(key); return 0; }
      var p = parseFloat(entry[0]) || 0;
      var cur = entry[1] || 'USD';
      if (cur !== 'USD' && opts.fx && opts.fx[cur + '_USD']) p = p * opts.fx[cur + '_USD'];
      return Math.round(p * ((Number(opts.deferRate) || 0) / 100) * 100) / 100;
    }
    function _deferPage(sku) {
      var key = String(sku).trim();
      var SP = window.SKU_PRICES || {};
      var rec = SP[key] || SP[key.toUpperCase()];
      if (!rec || !rec.prices) return null;
      var code = (opts.deferSrc === 'US') ? 'US' : (_CN2CC[String(destCountry || '').trim()] || (/^[A-Za-z]{2}$/.test(String(destCountry || '').trim()) ? String(destCountry).trim().toUpperCase() : null) || 'US');
      var entry = rec.prices[code];
      if (!entry && opts.deferSrc !== 'US') entry = rec.prices['US'];
      if (!entry) return null;
      // v1.6.56 链接带 country 参数：点开即对应站点定价视图（与页面价自洽，税代核验所见即所得）
      var lk = rec.link || '';
      if (lk && code && code !== 'US') lk = lk + (lk.indexOf('?') >= 0 ? '&' : '?') + 'country=' + code;
      return { price: parseFloat(entry[0]) || 0, currency: entry[1] || 'USD', url: lk, code: code };
    }
    function _deferLink(sku) {
      var pg = _deferPage(sku);
      return pg ? (pg.url || '') : '';
    }

    // 订单号列表
    var orderList = [];
    orders.forEach(function (o) { orderList.push(o.orderNo); });

    // 明细：方案A——模板需要箱号/尺寸(boxNo/length/width/height)且关联了装箱清单时，按「箱×SKU」逐行展开
    var boxMode = !!(opts.boxMode && packing && (packing.boxes || []).length);

    // 前置：按 SKU 聚合订单价格/币种/参考号
    var priceBySku = {}, currencyBySku = {}, orderSkuQty = {};
    orders.forEach(function (o) {
      (o.items || []).forEach(function (it) {
        var sku = String(it.sku).trim();
        var p = Number(it.price);
        if (p > 0 && priceBySku[sku] === undefined) priceBySku[sku] = p;
        if (it.currency && currencyBySku[sku] === undefined) currencyBySku[sku] = it.currency;
        if (!orderSkuQty[sku]) orderSkuQty[sku] = 0;
        orderSkuQty[sku] += Number(it.qty) || 0;
      });
    });
    // v1.6.44 SKU 大小写不敏感匹配 + 导出统一大写：
    //   匹配=精确键优先、miss 走大写镜像兜底（declareMap/price/currency/orderItem）；
    //   显示=主数据 SKU 原文、未命中则上传原文 toUpperCase——导出 SKU 列恒为大写。
    //   内部聚合键（boxAgg/pkAgg/agg/_firstSkuSet/_skuSeq）保持原文不动，统计与排序口径零变化。
    function _mirror(map) {
      var m = {};
      Object.keys(map).forEach(function (k) {
        var u = String(k).trim().toUpperCase();
        if (u && m[u] === undefined) m[u] = map[k];
      });
      return m;
    }
    function _ci(map, up, sku) {
      var k = String(sku == null ? '' : sku).trim();
      if (map[k] !== undefined) return map[k];
      return up[String(k).toUpperCase()];
    }
    var _decUp = _mirror(declareMap);
    var priceBySkuUp = _mirror(priceBySku), currencyBySkuUp = _mirror(currencyBySku);
    function _dec(sku) { return _ci(declareMap, _decUp, sku) || {}; }
    function _displaySku(sku, d) {
      var canon = (d && d.sku != null && d.sku !== '') ? String(d.sku) : String(sku == null ? '' : sku);
      return canon.trim().toUpperCase();
    }
    var refId = meta.refId || (orderList.length ? orderList[0] : '');
    var destCountry = _podCountry(meta.pod) || (consignee && consignee.country) || '';
    // v1.5.31 贸易国（地区）=收货人所在国家（中文名）：与目的国（目的港国家）语义分离
    var tradeCountry = _podCountry(consignee && consignee.country) || (consignee && consignee.country) || '';
    var tradeTerm = meta.incoterms || '';

    // 按 SKU 聚合装箱信息（箱数、总净毛重、体积、第一箱尺寸）
    var boxAgg = {};
    if (packing) {
      (packing.boxes || []).forEach(function (b) {
        var sku = String(b.sku == null ? '' : b.sku).trim();
        if (!sku) return;
        if (!boxAgg[sku]) boxAgg[sku] = { count: 0, qty: 0, nw: 0, gw: 0, volume: 0, volumeWeight: 0, firstDims: '', firstBoxSpec: '' };
        var L = Number(b.length) || 0, W = Number(b.width) || 0, H = Number(b.height) || 0;
        var vol = (L && W && H) ? round(L * W * H / 1000000, 6) : 0;
        var volW = (L && W && H) ? round(L * W * H / 6000, 3) : 0;
        var dims = (L && W && H) ? (L + '×' + W + '×' + H) : '';
        boxAgg[sku].count += 1;
        boxAgg[sku].qty += Number(b.qty) || 0;
        boxAgg[sku].nw += Number(b.nw) || 0;
        boxAgg[sku].gw += Number(b.gw) || 0;
        boxAgg[sku].volume += vol;
        boxAgg[sku].volumeWeight += volW;
        if (!boxAgg[sku].firstDims && dims) { boxAgg[sku].firstDims = dims; boxAgg[sku].firstBoxSpec = dims; }
      });
      // v1.5.30 混箱箱数去重：构建「每箱首个 SKU」集合。
      // 混箱（一箱多 SKU）时 boxAgg[sku].count 会把同一箱同时计给每个 SKU（A/B 同箱各 count=1），
      // 若每行都写箱数 1 → 总箱数虚高。仅让「该箱首个 SKU」的行显示箱数，其余行留空。
      var _boxSkus = {};
      (packing.boxes || []).forEach(function (b2) {
        var sku2 = String(b2.sku == null ? '' : b2.sku).trim();
        var bk2 = String(b2.orderNo == null ? '' : b2.orderNo) + '/' + String(b2.boxNo == null ? '' : b2.boxNo).trim();
        if (!sku2 || bk2 === '/') return;
        var lst = _boxSkus[bk2] || (_boxSkus[bk2] = []);
        if (lst.indexOf(sku2) < 0) lst.push(sku2);
      });
      var _firstSkuSet = {};
      Object.keys(_boxSkus).forEach(function (k) { var f = _boxSkus[k][0]; if (f) _firstSkuSet[f] = true; });
    }

    function makeItemCore(sku, d, itR) {
      itR = itR || {};
      var price = opts.deferMode ? _deferPriceOf(sku)
        : ((_ci(priceBySku, priceBySkuUp, sku) !== undefined) ? _ci(priceBySku, priceBySkuUp, sku) : (d.declarePrice || 0));
      var currency = _ci(currencyBySku, currencyBySkuUp, sku) || d.currency || meta.currency || 'USD';
      // v1.4.43: 回退到订单 item 的字段（declareMap 缺字段时不再丢品名/材质等）
      //          同时新增 lengthCm/widthCm/heightCm/singleGw/imageUrl/remark 出口供明细 per-item 列填充
      function _pick(k) { return (d[k] !== undefined && d[k] !== '') ? d[k] : (itR[k] !== undefined && itR[k] !== '' ? itR[k] : ''); }
      return {
        sku: _displaySku(sku, d),
        _skuRaw: sku,
        model: _pick('model') || sku,
        nameEn: _pick('nameEn'), nameCn: _pick('nameCn'),
        hsCode: _pick('hsCode'), material: _pick('material'), usage: _pick('usage'), brand: _pick('brand'),
        lengthCm: _pick('lengthCm') || _pick('length'),
        widthCm:  _pick('widthCm')  || _pick('width'),
        heightCm: _pick('heightCm') || _pick('height'),
        singleGw: _pick('singleGw'),
        imageUrl: _pick('imageUrl') || _pick('image') || _pick('photo'),
        remark:   _pick('remark')   || _pick('note'),
        productNature: _pick('productNature') || _pick('batteryType') || _pick('nature'),
        productPrice: (function () {
          var _pg = opts.linkSheet ? _deferPage(sku) : null;
          if (!_pg) return d.productPrice || d.retailPrice || d.salePrice || itR.productPrice || '';
          // v1.6.60 销售价折算为申报币种（模板币种 USD）：与申报单价同币种，税代直接对照 25% 比例
          if (_pg.currency !== 'USD' && opts.fx && opts.fx[_pg.currency + '_USD']) return Math.round(_pg.price * opts.fx[_pg.currency + '_USD'] * 100) / 100;
          return _pg.price;
        })(),
        productPriceCurrency: (function () { var _pg = opts.deferPage ? _deferPage(sku) : null; return _pg ? _pg.currency : ''; })(),
        productLink: d.productLink || d.link || d.url || itR.productLink || (opts.linkSheet ? _deferLink(sku) : ''),
        soleMaterial: _pick('soleMaterial'),
        singleNw: d.singleNw || d.netWeightPerPc || d.nwPerPc || itR.singleNw || '',
        price: price, unit: d.unit || itR.unit || 'PCS', origin: _originLabel(d.origin || itR.origin || 'CN'),
        electrified: (d.electrified != null && d.electrified !== '') ? d.electrified : (itR.electrified != null ? itR.electrified : '否'),
        magnetic: (d.magnetic != null && d.magnetic !== '') ? d.magnetic : (itR.magnetic != null ? itR.magnetic : '否'),
        asin: d.asin || itR.asin || '', fnsku: d.fnsku || itR.fnsku || sku, note: d.note || itR.note || '', costPrice: d.costPrice || itR.costPrice || '',
        currency: currency, destCountry: destCountry, tradeCountry: tradeCountry, refId: refId,
        condition: d.condition || itR.condition || 'NEW', exportPrefer: d.exportPrefer || itR.exportPrefer || _exportPreferLabel(destCountry), tradeTerm: tradeTerm,
        // v1.5.32 品牌类型：有品牌(如 JW PEI)=境外品牌（其他）→4；无品牌→0。declareMap 显式 brandType 优先。
        brandType: d.brandType || itR.brandType || ((d.brand || itR.brand) ? '4' : '0'),
        // v1.5.33 产品本身尺寸（长*宽*高 cm）：declareMap 显式优先 → SKU_DIMS(源 JW PEI G Unit Q列) 兜底；与 dims(装箱尺寸) 语义分离
        productDims: d.productDims || itR.productDims || ((typeof window !== 'undefined' && window.SKU_DIMS && window.SKU_DIMS[sku]) || ''),
        batteryType: d.batteryType || itR.batteryType || '',
        taxNo: d.taxNo || itR.taxNo || '',
        shippingMarks: '', poNo: refId, manufacturer: d.manufacturer || itR.manufacturer || ''
      };
    }

    // ===== v1.4.60 明细排序：多订单合并时严格按「订单顺序 → 箱号数值顺序 → 装箱清单原始行序」=====
    // 业务规则：订单A(1..5箱) + 订单B(1..8箱) 合并成一张发票时，必须先完整列出 A 的 1-5 箱，
    // 再列 B 的 1-8 箱。旧实现用 boxNo 字符串比较且不分订单，会出现 A1,B1,A2,B2... 或 1,10,11,2 的乱序。
    var _ordSeq = {}, _ordN = 0;
    orderList.forEach(function (o) {
      var k = String(o == null ? '' : o).trim();
      if (_ordSeq[k] === undefined) _ordSeq[k] = _ordN++;
    });
    // 装箱清单里出现但不在订单列表中的订单号：按其在清单中首次出现顺序，排在已知订单之后
    (packing && packing.boxes || []).forEach(function (b) {
      var k = String(b.orderNo == null ? '' : b.orderNo).trim();
      if (_ordSeq[k] === undefined) _ordSeq[k] = 1000 + (_ordN++);
    });
    function _ordRank(orderNo) {
      var k = String(orderNo == null ? '' : orderNo).trim();
      var v = _ordSeq[k];
      return (v === undefined) ? 99999 : v;
    }
    /** 箱号数值化：'1'→1, 'B2'→2, '箱-10'→10, 'A-1'→1；无数字返回 NaN */
    function _boxNum(v) {
      var m = String(v == null ? '' : v).match(/(\d+(?:\.\d+)?)/);
      return m ? parseFloat(m[1]) : NaN;
    }
    /** 装箱行比较器：订单序 → 箱号数值 → 箱号原文 → 清单原始行序 */
    function _boxRowCmp(a, b) {
      var ao = _ordRank(a.orderNo), bo = _ordRank(b.orderNo);
      if (ao !== bo) return ao - bo;
      var an = _boxNum(a.boxNo), bn = _boxNum(b.boxNo);
      var aNaN = isNaN(an), bNaN = isNaN(bn);
      if (aNaN !== bNaN) return aNaN ? 1 : -1;       // 无数字箱号排最后
      if (!aNaN && an !== bn) return an - bn;         // 数值升序：1,2,...,9,10,11
      var as = String(a.boxNo == null ? '' : a.boxNo), bs = String(b.boxNo == null ? '' : b.boxNo);
      if (as !== bs) return as < bs ? -1 : 1;         // 数值相同（如 A1/B1）按原文
      return (a._ri || 0) - (b._ri || 0);             // 同订单同箱多 SKU：保持清单原始行顺序
    }

    var items = [];
    if (boxMode) {
      // 箱级规格归并：装箱清单只在「每箱首行」写 重量/长/宽/高，需按 订单号/箱号 聚合到该箱全部 SKU 行，
      // 否则非首行 SKU 的 单箱重量/长/宽/高 全空（模板「单箱重量(kg)」「长(cm)」等列按箱×SKU 展开后只有首行有值）。
      // 注意：仅用于明细「单箱重量/尺寸」展示列；it.gw/it.nw 仍保持「每行 per-SKU 装箱值」(首行有、其余0)，
      // 这样下方 totals 按行累加 = 各箱首行重量之和 = 总毛重，不会被箱重在多行重复放大。
      var boxSpecMap = {};
      (packing.boxes || []).forEach(function (b0) {
        var bk = String(b0.orderNo == null ? '' : b0.orderNo) + '/' + String(b0.boxNo == null ? '' : b0.boxNo).trim();
        if (bk === '/') bk = '@row' + Math.random();
        if (!boxSpecMap[bk]) boxSpecMap[bk] = { gw: 0, nw: 0, length: '', width: '', height: '', _set: false };
        if (!boxSpecMap[bk]._set && (Number(b0.gw) || Number(b0.length))) {
          boxSpecMap[bk].gw = Number(b0.gw) || 0;
          boxSpecMap[bk].nw = Number(b0.nw) || 0;
          boxSpecMap[bk].length = b0.length || '';
          boxSpecMap[bk].width = b0.width || '';
          boxSpecMap[bk].height = b0.height || '';
          boxSpecMap[bk]._set = true;
        }
      });
      // v1.4.65：boxMode 品名回退——装箱单只有 SKU，品名权威源=declareMap(申报表)；
      // 但 declareMap 缺该 SKU 时回退订单 items 的 name/nameEn/nameCn（聚水潭导入订单带 name），
      // 避免模板有品名列却留空（用户「模板里有的都得填」原则；与 v1.4.61 goodsSummary 回退一致）。
      var orderItemBySku = {}, orderItemBySkuUp = {};
      orders.forEach(function (o) {
        (o.items || []).forEach(function (it) {
          var sk = String(it.sku == null ? '' : it.sku).trim();
          if (!sk || orderItemBySku[sk]) return;
          var r = {};
          Object.keys(it).forEach(function (k) { r[k] = it[k]; });
          if (!r.nameEn && it.name) r.nameEn = it.name;
          if (!r.nameCn && it.name) r.nameCn = it.name;
          orderItemBySku[sk] = r;
          var _skU = sk.toUpperCase();
          if (orderItemBySkuUp[_skU] === undefined) orderItemBySkuUp[_skU] = r;
        });
      });
      items = (packing.boxes || []).map(function (b, _ri) {
        var sku = String(b.sku == null ? '' : b.sku).trim();
        var d = _dec(sku); // v1.6.44 大小写不敏感
        var bk = String(b.orderNo == null ? '' : b.orderNo) + '/' + String(b.boxNo == null ? '' : b.boxNo).trim();
        var spec = boxSpecMap[bk] || {};
        var L = Number(spec.length) || Number(b.length) || 0, W = Number(spec.width) || Number(b.width) || 0, H = Number(spec.height) || Number(b.height) || 0;
        var dims = (L && W && H) ? (L + '×' + W + '×' + H) : (b.boxSpec || '');
        var volW = (L && W && H) ? round(L * W * H / 6000, 3) : (b.volumeWeight || 0);
        var vol = (L && W && H) ? round(L * W * H / 1000000, 6) : 0;
        var it = makeItemCore(sku, d, _ci(orderItemBySku, orderItemBySkuUp, sku));
        it.boxNo = b.boxNo || ''; it.boxSpec = dims; it.dims = dims;
        it.length = L || ''; it.width = W || ''; it.height = H || '';
        // v1.4.47：boxMode 直接把箱规同步给 per-item 长/宽/高/单箱重字段（模板列映射的是 lengthCm/... 而非 length）
        // v1.4.56：箱级规格按 订单号/箱号 归并，非首行 SKU 也拿到整箱重量/尺寸
        it.lengthCm = L || ''; it.widthCm = W || ''; it.heightCm = H || '';
        it.singleGw = (spec.gw || Number(b.gw)) || 0;
        it.volume = vol; it.volumeWeight = volW;
        it.boxCount = 1; it.ctns = 1;
        it.qty = Number(b.qty) || 0; it.amount = round(it.qty * it.price, 2);
        // v1.4.58：总箱单个产品数量 = 单箱数量 × 箱数（boxMode 每行 = 1箱×SKU，boxCount=1）
        it.totalBoxQty = round(it.qty * (it.boxCount || 1), 0);
        // v1.6.64 箱模式净毛重三层：①行级原值存档 _rowGw/_rowNw（totals 仍按行级累加，防整箱称重被多行重复放大）
        // ②展示值=箱级归并(spec.gw/nw，每箱首行称重值铺满该箱全部行，与通用申报要素类按行模板口径一致)
        // ③箱级与行级都无值时回退主数据单件×该行数量（对齐非箱模式既有回退），杜绝净毛重 0
        it._rowGw = Number(b.gw) || 0; it._rowNw = Number(b.nw) || 0;
        it._weightSource = (spec.gw || spec.nw || it._rowGw || it._rowNw) ? 'packing' : 'master';
        // v1.8.2（用户 2026-11-23 拍板，仅 kind=invoice 且 carrier=通用 的发票线）：行级净重=主数据单件×数量（2位小数）；
        // 非通用发票线维持 v1.6.64 口径（箱级归并铺满→行级→主数据回退），零影响
        it._rawFill = (opts.kind === 'invoice' && opts.templateCarrier === '通用');
        if (it._rawFill && (d.nw || 0) > 0) {
          it.nw = round((d.nw || 0) * it.qty, 2);
        } else {
          it.nw = (spec.nw || it._rowNw) || round((d.nw || 0) * it.qty, 3);
        }
        it.gw = (spec.gw || it._rowGw) || round((d.gw || 0) * it.qty, 3);
        it.boxNw = it.nw;
        // v1.4.60：保留排序键（订单号 + 装箱清单原始行序）
        it.orderNo = String(b.orderNo == null ? '' : b.orderNo).trim();
        it._ri = _ri;
        return it;
      });
      // v1.4.60：订单顺序 → 箱号数值顺序 → 清单原始行序（A的1..5箱全列完再列B的1..8箱）
      items.sort(_boxRowCmp);
      // v1.4.62：标记每箱首行（箱数仅首行显示，避免混装 N 行被误读为 N 箱）
      var _seenBox = {};
      items.forEach(function (it) {
        var bk = String(it.orderNo || '') + '/' + String(it.boxNo || '');
        it._firstOfBox = !_seenBox[bk];
        _seenBox[bk] = true;
      });
      // v1.6.43 多订单合并箱号前缀（仅显示层）：本票装箱清单去重后 ≥2 个订单号时，
      // 箱号显示为「订单号-原箱号」（如 1834331-1），用于区分跨订单重复箱号；
      // 单订单（≤1 个订单号）保持原箱号不变。原值保留 _boxNoRaw 供审计复核。
      // 注：排序/箱级规格归并/_firstOfBox 标记均已完成不受影响；audit 箱号连续性
      // 校验只认纯整数（v1.6.26），带前缀值自动跳过不误报。
      (function () {
        var _ordSet = {};
        (packing.boxes || []).forEach(function (b3) {
          var _k3 = String(b3.orderNo == null ? '' : b3.orderNo).trim();
          if (_k3) _ordSet[_k3] = 1;
        });
        var _multiOrder = Object.keys(_ordSet).length > 1;
        items.forEach(function (it) {
          var raw = String(it.boxNo == null ? '' : it.boxNo).trim();
          it._boxNoRaw = raw;
          if (!_multiOrder || !raw) return;
          var on = String(it.orderNo == null ? '' : it.orderNo).trim();
          if (!on) return; // 该行无订单号：留空原值，不造数
          it.boxNo = on + '-' + raw;
        });
      })();
      // v1.8.2（仅通用发票线 _rawFill，用户需求）：箱号/毛重/纸箱规格/体积(重) 每箱仅首行显示，非首行置空；
      // 纯展示层去重——_rowGw/_rowNw/_boxNoRaw 存档与 totals 行级累加不受影响，箱数首行标记（v1.4.62）照旧
      if (opts.kind === 'invoice' && opts.templateCarrier === '通用') {
        items.forEach(function (it) {
          if (!it._firstOfBox) {
            it.boxNo = ''; it.gw = ''; it.dims = ''; it.boxSpec = '';
            it.volume = ''; it.volumeWeight = '';
          }
        });
      }
    } else {
      // 明细合并（跨订单同SKU同价合并）
      var agg = {};
      orders.forEach(function (o) {
        (o.items || []).forEach(function (it) {
          var sku = String(it.sku).trim();
          var d = _dec(sku); // v1.6.44 大小写不敏感
          var price = opts.deferMode ? _deferPriceOf(sku)
            : ((it.price !== undefined && it.price !== null && Number(it.price) > 0) ? Number(it.price) : (d.declarePrice || 0));
          var key = sku + '@' + price;
          if (!agg[key]) {
            agg[key] = makeItemCore(sku, d, it);
            agg[key].qty = 0; agg[key].amount = 0; agg[key].nw = 0; agg[key].gw = 0;
            agg[key]._priceSource = (it.price && Number(it.price) > 0) ? 'order' : (d.declarePrice ? 'master' : 'none');
            agg[key].orderNo = String(o.orderNo == null ? '' : o.orderNo).trim(); // v1.6.62 聚合模式补订单号（多单合并取首单）
          }
          agg[key].qty += Number(it.qty) || 0;
        });
      });
      items = Object.keys(agg).map(function (k) { return agg[k]; });
      // v1.4.60：非 boxMode（按 SKU 聚合）也不再用字典序，改为「SKU 在装箱清单箱号顺序中首次出现」；
      // 无装箱清单时退化为「订单录入顺序中首次出现」。保证多订单合并时明细顺序与装箱清单一致。
      var _skuSeq = {}, _sn = 0;
      if (packing && (packing.boxes || []).length) {
        (packing.boxes || []).map(function (b, i) { return { orderNo: b.orderNo, boxNo: b.boxNo, sku: b.sku, _ri: i }; })
          .sort(_boxRowCmp)
          .forEach(function (b) {
            var k = String(b.sku == null ? '' : b.sku).trim();
            if (k && _skuSeq[k] === undefined) _skuSeq[k] = _sn++;
          });
      }
      orders.forEach(function (o) {
        (o.items || []).forEach(function (it) {
          var k = String(it.sku == null ? '' : it.sku).trim();
          if (k && _skuSeq[k] === undefined) _skuSeq[k] = 1000 + (_sn++);
        });
      });
      items.sort(function (a, b) {
        var ax = _skuSeq[a.sku], bx = _skuSeq[b.sku];
        if (ax === undefined) ax = 99999;
        if (bx === undefined) bx = 99999;
        if (ax !== bx) return ax - bx;
        return a.sku < b.sku ? -1 : 1;
      });
    }

    // 非箱模式：从装箱清单按SKU分摊净毛重，并补充箱数/体积/箱规
    var pkAgg = {};
    if (packing && !boxMode) {
      (packing.boxes || []).forEach(function (b) {
        var k = String(b.sku).trim();
        if (!pkAgg[k]) pkAgg[k] = { qty: 0, nw: 0, gw: 0 };
        pkAgg[k].qty += b.qty; pkAgg[k].nw += b.nw || 0; pkAgg[k].gw += b.gw || 0;
      });
    }
    var totals = { qty: 0, amount: 0, nw: 0, gw: 0, boxCount: 0, volume: 0, volumeWeight: 0 };
    // v1.6.20：按「箱型」汇总箱数（供订舱单尺寸列使用，格式 长*宽*高cm*箱数，如 58*38*37cm*136）。
    var boxTypes = (function () {
      var bx = (packing && packing.boxes) || [];
      if (!bx.length) return [];
      var m = {}, seq = [];
      bx.forEach(function (b) {
        var L = Number(b.length || b.lengthCm) || 0;
        var W = Number(b.width || b.widthCm) || 0;
        var Hh = Number(b.height || b.heightCm) || 0;
        if (!(L || W || Hh)) return;
        var k = L + 'x' + W + 'x' + Hh;
        if (!m[k]) { m[k] = { l: L, w: W, h: Hh, count: 0 }; seq.push(k); }
        m[k].count++;
      });
      return seq.map(function (k) {
        var t = m[k];
        return { l: t.l, w: t.w, h: t.h, count: t.count, text: t.l + '*' + t.w + '*' + t.h + 'cm*' + t.count };
      });
    })();
    items.forEach(function (it, idx) {
      it.no = idx + 1;
      it.amount = round(it.qty * it.price, 2);
      var sku = String((it._skuRaw != null && it._skuRaw !== '') ? it._skuRaw : it.sku).trim(); // v1.6.44 内部键用原文 SKU（it.sku 已是显示大写）
      var ba = boxAgg[sku];
      if (!boxMode) {
        var pk = pkAgg[sku];
        var d = _dec(sku); // v1.6.44 大小写不敏感
        /* v1.9.12 第三级重量兜底：主数据缺单件净重/毛重 → 飞书聚水潭商品资料镜像（window.TD.feishuWeightData，克已归一 kg） */
        var _fw = (typeof window !== 'undefined' && window.TD && window.TD.feishuWeightData) ? window.TD.feishuWeightData[sku] : null;
        var _fwNw = (_fw && _fw.nwKg > 0) ? _fw.nwKg : 0;
        var _fwGw = (_fw && _fw.gwKg > 0) ? _fw.gwKg : 0;
        if (pk && pk.qty > 0) {
          // 装箱清单有该 SKU：优先用清单毛净重量；若清单无「毛重/净重」列（值为 0/空），回退到主数据（申报信息）重量，避免 G.W./N.W. 变 0
          it.nw = pk.nw ? round(pk.nw * (it.qty / pk.qty), 3) : round((d.nw || _fwNw || 0) * it.qty, 3);
          it.gw = pk.gw ? round(pk.gw * (it.qty / pk.qty), 3) : round((d.gw || _fwGw || 0) * it.qty, 3);
          it._weightSource = (pk.gw || pk.nw) ? 'packing' : (d.nw || d.gw ? 'master' : (_fwNw || _fwGw ? 'feishu' : 'none'));
        } else {
          it.nw = round((d.nw || _fwNw || 0) * it.qty, 3);
          it.gw = round((d.gw || _fwGw || 0) * it.qty, 3);
          it._weightSource = (d.nw || d.gw) ? 'master' : ((_fwNw || _fwGw) ? 'feishu' : 'none');
        }
        if (ba) {
          it.boxCount = ba.count; it.ctns = ba.count;
          // v1.5.30 混箱箱数去重：该 SKU 从未作为任何箱的首行（只出现在混箱非首行）→ 箱数留空，避免每行都写 1 虚高
          if (packing && packing.boxes && packing.boxes.length && _firstSkuSet && !_firstSkuSet[sku]) { it.boxCount = ''; it.ctns = ''; }
          it.totalBoxQty = round(it.qty * (ba.count || 1), 0); // v1.4.58 总件数=单箱数量×箱数
          it.dims = ba.firstDims; it.boxSpec = ba.firstBoxSpec;
          it.volume = round(ba.volume, 6); it.volumeWeight = round(ba.volumeWeight, 3);
          it.boxNw = ba.count ? round(ba.nw / ba.count, 3) : 0;
          // v1.4.47：非 boxMode（纯标签驱动模板未触发 boxMode）时，从第一箱尺寸兜底补 per-item 长/宽/高/单箱重，
          // 让「长(cm)/宽(cm)/高(cm)/单箱重量」等列有值可填（避免整列空白）
          if (!boxMode) {
            var _m = String(ba.firstDims || '').match(/(\d+(?:\.\d+)?)\s*[×xX*]\s*(\d+(?:\.\d+)?)\s*[×xX*]\s*(\d+(?:\.\d+)?)/);
            if (_m) { it.lengthCm = Number(_m[1]); it.widthCm = Number(_m[2]); it.heightCm = Number(_m[3]); }
            it.singleGw = ba.count ? round(ba.gw / ba.count, 3) : 0;
          }
        }
      } else {
        it._weightSource = 'packing';
      }
      // v1.8.2：_rawFill（通用发票线）净重合计=各行展示值之和（主数据单件×数量），与行显示严格一致
      totals.qty += it.qty; totals.amount += it.amount; totals.nw += (it._rawFill ? it.nw : (it._rowNw !== undefined ? it._rowNw : it.nw)); totals.gw += (it._rowGw !== undefined ? it._rowGw : it.gw); totals.volumeWeight += (Number(it.volumeWeight) || 0);
    });
    totals.amount = round(totals.amount, 2); totals.nw = round(totals.nw, 3); totals.gw = round(totals.gw, 3); totals.volumeWeight = round(totals.volumeWeight, 3);
    if (packing) {
      totals.boxCount = packing.totals.boxCount;
      // v1.4.52：混装去重——毛重/体积/体积重是「箱」级属性，按唯一箱号聚合（同箱多SKU只计一次），避免重复统计
      // 修正 v1.4.52 回归：仅当箱单确实含「毛重」列（箱级数据存在）时才用箱级聚合覆盖；
      // 否则（重量仅来自主数据 per-unit）保留上面已按明细汇总的值（本已正确处理混装，避免被清零成 0）
      if (packing.boxes && packing.boxes.length) {
        var _bt = { gw: 0, volume: 0, volumeWeight: 0 }, _seen = {}, _ri = 0, _hasBoxGw = false;
        (packing.boxes || []).forEach(function (b) {
          var k = String(b.orderNo == null ? '' : b.orderNo) + '/' + String(b.boxNo == null ? '' : b.boxNo).trim();
          if (k === '/') k = '@row' + (_ri++); // 无订单号也无箱号时按行独立，不跨行合并
          if (_seen[k]) return; _seen[k] = 1;
          var _g = Number(b.gw) || 0; if (_g > 0) _hasBoxGw = true;
          _bt.gw += _g;
          var L = Number(b.length) || 0, W = Number(b.width) || 0, H = Number(b.height) || 0;
          if (L && W && H) { _bt.volume += L * W * H / 1000000; _bt.volumeWeight += L * W * H / 6000; }
          else { _bt.volume += Number(b.volume) || 0; _bt.volumeWeight += Number(b.volumeWeight) || 0; }
        });
        if (_hasBoxGw) {
          totals.gw = round(_bt.gw, 3);
          totals.volume = round(_bt.volume, 4);
          totals.volumeWeight = round(_bt.volumeWeight, 3);
        }
      }
      if (packing.totals.nw) totals.nw = packing.totals.nw;
    }

    var currency = meta.currency || 'USD';
    // 给收发人补全常用字段默认值，避免模板占位符 unresolved
    // v1.4.62：地址保守解析——仅当结构化字段为空、地址有值时，抽取高置信度国家/邮编/城市回填。
    // 省份/州等自由文本易误判，一律留空不猜（避免海关单据编造错误数据）。
    function parseAddress(addr) {
      var out = { city: '', state: '', zip: '', country: '' };
      if (!addr || typeof addr !== 'string') return out;
      var s = addr.toUpperCase();
      // v1.4.64：国家匹配修正——①长名优先且「命中即停」：地址 "HONG KONG, CHINA" 只取 HK，不被后面的 CHINA 覆盖成 CN
      // ②短码（HK/US/CN/UK/FR…）必须单词边界 \b：杜绝 "CAUSEWAY"→US、"BUSAN"→US 的子串误判
      //   （用户真实发票 B7=US 的真正根因 = "CAUSEWAY BAY" 香港地名里的 "US" 被误判为国家）
      var longMap = [
        ['HONG KONG', 'HK'], ['HONGKONG', 'HK'], ['MACAU', 'MO'], ['MACAO', 'MO'], ['CHINA', 'CN'],
        ['UNITED STATES OF AMERICA', 'US'], ['UNITED STATES', 'US'], ['U.S.A.', 'US'], ['U.S.A', 'US'], ['USA', 'US'],
        ['UNITED KINGDOM', 'GB'], ['U.K.', 'GB'], ['U.K', 'GB'], ['ENGLAND', 'GB'], ['SCOTLAND', 'GB'], ['GREAT BRITAIN', 'GB'],
        ['JAPAN', 'JP'], ['GERMANY', 'DE'], ['DEUTSCHLAND', 'DE'], ['FRANCE', 'FR'], ['AUSTRALIA', 'AU'],
        ['CANADA', 'CA'], ['SINGAPORE', 'SG'], ['MALAYSIA', 'MY'], ['REPUBLIC OF KOREA', 'KR'], ['KOREA', 'KR'],
        ['TAIWAN', 'TW'], ['THAILAND', 'TH'], ['VIETNAM', 'VN'], ['INDIA', 'IN'], ['MEXICO', 'MX'], ['BRAZIL', 'BR']
      ];
      for (var i = 0; i < longMap.length; i++) {
        if (s.indexOf(longMap[i][0]) >= 0) { out.country = longMap[i][1]; break; }
      }
      if (!out.country) {
        var shortMap = [['HK', 'HK'], ['CN', 'CN'], ['US', 'US'], ['UK', 'GB'], ['GB', 'GB'], ['DE', 'DE'], ['FR', 'FR'], ['JP', 'JP'], ['AU', 'AU'], ['CA', 'CA'], ['SG', 'SG'], ['MY', 'MY'], ['KR', 'KR'], ['TW', 'TW'], ['TH', 'TH'], ['VN', 'VN'], ['IN', 'IN'], ['MX', 'MX'], ['BR', 'BR']];
        for (var j = 0; j < shortMap.length; j++) {
          if (new RegExp('\\b' + shortMap[j][0] + '\\b').test(s)) { out.country = shortMap[j][1]; break; }
        }
      }
      var zm = addr.match(/\b(\d{5,6}|\d{5}-\d{4})\b/);
      if (zm) out.zip = zm[1];
      var cityMap = ['HONG KONG', 'HONGKONG', 'SHENZHEN', 'GUANGZHOU', 'SHANGHAI', 'YIWU', 'NINGBO', 'TOKYO', 'OSAKA',
        'LOS ANGELES', 'NEW YORK', 'NEW JERSEY', 'NEWARK', 'CHICAGO', 'DALLAS', 'HOUSTON', 'MIAMI', 'SEATTLE', 'ATLANTA',
        'LONDON', 'MANCHESTER', 'SYDNEY', 'MELBOURNE', 'SINGAPORE', 'KUALA LUMPUR', 'BUSAN', 'SEOUL', 'TAIPEI', 'BANGKOK', 'HANOI'];
      cityMap.forEach(function (c) { if (s.indexOf(c) >= 0) out.city = c.replace('HONGKONG', 'HONG KONG'); });
      return out;
    }
    function fillPartyDefaults(p) {
      p = p || {};
      ['name', 'company', 'warehouseCode', 'address', 'city', 'state', 'zip', 'country', 'tel', 'email', 'contact', 'taxNo', 'vatNo', 'eori'].forEach(function (k) { if (p[k] === undefined) p[k] = ''; });
      // v1.4.62 地址保守解析；v1.4.64 用户选 B：地址里解析出的高置信国家「权威覆盖」已填值
      //（海关单据国家必须与地址一致，冲突时以地址为准，杜绝"地址 HONGKONG / 国家 US"打架退单）；
      // city/zip 仍仅填空字段（城市/邮编易多义，不覆盖用户已填）。
      if (p.address) {
        var pa = parseAddress(p.address);
        if (pa.country) p.country = pa.country;
        if (!p.zip && pa.zip) p.zip = pa.zip;
        if (!p.city && pa.city) p.city = pa.city;
      }
      // v1.4.60：VAT / EORI 拆成独立字段后，老档案只填了「税号/EORI」一个框 → 兼容回退，避免原本能填的格变空
      if (!p.vatNo && p.taxNo) p.vatNo = p.taxNo;
      if (!p.eori && p.taxNo) p.eori = p.taxNo;
      if (!p.taxNo && (p.vatNo || p.eori)) p.taxNo = p.vatNo || p.eori;
      return p;
    }
    shipper = fillPartyDefaults(shipper);
    consignee = fillPartyDefaults(consignee);
    notify = notify ? fillPartyDefaults(notify) : { name: 'SAME AS CONSIGNEE', address: '' };
    // v1.9.0 通用汇总/分布字段（纯增量键：下载填写类转自动填充的新货代模板使用；既有模板零影响）
    var _sum = { cn: {}, en: {}, hs: {}, mag: false, dims: {} };
    (items || []).forEach(function (it) {
      var cn = String(it.nameCn || '').trim(); if (cn && !_sum.cn[cn]) _sum.cn[cn] = 1;
      var en = String(it.nameEn || '').trim(); if (en && !_sum.en[en]) _sum.en[en] = 1;
      var hs = String(it.hsCode || '').trim(); if (hs && !_sum.hs[hs]) _sum.hs[hs] = 1;
      var ds = String(it.dims || '').trim(); if (ds && !_sum.dims[ds]) _sum.dims[ds] = 1;
      if (String(it.magnetic || '') === '是' || /磁/.test(String(it.productNature || ''))) _sum.mag = true;
    });
    var _poLines = (orderList || []);
    var _dimLines = Object.keys(_sum.dims);
    /* v1.9.73：按箱规统计箱数（仅箱单 boxes 为权威来源，按 订单号/箱号 去重，与 totals 箱级聚合口径一致），
       供 UNITEX H38「CBM 一行 + 每个箱尺寸*箱数一行」使用；无箱单则为空，不臆造箱规 */
    var _dimQtyMap = {}, _dimQtyOrder = [];
    if (opts.packing && opts.packing.boxes && opts.packing.boxes.length) {
      var _seenDimBox = {}, _dbi = 0;
      (opts.packing.boxes || []).forEach(function (b) {
        var _dbk = String(b.orderNo == null ? '' : b.orderNo) + '/' + String(b.boxNo == null ? '' : b.boxNo).trim();
        if (_dbk === '/') _dbk = '@row' + (_dbi++);
        if (_seenDimBox[_dbk]) return;
        _seenDimBox[_dbk] = 1;
        var _dL = Number(b.length) || 0, _dW = Number(b.width) || 0, _dH = Number(b.height) || 0;
        var _ds = (_dL && _dW && _dH) ? (_dL + '×' + _dW + '×' + _dH) : String(b.boxSpec || '').trim();
        if (!_ds) return;
        if (!_dimQtyMap[_ds]) { _dimQtyMap[_ds] = 0; _dimQtyOrder.push(_ds); }
        _dimQtyMap[_ds] += 1;
      });
    }
    var _dimQtyLines = _dimQtyOrder.map(function (_ds) { return _ds + '*' + _dimQtyMap[_ds]; });
    var _pairs = [];
    (items || []).forEach(function (it) {
      var k = (String(it.nameCn || '').trim() + ' ' + String(it.nameEn || '').trim()).trim();
      if (k && _pairs.indexOf(k) < 0) _pairs.push(k);
    });
    var _brand = ((items || [])[0] && items[0].brand) || '';
    var _elec = '否';
    (items || []).forEach(function (it) { if (String(it.electrified || '') === '是') _elec = '是'; });
    return {
      deferMissing: opts.deferMode ? _deferMissing : [],
      kind: opts.kind || 'invoice',
      invoiceNo: meta.invoiceNo || '',
      invoiceDate: meta.invoiceDate || new Date().toISOString().slice(0, 10),
      contractNo: meta.contractNo || '',
      orderNos: orderList.join(', '),
      crd: meta.crd || '',
      flight: meta.flight || '',
      pickup: meta.pickup || '',
      cutoff: meta.cutoff || '',
      soNo: meta.soNo || '',
      tradeTerm: tradeTerm || '',
      // v1.9.0 增量字段
      nameCnSummary: Object.keys(_sum.cn).join('、'),
      nameEnSummary: Object.keys(_sum.en).join('、'),
      hsSummary: Object.keys(_sum.hs).join('、'),
      magneticMark: _sum.mag ? '磁性' : '',
      commodityInline: _pairs.join('、'),
      brandShort: _brand,
      electrifiedMark: _elec,
      // v1.9.0 补齐：块字段与总量/代码键（docx 与 xlsx 模板共用）
      consigneeBlock: [consignee.name, consignee.address].filter(Boolean).join('\n'),
      /* v1.9.43：思诺 A2/A8 区标签含 COMPANY NAME/ADDRESS/CONTACT PERSON/TEL NUMBER/EORI NUMBER 五项，
         原先只写 name+address → 联系人/电话/EORI 全丢。这里给出完整块（仅新键，不改既有键语义）。 */
      shipperFull: [shipper.name, shipper.address, shipper.contact, shipper.tel].filter(Boolean).join('\n'),
      /* v1.9.73：UNITEX A7 发货人代码（统一信用代码证）/ A9 联系方式（有维护才取，无则留空清样张） */
      shipperTaxNo: String(shipper.taxNo || ''),
      shipperContactInfo: [shipper.tel, shipper.email, shipper.contact].filter(Boolean).join(' / '),
      consigneeFull: [consignee.name, consignee.address, consignee.contact, consignee.tel, consignee.eori].filter(Boolean).join('\n'),
      notifyBlock: [notify.name, notify.address].filter(Boolean).join('\n'),
      totalGw: Math.round((totals.gw || 0) * 100) / 100,
      totalVolume: Math.round((totals.volume || 0) * 1000) / 1000,
      totalCtns: (totals.boxCount || 0) + 'CTNS',
      totalCtnsLower: (totals.boxCount || 0) + 'ctns',
      podCode: (String(meta.pod || '').match(/\b[A-Z]{3}\b/) || [''])[0],
      volDimsSummary: (Math.round((totals.volume || 0) * 1000) / 1000) + 'CBM\n' + _dimLines.join('\n'),
      /* v1.9.73：UNITEX H38 专用——箱规按箱单 boxes 统计箱数，格式「CBM 一行 + 尺寸*箱数逐行」 */
      volDimsSummaryQty: _dimQtyLines.length ? ((Math.round((totals.volume || 0) * 1000) / 1000) + 'CBM\n' + _dimQtyLines.join('\n')) : '',
      dimsSummary: _dimLines.join('\n'),
      modsSo: meta.modsSo || '',
      poLine1: _poLines[0] || '', poLine2: _poLines[1] || '', poLine3: _poLines[2] || '',
      poLine4: _poLines[3] || '', poLine5: _poLines[4] || '', poLine6: _poLines[5] || '',
      poLine7: _poLines[6] || '', poLine8: _poLines[7] || '',
      dimsLine1: _dimLines[0] || '', dimsLine2: _dimLines[1] || '', dimsLine3: _dimLines[2] || '',
      dimsLine4: _dimLines[3] || '', dimsLine5: _dimLines[4] || '', dimsLine6: _dimLines[5] || '',
      dimsLine7: _dimLines[6] || '', dimsLine8: _dimLines[7] || '',
      placeOfReceipt: meta.placeOfReceipt || '',
      finalDest: meta.finalDest || '',
      entrustCustoms: meta.entrustCustoms || '',
      customsDocStatus: meta.customsDocStatus || '',
      entrustPickup: meta.entrustPickup || '',
      pickupTrucking: meta.pickupTrucking || '',
      /* v1.9.61 发货人/提货信息统一引用主数据：提货点（parties type=pickup）字段随 meta 透传，
         供 fortunesPickupBlock 等组装逻辑消费（新增数据键；不走 valOf spec，无需 valOf 分支） */
      pickupAddr: meta.pickupAddr || '',
      pickupContact: meta.pickupContact || '',
      pickupTel: meta.pickupTel || '',
      pickupTime: meta.pickupTime || '',
      blRequire: meta.blRequire || '',
      showHs: meta.showHs || '',
      specialCargo: meta.specialCargo || '',
      shipMode: meta.shipMode || '',
      blType: meta.blType || '',
      /* v1.9.23 AIT 新增数据键（return 键 + valOf 分支两处同步，红线）：hasBattery → 是否含电池 */
      hasBattery: meta.hasBattery || '',
      /* v1.9.25 RXO 报关问询三项（return 键 + valOf 分支两处同步，红线） */
      hasWoodPack: meta.hasWoodPack || '', hasCustomsDocs: meta.hasCustomsDocs || '',
      /* v1.9.26 RXO 选项框对应字段（供 zip_post 勾选 ActiveX 复选框） */
      currencyPay: meta.currencyPay || '', rmbTaxInvoice: meta.rmbTaxInvoice || '',
      freightPayableAt: meta.freightPayableAt || '', transportClause: meta.transportClause || '',
      /* v1.9.17 COH 新增数据键（return 键 + valOf 分支两处同步，红线） */
      cohUnNo: meta.cohUnNo || '', cohTaxTitle: meta.cohTaxTitle || '',
      /* v1.9.44：COH L14「Service Required」服务要求（原 cohService 错返回 FCL/LCL，且与 L12 运输方式重复） */
      cohServiceReq: meta.cohServiceReq || '',
      cohPickupPlace: meta.cohPickupPlace || '', cohBlType: meta.cohBlType || '',
      invoiceType: meta.invoiceType || '',
      docsAttach: meta.docsAttach || '',
      docsAttachCeva: meta.docsAttachCeva || '',
      serviceMode: meta.serviceMode || '',
      serviceScope: meta.serviceScope || '',
      clearanceMode: meta.clearanceMode || '',
      docsCustoms: meta.docsCustoms || '',
      cargoNature: meta.cargoNature || '',
      riskConfirm: meta.riskConfirm || '',
      refId: refId,
      shipper: shipper, consignee: consignee, notify: notify,
      incoterms: meta.incoterms || '',
      paymentTerms: meta.paymentTerms || '',
      transport: meta.transport || 'BY SEA',
      serviceChannel: meta.serviceChannel || '', // v1.6.46 服务渠道（亚丰「服务*」栏）
      pol: meta.pol || '', pod: meta.pod || '',
      tradeCountry: tradeCountry, // v1.5.31 贸易国（地区）=收货人所在国家（中文名，报关术语）
      etd: meta.etd || '', vessel: meta.vessel || '',
      containerType: meta.containerType || '', containerQty: meta.containerQty || '',
      freightTerms: meta.freightTerms || '',
      shippingMarks: meta.shippingMarks || 'N/M',
      marks: (String(meta.shippingMarks || '') === 'N/M') ? '' : String(meta.shippingMarks || ''),
      /* v1.9.59：WELLFAST 专用键 ——
         marksRaw：唛头原值（不回落发票号）。原 marks 分支在无唛头时回落 data.invoiceNo，
           写入 C42 值区虽不破坏标签，但会把发票号当唛头，属业务错误 → 本键不回落。
         hsCodes：明细 HS 码逐行（每 SKU 一行，与品名 W42 的多行形态对齐）。
         pkgType：包装类别（WELLFAST 明细区 Q42:V52，模板 Master Data 用 'ctns'）。
         wfShipBy / wfIncoterm / wfFreightPayable / wfTrucking / wfCustoms：
           右侧 6 组选项值区的文案，选项字典取自模板自带的 Master Data 页（勿自造文案）。 */
      marksRaw: String(meta.shippingMarks || '') === 'N/M' ? '' : String(meta.shippingMarks || ''),
      hsCodes: (function () { var pb = []; (items || []).forEach(function (it) { var hs = String(it.hsCode || '').trim(); if (hs && pb.indexOf(hs) < 0) pb.push(hs); }); return pb.join(String.fromCharCode(10)); })(),
      pkgType: (totals.boxCount ? 'ctns' : ''),
      wfShipBy: meta.wfShipBy || '',
      wfIncoterm: meta.wfIncoterm || (meta.incoterms ? String(meta.incoterms).toUpperCase() : ''),
      wfFreightPayable: meta.wfFreightPayable || (meta.freightTerms ? (String(meta.freightTerms).toUpperCase().indexOf('PREPAID') >= 0 ? 'Prepaid 预付' : 'Collect 到付') : ''),
      wfTrucking: meta.wfTrucking || '',
      wfCustoms: meta.wfCustoms || '',
      nameBiHs: (function () { var pb = []; (items || []).forEach(function (it) { var cn = String((it._nameCn != null && it._nameCn !== '') ? it._nameCn : (it.nameCn || '')).trim(); var en = String((it._name != null && it._name !== '') ? it._name : (it.nameEn || '')).trim(); var hs = String(it.hsCode || '').trim(); var v4 = (cn + (en ? ' (' + en + ')' : '') + (hs ? ' ' + hs : '')).trim(); if (v4 && pb.indexOf(v4) < 0) pb.push(v4); }); return pb.join(String.fromCharCode(10)); })(),
      dimsTxt: (function () { var ds = []; (items || []).forEach(function (it) { var d = String(it.dims || '').trim(); if (d && ds.indexOf(d) < 0) ds.push(d); }); return ds.join(String.fromCharCode(10)); })(),
      batteryQty: meta.batteryQty || '', cargoBattery: meta.cargoBattery || '',
      truckerName: meta.truckerName || '', truckerVehicle: meta.truckerVehicle || '', truckerPhone: meta.truckerPhone || '',
      currency: currency,
      remark: meta.remark || '',
      dangerous: meta.dangerous || 'NON-DANGEROUS / GENERAL CARGO',
      customsType: meta.customsType || '',
      agent: meta.agent || '',
      // v1.4.61：品名汇总优先用明细 items；boxMode 下明细来自箱单（declareMap 缺品名时为空），
      //          回退到订单 items 的品名，确保「模板里有的字段都填进去」。
      goodsSummary: meta.goodsSummary || (function () {
        var _names = [];
        function _add(n) { if (n && _names.indexOf(n) < 0) _names.push(n); }
        (items || []).forEach(function (i) { _add(i.nameEn || i.nameCn); });
        if (!_names.length) { (orders || []).forEach(function (o) { (o.items || []).forEach(function (it) { _add(it.nameEn || it.nameCn); }); }); }
        return _names.slice(0, 3).join(', ');
      })(),
      // v1.6.19（仅订舱单）：按「英文品名 + HS CODE」归并——一行一个品名（箱数/数量/毛重/净重/体积求和取整）。
      //   ① 行级数据供「逐行表」类订舱单模板使用（每行各自带该品名的箱数/重量/体积）；
      //   ② 「单值」类模板在 fillTemplate 里再折叠为 1 条（件数/重量/体积各只有一个数）。
      //   ③ HS 编码：订舱单必须在单上体现，而 6 个订舱单模板都没有 HS 列 → 追加到品名文字里
      //      （nameEn / nameCn / description 三处都带，保证任何映射到品名的列都能看到 HS）。
      //   非订舱单（kind !== 'booking'）items 原样返回，零影响。
      items: (function () {
        if (String(opts.kind || '') !== 'booking' || !items || items.length <= 1) return items;
        var _bk = {}, _seq = [];
        (items || []).forEach(function (it) {
          var _nm = it.nameEn || it.nameCn || it.description || '';
          var _hs = it.hsCode || '';
          var _k = String(_nm) + '\u0001' + String(_hs);
          if (!_bk[_k]) {
            _bk[_k] = {};
            for (var _p in it) if (Object.prototype.hasOwnProperty.call(it, _p)) _bk[_k][_p] = it[_p];
            _bk[_k].qty = 0; _bk[_k].nw = 0; _bk[_k].gw = 0; _bk[_k].volume = 0;
            _bk[_k].boxCount = 0; _bk[_k].amount = 0; _bk[_k].volumeWeight = 0;
            _bk[_k]._firstOfBox = true; _bk[_k]._mergedByName = true;
            _bk[_k]._name = _nm; _bk[_k]._nameCn = it.nameCn || _nm; _bk[_k]._hs = _hs;
            delete _bk[_k].boxNo;
            _seq.push(_k);
          }
          var _t = _bk[_k];
          _t.qty = round((Number(_t.qty) || 0) + (Number(it.qty) || 0), 3);
          _t.nw = round((Number(_t.nw) || 0) + (Number(it.nw) || 0), 3);
          _t.gw = round((Number(_t.gw) || 0) + (Number(it.gw) || 0), 3);
          _t.volume = round((Number(_t.volume) || 0) + (Number(it.volume) || 0), 6);
          _t.boxCount = (Number(_t.boxCount) || 0) + (Number(it.boxCount) || 0);
          _t.amount = round((Number(_t.amount) || 0) + (Number(it.amount) || 0), 2);
          _t.volumeWeight = round((Number(_t.volumeWeight) || 0) + (Number(it.volumeWeight) || 0), 3);
        });
        var _out = _seq.map(function (k) {
          var t = _bk[k];
          var _nm2 = t._name + (t._hs ? (' ' + t._hs) : '');
          t.nameEn = _nm2;
          t.description = _nm2;
          t.nameCn = t._nameCn + (t._hs ? (' ' + t._hs) : '');
          return t;
        });
        _out.forEach(function (it, i) { it.no = i + 1; });
        return _out;
      })(),
      totals: totals,
      boxTypes: boxTypes, // v1.6.20：箱型汇总（订舱单尺寸列）
      // v1.7.8：按订单拆分统计（orderNos 行序对齐；订舱单多订单逐行展开 perOrder spec 用）。
      //   有装箱清单 → 按箱分组（boxCount=箱数、gw=箱毛重和、volume=长宽高/1e6，口径与 boxTypes 一致）；
      //   无装箱清单 → 按聚合 items 的 orderNo 兜底（仅 gw 可得）。纯新增字段，不改既有 totals 语义。
      orderStats: (function () {
        var _m = {};
        var _bx = (packing && packing.boxes) || [];
        if (_bx.length) {
          _bx.forEach(function (b) {
            var on = String(b.orderNo == null ? '' : b.orderNo).trim();
            if (!on) return;
            var s = _m[on] || (_m[on] = { orderNo: on, boxCount: 0, gw: 0, volume: 0 });
            s.boxCount += 1;
            s.gw += Number(b.gw) || 0;
            var L = Number(b.length || b.lengthCm) || 0, W = Number(b.width || b.widthCm) || 0, Hh = Number(b.height || b.heightCm) || 0;
            if (L && W && Hh) s.volume += (L * W * Hh) / 1000000;
          });
        } else {
          (items || []).forEach(function (it) {
            var on = String(it.orderNo == null ? '' : it.orderNo).trim();
            if (!on) return;
            var s = _m[on] || (_m[on] = { orderNo: on, boxCount: 0, gw: 0, volume: 0 });
            s.gw += (it._rowGw !== undefined ? it._rowGw : it.gw) || 0;
          });
        }
        Object.keys(_m).forEach(function (k) { _m[k].gw = round(_m[k].gw, 2); _m[k].volume = round(_m[k].volume, 4); });
        return orderList.map(function (on) {
          var k = String(on == null ? '' : on).trim();
          return _m[k] || { orderNo: k, boxCount: 0, gw: 0, volume: 0 };
        });
      })(),
      amountInWords: amountInWords(totals.amount, currency)
    };
  }

  // ---------- 模板扫描 ----------
  /** 扫描明细行上方的表头，返回 {colNumber -> dataField} */
  function scanItemHeader(ws, itemsRow, mergedMaps) {
    var map = {};
    if (!ws || itemsRow <= 1) return map;
    var sub = (mergedMaps && mergedMaps.subordinate) || {};
    // 向上扫最多 3 行，取每个列「最靠近明细行」那一行的表头（低行覆盖高行）。
    // v1.4.57 修复：原先「首次命中即定」会让更靠上的表头标签（如 E17 投保币种→currency）
    // 抢占下方真正的明细表头（如 E18 货箱高度→heightCm），导致按表头兜底时把币种错填进高度列。
    // 改为「低行覆盖」——明细表头(紧邻明细行上方)优先，避免被更上方的单据表头标签劫持。
    for (var r = Math.max(1, itemsRow - 3); r < itemsRow; r++) {
      var row = ws.getRow(r);
      row.eachCell({ includeEmpty: false }, function (cell, colNumber) {
        if (sub[r + ',' + colNumber]) return; // 跳过合并从属格（B36:C36 合并的 C36 列等），避免重复映射字段
        var v = cell.value;
        var s = (v && v.richText) ? v.richText.map(function (t) { return t.text; }).join('') : (typeof v === 'string' ? v : '');
        var f = matchHeaderAlias(s);
        if (f) map[colNumber] = f; // 低行(更靠近明细)覆盖高行
      });
    }
    return map;
  }
  /** 扫描模板占位符，并尝试用表头识别兜底：返回 {fields, itemFields, itemsRow, itemHeaderMap, sheetName} */
  /** v1.6.17（仅订舱单调用）：该行是否被「大合并块」覆盖。
   *  背景：Aramex 模板真实明细槽位只有 R21-R22，但 R23「重要通知：…」是 A23:K27
   *  （跨 5 行 x 11 列）的大合并块，R28/R30/R32 等表尾行也都是整行合并且带边框，
   *  旧逻辑靠「有边框 + 文本不含表尾关键词」计数，一路数到 R32 才停 -> templateSlots = 11
   *  （真实应为 2），导致只插入 10 行、第 15 条起的明细溢出覆盖通知区/签字区。
   *  判据：纵向跨 >=3 行 或 横向跨 >=8 列 的合并区 = 通知/页脚块，不是明细槽位。 */
  function _isMergedBlockRow(ws, rowNumber) {
    var list = [];
    try { list = (ws.model.merges || []).slice(); } catch (e) { return false; }
    for (var i = 0; i < list.length; i++) {
      var mm = String(list[i]).match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
      if (!mm) continue;
      var r1 = parseInt(mm[2], 10), r2 = parseInt(mm[4], 10);
      if (!(r1 <= rowNumber && rowNumber <= r2)) continue;
      var c1 = _colNum(mm[1]), c2 = _colNum(mm[3]);
      if ((r2 - r1 + 1) >= 3) return true;
      if ((c2 - c1 + 1) >= 8) return true;
    }
    return false;
  }

  /** v1.6.19（仅订舱单专用）：明细块是否为「单值网格」——列纵向合并贯穿明细块（如 Aramex
   *  A21:A22 / B21:C22 / G21:H22 / I21:K22），模板意图就是每列只有一个值。 */
  function _isMergedValueGrid(ws, itemsRow, slots) {
    if (!ws || !itemsRow || itemsRow < 1 || !slots || slots < 2) return false;
    var list = [];
    try { list = (ws.model.merges || []).slice(); } catch (e) { return false; }
    var cnt = 0;
    for (var i = 0; i < list.length; i++) {
      var mm = String(list[i]).match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
      if (!mm) continue;
      var r1 = parseInt(mm[2], 10), r2 = parseInt(mm[4], 10);
      if (r1 <= itemsRow && r2 >= itemsRow + 1) cnt++;
    }
    return cnt >= 2;
  }

  /** v1.6.20（仅订舱单专用）：4 家承运商的「明细区声明式映射」——
   *  按用户提供的已填样板（D:/模板/订舱单/ 下 CHR / DETRANS / GEODIS / KLN 原件）1:1 对齐。
   *  为什么需要它：这 4 个模板的明细区结构各不相同（表单式/两块式/多列对应式），
   *  且通用识别都定位不到（itemsRow=-1 或被误认），故改为「锚点行 + 显式落格」声明式写入。
   *  - anchor：定位表头行的正则（只扫前 90 行，命中首个匹配行）
   *  - anchorOffset：数据首行 = 表头行 + anchorOffset
   *  - single：件数/毛重/体积（**各只有一个数**）落哪个列；fmt 可套格式（{n}=数字）
   *  - singleAnchor/singleOffset：单值行与货物行不在同一区时单指定（DETRANS 两块式）
   *  - fixed：固定值列（GEODIS Package Type = ctns）
   *  - lines.perRow=true：一行一个品名（各列逐行写）；false：整块写进一个格子的多行文本
   *  - lines.cols：货物字段 → 列字母（material=材质 / nameCn=中文品名 / nameEn=英文品名 /
   *                hsCode=HS 编码 / goodsCombined=「中文 英文 HS」合一格）
   *  - lines.dims：尺寸列（逐箱型一行，格式 长*宽*高cm*箱数）
   *  - hsFmt：'full'=HS 全码(10位) / '6'=前 6 位（GEODIS 表头写明 first 6 digits）
   *  注：唛头 / PO No. 按用户决定先留空（无可靠数据源）。 */
  var BOOKING_DETAIL_PRESETS = [
    {
      name: 'CHR', anchor: /No\.\s*of\s*Pkg/i, anchorOffset: 2, hsFmt: 'full',
      // v1.6.21：件数统一「只写数字」，不带 CTNS/件 等任何单位后缀（用户口径）
      single: { boxCount: { col: 'B' }, gw: { col: 'G' }, volume: { col: 'H' } },
      lines: { perRow: true, cols: { material: 'C', nameCn: 'D', nameEn: 'E', hsCode: 'F' } }
    },
    {
      name: 'DETRANS', anchor: /NATURE\s*OF\s*GOODS/i, anchorOffset: 1, hsFmt: 'full',
      lines: { perRow: false, cols: { goodsCombined: 'C' }, dims: 'A' },
      singleAnchor: /PACKAGES/i, singleOffset: 2,
      single: { boxCount: { col: 'A' }, gw: { col: 'C' }, volume: { col: 'I' } },
      /* v1.9.41：恢复 SPECIAL HANDLING 区后，「带电件数」值格落表（J16）。
         依据：原始模板 I16 = 标签格「带电件数：」（边框 xf28 仅 left=thin），
               J16 = 填写框（边框 xf29 top+bottom thin）→ 值写 J16。 */
      extraCells: [{ key: 'batteryQty', col: 'J', row: 16 }]
    },
    {
      name: 'GEODIS', anchor: /first\s*6\s*digits/i, anchorOffset: 1, hsFmt: '6', // 锚点用 GEODIS 独有的 "first 6 digits"（H.S.code 会被 KLN 的 "MARKS & NO.S" 误命中）
      single: { boxCount: { col: 'F' }, gw: { col: 'Q' }, volume: { col: 'S' } },
      fixed: [{ col: 'H', value: 'ctns' }],
      lines: { perRow: true, cols: { nameEn: 'J', nameCn: 'O', hsCode: 'P' }, dims: 'T' }
    },
    {
      name: 'KLN', anchor: /NO\.?\s*AND\s*TYPES\s*OF\s*PKG/i, anchorOffset: 2, hsFmt: 'full',
      single: { boxCount: { col: 'B' }, gw: { col: 'G' }, volume: { col: 'H' } },
      // v1.6.21：KLN 表头 I34 有独立的「HS CODE / (海关编码)」列，此前漏映射 →
      //   按要求「海关编码所有 BOOKING 都要体现」补上（HS 全码 10 位）。
      lines: { perRow: true, cols: { nameEn: 'D', hsCode: 'I' } }
    }
  ];

    /** v1.6.68（仅订舱单）：「汇总表单式」模板直写预设（Manor / RXO 类）。
   *  与 BOOKING_DETAIL_PRESETS（逐 SKU 行展开）互补：此类模板没有可展开的明细行——
   *  件数/毛重/体积各汇总一格、品名一行（格）一个，坐标固定。
   *  触发 = 模板 carrier 与 preset.name 一致（复用 v1.6.67 承运商绑定校验，无 carrier 不触发）。
   *  值语义（cells 值）：
   *    shipper / consignee        名+址单格多行（合并格场景，\n 分行）
   *    consignee@lines            收货人从该格起向下逐行（名一行、地址按行分行；只写空白格）
   *    boxCount                   箱数 + 'ctns' 后缀（0 不写）
   *    gw / volume                毛重 'kg'（≤2 位小数）/ 体积 'cbm'（≤4 位小数），去尾零
   *    hsCode / hsCode6           HS 全码 / 前 6 位（空运口径），取品名去重序首个非空
   *    nameEn@N / nameCn@N        品名去重序列第 N 个（Manor 横排双格）
   *    nameEn@line / nameCn@line  品名从该格起向下逐行（RXO 纵排）
   *    crd                        货好日（商单易暂无该字段，留白——见阶段3方案第五节） */
  var BOOKING_FORM_PRESETS = [
    // v1.7.5：MANOR 控件勾选映射接入（17 表单控件，captions 实证：LCL/CY-CY/CFS-CY/CY-CFS/CY-FO/CFS-CFS/
    //   COL House B/L/Surrendered B/L/Seaway Bill/JRC/Herma/Other-TBA/Port to Port×3/Door to Door）。
    //   ActiveX 部分=纯文字标签（无勾选状态），无需同步。
    { name: 'RHENUS', mode: 'sea', extraFields: [{ key: 'crd', label: '货好日期 CRD', type: 'date' }, { key: 'blType', label: '提单类型', type: 'select', options: ['正本提单', '电放提单', 'SEA WAYBILL'], def: '正本提单' }, { key: 'serviceMode', label: '装运方式', type: 'select', options: ['LCL', 'CY - CY', 'CFS - CY', 'CY - CFS', 'CY - FO', 'CFS - CFS'] }, { key: 'serviceScope', label: '服务类型', type: 'select', options: ['Port to Port', 'Door to Door'] }], cells: {
      B22: 'marksRaw', /* v1.9.76 坐标双证：B21 标签，B22[lrt] 首值行，B23-B28 为样张唛头内容 */
      B7: 'shipper', B18: 'crd', C25: 'boxCount',
      E23: 'nameCn@1', F23: 'nameCn@2', E24: 'nameEn@1', F24: 'nameEn@2',
      G24: 'gw', H23: 'volume', E25: 'hsCode', F25: 'hsCode'
    }, noFill: ['C21', 'G11'] }, /* v1.9.79：保护表头 C21 与说明 G11 不被通用填充误清（全量 diff 实证） */
    { name: 'RXO', mode: 'air', extraFields: [
      { key: 'crd', label: '货好日期 CRD', type: 'date' },
      { key: 'flight', label: '航班号', type: 'text' },
      /* v1.9.25：RXO 表单自带三个报关问询项（值格 D44:E44 / D45:E45 / D46:E46），此前系统完全不填 */
      { key: 'hasWoodPack', label: '是否含原木包装', type: 'select', options: ['否', '是'], def: '否' },
      { key: 'hasBattery', label: '是否含电池', type: 'select', options: ['否', '是'], def: '否' },
      { key: 'hasCustomsDocs', label: '有无报关资料', type: 'select', options: ['有', '无'], def: '有' },
      /* v1.9.26：RXO 表单还有 4 组选项框（模板带 18 个 ActiveX 复选框，值格由 zip_post 勾选）
         —— 这里补对应的文字值格（模板原文是「USD␣␣␣RMB」「YES␣␣␣NO」这类留白，
            框画在留白处，文字由系统写入对应位置） */
      { key: 'freightPayableAt', label: '运费支付地', type: 'select', options: ['预付', '到付'], def: '预付' },
      { key: 'currencyPay', label: '付款币种', type: 'select', options: ['USD', 'RMB'], def: 'USD' },
      { key: 'rmbTaxInvoice', label: 'RMB 税务发票', type: 'select', options: ['YES', 'NO'], def: 'YES' },
      { key: 'transportClause', label: '运输条款', type: 'select', options: ['本地费用', '其他费用', '卸货费', '目的地费用'], def: '本地费用' }
    ], cells: {
      /* v1.9.25 修正（地面真值 rxo_diff.json normal/sample 双证：已填原版 A3=公司名、A4=地址分两格）：
         原 A3:'shipper' 会把「公司名\n地址」拼进 A3:D3 合并格 → 行高不够第二行溢出压到 R4（信息错位）。 */
      A3: 'shipperName', A4: 'shipperAddr',
      A10: 'consignee@lines',
      B7: 'shipperTel', B8: 'shipperContact',
      /* v1.9.25 新增接线：起运机场 A25:B25 / 目的地机场 A27:B27（From/To (Departure/Destination Airport) 下方值格）；
         C27=最终目的地 / F14=S/O No. 键已存在但页面步骤3 暂无对应输入框，先接上（值为空则不写）。 */
      A25: 'pol', A27: 'pod', C27: 'finalDest', F14: 'soNo',
      A23: 'carrier', C23: 'placeOfReceipt',
      A32: 'marks', F32: 'gw', G32: 'volume', C33: 'boxCount', D33: 'nameEn@line', D41: 'nameCn@line',
      B42: 'hsCode6', C41: 'crd',
      D44: 'hasWoodPackText', D45: 'hasBatteryText', D46: 'hasCustomsDocsText'
    },
    /* v1.9.25 noFill：RXO 一直裸奔（无 preset 保护），通用标签填充把 A2「Shipper (Name and Address)」
       当标签 → fallback 写右侧第一个空格 E2 → RXO logo 区 E2:G4 被写入发货人（9 格污染）；
       fillHeaderByLabels PASS1 值区清理又把 E9:G9 的 RXO 深圳分公司地址清空。
       noFill：①A2 从 labelMap 剔除（阻断 fallback）②E2/E9 按模板原值回滚。 */
    noFill: ['A2', 'E2', 'E9'] },
    { name: 'HARVEST', mode: 'air', extraFields: [{ key: 'flight', label: '航班号', type: 'text' }], cells: {
      A2: 'shipper@lines', A4: 'shipperTel', A10: 'consignee@lines',
      B18: 'flight', I36: 'cargoNature',
      A29: 'marksRaw', /* v1.9.75 坐标双证：A28:B28 标签，A29:B29 无中竖线同属唛头值区 */
      A30: 'orderNos@line:SO:', C30: 'boxCount', D30: 'gw', F30: 'nameBiQtyDims@line' /* v1.9.7 中文+数量+尺寸 */
    } },
    { name: 'UNITEX', mode: 'air', extraFields: [{ key: 'crd', label: '货好日期 CRD', type: 'date' }, { key: 'flight', label: '航班号', type: 'text' }], cells: {
      /* v1.9.73 用户拍板重定：A3=A3:B5 合并主格，单格多行写公司名+地址（不能用 @lines，合并从格写不进）；
         A7=发货人代码(taxNo)、A9=联系方式(tel/email/contact 有维护才取，空值清样张)；
         A38 唛头只取唛头字段原值 marksRaw（无唛头留空，不回落订单号），移除 A39 orderNos@line 防重复；
         C/D/E 三列改同源逐行 item:_nameCn@line / item:_name@line / item:hsCode@line（分行、不去重、行行对齐）；
         H38 改 volDimsSummaryQty（CBM 一行 + 每个箱尺寸*箱数一行） */
      A3: 'shipper', A7: 'shipperTaxNo', A9: 'shipperContactInfo',
      A14: 'consignee', D15: 'remark', B31: 'crd', B39: 'incoterms',
      C38: 'item:_nameCn@line', D38: 'item:_name@line', E38: 'item:hsCode@line',
      F38: 'boxCount', G38: 'gwNum',
      A38: 'marksRaw', H38: 'volDimsSummaryQty'
    }, noFill: ['B8', 'B20'], rowHeights: { '38': 72 } },
    { name: 'RSD', mode: 'air', extraFields: [
      { key: 'flight', label: '航班号', type: 'text' },
      { key: 'pickupTrucking', label: '提货地址/联系人/时间（选填）', type: 'text',
        def: '提货地址：东莞市厚街镇恒通路6号达科动力产业园3号楼6楼\n联系人：赵华龙 13265062595\n提货时间：周一-周六 9:00-11:30 14:00-17:00' },
      { key: 'entrustCustoms', label: '是否委托报关', type: 'select', options: ['委托报关', '自行报关'], def: '委托报关' },
      { key: 'entrustPickup', label: '是否委托提货', type: 'select', options: ['是', '否'], def: '是' }
    ], noFill: [
      /* v1.9.57 RSD 重建：noFill 保护标签格与被通用填充误写的目标格——
         ① A2「From Shipper…」是标签格，但其【右侧首格 = F2】（承运商抬头区）会被
            fillByFieldLabels 的 fallback 当作值格写入托运人地址（导出件实证：F2=托运人地址）；
         ② A23「Name of Carrier 航机」被 buildLabelMap 误识别为 consignee.name 标签 →
            收货人名被写入其右侧首格 B23（值区）→ B23/C23 一并 noFill；
         ③ A14「NOTIFY PARTY 通知人」、D23「Flight date 航班日期」、F23「Special Instructions: 附注：」、
            D27 红字必填提示、L27「体积/尺寸」提示、E40「提货地址：」、E41「联系方式：」为标签格；
         ④ A39/D39/F39/K39 为随附单证选项格（真实 ActiveX 控件承载勾选，不再写文本符号）。 */
      'A2', 'F2', 'A14', 'A23', 'B23', 'C23', 'A24', 'D23', 'F23', 'D27', 'L27', 'E40', 'E41', 'A39', 'D39', 'F39', 'K39'
    ], cells: {
      /* v1.9.57：按重建后的标签/值分离坐标重定（原坐标 E23/G23/D27 三处压在标签格上，
         D23「Flight date」曾被 CX880 覆盖；F2 曾被写入托运人地址）。 */
      A3: 'shipper', A9: 'consignee', A15: 'notifyBlock',
      A20: 'pol', D20: 'pod',
      A24: 'flight',
      A27: 'marks', D28: 'nameDesc', H27: 'gwNum', L28: 'volDimsSummary',
      F40: 'pickupTrucking'
    } },
    { name: 'KEDI', mode: 'sea', extraFields: [{ key: 'crd', label: '货好日期 CRD', type: 'date' }], cells: {
      B23: 'marks', E32: 'crd',
      A3: 'shipper@lines', A10: 'consignee@lines',
      A22: 'pol', D22: 'pod', A26: 'orderNos@line:SO： ', C26: 'boxCount',
      A33: 'totalCtns', /* v1.9.11 总数样张 2074pcs 烙死 → 动态件数 */
      D26: 'nameEn@join:/', D27: 'hs@join:/', I26: 'gwNum', K27: 'volumeNum', E31: 'incoterms'
    }, noFill: ['B23'] },
    { name: 'CHARTERLINK', mode: 'sea', extraFields: [{ key: 'crd', label: '货好日期 CRD', type: 'date' }], cells: {
      A1: 'shipper@inline:Shipper托運人 (名稱, 地址, 電話 & 傳真)       ', D40: 'crd', A12: 'consignee', A30: 'marksRaw', B30: 'boxCount', F31: 'gwNum', H30: 'volumeNum',
      C32: 'nameCn@line', D32: 'nameEn@line', E32: 'hsCode@line',
      /* v1.9.6 反馈修复：D15/D21 運費付款方式标记、D25 提单要求、C42 提货地址（固定仓，J2/J3/J5） */
      D15: 'freightTerms@inline:預付  (  )      到付  (  )   ← ', D21: 'freightTerms@inline:裝貨港費用付款方式 預付  (  )      到付 ( )   ← ',
      D25: 'blRequire', C42: 'pickup@inline:提货地址/提货要求：'
    } },
    { name: 'VENTANA', mode: 'sea', extraFields: [{ key: 'crd', label: '货好日期 CRD', type: 'date' }], cells: {
      A2: 'shipperName', A4: 'shipperAddr', A14: 'notifyName', A15: 'notifyAddr', F47: 'crd',
      A30: 'shipperName@prefix:SUPPLIER: ',
      A8: 'consignee@lines', E32: 'nameDesc', I32: 'gwNum', J32: 'volumeNum',
      D37: 'boxCount', F46: 'incoterms'
    } },
    { name: 'RAINBOW', mode: 'sea', extraFields: [{ key: 'crd', label: '货好日期 CRD', type: 'date' }], cells: {
      A3: 'shipper', A8: 'consignee', A13: 'notify', A17: 'incoterms',
      A29: 'orderNos@cell:SO:', C29: 'boxCount', E29: 'nameCn@join:、',
      J29: 'gwNum', M29: 'volumeNum', L12: 'crd'
    } },
    { name: 'SFE', mode: 'sea', extraFields: [{ key: 'crd', label: '货好日期 CRD', type: 'date' }], cells: {
      A34: 'marks', M66: 'crd',
      A5: 'shipper@lines', A12: 'consignee@lines',
      B36: 'orderNos@line:SO:', D36: 'boxCount',
      H36: 'nameCn@line', I36: 'nameEn@line', J36: 'hsCode@line',
      A28: 'vessel', N71: 'etd',
      M36: 'gwNum', O36: 'volumeNum'
    } },
    { name: 'ASOS', mode: 'sea', extraFields: [{ key: 'pickup', label: '提货时间', type: 'datetime-local' }, { key: 'cutoff', label: '截仓时间', type: 'datetime-local' }, { key: 'modsSo', label: '*MODS SO（ASOS 委托号，多票用 | 分隔，按订单顺序）', type: 'text' }], cells: {
      /* v1.7.8：多订单逐行展开（真实案例 BOOKING_1978183_1978182：orderNos@line 展开 SO 行后，
       *   兄弟字段只写首行且首行误用两单合计 totals，第二订单 1978182 行仅剩 SO 号）。
       *   A16/B16/E16/F16/G16 切到 perOrder/lines spec——单订单口径逐字节不变。 */
      B12: 'customsType', A16: 'pickup@lines', B16: 'cutoff@lines', F52: 'remark',
      /* v1.9.9 反馈：C16 *MODS SO 列应填 ASOS 委托号（完全替代 SO 显示；未填时回退系统 SO 号） */
      C16: 'modsSo@line', E16: 'boxCountNum@perOrder', F16: 'gwNum@perOrder', G16: 'volumeNum@perOrder'
    } },
    { name: 'OVD', mode: 'air', extraFields: [{ key: 'flight', label: '航班号', type: 'text' }], cells: {
      /* v1.9.53：按新版原始模板（OVD AIR CARGO.xlsx）重定全部坐标。
         旧坐标基于过期 .xls 版，存在两类问题：
           ① 压标签：J26/J28/J30 在新版是单位标签（Cartons/KGS/CBM）、C35/C37 是「中文品名：」「海关编码/HS CODE：」
              → 旧坐标会把这些标签覆盖掉；现值写各自下一行（D35/D37 需模板侧把合并区拆为「C 标签 + D:I 值区」）。
           ② 字段缺失：通知人(B16)、起运港(B20)、目的港(B22)、贸易条款(J36) 四个字段旧版从未落表。
         v1.9.54（用户截图实证修正）：J26/J28/J30 不是「纯标签格」，而是【同格富文本】——
           run[0] = 空格段（字体带 <u/>，渲染为书写横线）+ run[1] = 粗体单位词（Cartons/KGS/CBM）。
           v1.9.53 把数值写到下一行 J27/J29/J31 → 数字与单位分离（61 在 Cartons 下方、656 在 KGS 下方…）。
           正确落位 = 数值写进 J26/J28/J30 的横线段内（横线上写数字），单位词保留 → 用 @onLine 语义。
         各坐标的行标签依据：
           B3  行2  Shipper(full details…)            → 值区 B3:E7
           B9  行8  Consignee(…)                     → 值区 B9:E14
           B16 行15 Also Notify                      → 值区 B16:E18
           B20 行19 From (Airport of Departure)      → 值区 B20:E20
           B22 行21 To (Airport of Destination)      → 值区 B22:E22
           B39 行38「(托運人特別指示)」下方空白格（不覆盖标签）
           E25 行25 Commodity 行                     → 值区 E25:I25
           D35 行35「中文品名：」在 C35              → 值写 D35（合并已拆）
           D37 行37「海关编码/HS CODE：」在 C37      → 值写 D37（合并已拆）
           J26/J28/J30  单位前的下划线横线段（@onLine）→ 数值写横线上，单位词保留
           J36 行35「Trade terms﹕」下方 */
      B3: 'shipperFull', B9: 'consigneeFull', B16: 'notifyName',
      B20: 'pol', B22: 'pod',
      B39: 'orderNos@cell:SO：',
      E25: 'nameEn@join:、',
      D35: 'nameCn@join:、', D37: 'hs@join:、',
      J26: 'boxCountNum@onLine', J28: 'gwNum@onLine', J30: 'volumeNum@onLine',
      J36: 'incoterms'
    } },
    { name: 'FORTUNES', mode: 'air',
      extraFields: [{ key: 'docsAttach', label: '随附单证（可多选）', type: 'multi', options: ['DOCUMENTS CHECKLIST', 'COMMERCIAL INVOICE', 'DECLARATION ELEMENTS', 'POWER OF ATTORNEY', 'MSDS'] }],
      /* v1.6.87：基于物流商原始模板（0464_BOOKING 托书模板.xlsx，2026-11-09）黄色必填区（FFFF00 23 格）全量校准。
       * v1.7.1：修正三处通用标签扫描溢出（F7「提货/拖车」标题 / K8 空白格 / I15「货好时间 CRD」标签被收货人地址与 POD 误写）；
       *   pickupTrucking 写入目标 F8→K8（保留 F8 物流商 5 行填空模板原样）；
       *   H5/J5/H6 不再写文字（是/否·已提供/待补充·单证/买单 由 zipPost 表单复选框自动勾选表达）；
       *   新增 entrustPickup（是否委托提货，驱动「是否委托我们提货」是/否复选框）。
       * noFill：标签识别禁写格；preset 单格写入（值非空直接覆盖）不受 noFill 限制。 */
      noFill: ['F3', 'F4', 'H5', 'J5', 'H6', 'F7', 'F8', 'F12', 'A18', 'E18', 'I18', 'F26', 'K8', 'I15', 'K12'],
      extraFields: [
        { key: 'crd', label: '货好日期 CRD', type: 'date' },
        { key: 'entrustCustoms', label: '是否委托报关', type: 'select', options: ['委托报关', '自行报关'], def: '委托报关' },
        { key: 'customsDocStatus', label: '报关资料状态', type: 'select', options: ['资料已齐', '待补'], def: '资料已齐' },
        { key: 'entrustPickup', label: '是否委托提货', type: 'select', options: ['是', '否'] },
        { key: 'pickupTrucking', label: '提货/拖车（是否委托、装货地址、联系人/电话、时间）', type: 'text' },
        { key: 'blRequire', label: '提单要求', type: 'text' },
        { key: 'showHs', label: '是否显示 HS CODE', type: 'select', options: ['不显示', '显示'], def: '不显示' },
        { key: 'specialCargo', label: '特殊货物', type: 'select', options: ['无', '含电池', '磁性', '化工品', '其它'], def: '无' }
      ],
      cells: {
        A20: 'marks', I16: 'crd',
        A4: 'shipper', A8: 'consignee', A12: 'notify', A16: 'pol', E16: 'pod',
        F4: 'customsTitle',
        /* v1.9.4 反馈修复：提货信息原写 K8 孤立格（运营指出错位），改组装 F8 提货/拖车 5 行标签格 */
        F8: 'fortunesPickupBlock', F12: 'tradeChargeTxt', A18: 'blRequire', I18: 'specialCargo',
        C20: 'boxCount', E20: 'nameBiHs', G20: 'gwNum', I20: 'volumeNum', A30: 'docsChecklistTxt'
      } },
    { name: 'CEVA', mode: 'air', extraFields: [{ key: 'flight', label: '航班号', type: 'text' }, { key: 'crd', label: '货好日期 CRD', type: 'date' }, { key: 'docsAttachCeva', label: '随附单证（可多选）', type: 'multi', options: ['箱单', '发票', '产地证', '出口许可证', '进口许可证', '危险品声明', '其他'] }], cells: {
      B37: 'crd', B53: 'remark',
      A6: 'shipper', A14: 'consignee',
      J7: 'etd@inline:ETD:',
      A40: 'orderNos@line', C40: 'marksRaw', E40: 'boxCountNum', H40: 'nameDesc',
      N40: 'gwNum', Q40: 'volumeNum'
    } },
    { name: 'COH', mode: 'sea', extraFields: [
      { key: 'crd', label: '货好日期 CRD', type: 'date' },
      /* v1.9.17 C1-C8 复核修复：Booking Party 整块清空（运营口径「订舱人信息无需填写」）；
         UN号/税务抬头/装货地点/提单类型原无数据源 → 新增 4 个特有字段（step3 动态渲染） */
      { key: 'cohUnNo', label: 'UN No./Class No.（无则留空）', type: 'text' },
      { key: 'cohTaxTitle', label: '税务发票抬头', type: 'text' },
      { key: 'cohPickupPlace', label: '装货地点', type: 'text' },
      { key: 'cohBlType', label: '提单类型（正本/电放）', type: 'select', options: ['正本', '电放', ''], def: '正本' },
      /* v1.9.44：Service Required（L14）——原实现写 LCL/FCL（与运输方式重复），改为向导选择服务要求；
         选项为海运货代常见服务项，若货代实际清单不同请在此调整 */
      { key: 'cohServiceReq', label: '服务要求（Service Required）', type: 'select', options: ['DOOR TO DOOR', 'DOOR TO PORT', 'PORT TO PORT', 'EX-WORKS', 'LCL', 'FCL', ''], def: '' }
    ], cells: {
      B57: 'marks', C78: 'crd',
      C20: 'shipperName', C21: 'shipperAddr', C30: 'consigneeName', C31: 'consigneeAddr',
      D59: 'boxCountNum', F59: 'nameBi@line', J59: 'hsCode@line',
      K60: 'gwNum', N60: 'volumeNum',
      /* v1.9.17：Booking Party 值格 C11/C12/H15 写空清残留；B11/B12/F15 是标签格，不再写入（v1.9.6 误写标签格） */
      C11: 'cohBlank', C12: 'cohBlank', H15: 'cohBlank',
      H26: 'shipperTel',
      /* Notify 值格在 C39/C40（B39/B40 是 NAME:/ADDR: 标签格，v1.9.6 误写） */
      C39: 'notifyName', C40: 'notifyAddr',
      /* v1.9.17：右侧「少信息」补齐——复用现有字段 + 新增 4 字段 */
      L12: 'cohTransport', L14: 'cohServiceReq', L17: 'cohContainerQty', L22: 'cohUnNo',   // v1.9.44：L14 改服务要求
      L24: 'electrifiedMark', L28: 'freightTerms', L30: 'freightTerms', L32: 'cohTaxTitle',
      L33: 'entrustCustoms', L35: 'cohTruck', J38: 'cohPickupPlace', K41: 'cohBlType',
      J78: 'orderNos'
    } },
    /* v1.9.20 AIT爱意特海运BKG 接入自动生成（消灭「下载填写」）：模板样张已清，坐标均按锚点格校准。
       明细行 E43-F45 用 @line 逐行展开；A20/A29 地址在标签格同格（模板结构如此）故写整格。
       v1.9.22（真实订单 HTL2147747 跑单复核修正，证据 ait_real_order_run.js / ait_full_diff.js）：
         ①C14 是标签格「TEL :」→ 电话值改写 D14（已填原版 D14='15112705750'）
         ②C34 是标签格「PORT OF LOADING (出货港)」→ POL 值改写 E34（框 C34:E34，值在标签右 2 列，同 A38→C38 规律）
         ③A36 是标签格「PORT OF DISCHARGE : (目的港)」→ POD 值改写 C36（框 A36:E36，同 A38→C38 规律）
         ④F31 是标签格「CFS/CFS ( 散货 ) : (」→ 不再写值（体积走 J43，与已填原版一致；散货体积应写 G31）
         ⑤I33 是标签格「CONSOLIDATION」→ PO 号改为追加进 F33 合并格「PO NO.:(如有请务必提供）」（不覆盖提示文字）
         ⑥noFill 屏蔽通用标签填充对 AIT 的误写/误清（B7/B8/B10/B13/B16/B19/B22/B25 误写、F7/F13/F23/F25 误清）
         ⑦F24/F25/H24/H25 拖车/报关勾选按 entrustPickup/entrustCustoms 动态（未指定保留模板默认） */
    { name: 'AIT爱意特', mode: 'sea',
      /* v1.9.22（用户拍板）：AIT 步骤3 增加「是否需要安排拖车 / 是否委托报关」两个字段，
         驱动 F24/F25（拖车 YES/NO）与 H24/H25（报关 YES/NO）的 √ 位置；默认值与已填原版一致（都是 YES）。 */
      /* v1.9.23（用户拍板「1 全补」）：再补 3 个字段 + 修 1 个缺口
         ①blType 提单方式 —— AIT 表单 E56/F56/G56「提单是否电放」+ F57/G57 勾选位，
           但步骤3 原本【没有】提单方式字段（其他模板如 RHENUS 有）→ 页面上永远只能出正本。
           选项值用 '正本提单'/'电放提单'，命中引擎既有 blTelexYesMark（电放→F57√）/ blTelexNoMark（非电放→G57√）。
         ②crd 货好日期 —— 写 E48 右侧值格 F48（id=bw-x-crd，ui.js 订舱向导已硬编码收集 crd）。
         ③hasBattery 是否含电池 —— 写 I28（值格），格式沿用已填原版「（ 否 ）」。
           产品品牌 I26 不做字段：直接由主数据 brand 自动带（brandShortParen），避免人工填错引发报关事故。 */
      extraFields: [
        { key: 'entrustCustoms', label: '是否委托报关', type: 'select', options: ['委托报关', '自行报关'], def: '委托报关' },
        { key: 'entrustPickup', label: '是否需要安排拖车', type: 'select', options: ['是', '否'], def: '是' },
        { key: 'blType', label: '提单方式', type: 'select', options: ['正本提单', '电放提单'], def: '正本提单' },
        { key: 'crd', label: '货好日期 CRD', type: 'date' },
        { key: 'hasBattery', label: '是否含电池', type: 'select', options: ['否', '是'], def: '否' }
      ],
      noFill: ['F7', 'F13', 'F23', 'F25', 'B7', 'B8', 'B10', 'B13', 'B16', 'B19', 'B22', 'B25',
               'A8', 'A10', 'A13', 'A17', 'A19', 'A22', 'A26', 'A28', 'A31'],
      cells: {
      C8: 'shipperName', C10: 'shipperAddr', D14: 'shipperTel', A15: 'shipperContact',
      C17: 'consigneeName', A20: 'consigneeAddr',
      C26: 'notifyName', A29: 'notifyAddr',
      E34: 'pol', C36: 'pod', C38: 'pod',
      F30: 'containerTypeMark', G31: 'cfsCbm',
      F33: 'orderNos@append',
      E43: 'nameCn@1', F43: 'nameEn@1',
      E44: 'nameCn@2', F44: 'nameEn@2',
      E45: 'nameCn@3', F45: 'nameEn@3',
      E46: 'nameCn@4', F46: 'nameEn@4',
      E47: 'nameCn@5', F47: 'nameEn@5',
      C44: 'boxCountNum', D44: 'cohCtnsUnit', I43: 'gwNum', J43: 'volumeNum',
      H49: 'hsCode6Multi', A45: 'marks',
      F24: 'cbPickupYes', F25: 'cbPickupNo', H24: 'cbCustomsYes', H25: 'cbCustomsNo',
      /* 勾选区按列独立：F53=FOB / G53=EX-WORK / H53=C&F；F57=电放YES / G57=电放NO */
      F53: 'incotermsFobMark', G53: 'incotermsExwMark', H53: 'incotermsCFMark',
      F57: 'blTelexYesMark', G57: 'blTelexNoMark',
      /* v1.9.23（用户拍板「1 全补」）：补齐表单明有但系统未填的 5 个栏位
         —— 坐标全部经「已填原版 + 边框/列宽取证」双证：
         F48 = CARGO READY DATE 值格（E48 是标签，有 left:medium 边框）
         B34 = OCEAN VSL/VOY NO 值格（A34 是标签；A34:B34 带 medium 框，B34 为值格）
         I26 = 产品品牌值格（H26 是标签）；I28 = 是否含电池值格（H28 是标签）
         ★ J78 已删除：模板 dimension 仅 A1:J73，第 70-85 行全空，属从 COH 版式复制的
           PO# 残留坐标，越界写入会撑开工作表 dimension / 打印多一页（PO 已有 F33 落位） */
      F48: 'crd', B34: 'vessel', I26: 'brandShortParen', I28: 'hasBatteryMark'
    } },
    /* v1.9.59：WELLFAST 托书（原始 T22_WELLFAST_托书.xls，3 sheet：Shipping Order Form / Attachment / Master Data）
       坐标依据（原件逐格取证 + Excel COM 渲染）：
         C8  : Shipper 值区（C8:AE12，黄色必填）      C17 : Consignee 值区（C17:AE23）
         C25 : Notify Party 值区（C25:AE29）            C32 : Place of Receipt 值区（C32:N32）
         C35 : Port of Discharge 值区（C35:N35）        C42 : 唛头值区（C42:J52）★原 D39 是 C39:H41 标签合并的从格，
                                                              写从格会回写主格 → 「Marks & Numbers 唛头」标签被订单号顶掉
         C57 : Special Instructions 值区（C57:AD57）
         K42 : 包装件数值区（K42:P52）  Q42 : 包装类别值区（Q42:V52）
         W42 : 货物描述值区（W42:AK52）  AL42 : HS Code 值区（AL42:AQ52）
         AR42 : 毛重值区（AR42:AX52）   AY42 : 体积值区（AY42:BF42）
         AG25 : Cargo Ready Date 值区   AT25 : Ship By 值区
         AG27 : Trucking Service 值区   AT27 : Custom Service 值区
         AG29 : Incoterm 值区            AT29 : Freight Payable 值区
         AG32 : ETD 值区                 AT32 : Vessel/Voyage 值区
         AG35 : B/L ISSUE 值区
       ★ 6 组选项值区的文案取自模板 Master Data 页的选项字典（原件自带，勿自造文案）。 */
    { name: 'WELLFAST', mode: 'sea',
      extraFields: [
        { key: 'crd', label: 'Cargo Ready Date 备货日期', type: 'date' },
        { key: 'etd', label: 'ETD 预计开航期', type: 'date' },
        { key: 'vessel', label: 'Vessel / Voyage 船 / 航次', type: 'text' },
        { key: 'blType', label: 'B/L ISSUE 签单方式', type: 'select', options: ['ORGIN 正本提单', 'TELEX RELEASE 电放', 'B/L ISSUE 3RD PLACE 第三地'] },
        { key: 'wfTrucking', label: 'Trucking Service 拖车服务', type: 'select', options: ['Yes 委托', 'No 自理'] },
        { key: 'wfCustoms', label: 'Custom Service 报关服务', type: 'select', options: ['Yes 委托', 'No 自理'] },
        { key: 'wfIncoterm', label: 'Incoterm 贸易条款', type: 'select', options: ['FOB 船上交货', 'EXW 工厂交货', 'CFR 成本加运费', 'CIF 成本加运保费', 'CPT 运费付至', 'CIP 运保费付至', 'FCA 货交承运人', 'FAS 装运港船边交货', 'DAT 指定终端交货', 'DAP 指定目的地交货', 'DDP 完税后交货'] },
        { key: 'wfFreightPayable', label: 'Freight Payable 付款方式', type: 'select', options: ['Collect 到付', 'Prepaid 预付', '3rd Party 第三方付款'] },
        { key: 'wfShipBy', label: 'Ship By 运输方式', type: 'select', options: ['FCL 海运整箱', 'LCL 海运拼箱', 'AIR 空运', 'SEA/AIR FCL 海空联运整箱', 'SEA/AIR LCL 海空联运拼箱', 'Railage FCL 铁路整箱'] }
      ], cells: {
      C8: 'shipper', C17: 'consignee', C25: 'notifyBlock',
      C32: 'pol', C35: 'pod', C42: 'marksRaw', C57: 'remark',
      K42: 'boxCountNum', Q42: 'pkgType', W42: 'nameBi',
      AL42: 'hsCodes', AR42: 'totalGw', AY42: 'totalVolume',
      AG25: 'crd', AT25: 'wfShipBy',
      AG27: 'wfTrucking', AT27: 'wfCustoms',
      AG29: 'wfIncoterm', AT29: 'wfFreightPayable',
      AG32: 'etd', AT32: 'vessel', AG35: 'blType'
    }, noFill: [
      /* v1.9.59：noFill 保护「标签格 + 被通用填充误写的目标格」——
         C7/C16/C24/C31/C34/C56/C60/C63/C64 为标签行；C39「Marks & Numbers 唛头」为标签（值写 C42）；
         AG22/AG24/AG26/AG28/AG31/AG34/AT22/AT24/AT26/AT28/AT31 为右侧块标签行；
         AS22/BG24 为标签右侧单格（引擎通用填充的 fallback 会把值写进去）；
         R13/R14/C13/C14 为「Contact/Phone/Email/Fax」标签行（R14「Fax 传真」曾被通用填充清空）。 */
      'C7', 'C16', 'C24', 'C31', 'C34', 'C39', 'C56', 'C60', 'C63', 'C64',
      'R13', 'R14', 'C13', 'C14',
      'AG22', 'AG24', 'AG26', 'AG28', 'AG31', 'AG34',
      'AT22', 'AT24', 'AT26', 'AT28', 'AT31',
      'AS22', 'BG24'
    ] },
    { name: 'SINOTEK', mode: 'air', extraFields: [{ key: 'flight', label: '航班号', type: 'text' }], cells: {
      B13: 'marks',
      /* v1.9.43：A2/A8 改用完整块（含联系人/电话/EORI，对应原标签 5 项）； */
      A2: 'shipperFull', A8: 'consigneeFull',
      A14: 'orderNos@cell:SO:', E15: 'boxCountNum',
      G14: 'nameCn@join: ', G15: 'nameEn@join: ', G16: 'hs@join: ',
      H14: 'gwNum',
      /* v1.9.43：尺寸/体积改写原版值格 N14（尺寸，无换行）与 N15:N16（体积，合并格）；
         原写 M14/M15 会落到窄列并被 wrapText 折成多行碎片（58×3 / 8×37 / 40×3）。 */
      N14: 'dimsSummary', N15: 'volumeNum'
    } },
    // v1.6.83：存量校准 O1——KLN 与 KEAS 原版（Booking_SI_VGM Form）逐格差分 0 漂移（差分清单 2026-11-11），
    //   补 9 格字段入口；坐标均为合并区主格，静态勾选区（FCL/LCL、提单方式、币种、发票类型）一律不写。
    //   keepDetail:true —— 表头区走表单直写、明细区继续走 KLN 明细预设逐行展开（两者共存）。
    // v1.7.5：GEODIS 重建后补表单直写（模板已按原版还原 + {{占位符}}；直写在最后覆盖，确定性最强）
    { name: 'GEODIS', mode: 'sea', keepDetail: true, cells: {
      B39: 'marksRaw', /* v1.9.75 坐标双证：B37:C38 标签，B39:C39 合并为首值行 */
      C3: 'shipperName', C4: 'shipperAddr',
      C13: 'consigneeName', C14: 'consigneeAddr', C24: 'notifyName',
      O2: 'shipperName', O12: 'consigneeName', O23: 'notifyName'
    } },
    { name: 'KLN', mode: 'sea', keepDetail: true, extraFields: [{ key: 'soNo', label: 'S/O 号（选填）', type: 'text' }, { key: 'crd', label: '货好日期 CRD', type: 'date' }, { key: 'placeOfReceipt', label: '收货地点', type: 'text' }, { key: 'finalDest', label: '最终目的地（选填）', type: 'text' }], cells: {
      K2: 'soNo', K4: 'crd', H17: 'incoterms', A23: 'vessel',
      A26: 'placeOfReceipt', E26: 'pol', A29: 'pod', E29: 'finalDest',
      A36: 'marks'
    } },
    // v1.7.5：CHR 重建（原版 0449 三表：主表+ISF+税务采集表，业务样张数据已清）。
    //   主表：明细区 r31-44 走既有 BOOKING_DETAIL_PRESETS CHR（keepDetail）；r53-70 制造商明细表
    //   用 item:@line 逐行写（PO#/Item#/Description/Qty/HTS）；ISF/税务两 sheet 走 preset.sheets 按名映射。
    //   originCn：ISF 9.0 Country of origin / 制造商表 COO 固定 'CN'（深圳出运）。
    { name: 'CHR', mode: 'sea', keepDetail: true,
      extraFields: [{ key: 'crd', label: '货好日期 CRD', type: 'date' }, { key: 'placeOfReceipt', label: '出口收货地', type: 'text' }, { key: 'finalDest', label: '目的地（选填）', type: 'text' }],
      cells: {
        A5: 'shipperName', A6: 'shipperAddr',
        A14: 'consignee@lines',
        A20: 'notify',
        H14: 'blType', H16: 'shipperName', H18: 'currency',
        A29: 'vessel', C29: 'placeOfReceipt', F29: 'pol', G29: 'pod', H29: 'finalDest',
        A33: 'marks',
        B54: 'item:orderNo@line', C54: 'item:sku@line', D54: 'item:nameEn@line', F54: 'item:qty@line', G54: 'item:hsCode@line', H54: 'originCn',
        B81: 'pickupTrucking', B83: 'specialCargo'
      },
      sheets: {
        'ISF Template': { cells: {
          C3: 'shipperName', C4: 'shipperAddr',
          G5: 'shipperName', G6: 'shipperAddr',
          C10: 'shipperName', C11: 'shipperAddr',
          G12: 'consigneeName', G13: 'consigneeAddr',
          C17: 'consigneeName', C18: 'consigneeAddr',
          C35: 'originCn', G35: 'hsCode@line',
          C43: 'vessel', C44: 'etd', G46: 'orderNos'
        } },
        '税务发票信息采集表TAX INV. INFORMATION': { cells: {
          B6: 'shipperName', B8: 'shipperAddr', D9: 'shipperTel'
        } }
      }
    },
    /* v1.9.24（AWOT 导出被质检拦截 B23「总箱/托数」表头被「N/M」覆盖）：
       AWOT/SANCO/华纳 三家是【占位符式】模板（v1.9.0 接入时只做了 {{...}} 映射），
       从未挂 preset → 通用标签填充机制（fillHeaderByLabels 的值区清理 + fillByFieldLabels 的
       fallback「标签右侧第一格」写入）长期误伤：
         AWOT  ：B23 表头「总箱/托数」被唛头覆盖；A22/B22/F22 英文表头被清空；
                 E8:G8 公司网址、E15:G15 运费方式、F16/E19/E20 标签被清空；
                 体积/毛重被错写进 F24/G24/H23（正确位置是 F25/G25 占位符）。
         SANCO ：E26:F26 的「*7)EXW条款时…」说明文字被品名汇总覆盖；F11「电 话：」被清空。
         华纳  ：E8:H8 公司抬头、A21「Pre-Carriage By(头程运输):」、C9「FAX:」被清空。
       处理：三家各加一个 preset，用 noFill 保护这些格（noFill ①把标签格从 labelMap 剔除，
       阻止 fallback 误写 ②填充后按模板原值回滚）。★ noFill 清单里绝不能含占位符格
       ——占位符替换发生在 noFill 回滚【之前】，含占位符会把 {{...}} 还原回模板。
       AWOT 另补 A24=唛头值格（英文表头 A22=MARKS OR NUMBERS / 中文表头 A23=唛头 → 值格 A24；
       mapping_awot.json 从未映射过 marks，所以唛头一直是缺的）。 */
    { name: 'AWOT', mode: 'air', cells: {
      A24: 'marks'
    }, noFill: [
      'E8', 'E15', 'F15', 'G15', 'F16', 'E19', 'E20',
      'A22', 'B22', 'F22', 'A23', 'B23', 'C23', 'F23', 'G23',
      'F24', 'G24', 'H23'
    ] },
    { name: 'SANCO', mode: 'air', cells: {}, noFill: [
      'F11', 'E26'
    ] },
    { name: '华纳物流', mode: 'sea', cells: { A29: 'marksRaw' }, noFill: [ /* v1.9.76：名称校正为 carrier 精确匹配（原 '华纳' 从未触发）；A27:B27 标签、A28:B28 提示，A29 首值行 */
      'E8', 'C9', 'A21'
    ] },
    /* v1.9.76：Aramex 无既有 preset，补唛头映射；keepCommonFields 保持表单全集显隐零回归 */
    { name: 'Aramex', mode: 'air', keepCommonFields: true, cells: { A31: 'marksRaw' } }
  ];

  function _matchBookingFormPreset(ws, carrier) {
    if (!ws) return null;
    var _c = String(carrier == null ? '' : carrier).trim().toUpperCase();
    if (!_c) return null; // 表单直写必须显式绑定承运商，避免任何模板被误命中
    for (var i = 0; i < BOOKING_FORM_PRESETS.length; i++) {
      if (String(BOOKING_FORM_PRESETS[i].name || '').trim().toUpperCase() === _c) return BOOKING_FORM_PRESETS[i];
    }
    return null;
  }

  function _formSeq(items, key, fb) {
    // 取纯净品名：booking 聚合后 nameEn/nameCn 会带 ' '+HS 后缀（v1.6.19 特性），
    //   原始纯净品名保存在 _name / _nameCn —— 表单直写优先取纯净值。
    var out = [];
    (items || []).forEach(function (it) {
      var v = String((it[key] != null && it[key] !== '') ? it[key] : (it[fb] == null ? '' : it[fb])).trim();
      if (v && out.indexOf(v) < 0) out.push(v);
    });
    return out;
  }
  function _formNum(n, maxDec) {
    n = Number(n) || 0;
    var s = n.toFixed(maxDec).replace(/\.?0+$/, '');
    return s === '' ? '0' : s;
  }

  /* v1.9.22（AIT 真单复核）：把内容【追加】到既有格文本之后，保留原有 richText 格式。
     用途：PO 号追加进模板自带「PO NO.:(如有请务必提供)」提示行，不覆盖提示文字。 */
  function _appendToCell(cell, extra) {
    var v = cell.value;
    var runs = null;
    if (v && v.richText) runs = v.richText.map(function (r) { return { text: r.text, font: r.font }; });
    else if (v !== null && v !== undefined && String(v) !== '') runs = [{ text: String(v) }];
    if (!runs || !runs.length) return false;
    runs.push({ text: ' ' + extra });
    cell.value = { richText: runs };
    return true;
  }

  /* v1.9.54（OVD 重量区落位修正）：把数值写入模板【单位前的下划线空白段】，保留单位词与格式。
     模板 OVD 的 J26/J28/J30 是同一格内的富文本：
       run[0] = 若干空格（字体带 <u/> 下划线，构成书写横线）
       run[1] = 粗体单位词（Cartons / KGS / CBM）
     正确落位 = 数值填进 run[0] 的横线里（横线上写数字），单位词原样保留；
     v1.9.53 误把数值写到下一行 J27/J29/J31 → 数字与单位分离（用户截图实证）。
     语义：在首个「纯空白 run」内右对齐写入数值（数值紧贴单位词左侧），空白段其余部分保留横线。 */
  function _writeOnUnderline(cell, text) {
    var v = cell.value;
    var runs = null;
    if (v && v.richText) runs = v.richText.map(function (r) { return { text: String(r.text == null ? '' : r.text), font: r.font }; });
    else if (v !== null && v !== undefined && String(v) !== '') runs = [{ text: String(v) }];
    if (!runs || !runs.length) { cell.value = String(text || ''); return true; }
    // 定位首个纯空白 run（下划线横线段）
    var idx = -1;
    for (var i = 0; i < runs.length; i++) {
      var t0 = String(runs[i].text);
      if (t0.length && /^\s+$/.test(t0)) { idx = i; break; }
    }
    if (idx < 0) { cell.value = String(text || ''); return true; }
    var seg = String(runs[idx].text);
    var val = String(text == null ? '' : text);
    // 横线段保持总宽度不变：数值右对齐（紧邻单位词），左侧留白仍为下划线
    var pad = seg.length - val.length;
    if (pad < 0) pad = 0;
    runs[idx].text = ' '.repeat(pad) + val;
    cell.value = { richText: runs };
    return true;
  }

  /* v1.9.22（AIT 真单复核）：模板勾选位（形如「YES (   √   )」「NO  (      )」）的 √ 移动。
     mark=true → 在括号内插入 √；mark=false → 抹掉已有 √（保留字体/其它 run）。
     拖车 F24/F25、报关 H24/H25 用；贸易条款 F53/G53/H53 与电放 F57/G57 仍用「按列独立 spec」实现。 */
  function _setCbMark(cell, mark) {
    var v = cell.value;
    var runs = null;
    if (v && v.richText) runs = v.richText.map(function (r) { return { text: r.text, font: r.font }; });
    else if (v !== null && v !== undefined && String(v) !== '') runs = [{ text: String(v) }];
    if (!runs || !runs.length) return false;
    var idx = -1;
    for (var i = 0; i < runs.length; i++) { if (String(runs[i].text).indexOf('√') >= 0) { idx = i; break; } }
    if (mark) {
      if (idx >= 0) return false;              // 已有 √ → 不动
      var full = runs.map(function (r) { return r.text; }).join('');
      var m = full.match(/\(([^()]*)\)/);
      if (!m) return false;
      var inner = m[1];
      // v1.9.23 修复：原实现把 tail 从 '(' 之后开始切 → 原括号内空白被【重复一遍】（F25 尾部多 10 空格）。
      // 正确做法：head=到 '(' 为止（含左填充），tail=从 ')' 开始（含右填充），原 inner 整体丢弃。
      var openPos = m.index, closePos = m.index + m[0].length - 1;
      var pad = Math.max(0, Math.floor((inner.length - 1) / 2));
      var leftPad = ' '.repeat(pad);
      var rightPad = ' '.repeat(Math.max(0, inner.length - pad - 1));
      var headFont = null, tailFont = null;
      for (var fi = runs.length - 1; fi >= 0; fi--) { if (String(runs[fi].text).length) { headFont = runs[fi].font; break; } }
      for (var fj = 0; fj < runs.length; fj++) { if (String(runs[fj].text).length) { tailFont = runs[fj].font; break; } }
      var rebuilt2 = [];
      var headTxt2 = full.slice(0, openPos + 1) + leftPad;
      var tailTxt2 = rightPad + full.slice(closePos);
      if (headTxt2) rebuilt2.push({ text: headTxt2, font: headFont });
      rebuilt2.push({ text: '√', font: { bold: true, family: 2, size: 10, name: 'Arial' } });
      if (tailTxt2) rebuilt2.push({ text: tailTxt2, font: tailFont });
      cell.value = { richText: rebuilt2 };
      return true;
    }
    if (idx < 0) return false;
    runs[idx] = { text: String(runs[idx].text).replace(/√/, ' '), font: runs[idx].font };
    cell.value = { richText: runs };
    return true;
  }

  /* v1.9.23（AIT）：括号内定宽栏位的【换字】——产品品牌 I26 / 是否含电池 I28。
     模板是定宽版式：I26 =「（」+8空格+「JW PEI」+19空格+「）」；I28 =「（」+9空格+「否」+16空格+「）」。
     整体覆盖会破坏对齐（且品牌长度不同时更错），故只替换括号内的非空白文字，保留前后留白与各 run 字体。
     text 传空串 → 抹掉括号内文字（清掉样张残留的 JW PEI / 否），但保留括号与版式。 */
  function _setParenValue(cell, text) {
    var v = cell.value;
    var runs = null;
    if (v && v.richText) runs = v.richText.map(function (r) { return { text: r.text, font: r.font }; });
    else if (v !== null && v !== undefined && String(v) !== '') runs = [{ text: String(v) }];
    if (!runs || !runs.length) { cell.value = String(text || ''); return true; }
    var full = runs.map(function (r) { return r.text; }).join('');
    /* ★ 全角括号「（）」——AIT 模板的 I26/I28 用的是全角，用半角正则会匹配不上
       → 误走「无括号则整体覆盖」分支 → 括号与定宽留白全丢（单元测试 ait_paren_unit.js 复现）。 */
    var m = full.match(/[(（]([^()（）]*)[)）]/);
    if (!m) { cell.value = String(text || ''); return true; }
    var inner = m[1];
    var mo = inner.match(/^(\s*)(\S(?:[\s\S]*\S)?)(\s*)$/);
    var lead = mo ? mo[1] : '';
    var midOld = mo ? mo[2] : '';
    var tailSpace = mo ? mo[3] : '';
    // 取原非空白段所在 run 的字体（新文字沿用）
    var midFont = null;
    var acc = 0, innerStart = m.index + 1, innerEnd = m.index + m[0].length - 1;
    for (var i = 0; i < runs.length; i++) {
      var t = String(runs[i].text);
      var segStart = Math.max(innerStart, acc), segEnd = Math.min(acc + t.length, innerEnd);
      if (segEnd > segStart && /\S/.test(full.slice(segStart, segEnd))) { midFont = runs[i].font; break; }
      acc += t.length;
    }
    var openPos = m.index, closePos = innerEnd;
    var headTxt = full.slice(0, openPos + 1) + lead;
    var tailTxt = tailSpace + full.slice(closePos);
    var rebuilt = [];
    if (headTxt) rebuilt.push({ text: headTxt, font: runs[0].font });
    if (text) rebuilt.push({ text: String(text), font: midFont });
    if (tailTxt) rebuilt.push({ text: tailTxt, font: runs[runs.length - 1].font });
    cell.value = { richText: rebuilt };
    return true;
  }

  function _writeBookingFormPreset(ws, preset, data) {
    if (!ws || !preset || !preset.cells) return;
    var items = (data && data.items) || [];
    var totals = (data && data.totals) || {};
    var nameEnSeq = _formSeq(items, '_name', 'nameEn');
    var nameCnSeq = _formSeq(items, '_nameCn', 'nameCn');
    var hsSeq = _formSeq(items, 'hsCode');
    function valOf(spec) {
      // v1.9.54：@onLine 只影响【写入位置】，不改变【取值语义】——先剥离后缀再走原有分支
      // （否则 'boxCountNum@onLine' 匹配不到 'boxCountNum' → 取值为空，数值写不进去）
      if (typeof spec === 'string' && spec.slice(-7) === '@onLine') spec = spec.slice(0, -7);
      if (spec === 'shipper') {
        var sp = data.shipper || {};
        return [sp.name, sp.address].filter(Boolean).join('\n');
      }
      if (spec === 'consignee') {
        var cn1 = data.consignee || {};
        return [cn1.name, cn1.address].filter(Boolean).join('\n');
      }
      if (spec === 'boxCount') {
        var bc = Math.round(Number(totals.boxCount) || 0);
        return bc > 0 ? bc + 'ctns' : '';
      }
      if (spec === 'gw') { var g = Number(totals.gw) || 0; return g > 0 ? _formNum(g, 2) + 'kg' : ''; }
      if (spec === 'volume') { var vv = Number(totals.volume) || 0; return vv > 0 ? _formNum(vv, 4) + 'cbm' : ''; }
      if (spec === 'hsCode') return hsSeq[0] || '';
      if (spec === 'hsCode6') { var h = String(hsSeq[0] || ''); return h ? h.slice(0, 6) : ''; }
            // v1.9.6：通用 @inline 处理器（此前仅 etd/shipper 两个特例，任意键 @inline 会返回空——嘉林 D15/D21/C42 案例）
      var mInl = spec.match(/^([\w.]+)@inline:([\s\S]+)$/);
      if (mInl) { var _iv = valOf(mInl[1]); return mInl[2] + String(_iv == null ? '' : _iv); }
      if (spec === 'crd') return String(data.crd || '');
      // v1.9.3：v1.9.0 增量键全部补 valOf 分支（此前缺分支导致 preset 引用返回空——UNITEX H38 案例）
      if (spec === 'notifyBlock') return String(data.notifyBlock || '');
      if (spec === 'consigneeBlock') return String(data.consigneeBlock || '');
      if (spec === 'shipperFull') return String(data.shipperFull || '');   // v1.9.43：含联系人/电话
      if (spec === 'consigneeFull') return String(data.consigneeFull || ''); // v1.9.43：含联系人/电话/EORI
      if (spec === 'volDimsSummary') return String(data.volDimsSummary || '');
      if (spec === 'totalCtns') return String(data.totalCtns || '');
      if (spec === 'totalGw') return String(data.totalGw || '');
      if (spec === 'totalVolume') return String(data.totalVolume || '');
      if (spec === 'totalCtnsLower') return String(data.totalCtnsLower || '');
      if (spec === 'tradeTerm') return String(data.tradeTerm || '');
      if (spec === 'podCode') return String(data.podCode || '');
      if (spec === 'magneticMark') return String(data.magneticMark || '');
      if (spec === 'nameCnSummary') return String(data.nameCnSummary || '');
      if (spec === 'nameEnSummary') return String(data.nameEnSummary || '');
      if (spec === 'hsSummary') return String(data.hsSummary || '');
      if (spec === 'dimsSummary') return String(data.dimsSummary || '');
      if (spec === 'freightTerms') return String(data.freightTerms || '');
      if (spec === 'modsSo') return String(data.modsSo || '');
      if (spec === 'modsSo@line') {
        var _ms = String(data.modsSo || '').trim();
        if (_ms) {
          var _arr = _ms.split(/[|，,\n]+/).map(function (s) { return s.trim(); }).filter(Boolean);
          if (_arr.length) return { __lines: _arr };
        }
        var _fb = String(valOf('orderNos'));
        return { __lines: _fb ? _fb.split(',').map(function (s) { return s.trim(); }).filter(Boolean) : [] };
      }
      if (spec === 'commodityInline') return String(data.commodityInline || '');
      if (spec === 'brandShort') return String(data.brandShort || '');
      if (spec === 'electrifiedMark') return String(data.electrifiedMark || '');
      if (spec === 'totalCtnsLower') return String(data.totalCtnsLower || '');
      for (var _pi = 1; _pi <= 8; _pi++) { if (spec === 'poLine' + _pi) return String(data['poLine' + _pi] || ''); }
      for (var _di = 1; _di <= 8; _di++) { if (spec === 'dimsLine' + _di) return String(data['dimsLine' + _di] || ''); } // 商单易暂无 CRD 字段 → ''（留白手填）
      if (spec === 'gwNum') { var g2 = Number(totals.gw) || 0; return g2 > 0 ? _formNum(g2, 2) : ''; }
      if (spec === 'incoterms') return String(data.incoterms || '');
      if (spec === 'orderNos@line') {
        var ons = String(data.orderNos || '').split(/,\s*/).filter(Boolean);
        return { __lines: ons };
      }
      // v1.6.70 扩充：orderNos@cell:PREFIX（单格多行，可选前缀）/ orderNos@line:PREFIX（逐行带前缀）
      var mOrd = spec.match(/^orderNos@(cell|line)(?::(.+))?$/);
      if (mOrd) {
        var ons0 = String(data.orderNos || '').split(/,\s*/).filter(Boolean);
        var pre0 = mOrd[2] || '';
        var withPre = ons0.map(function (n) { return pre0 + n; });
        return (mOrd[1] === 'line') ? { __lines: withPre } : withPre.join('\n');
      }
      if (spec === 'nameDesc') {
        // 品名+HS 单格多行（RSD D27 / Ventana E32 形态）
        var pd = [];
        (items || []).forEach(function (it) {
          var nm = String((it._name != null && it._name !== '') ? it._name : (it.nameEn || '')).trim();
          var hs = String(it.hsCode || '').trim();
          var v3 = nm + (hs ? (' ' + hs) : '');
          if (v3.trim() && pd.indexOf(v3) < 0) pd.push(v3);
        });
        return pd.join('\n');
      }
      // nameEn/nameCn/hs @join:SEP —— 单格连接（凯迪 D26 斜杠品名 / D27 HS 列表 / 彩虹 E29 顿号中文品名）
      var mJ = spec.match(/^(nameEn|nameCn|hs)@join:(.+)$/);
      if (mJ) {
        // hs 与品名行一一对齐（不去重，items 已按 name+hs 聚合）
        var sq2 = (mJ[1] === 'nameEn') ? nameEnSeq : (mJ[1] === 'nameCn' ? nameCnSeq
          : (items || []).map(function (it) { return String(it.hsCode || '').trim(); }).filter(Boolean));
        return sq2.join(mJ[2]);
      }
      if (spec === 'volumeNum') { var vv2 = Number(totals.volume) || 0; return vv2 > 0 ? _formNum(vv2, 4) : ''; }
      if (spec === 'boxCountNum') { var bc2 = Math.round(Number(totals.boxCount) || 0); return bc2 > 0 ? String(bc2) : ''; }
      // v1.7.8：多订单逐行展开——按 orderStats 对齐 orderNos 行序（ASOS 真实案例 BOOKING_1978183_1978182）。
      //   单订单（orderNos 仅 1 个）→ 退化为既有 totals 单格口径（零漂移）；订单无装箱数据 → 该行留空。
      function _perOrderLines(field, fmt, totalVal) {
        var _ons = String(data.orderNos || '').split(/,\s*/).filter(Boolean);
        if (_ons.length <= 1) return totalVal > 0 ? fmt(totalVal) : '';
        var _st = data.orderStats || [];
        var _vals = _ons.map(function (on) {
          var _r = null;
          for (var i = 0; i < _st.length; i++) { if (String(_st[i].orderNo || '').trim() === on) { _r = _st[i]; break; } }
          var v = _r ? (Number(_r[field]) || 0) : 0;
          return v > 0 ? fmt(v) : '';
        });
        var _any = false;
        for (var ia = 0; ia < _vals.length; ia++) { if (_vals[ia] !== '') { _any = true; break; } }
        return _any ? { __lines: _vals } : '';
      }
      if (spec === 'boxCountNum@perOrder') return _perOrderLines('boxCount', function (v) { return String(Math.round(v)); }, Math.round(Number(totals.boxCount) || 0));
      if (spec === 'gwNum@perOrder') return _perOrderLines('gw', function (v) { return _formNum(v, 2); }, Number(totals.gw) || 0);
      if (spec === 'volumeNum@perOrder') return _perOrderLines('volume', function (v) { return _formNum(v, 4); }, Number(totals.volume) || 0);
      if (spec === 'pickup@lines' || spec === 'cutoff@lines') {
        var _pk = (spec === 'pickup@lines') ? 'pickup' : 'cutoff';
        var _pv = String(data[_pk] || '').replace('T', ' ');
        var _onsP = String(data.orderNos || '').split(/,\s*/).filter(Boolean);
        if (_onsP.length <= 1) return _pv; // 单订单：与既有 'pickup'/'cutoff' spec 完全一致
        return _pv ? { __lines: _onsP.map(function () { return _pv; }) } : '';
      }
      // nameBi / nameBi@line：中文+空格+英文（COH F 列 / WELLFAST W42 的双语一格形态）
      function _biPairsHs() {
        var pb = [];
        (items || []).forEach(function (it) {
          var cn = String((it._nameCn != null && it._nameCn !== '') ? it._nameCn : (it.nameCn || '')).trim();
          var en = String((it._name != null && it._name !== '') ? it._name : (it.nameEn || '')).trim();
          var hs = String(it.hsCode || '').trim();
          var v4 = (cn + (en ? ' (' + en + ')' : '') + (hs ? ' ' + hs : '')).trim();
          if (v4 && pb.indexOf(v4) < 0) pb.push(v4);
        });
        return pb;
      }
      function _dimsTxt() {
        var ds = [];
        (items || []).forEach(function (it) {
          var d = String(it.dims || '').trim();
          if (d && ds.indexOf(d) < 0) ds.push(d);
        });
        return ds.join(String.fromCharCode(10));
      }
      var _nameBiHs = _biPairsHs().join(String.fromCharCode(10));
      var _dimsTxtAll = _dimsTxt();
      function _biPairs() {
        var pb = [];
        (items || []).forEach(function (it) {
          var cn = String((it._nameCn != null && it._nameCn !== '') ? it._nameCn : (it.nameCn || '')).trim();
          var en = String((it._name != null && it._name !== '') ? it._name : (it.nameEn || '')).trim();
          var v4 = (cn && en) ? (cn + ' ' + en) : (cn || en);
          if (v4 && pb.indexOf(v4) < 0) pb.push(v4);
        });
        return pb;
      }
      if (spec === 'nameBiHs') {
        var pbH = [];
        (items || []).forEach(function (it) {
          var cn = String((it._nameCn != null && it._nameCn !== '') ? it._nameCn : (it.nameCn || '')).trim();
          var en = String((it._name != null && it._name !== '') ? it._name : (it.nameEn || '')).trim();
          var hs = String(it.hsCode || '').trim();
          var v4 = (cn + (en ? ' (' + en + ')' : '') + (hs ? ' ' + hs : '')).trim();
          if (v4 && pbH.indexOf(v4) < 0) pbH.push(v4);
        });
        return pbH.join(String.fromCharCode(10));
      }
      if (spec === 'nameBi') return _biPairs().join(String.fromCharCode(10));
      if (spec === 'nameBi@line') return { __lines: _biPairs() };
      if (spec === 'pol') return String(data.pol || '');
      if (spec === 'pod') return String(data.pod || '');
      if (spec === 'consigneeName') { var cn2 = data.consignee || {}; return String(cn2.name || ''); }
      if (spec === 'consigneeAddr') { var cn3 = data.consignee || {}; return String(cn3.address || ''); }
      if (spec === 'shipperName') { var sp2 = data.shipper || {}; return String(sp2.name || ''); }
      if (spec === 'flight') return String(data.flight || '');
      /* v1.9.74 用户拍板：全模板唛头口径统一——有唛头写原值，无唛头（含 N/M）一律留空，
         不再回落 invoiceNo/委托号（含 AIT 在内所有模板一致，杜绝「没写唛头却把订单号当唛头」） */
      if (spec === 'marks' || spec === 'marksRaw') return String(data.marksRaw || '');
      if (spec === 'volDimsSummaryQty') return String(data.volDimsSummaryQty || '');
      if (spec === 'hsCodes') return String(data.hsCodes || '');
      if (spec === 'pkgType') return String(data.pkgType || '');
      if (spec === 'wfShipBy') return String(data.wfShipBy || '');
      if (spec === 'wfIncoterm') return String(data.wfIncoterm || '');
      if (spec === 'wfFreightPayable') return String(data.wfFreightPayable || '');
      if (spec === 'wfTrucking') return String(data.wfTrucking || '');
      if (spec === 'wfCustoms') return String(data.wfCustoms || '');
      if (spec === 'remark') return String(data.remark || '');
      if (spec === 'pickup') return String(data.pickup || '').replace('T', ' '); // datetime-local 值规范化
      if (spec === 'cutoff') return String(data.cutoff || '').replace('T', ' ');
      if (spec === 'etd') return String(data.etd || '');
      if (spec === 'vessel') return String(data.vessel || '');
      // v1.6.83：存量校准 O1 新增值语义（KLN 预设：S/O 号 / 收货地点 / 最终目的地）
      if (spec === 'soNo') return String(data.soNo || '');
      if (spec === 'placeOfReceipt') return String(data.placeOfReceipt || '');
      if (spec === 'finalDest') return String(data.finalDest || '');
      // v1.6.87：FORTUNES 原始模板黄色必填区接入
      // v1.7.3：F4 标题「报关单位抬头 CUSTOMS INFORMATION」保留在首行，答案写在下一行（不整格覆盖）
      if (spec === 'customsTitle') { var _ct = String(data.customsType || ''); var _ctv = _ct.indexOf('买单') >= 0 ? '买单报关' : ((data.shipper || {}).name || ''); return _ctv ? '报关单位抬头 CUSTOMS INFORMATION' + String.fromCharCode(10) + _ctv : ''; }
      if (spec === 'entrustCustoms') return String(data.entrustCustoms || '委托报关');
      if (spec === 'customsDocStatus') return String(data.customsDocStatus || '资料已齐');
      if (spec === 'pickupTrucking') return String(data.pickupTrucking || '');
      // v1.9.4：FORTUNES F8 提货/拖车 5 行组装（标签+固定仓信息+委托状态；pickupTrucking 有值则替换地址段）
      if (spec === 'fortunesPickupBlock') {
        var _ep = String(data.entrustPickup || '否');
        var _pt = String(data.pickupTrucking || '').trim();
        var _base = '是否委托我们提货：' + _ep + String.fromCharCode(10) +
          '提货/装货地址：' + String.fromCharCode(10) +
          '联系人/电话：' + String.fromCharCode(10) +
          '预计装货或送仓时间：' + String.fromCharCode(10) +
          '装货车辆要求：';
        var _rows = _base.split(String.fromCharCode(10));
        /* v1.9.61：提货固定仓信息改为引用主数据（parties type=pickup 经 buildDocData 透传的
           pickupAddr/pickupContact/pickupTime），不再硬编码；主数据未维护时留空并依赖 meta.pickupTrucking 预填 */
        var _defAddr = String(data.pickupAddr || '');
        var _defContact = String(data.pickupContact || '');
        var _defTime = String(data.pickupTime || '');
        if (_pt) {
          _rows[1] = '提货/装货地址：' + (_pt.split('|')[0] || _defAddr);
          _rows[2] = '联系人/电话：' + (_pt.split('|')[1] || _defContact);
          _rows[3] = '预计装货或送仓时间：' + (_pt.split('|')[2] || _defTime);
        } else {
          // v1.9.4 拍板「提货信息固定」：无特殊要求时固定仓提货信息
          _rows[1] = '提货/装货地址：' + _defAddr;
          _rows[2] = '联系人/电话：' + _defContact;
          _rows[3] = '预计装货或送仓时间：' + _defTime;
        }
        return _rows.join(String.fromCharCode(10));
      }
      /* v1.9.17 COH C1-C8 复核修复：全部 coh* 键（新增数据键 = preset + valOf 两处同步） */
      if (spec === 'cohCtnsUnit') return 'ctns'; // v1.9.21 AIT 件数单位：C44 数字 + D44=ctns（对齐样张 42 ctns）
      if (spec === 'cohBlank') return ''; // 清空 Booking Party 残留（B11/B12/F15 标签格另由模板原文保留）
      if (spec === 'cohTransport') return String(data.transport || 'BY SEA');
      if (spec === 'cohService') return String(data.containerType || '') ? 'FCL' : 'LCL';
      /* v1.9.44：COH L14「Service Required」——服务要求改由向导字段 cohServiceReq 提供（不再复用 FCL/LCL） */
      if (spec === 'cohServiceReq') return String(data.cohServiceReq || '').trim();
      if (spec === 'cohContainerQty') { var _cq = Math.round(Number(data.containerQty) || 0); return _cq > 0 ? String(_cq) : ''; }
      if (spec === 'cohUnNo') return String(data.cohUnNo || '');
      /* v1.9.61：税务发票抬头改引用向导所选发货人（nameCn 优先，其次 name），不再硬编码公司名 */
      if (spec === 'cohTaxTitle') { var _tt = String(data.cohTaxTitle || '').trim(); return _tt || ((data.shipper || {}).nameCn || (data.shipper || {}).name || ''); }
      if (spec === 'cohTruck') return String(data.entrustPickup || '') ? '委托拖车' : '';
      if (spec === 'cohPickupPlace') return String(data.cohPickupPlace || '');
      if (spec === 'cohBlType') return String(data.cohBlType || '');
      /* v1.9.20 AIT 勾选框/联系人键（return 键 + valOf 两处同步） */
      if (spec === 'shipperContact') { var _sc = (data.shipper || {}).contact || ''; return _sc ? 'ATTN :' + _sc : 'ATTN :'; }
      /* AIT F30 模板原文「CY/CY(整箱): ( ) 20' / ( ) 40' / ( ) 40'HQ」→ 按柜型在对应括号打 √（拍板：勾选框动态） */
      if (spec === 'containerTypeMark') {
        var _ctm = String(data.containerType || '').toUpperCase();
        if (!_ctm) return '';
        var _base = 'CY/CY( 整箱 ) : ';
        if (_ctm.indexOf('40HQ') >= 0 || _ctm.indexOf("40'HQ") >= 0) return _base + '(       ) 20\' / (       ) 40\' / (   √   ) 40\'HQ';
        if (_ctm.indexOf('40GP') >= 0 || _ctm.indexOf("40'") >= 0) return _base + '(       ) 20\' / (   √   ) 40\' / (       ) 40\'HQ';
        if (_ctm.indexOf('20GP') >= 0 || _ctm.indexOf("20'") >= 0) return _base + '(   √   ) 20\' / (       ) 40\' / (       ) 40\'HQ';
        return '';
      }
      /* AIT 勾选区：贸易条款三列 F=FOB/G=EX-WORK/H=C&F（样张√在G53），电放两列 F=YES/G=NO（样张√在F57）。
         preset 按「√落在对应列」设计：每个候选格独立键，只有命中该项才返回 √，其余留空。 */
      if (spec === 'incotermsFobMark') { var _if = String(data.incoterms || '').toUpperCase(); return (_if.indexOf('FOB') >= 0 && _if.indexOf('EXW') < 0) ? '√' : ''; }
      if (spec === 'incotermsExwMark') { var _ie = String(data.incoterms || '').toUpperCase(); return (_ie.indexOf('EXW') >= 0 || _ie.indexOf('EX-WORK') >= 0) ? '√' : ''; }
      if (spec === 'incotermsCFMark') { var _ic = String(data.incoterms || '').toUpperCase(); return (_ic.indexOf('C&F') >= 0 || _ic.indexOf('CFR') >= 0) ? '√' : ''; }
      if (spec === 'blTelexYesMark') { var _by = String(data.blType || ''); return (_by.indexOf('电放') >= 0 || _by.toUpperCase().indexOf('TELEX') >= 0) ? '√' : ''; }
      if (spec === 'blTelexNoMark') { var _bn = String(data.blType || ''); return !(_bn.indexOf('电放') >= 0 || _bn.toUpperCase().indexOf('TELEX') >= 0) ? '√' : ''; }
      /* v1.9.22 AIT 真单复核新增键（return 键 + valOf 分支两处同步，红线）：
         ①hsCode6Multi：混装货票一个格写不下多个 HS → 去重后 ' / ' 连接（如 420222 / 640419）
         ②orderNos@append：PO 号追加进模板自带提示行（writer 侧做追加，不覆盖提示文字）
         ③cbPickupYes/cbPickupNo/cbCustomsYes/cbCustomsNo：拖车/报关勾选位，mark=null 表示未指定→保留模板默认 */
      if (spec === 'hsCode6Multi') {
        var _hsA = [];
        (items || []).forEach(function (it) {
          var _h = String(it.hsCode || '').trim();
          if (!_h) return;
          var _s6 = _h.slice(0, 6);
          if (_hsA.indexOf(_s6) < 0) _hsA.push(_s6);
        });
        return _hsA.join(' / ');
      }
      if (spec === 'orderNos@append') return String(data.orderNos || '');
      /* v1.9.23 AIT 新增键（return 键 + valOf 分支两处同步，红线）：
         ④brandShortParen：产品品牌 → 主数据 items[0].brand 自动带（valOf 只返回【纯文字】，
           括号与定宽留白由 writer 侧 _setParenValue 处理）；无品牌返回 '' → writer 抹掉模板样张残留「（ JW PEI ）」。
         ⑤hasBatteryMark：是否含电池 → 值格 I28，纯文字「否」/「是」。 */
      if (spec === 'brandShortParen') return { __parenText: String(data.brandShort || '').trim() };
      /* v1.9.25 RXO 报关问询三项（纯文字，无括号版式）：
         hasWoodPackText 是否含原木包装 / hasBatteryText 是否含电池 / hasCustomsDocsText 有无报关资料 */
      if (spec === 'hasWoodPackText') return String(data.hasWoodPack || '').trim();
      if (spec === 'hasBatteryText') return String(data.hasBattery || '').trim();
      if (spec === 'hasCustomsDocsText') return String(data.hasCustomsDocs || '').trim();      if (spec === 'hasBatteryMark') {
        var _hb = String(data.hasBattery || '').trim();
        // 未指定 → 保留模板默认（样张「否」），不清空（避免产生「删除格」）；
        // 已指定 → 写「否」/「是」
        return _hb ? { __parenText: _hb } : { __parenSkip: true };
      }
      /* v1.9.22 AIT：CFS/CFS（散货）行的 cbm 值——写 G31（「F31: CFS/CFS ( 散货 ) : (」是标签格不能写）。
         仅散货(LCL)时写；整箱不写（体积走明细表 J43，与已填原版一致）。 */
      if (spec === 'cfsCbm') {
        var _ctv = String(data.containerType || '').toUpperCase();
        if (_ctv.indexOf('LCL') < 0) return '';
        var _vv3 = Number(totals.volume) || 0;
        return _vv3 > 0 ? _formNum(_vv3, 4) : '';
      }
      if (spec === 'cbPickupYes' || spec === 'cbPickupNo' || spec === 'cbCustomsYes' || spec === 'cbCustomsNo') {
        var _cRaw = '', _isYes = false;
        if (spec.indexOf('Pickup') > 0) { _cRaw = String(data.entrustPickup || '').trim(); _isYes = (_cRaw === '是'); }
        else { _cRaw = String(data.entrustCustoms || '').trim(); _isYes = (_cRaw.indexOf('委托') >= 0); }
        if (!_cRaw) return { __cb: { mark: null } };   // 未指定 → 保留模板默认勾选
        return { __cb: { mark: ((spec.slice(-3) === 'Yes') ? _isYes : !_isYes) } };
      }
      if (spec === 'entrustPickup') return String(data.entrustPickup || '');
      // v1.7.4：HARVEST 货物属性（此前 valOf 缺分支导致选中值从未写入模板）
      if (spec === 'cargoNature') return String(data.cargoNature || '');
      // v1.7.5：CHR ISF 9.0 Country of origin / 制造商表 COO（深圳出运固定 CN）
      if (spec === 'originCn') return 'CN';
      // v1.7.5：CHR 补 blType/currency/orderNos 简单值语义（此前 valOf 缺分支，preset 引用返回空）
      if (spec === 'blType') return String(data.blType || '');
      if (spec === 'currency') return String(data.currency || '');
      if (spec === 'orderNos') return String(data.orderNos || '');
      if (spec === 'blRequire') return String(data.blRequire || '');
      if (spec === 'showHs') return String(data.showHs || '不显示');
      // v1.7.1：无/含电池/磁性 → 由 zipPost 复选框勾选表达（普货/带电/磁性），不写文字；化工品/其它保留文字写入
      if (spec === 'specialCargo') { var _scv = String(data.specialCargo == null ? '' : data.specialCargo).trim() || '无'; return ({ '无': 1, '含电池': 1, '磁性': 1 })[_scv] ? '' : _scv; }
      // v1.7.1：EXW/FOB + PREPAID/COLLECT → 复选框勾选表达（zipPost），不再覆写「贸易条款：/费用条款：」标签格
      if (spec === 'tradeChargeTxt') {
        var _incT = String(data.incoterms || '').trim().toUpperCase();
        var _ftT = String(data.freightTerms || '').toUpperCase();
        if ((_incT === 'EXW' || _incT === 'FOB') && (_ftT.indexOf('PREPAID') >= 0 || _ftT.indexOf('COLLECT') >= 0)) return '';
        var _tc = []; if (data.incoterms) _tc.push('贸易条款：' + data.incoterms); if (data.freightTerms) _tc.push('费用条款：' + (String(data.freightTerms).indexOf('PREPAID') >= 0 ? '预付' : '到付')); return _tc.join(String.fromCharCode(10));
      }
      if (spec === 'customsType') return String(data.customsType || '');
      if (spec === 'batteryQty') return String(data.batteryQty || '');
      if (spec === 'truckerName') return String(data.truckerName || '');
      if (spec === 'truckerVehicle') return String(data.truckerVehicle || '');
      if (spec === 'truckerPhone') return String(data.truckerPhone || '');
      if (spec === 'docsChecklistTxt') {
        // v1.7.1：清单选项由 zipPost 表单复选框勾选表达（模板 6 个 ☐ 控件）；仅模板无对应复选框的
        //   选项（如 CUSTOMS DECLARATION 报关单）回写文字兜底，全部可勾选时保留模板原标签不写。
        var _copts = ['COMMERCIAL INVOICE 发票', 'PACKING LIST 装箱单', 'CUSTOMS DECLARATION 报关单', 'POWER OF ATTORNEY 报关委托书', 'DECLARATION ELEMENTS 申报要素', 'MSDS/磁检报告'];
        var _tickable = ['COMMERCIAL INVOICE 发票', 'PACKING LIST 装箱单', 'POWER OF ATTORNEY 报关委托书', 'DECLARATION ELEMENTS 申报要素', 'MSDS/磁检报告'];
        var _ch = String(data.docsAttach || '').split(/[、,，;；]/).map(function (x) { return x.trim(); });
        var _rest = _ch.filter(function (o) { return o && _copts.indexOf(o) >= 0 && _tickable.indexOf(o) < 0; });
        if (!_rest.length) return '';
        return '附件资料清单DOCUMENTS CHECKLIST：' + String.fromCharCode(10) + _rest.map(function (o) { return '☑ ' + o; }).join('   ');
      }
      var mEt = spec.match(/^etd@inline:(.+)$/);
      if (mEt) { var et2 = String(data.etd || ''); return mEt[1] + et2; }
      if (spec === 'notify') { var ny0 = data.notify || {}; return [ny0.name, ny0.address].filter(Boolean).join(String.fromCharCode(10)); }
      if (spec === 'notifyName') { var ny1 = data.notify || {}; return String(ny1.name || ''); }
      if (spec === 'notifyAddr') { var ny2 = data.notify || {}; return String(ny2.address || ''); }
      // shipperName@prefix:P = 'P' + 发货人名（Ventana 'SUPPLIER: JW PEI' 行）；shipper@inline:L = 'L'+名+换行+地址（嘉林 标签数据混排同格）
      var mSpP = spec.match(/^shipperName@prefix:(.+)$/);
      if (mSpP) { var sp6 = data.shipper || {}; return mSpP[1] + String(sp6.name || ''); }
      var mSpI = spec.match(/^shipper@inline:(.+)$/);
      if (mSpI) { var sp7 = data.shipper || {}; return mSpI[1] + String(sp7.name || '') + ((sp7.address) ? (String.fromCharCode(10) + String(sp7.address)) : ''); }
      if (spec === 'shipperAddr') { var sp3 = data.shipper || {}; return String(sp3.address || ''); }
      if (spec === 'shipperTel') { var sp4 = data.shipper || {}; return String(sp4.tel || ''); }
      if (spec === 'shipperTaxNo') { var sp6 = data.shipper || {}; return String(sp6.taxNo || ''); }
      if (spec === 'shipperContactInfo') { var sp7 = data.shipper || {}; return [sp7.tel, sp7.email, sp7.contact].filter(Boolean).join(' / '); }
      if (spec === 'shipper@lines') {
        var sp5 = data.shipper || {};
        var spRows = [];
        if (sp5.name) spRows.push(sp5.name);
        String(sp5.address || '').split(/\r?\n/).forEach(function (ln) {
          ln = ln.trim(); if (ln) spRows.push(ln);
        });
        return { __lines: spRows };
      }
      if (spec === 'nameBiQtyDims@line') {
        // v1.9.7 HARVEST 反馈：品名列需含中文品名+数量+尺寸（原 nameDesc@line 只有英文+HS）
        var _qd = [];
        (items || []).forEach(function (it) {
          var cn = String((it._nameCn != null && it._nameCn !== '') ? it._nameCn : (it.nameCn || '')).trim();
          var en = String((it._name != null && it._name !== '') ? it._name : (it.nameEn || '')).trim();
          var qty = String(it.qty != null && it.qty !== '' ? it.qty : '').trim();
          var dm = String(it.dims || '').trim();
          var seg = (cn + ' ' + en).trim();
          if (qty) seg += ' 数量:' + qty;
          if (dm) seg += ' 尺寸:' + dm;
          if (String(it.hsCode || '').trim()) seg += ' HS:' + String(it.hsCode).trim();
          if (seg.trim() && _qd.indexOf(seg) < 0) _qd.push(seg.trim());
        });
        return { __lines: _qd };
      }
      if (spec === 'nameDesc@line') {
        // 纯净品名 + 空格 + HS（Harvest 等模板的「品名 HS」同格习惯），按 items 顺序配对去重
        var pairs = [];
        (items || []).forEach(function (it) {
          var nm = String((it._name != null && it._name !== '') ? it._name : (it.nameEn || '')).trim();
          var hs = String(it.hsCode || '').trim();
          var v2 = nm + (hs ? (' ' + hs) : '');
          if (v2.trim() && pairs.indexOf(v2) < 0) pairs.push(v2);
        });
        return { __lines: pairs };
      }
      if (spec === 'hsCode@line') {
        // 不去重：与品名行一一对齐（items 已按 name+hs 聚合，行数天然一致）
        return { __lines: (items || []).map(function (it) { return String(it.hsCode || '').trim(); }).filter(Boolean) };
      }
      var mIt = spec.match(/^item:([A-Za-z_]+)@line$/); // v1.9.73：允许 _name / _nameCn 等纯净品名键
      if (mIt) {
        // items 聚合行字段逐行（boxCount 整数 / gw·volume 数字格式化 / 其余原样）
        var f2 = mIt[1];
        var ls2 = (items || []).map(function (it) {
          var x = it[f2];
          if (x === undefined || x === null || x === '') return '';
          if (f2 === 'boxCount') return String(Math.round(Number(x) || 0)) || '';
          if (f2 === 'gw' || f2 === 'nw' || f2 === 'volume' || f2 === 'amount') return _formNum(Number(x) || 0, 4);
          return String(x);
        }).filter(Boolean);
        return { __lines: ls2 };
      }
      var mN = spec.match(/^(nameEn|nameCn)@(\d+)$/);
      if (mN) { var sq = mN[1] === 'nameEn' ? nameEnSeq : nameCnSeq; return sq[Number(mN[2]) - 1] || ''; }
      var mL = spec.match(/^(nameEn|nameCn)@line$/);
      if (mL) return { __lines: (mL[1] === 'nameEn' ? nameEnSeq : nameCnSeq) };
      if (spec === 'consignee@lines') {
        var cn = data.consignee || {};
        var rows = [];
        if (cn.name) rows.push(cn.name);
        String(cn.address || '').split(/\r?\n/).forEach(function (ln) {
          ln = ln.trim(); if (ln) rows.push(ln);
        });
        return { __lines: rows };
      }
      return '';
    }
    /* v1.9.17：COH 清残留键（cohBlank 等）空值也须写入以清掉模板样张（1/2/FALSE/*above details*），
       这些 key 仅 COH preset 使用，加入白名单不影响其他模板 */
    var PARTY_CLEAR = /^(shipperName|shipperAddr|consigneeName|consigneeAddr|notifyName|notifyAddr|cohBlank|cohUnNo|cohTaxTitle|cohPickupPlace|cohBlType|cohService|cohContainerQty|cohTruck|shipperTaxNo|shipperContactInfo|marksRaw|volDimsSummaryQty|item:[A-Za-z_]+@line)$/;
    Object.keys(preset.cells).forEach(function (addr) {
      var spec = preset.cells[addr];
      var v = valOf(spec);
      /* v1.9.22 AIT 勾选位（拖车 F24/F25、报关 H24/H25）：mark=null 保留模板默认，不动 */
      if (v && v.__cb !== undefined) {
        if (v.__cb.mark === null) return;
        _setCbMark(ws.getCell(addr), v.__cb.mark);
        return;
      }
      /* v1.9.23 AIT：括号内定宽栏位换字（I26 产品品牌 / I28 是否含电池）。
         __parenSkip → 未指定，保留模板默认；__parenText → 替换括号内文字（空串=抹掉样张残留，
         但保留括号与定宽留白，不产生「删除格」）。 */
      if (v && v.__parenSkip !== undefined) return;
      if (v && v.__parenText !== undefined) {
        _setParenValue(ws.getCell(addr), String(v.__parenText || ''));
        return;
      }
      if (v === '' || v == null) {
        // v1.6.79 收发通知人分格字段：未选时也要写空串清掉模板残留（JW PEI 等）
        if (!PARTY_CLEAR.test(spec)) return;
        v = '';
      }
      var mm = String(addr).match(/^([A-Z]{1,2})(\d+)$/);
      if (!mm) return;
      var colL = mm[1], row0 = Number(mm[2]);
      if (v && v.__lines !== undefined) {
        // 逐行写入：目标格已有内容（标签/固定文本）则跳过，绝不覆盖
        var seq2 = v.__lines;
        for (var ri = 0; ri < seq2.length && ri < 12; ri++) {
          var cell2 = ws.getCell(colL + (row0 + ri));
          var cur2 = cell2.value;
          if (cur2 && cur2.richText) cur2 = cur2.richText.map(function (t) { return t.text; }).join('');
          if (cur2 !== null && cur2 !== undefined && String(cur2).trim() !== '') continue;
          cell2.value = seq2[ri];
        }
      } else {
        // v1.6.68 单格模式：preset 坐标映射经人工校准且必须 carrier 精确匹配才触发，
        //   故值非空时直接覆盖（其他机制可能已写入「品名+HS」等近似值，以 preset 为准）；
        //   preset 值为空时不写（保留模板原样/其他机制输出）。
        var cell = ws.getCell(addr);
        // v1.9.22：@append 语义——把值追加到既有格文本之后（保留提示文字，如 AIT 的 PO NO 行）
        if (String(spec).slice(-7) === '@append') {
          if (!v) return;
          _appendToCell(cell, String(v));
          return;
        }
        // v1.9.54：@onLine 语义——把值写入「单位前的下划线横线段」，单位词与格式原样保留
        // （OVD J26/J28/J30 = run[0] 下划线空格 + run[1] 粗体单位词；v1.9.53 误写下一行导致数字与单位分离）
        if (String(spec).slice(-7) === '@onLine') {
          if (!v) return;
          _writeOnUnderline(cell, String(v));
          return;
        }
        cell.value = v;
        if (String(v).indexOf('\n') >= 0) {
          cell.alignment = Object.assign({}, cell.alignment || {}, { wrapText: true });
        }
      }
    });
    /* v1.9.73：preset 可声明 rowHeights，保证多行文本格（如 UNITEX H38）在 Excel 中完整显示 */
    if (preset.rowHeights) {
      Object.keys(preset.rowHeights).forEach(function (rn) {
        var row = ws.getRow(Number(rn));
        var h = Number(preset.rowHeights[rn]);
        if (row && h > (Number(row.height) || 0)) row.height = h;
      });
    }
  }

/** v1.6.20：在前 90 行里找首个命中 anchor 的行号（-1 = 未命中）。 */
  function _findAnchorRow(ws, re) {
    if (!ws || !re) return -1;
    var maxR = Math.min(ws.rowCount || 0, 90);
    for (var r = 1; r <= maxR; r++) {
      var hit = false;
      try {
        ws.getRow(r).eachCell({ includeEmpty: false }, function (c) { if (!hit && re.test(cellString(c))) hit = true; });
      } catch (e) {}
      if (hit) return r;
    }
    return -1;
  }

  /** v1.6.20（仅订舱单）：命中哪一条承运商明细区预设（未命中返回 null）。 */
  function _matchBookingDetailPreset(ws, carrier) {
    if (!ws) return null;
    // v1.6.67（P0 修复）：模板绑定了承运商（tpl.carrier 非空）时，预设必须与承运商一致才套用，
    //   防止其他物流商模板因锚点词巧合被误命中（实证：COH 订舱单含 "No. of Pkg" 误走 CHR 直写）。
    //   不匹配 → 返回 null，走通用结构识别（v1.6.21）。carrier 为空 = 旧行为（仅按锚点匹配）。
    var _c = String(carrier == null ? '' : carrier).trim().toUpperCase();
    for (var i = 0; i < BOOKING_DETAIL_PRESETS.length; i++) {
      var _p = BOOKING_DETAIL_PRESETS[i];
      if (_c && String(_p.name || '').trim().toUpperCase() !== _c) continue;
      if (_findAnchorRow(ws, _p.anchor) > 0) return _p;
    }
    return null;
  }

  /** v1.6.21（仅订舱单）：明细列语义词典 —— 通用结构识别用。
   *  与 HEADER_ALIASES 无关（那个是通用字段别名，此处只用于「识别订舱单明细表头行 + 反推列语义」）。
   *  设计目标：不再为每家承运商写死列号，改为「看列头文字像什么就写什么」。 */
  var BOOKING_HEADER_KINDS = {
    // v1.6.21：注意模板列头常为「中文\n英文」两行（如 Aramex「件数\nNO. OF\nPIECES」），
    //   故此处一律用「包含式」匹配（不用 ^$ 锚定），由 _findBookingDetailBlock 的
    //   「不同语义数 >= 3」闸门兜住误判风险。
    boxCount: /(no\.?\s*of\s*(pkg|packages|pieces|ctns|cartons)|件数|箱数|\bpkgs?\b|\bctns\b|\bcartons\b)/i,
    nameEn:   /(description\s*of\s*goods|descrip|货描|货物描述|品名|nature\s*of\s*goods|goods\s*description|commodity|goods)/i,
    gw:       /(gross\s*weight|g\.?\s*w\.?|毛重)/i,
    volume:   /(measurement|meas\.?|体积|cbm)/i,
    qty:      /(\bquantity\b|\bqty\.?\b|数量|\bpcs\b)/i,
    marks:    /(marks?\s*(&|and)?\s*(no|nos|numbers)?|唛头|shipping\s*marks?)/i,
    dims:     /(dimension|尺寸)/i,
    hsCode:   /(h\.?\s*s\.?\s*code|海关编码|商品编码)/i
  };

  /** v1.6.21（仅订舱单）：单元格文本 → 命中的明细列语义数组（无命中返回 null）。 */
  function _bookingHeaderKinds(s) {
    var t = String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
    if (!t) return null;
    var out = [];
    for (var k in BOOKING_HEADER_KINDS) {
      if (BOOKING_HEADER_KINDS[k].test(t)) out.push(k);
    }
    return out.length ? out : null;
  }

  /** v1.6.21（仅订舱单）：该行是否为「副标题行」（列头的第二行中文/括号注释，如 ANHAI R24
   *  「(唛头)/（数量）/（货物描述）/（毛重 KGS）/（体积 CBM）」、KLN R35、CHR R32）。
   *  判定：整行【无任何列语义命中】且（过半单元格是括号式 或 全部为短标签 ≤14 字）。
   *  这类行必须【禁止写入】，否则数据会覆盖模板中文表头（v1.6.20 及以前靠手写 anchorOffset 跳过，
   *  偏移量差一行就出错 —— ANHAI 即因此把数据写进了 R24）。 */
  function _isBookingSubHeaderRow(ws, rowNumber) {
    if (!ws || !rowNumber || rowNumber < 1) return false;
    var vals = [];
    try {
      ws.getRow(rowNumber).eachCell({ includeEmpty: false }, function (c) {
        var s = cellString(c);
        if (s === undefined) {
          var v = c && c.value;
          s = (v && v.text !== undefined) ? String(v.text) : (typeof v === 'number' ? String(v) : '');
        }
        var t = String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
        if (t) vals.push(t);
      });
    } catch (e) { return false; }
    if (!vals.length) return false;
    // 任一格命中列语义 → 不是副标题行（它是真表头）
    for (var i = 0; i < vals.length; i++) {
      if (_bookingHeaderKinds(vals[i])) return false;
    }
    // v1.6.21 收紧：必须是「整行括号式注释」或「整行短标签且含中文」。
    //   反例（不得误判）：DETRANS R28「44ctns/8plts | 645.4 | 10.56」是真实数据行，
    //   虽短且无列语义命中，但【无中文】【含数字】→ 必须放行。
    var hasCJK = false, hasDigit = false;
    for (var k2 = 0; k2 < vals.length; k2++) {
      if (/[\u4e00-\u9fa5]/.test(vals[k2])) hasCJK = true;
      if (/[0-9]/.test(vals[k2])) hasDigit = true;
    }
    if (hasDigit && !hasCJK) return false;   // 纯数字/编码行 = 数据行，放行
    var brackety = 0, short = 0;
    for (var j = 0; j < vals.length; j++) {
      if (/^[（(【\[][\s\S]*[)）】\]]$/.test(vals[j])) brackety++;
      if (vals[j].length <= 16) short++;
    }
    // 括号式（如 ANHAI R24「(唛头)/（数量）/（货物描述）」）→ 过半即判定
    if (brackety >= Math.ceil(vals.length / 2)) return true;
    // 全短标签且必须含中文（如 CHR R32「唛头及箱号/总件数/品名/总毛重/总体积」）
    return (short === vals.length) && hasCJK;
  }

  /** v1.6.21（仅订舱单）：通用明细块定位 —— 不依赖承运商专属锚点词。
   *  返回 { headerRow, dataRow, colMap, kinds } 或 null。
   *  算法：
   *    ① 扫前 45 行，找「列头行」：该行 >=3 个不同列各自命中列语义，且合计命中 >=3 种不同语义
   *       （用「不同语义数」而非「命中格数」过闸门，避免整行重复同一词被误判，如 Aramex R3 公司名）；
   *    ② 副标题行处理：若列头行【下一行】是副标题行（_isBookingSubHeaderRow），则 dataRow = headerRow + 2，
   *       否则 dataRow = headerRow + 1；
   *    ③ 校验 dataRow 未被静态文本占用（若该行有非空文本且非数字样式，则再下探 1 行，最多下探 3 行）；
   *    ④ colMap：由列头行各列语义反推「列 → 语义」（同语义多列时取最左列为主格，_bkSetCell 会自动落合并主格）。 */
  function _findBookingDetailBlock(ws) {
    if (!ws) return null;
    var maxR = Math.min(ws.rowCount || 0, 45);
    var best = null;
    for (var r = 1; r <= maxR; r++) {
      var colMap = {}, kindSet = {};
      try {
        ws.getRow(r).eachCell({ includeEmpty: false }, function (c, colNumber) {
          var s = cellString(c);
          if (s === undefined || s === '') {
            var v = c && c.value;
            s = (v && v.text !== undefined) ? String(v.text) : (typeof v === 'number' ? String(v) : '');
          }
          var ks = _bookingHeaderKinds(s);
          if (ks && !colMap[colNumber]) {
            colMap[colNumber] = ks[0];   // 一格命中多语义时取第一个（顺序即优先级）
            ks.forEach(function (k) { kindSet[k] = 1; });
          }
        });
      } catch (e) { continue; }
      var kinds = Object.keys(kindSet);
      var colKeys = Object.keys(colMap);
      // 闸门：>=3 个不同列 + >=3 种不同语义（且必须含「货描」列，否则不是订舱单明细区）
      if (colKeys.length >= 3 && kinds.length >= 3 && kindSet.nameEn) {
        if (!best || kinds.length > best.kinds.length) {
          best = { headerRow: r, colMap: colMap, kinds: kinds };
        }
      }
    }
    if (!best) return null;

    // ② 副标题行 → 数据行下移
    var dataRow = best.headerRow + 1;
    if (_isBookingSubHeaderRow(ws, dataRow)) dataRow++;

    // ③ 数据行必须可写（空 或 仅含数字型占位）：否则再下探，最多 3 行
    for (var probe = 0; probe < 3; probe++) {
      if (_isBookingRowWritable(ws, dataRow)) break;
      dataRow++;
    }
    best.dataRow = dataRow;
    return best;
  }

  /** v1.6.21（仅订舱单）：该行是否「可写」（空行，或仅含空白/数字/短横线等占位）。
   *  用于避免通用定位把数据写到已有静态文本的行（如标题、说明、页脚）。 */
  function _isBookingRowWritable(ws, rowNumber) {
    if (!ws || !rowNumber || rowNumber < 1) return false;
    var texts = [];
    try {
      ws.getRow(rowNumber).eachCell({ includeEmpty: false }, function (c) {
        var s = cellString(c);
        if (s === undefined || s === '') {
          var v = c && c.value;
          s = (v && v.text !== undefined) ? String(v.text) : (typeof v === 'number' ? String(v) : '');
        }
        var t = String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
        if (t) texts.push(t);
      });
    } catch (e) { return false; }
    if (!texts.length) return true;
    // 仅含「-」「/」「N/M」等无意义占位时也算可写；出现中文长句/说明文字则不可写
    for (var i = 0; i < texts.length; i++) {
      var t = texts[i];
      if (/^[\-\/\\_—–\s]*$/.test(t)) continue;
      if (/^[0-9.,%]+$/.test(t)) continue;
      if (t.length >= 6 && /[\u4e00-\u9fa5]/.test(t)) return false; // 中文长句 = 说明/条款
      if (t.length >= 20) return false;                              // 超长 = 条款/备注
    }
    return true;
  }

  /** v1.6.20：数字输出（去掉浮点尾巴，最多 3 位小数）。 */
  function _bkNum(v) { return Math.round((Number(v) || 0) * 1000) / 1000; }

  /** v1.6.20：写格（自动落到合并区主格，避免写到从属格不显示；含换行则开启自动换行）。 */
  function _bkSetCell(ws, r, c, v) {
    if (!ws || r < 1 || c < 1 || v === undefined || v === null || v === '') return;
    var rr = r, cc = c;
    try {
      (ws.model.merges || []).forEach(function (m) {
        var mm = String(m).match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
        if (!mm) return;
        var r1 = parseInt(mm[2], 10), r2 = parseInt(mm[4], 10), c1 = _colNum(mm[1]), c2 = _colNum(mm[3]);
        if (r1 <= r && r <= r2 && c1 <= c && c <= c2) { rr = r1; cc = c1; }
      });
    } catch (e) {}
    var cell = ws.getCell(rr, cc);
    cell.value = v;
    if (String(v).indexOf('\n') >= 0) {
      cell.alignment = Object.assign({}, cell.alignment || {}, { wrapText: true });
    }
  }

  /** v1.6.20：把订舱单明细整理成「一行一个品名」的货物列表（品名/中文品名/HS/材质）。
   *  数据来自 buildDocData 已按「英文品名 + HS CODE」归并的 items（_name/_nameCn/_hs/material）。 */
  function _bookingGoodsList(items, hsFmt) {
    var out = [];
    (items || []).forEach(function (it) {
      var nmEn = String(it._name || it.nameEn || it.nameCn || '').replace(/\s+\d{6,}\s*$/, '').trim();
      var nmCn = String(it._nameCn || it.nameCn || '').replace(/\s+\d{6,}\s*$/, '').trim();
      var hs = String(it._hs || it.hsCode || '').trim();
      if (hsFmt === '6' && hs.length > 6) hs = hs.slice(0, 6);
      if (!nmEn && !nmCn) return;
      out.push({ nameEn: nmEn, nameCn: nmCn, hs: hs, material: String(it.material || '').trim() });
    });
    return out;
  }

  /** v1.6.20（仅订舱单）：按预设把「件数/毛重/体积（各一个数）+ 品名分行 + HS + 尺寸」直写进模板。 */
  function _writeBookingDetailPreset(ws, data, ps) {
    if (!ws || !ps) return false;
    var hr = _findAnchorRow(ws, ps.anchor);
    if (hr < 0) return false;
    var start = hr + (ps.anchorOffset || 1);
    // v1.6.21：副标题行禁写闸门 —— 若算出的数据行其实是列头的第二行中文注释
    //   （如 CHR R32、KLN R35、ANHAI R24「(唛头)/（数量）/（货物描述）」），必须下移一行。
    //   原来靠写死的 anchorOffset 跳过；偏移量差一行就会把数据覆盖到模板中文表头上（ANHAI 即此因）。
    //   循环下探，最多 3 行，避免任何情况写入静态表头。
    for (var _g = 0; _g < 3; _g++) {
      if (!_isBookingRowWritable(ws, start)) { start++; continue; }
      if (_isBookingSubHeaderRow(ws, start)) { start++; continue; }
      break;
    }
    var totals = (data && data.totals) || {};
    var list = _bookingGoodsList((data && data.items) || [], ps.hsFmt);
    var boxTypes = (data && data.boxTypes) || [];

    // ① 单值：件数/总箱数、毛重、体积 —— 各只有一个数
    var s1 = start;
    if (ps.singleAnchor) {
      var hr2 = _findAnchorRow(ws, ps.singleAnchor);
      if (hr2 > 0) s1 = hr2 + (ps.singleOffset || 2);
      for (var _g2 = 0; _g2 < 3; _g2++) {
        if (!_isBookingRowWritable(ws, s1) || _isBookingSubHeaderRow(ws, s1)) { s1++; continue; }
        break;
      }
    }
    if (ps.single) {
      ['boxCount', 'gw', 'volume'].forEach(function (k) {
        var spec = ps.single[k];
        if (!spec) return;
        var val = (k === 'boxCount') ? _bkNum(totals.boxCount) : _bkNum(totals[k]);
        if (k === 'boxCount' && spec.fmt) val = spec.fmt.replace('{n}', String(val));
        if (!(k === 'boxCount' && val === '0CTNS')) _bkSetCell(ws, s1, _colNum(spec.col), val);
      });
    }
    // ② 固定值列（如 Package Type = ctns）
    (ps.fixed || []).forEach(function (f) { _bkSetCell(ws, s1, _colNum(f.col), f.value); });

    // ③ 货物行
    if (ps.lines) {
      if (ps.lines.perRow) {
        list.forEach(function (g, i) {
          Object.keys(ps.lines.cols).forEach(function (k) {
            var col = ps.lines.cols[k];
            var v = '';
            if (k === 'hsCode') v = g.hs;
            else if (k === 'material') v = g.material;
            else if (k === 'nameCn') v = g.nameCn;
            else if (k === 'nameEn') v = g.nameEn;
            else return; // 未知键不写（dims 等由专门分支处理）
            if (v) _bkSetCell(ws, start + i, _colNum(col), v);
          });
        });
      } else if (ps.lines.cols && ps.lines.cols.goodsCombined) {
        var txt = list.map(function (g) {
          var parts = [];
          var _pnm = g.nameCn + (g.nameEn && g.nameEn !== g.nameCn ? ' (' + g.nameEn + ')' : '');
          if (_pnm.trim()) parts.push(_pnm.trim()); // v1.7.0：括号式「中文 (英文)」与业务件一致
          if (g.hs) parts.push(g.hs);
          return parts.join(' ');
        }).filter(Boolean).join('\n');
        if (txt) _bkSetCell(ws, start, _colNum(ps.lines.cols.goodsCombined), txt);
      }
      // ④ 尺寸（逐箱型一行：长*宽*高cm*箱数）
      if (ps.lines.dims && boxTypes.length) {
        var dcol = _colNum(ps.lines.dims);
        if (ps.lines.perRow) {
          boxTypes.forEach(function (b, i) { _bkSetCell(ws, start + i, dcol, b.text); });
        } else {
          _bkSetCell(ws, start, dcol, boxTypes.map(function (b) { return b.text; }).join('\n'));
        }
      }
    }

    // ⑤ v1.6.23：清理模板预留槽位行上残留的 {{items.*}} 占位符。
    //   本函数按 items 条数逐行写（perRow），数据条数 < 模板预留槽位数时
    //   （CHR 预留 R33~R35 三行、实际 2 条 → R35 整行 {"{{items.boxCount}}" 等原样留下），
    //   导出即随单交付。清理范围：start 起向下至明细块结束，只清含 {{items.*}} 的格。
    //   ⚠️ 只清「本行自身 value 含 {{items.」的格；不重算 mergedMaps、不回查主格——
    //      上一轮实测 buildMergedMaps(ws) 在填充后调用有 ExcelJS 隐蔽副作用（污染表头文字）。
    try {
      var _psEnd = _bookingBlockClearEnd(ws, start);
      for (var _pr = start; _pr <= _psEnd; _pr++) {
        (function (_rowNum) {
          ws.getRow(_rowNum).eachCell({ includeEmpty: true }, function (cell) {
            var s = cellString(cell);
            if (s && /\{\{\s*items\./.test(s)) cell.value = null; // v1.6.28: null 替代 ''——空串会被序列化进 xlsx 挡住邻格文字溢出（ANHAI H19 挡 G19 卸货港实证）
          });
        })(_pr);
      }
    } catch (eClr2) {}

    // v1.9.41：preset 额外落格（DETRANS：带电件数 → J16「带电件数：」右侧值格；
    //   依据：原始模板 I16=标签格(xf28 left=thin)、J16=值格(xf29 top+bottom thin 填写框)）
    (ps.extraCells || []).forEach(function (ec) {
      if (!ec || !ec.col || !ec.row) return;
      var _v = (data && data[ec.key] != null) ? data[ec.key] : ((data && data.meta && data.meta[ec.key] != null) ? data.meta[ec.key] : '');
      if (_v === '' || _v == null) return;
      _bkSetCell(ws, ec.row, _colNum(ec.col), String(_v));
    });

    return true;
  }

  /** v1.6.21（仅订舱单）：通用结构识别的写入 —— 未命中承运商预设的模板（Aramex / ANHAI / 未来新模板）。
   *  与 _writeBookingDetailPreset 同为「单值口径」：件数/毛重/体积各只有一个数，只有品名分行（每行带 HS）。
   *  差异：列位置来自 blk.colMap（列头语义反推），而不是写死的列号。
   *  列语义：boxCount=件数/箱数, gw=毛重, volume=体积, nameEn=货描(品名+HS), qty=数量, hsCode=HS 单独列。 */
  function _writeBookingDetailBlock2(ws, data, blk) {
    if (!ws || !blk || !blk.colMap) return false;
    var start = blk.dataRow;
    if (!start || start < 1) return false;
    var totals = (data && data.totals) || {};
    var list = _bookingGoodsList((data && data.items) || [], 'full');

    // 列语义 → 列号（取该语义最左列，_bkSetCell 会自动落到合并区主格）
    var byKind = {};
    Object.keys(blk.colMap).forEach(function (colStr) {
      var k = blk.colMap[colStr];
      var cn = parseInt(colStr, 10);
      if (!k || !cn) return;
      if (byKind[k] === undefined || cn < byKind[k]) byKind[k] = cn;
    });

    // ① 单值：件数 / 毛重 / 体积（各只有一个数）
    // v1.6.21：若模板「件数」列缺位、但有「数量(Quantity)」列（如 ANHAI 无 No. of Packages，
    //   仅 Quantity 一列），则该列也写「箱数」而非总 PCS 数 —— 用户口径：所有订舱单件数列统一写箱数。
    var boxCol = byKind.boxCount || byKind.qty;
    if (boxCol) _bkSetCell(ws, start, boxCol, _bkNum(totals.boxCount));
    if (byKind.gw) _bkSetCell(ws, start, byKind.gw, _bkNum(totals.gw));
    if (byKind.volume) _bkSetCell(ws, start, byKind.volume, _bkNum(totals.volume));

    // ② 数量列：仅当「件数」列与「数量」列同时存在且为不同列时，数量列才写总数量（PCS）。
    //    （两者列位相同 / 只有数量列时，已在上方按箱数写入，不重复覆盖。）
    if (byKind.qty && byKind.boxCount && byKind.qty !== byKind.boxCount) {
      _bkSetCell(ws, start, byKind.qty, _bkNum(totals.qty));
    }

    // ③ 货描：一行一个「品名 + HS」。品名分行、件数/重量/体积仍只有一个数（用户铁律）。
    if (byKind.nameEn) {
      var lines = list.map(function (g) {
        var nm = g.nameCn && g.nameEn && g.nameCn !== g.nameEn ? (g.nameCn + ' (' + g.nameEn + ')') : (g.nameEn || g.nameCn || '');
        var hs = g.hs || '';
        return hs ? (nm + ' ' + hs) : nm; // v1.7.0：统一业务件括号式「中文 (英文) HS」
      }).filter(Boolean);
      if (lines.length) _bkSetCell(ws, start, byKind.nameEn, lines.join('\n'));
    }

    // ④ HS 独立列：把所有 HS 去重后分行（模板已单列 HS 时用，避免只在货描里体现）
    if (byKind.hsCode && byKind.hsCode !== byKind.nameEn) {
      var hss = [];
      list.forEach(function (g) { if (g.hs && hss.indexOf(g.hs) < 0) hss.push(g.hs); });
      if (hss.length) _bkSetCell(ws, start, byKind.hsCode, hss.join('\n'));
    }

    // ⑤ 唛头列：按用户决定留空（无可靠数据源）—— 仅当模板原本为空时不写，保持原样

    // ⑥ v1.6.23：清理模板预留槽位行上残留的 {{items.*}} 占位符。
    //   本函数只往 blk.dataRow 单行写值（单值口径），但模板常在数据行下方预留 2~4 个
    //   "槽位行"给货描分行用（ANHAI R26/R27、CHR R34/R35、DETRANS R27~R29），
    //   这些行原样带着 {{items.gw}} / {{items.volume}} 等占位符 → 导出即随单交付。
    //   清理范围：dataRow 起向下、直到明细块结束（连续带边框 / 被明细区跨行合并覆盖）。
    //   只清「本行自身 value 含 {{items.」的格。
    //   ⚠️ 不重算 mergedMaps、不回查主格——上一轮实测 buildMergedMaps(ws) 在填充后调用
    //      有 ExcelJS 隐蔽副作用（污染 GEODIS「GID CODE」/ KLN「出单方式」等表头文字）。
    //      ANHAI 的 H27/I27 属合并从属格，其占位符文本在 ExcelJS 中亦可直接读到（实测已验证）。
    try {
      var _clearEnd = _bookingBlockClearEnd(ws, start);
      for (var _cr = start; _cr <= _clearEnd; _cr++) {
        (function (_rowNum) {
          ws.getRow(_rowNum).eachCell({ includeEmpty: true }, function (cell) {
            var s = cellString(cell);
            if (s && /\{\{\s*items\./.test(s)) cell.value = null; // v1.6.28: null 替代 ''——空串会被序列化进 xlsx 挡住邻格文字溢出（ANHAI H19 挡 G19 卸货港实证）
          });
        })(_cr);
      }
    } catch (eClr) {}

    return true;
  }

  /** v1.6.23（仅订舱单）：求「明细块」的清残留下边界。
   *  从 dataRow 起，只要该行仍属于明细块（有边框，或被明细区的跨行合并覆盖）就继续下探。
   *  用于 ⑥ 步清理模板预留槽位行的残留占位符，不用于任何取值逻辑。 */
  function _bookingBlockClearEnd(ws, dataRow) {
    if (!ws || !dataRow || dataRow < 1) return dataRow || 1;
    var merges = [];
    try { merges = (ws.model.merges || []).slice(); } catch (e) { return dataRow; }
    var parsed = [];
    merges.forEach(function (m) {
      var mm = String(m).match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
      if (mm) parsed.push({ top: parseInt(mm[2], 10), bottom: parseInt(mm[4], 10) });
    });
    var end = dataRow;
    for (var r = dataRow + 1; r <= Math.min(ws.rowCount || 0, dataRow + 12); r++) {
      var row = ws.getRow(r);
      var hasBorder = false;
      row.eachCell({ includeEmpty: true }, function (c) {
        if (c.border && (c.border.top || c.border.bottom || c.border.left || c.border.right)) hasBorder = true;
      });
      // 该行被明细区的跨行合并覆盖（如 ANHAI A25:C28 覆盖 R26~R28）→ 仍属明细块
      var coveredByData = parsed.some(function (p) { return p.top >= dataRow && p.top <= r && p.bottom >= r; });
      if (!hasBorder && !coveredByData) break;
      end = r;
    }
    return end;
  }

  /** v1.6.19（仅订舱单专用）：明细口径判别 —— 返回 true = 单值口径（件数/重量/体积各只有一个数）。
   *  优先级：① data.bookingItemMode 显式设置；② 明细表头出现「总件数/总毛重/总体积/合计/TOTAL」等"总"字样
   *  （如 CHR R32「总件数 / 总毛重 / 总体积」）→ 单值；③ 明细块列纵向合并 >=2（如 Aramex）→ 单值；
   *  ④ 明细表头含「唛头 / 箱号 / Marks」等逐箱列（如 ANHAI「Marks & Numbers」）→ 逐行；
   *  ⑤ 其余默认单值（多数订舱单表单式模板）。 */
  function _isBookingSingleMode(ws, itemsRow, slots) {
    if (!ws || !itemsRow || itemsRow < 1) return true;
    var txt = '';
    for (var r = Math.max(1, itemsRow - 2); r < itemsRow; r++) {
      try { ws.getRow(r).eachCell({ includeEmpty: false }, function (c) { txt += ' ' + cellString(c); }); } catch (e) {}
    }
    if (/总件数|总毛重|总净重|总体积|合\s*计|总计|TOTAL|GRAND/i.test(txt)) return true;
    if (_isMergedValueGrid(ws, itemsRow, slots)) return true;
    if (/唛头|箱号|Marks|CTN\s*NO|CARTON\s*NO|NO\.\s*OF\s*(PKG|PACKAGES|PIECES)/i.test(txt)) return false;
    return true;
  }

  /** v1.6.19（仅订舱单专用）：单值口径折叠 —— 把「一行一个品名」的明细折叠成 1 条记录：
   *  件数/箱数、数量、毛重、净重、体积、金额各取全票合计（各只有一个数）；
   *  货描 = 每行「品名(+HS) + 数量 PCS」多行文本（同一格里分行显示）。 */
  function _collapseBookingItems(items, totals) {
    var list = items || [];
    if (!list.length) return list;
    var lines = [], names = [];
    list.forEach(function (it) {
      var nm = String(it.nameEn || it.nameCn || it.description || '').trim();
      var q = round(Number(it.qty) || 0, 3);
      if (nm) { lines.push(nm + (q ? ('  ' + q + ' PCS') : '')); names.push(nm); }
    });
    var one = {};
    var src = list[0];
    for (var p in src) if (Object.prototype.hasOwnProperty.call(src, p)) one[p] = src[p];
    one.no = 1;
    one.nameEn = lines.join('\n');
    one.description = one.nameEn;
    one.nameCn = names.join(' / ');
    var t = totals || {};
    one.qty = (Number(t.qty) || 0);
    one.nw = (Number(t.nw) || 0);
    one.gw = (Number(t.gw) || 0);
    one.volume = (Number(t.volume) || 0);
    one.boxCount = (Number(t.boxCount) || 0);
    one.amount = (Number(t.amount) || 0);
    one.volumeWeight = (Number(t.volumeWeight) || 0);
    one._firstOfBox = true;
    one._mergedByName = true;
    one._bookingSingle = true;
    delete one.boxNo;
    return [one];
  }

  /** v1.6.17（仅订舱单调用）：订舱单明细列表头「直配表」，优先级高于通用别名匹配。
   *  背景：别名 'L(CM)'/'W(CM)'/'H(CM)' 被 normalizeHeader 删括号后退化成单字母 L/W/H，
   *  于是「运价类别 RATE CLASS」(含 L)、「收费重量 CHARGEABLE WEIGHT」(含 L) 被误映射为 lengthCm；
   *  另「件数 NO. OF PIECES」被别名 'NO.'(3) 抢占为 no、「货物品名及数量」被 'QUANTITY'(8) 抢占为 qty。
   *  返回：字段名 | '__BLANK__'（该列留空不写值）| null（不干预，走通用 matchHeaderAlias）。
   *  注意：通用匹配算法 matchHeaderAlias / HEADER_ALIASES 一行未改，故其他类型模板零影响。 */
  function _bookingHeaderOverride(s) {
    var ns = normalizeHeader(s);
    if (!ns) return null;
    if (/运价类别|收费重量|RATECLASS|CHARGEABLEWEIGHT/.test(ns)) return '__BLANK__';        // 承运人填，留空
    if (/NO\.?OFPIECES|件数NO|PIECESNO/.test(ns)) return 'boxCount';                        // 件数 = 箱数
    if (/货物品名|NATUREANDQUANTITY|DESCRIPTIONOFGOODS/.test(ns)) return 'nameEn';          // 货描 = 英文品名
    return null;
  }

  /** v1.6.16：判断某行是否「可能」是明细表头行——用于兜底识别的合理性闸门。
   *  背景 bug：Aramex 模板第 3 行公司名 "Aramex-Si·no·trans ..." 因含子串 "no"，
   *  被 matchHeaderAlias 整行判成 no 字段（11 列同一字段），进而被当成明细表头行 →
   *  itemsRow 错判为 4 → 第 4 行表头 "SHIPPER'S LETTER OF INSTRUCTION" 被数据覆盖。
   *  闸门 1：列头必须映射到 >=3 个「不同字段」（整行同一字段必为误判）。
   *  闸门 2：该行不能是「大跨度合并区」行（标题/公司名常整行合并，真表头行每列独立）。 */
  function _isPlausibleHeaderRow(ws, rowNumber, map, count) {
    if (!(count >= 3)) return false;
    var seen = {}, kinds = 0;
    Object.keys(map).forEach(function (c) { if (!seen[map[c]]) { seen[map[c]] = 1; kinds++; } });
    if (kinds < 3) return false;
    var spans = [];
    try {
      (ws.model.merges || []).forEach(function (m) {
        var mm = String(m).match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
        if (!mm) return;
        if (parseInt(mm[2], 10) !== rowNumber || parseInt(mm[4], 10) !== rowNumber) return;
        var c1 = _colNum(mm[1]), c2 = _colNum(mm[3]);
        if (c2 - c1 + 1 >= 3) spans.push({ c1: c1, c2: c2 });
      });
    } catch (e) {}
    if (!spans.length) return true;
    var inside = 0, total = 0;
    Object.keys(map).forEach(function (c) {
      var cn = parseInt(c, 10); total++;
      for (var i = 0; i < spans.length; i++) {
        if (cn >= spans[i].c1 && cn <= spans[i].c2) { inside++; break; }
      }
    });
    // 阈值取 0.85：只有「几乎整行都被同一个大合并区覆盖」才判为标题/公司名行。
    // 真实明细表头行常含跨列合并（如「货物描述」跨 3 列），阈值过低会误伤（KLN 曾因此被拒）。
    return !(total > 0 && (inside / total) >= 0.85);
  }

  /** v1.6.16：整行「同一长文本重复 >=3 格」= 合并区标签行的铁证（数据行不会这样）。
   *  用于写明细值之前的最后一道防御，避免表头被数据覆盖。 */
  function _looksLikeMergedLabelRow(ws, rowNumber) {
    var cnt = {}, hit = false;
    try {
      ws.getRow(rowNumber).eachCell({ includeEmpty: false }, function (cell) {
        var s = cellString(cell);
        if (!s || s.length < 8 || /\{\{/.test(s)) return;
        cnt[s] = (cnt[s] || 0) + 1;
        if (cnt[s] >= 3) hit = true;
      });
    } catch (e) {}
    return hit;
  }

  function scanTemplate(wb) {
    var result = { fields: [], itemFields: [], itemsRow: -1, itemHeaderMap: {}, sheetName: '' };
    // v1.6.21：记录模板自带的图片数量（LOGO 保真基线）。
    //   订舱单模板常含货代 LOGO（GEODIS 1 张 PNG、KLN 4 张位图）；若导出后数量变少，
    //   说明 LOGO 被写出过程丢弃，必须报错而不是静默出一张无 LOGO 的单。
    try {
      var _mediaN = 0;
      (wb.worksheets || []).forEach(function (w) {
        if (w && w.getImages) _mediaN += w.getImages().length;
      });
      if (!_mediaN && wb.model && wb.model.media) _mediaN = wb.model.media.length;
      result.mediaCount = _mediaN;
      try { wb._mediaCount = _mediaN; } catch (e) {}
    } catch (e) { result.mediaCount = 0; }
    var ws = wb.worksheets[0];
    if (!ws) return result;
    result.sheetName = ws.name;
    var seen = {}, seenItem = {};
    ws.eachRow({ includeEmpty: false }, function (row, rowNumber) {
      row.eachCell({ includeEmpty: false }, function (cell) {
        var v = cell.value;
        var s = (v && v.richText) ? v.richText.map(function (t) { return t.text; }).join('') : (typeof v === 'string' ? v : '');
        if (!s) return;
        var m; PH_RE.lastIndex = 0;
        while ((m = PH_RE.exec(s))) {
          var p = m[1];
          if (p.indexOf('items.') === 0) {
            if (result.itemsRow === -1) result.itemsRow = rowNumber;
            if (!seenItem[p]) { seenItem[p] = 1; result.itemFields.push(p); }
          } else if (!seen[p]) { seen[p] = 1; result.fields.push(p); }
        }
      });
    });
    // 兜底：没有占位符明细行时，识别真实表头区域（>=3 个可识别列头）
    if (result.itemsRow === -1) {
      var best = { row: -1, count: 0, map: {} };
      // v1.6.84：合并区从格在 ExcelJS 中镜像主格值 → 每行 count 虚高到接近满行
      //   （KLN 的 R16 与真表头 R34 同为 13），`count > best.count` 严格比较退化为
      //   「先到的满格行获胜」→ 误选 R16（INCOTERMS/OCEAN FREIGHT 区）→ itemsRow=17，
      //   审计维度 D 把 R17 运费复选框 ☑/☐ 合法渲染误判为「表头被改写」而拦截导出。
      //   此处构建合并从格坐标集，统计只数主格；配合上限 30→60（KLN 表头 R34、GEODIS R37）。
      //   fillTemplate 不走 scanTemplate（明细定位有独立 preset/block 机制），仅影响审计与 ui 解析。
      var _mset = {};
      try {
        (ws.model.merges || []).forEach(function (m) {
          var mm = String(m).match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
          if (!mm) return;
          var _c1 = _colNum(mm[1]), _c2 = _colNum(mm[3]);
          for (var _rr = parseInt(mm[2], 10); _rr <= parseInt(mm[4], 10); _rr++)
            for (var _cc = _c1; _cc <= _c2; _cc++)
              if (!(_rr === parseInt(mm[2], 10) && _cc === _c1)) _mset[_rr + ':' + _cc] = 1;
        });
      } catch (e) {}
      ws.eachRow({ includeEmpty: false }, function (row, rowNumber) {
        if (rowNumber > 60) return;
        var map = {}, count = 0;
        row.eachCell({ includeEmpty: false }, function (cell, colNumber) {
          if (_mset[rowNumber + ':' + colNumber]) return;
          var v = cell.value;
          var s = (v && v.richText) ? v.richText.map(function (t) { return t.text; }).join('') : (typeof v === 'string' ? v : '');
          var f = matchHeaderAlias(s);
          if (f && !map[colNumber]) { map[colNumber] = f; count++; }
        });
        // v1.6.16：加合理性闸门，避免公司名/标题行（整行合并 + 同字段）被当成明细表头行
        if (count > best.count && _isPlausibleHeaderRow(ws, rowNumber, map, count)) {
          best = { row: rowNumber, count: count, map: map };
        }
      });
      if (best.count >= 3) {
        result.itemsRow = best.row + 1;
        result.itemHeaderMap = best.map;
      }
    } else {
      result.itemHeaderMap = scanItemHeader(ws, result.itemsRow);
    }
    return result;
  }

  /** 模板表头字符串读取（模块级，供表头识别填充使用） */
  function _cellStr(cell) {
    if (!cell) return '';
    var v = cell.value;
    if (!v) return '';
    if (v.richText) return v.richText.map(function (t) { return t.text; }).join('');
    if (typeof v === 'string') return v;
    if (v.text !== undefined) return v.text;
    if (v.formula !== undefined) return v.result !== undefined ? String(v.result) : '';
    if (v.sharedString !== undefined) return String(v.sharedString);
    return String(v);
  }

  /** 解析模板表头标签 -> {party, field, line}；非收发人字段标签返回 null */
  var PARTY_RE = [
    // v1.5.26 「我司/我方/开票方」=发货人(开票方)；「贵司」=收货人
    { re: /(发件人|发货人|托运人|我司|我方|开票方|开票人|开票单位|SHIPPER|SELLER)/i, party: 'shipper' },
    { re: /(收货人|收货|收件人|收件|贵司|CONSIGNEE|BUYER)/i, party: 'consignee' },
    { re: /(通知人|NOTIFY)/i, party: 'notify' }
  ];
  /** v1.4.60 排除词：这些是「商品/银行/注册/销售」类标签，绝不能被当成收发人或地址字段。
   *  典型误伤：中运通达 G20「Products Name中文品名」曾命中 /NAME/ → consignee.name；
   *           A18「VAT注册地址」、T20「销售地址」曾命中 /地址/ → consignee.address。 */
  var LABEL_EXCLUDE_RE = /(品名|货名|品目|商品名|产品名|货物名称|PRODUCTS?\s*NAME|NAME\s*OF\s*(GOODS|COMMODITY|PRODUCT)|销售|注册|开户|银行|BANK|规格|材质|型号|用途|品牌|海关编码|HS\s*CODE|申报要素|制造商|MANUFACTURER)/i;

  function mapHeaderLabel(text) {
    if (!text || /\{\{/.test(text)) return null;
    if (LABEL_EXCLUDE_RE.test(text)) return null; // v1.4.60：商品/银行/注册类标签不进 party 通道
    var party = null;
    for (var i = 0; i < PARTY_RE.length; i++) if (PARTY_RE[i].re.test(text)) { party = PARTY_RE[i].party; break; }
    if (!party) return null;
    var field = null, line = 0;
    if (/(公司|COMPANY|企业)/i.test(text)) field = 'company';
    else if (/(邮箱|EMAIL|邮件|E-?MAIL)/i.test(text)) field = 'email';
    else if (/(电话|手机|TEL|PHONE|MOBILE)/i.test(text)) field = 'tel';
    // v1.4.60：EORI / VAT / 税号 拆成三个独立字段（原先全归 taxNo，导致 VAT号 与 EORI 两格填同一个值、eori 成死字段）
    else if (/EORI/i.test(text)) field = 'eori';
    else if (/(VAT|增值税)/i.test(text)) field = 'vatNo';
    else if (/(税号|TAX)/i.test(text)) field = 'taxNo';
    else if (/(国家|国别|COUNTRY)/i.test(text)) field = 'country';
    else if (/(邮编|ZIP|POSTAL?)/i.test(text)) field = 'zip';
    else if (/(省|州|STATE|PROVINCE)/i.test(text)) field = 'state';
    else if (/(城市|CITY)/i.test(text)) field = 'city';
    else if (/(地址编码|地址库编码)/i.test(text)) field = 'warehouseCode';
    else if (/地址/i.test(text)) {
      field = 'address';
      var m = text.match(/地址([一二三四五六七八九十\d])/);
      if (m) { var cn = { '一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9, '十': 10 }; line = cn[m[1]] || parseInt(m[1], 10) || 1; }
    }
    else if (/(联系人|CONTACT)/i.test(text)) field = 'contact';
    else if (/全称/.test(text)) field = 'name'; // v1.5.26：「我司全称/单位全称」=名称（注：「公司全称」优先被 company 命中）
    else if (/(姓名|NAME)/i.test(text)) field = 'name';
    if (!field) return null;
    return { party: party, field: field, line: line };
  }

  /** 通用（非收发人）字段标签 -> 数据路径。用于真实承运商模板里「运输方式 / 起运国 / 客户单号」等
   *  未被 mapHeaderLabel(只认收发人三类) 覆盖的表头字段。path='' 表示已知但本系统无对应字段(跳过)。 */
  var GENERAL_LABEL_RULES = [
    // ---- v1.4.60 最前置：明细列标签误入表头区的排除（这些是 per-item 列，不是单据字段） ----
    { re: /总箱单?个?产品数量|单箱数量|每箱数量|单箱产品数量/, path: '' },
    // ---- v1.4.60 新增：原先规则表完全没有、导致用户录入被静默丢弃的单据字段 ----
    { re: /(发票号|發票號|INVOICE\s*(NO\b|NUMBER|#))/i, path: 'invoiceNo' },
    { re: /(发票日期|开票日期|INVOICE\s*DATE)/i, path: 'invoiceDate' },
    { re: /(合同号|合約號|CONTRACT\s*(NO\b|NUMBER))/i, path: 'contractNo' },
    { re: /(付款方式|支付方式|付款条款|PAYMENT\s*(TERMS?|METHOD))/i, path: 'paymentTerms' },
    { re: /(唛头|唛号|嘜頭|SHIPPING\s*MARKS?|MARKS?\s*(&|AND)\s*(NOS?|NUMBERS?))/i, path: 'shippingMarks' },
    { re: /(船名|航次|VESSEL|VOYAGE)/i, path: 'vessel' },
    { re: /(ETD|开船日期?|预计离港|离港日期)/i, path: 'etd' },
    { re: /(箱型|柜型|CONTAINER\s*TYPE)/i, path: 'containerType' },
    { re: /(箱量|柜量|柜数|CONTAINER\s*(QTY|QUANTITY))/i, path: 'containerQty' },
    { re: /(交货条款|贸易条款|价格条款|成交条款|INCOTERMS?|TRADE\s*TERMS?|DELIVERY\s*TERMS?)/i, path: 'incoterms' },
    // 进口商 = 收货人（云途 B2B 模板用语）。税号规则须在名称规则之前，否则「进口商税号」被名称截胡
    { re: /进口商\s*(税号|VAT|EORI)/i, path: 'consignee.vatNo' },
    { re: /进口商\s*(名称|公司)?/, path: 'consignee.company' },
    { re: /运输方式/, path: 'transport' },
    // v1.6.46：服务渠道（亚丰发票 A2「服务*」标签，值区写入所选物流渠道名；v1.6.46 前官方模板此处残留示例值）
    { re: /(服务渠道|^\s*服务\s*\*?\s*$)/, path: 'serviceChannel' },
    { re: /起运(国|港|地)/, path: 'pol' },
    { re: /目的(国|港|地区|地)/, path: 'pod' },
    { re: /贸易国/, path: 'tradeCountry' }, // v1.5.31 贸易国（地区）=收货人国家（固定 consignee.country 中文名，不随区块重定向）
    { re: /(报关|清关)方式/, path: 'customsType' },
    { re: /成交方式/, path: 'incoterms' },
    { re: /(客户订单号|客户单号|订单号|PO\s*NUMBER|PO号|P\.O\.)/i, path: 'orderNos' },
    { re: /参考号/, path: '' }, // v1.6.47：参考号栏不再填订单号（用户要求；全库扫描仅亚丰系3张模板含此标签）
    { re: /(申报币种|申报货币)/i, path: 'currency' }, // v1.6.47 申报币种=向导币种（默认USD；云途申报模板同受益；不碰投保币种）
    { re: /(预计总件数|总包装件数|预计件数|箱数)/, path: 'totals.boxCount' },
    { re: /(预计重量|总毛重|总重)/, path: 'totals.gw' },
    // v1.5.40 货箱重量=毛重：表头字段「货箱重量」也填 totals.gw（用户要求全模板通用；明细列头由 HEADER_ALIASES gw 处理）
    { re: /货箱重量/, path: 'totals.gw' },
    { re: /(预计体积|总体积)/, path: 'totals.volume' },
    { re: /(申报总价值|总申报价值)/, path: 'totals.amount' },
    { re: /(货物品名|商品品名|^品名$)/, path: 'goodsSummary' },
    { re: /备注/, path: 'remark' },
    // v1.4.60：EORI / VAT / 税号 三分（原先 VAT号 与 EORI 同映射到 taxNo，两格填同值）
    { re: /EORI/i, path: 'consignee.eori', partyScoped: true },
    { re: /(VAT|增值税)/i, path: 'consignee.vatNo', partyScoped: true },
    { re: /(税号|TAX\s*(ID|NO))/i, path: 'consignee.taxNo', partyScoped: true },
    { re: /仓库代码|WAREHOUSE\s*CODE|海外仓代码|仓库编号|FBA代码/, path: 'consignee.warehouseCode', partyScoped: true },
    // v1.4.57：亚丰模板「地址库编码」(FBA 货件地址库编码，无 party 前缀) → consignee.warehouseCode
    { re: /地址库编码/, path: 'consignee.warehouseCode', partyScoped: true },
    // v1.4.50：补"国家/省/城市/邮编/地址/电话/邮箱/联系人/姓名/公司"等纯字段标签（无"发件人/收货人"等 party 词时也能识别）
    // v1.4.60：加 partyScoped —— 由 buildLabelMap 按「所在区块最近的 party 词」重定向，
    //          否则带 NOTIFY 区块的模板会把通知人的国家/电话错填成收货人的值。
    { re: /国家|国别|COUNTRY/i, path: 'consignee.country', partyScoped: true },
    { re: /邮编|ZIP|POSTAL?/i, path: 'consignee.zip', partyScoped: true },
    { re: /省|州|STATE|PROVINCE/i, path: 'consignee.state', partyScoped: true },
    { re: /城市|CITY/i, path: 'consignee.city', partyScoped: true },
    { re: /地址/i, path: 'consignee.address', partyScoped: true },
    { re: /电话|手机|TEL|PHONE|MOBILE/i, path: 'consignee.tel', partyScoped: true },
    { re: /邮箱|EMAIL|邮件|E-?MAIL/i, path: 'consignee.email', partyScoped: true },
    { re: /联系人|CONTACT/i, path: 'consignee.contact', partyScoped: true },
    { re: /姓名|NAME/i, path: 'consignee.name', partyScoped: true },
    { re: /公司|COMPANY|企业/i, path: 'consignee.company', partyScoped: true },
    { re: /(揽货渠道|客户渠道|服务渠道|服务$)/, path: '' } // 无对应字段，跳过
  ];

  /** 统一字段标签识别：先试收发人三类(mapHeaderLabel)，再试通用字段词典。
   *  返回 {party, field, path, line, kind} 或 null。 */
  function mapFieldLabel(text, ctxParty) {
    if (!text || /\{\{/.test(text)) return null;
    var p = mapHeaderLabel(text);
    if (p) return { party: p.party, field: p.field, path: p.party + '.' + p.field, line: p.line, kind: 'party' };
    var t = String(text).trim();
    for (var i = 0; i < GENERAL_LABEL_RULES.length; i++) {
      var rule = GENERAL_LABEL_RULES[i];
      if (!rule.re.test(t)) continue;
      var path = rule.path;
      if (!path) return null; // 跳过规则：模板有此标签但系统无对应字段
      // v1.4.60 排除词：纯字段兜底通道（partyScoped）不得吃下「品名/销售地址/VAT注册地址/开户银行」等
      if (rule.partyScoped && LABEL_EXCLUDE_RE.test(t)) return null;
      // v1.4.60 区块就近归属：NOTIFY 区块内的「国家/电话/地址」归 notify，不再无脑归 consignee
      var party = null, field = null;
      if (rule.partyScoped && path.indexOf('consignee.') === 0) {
        var tgt = (ctxParty === 'shipper' || ctxParty === 'notify') ? ctxParty : 'consignee';
        field = path.slice('consignee.'.length);
        party = tgt;
        path = tgt + '.' + field;
      }
      return { party: party, field: field, path: path, line: 0, kind: 'general' };
    }
    return null;
  }

  /** 扫描模板表头区，生成标签->字段映射(labelMap)，供填充与 UI 编辑。
   *  itemsRowNum：明细表头行号，其之上的表头区才是字段标签所在；传 -1 时默认扫前 25 行。 */
  function buildLabelMap(wb, itemsRowNum, opts) {
    // v1.6.18：opts.booking=true 时启用「订舱单」专用识别分支（长双语标签 / 退化别名不整行跳过 / 收发人值区在下方）
    //   其余模板不传 opts → 行为与 v1.6.17 完全一致。
    var IS_BOOKING = !!(opts && opts.booking);
    var ws = wb.worksheets[0];
    if (!ws) return [];
    var mergedMaps = buildMergedMaps(ws);
    var map = [];
    var end = (itemsRowNum && itemsRowNum !== -1) ? itemsRowNum - 1 : 25;
    end = Math.min(end, 60);
    var seen = {};
    var curParty = '', curPartyRow = 0; // v1.4.60 区块就近归属状态
    for (var r = 1; r <= end; r++) {
      var row = ws.getRow(r);
      // v1.4.58：跳过「明细表头行」——该行有 >=3 个可 matchHeaderAlias 识别的明细列头
      //（如亚丰「货箱编号/中文品名/型号/数量/长宽高」），它们不是单据字段标签。
      // 若不跳过，「箱数*」「总箱单个产品数量*」「总申报价值（USD）」会被 GENERAL_LABEL_RULES
      // 误判为 totals.boxCount / totals.amount 标签，fillByFieldLabels 把 totals 值写进
      // 标签右侧第一个空格 → 覆盖相邻明细表头（亚丰 K27/M27/O27 被 13/13/2869.6 破坏）。
      var hdrCnt = 0;
      row.eachCell({ includeEmpty: false }, function (cellH) {
        // v1.6.46：合并从属格不参与明细列头计数——官方表单模板（亚丰10.23）值区 F:H 合并
        // 填示例值「否」，从属格传播同值被 matchHeaderAlias 误判为 electrified ×3，
        // 整行被当成明细表头跳过，表头区标签（服务*/客户订单号…）全部漏配。
        if (mergedMaps.subordinate[r + ',' + cellH.col]) return;
        if (matchHeaderAlias(_cellStr(cellH))) hdrCnt++;
      });
      if (IS_BOOKING) {
        // v1.6.18（仅订舱单）：改用「明细列头白名单关键词」判定明细表头行。
        //   原逻辑用 matchHeaderAlias 计数，会被退化别名误命中（'H(CM)'->H 命中 SHIPPER'S、(NO 命中 NOTIFY)），
        //   把 R11/R14 这类收发人标签行整行跳过 → labelMap 为空 → 收发货人填不出来。
        var _kwCnt = 0;
        row.eachCell({ includeEmpty: false }, function (cellK) {
          if (/(件数|箱数|箱号|毛重|净重|体积|数量|长|宽|高|PCS|PIECES|CARTON|CTNS|CTN|WEIGHT|MEASUREMENT)/i.test(_cellStr(cellK))) _kwCnt++;
        });
        if (_kwCnt >= 3) continue;
      } else if (hdrCnt >= 3) continue;
      // v1.4.60 区块归属：本行若出现「发件人/收件人/通知人」等 party 词，则其后（8 行内）的
      // 纯字段标签（国家/电话/邮编…）归属该 party。超过 8 行视为脱离区块，回落 consignee。
      row.eachCell({ includeEmpty: false }, function (cellP) {
        var sp = _cellStr(cellP);
        if (!sp || /\{\{/.test(sp) || LABEL_EXCLUDE_RE.test(sp)) return;
        for (var pi = 0; pi < PARTY_RE.length; pi++) {
          if (PARTY_RE[pi].re.test(sp)) { curParty = PARTY_RE[pi].party; curPartyRow = r; return; }
        }
      });
      if (curParty && (r - curPartyRow) > 8) { curParty = ''; curPartyRow = 0; }
      row.eachCell({ includeEmpty: false }, function (cell, c) {
        // 跳过合并从属格：同一合并块只在其主格处理一次，避免把值填进标签跨度破坏版式
        if (mergedMaps.masterOf[r + ',' + c]) return;
        var s = _cellStr(cell);
        if (!s || /\{\{/.test(s)) return;
        // v1.4.65：跳过装饰文字——真实字段标签（地址/邮箱/电话/公司电话等）通常 2-12 字；
        // 装饰/警告/提示文字（"因亚马逊地址时常变动..." "禁止私自修改..." 等）通常 20+ 字，
        // 后者若含"地址"等关键词会被 mapFieldLabel 误识别为字段标签，并因合并主格 mr.right 跨度大
        // 触发 fillByFieldLabels 把值写到合并区外的独立格子（V15 等模板装饰区）造成污染
        if (IS_BOOKING) {
          // v1.6.18（仅订舱单）：放行中英双语长标签（如「托运人姓名及地址\nSHIPPER'S NAME AND ADDRESS」=31 字），
          //   但仅限收发人/名称/地址类，避免装饰提示文字被当成字段标签。
          if (s.length > 60) return;
          if (s.length > 20 && !/(名称|姓名|地址|托运人|收货人|通知人|SHIPPER|CONSIGNEE|NOTIFY|NAME|ADDRESS)/i.test(s)) return;
        } else if (s.length > 20) return;
        // v1.6.18（仅订舱单）：收发人「姓名及地址」标签 —— 值区在标签正下方的同宽空合并块（全屏表单式模板）
        if (IS_BOOKING && !LABEL_EXCLUDE_RE.test(s) && /(姓名|名称|地址|NAME|ADDRESS)/i.test(s)) {
          var _pb = null;
          for (var _pi = 0; _pi < PARTY_RE.length; _pi++) if (PARTY_RE[_pi].re.test(s)) { _pb = PARTY_RE[_pi].party; break; }
          if (_pb) {
            var _mrg1 = (mergedMaps.masterRange || {})[r + ',' + c];
            var _mrg2 = _mrg1 ? (mergedMaps.masterRange || {})[( _mrg1.top + 1) + ',' + _mrg1.left] : null;
            if (_mrg2 && _mrg1 && _mrg2.left === _mrg1.left && _mrg2.right === _mrg1.right && !_cellStr(ws.getCell(_mrg1.top + 1, _mrg1.left))) {
              var _keyB = r + ',' + c;
              if (!seen[_keyB]) {
                seen[_keyB] = 1;
                map.push({ r: r, c: c, label: s, path: _pb + '.name', party: _pb, field: 'nameAddr', line: 0, kind: 'party', resolved: true, below: { r: _mrg1.top + 1, c: _mrg1.left } });
              }
              return;
            }
          }
        }
        var info = mapFieldLabel(s, curParty);
        if (!info) return;
        var key = r + ',' + c;
        if (seen[key]) return;
        seen[key] = 1;
        map.push({ r: r, c: c, label: s, path: info.path, party: info.party, field: info.field, line: info.line, kind: info.kind, resolved: !!info.path });
      });
    }
    return map;
  }

  /** 按标签映射填充表头区字段：对每个 resolved 标签，找到其右侧值格(跳过合并标签跨度/下一个标签)写入。
   *  与 fillHeaderByLabels 互补——它只处理收发人三类，此处处理全部(含收发人，幂等不冲突)。 */
  function fillByFieldLabels(ws, data, labelMap, mergedMaps, isBooking) {
    if (!labelMap || !labelMap.length) return;
    var labelCols = {};
    labelMap.forEach(function (e) { (labelCols[e.r] = labelCols[e.r] || {})[e.c] = true; });
    var PH_TEST = /\{\{\s*([A-Za-z0-9_.]+)\s*\}\}/;
    labelMap.forEach(function (e) {
      // v1.6.18（仅订舱单）：收发人「姓名及地址」标签 → 写入标签正下方的空合并块（名称换行地址）
      if (e && e.field === 'nameAddr' && e.below) {
        var _pp = data[e.party] || {};
        var _txt = [_pp.name || _pp.company || '', _pp.address || ''].filter(Boolean).join('\n');
        if (!_txt) return;
        try { ws.getCell(e.below.r, e.below.c).value = _txt; } catch (e1) {}
        return;
      }
      if (!e.resolved || !e.path) return;
      var val;
      if (e.party && e.field === 'address' && e.line > 0 && data[e.party] && data[e.party].address) {
        // v1.6.47：地址一/二/三按源地址换行拆行——没有第 N 行就留空，
        // 不再把整串地址重复写进每一行（用户实测：地址一二三同值重复）
        var lines = String(data[e.party].address).split(/\r?\n/);
        val = lines[e.line - 1] || '';
      } else {
        val = getPath(data, e.path);
      }
      if (val === undefined || val === null || val === '') return;
      var spanEnd = e.c;
      var mr = mergedMaps.masterRange[e.r + ',' + e.c];
      if (mr) spanEnd = Math.max(spanEnd, mr.right);
      var vStart = spanEnd + 1;
      var target = null;
      for (var cc = vStart; cc <= vStart + 12; cc++) {
        if (labelCols[e.r] && labelCols[e.r][cc]) break; // 撞到下一个标签，停止
        // v1.4.63：跳过合并从属格——避免 PASS1 清空合并区从属格后 fillByFieldLabels 误把值写进从属格，
        //          触发 ExcelJS 联动把整个合并区（H1:U14 等模板装饰大区）同步成该值
        if (mergedMaps && mergedMaps.subordinate && mergedMaps.subordinate[e.r + ',' + cc]) continue;
        var tc = ws.getRow(e.r).getCell(cc);
        var ts = _cellStr(tc);
        if (ts) { var m = ts.match(PH_TEST); if (m && m[1] === e.path) { target = tc; break; } }
      }
      // v1.4.63：fallback 写 vStart 也必须跳合并从属格（合并区只有主格可写）
      if (!target && !(labelCols[e.r] && labelCols[e.r][vStart]) && !(mergedMaps && mergedMaps.subordinate && mergedMaps.subordinate[e.r + ',' + vStart])) target = ws.getRow(e.r).getCell(vStart);
      if (!target) return;
      // v1.6.18（仅订舱单）：不覆盖已有静态文本。
      //   原因：订舱单放行长标签后，会把「INCOTERMS (贸易术语)」这类标签右侧的静态文字
      //   （KLN「OCEAN FREIGHT (海运费)」）当成值区而被写坏。订舱单下只在目标格为空
      //   或含同字段占位符时才写，确保「只补空缺、不改已有」。
      if (isBooking) {
        var _curTxt = _cellStr(target);
        if (_curTxt) {
          var _phm = _curTxt.match(PH_TEST);
          if (!(_phm && _phm[1] === e.path)) return;
        }
      }
      target.value = (typeof val === 'number') ? val : String(val);
    });
  }

  /** 模板表头识别填充：把发货人/收货人/地址/电话按模板自身表头标签写入对应单元格。
   *  两遍：先清理值列里的样本残留，再按标签写入（避免写入后被清理）。仅写入空单元格或同字段占位符。 */
  function fillHeaderByLabels(ws, data, headerEnd, itemsRowNumArg, writeEnd, isBooking) {
    headerEnd = headerEnd || 25;
    // v1.5.27：PASS2 写值范围独立于 headerEnd。无占位符模板的 itemsRow 常被 scanTemplate 兜底
    // 提前判到 R4-6（明细表头行），headerEnd=itemsRow 导致 R19-23 的「我司全称/地址/联系人」等
    // 发货人信息区被跳过不填。写值只写右侧空格、不清任何东西，扩展到 writeEnd(默认25) 安全。
    writeEnd = writeEnd || headerEnd;
    // 值列：表头区（明细行之上）内包含 {{}} 占位符的列。
    // 关键：明细占位行(itemsRowNum)的 {{items.*}} 绝不能计入——否则其所在列(B/C/D…/I/K)
    // 被误判为「值列」，导致该列上方所有静态版式标签（承运商抬头/贸易术语/船名航次/货描表头…）
    // 在 PASS1 被误清，模板整体走样。仅扫描明细行之上区域。
    var valueCols = {};
    var valueEnd = (itemsRowNumArg && itemsRowNumArg !== -1) ? Math.min(headerEnd, itemsRowNumArg - 1) : headerEnd;
    for (var r = 1; r <= valueEnd; r++) {
      var row = ws.getRow(r);
      row.eachCell({ includeEmpty: true }, function (cell, col) {
        if (/\{\{/.test(_cellStr(cell))) valueCols[col] = true;
      });
    }
    // 合并单元格成员表：key = r + ',' + c；mergedMaster[r,c] = true 表示该单元格属于某个合并范围
    var mergedCell = {};
    // v1.4.50：mergedSubordinate 仅标记从属格（不含主格），供 PASS2 写值时跳过——避免合并从属格 _cellStr 返回主格值让 for 循环 c++ 越界
    var mergedSubordinate = {};
    (ws.model.merges || []).forEach(function (m) {
      var mm = (typeof m === 'string') ? m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/) : null;
      if (!mm) return;
      var c1 = _colNum(mm[1]), r1 = parseInt(mm[2], 10), c2 = _colNum(mm[3]), r2 = parseInt(mm[4], 10);
      for (var rr = r1; rr <= r2; rr++) for (var cc = c1; cc <= c2; cc++) mergedCell[rr + ',' + cc] = true;
      // 主格 (r1, c1) 不算 subordinate；从属格 (rr != r1 || cc != c1) 才算
      for (var rr2 = r1; rr2 <= r2; rr2++) for (var cc2 = c1; cc2 <= c2; cc2++) {
        if (rr2 === r1 && cc2 === c1) continue;
        mergedSubordinate[rr2 + ',' + cc2] = true;
      }
    });
    // 这些词出现在单元格里时视为「标签/静态文本」，保留不清理。
    // 注意：「地址/电话/邮箱/联系人」等由 mapHeaderLabel 识别保护，不在这里兜底，
    // 否则会把 JW PEI、Noul LLC 等模板样本地址残留也保留下来。
    var KEEP = /(编码|编号|号|库|液体|粉末|危险品|清关|交税|交货|派送|参考|备注|保价|投保|箱数|商品|申报|材质|海关|用途|品牌|型号|英文|中文|品名|数量|重量|长|宽|高|带电|带磁|图片|链接|销售|价格|名称|发件人|收件人|发货人|通知人|收货|装货|卸货|船名|航次|委托|贸易术语|SHIPPER|CONSIGNEE|NOTIFY|BOOKING|INSTRUCTION|PO|NO\.|承运人|运费|吨位|航班|日期|文件|通知|声明|托运|到达|始发|体积|进仓|运单|预留)/i;

    // v1.4.50：扫描可识别 label cell，计算它们右侧"应该清的值 cell"（兼容无 {{}} 占位符的纯标签模板，
    //          例如中运通达-FBA订单(V3) 整张表没有任何 {{}} 占位符，valueCols 永远为空 → 样本数据全保留）
    // 同一行有多个 label 时，label 之间也属值 cell。
    // 识别范围：mapFieldLabel（涵盖 mapHeaderLabel 三类收发人 + GENERAL_LABEL_RULES 通用字段如仓库代码/运输方式/客户单号）
    var labelCellValueRanges = {}; // r -> [{c1,c2}]  闭区间
    var merged = ws.model.merges || [];
    function _parseMerge(m) {
      if (typeof m === 'string') {
        var mm = m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
        if (!mm) return null;
        return { r1: parseInt(mm[2], 10), c1: _colNum(mm[1]), r2: parseInt(mm[4], 10), c2: _colNum(mm[3]) };
      }
      return null;
    }
    var labelCellList = []; // [{r, c, spanEnd}]  spanEnd = 标签合并区右边界
    for (var rL = 1; rL <= valueEnd; rL++) {
      var rowL = ws.getRow(rL);
      rowL.eachCell({ includeEmpty: false }, function (cellL, cL) {
        var sL = _cellStr(cellL);
        if (!sL || /\{\{/.test(sL)) return;
        if (!mapFieldLabel(sL)) return; // v1.4.50：用更宽的 mapFieldLabel（涵盖 GENERAL_LABEL_RULES，如"收件人(仓库代码)"/"运输方式"等）
        var spanEndL = cL;
        for (var mi = 0; mi < merged.length; mi++) {
          var m = _parseMerge(merged[mi]);
          if (m && m.r1 <= rL && rL <= m.r2 && m.c1 <= cL && cL <= m.c2) { spanEndL = Math.max(spanEndL, m.c2); break; }
        }
        labelCellList.push({ r: rL, c: cL, spanEnd: spanEndL });
      });
    }
    // 按行分组 label，按列排序
    var labelByRow = {};
    labelCellList.forEach(function (lc) { (labelByRow[lc.r] = labelByRow[lc.r] || []).push(lc); });
    Object.keys(labelByRow).forEach(function (rKey) {
      var arr = labelByRow[rKey].sort(function (a, b) { return a.c - b.c; });
      labelCellValueRanges[rKey] = [];
      for (var li = 0; li < arr.length; li++) {
        var start = arr[li].spanEnd + 1;
        var end = (li + 1 < arr.length) ? arr[li + 1].c - 1 : (start + 12); // 限 12 格防越界
        if (start <= end) labelCellValueRanges[rKey].push({ c1: start, c2: end });
      }
    });

    // v1.6.22：逐行预扫「模板静态文字格」——非占位符、非 label 的实义文字。
    // 用途：PASS1 清理 label 右侧值格时，若 label 与该格之间夹着静态文字（如 OCEAN VESSEL 与
    //      下一列 H22「出单方式」之间的表头字），则该格属于静态表头区，不得当样本残留清空。
    // ⚠️ 此预扫只用 eachCell 读取，绝不在构建 labelCellValueRanges 时调用 ws.getRow(r).getCell(sc)
    //    ——后者会在 ExcelJS 内部产生隐蔽副作用（实测会导致其他模板数据丢失/样本泄露）。
    var staticTextCells = {}; // {'r,c': true}
    for (var rS = 1; rS <= headerEnd; rS++) {
      (function (rowNum) {
        var rowS = ws.getRow(rowNum);
        rowS.eachCell({ includeEmpty: false }, function (cellS, colS) {
          var sS = _cellStr(cellS);
          if (!sS) return;
          if (/\{\{/.test(sS)) return;
          if (mapFieldLabel(sS)) return;
          staticTextCells[rowNum + ',' + colS] = true;
        });
      })(rS);
    }

    // v1.6.22：订舱单「静态表头词」兜底词典。
    //   场景：模板里某些表头短语（如 GEODIS「GID CODE」、CHR「Shipping Order」、KLN「出单方式」）
    //   既不是 {{}} 占位符，也未被 mapFieldLabel 识别为字段标签，却位于 label 右侧的「盲区」值区
    //   （该 label 右侧本行无后继 label 夹住，值区被盲目扩到 +12 格）→ 会被 PASS1 当样本残留清空。
    //   范围：仅订舱单（IS_BOOKING）且仅「盲区」分支生效，避免影响发票/申报模板。
    //   证据：全量扫描 6 家订舱单模板，PASS1 误清的静态文字仅 3 种（GID CODE/出单方式/Shipping Order）。
    var BOOKING_STATIC_HEADER_RE = /^(gid\s*code|shipping\s*order|出单方式|正本提单|电放提单|sea\s*waybill|original\s*b\/?l|telex\s*release|装卸方式|本地费用\s*支付币种|cy\s*\/\s*cy|cy\s*\/\s*dr|cfs\s*\/\s*cfs|cfs\s*\/\s*cy|service\s*mode|bl\s*type|提单类型|prepaid|collect|exw|foa|fob|cif|others|cny|hkd|usd|freight\s*term|trade\s*term|currency|付款币种|_{3,}\s*x\s*\d{2}'?\s*(gp|hq)?|.*manufacturer.*|.*制造商.*)$/i;

    // v1.7.8：订舱单模板预填的功能性邮箱（真实案例 BOOKING_1978183_1978182：ASOS B10
    //   violet.jia@lns.maersk.com 被当样本残留清空——ExcelJS 往返实证非丢格，是本 PASS1 误清）。
    //   邮箱是物流商收件联系途径而非业务残留，一律保留。仅订舱单 scope，不影响发票/申报模板。
    var BOOKING_EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;

    // PASS 1：清理值列里的样本残留（非占位符、非标签、非静态文本）。
    // 合并单元格成员只保留包含标签词的静态文本；具体样本数据（如旧地址、旧公司名）仍清空。
    // v1.4.50：兼容无 {{}} 占位符模板——按 mapFieldLabel label 右侧值格也清；label 右侧的值合并区（主格+从属格）也清（之前 mergedCell skip 会跳过整片合并区导致样本残留）
    for (var r1 = 1; r1 <= headerEnd; r1++) {
      var rowA = ws.getRow(r1);
      // v1.6.22：本行 label 列表（按列排序），用于判断「label 与该格之间是否夹静态文字」
      var rowLabelsSorted = (labelByRow[r1] || []).slice().sort(function (a, b) { return a.c - b.c; });
      rowA.eachCell({ includeEmpty: true }, function (cell, col) {
        var s = _cellStr(cell);
        // v1.4.54：保护明细表头行（列标签 SKU/MODEL/DESCRIPTION/QTY 等），避免被当样本残留清空导致表头空白、数据列整体右移
        if (itemsRowNumArg && itemsRowNumArg !== -1 && r1 >= itemsRowNumArg - 3 && r1 <= itemsRowNumArg - 1) return;
        if (/\{\{/.test(s)) return;
        if (mapFieldLabel(s)) return; // v1.4.50：用更宽的 mapFieldLabel 保护"运输方式/客户单号/PO号"等 GENERAL_LABEL_RULES 也被识别为 label（避免被误清）
        var inLabelRange = false;
        if (labelCellValueRanges[r1]) {
          for (var ri = 0; ri < labelCellValueRanges[r1].length; ri++) {
            var rg = labelCellValueRanges[r1][ri];
            if (col >= rg.c1 && col <= rg.c2) { inLabelRange = true; break; }
          }
        }
        // v1.4.50：label 右侧值格（无论合并与否）都允许清——避免样本数据占据合并值格
        // v1.4.63：但合并从属格（subordinate cells）必须跳过——清空从属格会联动 ExcelJS 把整个合并区（H1:U14 警告区等）都设空字符串
        if (inLabelRange) {
          if (mergedSubordinate[r1 + ',' + col]) return; // 合并从属格不参与清理
          if (KEEP.test(s)) return; // 含保留词不动
          if (isBooking && BOOKING_EMAIL_RE.test(String(s).trim())) return; // v1.7.8：功能性邮箱保留
          // v1.6.22：若「该格左侧最近的 label」与「该格」之间夹着模板静态文字，则该格处于静态表头区，
          //   不是 label 的值格，不得清空（修盲扫 12 格导致 6 家模板 15 处静态文字被误删）。
          var nearestLabelCol = 0;
          for (var li2 = 0; li2 < rowLabelsSorted.length; li2++) {
            if (rowLabelsSorted[li2].c < col) nearestLabelCol = rowLabelsSorted[li2].c; else break;
          }
          var sandwiched = false;
          for (var ck = nearestLabelCol + 1; ck < col; ck++) {
            if (staticTextCells[r1 + ',' + ck]) { sandwiched = true; break; }
          }
          if (sandwiched) return; // 保护静态表头，保留原值
          // v1.6.22（仅订舱单）：盲区静态表头兜底
          //   ①该格文本本身是订舱单表头短语（GID CODE / Shipping Order / 出单方式 …）
          //   ②该格是「纵向跨行合并」的主格（如 KLN H22:H24「出单方式」静态表头列）
          if (isBooking) {
            if (BOOKING_STATIC_HEADER_RE.test(String(s).replace(/\s+/g, ' ').trim())) return;
            for (var mI = 0; mI < merged.length; mI++) {
              var mG = _parseMerge(merged[mI]);
              if (mG && mG.r1 === r1 && mG.c1 === col && mG.r2 > mG.r1) return; // 纵向跨行合并主格=静态表头列
            }
          }
          if (_cbIsLabel(s) || CB_BRACKET_ADDRS[String(cell.address || '').toUpperCase()]) return; // v1.6.89 CB 保护
          cell.value = null; // v1.6.28: null 替代 ''（空串序列化后挡邻格溢出，ANHAI H19→G19 实证）
          return;
        }
        if (mergedCell[r1 + ',' + col]) return; // 非值格的合并锚点（版式标题/承运商抬头/贸易术语等）保留
        // v1.4.63：valueCols 清空也要跳合并从属格（同样的联动问题）
        if (mergedSubordinate[r1 + ',' + col]) return;
        // v1.6.34（仅订舱单）：valueCols 清空同样要过静态表头保护词典——CHR 的 CY/CY、BL Type 等复选框标签在值列上，此前被此路径清空
        if (valueCols[col] && !KEEP.test(s) && !_cbIsLabel(s) && !CB_BRACKET_ADDRS[String(cell.address || '').toUpperCase()] && !(isBooking && BOOKING_STATIC_HEADER_RE.test(String(s).replace(/\s+/g, ' ').trim())) && !(isBooking && BOOKING_EMAIL_RE.test(String(s).trim()))) cell.value = null; // v1.6.28: null 替代 ''（防挡邻格溢出；v1.6.89 加 CB 保护；v1.7.8 加邮箱保护）
      });
    }

    // PASS 2：按模板表头标签写入收发人数据
    // v1.4.50：写值时跳过合并从属格（subordinate cells）——避免 PASS1 写合并主格后 for 循环看到从属格的 _cellStr 返回主格值继续 c++ 越界写到 col 11+（用户截图"地址"4 行重复就是因为这个越界）
    // v1.5.28：增加「区块归属」——R19「我司全称」之后 8 行内的「地址/联系人/电话/Email」等纯字段标签
    //   归属 shipper（无 party 词的标签行也能填），与 buildLabelMap 的 curParty 逻辑一致
    var curParty2 = '', curPartyRow2 = 0;
    // v1.6.37：同行同字段去重——ExcelJS load 后合并从属格复制主格标签值（幽灵复制），
    //   每个从属格都会再触发一次区块归属写值，把 party 值逐格铺满右侧空格
    //   （GEODIS O2~U2 七格重影实锤）。同一行同一字段只允许写第一个命中格，后续触发全部跳过。
    var pass2Written = {};
    var pass2MasterOf = {};
    (ws.model.merges || []).forEach(function (mg) {
      var mm2 = (typeof mg === 'string') ? mg.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/) : null;
      if (!mm2) return;
      var mr2 = +mm2[2], mc2 = _colNum(mm2[1]), mr3 = +mm2[4], mc3 = _colNum(mm2[3]);
      for (var rr2 = mr2; rr2 <= mr3; rr2++) for (var cc2 = mc2; cc2 <= mc3; cc2++) {
        if (rr2 === mr2 && cc2 === mc2) continue;
        pass2MasterOf[rr2 + ',' + cc2] = mr2 + ',' + mc2;
      }
    });
    for (var r2 = 1; r2 <= writeEnd; r2++) {
      var rowB = ws.getRow(r2);
      rowB.eachCell({ includeEmpty: false }, function (cellP, colP) {
        var sp = _cellStr(cellP);
        if (!sp || sp.length > 20) return;
        for (var pi2 = 0; pi2 < PARTY_RE.length; pi2++) {
          if (PARTY_RE[pi2].re.test(sp)) { curParty2 = PARTY_RE[pi2].party; curPartyRow2 = r2; return; }
        }
      });
      if (curParty2 && (r2 - curPartyRow2) > 8) { curParty2 = ''; curPartyRow2 = 0; }
      rowB.eachCell({ includeEmpty: true }, function (cell, col) {
        var s2 = _cellStr(cell);
        if (!s2) return;
        var info = mapHeaderLabel(s2);
        if (!info && curParty2) info = mapFieldLabel(s2, curParty2); // v1.5.28 区块归属兜底
        if (!info) return;
        var _wkey = r2 + ',' + info.party + '.' + info.field + (info.line || 0);
        if (isBooking && pass2Written[_wkey]) return;   // v1.6.37 仅订舱单：同行同字段只写一次（防从属格幽灵触发铺格重影）；invoice 保持旧行为零影响
        var party = (data && data[info.party]) || {};
        var raw = party[info.field];
        var val = (info.field === 'address' && info.line > 0 && typeof raw === 'string')
          ? (raw.split(/\r?\n/)[info.line - 1] || '')
          : (raw === undefined || raw === null ? '' : raw);
        if (val === '') return;
        // v1.6.37（仅订舱单）：触发源=合并从属格（幽灵复制主格标签值）→ 值属于其合并区主格：
        //   主格空则写主格（这是该格唯一写入通道），主格有值则跳过——绝不写到合并区外的右侧空格（重影根源）。
        if (isBooking) {
          var _mk = pass2MasterOf[r2 + ',' + col];
          if (_mk) {
            var _mp = _mk.split(',');
            var _mcell = rowB.getCell(+_mp[1]);   // v1.6.37 fix: Row.getCell 只收列号——此前误传(行,列)两参,第二参被忽略,行号23被当列号→W23
            if (!_cellStr(_mcell)) {
              _mcell.value = (typeof val === 'number') ? val : String(val);
              pass2Written[_wkey] = true;
            }
            return;
          }
        }
        var target = null, isPh = false;
        for (var c = col + 1; c <= col + 12 && c <= ws.columnCount; c++) {
          if (mergedSubordinate[r2 + ',' + c]) continue; // 跳过合并从属格（主格保留，可写）——避免 _cellStr 返回主格值让 for 误以为非空继续 c++ 越界
          var tc = rowB.getCell(c); var ts = _cellStr(tc);
          if (ts && /\{\{/.test(ts)) {
            var mp = ts.match(/\{\{\s*([A-Za-z0-9_.]+)\s*\}\}/);
            if (mp && mp[1] === info.party + '.' + info.field) { target = tc; isPh = true; break; }
            continue; // 占位符不匹配，继续找空单元格
          }
          if (!ts) { target = tc; isPh = false; break; }
        }
        if (!target) return;
        if (!isPh && _cellStr(target)) return; // 已有内容则不改写
        target.value = (typeof val === 'number') ? val : String(val);
        if (isBooking) pass2Written[_wkey] = true;
      });
    }
  }

  /** 解析 Excel 范围字符串，如 A1:B2 -> {top,left,bottom,right,range} */
  function _colNum(s) { var n = 0; for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64); return n; }
  function _colLet(n) { var s = ''; while (n > 0) { var r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; }
  function parseMergeRef(m) {
    var mm = (typeof m === 'string') ? m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/) : null;
    if (!mm) return null;
    return {
      top: parseInt(mm[2], 10), left: _colNum(mm[1]),
      bottom: parseInt(mm[4], 10), right: _colNum(mm[3]),
      range: m
    };
  }
  function makeMergeRef(r) { return _colLet(r.left) + r.top + ':' + _colLet(r.right) + r.bottom; }

  /** 构建合并单元格映射：subordinate[rn,cn] 表示该格是合并区域的从属格；
   *  masterOf[rn,cn] 指向其主格坐标字符串。用于避免重复填充/识别从属格。 */
  function buildMergedMaps(ws) {
    var subordinate = {}, masterOf = {}, masterRange = {};
    (ws.model.merges || []).forEach(function (m) {
      var ref = parseMergeRef(m);
      if (!ref) return;
      var masterKey = ref.top + ',' + ref.left;
      masterRange[masterKey] = ref;
      for (var r = ref.top; r <= ref.bottom; r++) {
        for (var c = ref.left; c <= ref.right; c++) {
          if (r === ref.top && c === ref.left) continue;
          subordinate[r + ',' + c] = true;
          masterOf[r + ',' + c] = masterKey;
        }
      }
    });
    return { subordinate: subordinate, masterOf: masterOf, masterRange: masterRange };
  }

  /** 把源模板 logo 贴回 workbook（预览与导出都能显示）。ws 为目标工作表。
   *  logo = { dataB64, ext, from:{col,row}, to:{col,row} } */
  function addLogo(wb, ws, logo) {
    if (!logo || !logo.dataB64 || !logo.ext) return;
    try {
      var logoBuf;
      if (typeof Buffer !== 'undefined') {
        logoBuf = Buffer.from(logo.dataB64, 'base64');
      } else if (typeof atob !== 'undefined') {
        var binary = atob(logo.dataB64);
        var arr = new Uint8Array(binary.length);
        for (var ii = 0; ii < binary.length; ii++) arr[ii] = binary.charCodeAt(ii);
        logoBuf = arr;
      }
      if (!logoBuf) return;
      var imgId = wb.addImage({ buffer: logoBuf, extension: logo.ext });
      var tl = logo.from || { col: 0, row: 0 };
      var br = logo.to || { col: (logo.from ? logo.from.col + 2 : 2), row: (logo.from ? logo.from.row + 2 : 2) };
      ws.addImage(imgId, { tl: tl, br: br });
    } catch (e) {}
  }

  /** 模板填充：wb已加载的模板workbook，data为buildDocData输出。原地填充。
   *  支持两种模式：① {{items.xxx}} 占位符（老模板） ② 表头识别（物流商真实模板，无占位符也可填）
   *  options.logo = { dataB64, ext, from:{col,row}, to:{col,row} } 可选，用于把源模板 logo 贴回输出 workbook */
  /** v1.4.60 —— 「本模板无法承载的字段」清单。
   *  原则：用户录入什么就该显示什么；模板确实没有对应栏位时，系统必须当场告知，
   *  而不是静默丢弃。返回 [{path,label,value}]，由 UI 在预览页列出。 */
  var UNCARRIED_PARTY_CN = { shipper: '发货人', consignee: '收货人', notify: '通知人' };
  var UNCARRIED_FIELD_CN = {
    name: '名称', company: '公司', warehouseCode: '仓库代码', address: '地址', city: '城市',
    state: '省/州', zip: '邮编', country: '国家', tel: '电话', email: '邮箱', contact: '联系人',
    taxNo: '税号', vatNo: 'VAT号', eori: 'EORI'
  };
  var UNCARRIED_META_CN = {
    invoiceNo: '发票号', invoiceDate: '发票日期', contractNo: '合同号', orderNos: '订单号',
    incoterms: '成交/交货条款', paymentTerms: '付款方式', transport: '运输方式',
    pol: '起运地', pod: '目的地', etd: 'ETD', vessel: '船名航次',
    containerType: '箱型', containerQty: '箱量', shippingMarks: '唛头',
    remark: '备注', customsType: '报关方式', agent: '代理'
  };
  // 系统默认值：不是用户录入的，不进"丢失"清单，避免噪音
  var UNCARRIED_DEFAULTS = { transport: 'BY SEA', shippingMarks: 'N/M', dangerous: 'NON-DANGEROUS / GENERAL CARGO' };
  function computeUncarried(data, labelMap, phPaths) {
    var carried = {};
    (labelMap || []).forEach(function (e) { if (e && e.resolved && e.path) carried[e.path] = 1; });
    (phPaths || []).forEach(function (p) { if (p) carried[p] = 1; });
    var out = [];
    ['shipper', 'consignee', 'notify'].forEach(function (pk) {
      var p = data && data[pk];
      if (!p || typeof p !== 'object') return;
      if (pk === 'notify' && String(p.name || '').toUpperCase() === 'SAME AS CONSIGNEE' && !p.address) return;
      Object.keys(UNCARRIED_FIELD_CN).forEach(function (f) {
        var v = p[f];
        if (v === undefined || v === null || String(v).trim() === '') return;
        var path = pk + '.' + f;
        if (carried[path]) return;
        // 地址多行占位（address1/address2…）也视为已承载
        if (f === 'address' && (carried[pk + '.address1'] || carried[pk + '.address2'])) return;
        out.push({ path: path, label: UNCARRIED_PARTY_CN[pk] + '·' + UNCARRIED_FIELD_CN[f], value: String(v) });
      });
    });
    Object.keys(UNCARRIED_META_CN).forEach(function (k) {
      var v = data && data[k];
      if (v === undefined || v === null || String(v).trim() === '') return;
      if (UNCARRIED_DEFAULTS[k] !== undefined && String(v) === UNCARRIED_DEFAULTS[k]) return;
      if (carried[k]) return;
      out.push({ path: k, label: UNCARRIED_META_CN[k], value: String(v) });
    });
    return out;
  }

  // —— v1.6.33/34（仅订舱单）：复选框文本符号 ☑/☐ ——
  // 背景：KLN/CHR 型模板的原生复选框控件在 xls→xlsx 转换中丢失（ExcelJS 无法控制其勾选态），
  //   改由引擎写 ☑（选中）/ ☐（未选）。两条机制：
  //   ① 逐格标签组（CB_GROUP_DEFS）：模板里某组 ≥2 个标签同时出现（行窗口内）即「组成立」，
  //      对组内标签格写符号——替代 v1.6.33 的 SEA WAYBILL 单指纹，KLN/CHR 通用且防误伤；
  //   ② 行内复选框串占位符 {{cb_xxx}}（CB_RENDERERS）：整行「☑ Prepaid ☐ Collect」由引擎按表单数据生成，
  //      用于合并区整行形态（CHR Payment/Trade Term、BL Type、Currency）。
  // 数据映射：freightTerms→Prepaid/Collect（KLN: PREPAID 预付/COLLECT 到付）；incoterms→EXW/FOA/FOB/CIF；
  //   Service Mode、BL Type、Currency、装卸方式、发票类型暂无表单字段 → 全 ☐（不猜）。
  // v1.6.89：组定义升级——key+map 数据驱动（表单值→模板标签原文映射）、multi 多选、rows 组专属行窗口。
  //   组成立门槛不变（窗口内 ≥2 个标签精确在场才动该组，防误伤）；pick 兼容保留。
  var CB_GROUP_DEFS = [
    { key: 'freightTerms', labels: ['COLLECT 到付', 'PREPAID 预付'], map: { 'FREIGHT COLLECT': 'COLLECT 到付', 'FREIGHT PREPAID': 'PREPAID 预付' } },
    { key: 'freightTerms', labels: ['PREPAID', 'COLLECT'], map: { 'FREIGHT COLLECT': 'COLLECT', 'FREIGHT PREPAID': 'PREPAID' }, rows: [40, 55] },
    { key: 'freightTerms', labels: ['FREIGHT COLLECT', 'FREIGHT PREPAID'], map: { 'FREIGHT COLLECT': 'FREIGHT COLLECT', 'FREIGHT PREPAID': 'FREIGHT PREPAID' }, rows: [52, 70] },
    { key: 'freightTerms', labels: ['FREIGHT COLLECT 到付', 'FREIGHT PREPAID  预付'], map: { 'FREIGHT COLLECT': 'FREIGHT COLLECT 到付', 'FREIGHT PREPAID': 'FREIGHT PREPAID  预付' } },
    { key: 'shipMode', labels: ['FCL', 'LCL', 'BULK'], map: { FCL: 'FCL', LCL: 'LCL', BULK: 'BULK' } },
    { key: 'blType', labels: ['正本提单', '电放提单', 'SEA WAYBILL'], map: { '正本提单': '正本提单', '电放提单': '电放提单', 'SEA WAYBILL': 'SEA WAYBILL' } },
    { key: 'blType', labels: ['Bill  of Lading  提单正本', 'Telex-release  提单电放'], map: { '正本提单': 'Bill  of Lading  提单正本', '电放提单': 'Telex-release  提单电放' } },
    { key: 'invoiceType', labels: ['增值税普通发票', '增值税专用发票'], map: { '增值税普通发票': '增值税普通发票', '增值税专用发票': '增值税专用发票' } },
    { key: 'docsAttach', multi: true, labels: ['Commercial Invoice', 'Customs Invoice', 'Proforma Invoice', 'Packing List', 'Declaration', 'Quota Statement', 'Others', 'Export Licence', 'Certificate of Origin  ', 'Form “A”  ', 'Visa', 'Interim Footwear Invoice'], map: { 'Commercial Invoice': 'Commercial Invoice', 'Customs Invoice': 'Customs Invoice', 'Proforma Invoice': 'Proforma Invoice', 'Packing List': 'Packing List', 'Declaration': 'Declaration', 'Quota Statement': 'Quota Statement', 'Others': 'Others', 'Export Licence': 'Export Licence', 'Certificate of Origin': 'Certificate of Origin  ', 'Form A': 'Form “A”  ', 'Visa': 'Visa', 'Interim Footwear Invoice': 'Interim Footwear Invoice' }, rows: [42, 52] },
    { key: 'cargoBattery', labels: ['Without Battery', 'Lithium ION batteries in compliance with Section IA or IB of PI 965 / PI 966 or PI 967', 'Lithium METAL batteries in compliance with Section IA or IB of PI 969 or PI 970'], map: { 'Without Battery': 'Without Battery', 'Lithium ION (PI 965 / PI 966 or PI 967)': 'Lithium ION batteries in compliance with Section IA or IB of PI 965 / PI 966 or PI 967', 'Lithium METAL (PI 969 or PI 970)': 'Lithium METAL batteries in compliance with Section IA or IB of PI 969 or PI 970' }, rows: [15, 21] },
    // v1.6.90 第二批：SFE/OVD 运费（Prepaid/Collect 精确标签两模板共用）、SFE 提单方式、OVD/RSD 随附单证多选
    { key: 'freightTerms', labels: ['Prepaid', 'Collect'], map: { 'FREIGHT COLLECT': 'Collect', 'FREIGHT PREPAID': 'Prepaid' } },
    { key: 'blType', labels: ['Original Bill of Lading :', 'Telex Release :'], map: { '正本提单': 'Original Bill of Lading :', '电放提单': 'Telex Release :' }, rows: [60, 75] },
    { key: 'docsAttach', multi: true, labels: ['Commercial invoice', 'Consular Invoice', 'Packing List'], map: { 'Commercial Invoice': 'Commercial invoice', 'Consular Invoice': 'Consular Invoice', 'Packing List': 'Packing List' }, rows: [43, 48] },
    { key: 'docsAttach', multi: true, labels: ['Packing List 装箱单', 'Commercial Invoice 发票', 'Consular Invoice 领事证'], map: { 'Packing List': 'Packing List 装箱单', 'Commercial Invoice': 'Commercial Invoice 发票', 'Consular Invoice': 'Consular Invoice 领事证' }, rows: [37, 42], skipCarriers: ['RSD'] },
    { labels: ['RMB', 'HKD', 'USD'], pick: function () { return null; } },
    { labels: ['CY/CY', 'CY/DR', 'CFS/CFS', 'CFS/CY'], pick: function () { return null; } }
  ];
  // v1.6.89：括号填空型勾选（选项自带 (  )，选中项括号内填 √；未选项槽位清空）。
  //   cells 变体：每个选项独立格（格内恰 1 个括号 + 关键词守卫防跨模板误伤）；
  //   slotCell 变体：单格多槽位（第 n 个括号对应第 n 选项，未选项槽位清 √）。
  var CB_BRACKET_DEFS = [
    { key: 'freightTerms', rows: [30, 36], cells: [
        { v: 'FREIGHT PREPAID', addr: 'A33', kw: 'prepaid' },
        { v: 'FREIGHT COLLECT', addr: 'F33', kw: 'collect' }
      ] },
    { key: 'freightTerms', rows: [30, 38], slotCell: 'F33', kw: '海运费', slots: [
        { v: 'FREIGHT PREPAID', slot: 1 }, { v: 'FREIGHT COLLECT', slot: 2 }
      ] },
    { key: 'clearanceMode', rows: [30, 38], slotCell: 'B35', kw: '报关方式', slots: [
        { v: '清关', slot: 1 }, { v: '转关', slot: 2 }
      ] },
    { key: 'shipMode', rows: [14, 24], cells: [
        { v: 'LCL/LCL', addr: 'G16', kw: 'lcl/lcl' },
        { v: 'LCL/FCL', addr: 'G18', kw: 'lcl/fcl' },
        { v: 'FCL/FCL', addr: 'G20', kw: 'fcl/fcl' },
        { v: 'FCL/LCL', addr: 'G22', kw: 'fcl/lcl' }
      ] },
    { key: 'incoterms', rows: [17, 21], slotCell: 'A19', kw: 'EXW', slots: [
        { v: 'EXW', slot: 1 }, { v: 'FCA', slot: 2 }, { v: 'FOB', slot: 3 }
      ] },
    { key: 'docsCustoms', rows: [26, 30], slotCell: 'A28', kw: '请勾选', slots: [
        { v: '有', slot: 1 }, { v: '无', slot: 2 }
      ] },
    /* v1.9.42 思诺：A23「请勾选：确认不涉及自原承担风险（ ）」——单括号单选，
       命中「确认」填 √，其他值清空括号（模板原样张 √ 一并被清）。 */
    { key: 'riskConfirm', rows: [21, 25], slotCell: 'A23', kw: '请勾选', slots: [
        { v: '确认', slot: 1 }
      ] },
    /* v1.9.42 思诺 A26「请勾选：含（ ），含哪类：____ 不含（ ）」——本项仅作 CB 保护登记
       （slotCell 进入 CB_BRACKET_ADDRS，避免 PASS1 清理把整行勾选格清空）；
       实际勾选与「含哪类」文本由 _fillSinotekSpecialCells 按 cargoNature 写入。 */
    { key: '__sinotekCargoNatureGuard', rows: [24, 28], slotCell: 'A26', kw: '含哪类', slots: [
        { v: '__never__', slot: 1 }, { v: '__never2__', slot: 2 }
      ] }
  ];
  // 行内复选框串渲染器（占位符 {{cb_xxx}} → 整串）
  var CB_RENDERERS = {
    payTerm: function (d) {
      var v = String((d && d.freightTerms) || '').toUpperCase();
      return (v.indexOf('PREPAID') >= 0 ? '☑' : '☐') + ' Prepaid       ' + (v.indexOf('COLLECT') >= 0 ? '☑' : '☐') + ' Collect';
    },
    tradeTerm: function (d) {
      var v = String((d && d.incoterms) || (d && d.incoterm) || '').toUpperCase();
      function m(k) { return v.indexOf(k) >= 0 ? '☑' : '☐'; }
      return m('EXW') + ' EXW    ' + m('FOA') + ' FOA    ' + m('FOB') + ' FOB    ' + m('CIF') + ' CIF    ☐ Others';
    },
    blType: function () { return '☐ Original BL       ☐ Seaway BL       ☐ Telex release BL'; },
    currency: function () { return '☐ CNY       ☐ HKD       ☐ USD'; }
  };
  var CB_ROW_MIN = 4, CB_ROW_MAX = 31;
  // v1.6.89：CB 保护——标签填充/清值路径不得触碰勾选标签格与括号选项格（否则组消失、勾选失效）
  function _cbIsLabel(t) {
    var x = String(t == null ? '' : t).trim();
    if (!x) return false;
    for (var i = 0; i < CB_GROUP_DEFS.length; i++) if (CB_GROUP_DEFS[i].labels.indexOf(x) >= 0) return true;
    return false;
  }
  var CB_BRACKET_ADDRS = {};
  (function () {
    CB_BRACKET_DEFS.forEach(function (g) {
      if (g.cells) g.cells.forEach(function (it) { CB_BRACKET_ADDRS[String(it.addr).toUpperCase()] = 1; });
      if (g.slotCell) CB_BRACKET_ADDRS[String(g.slotCell).toUpperCase()] = 1;
    });
  })();
  function cbCellFullText(v) {
    if (v && v.richText) return v.richText.map(function (p) { return p.text; }).join('');
    return typeof v === 'string' ? v : null;
  }
  function cbApplySymbol(cell, fullText, sym) {
    if (cell.value && cell.value.richText) {
      var parts2 = cell.value.richText.map(function (p) { return { font: p.font, text: p.text }; });
      var first = parts2[0] ? parts2[0].text : '';
      var leadM = /^(\s*)/.exec(first);
      var lead = leadM ? leadM[1] : '';
      parts2[0].text = lead + sym + ' ' + first.replace(/^\s+/, '');
      cell.value = { richText: parts2 };   // 保字体结构（Arial+宋体混排）
    } else {
      var leadM2 = /^(\s*)/.exec(fullText);
      var lead2 = leadM2 ? leadM2[1] : '';
      cell.value = lead2 + sym + ' ' + fullText;
    }
  }
  // v1.6.36（仅订舱单）：第二明细区（Manufacturer/PO# 订单维度 SKU 明细）填充
  function fillManufacturerDetail(ws, data) {
    // 1) 定位表头行：同一行内出现 Manufacturer 且至少 2 个可映射列表头
    var headRow = -1, colMap = {};
    ws.eachRow({ includeEmpty: false }, function (row, rn) {
      if (headRow !== -1 || rn > 60) return;
      var texts = {};
      row.eachCell({ includeEmpty: false }, function (cell, cn) {
        var s = cellString(cell);
        if (s && s.trim()) texts[cn] = s.trim();
      });
      var hasManu = Object.keys(texts).some(function (cn) { return /^manufacturer$/i.test(texts[cn]); });
      if (!hasManu) return;
      var m = {};
      Object.keys(texts).forEach(function (cn) {
        var s = texts[cn];
        if (/^po\s*#?$/i.test(s)) m[cn] = 'poNo';
        else if (/^item\s*#?$/i.test(s)) m[cn] = 'sku';
        else if (/^description/i.test(s)) m[cn] = 'nameEn';
        else if (/^item\s*q'?ty/i.test(s)) m[cn] = 'qty';
        else if (/^hts/i.test(s)) m[cn] = 'hsCode';
        else if (/^country\s*of\s*origin/i.test(s)) m[cn] = 'origin';
      });
      if (Object.keys(m).length >= 3) { headRow = rn; colMap = m; }
    });
    if (headRow === -1) return 0;
    // 2) 数据行范围：headRow+1 起，直到 A 列出现下一个结构标签（Pick-up/报关安排等）或 45 行上限
    var dataRows = [];
    for (var rn = headRow + 1; rn <= headRow + 45; rn++) {
      var rowA = ws.getCell(rn, 1);
      var aTxt = String(cellString(rowA) || '').trim();
      if (aTxt) break;   // 下一段结构标签（Pick-up Arrangements 等）
      dataRows.push(rn);
    }
    if (!dataRows.length) return 0;
    var items = (data && data.items) || [];
    var cols = Object.keys(colMap).map(function (k) { return parseInt(k, 10); });
    var n = 0;
    // 3) 按 items 逐行填（订单维度）：colMap 列写值；**其余列清值**（清掉旧样例残留，防止截断邻格溢出显示）
    for (var i = 0; i < dataRows.length; i++) {
      var r = dataRows[i];
      var it = (i < items.length) ? items[i] : null;
      ws.getRow(r).eachCell({ includeEmpty: false }, function (cell, cn) {
        try {
          if (colMap[cn] && it) {
            var f = colMap[cn], v = '';
            if (f === 'poNo') v = it.poNo || '';
            else if (f === 'sku') v = it.sku || '';
            else if (f === 'nameEn') v = it.nameEn || it.nameCn || '';
            else if (f === 'qty') v = (it.qty !== undefined && it.qty !== '') ? Number(it.qty) : '';
            else if (f === 'hsCode') v = it.hsCode || '';
            else if (f === 'origin') v = it.origin || '';
            cell.value = v === '' ? null : v;
            n++;
          } else if (cell.value != null && cell.value !== '') {
            cell.value = null;
          }
        } catch (e) {}
      });
    }
    return n;
  }

  // v1.6.89：括号填空工具——把第 slot 个括号（半角/全角）内容替换为 √ 或清空
  function _bracketFill(txt, slot, mark) {
    var re = /([（(])([^）)]*)([）)])/g, idx = 0;
    return txt.replace(re, function (all, l, inner, r) {
      idx++;
      if (idx !== slot) return all;
      return l + (mark ? ' √ ' : '    ') + r;
    });
  }
  function applyCheckboxGroups(ws, data, carrier) {
    // v1.9.57：承运商级跳过（skipCarriers）——RSD 的随附单证由真实 ActiveX 控件承载勾选
    //   （zip_post 按 ctrlProp 注入），若再写文本 ☑/☐ 会与控件重复表达（曾把 A39/D39/K39
    //   写成 '☐ Packing List 装箱单'，而 F39 产地证无符号，四项观感不一致）。
    var _carrier = String(carrier || '').toUpperCase();
    // 合并从属格跳过（只在主格/普通格写符号）
    var slave = {};
    (ws.model.merges || []).forEach(function (ref) {
      var m = parseMergeRef(ref);
      if (!m) return;
      for (var r = m.top; r <= m.bottom; r++)
        for (var c = m.left; c <= m.right; c++)
          if (!(r === m.top && c === m.left)) slave[r + ',' + c] = true;
    });
    // v1.6.89：全表收集主格文本（原窗口仅 4-31 行，DETRANS R44/GEODIS R62 等勾选区够不到）
    var pool = [];
    ws.eachRow({ includeEmpty: false }, function (row, rn) {
      row.eachCell({ includeEmpty: false }, function (cell, cn) {
        if (slave[rn + ',' + cn]) return;
        var ft = cbCellFullText(cell.value);
        if (ft === null) return;
        var t = ft.trim();
        if (t) pool.push({ cell: cell, text: t, row: rn, addr: String(cell.address || '').toUpperCase() });
      });
    });
    function _inWin(g, rn) {
      var w0 = g.rows ? g.rows[0] : CB_ROW_MIN, w1 = g.rows ? g.rows[1] : CB_ROW_MAX;
      return rn >= w0 && rn <= w1;
    }
    function _pick(g) {
      if (g.pick) { try { return g.pick(data); } catch (e) { return null; } }
      var raw = String((data && data[g.key]) || '').trim();
      if (!raw) return null;
      if (g.multi) return raw.split(/[、,，;；]/).map(function (x) { return g.map ? (g.map[x.trim()] || '') : x.trim(); }).filter(Boolean);
      return g.map ? (g.map[raw] || null) : raw;
    }
    var n = 0;
    // ① 前缀符号组（组成立门槛：窗口内 ≥2 个标签精确在场；自守卫=按收集到的原文写）
    CB_GROUP_DEFS.forEach(function (g) {
      if (g.skipCarriers && _carrier && g.skipCarriers.indexOf(_carrier) >= 0) return;   // v1.9.57 承运商跳过
      // v1.6.89：组成立即写符号（沿用 v1.6.33 语义）——有数据 ☑ 选中/☐ 未选；无数据全 ☐（不猜）
      var want = _pick(g);
      if (g.multi && (!want || !want.length)) want = [];
      var found = {}, cnt = 0;
      pool.forEach(function (p) {
        if (!_inWin(g, p.row)) return;
        if (g.labels.indexOf(p.text) >= 0 && !found[p.text]) { found[p.text] = p; cnt++; }
      });
      if (cnt < 2) return;
      var chosen = {};
      if (g.multi) want.forEach(function (L) { chosen[L] = 1; });
      else if (want) chosen[want] = 1;
      Object.keys(found).forEach(function (L) {
        cbApplySymbol(found[L].cell, L, chosen[L] ? '☑' : '☐');
        n++;
      });
    });
    // ② 括号填空组
    CB_BRACKET_DEFS.forEach(function (g) {
      var raw = String((data && data[g.key]) || '').trim();
      if (!raw) return;
      if (g.cells) {
        g.cells.forEach(function (it) {
          if (String(it.v).toUpperCase() !== raw.toUpperCase()) return;
          pool.forEach(function (p) {
            if (!_inWin(g, p.row) || p.addr !== it.addr.toUpperCase()) return;
            var brs = p.text.match(/[（(][^）)]*[）)]/g) || [];
            if (brs.length !== 1) return;                                    // 恰 1 个括号才适用
            if (p.text.toLowerCase().indexOf(String(it.kw).toLowerCase()) < 0) return; // 关键词守卫
            p.cell.value = _bracketFill(p.text, 1, true);
            n++;
          });
        });
      } else if (g.slots) {
        pool.forEach(function (p) {
          if (!_inWin(g, p.row) || p.addr !== String(g.slotCell).toUpperCase()) return;
          if (g.kw && p.text.indexOf(g.kw) < 0) return;
          if ((p.text.match(/[（(][^）)]*[）)]/g) || []).length < g.slots.length) return;
          var t = p.text;
          g.slots.forEach(function (s2) {
            t = _bracketFill(t, s2.slot, String(s2.v).toUpperCase() === raw.toUpperCase());
          });
          if (t !== p.text) { p.cell.value = t; n++; }
        });
      }
    });
    return n;
  }

  /* v1.9.42 思诺专用处理（关键词守卫，非思诺模板零影响）：
     ① A26「请勾选：含（ ），含哪类：____ 不含（ ）」——按 cargoNature 勾「含/不含」，
        并把货物类型写入「含哪类：」后的留白区（模板原样张「含（√）磁性」由此被覆盖）；
     ② A21「提货地址：____ 联系人+电话：____ 提货日期：」——只写提货地址，
        不固化任何第三方手机号（原线上模板写死了思诺仓地址与员工电话）。 */
  /* v1.9.42：按 run 结构替换文本（保留每段字体与下划线填写线）。
     整串赋值会把 A26 的 richText 结构压成单 run（甚至写成空），故按 run 逐段处理。 */
  function _applyRunsInPlace(cell, fn) {
    var v = cell.value;
    var runs = (v && v.richText) ? v.richText.map(function (r) { return { text: String(r.text == null ? '' : r.text), font: r.font }; }) : null;
    var full = runs ? runs.map(function (r) { return r.text; }).join('') : String(v == null ? '' : v);
    if (!full) return false;
    var idx = 0;
    var bracket = function (all, l, inner, r) {
      idx++;
      var mark = fn.markOf(idx);
      return mark ? (l + ' √ ' + r) : (l + '    ' + r);
    };
    if (runs) {
      runs.forEach(function (run) { run.text = run.text.replace(/([（(])([^）)]*)([）)])/g, bracket); });
    } else {
      full = full.replace(/([（(])([^）)]*)([）)])/g, bracket);
    }
    // 类型文字插到「含哪类：」所在 run 之后的下一个 run 开头（保住填写线样式）
    if (fn.text && fn.anchor) {
      if (runs) {
        for (var i = 0; i < runs.length; i++) {
          if (runs[i].text.indexOf(fn.anchor) >= 0) {
            if (runs[i + 1]) runs[i + 1].text = fn.text + runs[i + 1].text;
            else runs[i].text = runs[i].text + fn.text;
            break;
          }
        }
      } else {
        full = full.replace(/(含哪类：)(\s*)(?=不含)/, function (m, lbl, sp) { return lbl + fn.text + sp; });
      }
    }
    if (runs) {
      cell.value = runs;
      if (!cellString(cell)) cell.value = runs.map(function (r) { return r.text; }).join('');   // 兜底：结构赋值失败则降级为纯文本
    } else {
      cell.value = full;
    }
    return true;
  }

  function _fillSinotekSpecialCells(ws, data) {
    var n = 0;
    // ① A26 货物属性：普货→勾「不含」；含电池/磁性等→勾「含」并写类型
    try {
      var c26 = ws.getCell('A26');
      var t26 = cellString(c26) || '';
      if (t26 && t26.indexOf('含哪类') >= 0) {
        var v26 = String((data && data.cargoNature) || '').trim();
        var general = !v26 || /普货/.test(v26);
        var hit = _applyRunsInPlace(c26, {
          markOf: function (i) { return (i === 1) ? !general : general; },   // 第1括号=含，第2括号=不含
          text: general ? '' : v26,
          anchor: '含哪类'
        });
        if (hit) n++;
      }
    } catch (e26) {}
    // ② A21 提货地址：只写地址，联系人/日期留白（清掉模板写死的第三方手机号）
    try {
      var c21 = ws.getCell('A21');
      var t21 = cellString(c21) || '';
      if (t21 && t21.indexOf('提货地址') >= 0) {
        var v21 = String((data && data.pickupTrucking) || '').trim();
        var t21b = String(t21).replace(/(提货地址：)(\s*)/, function (m, lbl, sp) { return lbl + (v21 ? v21 + '  ' : '') + sp; });
        var hit2 = false;
        if (t21b !== t21) { c21.value = t21b; hit2 = true; }
        if (hit2) n++;
      }
    } catch (e21) {}
    // ③ N14 尺寸：多箱型换行 → 改单行「 / 」连接（N14 无 wrapText，避免折成碎片行）
    try {
      var _isSino = (cellString(ws.getCell('A21')) || '').indexOf('提货地址') >= 0
        || (cellString(ws.getCell('A26')) || '').indexOf('含哪类') >= 0;
      if (_isSino) {
        var c14 = ws.getCell('N14');
        var t14 = cellString(c14) || '';
        if (t14 && /[\r\n]/.test(t14)) { c14.value = t14.replace(/[\r\n]+/g, ' / '); n++; }
      }
    } catch (e14) {}
    return n;
  }

  function fillTemplate(wb, data, options) {
    options = options || {};
    // v1.6.17：本版新增逻辑一律只作用于【订舱单】（data.kind === 'booking'）。
    //   发票(kind='invoice') / 申报(declare) / 装箱单(packing) 模板走原逻辑，代码路径完全不变。
    var IS_BOOKING = String((data && data.kind) || '') === 'booking';
    var MIN_ITEM_ROWS = 5; // 订舱单明细区最少显示行数（不足时补空白带框行；超过则按实际条数）
    var filled = { replaced: [], unresolved: [], uncarried: [] };
    var ws = wb.worksheets[0];
    if (!ws) throw new Error('模板无工作表');
    // v1.6.21：记录模板自带图片数（LOGO 保真基线）——导出前由 exporter.assertLogoPreserved 比对，
    //   不足则阻止导出（订舱单 LOGO 是承运商单据必备要素，不能静默丢失）。
    try {
      if (typeof wb._mediaCount !== 'number') {
        var _mn = 0;
        (wb.worksheets || []).forEach(function (w) { if (w && w.getImages) _mn += w.getImages().length; });
        if (!_mn && wb.model && wb.model.media) _mn = wb.model.media.length;
        wb._mediaCount = _mn;
      }
    } catch (e) {}
    // v1.5.14 重置"已嵌图"守卫：每次重新填充模板都应允许(且只应)嵌一次产品图；
    // 防止预览 step4 与导出复用同一 wb 时 embedProductImages 被重复调用导致每行图嵌两遍重叠。
    try { wb._productImagesEmbedded = false; } catch (e) {}

    // ① 抓取模板原始样式快照（边框/底色/字体/对齐），用于末尾 1:1 还原，
    //    避免 ExcelJS 写回时空值带样式的单元格丢边框。
    var phAssert = {}; // v1.7.0：表单级占位符解析值登记（防后续填充覆写）
    var origStyles = {};
    ws.eachRow({ includeEmpty: true }, function (row, rn) {
      row.eachCell({ includeEmpty: true }, function (cell, cn) {
        var st = cell.style;
        if (st && (st.border || st.fill || st.font || st.alignment)) {
          origStyles[rn] = origStyles[rn] || {};
          origStyles[rn][cn] = JSON.parse(JSON.stringify(st));
        }
      });
    });
    // v1.6.87：原始文本值快照（noFill 格误写恢复用——fillHeaderByLabels 会把含「发货人」字样的
    //   说明格误识别为 party 值格，需按快照回滚，随后 preset 阶段写入正确值）。
    var origValues = {};
    // v1.9.22：同时快照原始值对象（richText），noFill 回滚时可还原字体/下划线等格式，
    //   避免把模板说明行（如 F7「AIT SZ」粗体下划线）拍平成纯文本。
    var origRawValues = {};
    try {
      ws.eachRow({ includeEmpty: true }, function (row, rn) {
        row.eachCell({ includeEmpty: true }, function (cell, cn) {
          var v = cell.value;
          if (v == null) return;
          var txt = (v && v.richText) ? v.richText.map(function (t) { return t.text; }).join('') : String(v);
          if (txt !== '') origValues[rn + ':' + cn] = txt;
          if (v && v.richText) origRawValues[rn + ':' + cn] = v;
        });
      });
    } catch (e) {}
    // 同时抓取原始合并单元格，插入明细行后需要按行位移重新计算并应用，
    // 否则下方合并区域会与新插入行重叠或错位，导致内容显示不全。
    var origMerges = (ws.model.merges || []).slice().map(parseMergeRef).filter(Boolean);
    // 同时构建合并从属格映射，避免对从属格重复识别表头/重复写值（如 B36:C36 合并的 C36）。
    var mergedMaps = buildMergedMaps(ws);

    // 行位移记录（仅第 2 段插入明细行会产生下移）；2.5 段改为清空值不删行，不产生位移。
    var splices = [];
    function mapRow(r) {
      var out = r;
      for (var i = 0; i < splices.length; i++) if (splices[i].at <= r) out += splices[i].delta;
      return out;
    }

    function replaceInString(s, ctx) {
      return s.replace(PH_RE, function (all, path) {
        // v1.6.34：行内复选框串 {{cb_xxx}} —— 按顶层表单数据生成「☑/☐ 选项」整串
        if (path.indexOf('cb_') === 0) {
          var renderer = CB_RENDERERS[path.slice(3)];
          if (typeof renderer !== 'function') { filled.unresolved.push(path); return ''; }
          filled.replaced.push(path);
          return String(renderer(data) || '');
        }
        var v = getPath(ctx, path);
        if (v === undefined || v === null) { filled.unresolved.push(path); return ''; }
        filled.replaced.push(path);
        return typeof v === 'number' ? String(v) : String(v);
      });
    }
    function isPureNumericPh(s, ctx) {
      PH_RE.lastIndex = 0;
      var m = PH_RE.exec(s);
      if (m && m[0] === s.trim()) {
        var v = getPath(ctx, m[1]);
        if (typeof v === 'number') return v;
      }
      return null;
    }
    // 1) 定位明细行：优先占位符，其次表头识别
    var itemsRowNum = -1, itemHeaderMap = {};
    ws.eachRow({ includeEmpty: false }, function (row, rowNumber) {
      if (itemsRowNum !== -1) return;
      row.eachCell({ includeEmpty: false }, function (cell) {
        var s = cellString(cell);
        if (s && /\{\{\s*items\./.test(s)) itemsRowNum = rowNumber;
      });
    });
    if (itemsRowNum !== -1) {
      itemHeaderMap = scanItemHeader(ws, itemsRowNum, mergedMaps);
    } else {
      // 兜底：无占位符时识别真实表头区域
      var best = { row: -1, count: 0, map: {} };
      ws.eachRow({ includeEmpty: false }, function (row, rowNumber) {
        if (rowNumber > 30) return;
        var map = {}, count = 0;
        row.eachCell({ includeEmpty: false }, function (cell, colNumber) {
          if (map[colNumber]) return;
          var _hs = cellString(cell);
          // v1.6.17（仅订舱单）：直配表优先于通用别名（运价类别/收费重量留空、件数->箱数、货描->品名）
          var f = IS_BOOKING ? _bookingHeaderOverride(_hs) : null;
          if (f === '__BLANK__') f = null; else if (!f) f = matchHeaderAlias(_hs);
          if (f && !map[colNumber]) { map[colNumber] = f; count++; }
        });
        // v1.6.16：同 scanTemplate 的合理性闸门
        if (count > best.count && _isPlausibleHeaderRow(ws, rowNumber, map, count)) {
          best = { row: rowNumber, count: count, map: map };
        }
      });
      if (best.count >= 3) { itemsRowNum = best.row + 1; itemHeaderMap = best.map; }
      // v1.6.16：最后的防御——若推算出的明细起始行是「同一长文本重复 >=3 格」的合并区标签行，
      //   说明定位仍不可靠，宁可放弃按表头映射写明细值，也不覆盖表头。
      if (itemsRowNum !== -1 && _looksLikeMergedLabelRow(ws, itemsRowNum)) {
        itemsRowNum = -1; itemHeaderMap = {};
      }
    }
    // 记录实际明细起始行 + 列字段映射，供 embedProductImages 复用，避免两函数各自推算行/列号导致图片错位
    // （尤其用户上传的定制模板：{{items}}占位符行 / 表头行 / 产品图片表头行 可能不在同一行）
    try { wb._fillItemsRowNum = itemsRowNum; wb._itemHeaderMap = itemHeaderMap || {}; } catch (e) {}

    // 1.5) 模板表头识别填充（发货人/收货人/地址/电话等）：取模板自身表头标签填
    // v1.5.27 writeEnd=25：覆盖 itemsRow 之下的「我司/开票方」信息区（无占位符模板的 R19-23）
    fillHeaderByLabels(ws, data, itemsRowNum === -1 ? 25 : itemsRowNum, itemsRowNum, 25, IS_BOOKING);

    // 1.6) 通用字段标签映射填充（运输方式/起运国/客户单号/总件数 等未被收发人三类覆盖的表头字段）
    //      优先用模板自带的 labelMap（可 UI 编辑），否则现场扫描；对纯 {{}} 占位符模板为空的，no-op。
    var _labelMap = (options && options.labelMap && options.labelMap.length)
      ? options.labelMap
      : buildLabelMap(wb, itemsRowNum, { booking: IS_BOOKING });
    // v1.6.87：预设 noFill 格从标签填充中剔除（FORTUNES F3「报关信息」F4「报关单位抬头」等
    //   含「发货人/地址」字样的标签说明文字会被误识别为 party 字段写入，覆盖模板栏位）。
    if (_bkForm && (_bkForm.noFill || []).length) {
      var _nf = {};
      (_bkForm.noFill || []).forEach(function (a) { _nf[a] = 1; });
      _labelMap = _labelMap.filter(function (e) {
        if (!e || !e.row || !e.col) return true;
        var n = e.col, s = '';
        while (n > 0) { var md = (n - 1) % 26; s = String.fromCharCode(65 + md) + s; n = Math.floor((n - 1) / 26); }
        return !_nf[s + e.row];
      });
    }
    fillByFieldLabels(ws, data, _labelMap, mergedMaps, IS_BOOKING);

    // 明细区下界（供 2.5 清理残留行与 3 跳过明细区使用，必须在前面算出）
    var itemEnd = itemsRowNum === -1 ? -1 : itemsRowNum + Math.max((data.items || []).length, 1) - 1;

    // 扫描模板实际明细槽位数：连续行「至少一格有 border」即视为同一明细槽
    //   v1.4.26 修复 KEAS 类「模板已预留 10 行只第 1 行有 items.* 又被插 9 行」bug
    //   - 仅靠 `{{items.*}}` 计数会漏掉「第 1 行有 items.* + 后续 N-1 行仅占位符+同款 border」的常见模板
    //   - 用 border 识别更稳：明细行必有边框（表头/页脚行一般无）
    function hasItemRowBorder(row) {
      var ok = false;
      row.eachCell({ includeEmpty: true }, function (cell) {
        if (cell.border && (cell.border.top || cell.border.bottom || cell.border.left || cell.border.right)) ok = true;
      });
      return ok;
    }
    var templateSlots = 1;
    if (itemsRowNum !== -1) {
      // v1.5.28：表尾特征词——即使这些行带边框也不计入明细槽位。
      // 买单要素模板 R17-R24 表尾（注意事项/我司/联系人/电话/Email）全部带边框，
      // 原逻辑把表尾误算进槽位 → items 不触发插入 → 后几个 SKU 直接覆盖表尾。
      var FOOTER_RE = /(注意事项|温馨提示|合计|TOTAL|我司|地址：|联系人：|联系电话|传真|开票|抬头|组织机构|签名|SIGNATURE|REMARK|备注|谨记|敬告)/i;
      while (true) {
        var nextRow = ws.getRow(itemsRowNum + templateSlots);
        if (!hasItemRowBorder(nextRow)) break;
        // v1.6.17（仅订舱单）：撞上「大合并块」= 通知/页脚区，立即停止计数（不再依赖关键词表）
        if (IS_BOOKING && _isMergedBlockRow(ws, itemsRowNum + templateSlots)) break;
        var isFooter = false;
        nextRow.eachCell({ includeEmpty: false }, function (cellF) {
          var sf = _cellStr(cellF);
          if (sf && FOOTER_RE.test(sf)) isFooter = true;
        });
        if (isFooter) break;
        templateSlots++;
        if (templateSlots > 50) break; // 防御
      }
    }

    // v1.6.20（仅订舱单）：若模板命中「承运商明细区预设」（CHR / DETRANS / GEODIS / KLN），
    //   改用声明式映射直写（见 BOOKING_DETAIL_PRESETS），并关闭通用明细机制（itemsRowNum = -1），
    //   避免通用逻辑在这类表单式模板上误写（KLN 此前 itemsRow=17 就落到了 NOTIFY PARTY 块）。
    // v1.6.21（仅订舱单）：未命中预设的模板（Aramex / ANHAI / 未来新模板）→ 走「通用结构识别」
    //   （_findBookingDetailBlock），按列头语义定位明细区并反推列映射，不再依赖承运商专属锚点词。
    var _bkPreset = null;
    var _bkBlock = null;
    var _bkForm = null; // v1.6.68 汇总表单式预设
    if (IS_BOOKING) {
      _bkForm = _matchBookingFormPreset(ws, options && options.carrier); // v1.6.68 先查表单直写（Manor/RXO 类）
      if (_bkForm) {
        // v1.6.83：keepDetail —— 表单直写与承运商明细直写共存（KLN：表头区 9 格表单直写 + 明细区仍逐行展开）；
        //   未声明 keepDetail 的表单式模板（Manor/RXO 等）行为完全不变。
        if (_bkForm.keepDetail) {
          _bkPreset = _matchBookingDetailPreset(ws, options && options.carrier);
        }
        itemsRowNum = -1; // 表单式无通用明细展开区，关闭通用明细机制
      } else {
      _bkPreset = _matchBookingDetailPreset(ws, options && options.carrier); // v1.6.67 绑定承运商
      if (_bkPreset) {
        itemsRowNum = -1;
      } else {
        _bkBlock = _findBookingDetailBlock(ws);
        // v1.6.21：命中通用明细块时，同样关闭「通用明细机制」——由 _writeBookingDetailBlock2 直写。
        //   否则通用机制会按 itemsRowNum 逐行铺 items（ANHAI 会写 R25+R26 两行、Aramex 会写 R21+R22），
        //   与单值口径冲突并产生 "undefined"。
        if (_bkBlock) itemsRowNum = -1;
      }
      }
    }

    // 2) 明细区展开：先复制模板行样式与占位内容 N-1 次
    var items = data.items || [];
    // v1.6.17（仅订舱单）：即使 0 条明细也要铺满 MIN_ITEM_ROWS 个空框
    if (itemsRowNum !== -1 && (items.length > 0 || IS_BOOKING)) {
      var tplRow = ws.getRow(itemsRowNum);
      var tplCells = [];
      tplRow.eachCell({ includeEmpty: true }, function (cell, colNumber) {
        tplCells.push({ col: colNumber, value: cell.value, style: cell.style });
      });
      // v1.6.17（仅订舱单）：行数 = max(实际条数, 5)；不足补空白带框行，超过按实际条数
      // v1.6.19（仅订舱单）口径二选一：
      //   单值口径（模板表单式，如 Aramex / CHR）→ 折叠成 1 条：件数/重量/体积各只有一个数，只有品名(+HS)分行；
      //   逐行口径（模板逐行表，如 ANHAI）→ 一行一个品名，各自带该品名的箱数/重量/体积，沿用 v1.6.17 的「最少 5 行」。
      var _bkSingle = false;
      if (IS_BOOKING && itemsRowNum !== -1) {
        var _m = String(data.bookingItemMode || '');
        if (_m !== 'single' && _m !== 'rows') _m = _isBookingSingleMode(ws, itemsRowNum, templateSlots) ? 'single' : 'rows';
        _bkSingle = (_m === 'single');
        var _collapsed = _bkSingle ? _collapseBookingItems(items, data.totals) : items;
        if (_collapsed !== items) {
          items = _collapsed;
          data = Object.assign({}, data, { items: items });
        }
      }
      // 单值口径 → 不插行、保持模板原高度；逐行口径 → max(实际条数, 5)
      var _wantRows = IS_BOOKING ? (_bkSingle ? items.length : Math.max(items.length, MIN_ITEM_ROWS)) : items.length;
      var slotDelta = _wantRows - templateSlots; // 正=需插入；负=需删除
      if (slotDelta > 0) {
        // 模板槽位不足 → 插入 (items.length - templateSlots) 行
        var _insertArgs = [];
        for (var _k = 0; _k < slotDelta; _k++) _insertArgs.push([]);
        splices.push({ at: itemsRowNum + 1, delta: slotDelta });
        ws.spliceRows.apply(ws, [itemsRowNum + 1, 0].concat(_insertArgs));
        for (var i = 1; i < slotDelta + 1; i++) {
          var newRow = ws.getRow(itemsRowNum + i);
          newRow.height = tplRow.height;
          tplCells.forEach(function (tc) {
            var c = newRow.getCell(tc.col);
            c.value = tc.value;
            c.style = JSON.parse(JSON.stringify(tc.style || {}));
          });
        }
      } else if (slotDelta < 0) {
        // 模板槽位多于实际 items → 删除多余行（保留带边框整行→上移不影响：V1.4.15 实践已改为「保留行+清残留」，
        //   这里若直接 spliceRows 删 N 行会导致其下 VGM/footer 上移并破坏 2.5 段原样式，故暂保留「不减行」兜底）
        //   为避免插入/删除不对称导致版式错位，强制以 items.length 槽数为准（多删少插）—— 实测多数模板 items 数=模板槽数，无需走此分支。
        // 暂不实现：保持现状多槽位（多余槽位 2.5 段会清掉 {{items.*}} 占位符文本，整行仍带原样式）
      }
      // 逐行填充 items：占位符优先；无占位符但有表头映射的列，按表头写值
      // ⑤ 合并还原（必须前移到 pass2 之前：否则 mergedMaps 用的是插入前的旧合并坐标，
      //    会把页脚合并 A19:I19/B21:I21/F23:I23 误判到插入后的明细行 19/21/23，导致 B-I 列被当从属格跳过）
      if (itemsRowNum !== -1 && origMerges.length) {
        var delta = 0;
        for (var si = 0; si < splices.length; si++) if (splices[si].at === itemsRowNum + 1) { delta = splices[si].delta; break; }
        if (delta > 0) {
          var newMerges = [];
          var pattern = origMerges.filter(function (m) { return m.top === itemsRowNum; });
          origMerges.forEach(function (m) {
            if (m.bottom < itemsRowNum) {
              newMerges.push({ top: m.top, left: m.left, bottom: m.bottom, right: m.right });
            } else if (m.top > itemsRowNum) {
              // 修正：原用 m.top>itemEnd 会把紧贴明细区的页脚合并漏掉->丢合并；改用 m.top>itemsRowNum 判定「在明细区下方」
              newMerges.push({ top: m.top + delta, left: m.left, bottom: m.bottom + delta, right: m.right });
            }
          });
          for (var k = 0; k <= delta; k++) {
            pattern.forEach(function (p) {
              newMerges.push({ top: itemsRowNum + k, left: p.left, bottom: itemsRowNum + k, right: p.right });
            });
          }
          (ws.model.merges || []).slice().forEach(function (m) { try { ws.unMergeCells(m); } catch (e) {} });
          newMerges.forEach(function (m) {
            try { ws.mergeCells(makeMergeRef(m)); } catch (e) {}
          });
        }
      }
      // 合并还原后重算从属格映射，pass2 据此只跳过真正的明细行内合并（如 B:C 合并），不再误伤页脚合并错位的明细行
      mergedMaps = buildMergedMaps(ws);
      for (var r = 0; r < items.length; r++) {
        var rowObj = ws.getRow(itemsRowNum + r);
        var itR = items[r];
        // v1.4.27 选项A：整行无货物内容（无 nameEn/nameCn/description/sku）时整行留空，
        //   含 B(boxCount)/I(S/O NO)/K(boxNo)/M(SEAL NO) 等均不写，仅清掉残留 {{items.*}} 占位符
        var rowEmpty = !itR || (!itR.nameEn && !itR.nameCn && !itR.description && !itR.sku);
        if (rowEmpty) {
          (function () {
            var rn = itemsRowNum + r;
            rowObj.eachCell({ includeEmpty: true }, function (cell) {
              if (mergedMaps.subordinate[rn + ',' + cell.col]) return;
              var s = cellString(cell);
              if (s && s.indexOf('{{items.') >= 0) cell.value = null; // v1.6.28: null 替代 ''
            });
          })();
          continue;
        }
        var ctx = Object.assign({}, data, { items: itR });
        rowObj.eachCell({ includeEmpty: true }, function (cell) {
          if (mergedMaps.subordinate[(itemsRowNum + r) + ',' + cell.col]) return; // 合并从属格由主格统一显示，不单独写值
          var s = cellString(cell);
          var hasPh = s && s.indexOf('{{') >= 0;
          if (hasPh) {
            var num = isPureNumericPh(s, ctx);
            cell.value = (num !== null) ? num : replaceInString(s, ctx);
          }
          // 表头兜底：该列上方有识别出的表头，且该单元格无占位符（或占位符解析后为空），则按表头写值
          // v1.4.53 修复：cellString 对数字返回 ''，故必须直接判断 cell.value，否则数字会被错映射字段覆盖
          var field = itemHeaderMap[cell.col];
          if (field) {
            var v = getPath(ctx, 'items.' + field);
            if (field === 'boxCount' && itR._firstOfBox === false) v = ''; // v1.4.62 箱数仅首行显示，避免混装被误读为总箱数
            if (v === undefined || v === null || v === '') v = getPath(ctx, field);
            if (v !== undefined && v !== null && v !== '') {
              // 如果占位符已经写了有效值（含数字），不覆盖；否则按表头写入
              // 注意：cellString 对数字返回 ''，故必须直接判断 cell.value，否则数字会被错映射字段覆盖
              var _cv = cell.value;
              var _filled = (_cv !== undefined && _cv !== null && _cv !== '');
              if (!hasPh || !_filled) cell.value = (typeof v === 'number') ? v : String(v);
            }
          }
        });
      }
      // 2.1.5) 兜底：模板预留下方明细行（如 KEAS 第 1 行有 items.* 后面 9 行仅 marks 占位符+border）
      //        rowObj.eachCell 不会遍历「无 value 仅有 style」的格，按表头映射显式补写
      if (Object.keys(itemHeaderMap).length > 0) {
        for (var r2 = 0; r2 < items.length; r2++) {
          var rowObj2 = ws.getRow(itemsRowNum + r2);
          var itR2 = items[r2];
          // v1.4.27 选项A：空内容行（无品名）整行留空，不写任何值（占位符已在上层清空）
          if (!itR2 || (!itR2.nameEn && !itR2.nameCn && !itR2.description && !itR2.sku)) continue;
          if (mergedMaps.subordinate[(itemsRowNum + r2) + ',' + 1]) continue; // 合并从属格主格统一显示
          var ctx2 = Object.assign({}, data, { items: itR2 });
          Object.keys(itemHeaderMap).forEach(function (colStr) {
            var col = parseInt(colStr, 10);
            if (mergedMaps.subordinate[(itemsRowNum + r2) + ',' + col]) return;
            var cell2 = rowObj2.getCell(col);
            var cv2 = cell2.value;
            if (cv2 !== undefined && cv2 !== null && cv2 !== '') return; // 已有内容（含数字）跳过，避免数字被 cellString 误判为空而覆盖
            var field2 = itemHeaderMap[col];
            if (!field2) return;
            if (field2 === 'boxCount' && itR2._firstOfBox === false) return; // v1.4.62 箱数仅首行显示，避免混装被误读为总箱数
            var v2 = getPath(ctx2, 'items.' + field2);
            if (v2 === undefined || v2 === null || v2 === '') v2 = getPath(ctx2, field2);
            if (v2 !== undefined && v2 !== null && v2 !== '') {
              cell2.value = (typeof v2 === 'number') ? v2 : String(v2);
            }
          });
        }
      }
      // v1.6.17（仅订舱单）：「最少 5 行」补出的空白行 = 空框，清掉从模板槽位行复制来的
      //   文字/样张数字/{{items.*}} 占位符（公式除外），仅保留边框与样式。
      if (IS_BOOKING && _wantRows > items.length) {
        for (var _bf = items.length; _bf < _wantRows; _bf++) {
          (function (_r) {
            var _bo = ws.getRow(itemsRowNum + _r);
            _bo.eachCell({ includeEmpty: true }, function (bc) {
              if (mergedMaps.subordinate[(itemsRowNum + _r) + ',' + bc.col]) return;
              var _bv = bc.value;
              if (_bv === undefined || _bv === null || _bv === '') return;
              if (typeof _bv === 'object' && _bv.formula) return; // 保留公式，不破坏合计逻辑
              bc.value = null;                                    // 空框：清文字/数字，保留边框与样式（v1.6.28: null 替代 ''）
            });
          })(_bf);
        }
      }

      // 2.2) 列宽自适应：按 items 各字段最长值（中文字符按 2 倍宽估算）动态加宽
      //   itemHeaderMap 映射的列，避免长字符溢出覆盖相邻列；wrapText 关掉放末尾（避免 ④ 还原 alignment 被覆盖）。
      Object.keys(itemHeaderMap).forEach(function (colStr) {
        var col = parseInt(colStr, 10);
        var field = itemHeaderMap[col];
        if (!field) return;
        var sample = '';
        items.forEach(function (it) {
          var v = (it && it[field] !== undefined && it[field] !== null) ? it[field] : '';
          var s = String(v);
          var pxS = 0, pxSample = 0;
          for (var kk = 0; kk < s.length; kk++) {
            var ch = s.charCodeAt(kk);
            pxS += ((ch >= 0x4E00 && ch <= 0x9FFF) || (ch >= 0x3000 && ch <= 0x303F) || (ch >= 0xFF00 && ch <= 0xFFEF)) ? 14 : 7;
          }
          for (var kk2 = 0; kk2 < sample.length; kk2++) {
            var ch2 = sample.charCodeAt(kk2);
            pxSample += ((ch2 >= 0x4E00 && ch2 <= 0x9FFF) || (ch2 >= 0x3000 && ch2 <= 0x303F) || (ch2 >= 0xFF00 && ch2 <= 0xFFEF)) ? 14 : 7;
          }
          if (pxS > pxSample) sample = s;
        });
        if (!sample) return;
        var px = 0;
        for (var k = 0; k < sample.length; k++) {
          var ch3 = sample.charCodeAt(k);
          px += ((ch3 >= 0x4E00 && ch3 <= 0x9FFF) || (ch3 >= 0x3000 && ch3 <= 0x303F) || (ch3 >= 0xFF00 && ch3 <= 0xFFEF)) ? 14 : 7;
        }
        var wsCol = ws.getColumn(col);
        var oldW = wsCol.width || 8.43;
        var newW = Math.max(oldW, Math.ceil(px / 7) + 2);
        if (newW > oldW + 0.05) wsCol.width = newW;
      });
    }

    // 2.5) 清理模板多余的明细占位符：itemEnd 之后若仍有 {{items.*}} 残留（模板预设行数>实际条数），
    //      只清空占位符文本、保留带边框的整行（不再 spliceRows 删除行，避免底部行上移导致边框错位丢失）。
    // v1.6.23（仅订舱单）：两处修正（ANHAI / CHR 实测残留 {{items.gw}} 等字样随单交付）
    //   ① 起点用「实际写入的行数」而非折叠前的 data.items.length：
    //      单值口径下 _collapseBookingItems 把 items 折成 1 条，而 itemEnd 早在 L2023 用
    //      折叠前的 data.items 算好（itemsRowNum+2-1），导致 R26 这一整行被漏清。
    //   ② 起点用「实际写入的行数」而非折叠前的 data.items.length：
    //      单值口径下 _collapseBookingItems 把 items 折成 1 条，而 itemEnd 早在 L2023 用
    //      折叠前的 data.items 算好（itemsRowNum+2-1），导致 R26 这一整行被漏清。
    //   注：合并从属格的占位符文本在 ExcelJS 中亦可直接读到（实测 ANHAI H27/I27 已清），
    //      故无需回查主格，避免任何多余调用。
    if (itemsRowNum !== -1) {
      var _clearFrom = IS_BOOKING
        ? itemsRowNum + Math.max(items.length, 1)   // 订舱单：按实际写入行数（折叠后）
        : itemEnd + 1;                              // 其他单证：保持原口径不变
      for (var rr = _clearFrom; rr <= ws.rowCount; rr++) {
        var rrow = ws.getRow(rr);
        rrow.eachCell({ includeEmpty: true }, function (cell) {
          var sv = cellString(cell);
          if (sv && /\{\{\s*items\./.test(sv)) cell.value = null; // v1.6.28: null 替代 ''
        });
      }
    }

    // 3) 其余单元格占位符替换（{{items.*}} 已在第 2 段处理，此处跳过；
    //    但明细区内的非 items 占位符，如跨越明细行的 {{shippingMarks}} 合并主格，需要在此填充）
    ws.eachRow({ includeEmpty: false }, function (row, rowNumber) {
      row.eachCell({ includeEmpty: false }, function (cell) {
        var v = cell.value;
        var s = (v && v.richText) ? v.richText.map(function (t) { return t.text; }).join('') : (typeof v === 'string' ? v : null);
        if (s === null || s.indexOf('{{') < 0) return;
        if (/^\{\{\s*items\./.test(s)) return; // 明细占位符只在明细区展开，跳过
        var num = isPureNumericPh(s, data);
        cell.value = (num !== null) ? num : replaceInString(s, data);
        // v1.7.0：登记解析值——后续标签/预设填充若覆写占位格，末尾按登记值重新断言
        try {
          var _rv = ws.getCell(cell.row, cell.column).value;
          var _rt = (_rv && _rv.richText) ? _rv.richText.map(function (t) { return t.text; }).join('') : String(_rv == null ? '' : _rv);
          if (_rt && _rt.indexOf('{{') < 0) phAssert[cell.row + ':' + cell.column] = _rt;
        } catch (ePa) {}
      });
    });

    // ④ 1:1 还原模板样式：按行位移映射，把原始边框/底色/字体/对齐套回对应单元格，
    //    保证导出文件与模板「表格样式」完全一致（含底部边框行不被位移丢失）。
    Object.keys(origStyles).forEach(function (rn) {
      var tr = parseInt(rn, 10);
      var fr = mapRow(tr);
      Object.keys(origStyles[rn]).forEach(function (cn) {
        var cell = ws.getRow(fr).getCell(parseInt(cn, 10));
        cell.style = JSON.parse(JSON.stringify(origStyles[rn][cn]));
      });
    });



    // ⑤.5) 明细行 wrapText 关掉（放在 ④ 还原 origStyles 之后，避免被覆盖）：
    //   源模板 D/F/H 等列常 wrap=true，列宽刚好到边界时会强制把 "Handbag" 折成 "Handba\ng"
    //   显示错位；关 wrap 后长字符溢出右空白列更符合订舱单观感（且第 2.2 段已加宽列避免溢出到相邻内容列）。
    if (itemsRowNum !== -1) {
      for (var rrW = 0; rrW < items.length; rrW++) {
        var rrowW = ws.getRow(itemsRowNum + rrW);
        rrowW.eachCell({ includeEmpty: true }, function (cell) {
          if (cell.alignment && cell.alignment.wrapText) {
            cell.alignment = Object.assign({}, cell.alignment, { wrapText: false });
          }
        });
      }
    }
    // v1.6.20（仅订舱单）：按承运商预设直写明细区（件数/毛重/体积各一个数 + 品名分行 + HS + 尺寸）
    if (_bkPreset) _writeBookingDetailPreset(ws, data, _bkPreset);
    // v1.6.21（仅订舱单）：未命中预设的模板（通用结构识别）→ 按 colMap 直写
    if (_bkBlock) _writeBookingDetailBlock2(ws, data, _bkBlock);

    // v1.6.19（仅订舱单）：货描为按「品名 + HS」分行的多行文本，必须保留自动换行，
    //   否则 Excel 不渲染 \n（多行会被挤成一行）。仅对确实含换行的明细格生效，其余仍按 ⑤.5 关掉 wrap。
    if (IS_BOOKING && itemsRowNum !== -1) {
      for (var rrN = 0; rrN < Math.max(1, items.length); rrN++) {
        ws.getRow(itemsRowNum + rrN).eachCell({ includeEmpty: true }, function (cell) {
          var _sn = cellString(cell);
          if (_sn && _sn.indexOf('\n') >= 0) {
            cell.alignment = Object.assign({}, cell.alignment || {}, { wrapText: true });
          }
        });
      }
    }
    // v1.6.68（仅订舱单）：汇总表单式预设直写（Manor/RXO 类）——放在所有其他填充之后，
    //   坐标级精确值最终落位；目标格非空则跳过（绝不覆盖模板标签/固定文本）。
    // v1.6.87：noFill 格恢复模板原始值——fillHeaderByLabels/fillByFieldLabels 会把含「发货人/地址」
    //   字样的说明格（FORTUNES F3「报关信息」F4「报关单位抬头」F26「托运人证实」）误识别为 party 值格；
    //   按快照回滚后，随后的 preset 直写对已映射格（F4/H5/J5/H6/F8/F12/A18/E18/I18）写入正确值。
    if (_bkForm && (_bkForm.noFill || []).length) {
      (_bkForm.noFill || []).forEach(function (a) {
        var mm = String(a).match(/^([A-Z]+)(\d+)$/);
        if (!mm) return;
        var cn = 0;
        for (var ii = 0; ii < mm[1].length; ii++) cn = cn * 26 + (mm[1].charCodeAt(ii) - 64);
        var rn = Number(mm[2]);
        var orig = origValues[rn + ':' + cn];
        var raw = origRawValues[rn + ':' + cn];
        if (raw && raw.richText) {
          // v1.9.22：richText 原始格式一并还原（保留粗体/下划线等模板格式）
          ws.getCell(rn, cn).value = { richText: raw.richText.map(function (t) { return { text: t.text, font: t.font }; }) };
        } else if (orig != null) ws.getCell(rn, cn).value = orig;
        else ws.getCell(rn, cn).value = null;
      });
    }
    if (IS_BOOKING && _bkForm) {
      _writeBookingFormPreset(ws, _bkForm, data);
      // v1.7.5：多 sheet 模板按名映射（CHR：ISF Template / 税务发票信息采集表）——
      //   preset.sheets = { sheetName: { cells: {...} } }，值语义与主表共用（valOf），逐格写入。
      if (_bkForm.sheets) {
        Object.keys(_bkForm.sheets).forEach(function (sn) {
          var w2 = (wb.worksheets || []).filter(function (x) { return x.name === sn; })[0];
          if (w2) _writeBookingFormPreset(w2, { cells: _bkForm.sheets[sn].cells || _bkForm.sheets[sn] }, data);
        });
      }
    }
    // ⑥ 把源模板 logo 贴回输出 workbook（预览与导出都能显示）
    addLogo(wb, ws, options.logo);
    // ⑥.5) 合并从属格继承主格样式：ExcelJS 写回无值单元格时会丢弃其样式，导致合并块从属格
    //      （如 Aramex I21:K22 的 J21/K21/I22/J22/K22）在「写回→重读」后丢失对齐/字体等；
    //       把主格样式显式赋给从属格使其持久化。
    //  ⚠️ v1.6.25 修正（关键）：**从属格绝不能继承主格的 border**！
    //     合并区的从属格在 Excel 里不显示内容，但**边框线是按每格各自的 border 绘制的** ——
    //     把主格的 left/top 线抄给从属格后，Excel 会为每个从属格各画一条竖线，
    //     视觉上把一个合并大方块切成「一格一条竖线」的网格（实测 Aramex 171 处 /
    //     GEODIS 1102 处 / KLN 552 处多余边框）。故从属格只继承「非边框」样式
    //     （字体/对齐/底色/数字格式/保护），边框一律保持模板原样。
    (ws.model.merges || []).forEach(function (mref) {
      var mm = parseMergeRef(mref); if (!mm) return;
      var master = ws.getCell(mm.top, mm.left);
      var ms = master.style; if (!ms) return;
      // 剥掉主格 border 得到"可继承样式"（其余字段照抄，含 font/alignment/fill/numFmt/protection）
      var inherit = {};
      for (var mk in ms) {
        if (!Object.prototype.hasOwnProperty.call(ms, mk)) continue;
        if (mk === 'border') continue;          // ★ 不继承边框
        inherit[mk] = ms[mk];
      }
      for (var rr = mm.top; rr <= mm.bottom; rr++) {
        for (var cc = mm.left; cc <= mm.right; cc++) {
          if (rr === mm.top && cc === mm.left) continue;
          var sc = ws.getCell(rr, cc);
          // 在从属格**原有样式**基础上合并继承项，末尾把 border 复位成它自己的原值
          var own = sc.style ? JSON.parse(JSON.stringify(sc.style)) : {};
          var next = {};
          var nk;
          for (nk in inherit) { if (Object.prototype.hasOwnProperty.call(inherit, nk)) next[nk] = inherit[nk]; }
          for (nk in own) { if (Object.prototype.hasOwnProperty.call(own, nk)) next[nk] = own[nk]; }
          if (own.border) next.border = own.border; else delete next.border;   // ★ 保留从属格自己的边框
          try {
            if (JSON.stringify(next) !== JSON.stringify(sc.style || {})) sc.style = JSON.parse(JSON.stringify(next));
          } catch (e) {}
        }
      }
    });
    // v1.6.36（仅订舱单）：第二明细区（Manufacturer/PO# 订单维度 SKU 明细）——
    //   CHR 型模板 row53 表头（Manufacturer+PO#+Item#+Description+Item Q'TY+HTS#），
    //   数据行=表头下一行起到「下一个结构标签行」（A 列出现 Pick-up 等）前。
    //   列映射按表头文字：PO#→poNo、Item#→sku、Description→nameEn、Item Q'TY→qty、HTS#→hsCode。
    //   填充行数=data.items 条数（订单维度 SKU 聚合行）；模板多余样例行清值保边框（不再带旧订单数据）。
    if (IS_BOOKING) {
      try { fillManufacturerDetail(ws, data, mergedMaps); } catch (e) {}
    }
    // v1.6.33（仅订舱单）：复选框组文本符号 ☑/☐（KLN 型指纹模板；放最后，自守卫=格值仍等于标签原文才写）
    if (IS_BOOKING) {
      try { applyCheckboxGroups(ws, data, options && options.carrier); } catch (e) {}
      try { _fillSinotekSpecialCells(ws, data); } catch (eSn) {}   // v1.9.42 思诺 A21/A26
    }
    // v1.7.0：表单级占位符断言——标签/明细/预设填充后，凡被覆写的占位格按登记值恢复
    if (IS_BOOKING) {
      Object.keys(phAssert).forEach(function (k2) {
        var p2 = k2.split(':');
        try {
          var c2 = ws.getCell(Number(p2[0]), Number(p2[1]));
          var v2 = c2.value;
          var t2 = (v2 && v2.richText) ? v2.richText.map(function (t) { return t.text; }).join('') : String(v2 == null ? '' : v2);
          if (t2 !== phAssert[k2]) c2.value = phAssert[k2];
        } catch (e2) {}
      });
    }
    // v1.4.60：统计「用户录入了但本模板装不下」的字段，交 UI 显式提示（不静默丢弃）
    try {
      filled.uncarried = computeUncarried(data, _labelMap, filled.replaced.concat(filled.unresolved));
    } catch (e) { filled.uncarried = []; }
    return filled;
  }

  // ---------- 产品图嵌入（v1.5.1）：异步、防卡死、失败降级、内存缓存 ----------
  // 数据：window.PRODUCT_IMAGE_MAP { sku: "images/products/<sku>.jpg" }（同源静态文件，随 SPA 部署）
  // 匹配键：data.items[].sku（引擎实际用于生成发票的 SKU，不依赖 declare_data 是否有 imageUrl 字段）
  // 防卡死四道防线：①只拉本次发票涉及的 SKU ②并发限流6路 ③单张超时3s ④失败降级(不嵌,绝不阻断生成)
  var _imgCache = {}; // sku -> base64 dataURL（同会话不重复拉）

  function embedProductImages(wb, data, options) {
    var diag = { mapLen: 0, wsFound: false, imgCol: -1, headerRow: -1, itemsLen: 0, tasksLen: 0, err: null, done: false, missed: [] };
    if (typeof window !== 'undefined') window.__embDiag = diag;
    return new Promise(async function (resolve) {
      try {
        // v1.5.14 去重守卫：同一 wb 只嵌一次产品图（预览 step4 嵌过、导出复用同一 wb 时跳过，避免每行图嵌两遍重叠）。
        // fillTemplate 开头已把 wb._productImagesEmbedded 重置为 false，故"换数据重填→重嵌"仍正常。
        if (wb._productImagesEmbedded) { diag.done = true; resolve(); return; }
        // v1.5.20 fetch 模式: 图文件原封不动放 GitHub 仓库 images/sku_thumb/
        // v1.5.38 双镜像兜底：CloudStudio(国内快) 同源先试，GitHub raw 兜底——任何镜像的匿名用户都能拉到图
        // v1.5.44 唯一索引：SKU_IMAGE_INDEX(JW PEI G Unit 抽 153 张 SPU 真图，逐张核对内容正确，非占位图)
        //   + SPU 前缀兜底：J3120505X006-4-10 找不到时→ 自动用 J3120505X006-4(同款不同尺码共用产品图，正确行为非错图)
        var MAP = {};
        try {
          if (typeof window !== 'undefined') {
            // v1.5.50 修复：本地索引已是完整相对路径（如 "images/sku_thumb/104-1_4.jpeg"），禁止再拼前缀。
            var localIdx = window.SKU_IMAGE_INDEX || {};
            // v1.6.1 远程 URL 索引：飞书表 N 列商品图链接（Shopify/阿里 CDN 等，已实测 ACAO=* 可跨域 fetch）
            var urlIdx = window.SKU_IMAGE_URL_INDEX || {};
            var GH_PAGES = 'https://heryma99.github.io/trade-docs-system/';
            var RAW = 'https://raw.githubusercontent.com/heryma99/trade-docs-system/main/';
            var JSDELIVR = 'https://cdn.jsdelivr.net/gh/heryma99/trade-docs-system@main/';
            var CS_DOMAIN = (typeof location!=='undefined' && location.hostname.indexOf('app.workbuddy.link')!==-1)
              ? './'   // 当前就在 CloudStudio 镜像内, 用同域相对路径(必命中且最快)
              : 'https://a2012d426ebf40b8906cfe5f338c7516.app.workbuddy.link/';
            // v1.6.1 远程优先：候选链 = [远程URL] + [同 SKU 本地 sku_thumb 镜像](本地有则兜底)。
            //   少数 http://(https页混合内容)、需鉴权(飞书内部流401)、无 CORS(个别 host) 的远程链接，
            //   会在 fetch 失败后自然落到本地兜底候选，最大覆盖、绝不错图。
            for (var ku in urlIdx) {
              var ru = urlIdx[ku];
              if (!ru || !/^https?:/.test(ru)) continue;
              var lrel = localIdx[ku];
              var chain = [ru];
              if (lrel && lrel.indexOf('images/') === 0) {
                chain.push(lrel, GH_PAGES + lrel, JSDELIVR + lrel, RAW + lrel, CS_DOMAIN + lrel);
              }
              MAP[ku] = chain;
            }
            // 本地索引兜底：远程索引没有的 sku 沿用原有候选链
            // 候选链优先级(同域→GH Pages→jsDelivr CDN→Statically CDN→raw→CloudStudio),
            // 全部走完才记为取图失败; 每个候选内部还会重试, 不轻易放弃。
            for (var ka in localIdx) {
              var relA = localIdx[ka];                       // 已是相对路径，禁止再拼前缀
              if (!relA || relA.indexOf('images/') !== 0) continue;
              if (MAP[ka]) continue;
              MAP[ka] = [relA, GH_PAGES + relA, JSDELIVR + relA, RAW + relA, CS_DOMAIN + relA];
            }
          }
        } catch (e) {}
        diag.mapLen = MAP ? Object.keys(MAP).length : 0;
        if (!MAP || !Object.keys(MAP).length) { diag.done = true; resolve(); return; }
        // v1.5.15 严格精确匹配：图库按 SKU 全码建键，只认精确命中。
        // 用户铁律「没有就是没有，不要用错」——禁止任何前缀剥离/模糊兜底，
        // 否则缺失 SKU 会被塞进「另一款产品的图」造成张冠李戴。
        // v1.5.44 例外豁免：SPU 索引(JW PEI G Unit)天然只有 SPU 级图(例 J3120505X006-4)，同款尺码 SKU(J3120505X006-4-10)
        //   精确无图时, 允许按"末尾 -数字尺码"剥离一次降级到 SPU 主款(同款不同尺码共用产品图是正确行为, 非错图)。
        //   只降级一次, 防止跨款张冠李戴。
        function lookupImg(sku) {
          if (!sku) return null;
          var s = String(sku).trim();
          if (MAP[s]) return MAP[s];
          // SPU 前缀降级: 去掉末尾 "-数字" (尺码), 例 J3120505X006-4-10 → J3120505X006-4
          var m = /^(.+)-\d+(?:\.\d+)?$/.exec(s);
          if (m && MAP[m[1]]) return MAP[m[1]];
          return null;
        }
        var ws = (wb.worksheets && wb.worksheets[0]) || (wb.getWorksheet && wb.getWorksheet(1)) || (wb.getWorksheet && wb.getWorksheet('Sheet1'));
        diag.wsFound = !!ws;
        if (!ws) { diag.done = true; resolve(); return; }
        // 1) 扫描找"产品图片"列 + 表头行
        var imgCol = -1, headerRow = -1, sourceMap = 'scan';
        // 0) 优先复用 fillTemplate 已识别的 itemHeaderMap：直接把 imageUrl 字段对应的 colNumber 拿来用。
        //    itemHeaderMap 结构是 { 列号: 字段名 }（如 {"12":"imageUrl"}），故需找 value==='imageUrl' 的那个 key。
        //    解决：定制模板产品图片列不在 [5] 默认表头位置、扫描正则命中错位（如被模板装饰文字"因亚马逊..."中的
        //    其它字符误导到右侧很远空白列）、或明细表头行不在 R20+ 而在 R40+ 导致扫描行数不够；
        //    也覆盖英文表头（"Product Photo"）：scanItemHeader 经 HEADER_ALIASES 已映射成 imageUrl，扫描兜底却可能漏。
        try {
          var imgMap = null;
          if (wb._itemHeaderMap) {
            Object.keys(wb._itemHeaderMap).forEach(function (ck) {
              if (wb._itemHeaderMap[ck] === 'imageUrl') imgMap = parseInt(ck, 10);
            });
          }
          if (imgMap && imgMap > 0) {
            imgCol = imgMap;
            headerRow = -1; // 已知列号；起始行靠 _fillItemsRowNum
            sourceMap = 'itemHeaderMap';
          }
        } catch (_) {}
        var maxScanRow = Math.min((ws.rowCount || 10), 60);
        var maxScanCol = 40;
        // 1a) 优先精确表头（以 产品图片/商品图片 开头的单元格）。
        //     避免模板其他含"图片"二字的说明文字（如「图片请勿超出单元格」「详见图片」）
        //     出现在更靠前的行/更靠右的列时，被宽泛匹配抢先命中 → 图片错飞到模板最右空白列。
        if (imgCol < 0) {
        for (var rr = 1; rr <= maxScanRow && imgCol < 0; rr++) {
          var srow = ws.getRow(rr);
          for (var cc = 1; cc <= maxScanCol; cc++) {
            var scell = srow.getCell(cc);
            var stxt = (cellString(scell) || '').trim();
            var firstLine = stxt.split('\n')[0].trim();
            // 以 产品图片/商品图片 开头（兼容「产品图片(*)」「商品图片（不带电）」等多行/带后缀表头）
            if (/^(产品图片|商品图片)/.test(firstLine)) {
              imgCol = cc; headerRow = rr; sourceMap = 'scan-exact'; break;
            }
          }
        }
        // 1b) 兜底：宽泛匹配（图片/IMAGE/PHOTO/PICTURE），仅当精确表头未命中时
        if (imgCol < 0) {
          for (var rr2 = 1; rr2 <= maxScanRow && imgCol < 0; rr2++) {
            var srow2 = ws.getRow(rr2);
            for (var cc2 = 1; cc2 <= maxScanCol; cc2++) {
              var scell2 = srow2.getCell(cc2);
              var stxt2 = cellString(scell2) || '';
              if (/(产品图片|商品图片|图片|IMAGE|PHOTO|PICTURE)/i.test(String(stxt2).trim())) {
                imgCol = cc2; headerRow = rr2; sourceMap = 'scan-loose'; break;
              }
            }
          }
        }
        }
        diag.imgCol = imgCol; diag.headerRow = headerRow; diag.sourceMap = sourceMap;
        if (imgCol < 0) { diag.done = true; resolve(); return; } // 模板无产品图片列 → 跳过
        // v1.5.16 清模板预置图：模板在"产品图片列"自带/遗留的示例图(与 SKU 无一一对应关系)必须清除，
        // 否则会跟着导出造成"乱七八糟的图"（如用户截图里飘在表底的鞋图）。只清图片列的图，表头 logo 等不受影响。
        try {
          var imgsArr = (typeof ws._media !== 'undefined') ? ws._media : null;
          var before = (imgsArr && imgsArr.length) || 0;
          if (imgsArr && imgsArr.length) {
            var imgCol0 = imgCol - 1;                     // 0-based
            var headerRow0 = headerRow > 0 ? headerRow - 1 : -1;
            var keep = [];
            imgsArr.forEach(function (im) {
              var rng = im && im.model && im.model.range;
              var tl = rng && rng.tl;
              // 兼容 Node/浏览器压缩版字段名(nativeCol/nativeRow vs col/row)
              var c = tl && (typeof tl.nativeCol !== 'undefined') ? tl.nativeCol : (tl && tl.col);
              var r = tl && (typeof tl.nativeRow !== 'undefined') ? tl.nativeRow : (tl && tl.row);
              var inImgCol = (c === imgCol0);
              var inImgZone = inImgCol && (headerRow0 < 0 || r >= headerRow0);
              if (inImgZone) { diag.presetCleared = (diag.presetCleared || 0) + 1; }
              else keep.push(im);
            });
            imgsArr.length = 0;
            for (var ki = 0; ki < keep.length; ki++) imgsArr.push(keep[ki]);
            diag.presetBefore = before; diag.presetAfter = keep.length;
          }
        } catch (e) { diag.presetErr = String(e); }
        // 2) 收集嵌入任务
        var items = (data && data.items) || [];
        diag.itemsLen = items.length;
        // 优先复用 fillTemplate 写数据时的真实起始行；无记录时回退 headerRow+1
        var itemsRowNum = (wb._fillItemsRowNum && wb._fillItemsRowNum > 0) ? wb._fillItemsRowNum : (headerRow > 0 ? headerRow + 1 : 1);
        var tasks = [];
        var markCells = []; // v1.6.8 缺图标注：记录需写红/黄底「图片缺失」的单元格 {row,col,sku,type}
        for (var i = 0; i < items.length; i++) {
          var it = items[i];
          var sku = it && (it.sku || it._skuRaw);
          if (!sku) continue;
          var rel = lookupImg(sku);
          if (!rel && it._skuRaw && String(it._skuRaw) !== String(sku)) rel = lookupImg(it._skuRaw); // v1.6.44 大写显示未命中时回退原文 SKU 查图
          if (!rel) { if (diag.missed.indexOf(String(sku)) < 0) diag.missed.push(String(sku)); markCells.push({ row: itemsRowNum + i, col: imgCol, sku: String(sku), type: 'missing' }); continue; }
          tasks.push({ row: itemsRowNum + i, col: imgCol, sku: String(sku), rel: rel });
        }
        // 导出单次嵌图上限（防浏览器卡死）：超过部分切片跳过，并记录溢出供 UI 警告
        var MAX_IMAGES_PER_EXPORT = 1000;
        diag.overflow = 0;
        if (tasks.length > MAX_IMAGES_PER_EXPORT) {
          diag.overflow = tasks.length - MAX_IMAGES_PER_EXPORT;
          tasks = tasks.slice(0, MAX_IMAGES_PER_EXPORT);
        }
        diag.tasksLen = tasks.length;
        if (!tasks.length) { diag.done = true; resolve(); return; }
        // 3) 并发限流 + 超时 + 降级 + 进度浮层（v1.5.50）
        // 国内网络下同源/GitHub 可能慢，放宽超时；并发仍限 3 防卡死。
        var CONC = 6, TIMEOUT_SAMEORIGIN = 12000, TIMEOUT_RAW = 20000, idx = 0;
        var doneCount = 0, failCount = 0, failedSkus = [];
        // v1.5.50 导出/嵌图进度浮层：图多（>5）时显示「已嵌 X/共 N 失败 Y」，避免用户以为卡死
        var progEl = null;
        if (tasks.length > 5 && typeof document !== 'undefined') {
          progEl = document.createElement('div');
          progEl.id = 'td-embed-progress';
          progEl.style.cssText = 'position:fixed;left:50%;top:20px;transform:translateX(-50%);z-index:99999;background:#0f172a;color:#e2e8f0;padding:10px 16px;border-radius:10px;font:13px/1.5 system-ui,sans-serif;box-shadow:0 6px 24px rgba(0,0,0,.35);min-width:260px;text-align:center';
          progEl.innerHTML = '🖼 正在嵌入产品图 <b>0/' + tasks.length + '</b> …';
          document.body.appendChild(progEl);
        }
        function bump(okImg) {
          doneCount++;
          if (!okImg) failCount++;
          if (progEl) progEl.innerHTML = '🖼 正在嵌入产品图 <b>' + doneCount + '/' + tasks.length + '</b>' + (failCount ? '　⚠️失败 ' + failCount : '') + ' …';
        }
        function worker() {
          if (idx >= tasks.length) return Promise.resolve();
          var t = tasks[idx++];
          return embedOne(wb, ws, t, TIMEOUT_SAMEORIGIN, TIMEOUT_RAW).then(function (okImg) {
            bump(okImg);
            if (!okImg) { failedSkus.push(t.sku); markCells.push({ row: t.row, col: t.col, sku: t.sku, type: 'network' }); }
            return worker();
          });
        }
        var workers = [];
        for (var c = 0; c < Math.min(CONC, tasks.length); c++) workers.push(worker());
        await Promise.all(workers);
        if (progEl) {
          progEl.innerHTML = (failCount ? '⚠️ 产品图嵌入完成（共 ' + tasks.length + '，失败 ' + failCount + '）' : '✅ 产品图嵌入完成（共 ' + tasks.length + '）');
          (function (el) { setTimeout(function () { if (el && el.parentNode) el.parentNode.removeChild(el); }, failCount ? 6000 : 1800); })(progEl);
        }
        // v1.6.8 缺图标注：嵌不上的单元格写入红/黄底「图片缺失」标记，预览与导出一致可见
        for (var mc = 0; mc < markCells.length; mc++) {
          var mk = markCells[mc];
          try {
            var mcell = ws.getCell(mk.row, mk.col);
            var isMiss = mk.type === 'missing';
            mcell.value = '图片缺失\n' + mk.sku + '\n(' + (isMiss ? '图库无图源' : '取图失败') + ')';
            mcell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: isMiss ? 'FFFFC7CE' : 'FFFFE699' } };
            mcell.font = { bold: true, size: 9, color: { argb: isMiss ? 'FF9C0006' : 'FF9C5700' } };
            mcell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
            var mrow = ws.getRow(mk.row); if (!mrow.height || mrow.height < 46) mrow.height = 46;
          } catch (e) {}
        }
        diag.marked = markCells.length;
        diag.done = true; diag.failed = failedSkus;
        // v1.5.53 诊断增强：把失败 SKU 按「图库缺图(missing)」vs「网络/CORS 拦截(network)」分类。
        // 依据：window.__embDiagFail[sku] 形如 "host@err → host@err → ..."，
        //   若所有候选均为 http4xx(典型 404) ⇒ 图库确实无此文件(missing)；
        //   否则存在 timeout/fetch-err/not-image ⇒ 图可能线上有、但浏览器取不到(network)。
        // UI 据此一眼区分"是没图还是网络卡"，不再笼统写"网络不可达"误导用户。
        try {
          diag.failDetail = {};
          for (var _fi = 0; _fi < failedSkus.length; _fi++) {
            var _fsku = String(failedSkus[_fi]);
            var _raw = (typeof window !== 'undefined' && window.__embDiagFail && window.__embDiagFail[_fsku]) || '';
            var _parts = _raw.split(' → ').filter(Boolean);
            var _errs = _parts.map(function (p) { var m = /@(.+)$/.exec(p); return m ? m[1] : 'fail'; });
            var _all404 = _errs.length > 0 && _errs.every(function (e) { return /^http4\d\d$/.test(e); });
            diag.failDetail[_fsku] = { type: _all404 ? 'missing' : 'network', codes: _errs.slice(0, 6) };
          }
        } catch (e) {}
        try { wb._productImagesEmbedded = true; } catch (e) {}
        resolve();
      } catch (e) { diag.err = String(e && e.stack || e); if (typeof console !== 'undefined') console.error('[emb-err]', e); diag.done = true; resolve(); }
    });
  }

  // v1.5.50 真图校验：拒绝把 HTML 错误页（如 CloudStudio 对缺图路径返回的 200 假页）当 JPEG 嵌进去
  function isRealImage(u8) {
    if (!u8 || u8.length < 4) return false;
    if (u8[0] === 0xFF && u8[1] === 0xD8) return true;            // JPEG
    if (u8[0] === 0x89 && u8[1] === 0x50 && u8[2] === 0x4E && u8[3] === 0x47) return true; // PNG
    if (u8[0] === 0x47 && u8[1] === 0x49 && u8[2] === 0x46) return true; // GIF
    return false;
  }

  function embedOne(wb, ws, t, TIMEOUT_SAMEORIGIN, TIMEOUT_RAW) {
    // v1.5.38 t.rel 可为 URL 数组（同源优先 + raw 兜底）；v1.5.37 前为单 URL
    var rels = (Array.isArray(t.rel) && t.rel.length) ? t.rel : [t.rel];
    if (_imgCache[t.sku]) { applyImg(wb, ws, t, _imgCache[t.sku]); return Promise.resolve(); }
    // v1.5.18 从 rel 扩展名识别格式(jpg/jpeg/png/webp)，兼容文件索引模式；data URL 旧模式按 png 判断
    if (!t.extension) {
      var mm = /\.(png|jpe?g|webp|gif)$/i.exec(String(t.rel || '').slice(0, 300));
      t.extension = mm ? (mm[1].toLowerCase() === 'jpg' ? 'jpeg' : mm[1].toLowerCase()) : ((/^data:image\/png/i.test(String(t.rel || ''))) ? 'png' : 'jpeg');
    }
    // v1.5.39 双超时策略：同源 8s 内必须返回（国内 GitHub Pages 通常 <3s；超时说明同源网络很差/被打），立刻切 raw 给 15s
    return new Promise(function (resolve) {
      function fetchOne(url, ms, i) {
        return new Promise(function (res) {
          var settled = false;
          var timer = setTimeout(function () {
            if (!settled) { settled = true; res({ ok: false, err: 'timeout', nextIdx: i + 1 }); }
          }, ms);
          // v1.6.6 防盗链：sursung/部分图床对带 Referer 的跨域请求返回 403 无 CORS 头 → 浏览器拦截。
          //   referrerPolicy:'no-referrer' 让浏览器不带 Referer，图床按无 Referer 放行(200+ACAO=*)。
          fetch(url, { referrerPolicy: 'no-referrer' }).then(function (r) {
            if (settled) return;
            if (!r.ok) { settled = true; clearTimeout(timer); res({ ok: false, err: 'http' + r.status, nextIdx: i + 1 }); return; }
            return r.arrayBuffer();
          }).then(async function (buf) {
            if (settled || buf === undefined) return;
            settled = true; clearTimeout(timer);
            var u8 = (buf instanceof Uint8Array) ? buf : new Uint8Array(buf);
            // v1.5.50 真图校验：假图（HTML 错误页）直接判失败，跳到下一个镜像候选，不嵌坏图
            if (!isRealImage(u8)) {
              // v1.6.2 兜底：webp 伪装文件（扩展名 .jpeg/.png 但内容实为 RIFF/WebP）→ 浏览器端 canvas 实时转 jpeg 再嵌
              //   根因：线上 sku_thumb 历史上混入 webp 伪装（恢复 git 历史 blob 时引入），engine 此前判 not-image 失败导致导出缺图。
              //   ExcelJS 不支持 webp extension，但浏览器 createImageBitmap 支持 webp 解码+canvas→jpeg，
              //   故在浏览器端即时转码，不动任何图片文件，零存储修复（如 8T117-31 即可恢复导出）。
              if (typeof createImageBitmap !== 'undefined' && u8[0] === 0x52 && u8[1] === 0x49 && u8[2] === 0x46 && u8[3] === 0x46) {
                try {
                  var blob = new Blob([u8]);
                  var bm = await createImageBitmap(blob);
                  var c = document.createElement('canvas');
                  c.width = bm.width; c.height = bm.height;
                  c.getContext('2d').drawImage(bm, 0, 0);
                  var jb = await new Promise(function (res2) { c.toBlob(res2, 'image/jpeg', 0.9); });
                  u8 = new Uint8Array(await jb.arrayBuffer());
                  t.extension = 'jpeg';
                } catch (e) { res({ ok: false, err: 'webp-decode-fail', nextIdx: i + 1 }); return; }
              } else {
                res({ ok: false, err: 'not-image', nextIdx: i + 1 }); return;
              }
            }
            // v1.6.5 大图压缩：>300KB 的图（如 sursung 3MB PNG）下载后 canvas 缩放最长边≤480px 转 jpeg。
            //   原因：飞书表里部分变体图是 ERP 大 PNG（1~3MB），国内访问慢 → 下载超时/嵌入 Excel 卡死。
            //   压缩后约 30~80KB，下载快、嵌入稳；压缩失败用原图继续（不阻断导出）。
            if (u8.length > 300 * 1024 && typeof createImageBitmap !== 'undefined' && typeof document !== 'undefined') {
              try {
                var blobL = new Blob([u8]);
                var bmL = await createImageBitmap(blobL);
                var maxS = 480;
                var sc = Math.min(1, maxS / Math.max(bmL.width, bmL.height));
                var cwL = Math.max(1, Math.round(bmL.width * sc));
                var chL = Math.max(1, Math.round(bmL.height * sc));
                var cL = document.createElement('canvas');
                cL.width = cwL; cL.height = chL;
                cL.getContext('2d').drawImage(bmL, 0, 0, cwL, chL);
                var jbL = await new Promise(function (res3) { cL.toBlob(res3, 'image/jpeg', 0.85); });
                if (jbL) { u8 = new Uint8Array(await jbL.arrayBuffer()); t.extension = 'jpeg'; }
              } catch (e) {}
            }
            _imgCache[t.sku] = u8;
            applyImg(wb, ws, t, u8);
            res({ ok: true });
          }).catch(function () {
            if (settled) return;
            settled = true; clearTimeout(timer);
            res({ ok: false, err: 'fetch-err', nextIdx: i + 1 });
          });
        });
      }
      // v1.5.52 候选链：每候选独立超时(按其在 MAP 中的优先级), 单候选失败重试 1 次(退避),
      // 全部候选穷尽才记失败。超时大幅放宽(同域/GH 30s, CDN 15s, raw 45s), 不再因限流/抖动轻易放弃。
      var PLAN_MS = [30000, 30000, 15000, 45000, 30000];
      var plan = [];
      for (var ri = 0; ri < rels.length; ri++) {
        plan.push({ url: rels[ri], ms: PLAN_MS[ri] || 20000 });
      }
      function step(i, p, attempt) {
        attempt = attempt || 0;
        if (i >= plan.length) { resolve(false); return; }
        fetchOne(p.url, p.ms, i).then(function (r) {
          if (r.ok) { resolve(true); return; }
          // 诊断：记录每个失败候选
          if (typeof window !== 'undefined') {
            try { if (!window.__embDiagFail) window.__embDiagFail = {}; window.__embDiagFail[t.sku] = (window.__embDiagFail[t.sku] || '') + (plan[i].url.replace(/^https?:\/\//, '') + '@' + (r.err || 'fail') + ' → '); } catch (e) {}
          }
          // 单候选重试 1 次(指数退避 1.5s), 仍失败再跳下一候选
          if (attempt < 1) {
            setTimeout(function () { step(i, p, attempt + 1); }, 1500 * (attempt + 1));
            return;
          }
          step(i + 1, plan[i + 1] || { url: rels[0], ms: 30000 }, 0);
        });
      }
      step(0, plan[0], 0);
    });
  }

  function applyImg(wb, ws, t, bytes) {
    try {
      // v1.5.14 进格：用 twoCellAnchor 让图片精确填满所在单元格（tl=单元格左上、br=单元格右下），
      // 图片边界=单元格边界，彻底解决"图飘在表格外/不在单元格内"。复用代码里 logo 已验证的 tl/br 写法。
      // （之前 oneCellAnchor 写死 92px 且 colOff/rowOff=0 钉在单元格左上角，单元格比图小时图溢出到外侧。）
      var imgId = wb.addImage({ buffer: bytes, extension: t.extension || 'jpeg' });
      var c0 = t.col - 1, r0 = t.row - 1;
      ws.addImage(imgId, { tl: { col: c0, row: r0 }, br: { col: c0 + 1, row: r0 + 1 } });
      // 抬高行高 + 产品图片列宽，使单元格接近正方、图片不变形且清晰（导出与预览一致）
      try { var rr = ws.getRow(t.row); if (!rr.height || rr.height < 60) rr.height = 60; } catch (e) {}
      try { var ic = ws.getColumn(t.col); if (!ic.width || ic.width < 12) ic.width = 12; } catch (e) {}
      var cell = ws.getCell(t.row, t.col);
      if (cell && cell.value !== null && cell.value !== undefined && cell.value !== '') {
        try { cell.value = ''; } catch (e) {}
      }
    } catch (e) {}
  }

  // ---------- 内置模板（骨架版，等真实样例后替换） ----------
  function _hdr(ws, cell, text, size, bold) {
    var c = ws.getCell(cell);
    c.value = text;
    c.font = { size: size || 10, bold: !!bold, name: 'Arial' };
  }
  var thin = { style: 'thin' };
  function _box(ws, range) {
    // range like 'A1:H1'
    ws.getCell(range.split(':')[0]).border = { top: thin, left: thin, bottom: thin, right: thin };
  }

  /** 通用商业发票模板（Commercial Invoice + 装箱信息） */
  function makeBuiltinInvoiceTemplate(ExcelJS) {
    var wb = new ExcelJS.Workbook();
    var ws = wb.addWorksheet('INVOICE');
    ws.columns = [
      { width: 6 }, { width: 18 }, { width: 30 }, { width: 14 }, { width: 10 }, { width: 12 }, { width: 14 }, { width: 12 }, { width: 12 }, { width: 11 }
    ];
    ws.mergeCells('A1:I1'); _hdr(ws, 'A1', 'COMMERCIAL INVOICE', 16, true);
    ws.getCell('A1').alignment = { horizontal: 'center' };
    _hdr(ws, 'A3', 'INVOICE NO.:', 10, true); _hdr(ws, 'C3', '{{invoiceNo}}');
    _hdr(ws, 'F3', 'DATE:', 10, true); _hdr(ws, 'G3', '{{invoiceDate}}');
    _hdr(ws, 'A4', 'CONTRACT NO.:', 10, true); _hdr(ws, 'C4', '{{contractNo}}');
    _hdr(ws, 'F4', 'ORDER NO.:', 10, true); _hdr(ws, 'G4', '{{orderNos}}');
    _hdr(ws, 'A6', 'SHIPPER:', 10, true);
    ws.mergeCells('B6:E6'); _hdr(ws, 'B6', '{{shipper.name}}');
    ws.mergeCells('B7:E7'); _hdr(ws, 'B7', '{{shipper.address}}');
    ws.mergeCells('B8:E8'); _hdr(ws, 'B8', 'TEL: {{shipper.tel}}');
    _hdr(ws, 'F6', 'CONSIGNEE:', 10, true);
    ws.mergeCells('G6:I6'); _hdr(ws, 'G6', '{{consignee.name}}');
    ws.mergeCells('G7:I7'); _hdr(ws, 'G7', '{{consignee.address}}');
    ws.mergeCells('G8:I8'); _hdr(ws, 'G8', 'TEL: {{consignee.tel}}');
    _hdr(ws, 'A9', 'NOTIFY PARTY:', 10, true);
    ws.mergeCells('B9:E9'); _hdr(ws, 'B9', '{{notify.name}}');
    _hdr(ws, 'A11', 'FROM:', 10, true); _hdr(ws, 'B11', '{{pol}}');
    _hdr(ws, 'D11', 'TO:', 10, true); _hdr(ws, 'E11', '{{pod}}');
    _hdr(ws, 'F11', 'BY:', 10, true); _hdr(ws, 'G11', '{{transport}}');
    _hdr(ws, 'A12', 'PRICE TERMS:', 10, true); _hdr(ws, 'B12', '{{incoterms}}');
    _hdr(ws, 'D12', 'PAYMENT:', 10, true); _hdr(ws, 'E12', '{{paymentTerms}}');
    _hdr(ws, 'F12', 'MARKS:', 10, true); _hdr(ws, 'G12', '{{shippingMarks}}');
    // 表头
    var headRow = 14;
    var heads = ['NO.', 'SKU / MODEL', 'DESCRIPTION OF GOODS', 'HS CODE', 'QTY', 'UNIT', 'UNIT PRICE ({{currency}})', 'AMOUNT ({{currency}})', 'N.W.(KG)', '产品图片'];
    heads.forEach(function (h, i) {
      var c = ws.getRow(headRow).getCell(i + 1);
      c.value = h; c.font = { size: 9, bold: true, name: 'Arial' };
      c.border = { top: thin, left: thin, bottom: thin, right: thin };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    });
    // 明细占位行（含产品图片列，详情行加高以容纳缩略图）
    ws.getRow(15).height = 44;
    var vals = ['{{items.no}}', '{{items.model}}', '{{items.nameEn}}', '{{items.hsCode}}', '{{items.qty}}', '{{items.unit}}', '{{items.price}}', '{{items.amount}}', '{{items.nw}}', ''];
    vals.forEach(function (v, i) {
      var c = ws.getRow(15).getCell(i + 1);
      c.value = v; c.font = { size: 9, name: 'Arial' };
      c.border = { top: thin, left: thin, bottom: thin, right: thin };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    });
    // 合计
    _hdr(ws, 'A17', 'TOTAL:', 10, true);
    _hdr(ws, 'E17', '{{totals.qty}}', 10, true);
    _hdr(ws, 'H17', '{{totals.amount}}', 10, true);
    _hdr(ws, 'I17', '{{totals.nw}}', 10, true);
    _hdr(ws, 'A18', 'TOTAL PACKAGES:', 10, true); _hdr(ws, 'C18', '{{totals.boxCount}} CTNS');
    _hdr(ws, 'D18', 'G.W.:', 10, true); _hdr(ws, 'E18', '{{totals.gw}} KG');
    _hdr(ws, 'F18', 'VOLUME:', 10, true); _hdr(ws, 'G18', '{{totals.volume}} CBM');
    ws.mergeCells('A19:I19'); _hdr(ws, 'A19', '{{amountInWords}}', 10, true);
    _hdr(ws, 'A21', 'REMARK:', 10, true); ws.mergeCells('B21:I21'); _hdr(ws, 'B21', '{{remark}}');
    ws.mergeCells('F23:I23'); _hdr(ws, 'F23', 'SIGNATURE: ____________________', 10, true);
    return wb;
  }

  /** 通用订舱单模板（BOOKING FORM） */
  function makeBuiltinBookingTemplate(ExcelJS) {
    var wb = new ExcelJS.Workbook();
    var ws = wb.addWorksheet('BOOKING FORM');
    ws.columns = [{ width: 16 }, { width: 26 }, { width: 16 }, { width: 26 }, { width: 14 }, { width: 14 }];
    ws.mergeCells('A1:F1'); _hdr(ws, 'A1', 'SHIPPING BOOKING FORM 订舱委托书', 15, true);
    ws.getCell('A1').alignment = { horizontal: 'center' };
    _hdr(ws, 'A3', 'DATE 日期:', 10, true); _hdr(ws, 'B3', '{{invoiceDate}}');
    _hdr(ws, 'C3', 'REF NO. 委托号:', 10, true); _hdr(ws, 'D3', '{{invoiceNo}}');
    _hdr(ws, 'A5', 'SHIPPER 托运人:', 10, true);
    ws.mergeCells('B5:F5'); _hdr(ws, 'B5', '{{shipper.name}}');
    ws.mergeCells('B6:F6'); _hdr(ws, 'B6', '{{shipper.address}}  TEL: {{shipper.tel}}');
    _hdr(ws, 'A7', 'CONSIGNEE 收货人:', 10, true);
    ws.mergeCells('B7:F7'); _hdr(ws, 'B7', '{{consignee.name}}');
    ws.mergeCells('B8:F8'); _hdr(ws, 'B8', '{{consignee.address}}  TEL: {{consignee.tel}}');
    _hdr(ws, 'A9', 'NOTIFY 通知人:', 10, true);
    ws.mergeCells('B9:F9'); _hdr(ws, 'B9', '{{notify.name}}');
    _hdr(ws, 'A11', 'POL 起运港:', 10, true); _hdr(ws, 'B11', '{{pol}}');
    _hdr(ws, 'C11', 'POD 目的港:', 10, true); _hdr(ws, 'D11', '{{pod}}');
    _hdr(ws, 'A12', 'ETD 船期:', 10, true); _hdr(ws, 'B12', '{{etd}}');
    _hdr(ws, 'C12', 'VESSEL 船名航次:', 10, true); _hdr(ws, 'D12', '{{vessel}}');
    _hdr(ws, 'A13', 'CNTR 柜型柜量:', 10, true); _hdr(ws, 'B13', '{{containerType}} x {{containerQty}}');
    _hdr(ws, 'C13', 'TERMS 贸易条款:', 10, true); _hdr(ws, 'D13', '{{incoterms}}');
    _hdr(ws, 'A14', 'FREIGHT 运费条款:', 10, true); _hdr(ws, 'B14', '{{freightTerms}}');
    _hdr(ws, 'C14', 'AGENT 订舱代理:', 10, true); _hdr(ws, 'D14', '{{agent}}');
    _hdr(ws, 'A16', 'GOODS 品名概述:', 10, true);
    ws.mergeCells('B16:F16'); _hdr(ws, 'B16', '{{goodsSummary}}');
    _hdr(ws, 'A17', 'PACKAGES 总件数:', 10, true); _hdr(ws, 'B17', '{{totals.boxCount}} CTNS');
    _hdr(ws, 'C17', 'G.W. 总毛重:', 10, true); _hdr(ws, 'D17', '{{totals.gw}} KG');
    _hdr(ws, 'E17', 'CBM 总体积:', 10, true); _hdr(ws, 'F17', '{{totals.volume}}');
    _hdr(ws, 'A18', 'MARKS 唛头:', 10, true); ws.mergeCells('B18:F18'); _hdr(ws, 'B18', '{{shippingMarks}}');
    _hdr(ws, 'A19', 'DG 危险品声明:', 10, true); ws.mergeCells('B19:F19'); _hdr(ws, 'B19', '{{dangerous}}');
    _hdr(ws, 'A20', 'CUSTOMS 报关方式:', 10, true); _hdr(ws, 'B20', '{{customsType}}');
    _hdr(ws, 'A21', 'REMARK 备注:', 10, true); ws.mergeCells('B21:F21'); _hdr(ws, 'B21', '{{remark}}');
    ws.mergeCells('D23:F23'); _hdr(ws, 'D23', 'AUTHORIZED SIGNATURE: ____________', 10, true);
    return wb;
  }

  /** 各模板类型的默认必填字段（校验用） */
  var REQUIRED_FIELDS = {
    invoice: [
      { path: 'invoiceNo', label: '发票号' },
      { path: 'invoiceDate', label: '发票日期' },
      { path: 'shipper.name', label: 'SHIPPER名称' },
      { path: 'consignee.name', label: 'CONSIGNEE名称' },
      { path: 'incoterms', label: '贸易条款' },
      { path: 'pol', label: '起运港' },
      { path: 'pod', label: '目的港' },
      { path: 'currency', label: '币种' }
    ],
    /* v1.9.51：订舱单必填只保留「委托号 / 托运人 / 收货人」。
       起运港 POL / 目的港 POD / 运费条款 按 v1.9.19 统一为「非必填 + 默认为空」——
       v1.9.19 只改了输入页的拦截与「选填」文案，漏改本清单，
       导致 step3 校验页按旧清单判定并误报「必填字段缺失: 起运港, 目的港, 运费条款」。
       发票类清单不动（v1.9.19：发票向导不动）。 */
    booking: [
      { path: 'invoiceNo', label: '委托号' },
      { path: 'shipper.name', label: '托运人' },
      { path: 'consignee.name', label: '收货人' }
    ],
    packing: [
      { path: 'totals.boxCount', label: '总箱数' },
      { path: 'totals.gw', label: '总毛重' },
      { path: 'items.nameCn', label: '中文品名' }
    ],
    declare: [
      { path: 'items.nameCn', label: '中文品名' },
      { path: 'items.hsCode', label: '海关编码' },
      { path: 'items.qty', label: '申报数量' }
    ]
  };

  /** v1.6.21（仅订舱单）：LOGO 保真校验 —— 对比「模板原始图片数」与「填充后内存中图片数」。
   *  返回 { ok, before, after, message }。调用方在写出前判定：不 ok 则阻止导出，
   *  避免静默出一张丢了货代 LOGO 的订舱单（ExcelJS 写出只认 r:embed，图片字节本身可保）。
   *  expectedBefore：可用 scanTemplate(wb).mediaCount，或直接传 wb._mediaCount。 */
  function verifyLogoPreserved(wb, expectedBefore) {
    var before = (typeof expectedBefore === 'number') ? expectedBefore : ((wb && wb._mediaCount) || 0);
    var after = 0;
    try {
      (wb.worksheets || []).forEach(function (w) {
        if (w && w.getImages) after += w.getImages().length;
      });
      if (!after && wb.model && wb.model.media) after = wb.model.media.length;
    } catch (e) {}
    var ok = (after >= before);
    return {
      ok: ok,
      before: before,
      after: after,
      message: ok
        ? ('LOGO 保真：模板 ' + before + ' 张，输出 ' + after + ' 张')
        : ('LOGO 丢失：模板原有 ' + before + ' 张图片，填充后仅剩 ' + after + ' 张 —— 已阻止导出')
    };
  }

  return {
    PH_RE: PH_RE,
    buildDocData: buildDocData,
    amountInWords: amountInWords,
    scanTemplate: scanTemplate,
    buildLabelMap: buildLabelMap,
    mapFieldLabel: mapFieldLabel,
    fillByFieldLabels: fillByFieldLabels,
    fillTemplate: fillTemplate,
    embedProductImages: embedProductImages,
    addLogo: addLogo,
    verifyLogoPreserved: verifyLogoPreserved,
    makeBuiltinInvoiceTemplate: makeBuiltinInvoiceTemplate,
    makeBuiltinBookingTemplate: makeBuiltinBookingTemplate,
    bookingFormCells: function (carrier) {
      var _c = String(carrier == null ? '' : carrier).trim().toUpperCase();
      if (!_c) return [];
      for (var i = 0; i < BOOKING_FORM_PRESETS.length; i++) {
        var _p = BOOKING_FORM_PRESETS[i];
        if (String(_p.name || '').trim().toUpperCase() === _c) {
          return Object.keys(_p.cells || {}).filter(function (a) { return /^[A-Z]{1,2}\d+$/.test(a); });
        }
      }
      return [];
    },
    bookingMode: function (carrier) {
      var _c = String(carrier == null ? '' : carrier).trim().toUpperCase();
      if (!_c) return '';
      for (var i = 0; i < BOOKING_FORM_PRESETS.length; i++) {
        if (String(BOOKING_FORM_PRESETS[i].name || '').trim().toUpperCase() === _c) return BOOKING_FORM_PRESETS[i].mode || '';
      }
      return '';
    },
    bookingExtras: function (carrier) {
      var _c = String(carrier == null ? '' : carrier).trim().toUpperCase();
      if (!_c) return [];
      for (var i = 0; i < BOOKING_FORM_PRESETS.length; i++) {
        if (String(BOOKING_FORM_PRESETS[i].name || '').trim().toUpperCase() === _c) return BOOKING_FORM_PRESETS[i].extraFields || [];
      }
      return [];
    },
    bookingCheckFields: function (carrier) {
      /* v1.6.89：勾选字段声明（按承运商）——ui 特有字段区据此渲染 select/multi，
       *   值收集进 meta 后由 CB_GROUP_DEFS/CB_BRACKET_DEFS 消费。freightTerms 自动驱动不在此列。 */
      var _c = String(carrier == null ? '' : carrier).trim().toUpperCase();
      var M = {
        KLN: [
          { key: 'shipMode', label: '装运方式（FCL/LCL）', type: 'select', options: ['FCL', 'LCL'], def: 'FCL' },
          { key: 'blType', label: '提单方式', type: 'select', options: ['正本提单', '电放提单', 'SEA WAYBILL'], def: '正本提单' },
          { key: 'invoiceType', label: '发票类型', type: 'select', options: ['增值税普通发票', '增值税专用发票'], def: '增值税普通发票' }
        ],
        DETRANS: [
          { key: 'docsAttach', label: '随附单证（可多选）', type: 'multi', options: ['Commercial Invoice', 'Customs Invoice', 'Proforma Invoice', 'Packing List', 'Declaration', 'Quota Statement', 'Others', 'Export Licence', 'Certificate of Origin', 'Form A', 'Visa', 'Interim Footwear Invoice'] },
          { key: 'cargoBattery', label: '电池类型（SPECIAL HANDLING）', type: 'select', options: ['Without Battery', 'Lithium ION (PI 965 / PI 966 or PI 967)', 'Lithium METAL (PI 969 or PI 970)'], def: '' },
          { key: 'batteryQty', label: '带电件数（选填）', type: 'text' },
          { key: 'pickupTrucking', label: '提货地址/联系人/时间（选填）', type: 'text', def: '提货地址：东莞市厚街镇恒通路6号达科动力产业园3号楼6楼\n联系人：赵华龙 13265062595\n提货时间：周一-周六 9:00-11:30 14:00-17:00' },
          { key: 'truckerName', label: 'TRUCKER NAME 司机姓名（自入仓填）', type: 'text' },
          { key: 'truckerVehicle', label: 'VEHICLE NUMBER 车牌（自入仓填）', type: 'text' },
          { key: 'truckerPhone', label: 'TRUCKER PHONE 电话（自入仓填）', type: 'text' }
        ],
        CHARTERLINK: [
          { key: 'shipMode', label: '装运条款', type: 'select', options: ['FCL/FCL', 'LCL/LCL', 'FCL/LCL', 'LCL/FCL'], def: 'FCL/FCL' }
        ],
        KEDI: [
          { key: 'clearanceMode', label: '报关方式', type: 'select', options: ['清关', '转关'], def: '清关' }
        ],
        RAINBOW: [
          { key: 'blType', label: '提单方式', type: 'select', options: ['正本提单', '电放提单'], def: '正本提单' }
        ],
        SFE: [
          { key: 'blType', label: '提单方式', type: 'select', options: ['正本提单', '电放提单'], def: '正本提单' }
        ],
        OVD: [
          { key: 'docsAttach', label: '随附单证（可多选）', type: 'multi', options: ['Commercial Invoice', 'Consular Invoice', 'Packing List'] }
        ],
        RSD: [
          /* v1.9.57：补 'Certificate of Origin' —— 模板第 39 行有「Certificate of Origin 产地证」选项格
             （F39 + Check Box 9 / ctrlProp9），原 3 项选项导致产地证无法勾选、四项观感不一致。 */
          { key: 'docsAttach', label: '随附单证（可多选）', type: 'multi', options: ['Packing List', 'Commercial Invoice', 'Certificate of Origin', 'Consular Invoice'] }
        ],
        SINOTEK: [
          { key: 'docsCustoms', label: '是否有报关资料', type: 'select', options: ['有', '无'], def: '无' },
          /* v1.9.42：清模板样张 √ 后补两个驱动字段（原模板 A23 风险确认 / A26 货物属性） */
          { key: 'riskConfirm', label: '出口管制物料风险确认（不涉及自原承担风险）', type: 'select', options: ['确认', '不确认'], def: '' },
          { key: 'cargoNature', label: '货物属性（含电池/磁性等敏感货）', type: 'select', options: ['普货', '含电池', '磁性', '液体/粉末', '马达', '危险品'], def: '普货' }
        ],
        HARVEST: [
          { key: 'cargoNature', label: '货物属性（敏感货申报）', type: 'select', options: ['普货', '含电池', '磁性', '液体/粉末', '马达', '危险品'], def: '普货' }
        ],
        FORTUNES: [
          { key: 'docsAttach', label: '附件资料清单（可多选）', type: 'multi', options: ['COMMERCIAL INVOICE 发票', 'PACKING LIST 装箱单', 'CUSTOMS DECLARATION 报关单', 'POWER OF ATTORNEY 报关委托书', 'DECLARATION ELEMENTS 申报要素', 'MSDS/磁检报告'] }
        ],
        GEODIS: [], ANHAI: []
      };
      return M[_c] ? M[_c].slice() : [];
    },
    bookingCommonMap: function (carrier) {
      /* v1.6.86：模板驱动表单——返回该模板「已映射的共性栏位」集合（显示与写入严格同源）。
       *   无预设 → null（存量 5 家保持全集现状）；有预设 → 按 preset.cells 的值语义反推。
       *   freightTerms 恒为 true：运费条款由复选框/占位符/标签多路径驱动，普遍存在。
       *   回退开关：window.BK_LEGACY_FORM === true 时由 ui 侧强制走 null（全集模式）。 */
      var _c = String(carrier == null ? '' : carrier).trim().toUpperCase();
      if (!_c) return null;
      var _p = null;
      for (var i = 0; i < BOOKING_FORM_PRESETS.length; i++) {
        if (String(BOOKING_FORM_PRESETS[i].name || '').trim().toUpperCase() === _c) { _p = BOOKING_FORM_PRESETS[i]; break; }
      }
      if (!_p) return null;
      if (_p.keepCommonFields) return null; // v1.9.76：仅补单一映射的 preset，保持原全集显隐，零回归
      var m = { pol: false, pod: false, incoterms: false, vessel: false, etd: false, marks: false, containerType: false, containerQty: false, remark: false };
      var _keys = Object.keys(_p.cells || {});
      for (var j = 0; j < _keys.length; j++) {
        var k = String(_p.cells[_keys[j]]).split('@')[0].split(':')[0];
        /* v1.9.74：marksRaw 与 marks 同属唛头语义，须同样显示「唛头」输入框（否则 UNITEX 填不了唛头） */
        if (k === 'marksRaw') k = 'marks';
        if (k in m) m[k] = true;
      }
      m.freightTerms = true;
      return m;
    },
    REQUIRED_FIELDS: REQUIRED_FIELDS
  };
});

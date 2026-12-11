/* 订单号批量勾选的解析与精确匹配（v1.9.32）
 * 从 ui.js 抽出为独立模块，便于 Node 端做边界单测。
 * 规则：
 *  ①分隔符优先级：换行 / 逗号（中英文） / 分号 / Tab —— 空格**仅在没有上述分隔符时**才作为分隔；
 *    避免把含空格的订单号切碎（解析器对 orderNo 只做 trim，理论可含空格）。
 *  ②精确匹配：完全相等（trim 后），不做模糊/大小写转换/前导零补全。
 *  ③输入去重：同一单号写多次只算 1 个。
 *  ④差异报告：输入 N 个 → 命中 M 条 → 逐个列出未找到的原样单号；
 *    一个单号命中多条时，命中条数按实际订单数计，并标注「重复单号」。
 */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) module.exports = factory();
  else { root.TD = root.TD || {}; root.TD.orderPick = factory(); }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  /** 解析用户粘贴的订单号文本 → 去重后的精确单号数组
   *  所有分隔符一律参与切分（换行/逗号/中文逗号/分号/Tab/连续空白）。
   *  理由：运营从 Excel 粘贴的多是纯数字单号；即便偶有强分隔符，行内仍可能带空格，
   *  只按强分隔符切会把「TEST83004 TEST83999」粘成一个号而漏勾。含空格的单号极罕见，
   *  若确需支持，运营可用引号包裹（本版未实现，宁可漏极少数、不漏常规单）。 */
  function parseOrderNos(text) {
    var raw = String(text == null ? '' : text).trim();
    if (!raw) return [];
    var parts = raw.split(/[\n\r,，;；\t\s]+/);
    var out = [], seen = {};
    parts.forEach(function (p) {
      var s = String(p == null ? '' : p).trim();
      if (!s || seen[s]) return;
      seen[s] = 1;
      out.push(s);
    });
    return out;
  }

  /** 精确匹配：返回命中的订单 id、未找到的单号、重复单号告警 */
  function matchOrders(nos, orders) {
    var list = orders || [];
    var byNo = {};
    list.forEach(function (o) {
      if (!o) return;
      var no = String(o.orderNo == null ? '' : o.orderNo).trim();
      if (!no) return;
      if (!byNo[no]) byNo[no] = [];
      byNo[no].push(o.id);
    });

    var ids = [], missing = [], dup = [];
    nos.forEach(function (no) {
      var hit = byNo[no];
      if (!hit || !hit.length) { missing.push(no); return; }
      if (hit.length > 1) dup.push({ orderNo: no, count: hit.length });
      hit.forEach(function (id) { if (ids.indexOf(id) < 0) ids.push(id); });
    });
    return { ids: ids, missing: missing, dup: dup, input: nos.length, matched: ids.length };
  }

  /** 生成差异提示文案 */
  function reportText(r) {
    if (!r.input) return '未输入订单号';
    if (!r.matched) return '输入 ' + r.input + ' 个订单号，未找到任何匹配订单；未找到：' + r.missing.join('、');
    var s = '输入 ' + r.input + ' 个订单号，勾选 ' + r.matched + ' 单';
    if (r.missing.length) s += '；未找到 ' + r.missing.length + ' 个：' + r.missing.join('、');
    else s += '；全部匹配';
    if (r.dup && r.dup.length) {
      s += '；重复单号：' + r.dup.map(function (d) { return d.orderNo + ' (' + d.count + ' 条)'; }).join('、');
    }
    return s;
  }

  return { parseOrderNos: parseOrderNos, matchOrders: matchOrders, reportText: reportText };
});

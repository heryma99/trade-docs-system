/* L7.5 订舱单导出后处理（零依赖）：xlsx(zip) 层注入 ExcelJS 不支持的 OOXML 部件。
 *
 * 为什么需要它：ExcelJS 写 xlsx 时会丢失订舱单模板的「必备要素」——
 *   ① ActiveX 复选框控件链（GEODIS 6 组 / KLN 13 组）：
 *      xl/activeX/activeX*.bin|xml(+rels)、sheet <controls> 块、xl/ctrlProps/ctrlProp*.xml、
 *      drawing 里的 <xdr:sp macro="[0]!组合66_Click">、VML 的 _x0000_t201 形状、
 *      [Content_Types].xml 里的 activeX/ctrlProp Override
 *   ② 打印缩放总开关 <pageSetUpPr fitToPage="1"/>（ExcelJS 只写 pageSetup@fitToWidth，
 *      缺总开关时 Excel 不缩放 → A4 塞不进一页宽）
 *
 * 设计约束（用户铁律）：只作用于订舱单 kind==='booking'；失败必须【原样返回】不阻断导出；
 *   不引入第三方依赖（自写 zip 读写，浏览器用 CompressionStream，Node 用 zlib）。
 *
 * 算法要点（踩过的坑，勿轻易改）：
 *   - sheet 文件名会被 ExcelJS 重编号（源 sheet1.xml → 输出 sheet7.xml）→
 *     必须按 workbook.xml 的 sheet 顺序 + workbook.xml.rels 建立「源↔输出」映射，禁止硬编码。
 *   - rId 必须动态分配 maxRid(outRels)+1 起 —— 源模板 rId 与输出 rId 编号不一致，直接追加会撞车
 *     （实测出现重复 rId4：drawing 与 activeX 抢同一个 id）。
 *   - KLN 的控件包在 <mc:AlternateContent> 里 → 必须【整块搬运】，元素级提取 <xdr:sp> 会丢外层
 *     包装导致 "unmatched closing tag: xdr:wsDr"。
 *   - ExcelJS 输出缺 vmlDrawing 的 .rels（源模板有 EMF 关系）→ 需补回。
 */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) module.exports = factory();
  else { root.TD = root.TD || {}; root.TD.zipPost = factory(); }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // ───────────────────────── zip 读写（零依赖） ─────────────────────────

  var CRC_TABLE = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(buf) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  /** 解压/压缩后端：浏览器 CompressionStream，Node zlib。 */
  function makeCodec() {
    /* v1.9.26：Node 端优先用 zlib —— Node 18+ 也有全局 CompressionStream/DecompressionStream，
       原实现先判 web 分支 → Node 端永远命中 web 分支，产出的 zip 在 Node 里读不回来
       （端到端验证读回报 "Can't find end of central directory"）。浏览器端仍走 web 分支。 */
    var isNode = (typeof process !== 'undefined' && process.versions && process.versions.node);
    if (!isNode && typeof DecompressionStream !== 'undefined' && typeof CompressionStream !== 'undefined') {
      return {
        kin: 'web',
        inflate: function (u8) {
          return new Promise(function (res, rej) {
            try {
              var ds = new DecompressionStream('deflate-raw');
              var w = ds.writable.getWriter(); w.write(u8); w.close();
              var chunks = [], total = 0, r = ds.readable.getReader();
              (function pump() {
                r.read().then(function (d) {
                  if (d.done) {
                    var out = new Uint8Array(total), off = 0;
                    chunks.forEach(function (c) { out.set(c, off); off += c.length; });
                    res(out); return;
                  }
                  chunks.push(d.value); total += d.value.length; pump();
                }, rej);
              })();
            } catch (e) { rej(e); }
          });
        },
        deflate: function (u8) {
          return new Promise(function (res, rej) {
            try {
              var cs = new CompressionStream('deflate-raw');
              var w = cs.writable.getWriter(); w.write(u8); w.close();
              var chunks = [], total = 0, r = cs.readable.getReader();
              (function pump() {
                r.read().then(function (d) {
                  if (d.done) {
                    var out = new Uint8Array(total), off = 0;
                    chunks.forEach(function (c) { out.set(c, off); off += c.length; });
                    res(out); return;
                  }
                  chunks.push(d.value); total += d.value.length; pump();
                }, rej);
              })();
            } catch (e) { rej(e); }
          });
        }
      };
    }
    try {
      var zlib = require('zlib');
      return {
        kin: 'node',
        inflate: function (u8) { return Promise.resolve(new Uint8Array(zlib.inflateRawSync(Buffer.from(u8)))); },
        deflate: function (u8) { return Promise.resolve(new Uint8Array(zlib.deflateRawSync(Buffer.from(u8), { level: 6 }))); }
      };
    } catch (e) { return null; }
  }

  var te = new TextEncoder();
  var td = new TextDecoder();

  /** 解析 zip → { entries: {name: e}, codec } ; e = {method, raw, _u8} */
  async function unzip(u8) {
    var codec = makeCodec();
    if (!codec) throw new Error('ZIP_CODEC_UNAVAILABLE');
    var dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    var eocd = -1;
    for (var i = u8.length - 22; i >= 0 && i >= u8.length - 65558; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('ZIP_EOCD_NOT_FOUND');
    var cnt = dv.getUint16(eocd + 10, true);
    var cdOff = dv.getUint32(eocd + 16, true);

    var entries = {}, p = cdOff;
    for (var n = 0; n < cnt; n++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      var method = dv.getUint16(p + 10, true);
      var csize = dv.getUint32(p + 20, true);
      var nameLen = dv.getUint16(p + 28, true);
      var extraLen = dv.getUint16(p + 30, true);
      var cmtLen = dv.getUint16(p + 32, true);
      var lho = dv.getUint32(p + 42, true);
      var name = td.decode(u8.subarray(p + 46, p + 46 + nameLen));
      var lNameLen = dv.getUint16(lho + 26, true);
      var lExtraLen = dv.getUint16(lho + 28, true);
      var dataStart = lho + 30 + lNameLen + lExtraLen;
      entries[name] = { method: method, raw: u8.subarray(dataStart, dataStart + csize), _u8: null, _codec: codec };
      p += 46 + nameLen + extraLen + cmtLen;
    }
    return { entries: entries, codec: codec };
  }

  async function readEntry(entries, name) {
    var e = entries[name];
    if (!e) return null;
    if (e._u8) return td.decode(e._u8);
    if (e.method === 0) { e._u8 = e.raw; return td.decode(e.raw); }
    e._u8 = await e._codec.inflate(e.raw);
    return td.decode(e._u8);
  }
  async function readEntryBytes(entries, name) {
    var e = entries[name];
    if (!e) return null;
    if (e._u8) return e._u8;
    if (e.method === 0) { e._u8 = e.raw; return e.raw; }
    e._u8 = await e._codec.inflate(e.raw);
    return e._u8;
  }
  function setText(entries, name, str) { entries[name] = { method: 8, raw: null, _u8: te.encode(str), _codec: entries.__codec }; }
  function setBytes(entries, name, u8) { entries[name] = { method: 8, raw: null, _u8: u8, _codec: entries.__codec }; }

  /** 打包回 zip（全部 deflate；UTF-8 标志；固定时间戳保证可复现） */
  async function rezip(entries, codec) {
    var names = Object.keys(entries).filter(function (k) { return k.indexOf('__') !== 0; });
    var locals = [], centrals = [], offset = 0;
    for (var i = 0; i < names.length; i++) {
      var name = names[i], e = entries[name];
      var data = e._u8 || (e.method === 0 ? e.raw : await codec.inflate(e.raw));
      var comp = await codec.deflate(data);
      var nameU8 = te.encode(name);
      var crc = crc32(data);
      var lh = new Uint8Array(30 + nameU8.length), ldv = new DataView(lh.buffer);
      ldv.setUint32(0, 0x04034b50, true); ldv.setUint16(4, 20, true); ldv.setUint16(6, 0x0800, true);
      ldv.setUint16(8, 8, true); ldv.setUint16(10, 0, true); ldv.setUint16(12, 0x2821, true);
      ldv.setUint32(14, crc, true); ldv.setUint32(18, comp.length, true); ldv.setUint32(22, data.length, true);
      ldv.setUint16(26, nameU8.length, true); ldv.setUint16(28, 0, true);
      lh.set(nameU8, 30);
      locals.push(lh, comp);

      var ch = new Uint8Array(46 + nameU8.length), cdv = new DataView(ch.buffer);
      cdv.setUint32(0, 0x02014b50, true); cdv.setUint16(4, 20, true); cdv.setUint16(6, 20, true);
      cdv.setUint16(8, 0x0800, true); cdv.setUint16(10, 8, true); cdv.setUint16(12, 0, true);
      cdv.setUint16(14, 0x2821, true); cdv.setUint32(16, crc, true); cdv.setUint32(20, comp.length, true);
      cdv.setUint32(24, data.length, true); cdv.setUint16(28, nameU8.length, true);
      cdv.setUint16(30, 0, true); cdv.setUint16(32, 0, true); cdv.setUint16(34, 0, true);
      cdv.setUint16(36, 0, true); cdv.setUint32(38, 0, true); cdv.setUint32(42, offset, true);
      ch.set(nameU8, 46);
      centrals.push(ch);
      offset += lh.length + comp.length;
    }
    var cdSize = centrals.reduce(function (a, b) { return a + b.length; }, 0);
    var eocd = new Uint8Array(22), edv = new DataView(eocd.buffer);
    edv.setUint32(0, 0x06054b50, true); edv.setUint16(4, 0, true); edv.setUint16(6, 0, true);
    edv.setUint16(8, names.length, true); edv.setUint16(10, names.length, true);
    edv.setUint32(12, cdSize, true); edv.setUint32(16, offset, true); edv.setUint16(20, 0, true);
    var parts = locals.concat(centrals, [eocd]);
    var total = parts.reduce(function (a, b) { return a + b.length; }, 0);
    var out = new Uint8Array(total), o = 0;
    parts.forEach(function (p2) { out.set(p2, o); o += p2.length; });
    return out;
  }

  // ───────────────────────── OOXML 辅助 ─────────────────────────

  /** workbook.xml 的 sheet 顺序 → 实际 xml 部件路径（经 workbook.xml.rels 解析）。 */
  async function sheetOrder(entries) {
    var wb = await readEntry(entries, 'xl/workbook.xml');
    var rels = await readEntry(entries, 'xl/_rels/workbook.xml.rels');
    if (!wb || !rels) return [];
    var rid2 = {};
    (rels.match(/<Relationship[^>]*\/>/g) || []).forEach(function (r) {
      var id = (r.match(/Id="([^"]+)"/) || [])[1];
      var tg = (r.match(/Target="([^"]+)"/) || [])[1];
      if (id && tg && /worksheets\//.test(tg)) rid2[id] = 'xl/' + tg.replace(/^\.\.\//, '').replace(/^\/?xl\//i, '');
    });
    var out = [];
    (wb.match(/<sheet\b[^>]*\/>/g) || []).forEach(function (s) {
      var rid = (s.match(/r:id="([^"]+)"/) || [])[1];
      var name = (s.match(/name="([^"]*)"/) || [])[1];
      if (rid && rid2[rid]) out.push({ name: name, path: rid2[rid] });
    });
    return out;
  }

  /** 提取含控件的完整块（整块搬运，勿做元素级提取）。 */
  function extractControlBlocks(drawingXml) {
    var blocks = [], m;
    var a = /<mc:AlternateContent\b[\s\S]*?<\/mc:AlternateContent>/g;
    while ((m = a.exec(drawingXml))) if (/<xdr:sp[\s>]/.test(m[0])) blocks.push(m[0]);
    if (blocks.length) return { blocks: blocks, style: 'altContent' };
    var t = /<xdr:twoCellAnchor\b[\s\S]*?<\/xdr:twoCellAnchor>/g;
    while ((m = t.exec(drawingXml))) if (/<xdr:sp[\s>]/.test(m[0]) && /macro=/.test(m[0])) blocks.push(m[0]);
    return { blocks: blocks, style: 'twoCellAnchor' };
  }

  function maxRid(xml) {
    var mx = 0, m;
    var r1 = /[rR]:id="rId(\d+)"/g, r2 = /Id="rId(\d+)"/g;
    while ((m = r1.exec(xml))) { var n = parseInt(m[1], 10); if (n > mx) mx = n; }
    while ((m = r2.exec(xml))) { var n2 = parseInt(m[1], 10); if (n2 > mx) mx = n2; }
    return mx;
  }
  function esc(s) { return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

  // ───────────────────────── 后处理主体 ─────────────────────────

  /**
   * 订舱单导出后处理。
   * @param {ArrayBuffer|Uint8Array} buffer   ExcelJS 写出的 xlsx
   * @param {ArrayBuffer|Uint8Array} [srcBuffer]  源模板 xlsx（提供才做 ActiveX 注入）
   * @returns {Promise<Uint8Array>} 处理后 xlsx；任何异常 → 原样返回入参（不阻断导出）
   */
  async function postProcessBooking(buffer, srcBuffer, ctrlData) {
    var u8 = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    try {
      var out = await unzip(u8);
      var E = out.entries; E.__codec = out.codec;
      var codec = out.codec;
      var rep = { fitSheets: 0, parts: 0, ct: 0, ctrl: 0, renamed: 0, sp: 0, vmlShape: 0, vmlRels: 0 };

      // ── A) A4 一页宽：注入 <pageSetUpPr fitToPage="1"/>（真正的总开关）
      for (var k in E) {
        if (!/^xl\/worksheets\/sheet\d+\.xml$/.test(k)) continue;
        var s = await readEntry(E, k);
        if (s === null) continue;
        if (!/<pageSetUpPr\b[^>]*fitToPage="1"/.test(s)) {
          if (/<pageSetUpPr\b[^>]*\/>/.test(s)) {
            s = s.replace(/<pageSetUpPr\b[^>]*\/>/, function (mm) {
              return /fitToPage=/.test(mm) ? mm.replace(/fitToPage="[^"]*"/, 'fitToPage="1"') : mm.replace('/>', ' fitToPage="1"/>');
            });
          } else if (/<sheetPr\b[^>]*\/>/.test(s)) {
            /* 自闭合 <sheetPr/> → 展开后加 pageSetUpPr（此时无其他子元素，位置无争议） */
            s = s.replace(/<sheetPr\b([^>]*)\/>/, '<sheetPr$1><pageSetUpPr fitToPage="1"/></sheetPr>');
          } else if (/<sheetPr\b[^>]*>[\s\S]*?<\/sheetPr>/.test(s)) {
            /* ★ v1.9.59：已有子元素的 <sheetPr> —— 必须把 pageSetUpPr 插到【</sheetPr> 之前】。
               OOXML 的 CT_SheetPr 规定子元素顺序为：tabColor → outlinePr → pageSetUpPr → …
               原实现插在开标签之后（tabColor 之前）→ 顺序违规 → Excel 拒绝打开整个工作簿
               （Workbooks.Open 抛「Open 方法无效」，无修复提示）。
               真实案例：WELLFAST 托书 sheet4（Attachment 页）—— ExcelJS 输出的 sheetPr 为
                 <sheetPr><tabColor rgb="FF92D050"/></sheetPr>，被插成
                 <sheetPr><pageSetUpPr fitToPage="1"/><tabColor …/></sheetPr> → 整份文件打不开。 */
            s = s.replace(/(<sheetPr\b[^>]*>)([\s\S]*?)(<\/sheetPr>)/, function (mm, open, inner, close) {
              /* inner 里若已有 pageSetUpPr（不带 fitToPage=1）则改它；否则追加到 inner 末尾 */
              if (/<pageSetUpPr\b/.test(inner)) {
                return open + inner.replace(/<pageSetUpPr\b[^>]*\/>/, '<pageSetUpPr fitToPage="1"/>') + close;
              }
              return open + inner + '<pageSetUpPr fitToPage="1"/>' + close;
            });
          } else if (/<sheetPr\b[^>]*>/.test(s)) {
            /* 形如 <sheetPr …> 但无 </sheetPr>（异常模板）→ 保守处理 */
            s = s.replace(/(<sheetPr\b[^>]*>)/, '$1<pageSetUpPr fitToPage="1"/></sheetPr>');
          } else {
            s = s.replace(/(<worksheet\b[^>]*>)/, '$1<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
          }
        }
        if (/<pageSetup\b[^>]*\/>/.test(s)) {
          s = s.replace(/<pageSetup\b[^>]*\/>/, function (mm) {
            var r = mm;
            r = /fitToWidth=/.test(r) ? r.replace(/fitToWidth="[^"]*"/, 'fitToWidth="1"') : r.replace('/>', ' fitToWidth="1"/>');
            if (/fitToHeight=/.test(r)) r = r.replace(/fitToHeight="[^"]*"/, 'fitToHeight="0"');
            return r;
          });
        } else {
          /* ★ v1.9.80：CT_Worksheet 元素顺序规定 pageSetup 必须在 pageMargins 之后、
             且位于 headerFooter / rowBreaks / colBreaks / drawing / legacyDrawing / controls /
             tableParts / extLst 等之前。原实现直接插到 </worksheet> 前 → 含 drawing（如 CHR 的
             logo）或页眉页脚/控件的模板变成「…drawing, pageSetup」→ 顺序违规 → Excel 拒开
             （CHR 实证：模板修好后导出件仍 FAIL，zip_post 写出的 pageSetup 落在 drawing 之后）。
             改为插到首个「应排在 pageSetup 之后」的元素之前；无此类元素（如 CEVA 类）仍等价于末尾。 */
          var psTag = '<pageSetup fitToWidth="1" fitToHeight="0"/>';
          var afterPs = /<(?:headerFooter|rowBreaks|colBreaks|customProperties|cellWatches|ignoredErrors|smartTags|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b/;
          var psHit = afterPs.exec(s);
          if (psHit) s = s.slice(0, psHit.index) + psTag + s.slice(psHit.index);
          else s = s.replace(/(<\/worksheet>)/, psTag + '</worksheet>');
        }
        /* ★ v1.9.77：CT_SheetPr 子元素顺序归一化（tabColor → outlinePr → pageSetUpPr）。
           ExcelJS 输出会把 <pageSetUpPr> 写在 <outlinePr> 之前（华纳物流实证：
           <sheetPr><pageSetUpPr fitToPage="1"/><outlinePr .../></sheetPr> → Excel 拒开）。
           必须放在 fitToPage 注入分支之外——已有 fitToPage="1" 的输出才会走到这里。
           仅对 inner 完全由这三类自闭合元素组成的情况重排，其余保守不动，零回归。 */
        s = s.replace(/(<sheetPr\b[^>]*>)([\s\S]*?)(<\/sheetPr>)/, function (mm, open, inner, close) {
          var tags = inner.match(/<(?:tabColor|outlinePr|pageSetUpPr)\b[^>]*\/>/g) || [];
          if (tags.length < 2 || tags.join('') !== inner.replace(/>\s+</g, '><').trim()) return mm;
          var ord = { tabColor: 0, outlinePr: 1, pageSetUpPr: 2 };
          var sorted = tags.slice().sort(function (a, b) {
            return ord[(a.match(/^<([A-Za-z]+)/) || [])[1]] - ord[(b.match(/^<([A-Za-z]+)/) || [])[1]];
          });
          return sorted.join('') === tags.join('') ? mm : (open + sorted.join('') + close);
        });
        setText(E, k, s);
        rep.fitSheets++;
      }

      // ── B) ActiveX 复选框链注入（需源模板）
      if (srcBuffer) {
        var srcU8 = srcBuffer instanceof Uint8Array ? srcBuffer : new Uint8Array(srcBuffer);
        var srcEntries = (await unzip(srcU8)).entries;
        srcEntries.__codec = codec;

        // B1) 独立部件：activeX / ctrlProps
        for (var sn in srcEntries) {
          if (/^xl\/(activeX|ctrlProps)\//.test(sn)) {
            var b = await readEntryBytes(srcEntries, sn);
            if (b) { setBytes(E, sn, b); rep.parts++; }
          }
        }

        // B1.5) v1.7.1/v1.7.5 表单复选框自动勾选（按承运商映射表）：按用户选择把托书上的 ☐ 控件置为 Checked。
        //   映射表 = 各线上模板 ctrlProp 部件 ↔ VML 文字标签逐一锚点比对实证（FORTUNES 29/29、CEVA 13/46 可映射）。
        //   只勾选、从不取消 —— 模板默认勾选原样保留。
        var TICK_RULES_BY_CARRIER = {
          FORTUNES: {
            'ctrlProp1.xml':  function (d) { return String(d.entrustCustoms || '').trim() === '委托报关'; },
            'ctrlProp2.xml':  function (d) { return String(d.entrustCustoms || '').trim() === '自行报关'; },
            'ctrlProp3.xml':  function (d) { return String(d.customsType || '').indexOf('单证') >= 0; },
            'ctrlProp4.xml':  function (d) { return String(d.customsType || '').indexOf('买单') >= 0; },
            'ctrlProp5.xml':  function (d) { return String(d.customsDocStatus || '').trim() === '资料已齐'; },
            'ctrlProp6.xml':  function (d) { return String(d.customsDocStatus || '').trim() === '待补'; },
            'ctrlProp7.xml':  function (d) { return String(d.entrustPickup || '').trim() === '是'; },
            'ctrlProp8.xml':  function (d) { return String(d.entrustPickup || '').trim() === '否'; },
            'ctrlProp9.xml':  function (d) { return String(d.incoterms || '').trim().toUpperCase() === 'EXW'; },
            'ctrlProp10.xml': function (d) { return String(d.incoterms || '').trim().toUpperCase() === 'FOB'; },
            'ctrlProp11.xml': function (d) { return String(d.freightTerms || '').toUpperCase().indexOf('PREPAID') >= 0; },
            'ctrlProp12.xml': function (d) { return String(d.freightTerms || '').toUpperCase().indexOf('COLLECT') >= 0; },
            'ctrlProp14.xml': function (d) { var _b = String(d.blRequire || '').toUpperCase(); return _b.indexOf('分单') >= 0 || _b.indexOf('HAWB') >= 0; },
            'ctrlProp15.xml': function (d) { return String(d.showHs || '').trim() === '显示'; },
            'ctrlProp16.xml': function (d) { return String(d.showHs || '').trim() === '不显示'; },
            'ctrlProp17.xml': function (d) { return String(d.specialCargo == null ? '无' : d.specialCargo).trim() === '无' || String(d.specialCargo || '').trim() === ''; },
            'ctrlProp19.xml': function (d) { return String(d.specialCargo || '').trim() === '含电池'; },
            'ctrlProp22.xml': function (d) { return String(d.specialCargo || '').trim() === '磁性'; },
            'ctrlProp24.xml': function (d) { return String(d.docsAttach || '').indexOf('COMMERCIAL INVOICE') >= 0; },
            'ctrlProp25.xml': function (d) { return String(d.docsAttach || '').indexOf('PACKING LIST') >= 0; },
            'ctrlProp27.xml': function (d) { return String(d.docsAttach || '').indexOf('DECLARATION ELEMENTS') >= 0; },
            'ctrlProp28.xml': function (d) { return String(d.docsAttach || '').indexOf('POWER OF ATTORNEY') >= 0; },
            'ctrlProp29.xml': function (d) { return String(d.docsAttach || '').indexOf('MSDS') >= 0; }
          },
          // DETRANS：v1.9.41 恢复 SPECIAL HANDLING 区后的 3 个 ActiveX 复选框。
          //   实证：原始模板 sheet <controls> shapeId 1031/1032/1033 → rId3/rId4/rId5 → ctrlProp1/2/3，
          //   锚点行(from row, 0-based) 16/17/18 → 第 17/18/19 行，与单元格文字同行：
          //   I17「Without Battery」I18「Lithium ION ...」I19「Lithium METAL ...」。
          //   ★ 这 3 个框的 VML textbox 无自带文字（文字在单元格），故按锚点行 + 同行文字配对，不猜。
          DETRANS: {
            'ctrlProp1.xml': function (d) { return String(d.cargoBattery || '').indexOf('Without Battery') >= 0; },
            'ctrlProp2.xml': function (d) { return String(d.cargoBattery || '').indexOf('Lithium ION') >= 0; },
            'ctrlProp3.xml': function (d) { return String(d.cargoBattery || '').indexOf('Lithium METAL') >= 0; }
          },
          /* AWOT：v1.9.45 重建后恢复原模板 9 个 ActiveX 复选框。
             实证（原始 T28 直转件 controls + VML 锚点，行标签为权威）：
               ctrlProp6 = Check Box 50 → F14/F15（E15「Freight Charge」预付）
               ctrlProp7 = Check Box 51 → F18/F19（E19「FOB费用」预付）  ★不映射
               ctrlProp8 = Check Box 52 → G14/G15（E15「Freight Charge」到付）
               ctrlProp9 = Check Box 53 → G18/G19（E19「FOB费用」到付）  ★不映射
               ctrlProp1-5 → B39/C39「提货方式」区（自送货/委托提货/随车/联系人）—— VML 无自带文字，
               选项文字不唯一 → 不猜对应关系，保留控件由人工勾（红线 49）。
             按用户拍板：只勾第一组（Freight Charge 预付/到付），FOB 费用组留人工。 */
          AWOT: {
            'ctrlProp6.xml': function (d) { return String(d.freightTerms || '').toUpperCase().indexOf('PREPAID') >= 0; },
            'ctrlProp8.xml': function (d) { return String(d.freightTerms || '').toUpperCase().indexOf('COLLECT') >= 0; }
          },
          /* RSD：v1.9.57 重建后恢复原模板 12 个 ActiveX 复选框。
             实证（Excel COM + sheet <controls> 锚点 + VML 文字三重交叉，勿凭 shape 名猜——
             模板内 shape 名重复，如「Check Box 10」既出现在 D24 又出现在 M38）：
               ctrlProp1  shapeId 1026  锚点 C24（右）  VML 'No'   → 航司加签 No    ★不映射（人工）
               ctrlProp2  shapeId 1027  锚点 C24（左）  VML 'Yes'  → 航司加签 Yes   ★不映射（人工）
               ctrlProp3  shapeId 1028  锚点 E16        'To be prepaid 预付'   → 其他运费 预付
               ctrlProp4  shapeId 1029  锚点 E17        'To be collected 到付' → 其他运费 到付
               ctrlProp5  shapeId 1030  锚点 E13        'To be prepaid 预付'   → 空运费 预付
               ctrlProp6  shapeId 1031  锚点 E14        'To be collected 到付' → 空运费 到付
               ctrlProp7  shapeId 1032  锚点 B38        （无文字，同行 A39）→ Packing List 装箱单
               ctrlProp8  shapeId 1033  锚点 D38        （无文字，同行 D39）→ Commercial Invoice 发票
               ctrlProp9  shapeId 1034  锚点 I38        （无文字，同行 F39）→ Certificate of Origin 产地证
               ctrlProp10 shapeId 1035  锚点 L38        （无文字，同行 K39）→ Consular Invoice 领事证
               ctrlProp11 shapeId 1036  锚点 B39  '是'  → 委托报关「是」
               ctrlProp12 shapeId 1037  锚点 C40  '是'  → 委托提货「是」
             按用户拍板：空运费与「其他运费」两组同步同一 freightTerms；航司加签无数据源 → 保留人工勾（红线 49）。 */
          RSD: {
            'ctrlProp3.xml': function (d) { return String(d.freightTerms || '').toUpperCase().indexOf('PREPAID') >= 0; },
            'ctrlProp4.xml': function (d) { return String(d.freightTerms || '').toUpperCase().indexOf('COLLECT') >= 0; },
            'ctrlProp5.xml': function (d) { return String(d.freightTerms || '').toUpperCase().indexOf('PREPAID') >= 0; },
            'ctrlProp6.xml': function (d) { return String(d.freightTerms || '').toUpperCase().indexOf('COLLECT') >= 0; },
            'ctrlProp7.xml': function (d) { return String(d.docsAttach || '').indexOf('Packing List') >= 0; },
            'ctrlProp8.xml': function (d) { return String(d.docsAttach || '').indexOf('Commercial Invoice') >= 0; },
            'ctrlProp9.xml': function (d) { return String(d.docsAttach || '').indexOf('Certificate of Origin') >= 0; },
            'ctrlProp10.xml': function (d) { return String(d.docsAttach || '').indexOf('Consular Invoice') >= 0; },
            'ctrlProp11.xml': function (d) { return String(d.entrustCustoms || '') === '委托报关'; },
            'ctrlProp12.xml': function (d) { return String(d.entrustPickup || '') === '是'; }
          },
          // RHENUS：v1.7.7 新增。prop8/9/10=提单类型（COL House 正本/Surrendered 电放/Seaway Bill）；
          //   prop2-7=装运方式条（LCL/CY-CY/CFS-CY/CY-CFS/CY-FO/CFS-CFS）；prop14-16=Port to Port、prop17=Door to Door；
          //   prop1 空白选项、prop11-13 船公司（JRC/Herma/Other-TBA）无系统字段 → 不映射。
          RHENUS: {
            'ctrlProp2.xml':  function (d) { return String(d.serviceMode || '') === 'LCL'; },
            'ctrlProp3.xml':  function (d) { return String(d.serviceMode || '') === 'CY - CY'; },
            'ctrlProp4.xml':  function (d) { return String(d.serviceMode || '') === 'CFS - CY'; },
            'ctrlProp5.xml':  function (d) { return String(d.serviceMode || '') === 'CY - CFS'; },
            'ctrlProp6.xml':  function (d) { return String(d.serviceMode || '') === 'CY - FO'; },
            'ctrlProp7.xml':  function (d) { return String(d.serviceMode || '') === 'CFS - CFS'; },
            'ctrlProp8.xml':  function (d) { return String(d.blType || '') === '正本提单'; },
            'ctrlProp9.xml':  function (d) { return String(d.blType || '') === '电放提单'; },
            'ctrlProp10.xml': function (d) { return String(d.blType || '') === 'SEA WAYBILL'; },
            'ctrlProp14.xml': function (d) { return String(d.serviceScope || '') === 'Port to Port'; },
            'ctrlProp15.xml': function (d) { return String(d.serviceScope || '') === 'Port to Port'; },
            'ctrlProp16.xml': function (d) { return String(d.serviceScope || '') === 'Port to Port'; },
            'ctrlProp17.xml': function (d) { return String(d.serviceScope || '') === 'Door to Door'; }
          },
          // CEVA：v1.7.5 新增。随附单证区 prop1-6/17 + Payment Type 预付/到付两组 prop7/8、prop12/13。
          //   prop9/14 第三方、prop22/23 付款买单/账期、r25-26 提货/出口报关/保险、r14/r30-34/r60 无数据字段 → 不映射。
          CEVA: {
            'ctrlProp1.xml':  function (d) { return String(d.docsAttachCeva || '').indexOf('箱单') >= 0; },
            'ctrlProp2.xml':  function (d) { return String(d.docsAttachCeva || '').indexOf('发票') >= 0; },
            'ctrlProp3.xml':  function (d) { return String(d.docsAttachCeva || '').indexOf('产地证') >= 0; },
            'ctrlProp4.xml':  function (d) { return String(d.docsAttachCeva || '').indexOf('出口许可证') >= 0; },
            'ctrlProp5.xml':  function (d) { return String(d.docsAttachCeva || '').indexOf('危险品声明') >= 0; },
            'ctrlProp6.xml':  function (d) { return String(d.docsAttachCeva || '').indexOf('其他') >= 0; },
            'ctrlProp17.xml': function (d) { return String(d.docsAttachCeva || '').indexOf('进口许可证') >= 0; },
            'ctrlProp7.xml':  function (d) { return String(d.freightTerms || '').toUpperCase().indexOf('PREPAID') >= 0; },
            'ctrlProp8.xml':  function (d) { return String(d.freightTerms || '').toUpperCase().indexOf('COLLECT') >= 0; },
            'ctrlProp12.xml': function (d) { return String(d.freightTerms || '').toUpperCase().indexOf('PREPAID') >= 0; },
            'ctrlProp13.xml': function (d) { return String(d.freightTerms || '').toUpperCase().indexOf('COLLECT') >= 0; }
          },
          /* RXO：v1.9.26 新增。RXO 模板带 18 个 ActiveX 复选框（ctrlProp1-18），
             位置由 VML anchor 实证（rxo_ctrl_map.py）：
               ctrlProp1=E24  ctrlProp2/3/5/6=F24（INCOTERMS 6 选项区）
               ctrlProp4=E24（运费支付地第 2 个）  ctrlProp7=B44 ctrlProp8=C44（含原木/不含原木）
               ctrlProp9=B46（有报关资料）ctrlProp10=C45（不含电池）
               ctrlProp11/12=B43/C43（运输条款）ctrlProp13=C25（Origin）ctrlProp14=D25（Destination）
               ctrlProp15/16=F25/G25（RMB 发票 YES/NO）ctrlProp17/18=F26/G26（付款币种 USD/RMB）
             ★ 只映射「语义确定」的框；INCOTERMS 6 选项与运费支付地的选项文字不在模板内
               （原件里该区域无选项文字），无依据不猜 → 不映射，由人工勾。 */
          RXO: {
            /* v1.9.30 语义校正（★ 权威依据 = VML shape 的 textbox 文字，不是位置猜测）：
               逐个读出 19 个控件自带文字 → 1031='含电池' 1032='不含电池' 1033='有资料' 1034='没有资料'
                                       1035='含原木' 1036='不含原木' 1037/1038/1039/1040/1041/1042 无字（文字在单元格）
                                       1025='DDP' 1026='DAP' 1027='CNF' 1028='FOB' 1029='FCA' 1030='EXW' 1043='CIF'
               ★ v1.9.26 曾把 ctrlProp7/8 当成「含原木/不含原木」、ctrlProp10 当成「不含电池」、
                 ctrlProp11/12 当成「运费支付地预付/到付」—— 全部错位，v1.9.30 按 VML 文字校正。
               ★ 运费支付地（模板有标签 C24）**没有复选框** → 不再映射（其选项载体确实不存在）。 */
            'ctrlProp7.xml':  function (d) { return String(d.hasBattery || '').trim() === '是'; },
            'ctrlProp8.xml':  function (d) { return String(d.hasBattery || '').trim() === '否'; },
            'ctrlProp9.xml':  function (d) { return String(d.hasCustomsDocs || '').trim() === '有'; },
            'ctrlProp10.xml': function (d) { return String(d.hasCustomsDocs || '').trim() === '无'; },
            'ctrlProp11.xml': function (d) { return String(d.hasWoodPack || '').trim() === '是'; },
            'ctrlProp12.xml': function (d) { return String(d.hasWoodPack || '').trim() === '否'; },
            'ctrlProp13.xml': function (d) { return String(d.pol || '').trim() !== ''; },
            'ctrlProp14.xml': function (d) { return String(d.pod || '').trim() !== ''; },
            'ctrlProp17.xml': function (d) { return String(d.currencyPay || '').trim() === 'USD'; },
            'ctrlProp18.xml': function (d) { return String(d.currencyPay || '').trim() === 'RMB'; },
            'ctrlProp15.xml': function (d) { return String(d.rmbTaxInvoice || '').trim() === 'YES'; },
            'ctrlProp16.xml': function (d) { return String(d.rmbTaxInvoice || '').trim() === 'NO'; },
            /* v1.9.30：CIF 框为 v1.9.30 新增的 19 号控件（模板 zip 层新建，VML 自带文字 'CIF'，
               锚点 G24 上排第4列，紧邻 CNF）。 */
            'ctrlProp19.xml': function (d) { var _c19 = String(d.incoterms || '').toUpperCase(); return _c19 === 'CIF' || _c19.indexOf('C&I') >= 0; },
            /* INCOTERMS 6 选项（上排 DDP/DAP/CNF，下排 FOB/FCA/EXW）*/
            'ctrlProp1.xml':  function (d) { return String(d.incoterms || '').toUpperCase().indexOf('DDP') >= 0; },
            'ctrlProp2.xml':  function (d) { return String(d.incoterms || '').toUpperCase().indexOf('DAP') >= 0; },
            /* ★ 第3个选项经 VML textbox 逐字确认是「CNF」= C&F（Cost and Freight 不含保险），
               与系统候选里的 CFR（Cost and Freight）语义等同 → 只有 CFR 才勾；CIF 含保险另走 ctrlProp19。 */
            'ctrlProp3.xml':  function (d) { var _c3 = String(d.incoterms || '').toUpperCase(); return _c3 === 'CFR' || _c3.indexOf('CNF') >= 0 || _c3.indexOf('C&F') >= 0 || _c3.indexOf('C+F') >= 0; },
            'ctrlProp4.xml':  function (d) { return String(d.incoterms || '').toUpperCase().indexOf('FOB') >= 0; },
            'ctrlProp5.xml':  function (d) { return String(d.incoterms || '').toUpperCase().indexOf('FCA') >= 0; },
            'ctrlProp6.xml':  function (d) { return String(d.incoterms || '').toUpperCase().indexOf('EXW') >= 0; }
          }
        };
        var _carrierKey = String((ctrlData && ctrlData.carrier) || '').trim().toUpperCase();
        var TICK_RULES = TICK_RULES_BY_CARRIER[_carrierKey] || null;
        if (TICK_RULES) {
          var tickedProps = [];
          for (var pn in TICK_RULES) {
            var _tp = 'xl/ctrlProps/' + pn;
            if (!E[_tp]) continue;
            try {
              if (TICK_RULES[pn](ctrlData)) {
                var _px = await readEntry(E, _tp);
                if (_px) {
                  // v1.9.57：勾选态写 ctrlProps 层 —— Excel 【渲染】只认 formControlPr 的 checked
                  //   （实测：VML 的 <x:Checked> 写对了，渲染仍全部未勾）；Excel 自存的未勾框即
                  //   「无 checked 属性」，而 checked="Unchecked" 会让 Excel 拒绝打开 → 未命中一律【删除】该属性。
                  if (_px.indexOf('checked=') >= 0) {
                    setText(E, _tp, _px.replace(/\s*checked="[^"]*"/, ''));
                  }
                  setText(E, _tp, (await readEntry(E, _tp)).replace(/(<formControlPr[^>]*xmlns="[^"]*")/, '$1 checked="Checked"'));
                }
                tickedProps.push(pn);
                rep.ticked = (rep.ticked || 0) + 1;
              }
            } catch (eTk) {}
          }
        }

        /* v1.9.57：未命中的控件 → 【删除】checked 属性（Excel 原生的「未勾」表达）。
           注意不能写 checked="Unchecked"：Excel 会直接拒绝打开该工作簿（实测 Workbooks.Open 抛
           「Open 方法无效」）；Excel 自存的未勾复选框即无 checked 属性。 */
        try {
          for (var _pn3 in E) {
            if (!/^xl\/ctrlProps\/ctrlProp\d+\.xml$/.test(_pn3)) continue;
            var _hit3 = false;
            for (var _ti3 = 0; _ti3 < tickedProps.length; _ti3++) {
              if (_pn3.slice(_pn3.lastIndexOf('/') + 1) === tickedProps[_ti3]) { _hit3 = true; break; }
            }
            if (_hit3) continue;
            var _pu3 = await readEntry(E, _pn3);
            if (_pu3 && _pu3.indexOf('checked=') >= 0) {
              setText(E, _pn3, _pu3.replace(/\s*checked="[^"]*"/, ''));
              rep.unticked = (rep.unticked || 0) + 1;
            }
          }
        } catch (eUn3) {}

        // B2) [Content_Types].xml 补 activeX/ctrlProp Override
        try {
          var ctS = await readEntry(srcEntries, '[Content_Types].xml');
          var ctO = await readEntry(E, '[Content_Types].xml');
          if (ctS && ctO) {
            var ovs = ctS.match(/<Override[^>]*(activeX|ctrlProp)[^>]*\/>/g) || [];
            if (ovs.length && !/activeX/i.test(ctO)) {
              setText(E, '[Content_Types].xml', ctO.replace('</Types>', ovs.join('') + '</Types>'));
              rep.ct = ovs.length;
            }
          }
        } catch (eCT) {}

        // B2.5) v1.7.1：ExcelJS 会整体丢弃 VML 部件（复选框的视觉形状层）——若输出无任何 vmlDrawing
        //   而源模板有，则整部件搬运 + 补 legacyDrawing 引用 + sheet 关系 + Content_Types。
        //   缺 VML 时控件只剩 <controls> 定义（无形状），Excel/WPS/预览器里复选框不可见（v1.6.22 起的隐性缺陷）。
        try {
          var hasVmlOut = false;
          for (var vv1 in E) if (/^xl\/drawings\/vmlDrawing\d+\.vml$/.test(vv1)) { hasVmlOut = true; break; }
          if (!hasVmlOut && srcEntries) {
            var srcVml = [];
            for (var vv2 in srcEntries) if (/^xl\/drawings\/vmlDrawing\d+\.vml$/.test(vv2)) srcVml.push(vv2);
            srcVml.sort();
            var osV = await sheetOrder(srcEntries), ooV = await sheetOrder(E);
            for (var vi2 = 0; vi2 < srcVml.length && vi2 < Math.min(osV.length, ooV.length); vi2++) {
              var vb2 = await readEntryBytes(srcEntries, srcVml[vi2]);
              if (!vb2) continue;
              var outVml = 'xl/drawings/vmlDrawing' + (vi2 + 1) + '.vml';
              setBytes(E, outVml, vb2); rep.vmlParts = (rep.vmlParts || 0) + 1;
              var oPathV = ooV[vi2].path;
              var oXmlV = await readEntry(E, oPathV);
              var oRelP = oPathV.replace(/([^/]+)$/, '_rels/$1.rels');
              var rOv = await readEntry(E, oRelP);
              if (rOv === null) rOv = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
              if (/<legacyDrawing /.test(oXmlV)) continue;
              var nidV = 'rId' + (maxRid(rOv) + 1);
              var newRelV = '<Relationship Id="' + nidV + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing' + (vi2 + 1) + '.vml"/>';
              setText(E, oRelP, rOv.replace('</Relationships>', newRelV + '</Relationships>'));
              var o2V;
              if (/<drawing [^>]*\/>/.test(oXmlV)) o2V = oXmlV.replace(/(<drawing [^>]*\/>)/, '$1<legacyDrawing r:id="' + nidV + '"/>');
              else o2V = oXmlV.replace('</worksheet>', '<legacyDrawing r:id="' + nidV + '"/></worksheet>');
              setText(E, oPathV, o2V);
            }
            // Content_Types：确保有 vml 的 Default 声明
            var ctV = await readEntry(E, '[Content_Types].xml');
            if (ctV && ctV.toLowerCase().indexOf('extension="vml"') < 0) {
              setText(E, '[Content_Types].xml', ctV.replace('</Types>', '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/></Types>'));
            }
          }
        } catch (eVM) {}

        // B2.6) v1.7.3 勾选状态双写：VML ClientData 有独立于 ctrlProps 的勾选状态，
        //   部分查看器（WPS/在线预览）只认 VML 层 —— 按「控件锚点 ↔ VML x:Anchor」配对同步写入。
        //   锚点换算：VML 偏移单位 = px（EMU/9525），行/列号一致即配对（±2px 容差）。
        if (tickedProps && tickedProps.length) {
          try {
            var _srcSheet = await readEntry(srcEntries, 'xl/worksheets/sheet1.xml');
            var _srcRels = await readEntry(srcEntries, 'xl/worksheets/_rels/sheet1.xml.rels');
            var _relM = {};
            (_srcRels.match(/<Relationship[^>]*\/>/g) || []).forEach(function (r) {
              _relM[(r.match(/Id="(rId\d+)"/) || [])[1]] = (r.match(/Target="([^"]+)"/) || [])[1];
            });
            var _anchorByProp = {};
            (_srcSheet.match(/<control\b[^>]+><controlPr[^>]*><anchor[^>]*><from><xdr:col>(\d+)<\/xdr:col><xdr:colOff>(\d+)<\/xdr:colOff><xdr:row>(\d+)<\/xdr:row><xdr:rowOff>(\d+)<\/xdr:rowOff>/g) || []).forEach(function (blk) {
              var _rid = (blk.match(/r:id="(rId\d+)"/) || [])[1];
              var _c = parseInt((blk.match(/<xdr:col>(\d+)</) || [])[1], 10);
              var _co = parseInt((blk.match(/<xdr:colOff>(\d+)</) || [])[1], 10);
              var _r = parseInt((blk.match(/<xdr:row>(\d+)</) || [])[1], 10);
              var _ro = parseInt((blk.match(/<xdr:rowOff>(\d+)</) || [])[1], 10);
              var _tg = (_relM[_rid] || '').split('/').pop();
              if (_tg) _anchorByProp[_tg] = { c: _c, co: Math.round(_co / 9525), r: _r, ro: Math.round(_ro / 9525) };
            });
            /* v1.9.57：预建【控件顺序索引】——源 sheet <controls> 顺序 ↔ rels 的 ctrlProp 名 ↔ VML Checkbox 形状顺序 */
            var _ctlPropOrder = [];
            try {
              var _so = _srcSheet.match(/<control\b[^>]+r:id="(rId\d+)"[^>]*>/g) || [];
              for (var _soi = 0; _soi < _so.length; _soi++) {
                var _srid = (_so[_soi].match(/r:id="(rId\d+)"/) || [])[1];
                var _stg = (_relM[_srid] || '').split('/').pop();
                if (_stg) _ctlPropOrder.push(_stg);
              }
            } catch (eOrd) {}
            var _cbShapeOrder = [];
            var _propsByRC = {}, _shapesByRC = {};
            for (var _pk in _anchorByProp) {
              var _pa = _anchorByProp[_pk];
              var _g = _pa.r + ',' + _pa.c;
              (_propsByRC[_g] = _propsByRC[_g] || []).push({ prop: _pk, co: _pa.co, ord: 0, hit: false, used: false });
            }
            for (var _gk in _propsByRC) {
              _propsByRC[_gk].sort(function (x, y) { return x.co - y.co; });
              for (var _gi = 0; _gi < _propsByRC[_gk].length; _gi++) _propsByRC[_gk][_gi].ord = _gi;
            }
            for (var _tk in tickedProps) {
              var _ta = _anchorByProp[tickedProps[_tk]];
              if (!_ta) continue;
              var _tg2 = _ta.r + ',' + _ta.c;
              for (var _gi2 = 0; _gi2 < (_propsByRC[_tg2] || []).length; _gi2++) {
                if (_propsByRC[_tg2][_gi2].prop === tickedProps[_tk]) _propsByRC[_tg2][_gi2].hit = true;
              }
            }
            for (var vv3 in E) {
              if (!/^xl\/drawings\/vmlDrawing\d+\.vml$/.test(vv3)) continue;
              var _vx = await readEntry(E, vv3);
              if (!_vx) continue;
              var _vmod = false;
              var _shapes = _vx.match(/<v:shape[^>]*>[\s\S]*?<\/v:shape>/g) || [];
              for (var si3 = 0; si3 < _shapes.length; si3++) {
                var _sh = _shapes[si3];
                var _cd = _sh.match(/<x:ClientData ObjectType="Checkbox">([\s\S]*?)<\/x:ClientData>/);
                if (!_cd) continue;
                var _an = (_cd[1].match(/<x:Anchor>([^<]+)<\/x:Anchor>/) || [])[1];
                if (!_an) continue;
                var _p = _an.split(',').map(function (x) { return parseInt(x, 10); });
                _cbShapeOrder.push(si3);
                var _gsh = _p[2] + ',' + _p[0];
                (_shapesByRC[_gsh] = _shapesByRC[_gsh] || []).push({ idx: si3, co: _p[1], ord: 0 });
                if (_shapesByRC[_gsh].length > 1) {
                  _shapesByRC[_gsh].sort(function (x, y) { return x.co - y.co; });
                  for (var _oi = 0; _oi < _shapesByRC[_gsh].length; _oi++) _shapesByRC[_gsh][_oi].ord = _oi;
                }
                var _hit = null;
                for (var tp2 = 0; tp2 < tickedProps.length; tp2++) {
                  var _a2 = _anchorByProp[tickedProps[tp2]];
                  if (_a2 && _a2.r === _p[2] && _a2.c === _p[0] && Math.abs(_a2.co - _p[1]) <= 2 && Math.abs(_a2.ro - _p[3]) <= 2) { _hit = tickedProps[tp2]; break; }
                }
                /* v1.9.57：精确配对失败时按「控件顺序索引」兜底 ——
                   controlPr 锚点（EMU 相对格偏移）与 VML x:Anchor（像素偏移）并非同一坐标源，
                   带文字的控件两者可差数十像素（RSD 的 D24 Yes/No 实测差 44px）→ 精确匹配全部落空。
                   兜底：源模板 sheet <controls> 的出现顺序 ↔ rels 的 ctrlProp 顺序 ↔ VML Checkbox 形状顺序
                   三者一致（实测 RSD 12 个完全同序），按索引配对；数量不等时不做索引兜底。 */
                if (!_hit) {
                  var _grp = _p[2] + ',' + _p[0];
                  var _cands = _propsByRC[_grp] || [];
                  var _sib = (_shapesByRC[_grp] || []).filter(function (x) { return x.idx === si3; });
                  if (_cands.length && _sib.length) {
                    var _sibSorted = _shapesByRC[_grp].slice().sort(function (x, y) { return x.co - y.co; });
                    var _sOrd = -1;
                    for (var _q1 = 0; _q1 < _sibSorted.length; _q1++) if (_sibSorted[_q1].idx === si3) { _sOrd = _q1; break; }
                    var _pOrd = -1;
                    for (var _q2 = 0; _q2 < _cands.length; _q2++) if (_cands[_q2].ord === _sOrd) { _pOrd = _q2; break; }
                    if (_pOrd >= 0 && _cands[_pOrd].hit) { _hit = _cands[_pOrd].prop; }
                  }
                }
                if (_hit && !/<x:Checked>1<\/x:Checked>/.test(_cd[1])) {
                  // v1.9.57：命中 → 把【原位】<x:Checked>0</x:Checked> 改为 1；
                  //   若模板未带该元素则不插入 —— 往 <x:ClientData> 开头插入 <x:Checked> 会破坏
                  //   ClientData 子元素顺序，Excel 直接拒开文件（实测）。
                  var _newSh = _sh;
                  if (/<x:Checked>0<\/x:Checked>/.test(_newSh)) {
                    _newSh = _newSh.replace(/<x:Checked>0<\/x:Checked>/, '<x:Checked>1</x:Checked>');
                  }
                  if (_newSh !== _sh) {
                    _vx = _vx.split(_sh).join(_newSh);
                    _vmod = true;
                    rep.vmlTicked = (rep.vmlTicked || 0) + 1;
                  }
                }
              }
              if (_vmod) setText(E, vv3, _vx);
            }
          } catch (eVT) {}
        }

        // B3) 按 sheet 顺序映射，注入 <controls> + rels
        var os = await sheetOrder(srcEntries), oo = await sheetOrder(E);
        for (var si = 0; si < Math.min(os.length, oo.length); si++) {
          var sPath = os[si].path, oPath = oo[si].path;
          if (!E[oPath]) continue;
          var sXml = await readEntry(srcEntries, sPath);
          var oXml = await readEntry(E, oPath);
          if (!sXml || !oXml) continue;
          if (/<controls>/.test(oXml)) continue;              // 已有 → 不重复注入
          /* ★ v1.9.59：<controls> 必须连同【外层 mc:AlternateContent 包装】一起搬。
             源模板（Excel 亲产）的结构是双层嵌套：
               <mc:AlternateContent><mc:Choice Requires="x14">
                 <controls>
                   <mc:AlternateContent><mc:Choice Requires="x14"><control .../></mc:Choice></mc:AlternateContent>
                 </controls>
               </mc:Choice></mc:AlternateContent>
             即 <controls> 本身是 mc:AlternateContent 的子元素 —— CT_Worksheet 里 controls 组的
             声明方式就是「mc:AlternateContent 包装的 controls」。
             若只搬内层 <controls>…</controls>，它会直接挂在 <worksheet> 下 →
             违反 schema → Excel 拒绝打开（Workbooks.Open 抛「Open 方法无效」，无修复提示）。
             真实案例：WELLFAST 托书（2 个 ActiveX Button 宏按钮）。
             修法：优先整体搬「外层 AlternateContent + 内层 controls」；找不到外层时才退回内层。 */
          var ctlM = null;
          var ctlOuter = sXml.match(/<mc:AlternateContent[^>]*>\s*<mc:Choice[^>]*>\s*(<controls>[\s\S]*?<\/controls>)\s*<\/mc:Choice>\s*<\/mc:AlternateContent>/);
          if (ctlOuter) {
            ctlM = [ctlOuter[0]];
          } else {
            ctlM = sXml.match(/<controls>[\s\S]*?<\/controls>/);
          }
          if (!ctlM) continue;

          var sRelPath = sPath.replace(/([^/]+)$/, '_rels/$1.rels');
          var oRelPath = oPath.replace(/([^/]+)$/, '_rels/$1.rels');
          var rS = await readEntry(srcEntries, sRelPath);
          if (rS === null) continue;
          var rO = await readEntry(E, oRelPath);
          if (rO === null) rO = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

          /* 搬 control/ctrlProp 关系；★ v1.9.79 RHENUS 实证：<controlPr r:id> 还引用 media/imageN.emf
             （控件外观图，原件 sheet rels 有 17 条 image 关系），漏搬 → rId 被重编给 ctrlProp/activeX
             → controlPr 指向错误类型部件或悬空 → Excel 拒开。image 关系必须一并搬并参与 r:id 重映射 */
          var ctlRels = (rS.match(/<Relationship[^>]*\/>/g) || []).filter(function (r) {
            return /relationships\/(control|ctrlProp)"/.test(r) || (/relationships\/image"/.test(r) && /Target="\.\.\/media\//.test(r));
          });
          if (!ctlRels.length) continue;

          var next = maxRid(rO) + 1, map = {}, newRels = [];
          ctlRels.forEach(function (r) {
            var oldId = (r.match(/Id="(rId\d+)"/) || [])[1];
            if (!oldId) return;
            var newId = 'rId' + (next++);
            map[oldId] = newId;
            newRels.push(r.replace(/Id="rId\d+"/, 'Id="' + newId + '"'));
          });
          rep.renamed += newRels.length;

          // <controls> 块里的 r:id 同步改写
          /* ★ v1.9.46 修 BUG：原实现用「串行 split/join 逐个 replace」改 r:id，
             当新分配的 rId 与「后续待替换的旧 rId」重名时会被二次改写 → 级联污染。
             真实案例（RXO 19 个 ActiveX 复选框）：
               源 rels 顺序 rId9,rId8,rId7,rId6,rId5,rId4,rId21,rId20… → 新分配 rId5,rId6,rId7,rId8,rId9,rId10,rId11,rId12…
               串行 replace 后 19 个 control 的 r:id 出现 8 个重复（rId22×2 / rId9×2 / rId8×2 / rId21×2 / rId20×2 / rId19×2 / rId18×2 / rId17×2），
               19 个控件只剩 11 个指向唯一 ctrlProp → Excel 直接拒绝打开该文件（Workbooks.Open 抛"Open 方法无效"）。
             修法：单次遍历 + 占位符，一次性完成映射，杜绝二次改写。 */
          var newCtl = ctlM[0];
          /* 第一遍：只把 r:id 的「值」换成占位符（保留 r:id=" 前缀本身），
             否则第二遍回填时会把前缀重复拼成 r:id="r:id="rId10"" 这种坏 XML。 */
          newCtl = newCtl.replace(/(r:id=")(rId\d+)(")/g, function (mm, pre, oldRef, post) {
            if (!map[oldRef]) return mm;
            return pre + '__CtlRid' + oldRef + '__' + post;
          });
          /* 第二遍：占位符 → 真实新 rId */
          newCtl = newCtl.replace(/__CtlRid(rId\d+)__/g, function (mm, oldRef) {
            return (map[oldRef] || oldRef);
          });
          rep.ctrl += (newCtl.match(/<control\b/g) || []).length;

          /* ★ v1.9.59：注入位置必须符合 OOXML schema 的顶层元素顺序 ——
             CT_Worksheet 规定：... pageSetup, headerFooter, rowBreaks, colBreaks,
             customProperties, cellWatches, ignoredErrors, smartTags, drawing,
             legacyDrawing, legacyDrawingHF, drawingHF, picture, oleObjects,
             controls, webPublishItems, tableParts, extLst。
             即 drawing → legacyDrawing → controls（controls 在最后）。
             ExcelJS 输出的顺序是 legacyDrawing → controls（drawing 被它丢弃），
             我的 B4.5 段又把 <drawing> 追加到了 </worksheet> 之前（即排在 controls 之后）→
             顺序变成 legacyDrawing, controls, drawing —— 违反 schema →
             Excel 直接拒绝打开（Workbooks.Open 抛「Open 方法无效」，无修复提示）。
             修法：注入完成后统一重排这三个元素的相对位置（drawing → legacyDrawing → controls）。 */
          var oOut = /<legacyDrawing [^>]*\/>/.test(oXml)
            ? oXml.replace(/(<legacyDrawing [^>]*\/>)/, '$1' + newCtl)
            : oXml.replace('</worksheet>', newCtl + '</worksheet>');

          /* ★ v1.9.46 修 BUG3：worksheet 根元素缺命名空间声明 → Excel 拒绝打开。
             ExcelJS 输出的 <worksheet> 只声明了 xmlns / xmlns:r / xmlns:mc / xmlns:x14ac，
             而搬进来的 <controls> 里每个控件都是
               <mc:AlternateContent><mc:Choice Requires="x14"><control ...>
               —— Requires="x14" 引用的前缀在根元素上未定义（ExcelJS 从没见过 ActiveX 控件），
               XML 层面即「未声明前缀」→ Excel 解析 sheet1.xml 直接失败（Workbooks.Open 抛
               "Open 方法无效"，且不会提示修复）。
             同理 <controlPr> 内的锚点用 <xdr:col>/<xdr:row>，也需要 xmlns:xdr。
             修法：注入 controls 前，检查根元素声明，缺则补上（不改其他内容）。 */
          oOut = oOut.replace(/<worksheet\b([^>]*)>/, function (whole, attrs) {
            var a = attrs;
            if (!/xmlns:x14=/.test(a)) {
              a += ' xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"';
            }
            if (!/xmlns:xdr=/.test(a)) {
              a += ' xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"';
            }
            return '<worksheet' + a + '>';
          });
          setText(E, oPath, oOut);
          setText(E, oRelPath, rO.replace('</Relationships>', newRels.join('') + '</Relationships>'));
        }

        // B4) drawing：整块搬运控件（mc:AlternateContent / twoCellAnchor）
        var drawingNames = [];
        for (var dn in srcEntries) if (/^xl\/drawings\/drawing\d+\.xml$/.test(dn)) drawingNames.push(dn);
        // 输出 drawing 名称可能不同 —— 按顺序配对
        var outDrawings = [];
        for (var on2 in E) if (/^xl\/drawings\/drawing\d+\.xml$/.test(on2)) outDrawings.push(on2);
        outDrawings.sort();
        for (var di = 0; di < drawingNames.length; di++) {
          var dSrc = await readEntry(srcEntries, drawingNames[di]);
          if (!dSrc) continue;
          var ex = extractControlBlocks(dSrc);
          if (!ex.blocks.length) continue;
          var dTarget = E[drawingNames[di]] ? drawingNames[di] : outDrawings[0];
          if (!dTarget) continue;
          var dOut = await readEntry(E, dTarget);
          if (dOut === null) continue;
          if (/<xdr:sp[\s>]/.test(dOut)) continue;   // 已有控件 → 跳过
          /* ★ v1.9.46：drawing 里的 <a14:compatExt spid> 保持源模板原值不动
             （它必须与 VML 里控件 shape 的 o:spid 一致；控件链一个字节都不改）。 */
          setText(E, dTarget, dOut.replace('</xdr:wsDr>', ex.blocks.join('') + '</xdr:wsDr>'));
          rep.sp += ex.blocks.length;
        }

        /* B4.5) v1.9.59：补搬「源模板有、输出缺失」的 drawing 部件。
           背景：ExcelJS 读模板时会整体丢弃 xl/drawings/drawing*.xml（ActiveX 按钮的宿主图形），
           而 B4 段只做「往已存在的 drawing 里追加控件块」—— 输出根本没有 drawing 时整段空转，
           结果：模板里的 ActiveX 按钮（ctrlProps + VML 都在、但宿主 drawing 没了）→ 按钮不可用。
           本段：输出缺 drawing 而源有 → 整部件搬运 + 补 sheet 的 <drawing r:id> 引用 + 补 rels + 补 CT Override。
           仅搬运 drawing 本体（控件链的 spid 与 VML o:spid 保持源样，不做任何改写）。

           ★ 关键：源与输出的 sheet 文件名【不对应】—— ExcelJS 按 sheetId 命名输出
             （源 sheet1/sheet2/sheet3 → 输出 sheet1/sheet4/sheet10，WELLFAST 即如此）。
             故 sheet 归属必须按【workbook 中 <sheet> 的出现顺序】建立映射，
             不能按文件名匹配（按文件名会漏掉 sheet2→sheet4，导致 drawing2 悬空 → Excel 拒开文件）。 */
        var _sheetOrder = [];
        try {
          var _wbTxt = await readEntry(E, 'xl/workbook.xml');
          if (_wbTxt) {
            var _wbRels = await readEntry(E, 'xl/_rels/workbook.xml.rels');
            var _rid2tgt = {};
            if (_wbRels) (_wbRels.match(/<Relationship[^>]*\/>/g) || []).forEach(function (rr) {
              var im = rr.match(/Id="([^"]+)"/), tm = rr.match(/Target="([^"]+)"/);
              if (im && tm) _rid2tgt[im[1]] = tm[1].replace(/^\/?worksheets\//, '');
            });
            (_wbTxt.match(/<sheet [^>]*\/>/g) || []).forEach(function (sh) {
              var rid = (sh.match(/r:id="([^"]+)"/) || [])[1];
              var tgt = rid ? _rid2tgt[rid] : '';
              if (tgt) _sheetOrder.push('xl/worksheets/' + tgt);
            });
          }
        } catch (eSO) {}
        // 源侧同样按 <sheet> 顺序取 sheetId → 文件名
        var _srcSheetOrder = [];
        try {
          var _swb = await readEntry(srcEntries, 'xl/workbook.xml');
          if (_swb) {
            var _swbRels = await readEntry(srcEntries, 'xl/_rels/workbook.xml.rels');
            var _srid2tgt = {};
            if (_swbRels) (_swbRels.match(/<Relationship[^>]*\/>/g) || []).forEach(function (rr) {
              var im = rr.match(/Id="([^"]+)"/), tm = rr.match(/Target="([^"]+)"/);
              if (im && tm) _srid2tgt[im[1]] = tm[1].replace(/^\/?worksheets\//, '');
            });
            (_swb.match(/<sheet [^>]*\/>/g) || []).forEach(function (sh) {
              var rid = (sh.match(/r:id="([^"]+)"/) || [])[1];
              var tgt = rid ? _srid2tgt[rid] : '';
              if (tgt) _srcSheetOrder.push('xl/worksheets/' + tgt);
            });
          }
        } catch (eSSO) {}

        var outDrawingSet = {};
        for (var od3 in E) if (/^xl\/drawings\/drawing\d+\.xml$/.test(od3)) outDrawingSet[od3] = true;
        var srcDrawingList = [];
        for (var sd3 in srcEntries) if (/^xl\/drawings\/drawing\d+\.xml$/.test(sd3)) srcDrawingList.push(sd3);
        srcDrawingList.sort();
        for (var sdi = 0; sdi < srcDrawingList.length; sdi++) {
          var sdPath = srcDrawingList[sdi];
          if (outDrawingSet[sdPath]) continue;
          // 该 drawing 所属的源 sheet（按源 sheet rels 里的 Target 判定）
          var ownerIdx = -1, ownerSheet = null, ownerRels = null;
          for (var ssi = 0; ssi < _srcSheetOrder.length; ssi++) {
            var rp = _srcSheetOrder[ssi].replace(/([^/]+)$/, '_rels/$1.rels');
            if (!srcEntries[rp]) continue;
            var rTxt = await readEntry(srcEntries, rp);
            if (!rTxt) continue;
            if (rTxt.indexOf('../drawings/' + sdPath.split('/').pop()) >= 0) { ownerIdx = ssi; ownerSheet = _srcSheetOrder[ssi]; ownerRels = rp; break; }
          }
          if (!ownerSheet) continue;
          var sdBytes = await readEntryBytes(srcEntries, sdPath);
          if (!sdBytes) continue;
          setBytes(E, sdPath, sdBytes);
          rep.parts++;
          // 输出侧：按【顺序索引】对应（★ 不能按文件名）
          var outSheet = (ownerIdx >= 0 && _sheetOrder[ownerIdx]) ? _sheetOrder[ownerIdx] : null;
          if (!outSheet || !E[outSheet]) continue;
          var outRels = outSheet.replace(/([^/]+)$/, '_rels/$1.rels');
          var orTxt = await readEntry(E, outRels);
          if (orTxt === null || orTxt === undefined) continue;
          var dFile = sdPath.split('/').pop();
          if (orTxt.indexOf('../drawings/' + dFile) < 0) {
            var newRid = 'rId' + (maxRid(orTxt) + 1);
            setText(E, outRels, orTxt.replace('</Relationships>',
              '<Relationship Id="' + newRid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/' + dFile + '"/></Relationships>'));
            var sTxt = await readEntry(E, outSheet);
            if (sTxt && !/<drawing [^>]*\/>/.test(sTxt)) {
              setText(E, outSheet, sTxt.replace('</worksheet>', '<drawing r:id="' + newRid + '"/></worksheet>'));
            }
          }
          // Content_Types Override
          var ctTxt = await readEntry(E, '[Content_Types].xml');
          if (ctTxt && ctTxt.indexOf('/' + sdPath) < 0) {
            setText(E, '[Content_Types].xml', ctTxt.replace('</Types>',
              '<Override PartName="/' + sdPath + '" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'));
          }
        }

        /* B4.6) v1.9.59：统一重排各 sheet 顶层元素顺序（drawing → legacyDrawing → controls）。
           OOXML CT_Worksheet 的元素顺序是强约束：
             ... pageSetup, headerFooter, rowBreaks, colBreaks, customProperties, cellWatches,
             ignoredErrors, smartTags, drawing, legacyDrawing, legacyDrawingHF, drawingHF,
             picture, oleObjects, controls, webPublishItems, tableParts, extLst
           即 drawing 必须在 legacyDrawing 之前，controls 必须在最后。
           ExcelJS 输出为 legacyDrawing → controls（B4 段注入 controls 时挂在 legacyDrawing 之后），
           而 B4.5 又把 <drawing> 追加到 </worksheet> 之前 → 顺序变成 legacyDrawing, controls, drawing
           —— 违反 schema → Excel 直接拒绝打开（Workbooks.Open 抛「Open 方法无效」，无修复提示）。
           本段在全部注入完成后，对每个 worksheet 统一重排这三个元素（其余内容与顺序一律不动）。 */
        try {
          for (var _wp in E) {
            if (!/^xl\/worksheets\/sheet\d+\.xml$/.test(_wp)) continue;
            var _wx = await readEntry(E, _wp);
            if (!_wx) continue;
            var _grab = function (x, t) {
              if (t === 'controls') {
                /* ★ controls 可能被外层 <mc:AlternateContent><mc:Choice Requires="x14"> 包裹
                   （Excel 亲产模板的结构）—— 必须整体提取这一段，否则拆出来就违反 schema。 */
                var mo = x.match(/<mc:AlternateContent[^>]*>\s*<mc:Choice[^>]*>\s*<controls>[\s\S]*?<\/controls>\s*<\/mc:Choice>\s*<\/mc:AlternateContent>/);
                if (mo) return mo[0];
                var mc = x.match(/<controls\b[^>]*>[\s\S]*?<\/controls>/);
                return mc ? mc[0] : null;
              }
              var ms = x.match(new RegExp('<' + t + '\\b[^>]*/>'));
              return ms ? ms[0] : null;
            };
            var _d = _grab(_wx, 'drawing'), _l = _grab(_wx, 'legacyDrawing'), _c = _grab(_wx, 'controls');
            if (!_d || !_l) continue;                       // 没有这两个就不动
            var _y = _wx;
            if (_c) {
              if (_c.indexOf('<mc:AlternateContent') === 0) {
                // 整体 AlternateContent 包裹：从 XML 里移除该整段
                var _rmRe = new RegExp(_c.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'g');
                _y = _y.replace(_rmRe, '');
              } else {
                _y = _y.replace(/<controls\b[^>]*>[\s\S]*?<\/controls>/, '');
              }
            }
            _y = _y.replace(/<drawing\b[^>]*\/>/, '').replace(/<legacyDrawing\b[^>]*\/>/, '');
            var _rebuilt = _d + _l + (_c || '');
            // 放在 extLst 之前（若存在），否则 </worksheet> 之前
            if (/<extLst>/.test(_y)) _y = _y.replace(/<extLst>/, _rebuilt + '<extLst>');
            else _y = _y.replace('</worksheet>', _rebuilt + '</worksheet>');
            if (_y !== _wx) setText(E, _wp, _y);
          }
        } catch (eOrd2) {}

        // B5) VML：补 _x0000_t201 形状 + 补回 vml 的 .rels
        var vmlSrc = [];
        for (var vn in srcEntries) if (/^xl\/drawings\/vmlDrawing\d+\.vml$/.test(vn)) vmlSrc.push(vn);
        vmlSrc.sort();
        var vmlOut = [];
        for (var vo in E) if (/^xl\/drawings\/vmlDrawing\d+\.vml$/.test(vo)) vmlOut.push(vo);
        vmlOut.sort();
        for (var vi = 0; vi < vmlSrc.length; vi++) {
          var vSrc = vmlSrc[vi];
          var vTarget = E[vSrc] ? vSrc : vmlOut[0];
          if (!vTarget) continue;
          var vS = await readEntry(srcEntries, vSrc);
          var vO = await readEntry(E, vTarget);
          if (vS === null || vO === null) continue;
          if (vO.indexOf('_x0000_t201') === -1) {
            var st = (vS.match(/<v:shapetype[^>]*_x0000_t201[\s\S]*?<\/v:shapetype>/) || [])[0] || '';
            var shapes = vS.match(/<v:shape[^>]*type="#_x0000_t201"[\s\S]*?<\/v:shape>/g) || [];
            /* ★ v1.9.46：控件 shape 的 o:spid 保持源模板原值不动（与 drawing compatExt 必须一致）。 */
            var add = st + shapes.join('');
            if (add) {
              setText(E, vTarget, vO.replace(/<\/xml>\s*$/, add + '</xml>'));
              rep.vmlShape += shapes.length;
            }
          }
          // 补回 vml 的 .rels（ExcelJS 输出缺失，源有 EMF 关系）
          var vRel = vSrc.replace(/([^/]+)$/, '_rels/$1.rels');
          if (srcEntries[vRel] && !E[vRel]) {
            var vrb = await readEntryBytes(srcEntries, vRel);
            if (vrb) { setBytes(E, vRel, vrb); rep.vmlRels++; }
          }
        }

        /* ★ v1.9.46 修 BUG2：VML 形状 id 撞号（放在 B5 之后执行 —— 必须等控件形状注入完毕，
           才能拿到最终占用的 id 段，避免改出的新号又与刚注入的控件号相撞）。
           ExcelJS 重建 VML 时把「单元格批注」形状编成 _x0000_s1025.._x0000_s1034，
           而源模板 ActiveX 复选框的 o:spid 用的正是同一段（_x0000_s1025 起）
           → 同一 VML 内出现两套同号形状，Excel 打开时形状归属错乱（预览里复选框缺失/错位）。
           ★ 修法（反向、最小侵入）：控件链一个字节都不动，只把「输出 VML 里由 ExcelJS 生成的批注形状」
             的 id 改到空闲段。理由：
               ① 批注形状的 id 不被任何部件引用（批注与格子的对应靠 <x:ClientData> 里的 Row/Column 锚点，
                  comments1.xml 也只按 cell ref 索引），改 id 无副作用；
               ② 控件的 o:spid 是 drawing↔VML 的关联键（drawing 的 <a14:compatExt spid> 必须一致），
                  改它需三处同步（VML o:spid / drawing compatExt / 源模板里只有 id 没有 o:spid 的形状），
                  极易改断 —— 源模板恰好存在 id="_x0000_s1038"（无 o:spid）这种形状，一改就断链。
             空闲段取「输出 VML 已用 id 的最大值 + 1」起，且跳过已占用号。 */
        var cmtIdMap = {};
        try {
          var vmlOutNow = [];
          for (var vq in E) if (/^xl\/drawings\/vmlDrawing\d+\.vml$/.test(vq)) vmlOutNow.push(vq);
          for (var vqi = 0; vqi < vmlOutNow.length; vqi++) {
            var vqT = await readEntry(E, vmlOutNow[vqi]);
            if (!vqT) continue;
            var used = {};
            (vqT.match(/_x0000_s(\d+)/g) || []).forEach(function (mm) {
              used[mm.match(/_x0000_s(\d+)/)[1]] = true;
            });
            var maxUsed = 0;
            for (var uk in used) { var un = parseInt(uk, 10); if (un > maxUsed) maxUsed = un; }
            var nextCmt = maxUsed + 1;
            /* 只改「批注形状」：type="#_x0000_t202" 且带 <x:ClientData ObjectType="Note"> */
            var outV = vqT.replace(/<v:shape\b([^>]*)>([\s\S]*?)<\/v:shape>/g, function (whole, attrs, body) {
              if (!/type="#_x0000_t202"/.test(attrs)) return whole;
              if (!/ObjectType="Note"/.test(body)) return whole;
              return whole.replace(/id="_x0000_s(\d+)"/, function (mm, n) {
                while (used[String(nextCmt)]) nextCmt++;
                var newN = String(nextCmt++);
                used[newN] = true;
                cmtIdMap[n] = newN;
                return 'id="_x0000_s' + newN + '"';
              });
            });
            if (outV !== vqT) setText(E, vmlOutNow[vqi], outV);
          }
          rep.cmtIdRemap = Object.keys(cmtIdMap).length;
        } catch (eCmt) {}


        // B6) 补回 media（LOGO 等）—— ExcelJS 已保留，但源有新增图时补齐
        for (var mn in srcEntries) {
          if (/^xl\/media\//.test(mn) && !E[mn]) {
            var mb = await readEntryBytes(srcEntries, mn);
            if (mb) setBytes(E, mn, mb);
          }
        }
      }

      /* C) v1.9.27 导出链路自证标记：写进 docProps/core.xml 的 <cp:keywords>（不影响单证内容，
           便于事后核对「这单是哪版引擎导出的 / carrier 是什么 / 勾了几个框」——
           v1.9.26 用户导出件里 18 个框一个没勾，需能自证浏览器加载的是不是新版 zip_post）。 */
      try {
        var _ckE = await readEntry(E, 'docProps/core.xml');
        if (_ckE !== null && _ckE !== undefined && _ckE.indexOf('</cp:coreProperties>') >= 0) {
          var _tag = 'tdm-zippost:v1.9.27;carrier=' + String((ctrlData && ctrlData.carrier) || '') +
                     ';ticked=' + (rep.ticked || 0) + ';parts=' + (rep.parts || 0) + ';ctrl=' + (rep.ctrl || 0);
          /* ★ v1.9.79 RHENUS 实证：coreProperties 中 <cp:keywords> 只能出现一次（schema maxOccurs=1）。
             原实现无条件追加第二个 <cp:keywords>；模板本身已有空 <cp:keywords></cp:keywords>（RHENUS）
             → 双 keywords → Excel 拒开。已有则改写其内容，没有才追加。 */
          var _ckNew;
          if (/<cp:keywords\b[^>]*>[\s\S]*?<\/cp:keywords>/.test(_ckE)) {
            _ckNew = _ckE.replace(/<cp:keywords\b[^>]*>[\s\S]*?<\/cp:keywords>/, '<cp:keywords>' + _tag + '</cp:keywords>');
          } else if (/<cp:keywords\b[^>]*\/>/.test(_ckE)) {
            _ckNew = _ckE.replace(/<cp:keywords\b[^>]*\/>/, '<cp:keywords>' + _tag + '</cp:keywords>');
          } else {
            _ckNew = _ckE.replace('</cp:coreProperties>', '<cp:keywords>' + _tag + '</cp:keywords></cp:coreProperties>');
          }
          setText(E, 'docProps/core.xml', _ckNew);
          rep.tag = _tag;
        }
      } catch (eK) {}

      /* C2) v1.9.57 Excel 拒开根因兜底：清除指向【外部工作簿】的 definedNames。
         模板的命名常含 '[1]海运'!$A$3 这类跨工作簿引用（模板作者在多 sheet 母表里定义的填写区），
         而 ExcelJS 重写 xlsx 时会丢弃 xl/externalLinks/* 部件却保留这些命名 →
         输出文件出现【悬空外部引用】→ Excel 直接拒绝打开（无修复提示，Workbooks.Open 抛
         "Open 方法无效"）。实测：去掉这些命名后产物可正常打开，保留则必然打不开。
         本兜底对所有承运商生效（线上另检出 ASN / RHENUS / msecxi8m_bpvzhv / raw_ait 同类隐患）。 */
      try {
        var _dnE = await readEntry(E, 'xl/workbook.xml');
        if (_dnE !== null && _dnE !== undefined && _dnE.indexOf('<definedNames>') >= 0) {
          var _dnRemoved = 0;
          var _dnNew = String(_dnE).replace(/<definedName[^>]*>[^<]*\[\d+\][^<]*<\/definedName>/g, function (mm) {
            _dnRemoved++;
            return '';
          });
          if (_dnRemoved > 0) {
            setText(E, 'xl/workbook.xml', _dnNew);
            rep.extDnRemoved = _dnRemoved;
          }
        }
      } catch (eDn) {}

      /* C3) ★ v1.9.78 CEVA 实证（红线 97/91 逐块二分定位）：ExcelJS 重存 <definedNames> 会把带
         单引号的 sheet 名转义写坏、丢失隐藏 WVU 打印区名的 localSheetId/hidden 属性 → Excel 拒开。
         完整导出件仅恢复原件 <definedNames> 块即 OK（FINAL_DNFIX_OK）。安全门槛：输出 sheet 名
         集合与原件一致才恢复，避免跨模板误替；C2 的外部引用清理在前，本段不复活已清理的悬空命名。 */
      try {
        var _wbOut = await readEntry(E, 'xl/workbook.xml');
        var _wbSrc = await readEntry(srcEntries, 'xl/workbook.xml');
        if (_wbOut && _wbSrc) {
          var _dnSrc = String(_wbSrc).match(/<definedNames>[\s\S]*?<\/definedNames>/);
          var _dnOut = String(_wbOut).match(/<definedNames>[\s\S]*?<\/definedNames>/);
          var _sh = function (s) {
            var _re = /<sheet\b[^>]*\bname="([^"]+)"/g, _m, _a = [];
            while ((_m = _re.exec(String(s))) !== null) _a.push(_m[1].replace(/&apos;/g, "'"));
            return _a.sort().join('|');
          };
          if (_dnSrc && _sh(_wbOut) === _sh(_wbSrc)) {
            /* 沿用 C2 口径：从原件恢复时同样剔除指向外部工作簿的悬空命名（RSD 实测 92 条） */
            var _dnClean = _dnSrc[0].replace(/<definedName[^>]*>[^<]*\[\d+\][^<]*<\/definedName>/g, '');
            if (!_dnOut && _dnClean) {
              setText(E, 'xl/workbook.xml', String(_wbOut).replace('</workbook>', _dnClean + '</workbook>'));
              rep.dnRestored = 1;
            } else if (_dnOut && _dnOut[0] !== _dnClean) {
              setText(E, 'xl/workbook.xml', String(_wbOut).replace(
                _dnOut[0], _dnClean || '<definedNames></definedNames>'));
              rep.dnRestored = 1;
            }
          }
        }
      } catch (eDn2) {}

      E.__report = rep;
      return await rezip(E, codec);
    } catch (e) {
      try { if (typeof console !== 'undefined') console.warn('[zipPost] 订舱单后处理失败，已回退原始文件：', e && e.message); } catch (e2) {}
      return u8;
    }
  }

  return { postProcessBooking: postProcessBooking, _unzip: unzip, _rezip: rezip };
});

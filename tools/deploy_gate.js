#!/usr/bin/env node
/* tools/deploy_gate.js — 部署期门禁（红线 42 / 85 / 86 / 87）
 * 零第三方依赖，Node 18+；仅作部署前校验，不进入线上运行时加载链。
 *
 * 用法：
 *   node tools/deploy_gate.js --selftest
 *   node tools/deploy_gate.js --live [--token <ghp_...>]
 *   node tools/deploy_gate.js --staging <dir> [--expect-sheet <path>=<sheet>] [--token <ghp_...>]
 *
 * 凭据仅从 --token 或环境变量 GITHUB_TOKEN 读取，不落盘。
 */
'use strict';
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const zlib = require('zlib');

const REPO = 'heryma99/trade-docs-system';
const BRANCH = 'main';
const CORE = ['index.html', 'CHANGELOG.md', 'js/engine.js', 'js/ui.js', 'userdata.json'];
const WHITELIST_RE = /^(?:index\.html|CHANGELOG\.md|README\.md|userdata\.json|docs\/TEMPLATE_ONBOARD_SOP\.md|tools\/deploy_gate\.js|js\/(?:engine|zip_post|ui|audit|validator|asn_engine|exporter|db|seed|order_pick|parser|preview|adapters|master_export|real_templates|product_image_map|sku_dims|sku_image_index|sku_image_pack|sku_image_url_index|price_data|feishu_weight_data|asos_item_data|declare_data(?:\.part\d{2})?)\.js|templates\/tpl_[A-Za-z0-9_.-]+\.xlsx)$/;
const NON_REQUIRED_BOOKING = ['pol', 'pod', 'freightTerms'];

function blobSha(b) {
  return crypto.createHash('sha1').update('blob ' + b.length + '\0').update(b).digest('hex');
}
function zipEntries(buf) {
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('zip EOCD not found');
  const count = buf.readUInt16LE(eocd + 10);
  let off = buf.readUInt32LE(eocd + 16);
  const out = {};
  for (let n = 0; n < count; n++) {
    if (off + 46 > buf.length || buf.readUInt32LE(off) !== 0x02014b50) break;
    const method = buf.readUInt16LE(off + 10);
    const csize = buf.readUInt32LE(off + 20);
    const nlen = buf.readUInt16LE(off + 28);
    const elen = buf.readUInt16LE(off + 30);
    const clen = buf.readUInt16LE(off + 32);
    const lho = buf.readUInt32LE(off + 42);
    const name = buf.toString('utf8', off + 46, off + 46 + nlen);
    const ln = buf.readUInt16LE(lho + 26);
    const le = buf.readUInt16LE(lho + 28);
    const data = buf.subarray(lho + 30 + ln + le, lho + 30 + ln + le + csize);
    out[name] = method === 0 ? data : zlib.inflateRawSync(data);
    off += 46 + nlen + elen + clen;
  }
  return out;
}
function xlsxSheetNames(buf) {
  const e = zipEntries(buf);
  if (!e['xl/workbook.xml'] || !e['xl/_rels/workbook.xml.rels']) throw new Error('缺少 workbook.xml / rels');
  const rels = e['xl/_rels/workbook.xml.rels'].toString('utf8');
  const rid2t = {};
  for (const m of rels.matchAll(/<Relationship\b([^>]*)\/>/g)) {
    const attrs = m[1];
    const id = (attrs.match(/\bId="([^"]+)"/) || [])[1];
    const tgt = (attrs.match(/\bTarget="([^"]+)"/) || [])[1];
    if (id && tgt) rid2t[id] = tgt;
  }
  const names = [];
  const wb = e['xl/workbook.xml'].toString('utf8');
  for (const m of wb.matchAll(/<sheet\b([^>]*)\/>/g)) {
    const attrs = m[1];
    const name = (attrs.match(/\bname="([^"]+)"/) || [])[1];
    const rid = (attrs.match(/\br:id="([^"]+)"/) || [])[1];
    const target = rid2t[rid] || '';
    if (name && /worksheets\/sheet\d+\.xml$/.test(target)) names.push(name);
  }
  return names;
}

/* v1.9.59：线上 index.html 的资源引用形式是「?v=v1.9.59」（带 v 前缀），
   旧正则 /\?v=(\d+\.\d+\.\d+)/ 只匹配「?v=1.9.59」形式 → G3.3 恒为 0 处（误判）。
   两种形式都需识别：/?v=v?(\d+\.\d+\.\d+)/ */
function versions(s) { return Array.from(s.matchAll(/\?v=v?(\d+\.\d+\.\d+)/g)).map(m => m[1]); }
function curVer(s) {
  const m = s.match(/<span class="ver"[^>]*>\s*v?(\d+\.\d+\.\d+)\s*<\/span>/);
  return m ? m[1] : null;
}
function cmpVer(a, b) {
  const A = a.split('.').map(Number), B = b.split('.').map(Number);
  for (let i = 0; i < 3; i++) if ((A[i] || 0) !== (B[i] || 0)) return (A[i] || 0) - (B[i] || 0);
  return 0;
}
function reqPathsIn(obj) {
  const req = (obj && obj.mapping && obj.mapping.required) || [];
  return req.map(x => (typeof x === 'string' ? x : (x && x.path) || '')).filter(Boolean);
}

function createRunner() {
  const results = [];
  return {
    check(code, name, ok, detail) {
      results.push({ code, name, ok: !!ok, detail: detail || '' });
      console.log('  [' + (ok ? 'PASS' : 'FAIL') + '] ' + code + ' ' + name + (detail ? '  ' + detail : ''));
    },
    summary() {
      const pass = results.filter(r => r.ok).length;
      const fail = results.length - pass;
      console.log('\n=== 门禁结果: ' + pass + ' PASS / ' + fail + ' FAIL ===');
      return fail === 0;
    },
    results
  };
}

/* G3 红线 87：版本 title 仅本版 + 缓存参数一致 + CHANGELOG 归档 */
function gateG3(r, staging, live) {
  const idx = staging['index.html'] ? staging['index.html'].toString('utf8') : null;
  const lIdx = live['index.html'] ? live['index.html'].toString('utf8') : null;
  if (!idx) { r.check('G3', 'index.html 缺失', false); return; }
  const m = idx.match(/<span class="ver"\s+title="([^"]*)"\s*>\s*([^<]+?)\s*<\/span>/);
  r.check('G3.1', '版本角标存在且唯一', !!m && (idx.match(/<span class="ver"/g) || []).length === 1);
  if (m) {
    const title = m[1];
    const vers = (title.match(/v\d+\.\d+\.\d+/g) || []).length;
    r.check('G3.2', 'title 仅本版说明（<=200 字符、版本号<=1、无历史段）',
      title.length <= 200 && vers <= 1 && !/##\s*v|\n/.test(title),
      title.length + ' 字符 / 版本号 ' + vers);
  }
  const vs = versions(idx);
  const nv = curVer(idx);
  const curCount = nv ? vs.filter(v => v === nv).length : 0;
  const higher = nv ? vs.filter(v => cmpVer(v, nv) > 0) : [];
  r.check('G3.3', '当前版本缓存参数>=20 处且无更高版本残留',
    !!nv && curCount >= 20 && higher.length === 0,
    (nv || '-') + ' ×' + curCount + (higher.length ? ' / 残留 ' + higher.join(',') : ''));
  if (lIdx) {
    const lv = curVer(lIdx);
    const isLiveMode = !!(staging['index.html'] && staging['index.html'].equals(live['index.html']));
    if (isLiveMode) r.check('G3.4', '线上版本号有效', !!nv, nv);
    else r.check('G3.4', '版本号递增', nv && lv && cmpVer(nv, lv) > 0, lv + ' -> ' + nv);
    const cl = staging['CHANGELOG.md'] ? staging['CHANGELOG.md'].toString('utf8') : '';
    if (isLiveMode) {
      const archived = Array.from(cl.matchAll(/^## v(\d+\.\d+\.\d+)/gm)).map(m2 => m2[1]);
      const ok = archived.length > 0 && archived.every(v => cmpVer(v, nv) <= 0) && archived.some(v => cmpVer(v, nv) < 0);
      r.check('G3.5', 'CHANGELOG 已归档历史版本且无超前版本', ok, archived.slice(0, 3).join(','));
    } else {
      r.check('G3.5', '上一版已归档至 CHANGELOG.md', !!lv && cl.includes('## v' + lv), '## v' + lv);
    }
  }
}

/* G4 红线 85：非必填三处同步 */
function gateG4(r, staging) {
  const eng = staging['js/engine.js'] ? staging['js/engine.js'].toString('utf8') : '';
  const ui = staging['js/ui.js'] ? staging['js/ui.js'].toString('utf8') : '';
  const udRaw = staging['userdata.json'] ? staging['userdata.json'].toString('utf8') : '';
  const bm = eng.match(/\bbooking\s*:\s*\[([\s\S]*?)\]/);
  const body = bm ? bm[1] : '';
  const bad = NON_REQUIRED_BOOKING.filter(k => new RegExp("path\\s*:\\s*['\"]" + k + "['\"]").test(body));
  r.check('G4.1', '引擎 REQUIRED_FIELDS.booking 不含 POL/POD/运费条款', !!bm && bad.length === 0,
    bad.length ? '残留 ' + bad.join(',') : '仅委托号/托运人/收货人');
  r.check('G4.2', 'UI 校验入口引用引擎清单', ui.includes('engine.REQUIRED_FIELDS.booking'));
  let ud = null;
  try { ud = JSON.parse(udRaw); } catch (e) { /* handled below */ }
  r.check('G4.3', 'userdata.json 可解析', !!ud && !!(ud.stores && ud.stores.templates));
  if (ud) {
    const badTpls = [];
    let bookingCount = 0;
    for (const t of ud.stores.templates) {
      if (t.kind !== 'booking') continue; // v1.9.19 发票类清单不动
      bookingCount++;
      const hit = NON_REQUIRED_BOOKING.filter(k => reqPathsIn(t).includes(k));
      if (hit.length) badTpls.push((t.id || t.name) + ':' + hit.join('/'));
    }
    r.check('G4.4', '订舱单模板 mapping.required 不含 POL/POD/运费条款', badTpls.length === 0,
      badTpls.length ? badTpls.slice(0, 5).join(' | ') : bookingCount + ' 条 booking 零残留（发票类豁免）');
  }
}

/* G1 红线 86：目标映射双断言（路径 / blob sha 打印 + 模板 sheet 名 + 白名单） */
function gateG1(r, staging, live, expectSheet) {
  const keys = Object.keys(staging).sort();
  r.check('G1.1', '待发布集合非空', keys.length > 0, keys.length + ' 文件');
  const badWhite = keys.filter(k => !WHITELIST_RE.test(k) || k.includes('..'));
  r.check('G1.2', '白名单路径校验', badWhite.length === 0, badWhite.join(', '));
  console.log('  --- 目标映射双断言（路径 | blob sha | 是否变更）---');
  let ud = null;
  try { ud = JSON.parse(staging['userdata.json'].toString('utf8')); } catch (e) {}
  for (const k of keys) {
    const b = staging[k];
    const sha = blobSha(b);
    const changed = !live[k] || !live[k].equals(b);
    console.log('    ' + k.padEnd(46) + ' ' + sha.slice(0, 12) + ' ' + (changed ? 'CHANGED' : 'SAME'));
    if (/^templates\/tpl_.*\.xlsx$/.test(k)) {
      let names = [];
      try { names = xlsxSheetNames(b); } catch (e) { /* reported below */ }
      const exp = expectSheet[k];
      r.check('G1.3', '模板 sheet 名可读' + (exp ? '且等于 ' + exp : ''),
        names.length > 0 && (!exp || names.includes(exp)),
        k + ' -> ' + names.join('/'));
      const t = ud && ud.stores && ud.stores.templates
        ? ud.stores.templates.find(x => x.filePath === k || (x.fileName && x.fileName === path.basename(k)))
        : null;
      r.check('G1.4', '模板字节数 = userdata.fileSize', !!t && t.fileSize === b.length,
        t ? (t.fileSize + ' vs ' + b.length) : 'userdata 无对应条目');
    }
  }
}

/* G2 红线 42 + 用户铁律：模板改动必须 bump updatedAt + userdata 其余零漂移 */
function gateG2(r, staging, live) {
  const sUd = staging['userdata.json'] ? staging['userdata.json'].toString('utf8') : null;
  const lUd = live['userdata.json'] ? live['userdata.json'].toString('utf8') : null;
  const changedTpls = Object.keys(staging).filter(k =>
    /^templates\/tpl_.*\.xlsx$/.test(k) && (!live[k] || !live[k].equals(staging[k])));
  if (!changedTpls.length) {
    r.check('G2.1', '无模板二进制变更，updatedAt 无需 bump', true);
    return;
  }
  r.check('G2.1', '模板变更时 userdata.json 必须随部署提供', !!sUd, changedTpls.join(', '));
  if (!sUd || !lUd) return;
  let S, L;
  try { S = JSON.parse(sUd); L = JSON.parse(lUd); } catch (e) {
    r.check('G2.2', 'userdata.json 可解析', false); return;
  }
  r.check('G2.2', 'userdata.json 可解析', true);
  const LMap = {}, SMap = {};
  for (const t of (L.stores.templates || [])) LMap[t.id] = t;
  for (const t of (S.stores.templates || [])) SMap[t.id] = t;
  let bumpOk = true, drift = [];
  for (const k of changedTpls) {
    const t = (S.stores.templates || []).find(x => x.filePath === k || (x.fileName && x.fileName === path.basename(k)));
    const old = t && LMap[t.id];
    if (!t) { bumpOk = false; drift.push(k + ' 无 userdata 条目'); continue; }
    if (!old) {
      // v1.9.62：新增模板放行——fileSize 必须与 staging 二进制一致
      if (t.fileSize !== staging[k].length) { bumpOk = false; drift.push(k + ' 新增但 fileSize 不符'); }
      continue;
    }
    if (!(t.updatedAt > old.updatedAt) || t.fileSize !== staging[k].length) {
      bumpOk = false;
      drift.push(k + ' updatedAt ' + (old && old.updatedAt) + '->' + (t && t.updatedAt));
    }
  }
  r.check('G2.3', '变更模板均已 bump updatedAt 且 fileSize 匹配', bumpOk, drift.join(' | '));
  const extra = [];
  for (const store of Object.keys(L.stores)) {
    const a = JSON.stringify(L.stores[store]), b = JSON.stringify(S.stores[store]);
    if (a === b) continue;
    if (store === 'templates') {
      const onlyInS = Object.keys(SMap).filter(id => !LMap[id] &&
        !(SMap[id].filePath && changedTpls.includes(SMap[id].filePath))); // v1.9.62 新增模板放行
      const onlyInL = Object.keys(LMap).filter(id => !SMap[id]);
      const mod = Object.keys(SMap).filter(id => LMap[id] && JSON.stringify(SMap[id]) !== JSON.stringify(LMap[id]));
      if (onlyInS.length || onlyInL.length || mod.some(id => !changedTpls.some(k =>
          SMap[id].filePath === k || (SMap[id].fileName && SMap[id].fileName === path.basename(k))))) {
        extra.push('templates 出现非目标变更');
      }
    } else if (store === 'parties') {
      // v1.9.61：允许 parties 仅新增记录（如提货点主数据）；既有记录被改或被删仍判漂移
      const SArr = S.stores[store] || [], LArr = L.stores[store] || [];
      const LMapP = new Map(LArr.map(x => [x && x.id, x]));
      const SIds = new Set(SArr.map(x => x && x.id));
      for (const rec of SArr) {
        const old = LMapP.get(rec && rec.id);
        if (old && JSON.stringify(old) !== JSON.stringify(rec)) extra.push('parties modified:' + (rec && rec.id));
      }
      for (const rec of LArr) if (!SIds.has(rec && rec.id)) extra.push('parties deleted:' + (rec && rec.id));
    } else extra.push(store + ' 有漂移');
  }
  r.check('G2.4', 'userdata 其余 stores 零漂移', extra.length === 0, extra.join(' | '));
}

function runGates(r, staging, live, expectSheet) {
  gateG1(r, staging, live, expectSheet);
  gateG2(r, staging, live);
  gateG3(r, staging, live);
  gateG4(r, staging);
  return r.summary();
}

/* ---------- 线上基线读取 ---------- */
async function ghJson(p, token) {
  const resp = await fetch('https://api.github.com/repos/' + REPO + p, {
    headers: { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json', 'User-Agent': 'deploy-gate' }
  });
  if (!resp.ok) throw new Error('GitHub API ' + resp.status + ' ' + p);
  return resp.json();
}
async function fetchLive(token, paths) {
  const tree = await ghJson('/git/trees/' + BRANCH + '?recursive=1', token);
  const want = new Set(paths);
  const blobs = {};
  for (const e of tree.tree) {
    if (e.type === 'blob' && want.has(e.path)) blobs[e.path] = e.sha;
  }
  const out = {};
  for (const p of Object.keys(blobs)) {
    const d = await ghJson('/git/blobs/' + blobs[p], token);
    out[p] = Buffer.from(d.content, 'base64');
  }
  return out;
}
function readStaging(dir) {
  const out = {};
  function walk(d, rel) {
    for (const name of fs.readdirSync(d, { withFileTypes: true })) {
      const p = path.join(d, name.name);
      const r = rel ? rel + '/' + name.name : name.name;
      if (name.isDirectory()) walk(p, r);
      else out[r.replace(/\\/g, '/')] = fs.readFileSync(p);
    }
  }
  walk(dir, '');
  return out;
}

/* ---------- 阳性对照 + 故障注入 ---------- */
function selftest() {
  console.log('=== 阳性对照与故障注入（不联网、不落盘）===');
  const baseSop = '# 模板入库 QA 流程\n\n## 铁律\n1. 每阶段产出可落盘验证产物。\n';
  const baseIdx = '<span class="ver" title="v1.9.55 规则索引同步：仅本版说明；">v1.9.55</span>' +
    Array.from({ length: 23 }, (_, i) => '<script src="js/f' + i + '.js?v=1.9.55"></script>').join('\n');
  const baseUd = JSON.stringify({ stores: { templates: [
    { id: 't1', kind: 'booking', filePath: 'templates/tpl_booking_ovdair.xlsx', fileName: 'OVD.xlsx', fileSize: 100, updatedAt: 1000, mapping: { required: [] } }
  ], parties: [] } });
  const baseEng = 'var REQUIRED_FIELDS = { booking: [ { path: "invoiceNo" }, { path: "shipper.name" }, { path: "consignee.name" } ] };';
  const baseUi = 'var f = (tpl.mapping && tpl.mapping.required) || engine.REQUIRED_FIELDS.booking;';
  const baseCl = '# 商单易更新日志\n\n## v1.9.54\n\n上一版说明\n';

  const ok = {
    'index.html': Buffer.from(baseIdx), 'CHANGELOG.md': Buffer.from(baseCl),
    'js/engine.js': Buffer.from(baseEng), 'js/ui.js': Buffer.from(baseUi),
    'userdata.json': Buffer.from(baseUd)
  };
  const live = Object.assign({}, ok, { 'index.html': Buffer.from(baseIdx.replace(/1\.9\.55/g, '1.9.54')) });

  const cases = [
    ['阳性对照（全部合规）', s => s, true],
    ['故障 G3：title 累积历史版本', s => { s['index.html'] = Buffer.from(baseIdx.replace('v1.9.55 规则索引同步：仅本版说明；', 'v1.9.55 与 v1.9.54 与 v1.9.53 累积 ' + 'x'.repeat(210))); return s; }, false],
    ['故障 G4：引擎必填清单含 POL', s => { s['js/engine.js'] = Buffer.from(baseEng.replace('{ path: "consignee.name" }', '{ path: "consignee.name" }, { path: "pol" }')); return s; }, false],
    ['故障 G4：userdata mapping.required 含 pol', s => { const o = JSON.parse(baseUd); o.stores.templates[0].mapping.required = [{ path: 'pol' }]; s['userdata.json'] = Buffer.from(JSON.stringify(o)); return s; }, false],
    ['故障 G2：模板变更未 bump updatedAt', s => { s['templates/tpl_booking_ovdair.xlsx'] = Buffer.from('NOT_A_ZIP'); return s; }, false],
    ['故障 G1：白名单外路径', s => { s['js/unknown_debug.js'] = Buffer.from('1'); return s; }, false]
  ];
  let allOk = true;
  for (const [label, mutate, expectPass] of cases) {
    console.log('\n--- ' + label + ' ---');
    const r = createRunner();
    const passed = runGates(r, mutate(Object.assign({}, ok)), live, {});
    const hit = passed === expectPass;
    console.log('  => ' + (hit ? '预期吻合 OK' : '判定错误 FAIL') + '（期望 ' + (expectPass ? 'PASS' : 'FAIL') + '）');
    if (!hit) allOk = false;
  }
  console.log('\n=== 自测结果: ' + (allOk ? 'ALL OK' : 'FAIL') + ' ===');
  process.exit(allOk ? 0 : 1);
}

async function main() {
  const argv = process.argv.slice(2);
  const arg = (k, d) => { const i = argv.indexOf(k); return i >= 0 ? argv[i + 1] : d; };
  if (argv.includes('--selftest')) return selftest();
  const token = arg('--token', process.env.GITHUB_TOKEN || '');
  if (!token) { console.error('缺少 --token 或 GITHUB_TOKEN'); process.exit(2); }
  const staging = argv.includes('--staging') ? readStaging(arg('--staging')) : null;
  const expectSheet = {};
  for (const a of argv) {
    if (a.startsWith('--expect-sheet=')) {
      const [p, n] = a.slice('--expect-sheet='.length).split('=');
      if (p && n) expectSheet[p] = n;
    }
  }
  const paths = Array.from(new Set(CORE.concat(staging ? Object.keys(staging) : [])));
  const live = await fetchLive(token, paths);
  const r = createRunner();
  // 增量部署语义：staging 仅含本次变更文件，其余校验项回退到线上基线
  const target = staging ? Object.assign({}, live, staging) : live;
  const ok = runGates(r, target, live, expectSheet);
  process.exit(ok ? 0 : 1);
}
main().catch(e => { console.error(e.stack || e); process.exit(2); });

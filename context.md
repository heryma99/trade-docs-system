# context.md — 现状快照（覆盖更新）

> 更新：2026-12-29 15:10 GMT+8。开工必读；旧状态以本文件为准。**范围严格限定商单易（trade-docs-system），不外溢到其他项目。**

## 线上系统
- 项目：trade-docs-system（商单易），GitHub Pages 主：https://heryma99.github.io/trade-docs-system/
- **当前线上版本：v1.9.74**（47 个脚本、42 个模板元数据；`?v=v1.9.74`×25）。
- 最新提交：`6a38b697ab2f`（v1.9.74）；回滚链 `_rollback_v1960_20261225/` … `_rollback_v1974_20261229/` 均在 `D:/WB文件/2026-11-16-13-57-45/`。
- 权威发布源镜像：`D:/WB文件/2026-11-05-11-57-16/booking_analysis/_calib/tds_mirror/`。
- 门禁 `tools/deploy_gate.js`：12 PASS / 0 FAIL（G3.2 title ≤200 字符且版本号≤1；G3.3 缓存参数≥20）。

## 本轮已完成（v1.9.60–72）
- v1.9.60：按《需修改.xlsx》22 条 SKU 逐字改 material（牛仔布15/帆布7，裸值例外）。
- v1.9.61：发货人信息统一引用主数据（ASN 显式选择、提货点 PICKUP、cohTaxTitle 去硬编码、历史快照刷新按钮）。
- v1.9.62–71：ASOS ASN（谷仓入库格式）接入与全套映射——模板原件入库、版式自动识别、预览表、ITEM=F/混装编号=内部订单号-箱号、fileBuf byteLength 修复、旧箱单升级替换、模板名改「ASOS ASN」。
- v1.9.72：ASN 复用发票同款 `TD.orderPick` 批量多选 + 按订单 `packingId` 自动关联合并多份箱单 + 缺箱单 B 拦截。
- v1.9.73：UNITEX 空运托书四项修正——Shipper A3 合并格显示公司名+地址、A7 发货人代码(taxNo)、A9 联系方式(tel/email/contact，空值清样张)；A38 唛头取 marksRaw、移除 A39 orderNos@line；C/D/E 三列改 item:_nameCn@line/item:_name@line/item:hsCode@line 同源分行；H38 改 volDimsSummaryQty（CBM+箱规*箱数），E/D 列宽 16/19.5、row38 行高 72、noFill B8/B20；模板 zip 定点改 + userdata bump updatedAt。

## 规则资产
- SKILL 红线已扩充至 **115 条**（现行 1–80、89–115；81–88 为历史重编空号，新增从 116 起）；用户级 MEMORY.md 已补「发货人信息统一引用主数据」「材质定向例外」。
- 四文件已落地商单易项目目录 `tds_mirror/`：`AGENTS.md / playbook.md / context.md / log.md`（范围严格限定商单易）。

- v1.9.74：订舱单唛头统一——bookingCommonMap 认 marksRaw 使 UNITEX 显示「唛头（选填）」；marks/marksRaw 统一有唛头写原值、无唛头留空（不再回落委托号，含 AIT）；KEDI 补 noFill B23。

## 待办
1. 用户实际操作：硬刷新 → 装箱清单页重传一次 `2100566，2100570.xlsx`（触发旧记录升级带出 ASOS 四列）→ ASN 批量勾选订单合并导出。
2. 用真实 ASOS 订单做一次真单导出复核（含 Excel COM 渲染目检）。
3. 外部 62 个 ITEM 对照表需求**已作废**（清单自带 SKU 列）；`build_asos_item_map.py` 仅作缺 SKU 列时的兜底。
4. 第二批 13 家「有唛头标签但无写入映射」模板待逐家坐标双证 + 映射表拍板后分批实施；COH B57 说明行与 KEDI N/M 等模板自带内容一并在第二批校正。

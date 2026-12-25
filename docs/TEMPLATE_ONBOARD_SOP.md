# 模板入库 QA 流程（TEMPLATE_ONBOARD_SOP）

> 适用：trade-docs-system（商单易）模板库任何新模板入库。2026-11-20 用户确认，全团队/全机器统一执行。
> 本文件随仓库同步；各机器拉取镜像后即持有最新版。
> 规则索引同步：2026-12-24（对齐 SKILL 101 条红线 + MEMORY 长期规则）

## 铁律
1. 每阶段产出可落盘验证产物，不允许"看起来对了"。
2. 字段映射表必须用户拍板后才进后续阶段。
3. userdata.json 注入前先与 GitHub main 比对（防覆盖）。
4. 部署后做运行时链路级验证（模拟 `_fetchTplFile` 逐模板验证 URL 200+逐字节一致；v1.8.1 教训：硬编码 id+'.xlsx' 曾致 5 份模板下载必失败）。
5. 部署完成立即发线上链接。
6. 保留回滚快照 `_rollback_版本_日期/`。
7. 部署前必须运行 `tools/deploy_gate.js --staging <dir>`，0 FAIL 才允许提交（红线 42/85/86/87）。

## 7 阶段
| 阶段 | 动作 | 产物 |
|---|---|---|
| 0 源文件盘点 | 模板族（原件/空白/变体）逐格 diff；多 sheet 清点 | diff 清单 |
| 1 空白模板体检 | 结构逐字比对；残留扫描（样张/测试垃圾）；必填与勾选框齐全 | 体检表（清除后 diff=空白版） |
| 2 位置映射 | 业务格→字段映射表；勾选控件映射 | 映射表（**用户拍板**） |
| 3 对比验证 | 按映射灌值回放 vs 已填版逐格 diff | 报告（覆盖100%/不一致0/遗漏0） |
| 4 模拟导出 | Node 全链路 buildDocData→导出；audit 六维；已知陷阱回归；真实案例回放 | 导出核验记录 |
| 5 部署验证 | 三关+徽标缓存参数；运行时链路验证 | 线上核验证据 |
| 6 交付闭环 | 模板档案归档；硬刷新提醒+发链接；回滚快照 | 档案 |

## 分层
- 仅下载填写类（kind=booking_word）：走 0/1/5/6。
- 自动填值类（kind=booking + preset）：走全 0-6。

## 已知陷阱速查
- 合并从格镜像副作用（v1.6.37）｜ExcelJS 联动污染表头｜PASS1 误清既有内容（B10 邮箱案例）｜多订单明细边界（v1.7.8）｜fileBuf 拉取硬编码扩展名（v1.8.1）。


## 红线索引（1–101，规则正文以用户级 SKILL 为准）

> 权威正文：`C:\Users\cn\.workbuddy\skills\新货代模板接入\SKILL.md`（QA 管线 v2，101 条红线）；索引同步日期 2026-12-24。
> 源码注释中的「红线 N」即指向本索引对应编号；规则更新时先改 SKILL 再同步本表。

| 分类 | 编号 | 要点 |
|---|---|---|
| 工具链坑 | 1–4 | openpyxl/COM 保存后必跑 xdr 钩子（TAGS 含 `oneCellAnchor`/`ext`）；合并区写入用锚点格；读值用 `ws.getCell(addr).value` |
| 引擎机制坑 | 5–10 | 新增数据键 = return 键 + `valOf` 分支两处同步；preset 触发必传 `options.carrier`；改 preset 先查重；`@line`/`__lines` 跨合并区仅锚点行生效；ExcelJS 重存丢 ActiveX 控件链 |
| 流程坑 | 11–17 | 映射表机器化（mapping.json 单一真源）；预回放前移；验证器先跑阳性对照；主数据按 `.sku` 归一；动代码/汇报前验新鲜度（mtime + 线上版本） |
| 表单式（bordered）模板坑 | 18–23 | preset 坐标双证（已填原版 dump + 边框/列宽）；一律 `noFill` 且回滚连原 richText；`@line` 定长表改定点 `@1..@N`；线上二进制用 git blob-sha 比对 + 重试 |
| 真单跑单铁律 | 24–40 | 样张不够，必须真单全量 diff（相对上一版基线未新增删除）；硬编码坐标须校验落在 dimension 内；全角括号兼容正则；定宽栏位只换字；占位符式模板也必须挂 preset 承载 noFill |
| 二进制/zip/控件 | 41–58 | zip 层定点改 sheet XML（勿整表重存）；bump `updatedAt` 并提示清空缓存；复选框映射按 VML 文字/锚点交叉验证；控件选项文字在 VML textbox；集合断言先排序 |
| UI/主数据/外部数据 | 59–77 | 临时 DBG 日志部署前撤除；async render 后写 DOM；运营反馈先澄清；大文件 >1MB 走 `/git/blobs/<sha>`；主数据按线上槽位语义选列；飞书 CLI `--jq` 直接返回数组 |
| 书写位与断言口径 | 78–80 | 「标签格」≠「纯文本格」——先查 richText run 与 `<u/>`；下划线空格段即书写位（`@onLine`，`valOf` 入口剥离后缀）；多 run 格按 run 逐段替换；体积按引擎箱规口径；纯空格格被 PASS1 清空属既有行为 |
| 模板重建与部署总纲 | 81–88 | 原始权威原件（`.xls` 经 Excel COM 直转）+ zip 定点为唯一安全路径；多版本原件取用户最新权威版且区分自带内容≠样张；Excel 打不开三层排查 + zip_post 三缺陷；无 preset 单值口径；非必填三处同步；部署目标双断言；版本 title 只留本版 + CHANGELOG；预览≠原件 |

## MEMORY 关键口径摘要（用户级长期记忆）

> 权威正文：`C:\Users\cn\.workbuddy\user-3fe83c35-d7d3-4e71-869e-097580283ed4-personal\MEMORY.md`（跨项目生效，随会话注入）。

- **部署通知铁律**：每次更新/部署完成后立即发一次线上链接；三步走（方案→UI 预览→确认后部署）；徽标+缓存参数同步升版；三关护栏；`userdata.json` 注入前与 GitHub main 比对。
- **沟通与验证**：宣告完成前做运行时链路级验证；模板/单证须以「线上真实引擎 + 线上真实模板」端到端回放并用 Excel COM 渲染 PNG 目检；多会话并行防过时快照。
- **模板校正与值映射**：模板本体也要校正，逐项核对「字段→单元格」映射与模板自带内容；反馈红框语义不确定必问。
- **订舱单必填口径**：POL / POD / 运费条款为非必填，必填仅委托号、托运人、收货人；发票类清单不变；调整须同步输入页 + 引擎清单 + 模板存量三处。
- **主数据材质规则**：裸单成分前缀 `100%`（复合/混纺/垃圾值不加）；大小写归一 `PU/PVC/PC/TPU`；合入/导入前先跑归一化。

## 部署期门禁（tools/deploy_gate.js）

- 入口：`tools/deploy_gate.js`（零第三方依赖，Node 18+；仅部署前校验，不进入线上运行时加载链）。
- 凭据：仅从 `--token` 或环境变量 `GITHUB_TOKEN` 读取，不落盘。
- 用法：
  - `node tools/deploy_gate.js --selftest`：阳性对照 + 5 类故障注入（不联网、不落盘）。
  - `node tools/deploy_gate.js --live`：线上现况自检。
  - `node tools/deploy_gate.js --staging <dir> [--expect-sheet <path>=<sheet>] [--token ...]`：部署前门禁，逐文件打印目标路径 | blob sha | 是否变更。
- 覆盖规则：
  - **G1（红线 86）**：白名单路径、目标映射双断言、模板 sheet 名可读/可指定、模板字节数 = `userdata.fileSize`。
  - **G2（红线 42 + userdata 比对铁律）**：模板二进制变更必须 bump `updatedAt` 且其余 stores 零漂移。
  - **G3（红线 87）**：版本 title 仅本版（<=200 字符、版本号<=1）、当前版本 `?v=` >=20 处且无更高版本残留、版本号递增、上一版归档至 `CHANGELOG.md`。
  - **G4（红线 85）**：引擎 `REQUIRED_FIELDS.booking`、UI 校验入口、订舱单模板 `mapping.required` 均不含 POL/POD/运费条款；发票类（kind=invoice）按 v1.9.19 豁免。

## v1.9.59 新增：ZIP 层 schema 五红线（WELLFAST 托书实证，SKILL 97-101）

1. **`<controls>` 必须连带外层 `<mc:AlternateContent>` 包装一起搬**——Excel 亲产模板的结构是双层嵌套；只搬内层 `<controls>` 会挂在 `<worksheet>` 下 → 违反 CT_Worksheet → Excel 拒开（`Workbooks.Open` 抛「Open 方法无效」，无修复提示）。
2. **worksheet 顶层元素顺序**：`drawing → legacyDrawing → controls`。ExcelJS 丢弃 drawing、zip_post 又把 `<drawing>` 追加到 `</worksheet>` 前，会造成 `legacyDrawing, controls, drawing` 的违规顺序 → 同样拒开。
3. **`<sheetPr>` 子元素顺序**：`tabColor → outlinePr → pageSetUpPr`。把 `<pageSetUpPr fitToPage="1"/>` 插在 `<sheetPr>` 开标签之后（tabColor 之前）→ 顺序违规 → 拒开；必须插到 `</sheetPr>` 之前。
4. **`<cols>` 末条 `max="16384"`** 会让 ExcelJS 为每行每列生成带样式的空单元格 → 写出时 dimension 撑到第 71 列（多出空白栏）。收敛到实际最大列即可。

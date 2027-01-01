# log.md — 决策流水（按日期追加，只增不删）

> 范围严格限定商单易（trade-docs-system），不外溢到其他项目。

## 2026-12-25（v1.9.60–72）
- 用户要求 22 条 SKU 材质按《需修改.xlsx》逐字写「牛仔布/帆布」（不放 100% 前缀），定为 v158 归一化规则定向例外 → 用户级 MEMORY.md。
- 用户要求「改任何地方都要考虑上下游谁在消费」，定为铁律 102 → 用户级 MEMORY.md + SKILL + 工作区 MEMORY.md。
- 拍板发货人信息统一引用主数据：选谁引用谁；提货信息主数据化为 parties type=pickup；历史单证快照要刷新 → 用户级 MEMORY.md。
- ASOS ASN 接入：原件直拷、与 KYT012 并存、映射表拍板（B=SO手填/C=PO直取/D=FC01可改/E=SKU或款号/F=内部单号-箱号/其余留空）；后续发现真实装箱清单自带 YAT/MDA/目的国/SKU 四列，ITEM# 直取清单 SKU 列，外部对照表作废。
- 多单合并拍板 B：同批订单任一缺箱单即拦截并列出单号，不生成半截 ASN；多选复用发票同款 `order_pick.js`。
- 模板显示名由「ASOS ASN（谷仓入库格式）」改为「ASOS ASN」并删提示语。
- 技术红线 103–112 提炼并固化到 SKILL（详见 `C:/Users/cn/.workbuddy/skills/新货代模板接入/SKILL.md`）。

## 2026-12-28
- 用户要求梳理十三轮对话可沉淀内容并确认「全部写入 + 四文件落地」。
- 已写入：用户级 MEMORY.md（M1/M2 两条口径）、SKILL 红线 103–112、工作区 MEMORY.md 指针、SOP 红线索引指针；落地 `AGENTS.md / playbook.md / context.md / log.md` 于本工作区。
- 联动检查：红线 1–112 连续、SOP 索引同步、四文件就绪；如判错可一键迁移（纠错口令见 playbook.md）。
- 15:45 收口（用户确认 1+2+3）：四文件范围严格限定商单易并整体迁至商单易项目目录 `tds_mirror/`；移出元规则（协作机制、入库回执与纠错口令仅留用户级 MEMORY.md，上一条所述「见 playbook.md」已失效）；修正「1–112 连续」表述为「1–80、89–112，81–88 空号，新增从 113 起」。
- 16:23 用户拍板：四文件与 SKILL 分层定位采用方案 A（维持现状）——四文件严格限商单易（AGENTS=规矩 / playbook=做法 / context=现状 / log=流水），SKILL 继续作用户级「技术红线唯一权威源」（现行 1–80、89–112，新增从 113 起），AGENTS.md 保留指针；不迁 SKILL、不合并红线入 AGENTS.md。
- 2026-12-29 v1.9.73：用户导出 UNITEX 空运托书（BOOKING_2089365_2072176_2104796_2089359.xlsx）反馈四项，逐格取证后拍板：①A3 合并格显示公司名+地址，A7=发货人代码(taxNo)、A9=tel/email/contact 有维护才取（空值清样张 15112405750）；②唛头列只取 marksRaw，移除 A39 orderNos@line；③C/D/E 三列同源逐行分行（同品名不同 HS 分行）；④H38=CBM 一行+箱规*箱数逐行（箱数按箱单 boxes 统计）。实施：engine.js 新增 shipperTaxNo/shipperContactInfo/volDimsSummaryQty 三键（return+valOf 两处同步）、PARTY_CLEAR 扩展、item:([A-Za-z_]+)@line、preset.rowHeights；模板 zip 定点改 E 列宽 16 / D 列宽 19.5；noFill B8/B20 防通用填充误写。验证：本地回放 21 PASS、线上真实引擎+线上真实模板回放 21 PASS、非预设格全量 diff=0、三家回归 35 项、Excel COM 渲染目检通过、门禁 17 PASS；commit faf759d65a23；红线新增 113–114。
- 2026-12-29 v1.9.74：用户截图反馈 UNITEX 第 3 步看不到唛头字段→取证发现 bw-marks 输入框本已存在且非必填，v1.9.73 改 marksRaw 后 bookingCommonMap 仅认 marks 致其被 display:none；27 个订舱模板中 26 个有唛头标签、13 个已有 marks/marksRaw 映射。用户确认「全模板统一留空（含 AIT）」并先看 UI 预览后部署。改动：bookingCommonMap 认 marksRaw、valOf marks/marksRaw 统一不回落 invoiceNo（含 AIT 例外作废）、KEDI 补 noFill B23 清 N/M 默认填充；模板二进制零改动。验证：13 家真单回放 52 PASS（填→原值/留空→不回落订单号）、UNITEX 21 PASS、三家回归 35 项、线上真实引擎+线上真实模板回放 52 PASS、门禁 12 PASS、commit 6a38b697ab2f、回滚 _rollback_v1974_20261229/。第二批 13 家无映射模板坐标双证待排。
- 2026-12-29 v1.9.75：第二批唛头映射先跑 5 家坐标双证（标签+边框/合并区/列宽）→ 拍板锚点 CEVA C40 / CHARTERLINK A30 / HARVEST A29 / GEODIS B39；取证更正 FORTUNES A20 原已有 marks 映射无需改，实际补 4 家。验证：17 家唛头回放 68 PASS（本地+线上真实引擎）、UNITEX 21 PASS、三家回归 35 项、CHARTERLINK/HARVEST Excel COM 渲染目检通过、门禁 12 PASS、commit 49342bdc7157、回滚 _rollback_v1975_20261229/。
- **既有缺陷实证**：CEVA / GEODIS 导出件 Excel COM 报「Open 方法无效」，经 v1.9.73 引擎基线对照与 zip_post 后处理、cols max=16384 收敛实验，确认为既有模板/控件链问题（非本次引入），须另起一批按红线 89 重建模板；按红线 91/100 如实标注，不宣称该 2 家渲染验收通过。
- 2026-12-29 v1.9.76：剩余 8 家坐标双证结果——SFE A34 / AWOT A24 原已映射；无冲突可补 3 家：RHENUS B22、Aramex A31（新增 preset + keepCommonFields 保持全集显隐）、华纳物流 A29（校正 preset 名「华纳」→「华纳物流」以精确匹配 carrier，原 noFill 随之生效）。冲突待拍板 3 家：RAINBOW A29=orderNos@cell:SO:、VENTANA A30=shipperName@prefix:SUPPLIER:、SANCO A22={{brandShort}}，禁止覆盖既有业务字段。验证：20 家唛头回放 80 PASS（本地+线上真实引擎）、三家回归 35 项、Aramex Excel COM 渲染目检通过、门禁 12 PASS、commit 4e162f37cd29、回滚 _rollback_v1976_20261229/。
- 既有缺陷新增：RHENUS / 华纳物流 导出件 Excel 打不开，v1.9.75 基线对照同样失败（非本次引入），并入红线 89 模板重建专项；CEVA/GEODIS 同类。
- 2026-12-30 v1.9.77（P0 华纳物流修复）：根因=ExcelJS 输出把 <sheetPr> 子元素写成 pageSetUpPr→outlinePr（违反 CT_SheetPr tabColor→outlinePr→pageSetUpPr，红线 97③）。在 zip_post.js A) 段 fitToPage 注入分支**之外**补通用顺序归一化（仅 inner 完全由三类自闭合元素组成时重排）；归一化守卫正则须用 >\s+< 只去标签间空白（用 \s+ 会误删属性空格致静默跳过）。基线双跑对照 8 家：华纳 FAIL→OK，WELLFAST/RSD/AIT 基线 OK 零回归，CEVA/GEODIS/RHENUS/ANHAI 仍 FAIL（另有 schema 问题待查）。华纳全量 diff 16 格全为占位符/唛头/既定样张清除、Excel COM PDF/PNG 目检通过、线上真实引擎+zip_post+模板端到端 A29=TEST-MARK-001、门禁 12 PASS、commit 7f7df5419d9b、回滚 _rollback_v1977_20261230/。
- 原件盘点：D:/模板/wl03_空白模板_31份_带物流商名 有 T06_RHENUS(152669B)、T16_CEVA(139625B) 均与线上逐字节一致且 Excel COM 可开；T17_GEODIS(64816B/72条目) 与线上(63895B/57条目)、镜像(63310B/57条目)三者不同且 T17 自身打不开；无华纳物流。
- 2026-12-30 v1.9.78（P2 CEVA 修复）：按红线 97/91 逐块二分定位——纯 ExcelJS 读+写即 FAIL；交叉替换证实 sheet1.xml 非根因；逐组/逐件替换锁定 xl/workbook.xml 的 <definedNames>（ExcelJS 写坏带单引号 sheet 名转义、丢 WVU 隐藏打印区名 localSheetId/hidden），完整导出件仅恢复原件 definedNames 即 OK(FINAL_DNFIX_OK)。zip_post 新增 C3 段：sheet 名集合一致（只比 name 分组不含 r:id，需解码 &apos;）才从原件恢复 definedNames，并沿用 C2 外部引用 [n] 清理口径（曾因未过滤复活 RSD 92 条外部引用致回归，已修）。基线双跑 8 家：CEVA FAIL→OK(2)，华纳/WELLFAST/RSD/AIT 零回归，GEODIS/RHENUS/ANHAI 仍 FAIL。CEVA 全量 diff 12 格、46 ctrlProps+1 vml 完整、Excel COM 渲染目检通过、线上真实引擎+zip_post+模板端到端 C40=TEST-MARK-001、门禁 12 PASS、commit 43766ab68ff1、回滚 _rollback_v1978_20261230/。
- 2027-01-01 v1.9.79（P3 RHENUS 修复）：按红线 97/91 逐块二分定位——sheet1 各顶层块单独替换均 OK；删 controls 块可开；输出 sheet3.xml.rels 仅 36 条（缺原件 17 条 media/image 关系），controlPr r:id 仍引用原件编号被重编给 ctrlProp/activeX（rId38 悬空）；补齐 image 关系后仍 FAIL；逐组累积定位到 docProps/core.xml——zip_post 自证标记无条件追加第二个 <cp:keywords>（原件已有空 keywords → 违反 coreProperties schema）。修复：①自证标记改为改写已有 cp:keywords（空/自闭合/无则追加）②B3 段 ctlRels 过滤加入 image（Target ../media/）关系一并搬运并参与 r:id 重映射 ③RHENUS preset 补 noFill ['C21','G11'] 保护表头与说明（旧版亦被通用填充误清，属既有问题）。8 家基线双跑：RHENUS FAIL→OK(2)，CEVA/华纳/WELLFAST/RSD/AIT 零回归，GEODIS/ANHAI 仍 FAIL。RHENUS 全量 diff 5 格全为预设目标格、51 控制零悬空、cp:keywords 单一、Excel COM 渲染目检通过、线上端到端 B22=TEST-MARK-001/C21/G11 完整、门禁 12 PASS、commit 363ded4311c3、回滚 _rollback_v1979_20270101/。

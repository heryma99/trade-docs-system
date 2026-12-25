/* ASOS ITEM 编码映射（独立文件，申报主数据 22,442 条零改动）
 * 数据源：ASOS ASN 表（谷仓入库格式）E 列 ITEM# ↔ 我方 SKU 对照
 * 口径（用户 2026-12-25 拍板「来源按①」）：主数据映射字段方案落地为本独立映射文件；
 *   无映射的 SKU → E 列留空，不编造（红线：无实据宁留空）。
 * 上游：运营提供的 ITEM↔SKU 对照表（补录后由脚本批量重建本文件，勿手改散条）
 * 下游消费方：js/asn_engine.js fillAsos() E 列（detectLayout==='asos' 时）
 * 对照表首批待运营补录（已填版实证 62 个唯一 ITEM 编码）
 */
window.ASOS_ITEM_VER = "v1";
window.TD = window.TD || {};
window.TD.asosItemData = {
};

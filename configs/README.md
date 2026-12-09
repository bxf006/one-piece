# 基础与序列配置

页面只读取同级 configs 目录中的 base.json 和 selection.json；两份文件均采用 curve-viewer-bundle v1 文档结构：schema、version、type、defaults、configs。默认值来自 defaults，同类型的多套保存项放入 configs 数组。

## 基础配置：base.json

| defaults 字段 | 含义 |
| --- | --- |
| averageDecimals | 平均值固定小数位数，默认 3；须为 0～12 的整数，仅影响均值显示 |
| timeMode | 时间格式 |
| axisLimits | 纵轴手动上下限，空对象使用自动范围 |
| axisRegions | 五个坐标组的起止比例，须包含 small、thermal、medium、large、auto |
| headerRule | 标题正则 enabled、pattern、flags、replacement |
| axisGroups | 默认坐标组范围、名称、颜色与顺序 |
| autoBounds | 自动范围的 paddingPercent、minimumConstantPadding、roundOutward |

基础配置条目 type 为 base，统一保存 timeMode、axisLimits、axisRegions、headerRule、averageDecimals。例如平均值为 2 且精度为 3 时显示 2.000。时间行不参与数值统计，其最值及均值单元格留空。

## 序列配置：selection.json

默认字段包括 selectedSeries、seriesAxes、palette、fallbackColor。配置条目 type 为 selection，保存勾选序列、颜色与全部手动坐标分配；未勾选但已手动分配的序列也保存，未勾选且未分配的不写入。

两类配置可以同名。保存写入本地 IndexedDB；导出包含当前 defaults 和全部本地同类 configs；导入只导入 configs，不改变 defaults。云端配置只读。

修改 JSON 并更新网站后刷新或点击云端刷新即可加载；最后选择的个人配置优先于默认值。修改当前默认值后可用“默认”按钮重新应用均值精度，也可在页面修改后命名保存基础配置。

本版不读取或迁移旧版 axes.json、regex.json 及旧版配置数据库。部署需同时提供新的 base.json 和 selection.json。

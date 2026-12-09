# 基础与序列配置

页面只读取同级 configs 目录中的 base.json 和 selection.json；两份文件均采用 curve-viewer-bundle v1 文档结构：schema、version、type、defaults、configs。默认值来自 defaults，同类型的多套保存项放入 configs 数组。

## 基础配置：base.json

| defaults 字段 | 含义 |
| --- | --- |
| averageDecimals | 平均值固定小数位数，默认 3；须为 0～12 的整数，仅影响均值显示 |
| timeMode | 时间格式 |
| axisLimits | 纵轴手动上下限，空对象使用自动范围 |
| axisRegions | 八个坐标组的起止比例，须包含下表的全部 id |
| headerRule | 标题正则 enabled、pattern、flags、replacement |
| axisGroups | 默认坐标组范围、名称、颜色、匹配顺序、side（L/R）及 autoMatch（是否参与自动匹配） |
| autoBounds | 自动范围的 paddingPercent、minimumConstantPadding、roundOutward |

基础配置条目 type 为 base，统一保存 timeMode、axisLimits、axisRegions、headerRule、averageDecimals。例如平均值为 2 且精度为 3 时显示 2.000。时间行不参与数值统计，其最值及均值单元格留空。

| 坐标组 id | 默认区域 | side | autoMatch |
| --- | --- | --- | --- |
| small（0～10） | 80%～100% | L | true |
| thermal（−40～100） | 25%～80% | R | true |
| medium（0～1,000） | 0%～25% | L | true |
| large（0～10,000） | 0%～25% | R | true |
| auto（自动） | 0%～100% | R | true（超范围兜底） |
| auto-middle-left（自动） | 25%～80% | L | false（仅手动） |
| auto-bottom-right（自动） | 80%～100% | R | false（仅手动） |
| auto-full-left（自动） | 0%～100% | L | false（仅手动） |

自动匹配按 axisGroups 中参与匹配的数值范围组顺序选择首个能容纳序列完整范围的组，默认先小范围后大范围；超范围使用 auto。自动组不设 min/max，其实际上下限按已分配序列计算。side 固定左右位置，不随当前显示的轴数量变化。部署本版须同步更新 index.html 与 configs/base.json。

## 序列配置：selection.json

默认字段包括 selectedSeries、seriesAxes、palette、fallbackColor。配置条目 type 为 selection，保存勾选序列、颜色与全部手动坐标分配；未勾选但已手动分配的序列也保存，未勾选且未分配的不写入。

两类配置可以同名。保存写入本地 IndexedDB；导出包含当前 defaults 和全部本地同类 configs；导入只导入 configs，不改变 defaults。云端配置只读。

修改 JSON 并更新网站后刷新或点击云端刷新即可加载；最后选择的个人配置优先于默认值。修改当前默认值后可用“默认”按钮重新应用均值精度，也可在页面修改后命名保存基础配置。

本版不读取或迁移旧版 axes.json、regex.json 及旧版配置数据库。部署需同时提供新的 base.json 和 selection.json。

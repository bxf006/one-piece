# 2.3.0 更新文件清单

基于 2.2.2 增加区间游标与最大值、最小值、平均值统计，按用户要求暂不增加差值。

| 文件 | 变更 |
| --- | --- |
| src/core.js | 增加含两端的逐列区间统计，兼容乱序/重复时间及缺失值，避免平均值求和溢出 |
| src/app.js | 双游标拖动、触控、键盘调整；区间统计缓存、选择项同步；缩放/尺寸变化定位及重置 |
| src/template.html | 区间开关、三个统计项、A/B 竖线和右侧结果表；更新使用说明 |
| src/style.css | 双游标、选区底色、统计表和窄屏布局 |
| tests/interval.test.cjs | 区间端点、重复/乱序、缺失、空区间及极大值统计测试 |
| tests/paste-ui.test.cjs | 区间开关、指标选择、拖动、键盘、缩放、重置、文本/日期和数据切换回归 |
| package.json、package-lock.json | 版本更新为 2.3.0，加入区间统计测试入口 |
| README.md、RELEASE_NOTES.md、UPDATED_FILES.md | 操作方法、计算口径、验证及部署说明 |
| index.html | 从源码重新生成 |
| curve-viewer.zip、curve-viewer-static.zip | 重新生成并逐文件校验 |
| 最终结果/ | 同步本版交付文件和 ZIP |

152 项自动化测试全部通过，并完成 Chrome 实际拖动、键盘和统计显示验证。已有 configs 和 vendor 内容不变。网站更新时可只替换 index.html，保留原有个人配置。2.2.2 原 ZIP 保存在 .delivery-interval-20261209/before-2.2.2/。

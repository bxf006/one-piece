# 3.1.0 更新文件清单

| 文件 | 变更 |
| --- | --- |
| src/app.js | A/B 自由交叉；排序统计边界与选区；可折叠面板；面板与列宽拖动/键盘调整及页面内保持；时间分行 |
| src/template.html | 面板折叠按钮、宽度分隔线、表格 colgroup；游标标签改为无前后含义 |
| src/style.css | 折叠布局、宽度手柄、固定列宽、日期/时刻分行与数值居中 |
| tests/paste-ui.test.cjs | 交叉、折叠、两类调宽、宽度保持及日期分行验证 |
| package.json、package-lock.json | 版本更新为 3.1.0 |
| README.md、RELEASE_NOTES.md、UPDATED_FILES.md | 新交互操作与验证说明 |
| index.html、curve-viewer.zip、curve-viewer-static.zip、最终结果/ | 重建页面与交付包 |

155 项自动化测试全部通过，并完成 Chrome 实际拖动及折叠验证。configs/base.json、selection.json 和平均值默认三位规则保持原内容。

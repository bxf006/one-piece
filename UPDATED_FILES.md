# 3.5.0 更新文件清单

| 文件 | 变更 |
| --- | --- |
| src/sheet-reader.js | 新增标准 .xlsx 写出，导出全部已加载工作表，保留时间格式、原始数据及缺失值 |
| src/app.js | 下载、文件命名、处理状态、重复操作与错误提示 |
| src/template.html | 导出 Excel 按钮与使用说明 |
| tests/excel-export.test.cjs | 多工作表、数值精度、日期系统、导入格式及写出边界验证 |
| tests/paste-ui.test.cjs | 按钮状态、下载内容、未勾选序列、重复点击与失败恢复 |
| package.json、package-lock.json | 版本 3.5.0，加入导出测试 |
| README.md、RELEASE_NOTES.md、UPDATED_FILES.md | 使用与版本说明 |
| index.html、两个 ZIP、最终结果/ | 同步交付 |

184 项自动化测试全部通过；浏览器实际下载并重新读取 .xlsx，原始列名、毫秒时间、测量数值和缺失空白验证通过，无控制台错误。已有 3.4.2 网站更新 index.html 即可，个人配置无需修改。

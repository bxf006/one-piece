# 3.3.0 更新文件清单

| 文件 | 变更 |
| --- | --- |
| src/app.js | 默认开启跟随和十字线；游标初始化、水平线定位与 Ctrl 中键切换；清空及隐藏流程 |
| src/template.html | 水平游标叠层、状态和快捷键提示 |
| src/style.css | 水平虚线样式，不拦截鼠标操作 |
| tests/paste-ui.test.cjs | 默认跟随、十字线切换、锁定、尺寸变化、重载、异步移动和标签独立性 |
| package.json、package-lock.json | 版本 3.3.0 |
| README.md、RELEASE_NOTES.md、UPDATED_FILES.md | 使用与版本说明 |
| index.html、两个 ZIP、最终结果/ | 同步交付 |

163 项测试通过。Chrome 实测默认显示和 Ctrl 中键切换水平线，竖线始终保留；未发现控制台错误。已有 3.2.0 网站更新 index.html 即可。

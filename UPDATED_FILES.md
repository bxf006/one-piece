# 3.4.1 更新文件清单

| 文件 | 变更 |
| --- | --- |
| src/app.js | 浮窗序列行定位、高亮及按需滚动；稳定行更新；关闭浮窗时跳过处理 |
| src/template.html | 移除独立序列名称提示，调整使用说明 |
| src/style.css | 移除独立提示样式，增加浮窗行高亮样式 |
| tests/paste-ui.test.cjs | 匹配身份、自动滚动与保留位置、关闭浮窗及高亮清理验证 |
| package.json、package-lock.json | 版本 3.4.1 |
| README.md、RELEASE_NOTES.md、UPDATED_FILES.md | 使用与版本说明 |
| index.html、两个 ZIP、最终结果/ | 同步交付 |

171 项测试通过；Chrome 60 序列实测末尾目标行自动进入可见范围并高亮，关闭标签后不再高亮或自动打开，未发现控制台错误。已有 3.4.0 网站更新 index.html 即可。

# 3.4.2 更新文件清单

| 文件 | 变更 |
| --- | --- |
| src/plot.js | Canvas 脱离布局；同尺寸不重绘；零尺寸保护与像素比例处理 |
| src/app.js | 合并尺寸更新；区分真实尺寸变化与显式浮层恢复 |
| src/style.css | 裁剪浮层溢出，浮窗宽度独立于位置计算 |
| tests/plot.test.cjs、tests/paste-ui.test.cjs | 重复回调、缓冲区不清屏、零尺寸、像素比例和页面恢复验证 |
| package.json、package-lock.json | 版本 3.4.2 |
| README.md、RELEASE_NOTES.md、UPDATED_FILES.md | 使用与版本说明 |
| index.html、两个 ZIP、最终结果/ | 同步交付 |

175 项测试通过；Chrome 多个滚动条及布局临界窗口测量收敛，浮窗开关不引起画布尺寸重设。当前环境未稳定复现原持续闪烁，需在受影响电脑复核。临时测量代码已移除。已有 3.4.1 网站更新 index.html 即可。

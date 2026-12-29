# 3.5.2 更新文件清单

| 文件 | 变更 |
| --- | --- |
| configs/selection.json | 使用用户提供的四套序列方案，保留全部 defaults、序列与颜色 |
| README.md | 记录后续维护基线及四套配置 |
| tests/paste-ui.test.cjs | 配置导入数量断言基于现有方案，适配预置方案 |
| package.json、package-lock.json | 版本 3.5.2 |
| RELEASE_NOTES.md、UPDATED_FILES.md | 版本说明与清单 |
| 两个 ZIP、最终结果/ | 同步交付；index.html 构建输出与 3.5.1 一致 |

186 项自动化测试全部通过。配置文件与用户提供 JSON 一致，configs/base.json 保持不变。已有 3.5.1 网站替换 configs/selection.json 后刷新网页或云端配置列表即可。GitHub 在线文件未更新。

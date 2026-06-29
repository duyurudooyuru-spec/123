# Cost Checker

本地清单校核原型，用来把工程量计算标准库和项目清单放在同一个工作台里对照。

当前第一版包含一个 React 前端和一个本地 SQLite API：

- 标准库样例
- 项目清单样例
- 编码前 9 位匹配结果
- 问题提示
- 价格资料入口占位
- 标准库 CSV/Excel 导入
- 项目清单 CSV/Excel 导入
- 标准库模板、项目清单模板下载
- 匹配结果 CSV 导出
- 标准资料集写入本地 SQLite，按资料身份更新，避免重复叠加
- 项目清单和经营判断字段写入本地 SQLite，浏览器缓存只做兜底

PDF 文件目前会被识别并提示，但还没有解析。文本型项目清单 PDF 和扫描型规范 PDF 需要走后端解析/OCR，后续单独做。

本地数据默认放在：

```text
data/cost-checker.sqlite
```

## 开发

```bash
npm install
npm run dev:api
npm run dev
```

打开终端显示的本地地址即可预览。

## 后续方向

- 导入计量标准 PDF/OCR 后形成标准库
- 导入项目清单 PDF
- 按编码、名称、单位、项目特征生成问题清单
- 从 Obsidian 或 CSV 导入价格资料
- 后续再接 AI 辅助解释和审查意见

更多项目约定见 [AGENTS.md](./AGENTS.md)。

# Excel Fusion Agent

一个前端本地运行的多 Excel 整合工具，用于把多个 `.xlsx`、`.xls` 或 `.csv` 文件合并成可筛选、可自定义字段显示、可导出的统一数据表。

## 功能

- 多文件上传，浏览器本地解析，不上传服务器。
- 自动保留来源文件和工作表信息，方便追溯数据来源。
- 支持“保留所有字段”和“只保留共同字段”两种合并方式。
- 可勾选自定义字段，只显示你想看的数据。
- 支持关键字筛选，并可导出当前筛选结果为 CSV。
- 针对福费廷月报自动计算 Inward 总量（PRINCIPAL AMT）和 Outward 总量（PRINCIPAL AMT - DISCOUNT INTERESTS）。

## 使用

直接打开 `index.html`，或使用任意静态服务器托管本目录。


## GitHub Pages Demo

本项目已包含 GitHub Pages 自动部署 workflow。合并到 `main` 后，在 GitHub 仓库的 **Settings → Pages** 中选择 **GitHub Actions** 作为 Source，然后运行 `Deploy static demo to GitHub Pages` workflow，即可获得线上 demo 地址。

Demo 部署成功后通常会显示在 Actions 的 deployment 输出中，地址格式类似：

```text
https://<owner>.github.io/<repo>/
```

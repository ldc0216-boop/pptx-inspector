# PPTX 体检

拖入 PowerPoint 或 WPS 导出的 PPTX，按包内大小查看媒体，定位直接引用的幻灯片，识别内容相同的素材副本。分析在浏览器本机完成。

## 使用

1. 下载或克隆仓库，用最新版 Edge 或 Chrome 打开 [index.html](index.html)。
2. 拖入一个 PPTX，按图片、视频、音频或重复组筛选，再导出 CSV。

包内大小采用 ZIP 条目的压缩大小。页码按演示顺序统计直接引用，母版、主题和备注等间接引用可能没有页码。重复空间以每组保留最小压缩副本估算，重复校验累计解压预算为 1 GiB。支持查看与导出报告。

## GitHub Pages

在仓库 Settings → Pages 中选择 Deploy from a branch，指定 main 和 /(root)。离线使用时保留原有目录结构。

## 依赖

- [zip.js 2.31.0](https://github.com/gildas-lormeau/zip.js) · [许可](vendor/zip.LICENSE)
- [hash-wasm 4.12.0](https://github.com/Daninet/hash-wasm) · [许可](vendor/sha256.LICENSE)

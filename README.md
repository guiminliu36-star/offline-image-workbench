# 像素工坊

一个离线优先的图片与文档工作台。图片压缩工作台位于 `index.html`；文档转换页为 `documents.html`。GitHub Actions 使用 `npm ci` 构建并部署静态文件，PDF.js、OCR 引擎和中英文识别模型都随站点提供，不依赖在线 CDN。

## 发布

仓库自带 GitHub Actions 发布流程。若 Pages 尚未启用，请在仓库的 **Settings → Pages → Build and deployment** 中将 Source 设为 **GitHub Actions**；之后推送到 `main` 会自动部署。站点地址为 `https://guiminliu36-star.github.io/offline-image-workbench/`。首次在线打开后，浏览器会缓存应用与 OCR 模型；缓存完成后可断网使用。

## 功能

- 批量导入 JPG、PNG、WebP 和 GIF 图片
- 输出 WebP、JPEG 或 PNG-8 索引色
- 按目标体积迭代调整质量 / 调色板大小
- 分屏查看原图与压缩结果
- 下载单张结果或打包 ZIP
- PDF 页面导出为 PNG/JPEG ZIP
- PDF 转 Word：逐页图片保真模式，或可编辑文字模式（扫描页可尝试离线中英 OCR）
- DOCX 转 PDF（尽量保留常见段落和表格；复杂 Word 样式可能变化）

PDF 页面保真 Word 会将每页作为图片嵌入，外观保留但页面内文字不可直接编辑。文字转换及 OCR 的准确度取决于 PDF 本身，扫描件 OCR 结果应人工校对。

第三方依赖与许可证见 [`THIRD_PARTY_NOTICES.md`](THIRD_PARTY_NOTICES.md)。

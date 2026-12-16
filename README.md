# 像素工坊

一个离线优先的图片与文档工作台。打开 `index.html` 后可在图片压缩和文档转换工作区间切换，不需要离开主页面；文档工作区也可通过 `documents.html` 独立访问。GitHub Actions 使用 `npm ci` 构建并部署静态文件，PDF.js、OCR 引擎和中英文识别模型都随站点提供，不依赖在线 CDN。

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

PDF→Word 默认提取可编辑文字，并对扫描页或疑似乱码页尝试中英离线 OCR。页面保真 Word 会将每页作为图片嵌入，外观保留但文字不可直接编辑。为避免浏览器 PDF 字体缺失造成中文乱码，Word→PDF 使用页面图像渲染（PDF 视觉可读，但文字不可搜索或复制）。文字转换/OCR 准确度及复杂排版还原程度受原文件影响，OCR 结果应人工校对。

第三方依赖与许可证见 [`THIRD_PARTY_NOTICES.md`](THIRD_PARTY_NOTICES.md)。

# 像素工坊

一个无需构建工具、无需第三方依赖的离线图片压缩工作台。主应用完整包含在 `index.html` 中；`sw.js` 负责首次访问后的离线缓存。

## 发布

仓库自带 GitHub Actions 发布流程。若 Pages 尚未启用，请在仓库的 **Settings → Pages → Build and deployment** 中将 Source 设为 **GitHub Actions**；之后推送到 `main` 会自动部署。站点地址为 `https://guiminliu36-star.github.io/offline-image-workbench/`。首次在线打开后，浏览器会缓存工作台；之后可断网继续使用。图片压缩和 ZIP 打包均在浏览器本地完成。

## 功能

- 批量导入 JPG、PNG、WebP 和 GIF 图片
- 输出 WebP、JPEG 或 PNG-8 索引色
- 按目标体积迭代调整质量 / 调色板大小
- 分屏查看原图与压缩结果
- 下载单张结果或打包 ZIP

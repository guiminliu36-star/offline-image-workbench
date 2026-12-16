import * as pdfjs from "pdfjs-dist/legacy/build/pdf.mjs";
import mammoth from "mammoth/mammoth.browser";
import { Document, ImageRun, Packer, Paragraph, TextRun, AlignmentType, SectionType } from "docx";
import JSZip from "jszip";
import { createWorker } from "tesseract.js";
import { jsPDF } from "jspdf";

pdfjs.GlobalWorkerOptions.workerSrc = new URL("./pdf.worker.min.mjs", import.meta.url).href;

const $ = id => document.getElementById(id);
const tabs = [...document.querySelectorAll(".tab")];
const state = { mode: "pdf-image", file: null, busy: false, previewUrls: [] };
const fmtBytes = bytes => bytes < 1024 * 1024 ? `${(bytes / 1024).toFixed(0)} KB` : `${(bytes / 1048576).toFixed(1)} MB`;

function updateMode() {
  const isDocx = state.mode === "docx-pdf";
  $("inputLabel").textContent = isDocx ? "选择 Word 文档（.docx）" : "选择 PDF 文件";
  $("inputNote").textContent = isDocx ? "将文档在本机转换为 PDF" : "支持 PDF → 图片与 PDF → Word";
  $("file").accept = isDocx ? ".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" : "application/pdf";
  $("formatOption").hidden = state.mode !== "pdf-image";
  $("qualityOption").hidden = state.mode !== "pdf-image";
  $("wordModeOption").hidden = state.mode !== "pdf-docx";
  $("ocrOption").hidden = state.mode !== "pdf-docx";
  $("pdfQualityOption").hidden = state.mode === "docx-pdf";
  $("convert").textContent = isDocx ? "转换为 PDF" : state.mode === "pdf-image" ? "导出页面图片 ZIP" : "转换为 Word";
  $("convert").disabled = !state.file || state.busy;
}

function setStatus(message, isError = false) {
  $("status").textContent = message;
  $("status").classList.toggle("error", isError);
}

function clearPreviews() {
  for (const url of state.previewUrls) URL.revokeObjectURL(url);
  state.previewUrls = [];
  $("preview").replaceChildren();
}

function progress(current, total) {
  $("progress").hidden = false;
  $("bar").style.width = `${Math.max(0, Math.min(100, Math.round(current / total * 100)))}%`;
}

function download(blob, name) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = name;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

function fileBaseName(name) {
  return name.replace(/\.[^.]+$/, "").replace(/[\\/:*?"<>|]+/g, "_") || "converted";
}

function canvasToBlob(canvas, type, quality) {
  return new Promise((resolve, reject) => canvas.toBlob(
    blob => blob ? resolve(blob) : reject(new Error("浏览器无法编码此图片")),
    type,
    quality
  ));
}

async function loadPdf(file) {
  const data = new Uint8Array(await file.arrayBuffer());
  const loadingTask = pdfjs.getDocument({
    data,
    cMapUrl: new URL("./cmaps/", import.meta.url).href,
    cMapPacked: true,
    standardFontDataUrl: new URL("./standard_fonts/", import.meta.url).href
  });
  return { pdf: await loadingTask.promise, destroy: () => loadingTask.destroy() };
}

async function renderPage(pdf, pageNumber, scale) {
  const page = await pdf.getPage(pageNumber);
  const viewport = page.getViewport({ scale });
  const canvas = document.createElement("canvas");
  canvas.width = Math.ceil(viewport.width);
  canvas.height = Math.ceil(viewport.height);
  const context = canvas.getContext("2d", { alpha: false });
  if (!context) throw new Error("浏览器无法创建画布");
  context.fillStyle = "#fff";
  context.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvasContext: context, viewport, canvas }).promise;
  return { canvas, page, viewport };
}

async function pdfToImages(file) {
  const { pdf, destroy } = await loadPdf(file);
  const type = $("imageFormat").value;
  const extension = type === "image/jpeg" ? "jpg" : "png";
  const quality = Number($("imageQuality").value);
  const scale = Number($("pdfQuality").value);
  const zip = new JSZip();
  $("preview").replaceChildren();

  try {
    for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber++) {
      setStatus(`正在渲染第 ${pageNumber}/${pdf.numPages} 页…`);
      const { canvas, page } = await renderPage(pdf, pageNumber, scale);
      const blob = await canvasToBlob(canvas, type, quality);
      zip.file(`${fileBaseName(file.name)}-${String(pageNumber).padStart(3, "0")}.${extension}`, blob);
      if (pageNumber <= 6) {
        const image = document.createElement("img");
        image.alt = `第 ${pageNumber} 页预览`;
        image.src = URL.createObjectURL(blob);
        state.previewUrls.push(image.src);
        $("preview").append(image);
      }
      page.cleanup();
      canvas.width = 0;
      canvas.height = 0;
      progress(pageNumber, pdf.numPages);
    }
    const archive = await zip.generateAsync({ type: "blob", compression: "DEFLATE", compressionOptions: { level: 4 } });
    download(archive, `${fileBaseName(file.name)}-images.zip`);
    setStatus(`完成：${pdf.numPages} 页，ZIP ${fmtBytes(archive.size)}。`);
  } finally {
    await destroy();
  }
}

function groupPdfText(items) {
  const lines = [];
  for (const item of items) {
    if (!item.str || !item.str.trim()) continue;
    const y = Math.round(item.transform[5] / 3) * 3;
    let line = lines.find(candidate => Math.abs(candidate.y - y) <= 3);
    if (!line) {
      line = { y, parts: [] };
      lines.push(line);
    }
    line.parts.push({ x: item.transform[4], text: item.str });
  }
  return lines
    .sort((a, b) => b.y - a.y)
    .map(line => line.parts.sort((a, b) => a.x - b.x).map(part => part.text).join(" ").trim())
    .filter(Boolean);
}

async function extractPageText(page) {
  const content = await page.getTextContent();
  return groupPdfText(content.items);
}

async function createOcrWorker() {
  const options = {
    workerPath: new URL("./tesseract-worker.min.js", import.meta.url).href,
    corePath: new URL("./tess-core/", import.meta.url).href,
    langPath: new URL("./lang/", import.meta.url).href,
    workerBlobURL: false,
    gzip: true,
    logger: message => {
      if (message.status === "loading language traineddata") {
        setStatus(`正在加载离线中文/英文 OCR 模型… ${Math.round((message.progress || 0) * 100)}%`);
      } else if (message.status === "recognizing text") {
        setStatus(`正在识别扫描文字… ${Math.round((message.progress || 0) * 100)}%`);
      }
    }
  };
  return createWorker("chi_sim+eng", 1, options);
}

async function pdfToDocx(file) {
  const { pdf, destroy } = await loadPdf(file);
  const visual = $("wordMode").value === "visual";
  const doOcr = !visual && $("useOcr").checked;
  const paragraphs = [];
  const visualSections = [];
  let ocrWorker = null;
  let extractedPages = 0;
  let ocrPages = 0;

  try {
    if (doOcr) ocrWorker = await createOcrWorker();
    for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber++) {
      setStatus(`正在处理 PDF 第 ${pageNumber}/${pdf.numPages} 页…`);
      if (visual) {
        const { canvas, page: renderedPage } = await renderPage(pdf, pageNumber, 2);
        const image = new Uint8Array(await (await canvasToBlob(canvas, "image/png")).arrayBuffer());
        visualSections.push({
          properties: {
            type: SectionType.NEXT_PAGE,
            page: {
              size: { width: canvas.width * 10, height: canvas.height * 10 },
              margin: { top: 0, right: 0, bottom: 0, left: 0 }
            }
          },
          children: [new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 0, after: 0 },
            children: [new ImageRun({
              data: image,
              transformation: { width: Math.round(canvas.width * 2 / 3), height: Math.round(canvas.height * 2 / 3) }
            })]
          })]
        });
        renderedPage.cleanup();
        canvas.width = 0;
        canvas.height = 0;
      } else {
        const page = await pdf.getPage(pageNumber);
        let lines = await extractPageText(page);
        const hasUsableText = lines.join("").replace(/\s/g, "").length >= 20;
        if (hasUsableText) extractedPages++;
        if (!hasUsableText && ocrWorker) {
          const { canvas } = await renderPage(pdf, pageNumber, 2);
          const result = await ocrWorker.recognize(canvas);
          const recognized = result.data.text.split(/\r?\n/).map(line => line.trim()).filter(Boolean);
          if (recognized.length) {
            lines = recognized;
            ocrPages++;
          }
          canvas.width = 0;
          canvas.height = 0;
        }
        page.cleanup();
        for (const [lineIndex, line] of lines.entries()) {
          paragraphs.push(new Paragraph({
            pageBreakBefore: pageNumber > 1 && lineIndex === 0,
            children: [new TextRun(line)]
          }));
        }
      }
      progress(pageNumber, pdf.numPages);
    }
  } finally {
    try {
      if (ocrWorker) await ocrWorker.terminate();
    } finally {
      await destroy();
    }
  }

  if (!visual && paragraphs.length === 0) {
    throw new Error("没有检测到可转换的文字。请尝试页面保真模式，或确认扫描件可辨认。");
  }
  const doc = new Document({
    sections: visual
      ? visualSections
      : [{
          properties: { page: { margin: { top: 720, right: 720, bottom: 720, left: 720 } } },
          children: paragraphs.length ? paragraphs : [new Paragraph("")]
        }]
  });
  const blob = await Packer.toBlob(doc);
  download(blob, `${fileBaseName(file.name)}${visual ? "-visual" : "-editable"}.docx`);
  setStatus(visual
    ? `完成：${pdf.numPages} 页已嵌入 Word 图片，版面外观保留。页面文字不可直接编辑。`
    : `完成：${pdf.numPages} 页；${extractedPages} 页提取到文字，${ocrPages} 页由 OCR 识别。请校对 OCR 结果。`);
}

async function docxToPdf(file) {
  const result = await mammoth.convertToHtml({ arrayBuffer: await file.arrayBuffer() });
  if (!result.value.trim()) throw new Error("文档中没有可转换的内容");
  const container = document.createElement("article");
  container.className = "docx-render";
  container.innerHTML = result.value;
  container.style.cssText = "position:fixed;left:0;top:0;width:794px;min-height:1122px;padding:52px 60px;background:#fff;color:#111;z-index:-1;font:16px/1.55 Arial,'Microsoft YaHei',sans-serif;overflow-wrap:anywhere";
  const style = document.createElement("style");
  style.textContent = ".docx-render h1,.docx-render h2,.docx-render h3{line-height:1.25}.docx-render table{border-collapse:collapse;width:100%;margin:12px 0}.docx-render td,.docx-render th{border:1px solid #888;padding:5px}.docx-render img{max-width:100%;height:auto}.docx-render p{margin:0 0 10px}";
  document.head.append(style);
  document.body.append(container);
  try {
    setStatus("正在排版并生成 PDF…");
    const pdf = new jsPDF({ orientation: "portrait", unit: "pt", format: "a4", compress: true });
    await pdf.html(container, {
      x: 0,
      y: 0,
      width: 595.28,
      windowWidth: 794,
      autoPaging: "text",
      html2canvas: { scale: 1.5, useCORS: false, logging: false }
    });
    const blob = pdf.output("blob");
    download(blob, `${fileBaseName(file.name)}.pdf`);
    const warnings = result.messages.length ? `\n提示：有 ${result.messages.length} 处 Word 样式未能完全保留。` : "";
    setStatus(`完成：PDF ${fmtBytes(blob.size)}。${warnings}`);
  } finally {
    container.remove();
    style.remove();
  }
}

tabs.forEach(tab => tab.addEventListener("click", () => {
  tabs.forEach(item => item.classList.toggle("active", item === tab));
  state.mode = tab.dataset.mode;
  state.file = null;
  $("file").value = "";
  clearPreviews();
  setStatus("");
  updateMode();
}));

$("file").addEventListener("change", event => {
  state.file = event.target.files?.[0] || null;
  clearPreviews();
  setStatus(state.file ? `已选择：${state.file.name}（${fmtBytes(state.file.size)}）` : "");
  updateMode();
});

$("convert").addEventListener("click", async () => {
  if (!state.file || state.busy) return;
  state.busy = true;
  $("convert").disabled = true;
  clearPreviews();
  $("bar").style.width = "0%";
  $("progress").hidden = false;
  try {
    if (state.mode === "pdf-image") await pdfToImages(state.file);
    else if (state.mode === "pdf-docx") await pdfToDocx(state.file);
    else await docxToPdf(state.file);
  } catch (error) {
    console.error("Document conversion failed", error);
    setStatus(`转换失败：${error.message || "未知错误"}`, true);
  } finally {
    state.busy = false;
    updateMode();
    setTimeout(() => { $("progress").hidden = true; }, 800);
  }
});

updateMode();

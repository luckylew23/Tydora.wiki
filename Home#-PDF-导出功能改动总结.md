# PDF 导出功能改动总结


方案: MD → DOCX → PDF 架构改造

### 改造原因
MD → HTML → PDF 导出因为经过图片转换导致输出文件过大，远超docx
最终方案
**复用已有的 DOCX 导出管线（`docx` npm 包，排版质量好），再通过 Word COM / LibreOffice headless 转为 PDF。**

### 修改文件清单

| 文件 | 改动类型 |
|------|----------|
| `src-tauri/src/lib.rs` | 新增 `convert_docx_to_pdf` 命令 |
| `src/export/index.ts` | 重写 PDF 分支（build + save） |
| `src/App.tsx` | 传入 `filePath`（第一阶段保留） |
| `src/components/ExportPreviewDialog.tsx` | 传入 `filePath`（第一阶段保留） |

> **注意：** `src-tauri/src/pdf_export.rs` 已删除，`Cargo.toml` 中 `pulldown-cmark` / `printpdf` / `ab_glyph` 三个依赖已移除。

---

## 代码改动详情

### 1. `src-tauri/src/lib.rs` — 新增 `convert_docx_to_pdf` 命令

```rust
/// DOCX → PDF 转换（优先 Word COM 自动化，回退 LibreOffice headless）
#[tauri::command]
fn convert_docx_to_pdf(docx_path: String, pdf_path: String) -> Result<(), String> {
    let pdf_dir = std::path::Path::new(&pdf_path)
        .parent()
        .map(|p| p.to_string_lossy().to_string())
        .unwrap_or_else(|| ".".to_string());

    // 1. 尝试 Microsoft Word COM 自动化
    let word_ok = {
        let ps_script = format!(
            "$ErrorActionPreference = 'Stop'; \
             try {{ \
                 $word = New-Object -ComObject Word.Application; \
                 $word.Visible = $false; \
                 $doc = $word.Documents.Open($env:DOCX_PATH); \
                 $doc.SaveAs2($env:PDF_PATH, 17); \
                 $doc.Close(); \
                 $word.Quit(); \
                 [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null; \
             }} catch {{ \
                 Write-Error $_.Exception.Message; \
                 exit 1; \
             }}",
        );
        Command::new("powershell")
            .env("DOCX_PATH", &docx_path)
            .env("PDF_PATH", &pdf_path)
            .args(["-NoProfile", "-NonInteractive", "-Command", &ps_script])
            .output()
            .map(|o| o.status.success())
            .unwrap_or(false)
    };
    if word_ok {
        return Ok(());
    }

    // 2. 回退到 LibreOffice headless
    let soffice_candidates = [
        "soffice",
        "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
        "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe",
    ];
    for candidate in &soffice_candidates {
        let output = Command::new(candidate)
            .args([
                "--headless",
                "--convert-to", "pdf",
                "--outdir", &pdf_dir,
                &docx_path,
            ])
            .output();
        if let Ok(output) = output {
            if output.status.success() {
                // LibreOffice 生成同名 .pdf，需重命名到目标路径
                let docx_stem = std::path::Path::new(&docx_path)
                    .file_stem()
                    .map(|s| s.to_string_lossy().to_string())
                    .unwrap_or_else(|| "output".to_string());
                let generated_pdf = std::path::Path::new(&pdf_dir)
                    .join(format!("{}.pdf", docx_stem));
                if generated_pdf.to_string_lossy() != pdf_path {
                    let _ = std::fs::remove_file(&pdf_path);
                    std::fs::rename(&generated_pdf, &pdf_path)
                        .map_err(|e| format!("重命名 PDF 失败: {}", e))?;
                }
                return Ok(());
            }
        }
    }

    Err("PDF 转换失败：未找到 Microsoft Word 或 LibreOffice。\n请安装以下任一软件后重试：\n1. Microsoft Word (Office)\n2. LibreOffice (https://www.libreoffice.org/download/)".to_string())
}
```

**invoke_handler 注册：**

```rust
.invoke_handler(tauri::generate_handler![
    // ...
    create_export_file,
    append_export_file,
    convert_docx_to_pdf,   // ← 新增
    // ...
])
```

**设计要点：**

| 要点 | 说明 |
|------|------|
| Word COM 优先 | Windows 用户大多装有 Office，转换质量最高 |
| 环境变量传路径 | 通过 `env("DOCX_PATH")` / `env("PDF_PATH")` 避免路径转义问题 |
| `SaveAs2(path, 17)` | 17 = `wdFormatPDF`，Word 原生 PDF 导出 |
| LibreOffice 回退 | `soffice --headless --convert-to pdf --outdir <dir> <file>` |
| LibreOffice 重命名 | soffice 输出同名 .pdf 到 `--outdir`，需 `rename` 到用户选定的路径 |
| 错误提示 | 两个引擎都不可用时返回安装指引 |

---

### 2. `src/export/index.ts` — 前端 PDF 分支重写

#### 2.1 新增 import

```typescript
import { writeFile, remove } from "@tauri-apps/plugin-fs";      // 新增 remove
import { dirname, join, tempDir } from "@tauri-apps/api/path";  // 新增 tempDir
```

#### 2.2 ExportContext（第一阶段保留）

```typescript
export interface ExportContext {
  getContentElement: () => HTMLElement | null;
  themeName: string;
  title: string;
  /** 原始文件完整路径，用于推导默认保存目录 */
  filePath?: string;
}
```

#### 2.3 prepareExportElement — PDF 也强制浅色主题

```typescript
// 修改前：
const { container, cleanup } = prepareExportElement(raw, ctx.themeName, format === "docx");
// 修改后：
const { container, cleanup } = prepareExportElement(raw, ctx.themeName, format === "docx" || format === "pdf");
```

**原因：** PDF 复用 DOCX 导出管线，DOCX 要求浅色主题以避免暗色背景下文字不可见。

#### 2.4 buildExportArtifact — PDF 分支：生成 DOCX 二进制 + 预览

```typescript
case "pdf": {
  // MD → DOCX → PDF：复用 DOCX 导出管线生成 Word 二进制，再由 Rust 转为 PDF
  const { exportDocxBytes } = await import("./docx");
  await rasterizeMermaidSvgsForDocx(raw);
  const docxBytes = await exportDocxBytes(raw);
  replaceTaskCheckboxesWithSvg(container);
  const previewPng = await renderToPng(container, bg);
  return { content: docxBytes, previewHtml: htmlDoc, previewPng };
}
```

**说明：**
- `content` 是 DOCX 二进制（`Uint8Array`），不是 HTML 字符串
- 与 DOCX 导出共享 `exportDocxBytes` + `rasterizeMermaidSvgsForDocx`，确保排版一致
- `previewPng` / `previewHtml` 供预览对话框使用

#### 2.5 saveExportArtifact — PDF 分支：临时 DOCX → Rust 转换 → 清理

```typescript
if (format === "pdf") {
  // MD → DOCX → PDF：content 是 DOCX 二进制，先写临时文件再调 Rust 转换
  const docxBytes = typeof content === "string"
    ? new TextEncoder().encode(content)
    : content;
  const tmpDir = await tempDir();
  const tempDocx = await join(tmpDir, `tydora_export_${Date.now()}.docx`);
  await writeFile(tempDocx, docxBytes);

  const meta = EXPORT_FORMATS.pdf;
  let defaultPath: string;
  if (filePath) {
    try {
      const dir = await dirname(filePath);
      defaultPath = await join(dir, `${sanitizeFileName(title)}.${meta.ext}`);
    } catch {
      defaultPath = `${sanitizeFileName(title)}.${meta.ext}`;
    }
  } else {
    defaultPath = `${sanitizeFileName(title)}.${meta.ext}`;
  }
  const savedPath = await save({ defaultPath, filters: meta.filters });
  if (!savedPath) {
    try { await remove(tempDocx); } catch {}
    return null;
  }
  try {
    await invoke("convert_docx_to_pdf", { docxPath: tempDocx, pdfPath: savedPath });
  } finally {
    try { await remove(tempDocx); } catch {}
  }
  return savedPath;
}
```

**流程：**

| 步骤 | 操作 |
|------|------|
| 1 | 将 DOCX 二进制写入系统临时目录（`tempDir()` + 时间戳防冲突） |
| 2 | 弹出保存对话框，默认路径 = 源文件目录 + 原文件名.pdf |
| 3 | 调用 Rust `convert_docx_to_pdf` 命令（Word COM / LibreOffice） |
| 4 | 无论成功失败，`finally` 中删除临时 DOCX 文件 |
| 5 | 返回 PDF 保存路径（供 `onSaveSuccess` 打开文件） |

---

### 3. `src/App.tsx` — 传入 filePath（第一阶段保留）

```typescript
const artifact = await buildExportArtifact(format, {
  getContentElement: () => editorHandleRef.current?.getContentElement() ?? null,
  themeName: theme,
  title: title.replace(/\.[^.]+$/, ""),
  filePath: fileName && typeof fileName === "string" ? fileName : undefined,
});
```

```tsx
<ExportPreviewDialog
  format={exportPreview.format}
  artifact={exportPreview.artifact}
  title={title.replace(/\.[^.]+$/, "")}
  filePath={fileName && typeof fileName === "string" ? fileName : undefined}
  onClose={() => setExportPreview(null)}
  onSaveSuccess={(savedPath) => {
    setExportPreview(null);
    invoke("open_file", { filePath: savedPath });
  }}
/>
```

---

### 4. `src/components/ExportPreviewDialog.tsx` — filePath 传递（第一阶段保留）

```typescript
interface ExportPreviewDialogProps {
  format: ExportFormat;
  artifact: BuiltArtifact;
  title: string;
  filePath?: string;          // ← 第一阶段新增
  onClose: () => void;
  onSaveSuccess?: (savedPath: string) => void;
}

export function ExportPreviewDialog({ format, artifact, title, filePath, onClose, onSaveSuccess }: ExportPreviewDialogProps) {
  // ...
  const handleConfirm = useCallback(async () => {
    // ...
    const path = await saveExportArtifact(format, artifact.content, title, filePath);
    // ...
  }, [saving, format, artifact.content, title, filePath, onClose, onSaveSuccess]);
}
```

---

## 完整数据流

```
用户点击导出 PDF
  │
  ├─→ App.tsx: handleExport("pdf")
  │     │ fileName = "D:\notes\my-note.md"
  │     │
  │     └─→ buildExportArtifact("pdf", { getContentElement, themeName, title, filePath })
  │           │
  │           ├─→ prepareExportElement(raw, theme, forceLight=true)
  │           ├─→ inlineImages(raw)
  │           ├─→ rasterizeMermaidSvgsForDocx(raw)     ← Mermaid SVG → 图片
  │           ├─→ exportDocxBytes(raw)                 ← DOM → DOCX 二进制
  │           ├─→ renderToPng(container)               ← 预览图
  │           └─→ return { content: docxBytes, previewHtml, previewPng }
  │
  ├─→ setExportPreview({ format: "pdf", artifact })
  │
  └─→ <ExportPreviewDialog filePath={fileName} ... />
        │
        └─→ 用户点击确认 → saveExportArtifact("pdf", docxBytes, title, filePath)
              │
              ├─→ writeFile(tempDir/tydora_export_xxx.docx, docxBytes)  ← 写临时 DOCX
              ├─→ save({ defaultPath: dirname(filePath) + title.pdf })  ← 弹保存对话框
              ├─→ invoke("convert_docx_to_pdf", { docxPath, pdfPath })  ← Rust 转换
              │     ├─→ 尝试 Word COM: PowerShell + SaveAs2(path, 17)
              │     └─→ 回退 LibreOffice: soffice --headless --convert-to pdf
              ├─→ remove(tempDir/tydora_export_xxx.docx)               ← 清理临时文件
              └─→ return savedPath
                    │
                    └─→ onSaveSuccess → invoke("open_file", { filePath: savedPath })
```

---

## 两种方案对比

| 对比项 | 浏览器打印（原方案） | MD → DOCX → PDF（优化方案） |
|--------|----------------------|---------------------------|
| 用户操作 | 打开打印对话框 → 选"另存为 PDF" → 选路径 | 直接选保存路径 → 点确认 |
| 排版质量 | CSS 驱动，浏览器可忽略分页规则 | Word/LibreOffice 原生排版引擎 |
| 中文字体 | 依赖系统字体 | 字体嵌入 PDF（Word/LibreOffice 处理） |
| 依赖 | 无额外依赖 | 需安装 Word 或 LibreOffice |
| 保存路径 | 无法控制（浏览器决定） | 弹出保存对话框，默认源文件目录 |
| 返回值 | `null`（无法获取路径） | 保存路径字符串 |
| 代码量 | ~60 行（iframe + onload + fallback） | ~30 行（writeFile + invoke + remove） |

---


## 问题与修复对照表

| # | 问题 | 阶段 | 修复方式 |
|---|------|------|----------|
| 1 | PDF 只输出一页 | 一阶段 | iframe 改为 210mm 宽（已随打印逻辑移除） |
| 2 | 浏览器默认页眉页脚 | 一阶段 | `@page { margin: 0 }`（已随打印逻辑移除） |
| 3 | 无自定义页眉 | 一阶段 | `.print-header` div（已随打印逻辑移除） |
| 4 | 打印退出报错 removeChild | 一阶段 | `printed` 标志位（已随打印逻辑移除） |
| 5 | 默认保存路径未指向源文件目录 | 一阶段 | Tauri `dirname()` + `join()` **（保留）** |
| 6 | 默认文件名未使用原文件名 | 一阶段 | `sanitizeFileName(title)` **（保留）** |
| 7 | 浏览器打印体验差 | 二阶段 | 改为 MD → DOCX → PDF，直接弹保存对话框 |
| 8 | 纯 Rust PDF 内容空白 | 中间尝试 | 回退，改用 DOCX → PDF 方案 |

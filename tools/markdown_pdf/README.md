# Markdown 转 PDF

这套工具的目标不是“随便导出一个 PDF”，而是尽量保持 Markdown 阅读器里的排版感觉。

## 原理

1. 用统一的 Markdown 渲染器把 `.md` 转成 HTML。
2. 用 [style.css](./style.css) 控制排版，这个文件就是“渲染体系”。
3. 用浏览器内核把 HTML 打印成 PDF。

如果你想让 PDF 和你的 Markdown 阅读器更像，核心不是改脚本，而是继续微调 [style.css](./style.css)。

## 安装

```bash
cd tools/markdown_pdf
npm install
```

## 导出三份实操手册

```bash
cd tools/markdown_pdf
npm run render:handouts
```

生成结果会放在 `exports/pdf_handouts/`。

## 导出任意 Markdown 文件

```bash
cd tools/markdown_pdf
npm run render -- ../../docs/supporting/05_学员实操手册_第一批_浅层体验.md
```

## 自定义样式

```bash
cd tools/markdown_pdf
npm run render -- ../../docs/supporting/05_学员实操手册_第一批_浅层体验.md --stylesheet ./style.css
```

如果你手头有 Markdown 阅读器对应的 CSS，也可以直接替换这份样式文件。

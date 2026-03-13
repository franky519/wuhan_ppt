#!/usr/bin/env node

const fs = require("fs/promises");
const path = require("path");
const MarkdownIt = require("markdown-it");
const puppeteer = require("puppeteer");

const md = new MarkdownIt({
  html: true,
  linkify: true,
  typographer: false,
  breaks: false,
});

function parseArgs(argv) {
  const args = {
    inputs: [],
    outDir: path.resolve(__dirname, "../../exports/pdf_handouts"),
    stylesheet: path.resolve(__dirname, "style.css"),
  };

  for (let i = 0; i < argv.length; i += 1) {
    const current = argv[i];

    if (current === "--out-dir") {
      args.outDir = path.resolve(process.cwd(), argv[i + 1]);
      i += 1;
      continue;
    }

    if (current === "--stylesheet") {
      args.stylesheet = path.resolve(process.cwd(), argv[i + 1]);
      i += 1;
      continue;
    }

    args.inputs.push(path.resolve(process.cwd(), current));
  }

  return args;
}

function escapeHtml(value) {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function buildHtml({ title, bodyHtml, stylesheet }) {
  return `<!doctype html>
<html lang="zh-CN">
  <head>
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>${escapeHtml(title)}</title>
    <style>${stylesheet}</style>
  </head>
  <body>
    <main class="markdown-body">
      ${bodyHtml}
    </main>
  </body>
</html>`;
}

async function renderFile(browser, inputPath, outDir, stylesheet) {
  const source = await fs.readFile(inputPath, "utf8");
  const title = path.basename(inputPath, path.extname(inputPath));
  const html = buildHtml({
    title,
    bodyHtml: md.render(source),
    stylesheet,
  });

  const page = await browser.newPage();

  await page.setContent(html, {
    waitUntil: "networkidle0",
  });

  await page.emulateMediaType("screen");

  const outputPath = path.join(outDir, `${title}.pdf`);

  await page.pdf({
    path: outputPath,
    format: "A4",
    printBackground: true,
    preferCSSPageSize: true,
    margin: {
      top: "14mm",
      right: "12mm",
      bottom: "16mm",
      left: "12mm",
    },
  });

  await page.close();

  return outputPath;
}

async function main() {
  const { inputs, outDir, stylesheet: stylesheetPath } = parseArgs(
    process.argv.slice(2)
  );

  if (inputs.length === 0) {
    console.error(
      "Usage: node render.js <file1.md> [file2.md ...] [--out-dir <dir>] [--stylesheet <css>]"
    );
    process.exit(1);
  }

  await fs.mkdir(outDir, { recursive: true });
  const stylesheet = await fs.readFile(stylesheetPath, "utf8");

  const browser = await puppeteer.launch({
    headless: true,
    args: [
      "--no-sandbox",
      "--disable-setuid-sandbox",
      "--disable-dev-shm-usage",
      "--disable-breakpad",
      "--disable-crash-reporter",
      "--no-zygote",
    ],
  });

  try {
    for (const inputPath of inputs) {
      const outputPath = await renderFile(browser, inputPath, outDir, stylesheet);
      console.log(`Rendered ${path.relative(process.cwd(), outputPath)}`);
    }
  } finally {
    await browser.close();
  }
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});

#!/usr/bin/env node
/**
 * check-issue.js（公文）—— 发行规格机检：文种、收尾、篇幅。
 * 用法：node checks/check-issue.js <文件.docx> [--pdf <pdf>] [--strict]
 * 版面与字体仍由 check-doc / check-pdf 管；这里只管「发出去是什么形状」。
 */
"use strict";
const fs = require("fs");
const path = require("path");
const JSZip = require("jszip");
const { spawnSync } = require("child_process");
const { SPECS } = require("./issue-specs");

const args = process.argv.slice(2);
const file = args.find((a) => !a.startsWith("--") && /\.docx$/i.test(a));
const strict = args.includes("--strict");
const pi = args.indexOf("--pdf");
const pdf = pi >= 0 ? args[pi + 1] : null;
if (!file) { console.error("用法：node check-issue.js <文件.docx> [--pdf <pdf>] [--strict]"); process.exit(2); }

async function main() {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const xml = await zip.file("word/document.xml").async("string");
  checkIssue(xml);
}

function checkIssue(xml) {
  const paras = [];
  for (const p of xml.split("</w:p>")) {
    const t = [...p.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join("").trim();
    if (t) paras.push(t);
  }
  const text = paras.join("\n");
  const flat = text.replace(/\s+/g, "");

  // 文种：标题里以公文四类收尾的短段（「关于……的报告」）。
  let type = null;
  for (const p of paras.slice(0, 12)) {
    const s = p.replace(/\s+/g, "");
    if (s.length <= 40) {
      const m = s.match(/(报告|请示|函|纪要)$/);
      if (m) { type = m[1]; break; }
    }
  }
  const name = path.basename(file);
  if (!type) { console.log(`发行规格跳过　${name}：标题不以公文文种收尾`); process.exit(0); }
  const spec = SPECS[type];

  const hits = [];
  if (spec.closing) {
    const ok = spec.closingPos === "any"
      ? spec.closing.some((c) => flat.includes(c.replace(/\s+/g, "")))
      : (() => {
          let end = paras.length;
          const cut = paras.findIndex((p) => /^(主题词|抄送|印发)/.test(p.replace(/\s+/g, "")));
          if (cut > 0) end = cut;
          return paras.slice(Math.max(0, end - 4), end).some((p) => spec.closing.some((c) => p.replace(/\s+/g, "").includes(c.replace(/\s+/g, ""))));
        })();
    if (!ok) hits.push(`收尾：没有「${spec.closing.join("」或「")}」`);
  }
  for (const kw of spec.require) if (!flat.includes(kw)) hits.push(`必备：缺「${kw}」`);

  let pages = null;
  if (pdf && fs.existsSync(pdf)) {
    const r = spawnSync(process.platform === "win32" ? "python" : "python3", ["-c", "import sys,pymupdf;print(len(pymupdf.open(sys.argv[1])))", pdf], { encoding: "utf8" });
    if (r.status === 0) pages = Number((r.stdout || "").trim());
  }
  if (pages && spec.pages) {
    const [lo, hi] = spec.pages;
    if (pages < lo || pages > hi) hits.push(`篇幅：${pages} 页，超出 ${lo}–${hi} 页`);
  }
  const head = `发行规格　${type}（${spec.pages[0]}–${spec.pages[1]} 页）`;
  if (!hits.length) { console.log(`${head}　通过${pages ? `，${pages} 页` : ""}`); process.exit(0); }
  console.log(`${head}　${hits.length} 处`);
  for (const h of hits) console.log("  · " + h);
  process.exit(strict ? 1 : 0);
}

main().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});

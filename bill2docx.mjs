#!/usr/bin/env node
// bill2docx — turn a New York State bill PDF into a clean, editable Word file.
//
// Usage:
//   node bill2docx.mjs <bill.pdf> [-o out.docx] [--no-page-markers]
//                      [--font "Times New Roman"] [--dump blocks.json]
//
// Requires: poppler's `pdftotext` on PATH, and the `docx` npm package.

import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { Document, Packer, Paragraph, TextRun, AlignmentType, BorderStyle } from 'docx';

// ───────────────────────── CLI ─────────────────────────
const argv = process.argv.slice(2);
const opt = { pageMarkers: true, font: 'Times New Roman' };
const pos = [];
for (let i = 0; i < argv.length; i++) {
  const a = argv[i];
  if (a === '-o' || a === '--out') opt.out = argv[++i];
  else if (a === '--font') opt.font = argv[++i];
  else if (a === '--dump') opt.dump = argv[++i];
  else if (a === '--no-page-markers') opt.pageMarkers = false;
  else if (a === '-h' || a === '--help') { usage(); process.exit(0); }
  else pos.push(a);
}
if (pos.length !== 1) { usage(); process.exit(1); }
opt.pdf = pos[0];
opt.out ??= path.basename(opt.pdf, path.extname(opt.pdf)) + '.docx';

function usage() {
  console.log('Usage: node bill2docx.mjs <bill.pdf> [-o out.docx] [--no-page-markers] [--font NAME] [--dump blocks.json]');
}

// ───────────────────────── 1. Extract ─────────────────────────
let raw;
try {
  raw = execFileSync('pdftotext', ['-layout', opt.pdf, '-'], { encoding: 'utf8', maxBuffer: 256 << 20 });
} catch (e) {
  console.error('Could not run pdftotext. Install poppler (macOS: brew install poppler).');
  process.exit(1);
}
const pages = raw.split('\f');

// ───────────────────────── 2. Parse ─────────────────────────
const PAGE_HEADER = /^\s*[SA]\.\s*\d+(--[A-Z])?\s+\d+\s*$/;   // "S. 1169--B   2"
const NUMBERED = /^\s?(\d{1,2})( +)(\S.*)$/;                    // " 8     (b) Artificial ..."
const PM = (n) => `⟦p${n}⟧`;

// Self-dictionary for line-end hyphens: words seen inside lines tell us whether
// "non-" + "profit" should stay hyphenated or "inter-" + "nal" should join.
const vocab = new Set();
for (const m of raw.matchAll(/\b[A-Za-z]+(?:-[A-Za-z]+)*\b/g)) vocab.add(m[0].toLowerCase());
const KEEP_HYPHEN = new Set(['machine', 'human', 'self', 'non', 'anti', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety', 'short', 'long', 'high', 'low', 'third', 'cross', 'multi']);
function joinHyphen(left, right) {
  // left ends with "word-", right starts with "rest"
  const lw = (left.match(/([A-Za-z]+)-$/) || [])[1];
  const rw = (right.match(/^([A-Za-z']+)/) || [])[1];
  if (!lw || !rw) return left + right;
  const closed = (lw + rw).toLowerCase(), open = (lw + '-' + rw).toLowerCase();
  const keep = vocab.has(open) ? true : vocab.has(closed) ? false : KEEP_HYPHEN.has(lw.toLowerCase());
  return keep ? left + right : left.slice(0, -1) + right;
}
function appendLine(buf, line) {
  line = line.trim();
  if (!buf) return line;
  if (/[A-Za-z]-$/.test(buf) && !/--$/.test(buf)) return joinHyphen(buf, line);
  return buf + ' ' + line;
}
const squash = (s) => s.replace(/\s+/g, ' ').trim();

const blocks = [];          // { kind, text }
const front = [];           // page-1 lines before the body, grouped by blank lines
const footer = [];
let cur = null, seenBody = false;
const flush = () => { if (cur) { cur.text = squash(cur.text); blocks.push(cur); cur = null; } };

pages.forEach((pg, idx) => {
  const pageNo = idx + 1;
  let chunk = [];
  const pushChunk = (arr) => { if (chunk.length) arr.push(chunk); chunk = []; };
  let pageStarted = false;
  for (const line of pg.split('\n')) {
    if (PAGE_HEADER.test(line)) continue;
    const m = line.match(NUMBERED);
    if (!m) {
      if (!line.trim()) { pushChunk(seenBody ? footer : front); continue; }
      chunk.push(line.trim());
      continue;
    }
    pushChunk(seenBody ? footer : front);
    seenBody = true;
    const indent = m[2].length, text = m[3];
    const newPage = !pageStarted && pageNo > 1; pageStarted = true;
    const marker = newPage && opt.pageMarkers ? PM(pageNo) : '';
    if (indent >= 10) {                                   // centered heading or table of contents line
      flush();
      const t = squash(text);
      blocks.push({ kind: /^(Section )?\d+(-[a-z])?\. /.test(t) ? 'toc' : 'heading', text: t });
      continue;
    }
    if (indent >= 4 || !cur) {                            // indented first line = new paragraph
      flush();
      cur = { kind: 'p', text: (marker ? marker + ' ' : '') + text.trim() };
    } else {                                              // continuation line
      if (marker) {
        // keep hyphen joins intact across the page break: "word- ⟦pN⟧ rest" -> "word+rest ⟦pN⟧"
        if (/[A-Za-z]-$/.test(cur.text) && !/--$/.test(cur.text)) {
          const jp = cur.text.length - 1;              // where the hyphen was
          const joined = appendLine(cur.text, text);
          const w = joined.slice(jp).match(/^\S*/)[0];  // the rejoined word
          cur.text = joined.slice(0, jp + w.length) + ' ' + marker + joined.slice(jp + w.length);
          continue;
        }
        cur.text += ' ' + marker;
      }
      cur.text = appendLine(cur.text, text);
    }
  }
  pushChunk(seenBody ? footer : front);
});
flush();

// Front matter → typed blocks
const frontBlocks = [];
let chamber = 'S.';
let billNo = '';
for (const c of front) {
  const joined = c.reduce((b, l) => appendLine(b, l), '');
  if (/^_+$/.test(squash(joined).replace(/\s/g, ''))) continue;
  if (/^Introduced by/.test(joined)) frontBlocks.push({ kind: 'sponsors', text: squash(joined) });
  else if (/^AN ACT/.test(joined)) frontBlocks.push({ kind: 'act', text: squash(joined) });
  else if (/^The People of the State/.test(joined)) frontBlocks.push({ kind: 'enacting', text: squash(joined) });
  else for (const l of c) {
    const t = squash(l);
    if (/^_+$/.test(t)) continue;
    if (/^IN ASSEMBLY/.test(t)) chamber = 'A.';
    if (/^\d+(--[A-Z])?$/.test(t)) billNo = t;
    frontBlocks.push({ kind: 'title', text: t });
  }
}
for (const b of frontBlocks) if (b.kind === 'title' && b.text === billNo) b.text = `${chamber} ${billNo}`;
const footBlocks = footer
  .map((c) => squash(c.reduce((b, l) => appendLine(b, l), '')))
  .filter((t) => /^EXPLANATION|^LBD/.test(t))
  .map((t) => ({ kind: 'footnote', text: t }));

const all = [...frontBlocks, ...blocks, ...footBlocks];

if (opt.dump) fs.writeFileSync(opt.dump, JSON.stringify(all, null, 1));

// ───────────────────────── 3. Render ─────────────────────────
const FONT = opt.font, IN = 1440;
const plain = (t) => t.replace(/⟦p\d+⟧ ?/g, '');   // text without page markers

function runs(text, boldPrefix = 0, base = {}) {
  const out = [];
  const parts = text.split(/(⟦p\d+⟧)/).filter(Boolean);
  let posn = 0;
  parts.forEach((part) => {
    const start = posn; posn += part.length;
    let m;
    if ((m = part.match(/^⟦p(\d+)⟧$/))) {
      out.push(new TextRun({ text: `[p. ${m[1]}]`, size: 16, color: '8A8A8A', font: FONT }));
    } else {
      const take = Math.max(0, Math.min(part.length, boldPrefix - start));
      if (take) out.push(new TextRun({ ...base, text: part.slice(0, take), bold: true, font: FONT }));
      if (take < part.length) out.push(new TextRun({ ...base, text: part.slice(take), font: FONT }));
    }
  });
  return out;
}

// Indent steps: (a) = 1, (i) = 2, (A) = 3, (I) = 4; everything else starts at the margin.
const ROMAN = /^(?:x{0,3})(?:ix|iv|v?i{0,3})$/i;
const label = (b) => (plain(b.text).match(/^\(([A-Za-z]+)\)/) || [])[1];
function level(t, idx) {
  if (/^(§|Section \d|\d+(-[a-z])?\.)/.test(t)) return 0;
  const id = (t.match(/^\(([a-z]+|[A-Z]+)\)/) || [])[1];
  if (!id) return 0;
  const upper = id === id.toUpperCase();
  const letter = upper ? 3 : 1, roman = upper ? 4 : 2;
  if (!ROMAN.test(id)) return id.length === 1 ? letter : 0;
  return isLetter(id, t, idx) ? letter : roman;
}
// (i), (v) and (x) can be letters or numerals. Whichever comes next decides: (i) then (j) is a
// letter, (i) then (ii) is a numeral. "(i) (i)" is paragraph (i) opening with subparagraph (i).
function isLetter(id, t, idx) {
  if (id.length > 1) return false;
  if (t.startsWith(`(${id}) (i)`)) return true;
  const nextLetter = String.fromCharCode(id.charCodeAt(0) + 1);
  const lower = { i: 'ii', v: 'vi', x: 'xi' }[id.toLowerCase()];
  if (!lower) return false;
  const nextRoman = id === id.toUpperCase() ? lower.toUpperCase() : lower;
  for (const b of all.slice(idx + 1)) {
    if (/^(§|\d+(-[a-z])?\.)/.test(plain(b.text))) break;   // next section or subdivision
    const l = label(b);
    if (l === nextLetter) return true;
    if (l === nextRoman) return false;
  }
  return false;
}
// Bold "§ N." plus a short catchline ("§ 105. Definitions.") when there is one.
function boldLen(text) {
  const lead = (text.match(/^⟦p\d+⟧ /) || [''])[0].length;
  const body = text.slice(lead);
  const sm = body.match(/^(§ \d+(-[a-z])?\.|Section \d+\.)/);
  if (!sm) return 0;
  let n = sm[0].length;
  const cm = body.slice(n).match(/^ ([^.;:]{1,70})\./);
  if (cm && !/\b(shall|is amended|means)\b/.test(cm[1]) && /^[A-Z]/.test(plain(cm[1]))) n += cm[0].length;
  return lead + n;
}

const children = [];
const P = (o) => children.push(new Paragraph(o));
let tocDone = false;
for (const [idx, b] of all.entries()) {
  const cur = plain(b.text);
  switch (b.kind) {
    case 'title': {
      const big = /^(STATE OF|[SA]\. \d)/.test(cur);
      const bold = big || /^IN (SENATE|ASSEMBLY)/.test(cur);
      P({ alignment: AlignmentType.CENTER, spacing: { after: big ? 120 : 60 }, children: runs(b.text, 0, { bold, size: big ? 28 : 24 }) });
      break;
    }
    case 'sponsors':
      P({ alignment: AlignmentType.JUSTIFIED, spacing: { before: 180, after: 200, line: 276 }, children: runs(b.text, 0, { size: 22 }) });
      break;
    case 'act':
      P({ spacing: { after: 200 }, children: runs(b.text, 'AN ACT'.length) });
      break;
    case 'enacting':
      P({ spacing: { after: 240 }, indent: { firstLine: IN / 2 },
        border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: 'AAAAAA', space: 8 } },
        children: runs(b.text, 0, { italics: true }) });
      break;
    case 'heading':
      P({ alignment: AlignmentType.CENTER, spacing: { before: 60, after: 60 }, keepNext: true, children: runs(b.text, 0, { bold: true }) });
      break;
    case 'toc':
      P({ indent: { left: /^Section/.test(cur) ? IN * 1.5 : IN * 1.5 + 960 }, spacing: { after: 0 }, children: runs(b.text) });
      tocDone = true;
      break;
    case 'p': {
      if (tocDone) { P({ spacing: { after: 120 }, children: [] }); tocDone = false; }
      // "Section 105. Definitions." opening a table of contents
      if (/^Section \d+\. [^.]+\.$/.test(cur) && cur.length < 60) {
        P({ indent: { left: IN * 1.5 }, spacing: { before: 60, after: 0 }, children: runs(b.text) });
        break;
      }
      const lvl = level(cur, idx);
      const bl = boldLen(b.text);
      P({
        spacing: { before: bl ? 180 : 0, after: 100, line: 288 },
        indent: lvl === 0 ? { firstLine: IN / 2 } : { left: (IN / 2) * lvl },
        children: runs(b.text, bl),
      });
      break;
    }
    case 'footnote':
      P({ spacing: { before: 60, after: 60 }, children: runs(b.text, 0, { size: 18, color: '555555' }) });
      break;
  }
}
if (opt.pageMarkers) {
  P({ spacing: { before: 120 }, children: [new TextRun({ text: 'Gray [p. N] markers show where page N of the official print begins, for page-and-line references.', size: 18, italics: true, color: '8A8A8A', font: FONT })] });
}

const doc = new Document({
  title: `${chamber} ${billNo}`,
  styles: { default: { document: { run: { font: FONT, size: 24 } } } },
  sections: [{ properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: IN, bottom: IN, left: IN, right: IN } } }, children }],
});
fs.writeFileSync(opt.out, await Packer.toBuffer(doc));
console.log(`Wrote ${opt.out} (${all.filter((b) => b.kind === 'p').length} paragraphs)`);

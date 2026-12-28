import dns from "node:dns/promises";
import net from "node:net";
import path from "node:path";
import zlib from "node:zlib";
import * as cheerio from "cheerio";
import { parse as parseCsv } from "csv-parse/sync";
import JSZip from "jszip";
import mammoth from "mammoth";
import OpenAI from "openai";
import TurndownService from "turndown";
import { gfm } from "turndown-plugin-gfm";
import { extractText, getMeta } from "unpdf";
import * as XLSX from "xlsx";

const MAX_FETCH_BYTES = 50 * 1024 * 1024;
const MAX_ZIP_FILES = 100;
const MAX_ZIP_TOTAL_BYTES = 100 * 1024 * 1024;

export class ConversionError extends Error {
  constructor(message, { status = 422, hint = "", details = "" } = {}) {
    super(message);
    this.name = this.constructor.name;
    this.status = status;
    this.hint = hint;
    this.details = details;
  }
}

function createTurndown() {
  const td = new TurndownService({
    headingStyle: "atx",
    hr: "---",
    bulletListMarker: "-",
    codeBlockStyle: "fenced",
    emDelimiter: "*",
  });
  td.use(gfm);
  td.remove(["script", "style", "noscript", "iframe", "template"]);
  return td;
}

const turndown = createTurndown();

function truncateDataUris(markdown, keepDataUris) {
  if (keepDataUris || !markdown) return markdown;
  return markdown.replace(
    /data:([a-zA-Z0-9.+/-]+)(;[a-zA-Z0-9=._-]+)*;base64,[A-Za-z0-9+/=]{80,}/g,
    (_, mime) => `data:${mime};base64...`
  );
}

function decodeText(buffer, charset) {
  if (!buffer || buffer.length === 0) return "";
  if (charset && String(charset).trim()) {
    const enc = String(charset).trim().toLowerCase();
    try {
      return new TextDecoder(enc, { fatal: false })
        .decode(buffer)
        .replace(/^\uFEFF/, "");
    } catch {
      // Fall through to auto-detection instead of failing
    }
  }
  if (buffer.length >= 2) {
    if (buffer[0] === 0xff && buffer[1] === 0xfe) {
      return new TextDecoder("utf-16le").decode(buffer).replace(/^\uFEFF/, "");
    }
    if (buffer[0] === 0xfe && buffer[1] === 0xff) {
      return new TextDecoder("utf-16be").decode(buffer).replace(/^\uFEFF/, "");
    }
  }
  const utf8 = new TextDecoder("utf-8", { fatal: false })
    .decode(buffer)
    .replace(/^\uFEFF/, "");
  // If UTF-8 produced many replacement characters, fall back to windows-1252
  const sampleLen = Math.min(utf8.length, 4096);
  let bad = 0;
  for (let i = 0; i < sampleLen; i++) {
    if (utf8.charCodeAt(i) === 0xfffd) bad++;
  }
  if (sampleLen > 0 && bad / sampleLen > 0.02) {
    try {
      return new TextDecoder("windows-1252").decode(buffer);
    } catch {
      return utf8;
    }
  }
  return utf8;
}

function escapeMdCell(value) {
  return String(value ?? "")
    .replace(/\r?\n/g, " ")
    .replace(/\|/g, "\\|")
    .trim();
}

function rowsToMarkdownTable(rows) {
  if (!rows || rows.length === 0) return "";
  const width = rows.reduce((max, r) => Math.max(max, r.length), 0);
  if (width === 0) return "";
  const norm = (r) => {
    const out = [];
    for (let i = 0; i < width; i++) out.push(escapeMdCell(r[i] ?? ""));
    return `| ${out.join(" | ")} |`;
  };
  return [
    norm(rows[0]),
    `| ${Array(width).fill("---").join(" | ")} |`,
    ...rows.slice(1).map(norm),
  ].join("\n");
}

function xmlDecode(str) {
  return String(str || "")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => {
      try {
        return String.fromCodePoint(Number(n));
      } catch {
        return "";
      }
    })
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => {
      try {
        return String.fromCodePoint(parseInt(h, 16));
      } catch {
        return "";
      }
    })
    .replace(/&amp;/g, "&");
}

function getMimeForExt(ext) {
  const map = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".webp": "image/webp",
    ".bmp": "image/bmp",
    ".svg": "image/svg+xml",
    ".tif": "image/tiff",
    ".tiff": "image/tiff",
    ".avif": "image/avif",
    ".heic": "image/heic",
    ".ico": "image/x-icon",
    ".pdf": "application/pdf",
    ".html": "text/html",
    ".htm": "text/html",
    ".json": "application/json",
    ".csv": "text/csv",
    ".tsv": "text/tab-separated-values",
    ".xml": "application/xml",
    ".txt": "text/plain",
    ".md": "text/markdown",
  };
  return map[ext] || "application/octet-stream";
}

function detectExtension(buffer, { extension, mimetype, filename } = {}) {
  let ext = (extension || "").trim().toLowerCase();
  if (ext && !ext.startsWith(".")) ext = "." + ext;
  if (ext) return ext;

  const mime = (mimetype || "").split(";")[0].trim().toLowerCase();
  const mimeMap = {
    "application/pdf": ".pdf",
    "text/html": ".html",
    "application/xhtml+xml": ".xhtml",
    "text/csv": ".csv",
    "text/tab-separated-values": ".tsv",
    "application/json": ".json",
    "application/x-ndjson": ".jsonl",
    "application/xml": ".xml",
    "text/xml": ".xml",
    "application/rss+xml": ".rss",
    "application/atom+xml": ".atom",
    "application/epub+zip": ".epub",
    "application/zip": ".zip",
    "application/x-ipynb+json": ".ipynb",
    "application/rtf": ".rtf",
    "text/rtf": ".rtf",
    "message/rfc822": ".eml",
    "text/calendar": ".ics",
    "text/vcard": ".vcf",
    "application/msword": ".doc",
    "application/vnd.oasis.opendocument.text": ".odt",
    "application/vnd.oasis.opendocument.spreadsheet": ".ods",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ".docx",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation": ".pptx",
    "application/vnd.openxmlformats-officedocument.presentationml.slideshow": ".ppsx",
    "application/vnd.ms-powerpoint.presentation.macroenabled.12": ".pptm",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ".xlsx",
    "application/vnd.ms-excel": ".xls",
    "application/vnd.ms-excel.sheet.binary.macroenabled.12": ".xlsb",
    "image/png": ".png",
    "image/jpeg": ".jpg",
    "image/gif": ".gif",
    "image/webp": ".webp",
    "image/bmp": ".bmp",
    "image/svg+xml": ".svg",
    "image/tiff": ".tiff",
    "image/x-icon": ".ico",
    "audio/mpeg": ".mp3",
    "audio/wav": ".wav",
    "audio/x-wav": ".wav",
    "audio/mp4": ".m4a",
    "audio/ogg": ".ogg",
    "audio/flac": ".flac",
    "video/mp4": ".mp4",
    "video/webm": ".webm",
    "video/quicktime": ".mov",
    "application/vnd.ms-outlook": ".msg",
    "text/plain": ".txt",
    "text/markdown": ".md",
  };
  if (mime && mimeMap[mime]) return mimeMap[mime];

  if (filename) {
    const clean = filename.split("?")[0].split("#")[0];
    const fnExt = path.extname(clean).toLowerCase();
    if (fnExt && fnExt.length <= 12) return fnExt;
  }

  // Magic byte detection
  if (buffer.length >= 4) {
    const headLatin = buffer.subarray(0, Math.min(buffer.length, 64)).toString("latin1");
    if (headLatin.includes("%PDF-")) return ".pdf";
    if (headLatin.startsWith("{\\rtf")) return ".rtf";
    if (buffer[0] === 0x89 && buffer[1] === 0x50 && buffer[2] === 0x4e && buffer[3] === 0x47)
      return ".png";
    if (buffer[0] === 0xff && buffer[1] === 0xd8 && buffer[2] === 0xff) return ".jpg";
    if (buffer.subarray(0, 3).toString("ascii") === "GIF") return ".gif";
    if (
      buffer.length >= 12 &&
      buffer.subarray(0, 4).toString("ascii") === "RIFF" &&
      buffer.subarray(8, 12).toString("ascii") === "WEBP"
    )
      return ".webp";
    if (buffer[0] === 0x42 && buffer[1] === 0x4d) return ".bmp";
    if (buffer[0] === 0x50 && buffer[1] === 0x4b) return ".zip";
    if (buffer[0] === 0xd0 && buffer[1] === 0xcf && buffer[2] === 0x11 && buffer[3] === 0xe0)
      return ".ole";
    if (buffer.subarray(0, 3).toString("ascii") === "ID3") return ".mp3";
    if (
      buffer.length >= 12 &&
      buffer.subarray(0, 4).toString("ascii") === "RIFF" &&
      buffer.subarray(8, 12).toString("ascii") === "WAVE"
    )
      return ".wav";
  }

  // Text sniffing
  const sample = buffer.subarray(0, Math.min(buffer.length, 2048));
  let nullBytes = 0;
  for (let i = 0; i < sample.length; i++) {
    if (sample[i] === 0) nullBytes++;
  }
  if (sample.length > 0 && nullBytes / sample.length < 0.05) {
    const txt = sample.toString("utf8").trimStart();
    if (/^<!doctype\s+html/i.test(txt) || /^<(html|body|div|table|h[1-6]|p)[\s>]/i.test(txt)) {
      return ".html";
    }
    if (/^<\?xml/i.test(txt) || /^<(rss|feed|opml)[\s>]/i.test(txt)) return ".xml";
    if (/^BEGIN:VCALENDAR/i.test(txt)) return ".ics";
    if (/^BEGIN:VCARD/i.test(txt)) return ".vcf";
    if (/^From:\s.+\r?\n/i.test(txt) && /^Subject:\s/im.test(txt)) return ".eml";
    if (/^[\[{]/.test(txt)) {
      try {
        const full = JSON.parse(buffer.toString("utf8"));
        if (full && typeof full === "object" && Array.isArray(full.cells) && full.nbformat) {
          return ".ipynb";
        }
        return ".json";
      } catch {
        // Not single JSON
      }
    }
    return ".txt";
  }

  return "";
}

async function sniffZipFormat(buffer) {
  try {
    const zip = await JSZip.loadAsync(buffer);
    if (zip.file("word/document.xml")) return ".docx";
    if (zip.file("ppt/presentation.xml")) return ".pptx";
    if (zip.file("xl/workbook.xml")) return ".xlsx";
    const mimeFile = zip.file("mimetype");
    if (mimeFile) {
      const mt = (await mimeFile.async("string")).trim();
      if (mt === "application/epub+zip") return ".epub";
      if (mt === "application/vnd.oasis.opendocument.spreadsheet") return ".ods";
      if (mt === "application/vnd.oasis.opendocument.text") return ".odt";
    }
    if (zip.file("META-INF/container.xml")) return ".epub";
    if (zip.file("content.xml")) return ".odt";
    return ".zip";
  } catch {
    return ".zip";
  }
}

/* ---------- PDF (unpdf + pure-JS fallback) ---------- */
function decodePdfLiteral(s) {
  let out = "";
  for (let i = 0; i < s.length; i++) {
    if (s[i] === "\\" && i + 1 < s.length) {
      const n = s[++i];
      if (n === "n") out += "\n";
      else if (n === "r") out += "\r";
      else if (n === "t") out += "\t";
      else if (n === "b") out += "\b";
      else if (n === "f") out += "\f";
      else if (/[0-7]/.test(n)) {
        let oct = n;
        while (oct.length < 3 && i + 1 < s.length && /[0-7]/.test(s[i + 1])) {
          oct += s[++i];
        }
        out += String.fromCharCode(parseInt(oct, 8));
      } else if (n === "\n" || n === "\r") {
        if (n === "\r" && s[i + 1] === "\n") i++;
      } else {
        out += n;
      }
    } else {
      out += s[i];
    }
  }
  return out;
}

function decodeHexPdf(hex, cmap) {
  const clean = hex.replace(/\s+/g, "");
  if (cmap && cmap.size > 0) {
    let out = "";
    const step = cmap.has(clean.slice(0, 4).toUpperCase()) ? 4 : 2;
    for (let i = 0; i < clean.length; i += step) {
      const k = clean.slice(i, i + step).toUpperCase();
      if (cmap.has(k)) out += cmap.get(k);
      else out += String.fromCharCode(parseInt(k, 16) || 32);
    }
    return out;
  }
  let out = "";
  for (let i = 0; i < clean.length; i += 2) {
    const b = parseInt(clean.slice(i, i + 2), 16);
    if (!Number.isNaN(b)) out += String.fromCharCode(b);
  }
  return out;
}

function parseCMap(text, cmap) {
  const bfchar = /beginbfchar([\s\S]*?)endbfchar/g;
  let m;
  while ((m = bfchar.exec(text))) {
    const pair = /<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>/g;
    let p;
    while ((p = pair.exec(m[1]))) {
      let val = "";
      for (let i = 0; i < p[2].length; i += 4) {
        val += String.fromCodePoint(parseInt(p[2].slice(i, i + 4), 16));
      }
      cmap.set(p[1].toUpperCase(), val);
    }
  }
  const bfrange = /beginbfrange([\s\S]*?)endbfrange/g;
  while ((m = bfrange.exec(text))) {
    const range = /<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>/g;
    let r;
    while ((r = range.exec(m[1]))) {
      const start = parseInt(r[1], 16);
      const end = parseInt(r[2], 16);
      const dst = parseInt(r[3], 16);
      for (let c = start; c <= end && c - start < 512; c++) {
        cmap.set(
          c.toString(16).toUpperCase().padStart(r[1].length, "0"),
          String.fromCodePoint(dst + (c - start))
        );
      }
    }
  }
}

function fallbackExtractPdf(buffer) {
  const streamTok = Buffer.from("stream");
  const endTok = Buffer.from("endstream");
  const latin1 = buffer.toString("latin1");
  const titleMatch = latin1.match(/\/Title\s*\(([^()\\]*(?:\\.[^()\\]*)*)\)/);
  const title = titleMatch ? decodePdfLiteral(titleMatch[1]).trim() || null : null;
  const cmap = new Map();
  const decoded = [];

  let pos = 0;
  while (pos < buffer.length) {
    const sIdx = buffer.indexOf(streamTok, pos);
    if (sIdx < 0) break;
    let dStart = sIdx + 6;
    if (buffer[dStart] === 0x0d && buffer[dStart + 1] === 0x0a) dStart += 2;
    else if (buffer[dStart] === 0x0a || buffer[dStart] === 0x0d) dStart += 1;
    else {
      pos = sIdx + 6;
      continue;
    }
    const eIdx = buffer.indexOf(endTok, dStart);
    if (eIdx < 0) break;
    let dEnd = eIdx;
    if (buffer[dEnd - 1] === 0x0a) dEnd--;
    if (buffer[dEnd - 1] === 0x0d) dEnd--;
    const header = buffer
      .subarray(Math.max(0, sIdx - 512), sIdx)
      .toString("latin1");
    const raw = buffer.subarray(dStart, dEnd);
    let txt = "";
    try {
      if (/\/FlateDecode\b/.test(header)) {
        try {
          txt = zlib.inflateSync(raw).toString("latin1");
        } catch {
          txt = zlib.inflateRawSync(raw).toString("latin1");
        }
      } else if (!/\/DCTDecode|\/JPXDecode|\/CCITTFaxDecode|\/JBIG2Decode/.test(header)) {
        txt = raw.toString("latin1");
      }
    } catch {
      // Skip undecodable stream
    }
    if (txt) {
      if (txt.includes("beginbfchar") || txt.includes("beginbfrange")) {
        parseCMap(txt, cmap);
      }
      decoded.push(txt);
    }
    pos = eIdx + 9;
  }

  const out = [];
  for (const s of decoded) {
    if (!s.includes("BT") || !s.includes("ET")) continue;
    const btRe = /BT\b([\s\S]*?)\bET\b/g;
    let bm;
    const lines = [];
    while ((bm = btRe.exec(s))) {
      const tokRe =
        /\[((?:[^\]\\]|\\.)*)\]\s*TJ|\(((?:[^()\\]|\\.|(?:\([^()]*\)))*)\)\s*(?:Tj|'|")|<([0-9a-fA-F\s]+)>\s*(?:Tj|'|")|(-?\d+(?:\.\d+)?)\s+(-?\d+(?:\.\d+)?)\s+T[dD]|T\*/g;
      let t;
      let line = "";
      while ((t = tokRe.exec(bm[1]))) {
        if (t[1] != null) {
          const arrRe = /\(((?:[^()\\]|\\.)*)\)|<([0-9a-fA-F\s]+)>|(-?\d+(?:\.\d+)?)/g;
          let a;
          while ((a = arrRe.exec(t[1]))) {
            if (a[1] != null) line += decodePdfLiteral(a[1]);
            else if (a[2] != null) line += decodeHexPdf(a[2], cmap);
            else if (a[3] != null && Number(a[3]) < -160) line += " ";
          }
        } else if (t[2] != null) line += decodePdfLiteral(t[2]);
        else if (t[3] != null) line += decodeHexPdf(t[3], cmap);
        else if (t[5] != null) {
          if (Math.abs(Number(t[5])) > 2) {
            if (line.trim()) lines.push(line.trim());
            line = "";
          } else if (line && !line.endsWith(" ")) line += " ";
        } else {
          if (line.trim()) lines.push(line.trim());
          line = "";
        }
      }
      if (line.trim()) lines.push(line.trim());
    }
    if (lines.length) out.push(lines.join("\n"));
  }
  return { markdown: out.join("\n\n").trim(), title };
}

async function convertPdf(buffer) {
  // Trim any garbage bytes before %PDF-
  const headerIdx = buffer.indexOf(Buffer.from("%PDF-"));
  const cleanBuf = headerIdx > 0 ? buffer.subarray(headerIdx) : buffer;
  let title = null;
  let markdown = "";

  try {
    const uint8 = new Uint8Array(cleanBuf);
    try {
      const meta = await getMeta(uint8.slice());
      if (meta?.info?.Title) title = String(meta.info.Title).trim() || null;
    } catch {
      // Ignore metadata error
    }
    const { text } = await extractText(uint8, { mergePages: true });
    markdown = Array.isArray(text) ? text.join("\n\n").trim() : String(text || "").trim();
  } catch {
    // Fall back to direct stream extraction
  }

  if (!markdown) {
    const fb = fallbackExtractPdf(cleanBuf);
    markdown = fb.markdown;
    if (!title) title = fb.title;
  }

  return { markdown, title };
}

/* ---------- DOCX (mammoth + direct XML fallback) ---------- */
async function convertDocxXmlFallback(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const parts = [];
  const docFile = zip.file("word/document.xml");
  if (docFile) {
    const xml = await docFile.async("string");
    const $ = cheerio.load(xml, { xmlMode: true });
    $("w\\:body, body")
      .children()
      .each((_, el) => {
        const tag = (el.tagName || "").toLowerCase();
        if (tag === "w:p" || tag === "p") {
          const style = $(el).find("w\\:pStyle, pStyle").attr("w:val") || "";
          const txt = $(el)
            .find("w\\:t, t")
            .map((__, t) => $(t).text())
            .get()
            .join("")
            .trim();
          if (!txt) return;
          const hm = style.match(/^Heading([1-6])$/i);
          if (hm) parts.push(`${"#".repeat(Number(hm[1]))} ${txt}`);
          else if (/^Title$/i.test(style)) parts.push(`# ${txt}`);
          else if ($(el).find("w\\:numPr, numPr").length) parts.push(`- ${txt}`);
          else parts.push(txt);
        } else if (tag === "w:tbl" || tag === "tbl") {
          const rows = [];
          $(el)
            .find("w\\:tr, tr")
            .each((__, tr) => {
              const cells = [];
              $(tr)
                .find("w\\:tc, tc")
                .each((___, tc) => {
                  const val = $(tc)
                    .find("w\\:t, t")
                    .map((____, t) => $(t).text())
                    .get()
                    .join(" ")
                    .trim();
                  cells.push(val);
                });
              if (cells.length) rows.push(cells);
            });
          const tbl = rowsToMarkdownTable(rows);
          if (tbl) parts.push(tbl);
        }
      });
  }
  return { markdown: parts.join("\n\n").trim(), title: null };
}

async function convertDocx(buffer, keepDataUris) {
  let md = "";
  try {
    const result = await mammoth.convertToHtml({ buffer });
    md = turndown.turndown(result.value || "").trim();
  } catch {
    // Fall through to direct XML fallback
  }
  if (!md) {
    try {
      const fb = await convertDocxXmlFallback(buffer);
      md = fb.markdown;
    } catch {
      // Fall through to printable text extraction
      md = extractReadableStrings(buffer);
    }
  }
  return { markdown: truncateDataUris(md, keepDataUris), title: null };
}

/* ---------- ODT (OpenDocument Text) ---------- */
async function convertOdt(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const contentFile = zip.file("content.xml");
  if (!contentFile) return { markdown: "", title: null };
  const xml = await contentFile.async("string");
  const $ = cheerio.load(xml, { xmlMode: true });
  const parts = [];
  let title = null;

  $("office\\:text, text")
    .children()
    .each((_, el) => {
      const tag = (el.tagName || "").toLowerCase();
      if (tag === "text:h") {
        const level = Math.min(Math.max(Number($(el).attr("text:outline-level") || 1), 1), 6);
        const t = $(el).text().replace(/\s+/g, " ").trim();
        if (t) {
          if (!title) title = t;
          parts.push(`${"#".repeat(level)} ${t}`);
        }
      } else if (tag === "text:p") {
        const t = $(el).text().replace(/\s+/g, " ").trim();
        if (t) parts.push(t);
      } else if (tag === "text:list") {
        $(el)
          .find("text\\:list-item")
          .each((__, li) => {
            const t = $(li).text().replace(/\s+/g, " ").trim();
            if (t) parts.push(`- ${t}`);
          });
      } else if (tag === "table:table") {
        const rows = [];
        $(el)
          .find("table\\:table-row")
          .each((__, tr) => {
            const cells = [];
            $(tr)
              .find("table\\:table-cell")
              .each((___, tc) => {
                cells.push($(tc).text().replace(/\s+/g, " ").trim());
              });
            if (cells.some(Boolean)) rows.push(cells);
          });
        const tbl = rowsToMarkdownTable(rows);
        if (tbl) parts.push(tbl);
      }
    });

  return { markdown: parts.join("\n\n").trim(), title };
}

/* ---------- RTF ---------- */
function convertRtf(buffer, charset) {
  let rtf = decodeText(buffer, charset || "windows-1252");
  // Remove non-text destinations like fonttbl, colortbl, stylesheet, info, pict
  rtf = rtf.replace(
    /\{\\(?:fonttbl|colortbl|stylesheet|info|pict|header|footer|object|themedata|colorschememapping|datastore)[\s\S]*?\}/gi,
    ""
  );
  let out = "";
  let i = 0;
  let skipNext = 0;
  while (i < rtf.length) {
    const ch = rtf[i];
    if (ch === "{") {
      i++;
      continue;
    }
    if (ch === "}") {
      i++;
      continue;
    }
    if (ch === "\\") {
      i++;
      if (i >= rtf.length) break;
      const next = rtf[i];
      if (next === "\\" || next === "{" || next === "}") {
        if (!skipNext) out += next;
        i++;
      } else if (next === "'") {
        const hex = rtf.slice(i + 1, i + 3);
        const code = parseInt(hex, 16);
        if (!Number.isNaN(code) && !skipNext) {
          out += new TextDecoder("windows-1252").decode(Buffer.from([code]));
        }
        i += 3;
      } else if (next === "~") {
        out += " ";
        i++;
      } else if (next === "\n" || next === "\r") {
        out += "\n";
        i++;
      } else if (next === "*") {
        // Ignore optional destination group content until closing brace
        let depth = 1;
        i++;
        while (i < rtf.length && depth > 0) {
          if (rtf[i] === "{") depth++;
          else if (rtf[i] === "}") depth--;
          i++;
        }
      } else {
        const m = rtf.slice(i).match(/^([a-zA-Z]+)(-?\d+)?\s?/);
        if (m) {
          const word = m[1];
          const num = m[2] != null ? Number(m[2]) : null;
          i += m[0].length;
          if (word === "par" || word === "line") out += "\n";
          else if (word === "tab") out += "\t";
          else if (word === "u" && num != null) {
            const cp = num < 0 ? num + 65536 : num;
            out += String.fromCharCode(cp);
            skipNext = 1;
          }
        } else {
          i++;
        }
      }
      continue;
    }
    if (ch === "\r" || ch === "\n") {
      i++;
      continue;
    }
    if (skipNext > 0) {
      skipNext--;
      i++;
      continue;
    }
    out += ch;
    i++;
  }
  return {
    markdown: out.replace(/\n{3,}/g, "\n\n").trim(),
    title: null,
  };
}

/* ---------- PPTX ---------- */
function extractPptxTable($, tableEl) {
  const rows = [];
  $(tableEl)
    .find("a\\:tr, tr")
    .each((_, tr) => {
      const cells = [];
      $(tr)
        .find("a\\:tc, tc")
        .each((__, tc) => {
          const textParts = [];
          $(tc)
            .find("a\\:t, t")
            .each((___, t) => textParts.push($(t).text()));
          cells.push(textParts.join("").trim());
        });
      if (cells.length) rows.push(cells);
    });
  return rowsToMarkdownTable(rows);
}

function extractPptxTextFromXml(xml) {
  const $ = cheerio.load(xml, { xmlMode: true });
  const parts = [];
  $("a\\:tbl, tbl").each((_, tbl) => {
    const mdTable = extractPptxTable($, tbl);
    if (mdTable) parts.push(mdTable);
  });
  $("p\\:sp, sp").each((_, sp) => {
    const el = $(sp);
    const phType = el.find("p\\:ph, ph").attr("type") || "";
    const paragraphs = [];
    el.find("a\\:p, p").each((__, p) => {
      if ($(p).parents("a\\:tbl, tbl").length > 0) return;
      const runs = [];
      $(p)
        .find("a\\:t, t")
        .each((___, t) => runs.push($(t).text()));
      const line = runs.join("").trim();
      if (line) paragraphs.push(line);
    });
    if (paragraphs.length > 0) {
      if (phType === "title" || phType === "ctrTitle") {
        parts.unshift(`# ${paragraphs.join(" ")}`);
      } else {
        parts.push(paragraphs.join("\n"));
      }
    }
  });
  if (parts.length === 0) {
    const runs = [];
    $("a\\:t, t").each((_, t) => {
      const v = $(t).text().trim();
      if (v) runs.push(v);
    });
    if (runs.length) parts.push(runs.join("\n"));
  }
  return parts.join("\n\n").trim();
}

async function convertPptx(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const slideEntries = Object.keys(zip.files)
    .filter((k) => /^ppt\/slides\/slide(\d+)\.xml$/i.test(k))
    .sort((a, b) => {
      const na = parseInt(a.match(/slide(\d+)/i)[1], 10);
      const nb = parseInt(b.match(/slide(\d+)/i)[1], 10);
      return na - nb;
    });
  const sections = [];
  let title = null;
  for (const slidePath of slideEntries) {
    const num = slidePath.match(/slide(\d+)/i)[1];
    const xml = await zip.file(slidePath).async("string");
    const slideMd = extractPptxTextFromXml(xml);
    if (!title) {
      const m = slideMd.match(/^#\s+(.+)$/m);
      if (m) title = m[1].trim();
    }
    const parts = [`<!-- Slide number: ${num} -->`];
    if (slideMd) parts.push(slideMd);
    const notesPath = `ppt/notesSlides/notesSlide${num}.xml`;
    if (zip.file(notesPath)) {
      const notesXml = await zip.file(notesPath).async("string");
      const notesMd = extractPptxTextFromXml(notesXml).replace(/^\d+$/, "").trim();
      if (notesMd) parts.push(`### Notes:\n${notesMd}`);
    }
    sections.push(parts.join("\n"));
  }
  return { markdown: sections.join("\n\n").trim(), title };
}

/* ---------- Spreadsheets ---------- */
function convertSpreadsheet(buffer) {
  const workbook = XLSX.read(buffer, { type: "buffer" });
  const parts = [];
  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
    const nonEmpty = rows.filter((r) =>
      r.some((c) => c !== null && c !== undefined && String(c).trim() !== "")
    );
    if (nonEmpty.length === 0) continue;
    parts.push(`## ${sheetName}\n\n${rowsToMarkdownTable(nonEmpty)}`);
  }
  return {
    markdown: parts.join("\n\n").trim(),
    title: workbook.Props?.Title || null,
  };
}

function detectCsvDelimiter(text) {
  const firstLines = text.split(/\r?\n/).slice(0, 10).join("\n");
  const candidates = [",", ";", "\t", "|"];
  let best = ",";
  let bestScore = -1;
  for (const d of candidates) {
    const count = firstLines.split(d).length - 1;
    if (count > bestScore) {
      bestScore = count;
      best = d;
    }
  }
  return best;
}

function convertCsvBuffer(buffer, { delimiter, charset } = {}) {
  const text = decodeText(buffer, charset);
  const sep = delimiter || detectCsvDelimiter(text);
  try {
    const rows = parseCsv(text, {
      delimiter: sep,
      skip_empty_lines: true,
      relax_column_count: true,
      relax_quotes: true,
    });
    return { markdown: rowsToMarkdownTable(rows), title: null };
  } catch {
    return { markdown: text.trim(), title: null };
  }
}

/* ---------- HTML & MHTML ---------- */
function convertHtmlString(html, { keepDataUris = false, url = "" } = {}) {
  const $ = cheerio.load(html || "");
  const title = $("title").first().text().trim() || null;

  let rootHtml = "";
  if (url && /wikipedia\.org\/wiki\//i.test(url)) {
    const mw = $("#mw-content-text").first();
    if (mw.length) {
      mw.find(".mw-editsection, .navbox, .vertical-navbox, .reflist, style, script").remove();
      const heading = $("#firstHeading").first().text().trim();
      rootHtml = (heading ? `<h1>${xmlDecode(heading)}</h1>` : "") + (mw.html() || "");
    }
  }
  if (!rootHtml) {
    $("script, style, noscript, iframe, template").remove();
    const body = $("body").first();
    rootHtml = body.length ? body.html() || "" : $.html();
  }
  let md = turndown.turndown(rootHtml);
  md = truncateDataUris(md, keepDataUris);
  return { markdown: md.replace(/\n{3,}/g, "\n\n").trim(), title };
}

function decodeQuotedPrintable(str) {
  return str
    .replace(/=\r?\n/g, "")
    .replace(/=([0-9A-Fa-f]{2})/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
}

function convertMhtml(buffer, keepDataUris, charset) {
  const raw = decodeText(buffer, charset);
  const htmlMatch = raw.match(/Content-Type:\s*text\/html[\s\S]*?\r?\n\r?\n([\s\S]*?)(?:\r?\n--|\s*$)/i);
  if (htmlMatch) {
    let part = htmlMatch[1];
    if (/Content-Transfer-Encoding:\s*quoted-printable/i.test(htmlMatch[0].slice(0, 300))) {
      part = decodeQuotedPrintable(part);
    } else if (/Content-Transfer-Encoding:\s*base64/i.test(htmlMatch[0].slice(0, 300))) {
      part = Buffer.from(part.replace(/\s+/g, ""), "base64").toString("utf8");
    }
    return convertHtmlString(part, { keepDataUris });
  }
  return convertHtmlString(raw, { keepDataUris });
}

/* ---------- EML email ---------- */
function convertEml(buffer, keepDataUris, charset) {
  const raw = decodeText(buffer, charset);
  const splitIdx = raw.search(/\r?\n\r?\n/);
  const headerBlock = splitIdx >= 0 ? raw.slice(0, splitIdx) : raw;
  const bodyBlock = splitIdx >= 0 ? raw.slice(splitIdx).replace(/^\r?\n\r?\n/, "") : "";

  const getHeader = (name) => {
    const re = new RegExp(`^${name}:\\s*(.+?)(?=\\r?\\n[^ \\t]|$)`, "ims");
    const m = headerBlock.match(re);
    return m ? m[1].replace(/\r?\n[ \t]+/g, " ").trim() : "";
  };

  const subject = getHeader("Subject");
  const from = getHeader("From");
  const to = getHeader("To");
  const date = getHeader("Date");

  const meta = [];
  if (subject) meta.push(`# ${subject}`);
  if (from) meta.push(`**From:** ${from}`);
  if (to) meta.push(`**To:** ${to}`);
  if (date) meta.push(`**Date:** ${date}`);

  let content = bodyBlock;
  if (/Content-Type:\s*text\/plain/i.test(bodyBlock)) {
    const m = bodyBlock.match(/Content-Type:\s*text\/plain[\s\S]*?\r?\n\r?\n([\s\S]*?)(?:\r?\n--|$)/i);
    if (m) content = m[1];
  } else if (/Content-Type:\s*text\/html/i.test(bodyBlock)) {
    const m = bodyBlock.match(/Content-Type:\s*text\/html[\s\S]*?\r?\n\r?\n([\s\S]*?)(?:\r?\n--|$)/i);
    if (m) content = convertHtmlString(m[1], { keepDataUris }).markdown;
  }
  if (/quoted-printable/i.test(headerBlock) || /quoted-printable/i.test(bodyBlock.slice(0, 400))) {
    content = decodeQuotedPrintable(content);
  }
  const parts = [...meta];
  if (content.trim()) parts.push(content.trim());
  return { markdown: parts.join("\n\n").trim(), title: subject || null };
}

/* ---------- ICS / VCF ---------- */
function convertIcs(buffer, charset) {
  const text = decodeText(buffer, charset).replace(/\r?\n[ \t]/g, "");
  const events = text.split(/BEGIN:VEVENT/i).slice(1);
  if (!events.length) return { markdown: text.trim(), title: null };
  const parts = [];
  for (const ev of events) {
    const field = (k) => (ev.match(new RegExp(`^${k}(?:;[^:]*)?:(.*)$`, "im")) || [])[1]?.trim() || "";
    const summary = field("SUMMARY") || "Event";
    const start = field("DTSTART");
    const end = field("DTEND");
    const loc = field("LOCATION");
    const desc = field("DESCRIPTION").replace(/\\n/g, "\n").replace(/\\,/g, ",");
    const lines = [`## ${summary}`];
    if (start) lines.push(`- **Start:** ${start}`);
    if (end) lines.push(`- **End:** ${end}`);
    if (loc) lines.push(`- **Location:** ${loc}`);
    if (desc) lines.push("", desc);
    parts.push(lines.join("\n"));
  }
  return { markdown: parts.join("\n\n").trim(), title: null };
}

function convertVcf(buffer, charset) {
  const text = decodeText(buffer, charset).replace(/\r?\n[ \t]/g, "");
  const cards = text.split(/BEGIN:VCARD/i).slice(1);
  if (!cards.length) return { markdown: text.trim(), title: null };
  const parts = [];
  for (const c of cards) {
    const field = (k) => (c.match(new RegExp(`^${k}(?:;[^:]*)?:(.*)$`, "im")) || [])[1]?.trim() || "";
    const fn = field("FN") || "Contact";
    const lines = [`## ${fn}`];
    const org = field("ORG");
    const title = field("TITLE");
    const email = field("EMAIL");
    const tel = field("TEL");
    if (org) lines.push(`- **Organization:** ${org}`);
    if (title) lines.push(`- **Title:** ${title}`);
    if (email) lines.push(`- **Email:** ${email}`);
    if (tel) lines.push(`- **Phone:** ${tel}`);
    parts.push(lines.join("\n"));
  }
  return { markdown: parts.join("\n\n").trim(), title: null };
}

/* ---------- JSON / JSONL / IPYNB / XML ---------- */
function convertJsonBuffer(buffer, charset) {
  const text = decodeText(buffer, charset);
  let pretty = text;
  try {
    pretty = JSON.stringify(JSON.parse(text), null, 2);
  } catch {
    // Keep original
  }
  return { markdown: `\`\`\`json\n${pretty}\n\`\`\``, title: null };
}

function convertIpynb(buffer, charset) {
  const text = decodeText(buffer, charset);
  let nb;
  try {
    nb = JSON.parse(text);
  } catch {
    return convertJsonBuffer(buffer, charset);
  }
  const lang =
    nb?.metadata?.kernelspec?.language ||
    nb?.metadata?.language_info?.name ||
    "python";
  const parts = [];
  let title = null;
  for (const cell of nb.cells || []) {
    const src = Array.isArray(cell.source) ? cell.source.join("") : String(cell.source || "");
    if (!src.trim()) continue;
    if (cell.cell_type === "markdown") {
      if (!title) {
        const m = src.match(/^#\s+(.+)$/m);
        if (m) title = m[1].trim();
      }
      parts.push(src.trim());
    } else if (cell.cell_type === "code") {
      parts.push(`\`\`\`${lang}\n${src.replace(/\n$/, "")}\n\`\`\``);
      for (const out of cell.outputs || []) {
        const outTxt = Array.isArray(out.text)
          ? out.text.join("")
          : out.data?.["text/plain"]
          ? Array.isArray(out.data["text/plain"])
            ? out.data["text/plain"].join("")
            : String(out.data["text/plain"])
          : "";
        if (outTxt.trim()) {
          parts.push(`\`\`\`text\n${outTxt.replace(/\n$/, "")}\n\`\`\``);
        }
      }
    } else {
      parts.push(src.trim());
    }
  }
  return { markdown: parts.join("\n\n").trim(), title };
}

function convertXmlOrFeed(buffer, charset, keepDataUris) {
  const text = decodeText(buffer, charset);
  const $ = cheerio.load(text, { xmlMode: true });
  if ($("rss channel").length > 0) {
    const channel = $("rss channel").first();
    const feedTitle = channel.children("title").first().text().trim();
    const feedDesc = channel.children("description").first().text().trim();
    const parts = [];
    if (feedTitle) parts.push(`# ${feedTitle}`);
    if (feedDesc) parts.push(feedDesc);
    channel.children("item").each((_, item) => {
      const it = $(item);
      const t = it.children("title").first().text().trim();
      const link = it.children("link").first().text().trim();
      const date = it.children("pubDate").first().text().trim();
      const desc = it.children("description").first().text().trim();
      if (t || link) parts.push(t && link ? `## [${t}](${link})` : `## ${t}`);
      if (date) parts.push(`*Published on: ${date}*`);
      if (desc) parts.push(convertHtmlString(desc, { keepDataUris }).markdown);
    });
    return { markdown: parts.join("\n\n").trim(), title: feedTitle || null };
  }
  if ($("feed").length > 0 && $("feed > entry").length > 0) {
    const feed = $("feed").first();
    const feedTitle = feed.children("title").first().text().trim();
    const parts = [];
    if (feedTitle) parts.push(`# ${feedTitle}`);
    feed.children("entry").each((_, entry) => {
      const e = $(entry);
      const t = e.children("title").first().text().trim();
      const link = e.children("link").attr("href") || e.children("link").text().trim();
      const updated = e.children("updated").first().text().trim();
      const content = e.children("content").first().text() || e.children("summary").first().text();
      if (t || link) parts.push(t && link ? `## [${t}](${link})` : `## ${t}`);
      if (updated) parts.push(`*Updated on: ${updated}*`);
      if (content) parts.push(convertHtmlString(content, { keepDataUris }).markdown);
    });
    return { markdown: parts.join("\n\n").trim(), title: feedTitle || null };
  }
  return { markdown: `\`\`\`xml\n${text.trim()}\n\`\`\``, title: null };
}

/* ---------- EPUB ---------- */
async function convertEpub(buffer, keepDataUris) {
  const zip = await JSZip.loadAsync(buffer);
  let opfPath = null;
  const containerFile = zip.file("META-INF/container.xml");
  if (containerFile) {
    const $c = cheerio.load(await containerFile.async("string"), { xmlMode: true });
    opfPath = $c("rootfile").first().attr("full-path") || null;
  }
  let title = null;
  const parts = [];
  if (opfPath && zip.file(opfPath)) {
    const opfDir = path.posix.dirname(opfPath);
    const $opf = cheerio.load(await zip.file(opfPath).async("string"), { xmlMode: true });
    title = $opf("dc\\:title, title").first().text().trim() || null;
    const meta = [];
    if (title) meta.push(`**Title:** ${title}`);
    const creator = $opf("dc\\:creator, creator").first().text().trim();
    if (creator) meta.push(`**Authors:** ${creator}`);
    if (meta.length) parts.push(meta.join("\n"));

    const manifest = new Map();
    $opf("manifest item").each((_, el) => {
      const id = $opf(el).attr("id");
      const href = $opf(el).attr("href");
      if (id && href) manifest.set(id, decodeURIComponent(href));
    });
    $opf("spine itemref").each((_, el) => {
      const idref = $opf(el).attr("idref");
      if (idref && manifest.has(idref)) {
        // Queue path for async read
        parts.push({ _entry: opfDir === "." ? manifest.get(idref) : path.posix.join(opfDir, manifest.get(idref)) });
      }
    });
    const resolved = [];
    for (const p of parts) {
      if (typeof p === "string") resolved.push(p);
      else if (zip.file(p._entry)) {
        const res = convertHtmlString(await zip.file(p._entry).async("string"), { keepDataUris });
        if (res.markdown) resolved.push(res.markdown);
      }
    }
    return { markdown: resolved.join("\n\n").trim(), title };
  }
  const htmlEntries = Object.keys(zip.files)
    .filter((k) => /\.(x?html?)$/i.test(k) && !zip.files[k].dir)
    .sort();
  for (const entryPath of htmlEntries) {
    const res = convertHtmlString(await zip.file(entryPath).async("string"), { keepDataUris });
    if (res.markdown) parts.push(res.markdown);
  }
  return { markdown: parts.join("\n\n").trim(), title };
}

/* ---------- ZIP ---------- */
async function convertZipArchive(buffer, filename, options, depth) {
  if (depth > 2) {
    return { markdown: "*Skipped nested ZIP archive (max depth reached).*", title: null };
  }
  const zip = await JSZip.loadAsync(buffer);
  const parts = [`Content from the zip file \`${filename || "archive.zip"}\`:`];
  let count = 0;
  let totalBytes = 0;
  for (const name of Object.keys(zip.files).sort()) {
    const entry = zip.files[name];
    if (entry.dir || name.startsWith("__MACOSX/") || path.basename(name).startsWith(".")) continue;
    if (++count > MAX_ZIP_FILES) {
      parts.push(`\n*…truncated after ${MAX_ZIP_FILES} files.*`);
      break;
    }
    const entryBuf = await entry.async("nodebuffer");
    totalBytes += entryBuf.length;
    if (totalBytes > MAX_ZIP_TOTAL_BYTES) {
      parts.push("\n*…truncated: extracted archive size exceeded 100 MB limit.*");
      break;
    }
    try {
      const res = await convertBuffer({
        buffer: entryBuf,
        filename: name,
        options: { ...options, extension: "", mime_type: "" },
        depth: depth + 1,
      });
      parts.push(`## File: ${name}\n\n${res.markdown}`);
    } catch (err) {
      parts.push(`## File: ${name}\n\n*Could not convert: ${err.message}*`);
    }
  }
  return { markdown: parts.join("\n\n").trim(), title: null };
}

/* ---------- Images ---------- */
function parseImageSize(buf, ext) {
  try {
    if (buf.length >= 24 && buf[0] === 0x89 && buf[1] === 0x50) {
      return { format: "PNG", width: buf.readUInt32BE(16), height: buf.readUInt32BE(20) };
    }
    if (buf.length >= 10 && buf.toString("ascii", 0, 3) === "GIF") {
      return { format: "GIF", width: buf.readUInt16LE(6), height: buf.readUInt16LE(8) };
    }
    if (buf.length >= 26 && buf[0] === 0x42 && buf[1] === 0x4d) {
      return { format: "BMP", width: buf.readInt32LE(18), height: Math.abs(buf.readInt32LE(22)) };
    }
    if (buf.length >= 4 && buf[0] === 0xff && buf[1] === 0xd8) {
      let i = 2;
      while (i + 9 < buf.length) {
        if (buf[i] !== 0xff) {
          i++;
          continue;
        }
        const m = buf[i + 1];
        if (m === 0xc0 || m === 0xc1 || m === 0xc2) {
          return { format: "JPEG", height: buf.readUInt16BE(i + 5), width: buf.readUInt16BE(i + 7) };
        }
        if (m === 0xd9 || m === 0xda) break;
        const len = buf.readUInt16BE(i + 2);
        if (len < 2) break;
        i += 2 + len;
      }
      return { format: "JPEG" };
    }
    if (
      buf.length >= 30 &&
      buf.toString("ascii", 0, 4) === "RIFF" &&
      buf.toString("ascii", 8, 12) === "WEBP" &&
      buf.toString("ascii", 12, 16) === "VP8X"
    ) {
      return {
        format: "WebP",
        width: 1 + buf.readUIntLE(24, 3),
        height: 1 + buf.readUIntLE(27, 3),
      };
    }
  } catch {
    // Ignore header parse error
  }
  return { format: (ext || "IMAGE").replace(/^\./, "").toUpperCase() };
}

async function captionImageWithLlm(buffer, mime, options) {
  const model = (options?.llm_model || "").trim();
  if (!model) return null;
  const apiKey = (options?.llm_api_key || "").trim() || process.env.OPENAI_API_KEY || "not-needed";
  const cfg = { apiKey };
  if ((options?.llm_base_url || "").trim()) cfg.baseURL = options.llm_base_url.trim();
  const client = new OpenAI(cfg);
  const resp = await client.chat.completions.create({
    model,
    messages: [
      {
        role: "user",
        content: [
          { type: "text", text: (options?.llm_prompt || "").trim() || "Describe this image and transcribe any visible text." },
          { type: "image_url", image_url: { url: `data:${mime};base64,${buffer.toString("base64")}` } },
        ],
      },
    ],
  });
  return resp?.choices?.[0]?.message?.content?.trim() || null;
}

async function convertImage(buffer, ext, options) {
  if (ext === ".svg") {
    const svgText = decodeText(buffer, options?.charset);
    const $ = cheerio.load(svgText, { xmlMode: true });
    const title = $("title").first().text().trim() || null;
    const desc = $("desc").first().text().trim() || "";
    const texts = $("text")
      .map((_, el) => $(el).text().trim())
      .get()
      .filter(Boolean);
    const parts = [];
    if (title) parts.push(`ImageTitle: ${title}`);
    if (desc) parts.push(`Description: ${desc}`);
    if (texts.length) parts.push(texts.join("\n"));
    return {
      markdown: parts.join("\n\n") || `Format: SVG\nFileSize: ${buffer.length.toLocaleString()} bytes`,
      title,
    };
  }
  const info = parseImageSize(buffer, ext);
  const parts = [`Format: ${info.format}`];
  if (info.width && info.height) parts.push(`ImageSize: ${info.width}x${info.height}`);
  parts.push(`FileSize: ${buffer.length.toLocaleString()} bytes`);
  const caption = await captionImageWithLlm(buffer, getMimeForExt(ext), options);
  if (caption) parts.push(`\n# Description:\n${caption}`);
  return { markdown: parts.join("\n"), title: null };
}

/* ---------- Readable string fallback for legacy binary files (.doc, .msg, unknown) ---------- */
function extractReadableStrings(buffer, minLen = 6) {
  const maxBytes = Math.min(buffer.length, 2 * 1024 * 1024);
  const slice = buffer.subarray(0, maxBytes);
  const results = [];

  // ASCII printable runs
  let run = "";
  for (let i = 0; i < slice.length; i++) {
    const b = slice[i];
    if ((b >= 32 && b <= 126) || b === 9) {
      run += String.fromCharCode(b);
    } else {
      if (run.trim().length >= minLen) results.push(run.trim());
      run = "";
    }
  }
  if (run.trim().length >= minLen) results.push(run.trim());

  // UTF-16LE runs (common in .doc and .msg)
  const u16 = [];
  let ur = "";
  for (let i = 0; i + 1 < slice.length; i += 2) {
    if (slice[i + 1] === 0 && slice[i] >= 32 && slice[i] <= 126) {
      ur += String.fromCharCode(slice[i]);
    } else {
      if (ur.trim().length >= minLen) u16.push(ur.trim());
      ur = "";
    }
  }
  if (ur.trim().length >= minLen) u16.push(ur.trim());

  const merged = u16.length > results.length / 2 ? u16 : results;
  // Deduplicate adjacent noise & limit output size
  const clean = merged
    .filter((s) => !/^(Root Entry|WordDocument|CompObj|SummaryInformation|DocumentSummaryInformation|Normal\.dot|Times New Roman|Calibri|Arial)/i.test(s))
    .slice(0, 500);
  return clean.join("\n\n").trim();
}

function extractId3Tags(buffer) {
  const lines = [];
  if (buffer.length >= 128 && buffer.subarray(buffer.length - 128, buffer.length - 125).toString("ascii") === "TAG") {
    const tag = buffer.subarray(buffer.length - 128);
    const read = (s, e) => tag.subarray(s, e).toString("latin1").replace(/\0+/g, "").trim();
    const title = read(3, 33);
    const artist = read(33, 63);
    const album = read(63, 93);
    const year = read(93, 97);
    if (title) lines.push(`- **Title:** ${title}`);
    if (artist) lines.push(`- **Artist:** ${artist}`);
    if (album) lines.push(`- **Album:** ${album}`);
    if (year) lines.push(`- **Year:** ${year}`);
  }
  return lines;
}

const IMAGE_EXTS = new Set([".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".svg", ".ico", ".tif", ".tiff", ".avif", ".heic"]);
const AUDIO_VIDEO_EXTS = new Set([".mp3", ".wav", ".m4a", ".flac", ".ogg", ".aac", ".wma", ".mp4", ".mov", ".mkv", ".avi", ".webm"]);

export async function convertBuffer({ buffer, filename = null, options = {}, url = "", depth = 0 }) {
  if (!buffer || buffer.length === 0) {
    throw new ConversionError("The file is empty.", {
      status: 400,
      hint: "Choose a non-empty file or paste some content.",
    });
  }
  const started = Date.now();
  const keepDataUris = Boolean(options.keep_data_uris);

  let ext = detectExtension(buffer, {
    extension: options.extension,
    mimetype: options.mime_type,
    filename,
  });

  if (ext === ".zip" || ext === ".jar") {
    ext = await sniffZipFormat(buffer);
  }

  let result;
  if (ext === ".pdf") {
    result = await convertPdf(buffer);
  } else if (ext === ".docx") {
    result = await convertDocx(buffer, keepDataUris);
  } else if (ext === ".odt") {
    result = await convertOdt(buffer);
  } else if (ext === ".rtf") {
    result = convertRtf(buffer, options.charset);
  } else if (ext === ".pptx" || ext === ".pptm" || ext === ".ppsx") {
    result = await convertPptx(buffer);
  } else if ([".xlsx", ".xlsm", ".xls", ".xlsb", ".ods", ".fods"].includes(ext)) {
    try {
      result = convertSpreadsheet(buffer);
    } catch {
      result = { markdown: extractReadableStrings(buffer), title: null };
    }
  } else if (ext === ".csv") {
    result = convertCsvBuffer(buffer, { charset: options.charset });
  } else if (ext === ".tsv") {
    result = convertCsvBuffer(buffer, { delimiter: "\t", charset: options.charset });
  } else if (ext === ".html" || ext === ".htm" || ext === ".xhtml") {
    result = convertHtmlString(decodeText(buffer, options.charset), { keepDataUris, url });
  } else if (ext === ".mht" || ext === ".mhtml") {
    result = convertMhtml(buffer, keepDataUris, options.charset);
  } else if (ext === ".eml") {
    result = convertEml(buffer, keepDataUris, options.charset);
  } else if (ext === ".ics") {
    result = convertIcs(buffer, options.charset);
  } else if (ext === ".vcf") {
    result = convertVcf(buffer, options.charset);
  } else if (ext === ".ipynb") {
    result = convertIpynb(buffer, options.charset);
  } else if (ext === ".json" || ext === ".jsonl" || ext === ".ndjson") {
    result = convertJsonBuffer(buffer, options.charset);
  } else if (ext === ".xml" || ext === ".rss" || ext === ".atom" || ext === ".opml") {
    result = convertXmlOrFeed(buffer, options.charset, keepDataUris);
  } else if (ext === ".epub") {
    result = await convertEpub(buffer, keepDataUris);
  } else if (ext === ".zip" || ext === ".jar") {
    result = await convertZipArchive(buffer, filename, options, depth);
  } else if (IMAGE_EXTS.has(ext)) {
    result = await convertImage(buffer, ext, options);
  } else if (ext === ".doc" || ext === ".msg" || ext === ".ole" || ext === ".ppt") {
    const text = extractReadableStrings(buffer);
    result = {
      markdown: text || `*Binary Office document (${filename || ext}), ${buffer.length.toLocaleString()} bytes. No plain text could be extracted.*`,
      title: null,
    };
  } else if (AUDIO_VIDEO_EXTS.has(ext)) {
    const lines = [
      `# ${filename || "Media file"}`,
      `- **Format:** ${ext.replace(/^\./, "").toUpperCase()}`,
      `- **File size:** ${buffer.length.toLocaleString()} bytes`,
    ];
    if (ext === ".mp3") lines.push(...extractId3Tags(buffer));
    result = { markdown: lines.join("\n"), title: null };
  } else {
    // Always convert text-like or unknown formats safely without failing
    const sample = buffer.subarray(0, Math.min(buffer.length, 2048));
    let nullCount = 0;
    for (let i = 0; i < sample.length; i++) {
      if (sample[i] === 0) nullCount++;
    }
    if (sample.length > 0 && nullCount / sample.length < 0.05) {
      result = { markdown: decodeText(buffer, options.charset), title: null };
    } else {
      const extracted = extractReadableStrings(buffer, 8);
      result = {
        markdown:
          extracted ||
          `# ${filename || "File"}\n\n- **Type:** ${ext || "binary"}\n- **File size:** ${buffer.length.toLocaleString()} bytes`,
        title: null,
      };
    }
  }

  return {
    markdown: truncateDataUris(result.markdown || "", keepDataUris),
    title: result.title || null,
    seconds: Number(((Date.now() - started) / 1000).toFixed(2)),
  };
}

/* ---------- SSRF-safe URI fetching ---------- */
function isPrivateIp(ip) {
  const version = net.isIP(ip);
  if (version === 4) {
    const [a, b] = ip.split(".").map(Number);
    return (
      a === 0 ||
      a === 10 ||
      a === 127 ||
      (a === 169 && b === 254) ||
      (a === 172 && b >= 16 && b <= 31) ||
      (a === 192 && b === 168) ||
      (a === 100 && b >= 64 && b <= 127)
    );
  }
  if (version === 6) {
    const low = ip.toLowerCase();
    if (low === "::1" || low === "::" || low.startsWith("fc") || low.startsWith("fd") || low.startsWith("fe80")) return true;
    const v4 = low.match(/::ffff:(\d+\.\d+\.\d+\.\d+)$/);
    if (v4) return isPrivateIp(v4[1]);
  }
  return version === 0;
}

async function assertSafeUrl(rawUrl) {
  let parsed;
  try {
    parsed = new URL(rawUrl);
  } catch {
    throw new ConversionError(`Invalid URL: ${rawUrl}`, { status: 400 });
  }
  if (parsed.protocol !== "http:" && parsed.protocol !== "https:") {
    throw new ConversionError("Only http, https and data: addresses are supported.", { status: 400 });
  }
  const hostname = parsed.hostname.replace(/^\[|\]$/g, "");
  if (hostname === "localhost" || hostname.endsWith(".localhost")) {
    throw new ConversionError("Localhost addresses cannot be fetched.", { status: 400 });
  }
  if (net.isIP(hostname)) {
    if (isPrivateIp(hostname)) throw new ConversionError("Private network addresses cannot be fetched.", { status: 400 });
    return parsed;
  }
  const addresses = await dns.lookup(hostname, { all: true }).catch(() => []);
  if (!addresses.length || addresses.some((a) => isPrivateIp(a.address))) {
    throw new ConversionError(`Could not safely resolve host: ${hostname}`, { status: 422 });
  }
  return parsed;
}

async function safeFetch(rawUrl) {
  let current = rawUrl;
  for (let hop = 0; hop < 5; hop++) {
    const parsed = await assertSafeUrl(current);
    const resp = await fetch(parsed.href, {
      redirect: "manual",
      headers: { "User-Agent": "MarkItDown/1.0", Accept: "*/*" },
      signal: AbortSignal.timeout(25000),
    });
    if (resp.status >= 300 && resp.status < 400 && resp.headers.get("location")) {
      current = new URL(resp.headers.get("location"), parsed.href).href;
      continue;
    }
    if (!resp.ok) {
      throw new ConversionError(`Failed to fetch URL (HTTP ${resp.status} ${resp.statusText}).`, { status: 422 });
    }
    const len = Number(resp.headers.get("content-length") || 0);
    if (len > MAX_FETCH_BYTES) throw new ConversionError("Remote file is larger than 50 MB.", { status: 413 });
    const ab = await resp.arrayBuffer();
    if (ab.byteLength > MAX_FETCH_BYTES) throw new ConversionError("Remote file is larger than 50 MB.", { status: 413 });
    return {
      buffer: Buffer.from(ab),
      contentType: resp.headers.get("content-type") || "",
      finalUrl: parsed.href,
    };
  }
  throw new ConversionError("Too many redirects.", { status: 422 });
}

function parseDataUri(uri) {
  const m = uri.match(/^data:([^;,]+)?((?:;[^;,=]+=[^;,]+)*)(;base64)?,([\s\S]*)$/i);
  if (!m) throw new ConversionError("Invalid data: URI.", { status: 400 });
  const mime = (m[1] || "text/plain").toLowerCase();
  const buffer = m[3]
    ? Buffer.from((m[4] || "").replace(/\s+/g, ""), "base64")
    : Buffer.from(decodeURIComponent(m[4] || ""), "utf8");
  return { buffer, mime };
}

function extractYouTubeId(urlStr) {
  try {
    const u = new URL(urlStr);
    const host = u.hostname.replace(/^www\./, "").toLowerCase();
    if (host === "youtu.be") return u.pathname.slice(1).split("/")[0] || null;
    if (host === "youtube.com" || host === "m.youtube.com") {
      if (u.pathname === "/watch") return u.searchParams.get("v");
      const m = u.pathname.match(/^\/(?:embed|shorts|v)\/([^/?#]+)/);
      if (m) return m[1];
    }
  } catch {
    return null;
  }
  return null;
}

async function convertYouTube(urlStr, started) {
  const fetched = await safeFetch(urlStr);
  const html = fetched.buffer.toString("utf8");
  const $ = cheerio.load(html);
  const title =
    $('meta[property="og:title"]').attr("content") ||
    $("title").text().replace(/\s*-\s*YouTube$/i, "").trim() ||
    null;
  const description =
    $('meta[property="og:description"]').attr("content") ||
    $('meta[name="description"]').attr("content") ||
    "";
  const parts = ["# YouTube"];
  if (title) parts.push(`## ${title}`);
  const id = extractYouTubeId(urlStr);
  if (id) parts.push(`URL: https://www.youtube.com/watch?v=${id}`);
  if (description) parts.push(`### Description\n${description}`);

  const capMatch = html.match(/"captionTracks":(\[.*?\])/);
  if (capMatch) {
    try {
      const tracks = JSON.parse(capMatch[1]);
      const track = tracks.find((t) => /^en/i.test(t.languageCode || "")) || tracks[0];
      if (track?.baseUrl) {
        const cap = await safeFetch(track.baseUrl);
        const $cap = cheerio.load(cap.buffer.toString("utf8"), { xmlMode: true });
        const lines = $cap("text")
          .map((_, el) => xmlDecode($cap(el).text()).replace(/\s+/g, " ").trim())
          .get()
          .filter(Boolean);
        if (lines.length) parts.push(`### Transcript\n${lines.join(" ")}`);
      }
    } catch {
      // Best effort
    }
  }
  return {
    markdown: parts.join("\n\n").trim(),
    title,
    seconds: Number(((Date.now() - started) / 1000).toFixed(2)),
  };
}

export async function convertUri({ uri, options = {} }) {
  const started = Date.now();
  const clean = (uri || "").trim();
  if (!clean) throw new ConversionError("Please enter a URL to convert.", { status: 400 });
  if (/^data:/i.test(clean)) {
    const { buffer, mime } = parseDataUri(clean);
    return convertBuffer({
      buffer,
      options: { ...options, mime_type: options.mime_type || mime },
    });
  }
  if (extractYouTubeId(clean)) return convertYouTube(clean, started);
  const { buffer, contentType, finalUrl } = await safeFetch(clean);
  return convertBuffer({
    buffer,
    filename: path.posix.basename(new URL(finalUrl).pathname) || null,
    options: { ...options, mime_type: options.mime_type || contentType.split(";")[0].trim() },
    url: finalUrl,
  });
}

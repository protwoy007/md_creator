import express from "express";
import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";
import { ConversionError, convertBuffer, convertUri } from "./lib/converters.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PUBLIC_DIR = path.join(__dirname, "public");
const PORT = Number(process.env.PORT || 3000);
const HOST = "0.0.0.0";
const MAX_BYTES = 100 * 1024 * 1024;
const MAX_LOGS = 200;

const logs = [];
let nextLogId = 1;

function record(level, source, message, hint = "", details = "") {
  const now = new Date();
  const time = [now.getHours(), now.getMinutes(), now.getSeconds()]
    .map((n) => String(n).padStart(2, "0"))
    .join(":");
  logs.push({ id: nextLogId++, time, level, source: source || "", message, hint, details });
  if (logs.length > MAX_LOGS) logs.splice(0, logs.length - MAX_LOGS);
}

function safeDecode(v) {
  if (!v) return "";
  try {
    return decodeURIComponent(String(v));
  } catch {
    return String(v);
  }
}

function parseOptions(headerVal) {
  if (!headerVal) return {};
  try {
    const parsed = JSON.parse(safeDecode(headerVal));
    return parsed && typeof parsed === "object" ? parsed : {};
  } catch {
    return {};
  }
}

const app = express();
app.disable("x-powered-by");

app.use((req, res, next) => {
  res.setHeader("X-Content-Type-Options", "nosniff");
  if (req.path.startsWith("/api/")) res.setHeader("Cache-Control", "no-store");
  next();
});

app.get("/api/logs", (_req, res) => {
  res.json({ entries: logs });
});

app.post("/api/logs-clear", (_req, res) => {
  logs.length = 0;
  res.json({ ok: true });
});

app.post(
  "/api/convert",
  express.raw({ type: () => true, limit: MAX_BYTES }),
  async (req, res) => {
    const source = safeDecode(req.get("X-Filename")) || "pasted content";
    try {
      const options = parseOptions(req.get("X-Options"));
      const body = Buffer.isBuffer(req.body) ? req.body : Buffer.alloc(0);
      const out = await convertBuffer({
        buffer: body,
        filename: source === "pasted content" ? null : source,
        options,
      });
      if (!out.markdown.trim()) {
        out.warning = "No text found";
        record("warning", source, "Conversion finished, but no text was found (file may be scanned/image-only).");
      } else {
        record("info", source, `Converted ${body.length.toLocaleString()} bytes in ${out.seconds} s (${out.markdown.length.toLocaleString()} chars).`);
      }
      res.json(out);
    } catch (err) {
      const status = err instanceof ConversionError ? err.status : 422;
      const msg = err?.message || String(err);
      const hint = err?.hint || "Check the file or try setting the extension under Format hints.";
      record("error", source, msg, hint, err?.stack || "");
      res.status(status).json({ error: msg, hint, details: err?.stack || "" });
    }
  }
);

app.post("/api/convert-uri", express.json({ limit: "2mb" }), async (req, res) => {
  const source = String(req.body?.uri || "").trim();
  try {
    const options = parseOptions(req.get("X-Options"));
    const out = await convertUri({ uri: source, options });
    if (!out.markdown.trim()) {
      out.warning = "No text found";
      record("warning", source, "Conversion finished, but no text was found.");
    } else {
      record("info", source, `Converted URL in ${out.seconds} s (${out.markdown.length.toLocaleString()} chars).`);
    }
    res.json(out);
  } catch (err) {
    const status = err instanceof ConversionError ? err.status : 422;
    const msg = err?.message || String(err);
    const hint = err?.hint || "Verify the URL is publicly accessible.";
    record("error", source || "uri", msg, hint, err?.stack || "");
    res.status(status).json({ error: msg, hint, details: err?.stack || "" });
  }
});

app.use((err, req, res, next) => {
  if (err?.type === "entity.too.large") {
    return res.status(413).json({ error: "File is larger than 100 MB.", hint: "Use a smaller file.", details: "" });
  }
  next(err);
});

app.get("/download/local-app", (_req, res) => {
  res.download(path.join(PUBLIC_DIR, "standalone.html"), "markitdown-local.html");
});

app.get("/download/local-server", async (_req, res, next) => {
  try {
    const zip = new JSZip();
    for (const rel of [
      "package.json",
      "server.js",
      "lib/converters.js",
      "public/index.html",
      "public/standalone.html",
      ".env.example",
    ]) {
      zip.file(rel, await fs.readFile(path.join(__dirname, rel)));
    }
    zip.file(
      "RUN-LOCALLY.txt",
      [
        "MarkItDown Local",
        "================",
        "",
        "Option 1 (Zero install, offline):",
        "  Double-click public/standalone.html to open directly in your browser.",
        "",
        "Option 2 (Local Node.js server with full PDF & URL support):",
        "  1. Install Node.js 20+",
        "  2. Run: npm install",
        "  3. Run: npm start",
        "  4. Open: http://localhost:3000",
        "",
      ].join("\n")
    );
    const buf = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
    res.setHeader("Content-Type", "application/zip");
    res.setHeader("Content-Disposition", 'attachment; filename="markitdown-local-server.zip"');
    res.setHeader("Content-Length", String(buf.length));
    res.send(buf);
  } catch (err) {
    next(err);
  }
});

app.use(express.static(PUBLIC_DIR));

app.get("/", (_req, res) => {
  res.sendFile(path.join(PUBLIC_DIR, "index.html"));
});

record("info", "server", `MarkItDown running on Node.js ${process.version}`);

app.listen(PORT, HOST, () => {
  console.log(`MarkItDown running at http://${HOST}:${PORT}/`);
});

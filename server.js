import express from "express";
import path from "node:path";
import { fileURLToPath } from "node:url";
import {
  ConversionError,
  convertBuffer,
  convertUri,
  DEPENDENCIES,
} from "./lib/converters.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PUBLIC_DIR = path.join(__dirname, "public");
const VERSION = "0.1.9";
const PORT = Number(process.env.PORT || 3000);
const HOST = "0.0.0.0";
const MAX_BYTES = 100 * 1024 * 1024; // 100 MB
const MAX_LOGS = 300;

const logs = [];
let nextLogId = 1;

function formatTime(date = new Date()) {
  const pad = (n) => String(n).padStart(2, "0");
  return `${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`;
}

function record(level, source, message, hint = "", details = "") {
  const entry = {
    id: nextLogId++,
    time: formatTime(),
    level,
    source: source || "",
    message: String(message || ""),
    hint: String(hint || ""),
    details: String(details || ""),
  };
  logs.push(entry);
  if (logs.length > MAX_LOGS) {
    logs.splice(0, logs.length - MAX_LOGS);
  }
  return entry;
}

function safeDecode(value) {
  if (!value) return "";
  try {
    return decodeURIComponent(String(value));
  } catch {
    return String(value);
  }
}

function parseOptions(headerVal) {
  if (!headerVal) return {};
  try {
    const parsed = JSON.parse(safeDecode(headerVal));
    return parsed && typeof parsed === "object" ? parsed : {};
  } catch {
    throw new ConversionError("Invalid X-Options header.", {
      status: 400,
      hint: "Reload the page and try again.",
    });
  }
}

function explainError(err) {
  if (err instanceof ConversionError) {
    return {
      status: err.status || 422,
      error: err.message,
      hint: err.hint || "",
      details: err.details || "",
    };
  }
  const message = `${err?.name || "Error"}: ${err?.message || String(err)}`;
  const lower = message.toLowerCase();
  let hint =
    "Open Technical details below for the exact cause, or check the Logs panel.";
  if (lower.includes("openai") || lower.includes("api key") || lower.includes("401")) {
    hint =
      "The AI model request failed. Check the model name, base URL and API key, or clear the model to turn it off.";
  } else if (lower.includes("azure")) {
    hint =
      "Azure request failed. Check the endpoint and AZURE_API_KEY, or switch back to the offline converters.";
  } else if (lower.includes("invalid mime")) {
    hint = "Enter a valid MIME type such as text/html under Format hints.";
  }
  return {
    status: 422,
    error: message,
    hint,
    details: err?.stack || "",
  };
}

const app = express();
app.disable("x-powered-by");

// Security headers suitable for both standalone and iframe preview hosting
app.use((req, res, next) => {
  res.setHeader("X-Content-Type-Options", "nosniff");
  if (req.path.startsWith("/api/")) {
    res.setHeader("Cache-Control", "no-store");
  }
  next();
});

app.get("/api/info", (_req, res) => {
  res.json({
    version: VERSION,
    log_file: "",
    plugins: [],
    dependencies: {
      ...DEPENDENCIES,
      docintel: Boolean(process.env.AZURE_API_KEY),
    },
    env: {
      docintel_endpoint: process.env.MARKITDOWN_DOCINTEL_ENDPOINT || "",
      cu_endpoint: process.env.MARKITDOWN_CU_ENDPOINT || "",
      openai_key: Boolean(process.env.OPENAI_API_KEY),
    },
  });
});

app.get("/api/logs", (_req, res) => {
  res.json({ entries: logs, file: "" });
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
      if (body.length === 0) {
        throw new ConversionError("The file is empty.", {
          status: 400,
          hint: "Choose a non-empty file or paste some content.",
        });
      }
      const out = await convertBuffer({
        buffer: body,
        filename: source === "pasted content" ? null : source,
        options,
      });
      if (!out.markdown.trim()) {
        out.warning = "No text found";
        record(
          "warning",
          source,
          "Conversion finished but no text was found.",
          "If this is a scanned (image-only) PDF, turn on an AI model for OCR under 'Describe images and OCR', or use Azure Document Intelligence."
        );
      } else {
        record(
          "info",
          source,
          `Converted ${body.length.toLocaleString()} bytes in ${out.seconds} s, ${out.markdown.length.toLocaleString()} characters of Markdown.`
        );
      }
      res.json(out);
    } catch (err) {
      const info = explainError(err);
      record("error", source, info.error, info.hint, info.details);
      res.status(info.status).json({
        error: info.error,
        hint: info.hint,
        details: info.details,
      });
    }
  }
);

app.post(
  "/api/convert-uri",
  express.json({ limit: "2mb" }),
  async (req, res) => {
    let source = "";
    try {
      const options = parseOptions(req.get("X-Options"));
      source = String(req.body?.uri || "").trim();
      const out = await convertUri({ uri: source, options });
      if (!out.markdown.trim()) {
        out.warning = "No text found";
        record(
          "warning",
          source,
          "Conversion finished but no text was found."
        );
      } else {
        record(
          "info",
          source,
          `Converted URL in ${out.seconds} s, ${out.markdown.length.toLocaleString()} characters of Markdown.`
        );
      }
      res.json(out);
    } catch (err) {
      const info = explainError(err);
      record("error", source || "uri", info.error, info.hint, info.details);
      res.status(info.status).json({
        error: info.error,
        hint: info.hint,
        details: info.details,
      });
    }
  }
);

// Handle body-parser payload-too-large cleanly
app.use((err, req, res, next) => {
  if (err?.type === "entity.too.large") {
    const source = safeDecode(req.get("X-Filename")) || "upload";
    record("error", source, "File is larger than 100 MB.", "Use a smaller file.");
    return res.status(413).json({
      error: "File is larger than 100 MB.",
      hint: "Use a smaller file.",
      details: "",
    });
  }
  next(err);
});

app.use(express.static(PUBLIC_DIR));

app.get("/", (_req, res) => {
  res.sendFile(path.join(PUBLIC_DIR, "index.html"));
});

record("info", "server", `MarkItDown ${VERSION} starting on Node.js ${process.version}`);

app.listen(PORT, HOST, () => {
  console.log(`MarkItDown web UI running at http://${HOST}:${PORT}/`);
});

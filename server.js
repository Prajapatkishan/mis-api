const express = require("express");
const multer = require("multer");
const cors = require("cors");
const { parseWorkbook } = require("./lib/parseWorkbook");
const { buildDeck } = require("./lib/buildDeck");

const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 10 * 1024 * 1024 } });

app.use(cors()); // allows Bubble's servers to call this API from the browser/workflow

// Simple health check — visit this URL in a browser to confirm the server is alive.
app.get("/", (req, res) => {
  res.json({ status: "ok", message: "MIS API is running" });
});

/**
 * POST /api/dashboard-data
 * Body: multipart/form-data with a field named "file" (the filled MIS Input .xlsx)
 * Returns: JSON with { monthly, opexBreakup, companyName } for the Bubble dashboard to render.
 */
app.post("/api/dashboard-data", upload.single("file"), (req, res) => {
  if (!req.file) {
    return res.status(400).json({ error: "No file uploaded. Send it as form field 'file'." });
  }
  try {
    const parsed = parseWorkbook(req.file.buffer);
    res.json(parsed);
  } catch (err) {
    res.status(422).json({ error: err.message || "Couldn't parse this file." });
  }
});

/**
 * POST /api/export-pptx
 * Body: multipart/form-data with a field named "file" (the filled MIS Input .xlsx)
 * Returns: the generated .pptx file as a binary download.
 */
app.post("/api/export-pptx", upload.single("file"), async (req, res) => {
  if (!req.file) {
    return res.status(400).json({ error: "No file uploaded. Send it as form field 'file'." });
  }
  try {
    const parsed = parseWorkbook(req.file.buffer);
    const buffer = await buildDeck(parsed);
    const safeName = parsed.companyName.replace(/[^a-z0-9]/gi, "_");
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.presentationml.presentation");
    res.setHeader("Content-Disposition", `attachment; filename="Investor_Update_${safeName}.pptx"`);
    res.send(buffer);
  } catch (err) {
    res.status(422).json({ error: err.message || "Couldn't generate the report." });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`MIS API listening on port ${PORT}`);
});

// Portfolio server:
//   1. Serves the website files (index.html, about.css, about.js, images...)
//   2. Receives contact-form submissions and appends each one as a new
//      row in an Excel file (server/messages.xlsx).
//
// Run:
//   1. npm install express cors xlsx
//   2. node server.js
//
// Open http://localhost:3000 to see the site.
// Open server/messages.xlsx in Excel any time to read your messages.
//
// Folder layout expected:
//   my-site/
//     index.html
//     about.css  about.js  images/ ...
//     server/
//       server.js   <- this file
//       messages.xlsx (created automatically)

const express = require("express");
const cors = require("cors");
const XLSX = require("xlsx");
const path = require("path");
const fs = require("fs");

const app = express();
const PORT = process.env.PORT || 3000;
const SITE_DIR = path.join(__dirname, "..");
const FILE_PATH = path.join(__dirname, "messages.xlsx");
const SHEET_NAME = "Messages";

const LIMITS = { name: 100, email: 150, message: 3000 };
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

app.use(cors());
app.use(express.json({ limit: "20kb" }));

// ---------- Excel helpers ----------

// Create the Excel file with headers if it doesn't exist yet
function ensureFileExists() {
  if (!fs.existsSync(FILE_PATH)) {
    const worksheet = XLSX.utils.aoa_to_sheet([["Date", "Name", "Email", "Message"]]);
    worksheet["!cols"] = [{ wch: 22 }, { wch: 24 }, { wch: 30 }, { wch: 70 }];
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, SHEET_NAME);
    XLSX.writeFile(workbook, FILE_PATH);
  }
}

// Trim, cap the length, and stop Excel from treating text as a formula
// (a message starting with = + - @ could otherwise run as a formula).
function clean(value, max) {
  let text = String(value ?? "").trim().slice(0, max);
  if (/^[=+\-@\t\r]/.test(text)) text = "'" + text;
  return text;
}

// Append one row to the Excel file
function appendMessage({ name, email, message }) {
  ensureFileExists();

  const workbook = XLSX.readFile(FILE_PATH);
  const worksheet = workbook.Sheets[SHEET_NAME];

  XLSX.utils.sheet_add_json(
    worksheet,
    [
      {
        Date: new Date().toLocaleString("en-GB", { timeZone: "Africa/Nairobi" }),
        Name: name,
        Email: email,
        Message: message,
      },
    ],
    { header: ["Date", "Name", "Email", "Message"], skipHeader: true, origin: -1 }
  );

  XLSX.writeFile(workbook, FILE_PATH);
}

// Save one message at a time so two quick submissions
// can't overwrite each other in the file.
let queue = Promise.resolve();
function saveMessage(data) {
  const run = queue.then(() => appendMessage(data));
  queue = run.catch(() => {});
  return run;
}

// ---------- API ----------

app.post("/submit", async (req, res) => {
  const name = clean(req.body?.name, LIMITS.name);
  const email = clean(req.body?.email, LIMITS.email);
  const message = clean(req.body?.message, LIMITS.message);

  if (!name || !email || !message) {
    return res.status(400).json({ error: "Name, email, and message are all required." });
  }
  if (!EMAIL_RE.test(email)) {
    return res.status(400).json({ error: "Please enter a valid email address." });
  }

  try {
    await saveMessage({ name, email, message });
    res.status(200).json({ status: "ok" });
  } catch (err) {
    console.error("Failed to save message:", err);
    res.status(500).json({ error: "Something went wrong saving your message." });
  }
});

// Quick way to check the server is alive
app.get("/health", (req, res) => {
  res.json({ status: "ok" });
});

// ---------- Website files ----------

// Keep the server folder (messages.xlsx, server.js) and node_modules private
app.use(["/server", "/node_modules"], (req, res) => res.status(404).end());

app.use(express.static(SITE_DIR, { index: "index.html", dotfiles: "ignore" }));

app.listen(PORT, () => {
  console.log(`Site and contact server running at http://localhost:${PORT}`);
  console.log(`Messages will be saved to ${FILE_PATH}`);
});
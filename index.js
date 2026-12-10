const express = require("express");
const path = require("path");
const { google } = require("googleapis");

const app = express();
const PORT = process.env.PORT || 3000;
const SPREADSHEET_ID =
  process.env.SPREADSHEET_ID || "13hgFrJPHbzrfXb2-tMHJ5lZbtQhSVvyJwRwYaTi9aII";
const DAILY_SHEET_NAME = process.env.DAILY_SHEET_NAME || "Daily Sheet";
const STORE_SHEET_NAME = process.env.STORE_SHEET_NAME || "Store";

app.use(express.json());
app.use(
  express.static(path.join(__dirname, "public"), {
    setHeaders(res, filePath) {
      if (filePath.endsWith("sw.js")) {
        // The service worker must always be revalidated so updates ship.
        res.setHeader("Cache-Control", "no-cache");
      }
    },
  })
);

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function getPrivateKey() {
  if (process.env.GOOGLE_PRIVATE_KEY) {
    return process.env.GOOGLE_PRIVATE_KEY.replace(/\\n/g, "\n");
  }

  if (process.env.GOOGLE_SERVICE_ACCOUNT_JSON) {
    const credentials = JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON);
    return credentials.private_key;
  }

  return "";
}

function getClientEmail() {
  if (process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL) {
    return process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL;
  }

  if (process.env.GOOGLE_SERVICE_ACCOUNT_JSON) {
    const credentials = JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON);
    return credentials.client_email;
  }

  return "";
}

function getSheetsClient() {
  const clientEmail = getClientEmail();
  const privateKey = getPrivateKey();

  if (!clientEmail || !privateKey) {
    throw new Error(
      "Missing Google credentials. Set GOOGLE_SERVICE_ACCOUNT_EMAIL and GOOGLE_PRIVATE_KEY, or GOOGLE_SERVICE_ACCOUNT_JSON."
    );
  }

  const auth = new google.auth.JWT({
    email: clientEmail,
    key: privateKey,
    scopes: ["https://www.googleapis.com/auth/spreadsheets"],
  });

  return google.sheets({ version: "v4", auth });
}

function todayInLocalInputFormat() {
  const now = new Date();
  const offset = now.getTimezoneOffset();
  const local = new Date(now.getTime() - offset * 60 * 1000);
  return local.toISOString().slice(0, 10);
}

function calculateDuration(timeIn, timeOut) {
  if (!timeIn || !timeOut) return "";

  const [inHours, inMinutes] = timeIn.split(":").map(Number);
  const [outHours, outMinutes] = timeOut.split(":").map(Number);

  if (
    Number.isNaN(inHours) ||
    Number.isNaN(inMinutes) ||
    Number.isNaN(outHours) ||
    Number.isNaN(outMinutes)
  ) {
    return "";
  }

  let start = inHours * 60 + inMinutes;
  let end = outHours * 60 + outMinutes;

  if (end < start) end += 24 * 60;

  const totalMinutes = end - start;
  const hours = Math.floor(totalMinutes / 60);
  const minutes = totalMinutes % 60;

  return `${String(hours).padStart(2, "0")}:${String(minutes).padStart(2, "0")}`;
}

async function readStores() {
  const sheets = getSheetsClient();
  const response = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `'${STORE_SHEET_NAME}'!A:A`,
  });

  const rows = response.data.values || [];
  const stores = rows
    .flat()
    .map((store) => String(store || "").trim())
    .filter(Boolean);

  if (stores[0] && stores[0].toLowerCase() === "store") {
    stores.shift();
  }

  return [...new Set(stores)];
}

async function appendVisit({ date, store, timeIn, timeOut, note }) {
  const sheets = getSheetsClient();
  const duration = calculateDuration(timeIn, timeOut);

  if (!date || !store || !timeIn || !timeOut) {
    const error = new Error("Date, Store, Time In, and Time Out are required.");
    error.status = 400;
    throw error;
  }

  await sheets.spreadsheets.values.append({
    spreadsheetId: SPREADSHEET_ID,
    range: `'${DAILY_SHEET_NAME}'!A:F`,
    valueInputOption: "USER_ENTERED",
    insertDataOption: "INSERT_ROWS",
    requestBody: {
      values: [[date, store, timeIn, timeOut, duration, note || ""]],
    },
  });

  return { date, store, timeIn, timeOut, duration, note: note || "" };
}

app.get("/api/stores", async (req, res) => {
  try {
    const stores = await readStores();
    res.json({ stores });
  } catch (error) {
    res.status(500).json({ message: error.message });
  }
});

app.post("/api/visits", async (req, res) => {
  try {
    const saved = await appendVisit({
      date: String(req.body.date || "").trim(),
      store: String(req.body.store || "").trim(),
      timeIn: String(req.body.timeIn || "").trim(),
      timeOut: String(req.body.timeOut || "").trim(),
      note: String(req.body.note || "").trim(),
    });
    res.status(201).json({ visit: saved });
  } catch (error) {
    res.status(error.status || 500).json({ message: error.message });
  }
});

app.get("/", (req, res) => {
  const today = escapeHtml(todayInLocalInputFormat());

  res.type("html").send(`<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>PG Daily Itinerary Store Visits</title>
  <meta name="description" content="Log daily store visits straight to Google Sheets.">
  <meta name="theme-color" content="#0f3d2e">
  <link rel="manifest" href="/manifest.webmanifest">
  <link rel="icon" type="image/png" sizes="32x32" href="/icons/favicon-32.png">
  <link rel="icon" type="image/png" sizes="512x512" href="/icons/icon-512.png">
  <link rel="apple-touch-icon" href="/icons/apple-touch-icon.png">
  <meta name="apple-mobile-web-app-capable" content="yes">
  <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
  <meta name="apple-mobile-web-app-title" content="PG Visits">
  <meta name="mobile-web-app-capable" content="yes">
  <style>
    :root {
      color-scheme: light;
      --ink: #12261c;
      --muted: #4c6356;
      --line: #c6ddcb;
      --field: #f3f9f4;
      --page: #e4f0e6;
      --panel: #ffffff;
      --forest: #0f3d2e;
      --forest-deep: #0a2e21;
      --forest-soft: #16553f;
      --accent: #0f3d2e;
      --accent-dark: #0a2e21;
      --gold: #c9a227;
      --gold-bright: #e0bb45;
      --mint: #cfe9d6;
      --mint-bright: #8fce9b;
      --danger: #b42318;
      --success: #0a7a44;
      --shadow: 0 22px 54px rgba(10, 46, 33, 0.20);
    }

    * {
      box-sizing: border-box;
    }

    body {
      margin: 0;
      min-height: 100vh;
      font-family: Arial, Helvetica, sans-serif;
      background:
        radial-gradient(1200px 520px at 12% -8%, rgba(15, 61, 46, 0.22), transparent 60%),
        radial-gradient(900px 480px at 110% 8%, rgba(201, 162, 39, 0.20), transparent 58%),
        linear-gradient(180deg, #eef6ef, var(--page));
      color: var(--ink);
    }

    main {
      width: min(960px, calc(100% - 32px));
      margin: 0 auto;
      padding: 36px 0;
    }

    .topbar {
      display: flex;
      justify-content: space-between;
      align-items: flex-end;
      gap: 16px;
      margin-bottom: 18px;
    }

    h1 {
      margin: 0;
      font-size: clamp(28px, 4vw, 42px);
      line-height: 1.08;
      letter-spacing: 0;
      color: var(--forest);
    }

    h1 .accent {
      color: var(--gold);
    }

    .subtitle {
      margin: 4px 0 0;
      color: var(--muted);
      font-size: 14px;
      font-weight: 600;
    }

    .sheet-link {
      display: inline-flex;
      align-items: center;
      gap: 8px;
      color: var(--forest);
      background: var(--mint);
      border: 1px solid var(--mint-bright);
      padding: 10px 16px;
      border-radius: 999px;
      font-weight: 800;
      text-decoration: none;
      white-space: nowrap;
      transition: background 0.15s ease, color 0.15s ease;
    }

    .sheet-link:hover {
      background: var(--forest);
      color: #fff;
      border-color: var(--forest);
    }

    .shell {
      display: grid;
      grid-template-columns: 1.4fr 0.8fr;
      gap: 18px;
      align-items: start;
    }

    .panel {
      position: relative;
      background: var(--panel);
      border: 1px solid rgba(146, 196, 160, 0.55);
      border-radius: 14px;
      box-shadow: var(--shadow);
      overflow: hidden;
    }

    .panel::before {
      content: "";
      position: absolute;
      inset: 0 0 auto 0;
      height: 5px;
      background: linear-gradient(90deg, var(--forest), var(--gold) 55%, var(--mint-bright));
    }

    form {
      padding: 22px;
    }

    .grid {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 16px;
    }

    label {
      display: grid;
      gap: 7px;
      color: var(--muted);
      font-size: 13px;
      font-weight: 700;
    }

    input,
    select,
    textarea {
      width: 100%;
      min-height: 44px;
      border: 1px solid var(--line);
      border-radius: 7px;
      background: var(--field);
      color: var(--ink);
      font: inherit;
      font-size: 15px;
      padding: 10px 12px;
      outline: none;
    }

    input:focus,
    select:focus,
    textarea:focus {
      border-color: var(--forest-soft);
      box-shadow: 0 0 0 3px rgba(201, 162, 39, 0.28);
    }

    textarea {
      min-height: 114px;
      resize: vertical;
    }

    .span-2 {
      grid-column: 1 / -1;
    }

    .duration-box {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      min-height: 44px;
      padding: 10px 12px;
      border: 1px solid var(--gold);
      border-radius: 7px;
      background: linear-gradient(180deg, #fbf3d6, #f6e9bd);
      color: #6b5208;
      font-weight: 800;
    }

    .duration-box span:first-child {
      font-size: 18px;
      color: var(--forest);
    }

    .actions {
      display: flex;
      align-items: center;
      justify-content: flex-end;
      gap: 12px;
      margin-top: 18px;
    }

    button {
      min-height: 44px;
      border: 0;
      border-radius: 999px;
      background: linear-gradient(180deg, var(--gold-bright), var(--gold));
      color: var(--forest-deep);
      font: inherit;
      font-weight: 800;
      letter-spacing: 0.2px;
      padding: 0 24px;
      cursor: pointer;
      box-shadow: 0 10px 22px rgba(201, 162, 39, 0.35);
      transition: transform 0.12s ease, box-shadow 0.12s ease, filter 0.12s ease;
    }

    button:hover {
      filter: brightness(1.04);
      box-shadow: 0 12px 26px rgba(201, 162, 39, 0.45);
    }

    button:active {
      transform: translateY(1px);
    }

    button:disabled {
      cursor: wait;
      opacity: 0.7;
    }

    .status {
      min-height: 20px;
      font-size: 14px;
      color: var(--muted);
    }

    .status.error {
      color: var(--danger);
    }

    .status.success {
      color: var(--success);
    }

    .summary {
      padding: 20px;
    }

    .summary h2 {
      margin: 0 0 14px;
      font-size: 18px;
      letter-spacing: 0;
      color: var(--forest);
    }

    .summary dl {
      display: grid;
      gap: 12px;
      margin: 0;
    }

    .summary div {
      display: grid;
      gap: 3px;
      padding-bottom: 12px;
      border-bottom: 1px solid var(--line);
    }

    .summary div:last-child {
      border-bottom: 0;
      padding-bottom: 0;
    }

    dt {
      color: var(--forest-soft);
      font-size: 12px;
      font-weight: 800;
      letter-spacing: 0.4px;
      text-transform: uppercase;
    }

    dd {
      margin: 0;
      overflow-wrap: anywhere;
      font-weight: 700;
    }

    @media (max-width: 760px) {
      main {
        width: min(100% - 20px, 960px);
        padding: 20px 0;
      }

      .topbar,
      .actions {
        align-items: stretch;
        flex-direction: column;
      }

      .sheet-link,
      button {
        width: 100%;
        text-align: center;
      }

      .shell,
      .grid {
        grid-template-columns: 1fr;
      }

      form,
      .summary {
        padding: 16px;
      }
    }
  </style>
</head>
<body>
  <main>
    <div class="topbar">
      <div>
        <h1>PG Daily Itinerary <span class="accent">Store Visits</span></h1>
        <p class="subtitle">Log each visit straight to your Google Sheet.</p>
      </div>
      <a class="sheet-link" href="https://docs.google.com/spreadsheets/d/${escapeHtml(SPREADSHEET_ID)}/edit?gid=0#gid=0" target="_blank" rel="noreferrer">Open Google Sheet &rarr;</a>
    </div>

    <section class="shell">
      <form class="panel" id="visitForm">
        <div class="grid">
          <label>
            Date
            <input id="date" name="date" type="date" value="${today}" required>
          </label>

          <label>
            Store
            <select id="store" name="store" required>
              <option value="">Loading stores...</option>
            </select>
          </label>

          <label>
            Time In
            <input id="timeIn" name="timeIn" type="time" required>
          </label>

          <label>
            Time Out
            <input id="timeOut" name="timeOut" type="time" required>
          </label>

          <label>
            Duration
            <div class="duration-box"><span id="duration">00:00</span><span>HH:MM</span></div>
          </label>

          <label class="span-2">
            Note optional
            <textarea id="note" name="note" placeholder="Add visit notes here"></textarea>
          </label>
        </div>

        <div class="actions">
          <div class="status" id="status" role="status" aria-live="polite"></div>
          <button id="saveButton" type="submit">Save Visit</button>
        </div>
      </form>

      <aside class="panel summary">
        <h2>Latest Entry</h2>
        <dl>
          <div><dt>Date</dt><dd id="previewDate">-</dd></div>
          <div><dt>Store</dt><dd id="previewStore">-</dd></div>
          <div><dt>Time</dt><dd id="previewTime">-</dd></div>
          <div><dt>Duration</dt><dd id="previewDuration">-</dd></div>
          <div><dt>Note</dt><dd id="previewNote">-</dd></div>
        </dl>
      </aside>
    </section>
  </main>

  <script>
    const form = document.getElementById("visitForm");
    const dateInput = document.getElementById("date");
    const storeInput = document.getElementById("store");
    const timeInInput = document.getElementById("timeIn");
    const timeOutInput = document.getElementById("timeOut");
    const noteInput = document.getElementById("note");
    const durationOutput = document.getElementById("duration");
    const statusOutput = document.getElementById("status");
    const saveButton = document.getElementById("saveButton");

    function setStatus(message, type = "") {
      statusOutput.textContent = message;
      statusOutput.className = "status" + (type ? " " + type : "");
    }

    function durationBetween(timeIn, timeOut) {
      if (!timeIn || !timeOut) return "00:00";
      const [inHours, inMinutes] = timeIn.split(":").map(Number);
      const [outHours, outMinutes] = timeOut.split(":").map(Number);
      let start = inHours * 60 + inMinutes;
      let end = outHours * 60 + outMinutes;
      if (end < start) end += 24 * 60;
      const total = end - start;
      const hours = Math.floor(total / 60);
      const minutes = total % 60;
      return String(hours).padStart(2, "0") + ":" + String(minutes).padStart(2, "0");
    }

    function refreshPreview() {
      const duration = durationBetween(timeInInput.value, timeOutInput.value);
      durationOutput.textContent = duration;
      document.getElementById("previewDate").textContent = dateInput.value || "-";
      document.getElementById("previewStore").textContent = storeInput.value || "-";
      document.getElementById("previewTime").textContent =
        timeInInput.value && timeOutInput.value ? timeInInput.value + " - " + timeOutInput.value : "-";
      document.getElementById("previewDuration").textContent = duration;
      document.getElementById("previewNote").textContent = noteInput.value || "-";
    }

    async function loadStores() {
      try {
        const response = await fetch("/api/stores");
        const data = await response.json();

        if (!response.ok) throw new Error(data.message || "Unable to load stores.");

        storeInput.innerHTML = '<option value="">Select store</option>';

        if (!data.stores.length) {
          storeInput.innerHTML = '<option value="">No stores found on Store sheet</option>';
          return;
        }

        for (const store of data.stores) {
          const option = document.createElement("option");
          option.value = store;
          option.textContent = store;
          storeInput.appendChild(option);
        }
      } catch (error) {
        storeInput.innerHTML = '<option value="">Store list unavailable</option>';
        setStatus(error.message, "error");
      }
    }

    form.addEventListener("input", refreshPreview);
    form.addEventListener("change", refreshPreview);

    form.addEventListener("submit", async (event) => {
      event.preventDefault();
      saveButton.disabled = true;
      setStatus("Saving...");

      try {
        const response = await fetch("/api/visits", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            date: dateInput.value,
            store: storeInput.value,
            timeIn: timeInInput.value,
            timeOut: timeOutInput.value,
            note: noteInput.value
          })
        });

        const data = await response.json();
        if (!response.ok) throw new Error(data.message || "Unable to save visit.");

        setStatus("Saved to Daily Sheet.", "success");
        timeInInput.value = "";
        timeOutInput.value = "";
        noteInput.value = "";
        refreshPreview();
      } catch (error) {
        setStatus(error.message, "error");
      } finally {
        saveButton.disabled = false;
      }
    });

    loadStores();
    refreshPreview();

    if ("serviceWorker" in navigator) {
      window.addEventListener("load", () => {
        navigator.serviceWorker.register("/sw.js").catch(() => {});
      });
    }
  </script>
</body>
</html>`);
});

app.listen(PORT, () => {
  console.log(`PG Daily Itinerary Store Visits is running on port ${PORT}`);
});

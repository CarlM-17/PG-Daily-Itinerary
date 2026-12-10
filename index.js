const express = require("express");
const { google } = require("googleapis");

const app = express();
const PORT = process.env.PORT || 3000;
const SPREADSHEET_ID =
  process.env.SPREADSHEET_ID || "13hgFrJPHbzrfXb2-tMHJ5lZbtQhSVvyJwRwYaTi9aII";
const DAILY_SHEET_NAME = process.env.DAILY_SHEET_NAME || "Daily Sheet";
const ITINERARY_SHEET_NAME = process.env.ITINERARY_SHEET_NAME || "Itinerary";
const TIMESHEET_SHEET_NAME = process.env.TIMESHEET_SHEET_NAME || "TimeSheet";
const STORE_SHEET_NAME = process.env.STORE_SHEET_NAME || "Store";
const STORE_LIST_SHEET_NAME = process.env.STORE_LIST_SHEET_NAME || "StoreList";
const ITINERARY_SUMMARY_SHEET_NAME =
  process.env.ITINERARY_SUMMARY_SHEET_NAME || "Itinerary Summary";
const DAILY_BACKUP_SHEET_NAME = process.env.DAILY_BACKUP_SHEET_NAME || "Daily Backup";
const BACKUP_MIN_INTERVAL_MS = 10 * 60 * 1000;
let lastDailyBackupAt = 0;

app.use(express.json());

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function getPrivateKey() {
  const jsonCredentials = getServiceAccountJson();

  if (jsonCredentials && jsonCredentials.private_key) {
    return normalizePrivateKey(jsonCredentials.private_key);
  }

  if (process.env.GOOGLE_PRIVATE_KEY_BASE64) {
    return normalizePrivateKey(
      Buffer.from(process.env.GOOGLE_PRIVATE_KEY_BASE64, "base64").toString("utf8")
    );
  }

  const key =
    process.env.GOOGLE_PRIVATE_KEY ||
    process.env.Google_Private_Key ||
    process.env.GOOGLE_SERVICE_ACCOUNT_PRIVATE_KEY;

  if (key) {
    return normalizePrivateKey(key);
  }

  return "";
}

function normalizePrivateKey(value) {
  let key = String(value || "").trim();

  if (
    (key.startsWith('"') && key.endsWith('"')) ||
    (key.startsWith("'") && key.endsWith("'"))
  ) {
    key = key.slice(1, -1);
  }

  return key.replace(/\\n/g, "\n");
}

function getClientEmail() {
  const jsonCredentials = getServiceAccountJson();

  if (jsonCredentials && jsonCredentials.client_email) {
    return jsonCredentials.client_email;
  }

  const email =
    process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL ||
    process.env.Google_Service_Account_email ||
    process.env.GOOGLE_CLIENT_EMAIL ||
    process.env.CLIENT_EMAIL;

  if (email) {
    return String(email).trim();
  }

  return "";
}

function getServiceAccountJson() {
  const json =
    process.env.GOOGLE_SERVICE_ACCOUNT_JSON ||
    process.env.Google_Service_Account_JSON ||
    process.env.GOOGLE_CREDENTIALS_JSON;

  if (json) {
    return JSON.parse(json);
  }

  if (process.env.GOOGLE_SERVICE_ACCOUNT_JSON_BASE64) {
    const decoded = Buffer.from(
      process.env.GOOGLE_SERVICE_ACCOUNT_JSON_BASE64,
      "base64"
    ).toString("utf8");
    return JSON.parse(decoded);
  }

  return null;
}

function getSheetsClient() {
  const clientEmail = getClientEmail();
  const privateKey = getPrivateKey();

  if (!clientEmail || !privateKey) {
    throw new Error(
      "Missing Google credentials. Set GOOGLE_SERVICE_ACCOUNT_EMAIL and GOOGLE_PRIVATE_KEY, or GOOGLE_SERVICE_ACCOUNT_JSON."
    );
  }

  if (!privateKey.includes("-----BEGIN PRIVATE KEY-----")) {
    throw new Error(
      "Invalid Google private key. Use the service account private_key value, not private_key_id."
    );
  }

  const auth = new google.auth.JWT({
    email: clientEmail,
    key: privateKey,
    scopes: ["https://www.googleapis.com/auth/spreadsheets"],
  });

  return google.sheets({ version: "v4", auth });
}

function quoteSheetName(sheetName) {
  return `'${String(sheetName).replaceAll("'", "''")}'`;
}

function normalizeSheetTitle(sheetName) {
  return String(sheetName || "")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");
}

async function resolveSheetInfo(sheets, preferredName) {
  const metadata = await sheets.spreadsheets.get({
    spreadsheetId: SPREADSHEET_ID,
    fields: "sheets.properties(sheetId,title)",
  });

  const sheetInfos = (metadata.data.sheets || [])
    .map((sheet) => sheet.properties)
    .filter((properties) => properties && properties.title);
  const titles = sheetInfos.map((sheet) => sheet.title);
  const preferred = String(preferredName || "").trim();
  const exact = sheetInfos.find((sheet) => sheet.title === preferred);

  if (exact) return exact;

  const normalizedPreferred = normalizeSheetTitle(preferred);
  const normalized = sheetInfos.find(
    (sheet) => normalizeSheetTitle(sheet.title) === normalizedPreferred
  );

  if (normalized) return normalized;

  const error = new Error(
    `Sheet tab "${preferred}" was not found. Available tabs: ${titles.join(", ")}`
  );
  error.status = 400;
  throw error;
}

async function ensureSheetInfo(sheets, preferredName) {
  try {
    return await resolveSheetInfo(sheets, preferredName);
  } catch (error) {
    if (error.status !== 400) throw error;
  }

  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: SPREADSHEET_ID,
    requestBody: {
      requests: [
        {
          addSheet: {
            properties: {
              title: preferredName,
            },
          },
        },
      ],
    },
  });

  return resolveSheetInfo(sheets, preferredName);
}

async function resolveSheetName(sheets, preferredName) {
  const sheetInfo = await resolveSheetInfo(sheets, preferredName);
  return sheetInfo.title;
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

function parseTimeToMinutes(value) {
  const text = String(value || "").trim();

  if (!text) return null;

  const amPmMatch = text.match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)$/i);

  if (amPmMatch) {
    let hours = Number(amPmMatch[1]);
    const minutes = Number(amPmMatch[2]);
    const period = amPmMatch[3].toUpperCase();

    if (period === "PM" && hours < 12) hours += 12;
    if (period === "AM" && hours === 12) hours = 0;

    return hours * 60 + minutes;
  }

  const hourMinuteMatch = text.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);

  if (hourMinuteMatch) {
    return Number(hourMinuteMatch[1]) * 60 + Number(hourMinuteMatch[2]);
  }

  return null;
}

function minutesToClock(totalMinutes) {
  const normalized = ((totalMinutes % 1440) + 1440) % 1440;
  const hours = Math.floor(normalized / 60);
  const minutes = normalized % 60;

  return `${String(hours).padStart(2, "0")}:${String(minutes).padStart(2, "0")}`;
}

function minutesToDuration(startMinutes, endMinutes) {
  let adjustedEnd = endMinutes;

  if (adjustedEnd < startMinutes) {
    adjustedEnd += 24 * 60;
  }

  const totalMinutes = adjustedEnd - startMinutes;
  const hours = Math.floor(totalMinutes / 60);
  const minutes = totalMinutes % 60;

  return `${String(hours).padStart(2, "0")}:${String(minutes).padStart(2, "0")}`;
}

function durationToMinutes(value) {
  const match = String(value || "").trim().match(/^(\d+):(\d{2})$/);

  if (!match) return null;

  return Number(match[1]) * 60 + Number(match[2]);
}

function minutesToDurationText(totalMinutes) {
  const safeMinutes = Math.max(Number(totalMinutes) || 0, 0);
  const hours = Math.floor(safeMinutes / 60);
  const minutes = safeMinutes % 60;

  if (hours && minutes) return `${hours}h ${minutes}m`;
  if (hours) return `${hours}h`;
  return `${minutes}m`;
}

function normalizeStoreKey(value) {
  return String(value || "").trim().toLowerCase();
}

function formatItineraryDate(inputDate) {
  const [year, month, day] = String(inputDate || "").split("-").map(Number);

  if (!year || !month || !day) {
    return inputDate;
  }

  return new Intl.DateTimeFormat("en-US", {
    month: "long",
    day: "numeric",
    year: "numeric",
  }).format(new Date(year, month - 1, day));
}

function normalizeDateKey(value) {
  const text = String(value || "").trim();

  if (!text) return "";

  const isoMatch = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (isoMatch) {
    return [
      isoMatch[1],
      isoMatch[2].padStart(2, "0"),
      isoMatch[3].padStart(2, "0"),
    ].join("-");
  }

  const slashMatch = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (slashMatch) {
    return [
      slashMatch[3],
      slashMatch[1].padStart(2, "0"),
      slashMatch[2].padStart(2, "0"),
    ].join("-");
  }

  const parsed = new Date(text);

  if (!Number.isNaN(parsed.getTime())) {
    return [
      parsed.getFullYear(),
      String(parsed.getMonth() + 1).padStart(2, "0"),
      String(parsed.getDate()).padStart(2, "0"),
    ].join("-");
  }

  return text.toLowerCase();
}

async function readStores() {
  try {
    return await readStoresWithSheetsApi();
  } catch (error) {
    return readStoresFromPublicCsv();
  }
}

async function readStoresWithSheetsApi() {
  const sheets = getSheetsClient();
  const sheetName = await resolveSheetName(sheets, STORE_SHEET_NAME);
  const response = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetName)}!A1:A`,
  });

  const rows = response.data.values || [];
  return cleanStoreRows(rows);
}

async function readStoresFromPublicCsv() {
  const url =
    `https://docs.google.com/spreadsheets/d/${encodeURIComponent(SPREADSHEET_ID)}` +
    `/gviz/tq?tqx=out:csv&sheet=${encodeURIComponent(STORE_SHEET_NAME)}`;
  const response = await fetch(url);

  if (!response.ok) {
    throw new Error(
      "Unable to load Store sheet. Check credentials or make the spreadsheet visible to anyone with the link."
    );
  }

  const csv = await response.text();
  const rows = parseCsv(csv);
  return cleanStoreRows(rows);
}

function cleanStoreRows(rows) {
  const stores = rows
    .flat()
    .map((store) => String(store || "").trim())
    .filter(Boolean);

  if (stores[0] && ["store", "stores", "storelist", "store list"].includes(stores[0].toLowerCase())) {
    stores.shift();
  }

  return [...new Set(stores)];
}

function parseCsv(csv) {
  const rows = [];
  let row = [];
  let value = "";
  let inQuotes = false;

  for (let index = 0; index < csv.length; index += 1) {
    const char = csv[index];
    const next = csv[index + 1];

    if (char === '"' && inQuotes && next === '"') {
      value += '"';
      index += 1;
    } else if (char === '"') {
      inQuotes = !inQuotes;
    } else if (char === "," && !inQuotes) {
      row.push(value);
      value = "";
    } else if ((char === "\n" || char === "\r") && !inQuotes) {
      if (char === "\r" && next === "\n") index += 1;
      row.push(value);
      rows.push(row);
      row = [];
      value = "";
    } else {
      value += char;
    }
  }

  if (value || row.length) {
    row.push(value);
    rows.push(row);
  }

  return rows;
}

async function appendVisit({ date, store, timeIn, timeOut, note }) {
  const sheets = getSheetsClient();
  const sheetInfo = await resolveSheetInfo(sheets, DAILY_SHEET_NAME);
  const duration = calculateDuration(timeIn, timeOut);

  if (!date || !store || !timeIn || !timeOut) {
    const error = new Error("Date, Store, Time In, and Time Out are required.");
    error.status = 400;
    throw error;
  }

  await backupDailySheet(sheets);

  await sheets.spreadsheets.values.append({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!A1:F1`,
    valueInputOption: "USER_ENTERED",
    insertDataOption: "INSERT_ROWS",
    requestBody: {
      values: [[date, store, timeIn, timeOut, duration, note || ""]],
    },
  });

  await updateItinerarySheet(sheets, date, store);
  await updateTimeSheet(sheets, date);
  await rebuildItinerarySummaryFromSheets(sheets);

  return { date, store, timeIn, timeOut, duration, note: note || "" };
}

function getUpdatedRowNumber(updatedRange) {
  const match = String(updatedRange || "").match(/![A-Z]+(\d+):/);
  return match ? Number(match[1]) : null;
}

async function getOpenVisit(sheets = getSheetsClient()) {
  const sheetInfo = await resolveSheetInfo(sheets, DAILY_SHEET_NAME);
  const response = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!A2:F`,
  });
  const rows = response.data.values || [];

  for (let index = rows.length - 1; index >= 0; index -= 1) {
    const row = rows[index] || [];
    const visit = {
      rowNumber: index + 2,
      date: String(row[0] || "").trim(),
      store: String(row[1] || "").trim(),
      timeIn: String(row[2] || "").trim(),
      timeOut: String(row[3] || "").trim(),
      duration: String(row[4] || "").trim(),
      note: String(row[5] || "").trim(),
    };

    if (visit.date && visit.store && visit.timeIn && !visit.timeOut) {
      return visit;
    }
  }

  return null;
}

async function startOpenVisit({ date, store, timeIn, note }) {
  const sheets = getSheetsClient();
  const existingOpenVisit = await getOpenVisit(sheets);

  if (existingOpenVisit) {
    return { visit: existingOpenVisit, alreadyOpen: true };
  }

  const sheetInfo = await resolveSheetInfo(sheets, DAILY_SHEET_NAME);

  if (!date || !store || !timeIn) {
    const error = new Error("Date, Store, and Time In are required.");
    error.status = 400;
    throw error;
  }

  await backupDailySheet(sheets);

  const response = await sheets.spreadsheets.values.append({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!A1:F1`,
    valueInputOption: "USER_ENTERED",
    insertDataOption: "INSERT_ROWS",
    requestBody: {
      values: [[date, store, timeIn, "", "", note || ""]],
    },
  });
  const rowNumber = getUpdatedRowNumber(response.data.updates && response.data.updates.updatedRange);
  const visit = {
    rowNumber,
    date,
    store,
    timeIn,
    timeOut: "",
    duration: "",
    note: note || "",
  };

  return { visit, alreadyOpen: false };
}

async function endOpenVisit({ rowNumber, timeOut, note, expectedVisit }) {
  const sheets = getSheetsClient();
  const sheetInfo = await resolveSheetInfo(sheets, DAILY_SHEET_NAME);
  const openVisit = rowNumber
    ? await readVisitAtRow(sheets, sheetInfo.title, Number(rowNumber))
    : await getOpenVisit(sheets);

  if (!openVisit || !openVisit.timeIn) {
    const error = new Error("No open Time In session was found.");
    error.status = 400;
    throw error;
  }

  if (!timeOut) {
    const error = new Error("Time Out is required.");
    error.status = 400;
    throw error;
  }

  // A retry must never complete a different visit after rows were edited or moved.
  if (expectedVisit && (
    normalizeDateKey(openVisit.date) !== normalizeDateKey(expectedVisit.date) ||
    openVisit.store !== expectedVisit.store || openVisit.timeIn !== expectedVisit.timeIn
  )) {
    const error = new Error("This row no longer matches the pending visit. Check Daily Sheet before retrying.");
    error.status = 409;
    throw error;
  }
  if (openVisit.timeOut && openVisit.timeOut !== timeOut) {
    const error = new Error("This visit already has a different Time Out. Check Daily Sheet before retrying.");
    error.status = 409;
    throw error;
  }

  const duration = calculateDuration(openVisit.timeIn, timeOut);
  const finalNote = note ?? openVisit.note ?? "";

  if (!openVisit.timeOut) {
    await backupDailySheet(sheets);
    await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!D${openVisit.rowNumber}:F${openVisit.rowNumber}`,
    valueInputOption: "USER_ENTERED",
    requestBody: {
      values: [[timeOut, duration, finalNote]],
    },
    });
  }

  await updateItinerarySheet(sheets, openVisit.date, openVisit.store);
  await updateTimeSheet(sheets, openVisit.date);
  await rebuildItinerarySummaryFromSheets(sheets);

  return {
    ...openVisit,
    timeOut,
    duration,
    note: finalNote,
  };
}

async function readVisitAtRow(sheets, sheetName, rowNumber) {
  if (!rowNumber || rowNumber < 2) return null;

  const response = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetName)}!A${rowNumber}:F${rowNumber}`,
  });
  const row = (response.data.values || [])[0] || [];

  return {
    rowNumber,
    date: String(row[0] || "").trim(),
    store: String(row[1] || "").trim(),
    timeIn: String(row[2] || "").trim(),
    timeOut: String(row[3] || "").trim(),
    duration: String(row[4] || "").trim(),
    note: String(row[5] || "").trim(),
  };
}

async function updateVisitNote({ rowNumber, note }) {
  const sheets = getSheetsClient();
  const sheetInfo = await resolveSheetInfo(sheets, DAILY_SHEET_NAME);
  const targetRowNumber = Number(rowNumber);

  if (!targetRowNumber || targetRowNumber < 2) {
    const error = new Error("A valid Daily Sheet row is required to update the note.");
    error.status = 400;
    throw error;
  }

  const visit = await readVisitAtRow(sheets, sheetInfo.title, targetRowNumber);

  if (!visit || !visit.date || !visit.store || !visit.timeIn) {
    const error = new Error("The selected Daily Sheet row was not found.");
    error.status = 404;
    throw error;
  }

  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!F${targetRowNumber}`,
    valueInputOption: "USER_ENTERED",
    requestBody: {
      values: [[note || ""]],
    },
  });

  return { ...visit, note: note || "" };
}

async function updateDailyRow({ rowNumber, row }) {
  const sheets = getSheetsClient();
  const sheetInfo = await resolveSheetInfo(sheets, DAILY_SHEET_NAME);
  const targetRowNumber = Number(rowNumber);

  if (!targetRowNumber || targetRowNumber < 2) {
    const error = new Error("A valid Daily Sheet row is required.");
    error.status = 400;
    throw error;
  }

  const normalized = normalizeDailyRows([row])[0];

  if (!normalized || !normalized.some(Boolean)) {
    const error = new Error("Refusing to save an empty Daily Sheet row.");
    error.status = 400;
    throw error;
  }

  const values = [
    normalized[0],
    normalized[1],
    normalized[2],
    normalized[3],
    calculateDuration(normalized[2], normalized[3]) || normalized[4],
    normalized[5],
  ];

  await backupDailySheet(sheets);

  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!A${targetRowNumber}:F${targetRowNumber}`,
    valueInputOption: "USER_ENTERED",
    requestBody: {
      values: [values],
    },
  });

  if (values[0] && values[1] && values[2] && values[3]) {
    await updateItinerarySheet(sheets, values[0], values[1]);
    await updateTimeSheet(sheets, values[0]);
  }

  return {
    rowNumber: targetRowNumber,
    date: values[0],
    store: values[1],
    timeIn: values[2],
    timeOut: values[3],
    duration: values[4],
    note: values[5],
  };
}

async function backupDailySheet(sheets) {
  const now = Date.now();

  if (now - lastDailyBackupAt < BACKUP_MIN_INTERVAL_MS) {
    return;
  }

  const dailySheetInfo = await resolveSheetInfo(sheets, DAILY_SHEET_NAME);
  const backupSheetInfo = await ensureSheetInfo(sheets, DAILY_BACKUP_SHEET_NAME);
  const response = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(dailySheetInfo.title)}!A:F`,
  });
  const values = [
    ["Backup created", new Date().toISOString(), "", "", "", ""],
    ...(response.data.values || []),
  ];

  await sheets.spreadsheets.values.clear({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(backupSheetInfo.title)}!A:F`,
  });

  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(backupSheetInfo.title)}!A1:F${values.length}`,
    valueInputOption: "USER_ENTERED",
    requestBody: { values },
  });
  lastDailyBackupAt = now;
}

function normalizeDailyRows(rows) {
  return rows
    .map((row) => [
      String(row.date ?? row[0] ?? "").trim(),
      String(row.store ?? row[1] ?? "").trim(),
      String(row.timeIn ?? row[2] ?? "").trim(),
      String(row.timeOut ?? row[3] ?? "").trim(),
      String(row.duration ?? row[4] ?? "").trim(),
      String(row.note ?? row[5] ?? "").trim(),
    ])
    .filter((row) => row.some(Boolean));
}

async function readDailyRows(sheets = getSheetsClient()) {
  const sheetInfo = await resolveSheetInfo(sheets, DAILY_SHEET_NAME);
  const response = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!A2:F`,
  });

  return (response.data.values || [])
    .map((row, index) => ({
      rowNumber: index + 2,
      date: String(row[0] || "").trim(),
      store: String(row[1] || "").trim(),
      timeIn: String(row[2] || "").trim(),
      timeOut: String(row[3] || "").trim(),
      duration: String(row[4] || "").trim(),
      note: String(row[5] || "").trim(),
    }))
    .filter((row) =>
      row.date || row.store || row.timeIn || row.timeOut || row.duration || row.note
    );
}

async function readTimeSheetSummary({ startDate, endDate }) {
  const sheets = getSheetsClient();
  const sheetInfo = await resolveSheetInfo(sheets, TIMESHEET_SHEET_NAME);
  const [response, dailyRows, storeListRows] = await Promise.all([
    sheets.spreadsheets.values.get({
      spreadsheetId: SPREADSHEET_ID,
      range: `${quoteSheetName(sheetInfo.title)}!A2:E`,
    }),
    readDailyRows(sheets),
    readStoreListRows(sheets),
  ]);
  const requiredStoreKeys = new Set(storeListRows.map(normalizeStoreKey).filter(Boolean));
  const storesByDate = new Map();

  for (const row of dailyRows) {
    const normalizedDate = normalizeDateKey(row.date);
    const store = String(row.store || "").trim();

    if (!normalizedDate || !store) continue;

    if (!storesByDate.has(normalizedDate)) {
      storesByDate.set(normalizedDate, new Set());
    }

    storesByDate.get(normalizedDate).add(store);
  }

  const rows = response.data.values || [];
  const requiredMinutes = 9 * 60;
  const records = rows
    .map((row) => {
      const date = String(row[0] || "").trim();
      const timeIn = String(row[2] || row[1] || "").trim();
      const timeOut = String(row[3] || row[2] || "").trim();
      const duration = String(row[4] || row[3] || "").trim();
      const durationMinutes = durationToMinutes(duration);
      const normalizedDate = normalizeDateKey(date);
      const dailyStores = Array.from(storesByDate.get(normalizedDate) || []);
      const storesNotInList = requiredStoreKeys.size
        ? dailyStores.filter((store) => !requiredStoreKeys.has(normalizeStoreKey(store)))
        : [];
      const isExcluded = storesNotInList.length > 0;
      const rawLackingMinutes =
        durationMinutes === null ? 0 : Math.max(requiredMinutes - durationMinutes, 0);
      const lackingMinutes = isExcluded ? 0 : rawLackingMinutes;

      return {
        date,
        normalizedDate,
        timeIn,
        timeOut,
        duration,
        durationMinutes,
        lackingMinutes,
        isExcluded,
        remarks: isExcluded
          ? storesNotInList.join(", ")
          : lackingMinutes
          ? `Undertime - lacking ${minutesToDurationText(lackingMinutes)}`
          : "Complete",
      };
    })
    .filter((record) => record.date)
    .filter((record) => {
      if (startDate && record.normalizedDate < startDate) return false;
      if (endDate && record.normalizedDate > endDate) return false;
      return true;
    });
  const undertimeRecords = records.filter((record) => record.lackingMinutes > 0);
  const totalLackingMinutes = undertimeRecords.reduce(
    (total, record) => total + record.lackingMinutes,
    0
  );

  return {
    records,
    totalDates: records.length,
    undertimeDates: undertimeRecords.length,
    completeDates: records.length - undertimeRecords.length,
    totalLackingMinutes,
    totalLackingText: minutesToDurationText(totalLackingMinutes),
  };
}

async function replaceDailyRows(rows) {
  const sheets = getSheetsClient();
  const dailySheetInfo = await resolveSheetInfo(sheets, DAILY_SHEET_NAME);
  const normalizedRows = normalizeDailyRows(rows).map((row) => [
    row[0],
    row[1],
    row[2],
    row[3],
    calculateDuration(row[2], row[3]) || row[4],
    row[5],
  ]);

  if (!normalizedRows.length) {
    const error = new Error(
      "Refusing to save an empty Daily Sheet. Reload the page and try again."
    );
    error.status = 400;
    throw error;
  }

  await backupDailySheet(sheets);

  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(dailySheetInfo.title)}!A2:F${normalizedRows.length + 1}`,
    valueInputOption: "USER_ENTERED",
    requestBody: {
      values: normalizedRows,
    },
  });

  await applyDailySheetFormatting(sheets, dailySheetInfo.sheetId);
  await rebuildDerivedSheetsFromDailyRows(sheets, normalizedRows);

  return normalizedRows.map((row, index) => ({
    rowNumber: index + 2,
    date: row[0],
    store: row[1],
    timeIn: row[2],
    timeOut: row[3],
    duration: row[4],
    note: row[5],
  }));
}

async function rebuildDerivedSheetsFromDailyRows(sheets, rows) {
  await rebuildItinerarySheetFromDailyRows(sheets, rows);
  await rebuildTimeSheetFromDailyRows(sheets, rows);
  await rebuildItinerarySummarySheet(sheets, rows);
}

function monthKeyFromDate(value) {
  const key = normalizeDateKey(value);

  if (!key || !key.includes("-")) return "";

  return key.slice(0, 7);
}

function formatMonthLabel(monthKey) {
  const [year, month] = String(monthKey || "").split("-").map(Number);

  if (!year || !month) return monthKey;

  return new Intl.DateTimeFormat("en-US", {
    month: "long",
    year: "numeric",
  }).format(new Date(year, month - 1, 1));
}

function currentMonthKey() {
  return todayInLocalInputFormat().slice(0, 7);
}

async function readStoreListRows(sheets) {
  const sheetName = await resolveSheetName(sheets, STORE_LIST_SHEET_NAME);
  const response = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetName)}!A1:A`,
  });

  return cleanStoreRows(response.data.values || []);
}

async function rebuildItinerarySummarySheet(sheets, dailyRows) {
  const sheetInfo = await ensureSheetInfo(sheets, ITINERARY_SUMMARY_SHEET_NAME);
  const summary = await buildItinerarySummaryData(sheets, dailyRows);
  const storeRows = summary.stores;
  const values = [
    ["Itinerary Summary", "", "", "", "", "", "", "", "", "", ""],
    ["Month", summary.monthLabel, "", "", "", "", "", "", "", "", ""],
    ["", "", "", "", "", "", "", "", "", "", ""],
    ["Metric", "Count", "", "Store", "Status", "Visit Count", "Last Visit", "", "Chart Data", "Count", ""],
    summaryMonitorRow("Visited", summary.visitedCount, storeRows[0], "Visited", summary.visitedCount),
    summaryMonitorRow("Not Visited", summary.notVisitedCount, storeRows[1], "Not Visited", summary.notVisitedCount),
    summaryMonitorRow("Total Stores", summary.totalStores, storeRows[2], "", ""),
  ];

  for (let index = 3; index < storeRows.length; index += 1) {
    values.push(summaryMonitorRow("", "", storeRows[index], "", ""));
  }

  await sheets.spreadsheets.values.clear({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!A:K`,
  });

  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!A1:K${values.length}`,
    valueInputOption: "USER_ENTERED",
    requestBody: { values },
  });

  await applyItinerarySummaryFormatting(sheets, sheetInfo.sheetId, values.length);
}

async function buildItinerarySummaryData(sheets, dailyRows, targetMonthKey = currentMonthKey()) {
  const requiredStores = await readStoreListRows(sheets);
  const monthLabel = formatMonthLabel(targetMonthKey);
  const visitCounts = new Map();
  const lastVisitDates = new Map();

  for (const row of dailyRows) {
    const date = row[0];
    const store = String(row[1] || "").trim();

    if (!store || monthKeyFromDate(date) !== targetMonthKey) continue;

    visitCounts.set(store, (visitCounts.get(store) || 0) + 1);
    lastVisitDates.set(store, date);
  }

  const storeNames = requiredStores.length
    ? requiredStores
    : Array.from(new Set(dailyRows.map((row) => String(row[1] || "").trim()).filter(Boolean)));
  const stores = storeNames.map((store) => {
    const count = visitCounts.get(store) || 0;

    return {
      store,
      status: count > 0 ? "Visited" : "Not Visited",
      visitCount: count,
      lastVisit: lastVisitDates.get(store) || "",
    };
  });
  const visitedCount = stores.filter((store) => store.visitCount > 0).length;
  const notVisitedCount = Math.max(stores.length - visitedCount, 0);

  return {
    monthLabel,
    visitedCount,
    notVisitedCount,
    totalStores: stores.length,
    stores,
  };
}

function summaryMonitorRow(metric, count, storeRow, chartLabel, chartCount) {
  return [
    metric,
    count,
    "",
    ...summaryStoreRow(storeRow),
    "",
    chartLabel,
    chartCount,
    "",
  ];
}

function summaryStoreRow(storeRow) {
  if (!storeRow) return ["", "", "", ""];

  return [
    storeRow.store,
    storeRow.status,
    storeRow.visitCount,
    storeRow.lastVisit,
  ];
}

async function rebuildItinerarySummaryFromSheets(sheets) {
  const dailySheetInfo = await resolveSheetInfo(sheets, DAILY_SHEET_NAME);
  const response = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(dailySheetInfo.title)}!A2:F`,
  });
  const rows = normalizeDailyRows(response.data.values || []);

  await rebuildItinerarySummarySheet(sheets, rows);
}

async function applyItinerarySummaryFormatting(sheets, sheetId, rowCount) {
  const spreadsheet = await sheets.spreadsheets.get({
    spreadsheetId: SPREADSHEET_ID,
    fields: "sheets.properties(sheetId),sheets.charts.chartId",
  });
  const summarySheet = (spreadsheet.data.sheets || []).find(
    (sheet) => sheet.properties && sheet.properties.sheetId === sheetId
  );
  const deleteChartRequests = (summarySheet.charts || []).map((chart) => ({
    deleteEmbeddedObject: {
      objectId: chart.chartId,
    },
  }));

  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: SPREADSHEET_ID,
    requestBody: {
      requests: [
        ...deleteChartRequests,
        {
          repeatCell: {
            range: {
              sheetId,
              startRowIndex: 0,
              endRowIndex: Math.max(rowCount, 8),
              startColumnIndex: 0,
              endColumnIndex: 11,
            },
            cell: {
              userEnteredFormat: {
                backgroundColor: { red: 1, green: 1, blue: 1 },
                textFormat: {
                  foregroundColor: { red: 0, green: 0, blue: 0 },
                  bold: false,
                },
              },
            },
            fields: "userEnteredFormat(backgroundColor,textFormat)",
          },
        },
        {
          repeatCell: {
            range: {
              sheetId,
              startRowIndex: 0,
              endRowIndex: 1,
              startColumnIndex: 0,
              endColumnIndex: 11,
            },
            cell: {
              userEnteredFormat: {
                backgroundColor: { red: 0.09, green: 0.38, blue: 0.13 },
                textFormat: {
                  foregroundColor: { red: 1, green: 1, blue: 1 },
                  bold: true,
                  fontSize: 14,
                },
              },
            },
            fields: "userEnteredFormat(backgroundColor,textFormat)",
          },
        },
        {
          repeatCell: {
            range: {
              sheetId,
              startRowIndex: 3,
              endRowIndex: 4,
              startColumnIndex: 0,
              endColumnIndex: 10,
            },
            cell: {
              userEnteredFormat: {
                backgroundColor: { red: 0.09, green: 0.38, blue: 0.13 },
                textFormat: {
                  foregroundColor: { red: 1, green: 1, blue: 1 },
                  bold: true,
                },
              },
            },
            fields: "userEnteredFormat(backgroundColor,textFormat)",
          },
        },
        {
          autoResizeDimensions: {
            dimensions: {
              sheetId,
              dimension: "COLUMNS",
              startIndex: 0,
              endIndex: 10,
            },
          },
        },
        {
          addChart: {
            chart: {
              spec: {
                title: "Monthly Store Visit Coverage",
                pieChart: {
                  legendPosition: "RIGHT_LEGEND",
                  domain: {
                    sourceRange: {
                      sources: [
                        {
                          sheetId,
                          startRowIndex: 4,
                          endRowIndex: 6,
                          startColumnIndex: 8,
                          endColumnIndex: 9,
                        },
                      ],
                    },
                  },
                  series: {
                    sourceRange: {
                      sources: [
                        {
                          sheetId,
                          startRowIndex: 4,
                          endRowIndex: 6,
                          startColumnIndex: 9,
                          endColumnIndex: 10,
                        },
                      ],
                    },
                  },
                },
              },
              position: {
                overlayPosition: {
                  anchorCell: {
                    sheetId,
                    rowIndex: 1,
                    columnIndex: 10,
                  },
                  widthPixels: 430,
                  heightPixels: 280,
                },
              },
            },
          },
        },
      ],
    },
  });
}

async function rebuildItinerarySheetFromDailyRows(sheets, rows) {
  const sheetInfo = await resolveSheetInfo(sheets, ITINERARY_SHEET_NAME);
  const byDate = new Map();

  for (const row of rows) {
    const date = row[0];
    const store = row[1];
    const dateKey = normalizeDateKey(date);

    if (!date || !store || !dateKey) continue;

    if (!byDate.has(dateKey)) {
      byDate.set(dateKey, { date, stores: [] });
    }

    const group = byDate.get(dateKey);

    if (!group.stores.includes(store) && group.stores.length < 8) {
      group.stores.push(store);
    }
  }

  const values = Array.from(byDate.values()).map((group) => {
    const row = [formatItineraryDate(group.date), ...group.stores];

    while (row.length < 9) row.push("");

    return row;
  });

  await sheets.spreadsheets.values.clear({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!A2:I`,
  });

  if (values.length) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SPREADSHEET_ID,
      range: `${quoteSheetName(sheetInfo.title)}!A2:I${values.length + 1}`,
      valueInputOption: "USER_ENTERED",
      requestBody: { values },
    });
  }

  await applyItinerarySheetFormatting(sheets, sheetInfo.sheetId);
}

async function rebuildTimeSheetFromDailyRows(sheets, rows) {
  const sheetInfo = await resolveSheetInfo(sheets, TIMESHEET_SHEET_NAME);
  const byDate = new Map();

  for (const row of rows) {
    const date = row[0];
    const dateKey = normalizeDateKey(date);
    const timeIn = parseTimeToMinutes(row[2]);
    const timeOut = parseTimeToMinutes(row[3]);

    if (!date || !dateKey || timeIn === null || timeOut === null) continue;

    if (!byDate.has(dateKey)) {
      byDate.set(dateKey, {
        date,
        firstTimeIn: timeIn,
        lastTimeOut: timeOut,
      });
    }

    const group = byDate.get(dateKey);
    group.firstTimeIn = Math.min(group.firstTimeIn, timeIn);
    group.lastTimeOut = Math.max(group.lastTimeOut, timeOut);
  }

  const values = Array.from(byDate.values()).map((group) => [
    group.date,
    "",
    minutesToClock(group.firstTimeIn),
    minutesToClock(group.lastTimeOut),
    minutesToDuration(group.firstTimeIn, group.lastTimeOut),
  ]);

  await sheets.spreadsheets.values.clear({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!A2:E`,
  });

  if (values.length) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SPREADSHEET_ID,
      range: `${quoteSheetName(sheetInfo.title)}!A2:E${values.length + 1}`,
      valueInputOption: "USER_ENTERED",
      requestBody: { values },
    });
  }

  await applyTimeSheetFormatting(sheets, sheetInfo.sheetId);
}

async function updateTimeSheet(sheets, date) {
  const dailySheetInfo = await resolveSheetInfo(sheets, DAILY_SHEET_NAME);
  const timeSheetInfo = await resolveSheetInfo(sheets, TIMESHEET_SHEET_NAME);
  const targetDateKey = normalizeDateKey(date);
  const dailyResponse = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(dailySheetInfo.title)}!A:E`,
  });
  const dailyRows = dailyResponse.data.values || [];
  const sameDateLogs = dailyRows
    .slice(1)
    .filter((row) => normalizeDateKey(row[0]) === targetDateKey)
    .map((row) => ({
      timeIn: parseTimeToMinutes(row[2]),
      timeOut: parseTimeToMinutes(row[3]),
    }))
    .filter((log) => log.timeIn !== null && log.timeOut !== null);

  if (!sameDateLogs.length) return;

  const firstTimeIn = Math.min(...sameDateLogs.map((log) => log.timeIn));
  const lastTimeOut = Math.max(...sameDateLogs.map((log) => log.timeOut));
  const rowValues = [
    date,
    "",
    minutesToClock(firstTimeIn),
    minutesToClock(lastTimeOut),
    minutesToDuration(firstTimeIn, lastTimeOut),
  ];
  const timeSheetResponse = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(timeSheetInfo.title)}!A:E`,
  });
  const timeSheetRows = timeSheetResponse.data.values || [];
  const targetRowIndex = timeSheetRows.findIndex(
    (row, index) => index > 0 && normalizeDateKey(row[0]) === targetDateKey
  );

  if (targetRowIndex === -1) {
    await sheets.spreadsheets.values.append({
      spreadsheetId: SPREADSHEET_ID,
      range: `${quoteSheetName(timeSheetInfo.title)}!A1:E1`,
      valueInputOption: "USER_ENTERED",
      insertDataOption: "INSERT_ROWS",
      requestBody: {
        values: [rowValues],
      },
    });
  } else {
    const rowNumber = targetRowIndex + 1;

    await sheets.spreadsheets.values.update({
      spreadsheetId: SPREADSHEET_ID,
      range: `${quoteSheetName(timeSheetInfo.title)}!A${rowNumber}:E${rowNumber}`,
      valueInputOption: "USER_ENTERED",
      requestBody: {
        values: [rowValues],
      },
    });
  }

  await applyTimeSheetFormatting(sheets, timeSheetInfo.sheetId);
}

async function applyTimeSheetFormatting(sheets, sheetId) {
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: SPREADSHEET_ID,
    requestBody: {
      requests: [
        {
          repeatCell: {
            range: {
              sheetId,
              startRowIndex: 0,
              endRowIndex: 1,
              startColumnIndex: 0,
              endColumnIndex: 5,
            },
            cell: {
              userEnteredFormat: {
                backgroundColor: { red: 0.09, green: 0.38, blue: 0.13 },
                horizontalAlignment: "LEFT",
                textFormat: {
                  foregroundColor: { red: 1, green: 1, blue: 1 },
                  bold: true,
                },
              },
            },
            fields:
              "userEnteredFormat(backgroundColor,horizontalAlignment,textFormat)",
          },
        },
        {
          repeatCell: {
            range: {
              sheetId,
              startRowIndex: 1,
              startColumnIndex: 0,
              endColumnIndex: 5,
            },
            cell: {
              userEnteredFormat: {
                backgroundColor: { red: 1, green: 1, blue: 1 },
                horizontalAlignment: "LEFT",
                textFormat: {
                  foregroundColor: { red: 0, green: 0, blue: 0 },
                  bold: false,
                },
              },
            },
            fields:
              "userEnteredFormat(backgroundColor,horizontalAlignment,textFormat)",
          },
        },
      ],
    },
  });
}

async function updateItinerarySheet(sheets, date, store) {
  const sheetInfo = await resolveSheetInfo(sheets, ITINERARY_SHEET_NAME);
  const itineraryDate = formatItineraryDate(date);
  const itineraryDateKey = normalizeDateKey(date);
  const response = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!A:I`,
  });
  const rows = response.data.values || [];
  const matchingRowIndexes = rows
    .map((row, index) => ({ row, index }))
    .filter(
      ({ row, index }) =>
        index > 0 && normalizeDateKey(row[0]) === itineraryDateKey
    )
    .map(({ index }) => index);

  if (!matchingRowIndexes.length) {
    await sheets.spreadsheets.values.append({
      spreadsheetId: SPREADSHEET_ID,
      range: `${quoteSheetName(sheetInfo.title)}!A1:I1`,
      valueInputOption: "USER_ENTERED",
      insertDataOption: "INSERT_ROWS",
      requestBody: {
        values: [[itineraryDate, store]],
      },
    });
    await applyItinerarySheetFormatting(sheets, sheetInfo.sheetId);
    return;
  }

  const targetRowIndex = matchingRowIndexes[0];
  const existingStores = [];

  for (const rowIndex of matchingRowIndexes) {
    const row = rows[rowIndex] || [];

    for (const value of row.slice(1, 9)) {
      const storeName = String(value || "").trim();

      if (storeName && !existingStores.includes(storeName)) {
        existingStores.push(storeName);
      }
    }
  }

  if (!existingStores.includes(store)) {
    existingStores.push(store);
  }

  if (existingStores.length > 8) {
    const error = new Error(
      `Itinerary already has 8 stores for ${itineraryDate}.`
    );
    error.status = 400;
    throw error;
  }

  const rowNumber = targetRowIndex + 1;
  const rowValues = [itineraryDate, ...existingStores];

  while (rowValues.length < 9) {
    rowValues.push("");
  }

  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!A${rowNumber}:I${rowNumber}`,
    valueInputOption: "USER_ENTERED",
    requestBody: {
      values: [rowValues],
    },
  });

  for (const duplicateRowIndex of matchingRowIndexes.slice(1)) {
    const duplicateRowNumber = duplicateRowIndex + 1;
    await sheets.spreadsheets.values.clear({
      spreadsheetId: SPREADSHEET_ID,
      range: `${quoteSheetName(sheetInfo.title)}!A${duplicateRowNumber}:I${duplicateRowNumber}`,
    });
  }

  await applyItinerarySheetFormatting(sheets, sheetInfo.sheetId);
}

async function applyItinerarySheetFormatting(sheets, sheetId) {
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: SPREADSHEET_ID,
    requestBody: {
      requests: [
        {
          repeatCell: {
            range: {
              sheetId,
              startRowIndex: 0,
              endRowIndex: 1,
              startColumnIndex: 0,
              endColumnIndex: 9,
            },
            cell: {
              userEnteredFormat: {
                backgroundColor: { red: 0.22, green: 0.43, blue: 0.14 },
                horizontalAlignment: "CENTER",
                textFormat: {
                  foregroundColor: { red: 1, green: 1, blue: 1 },
                  bold: true,
                },
              },
            },
            fields:
              "userEnteredFormat(backgroundColor,horizontalAlignment,textFormat)",
          },
        },
        {
          repeatCell: {
            range: {
              sheetId,
              startRowIndex: 1,
              startColumnIndex: 0,
              endColumnIndex: 9,
            },
            cell: {
              userEnteredFormat: {
                backgroundColor: { red: 1, green: 1, blue: 1 },
                horizontalAlignment: "LEFT",
                textFormat: {
                  foregroundColor: { red: 0, green: 0, blue: 0 },
                  bold: false,
                },
              },
            },
            fields:
              "userEnteredFormat(backgroundColor,horizontalAlignment,textFormat)",
          },
        },
      ],
    },
  });
}

async function applyDailySheetFormatting(sheets, sheetId) {
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: SPREADSHEET_ID,
    requestBody: {
      requests: [
        {
          repeatCell: {
            range: {
              sheetId,
              startRowIndex: 0,
              endRowIndex: 1,
              startColumnIndex: 0,
              endColumnIndex: 6,
            },
            cell: {
              userEnteredFormat: {
                backgroundColor: { red: 0.09, green: 0.38, blue: 0.13 },
                horizontalAlignment: "LEFT",
                textFormat: {
                  foregroundColor: { red: 1, green: 1, blue: 1 },
                  bold: true,
                },
              },
            },
            fields:
              "userEnteredFormat(backgroundColor,horizontalAlignment,textFormat)",
          },
        },
        {
          repeatCell: {
            range: {
              sheetId,
              startRowIndex: 1,
              startColumnIndex: 0,
              endColumnIndex: 6,
            },
            cell: {
              userEnteredFormat: {
                backgroundColor: { red: 1, green: 1, blue: 1 },
                horizontalAlignment: "LEFT",
                textFormat: {
                  foregroundColor: { red: 0, green: 0, blue: 0 },
                  bold: false,
                },
              },
            },
            fields:
              "userEnteredFormat(backgroundColor,horizontalAlignment,textFormat)",
          },
        },
      ],
    },
  });
}

app.get("/api/stores", async (req, res) => {
  try {
    const stores = await readStores();
    res.json({ stores });
  } catch (error) {
    res.status(500).json({ message: error.message });
  }
});

app.get("/api/daily", async (req, res) => {
  try {
    const rows = await readDailyRows();
    res.json({ rows });
  } catch (error) {
    const message = formatApiError(error);
    res.status(error.status || 500).json({ message });
  }
});

app.put("/api/daily", async (req, res) => {
  try {
    const rows = await replaceDailyRows(Array.isArray(req.body.rows) ? req.body.rows : []);
    res.json({ rows });
  } catch (error) {
    const message = formatApiError(error);
    res.status(error.status || 500).json({ message });
  }
});

app.patch("/api/daily/row", async (req, res) => {
  try {
    const row = await updateDailyRow({
      rowNumber: req.body.rowNumber,
      row: req.body.row || {},
    });
    res.json({ row });
  } catch (error) {
    const message = formatApiError(error);
    res.status(error.status || 500).json({ message });
  }
});

app.get("/api/visits/active", async (req, res) => {
  try {
    const visit = await getOpenVisit();
    res.json({ visit });
  } catch (error) {
    const message = formatApiError(error);
    res.status(error.status || 500).json({ message });
  }
});

app.post("/api/visits/start", async (req, res) => {
  try {
    const result = await startOpenVisit({
      date: String(req.body.date || "").trim(),
      store: String(req.body.store || "").trim(),
      timeIn: String(req.body.timeIn || "").trim(),
      note: String(req.body.note || "").trim(),
    });
    res.status(result.alreadyOpen ? 200 : 201).json(result);
  } catch (error) {
    const message = formatApiError(error);
    res.status(error.status || 500).json({ message });
  }
});

app.post("/api/visits/end", async (req, res) => {
  try {
    const visit = await endOpenVisit({
      rowNumber: req.body.rowNumber,
      timeOut: String(req.body.timeOut || "").trim(),
      note: String(req.body.note || "").trim(),
      expectedVisit: req.body.expectedVisit,
    });
    res.json({ visit });
  } catch (error) {
    const message = formatApiError(error);
    res.status(error.status || 500).json({ message });
  }
});

app.patch("/api/visits/note", async (req, res) => {
  try {
    const visit = await updateVisitNote({
      rowNumber: req.body.rowNumber,
      note: String(req.body.note || "").trim(),
    });
    res.json({ visit });
  } catch (error) {
    const message = formatApiError(error);
    res.status(error.status || 500).json({ message });
  }
});

app.post("/api/summary/rebuild", async (req, res) => {
  try {
    const sheets = getSheetsClient();
    await rebuildItinerarySummaryFromSheets(sheets);
    res.json({ message: "Itinerary Summary refreshed." });
  } catch (error) {
    const message = formatApiError(error);
    res.status(error.status || 500).json({ message });
  }
});

app.get("/api/summary", async (req, res) => {
  try {
    const sheets = getSheetsClient();
    const requestedMonth = String(req.query.month || "").trim();
    const monthKey = requestedMonth.match(/^\d{4}-\d{2}$/)
      ? requestedMonth
      : currentMonthKey();
    const dailySheetInfo = await resolveSheetInfo(sheets, DAILY_SHEET_NAME);
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: SPREADSHEET_ID,
      range: `${quoteSheetName(dailySheetInfo.title)}!A2:F`,
    });
    const rows = normalizeDailyRows(response.data.values || []);
    const summary = await buildItinerarySummaryData(sheets, rows, monthKey);

    res.json({ summary });
  } catch (error) {
    const message = formatApiError(error);
    res.status(error.status || 500).json({ message });
  }
});

app.get("/api/timesheet", async (req, res) => {
  try {
    const startDate = String(req.query.start || "").trim();
    const endDate = String(req.query.end || "").trim();
    const isDate = (value) => !value || /^\d{4}-\d{2}-\d{2}$/.test(value);

    if (!isDate(startDate) || !isDate(endDate)) {
      const error = new Error("Use YYYY-MM-DD format for Time Sheet date filters.");
      error.status = 400;
      throw error;
    }

    const data = await readTimeSheetSummary({ startDate, endDate });
    res.json(data);
  } catch (error) {
    const message = formatApiError(error);
    res.status(error.status || 500).json({ message });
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
    const message = formatApiError(error);
    res.status(error.status || 500).json({ message });
  }
});

function formatApiError(error) {
  const message = String(error.message || "");

  if (
    message.toLowerCase().includes("quota") ||
    message.toLowerCase().includes("rate limit") ||
    message.includes("429")
  ) {
    return "Google Sheets quota exceeded. Wait a minute, then try again. Your Daily Sheet will not be cleared by this app.";
  }

  if (
    message.includes("invalid_grant") ||
    message.includes("Invalid JWT Signature")
  ) {
    return (
      "Google credential error: invalid JWT signature. The service account email " +
      "and private key do not match, or the key was deleted/disabled. Use client_email " +
      "and private_key from the same service account JSON file."
    );
  }

  if (
    message.includes("DECODER routines::unsupported") ||
    message.includes("PEM routines") ||
    message.includes("private key")
  ) {
    return (
      "Google credential error: the private key is invalid. In Railway, set " +
      "GOOGLE_SERVICE_ACCOUNT_EMAIL to the service account email and GOOGLE_PRIVATE_KEY " +
      "to the matching private_key value including BEGIN/END PRIVATE KEY. Do not use private_key_id."
    );
  }

  return message || "Unable to save visit.";
}

// PWA assets stay embedded so deployments need only the two source files.
const APP_ICONS = {"180":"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","192":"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","512":"iVBORw0KGgoAAAANSUhEUgAAAgAAAAIACAYAAAD0eNT6AAAACXBIWXMAAAsTAAALEwEAmpwYAAAgAElEQVR4nO2dh3dVVdr/f//Buy2jU19HHcdxygm9c5MgoRMCqYTeQUAEKxZGmigC0gVBxBZR4KUbGdswKoqodDCIqKBSxgJIEwj7t/Z1OePcSeAm55z77HPOZ6/1XYsFIffe7/7s53nuPrv8PxVzNMIDGIABGIABGHAi5cH/k34DCA9gAAZgAAZgwKEAAAICAQzAAAzAAAw4zAAAAYEABmAABmAABhweAQABgQAGYAAGYAAGHNYAAAGBAAZgAAZgAAYcFgECAYEABmAABmAABhx2AQABgQAGYAAGYAAGHLYBAgGBAAZgAAZgQOEB5wAAAYEABmAABmBARdADDgKyoBMQHsAADMAADCgKACAgEMAADMAADMCAYgYACAgEMAADMAADMKB4BAAEBAIYgAEYgAEYUKwBAAICAQzAAAzAAAwoFgECAYEABmAABmAABhS7AICAQAADMAADMAADim2AQEAggAEYgAEYcCLvAecAAEHkBwEMwAAMwICKoAcUABZ0AsIDGIABGIABRQEABAQCGIABGIABGFDMAAABgQAGYAAGYAAGFI8AgIBAAAMwAAMwAAOKNQBAQCCAARiAARiAAcUiQCAgEMAADMAADMCAYhcAEBAIYAAGYAAGYECxDRAICAQwAAMwAANO5D3gHAAgiPwggAEYgAEYUBH0gALAgk5AeAADMAADMKAoAICAQAADMAADMAADihkAICAQwAAMwAAMwIDiEQAQEAhgAAZgAAZggDUAQEAggAEYgAEYgAHNIkAgIBDAAAzAAAzAgGYXABAQCGAABmAABmBAsw0QCAgEMAADMAADMTzgHAAgIBDAAAzAAAzEoucBBYAFnYDwAAZgAAZgQFEAAAGBAAZgAAZgAAYUMwBAQCCAARiAARiAAcUjACAgEMAADMAADMCAYg0AEBAIYAAGYAAGYECxCBAICAQwAAMwAAMwoNgFAAQEAhiAARiAARhQbAMEAgIBDMAADMCAE3kPOAcACCI/CGAABmAABlQEPaAAsKATEB7AAAzAAAwoCgAgIBDAAAzAAAzAADMAQEAggAEYgAEYgAHNIwAgIBDAAAzAAAzAgGYNABAQCGAABmAABmBAswgQCAgEMAADMAADMKDZBQAEBAIYgAEYgAEY0GwDBAICAQzAAAzAQAwPOAcACAgEMAADMAADseh5QAFgQScgPIABGIABGFAUAEBAIIABGIABGIABxQwAEBAIYAAGYAAGYEDxCAAICAQwAAMwAAMwoFgDAAQEAhiAARiAARhQLAIEAgIBDMAADMAADCh2AQABgQAGYAAGYAAGFNsAgYBAAAMwAAMw4ETeA84BAILIDwIYgAEYgIEoMkABYEEnIDyAARiAARhQFABAQCCAARiAARiAAcUMABAQCGAABmAABmBA8QgACAgEMAADMAADMKBYAwAEBAIYgAEYgAEYUCwCBAICAQzAAAzAAAwodgEAAYEABmAABmAABhTbAIGAQAADMAADMOBE3gPOAQCCyA8CGIABGIABFUEPKAAs6ASEBzAAAzAAA4oCAAgIBDAAAzAAAzCgmAEAAgIBDMAADMAADCgeAQABgQAGYAAGYAAGFGsAgIBAAAMwAAMwAAOKRYBAQCCAARiAARiAAcUuACAgEMAADMAADMCAYhsgEBAIYAAGYAAGnMh7wDkAQBD5QQADMAADMKAi6AEFgAWdgPAABmAABmBAUQAAAYEABmAABmAABhQzAEBAILCHgZ9lpuk/ZtfRGV0a6oKBMX3Tbc303fe10BPGt9YzJrfTT87qoJfO76RffjZfv1qSr99eUqQ3/t8P2rqqs/7wxS5xmT//+PfmZ8zPmv9j/q/5HeZ3md9pfrd5DfNa6cUN4q9t3oO0DwgPYMAJvAc8ArCgE5BdHlyRmaZrdaqnO/Vvqm+5q7mePqmt/r/HO+n1iwv+lcClZd6LeU/mvZn3aN6rec/mvUv7h/AABpxAeEABYEEnIDkPftm8ps7s2lDfdGszPWNSW/23Z/L0jjXyCb66Mu/dfAbzWcxnyuzSMP4ZYYxxBgMwoCgAgCDKgeD6dnV08U3pevKDbfRLT+fqnWuKxZO23zKfsfSpPD3podbxz359u9ri/YDwAAYccQ+YAbCgE5B/HlzdqqYuHBTTEye00a+U5IsnY1tkvHhoQuu4N8YjGGQcwoATOQ8oACzoBOStB3/KrqMHjGimn5rdQe9YLZ9sgzBDsHxBJ33b3Vm6QUF9eGRMwkAsGh5QAFjQCci9B/Xy6ul7R7XQrzybJ55Qgy7jofGybj7FAGOT+KRC7AEFgAWdgKrnwe/b1o5/01/xRK540gyrzNoBMzPw5+w6cMpYhYFYuDygALCgE1DyHphtbua59XNzc/SuAK/WD5qM18Zz4z1bDRmzxCwnFB5QAFjQCSi5b/vmm6g5NEc6GUZdG5cV6TFjWsXXWsAu4xcGnMB6QAFgQSegyj1o0b2RXjgrOxLb9YIm0ydPzMzWWd0bwTDjGAZiwfOAAsCCTkD/6cGl6Wm6Xe/Geun8juJJDiXnwcqFufEzBi5Lh2fGMwwEhQEKAAs6Af3gweWZabrbkHS99mlW8ge18DB913Vwerwv4ZqxDQOO1R5QAFjQCVHXJemOzu3fNH4ZjnQCQ9548PpzBbrnzRnx2RxpvhAewIBToQcUAAwO8Wf8KxZ0IvGGtPh48anceHHHOCMJw4BjnQcUABZ0QhRVJ6+eLpmTI56gUGo8eHZOjq6dW0+cO4QHMOD8ywMKAAZESgfEr7NqxLeQcURv9IoP0+cPPtBaX9WyFkGYuAMDMXkPKAAs6ISoPOc3q8TXLykUT0RI1oMNSwvjJziyPkB+XCIn0h5QAFjQCWGXOUb2Oab7KTwSCgHDBEcMy49P5ETWAwoACzohzN/6zUrwTcs7k/yYeaiQgS0ri/XNd9zIbIAF4xU5kfOAAsCCTgijzDGxZuEXiY9v/skwsHhejk7rWFecW4QHKkIeUABY0AlhkzkIZvMKvvVT/FSt+DHMdBmSLs4vwgMVEQ8oACzohLDoF81r6KkT25L4+NbvioHZU9rFd4tI84zwQIXcAwoACzohDKqZW1eXPskRviR/bx55/O2ZPF0vj3MDpMc1ckLtAQWABZ0Qhin/LSuZ8if5e7vewTDFIwH58Y2c0HpAAWBBJwRV5ua3u0e1IPEx5e8rA+bwoMsy5HlHeKBC5gEFgAWdEET9KquGfnx6Nsmf5J8SBp6c1UH/pkVNce4RHqgQeUABYEEnBE1/6VCHm/tI/CLrAgx70vwjPAgLAxQAFnRCkNSgoL5ev5jjfH9MSmWl3fXedbfr/Rsn6oPbn9Bff7xKH/3iTX388GZ96sgefebEIX3uzPG4ys+d1j828+cf//7MiYPxnz1+eJM++vkb+uuPV+qD2xfo/Rsfiv9u8xoUHP8+RrhxUQPxcYDwQIXAAwoACzohKLqxa0P9/rLoLvYrW9tLf/b2GH14V0k8yZ8+9pk+f/6c9rudLz8bfy1THJjXNu+h7KWe4n5InhfQqmcj8fGA8EAF3AMKAAs6IQjK6dskciv9y17qofdtmKC/3rtan/z2o3gitqWZ93Ly293x97ZvwwPx9yrtVyq1bVWxzh/YVHxcIDxQAfaAAsCCTgjCNr+da4rFg34q9NHLA/SBbfP1d4fe/48pe9tb+blT8fd8YNu8+GeQ9jEVMkwaNqXHB8IDFVAPKAAs6ASbZfZhhz357/5bH31g61x9/J9bUjKl73czn+H44S36wJa58c8m7a+f2rWmS/zCKelxgvBABdADCgALOsFWmSnWHWvkg7xf+vSte/W3+16Nf3sOaztffkYfO/BO/FGGtN9+yRSoxcwEiMcL5ATOAwoACzrBRnUeFAvlN/+y0u76yy2P6tNHP9FRa+Yzf7l5dih3FZhC1TArPW4QHqgAeUABYEEn2Ka2vRvrHavlg7qXMlPhhz98Tp899bWOejMemN0Eu9f2CV0RYBarSo8fhAcqIB5QAFjQCTapcVH9UF3lu3ttL31o51P67Okj0nnXunbu+2P68IeL4h5J95NX2rKyWMeKOSdAOo4gJxAeUABY0Am26M8d6obmkJ+y0u7xg3lI/BdvZ09/qw9ue1x/WNpNvN+8OiworWNd8fGE8EBZ7gEFgAWdYIOubVNLv/5cgXjw9kL7NoyPH5xDq1r7/rsv4qcPSvefFzIsG6alxxXCA2WxBxQAFnSCtH6WmaYXzc0RD9putefVIfq7gxvJ+y6b2TWw59XB4v3pVkvnd9RXZKaJjy+EB8pSDygALOgEaT00obV4sHanrvGV/efOfEfy96iVnz0RXzvxYWlXC/q3+poysY34+EJ4oCz1gAIg4howopl4kHajj18fpk98vZPE71M78dUOvee1m8X72Y36Dm8mPs4QHigLPaAAiPjlPkHe7vfFB9P51p+i2QBzfoB0f1dX21cV68yuDcXHG8IDZZkHFAAR1dWtauq3Xgjmiv/da3vHb+OjpbYd+XxdYLcMrl9SqK9pxaJA6biD7PKAAiCCuiTd0fOnZ4sH5epo799H6NPH9pH7hZrZXfHx30eIc1AdPTEzO86+9PhDeKAs8YACIIIadFswn/vv3/iwLj9zguQv3M6dOa73b5wozkN1ZNa8SI8/hAfKEg8oACKm2rn19JaVwTvpz6xI1+fLpXMf7cd2vlwf2vGkOBdV1dZVnXX9/Hri4xDhgbLAAwqAiO33L30yTzwIV0ml3fQ3n75E4rW0mb4J2lbBtU/n6Sua1RAfjwgPFAUAEKQKgjvvyRIPvlVR2Us9ONgnAO3YgQ3xvpLmpSq6/Z4s8eCL8EBRAABBKiCok1cvvh0qUMn/0PvSuY2WZDt+eLMuC9AOAbP9lUcBxF4VcQ94BBABXZbh6GULOooH3WRlrqnlcJ9gHhoUpCuGVy7M1ZdzVLB4fEIOBQAQ+AfB4NuDs+rffIs0iYQWzHbym7L4OQ3SHCWrm25lVwCx14msB8wAhFzm8JP3lnUOzLT/8cObpHMYzWU7/s+tgVkT8MHyIm4NtCBOIYcCAAi8h2DKQ23Eg2xSKu3Ggr+Q3SgYlN0BDz/IhUHEXieSHjADEGI1KKivd64JxsI/tvqFr32z90VxrpKRGSONi+qLj1eEB4oCAAi8gMAceWruQ5cOrsno0M6npXMVzacWlMOCFs/L4ZhgYq+OmgfMAIRUnfo3FQ+qyR7vywl/IW7nywNzbHBO3ybi4xbhgaIAAAI3EFyanqZXL8wVD6jJXOzD2f7RuDsgCBcImVMyzdghCRN/VUQ8YAYghCq6KSYeTC8ms1Xs9LH90rmJlsJbBINwlXD+wJj4+EV4oCgAgKA6EFyW7sTPOpcOpBfT0S/eJPlGrB3Zv06cu4vp5Wfz4wdnkYTxIAoMMAMQMnUdnC4eRC+mLz6YJp2LaELti00zxfm7mIoHp4uPY4QHigIACKq68r/0Kbu//e95bWj8mTAtms2s+fj49WHiHF5IZgaNtQDEXhUBD5gBCJHa9m4sHjwvrK6c8U+LH/VsWJDnsXK16dVYfDwjPFAUAECQLAQlc3LEA+eFdHDb46Q/Wrwd2DZPnMcL6ZlHO5CAib067B4wAxAS1c2vLx40L6Q9rw5myx/t348Czp7Qe14bIs7lhVS/gNMBpeMacigAgODiEEyZaPeZ/8cOvkv6o/33fQEWsFmZzJgi9pCEVYg9YAYgBPp1Vg29ZYW9N/7t2zCe1EersO1/d4I4n5Vpy8pi/ZsWNcXHN8IDRQEABJVB0Hd4M/FgWalKu+nTx/a5Tn9bdu8iEFo2BkyfuG2nv9uvy0q7y3NaifrckinuM8IDRQEABJVBsNLiY38Pbn9Ce9FunzqBQGjZGLhj6gRP+tYsDpXmtDKZI7WlfUZ4oCgAgKAiCBoV2rv4r2xtL3329DeuE8Sp70/rq9s1JRBaNgZMn5i+cdvOnv7W6mOCWQwozxpyfPGANQABh2v8uFbiAbIyHd5Vor1oS155UdxnVLEHS18p9aSPD+18RpzXyjRubEv6nzGgw+gBBUDAz/1fv6RQPEBWpN1r++hz3x/1JDnkDO8v7jWq2IOOIwZ40sfnvj+md/+tjzi3FWn94oL4WIMBPFAh84ACIMBq3q2ReHCsTIc/fM6TxLDv4Jf60owa4l6jij0wfWP6yIt2aJe9swCZXRvCAONAh80DCoAAa8L41uKBsSKVlXbXZ0995UlSmLBgtrjP6MIePPjEo5709dlTX1u7I2DcuFZwwFjQYfOAAiDI0/+L7Zz+/3KLNwmhvLxc/yWf56+2y/SR6Ssv2pebZ4nzW5HMozYeA8izhhxPPaAACChUZkpSOihWptNHP/EkGby2cb24zyg5D15/721P+vzUkb3i/FamjC48BmA8hCsmUAAEVHePaiEeECvSp+tHaa9a79F3iPuMkvOgz+g7Pev3T9+6V5zjijTyvix4YEzoMHlAARBQ2Xr4z5H9r3uSBL45ekRf2byuuM8oOQ9MX5k+86J9u+9VcY4r0vIFneCBMaHD5AEFQAB1Tevaetca+YBY0da/8rOnPEkCc5eUiPuMqubBY0u9Ofeh/NwpK7cEmjF3TetacMHY0GHxgAIggCoenC4eDCvSga2Paa9arE+BuM+oah6YPvOqmYWk0jxXpMJBMbhgbOiweEABEEBNe7iteCCsSMf/udWT4M/FP9G+IMi044c3ifNckbgiWJ4x5HjmAQVAAIFatyhfPBAm6qNXBurz5895Evy5+Ce48uqCIMPSRy8PEOc6Ua+W5It7jPBAeeQBBUDAYPpd21riQbAiHdg235PAz8U/wZZXFwSZdmDrXHGuK9K1bVgHIM0ZcjzxgAIgYDB17NdUPABWpO8OfeBJ0Ofin+DLqwuCvju4UZzripTTt4m4xwgPlAceUAAEDKRR97cUD4CJKnupR3zltheNi3+CL68uCDI7SsosPBr43lEtxD1GeKA88IACIGAgvfBYR/EAmKh9G7x57svFP+GQlxcE7XtnnDjfiTJjUNpjhAfKAw8oAAIE0qXpaXrT8s7iATBRX+9d7Umw5+Kf8MirC4K+/nilON+J2ryic3wsSnuM8EC59IACIEAQ/Tm7jnjwq0invt3jOtBz8U+45NUFQSe/KRPnuyL9KbuOuMcID5RLDygAAgRRdp8m4oEvUWVre+nz5WddB3ou/gmfvLgg6Hz5GV32Uk9xzhPVvg8LAaX5Qo5rDygAAgTS8Luaiwe+RH32zljtRePin/DJqwuCPnt7tDjniRp2Z3NxfxEeKJceUAAECKIZk9uJB75EHd7l/vx3Lv4Jp7y6IOjQrmfEOU/U9Eltxf1FeKBcekABECCIVj3RSTzwJeroF2+6DvBc/BNeeXFB0JHP/yHOeaJWPJEr7i3CA+XSAwqAAEH03jL7dgCcPrbPdYDn4p/wyosLgk4f/USc80S9u7RI3FuEB8qlBxQAAYHoN1k1xYNeRQcAuV0AyMU/4ZfbC4LiCwEtPBDoV1k1xL1FeKBceEABEBCA6ubXFw94idq77nbttnHxT/jlxQVBe/8+Qpz3RNXOrSfuLcID5cIDCoCAAGTjFsD9Gye6Cupc/BMNeXFB0P53J4jznqi2vRuLe4vwQLnwgAIgIAD1G54pHvASdXD7E66COhf/REduLwgyt01K856ovsObifuK8EC58IACICAA3XVvlnjAS9TXH69yFdS5+Cc6cntB0Fd7Vojznqg77skS9xXhgXLhAQVAQACaML61eMDzcgsgF/9ES24vCDr6+RvivCdq3LhW4r4iPFAuPKAACAhAM6fYdwjQ8cNbqh3QufgnenJzQdDxw5vEeU/UjEntxD1FeKBceEABEBCAnp7dQTzgJerUkY+rFcy5+CeacnNBkLlwSpr3RD05q4O4pwgPlAsPKAACAtDKhbniAS9RZ04erlYw5+Kf6Kq6FwR9f+KgOO+JWr6gk7ifCA+UCw8oAAIC0Gsl+eIBL1Hnvj9arWDOxT/RVXUvCDp7+og474l6pSRf3E+EB8qFBxQAAQHozecLxQNeosrPnqhyIOfin2iruhcEnTtzXJz3RK1bVCDuJ8ID5cIDCoCAAPTO0iLxgJeo8+e+r3Ig5+IfeZaCeEFQ+bnvxXlP1PolheJeIjxQLjygAAgIQO9beBGQPl/1BV1c/CPPUiAvCDpfLs57ojYu40IgaZaQ48oDCoCAQLRlZTgKAK9a0u+R17PSzzAUAFtWdBaPCwgPFAVA+CHYuaZYPOB58QjAq0YBEOwCJwyPAHas6SIeFxAeKAqA8ENgYwFQnUWAVW2V+ZHse/TKf17vwn763WxcBEgBIB8XkUMBEAUItq7qHJptgFVpJORgFDh+Nxu3AW5ZWSweFxAeKBcesAYgIABtWm5fAXDmxCHfAz8FAAWAad8fPyDOe6LeW8YaAOm4iBwKgChAsGGpfecAnDqyhwIgwROv+jtor+d3O/ntbnHeE/X2EnYBSMdF5LjygBmAgED0+nMF4gEvUccPb6YAsDQhp/r1/G7fHfpAnPdEcRKgfFxEjisPKAACAtGKJ+y7C8Bc0ep3C0uCDPvr+d2OfL5OnPdELVvQUTwuIDxQLjygAAgIQM88at9tgF9/vMr3wB+WBBn21/O7fbVnhTjviXpqdrZ4XEB4oFx4QAEQEIBmT2knHvASdXD7E74H/rAkyLC/nt/twLb54rwnauaUduJxAeGBcuEBBUBAABo7ppV4wEvU/o0TfQ/8YUmQYX89v9u+DRPEeU/UX+9vKR4XEB4oFx5QAAQEoJvvuFE84CVq77rbfQ/8YUmQYX89v9vev48Q5z1RN93WTDwuIDxQLjygAAgIQIWDYuIBL1Flpd31+fKzvgb+sCTIsL+en+18+Rn9YWk3cd4TlT+wqXhcQHigXHhAARAQgDK6NBQPeBXp9LHPfA3+YUmQYX89P9upI3vFOa9IseIG4nEB4YFy4QEFQEAAurZNLfGAJ7EVMCwJMuyvF7UtgEZXt6opHhcQHigXHlAABAggc/SodNBL1OFdJb4G/7AkyLC/np/t0K5nxDlPFMcAy8dD5Lj2gAIgQCAtX9BJPPAl6rO3x/ga/MOSIMP+en62z9bfL855opbO7yQeDxAeKJceUAAECKLJD7YRD3yJKnupR3yRll8tLAky7K/nVzNsGcakOU/UpIdai8cDhAfKpQcUAAGCqO8tmeKBryKZi1r8atKeo+Q88Kud/OZDcb4rUu9hGbDB+NBB94ACIEBqUtRAPPBVpK/3rvYtAUh7jpLzIEpHABs1LGAHAGPDCbwHFAAB0hXNauhtq4rFg1+i9m14wLcEIO05Ss4Dv9pn74wV5ztRZgxekZkGG4wPHXQPKAACphUWLgQ0z2jLz53yJQFI+42S88CPVn72ZPywKWm+E8UtgIwLFRIPKAACpgcfaC0eACvSd4fe9yUJSPuNkvPAj3bs4LviXFekB8azAJBx4YTCAwqAgKnn0AzxAFiRDmyb50sSkPYbJeeBH+3AlrniXFekbkPS4YKxocPgAQVAwFQvr554AKxIH73c35d7AaT9Rsl54HUzLH308gBxritSnbx6cMHY0GHwgAIgYLo0PU2vX1woHgQr0vHDWzxPBNJ+o+Q88LqZR0rSPFekt5cUxccgXDA2VAg8oAAIoGZMaiseCCuSmbL1ukl7jZLzwOv25ZZHxXmuSFMntoUJxoUOiwcUAAFU8eB08UBYkXav7aPLz3q7G0Daa5ScB142w5BhSZrnitR5UAwmGBc6LB5QAARQ17SurXetkQ+GFenI/tc9TQbSXqPkPPCyffvZK+IcVyQz5sytnDDBuFAh8YACIKBavTBXPCBWpE/Xj/I0GUj7jJLzwMv26Vv3inNckVYuzIUHxoQOkwcUAAHVvaNaiAfEynT66CeeJQNpn1FyHnjVTh3ZK85vZbp7VAt4YEzoMHlAARBQZXVvJB4QK9OXm2d7lhCkfUbJeeBV+2LTTHF+K1Pzbo3ggTGhw+QBBUBAZc4i37isSDwoVqSy0u76zMmvPEkI0j6j5Dzwop05+U8rj/41MmON8/8ZDypkHlAABFjmTnLpwFiZDu8q8SQpSHuMkvPAi3Zo59Pi3Famhx9sAwuMBx02DygAAqxWPe19DLB7bW997vujFAARkdt29vQRvXttL3FuK1OL7o3FPUZ4oDz2gAIgwFBdluFYeyqg0eFdz1IARETuv/0/Jc7rhU7/M2NN2mOEB8pjDygAAg6VuZlMOkBWprKXeuqzp75xlRiClMRs+zxB8e7s6W91mcXf/seNayXuL8ID5YMHFAABByuza0PxAHkhHdz2eGASZiqaNC82emdukpTm9EJKL24g7i/CA+WDBxQAAQfLXEzyxgsF4kGyUpV206ePfRaIhJmKJs2Lbd6dPvppnBFxTivRukUFXP5jAV/I8cUDCoAQwPXX+1uKB8oLad+G8YFImKlo0qzY5t2+d8aJ83kh3ffXluLeIjxQPnlAARACuGp0rGft3QA/6tiBDdYnzFQ0aVZs8u7Yl2+Lc3kx1cytK+4twgPlkwcUACGBa9HcHPFgeSHtefUmfe7McasTZiqaNCe2eFd+9oTe8+oQcS4vpGfn5Ij7ivBA+egBBUBIACsYGBMPmBfTgW3zrU6YqWjSnNji3YGtj4nzeDHl9W8q7ivCA+WjBxQAIQHsZ5lpVp8J8IO66hNf7bA2YaaiSXNig3cnvtoWZ0Gexwvv/efoX3mukOOrBxQAIYLsnr/ae0Pgj9rz2lB97sx3VibMVDRpRqS9Kz9zQn/8+s3iHFak7auK9Wsl+fGp/5x+TXzw6S/i/YTwQP3EAwqAEAHxp+w6eueaYvFAejF98cFUKxNmKpo0I9LefbFphjh/RusW5evHprXXd96TpXP7N9VpHety2p8FHCEnpR5QAIQMuoWzssWDazI68vk66xJmKpo0H5LeHdn3ughrpihevmQpqZEAACAASURBVKCTHjOmlc4f0FT/vm1tcb8uqqYWvAekw+4BBUDI1LZ3Y/HknozM0a+njn5iVcJMRZPmQ8o7cxhUKi/7eWdpkZ41pZ3ueXOGvrZNLXF/EB4oCz2gAAiZLkl39MqFueIJPhl9/Pqwi64HSKV3qWjSfEh4Z/r4478P952nN58vjH/LjxU34PQ+C5hAjvUeUACEUJ0H2b8l8Eft3zhR6/PlViTMVDRpNlLt3fnz5/T+dx/yjZ/3l3XWDz7QOn4nhjkWW9oHhAcqQB5QAIRQ5urS15+z+H6AKlwYlErfUtGk2Ui1d4d2LPSFGfNM30zv/6J5DfHPLq3/seA9ICeQHlAAhFT9hmeKJ/aq6JtPXhRPmKlo0lyk0ruv9672lJFtq4r1lIltdL28euKfF+GBCoEHFAAh1ZU31ogfZiKd2JNWadcK7wtIpWepaNJcpMq7Y1+uj/epF2xsXFak7x7VQl/XJgCr9xEexILjAQVAiHXryObyib0KKivtrr879AEFQAD103b8n1t12Us9XPOwaXnneOL/TVZN8c+H8ECF0AMKgBDrf1vWjAfRQBUBa3v9x3HBqfQrFU2aCb+9M31X9lJPVwxsXvFD4jf8Sn8uhAcqxB5QAIRcd92bJZ7Uq6rda/v8qwhIpVcUAO68M322e23vave7udLaPOO/pjVT/dJxAzmR8IACIOT6dVYN/e7SAK0F+HEm4KUe+ruD76XUKwqA6nt3/PCm+OxNdft76fxOunFRA/HxgvBARcgDCoAI6OY7bxRP6NUtAlLpEwVA9b0rK+1e7RP7zLkV5gAr6XGC8EBFzAMKgAjoymZp+o0XgnMuwE+VSp8oAKrvXXX61hzVe3UrnvNLxwfkRNYDCoCIqO/wZuLJnAIgvIsAq3pkb5tejcXfM8IDFXEPKAAiossz0/SrJfniCZ0ZACeUSrZf50xtr39r8er+S9LT9HWdmujG/dvonJFFuu/kAfquhbfq8Yvv1dNKx+nH35ikn/9gpn5h0yz9f9se1WvK5sdl/mz+zvyb+Rnzs+b/mP9rfof5XeZ3XtexSfw1pD8nwgPDAAVAhEDoMiRdPKFTADih1MX6dcvKYt1/RKb4+/ypTCL+U1GGzrm7sx4xd5ie+uJYvWTz7H8ldb9kXuORNWPjr2le+4+FGRQFFvCgIigKgAjpsnRHrw7ITYE/KpX+sAag+t5dqA/XPp2na3S04/jeP+TFdOHobnrcC/fGv637neyT1fMfzNBjX7hHF9zfLf4epX1CTiQ8oACImG7s2lA8qVMAhE+V9en86dnxraiS3/Lr9W6ph84eohe8OVk80Scr8xhhyKzBum6vlswOWMC3CqkoACIo8xxWOrF7pT2v3fwfJwfSvG0nvtqm97w2tMr9snNNcXz7qdT2vr90bqaHzBysn3r7EfFk7lZPrX9E3zRjsP5zkV2PUJATeA8oACKoP2XX0VtWBuuI4Aurq/5yy6P63JnvyP8etfIzJ+LXNBtvq9ofhq38AU1TzvWVzWvHF9uZBXjSSdsvTXtxrO4wslBfkVVLPI4gJ/AeUABEVHff18KCxO3xbMCrg/WxA+9QBLhs5ia/Pa/eVO2DfWLFqT3R76p29XWfSf3iz9GlE3SqZBYS3jx7qL46u5F4LEFOYD2gAIioftG8hn7rhULxpO2H9r0zTp8++imFQBXb6aOf6M/eGVtt381ivz9m10kZw2a73u2PD9fLd8wVT8hSMp/91vm3xLcXSscU5ATOAwqACKvr4OBtC0xapd3iU9hnT39DIXCRdvbUN/rAtnn6w9KqT/f/qNKn8vS1bVIzLX1tTuP4t98oJ/5Erdj5mB755G3xokg6riAnMB5QAERYl6anxS9hEU/WPt8n8EMh8C2FQEI79/1RffjDRa4u8TFavqCTvqql/8n/5y3q6AGPDNTLts8RT7i2ynjTf8qA+HoI6fiCHOs9oACIuOrk1dPbVxWLJ2q/Za6pPbTrGX3m5FeRLwTOnPynPrTzab3bZeI3ev6xjvpXPm/zM1v5skcW6WffnS6eYIOiZzdM0+3uKGALoQUxVlksCgALOkFao0a3FE/QqVJZaXf95eZZ+tSRvZErBMxn/nLTzGrf3JeoFU/k6t9k+Xus7/W5TfXEFfeLJ9SgasrqMfqGgnTxGIMcKz2gALCgE6R15Y019GsBvCfArT596179zacvhXr7YPnZk/rbfa/qz94e46l3a57M9XXa/7KMNN3jwT5M93tQBCzfNkd3e6B33FPpWIMcqzygALCgE2xQ656NxROy5OMBc47A8cOb9PnyszrozXyG7w59EP9M5rN57ZdZ7X9Na/+Sv1nRPmXNGPFvz2HT9JfGc8ywBbFWWSQKAAs6wRY9+kg78WQsrY9e7q8PbJ2rvzu4UZefPaWD9E3/2MF39YEtc/Xul/v55o/Z5//nDnV9Y9Ac5LN0679v2UPenx9g1gZIxxrkWOEBBYAFnWCLzDaujcuKxJOwLSor7R4/U+Drj1fqk9+U6fPlZ7QtzbyXk998qL/asyL+Hs179dsPc6Nfk87+HPLzsxtrxff0k/BTU/SYLYM/a85pgiriogCwoBNsUt9bMsUTr81bCj97e3R8N8GRz/+hTx39JCVFgXkN81rmNc1rf/b2/fH3ksrPbs72z+nXxLd9/WZ6muSf2hmPWS9P4NyAWLRFAWBBJ9h2NkDJnBzxZBsUlZV213vX3ar3vzshft6A+UZ+9PM34usJTn77kf7++AF97vtj+tyZ47r83L8fKZg/m78z/2Z+xvys+T/m/5rfcWDb/Pjv3Pv3ESn5dn8xmYt9/ODN3NS36H17ruWNmko2ztB1erYQjzvIEfGAAgD4/guKG9rX1h8s51GAdNK1RY9Na+/LrX4thneKr1CXToJRlzlRsdVteSThWPQKEQoACzrBRvUeliGeeJC8B2bF/699OOiny7geevWH88STH/rBg9W75umiMT3E4w5yUuoBBQDQVQiG+ca3cGYH8QSE5DzYvKKzrtGxnudBx+xJD/q0ec+JfbXT5UZ9ebOacZk/m78z/yb9/txo4LSBJOFYdAoRCgALOsFWXdemNrsCIlyE9Bia4fmRvjdNv0k8ybnRqJI79S9aVn7jofk38zPS79ONBk0bxBHCsWiIAsCCTrBZPYfyKCCKmju1necsmW+X0snNje579k59SRKn6ZmfMT8r/X7daMisweKxBzm+e0ABAGgXfxQwK1s8IaHUefDm84X6ty29PeO/7+T+4knNjUo2TtO/vMA3/0SZnzX/R/p9u1GviX1IwrFwFyIUABZ0gu0yx76uX1JIEo5IIdKmV2PPF/xJJzO3Ms/3q/q5zf+Rft9uVTS6u3j8QY5vHlAAAFjSdwXsWiOfnJC/Hkx7uK2nAabl8Nz4CnPpROZWZpFfVT+7+T/S79utTN+Z7ZrESSeUHlAAWNAJQdG4sdG5NjiK2rC00NNLfmr3yNLLtoZjn/8VWVX3xfwf6ffthZZtn6Pr9mopHn+Q47kHFACAlXxAy0zTqxfmiicq5I8HnQfFPL3RL0wn/FXXB+n37ZXM9sZrO3r7aAg54h5QAFjQCUFSzdy68UthSMLhKkQWz8vx7LQ/c7HPjL+F62z/6noh/b691OxXHuQCoVi4RAFgQScETf2Gc2FQmGQu+mlUWN8zPm5fMEI8WVEA+HeLoHT8QY5nHlAAAFSVoTHfFOdPZ2tgWDRxQhvPAkrOyCLxZE0B4K8X7e8sJAnHwlGIUABY0AlB1G9a1NSvleSLJy/kzoNNyzvra1rX9oSJ3+c21Uu3zBZP1hQA/nqxdOuj+g953q0XQY6YBxQAAFhteBoX1dfbVrEeIMhFyMj7sjwJJJdlpOlppePEEzUFQGr8mL72AX15pveXRCGHAgAIgjMQBt7aTDyJoep58N6yzvp/PTrxr8eDfcSTNAVAaj3pNqGXePxBjisPmAEAIteDaPaUdiThABYit93d3JMAekN+LL5XXDpJUwCk1pPlO+bqGwrSScKx4BYiFAAWdELQ9cvmNeP3xksnNJS8BxuXFelfZ9Xw5Ia/iSvuF0/QFAAyvkxaeT83B8aCKwoACzohDKqTV4/zAQJUhNx9XwtP+j07pKv+E1Vdf6TfdyrU9o588fiDnGp5QAEAPJ4NHnN/vHRiQxf3YPuqYv37tu5X/v88q7Z+9t3p4gmIAkDWm2c2TI2zQCx1AucBBYAFnRAmTRjfmiRseSEyZaI3+/4HTh0knpgpAOxQv8n9xWMPcqrsAQUA4Hg6cC7PTNPPzc0RT3Kocg/q5dVz3c/X5jQO/cK/n6q6Pkm/71Rp+bY5+ursRiThWLAKEQoACzohbLqmVS39j+cLSMIWFiJL53f0pI9vnXeLeNKhALBLw+feLB57kFMlDygAgMaXQdO4qIHeuqqzeMJD/+lBtyHut239LqexXrFjrnjCoQCwSyt2Pqav69SEJBwLTiFCAWBBJ4RVxYPTScCWHftrtmy67dfbHx8unmwoAOyUmRmSjjvISdoDCgCA8XXAsCjQHj34QGvX/XlVuwaRevb/o6rrl/T7ljgc6Kp2DUnCsWAUIhQAFnRC2BcFPjuHRYE2KLOL+8A84JGB4kmGAsBu9Z08QDzuICcpDygAgMX3wWLOm3/5WW4OlEz+b71QqC9Ld9ePVzavrZ//YKZ4gqEAsFvPfzBDX5FViyQcs78QoQCwoBOioLSOdePHz0p/C46qRo9p6boPc+7uLJ5cKACCofZ3FYrHHORc1AMKAEBJ2UBp2aOR3rFaPhlGUbHiBq77L8zX/V5M1fVM+n1LacqaMSTgmP1FCAWABZ0QJfUbnimeDKOmd5YW6UvT01z12186NxNPKhQAwdKfijLE4w1yLugBBQCQpHyQjB/XSjwpRklTJ7Z13WeDZw4WTygUAMHSwOmDSMAxu4sQCgALOiFquizD0U/O6iCeGKOigoEx11f+PrX+EfGEQgEQLBlmDDvS8QY5lXpAAQAgIgPEHEizcmGueHIMu3auKdbXtHa3Irt+71biyURa1fVO+n1Lq05Pb66dRo4vHlAAAJfY4Ppd21p63SK2B/pZACxf0Ml1Pw2dPUQ8kUiLAqB6vplHR8RYx1oPKAAs6IQoq2Yu2wNt3/634M3J4glYWtX1Tvp9S2veuofFYwxyKvWAAgBAxAdIs64N9bZVxeLT5WFUbv+mrvrmhvyYeBKxQRQA1ffu+lx3DCLHNw8oAADMigFmFqrtWiOfMMOm37et7apfikZ3F0++NogCoPre5Y3qKh5fkEMBAAR2D4RbRzYXT5hhkllf4bZPxr1wr3jytUEUANX3bvSikeKxBTkUAEBg/0D46/0txRNnWDR3ajtXfWG2cEX17H8KAO+8W/T+TLYDxuwUjwAs6AT006Tj6EkPtRZPnmHQHfdkuWLLnOQmnXhtUXU9lH7ftuiPBenEuZh9sZ4CwIJOQP99hfDj07PFE2jUFwB2vCe6l/8kigLAnX85I4uIczH7Yj0FgAWdgP7bgyubpenn5uaIJ9Egy9zA6IatEXOHiSdeW0QB4M6/W+bcTJyL2RfrKQAs6ARUsQe/yqqhVyzoJJ5Ig6jtq4rjRy67YWvai2PFE68togBw59+U1dwOqCyM9RQAFnQCqtyDq1vV1GufzhNPqEHTqyX5rhcALtk8Wzzx2iIKAHf+Ld40i4WAMftiPQWABZ2ALuzB9e1q63WLCsSTapD0zKMdXHF1Xccm4knXJlEAuPfwmg6NiHUxu+I9BYAFnYCSOzL43aVF4ok1KJo4oY0rrpoMaCuedG0SBYB7Dxv0bU2si9kV7ykALOgElJwHjYvq603LO4sn1yBoxMjmrrjKuZsdABQA3hZR7e8qJNbF7Ir3FAAWdAJK3oOs7o301lUUARcrAHrenOGKq36T+4t/67ZJ1fVR+n3bpD6T+hHrYnbFewoACzoBVc2DnL5N9A7uDbhgAZDTr4krru564lbxhGGTKADce3jHghHEuphd8Z4CwIJOQFX3oNuQdL1zDTcIVlYAZHZt6Iqr8Uu4A4ACwNsiauwL9xDrYnbFewoACzoBVc8DioDKZwBqdarniqtppePEv3XbpOr6KP2+bdLUF8cS62J2xXsKAAs6AVXfgx5DM7hG2IdrgBe8OVk8YdgkCgD3Hs7/xyRiXcyueE8BYEEnIHce9KQI+K8CwByg5MbTko0zxJOuTaquj4Wju+mlWzhQyXhYsnEasS5mV7ynALCgE5B7D/qPyGQm4CcFwK+zarjyczGnAHpSABj9tn0DfddCFlW+sGkWsS5mV7ynALCgE5A3Hgy8tZn4/ntbZC5TcuPl8m1zxL912yQv+Mwcmq2ffPsR8c8ipWVb5xDrYnbFewoACzoBeefBoNsoAkwBcFm6Ox9X7ZonnjBskld8XpFVSw+cNlCvjKC/hilinWOVBxQAFnQC8taDmygCKAA8Tl4mcXvJqNPlxsjttKAAcKyL9RQAFnQC8t6DwbdHeyaARwDeJi+TsL1m9NKMtEgtEuQRgGNdrKcAsKATkD8eDL39RvFELCUWAXqbvHpO7OvbOL06u5EevWikeIL2WywCdKyL9RQAFnQC8s+D2+7OEk/GEmIboPdb2H7Zso6vY7XZ0Bz91PrwLhJkG6BjXaynALCgE5C/HkRxJsDtQUCPvzFJPGHYpvuevVNfkuFud8XF9POs2nrIzMGhXCQ4b93DxLqYXfGeAsCCTkD+e9BrWEak7g6onctRwH4ksVEld+qft/B3JsCoRtcb9Yy/jRdP2l7qkTUcBawsi/cUABZ0AkqNB0U3xfSO1fLJORVq5vYyoMVcBlRZInt2wzTdcngn33k1sw2d7i3WS0JyKNPYF+4m1sXsivcUABZ0AkqdB/kDmurtq8I/E9Cpf1NXPnEdcDIJ7R59bcfGvjMblpMEuQ7YsS7WUwBY0AkotR607d1Yb1nZWTxJ+ynzyMONR/0m9xdPGEHZ2tbtgd7xLX1+cxv0kwT7TOpHrIvZFe8pACzoBJR6D27s2lBvWh7eIuDWkc1d+ZNzd2fxhBEkzX7lQV27R5bv3Ab5JMH2dxUS62J2xXsKAAs6Acl4kNGloX5/WTiLgIcfbOPKmyYD2oonjKBp9a55+tZ5t6RkkWAQTxJs0Lc1sS5mV7ynALCgE5CcBw0LGugNSwvFE7bXeubRDq58ua5jE/GEEVSxSLBiX67p0IhYF7Mr3lMAWNAJSNaD+vn19NtLisSTtpd6rSTflSeXpKeFZvW5lFgk+G8vOAXQsTLOUwBY0AlI3oM/Z9fRr5Tkiydur/RqSYG+xKUnZt+2dBINulgk+IMPk1beLz7GkUMBAAQMhMoYuLZNLb3qiU7iydutSp/Kc30SoNHwx4aJJ9CwyBzqYw738Tv+mPUH5rAi6c+bqGGPDiX2xuyLvcwAWNAJyB4PfpNVUz//WEfxJF5dLZnfUV/V0pura9kJ4G0SNCv3zTG/5rhfvw8QMscWSyf9n6rDSHYAKAtFAWBBJyC7PLgiM03PeaS9eDKvqh6fnq2vvLGGZz7cUJAunjjCKHPhj7n4x0+GzcVF5vId6c/6o/6QFxMf18j5Lw8oAACDgVEBA5elO/qhCa3Fk3qyeuThtvryTG8PozELAZ97b4Z48girzBXA5ipgv2KQucJY+jMalWycQYyJ2RlnKQAs6ARkpweXpAfjOuExY1rF36sfHpiV7NIJJMxaumW2LhzdzZeTBM1ZAdKf78dCR3osI6dCDygAgIPBcREG+o/ItPImwV1rusSvOvaT4YL7u4knkCjIj5MEzamB0p/LKO++LsSYmJ1xlgLAgk5A9nvQeVDMqkuEzHsx78nvz22e3UonkKjI65MEr2xeW/wzGf0+193FVMjxzQMKAABjgCXJQFb3Rvo9C44ONncYtO6Z5C10Td337+NvTBJPIlGSV4sEbXgEMH/dw8SXmL0xlgLAgk5AwfGgVqd6et0iuQOD3ny+MH5yYSo/85BZg8UTSRTldpGgDYsAb5oxWHzMIqdSDygAAIQBUo0Dg1YsSP2BQWuezNXXt/N3D3lFqturpXgiiaqqu0jQlm2Atbu7u5USOb56QAEAZAyyajDwi+Y14vvuU5X8n5rdQf86y7s9/lXdDhjke+ijdpKgLQcBLXxrSpwdYqxjrQcUABZ0AgruWQETxvt/VsCkh1p7vse/qjJTudIJJer610mCF1gk+IuW9hwFPHDqIPExipwLekABACQMEpcMDBjRLL4lz+vEb36nOYfABkb/XJQpnlDQvw/WMc/3zSK/y5vVjMv82fyd+TdbfPpjYYY4t8ihAAACBoLfDBQOiuktK73bIWB+V/5Au45PnVY6TjypoGB4MGX1GHFekXNRD5gBABQGikcMNC5qoNcvKXSd/N9ZWqQzujS0rl9yRhaJJxYUDA/a38XlP8qCMUsBYIHJKDoemGt43ewQMCv9b2if+pX+yZ4s9/wHM8WTC7Lbg0Xvz4yzIs0rci7qATMAgMJA8WGHwGPTqn6b4MJZ2WIr/ZNV/ykDxBMMstuDPpP6iXOKnKQ8oAAAFgaLBRcJmQt9zK4C23m8ql19vWz7HPEkg+z0YPmOufqqdvY9vkIOBQAQMBBSzUDBQLM4sPI7BLau6qy7DUkPFJu3zR8unmiQnR6MeOwWcT6Rk7QHzAAADAPGZwbM0b1/X1RQ4bG+TYoaBM7/3+U01it2zBVPNsguDwwT13VsIs4ncigAgICBYBMDV7eqqUvm5Pwr+S+elxM/Ulj6fVVXI+YOE084yC4Phj06VJxL5FTJA2YAgIZBkyIGfpaZFj850Mj8OcjsXdOhEWsBLEi6tmj5tjn6t9k8+1cWjE0KAAuMRXgQdgbYESCfeG0RK/8d8fFIAWCBoQgPosKA2ett7q6XTj5I1oOn35mqr2xu59kVyLmgBzwCABIGCQxUm4F2dxSQgCNehLS5PZ8YEgtmHKUAsKATEB4ElQFz3etDy/8qnoSQjAcPr7yfK39j8uOQAsACMxEeRJGBP+TF4ovASMLRKkRMn1+f21ScP+RQAAABAwEG5Bjo9kBv8YSEUutB1wd6MeZiwY67PAKwoBMQHgSdgcsy0vTUF8eShCNSiDyyZqy+NCPYW1kVogAAAgYCDHjDwHWdmuglm2eLJyfkrweLN8/mxL9YOOImMwAWdALCg7Aw0P7OQhJwyIsQVv07oREFgAWdgPAgTAxwWVB4ZY6AluYLOZ55QAEAUAwoGPCUgZ81q6mnr31APFkhbz2YVjou3reMFyc0HlAAWNAJCA/CxsC1HRvrko0zSMIhKURKNk6P3/8gzRVyPPWAAgCoGFQw4AsDtbs318u2cj5AGPb71+nVkjgRC1+spACwoBMQHoSVgRbDO+nVu+aJJzFUPQ9M32Xd0lGcI+T44gEFAHAxuGDAVwaKxvQgAQe0CCm4vxvxIRbeGEkBYEEnIDwIOwO9H+4nnsxQ1Tzo8VAfcW6Q46sHFABAxiCDgZQwMHDaQJJwQAqRIbMGExdi4Y+NFAAWdALCg6gw0Hdyf/Hkhi7swcDpg7jhLxYNUQBY0AkID6LEABcH2VuEmFkaaT6QkzIPKAAAjgEHAyILA9kdYI9MX7Dgz4lcLKQAsKATEB5EkYHmwzpyToAFyX/Z9jm61YhccR6Qk3IPKAAAj4EHA2IM1OnZQj/3HicGSp7wV7tHFjEgFs04SAFgQScgPIgyA+aIWXPOvPQ34ahp5t8e0L/LaSze/8gR84ACAAAZgDAgzoC5ZObWebeIJ8WoyHh9ORf76KiLAsCCTkB4AAM/MND+zkK9ZPNs8QQZVi3ePFu3uT0f3og5mgIACAgEMGAdA2ZaesrqMeLJMmwyj1muz20q3r/IscYDZgAs6ASEBzDwnwxclpGmu03oFb+JTjpxBl3mRsauD/TSl2akwRmxRlMAAAGBAAYCwcDvc5vqh5aPEk+iQdXkVaP1HwvSxfsROVZ6wAyABZ2A8AAGKmfgkvQ03faOfP3MhqniCTUoeurtR3Tr2/I40pfYoikAgOCiCeaKzDTdb3imXjK/o96yorP+8MUurmR+h/ld5nea312dPuA9URj9lIcrm9fW/Sb357HARab7zX0LV2TVoqhk/GhmAIDgohD8rm0tveqJTq6TfmUyv9u8RlX6gvdE8q+Mjava1Y+fWW9OsJP+pm2LVuyYG9/ad3V2IxI/Y0fzCAAIkv6W7Wfy/2kRkOxMAO+JxVpJFYk5jeNJb/mOueIJWEqmCBoxd5i+tiMH+hDznSp7wBqAiBcKZore7+T/o8xr8Z688wn9e0agz6R+etH7M8UTcir38988e6j+bXZDOGAs6Op6QAEQcXjMc/pUFQDmtXhP3vmE/tMD89y7/V2F+pE1Y8UTtF+asmZM/DPyjB/+lQceUABEHCQvFvwlK/NavCfvfEKVe/DHwgw9cPogvXD9FPGk7VYL35qiB04dpG9gOx/Mx7z1gAIg4oF0cwoLgE3Lk0tsvCcKAC+3EJobBwfPHKzn/2OSeDJPVvPWPaxvmjGYm/osiJEqxKIAiLh4BBDcxxKoegcL5Y3qqkcvGmnVNcQlG2fE31PefV30dZ2a0LfwrSkAgMB3CFgEGNyFiUHS/1jwHiqSOSWvw8hCPXzuzfH7BxZvmuV7sjevYU7oM69pXpuT+uQ5UBEVMwARF1vugrs1EfnjwbU5jXXDfm3ii+3M7oI7F4zQY1+4R099cWx8at7sNnhh0yy9dOuj/0rq5s/m78y/mZ8xP2v+j/m/5neY39Wgb2t9TQf26cOtY40HFAAWdIK0OHQnuD4hPIABGFAUAEDgJhBw7G5wfUJ4AAMwoKrhATMAgEPwgAFhBv4CgzAIA7HUe0ABwMBj4MEADMAADMSi5wEFgAWdgPAABmAABmBAUQAAAYEABmAABmAABhQzAEBAIIABGIABGIABxSMAICAQwAAMwAAMwIBiDQAQEAhgAAZgg36KwwAABcFJREFUAAZgQLEIEAgIBDAAAzAAAzCg2AUABAQCGIABGIABGFBsAwQCAgEMwAAMwIATeQ84BwAIIj8IYAAGYAAGVAQ9oACwoBMQHsAADMAADCgKACAgEMAADMAADMCAYgYACAgEMAADMAADMKB4BAAEBAIYgAEYgAEYUKwBAAICAQzAAAzAAAwoFgECAYEABmAABmAABhS7AICAQAADMAADMAADim2AQEAggAEYgAEYcCLvAecAAEHkBwEMwAAMwICKoAcUABZ0AsIDGIABGIABRQEABAQCGIABGIABGFDMAAABgQAGYAAGYAAGFI8AgIBAAAMwAAMwAAOKNQBAQCCAARiAARiAAcUiQCAgEMAADMAADMCAYhcAEBAIYAAGYAAGYECxDRAICAQwAAMwAANO5D3gHAAgiPwggAEYgAEYUBH0gALAgk5AeAADMAADMKAoAICAQAADMAADMAADihkAICAQwAAMwAAMwIDiEQAQEAhgAAZgAAZgQLEGAAgIBDAAAzAAAzCgWAQIBAQCGIABGIABGFDsAgACAgEMwAAMwAAMKLYBAgGBAAZgAAZgwIm8B5wDAASRHwQwAAMwAAMqgh5QAFjQCQgPYAAGYAAGFAUAEBAIYAAGYAAGYEAxAwAEBAIYgAEYgAEYUDwCAAICAQzAAAzAAAwo1gAAAYEABmAABmAABhSLAIGAQAADMAADMAADil0AQEAggAEYgAEYgAHFNkAgIBDAAAzAAAw4kfeAcwCAIPKDAAZgAAZgQEXQAwoACzoB4QEMwAAMwICiAAACAgEMwAAMwAAMKGYAgIBAAAMwAAMwAAOKRwBAQCCAARiAARiAAcUaACAgEMAADMAADMCAYhEgEBAIYAAGYAAGYECxCwAICAQwAAMwAAMwoNgGCAQEAhiAARiAASfyHnAOABBEfhDAAAzAAAyoCHpAAWBBJyA8gAEYgAEYUBQAQEAggAEYgAEYgAHFDAAQEAhgAAZgAAZgQPEIAAgIBDAAAzAAAzCgWAMABAQCGIABGIABGFAsAgQCAgEMwAAMwAAMKHYBAAGBAAZgAAZgAAYU2wCBgEAAAzAAAzDgRN4DzgEAgsgPAhiAARiAARVBDygALOgEhAcwAAMwAAOKAgAICAQwAAMwAAMwoJgBAAICAQzAAAzAAAwoHgEAAYEABmAABmAABhRrAICAQAADMAADMAADikWAQEAggAEYgAEYgAHFLgAgIBDAAAzAAAzAgGIbIBAQCGAABmAABpzIe8A5AEAQ+UEAAzAAAzCgIugBBYAFnYDwAAZgAAZgQFEAAAGBAAZgAAZgAAYUMwBAQCCAARiAARiAAcUjACAgEMAADMAADMCAYg0AEBAIYAAGYAAGYECxCBAICAQwAAMwAAMwoNgFAAQEAhiAARiAARhQbAMEAgIBDMAADMCAE3kPOAcACCI/CGAABmAABlQEPaAAsKATEB7AAAzAAAwoCgAgIBDAAAzAAAzAgGIGAAgIBDAAAzAAAzCgeAQABAQCGIABGIABGFCsAQACAgEMwAAMwAAMKBYBAgGBAAZgAAZgAAYUuwCAgEAAAzAAAzAAA4ptgEBAIIABGIABGHAi7wHnAABB5AcBDMAADMCAiqAHFAAWdALCAxiAARiAAUUBAAQEAhiAARiAARhQzAAAAYEABmAABmAABhSPAICAQAADMAADMAADijUAQEAggAEYgAEYgAHFIkAgIBDAAAzAAAzAgGIXABAQCGAABmAABmBAsQ0QCAgEMAADMAADTuQ94BwAIIj8IIABGIABGFAR9IACwIJOQHgAAzAAAzCgKACAgEAAAzAAAzAAA4oZACAgEMAADMAADMCA4hEAEBAIYAAGYAAGYECxBgAICAQwAAMwAAMwoFgECAQEAhiAARiAARhQ7AIAAgIBDMAADMAADCi2AQIBgQAGYAAGYMCJvAecAwAEkR8EMAADMAADKoIe/H98pyXGl6eemAAAAABJRU5ErkJggg=="};

app.get("/app-icon-:size.png", (req, res) => {
  const icon = APP_ICONS[req.params.size];
  if (!icon) return res.sendStatus(404);
  res.set("Cache-Control", "public, max-age=86400").type("png").send(Buffer.from(icon, "base64"));
});

app.get("/manifest.webmanifest", (req, res) => {
  res.type("application/manifest+json").send({
    id: "/", name: "PG Daily Itinerary Store Visits", short_name: "PG Visits",
    description: "Store visits, monthly coverage and daily time sheets.",
    start_url: "/", scope: "/", display: "standalone", lang: "en",
    background_color: "#f3f7f2", theme_color: "#103e2e",
    icons: [192, 512].map(size => ({ src: "/app-icon-" + size + ".png?v=3", sizes: size + "x" + size, type: "image/png", purpose: "any maskable" }))
  });
});

app.get("/sw.js", (req, res) => {
  res.set("Cache-Control", "no-cache").type("application/javascript").send(`
const CACHE = "pg-visits-shell-v3";
self.addEventListener("install", event => {
  event.waitUntil(caches.open(CACHE).then(cache => cache.addAll(["/", "/app-icon-192.png", "/app-icon-512.png"])));
});
self.addEventListener("activate", event => {
  event.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(key => key.startsWith("pg-visits-shell-") && key !== CACHE).map(key => caches.delete(key)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", event => {
  const url = new URL(event.request.url);
  if (url.origin !== self.location.origin || event.request.method !== "GET" || url.pathname.startsWith("/api/")) return;
  if (event.request.mode === "navigate") {
    event.respondWith(fetch(event.request).then(response => {
      if (response.ok) event.waitUntil(caches.open(CACHE).then(cache => cache.put("/", response.clone())));
      return response;
    }).catch(() => caches.match("/")));
  }
});
`);
});

app.get("/", (req, res) => {
  const today = escapeHtml(todayInLocalInputFormat());

  res.type("html").send(`<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>PG Daily Itinerary Store Visits</title>
  <meta name="theme-color" content="#103e2e">
  <meta name="apple-mobile-web-app-capable" content="yes">
  <meta name="apple-mobile-web-app-status-bar-style" content="default">
  <meta name="apple-mobile-web-app-title" content="PG Visits">
  <link rel="manifest" href="/manifest.webmanifest">
  <link rel="icon" type="image/png" href="/app-icon-192.png?v=3">
  <link rel="apple-touch-icon" href="/app-icon-180.png?v=3">
  <style>
    :root {
      color-scheme: light;
      --ink: #132018;
      --muted: #667085;
      --line: #d7ded8;
      --field: #f8faf8;
      --page: #eef3ef;
      --panel: #ffffff;
      --accent: #145c2a;
      --accent-dark: #0b3f1b;
      --accent-soft: #e8f3ec;
      --accent-line: #b9d7c3;
      --danger: #a33a32;
      --danger-soft: #fde8e6;
      --success: #067647;
      --warning: #946200;
      --shadow: 0 16px 38px rgba(19, 32, 24, 0.10);
      --shadow-soft: 0 8px 22px rgba(19, 32, 24, 0.08);
    }

    * {
      box-sizing: border-box;
    }

    body {
      margin: 0;
      min-height: 100vh;
      font-family: Arial, Helvetica, sans-serif;
      background:
        linear-gradient(180deg, rgba(11, 63, 27, 0.10), transparent 300px),
        linear-gradient(135deg, rgba(20, 92, 42, 0.10), transparent 34%),
        var(--page);
      color: var(--ink);
    }

    main {
      width: min(1200px, calc(100% - 32px));
      margin: 0 auto;
      padding: 28px 0 40px;
    }

    .topbar {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 16px;
      margin-bottom: 20px;
    }

    h1 {
      margin: 0;
      font-size: clamp(30px, 4vw, 46px);
      line-height: 1.08;
      letter-spacing: 0;
    }

    .eyebrow {
      margin: 0 0 6px;
      color: var(--accent-dark);
      font-size: 12px;
      font-weight: 900;
      letter-spacing: 0.08em;
      text-transform: uppercase;
    }

    .subtitle {
      margin: 8px 0 0;
      color: var(--muted);
      font-size: 15px;
      font-weight: 700;
    }

    .sheet-link {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      min-height: 42px;
      padding: 0 14px;
      border: 1px solid var(--accent-line);
      border-radius: 999px;
      background: #ffffff;
      color: var(--accent-dark);
      font-weight: 700;
      text-decoration: none;
      white-space: nowrap;
      box-shadow: var(--shadow-soft);
    }

    .shell {
      display: grid;
      grid-template-columns: minmax(0, 1.65fr) minmax(280px, 0.75fr);
      gap: 18px;
      align-items: start;
    }

    .panel {
      background: var(--panel);
      border: 1px solid rgba(215, 222, 216, 0.95);
      border-radius: 14px;
      box-shadow: var(--shadow);
    }

    form {
      padding: 24px;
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
      font-weight: 800;
    }

    .required-mark {
      color: var(--danger);
      font-weight: 900;
    }

    input,
    select,
    textarea {
      width: 100%;
      min-height: 46px;
      border: 1px solid var(--line);
      border-radius: 10px;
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
      border-color: var(--accent);
      background: #ffffff;
      box-shadow: 0 0 0 4px rgba(20, 92, 42, 0.14);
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
      border: 1px solid var(--line);
      border-radius: 10px;
      background: #fff8e6;
      color: var(--warning);
      font-weight: 800;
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
      border-radius: 10px;
      background: var(--accent);
      color: white;
      font: inherit;
      font-weight: 800;
      padding: 0 18px;
      cursor: pointer;
      box-shadow: 0 8px 18px rgba(20, 92, 42, 0.18);
      transition: transform 0.15s ease, box-shadow 0.15s ease, background 0.15s ease;
    }

    button:hover {
      background: var(--accent-dark);
      box-shadow: 0 10px 22px rgba(20, 92, 42, 0.24);
      transform: translateY(-1px);
    }

    button:disabled {
      cursor: not-allowed;
      opacity: 0.7;
    }

    .capture-button {
      width: 100%;
      min-height: 54px;
      font-size: 18px;
    }

    .capture-button.secondary {
      background: #f3f6f4;
      color: var(--accent-dark);
      border: 1px solid var(--accent-line);
      box-shadow: none;
    }

    .capture-button.secondary:hover {
      background: #e6eee8;
    }

    .compact-actions {
      justify-content: flex-start;
    }

    .status {
      min-height: 24px;
      border-radius: 999px;
      padding: 4px 10px;
      font-size: 13px;
      font-weight: 800;
      color: var(--muted);
    }

    .status.error {
      background: var(--danger-soft);
      color: var(--danger);
    }

    .status.success {
      background: #dcfae6;
      color: var(--success);
    }

    .summary {
      padding: 22px;
    }

    .summary h2 {
      margin: 0 0 14px;
      font-size: 20px;
      letter-spacing: 0;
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
      color: var(--muted);
      font-size: 11px;
      font-weight: 800;
      text-transform: uppercase;
    }

    dd {
      margin: 0;
      overflow-wrap: anywhere;
      font-weight: 700;
    }

    .table-panel {
      margin-top: 18px;
      overflow: hidden;
    }

    .tabs {
      display: flex;
      gap: 8px;
      margin-top: 18px;
      padding: 6px;
      border: 1px solid var(--line);
      border-radius: 14px;
      background: rgba(255, 255, 255, 0.76);
      box-shadow: var(--shadow-soft);
    }

    .tab-button {
      width: auto;
      min-height: 42px;
      background: transparent;
      color: var(--accent-dark);
      border: 0;
      box-shadow: none;
    }

    .tab-button.active {
      background: var(--accent);
      color: #ffffff;
      border-color: var(--accent);
    }

    .tab-panel[hidden] {
      display: none;
    }

    .table-toolbar {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 12px;
      padding: 16px 18px;
      border-bottom: 1px solid var(--line);
      background: #fbfdfb;
    }

    .table-toolbar h2 {
      margin: 0;
      font-size: 20px;
    }

    .filter-row {
      display: flex;
      align-items: end;
      flex-wrap: wrap;
      gap: 10px;
    }

    .filter-row label {
      min-width: 150px;
      gap: 5px;
    }

    .filter-row input,
    .filter-row select {
      min-height: 38px;
      background: #ffffff;
    }

    .clear-filter-button {
      min-height: 38px;
      background: #f6f7f6;
      color: var(--accent-dark);
      border: 1px solid var(--line);
      padding: 0 12px;
      box-shadow: none;
    }

    .clear-filter-button:hover {
      background: #eef7f6;
    }

    .table-actions {
      display: flex;
      gap: 10px;
    }

    .table-wrap {
      overflow-x: auto;
      background: #ffffff;
      -webkit-overflow-scrolling: touch;
    }

    table {
      width: 100%;
      min-width: 760px;
      border-collapse: separate;
      border-spacing: 0;
      color: #000000;
      font-size: 14px;
    }

    th {
      background: #176122;
      color: #ffffff;
      font-weight: 800;
      text-align: left;
      border-bottom: 1px solid #0f4618;
      padding: 9px 10px;
      position: sticky;
      top: 0;
      z-index: 4;
    }

    td {
      min-width: 110px;
      height: 38px;
      background: #ffffff;
      color: #000000;
      border-bottom: 1px solid #e5e8e5;
      padding: 6px 10px;
      outline: none;
    }

    tbody tr:nth-child(even) td {
      background: #f8fbf8;
    }

    tbody tr:hover td {
      background: #eef7f0;
    }

    td:focus {
      box-shadow: inset 0 0 0 2px #1a73e8;
    }

    .table-input,
    .table-select {
      width: 100%;
      min-height: 24px;
      border: 0;
      border-radius: 0;
      background: transparent;
      color: #000000;
      font: inherit;
      padding: 0;
      outline: none;
    }

    .table-input:focus,
    .table-select:focus {
      box-shadow: inset 0 0 0 2px #1a73e8;
    }

    .duration-cell {
      display: block;
      min-height: 24px;
      line-height: 24px;
    }

    .summary-grid {
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 12px;
      padding: 18px;
      border-bottom: 1px solid var(--line);
      background: #fbfdfb;
    }

    .metric {
      border: 1px solid var(--line);
      border-radius: 12px;
      padding: 14px;
      background: #ffffff;
      box-shadow: var(--shadow-soft);
    }

    .metric span {
      display: block;
      color: var(--muted);
      font-size: 12px;
      font-weight: 800;
      text-transform: uppercase;
    }

    .metric strong {
      display: block;
      margin-top: 4px;
      font-size: 30px;
      line-height: 1;
    }

    .chart-box {
      padding: 16px;
      border-bottom: 1px solid var(--line);
    }

    .chart-bar {
      display: flex;
      height: 34px;
      overflow: hidden;
      border: 1px solid var(--line);
      border-radius: 999px;
      background: #f8d7da;
    }

    .chart-visited {
      width: var(--visited-width, 0%);
      background: #176122;
    }

    .chart-undertime {
      width: var(--undertime-width, 0%);
      background: #a33a32;
    }

    .chart-legend {
      display: flex;
      flex-wrap: wrap;
      gap: 12px;
      margin-top: 10px;
      font-size: 13px;
      color: var(--muted);
      font-weight: 700;
    }

    .legend-dot {
      display: inline-block;
      width: 10px;
      height: 10px;
      margin-right: 5px;
      border-radius: 50%;
      background: #176122;
    }

    .legend-dot.missing {
      background: #b42318;
    }

    .status-pill {
      display: inline-block;
      border-radius: 999px;
      padding: 3px 8px;
      font-size: 12px;
      font-weight: 800;
      background: #f8d7da;
      color: #8a1f17;
    }

    .status-pill.visited {
      background: #d1fadf;
      color: #05603a;
    }

    .status-pill.complete {
      background: #d1fadf;
      color: #05603a;
    }

    .status-pill.excluded {
      background: #eef2f6;
      color: #344054;
    }

    @media (max-width: 760px) {
      body {
        background: var(--page);
      }

      main {
        width: min(100% - 12px, 960px);
        padding: 12px 0 18px;
      }

      .topbar,
      .actions,
      .table-toolbar {
        align-items: stretch;
        flex-direction: column;
      }

      .filter-row {
        align-items: stretch;
        flex-direction: column;
      }

      .filter-row label {
        min-width: 0;
      }

      .topbar {
        gap: 10px;
        margin-bottom: 12px;
      }

      h1 {
        font-size: 30px;
        line-height: 1.04;
      }

      .sheet-link,
      button,
      .tab-button {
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

      input,
      select,
      textarea {
        min-height: 48px;
        font-size: 16px;
      }

      .capture-button {
        min-height: 58px;
      }

      .summary h2,
      .table-toolbar h2 {
        font-size: 17px;
      }

      .tabs {
        flex-direction: column;
        margin-top: 12px;
      }

      .summary-grid {
        grid-template-columns: 1fr;
        padding: 12px;
      }

      .table-panel {
        margin-top: 12px;
      }

      .table-toolbar {
        padding: 12px;
      }

      .table-wrap {
        border-top: 1px solid var(--line);
      }

      table {
        min-width: 680px;
        font-size: 13px;
      }

      th,
      td {
        min-width: 104px;
        padding: 4px;
      }

      th:first-child,
      td:first-child {
        position: sticky;
        left: 0;
        z-index: 2;
      }

      td:first-child {
        background: inherit;
      }

      th:first-child {
        z-index: 3;
      }

      .table-input,
      .table-select,
      .duration-cell {
        min-height: 34px;
        font-size: 16px;
      }

      .table-input,
      .table-select {
        padding: 4px 2px;
      }
    }

    @media (max-width: 420px) {
      h1 {
        font-size: 25px;
      }

      form,
      .summary {
        padding: 12px;
      }

      .grid {
        gap: 12px;
      }

      textarea {
        min-height: 92px;
      }

      table {
        min-width: 620px;
      }

      th,
      td {
        min-width: 96px;
      }

      th:nth-child(6),
      td:nth-child(6) {
        min-width: 132px;
      }
    }
    .save-progress { margin-top: 12px; padding: 12px; border: 1px solid var(--accent-line); border-radius: 6px; background: var(--accent-soft); }
    .save-progress[hidden] { display: none; }
    .save-progress progress { width: 100%; height: 8px; accent-color: var(--accent); display: block; margin: 8px 0; }
    .save-progress p { margin: 0; font-size: 13px; line-height: 1.5; }
    .save-progress button { min-height: 40px; margin-top: 8px; font-size: 13px; box-shadow: none; }
    /* Corporate theme and touch-friendly workspace. */
    :root {
      --ink: #173c2d; --muted: #627468; --line: #dce6dc;
      --field: #fafcf9; --page: #f3f7f2; --accent: #18543c;
      --accent-dark: #103e2e; --accent-soft: #e8f3df; --accent-line: #bfd5b4;
      --gold: #d8b65b; --shadow: 0 4px 18px rgba(16,62,46,.05);
      --shadow-soft: 0 2px 8px rgba(16,62,46,.04);
    }
    body { background: var(--page); }
    main { width: min(1280px, calc(100% - 48px)); padding-top: 24px; }
    .topbar { background: var(--accent-dark); color: white; padding: 24px;
      border-bottom: 4px solid var(--gold); align-items: center; gap: 24px; }
    .brand { display: flex; align-items: center; gap: 16px; min-width: 0; }
    .brand > div { min-width: 0; }
    .app-icon { width: 64px; height: 64px; flex-shrink: 0; border-radius: 8px; }
    h1 { font-size: 28px; line-height: 1.2; overflow-wrap: anywhere; }
    .eyebrow { color: var(--gold); letter-spacing: 0; font-size: 11px; }
    .subtitle { color: #d3e4d0; font-weight: 400; font-size: 13px; line-height: 1.5; }
    .header-actions { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; flex-shrink: 0; }
    .sheet-link { border-radius: 6px; background: transparent; color: white; border-color: #60806e; box-shadow: none; font-size: 13px; }
    #installAppButton { background: var(--gold); color: #173c2d; box-shadow: none; font-size: 13px; }
    #installAppButton[hidden], #offlineNotice[hidden] { display: none; }
    #offlineNotice { margin: 0 0 16px; padding: 12px 16px; background: #fff4cf;
      border-left: 4px solid #aa852a; color: #624a12; font-size: 14px; line-height: 1.5; }
    .panel { border-radius: 8px; box-shadow: var(--shadow); }
    form { border-top: 3px solid var(--accent); }
    .summary { border-top: 3px solid var(--gold); }
    input, select, textarea, button, .duration-box { border-radius: 6px; }
    label { color: #486050; font-weight: 600; }
    label:has(> .required-mark) { gap: 6px; }
    .required-mark { display: inline; }
    .capture-button { min-height: 54px; font-size: 16px; box-shadow: none; }
    .capture-button.secondary { background: var(--accent-soft); border-color: var(--accent-line); }
    .capture-button.secondary:not(:disabled) { background: var(--gold); border-color: #b99945; }
    button:disabled { opacity: .48; transform: none; box-shadow: none; }
    button:focus-visible, a:focus-visible { outline: 3px solid var(--gold); outline-offset: 3px; }
    button:hover { transform: none; }
    .duration-box { color: #735b20; background: #fff9e8; border-color: #e8dbb3; font-variant-numeric: tabular-nums; }
    .status { border-radius: 6px; overflow-wrap: anywhere; line-height: 1.5; }
    .tabs { background: transparent; border: 0; border-bottom: 1px solid var(--line);
      border-radius: 0; padding: 0; gap: 4px; box-shadow: none; }
    .tab-button { border-radius: 6px 6px 0 0; padding: 12px 18px; border-bottom: 3px solid transparent; font-size: 14px; }
    .tab-button.active { background: var(--accent-dark); border-bottom-color: var(--gold); }
    .tab-button:not(.active):hover { background: #e3eedc; color: var(--accent-dark); box-shadow: none; }
    .table-panel { border-radius: 0; box-shadow: none; }
    .table-toolbar { background: white; padding: 20px; flex-wrap: wrap; }
    .table-toolbar h2 { font-size: 19px; }
    .table-wrap { max-height: 65vh; overscroll-behavior-x: contain; }
    th { background: var(--accent-dark); border-bottom: 2px solid var(--gold); padding: 13px 12px; font-size: 12px; }
    td { padding: 9px 12px; font-variant-numeric: tabular-nums; }
    tbody tr:nth-child(even) td { background: #f5f9f2; }
    tbody tr:hover td { background: #e9f3e0; }
    .table-input:focus, .table-select:focus { box-shadow: 0 0 0 2px var(--accent); }
    .summary-grid { background: white; gap: 0; }
    .metric { border: 0; border-right: 1px solid var(--line); border-radius: 0; box-shadow: none; padding: 10px 20px; }
    .metric:last-child { border-right: 0; }
    .metric strong { color: var(--accent-dark); font-size: 30px; margin-top: 10px; font-variant-numeric: tabular-nums; }
    .metric:nth-child(2) strong { color: #86651a; }
    .metric span { font-size: 11px; line-height: 1.5; }
    .chart-bar { height: 20px; border: 0; border-radius: 4px; background: #e3eddd; }
    .chart-visited { background: var(--accent); }
    #summaryTabPanel .chart-bar { background: #f1dfac; }
    #summaryTabPanel .legend-dot.missing { background: #c29d43; }
    .chart-undertime { background: #ad7040; }
    #timeSheetTabPanel .legend-dot.missing { background: #ad7040; }
    .status-pill { border-radius: 4px; line-height: 1.5; white-space: normal; }
    .status-pill.visited, .status-pill.complete { background: #e4f0d9; color: #275634; }
    @media (max-width: 760px) {
      main { width: calc(100% - 24px); padding-top: max(12px, env(safe-area-inset-top)); padding-bottom: max(24px, env(safe-area-inset-bottom)); }
      .topbar { padding: 18px 16px; align-items: stretch; gap: 16px; }
      .brand { gap: 12px; align-items: flex-start; }
      .app-icon { width: 48px; height: 48px; }
      h1 { font-size: 22px; line-height: 1.25; }
      .subtitle { font-size: 12px; }
      .header-actions { display: grid; grid-template-columns: repeat(auto-fit, minmax(135px, 1fr)); }
      .sheet-link, #installAppButton { min-height: 44px; width: 100%; padding: 8px 12px; }
      .grid { grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px; }
      .grid > label:nth-child(2) { grid-column: 2; }
      .tabs { flex-direction: row; gap: 0; }
      .tab-button { width: auto; flex: 1; padding: 10px 6px; font-size: 12px; min-height: 52px; }
      .filter-row { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); }
      .filter-row label { min-width: 0; }
      .filter-row button { grid-column: 1 / -1; }
      .summary-grid { grid-template-columns: repeat(3, minmax(0, 1fr)); padding: 12px 4px; }
      .metric { padding: 6px 10px; }
      .metric strong { font-size: 23px; line-height: 1.25; overflow-wrap: anywhere; }
      .metric span { font-size: 10px; }
      th, td { padding: 9px 8px; }
      td:first-child { background: white; }
      tbody tr:nth-child(even) td:first-child { background: #f5f9f2; }
      .table-toolbar { padding: 16px; }
    }
    @media (prefers-reduced-motion: reduce) { * { transition: none !important; } }
  </style>
</head>
<body>
  <main>
    <div class="topbar">
      <div class="brand">
        <img class="app-icon" src="/app-icon-192.png?v=3" width="64" height="64" alt="PG Visits">
        <div>
        <p class="eyebrow">Retail Operations</p>
        <h1>PG Daily Itinerary Store Visits</h1>
        <p class="subtitle">Track store coverage, visit times, and monthly itinerary completion.</p>
        </div>
      </div>
      <div class="header-actions">
        <button id="installAppButton" type="button" hidden>Install App</button>
      <a class="sheet-link" href="https://docs.google.com/spreadsheets/d/${escapeHtml(SPREADSHEET_ID)}/edit?gid=0#gid=0" target="_blank" rel="noreferrer">Open Google Sheet</a>
      </div>
    </div>
    <div id="offlineNotice" role="status" hidden>You are offline. Connect to the internet to load your records and save visits. Unsaved changes have not been sent to Google Sheets.</div>

    <section class="shell">
      <form class="panel" id="visitForm">
        <div class="grid">
          <label>
            <span>Date <span class="required-mark">*</span></span>
            <input id="date" name="date" type="date" value="${today}" required>
          </label>

          <label>
            <span>Store <span class="required-mark">*</span></span>
            <select id="store" name="store" required>
              <option value="">Loading stores...</option>
            </select>
          </label>

          <label>
            <span>Time In <span class="required-mark">*</span></span>
            <button id="timeInButton" class="capture-button" type="button">Time In</button>
          </label>

          <label>
            <span>Time Out <span class="required-mark">*</span></span>
            <button id="timeOutButton" class="capture-button secondary" type="button" disabled>Time Out</button>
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

        <div class="actions compact-actions">
          <div class="status" id="status" role="status" aria-live="polite"></div>
        </div>
        <div id="timeOutSaveProgress" class="save-progress" hidden>
          <p id="timeOutSaveLabel" role="status" aria-live="polite"></p>
          <progress id="timeOutProgressBar" aria-label="Time Out save progress"></progress>
          <p id="timeOutSaveDetail"></p>
          <button id="retryTimeOutButton" type="button" hidden>Retry Save</button>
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

    <div class="tabs" role="tablist" aria-label="Workbook views">
      <button id="dailyTabButton" class="tab-button active" type="button" role="tab" aria-selected="true" aria-controls="dailyTabPanel">Daily Sheet</button>
      <button id="summaryTabButton" class="tab-button" type="button" role="tab" aria-selected="false" aria-controls="summaryTabPanel">Itinerary Summary</button>
      <button id="timeSheetTabButton" class="tab-button" type="button" role="tab" aria-selected="false" aria-controls="timeSheetTabPanel">Time Sheet</button>
    </div>

    <section id="dailyTabPanel" class="panel table-panel tab-panel" role="tabpanel">
      <div class="table-toolbar">
        <h2>Daily Sheet</h2>
        <div class="filter-row">
          <label>
            Filter Date
            <input id="dailyDateFilter" type="date">
          </label>
          <label>
            Filter Store
            <select id="dailyStoreFilter">
              <option value="">All stores</option>
            </select>
          </label>
          <label>
            Search Store
            <input id="dailyStoreSearch" type="search" placeholder="Type store keywords" autocomplete="off">
          </label>
          <button id="clearDailyFiltersButton" class="clear-filter-button" type="button">Clear</button>
        </div>
        <div class="status" id="tableStatus" role="status" aria-live="polite"></div>
      </div>
      <div class="table-wrap">
        <table id="dailyTable" aria-label="Daily Sheet editable table">
          <thead>
            <tr>
              <th>Date</th>
              <th>Store</th>
              <th>Time_In</th>
              <th>Time_Out</th>
              <th>Duration</th>
              <th>Note</th>
            </tr>
          </thead>
          <tbody id="dailyTableBody">
            <tr><td colspan="6">Loading Daily Sheet...</td></tr>
          </tbody>
        </table>
      </div>
    </section>

    <section id="summaryTabPanel" class="panel table-panel tab-panel" role="tabpanel" hidden>
      <div class="table-toolbar">
        <h2>Itinerary Summary</h2>
        <div class="filter-row">
          <label>
            Review Month
            <input id="summaryMonthFilter" type="month">
          </label>
        </div>
        <div class="status" id="summaryStatus" role="status" aria-live="polite"></div>
      </div>
      <div class="summary-grid">
        <div class="metric"><span>Month</span><strong id="summaryMonth">-</strong></div>
        <div class="metric"><span>Visited</span><strong id="summaryVisited">0</strong></div>
        <div class="metric"><span>Not Visited</span><strong id="summaryNotVisited">0</strong></div>
      </div>
      <div class="chart-box">
        <div id="summaryChartBar" class="chart-bar" style="--visited-width: 0%">
          <div class="chart-visited"></div>
          <div></div>
        </div>
        <div class="chart-legend">
          <span><span class="legend-dot"></span>Visited</span>
          <span><span class="legend-dot missing"></span>Not Visited</span>
        </div>
      </div>
      <div class="table-wrap">
        <table aria-label="Itinerary Summary table">
          <thead>
            <tr>
              <th>Store</th>
              <th>Status</th>
              <th>Visit Count</th>
              <th>Last Visit</th>
            </tr>
          </thead>
          <tbody id="summaryTableBody">
            <tr><td colspan="4">Loading Itinerary Summary...</td></tr>
          </tbody>
        </table>
      </div>
    </section>

    <section id="timeSheetTabPanel" class="panel table-panel tab-panel" role="tabpanel" hidden>
      <div class="table-toolbar">
        <h2>Time Sheet</h2>
        <div class="filter-row">
          <label>
            Start Date
            <input id="timeSheetStartFilter" type="date">
          </label>
          <label>
            End Date
            <input id="timeSheetEndFilter" type="date">
          </label>
          <button id="clearTimeSheetFiltersButton" class="clear-filter-button" type="button">Current Month</button>
        </div>
        <div class="status" id="timeSheetStatus" role="status" aria-live="polite"></div>
      </div>
      <div class="summary-grid">
        <div class="metric"><span>Total Dates</span><strong id="timeSheetTotalDates">0</strong></div>
        <div class="metric"><span>Undertime Dates</span><strong id="timeSheetUndertimeDates">0</strong></div>
        <div class="metric"><span>Total Lacking</span><strong id="timeSheetTotalLacking">0m</strong></div>
      </div>
      <div class="chart-box">
        <div id="timeSheetChartBar" class="chart-bar" style="--undertime-width: 0%">
          <div class="chart-undertime"></div>
          <div></div>
        </div>
        <div class="chart-legend">
          <span><span class="legend-dot missing"></span>Undertime</span>
          <span><span class="legend-dot"></span>Complete</span>
        </div>
      </div>
      <div class="table-wrap">
        <table aria-label="Time Sheet table">
          <thead>
            <tr>
              <th>Date</th>
              <th>Time In</th>
              <th>Time Out</th>
              <th>Duration</th>
              <th>Remarks</th>
            </tr>
          </thead>
          <tbody id="timeSheetTableBody">
            <tr><td colspan="5">Loading Time Sheet...</td></tr>
          </tbody>
        </table>
      </div>
    </section>
  </main>

  <script>
    const form = document.getElementById("visitForm");
    const dateInput = document.getElementById("date");
    const storeInput = document.getElementById("store");
    const timeInButton = document.getElementById("timeInButton");
    const timeOutButton = document.getElementById("timeOutButton");
    const noteInput = document.getElementById("note");
    const durationOutput = document.getElementById("duration");
    const statusOutput = document.getElementById("status");
    const tableStatusOutput = document.getElementById("tableStatus");
    const summaryStatusOutput = document.getElementById("summaryStatus");
    const dailyTableBody = document.getElementById("dailyTableBody");
    const summaryTableBody = document.getElementById("summaryTableBody");
    const timeSheetTableBody = document.getElementById("timeSheetTableBody");
    const dailyTabButton = document.getElementById("dailyTabButton");
    const summaryTabButton = document.getElementById("summaryTabButton");
    const timeSheetTabButton = document.getElementById("timeSheetTabButton");
    const dailyTabPanel = document.getElementById("dailyTabPanel");
    const summaryTabPanel = document.getElementById("summaryTabPanel");
    const timeSheetTabPanel = document.getElementById("timeSheetTabPanel");
    const dailyDateFilter = document.getElementById("dailyDateFilter");
    const dailyStoreFilter = document.getElementById("dailyStoreFilter");
    const dailyStoreSearch = document.getElementById("dailyStoreSearch");
    const clearDailyFiltersButton = document.getElementById("clearDailyFiltersButton");
    const summaryMonthFilter = document.getElementById("summaryMonthFilter");
    const timeSheetStartFilter = document.getElementById("timeSheetStartFilter");
    const timeSheetEndFilter = document.getElementById("timeSheetEndFilter");
    const clearTimeSheetFiltersButton = document.getElementById("clearTimeSheetFiltersButton");
    const timeSheetStatusOutput = document.getElementById("timeSheetStatus");
    let currentEntry = null;
    const pendingTimeOutKey = "pg-pending-time-out-v1";
    let pendingTimeOut = null;
    let timeOutSaving = false;
    let timeOutRetryTimer = null;
    let timeOutAttempts = 0;
    let timeOutRetryBlocked = false;
    try { pendingTimeOut = JSON.parse(localStorage.getItem(pendingTimeOutKey) || "null"); } catch (_) {}
    let dailyRows = [];
    let storeOptions = [];
    let tableSaveTimer = null;
    let noteSaveTimer = null;

    function localDateValue() {
      const now = new Date();
      const offset = now.getTimezoneOffset();
      return new Date(now.getTime() - offset * 60000).toISOString().slice(0, 10);
    }

    function currentMonthValue() {
      return localDateValue().slice(0, 7);
    }

    function currentMonthStartValue() {
      return currentMonthValue() + "-01";
    }

    function currentMonthEndValue() {
      const [year, month] = currentMonthValue().split("-").map(Number);
      const end = new Date(year, month, 0);
      return [
        end.getFullYear(),
        String(end.getMonth() + 1).padStart(2, "0"),
        String(end.getDate()).padStart(2, "0")
      ].join("-");
    }

    function localTimeValue() {
      const now = new Date();
      return String(now.getHours()).padStart(2, "0") + ":" + String(now.getMinutes()).padStart(2, "0");
    }

    function setAutomaticDate() {
      dateInput.value = localDateValue();
    }

    function setStatus(message, type = "") {
      statusOutput.textContent = message;
      statusOutput.className = "status" + (type ? " " + type : "");
    }

    function setTableStatus(message, type = "") {
      tableStatusOutput.textContent = message;
      tableStatusOutput.className = "status" + (type ? " " + type : "");
    }

    function setSummaryStatus(message, type = "") {
      summaryStatusOutput.textContent = message;
      summaryStatusOutput.className = "status" + (type ? " " + type : "");
    }

    function setTimeSheetStatus(message, type = "") {
      timeSheetStatusOutput.textContent = message;
      timeSheetStatusOutput.className = "status" + (type ? " " + type : "");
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
      const timeIn = currentEntry ? currentEntry.timeIn : "";
      const timeOut = currentEntry ? currentEntry.timeOut : "";
      const duration = durationBetween(timeIn, timeOut);
      durationOutput.textContent = duration;
      document.getElementById("previewDate").textContent = currentEntry ? currentEntry.date : dateInput.value || "-";
      document.getElementById("previewStore").textContent = currentEntry ? currentEntry.store : storeInput.value || "-";
      document.getElementById("previewTime").textContent =
        timeIn && timeOut ? timeIn + " - " + timeOut : timeIn ? timeIn + " - pending" : "-";
      document.getElementById("previewDuration").textContent = duration;
      document.getElementById("previewNote").textContent = currentEntry ? currentEntry.note || "-" : noteInput.value || "-";
    }

    function setPunchState(hasOpenEntry) {
      if (pendingTimeOut) {
        timeInButton.disabled = true;
        timeOutButton.disabled = true;
        dateInput.disabled = true;
        storeInput.disabled = true;
        noteInput.disabled = true;
        return;
      }
      noteInput.disabled = false;
      timeInButton.disabled = hasOpenEntry;
      timeOutButton.disabled = !hasOpenEntry;
      dateInput.disabled = hasOpenEntry;
      storeInput.disabled = hasOpenEntry;
    }

    function matchesDailyFilters(row) {
      const dateFilter = dailyDateFilter.value;
      const storeFilter = dailyStoreFilter.value;
      const storeSearch = dailyStoreSearch.value.trim().toLowerCase();
      const hasSearchFilter = Boolean(dateFilter || storeFilter || storeSearch);

      if (dateFilter && row.date !== dateFilter) return false;
      if (storeFilter && row.store !== storeFilter) return false;
      if (storeSearch && !String(row.store || "").toLowerCase().includes(storeSearch)) return false;
      if (!hasSearchFilter && String(row.date || "").slice(0, 7) !== currentMonthValue()) return false;

      return true;
    }

    function renderDailyTable() {
      const baseRows = dailyRows
        .map((row, index) => ({ row, index }))
        .filter(({ row }) => matchesDailyFilters(row));
      const rows = baseRows;

      if (!rows.length) {
        const message = dailyDateFilter.value || dailyStoreFilter.value || dailyStoreSearch.value.trim()
          ? "No rows match the current filters."
          : "No Daily Sheet rows found for the current month.";
        dailyTableBody.innerHTML = '<tr><td colspan="6">' + message + '</td></tr>';
        return;
      }

      dailyTableBody.innerHTML = "";

      rows.forEach(({ row, index }) => {
        const isPending = Boolean(
          currentEntry &&
          Number(row.rowNumber) === Number(currentEntry.rowNumber) &&
          (!row.timeOut || pendingTimeOut)
        );
        const tr = document.createElement("tr");
        const editableIndex = isPending ? index : index;
        const dateCell = document.createElement("td");
        const dateControl = document.createElement("input");
        dateControl.className = "table-input";
        dateControl.type = "date";
        dateControl.value = row.date || "";
        dateControl.disabled = isPending;
        dateControl.dataset.rowIndex = editableIndex;
        dateControl.dataset.field = "date";
        dateCell.appendChild(dateControl);
        tr.appendChild(dateCell);

        const storeCell = document.createElement("td");
        const storeControl = document.createElement("select");
        storeControl.className = "table-select";
        storeControl.disabled = isPending;
        storeControl.dataset.rowIndex = editableIndex;
        storeControl.dataset.field = "store";
        appendStoreOptions(storeControl, row.store || "");
        storeCell.appendChild(storeControl);
        tr.appendChild(storeCell);

        for (const field of ["timeIn", "timeOut"]) {
          const timeCell = document.createElement("td");
          const timeControl = document.createElement("input");
          timeControl.className = "table-input";
          timeControl.type = "time";
          timeControl.value = row[field] || "";
          timeControl.disabled = isPending;
          timeControl.dataset.rowIndex = editableIndex;
          timeControl.dataset.field = field;
          timeCell.appendChild(timeControl);
          tr.appendChild(timeCell);
        }

        const durationCell = document.createElement("td");
        const durationText = document.createElement("span");
        durationText.className = "duration-cell";
        durationText.textContent = durationBetween(row.timeIn, row.timeOut);
        durationCell.appendChild(durationText);
        tr.appendChild(durationCell);

        const noteCell = document.createElement("td");
        const noteControl = document.createElement("input");
        noteControl.className = "table-input";
        noteControl.type = "text";
        noteControl.value = row.note || "";
        noteControl.disabled = Boolean(pendingTimeOut && Number(row.rowNumber) === Number(pendingTimeOut.visit.rowNumber));
        noteControl.dataset.rowIndex = editableIndex;
        noteControl.dataset.field = "note";
        if (isPending) {
          noteControl.dataset.pendingNote = "true";
        }
        noteCell.appendChild(noteControl);
        tr.appendChild(noteCell);

        dailyTableBody.appendChild(tr);
      });
    }

    function appendStoreOptions(select, selectedStore) {
      const blankOption = document.createElement("option");
      blankOption.value = "";
      blankOption.textContent = "Select store";
      select.appendChild(blankOption);

      const options = storeOptions.slice();

      if (selectedStore && !options.includes(selectedStore)) {
        options.push(selectedStore);
      }

      for (const store of options) {
        const option = document.createElement("option");
        option.value = store;
        option.textContent = store;
        option.selected = store === selectedStore;
        select.appendChild(option);
      }
    }

    function getEditedTableRows() {
      return dailyRows
        .map((row) => ({
          date: row.date || "",
          store: row.store || "",
          timeIn: row.timeIn || "",
          timeOut: row.timeOut || "",
          duration: durationBetween(row.timeIn, row.timeOut),
          note: row.note || ""
        }))
        .filter((row) => row.date || row.store || row.timeIn || row.timeOut || row.note);
    }

    function queueTableAutoSave(rowIndex) {
      clearTimeout(tableSaveTimer);
      setTableStatus("Auto-saving...");
      tableSaveTimer = setTimeout(() => saveTableChanges(rowIndex), 2000);
    }

    function queueOpenNoteSave() {
      if (!currentEntry || !currentEntry.rowNumber || pendingTimeOut) return;

      clearTimeout(noteSaveTimer);
      setStatus("Saving note...");
      noteSaveTimer = setTimeout(saveOpenVisitNote, 2000);
    }

    async function saveOpenVisitNote() {
      if (!currentEntry || !currentEntry.rowNumber || pendingTimeOut) return;

      try {
        const response = await fetch("/api/visits/note", {
          method: "PATCH",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            rowNumber: currentEntry.rowNumber,
            note: currentEntry.note || ""
          })
        });
        const data = await response.json();

        if (!response.ok) throw new Error(data.message || "Unable to save note.");

        if (pendingTimeOut || !currentEntry) return;
        currentEntry.note = data.visit.note || "";
        setStatus("Note saved.", "success");
      } catch (error) {
        setStatus(error.message, "error");
      }
    }

    async function saveTableChanges(rowIndex) {
      const row = dailyRows[rowIndex];

      if (!row || !row.rowNumber) {
        setTableStatus("Unable to auto-save this row. Reload the page and try again.", "error");
        return;
      }

      try {
        const response = await fetch("/api/daily/row", {
          method: "PATCH",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            rowNumber: row.rowNumber,
            row
          })
        });
        const data = await response.json();

        if (!response.ok) throw new Error(data.message || "Unable to save table changes.");

        dailyRows[rowIndex] = data.row;
        setTableStatus("Auto-saved.", "success");
      } catch (error) {
        setTableStatus(error.message, "error");
      }
    }

    async function loadDailyRows() {
      try {
        const response = await fetch("/api/daily");
        const data = await response.json();

        if (!response.ok) throw new Error(data.message || "Unable to load Daily Sheet.");

        dailyRows = data.rows || [];
        renderDailyTable();
      } catch (error) {
        dailyTableBody.innerHTML = '<tr><td colspan="6">' + error.message + '</td></tr>';
      }
    }

    async function restoreActiveVisit() {
      if (pendingTimeOut) {
        currentEntry = pendingTimeOut.visit;
        dateInput.value = currentEntry.date;
        storeInput.value = currentEntry.store;
        noteInput.value = pendingTimeOut.note;
        setPunchState(true);
        refreshPreview();
        sendPendingTimeOut();
        return;
      }
      try {
        const response = await fetch("/api/visits/active");
        const data = await response.json();

        if (!response.ok) throw new Error(data.message || "Unable to check active visit.");

        currentEntry = data.visit || null;

        if (currentEntry) {
          dateInput.value = currentEntry.date || localDateValue();
          noteInput.value = currentEntry.note || "";
          if (currentEntry.store) {
            storeInput.value = currentEntry.store;
          }
          setPunchState(true);
          setStatus("Active Time In restored. Press Time Out when this store visit is complete.", "success");
        } else {
          setPunchState(false);
        }

        renderDailyTable();
        refreshPreview();
      } catch (error) {
        setStatus(error.message, "error");
      }
    }

    async function refreshItinerarySummary() {
      try {
        const response = await fetch("/api/summary/rebuild", {
          method: "POST",
          headers: { "Content-Type": "application/json" }
        });
        const data = await response.json();

        if (!response.ok) throw new Error(data.message || "Unable to refresh Itinerary Summary.");

        setTableStatus("Itinerary Summary refreshed.", "success");
        await loadSummary();
      } catch (error) {
        setTableStatus(error.message, "error");
        setSummaryStatus(error.message, "error");
      }
    }

    async function loadSummary() {
      try {
        const monthQuery = summaryMonthFilter.value
          ? "?month=" + encodeURIComponent(summaryMonthFilter.value)
          : "";
        const response = await fetch("/api/summary" + monthQuery);
        const data = await response.json();

        if (!response.ok) throw new Error(data.message || "Unable to load Itinerary Summary.");

        renderSummary(data.summary);
        setSummaryStatus("Updated.", "success");
      } catch (error) {
        setSummaryStatus(error.message, "error");
        summaryTableBody.innerHTML = '<tr><td colspan="4">' + error.message + '</td></tr>';
      }
    }

    function renderSummary(summary) {
      const total = summary.totalStores || 0;
      const visited = summary.visitedCount || 0;
      const visitedWidth = total ? Math.round((visited / total) * 100) : 0;
      document.getElementById("summaryMonth").textContent = summary.monthLabel || "-";
      document.getElementById("summaryVisited").textContent = String(visited);
      document.getElementById("summaryNotVisited").textContent = String(summary.notVisitedCount || 0);
      document.getElementById("summaryChartBar").style.setProperty("--visited-width", visitedWidth + "%");
      summaryTableBody.innerHTML = "";

      if (!summary.stores || !summary.stores.length) {
        summaryTableBody.innerHTML = '<tr><td colspan="4">No stores found in StoreList.</td></tr>';
        return;
      }

      for (const store of summary.stores) {
        const tr = document.createElement("tr");
        const statusClass = store.status === "Visited" ? "visited" : "";
        tr.innerHTML =
          "<td>" + escapeForHtml(store.store) + "</td>" +
          '<td><span class="status-pill ' + statusClass + '">' + escapeForHtml(store.status) + "</span></td>" +
          "<td>" + escapeForHtml(store.visitCount) + "</td>" +
          "<td>" + escapeForHtml(store.lastVisit || "-") + "</td>";
        summaryTableBody.appendChild(tr);
      }
    }

    async function loadTimeSheet() {
      try {
        setTimeSheetStatus("Loading...");
        const params = new URLSearchParams();
        if (timeSheetStartFilter.value) params.set("start", timeSheetStartFilter.value);
        if (timeSheetEndFilter.value) params.set("end", timeSheetEndFilter.value);
        const query = params.toString() ? "?" + params.toString() : "";
        const response = await fetch("/api/timesheet" + query);
        const data = await response.json();

        if (!response.ok) throw new Error(data.message || "Unable to load Time Sheet.");

        renderTimeSheet(data);
        setTimeSheetStatus("Updated.", "success");
      } catch (error) {
        setTimeSheetStatus(error.message, "error");
        timeSheetTableBody.innerHTML = '<tr><td colspan="5">' + escapeForHtml(error.message) + '</td></tr>';
      }
    }

    function renderTimeSheet(data) {
      const totalDates = data.totalDates || 0;
      const undertimeDates = data.undertimeDates || 0;
      const undertimeWidth = totalDates ? Math.round((undertimeDates / totalDates) * 100) : 0;
      document.getElementById("timeSheetTotalDates").textContent = String(totalDates);
      document.getElementById("timeSheetUndertimeDates").textContent = String(undertimeDates);
      document.getElementById("timeSheetTotalLacking").textContent = data.totalLackingText || "0m";
      document.getElementById("timeSheetChartBar").style.setProperty("--undertime-width", undertimeWidth + "%");
      timeSheetTableBody.innerHTML = "";

      if (!data.records || !data.records.length) {
        timeSheetTableBody.innerHTML = '<tr><td colspan="5">No Time Sheet rows found for the selected period.</td></tr>';
        return;
      }

      for (const record of data.records) {
        const tr = document.createElement("tr");
        const isComplete = record.lackingMinutes === 0;
        const remarkClass = record.isExcluded ? "excluded" : isComplete ? "complete" : "";
        tr.innerHTML =
          "<td>" + escapeForHtml(record.date) + "</td>" +
          "<td>" + escapeForHtml(record.timeIn || "-") + "</td>" +
          "<td>" + escapeForHtml(record.timeOut || "-") + "</td>" +
          "<td>" + escapeForHtml(record.duration || "-") + "</td>" +
          '<td><span class="status-pill ' + remarkClass + '">' + escapeForHtml(record.remarks) + "</span></td>";
        timeSheetTableBody.appendChild(tr);
      }
    }

    function escapeForHtml(value) {
      return String(value ?? "")
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll('"', "&quot;")
        .replaceAll("'", "&#039;");
    }

    function setActiveTab(tabName) {
      const showSummary = tabName === "summary";
      const showTimeSheet = tabName === "timesheet";
      const showDaily = !showSummary && !showTimeSheet;
      dailyTabButton.classList.toggle("active", showDaily);
      summaryTabButton.classList.toggle("active", showSummary);
      timeSheetTabButton.classList.toggle("active", showTimeSheet);
      dailyTabButton.setAttribute("aria-selected", String(showDaily));
      summaryTabButton.setAttribute("aria-selected", String(showSummary));
      timeSheetTabButton.setAttribute("aria-selected", String(showTimeSheet));
      dailyTabPanel.hidden = !showDaily;
      summaryTabPanel.hidden = !showSummary;
      timeSheetTabPanel.hidden = !showTimeSheet;

      if (showSummary) {
        loadSummary();
      }

      if (showTimeSheet) {
        loadTimeSheet();
      }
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

        storeOptions = data.stores;
        dailyStoreFilter.innerHTML = '<option value="">All stores</option>';

        for (const store of data.stores) {
          const option = document.createElement("option");
          option.value = store;
          option.textContent = store;
          storeInput.appendChild(option);

          const filterOption = document.createElement("option");
          filterOption.value = store;
          filterOption.textContent = store;
          dailyStoreFilter.appendChild(filterOption);
        }

        renderDailyTable();
      } catch (error) {
        storeInput.innerHTML = '<option value="">Store list unavailable</option>';
        setStatus(error.message, "error");
      }
    }

    noteInput.addEventListener("input", () => {
      if (currentEntry) {
        currentEntry.note = noteInput.value;
        const rowIndex = dailyRows.findIndex(
          (row) => Number(row.rowNumber) === Number(currentEntry.rowNumber)
        );

        if (rowIndex !== -1) {
          dailyRows[rowIndex].note = currentEntry.note;
        }

        queueOpenNoteSave();
        renderDailyTable();
      }

      refreshPreview();
    });

    form.addEventListener("submit", (event) => {
      event.preventDefault();
    });

    timeInButton.addEventListener("click", async () => {
      if (!dateInput.value || !storeInput.value) {
        setStatus("Select a date and store before Time In.", "error");
        return;
      }

      const startedAt = localTimeValue();

      timeInButton.disabled = true;
      setStatus("Saving Time In...");

      try {
        const response = await fetch("/api/visits/start", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            date: dateInput.value,
            store: storeInput.value,
            timeIn: startedAt,
            note: noteInput.value.trim()
          })
        });
        const data = await response.json();

        if (!response.ok) throw new Error(data.message || "Unable to save Time In.");

        currentEntry = data.visit;
        setPunchState(true);
        setStatus(
          data.alreadyOpen
            ? "Active Time In restored. Press Time Out when this store visit is complete."
            : "Time In saved. Press Time Out when this store visit is complete.",
          "success"
        );
        await loadDailyRows();
        renderDailyTable();
        refreshPreview();
      } catch (error) {
        setStatus(error.message, "error");
        setPunchState(false);
      }
    });

    function showTimeOutProgress(label, detail, busy) {
      document.getElementById("timeOutSaveProgress").hidden = false;
      document.getElementById("timeOutSaveLabel").textContent = label;
      document.getElementById("timeOutSaveDetail").textContent = detail;
      const bar = document.getElementById("timeOutProgressBar");
      if (busy) bar.removeAttribute("value");
      else { bar.max = 1; bar.value = pendingTimeOut ? 0 : 1; }
      document.getElementById("retryTimeOutButton").hidden = !pendingTimeOut || busy;
    }

    async function sendPendingTimeOut() {
      if (!pendingTimeOut || timeOutSaving) return;
      clearTimeout(timeOutRetryTimer);
      setPunchState(true);
      if (!navigator.onLine) {
        showTimeOutProgress("Waiting for internet", "Time Out " + pendingTimeOut.timeOut + " is kept on this device. It will retry when connected.", false);
        return;
      }
      timeOutSaving = true;
      timeOutAttempts += 1;
      showTimeOutProgress("Saving Time Out...", "Recorded at " + pendingTimeOut.timeOut + ". Waiting for Google Sheets confirmation. Attempt " + timeOutAttempts + ".", true);
      const controller = new AbortController();
      const deadline = setTimeout(() => controller.abort(), 30000);
      try {
        const response = await fetch("/api/visits/end", {
          method: "POST", headers: { "Content-Type": "application/json" },
          signal: controller.signal,
          body: JSON.stringify({
            rowNumber: pendingTimeOut.visit.rowNumber,
            timeOut: pendingTimeOut.timeOut, note: pendingTimeOut.note,
            expectedVisit: { date: pendingTimeOut.visit.date, store: pendingTimeOut.visit.store, timeIn: pendingTimeOut.visit.timeIn }
          })
        });
        const data = await response.json().catch(() => ({}));
        if (!response.ok) {
          const error = new Error(data.message || "Unable to confirm Time Out.");
          error.stopRetry = response.status >= 400 && response.status < 500 && ![408,429].includes(response.status);
          // Google quota errors can be returned by the existing API as HTTP 500 or 403.
          if (/quota|rate.?limit|try again/i.test(error.message)) error.stopRetry = false;
          throw error;
        }
        if (!data.visit || data.visit.timeOut !== pendingTimeOut.timeOut) throw new Error("Save confirmation was incomplete. Retrying safely.");
        localStorage.removeItem(pendingTimeOutKey);
        pendingTimeOut = null;
        timeOutRetryBlocked = false;
        currentEntry = null;
        setPunchState(false);
        setAutomaticDate();
        noteInput.value = "";
        showTimeOutProgress("Time Out saved", "Google Sheets confirmed your visit is complete.", false);
        setStatus("Time Out saved. Visit complete.", "success");
        await loadDailyRows();
        refreshPreview();
      } catch (error) {
        timeOutRetryBlocked = Boolean(error.stopRetry);
        const delay = Math.min(60000, 5000 * Math.pow(2, Math.min(timeOutAttempts - 1, 4)));
        showTimeOutProgress(timeOutRetryBlocked ? "Save needs attention" : "Time Out kept on this device", timeOutRetryBlocked
          ? error.message + " Your pending Time Out has been retained."
          : "Not confirmed yet. Original time: " + pendingTimeOut.timeOut + ". Retrying in " + Math.round(delay / 1000) + " seconds.", false);
        if (!timeOutRetryBlocked) timeOutRetryTimer = setTimeout(sendPendingTimeOut, delay);
      } finally {
        clearTimeout(deadline);
        timeOutSaving = false;
      }
    }

    document.getElementById("retryTimeOutButton").addEventListener("click", () => {
      timeOutRetryBlocked = false;
      sendPendingTimeOut();
    });
    window.addEventListener("online", () => { if (!timeOutRetryBlocked) sendPendingTimeOut(); });
    timeOutButton.addEventListener("click", () => {
      if (!currentEntry || pendingTimeOut) return;
      const pending = { visit: { ...currentEntry }, timeOut: localTimeValue(), note: noteInput.value.trim() };
      try { localStorage.setItem(pendingTimeOutKey, JSON.stringify(pending)); }
      catch (_) { setStatus("Device storage is unavailable. Enable browser storage before Time Out so the time can be kept safely.", "error"); return; }
      clearTimeout(noteSaveTimer);
      pendingTimeOut = pending;
      timeOutAttempts = 0;
      timeOutRetryBlocked = false;
      sendPendingTimeOut();
    });

    dailyTableBody.addEventListener("input", (event) => {
      const control = event.target.closest("[data-row-index]");
      if (!control) return;

      const rowIndex = Number(control.dataset.rowIndex);
      const field = control.dataset.field;

      if (rowIndex < 0 || !dailyRows[rowIndex] || !field) return;

      dailyRows[rowIndex][field] = control.value;

      if (control.dataset.pendingNote === "true" && field === "note") {
        currentEntry.note = control.value;
        noteInput.value = control.value;
        queueOpenNoteSave();
        refreshPreview();
        return;
      }

      if (field === "timeIn" || field === "timeOut") {
        dailyRows[rowIndex].duration = durationBetween(
          dailyRows[rowIndex].timeIn,
          dailyRows[rowIndex].timeOut
        );
        renderDailyTable();
      }

      queueTableAutoSave(rowIndex);
    });

    dailyTableBody.addEventListener("change", (event) => {
      const control = event.target.closest("[data-row-index]");
      if (!control) return;

      const rowIndex = Number(control.dataset.rowIndex);
      const field = control.dataset.field;

      if (rowIndex < 0 || !dailyRows[rowIndex] || !field) return;

      dailyRows[rowIndex][field] = control.value;

      if (control.dataset.pendingNote === "true" && field === "note") {
        currentEntry.note = control.value;
        noteInput.value = control.value;
        queueOpenNoteSave();
        refreshPreview();
        return;
      }

      if (field === "timeIn" || field === "timeOut") {
        dailyRows[rowIndex].duration = durationBetween(
          dailyRows[rowIndex].timeIn,
          dailyRows[rowIndex].timeOut
        );
        renderDailyTable();
      }

      queueTableAutoSave(rowIndex);
    });

    dailyTabButton.addEventListener("click", () => setActiveTab("daily"));
    summaryTabButton.addEventListener("click", () => setActiveTab("summary"));
    timeSheetTabButton.addEventListener("click", () => setActiveTab("timesheet"));
    dailyDateFilter.addEventListener("change", renderDailyTable);
    dailyStoreFilter.addEventListener("change", renderDailyTable);
    dailyStoreSearch.addEventListener("input", renderDailyTable);
    clearDailyFiltersButton.addEventListener("click", () => {
      dailyDateFilter.value = "";
      dailyStoreFilter.value = "";
      dailyStoreSearch.value = "";
      renderDailyTable();
    });
    summaryMonthFilter.addEventListener("change", loadSummary);
    timeSheetStartFilter.addEventListener("change", loadTimeSheet);
    timeSheetEndFilter.addEventListener("change", loadTimeSheet);
    clearTimeSheetFiltersButton.addEventListener("click", () => {
      timeSheetStartFilter.value = currentMonthStartValue();
      timeSheetEndFilter.value = currentMonthEndValue();
      loadTimeSheet();
    });

    const installAppButton = document.getElementById("installAppButton");
    let installPrompt = null;
    window.addEventListener("beforeinstallprompt", event => {
      event.preventDefault();
      installPrompt = event;
      installAppButton.hidden = false;
    });
    installAppButton.addEventListener("click", async () => {
      if (!installPrompt) return;
      try {
        await installPrompt.prompt();
        await installPrompt.userChoice;
      } finally {
        installPrompt = null;
        installAppButton.hidden = true;
      }
    });
    window.addEventListener("appinstalled", () => {
      installPrompt = null;
      installAppButton.hidden = true;
    });
    function showConnectionState() {
      document.getElementById("offlineNotice").hidden = navigator.onLine;
    }
    window.addEventListener("online", showConnectionState);
    window.addEventListener("offline", showConnectionState);
    showConnectionState();
    if ("serviceWorker" in navigator && window.isSecureContext) {
      window.addEventListener("load", () => {
        navigator.serviceWorker.register("/sw.js").catch(error => console.warn("PWA registration failed", error));
      });
    }

    setAutomaticDate();
    summaryMonthFilter.value = currentMonthValue();
    timeSheetStartFilter.value = currentMonthStartValue();
    timeSheetEndFilter.value = currentMonthEndValue();
    setPunchState(false);
    Promise.all([loadStores(), loadDailyRows()])
      .then(restoreActiveVisit);
    refreshPreview();
  </script>
</body>
</html>`);
});

app.listen(PORT, () => {
  console.log(`PG Daily Itinerary Store Visits is running on port ${PORT}`);
});

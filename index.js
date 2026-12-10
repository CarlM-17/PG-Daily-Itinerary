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

async function endOpenVisit({ rowNumber, timeOut, note }) {
  const sheets = getSheetsClient();
  const sheetInfo = await resolveSheetInfo(sheets, DAILY_SHEET_NAME);
  const openVisit = rowNumber
    ? await readVisitAtRow(sheets, sheetInfo.title, Number(rowNumber))
    : await getOpenVisit(sheets);

  if (!openVisit || !openVisit.timeIn || openVisit.timeOut) {
    const error = new Error("No open Time In session was found.");
    error.status = 400;
    throw error;
  }

  if (!timeOut) {
    const error = new Error("Time Out is required.");
    error.status = 400;
    throw error;
  }

  const duration = calculateDuration(openVisit.timeIn, timeOut);
  const finalNote = note ?? openVisit.note ?? "";

  await backupDailySheet(sheets);

  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID,
    range: `${quoteSheetName(sheetInfo.title)}!D${openVisit.rowNumber}:F${openVisit.rowNumber}`,
    valueInputOption: "USER_ENTERED",
    requestBody: {
      values: [[timeOut, duration, finalNote]],
    },
  });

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
const APP_ICONS = {"180":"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","192":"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","512":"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"};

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
    icons: [192, 512].map(size => ({ src: "/app-icon-" + size + ".png", sizes: size + "x" + size, type: "image/png", purpose: "any maskable" }))
  });
});

app.get("/sw.js", (req, res) => {
  res.set("Cache-Control", "no-cache").type("application/javascript").send(`
const CACHE = "pg-visits-shell-v2";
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
  <link rel="icon" type="image/png" href="/app-icon-192.png">
  <link rel="apple-touch-icon" href="/app-icon-180.png">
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
        <img class="app-icon" src="/app-icon-192.png" width="64" height="64" alt="PG Visits">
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
          !row.timeOut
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
        noteControl.disabled = false;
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
      if (!currentEntry || !currentEntry.rowNumber) return;

      clearTimeout(noteSaveTimer);
      setStatus("Saving note...");
      noteSaveTimer = setTimeout(saveOpenVisitNote, 2000);
    }

    async function saveOpenVisitNote() {
      if (!currentEntry || !currentEntry.rowNumber) return;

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

    timeOutButton.addEventListener("click", async () => {
      if (!currentEntry) return;

      currentEntry.timeOut = localTimeValue();
      currentEntry.duration = durationBetween(currentEntry.timeIn, currentEntry.timeOut);
      currentEntry.note = noteInput.value.trim();
      timeOutButton.disabled = true;
      setStatus("Saving...");
      renderDailyTable();
      refreshPreview();

      try {
        const response = await fetch("/api/visits/end", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            rowNumber: currentEntry.rowNumber,
            timeOut: currentEntry.timeOut,
            note: currentEntry.note
          })
        });

        const data = await response.json();
        if (!response.ok) throw new Error(data.message || "Unable to save visit.");

        setStatus("Time Out saved. Visit complete.", "success");
        currentEntry = null;
        setPunchState(false);
        setAutomaticDate();
        noteInput.value = "";
        await loadDailyRows();
        refreshPreview();
      } catch (error) {
        setStatus(error.message, "error");
        setPunchState(true);
      } finally {
        renderDailyTable();
      }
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

import express from "express";
import cors from "cors";
import dotenv from "dotenv";
import path from "path";
import { query, closePool } from "./db";
import multer from 'multer';
import XLSX from 'xlsx';

dotenv.config();

const app = express();
app.use(cors());
app.use(express.json());
// Serve static files from the public folder (works in dev and after build)
app.use(express.static(path.resolve(process.cwd(), 'public')));

// Setup multer (memory storage) for file uploads
const upload = multer({ storage: multer.memoryStorage() });

// In-memory flag: whether a file has been uploaded in this session
let uploadSessionActive = false;

// Upload endpoint: accepts multipart/form-data with field 'file'
app.post('/api/upload', upload.single('file'), async (req, res) => {
  if (!req.file) {
    console.warn('Upload called but no file present on req');
    return res.status(400).json({ error: 'No file uploaded' });
  }
  try {
    console.log(`Received upload: filename=${req.file.originalname} size=${req.file.size}`);
    const workbook = XLSX.read(req.file.buffer, { type: 'buffer' });
    const sheetName = workbook.SheetNames[0];
    const sheetData = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);

    // optional: validate sheetData is array
    if (!Array.isArray(sheetData)) return res.status(400).json({ error: 'Invalid Excel file' });

    // Build insert query once and reuse
    const insertQuery = `
      INSERT INTO "USR02" (
        "BNAME", "BCODE", "GLTGV", "GLTGB", "USTYP", "CLASS", "LOCNT", "UFLAG", "ACCNT",
        "ANAME", "ERDAT", "TRDAT", "LTIME", "OCOD1", "BCDA1", "CODV1", "OCOD2", "BCDA2", "CODV2",
        "OCOD3", "BCDA3", "CODV3", "OCOD4", "BCDA4", "CODV4", "OCOD5", "BCDA5", "CODV5", "VERSN",
        "CODVN", "TZONE", "ZBVMASTER", "PASSCODE", "PWDCHGDATE", "PWDSTATE", "RESERVED",
        "PWDHISTORY", "PWDLGNDATE", "PWDSETDATE", "PWDINITIAL", "PWDLOCKDATE",
        "PWDSALTEDHASH", "SECURITY_POLICY"
      ) VALUES (
        $1, $2, $3, $4, $5, $6, $7, $8, $9, $10,
        $11, $12, $13, $14, $15, $16, $17, $18, $19, $20,
        $21, $22, $23, $24, $25, $26, $27, $28, $29, $30,
        $31, $32, $33, $34, $35, $36, $37, $38, $39, $40,
        $41, $42, $43
      ) ON CONFLICT ("BNAME") DO NOTHING
    `;

    // Insert rows sequentially (could be optimized with batching)
    let inserted = 0;
    for (const rawRow of sheetData as any[]) {
      const r = rawRow as Record<string, any>;
      const values = [
        r.BNAME, r.BCODE, r.GLTGV, r.GLTGB, r.USTYP, r.CLASS, r.LOCNT, r.UFLAG, r.ACCNT,
        r.ANAME, r.ERDAT, r.TRDAT, r.LTIME, r.OCOD1, r.BCDA1, r.CODV1, r.OCOD2, r.BCDA2, r.CODV2,
        r.OCOD3, r.BCDA3, r.CODV3, r.OCOD4, r.BCDA4, r.CODV4, r.OCOD5, r.BCDA5, r.CODV5, r.VERSN,
        r.CODVN, r.TZONE, r.ZBVMASTER, r.PASSCODE, r.PWDCHGDATE, r.PWDSTATE, r.RESERVED, r.PWDHISTORY,
        r.PWDLGNDATE, r.PWDSETDATE, r.PWDINITIAL, r.PWDLOCKDATE, r.PWDSALTEDHASH, r.SECURITY_POLICY
      ];
      try {
        await query(insertQuery, values as any[]);
        inserted++;
      } catch (e) {
        console.error('Error inserting row', e);
      }
    }

  // mark session active so dashboard will return uploaded data
  uploadSessionActive = true;
  return res.json({ ok: true, inserted, total: sheetData.length });
  } catch (err) {
    console.error('Upload failed', err);
    // always return JSON
    return res.status(500).json({ error: 'Upload failed', details: String(err) });
  }
});

// 🟢 Use environment variable or fallback URL
const NEON_API_URL =
  process.env.NEON_API_URL ||
  "https://ep-orange-cherry-a8qrelkn.apirest.eastus2.azure.neon.tech/neondb/rest/v1";

// 🧠 The master SQL query for all 12 tiles
const FULL_SQL_QUERY = `
SELECT 
  'Total number of users:' AS message,
  COUNT(DISTINCT "BNAME") AS count 
FROM public."USR02"
UNION ALL
SELECT 
  'Total number of users without any locks:' AS message,
  COUNT(DISTINCT "BNAME") AS count 
FROM public."USR02"
WHERE "UFLAG" = 0
UNION ALL
SELECT 
  'Total number of unlocked and not expired users:' AS message,
  COUNT(DISTINCT "BNAME") AS count 
FROM public."USR02"
WHERE "UFLAG" = 0 
  AND (
    (CASE 
      WHEN "GLTGB" ~ '^\\d{2}\\.\\d{2}\\.\\d{4}$' 
        THEN TO_DATE("GLTGB", 'DD.MM.YYYY')
      ELSE NULL
    END) >= CURRENT_DATE 
    OR "GLTGB" IS NULL
  )
UNION ALL
SELECT 
  'Total number of Dialog Users (Type A):' AS message,
  COUNT(DISTINCT "BNAME") AS count
FROM public."USR02"
WHERE "USTYP" = 'A'
UNION ALL
SELECT 
  'Total number of System Users (Type B):' AS message,
  COUNT(DISTINCT "BNAME") AS count
FROM public."USR02"
WHERE "USTYP" = 'B'
UNION ALL
SELECT 
  'Total number of Communication Users (Type C):' AS message,
  COUNT(DISTINCT "BNAME") AS count
FROM public."USR02"
WHERE "USTYP" = 'C'
UNION ALL
SELECT 
  'Total number of Service Users (Type S):' AS message,
  COUNT(DISTINCT "BNAME") AS count
FROM public."USR02"
WHERE "USTYP" = 'S'
UNION ALL
SELECT 
  'Total number of Reference Users (Type L):' AS message,
  COUNT(DISTINCT "BNAME") AS count
FROM public."USR02"
WHERE "USTYP" = 'L'
UNION ALL
SELECT 
  'Total number of active users without a user group:' AS message,
  COUNT(DISTINCT "BNAME") AS count
FROM public."USR02"
WHERE "CLASS" IS NULL OR TRIM("CLASS") = ''
UNION ALL
SELECT 
  'Users Locked by Administrator (64):' AS message,
  COUNT(DISTINCT "BNAME") AS count
FROM public."USR02"
WHERE "UFLAG" = 64
UNION ALL
SELECT 
  'Users Locked due to incorrect Logon & Administrator Lock (192):' AS message,
  COUNT(DISTINCT "BNAME") AS count
FROM public."USR02"
WHERE "UFLAG" = 192
UNION ALL
SELECT 
  'Users Locked due to Incorrect Logon (128):' AS message,
  COUNT(DISTINCT "BNAME") AS count
FROM public."USR02"
WHERE "UFLAG" = 128;
`;


// 🟩 Route for dashboard data
app.get("/api/dashboard", async (req, res) => {
  try {
    // only return dashboard rows if a file was uploaded this session
    if (!uploadSessionActive) {
      console.log('Dashboard requested but no active upload session - returning empty');
      return res.json([]);
    }
    console.log('Running FULL_SQL_QUERY...');
    const rows = await query(FULL_SQL_QUERY);
    console.log(`FULL_SQL_QUERY returned ${rows.length} rows`);
    return res.json(rows);
  } catch (error) {
    console.error("❌ Error fetching data:", error);
    res.status(500).json({ error: "Failed to fetch data from Neon DB" });
  }
});

// Clear the upload session (called by frontend Refresh to hide uploaded data)
app.post('/api/clear', (req, res) => {
  uploadSessionActive = false;
  console.log('Upload session cleared via /api/clear');
  res.json({ ok: true });
});

// Debug endpoint: quick checks
app.get('/api/debug', async (req, res) => {
  try {
    console.log('Running debug checks: SELECT 1 and COUNT from USR02');
    const one = await query<{ now?: string }>('SELECT 1 as ok');
    const count = await query<{ count: string }>('SELECT COUNT(*)::text as count FROM public."USR02"');
    const cnt = count?.[0]?.count ?? '0';
    res.json({ ok: one?.[0], usr02_count: cnt });
  } catch (err) {
    console.error('Debug query failed', err);
    res.status(500).json({ error: 'Debug query failed', details: String(err) });
  }
});

// Preview rows from USR02 to inspect data shape and contents
app.get('/api/preview', async (req, res) => {
  try {
    const rows = await query(`SELECT "BNAME", "USTYP", "CLASS", "UFLAG", "GLTGB" FROM public."USR02" LIMIT 10`);
    res.json(rows);
  } catch (err) {
    console.error('Preview query failed', err);
    res.status(500).json({ error: 'Preview query failed', details: String(err) });
  }
});

// 🟦 Default route - serve index.html
app.get("/", (req, res) => {
  res.sendFile(path.resolve(process.cwd(), 'public', 'index.html'));
});

// 🟠 Server listening with graceful shutdown
const PORT = Number(process.env.PORT) || 5000;
const server = app.listen(PORT, () => console.log(`🚀 Server running on port ${PORT}`));

async function gracefulShutdown(signal?: string) {
  try {
    console.log(`
Received ${signal ?? 'shutdown'} - closing server and db pool...`);
    server.close(async (err) => {
      if (err) {
        console.error('Error closing HTTP server:', err);
        process.exit(1);
      }
      try {
        await closePool();
        console.log('DB pool closed. Exiting.');
        process.exit(0);
      } catch (dbErr) {
        console.error('Error closing DB pool:', dbErr);
        process.exit(1);
      }
    });
  } catch (e) {
    console.error('Graceful shutdown failed:', e);
    process.exit(1);
  }
}

process.on('SIGINT', () => gracefulShutdown('SIGINT'));
process.on('SIGTERM', () => gracefulShutdown('SIGTERM'));
process.on('uncaughtException', (err) => {
  console.error('Uncaught exception:', err);
  gracefulShutdown('uncaughtException');
});
process.on('unhandledRejection', (reason) => {
  console.error('Unhandled Rejection:', reason);
  gracefulShutdown('unhandledRejection');
});

import * as XLSX from "xlsx";
import { Pool } from "pg";
import * as dotenv from "dotenv";
import * as path from "path";

// Load environment variables
dotenv.config();

// --- Neon DB connection setup ---
const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
  ssl: { rejectUnauthorized: false },
});

// --- Excel file path (update this as needed) ---
const excelFilePath = path.resolve("C:\\Users\\Abhiram Aadi\\Downloads\\sap tables\\USR02.xlsx");

// --- Main Function ---
async function uploadExcelToNeon() {
  try {
    console.log("📘 Reading Excel file...");
    const workbook = XLSX.readFile(excelFilePath);
    const sheetName = workbook.SheetNames[0];
    const sheetData = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);

    console.log(`✅ Loaded ${sheetData.length} records from Excel.`);

    // Define the expected row type
    type Usr02Row = {
      MANDT?: string;
      BNAME?: string;
      BCODE?: string;
      GLTGV?: string;
      GLTGB?: string;
      USTYP?: string;
      CLASS?: string;
      LOCNT?: string;
      UFLAG?: string;
      ACCNT?: string;
      ANAME?: string;
      ERDAT?: string;
      TRDAT?: string;
      LTIME?: string;
      OCOD1?: string;
      BCDA1?: string;
      CODV1?: string;
      OCOD2?: string;
      BCDA2?: string;
      CODV2?: string;
      OCOD3?: string;
      BCDA3?: string;
      CODV3?: string;
      OCOD4?: string;
      BCDA4?: string;
      CODV4?: string;
      OCOD5?: string;
      BCDA5?: string;
      CODV5?: string;
      VERSN?: string;
      CODVN?: string;
      TZONE?: string;
      ZBVMASTER?: string;
      PASSCODE?: string;
      PWDCHGDATE?: string;
      PWDSTATE?: string;
      RESERVED?: string;
      PWDHISTORY?: string;
      PWDLGNDATE?: string;
      PWDSETDATE?: string;
      PWDINITIAL?: string;
      PWDLOCKDATE?: string;
      PWDSALTEDHASH?: string;
      SECURITY_POLICY?: string;
    };

    for (const row of sheetData as Usr02Row[]) {
      const query = `
        INSERT INTO "USR02" (
          "BNAME", "BCODE", "GLTGV", "GLTGB", "USTYP", "CLASS", "LOCNT", "UFLAG", "ACCNT",
          "ANAME", "ERDAT", "TRDAT", "LTIME", "OCOD1", "BCDA1", "CODV1", "OCOD2", "BCDA2", "CODV2",
          "OCOD3", "BCDA3", "CODV3", "OCOD4", "BCDA4", "CODV4", "OCOD5", "BCDA5", "CODV5", "VERSN",
          "CODVN", "TZONE", "ZBVMASTER", "PASSCODE", "PWDCHGDATE", "PWDSTATE", "RESERVED",
          "PWDHISTORY", "PWDLGNDATE", "PWDSETDATE", "PWDINITIAL", "PWDLOCKDATE",
          "PWDSALTEDHASH", "SECURITY_POLICY"
        )
        VALUES (
          $1, $2, $3, $4, $5, $6, $7, $8, $9, $10,
          $11, $12, $13, $14, $15, $16, $17, $18, $19, $20,
          $21, $22, $23, $24, $25, $26, $27, $28, $29, $30,
          $31, $32, $33, $34, $35, $36, $37, $38, $39, $40,
          $41, $42, $43
        )
        ON CONFLICT ("BNAME") DO NOTHING
      `;

      const values = [
        row.BNAME, row.BCODE, row.GLTGV, row.GLTGB, row.USTYP, row.CLASS, row.LOCNT, row.UFLAG, row.ACCNT,
        row.ANAME, row.ERDAT, row.TRDAT, row.LTIME, row.OCOD1, row.BCDA1, row.CODV1, row.OCOD2, row.BCDA2, row.CODV2,
        row.OCOD3, row.BCDA3, row.CODV3, row.OCOD4, row.BCDA4, row.CODV4, row.OCOD5, row.BCDA5, row.CODV5, row.VERSN,
        row.CODVN, row.TZONE, row.ZBVMASTER, row.PASSCODE, row.PWDCHGDATE, row.PWDSTATE, row.RESERVED, row.PWDHISTORY,
        row.PWDLGNDATE, row.PWDSETDATE, row.PWDINITIAL, row.PWDLOCKDATE, row.PWDSALTEDHASH, row.SECURITY_POLICY
      ];

      await pool.query(query, values);
    }

    console.log("🚀 All rows inserted successfully into Neon DB!");
  } catch (error) {
    console.error("❌ Error uploading data:", error);
  } finally {
    await pool.end();
    console.log("🔒 Database connection closed.");
  }
}

// --- Run the upload ---
uploadExcelToNeon();

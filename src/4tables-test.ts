import * as XLSX from "xlsx";
import { Pool } from "pg";
import * as dotenv from "dotenv";
import * as path from "path";

dotenv.config();

// --- Neon DB connection ---
const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
  ssl: { rejectUnauthorized: false },
});

// --- Table configurations ---
const tableConfigs = [
//   {
//     name: "USR02",
//     path: "C:\\Users\\Abhiram Aadi\\Downloads\\sap tables\\USR02.xlsx",
//     columns: [
//       "MANDT", "BNAME", "BCODE", "GLTGV", "GLTGB", "USTYP", "CLASS", "LOCNT", "UFLAG", "ACCNT",
//       "ANAME", "ERDAT", "TRDAT", "LTIME", "OCOD1", "BCDA1", "CODV1", "OCOD2", "BCDA2", "CODV2",
//       "OCOD3", "BCDA3", "CODV3", "OCOD4", "BCDA4", "CODV4", "OCOD5", "BCDA5", "CODV5", "VERSN",
//       "CODVN", "TZONE", "ZBVMASTER", "PASSCODE", "PWDCHGDATE", "PWDSTATE", "RESERVED",
//       "PWDHISTORY", "PWDLGNDATE", "PWDSETDATE", "PWDINITIAL", "PWDLOCKDATE", "PWDSALTEDHASH",
//       "SECURITY_POLICY"
//     ],
//   },
//   {
//     name: "AGR_USER",
//     path: "C:\\Users\\Abhiram Aadi\\Downloads\\sap tables\\AGR_USER.xlsx",
//     columns: [
//       "AGR_NAME", "UNAME", "FROM_DAT", "TO_DAT", "EXCLUDE", "CHANGE_DAT",
//       "CHANGE_TIM", "CHANGE_TST", "ORG_FLAG", "COL_FLAG"
//     ],
//   },
  {
    name: "AGR_1251",
    path: "C:\\Users\\Abhiram Aadi\\Downloads\\sap tables\\AGR_1251.xlsx",
    columns: [
      "AGR_NAME", "COUNTER", "OBJECT", "AUTH", "VARIANT", "FIELD", "LOW",
      "HIGH", "MODIFIED", "DELETED", "COPIED", "NEU", "NODE"
    ],
  },
//   {
//     name: "UST04",
//     path: "C:\\Users\\Abhiram Aadi\\Downloads\\sap tables\\UST04.xlsx",
//     columns: ["BNAME", "PROFILE"],
//   },
];

// --- Upload function ---
async function uploadExcelToNeon(tableName: string, filePath: string, columns: string[]) {
  console.log(`\n📘 Reading Excel for table ${tableName}...`);

  try {
    const workbook = XLSX.readFile(path.resolve(filePath));
    const sheetName = workbook.SheetNames[0];
    const sheetData = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);

    if (sheetData.length === 0) {
      console.log(`⚠️ No data found in ${tableName}.`);
      return;
    }

    console.log(`✅ Loaded ${sheetData.length} records from ${tableName}.`);

    const placeholders = columns.map((_, i) => `$${i + 1}`).join(", ");
    const query = `
      INSERT INTO "${tableName}" (${columns.map(col => `"${col}"`).join(", ")})
      VALUES (${placeholders})
    `;

    let insertedCount = 0;

    for (const row of sheetData) {
      const values = columns.map((col) => (row as any)[col]);
      await pool.query(query, values);
      insertedCount++;
    }

    console.log(`🚀 ${insertedCount} rows successfully inserted into ${tableName}.`);
  } catch (error) {
    console.error(`❌ Error inserting into ${tableName}:`, error);
  }
}

// --- Main Runner ---
(async () => {
  console.log("🔗 Connecting to Neon and starting uploads...");

  for (const config of tableConfigs) {
    await uploadExcelToNeon(config.name, config.path, config.columns);
  }

  await pool.end();
  console.log("\n✅ All tables processed and connection closed.");
})();

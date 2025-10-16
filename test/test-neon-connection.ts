import { pool } from "./db";

async function testConnection() {
  try {
    console.log("🔗 Connecting to Neon database...");
    const res = await pool.query("SELECT NOW()");
    console.log("✅ Connection successful!");
    console.log("🕒 Current DB Time:", res.rows[0].now);
  } catch (err) {
    console.error("❌ Connection failed:", err);
  } finally {
    await pool.end();
  }
}

testConnection();

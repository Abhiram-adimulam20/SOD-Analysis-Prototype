import { Pool, QueryResult } from "pg";
import dotenv from "dotenv";

dotenv.config();

export const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
  ssl: {
    rejectUnauthorized: false,
  },
  // optional tuning, adjust if needed
  // max: Number(process.env.PG_POOL_MAX) || 10,
});

export async function query<T extends Record<string, any> = any>(
  text: string,
  params?: any[]
): Promise<T[]> {
  const res: QueryResult<T> = await pool.query(text, params);
  return res.rows;
}

// graceful shutdown helper
export async function closePool() {
  await pool.end();
}

import pg from "pg";

const { Pool } = pg;

const connectionString = process.env.DATABASE_URL;

if (!connectionString) {
  throw new Error("DATABASE_URL is required. Start the project with aspire run.");
}

export const pool = new Pool({ connectionString });

export async function closeDatabase() {
  await pool.end();
}


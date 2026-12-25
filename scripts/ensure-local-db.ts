/** Start the bundled PostgreSQL before the app when DATABASE_URL points to it. */
import "dotenv/config";
import { isLocalUrl, start } from "./lib/local-postgres";

const databaseUrl = process.env.DATABASE_URL;
if (!databaseUrl) throw new Error("DATABASE_URL is missing. Run npm run setup first.");

if (isLocalUrl(databaseUrl)) {
  await start();
  console.log("Local database is running.");
}

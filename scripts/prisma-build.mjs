import { execSync } from "node:child_process";

const dbUrl = (process.env.DATABASE_URL || "").trim();
const isPostgres =
  dbUrl.startsWith("postgres://") || dbUrl.startsWith("postgresql://");

if (isPostgres) {
  console.log("[prisma-build] Detected PostgreSQL DATABASE_URL — using schema.postgresql.prisma");
  execSync("npx prisma generate --schema=prisma/schema.postgresql.prisma", {
    stdio: "inherit",
  });
  execSync("npx prisma db push --schema=prisma/schema.postgresql.prisma --skip-generate", {
    stdio: "inherit",
  });
} else {
  console.log("[prisma-build] Using local SQLite schema.prisma");
  execSync("npx prisma generate", { stdio: "inherit" });
}

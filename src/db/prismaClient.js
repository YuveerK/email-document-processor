const { PrismaClient } = require("@prisma/client");
const { PrismaMariaDb } = require("@prisma/adapter-mariadb");

function toMariaDbConfig(databaseUrl) {
  const parsed = new URL(databaseUrl);
  if (parsed.protocol !== "mysql:") {
    throw new Error(
      `Unsupported DATABASE_URL protocol "${parsed.protocol}". Expected "mysql:".`,
    );
  }

  const database = parsed.pathname.replace(/^\//, "");
  if (!database) {
    throw new Error("DATABASE_URL must include a database name.");
  }

  return {
    host: parsed.hostname,
    port: Number(parsed.port || 3306),
    user: decodeURIComponent(parsed.username),
    password: decodeURIComponent(parsed.password),
    database,
  };
}

function createPrismaClient({ databaseUrl }) {
  if (!databaseUrl) return null;

  const adapter = new PrismaMariaDb(toMariaDbConfig(databaseUrl));

  return new PrismaClient({
    adapter,
  });
}

module.exports = { createPrismaClient };

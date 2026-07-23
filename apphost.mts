import { createBuilder } from "./.aspire/modules/aspire.mjs";

const builder = await createBuilder();

const databaseName = "nexo_mail";
const databaseUser = "postgres";
const databasePassword = process.env.NEXO_DB_PASSWORD || "nexo-local";
const databasePort = 5544;
const apiPort = 5100;
const frontendPort = 5174;
const databaseUrl = `postgresql://${databaseUser}:${databasePassword}@localhost:${databasePort}/${databaseName}`;

const postgres = await builder
  .addContainer("nexo-db", { image: "postgres", tag: "16-alpine" })
  .withEnvironment("POSTGRES_DB", databaseName)
  .withEnvironment("POSTGRES_USER", databaseUser)
  .withEnvironment("POSTGRES_PASSWORD", databasePassword)
  .withEndpoint({ name: "postgres", port: databasePort, targetPort: 5432 })
  .withVolume("/var/lib/postgresql/data", { name: "nexo-mail-db-data" })
  .withPersistentLifetime();

const api = await builder
  .addJavaScriptApp("nexo-api", "./api", { runScriptName: "dev" })
  .withHttpEndpoint({ port: apiPort, env: "PORT" })
  .withExternalHttpEndpoints()
  .withEnvironment("DATABASE_URL", databaseUrl)
  .waitFor(postgres);

await builder
  .addViteApp("nexo-web", "./frontend", { runScriptName: "dev" })
  .withHttpEndpoint({ port: frontendPort, env: "PORT" })
  .withExternalHttpEndpoints()
  .withEnvironment("APP_HTTP", `http://localhost:${apiPort}`)
  .waitFor(api);

await builder.build().run();

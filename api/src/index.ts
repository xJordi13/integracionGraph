import "dotenv/config";
import express, { type ErrorRequestHandler } from "express";
import cors from "cors";
import emailLogsRouter from "./routes/emailLogs.js";
import { closeDatabase } from "./db.js";

const app = express();
const port = Number(process.env.PORT || 5100);

app.use(cors());
app.use(express.json({ limit: "1mb" }));

app.get("/health", (_req, res) => {
  res.json({ status: "Healthy" });
});

app.use("/api/email-logs", emailLogsRouter);

const errorHandler: ErrorRequestHandler = (error, _req, res, _next) => {
  const message = error instanceof Error ? error.message : "Error desconocido";
  console.error(message);
  res.status(400).json({ error: message });
};

app.use(errorHandler);

const server = app.listen(port, () => {
  console.log(`Nexo Mail API listening on port ${port}`);
});

async function shutdown() {
  server.close();
  await closeDatabase();
}

process.on("SIGINT", () => {
  void shutdown().finally(() => process.exit(0));
});

process.on("SIGTERM", () => {
  void shutdown().finally(() => process.exit(0));
});

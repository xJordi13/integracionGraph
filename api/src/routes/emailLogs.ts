import { Router } from "express";
import { pool } from "../db.js";

interface EmailLogPayload {
  authenticatedUser?: unknown;
  recipients?: unknown;
  subject?: unknown;
  htmlBody?: unknown;
  status?: unknown;
  graphStatusCode?: unknown;
}

const router = Router();

function normalizeRecipients(value: unknown): string[] {
  if (Array.isArray(value)) {
    return value.map(String).map((item) => item.trim()).filter(Boolean);
  }

  if (typeof value === "string") {
    return value
      .split(/[;,\n]/)
      .map((item) => item.trim())
      .filter(Boolean);
  }

  return [];
}

function requireText(value: unknown, field: string) {
  if (typeof value !== "string" || !value.trim()) {
    throw new Error(`El campo ${field} es obligatorio.`);
  }

  return value.trim();
}

router.get("/", async (_req, res, next) => {
  try {
    const result = await pool.query(`
      SELECT
        id,
        sent_at AS "sentAt",
        authenticated_user AS "authenticatedUser",
        recipients,
        subject,
        html_body AS "htmlBody",
        status,
        graph_status_code AS "graphStatusCode"
      FROM email_logs
      ORDER BY sent_at DESC
      LIMIT 100;
    `);

    res.json(result.rows);
  } catch (error) {
    next(error);
  }
});

router.post("/", async (req, res, next) => {
  try {
    const payload = req.body as EmailLogPayload;
    const authenticatedUser = requireText(payload.authenticatedUser, "authenticatedUser");
    const recipients = normalizeRecipients(payload.recipients);
    const subject = requireText(payload.subject, "subject");
    const htmlBody = requireText(payload.htmlBody, "htmlBody");
    const status = requireText(payload.status, "status");
    const graphStatusCode =
      typeof payload.graphStatusCode === "number" ? payload.graphStatusCode : null;

    if (recipients.length === 0) {
      throw new Error("Debe incluir al menos un destinatario.");
    }

    const result = await pool.query(
      `
        INSERT INTO email_logs (
          authenticated_user,
          recipients,
          subject,
          html_body,
          status,
          graph_status_code
        )
        VALUES ($1, $2::jsonb, $3, $4, $5, $6)
        RETURNING
          id,
          sent_at AS "sentAt",
          authenticated_user AS "authenticatedUser",
          recipients,
          subject,
          html_body AS "htmlBody",
          status,
          graph_status_code AS "graphStatusCode";
      `,
      [
        authenticatedUser,
        JSON.stringify(recipients),
        subject,
        htmlBody,
        status,
        graphStatusCode,
      ]
    );

    res.status(201).json(result.rows[0]);
  } catch (error) {
    next(error);
  }
});

export default router;


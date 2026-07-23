import { useEffect, useMemo, useState } from "react";
import type { AccountInfo } from "@azure/msal-browser";
import {
  AlertCircle,
  CheckCircle2,
  Clock3,
  History,
  LayoutDashboard,
  LogIn,
  LogOut,
  Mail,
  PenLine,
  RefreshCw,
  Send,
  Settings2,
  ShieldCheck,
  Sparkles,
  Users
} from "lucide-react";
import { authConfiguration, getGraphToken, graphScopes, msalClient } from "./auth";

interface EmailLog {
  id: number;
  sentAt: string;
  authenticatedUser: string;
  recipients: string[];
  subject: string;
  htmlBody: string;
  status: string;
  graphStatusCode: number | null;
}

type Notice = {
  type: "ok" | "error" | "info";
  text: string;
};

const emptyForm = {
  recipients: "",
  subject: "",
  htmlBody:
    "<h2>Hola,</h2><p>Escribe aquí el contenido de tu mensaje.</p><p>Saludos,<br><strong>Equipo Nexo</strong></p>"
};

const dateFormatter = new Intl.DateTimeFormat("es-EC", {
  dateStyle: "medium",
  timeStyle: "short"
});

function splitRecipients(value: string) {
  return value
    .split(/[;,\n]/)
    .map((item) => item.trim())
    .filter(Boolean);
}

function App() {
  const [account, setAccount] = useState<AccountInfo | null>(null);
  const [ready, setReady] = useState(false);
  const [form, setForm] = useState(emptyForm);
  const [logs, setLogs] = useState<EmailLog[]>([]);
  const [notice, setNotice] = useState<Notice | null>(null);
  const [isSending, setIsSending] = useState(false);
  const [isLoadingLogs, setIsLoadingLogs] = useState(false);

  const recipients = useMemo(() => splitRecipients(form.recipients), [form.recipients]);
  const recipientTotal = useMemo(
    () => logs.reduce((total, log) => total + log.recipients.length, 0),
    [logs]
  );
  const latestDelivery = logs[0]?.sentAt
    ? dateFormatter.format(new Date(logs[0].sentAt))
    : "Sin actividad";

  useEffect(() => {
    void msalClient
      .initialize()
      .then(async () => {
        const response = await msalClient.handleRedirectPromise();
        const currentAccount = response?.account || msalClient.getAllAccounts()[0] || null;

        if (currentAccount) {
          msalClient.setActiveAccount(currentAccount);
        }

        setAccount(currentAccount);
      })
      .catch(() => {
        setNotice({
          type: "error",
          text: "No se pudo iniciar el cliente de Microsoft. Revisa la configuración de Entra ID."
        });
      })
      .finally(() => setReady(true));
  }, []);

  async function fetchLogs() {
    setIsLoadingLogs(true);
    try {
      const response = await fetch("/api/email-logs");
      if (!response.ok) {
        throw new Error(`La API respondió con estado ${response.status}.`);
      }
      setLogs(await response.json());
    } catch (error) {
      const message = error instanceof Error ? error.message : "No se pudo leer la actividad.";
      setNotice({ type: "error", text: message });
    } finally {
      setIsLoadingLogs(false);
    }
  }

  useEffect(() => {
    void fetchLogs();
  }, []);

  async function login() {
    if (!authConfiguration.isConfigured) {
      setNotice({
        type: "info",
        text: "Agrega tus IDs de Microsoft Entra en frontend/.env antes de iniciar sesión."
      });
      return;
    }

    try {
      const response = await msalClient.loginPopup({
        scopes: graphScopes,
        prompt: "select_account"
      });

      msalClient.setActiveAccount(response.account);
      setAccount(response.account);
      setNotice({ type: "ok", text: "Tu cuenta de Microsoft quedó conectada." });
    } catch (error) {
      const message = error instanceof Error ? error.message : "No se pudo iniciar sesión.";
      setNotice({ type: "error", text: message });
    }
  }

  async function logout() {
    if (account) {
      await msalClient.logoutPopup({ account });
    }
    setAccount(null);
    setNotice({ type: "info", text: "La sesión se cerró correctamente." });
  }

  function validate() {
    if (!account) {
      return "Conecta una cuenta de Microsoft antes de enviar.";
    }
    if (recipients.length === 0) {
      return "Agrega al menos un destinatario.";
    }
    if (!form.subject.trim()) {
      return "Escribe un asunto para el mensaje.";
    }
    if (!form.htmlBody.trim()) {
      return "El contenido del mensaje no puede estar vacío.";
    }
    return null;
  }

  async function sendMail() {
    const validation = validate();
    if (validation) {
      setNotice({ type: "error", text: validation });
      return;
    }

    setIsSending(true);
    setNotice({ type: "info", text: "Nexo está entregando tu mensaje…" });

    try {
      const activeAccount = account!;
      const token = await getGraphToken(activeAccount);
      const graphResponse = await fetch("https://graph.microsoft.com/v1.0/me/sendMail", {
        method: "POST",
        headers: {
          Authorization: `Bearer ${token}`,
          "Content-Type": "application/json"
        },
        body: JSON.stringify({
          message: {
            subject: form.subject.trim(),
            body: {
              contentType: "HTML",
              content: form.htmlBody
            },
            toRecipients: recipients.map((address) => ({
              emailAddress: { address }
            }))
          },
          saveToSentItems: true
        })
      });

      if (!graphResponse.ok) {
        const detail = await graphResponse.text();
        throw new Error(`Microsoft Graph ${graphResponse.status}: ${detail || "envío rechazado"}`);
      }

      const logResponse = await fetch("/api/email-logs", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          authenticatedUser: activeAccount.username,
          recipients,
          subject: form.subject.trim(),
          htmlBody: form.htmlBody,
          status: "Entregado",
          graphStatusCode: graphResponse.status
        })
      });

      if (!logResponse.ok) {
        const detail = await logResponse.json().catch(() => null);
        throw new Error(detail?.error || `La API respondió con estado ${logResponse.status}.`);
      }

      setForm(emptyForm);
      setNotice({
        type: "ok",
        text: `Mensaje entregado y registrado. Microsoft Graph respondió ${graphResponse.status}.`
      });
      await fetchLogs();
    } catch (error) {
      const message = error instanceof Error ? error.message : "Ocurrió un error inesperado.";
      setNotice({ type: "error", text: message });
    } finally {
      setIsSending(false);
    }
  }

  const noticeIcon =
    notice?.type === "ok" ? (
      <CheckCircle2 size={19} />
    ) : notice?.type === "error" ? (
      <AlertCircle size={19} />
    ) : (
      <Sparkles size={19} />
    );

  return (
    <div className="app-shell">
      <aside className="sidebar">
        <a className="brand" href="#top" aria-label="Ir al inicio">
          <span className="brand-mark">N</span>
          <span>
            <strong>Nexo</strong>
            <small>mail workspace</small>
          </span>
        </a>

        <nav className="sidebar-nav" aria-label="Navegación principal">
          <a className="nav-item active" href="#top">
            <LayoutDashboard size={19} />
            Resumen
          </a>
          <a className="nav-item" href="#compose">
            <PenLine size={19} />
            Redactar
          </a>
          <a className="nav-item" href="#activity">
            <History size={19} />
            Actividad
          </a>
        </nav>

        <div className="sidebar-footer">
          <div className={`connection-dot ${account ? "online" : ""}`} />
          <div>
            <span>{account ? "Graph conectado" : "Graph pendiente"}</span>
            <small>{account ? account.username : "Configura tu cuenta"}</small>
          </div>
        </div>
      </aside>

      <main className="main-content" id="top">
        <header className="page-header">
          <div>
            <p className="eyebrow">Centro de mensajería</p>
            <h1>Todo listo para comunicar.</h1>
            <p className="header-copy">Redacta, envía y consulta cada entrega desde un solo lugar.</p>
          </div>

          {account ? (
            <div className="account-menu">
              <span className="avatar">{account.username.slice(0, 1).toUpperCase()}</span>
              <span className="account-copy">
                <strong>Sesión activa</strong>
                <small>{account.username}</small>
              </span>
              <button className="button button-ghost square" onClick={logout} title="Cerrar sesión">
                <LogOut size={18} />
              </button>
            </div>
          ) : (
            <button
              className="button button-dark"
              onClick={login}
              disabled={!ready || !authConfiguration.isConfigured}
            >
              <LogIn size={18} />
              Conectar Microsoft
            </button>
          )}
        </header>

        {!authConfiguration.isConfigured && (
          <section className="setup-banner">
            <span className="setup-icon">
              <Settings2 size={20} />
            </span>
            <div>
              <strong>Falta conectar tu aplicación de Microsoft Entra</strong>
              <p>
                Copia <code>frontend/.env.example</code> como <code>frontend/.env</code> y agrega
                tus identificadores. El resto del entorno puede iniciar normalmente.
              </p>
            </div>
          </section>
        )}

        {notice && (
          <section className={`notice ${notice.type}`} role="status">
            {noticeIcon}
            <span>{notice.text}</span>
            <button onClick={() => setNotice(null)} aria-label="Cerrar aviso">×</button>
          </section>
        )}

        <section className="metrics" aria-label="Resumen de actividad">
          <article className="metric-card accent">
            <span className="metric-icon"><Mail size={20} /></span>
            <div>
              <small>Mensajes registrados</small>
              <strong>{logs.length.toString().padStart(2, "0")}</strong>
            </div>
            <span className="metric-tag">Historial</span>
          </article>
          <article className="metric-card">
            <span className="metric-icon"><Users size={20} /></span>
            <div>
              <small>Destinatarios alcanzados</small>
              <strong>{recipientTotal.toString().padStart(2, "0")}</strong>
            </div>
            <span className="metric-tag neutral">Total</span>
          </article>
          <article className="metric-card">
            <span className="metric-icon"><Clock3 size={20} /></span>
            <div>
              <small>Última entrega</small>
              <strong className="metric-date">{latestDelivery}</strong>
            </div>
            <span className="metric-tag neutral">Reciente</span>
          </article>
        </section>

        <section className="composer-grid" id="compose">
          <form
            className="compose-card"
            onSubmit={(event) => {
              event.preventDefault();
              void sendMail();
            }}
          >
            <div className="card-heading">
              <div>
                <p className="section-kicker">Nuevo envío</p>
                <h2>Construye tu mensaje</h2>
              </div>
              <span className="step-label">01 · Redactar</span>
            </div>

            <label className="field">
              <span>
                Destinatarios
                <small>Separa varias direcciones con comas</small>
              </span>
              <textarea
                value={form.recipients}
                onChange={(event) => setForm({ ...form, recipients: event.target.value })}
                placeholder="nombre@empresa.com, equipo@empresa.com"
                rows={3}
              />
            </label>

            <label className="field">
              <span>Asunto</span>
              <input
                value={form.subject}
                onChange={(event) => setForm({ ...form, subject: event.target.value })}
                placeholder="¿De qué trata este mensaje?"
              />
            </label>

            <label className="field">
              <span>
                Contenido HTML
                <small>Puedes usar etiquetas HTML sencillas</small>
              </span>
              <textarea
                className="html-editor"
                value={form.htmlBody}
                onChange={(event) => setForm({ ...form, htmlBody: event.target.value })}
                rows={10}
              />
            </label>

            <div className="compose-actions">
              <span className="recipient-count">
                <Users size={17} />
                {recipients.length} {recipients.length === 1 ? "destinatario" : "destinatarios"}
              </span>
              <button className="button button-coral" disabled={isSending || !account} type="submit">
                <Send size={18} />
                {isSending ? "Enviando…" : "Enviar mensaje"}
              </button>
            </div>
          </form>

          <aside className="preview-card">
            <div className="preview-toolbar">
              <div>
                <span />
                <span />
                <span />
              </div>
              <small>Vista previa</small>
              <ShieldCheck size={18} />
            </div>
            <div className="preview-meta">
              <span className="preview-avatar">N</span>
              <div>
                <strong>Nexo Mail</strong>
                <small>para {recipients[0] || "destinatario@correo.com"}</small>
              </div>
            </div>
            <h3>{form.subject || "Tu asunto aparecerá aquí"}</h3>
            <iframe
              className="message-preview"
              title="Vista previa del mensaje"
              sandbox=""
              srcDoc={form.htmlBody}
            />
            <div className="preview-footer">
              <ShieldCheck size={15} />
              Entrega protegida por Microsoft Graph
            </div>
          </aside>
        </section>

        <section className="activity-card" id="activity">
          <div className="card-heading activity-heading">
            <div>
              <p className="section-kicker">Trazabilidad</p>
              <h2>Actividad reciente</h2>
            </div>
            <button
              className="button button-ghost"
              onClick={() => void fetchLogs()}
              disabled={isLoadingLogs}
              title="Actualizar actividad"
            >
              <RefreshCw size={17} className={isLoadingLogs ? "spin" : ""} />
              Actualizar
            </button>
          </div>

          <div className="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>Entrega</th>
                  <th>Remitente</th>
                  <th>Destinatarios</th>
                  <th>Asunto</th>
                  <th>Estado</th>
                </tr>
              </thead>
              <tbody>
                {logs.map((log) => (
                  <tr key={log.id}>
                    <td>
                      <span className="delivery-id">#{log.id.toString().padStart(3, "0")}</span>
                      <small className="cell-subtitle">{dateFormatter.format(new Date(log.sentAt))}</small>
                    </td>
                    <td>{log.authenticatedUser}</td>
                    <td>
                      <span className="recipient-badge">{log.recipients.length}</span>
                      {log.recipients[0]}
                      {log.recipients.length > 1 && ` +${log.recipients.length - 1}`}
                    </td>
                    <td className="subject-cell">{log.subject}</td>
                    <td>
                      <span className="status-pill">
                        <CheckCircle2 size={14} />
                        {log.status} {log.graphStatusCode}
                      </span>
                    </td>
                  </tr>
                ))}
                {logs.length === 0 && (
                  <tr>
                    <td colSpan={5}>
                      <div className="empty-state">
                        <span><Mail size={22} /></span>
                        <strong>Aún no hay entregas</strong>
                        <small>Los mensajes enviados aparecerán en este espacio.</small>
                      </div>
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </section>
      </main>
    </div>
  );
}

export default App;

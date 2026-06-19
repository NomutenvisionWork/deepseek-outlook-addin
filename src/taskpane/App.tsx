import * as React from "react";
import { useState, useRef, useEffect } from "react";
import "./app.css";

/* global Office */

// ─── Tipi ────────────────────────────────────────────────────────────────────

interface Message {
  role: "user" | "assistant" | "system";
  content: string;
}

interface CalendarIntent {
  isCalendar: boolean;
  subject?: string;
  start?: Date;
  end?: Date;
  location?: string;
  body?: string;
}

interface EmailIntent {
  isEmail: boolean;
  to?: string;
  subject?: string;
  body?: string;
}

// ─── Costanti ─────────────────────────────────────────────────────────────────

const DEEPSEEK_BASE_URL = "https://api.deepseek.com";
const STORAGE_KEY_APIKEY = "deepseek_api_key";

// NOTA: questa era una const calcolata UNA VOLTA al caricamento del modulo,
// quindi la data restava "congelata" all'apertura del taskpane.
// Ora è una funzione richiamata a ogni invio (vedi callDeepSeek) così la data/ora
// è sempre quella reale al momento del messaggio.
function buildSystemPrompt(): string {
  return `Sei un assistente AI integrato in Microsoft Outlook. 
Puoi aiutare l'utente a:
1. Creare appuntamenti nel calendario (quando l'utente descrive un evento con data/ora)
2. Redigere o migliorare email
3. Rispondere a domande generali

Quando l'utente vuole creare un appuntamento nel calendario, rispondi SEMPRE in formato JSON con questo schema esatto:
{"action":"create_calendar","subject":"titolo evento","start":"ISO8601 datetime","end":"ISO8601 datetime","location":"luogo opzionale","body":"note opzionali"}

Quando l'utente vuole che tu scriva o migliori un'email, rispondi in formato JSON:
{"action":"compose_email","to":"destinatario se specificato","subject":"oggetto","body":"testo email completo"}

Per tutte le altre richieste, rispondi normalmente in italiano come testo libero.

La data/ora attuale è: ${new Date().toLocaleString("it-IT")}.
Interpreta sempre le date relative (domani, lunedì prossimo, tra 2 ore, ecc.) rispetto a questo momento.`;
}

// ─── Utility ──────────────────────────────────────────────────────────────────

function parseIntent(text: string): { calendar?: CalendarIntent; email?: EmailIntent } {
  try {
    // Cerca JSON nella risposta (può esserci testo prima/dopo)
    const jsonMatch = text.match(/\{[\s\S]*"action"\s*:\s*"(create_calendar|compose_email)"[\s\S]*\}/);
    if (!jsonMatch) return {};

    const parsed = JSON.parse(jsonMatch[0]);

    if (parsed.action === "create_calendar") {
      return {
        calendar: {
          isCalendar: true,
          subject: parsed.subject || "Nuovo appuntamento",
          start: parsed.start ? new Date(parsed.start) : new Date(),
          end: parsed.end ? new Date(parsed.end) : new Date(Date.now() + 3600000),
          location: parsed.location,
          body: parsed.body,
        },
      };
    }

    if (parsed.action === "compose_email") {
      return {
        email: {
          isEmail: true,
          to: parsed.to,
          subject: parsed.subject,
          body: parsed.body,
        },
      };
    }
  } catch (e) {
    // Non è JSON strutturato, risposta testuale normale
  }
  return {};
}

function formatDateIT(date: Date): string {
  return date.toLocaleString("it-IT", {
    weekday: "short",
    day: "2-digit",
    month: "2-digit",
    year: "numeric",
    hour: "2-digit",
    minute: "2-digit",
  });
}

// ─── Componente principale ────────────────────────────────────────────────────

export default function App() {
  const [apiKey, setApiKey] = useState<string>(() => localStorage.getItem(STORAGE_KEY_APIKEY) || "");
  const [showSettings, setShowSettings] = useState<boolean>(!localStorage.getItem(STORAGE_KEY_APIKEY));
  const [messages, setMessages] = useState<Message[]>([]);
  const [input, setInput] = useState<string>("");
  const [loading, setLoading] = useState<boolean>(false);
  const [pendingCalendar, setPendingCalendar] = useState<CalendarIntent | null>(null);
  const [pendingEmail, setPendingEmail] = useState<EmailIntent | null>(null);
  const [notification, setNotification] = useState<{ text: string; type: "success" | "error" } | null>(null);
  const [tempApiKey, setTempApiKey] = useState<string>("");
  const messagesEndRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLTextAreaElement>(null);

  useEffect(() => {
    messagesEndRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [messages]);

  const showNotification = (text: string, type: "success" | "error") => {
    setNotification({ text, type });
    setTimeout(() => setNotification(null), 4000);
  };

  // ── Salva API key ─────────────────────────────────────────────────────────

  const saveApiKey = () => {
    if (!tempApiKey.startsWith("sk-")) {
      showNotification("API key non valida. Deve iniziare con 'sk-'", "error");
      return;
    }
    localStorage.setItem(STORAGE_KEY_APIKEY, tempApiKey);
    setApiKey(tempApiKey);
    setShowSettings(false);
    showNotification("API key salvata!", "success");
  };

  // ── Chiama DeepSeek API ───────────────────────────────────────────────────

  const callDeepSeek = async (userMessages: Message[]): Promise<string> => {
    const response = await fetch(`${DEEPSEEK_BASE_URL}/chat/completions`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Authorization: `Bearer ${apiKey}`,
      },
      body: JSON.stringify({
        model: "deepseek-chat",
        messages: [{ role: "system", content: buildSystemPrompt() }, ...userMessages],
        temperature: 0.7,
        max_tokens: 1024,
      }),
    });

    if (!response.ok) {
      const err = await response.json().catch(() => ({}));
      throw new Error(err?.error?.message || `Errore API: ${response.status}`);
    }

    const data = await response.json();
    return data.choices[0]?.message?.content || "";
  };

  // ── Invia messaggio ───────────────────────────────────────────────────────

  const sendMessage = async () => {
    const text = input.trim();
    if (!text || loading) return;
    if (!apiKey) {
      setShowSettings(true);
      return;
    }

    const newUserMsg: Message = { role: "user", content: text };
    const updatedMessages = [...messages, newUserMsg];
    setMessages(updatedMessages);
    setInput("");
    setLoading(true);
    setPendingCalendar(null);
    setPendingEmail(null);

    try {
      const reply = await callDeepSeek(updatedMessages);
      const assistantMsg: Message = { role: "assistant", content: reply };
      setMessages([...updatedMessages, assistantMsg]);

      // Analizza se la risposta contiene un'azione
      const intent = parseIntent(reply);
      if (intent.calendar) setPendingCalendar(intent.calendar);
      if (intent.email) setPendingEmail(intent.email);
    } catch (e: any) {
      setMessages([
        ...updatedMessages,
        { role: "assistant", content: `❌ Errore: ${e.message}` },
      ]);
    } finally {
      setLoading(false);
      setTimeout(() => inputRef.current?.focus(), 100);
    }
  };

  // ── Crea appuntamento nel calendario ─────────────────────────────────────

  const createCalendarEvent = (event: CalendarIntent) => {
    try {
      // NOTA: Office consiglia di passare a displayNewAppointmentForm date già
      // convertite con convertToUtcClientTime, altrimenti su alcuni host
      // (es. nuovo Outlook / OWA) la data visualizzata può risultare sbagliata.
      // Su Outlook desktop classico in genere funziona anche senza, ma è più
      // sicuro farlo sempre. Se il metodo non è disponibile (host più vecchio),
      // si ricade sulle Date originali.
      const toUtcSafe = (d: Date): Date => {
        try {
          return Office.context.mailbox.convertToUtcClientTime
            ? (Office.context.mailbox.convertToUtcClientTime({
                year: d.getFullYear(),
                month: d.getMonth() + 1,
                date: d.getDate(),
                hours: d.getHours(),
                minutes: d.getMinutes(),
                seconds: d.getSeconds(),
                milliseconds: d.getMilliseconds(),
                timezoneOffset: d.getTimezoneOffset(),
              }) as unknown as Date)
            : d;
        } catch {
          return d;
        }
      };

      Office.context.mailbox.displayNewAppointmentForm({
        subject: event.subject,
        start: toUtcSafe(event.start!),
        end: toUtcSafe(event.end!),
        location: event.location || "",
        body: event.body || "",
        requiredAttendees: [],
        optionalAttendees: [],
      });

      showNotification("📅 Form appuntamento aperto — controlla e salva!", "success");
      setPendingCalendar(null);
    } catch (e: any) {
      showNotification(`Errore calendario: ${e.message}`, "error");
    }
  };

  // ── Inserisce testo nella email in composizione ───────────────────────────

  const insertEmailBody = (email: EmailIntent) => {
    try {
      const item = Office.context.mailbox.item as Office.MessageCompose;
      if (item && item.body) {
        item.body.setAsync(email.body || "", { coercionType: Office.CoercionType.Text }, (result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            showNotification("✉️ Testo inserito nell'email!", "success");
          } else {
            showNotification("Apri una nuova email per inserire il testo.", "error");
          }
        });
        if (email.subject && item.subject) {
          item.subject.setAsync(email.subject, () => {});
        }
      } else {
        // Apri nuova email
        Office.context.mailbox.displayNewMessageForm({
          toRecipients: email.to ? [email.to] : [],
          subject: email.subject || "",
          htmlBody: (email.body || "").replace(/\n/g, "<br>"),
        });
        showNotification("✉️ Nuova email aperta!", "success");
      }
      setPendingEmail(null);
    } catch (e: any) {
      showNotification(`Errore email: ${e.message}`, "error");
    }
  };

  // ── Leggi email corrente e aggiungila al contesto ─────────────────────────

  const readCurrentEmail = () => {
    try {
      const item = Office.context.mailbox.item;
      if (!item) {
        showNotification("Nessuna email selezionata", "error");
        return;
      }

      let contextText = `[EMAIL CORRENTE]\nDa: ${(item as any).from?.displayName || "?"}\nOggetto: ${(item as any).subject || "?"}\n`;

      if ((item as any).body) {
        (item as any).body.getAsync(Office.CoercionType.Text, (result: any) => {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            const bodyPreview = result.value.substring(0, 500);
            contextText += `Contenuto: ${bodyPreview}${result.value.length > 500 ? "..." : ""}`;
            setInput((prev) => (prev ? prev + "\n\n" + contextText : contextText));
            inputRef.current?.focus();
          }
        });
      } else {
        setInput((prev) => (prev ? prev + "\n\n" + contextText : contextText));
      }
    } catch (e: any) {
      showNotification(`Errore lettura email: ${e.message}`, "error");
    }
  };

  // ── Render testo del messaggio (evidenzia JSON azione) ────────────────────

  const renderMessageContent = (msg: Message) => {
    if (msg.role !== "assistant") return msg.content;

    const intent = parseIntent(msg.content);
    if (intent.calendar || intent.email) {
      // Mostra versione human-readable invece del JSON grezzo
      if (intent.calendar) {
        const c = intent.calendar;
        return `📅 **Appuntamento rilevato:**\n\n**${c.subject}**\n🕐 Inizio: ${formatDateIT(c.start!)}\n🕐 Fine: ${formatDateIT(c.end!)}${c.location ? `\n📍 ${c.location}` : ""}${c.body ? `\n📝 ${c.body}` : ""}\n\n👇 Usa il pulsante qui sotto per crearlo nel calendario.`;
      }
      if (intent.email) {
        const e = intent.email;
        return `✉️ **Email redatta:**\n\n**Oggetto:** ${e.subject || "(nessuno)"}\n${e.to ? `**A:** ${e.to}\n` : ""}**Testo:**\n${e.body}\n\n👇 Usa il pulsante qui sotto per inserirla.`;
      }
    }
    return msg.content;
  };

  // ─── Render ───────────────────────────────────────────────────────────────

  if (showSettings) {
    return (
      <div className="ds-app">
        <header className="ds-header">
          <div className="ds-logo">DS</div>
          <span className="ds-title">DeepSeek AI</span>
        </header>
        <div className="ds-settings">
          <h2>Configurazione API Key</h2>
          <p>Inserisci la tua API key di DeepSeek. La trovi su <strong>platform.deepseek.com</strong></p>
          <input
            type="password"
            className="ds-input-field"
            placeholder="sk-..."
            value={tempApiKey}
            onChange={(e) => setTempApiKey(e.target.value)}
            onKeyDown={(e) => e.key === "Enter" && saveApiKey()}
          />
          <button className="ds-btn ds-btn-primary" onClick={saveApiKey}>
            Salva e continua
          </button>
          {apiKey && (
            <button className="ds-btn ds-btn-ghost" onClick={() => setShowSettings(false)}>
              Annulla
            </button>
          )}
          <p className="ds-hint">
            La chiave è salvata localmente nel browser. Non viene mai inviata a server terzi — solo direttamente a DeepSeek.
          </p>
        </div>
      </div>
    );
  }

  return (
    <div className="ds-app">
      {/* Header */}
      <header className="ds-header">
        <div className="ds-logo">DS</div>
        <span className="ds-title">DeepSeek AI</span>
        <div className="ds-header-actions">
          <button className="ds-icon-btn" title="Importa email corrente" onClick={readCurrentEmail}>
            📧
          </button>
          <button className="ds-icon-btn" title="Nuova chat" onClick={() => { setMessages([]); setPendingCalendar(null); setPendingEmail(null); }}>
            🗑️
          </button>
          <button className="ds-icon-btn" title="Impostazioni" onClick={() => { setTempApiKey(apiKey); setShowSettings(true); }}>
            ⚙️
          </button>
        </div>
      </header>

      {/* Notifica */}
      {notification && (
        <div className={`ds-notification ds-notification--${notification.type}`}>
          {notification.text}
        </div>
      )}

      {/* Messaggi */}
      <div className="ds-messages">
        {messages.length === 0 && (
          <div className="ds-welcome">
            <div className="ds-welcome-icon">🤖</div>
            <h3>Ciao! Sono DeepSeek AI</h3>
            <p>Posso aiutarti a:</p>
            <div className="ds-chips">
              <button className="ds-chip" onClick={() => setInput("Crea un appuntamento domani alle 14 per il cambio gomme")}>
                📅 Crea appuntamento
              </button>
              <button className="ds-chip" onClick={() => setInput("Scrivi un'email professionale per rinviare una riunione")}>
                ✉️ Redigi email
              </button>
              <button className="ds-chip" onClick={() => { readCurrentEmail(); }}>
                📧 Analizza questa email
              </button>
            </div>
          </div>
        )}

        {messages.map((msg, i) => (
          <div key={i} className={`ds-message ds-message--${msg.role}`}>
            {msg.role === "assistant" && <div className="ds-avatar">DS</div>}
            <div className="ds-bubble">
              <pre className="ds-text">{renderMessageContent(msg)}</pre>
            </div>
          </div>
        ))}

        {loading && (
          <div className="ds-message ds-message--assistant">
            <div className="ds-avatar">DS</div>
            <div className="ds-bubble ds-bubble--loading">
              <span></span><span></span><span></span>
            </div>
          </div>
        )}

        {/* Action card: Calendario */}
        {pendingCalendar && !loading && (
          <div className="ds-action-card ds-action-card--calendar">
            <div className="ds-action-icon">📅</div>
            <div className="ds-action-info">
              <strong>{pendingCalendar.subject}</strong>
              <span>{formatDateIT(pendingCalendar.start!)} → {formatDateIT(pendingCalendar.end!)}</span>
              {pendingCalendar.location && <span>📍 {pendingCalendar.location}</span>}
            </div>
            <div className="ds-action-buttons">
              <button className="ds-btn ds-btn-primary ds-btn-sm" onClick={() => createCalendarEvent(pendingCalendar)}>
                Crea nel Calendario
              </button>
              <button className="ds-btn ds-btn-ghost ds-btn-sm" onClick={() => setPendingCalendar(null)}>
                Ignora
              </button>
            </div>
          </div>
        )}

        {/* Action card: Email */}
        {pendingEmail && !loading && (
          <div className="ds-action-card ds-action-card--email">
            <div className="ds-action-icon">✉️</div>
            <div className="ds-action-info">
              <strong>{pendingEmail.subject || "Bozza email"}</strong>
              {pendingEmail.to && <span>A: {pendingEmail.to}</span>}
            </div>
            <div className="ds-action-buttons">
              <button className="ds-btn ds-btn-primary ds-btn-sm" onClick={() => insertEmailBody(pendingEmail)}>
                Inserisci nell'email
              </button>
              <button className="ds-btn ds-btn-ghost ds-btn-sm" onClick={() => setPendingEmail(null)}>
                Ignora
              </button>
            </div>
          </div>
        )}

        <div ref={messagesEndRef} />
      </div>

      {/* Input */}
      <div className="ds-input-area">
        <textarea
          ref={inputRef}
          className="ds-textarea"
          placeholder="Scrivi un messaggio... (es: 'Crea appuntamento lunedì alle 10 per riunione cliente')"
          value={input}
          onChange={(e) => setInput(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === "Enter" && !e.shiftKey) {
              e.preventDefault();
              sendMessage();
            }
          }}
          rows={3}
          disabled={loading}
        />
        <button
          className={`ds-btn ds-btn-send ${loading ? "ds-btn--loading" : ""}`}
          onClick={sendMessage}
          disabled={loading || !input.trim()}
        >
          {loading ? "..." : "▶"}
        </button>
      </div>
      <p className="ds-footer-hint">Invio = invia &nbsp;|&nbsp; Shift+Invio = a capo</p>
    </div>
  );
}

# DeepSeek AI Assistant per Outlook

Chat con DeepSeek AI direttamente nel pannello laterale di Outlook.  
Crea appuntamenti nel calendario, redigi email, analizza messaggi — tutto con linguaggio naturale.

---

## Funzionalità

- 💬 **Chat AI** con DeepSeek direttamente in Outlook
- 📅 **Crea appuntamenti** nel calendario con linguaggio naturale  
  *(es. "domani alle 14 cambio gomme" → apre il form precompilato)*
- ✉️ **Redigi email** professionali o rispondi a messaggi
- 📧 **Importa email corrente** nel contesto della chat
- 🔑 **API key tua** — nessun server intermedio, privacy garantita

---

## Prerequisiti

- Node.js 18+ ([nodejs.org](https://nodejs.org))
- Microsoft 365 (Outlook desktop o web)
- API key DeepSeek ([platform.deepseek.com](https://platform.deepseek.com))

---

## Installazione e avvio (sviluppo)

```bash
# 1. Installa le dipendenze
npm install

# 2. Installa i certificati HTTPS self-signed (richiesto da Office)
npx office-addin-dev-certs install

# 3. Avvia il dev server
npm run dev-server
```

Il server gira su `https://localhost:3000`.

---

## Carica l'add-in in Outlook

### Outlook Desktop (Classic o New)

1. Apri Outlook
2. Vai su **Home → Gestisci componenti aggiuntivi** (o "Get Add-ins")
3. Scegli **"Aggiungi da file"** (Add from file) oppure **"Componenti aggiuntivi personali"**
4. Carica il file `manifest.xml` dalla cartella del progetto
5. Chiudi e riapri Outlook
6. Troverai il pulsante **"DeepSeek AI"** nella ribbon

### Outlook Web (OWA)

1. Apri [outlook.office.com](https://outlook.office.com)
2. Clicca su un'email → ⋯ menu → **"Scarica componenti aggiuntivi"**
3. Vai su **"Componenti aggiuntivi personali"** → **"Aggiungi da file"**
4. Carica `manifest.xml`

---

## Prima configurazione

Al primo avvio ti verrà chiesta la **API key DeepSeek**:

1. Vai su [platform.deepseek.com/api_keys](https://platform.deepseek.com/api_keys)
2. Crea una nuova chiave API
3. Incollala nel campo apposito nell'add-in
4. La chiave viene salvata nel localStorage del browser — non viene mai inviata a server terzi

---

## Esempi di utilizzo

### Creare un appuntamento
```
"Crea un appuntamento lunedì prossimo alle 10 per la riunione con il cliente Rossi, 
 presso la nostra sede, durata 2 ore"
```

### Redigere un'email
```
"Scrivi un'email professionale per chiedere un incontro a Marco Bianchi, 
 CEO di ACME srl, per presentare la nostra soluzione Vault"
```

### Analizzare un'email
```
[clicca 📧 per importare l'email corrente]
"Riassumi questa email e suggerisci una risposta appropriata"
```

---

## Build produzione

```bash
npm run build
```

L'output è nella cartella `dist/`. Per usarlo in produzione:
1. Pubblica la cartella `dist/` su un hosting HTTPS (es. Azure Static Web Apps, Netlify)
2. Aggiorna i riferimenti `https://localhost:3000` nel `manifest.xml` con il tuo dominio
3. Carica il `manifest.xml` aggiornato in Outlook

---

## Struttura progetto

```
deepseek-outlook-addin/
├── manifest.xml          # Configurazione add-in per Office
├── src/
│   ├── taskpane/
│   │   ├── index.tsx     # Entry point React
│   │   ├── App.tsx       # Componente principale (chat + logica)
│   │   ├── app.css       # Stili
│   │   └── taskpane.html # HTML shell
│   └── commands/
│       └── commands.ts   # Stub comandi ribbon
├── assets/               # Icone
├── webpack.config.js
├── tsconfig.json
└── package.json
```

---

## Note privacy

- La API key è salvata nel `localStorage` del browser, mai trasmessa a terzi
- I messaggi vengono inviati **direttamente** all'API di DeepSeek (`api.deepseek.com`)
- Nessun server intermedio o proxy
- Il contenuto delle email viene condiviso con DeepSeek solo se esplicitamente importato

---

## Licenza

MIT

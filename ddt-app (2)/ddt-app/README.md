# Lettore DDT – 21 House of Stories

App React per la lettura automatica di DDT, fatture e moduli ordine interni.

## Funzionalità
- Legge PDF (anche scansioni), foto (JPG/PNG), Excel e CSV
- Parser dedicato per i moduli ordine interni 21HOS (C&T, DAC, ecc.)
- Supporto multi-AI: Claude, GPT-4o, Gemini
- Dizionario mapping DDT → voci Seltz con auto-suggest
- Export/Import dizionario in JSON

---

## Come pubblicare su Vercel (gratis, 10 minuti)

### 1. Prepara il codice su GitHub
1. Vai su **github.com** → crea un account se non ce l'hai
2. Crea un nuovo repository → chiamalo `ddt-reader`
3. Carica tutti i file di questa cartella nel repository

### 2. Pubblica su Vercel
1. Vai su **vercel.com** → accedi con GitHub
2. Clicca **"Add New Project"**
3. Seleziona il repository `ddt-reader`
4. Lascia tutte le impostazioni di default → clicca **"Deploy"**
5. Dopo 1-2 minuti l'app è online su un URL tipo `ddt-reader.vercel.app`

### 3. Dominio personalizzato (opzionale)
In Vercel → Settings → Domains → aggiungi `ddt.21hos.com` o simile.

---

## Configurazione AI nell'app
Una volta aperta l'app, vai su **⚙ Impostazioni** e inserisci la tua API key:

| Provider | Dove prendere la key | Costo per DDT |
|---|---|---|
| Claude (Anthropic) | console.anthropic.com | ~€0,02–0,05 |
| GPT-4o (OpenAI) | platform.openai.com | ~€0,01–0,04 |
| Gemini Flash (Google) | aistudio.google.com | Gratuito fino a 1500/giorno |

La key viene salvata nel browser locale — non passa per nessun server.

---

## Sviluppo locale
```bash
npm install
npm run dev
```
Apri http://localhost:5173

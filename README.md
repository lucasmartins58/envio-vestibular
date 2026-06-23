# Vestibular WhatsApp Campaign Sender

A Node.js automation tool that sends **scheduled WhatsApp messages** to a contact
list, built to support the admissions ("vestibular") campaign of a higher-education
institution. It picks the message scheduled for the current date and sends it to
every contact in the spreadsheet — automatically skipping anyone who already
received that day's message.

> Built with [whatsapp-web.js](https://github.com/pedroslopez/whatsapp-web.js).
> No contact data, WhatsApp session, or runtime state is included in this
> repository — see [Privacy & safety](#privacy--safety).

## Features

- **Date-driven campaigns** — messages are keyed by date (`YYYY-MM-DD`); on each
  run the script sends the message scheduled for today.
- **No duplicates** — everyone who already received a given date's message is
  skipped (tracked in `enviados.json`), so the job is safe to re-run.
- **Resilient** — if it stops halfway, just run it again; it continues where it
  left off.
- **Phone-number normalization** — cleans and standardizes Brazilian numbers,
  inserts the 9th digit when missing, and assumes a default area code (DDD).
- **Personalization** — `{primeiro_nome}` and `{nome}` placeholders are replaced
  with each contact's name.
- **Anti-block pacing** — randomized delays between messages plus longer pauses
  between batches to mimic human behavior and reduce the risk of being blocked.
- **Dry-run mode** — preview valid/invalid numbers and a message sample without
  sending anything.
- **CSV report** — generates `relatorio_<date>.csv` with the result of each send.

## Tech stack

Node.js · whatsapp-web.js · xlsx · qrcode / qrcode-terminal

## How it works

1. Reads contacts from `contatos.xlsx` (columns: `Nome Completo`, `Telefone`).
2. Determines today's date (America/Sao_Paulo timezone) and picks the matching
   message from the `CAMPANHA` config block.
3. Normalizes each phone number and builds the personalized message.
4. Sends via WhatsApp Web, pacing the sends and skipping already-notified contacts.
5. Writes a per-run CSV report.

## Usage

```bash
npm install

# Preview only — does not send anything
node enviar.js --simular

# Send today's scheduled message
node enviar.js

# Force a specific date's message
node enviar.js 2026-06-16
```

On the first real run, scan the QR code shown in the terminal
(WhatsApp → Linked devices) to authenticate. The session is remembered afterward.

## Privacy & safety

This repository intentionally **excludes** all sensitive material via
`.gitignore`:

- `.wwebjs_auth/` and `.wwebjs_cache/` — the logged-in WhatsApp session
- `contatos.xlsx` — the contact list (personal data)
- `enviados.json`, `qrcode.png`, `relatorio_*.csv` — runtime state and reports

To run it, supply your own `contatos.xlsx` with the columns above.

## Author

Lucas Martins Cintra Vieira — Systems Development Analyst

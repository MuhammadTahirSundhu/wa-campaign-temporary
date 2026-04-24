# WA Campaign Sender

A single-page React app to send WhatsApp template messages via n8n webhooks.

## Features
- Upload contacts from CSV / XLSX / XLS (requires `Name` and `Contact` columns)
- Configure your n8n Webhook URL
- Create a campaign, select contacts, and send
- Sequential sending with **3–5 second random delay** between each contact (Meta API rate-limit safe)
- Live progress tracker with per-contact status (Pending → Sending → Sent / Failed)

## Deploy to Vercel (fastest way)

### Option A — Vercel CLI
```bash
npm install
npm run build
npx vercel --prod
```

### Option B — Vercel Dashboard (no CLI)
1. Push this folder to a GitHub repo
2. Go to https://vercel.com/new
3. Import the repo → Vercel auto-detects Vite → click **Deploy**

## Local dev
```bash
npm install
npm run dev
```

## n8n Webhook Contract

**POST** `<your-webhook-url>`

Request body:
```json
{
  "campaign": "Campaign Name",
  "name": "John Doe",
  "contact": "923001234567"
}
```

Expected response:
```json
{ "message": "accepted" }
```

Any other response marks the contact as **Failed**.

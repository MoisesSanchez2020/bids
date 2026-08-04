# Nor-Cal Bid Automation

A local single-page application that:

- Accepts bid photos or PDFs.
- Uses OpenAI to extract bid information.
- Requires human review and preserves exact wording codes.
- Creates an editable Word budget worksheet.
- Saves/searches a local bid history.
- Connects to Microsoft 365 with OAuth device sign-in.
- Sends the Word file through Outlook and saves it in Sent Items.

## Install

```bash
npm install
npm run install:all
cp .env.example server/.env
npm run dev
```

Open `http://localhost:5173`.

## Environment file

Edit `server/.env`:

```env
OPENAI_API_KEY=your-key
OPENAI_MODEL=gpt-4.1-mini
PORT=4000
MICROSOFT_CLIENT_ID=your-application-client-id
MICROSOFT_TENANT_ID=organizations
EMAIL_FROM=moises@norcal-scaffolding.com
DEFAULT_CC=office@norcal-scaffolding.com
```

## Microsoft Entra setup

1. In Microsoft Entra admin center, create an App Registration named `Nor-Cal Bid Automation`.
2. Copy the **Application (client) ID** into `MICROSOFT_CLIENT_ID`.
3. Under **Authentication**, enable **Allow public client flows**.
4. Under **API permissions**, add delegated Microsoft Graph permissions:
   - `User.Read`
   - `Mail.Send`
5. Restart the app, click **Connect Microsoft Outlook**, open the displayed Microsoft link, and enter the displayed code.

No Outlook password belongs in `.env`.

## Storage

Saved bid history and the Microsoft token cache are stored locally under `server/.data/`. This folder is ignored by Git and should be protected like company data.

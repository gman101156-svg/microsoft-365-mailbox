# Microsoft 365 mailbox starter

Includes `contacts_email_list.csv` (unique email addresses extracted from your Google Contacts export) and a Node.js starter for Microsoft sign-in plus delegated Microsoft Graph mailbox access.

**Important:** These are contact addresses, not verified Microsoft 365 mailboxes. The CSV does not log anyone in. Each mailbox owner must authenticate with Microsoft. Keep this repository private because the CSV contains personal contact information. Never commit passwords, recovery codes, or `.env` secrets.

## Setup
1. Register an app in Microsoft Entra admin center.
2. Add Web redirect URI `http://localhost:3000/redirect`.
3. Add Microsoft Graph delegated permissions `User.Read` and `Mail.Read`; admin consent may be required.
4. Create a client secret. Copy `.env.example` to `.env` and fill in the values. Never commit `.env`.
5. Install Node.js 20+, then run `npm install` and `npm start`.
6. Open `http://localhost:3000` and sign in.

This is a local-development starter, not production-ready. Before deployment add CSRF/state validation, HTTPS, secure persistent sessions, protected token caching, rate limiting, and robust sign-out.

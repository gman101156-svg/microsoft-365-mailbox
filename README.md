# Microsoft 365 Mailbox Starter

Local Node.js app that lets a user sign in with Microsoft (work, school, or personal account) and view the 10 most recent messages from their mailbox using Microsoft Graph.

Includes `contacts_email_list.csv` (unique emails extracted from a Google Contacts export).

> **Important**
> - The 121 addresses in the CSV are **contacts only** — not verified Microsoft 365 mailboxes.
> - This application **never** collects or stores passwords.
> - Each mailbox owner must sign in themselves through Microsoft.
> - Keep this repository **private**.
> - Never commit the `.env` file or any secrets.

---

## Quick Start (Fix Everything Checklist)

1. **Register the app** in [Microsoft Entra admin center](https://entra.microsoft.com)
   - New registration → name it anything
   - Supported account types: **Accounts in any organizational directory and personal Microsoft accounts**
   - Redirect URI (Web): `http://localhost:3000/redirect`  ← must be exact
2. Copy the **Application (client) ID**
3. Create a **Client secret** → copy the **Value** (not the Secret ID)
4. Add delegated permissions: `User.Read` + `Mail.Read` (grant admin consent if possible)
5. On your machine:

```bash
git clone https://github.com/gman101156-svg/microsoft-365-mailbox-starter.git
cd microsoft-365-mailbox-starter
cp .env.example .env
```

6. Edit `.env`:

```env
CLIENT_ID=your-real-client-id
CLIENT_SECRET=your-real-secret-value
TENANT_ID=common
REDIRECT_URI=http://localhost:3000/redirect
SESSION_SECRET=any-long-random-string
PORT=3000
```

7. Run:

```bash
npm install
npm start
```

8. Open http://localhost:3000 → **Sign in with Microsoft**

---

## Common Problems & Fixes

| Error / Symptom | Fix |
|-----------------|-----|
| `Missing required environment variables` | Create `.env` from `.env.example` and fill in real values |
| `AADSTS50011: The reply URL specified...` | Redirect URI must be **exactly** `http://localhost:3000/redirect` (no trailing slash, http not https) |
| `invalid_client` or secret related | You copied the Secret **ID** instead of the Secret **Value**, or the secret expired |
| Graph returns 403 / "Mail.Read" | Add the `Mail.Read` delegated permission and re-consent (or grant admin consent) |
| Works for work accounts but not personal | Keep `TENANT_ID=common` |
| Session disappears after restart | Normal — sessions are stored in memory only |
| `npm start` fails on Node version | Use Node.js 20 or newer |

---

## Detailed Setup

### 1. App Registration (Microsoft Entra)

1. Go to https://entra.microsoft.com → **Identity** → **Applications** → **App registrations** → **New registration**
2. Name: `M365 Mailbox Starter`
3. Supported account types: **Accounts in any organizational directory and personal Microsoft accounts**
4. Redirect URI → Platform **Web** → `http://localhost:3000/redirect`
5. Register

**Copy:**
- Application (client) ID → `CLIENT_ID`

**Create secret:**
- Certificates & secrets → New client secret → copy the **Value** immediately

**Permissions:**
- API permissions → Add → Microsoft Graph → Delegated → `User.Read` and `Mail.Read`
- Grant admin consent if available

### 2. Local configuration

```bash
cp .env.example .env
```

Fill in the values. Generate a strong session secret if you want:

```bash
node -e "console.log(require('crypto').randomBytes(32).toString('hex'))"
```

### 3. Run

```bash
npm install
npm start
```

---

## Project structure

```
├── server.js                 # Express + MSAL + Graph
├── public/index.html         # Landing page
├── contacts_email_list.csv   # 121 contact emails
├── .env.example
├── .gitignore
└── package.json
```

---

## Security notes

This is a **local development starter** only. Before any real use:

- Add proper CSRF/state validation (basic check is already present)
- Use HTTPS
- Use a real session store (Redis, etc.)
- Never log access tokens
- Rotate client secrets regularly

---

## License

Private use only. Do not make the repository public while it contains the contacts CSV.

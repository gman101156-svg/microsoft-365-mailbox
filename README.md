# Microsoft 365 Mailbox Starter

Local Node.js starter that lets a user sign in with Microsoft (work, school, or personal account) and read the top 10 messages from their mailbox via Microsoft Graph.

Includes `contacts_email_list.csv` — unique email addresses extracted from a Google Contacts export.

> **Important**  
> - The 121 addresses in the CSV are **contacts only**, not verified Microsoft 365 mailboxes.  
> - The application never collects or stores anyone’s password.  
> - Each mailbox owner must sign in themselves through Microsoft.  
> - Keep this repository **private** — the CSV contains personal contact information.  
> - Never commit `.env`, passwords, recovery codes, or client secrets.

---

## Prerequisites

- Node.js 20 or later
- A Microsoft account (personal, work, or school)
- Access to the [Microsoft Entra admin center](https://entra.microsoft.com) (or Azure portal → Microsoft Entra ID)

---

## 1. Register the application in Microsoft Entra

1. Go to **Microsoft Entra admin center** → **Identity** → **Applications** → **App registrations** → **New registration**.
2. Name it (e.g. `M365 Mailbox Starter`).
3. Supported account types:  
   - **Accounts in any organizational directory and personal Microsoft accounts** (multitenant + personal) → this matches `TENANT_ID=common`.
4. Redirect URI:  
   - Platform: **Web**  
   - URI: `http://localhost:3000/redirect`
5. Click **Register**.

### Copy these values
- **Application (client) ID** → `CLIENT_ID`
- **Directory (tenant) ID** → you can leave `TENANT_ID=common` (works for personal + work accounts)

### Create a client secret
1. In the app → **Certificates & secrets** → **New client secret**.
2. Add a description and choose an expiry.
3. Copy the **Value** immediately (it is shown only once) → `CLIENT_SECRET`.

### API permissions
1. **API permissions** → **Add a permission** → **Microsoft Graph** → **Delegated permissions**.
2. Add:
   - `User.Read`
   - `Mail.Read`
3. Click **Grant admin consent** if you are an admin (recommended for testing).  
   If you are not an admin, users will be prompted to consent on first sign-in.

---

## 2. Configure the project

```bash
cp .env.example .env
```

Edit `.env`:

```env
CLIENT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
CLIENT_SECRET=your-secret-value-here
TENANT_ID=common
REDIRECT_URI=http://localhost:3000/redirect
SESSION_SECRET=generate-a-long-random-string-here
PORT=3000
```

Generate a good `SESSION_SECRET` (example):

```bash
node -e "console.log(require('crypto').randomBytes(32).toString('hex'))"
```

---

## 3. Run

```bash
npm install
npm start
```

Open http://localhost:3000 → click **Sign in with Microsoft**.

After successful sign-in you will see the top 10 messages from the signed-in mailbox.

---

## Project structure

```
├── server.js              # Express + MSAL + Graph
├── public/index.html      # Simple landing page
├── contacts_email_list.csv
├── .env.example
├── .gitignore
└── package.json
```

---

## Common issues

| Problem | Solution |
|---------|----------|
| `AADSTS50011: The reply URL does not match` | Exact match required: `http://localhost:3000/redirect` (no trailing slash) |
| `invalid_client` / secret error | Client secret expired or copied incorrectly (Value, not Secret ID) |
| Graph returns 403 | `Mail.Read` not granted or user did not consent |
| Works only for work accounts | Keep `TENANT_ID=common` |
| Session lost on restart | Expected — sessions are in-memory only |

---

## Security notes (local starter only)

This is intentionally minimal for local development. Before any real deployment:

- Validate the `state` parameter (CSRF protection)
- Use HTTPS
- Switch to a proper session store (Redis, etc.)
- Never log tokens
- Add rate limiting and proper sign-out (token revocation)
- Rotate client secrets regularly

---

## License

Private use only. Do not make the repository public while it contains the contacts CSV.

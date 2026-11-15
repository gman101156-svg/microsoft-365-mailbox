require("dotenv").config();
const express = require("express");
const session = require("express-session");
const msal = require("@azure/msal-node");
const crypto = require("crypto");

const app = express();
const port = process.env.PORT || 3000;
const redirectUri = process.env.REDIRECT_URI || `http://localhost:${port}/redirect`;
const scopes = ["openid", "profile", "email", "User.Read", "Mail.Read"];

// Fail fast if required config is missing
if (!process.env.CLIENT_ID || !process.env.CLIENT_SECRET || !process.env.TENANT_ID) {
  console.error("\n❌ Missing required environment variables.");
  console.error("   1. Copy .env.example to .env");
  console.error("   2. Fill in CLIENT_ID, CLIENT_SECRET, and TENANT_ID from your Entra app registration");
  console.error("   3. Run the app again\n");
  process.exit(1);
}

const client = new msal.ConfidentialClientApplication({
  auth: {
    clientId: process.env.CLIENT_ID,
    authority: `https://login.microsoftonline.com/${process.env.TENANT_ID}`,
    clientSecret: process.env.CLIENT_SECRET,
  },
});

app.use(
  session({
    secret: process.env.SESSION_SECRET || crypto.randomBytes(32).toString("hex"),
    resave: false,
    saveUninitialized: false,
    cookie: {
      httpOnly: true,
      sameSite: "lax",
      secure: process.env.NODE_ENV === "production",
      maxAge: 60 * 60 * 1000, // 1 hour
    },
  })
);

app.use(express.static("public"));

function esc(s) {
  return String(s || "").replace(/[&<>"']/g, (c) =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])
  );
}

function errorPage(title, message) {
  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>${esc(title)}</title>
  <style>
    body { font-family: system-ui, sans-serif; max-width: 560px; margin: 3rem auto; padding: 0 1.5rem; }
    h1 { color: #c00; font-size: 1.4rem; }
    a { color: #0066cc; }
    pre { background: #f5f5f5; padding: 1rem; overflow-x: auto; font-size: 0.85rem; }
  </style>
</head>
<body>
  <h1>${esc(title)}</h1>
  <p>${esc(message)}</p>
  <p><a href="/">← Back to home</a> · <a href="/login">Try sign-in again</a></p>
</body>
</html>`;
}

app.get("/login", async (req, res) => {
  try {
    // Simple CSRF state
    const state = crypto.randomBytes(16).toString("hex");
    req.session.oauthState = state;

    const url = await client.getAuthCodeUrl({
      scopes,
      redirectUri,
      state,
    });
    res.redirect(url);
  } catch (e) {
    console.error("Login error:", e.message || e);
    res.status(500).send(errorPage(
      "Could not start sign-in",
      "Check that CLIENT_ID and TENANT_ID are correct in your .env file."
    ));
  }
});

app.get("/redirect", async (req, res) => {
  try {
    if (!req.query.code) {
      return res.status(400).send(errorPage(
        "Missing authorization code",
        "The redirect from Microsoft did not include a code. Try signing in again."
      ));
    }

    // Basic state check
    if (req.query.state && req.session.oauthState && req.query.state !== req.session.oauthState) {
      return res.status(400).send(errorPage(
        "Invalid state",
        "Possible CSRF or session expired. Please try signing in again."
      ));
    }

    const result = await client.acquireTokenByCode({
      code: req.query.code,
      scopes,
      redirectUri,
    });

    req.session.token = result.accessToken;
    req.session.user = {
      name: result.account?.name,
      email: result.account?.username,
    };
    delete req.session.oauthState;

    res.redirect("/mail");
  } catch (e) {
    console.error("Token acquisition error:", e.message || e);
    res.status(500).send(errorPage(
      "Sign-in failed",
      "Common causes: wrong redirect URI (must be exactly http://localhost:3000/redirect), " +
      "expired or incorrect client secret, or missing Mail.Read permission / consent."
    ));
  }
});

app.get("/mail", async (req, res) => {
  if (!req.session.token) return res.redirect("/login");

  try {
    const response = await fetch(
      "https://graph.microsoft.com/v1.0/me/messages?$top=10&$select=subject,from,receivedDateTime,isRead&$orderby=receivedDateTime desc",
      {
        headers: { Authorization: `Bearer ${req.session.token}` },
      }
    );

    if (!response.ok) {
      const text = await response.text();
      console.error("Graph error:", response.status, text);
      return res.status(response.status).send(errorPage(
        `Microsoft Graph error (${response.status})`,
        "Make sure the app registration has the Mail.Read delegated permission and that you consented when signing in."
      ));
    }

    const data = await response.json();
    const user = req.session.user || {};

    const rows = (data.value || [])
      .map((m) => {
        const from = m.from?.emailAddress?.address || "(unknown)";
        const subject = m.subject || "(No subject)";
        const date = m.receivedDateTime
          ? new Date(m.receivedDateTime).toLocaleString()
          : "";
        const unread = m.isRead === false ? ' <span style="color:#c00;font-weight:600">(unread)</span>' : "";
        return `<li>
          <div style="font-weight:600">${esc(subject)}${unread}</div>
          <div style="font-size:0.9rem;color:#555;margin-top:0.25rem">From: ${esc(from)} · ${esc(date)}</div>
        </li>`;
      })
      .join("");

    res.send(`<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Mailbox</title>
  <style>
    body { font-family: system-ui, -apple-system, sans-serif; max-width: 720px; margin: 2rem auto; padding: 0 1.25rem; color: #222; }
    h1 { font-size: 1.5rem; margin-bottom: 0.25rem; }
    .meta { color: #555; margin-bottom: 1.5rem; }
    ul { list-style: none; padding: 0; margin: 0; }
    li { padding: 0.9rem 0; border-bottom: 1px solid #eee; }
    a { color: #0066cc; text-decoration: none; }
    a:hover { text-decoration: underline; }
  </style>
</head>
<body>
  <h1>Mailbox</h1>
  <p class="meta">Signed in as <strong>${esc(user.name || user.email)}</strong> · <a href="/logout">Sign out</a></p>
  <ul>${rows || "<li>No messages found.</li>"}</ul>
</body>
</html>`);
  } catch (e) {
    console.error("Mail page error:", e);
    res.status(500).send(errorPage("Could not load mailbox", "An unexpected error occurred while calling Microsoft Graph."));
  }
});

app.get("/logout", (req, res) => {
  req.session.destroy(() => res.redirect("/"));
});

app.listen(port, () => {
  console.log(`\n✅ Server running → http://localhost:${port}`);
  console.log(`   Redirect URI must match exactly: ${redirectUri}\n`);
});

require("dotenv").config();
const express = require("express");
const session = require("express-session");
const msal = require("@azure/msal-node");

const app = express();
const port = process.env.PORT || 3000;
const redirectUri = process.env.REDIRECT_URI || `http://localhost:${port}/redirect`;
const scopes = ["openid", "profile", "email", "User.Read", "Mail.Read"];

if (!process.env.CLIENT_ID || !process.env.CLIENT_SECRET || !process.env.TENANT_ID) {
  console.error("Missing required environment variables.");
  console.error("Copy .env.example to .env and fill in CLIENT_ID, CLIENT_SECRET, and TENANT_ID.");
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
    secret: process.env.SESSION_SECRET || "change-before-deploy-please",
    resave: false,
    saveUninitialized: false,
    cookie: {
      httpOnly: true,
      sameSite: "lax",
      secure: process.env.NODE_ENV === "production",
    },
  })
);

app.use(express.static("public"));

// Escape helper for HTML
function esc(s) {
  return String(s || "").replace(/[&<>"']/g, (c) =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])
  );
}

app.get("/login", async (req, res) => {
  try {
    const url = await client.getAuthCodeUrl({
      scopes,
      redirectUri,
      state: "signin",
    });
    res.redirect(url);
  } catch (e) {
    console.error("Login error:", e);
    res.status(500).send("Could not start Microsoft sign-in. Check CLIENT_ID and TENANT_ID.");
  }
});

app.get("/redirect", async (req, res) => {
  try {
    if (!req.query.code) {
      return res.status(400).send("Missing authorization code. Try signing in again.");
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
    res.redirect("/mail");
  } catch (e) {
    console.error("Token acquisition error:", e);
    res
      .status(500)
      .send(
        "Sign-in failed. Common causes: wrong redirect URI, expired client secret, or missing consent for Mail.Read."
      );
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
      return res
        .status(response.status)
        .send(
          `Microsoft Graph request failed (${response.status}). ` +
            `Make sure the app has the Mail.Read delegated permission and the user has consented.`
        );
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
        const unread = m.isRead === false ? " <strong>(unread)</strong>" : "";
        return `<li><b>${esc(subject)}</b>${unread}<br><small>From: ${esc(from)} · ${esc(date)}</small></li>`;
      })
      .join("");

    res.send(`<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Mailbox</title>
  <style>
    body { font-family: system-ui, sans-serif; max-width: 720px; margin: 2rem auto; padding: 0 1rem; }
    ul { list-style: none; padding: 0; }
    li { padding: 0.75rem 0; border-bottom: 1px solid #eee; }
    a { color: #0066cc; }
  </style>
</head>
<body>
  <h1>Mailbox</h1>
  <p>Signed in as <strong>${esc(user.name || user.email)}</strong></p>
  <p><a href="/logout">Sign out</a></p>
  <ul>${rows || "<li>No messages found.</li>"}</ul>
</body>
</html>`);
  } catch (e) {
    console.error("Mail page error:", e);
    res.status(500).send("Could not load mailbox.");
  }
});

app.get("/logout", (req, res) => {
  req.session.destroy(() => res.redirect("/"));
});

app.listen(port, () => {
  console.log(`Server running → http://localhost:${port}`);
  console.log(`Redirect URI must be exactly: ${redirectUri}`);
});

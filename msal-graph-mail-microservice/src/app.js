require('dotenv').config();
const express = require('express');
const session = require('express-session');
const msal = require('@azure/msal-node');
const fetch = require('node-fetch');
const bodyParser = require('body-parser');
const crypto = require('crypto');

const {
  CLIENT_ID, CLIENT_SECRET, TENANT_ID, REDIRECT_URI, SESSION_SECRET, PORT, ENABLE_PKCE
} = process.env;

const SERVER_PORT = PORT || 3000;

if (!CLIENT_ID || !TENANT_ID || !REDIRECT_URI || !SESSION_SECRET) {
  console.warn('Missing one or more required env vars. Copy .env.example -> .env and fill values.');
}

const msalConfig = {
  auth: {
    clientId: CLIENT_ID || '<client-id>',
    authority: `https://login.microsoftonline.com/${TENANT_ID || 'common'}`,
    clientSecret: CLIENT_SECRET || undefined
  }
};

const cca = new msal.ConfidentialClientApplication(msalConfig);

const app = express();
app.use(bodyParser.json());
app.use(session({
  secret: SESSION_SECRET || 'keyboard cat',
  resave: false,
  saveUninitialized: false,
  cookie: { secure: false }
}));

const SCOPES = ["User.Read", "offline_access", "Mail.ReadWrite", "Mail.Send"];

// helpers
function base64UrlEncode(buffer) {
  return buffer.toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}
function generateCodeVerifier(len = 64) {
  return base64UrlEncode(crypto.randomBytes(len));
}
function generateCodeChallenge(verifier) {
  const hash = crypto.createHash('sha256').update(verifier).digest();
  return base64UrlEncode(hash);
}

async function callGraph(endpoint, method='GET', accessToken, body) {
  const url = `https://graph.microsoft.com/v1.0${endpoint}`;
  const opts = { method, headers: { Authorization: `Bearer ${accessToken}`, 'Content-Type': 'application/json' } };
  if (body) opts.body = JSON.stringify(body);
  const r = await fetch(url, opts);
  if (!r.ok) {
    const text = await r.text();
    const err = new Error(`Graph call failed ${r.status} ${r.statusText}: ${text}`);
    err.status = r.status;
    throw err;
  }
  if (r.status === 204) return null;
  return await r.json();
}

// Home
app.get('/', (req, res) => {
  res.send(`<h3>MSAL Graph Mail Microservice</h3>
    <ul>
      <li><a href="/auth">Sign in (delegated, confidential)</a></li>
      <li><a href="/auth/pkce">Sign in with PKCE (demo)</a></li>
      <li><a href="/token/cc">Get App Token (client credentials)</a></li>
      <li><a href="/messages/unread">List unread (delegated, requires sign-in)</a></li>
      <li><a href="/messages/unread/app?user=UPN">List unread (application token) - provide user query param</a></li>
    </ul>`);
});

// Delegated auth (confidential client) - auth code flow
app.get('/auth', async (req, res) => {
  const authCodeUrlParameters = {
    scopes: SCOPES,
    redirectUri: REDIRECT_URI
  };
  try {
    const authUrl = await cca.getAuthCodeUrl(authCodeUrlParameters);
    res.redirect(authUrl);
  } catch (err) {
    console.error(err);
    res.status(500).send(err.message);
  }
});

// Delegated auth with PKCE (demo)
app.get('/auth/pkce', async (req, res) => {
  if (! (ENABLE_PKCE && ENABLE_PKCE.toLowerCase() === 'true')) {
    return res.status(400).send('PKCE demo disabled. Set ENABLE_PKCE=true in .env to enable.');
  }
  const codeVerifier = generateCodeVerifier(64);
  const codeChallenge = generateCodeChallenge(codeVerifier);
  // store verifier in session for token exchange
  req.session.codeVerifier = codeVerifier;
  const authCodeUrlParameters = {
    scopes: SCOPES,
    redirectUri: REDIRECT_URI,
    codeChallenge,
    codeChallengeMethod: 'S256'
  };
  try {
    const authUrl = await cca.getAuthCodeUrl(authCodeUrlParameters);
    res.redirect(authUrl);
  } catch (err) {
    console.error(err);
    res.status(500).send(err.message);
  }
});

// Redirect / callback for both flows
app.get('/redirect', async (req, res) => {
  const tokenRequest = {
    code: req.query.code,
    scopes: SCOPES,
    redirectUri: REDIRECT_URI
  };
  // If pkce verifier exists in session, include it
  if (req.session && req.session.codeVerifier) {
    tokenRequest.codeVerifier = req.session.codeVerifier;
    // remove verifier after use
    delete req.session.codeVerifier;
  }
  try {
    const response = await cca.acquireTokenByCode(tokenRequest);
    req.session.account = response.account;
    req.session.accessToken = response.accessToken;
    res.send(`<p>Signed in as ${response.account.username}</p><p><a href="/">Home</a></p>`);
  } catch (err) {
    console.error(err);
    res.status(500).send('Token acquisition failed: ' + err.message);
  }
});

// Sign out
app.get('/signout', (req, res) => {
  req.session.destroy(() => res.send('Signed out. <a href="/">Home</a>')));
});

// Ensure signed in middleware
function ensureSignedIn(req, res, next) {
  if (!req.session || !req.session.accessToken) {
    return res.status(401).json({ error: 'User not signed in. Use /auth first.' });
  }
  next();
}

// Delegated: list unread messages (me)
app.get('/messages/unread', ensureSignedIn, async (req, res) => {
  try {
    const q = "/me/mailFolders/Inbox/messages?$filter=isRead+ne+true&$select=id,subject,from,receivedDateTime,bodyPreview&$top=50";
    const data = await callGraph(q, 'GET', req.session.accessToken);
    res.json(data);
  } catch (err) {
    console.error(err);
    res.status(err.status || 500).json({ error: err.message });
  }
});

// Delegated: extract OTPs
app.get('/messages/otp', ensureSignedIn, async (req, res) => {
  try {
    const q = "/me/mailFolders/Inbox/messages?$filter=isRead+ne+true&$select=id,subject,bodyPreview,receivedDateTime&$top=50";
    const data = await callGraph(q, 'GET', req.session.accessToken);
    const messages = data.value || [];
    const otps = [];
    const codeRegex = /\b(\d{4,8})\b/g;
    for (const m of messages) {
      const text = (m.subject||'') + '\n' + (m.bodyPreview||'');
      let match;
      while ((match = codeRegex.exec(text)) !== null) {
        otps.push({ messageId: m.id, code: match[1], subject: m.subject, receivedDateTime: m.receivedDateTime });
      }
    }
    res.json({ otps });
  } catch (err) {
    console.error(err);
    res.status(err.status || 500).json({ error: err.message });
  }
});

// Client credentials: get app token (scopes = .default)
app.get('/token/cc', async (req, res) => {
  try {
    const clientCredentialRequest = {
      scopes: ["https://graph.microsoft.com/.default"]
    };
    const response = await cca.acquireTokenByClientCredential(clientCredentialRequest);
    res.json(response);
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: err.message });
  }
});

// Application-mode: list unread for a specific user
app.get('/messages/unread/app', async (req, res) => {
  try {
    const user = req.query.user;
    if (!user) return res.status(400).json({ error: 'Provide ?user=user@domain.com' });
    const clientCredentialRequest = { scopes: ["https://graph.microsoft.com/.default"] };
    const tokenRes = await cca.acquireTokenByClientCredential(clientCredentialRequest);
    const token = tokenRes.accessToken;
    const q = `/users/${encodeURIComponent(user)}/mailFolders/Inbox/messages?$filter=isRead+ne+true&$select=id,subject,from,receivedDateTime,bodyPreview&$top=50`;
    const data = await callGraph(q, 'GET', token);
    res.json(data);
  } catch (err) {
    console.error(err);
    res.status(err.status || 500).json({ error: err.message });
  }
});

// Application-mode: extract OTPs for user
app.get('/messages/otp/app', async (req, res) => {
  try {
    const user = req.query.user;
    if (!user) return res.status(400).json({ error: 'Provide ?user=user@domain.com' });
    const tokenRes = await cca.acquireTokenByClientCredential({ scopes: ["https://graph.microsoft.com/.default"] });
    const token = tokenRes.accessToken;
    const q = `/users/${encodeURIComponent(user)}/mailFolders/Inbox/messages?$filter=isRead+ne+true&$select=id,subject,bodyPreview,receivedDateTime&$top=50`;
    const data = await callGraph(q, 'GET', token);
    const messages = data.value || [];
    const otps = [];
    const codeRegex = /\b(\d{4,8})\b/g;
    for (const m of messages) {
      const text = (m.subject||'') + '\n' + (m.bodyPreview||'');
      let match;
      while ((match = codeRegex.exec(text)) !== null) {
        otps.push({ messageId: m.id, code: match[1], subject: m.subject, receivedDateTime: m.receivedDateTime });
      }
    }
    res.json({ otps });
  } catch (err) {
    console.error(err);
    res.status(err.status || 500).json({ error: err.message });
  }
});

// Other helpful endpoints: mark read, delete, send (both modes simplified)
app.patch('/messages/:id/read', async (req, res) => {
  try {
    const mode = req.query.mode || 'delegated';
    if (mode === 'delegated') {
      if (!req.session || !req.session.accessToken) return res.status(401).json({ error: 'Sign in via /auth first for delegated mode.' });
      await callGraph(`/me/messages/${req.params.id}`, 'PATCH', req.session.accessToken, { isRead: true });
      return res.json({ ok: true });
    } else {
      const user = req.query.user;
      if (!user) return res.status(400).json({ error: 'Provide ?user=' });
      const tokenRes = await cca.acquireTokenByClientCredential({ scopes: ["https://graph.microsoft.com/.default"] });
      await callGraph(`/users/${encodeURIComponent(user)}/messages/${req.params.id}`, 'PATCH', tokenRes.accessToken, { isRead: true });
      return res.json({ ok: true });
    }
  } catch (err) {
    console.error(err);
    res.status(err.status || 500).json({ error: err.message });
  }
});

app.delete('/messages/:id', async (req, res) => {
  try {
    const mode = req.query.mode || 'delegated';
    if (mode === 'delegated') {
      if (!req.session || !req.session.accessToken) return res.status(401).json({ error: 'Sign in via /auth first for delegated mode.' });
      await callGraph(`/me/messages/${req.params.id}`, 'DELETE', req.session.accessToken);
      return res.json({ ok: true });
    } else {
      const user = req.query.user;
      if (!user) return res.status(400).json({ error: 'Provide ?user=' });
      const tokenRes = await cca.acquireTokenByClientCredential({ scopes: ["https://graph.microsoft.com/.default"] });
      await callGraph(`/users/${encodeURIComponent(user)}/messages/${req.params.id}`, 'DELETE', tokenRes.accessToken);
      return res.json({ ok: true });
    }
  } catch (err) {
    console.error(err);
    res.status(err.status || 500).json({ error: err.message });
  }
});

app.post('/messages/send', async (req, res) => {
  try {
    const { to, subject, body, mode='delegated', user } = req.body;
    if (!to || !subject || !body) return res.status(400).json({ error: 'to, subject, body required' });
    const mail = {
      message: {
        subject,
        body: { contentType: 'Text', content: body },
        toRecipients: [{ emailAddress: { address: to } }]
      },
      saveToSentItems: true
    };
    if (mode === 'delegated') {
      if (!req.session || !req.session.accessToken) return res.status(401).json({ error: 'Sign in via /auth first for delegated mode.' });
      await callGraph('/me/sendMail', 'POST', req.session.accessToken, mail);
      return res.json({ ok: true });
    } else {
      // send on behalf of a user with application token (requires appropriate app permissions)
      if (!user) return res.status(400).json({ error: 'Provide user when mode=app' });
      const tokenRes = await cca.acquireTokenByClientCredential({ scopes: ["https://graph.microsoft.com/.default"] });
      // Using sendMail with /users/{id}/sendMail
      await callGraph(`/users/${encodeURIComponent(user)}/sendMail`, 'POST', tokenRes.accessToken, mail);
      return res.json({ ok: true });
    }
  } catch (err) {
    console.error(err);
    res.status(err.status || 500).json({ error: err.message });
  }
});

app.listen(SERVER_PORT, () => console.log(`Server listening http://localhost:${SERVER_PORT}`));

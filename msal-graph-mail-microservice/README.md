# MSAL Graph Mail Microservice (Delegated + Application flows)

This project is a **Node.js microservice** demonstrating several authentication flows with **MSAL Node** and calling **Microsoft Graph Mail** APIs:

Features:
- Authorization Code flow (delegated) — interactive sign-in. `/auth` → `/redirect`.
- PKCE demo for public clients — `/auth/pkce` → `/redirect` (shows how PKCE works).
- Client Credentials flow (application) — `/token/cc` obtains app token (suitable for agents that run server-side with a stored secret).
- Endpoints to: list unread messages, extract OTP codes, mark read, delete, send mail — available for both delegated and application modes.
- Postman collection included (`postman/msal-mail-microservice.postman_collection.json`) and environment (`postman/msal-mail-microservice.postman_environment.json`) showing how to test locally.

Important design notes
- **For agents / headless automation**: prefer **Client Credentials (application permissions)** if you can use admin-consented application permissions (e.g., `Mail.ReadWrite` application scope). This lets the microservice obtain tokens without interactive sign-in. However, application permissions grant access across mailboxes and require admin consent.
- **If you must act as a specific user** (delegated permissions): you need a user to sign in and consent. You can persist refresh tokens, but consider security and token lifetimes.
- **PKCE** is required for public clients (mobile, SPA) that cannot hold a client secret. For a server-side microservice that stores a client secret safely, PKCE is not required. The PKCE endpoints are included for demonstration and for integration with agents that cannot store secrets.

Quick start (local)
1. Copy `.env.example` -> `.env` and fill `CLIENT_ID`, `CLIENT_SECRET`, `TENANT_ID`, `REDIRECT_URI` and `SESSION_SECRET`.
2. `npm install`
3. `npm start`
4. Open `http://localhost:3000` and use the links:
   - `/auth` — interactive delegated sign-in (confidential client)
   - `/auth/pkce` — interactive delegated sign-in with PKCE
   - `/token/cc` — get an app token (server uses client credentials)
   - Use Postman collection to call `/messages/unread/app?user={target_user}` after hitting `/token/cc`.

Testing with Postman (recommended flow for agents)
- Use the `token/cc` request in the Postman collection to fetch an application token (client credentials). The microservice returns an access token you can copy into Bearer auth or the collection's environment will store it automatically if you run the collection with the included pre-request scripts.
- Use the `Messages - Unread (app)` request to list unread messages for a specific user (you must specify `user` query parameter like `user=user@contoso.com`).

Files of interest
- `src/app.js` — main microservice
- `postman/` — Postman collection + environment
- `README.md` — this file

Security reminder
- Never commit `.env` with secrets.
- If using client credentials (app permissions), restrict app permissions to the minimum needed and rotate secrets/certificates regularly.


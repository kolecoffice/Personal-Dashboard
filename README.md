# Personal Dashboard (web)

A sign-in shell for a private dashboard. It holds no data and no secrets.

- You sign in with Microsoft 365 (authorization code flow with PKCE, through MSAL.js).
- The dashboard's code and styles load from the signed-in user's own OneDrive, and its data is read and written there through Microsoft Graph, straight from the browser.
- `config.js` names the Entra app registration (client ID and tenant ID, which are public identifiers) and the OneDrive folder that holds the dashboard files.

Vendored libraries (MIT licence, see `vendor/`): `@azure/msal-browser` 4.30.0 and `exceljs` 4.4.0.

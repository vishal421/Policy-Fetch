# Prisma Browser Policy Exporter

Web app that exchanges a Prisma SASE service account for a bearer token, pulls all
Prisma Browser **Security policy** rules, and gives you an Excel file to download.

## Flow
1. `POST https://auth.apps.paloaltonetworks.com/oauth2/access_token` (client credentials, `scope=tsg_id:<TSG>`)
2. `GET /seb-api/v1/policy/security` (paginated list of rules and sections)
3. `GET /seb-api/v1/policy/security/rules/{id}` for every rule (full scope + controls)
4. JSON is flattened into `.xlsx` with sheets: **Security Rules**, **Controls**, **Export Info**

## Deploy on Render
1. Push this folder to a GitHub/GitLab repo.
2. Render Dashboard > New > Web Service > pick the repo.
3. Runtime `Node`, Build `npm install`, Start `npm start` (or use the included `render.yaml` as a Blueprint).
4. Open the `onrender.com` URL (HTTPS is automatic).

No environment variables are required. Optional: `PB_AUTH_URL`, `PB_API_BASE`, `FETCH_CONCURRENCY` (default 5).

## Notes
- Service account needs the Prisma Browser **View-Only Administrator** (or Super User) role.
- Secrets are only forwarded to Palo Alto Networks; they are not stored or logged. Generated files live in
  server memory for 15 minutes. Use a single instance (the free plan is one), since jobs are held in memory.
- The Prisma Browser API is available in the US region only (per Palo Alto Networks docs).

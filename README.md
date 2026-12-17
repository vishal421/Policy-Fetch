# Prisma Access Policy Exporter

Web app that exchanges a Prisma SASE service account for a bearer token, pulls security rules,
and gives you an Excel file to download.

## Sources
1. **Prisma Access security rules (Strata Cloud Manager)** - default. Includes **Mobile Users**.
   `GET https://api.strata.paloaltonetworks.com/config/security/v1/security-rules?folder=<folder>&position=pre|post`
   Pre and post rulebases are exported for every ticked folder.
2. **Prisma Access Browser security policy** - `GET /seb-api/v1/policy/security` plus per-rule detail.
   Needs a tenant with Prisma Access Browser, otherwise the API returns 403.

Token: `POST https://auth.apps.paloaltonetworks.com/oauth2/access_token` (client credentials, `scope=tsg_id:<TSG>`).

## Deploy on Render
Build `npm install`, Start `npm start`. No environment variables are required.
Optional: `PB_AUTH_URL`, `PB_API_BASE`, `SCM_API_BASE` (e.g. the legacy `https://api.sase.paloaltonetworks.com/sse/config/v1`), `FETCH_CONCURRENCY`.

## Notes
- Secrets are only forwarded to Palo Alto Networks; not stored or logged.
- Generated files live in server memory for 15 minutes. Use a single instance.

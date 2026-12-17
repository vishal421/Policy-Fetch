'use strict';

const express = require('express');
const ExcelJS = require('exceljs');
const crypto = require('crypto');
const path = require('path');

// ---------------------------------------------------------------------------
// Config (override with environment variables on Render if ever needed)
// ---------------------------------------------------------------------------
const PORT = process.env.PORT || 3000;
const AUTH_URL =
  process.env.PB_AUTH_URL || 'https://auth.apps.paloaltonetworks.com/oauth2/access_token';
const API_BASE = (
  process.env.PB_API_BASE || 'https://api.sase.paloaltonetworks.com/seb-api/v1'
).replace(/\/$/, '');
const CONCURRENCY = Math.max(1, Number(process.env.FETCH_CONCURRENCY || 5));
const JOB_TTL_MS = 15 * 60 * 1000;
const EXCEL_CELL_LIMIT = 32000; // Excel hard limit is 32,767 chars per cell

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// ---------------------------------------------------------------------------
// App
// ---------------------------------------------------------------------------
const app = express();
app.disable('x-powered-by');
app.use(express.json({ limit: '20kb' }));
app.use((req, res, next) => {
  res.set({
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
    'Referrer-Policy': 'no-referrer',
    'X-Frame-Options': 'DENY',
  });
  next();
});
app.use(express.static(path.join(__dirname, 'public')));

app.get('/healthz', (req, res) => res.json({ ok: true }));

// ---------------------------------------------------------------------------
// Step 1: exchange service account credentials for a bearer token
// Credentials are used for this one request only and are never stored or logged.
// ---------------------------------------------------------------------------
app.post('/api/token', async (req, res) => {
  const { clientId, clientSecret, tsgId } = req.body || {};
  if (![clientId, clientSecret, tsgId].every((v) => typeof v === 'string' && v.trim())) {
    return res
      .status(400)
      .json({ error: 'Service account, secret key and TSG ID are all required.' });
  }

  try {
    const basic = Buffer.from(`${clientId.trim()}:${clientSecret.trim()}`).toString('base64');
    const body = new URLSearchParams({
      grant_type: 'client_credentials',
      scope: `tsg_id:${tsgId.trim()}`,
    });

    const r = await fetch(AUTH_URL, {
      method: 'POST',
      headers: {
        Authorization: `Basic ${basic}`,
        'Content-Type': 'application/x-www-form-urlencoded',
        Accept: 'application/json',
      },
      body,
    });

    const text = await r.text();
    let data = {};
    try {
      data = JSON.parse(text);
    } catch (_) {
      /* non-JSON response */
    }

    if (!r.ok || !data.access_token) {
      const detail = data.error_description || data.error || data.message || `HTTP ${r.status}`;
      const status = r.status === 400 || r.status === 401 || r.status === 403 ? r.status : 502;
      return res.status(status).json({
        error: `Could not generate token: ${detail}. Check the service account, secret and TSG ID.`,
      });
    }

    res.json({
      accessToken: data.access_token,
      expiresIn: data.expires_in || null,
    });
  } catch (err) {
    res.status(502).json({ error: `Could not reach the authentication service: ${err.message}` });
  }
});

// ---------------------------------------------------------------------------
// Prisma Browser API helpers
// ---------------------------------------------------------------------------
async function apiGet(pathAndQuery, token, attempt = 0) {
  const r = await fetch(API_BASE + pathAndQuery, {
    headers: { Authorization: `Bearer ${token}`, Accept: 'application/json' },
  });

  // Rate limited: honour Retry-After, otherwise back off exponentially.
  if (r.status === 429 && attempt < 6) {
    const retryAfter = Number(r.headers.get('retry-after'));
    await sleep(retryAfter > 0 ? retryAfter * 1000 : Math.min(2000 * 2 ** attempt, 30000));
    return apiGet(pathAndQuery, token, attempt + 1);
  }

  const text = await r.text();
  let data = null;
  try {
    data = text ? JSON.parse(text) : null;
  } catch (_) {
    /* non-JSON */
  }

  if (!r.ok) {
    const msg = (data && (data.error?.message || data._error?.message)) || `HTTP ${r.status}`;
    const err = new Error(`${msg} (HTTP ${r.status}) on ${pathAndQuery.split('?')[0]}`);
    err.status = r.status;
    throw err;
  }
  return data;
}

async function fetchRuleSummaries(token, version, onProgress) {
  const rules = [];
  let metadata = null;
  let cursor = null;
  do {
    const qs = new URLSearchParams({ configurationVersion: version, limit: '1000' });
    if (cursor) qs.set('cursor', cursor);
    const page = await apiGet(`/policy/security?${qs}`, token);
    for (const item of page.data || []) {
      if (item.type === 'Rule') rules.push(item); // skip Section entries
    }
    metadata = page.metadata || metadata;
    cursor = page.pageInfo && page.pageInfo.hasNextPage ? page.pageInfo.cursor : null;
    onProgress(rules.length);
  } while (cursor);
  return { rules, metadata };
}

async function fetchRuleDetails(summaries, token, version, onTick) {
  const details = new Array(summaries.length);
  const errors = [];
  let next = 0;

  async function worker() {
    while (true) {
      const i = next++;
      if (i >= summaries.length) return;
      const s = summaries[i];
      try {
        details[i] = await apiGet(
          `/policy/security/rules/${encodeURIComponent(s.id)}?configurationVersion=${version}`,
          token
        );
      } catch (err) {
        // Auth problems affect every call, so stop the whole job.
        if (err.status === 401 || err.status === 403) throw err;
        errors.push({ id: s.id, name: s.name, error: err.message });
        details[i] = null;
      }
      onTick();
    }
  }

  await Promise.all(Array.from({ length: Math.min(CONCURRENCY, summaries.length) }, worker));
  return { details, errors };
}

// ---------------------------------------------------------------------------
// JSON -> Excel
// ---------------------------------------------------------------------------
const clip = (v) => {
  if (typeof v !== 'string') return v;
  return v.length > EXCEL_CELL_LIMIT ? v.slice(0, EXCEL_CELL_LIMIT) + ' …[truncated]' : v;
};

const fmtUser = (u) => (u.email ? `${u.name} <${u.email}>` : u.name);

function scopeText(isAny, items) {
  if (isAny) return 'Any';
  return items && items.length ? items.join('\n') : '—';
}

function flattenSettings(obj, prefix = '') {
  const out = [];
  for (const [k, v] of Object.entries(obj || {})) {
    if (!prefix && k === 'action') continue; // action has its own column
    if (v === null || v === undefined) continue;
    const key = prefix ? `${prefix}.${k}` : k;
    if (Array.isArray(v)) {
      if (!v.length) continue;
      out.push(
        `${key}: ${v.map((x) => (x && typeof x === 'object' ? JSON.stringify(x) : String(x))).join(', ')}`
      );
    } else if (typeof v === 'object') {
      out.push(...flattenSettings(v, key));
    } else {
      out.push(`${key}: ${v}`);
    }
  }
  return out;
}

function styleSheet(ws, widths) {
  ws.columns.forEach((col, i) => {
    col.width = widths[i] || 20;
  });
  const header = ws.getRow(1);
  header.height = 24;
  header.eachCell((cell) => {
    cell.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F3A5F' } };
    cell.alignment = { vertical: 'middle', wrapText: true };
  });
  ws.eachRow((row, n) => {
    if (n === 1) return;
    row.eachCell((cell) => {
      cell.font = { name: 'Arial', size: 10 };
      cell.alignment = { vertical: 'top', wrapText: true };
    });
  });
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: ws.columnCount } };
}

async function buildWorkbook({ details, errors, metadata, version }) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Prisma Policy Exporter';
  wb.created = new Date();

  // ---- Sheet 1: one row per rule -----------------------------------------
  const sum = wb.addWorksheet('Security Rules');
  sum.columns = [
    { header: 'Order', key: 'order' },
    { header: 'Rule Name', key: 'name' },
    { header: 'Rule ID', key: 'id' },
    { header: 'Section', key: 'section' },
    { header: 'Mode', key: 'mode' },
    { header: 'Baseline Rule', key: 'baseline' },
    { header: 'Description', key: 'description' },
    { header: 'Users', key: 'users' },
    { header: 'User Groups', key: 'userGroups' },
    { header: 'Excluded Users', key: 'exUsers' },
    { header: 'Excluded User Groups', key: 'exGroups' },
    { header: 'Device Groups', key: 'deviceGroups' },
    { header: 'Public IPs', key: 'publicIps' },
    { header: 'Private IPs', key: 'privateIps' },
    { header: 'Locations', key: 'locations' },
    { header: '# Controls', key: 'controlCount' },
    { header: 'Controls', key: 'controls' },
    { header: 'Created By', key: 'createdBy' },
    { header: 'Created Time', key: 'createdTime' },
    { header: 'Last Updated By', key: 'updatedBy' },
    { header: 'Last Updated Time', key: 'updatedTime' },
  ];

  // ---- Sheet 2: one row per rule + control ------------------------------
  const ctl = wb.addWorksheet('Controls');
  ctl.columns = [
    { header: 'Order', key: 'order' },
    { header: 'Rule Name', key: 'rule' },
    { header: 'Rule ID', key: 'ruleId' },
    { header: 'Section', key: 'section' },
    { header: 'Mode', key: 'mode' },
    { header: 'Control', key: 'control' },
    { header: 'Action', key: 'action' },
    { header: 'Settings', key: 'settings' },
  ];

  const preview = [];
  const valid = details.filter(Boolean);

  valid.forEach((r, idx) => {
    const sc = r.scope || {};
    const u = sc.users || {};
    const controls = Object.entries(r.controls || {}).filter(([, v]) => v);
    const order = r.priority ?? idx + 1;
    const sectionName = r.section ? r.section.name : '';

    sum.addRow({
      order,
      name: clip(r.name),
      id: r.id,
      section: clip(sectionName),
      mode: r.mode,
      baseline: r.isBaseline ? 'Yes' : '',
      description: clip(r.description || ''),
      users: clip(scopeText(u.isAny, (u.users || []).map(fmtUser))),
      userGroups: clip(scopeText(u.isAny, (u.userGroups || []).map((g) => g.name))),
      exUsers: clip((u.excludedUsers || []).map(fmtUser).join('\n')),
      exGroups: clip((u.excludedUserGroups || []).map((g) => g.name).join('\n')),
      deviceGroups: clip(
        scopeText(sc.deviceGroups?.isAny, (sc.deviceGroups?.deviceGroups || []).map((g) => g.name))
      ),
      publicIps: clip(scopeText(sc.publicIps?.isAny, sc.publicIps?.publicIps || [])),
      privateIps: clip(scopeText(sc.privateIps?.isAny, sc.privateIps?.privateIps || [])),
      locations: clip(scopeText(sc.locations?.isAny, sc.locations?.locations || [])),
      controlCount: controls.length,
      controls: clip(controls.map(([k, v]) => (v.action ? `${k}: ${v.action}` : k)).join('\n')),
      createdBy: r.metadata?.createdBy || '',
      createdTime: r.metadata?.createdTime || '',
      updatedBy: r.metadata?.lastUpdatedBy || '',
      updatedTime: r.metadata?.lastUpdatedTime || '',
    });

    for (const [key, val] of controls) {
      ctl.addRow({
        order,
        rule: clip(r.name),
        ruleId: r.id,
        section: clip(sectionName),
        mode: r.mode,
        control: key,
        action: val.action || '',
        settings: clip(flattenSettings(val).join('\n')),
      });
    }

    preview.push({
      order,
      name: r.name,
      section: sectionName,
      mode: r.mode,
      controls: controls.length,
    });
  });

  styleSheet(sum, [7, 30, 30, 22, 10, 10, 40, 32, 28, 28, 28, 28, 24, 24, 20, 10, 40, 26, 22, 26, 22]);
  styleSheet(ctl, [7, 30, 30, 22, 10, 30, 18, 60]);

  // ---- Sheet 3: run information / errors --------------------------------
  const info = wb.addWorksheet('Export Info');
  info.columns = [{ header: 'Property', key: 'k' }, { header: 'Value', key: 'v' }];
  const cv = metadata?.configurationVersion;
  info.addRows([
    { k: 'Exported at (UTC)', v: new Date().toISOString() },
    { k: 'Configuration version requested', v: version },
    { k: 'Configuration version number', v: cv ? cv.number : '' },
    { k: 'Configuration version status', v: cv ? cv.status : '' },
    { k: 'Rules exported', v: valid.length },
    { k: 'Rules that failed to load', v: errors.length },
  ]);
  errors.forEach((e) => info.addRow({ k: `Failed: ${e.name || e.id}`, v: e.error }));
  styleSheet(info, [36, 90]);
  info.autoFilter = undefined;

  const buffer = Buffer.from(await wb.xlsx.writeBuffer());
  return { buffer, preview };
}

// ---------------------------------------------------------------------------
// Jobs (in memory; the bearer token is never stored on the job object)
// ---------------------------------------------------------------------------
const jobs = new Map();

setInterval(() => {
  const now = Date.now();
  for (const [id, job] of jobs) if (now - job.created > JOB_TTL_MS) jobs.delete(id);
}, 60 * 1000).unref();

async function runJob(job, token, version) {
  try {
    job.stage = 'listing';
    const { rules, metadata } = await fetchRuleSummaries(token, version, (n) => {
      job.total = n;
    });
    job.total = rules.length;

    job.stage = 'details';
    const { details, errors } = await fetchRuleDetails(rules, token, version, () => {
      job.done++;
    });

    job.stage = 'excel';
    const { buffer, preview } = await buildWorkbook({ details, errors, metadata, version });

    job.xlsx = buffer;
    job.json = Buffer.from(
      JSON.stringify({ metadata, rules: details.filter(Boolean), errors }, null, 2)
    );
    job.preview = preview;
    job.ruleCount = preview.length;
    job.failed = errors.length;
    job.stage = 'done';
    job.status = 'done';
  } catch (err) {
    job.status = 'error';
    job.error = friendlyError(err);
  }
}

function friendlyError(err) {
  if (err.status === 401) return 'Token rejected by the API (401). Generate a new token and try again.';
  if (err.status === 403)
    return 'Access denied (403). The service account needs the Prisma Browser "View-Only Administrator" or "Super User" role.';
  if (err.status === 501)
    return 'This tenant does not support the "draft" configuration. Choose "active" instead.';
  return err.message;
}

app.post('/api/jobs', (req, res) => {
  const { token, configurationVersion } = req.body || {};
  if (typeof token !== 'string' || token.length < 20) {
    return res.status(400).json({ error: 'A bearer token is required.' });
  }
  const version = String(configurationVersion || 'active').toLowerCase();
  if (!['active', 'draft'].includes(version)) {
    return res.status(400).json({ error: 'configurationVersion must be "active" or "draft".' });
  }

  const id = crypto.randomBytes(16).toString('hex');
  const job = {
    id,
    created: Date.now(),
    status: 'running',
    stage: 'listing',
    total: 0,
    done: 0,
    version,
  };
  jobs.set(id, job);
  runJob(job, token, version); // fire and forget
  res.status(202).json({ jobId: id });
});

app.get('/api/jobs/:id', (req, res) => {
  const job = jobs.get(req.params.id);
  if (!job) return res.status(404).json({ error: 'Job not found or expired. Please run it again.' });
  res.json({
    status: job.status,
    stage: job.stage,
    total: job.total,
    done: job.done,
    error: job.error || null,
    ruleCount: job.ruleCount ?? null,
    failed: job.failed ?? 0,
    preview: job.status === 'done' ? job.preview.slice(0, 100) : null,
  });
});

app.get('/api/jobs/:id/download', (req, res) => {
  const job = jobs.get(req.params.id);
  if (!job || job.status !== 'done') {
    return res.status(404).json({ error: 'File not available. Please run the export again.' });
  }
  const stamp = new Date().toISOString().replace(/[:T]/g, '-').slice(0, 16);
  const base = `prisma-browser-security-rules-${job.version}-${stamp}`;

  if (req.query.format === 'json') {
    res.set({
      'Content-Type': 'application/json',
      'Content-Disposition': `attachment; filename="${base}.json"`,
    });
    return res.send(job.json);
  }
  res.set({
    'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'Content-Disposition': `attachment; filename="${base}.xlsx"`,
  });
  res.send(job.xlsx);
});

app.listen(PORT, () => console.log(`Prisma policy exporter listening on :${PORT}`));

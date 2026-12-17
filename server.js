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
const SCM_BASE = (
  process.env.SCM_API_BASE || 'https://api.strata.paloaltonetworks.com/config/security/v1'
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
async function apiGet(pathAndQuery, token, attempt = 0, base = API_BASE) {
  const r = await fetch(base + pathAndQuery, {
    headers: { Authorization: `Bearer ${token}`, Accept: 'application/json' },
  });

  // Rate limited: honour Retry-After, otherwise back off exponentially.
  if (r.status === 429 && attempt < 6) {
    const retryAfter = Number(r.headers.get('retry-after'));
    await sleep(retryAfter > 0 ? retryAfter * 1000 : Math.min(2000 * 2 ** attempt, 30000));
    return apiGet(pathAndQuery, token, attempt + 1, base);
  }

  const text = await r.text();
  let data = null;
  try {
    data = text ? JSON.parse(text) : null;
  } catch (_) {
    /* non-JSON */
  }

  if (!r.ok) {
    const msg =
      (data &&
        (data.error?.message ||
          data._error?.message ||
          (Array.isArray(data._errors) && data._errors[0]?.message) ||
          data.message)) ||
      `HTTP ${r.status}`;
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

    preview.push([order, r.name, sectionName || '—', r.mode, controls.length]);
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
  return {
    buffer,
    preview: { columns: ['#', 'Rule', 'Section', 'Mode', 'Controls'], rows: preview },
  };
}

// ---------------------------------------------------------------------------
// Prisma Access (Strata Cloud Manager) security rules
// GET {SCM_BASE}/security-rules?folder=<folder>&position=pre|post&limit&offset
// ---------------------------------------------------------------------------
const SCM_FOLDERS = [
  'Mobile Users',
  'Mobile Users Container',
  'Mobile Users Explicit Proxy',
  'Remote Networks',
  'Service Connections',
  'Shared',
];

async function fetchScmRules(token, folders, onProgress) {
  const rows = [];
  const errors = [];
  const PAGE = 200;

  for (const folder of folders) {
    for (const position of ['pre', 'post']) {
      let offset = 0;
      try {
        while (true) {
          const qs = new URLSearchParams({
            folder,
            position,
            limit: String(PAGE),
            offset: String(offset),
          });
          const page = await apiGet(`/security-rules?${qs}`, token, 0, SCM_BASE);
          const data = Array.isArray(page?.data) ? page.data : [];
          data.forEach((rule, i) => rows.push({ folder, position, order: offset + i + 1, rule }));
          onProgress(rows.length);
          offset += data.length;
          const total = Number(page?.total);
          if (!data.length || data.length < PAGE || (total && offset >= total)) break;
        }
      } catch (err) {
        if (err.status === 401 || err.status === 403) throw err;
        errors.push({ id: `${folder} / ${position}`, name: `${folder} (${position})`, error: err.message });
      }
    }
  }
  return { rows, errors };
}

const KNOWN_SCM_KEYS = new Set([
  'id', 'name', 'rule_type', 'disabled', 'description', 'tag', 'from', 'to', 'source',
  'negate_source', 'source_user', 'source_hip', 'destination', 'negate_destination',
  'destination_hip', 'application', 'service', 'category', 'action', 'profile_setting',
  'log_setting', 'schedule', 'log_start', 'log_end', 'folder', 'snippet', 'device',
]);

const list = (v) => (Array.isArray(v) ? v.join('\n') : v === undefined || v === null ? '' : String(v));
const yesNo = (v) => (v === undefined || v === null ? '' : v ? 'Yes' : 'No');

async function buildScmWorkbook({ rows, errors, folders }) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Prisma Policy Exporter';
  wb.created = new Date();

  const ws = wb.addWorksheet('Security Rules');
  ws.columns = [
    { header: 'Folder', key: 'folder' },
    { header: 'Rulebase', key: 'position' },
    { header: 'Order', key: 'order' },
    { header: 'Rule Name', key: 'name' },
    { header: 'Status', key: 'status' },
    { header: 'Action', key: 'action' },
    { header: 'Source Zone', key: 'from' },
    { header: 'Source Address', key: 'source' },
    { header: 'Negate Source', key: 'negSrc' },
    { header: 'Source User', key: 'user' },
    { header: 'Source HIP', key: 'srcHip' },
    { header: 'Destination Zone', key: 'to' },
    { header: 'Destination Address', key: 'destination' },
    { header: 'Negate Destination', key: 'negDst' },
    { header: 'Destination HIP', key: 'dstHip' },
    { header: 'Application', key: 'application' },
    { header: 'Service', key: 'service' },
    { header: 'URL Category', key: 'category' },
    { header: 'Profile Group', key: 'group' },
    { header: 'Security Profiles', key: 'profiles' },
    { header: 'Log Forwarding', key: 'logSetting' },
    { header: 'Log at Start', key: 'logStart' },
    { header: 'Log at End', key: 'logEnd' },
    { header: 'Schedule', key: 'schedule' },
    { header: 'Tags', key: 'tag' },
    { header: 'Rule Type', key: 'ruleType' },
    { header: 'Description', key: 'description' },
    { header: 'Other Fields', key: 'other' },
    { header: 'Rule ID', key: 'id' },
  ];

  const preview = [];
  for (const { folder, position, order, rule: r } of rows) {
    const ps = r.profile_setting || {};
    const { group, ...restProfiles } = ps;
    const other = {};
    for (const [k, v] of Object.entries(r)) if (!KNOWN_SCM_KEYS.has(k)) other[k] = v;

    ws.addRow({
      folder,
      position,
      order,
      name: clip(r.name),
      status: r.disabled ? 'Disabled' : 'Enabled',
      action: r.action || '',
      from: clip(list(r.from)),
      source: clip(list(r.source)),
      negSrc: yesNo(r.negate_source),
      user: clip(list(r.source_user)),
      srcHip: clip(list(r.source_hip)),
      to: clip(list(r.to)),
      destination: clip(list(r.destination)),
      negDst: yesNo(r.negate_destination),
      dstHip: clip(list(r.destination_hip)),
      application: clip(list(r.application)),
      service: clip(list(r.service)),
      category: clip(list(r.category)),
      group: clip(list(group)),
      profiles: clip(flattenSettings(restProfiles).join('\n')),
      logSetting: r.log_setting || '',
      logStart: yesNo(r.log_start),
      logEnd: yesNo(r.log_end),
      schedule: r.schedule || '',
      tag: clip(list(r.tag)),
      ruleType: r.rule_type || '',
      description: clip(r.description || ''),
      other: clip(Object.keys(other).length ? flattenSettings(other).join('\n') : ''),
      id: r.id || '',
    });

    preview.push([
      `${folder} / ${position}`,
      order,
      r.name,
      r.action || '',
      r.disabled ? 'Disabled' : 'Enabled',
    ]);
  }

  styleSheet(ws, [20, 9, 7, 30, 10, 12, 18, 26, 10, 22, 16, 18, 26, 10, 16, 26, 20, 20, 22, 34, 20, 9, 9, 16, 18, 14, 36, 30, 30]);

  const info = wb.addWorksheet('Export Info');
  info.columns = [{ header: 'Property', key: 'k' }, { header: 'Value', key: 'v' }];
  info.addRows([
    { k: 'Exported at (UTC)', v: new Date().toISOString() },
    { k: 'Source', v: 'Prisma Access / Strata Cloud Manager config API' },
    { k: 'Folders requested', v: folders.join(', ') },
    { k: 'Rules exported', v: rows.length },
    { k: 'Folder/rulebase requests that failed', v: errors.length },
  ]);
  errors.forEach((e) => info.addRow({ k: `Failed: ${e.name}`, v: e.error }));
  styleSheet(info, [36, 90]);
  info.autoFilter = undefined;

  const buffer = Buffer.from(await wb.xlsx.writeBuffer());
  return {
    buffer,
    preview: { columns: ['Folder / rulebase', '#', 'Rule', 'Action', 'Status'], rows: preview },
  };
}

// ---------------------------------------------------------------------------
// Jobs (in memory; the bearer token is never stored on the job object)
// ---------------------------------------------------------------------------
const jobs = new Map();

setInterval(() => {
  const now = Date.now();
  for (const [id, job] of jobs) if (now - job.created > JOB_TTL_MS) jobs.delete(id);
}, 60 * 1000).unref();

async function runJob(job, token, opts) {
  try {
    if (opts.source === 'scm') {
      job.stage = 'listing';
      const { rows, errors } = await fetchScmRules(token, opts.folders, (n) => {
        job.total = n;
      });
      if (!rows.length && errors.length) throw new Error(errors.map((e) => e.error).join('\n'));
      job.total = job.done = rows.length;

      job.stage = 'excel';
      const { buffer, preview } = await buildScmWorkbook({ rows, errors, folders: opts.folders });
      job.xlsx = buffer;
      job.json = Buffer.from(JSON.stringify({ folders: opts.folders, rules: rows, errors }, null, 2));
      job.preview = preview;
      job.ruleCount = rows.length;
      job.failed = errors.length;
    } else {
      const version = opts.version;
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
      job.ruleCount = preview.rows.length;
      job.failed = errors.length;
    }
    job.stage = 'done';
    job.status = 'done';
  } catch (err) {
    job.status = 'error';
    job.error = friendlyError(err, opts.source);
  }
}

function friendlyError(err, source) {
  if (err.status === 401)
    return 'Token rejected by the API (401). Generate a new token and try again.';
  if (err.status === 403) {
    return source === 'scm'
      ? `Access denied (403) by the Prisma Access / Strata Cloud Manager API. Check that the TSG ID is the tenant you want, and that the service account has a role on that TSG that includes Prisma Access / Strata Cloud Manager configuration.\nDetail: ${err.message}`
      : `Access denied (403) by the Prisma Browser API. This API only works if the tenant has Prisma Access Browser and the service account has the Prisma Browser role.\nDetail: ${err.message}`;
  }
  if (err.status === 501)
    return 'This tenant does not support the "draft" configuration. Choose "active" instead.';
  return err.message;
}

app.post('/api/jobs', (req, res) => {
  const { token, source, configurationVersion, folders } = req.body || {};
  if (typeof token !== 'string' || token.length < 20) {
    return res.status(400).json({ error: 'A bearer token is required.' });
  }

  const opts = { source: source === 'browser' ? 'browser' : 'scm' };
  if (opts.source === 'scm') {
    const picked = Array.isArray(folders) ? folders.filter((f) => SCM_FOLDERS.includes(f)) : [];
    opts.folders = picked.length ? [...new Set(picked)] : ['Mobile Users'];
  } else {
    opts.version = String(configurationVersion || 'active').toLowerCase();
    if (!['active', 'draft'].includes(opts.version)) {
      return res.status(400).json({ error: 'configurationVersion must be "active" or "draft".' });
    }
  }

  const id = crypto.randomBytes(16).toString('hex');
  const job = {
    id,
    created: Date.now(),
    status: 'running',
    stage: 'listing',
    total: 0,
    done: 0,
    label: opts.source === 'scm' ? 'prisma-access-security-rules' : `prisma-browser-security-rules-${opts.version}`,
  };
  jobs.set(id, job);
  runJob(job, token, opts); // fire and forget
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
    preview:
      job.status === 'done'
        ? { columns: job.preview.columns, rows: job.preview.rows.slice(0, 100) }
        : null,
  });
});

app.get('/api/jobs/:id/download', (req, res) => {
  const job = jobs.get(req.params.id);
  if (!job || job.status !== 'done') {
    return res.status(404).json({ error: 'File not available. Please run the export again.' });
  }
  const stamp = new Date().toISOString().replace(/[:T]/g, '-').slice(0, 16);
  const base = `${job.label}-${stamp}`;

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

const express = require('express');
const Anthropic = require('@anthropic-ai/sdk');
const { jsonrepair } = require('jsonrepair');
const bcrypt = require('bcryptjs');
const jwt = require('jsonwebtoken');
const multer = require('multer');
const XLSX = require('xlsx');
const cors = require('cors');
const helmet = require('helmet');
const rateLimit = require('express-rate-limit');
const path = require('path');
const Datastore = require('nedb-promises');
const { Resend } = require('resend');
const fs = require('fs');

const app = express();
const JWT_SECRET = process.env.JWT_SECRET || 'sare-analytics-secret-key-2024-waas';
const anthropic = new Anthropic({ apiKey: process.env.ANTHROPIC_API_KEY || '' });
const PORT = process.env.PORT || 3000;
const RESEND_API_KEY = process.env.RESEND_API_KEY || '';
const FROM_EMAIL = process.env.FROM_EMAIL || 'noreply@sare.africa';
const APP_URL = process.env.APP_URL || 'https://sare-finance-analytics.onrender.com';
const resend = RESEND_API_KEY ? new Resend(RESEND_API_KEY) : null;

// ── Databases ─────────────────────────────────────────────────────────────────
if (!fs.existsSync(path.join(__dirname, 'data'))) fs.mkdirSync(path.join(__dirname, 'data'), { recursive: true });
// NOTE on corruptAlertThreshold: NeDB refuses to boot at all if more than 10% of a
// data file's lines are unreadable (protects against silently losing a wrecked file).
// A partial/abrupt process kill (OOM, redeploy, host recycle) can leave one half-written
// line behind, which is enough to trip that threshold and crash-loop the whole app even
// though the other ~90%+ of the file is perfectly fine. Setting it to 1 tells NeDB to load
// anyway and just skip unreadable lines, so a single corrupt line can never take the whole
// server down again. See startDatastores()/loadAllDatastores() below for the boot-safety net.
const DS_OPTS = { autoload: true, corruptAlertThreshold: 1 };
const db          = Datastore.create({ filename: path.join(__dirname, 'data', 'users.db'),        ...DS_OPTS });
const deptDb      = Datastore.create({ filename: path.join(__dirname, 'data', 'depts.db'),        ...DS_OPTS });
const rolesDb     = Datastore.create({ filename: path.join(__dirname, 'data', 'roles.db'),        ...DS_OPTS });
const historyDb   = Datastore.create({ filename: path.join(__dirname, 'data', 'history.db'),      ...DS_OPTS });
const notesDb     = Datastore.create({ filename: path.join(__dirname, 'data', 'notes.db'),        ...DS_OPTS });
const schedulesDb = Datastore.create({ filename: path.join(__dirname, 'data', 'schedules.db'),    ...DS_OPTS });
const submissionsDb = Datastore.create({ filename: path.join(__dirname, 'data', 'submissions.db'),...DS_OPTS });
const accessRequestsDb = Datastore.create({ filename: path.join(__dirname, 'data', 'access_requests.db'), ...DS_OPTS });
const tasksDb = Datastore.create({ filename: path.join(__dirname, 'data', 'tasks.db'), ...DS_OPTS });
const titlesDb = Datastore.create({ filename: path.join(__dirname, 'data', 'titles.db'), ...DS_OPTS });
const coreTasksDb = Datastore.create({ filename: path.join(__dirname, 'data', 'coretasks.db'), ...DS_OPTS });
const deletionLogDb = Datastore.create({ filename: path.join(__dirname, 'data', 'deletionlog.db'), ...DS_OPTS });
// Private calendar links live in their own store so they can never leak through a user list.
const calendarsDb = Datastore.create({ filename: path.join(__dirname, 'data', 'calendars.db'), ...DS_OPTS });
const deletionRequestsDb = Datastore.create({ filename: path.join(__dirname, 'data', 'deletion_requests.db'), ...DS_OPTS });

// ── Helper: robust JSON parse with auto-repair ────────────────────────────────
function parseAIJson(text) {
  const start = text.indexOf('{');
  const end = text.lastIndexOf('}');
  if (start < 0 || end < 0 || end <= start) {
    throw new Error('No JSON object found in AI response');
  }
  const jsonStr = text.slice(start, end + 1);
  try {
    return JSON.parse(jsonStr);
  } catch (parseErr) {
    const repaired = jsonrepair(jsonStr);
    return JSON.parse(repaired);
  }
}

// ── Auto-continue truncated responses ──────────────────────────────────────────
// If Claude's response gets cut off by the token limit (stop_reason === 'max_tokens'),
// automatically ask it to continue from exactly where it stopped and stitch the
// pieces together, instead of silently handing back a half-finished report.
// Capped at MAX_CONTINUATIONS extra calls so one huge request can't spiral in cost/time.
async function callClaudeWithContinuation({ client, model, initialMessages, max_tokens, temperature = 0 }) {
  const MAX_CONTINUATIONS = 3;
  let messages = initialMessages.slice();
  let fullText = '';
  let continuations = 0;
  let truncated = false;

  while (true) {
    const message = await client.messages.create({ model, max_tokens, temperature, messages });
    const chunkText = (message.content || []).map(b => b.text || '').join('');
    fullText += chunkText;

    if (message.stop_reason !== 'max_tokens' || continuations >= MAX_CONTINUATIONS) {
      truncated = message.stop_reason === 'max_tokens';
      break;
    }
    // Ask Claude to pick up exactly where it left off
    messages = [
      ...messages,
      { role: 'assistant', content: chunkText },
      { role: 'user', content: 'Continue exactly where you left off. Do not repeat any content already provided, do not restart, and do not add any preamble — just continue the text/JSON from the exact cut-off point.' }
    ];
    continuations++;
  }

  return { text: fullText, continuations, truncated };
}

// ── Deterministic response cache ──────────────────────────────────────────────
// Same input data + same prompt = same cached output. Prevents inconsistent
// numbers when the same report is analysed twice by different people.
const crypto = require('crypto');
const aiCacheDb = Datastore.create({ filename: path.join(__dirname, 'data', 'ai_cache.db'), ...DS_OPTS });
// Chat with Reports — one document per user, tied to their account. No delete route exists
// for this data by design: chat history persists on the server and is never removable.
const chatDataDb = Datastore.create({ filename: path.join(__dirname, 'data', 'chat_data.db'), ...DS_OPTS });

function hashPrompt(str) {
  return crypto.createHash('sha256').update(str).digest('hex');
}

async function getCachedOrCall(cacheKey, callFn) {
  // Check cache first (valid for 24 hours - data doesn't change, but allows refresh if needed)
  const cached = await aiCacheDb.findOne({ key: cacheKey });
  if (cached && (Date.now() - new Date(cached.createdAt).getTime()) < 24*60*60*1000) {
    console.log('[CACHE HIT]', cacheKey.slice(0,12));
    return { ...cached.result, fromCache: true };
  }
  const result = await callFn();
  await aiCacheDb.update({ key: cacheKey }, { $set: { key: cacheKey, result, createdAt: new Date() } }, { upsert: true });
  return result;
}

// ── Shared submission-analysis logic (used by manual "Analyse now" triggers) ───
function buildSubmissionAnalysisPrompt({ title, submitter, department, role, data }) {
  return `You are an elite business intelligence analyst. Analyse this ${department} business report and respond with ONLY a JSON object. No markdown, no explanation, just the JSON.

Report: ${title}
Submitted by: ${submitter}
Department: ${department}
Data:
${data}

CRITICAL ACCURACY RULES:
1. Base every number strictly on the data provided above - never estimate or invent figures
2. If you calculate a total, sum the exact raw figures shown - do not round creatively
3. Be literal and consistent - the same data should always produce the same numbers
4. If a figure cannot be determined from the data, say "Not available" rather than guessing

ANALYSIS DEPTH REQUIRED: Each insight must be a 2-3 sentence deep-dive that states the finding with exact figures, explains why it matters, and notes the business impact. Avoid generic statements - be specific to this data.

Return this exact JSON structure with real values based on the data:
{"role":"${role}","summary":"A detailed 3-sentence summary of the overall position, the most important finding, and what needs attention","kpis":[{"label":"Metric name from data","value":"KES X or relevant unit","delta":"+/-X%","positive":true},{"label":"Metric 2","value":"value","delta":"+/-X%","positive":false},{"label":"Metric 3","value":"value","delta":"+/-X%","positive":true},{"label":"Metric 4","value":"value","delta":"+/-X%","positive":false}],"swot":{"strengths":["Specific strength with the exact figure that proves it","Second strength with evidence"],"weaknesses":["Specific weakness with the exact figure and why it matters","Second weakness with evidence and impact"],"opportunities":["Specific opportunity, quantified where possible","Second opportunity with rationale"],"threats":["Specific threat with magnitude/likelihood","Second threat with context"]},"insights":[{"title":"Specific finding title naming the actual issue","body":"2-3 sentence deep-dive with exact figures, cause, and business impact","type":"warning","badge":"Watch"},{"title":"Second specific finding","body":"2-3 sentence deep-dive with figures, cause, and impact","type":"danger","badge":"Critical"},{"title":"Third specific finding","body":"2-3 sentence deep-dive with figures, cause, and impact","type":"info","badge":"Info"}],"recommendations":["Specific actionable recommendation with timeframe and expected outcome","Second recommendation with timeframe","Third recommendation with timeframe and owner"]}`;
}

async function runSubmissionAnalysis({ title, submitter, department, role, data, cacheSuffix, skipCache }) {
  const prompt = buildSubmissionAnalysisPrompt({ title, submitter, department, role, data });
  const cacheKey = hashPrompt(prompt + '|' + (cacheSuffix||'submission') + '|' + role);
  const callFn = async () => {
    const { text, continuations, truncated } = await callClaudeWithContinuation({
      client: anthropic,
      model: 'claude-haiku-4-5-20251001',
      initialMessages: [{ role: 'user', content: prompt }],
      max_tokens: 2000
    });
    if (continuations > 0) console.log(`[AUTO-CONTINUE] submission analysis continued ${continuations}x (truncated=${truncated})`);
    let result;
    try {
      result = parseAIJson(text);
    } catch(parseErr) {
      throw new Error('AI response could not be parsed: ' + parseErr.message);
    }
    if (!result.trends) {
      result.trends = {
        revenue: { labels: ['Jan','Feb','Mar','Apr','May','Jun'], data: [0,0,0,0,0,0], growth: '-', topProduct: '-' },
        wallets: { labels: ['Jan','Feb','Mar','Apr','May','Jun'], active: [0,0,0,0,0,0], dormant: [0,0,0,0,0,0] },
        transactions: { labels: ['Jan','Feb','Mar','Apr','May','Jun'], success: [0,0,0,0,0,0], failed: [0,0,0,0,0,0], pending: [0,0,0,0,0,0] },
        compliance: { labels: ['Jan','Feb','Mar','Apr','May','Jun'], highValue: [0,0,0,0,0,0], dormantFlags: [0,0,0,0,0,0] }
      };
    }
    if (!result.gapChecker) result.gapChecker = { present: [], missing: [], warning: [] };
    if (!result.standardChecklist) result.standardChecklist = [];
    return { result, success: true };
  };
  return skipCache ? await callFn() : await getCachedOrCall(cacheKey, callFn);
}

// ── Email templates ───────────────────────────────────────────────────────────
function emailBase(bodyHtml) {
  return `<!DOCTYPE html><html><head><meta charset="UTF-8"><style>
    body{font-family:Inter,Arial,sans-serif;background:#f4f6f9;margin:0;padding:0}
    .wrap{max-width:560px;margin:40px auto;background:#fff;border-radius:12px;overflow:hidden;box-shadow:0 4px 24px rgba(0,0,0,0.08)}
    .header{background:#0B1929;padding:28px 32px;display:flex;align-items:center;gap:12px}
    .logo{width:40px;height:40px;background:#1B6FE4;border-radius:10px;display:flex;align-items:center;justify-content:center;color:#fff;font-size:18px;font-weight:700;text-align:center;line-height:40px}
    .brand{color:#fff;font-size:16px;font-weight:700}
    .brand-sub{color:rgba(255,255,255,0.5);font-size:11px;margin-top:2px}
    .body{padding:32px}
    .greeting{font-size:22px;font-weight:700;color:#0B1929;margin-bottom:8px}
    .text{font-size:14px;color:#6B7280;line-height:1.7;margin-bottom:20px}
    .cred-box{background:#F0F7FF;border:1px solid #BFDBFE;border-radius:8px;padding:16px 20px;margin:20px 0}
    .cred-row{display:flex;justify-content:space-between;font-size:13px;padding:4px 0;border-bottom:1px solid #DBEAFE}
    .cred-row:last-child{border:none}
    .cred-label{color:#6B7280;font-weight:600}
    .cred-value{color:#0B1929;font-weight:700;font-family:monospace}
    .btn{display:block;width:fit-content;margin:24px auto;padding:13px 32px;background:#1B6FE4;color:#fff;text-decoration:none;border-radius:8px;font-size:14px;font-weight:700;text-align:center}
    .notice{background:#FFFBEB;border:1px solid #FDE68A;border-radius:8px;padding:12px 16px;font-size:12px;color:#92400E;margin-top:16px}
    .footer{background:#F9FAFB;padding:20px 32px;font-size:11px;color:#9CA3AF;text-align:center;border-top:1px solid #E5E7EB}
  </style></head><body>
  <div class="wrap">
    <div class="header">
      <div class="logo">S</div>
      <div><div class="brand">SARE Workflow Management System</div><div class="brand-sub">Make Cents Make Sense</div></div>
    </div>
    <div class="body">${bodyHtml}</div>
    <div class="footer">SARE Workflow Management System &nbsp;·&nbsp; Make Cents Make Sense<br>This is an automated message — please do not reply to this email.</div>
  </div></body></html>`;
}

function welcomeEmail(name, email, password, role, department) {
  return emailBase(`
    <div class="greeting">Welcome to the SARE Workflow Management System, ${name}! 👋</div>
    <p class="text">You have been added to the SARE Workflow Management System. Use the credentials below to sign in and start generating executive-grade insights from your business reports.</p>
    <div class="cred-box">
      <div class="cred-row"><span class="cred-label">Login URL</span><span class="cred-value">${APP_URL}</span></div>
      <div class="cred-row"><span class="cred-label">Email</span><span class="cred-value">${email}</span></div>
      <div class="cred-row"><span class="cred-label">Password</span><span class="cred-value">${password}</span></div>
      <div class="cred-row"><span class="cred-label">Role</span><span class="cred-value">${role}</span></div>
      <div class="cred-row"><span class="cred-label">Department</span><span class="cred-value">${department}</span></div>
    </div>
    <a href="${APP_URL}" class="btn">Sign in to SARE Workflow Management System →</a>
    <div class="notice">🔒 For security, please change your password immediately after your first login.</div>`);
}

function passwordResetEmail(name, email, newPassword) {
  return emailBase(`
    <div class="greeting">Password reset — ${name}</div>
    <p class="text">Your SARE Workflow Management System password has been reset by your administrator.</p>
    <div class="cred-box">
      <div class="cred-row"><span class="cred-label">Login URL</span><span class="cred-value">${APP_URL}</span></div>
      <div class="cred-row"><span class="cred-label">Email</span><span class="cred-value">${email}</span></div>
      <div class="cred-row"><span class="cred-label">New password</span><span class="cred-value">${newPassword}</span></div>
    </div>
    <a href="${APP_URL}" class="btn">Sign in to SARE Workflow Management System →</a>`);
}

function otpEmail(name, code) {
  return emailBase(`
    <div class="greeting">Your sign-in code 🔐</div>
    <p class="text">Hi ${name}, use the code below to finish signing in to SARE. It expires in 10 minutes.</p>
    <div class="cred-box" style="text-align:center">
      <div style="font-size:34px;font-weight:800;letter-spacing:10px;color:#0B1929;padding:6px 0 2px">${code}</div>
    </div>
    <div class="notice">🔒 If you didn't try to sign in, you can safely ignore this email — your account is still secure.</div>`);
}

function passwordResetCodeEmail(name, code) {
  return emailBase(`
    <div class="greeting">Reset your password 🔑</div>
    <p class="text">Hi ${name}, use the code below to set a new password. It expires in 15 minutes.</p>
    <div class="cred-box" style="text-align:center">
      <div style="font-size:34px;font-weight:800;letter-spacing:10px;color:#0B1929;padding:6px 0 2px">${code}</div>
    </div>
    <div class="notice">🔒 If you didn't request this, you can safely ignore this email — your password won't change unless this code is used.</div>`);
}

function accountStatusEmail(name, active) {
  return emailBase(`
    <div class="greeting">Account ${active ? 'activated' : 'disabled'} — ${name}</div>
    <p class="text">Your SARE Workflow Management System account has been <strong>${active ? 'activated' : 'disabled'}</strong> by your administrator.</p>
    ${active ? `<a href="${APP_URL}" class="btn">Sign in to SARE Workflow Management System →</a>` : ''}`);
}

function scheduleNotificationEmail(ownerName, title, description, dueDate, reportType, scheduleId) {
  const due = dueDate.toLocaleDateString('en-GB', { weekday:'long', day:'2-digit', month:'long', year:'numeric' });
  const typeLabels = { financial:'Financial Report', management:'Management Accounts', board:'Board Report', audit:'Audit Report', dashboard:'Dashboard Report', investor:'Investor Brief' };
  return emailBase(`
    <div class="greeting">Report submission required 📋</div>
    <p class="text">Hi ${ownerName}, you have been assigned as the report owner for the following report. Please submit it by the due date.</p>
    <div class="cred-box">
      <div class="cred-row"><span class="cred-label">Report</span><span class="cred-value">${title}</span></div>
      <div class="cred-row"><span class="cred-label">Type</span><span class="cred-value">${typeLabels[reportType]||reportType}</span></div>
      <div class="cred-row"><span class="cred-label">Due date</span><span class="cred-value">${due}</span></div>
      ${description ? `<div class="cred-row"><span class="cred-label">Description</span><span class="cred-value">${description}</span></div>` : ''}
    </div>
    <a href="${APP_URL}" class="btn">Log in to submit your report →</a>
    <div class="notice">📎 Log in to SARE Workflow Management System, go to "My Reports", and upload your Excel or CSV file.</div>`);
}

function relieverAssignedEmail(relieverName, title, ownerName, dueDate) {
  const due = dueDate.toLocaleDateString('en-GB', { weekday:'long', day:'2-digit', month:'long', year:'numeric' });
  return emailBase(`
    <div class="greeting">You've been set as a backup 🤝</div>
    <p class="text">Hi ${relieverName}, you've been designated as the backup (reliever) for the report below, owned by <strong>${ownerName}</strong>.</p>
    <div class="cred-box">
      <div class="cred-row"><span class="cred-label">Report</span><span class="cred-value">${title}</span></div>
      <div class="cred-row"><span class="cred-label">Primary owner</span><span class="cred-value">${ownerName}</span></div>
      <div class="cred-row"><span class="cred-label">Next due</span><span class="cred-value">${due}</span></div>
    </div>
    <div class="notice">🌴 If ${ownerName} marks themselves as on leave, this report's reminders will come to you instead, and it will appear in your own "My Reports" until they return. Any report you submit while covering counts toward your own KPIs.</div>`);
}

function relieverReminderEmail(relieverName, title, ownerName, dueDate, reportType) {
  const due = dueDate.toLocaleDateString('en-GB', { weekday:'long', day:'2-digit', month:'long', year:'numeric' });
  const typeLabels = { financial:'Financial Report', management:'Management Accounts', board:'Board Report', audit:'Audit Report', dashboard:'Dashboard Report', investor:'Investor Brief' };
  return emailBase(`
    <div class="greeting">Covering while ${ownerName} is on leave 🌴</div>
    <p class="text">Hi ${relieverName}, <strong>${ownerName}</strong> is currently marked as on leave, so this report has come to you as their designated backup. Please submit it by the due date.</p>
    <div class="cred-box">
      <div class="cred-row"><span class="cred-label">Report</span><span class="cred-value">${title}</span></div>
      <div class="cred-row"><span class="cred-label">Type</span><span class="cred-value">${typeLabels[reportType]||reportType}</span></div>
      <div class="cred-row"><span class="cred-label">Due date</span><span class="cred-value">${due}</span></div>
      <div class="cred-row"><span class="cred-label">Normally owned by</span><span class="cred-value">${ownerName} (on leave)</span></div>
    </div>
    <a href="${APP_URL}" class="btn">Log in to submit this report →</a>
    <div class="notice">📎 This will count toward your own KPIs while you're covering.</div>`);
}

function offboardTransferEmail(replacementName, exitedName, ownerCount, relieverCount, reviewerCount) {
  const parts = [];
  if (ownerCount) parts.push(`<div class="cred-row"><span class="cred-label">Now owner of</span><span class="cred-value">${ownerCount} report${ownerCount===1?'':'s'}</span></div>`);
  if (relieverCount) parts.push(`<div class="cred-row"><span class="cred-label">Now reliever for</span><span class="cred-value">${relieverCount} report${relieverCount===1?'':'s'}</span></div>`);
  if (reviewerCount) parts.push(`<div class="cred-row"><span class="cred-label">Now a reviewer on</span><span class="cred-value">${reviewerCount} report${reviewerCount===1?'':'s'}</span></div>`);
  return emailBase(`
    <div class="greeting">Reports reassigned to you 🔄</div>
    <p class="text">Hi ${replacementName}, <strong>${exitedName}</strong> has left the team, and their report schedules have been moved to you.</p>
    <div class="cred-box">${parts.join('')}</div>
    <a href="${APP_URL}" class="btn">View your reports →</a>
    <div class="notice">📎 Log in to SARE Workflow Management System and check "My Reports" / "Report Schedules" for the full list and upcoming due dates.</div>`);
}

function submissionNotificationEmail(reviewerName, reportTitle, submitterName, submissionId, reportType) {
  const typeLabels = { financial:'Financial Report', management:'Management Accounts', board:'Board Report', audit:'Audit Report', dashboard:'Dashboard Report', investor:'Investor Brief' };
  return emailBase(`
    <div class="greeting">Report submitted — ready for review 📊</div>
    <p class="text">Hi ${reviewerName}, <strong>${submitterName}</strong> has submitted the <strong>${reportTitle}</strong>. Open it to review, and run AI analysis whenever you're ready.</p>
    <div class="cred-box">
      <div class="cred-row"><span class="cred-label">Report</span><span class="cred-value">${reportTitle}</span></div>
      <div class="cred-row"><span class="cred-label">Submitted by</span><span class="cred-value">${submitterName}</span></div>
    </div>
    <a href="${APP_URL}" class="btn">View insights in SARE Workflow Management System →</a>`);
}

async function sendEmail(to, subject, html) {
  if (!resend) { console.log(`[EMAIL SKIPPED] To: ${to} | Subject: ${subject}`); return { skipped: true }; }
  try {
    const result = await resend.emails.send({ from: `SARE Workflow Management System <${FROM_EMAIL}>`, to, subject, html });
    console.log(`[EMAIL SENT] To: ${to}`);
    return result;
  } catch(e) { console.error(`[EMAIL FAILED] ${e.message}`); return { error: e.message }; }
}

// ── Seed ──────────────────────────────────────────────────────────────────────
async function seed() {
  if (await db.count({}) === 0) {
    await db.insert({ name:'SARE Admin', email:'admin@sare.africa', password:bcrypt.hashSync('@Sare 2026!',10), role:'admin', title:'Executive', department:'Executive', accessLevel:'executive', org:'SARE Analytics', active:true, createdAt:new Date() });
    console.log('Admin seeded');
  }
  if (await deptDb.count({}) === 0) {
    const depts = [
      { name:'Executive', description:'Executive leadership team', color:'#1B6FE4' },
      { name:'Finance', description:'Finance and accounting team', color:'#0DAF6A' },
      { name:'Operations', description:'Operations and logistics team', color:'#D97706' },
      { name:'Compliance', description:'Compliance and risk team', color:'#E53E3E' },
      { name:'Board', description:'Board of directors', color:'#534AB7' },
    ];
    for (const d of depts) await deptDb.insert({ ...d, createdAt:new Date() });
    console.log('Departments seeded');
  }
  // Roles are NOT pre-defined: admins create the ones their organisation needs on the
  // Roles & Titles page. (Existing roles in a running system are left untouched.)
  // A user's TITLE is their level — it's what grants access. (Their ROLE is the
  // job they do.) Each title carries the internal accessLevel it maps to, so every
  // existing permission check keeps working unchanged. Admins can add more
  // titles (Director, Associate, ...) on the Roles & Titles page.
  if (await titlesDb.count({}) === 0) {
    const titles = [
      { name:'Junior',       accessLevel:'analyst',   description:'Entry level — own work and own department reports' },
      { name:'Intermediate', accessLevel:'analyst',   description:'Experienced contributor — own work and own department reports' },
      { name:'Manager',      accessLevel:'manager',   description:'Manages a team — sees and approves for own department' },
      { name:'Executive',    accessLevel:'executive', description:'Executive — all departments' },
    ];
    for (const t of titles) await titlesDb.insert({ ...t, createdAt:new Date() });
    console.log('Titles seeded');
  }
  // Retire the old "senior" access level (it behaved identically to "manager"): move
  // every user, role and title that still carries it to manager, and drop the
  // redundant "Senior" title, re-pointing anyone who held it to "Manager".
  await db.update({ accessLevel:'senior' }, { $set:{ accessLevel:'manager' } }, { multi:true });
  await rolesDb.update({ accessLevel:'senior' }, { $set:{ accessLevel:'manager' } }, { multi:true });
  await titlesDb.update({ accessLevel:'senior' }, { $set:{ accessLevel:'manager' } }, { multi:true });
  {
    const seniorTitle = await titlesDb.findOne({ name:'Senior' });
    if (seniorTitle) {
      await db.update({ title:'Senior' }, { $set:{ title:'Manager', accessLevel:'manager' } }, { multi:true });
      await titlesDb.remove({ _id:seniorTitle._id });
    }
  }
  // Consultants (external / contract staff). Idempotent so existing deployments
  // pick the role and title up without a reseed. A consultant is a normal member
  // of their department at analyst level, flagged isConsultant on the user record.
  if (!(await rolesDb.findOne({ name:'Consultant' })))
    await rolesDb.insert({ name:'Consultant', accessLevel:'analyst', canSeeAllDepts:false, description:'External or contract consultant — added and tracked by a department manager', createdAt:new Date() });
  if (!(await titlesDb.findOne({ name:'Consultant' })))
    await titlesDb.insert({ name:'Consultant', accessLevel:'analyst', description:'External consultant — own work only, tracked by their department manager', createdAt:new Date() });
  // One-time repair for accounts created before normalizeRole() existed: anyone
  // whose role is "Admin" (capitalized, as the Roles page spells it) rather than
  // the literal lowercase 'admin' every admin/executive check compares against —
  // see normalizeRole's comment for what that silently breaks.
  const miscased = await db.find({ role: { $regex: /^admin$/i } });
  for (const u of miscased) {
    if (u.role !== 'admin') {
      await db.update({ _id: u._id }, { $set: { role: 'admin' } });
      console.log(`Repaired miscased admin role for ${u.email}`);
    }
  }
  // Admin flag migration + a recovery path. Anyone whose role is 'admin' becomes a
  // flagged admin (so they can later hold a different job role and stay admin), and
  // ADMIN_EMAILS (comma-separated env var) plus the default admin@sare.africa are
  // always restored as active administrators — a way back in if someone's role was
  // edited and they locked themselves out.
  await db.update({ role:'admin' }, { $set:{ isAdmin:true } }, { multi:true });
  const forceAdmins = ['admin@sare.africa', ...(process.env.ADMIN_EMAILS||'').split(',')].map(e=>e.trim().toLowerCase()).filter(Boolean);
  for (const em of forceAdmins) {
    const n = await db.update({ email:em, $or:[{ isAdmin:{ $ne:true } },{ active:false }] }, { $set:{ isAdmin:true, active:true } }, { multi:true });
    if (n) console.log('Restored administrator access for ' + em);
  }
}
seed();

// ── Middleware ────────────────────────────────────────────────────────────────
app.use(helmet({ contentSecurityPolicy:false }));
app.use(cors());
app.use(express.json({ limit:'50mb' }));
app.use(express.static(path.join(__dirname,'public')));
app.use('/api/', rateLimit({ windowMs:15*60*1000, max:300 }));

// A token only proves WHO is asking (its id, fixed at login) — every other claim
// it carries (department, role, accessLevel) used to be trusted as-is for the
// token's whole 7-day life. Since every permission and department-visibility
// check in this app reads req.user, that meant a person who got moved to a new
// department, promoted/demoted, or deactivated by an admin kept acting under
// their OLD department/role until they happened to log out and back in — e.g. a
// manager moved from Sales to Finance would keep seeing Sales' "team" as their
// own for up to a week. Re-reading the live user record on every request means a
// change an admin makes takes effect on that person's very next click, not on
// their next login.
// "System administrator" is its own flag (isAdmin), independent of the person's job
// role. Older accounts were admins purely because their role was the literal 'admin',
// so that still counts. This way an admin can also be given any job role/title
// (Manager, CFO...) without losing admin rights.
const isAdminUser = u => !!u && (u.isAdmin === true || u.role === 'admin');
const effectiveRole = u => isAdminUser(u) ? 'admin' : u.role;
// Generating AI analysis/insights costs money and is a manager-and-above capability.
const canGenerateAI = u => isAdminUser(u) || ['manager','executive','senior'].includes(u.accessLevel);
function requireAI(req, res, next) {
  if (!canGenerateAI(req.user)) return res.status(403).json({ error:'Generating AI insights is available to Managers and above.' });
  next();
}

async function auth(req, res, next) {
  const token = req.headers.authorization?.split(' ')[1];
  if (!token) return res.status(401).json({ error:'No token' });
  let decoded;
  try { decoded = jwt.verify(token, JWT_SECRET); }
  catch { return res.status(401).json({ error:'Invalid or expired token' }); }
  try {
    const liveUser = await db.findOne({ _id: decoded.id }, { password: 0 });
    if (!liveUser) return res.status(401).json({ error:'Account no longer exists — please sign in again' });
    if (liveUser.active === false) return res.status(401).json({ error:'This account has been disabled — please contact your admin' });
    if (liveUser.isConsultant && liveUser.contractEnd && String(liveUser.contractEnd).slice(0,10) < new Date(Date.now()+3*3600000).toISOString().slice(0,10)) return res.status(401).json({ error:'Your consultancy contract has ended — please contact your manager' });
    req.user = {
      id: liveUser._id, email: liveUser.email, name: liveUser.name,
      role: effectiveRole(liveUser), jobRole: liveUser.role, department: liveUser.department, accessLevel: liveUser.accessLevel,
      org: liveUser.org
    };
    next();
  } catch(e) { res.status(500).json({ error: e.message }); }
}
function adminOnly(req, res, next) {
  if (req.user.role !== 'admin') return res.status(403).json({ error:'Admin access required' });
  next();
}
// The "role" field doubles as a free-text job title (whatever the Roles admin
// page defines — "Manager", "CFO", "Senior Analyst"...) AND, for exactly one
// value, a literal system flag: every adminOnly()/isRealExec() check compares it
// against the lowercase string 'admin'. If someone picks the "Admin" role from
// the dropdown (capitalized, as seeded), that string would never match, so they
// malfunction two ways at once — adminOnly() blocks them from the admin pages
// they were just given that role for, while isRealExec() reads their role as
// "not actually admin" and (combined with accessLevel 'executive') quietly
// grants them full, ungated, org-wide visibility — bypassing the whole
// department-scoping model entirely. Normalizing here, at the one place a
// user's role is ever written, means it never happens, without touching any of
// the many places that compare role to 'admin'.
function normalizeRole(role) {
  if (!role) return role;
  return String(role).trim().toLowerCase() === 'admin' ? 'admin' : role;
}

// ── Auth ──────────────────────────────────────────────────────────────────────
// ── Login OTP (email-based two-factor) ────────────────────────────────────────
// In-memory is deliberate: codes are short-lived (10 min) and low-value, so there's
// no reason to risk them joining the same NeDB corruption-threshold story as the
// real data files. A server restart just invalidates pending codes — the user asks
// again, nothing is lost.
const pendingOtps = new Map(); // key: lowercased email -> { code, userId, expiresAt, attempts, lastSentAt }
const OTP_TTL_MS = 10 * 60 * 1000;
const OTP_RESEND_COOLDOWN_MS = 30 * 1000;
const OTP_MAX_ATTEMPTS = 5;
function generateOtp() { return String(Math.floor(100000 + Math.random() * 900000)); }
setInterval(() => {
  const now = Date.now();
  for (const [key, entry] of pendingOtps) { if (now > entry.expiresAt) pendingOtps.delete(key); }
}, 5 * 60 * 1000);

function signUserToken(user) {
  return jwt.sign(
    { id:user._id, email:user.email, name:user.name, role:user.role, department:user.department, accessLevel:user.accessLevel, org:user.org },
    JWT_SECRET, { expiresIn:'7d' }
  );
}
// ── Department-sensitivity scoping for report content (history, schedules,
// submissions, KPIs) ──────────────────────────────────────────────────────────
// An admin account manages users/departments/roles, but is not automatically
// entitled to read every department's sensitive business reports — only a genuine
// executive (accessLevel 'executive' on a non-admin account) gets org-wide
// visibility by default. An admin who needs to look into another department's
// reports requests time-boxed access via /api/access-requests, approved by that
// department's manager/senior or any executive — see getGrantedDepartments below.
function isRealExec(user) {
  return user.accessLevel === 'executive' && !isAdminUser(user);
}
function escapeRegex(s) { return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
// The Roles admin page lets an admin mark a role "👁 All depts" (canSeeAllDepts)
// — e.g. CEO, CFO, Board Member, Auditor are seeded that way — and shows it as
// a real, functioning permission. It used to be purely decorative: nothing in
// the backend ever read it, so a role promising org-wide visibility silently
// granted only the requester's own department. This is now the single place
// that flag takes effect. Admin accounts are deliberately excluded even though
// the seeded "Admin" role has canSeeAllDepts:true — an admin's visibility
// still has to come from an explicit, time-boxed access grant (see
// getGrantedDepartments), same as before; canSeeAllDepts only ever broadens a
// *non-admin* role's reach.
// Access comes from the person's TITLE (its access level), never from their job role:
// only the Executive level sees across departments. Everyone else — whatever their role
// is called — sees their own department (plus any access grant, for admins).
async function hasOrgWideVisibility(user) {
  return isRealExec(user);
}
async function getGrantedDepartments(user) {
  if (!isAdminUser(user)) return [];
  const now = new Date();
  const grants = await accessRequestsDb.find({ requestedBy: user.id, status: 'approved', expiresAt: { $gt: now } });
  return grants.map(g => g.department);
}
// Returns null to mean "no restriction, sees every department" (real executives
// and any non-admin role marked "All depts"), or an array of the specific
// department names this user may see.
async function getVisibleDepartments(user) {
  if (await hasOrgWideVisibility(user)) return null;
  const departments = new Set([user.department]);
  (await getGrantedDepartments(user)).forEach(d => departments.add(d));
  return Array.from(departments);
}

function publicUser(user) {
  return { id:user._id, name:user.name, email:user.email, role:effectiveRole(user), jobRole:user.role, department:user.department, accessLevel:user.accessLevel, title:user.title||null, org:user.org, onLeave: !!user.onLeave };
}

app.post('/api/auth/login', async (req,res) => {
  try {
    const { email, password } = req.body;
    const user = await db.findOne({ email:{ $regex:new RegExp(`^${email}$`,'i') } });
    // NOTE: deliberately NOT 401 here — the frontend's api() helper treats any 401
    // as "your session expired" and force-redirects to the login screen with that
    // toast, which previously meant a simple wrong-password typo showed a confusing
    // "session expired" message instead of "Invalid email or password".
    if (!user || !bcrypt.compareSync(password, user.password))
      return res.status(400).json({ error:'Invalid email or password' });
    if (!user.active)
      return res.status(403).json({ error:'Account disabled. Contact your admin.' });
    if (user.isConsultant && user.contractEnd && String(user.contractEnd).slice(0,10) < new Date(Date.now()+3*3600000).toISOString().slice(0,10))
      return res.status(403).json({ error:'Your consultancy contract has ended. Contact your manager.' });

    // If email isn't configured on this deployment, there is no way to deliver a
    // code — fall back to direct login rather than locking every user out (this is
    // exactly the kind of silent email misconfiguration that already happened once).
    if (!resend) {
      await db.update({ _id:user._id }, { $set:{ lastLogin:new Date() } });
      return res.json({ token: signUserToken(user), user: publicUser(user) });
    }

    const key = user.email.toLowerCase();
    const code = generateOtp();
    pendingOtps.set(key, { code, userId:user._id, expiresAt: Date.now()+OTP_TTL_MS, attempts:0, lastSentAt: Date.now() });
    const emailResult = await sendEmail(user.email, 'Your SARE sign-in code', otpEmail(user.name, code));
    const emailStatus = emailResult.skipped ? 'skipped' : emailResult.error ? 'failed' : 'sent';
    res.json({ otpRequired:true, email:user.email, emailStatus });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

app.post('/api/auth/verify-otp', async (req,res) => {
  try {
    const { email, otp } = req.body;
    if (!email || !otp) return res.status(400).json({ error:'Email and code are required' });
    const key = String(email).toLowerCase();
    const entry = pendingOtps.get(key);
    if (!entry) return res.status(400).json({ error:'No pending sign-in for this email — please sign in again' });
    if (Date.now() > entry.expiresAt) { pendingOtps.delete(key); return res.status(400).json({ error:'That code has expired — please sign in again' }); }
    if (entry.attempts >= OTP_MAX_ATTEMPTS) { pendingOtps.delete(key); return res.status(400).json({ error:'Too many incorrect attempts — please sign in again' }); }
    if (String(otp).trim() !== entry.code) {
      entry.attempts++;
      return res.status(400).json({ error:'Incorrect code — please try again' });
    }
    pendingOtps.delete(key);
    const user = await db.findOne({ _id: entry.userId });
    if (!user) return res.status(404).json({ error:'Account no longer exists' });
    if (!user.active) return res.status(403).json({ error:'Account disabled. Contact your admin.' });
    await db.update({ _id:user._id }, { $set:{ lastLogin:new Date() } });
    res.json({ token: signUserToken(user), user: publicUser(user) });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

app.post('/api/auth/resend-otp', async (req,res) => {
  try {
    const { email } = req.body;
    if (!email) return res.status(400).json({ error:'Email required' });
    const key = String(email).toLowerCase();
    const entry = pendingOtps.get(key);
    if (!entry) return res.status(400).json({ error:'No pending sign-in for this email — please sign in again' });
    if (Date.now() - entry.lastSentAt < OTP_RESEND_COOLDOWN_MS)
      return res.status(429).json({ error:'Please wait a few seconds before requesting another code' });
    const user = await db.findOne({ _id: entry.userId });
    if (!user) return res.status(404).json({ error:'Account no longer exists' });
    const code = generateOtp();
    entry.code = code; entry.expiresAt = Date.now()+OTP_TTL_MS; entry.attempts = 0; entry.lastSentAt = Date.now();
    const emailResult = await sendEmail(user.email, 'Your SARE sign-in code', otpEmail(user.name, code));
    const emailStatus = emailResult.skipped ? 'skipped' : emailResult.error ? 'failed' : 'sent';
    res.json({ success:true, emailStatus });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

// ── Self-service "forgot password" ─────────────────────────────────────────────
// Until now, a forgotten password could only be fixed by an admin resetting it
// (PUT/POST /api/admin/users/:id...) — every user should be able to do this for
// themselves instead, the same way the sign-in OTP already works: a short-lived
// code emailed to their own address, same in-memory store, same expiry/attempt
// limits, just driving a password change instead of a login.
const pendingPasswordResets = new Map(); // key: lowercased email -> { code, userId, expiresAt, attempts, lastSentAt }
const RESET_TTL_MS = 15 * 60 * 1000;
const RESET_RESEND_COOLDOWN_MS = 30 * 1000;
const RESET_MAX_ATTEMPTS = 5;
setInterval(() => {
  const now = Date.now();
  for (const [key, entry] of pendingPasswordResets) { if (now > entry.expiresAt) pendingPasswordResets.delete(key); }
}, 5 * 60 * 1000);

app.post('/api/auth/forgot-password', async (req,res) => {
  try {
    const { email } = req.body || {};
    if (!email) return res.status(400).json({ error: 'Email is required' });
    const key = String(email).toLowerCase();
    // Always the same response whether or not the account exists, so this can't
    // be used to probe which emails are registered.
    const genericResult = { success: true, message: "If an account exists for that email, we've sent a reset code." };
    const user = await db.findOne({ email: { $regex: new RegExp(`^${email}$`, 'i') } });
    if (!user || !user.active) return res.json(genericResult);

    const existing = pendingPasswordResets.get(key);
    if (existing && Date.now() - existing.lastSentAt < RESET_RESEND_COOLDOWN_MS) return res.json(genericResult);

    const code = generateOtp();
    pendingPasswordResets.set(key, { code, userId: user._id, expiresAt: Date.now() + RESET_TTL_MS, attempts: 0, lastSentAt: Date.now() });
    await sendEmail(user.email, 'Reset your SARE password', passwordResetCodeEmail(user.name, code)).catch(() => {});
    res.json(genericResult);
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/auth/reset-password-with-code', async (req,res) => {
  try {
    const { email, code, newPassword } = req.body || {};
    if (!email || !code || !newPassword) return res.status(400).json({ error: 'Email, code and new password are required' });
    if (newPassword.length < 8) return res.status(400).json({ error: 'Password must be at least 8 characters' });
    const key = String(email).toLowerCase();
    const entry = pendingPasswordResets.get(key);
    if (!entry) return res.status(400).json({ error: 'No pending reset for this email — request a new code' });
    if (Date.now() > entry.expiresAt) { pendingPasswordResets.delete(key); return res.status(400).json({ error: 'That code has expired — request a new one' }); }
    if (entry.attempts >= RESET_MAX_ATTEMPTS) { pendingPasswordResets.delete(key); return res.status(400).json({ error: 'Too many incorrect attempts — request a new code' }); }
    if (String(code).trim() !== entry.code) {
      entry.attempts++;
      return res.status(400).json({ error: 'Incorrect code — please try again' });
    }
    pendingPasswordResets.delete(key);
    const user = await db.findOne({ _id: entry.userId });
    if (!user) return res.status(404).json({ error: 'Account no longer exists' });
    await db.update({ _id: user._id }, { $set: { password: bcrypt.hashSync(newPassword, 10) } });
    await sendEmail(user.email, 'Your SARE Workflow Management System password has been changed', passwordResetEmail(user.name, user.email, newPassword)).catch(() => {});
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/auth/register', async (req,res) => {
  try {
    const { name, email, password, org, inviteCode } = req.body;
    if (inviteCode !== (process.env.INVITE_CODE||'SARE2024'))
      return res.status(403).json({ error:'Invalid invite code. Contact your SARE admin.' });
    if (!name||!email||!password) return res.status(400).json({ error:'Name, email and password are required' });
    if (password.length < 8) return res.status(400).json({ error:'Password must be at least 8 characters' });
    const existing = await db.findOne({ email:{ $regex:new RegExp(`^${email}$`,'i') } });
    if (existing) return res.status(409).json({ error:'Email already registered' });
    const user = await db.insert({ name, email:email.toLowerCase(), password:bcrypt.hashSync(password,10), role:'Analyst', title:'Junior', department:'Operations', accessLevel:'analyst', org:org||'SARE Analytics', active:true, createdAt:new Date() });
    const token = jwt.sign({ id:user._id, email:user.email, name:user.name, role:user.role, department:user.department, accessLevel:user.accessLevel, org:user.org }, JWT_SECRET, { expiresIn:'7d' });
    res.json({ token, user:{ id:user._id, name:user.name, email:user.email, role:effectiveRole(user), jobRole:user.role, department:user.department, accessLevel:user.accessLevel, org:user.org, onLeave: !!user.onLeave } });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

app.get('/api/auth/me', auth, (req,res) => res.json(req.user));

// The full "who am I" record for the My Profile page — req.user (from auth
// middleware) only carries the fields baked into every permission check; this
// adds the few extra, display-only fields (when the account was created, last
// login, on-leave status) a person would want to see about their own account,
// without needing admin access to look themselves up.
app.get('/api/users/me', auth, async (req,res) => {
  try {
    const user = await db.findOne({ _id: req.user.id }, { password: 0 });
    if (!user) return res.status(404).json({ error: 'Account not found' });
    // Spell out WHY someone sees one department or all of them, since the access
    // level label alone ("own department") can be overridden by the role's
    // "All depts" setting — the two live on different Admin pages.
    let visibility = { scope: 'own', reason: `Your title${user.title?' ('+user.title+')':''} gives you access to your own department only.` };
    if (isRealExec(user)) visibility = { scope: 'all', reason: `Your title${user.title?' ('+user.title+')':''} is Executive level, which covers every department.` };
    res.json({
      visibility,
      id: user._id, name: user.name, email: user.email, role: effectiveRole(user), jobRole: user.role,
      department: user.department, accessLevel: user.accessLevel, title: user.title || null, org: user.org,
      active: user.active !== false, onLeave: !!user.onLeave,
      createdAt: user.createdAt, lastLogin: user.lastLogin
    });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/auth/change-password', auth, async (req,res) => {
  try {
    const { currentPassword, newPassword } = req.body;
    if (newPassword.length < 8) return res.status(400).json({ error:'New password must be at least 8 characters' });
    const user = await db.findOne({ _id:req.user.id });
    if (!user || !bcrypt.compareSync(currentPassword, user.password))
      return res.status(401).json({ error:'Current password is incorrect' });
    await db.update({ _id:req.user.id }, { $set:{ password:bcrypt.hashSync(newPassword,10) } });
    res.json({ success:true });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

// ── Departments ───────────────────────────────────────────────────────────────
// Lists come back in A–Z order so every screen that shows them is consistent.
const byNameAZ = (a,b) => String(a.name||'').localeCompare(String(b.name||''), undefined, { sensitivity:'base' });

app.get('/api/departments', auth, async (req,res) => {
  try { res.json((await deptDb.find({})).sort(byNameAZ)); }
  catch(e) { res.status(500).json({ error:e.message }); }
});
app.post('/api/departments', auth, adminOnly, async (req,res) => {
  try {
    const { name, description, color } = req.body;
    if (!name) return res.status(400).json({ error:'Department name required' });
    if (await deptDb.findOne({ name:{ $regex:new RegExp(`^${name}$`,'i') } }))
      return res.status(409).json({ error:'Department already exists' });
    res.json(await deptDb.insert({ name, description:description||name+' Department', color:color||'#6B7280', createdAt:new Date() }));
  } catch(e) { res.status(500).json({ error:e.message }); }
});
app.put('/api/departments/:id', auth, adminOnly, async (req,res) => {
  try { await deptDb.update({ _id:req.params.id }, { $set:{ name:req.body.name, description:req.body.description, color:req.body.color } }); res.json({ success:true }); }
  catch(e) { res.status(500).json({ error:e.message }); }
});
app.delete('/api/departments/:id', auth, adminOnly, async (req,res) => {
  try {
    const dept = await deptDb.findOne({ _id:req.params.id });
    if (!dept) return res.status(404).json({ error:'Not found' });
    const inUse = await db.count({ department:dept.name });
    if (inUse > 0) return res.status(400).json({ error:`Cannot delete — ${inUse} user(s) are in this department` });
    await deptDb.remove({ _id:req.params.id });
    res.json({ success:true });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

// ── Titles (levels that grant access) ─────────────────────────────────────────
const ACCESS_LEVELS = ['analyst','manager','executive'];
// The old "senior" level was identical to "manager" in every permission check and has been retired.
const normLevel = l => (l === 'senior' ? 'manager' : l);
async function findTitle(name) {
  return titlesDb.findOne({ name:{ $regex:new RegExp(`^${escapeRegex(String(name).trim())}$`,'i') } });
}
app.get('/api/titles', auth, async (req,res) => {
  try { res.json((await titlesDb.find({})).sort(byNameAZ)); }
  catch(e) { res.status(500).json({ error:e.message }); }
});
app.post('/api/titles', auth, adminOnly, async (req,res) => {
  try {
    const { name, description } = req.body; const accessLevel = normLevel(req.body.accessLevel);
    if (!name || !name.trim()) return res.status(400).json({ error:'Title name required' });
    if (!ACCESS_LEVELS.includes(accessLevel)) return res.status(400).json({ error:'Choose the access this title grants' });
    if (await findTitle(name)) return res.status(409).json({ error:'Title already exists' });
    res.json(await titlesDb.insert({ name:name.trim(), accessLevel, description:description||'', createdAt:new Date() }));
  } catch(e) { res.status(500).json({ error:e.message }); }
});
// Changing what a title grants re-applies to everyone who holds it right away.
app.put('/api/titles/:id', auth, adminOnly, async (req,res) => {
  try {
    const t = await titlesDb.findOne({ _id:req.params.id });
    if (!t) return res.status(404).json({ error:'Not found' });
    const { name, accessLevel, description } = req.body;
    if (!name || !name.trim()) return res.status(400).json({ error:'Title name required' });
    if (!ACCESS_LEVELS.includes(accessLevel)) return res.status(400).json({ error:'Invalid access level' });
    const clash = await findTitle(name);
    if (clash && clash._id !== t._id) return res.status(409).json({ error:'Title already exists' });
    await titlesDb.update({ _id:t._id }, { $set:{ name:name.trim(), accessLevel, description:description||'' } });
    await db.update({ title:t.name }, { $set:{ title:name.trim(), accessLevel } }, { multi:true });
    res.json({ success:true });
  } catch(e) { res.status(500).json({ error:e.message }); }
});
app.delete('/api/titles/:id', auth, adminOnly, async (req,res) => {
  try {
    const t = await titlesDb.findOne({ _id:req.params.id });
    if (!t) return res.status(404).json({ error:'Not found' });
    const inUse = await db.count({ title:t.name });
    if (inUse) return res.status(400).json({ error:`${inUse} user${inUse!==1?'s':''} ${inUse!==1?"currently hold":"currently holds"} this title — move them to another title first` });
    await titlesDb.remove({ _id:t._id });
    res.json({ success:true });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

// ── Consultants ────────────────────────────────────────────────────────────
// A manager (or senior) can add external consultants to THEIR OWN department and
// manage them, without needing admin rights. Consultants sit at analyst level, so
// they only ever see their own work; because they belong to the department, the
// normal department scoping already puts them in the manager's KPIs, tasks,
// efficiency and reports views.
async function consultantManagerScope(req, res) {
  const user = req.user;
  const isAdmin = user.role === 'admin';
  const orgWide = await hasOrgWideVisibility(user);
  const isSenior = ['senior','manager'].includes(user.accessLevel);
  if (!isAdmin && !orgWide && !isSenior) { res.status(403).json({ error:'Manager level or above required' }); return null; }
  return { isAdmin, orgWide, depts: (orgWide || isAdmin) ? null : await getVisibleDepartments(user) };
}
const cleanConsultant = u => ({ id:u._id, name:u.name, email:u.email, department:u.department, firm:u.firm||'', contractEnd:u.contractEnd||null, active:u.active!==false, lastLogin:u.lastLogin||null, createdAt:u.createdAt, createdByName:u.createdByName||null });

app.get('/api/team/consultants', auth, async (req,res) => {
  try {
    const sc = await consultantManagerScope(req,res); if (!sc) return;
    const q = { isConsultant:true };
    if (sc.depts) q.department = { $in: sc.depts };
    res.json((await db.find(q)).map(cleanConsultant).sort((a,b)=>a.name.localeCompare(b.name)));
  } catch(e) { res.status(500).json({ error:e.message }); }
});

app.post('/api/team/consultants', auth, async (req,res) => {
  try {
    const sc = await consultantManagerScope(req,res); if (!sc) return;
    const { name, email, password, firm, contractEnd, sendWelcomeEmail } = req.body;
    if (!name||!email||!password) return res.status(400).json({ error:'Name, email and password are required' });
    if (String(password).length < 8) return res.status(400).json({ error:'Password must be at least 8 characters' });
    // A manager can only add into their own department; org-wide users/admins may name one.
    let department = req.user.department;
    if ((sc.orgWide || sc.isAdmin) && req.body.department) department = req.body.department;
    if (!department) return res.status(400).json({ error:'Department required' });
    if (await db.findOne({ email:{ $regex:new RegExp('^'+escapeRegex(email)+'$','i') } }))
      return res.status(409).json({ error:'Email already exists' });
    const titleDoc = await findTitle('Consultant');
    const user = await db.insert({
      name, email:email.toLowerCase(), password:bcrypt.hashSync(password,10),
      role:'Consultant', title:'Consultant', accessLevel:(titleDoc?.accessLevel)||'analyst',
      department, org:req.user.org||'SARE Analytics', active:true, createdAt:new Date(),
      isConsultant:true, firm:firm||'', contractEnd:contractEnd||null,
      createdById:req.user.id, createdByName:req.user.name
    });
    if (sendWelcomeEmail !== false) {
      try { await sendEmail(email, 'Welcome to the SARE Workflow Management System — your login details', welcomeEmail(name, email, password, 'Consultant', department)); } catch(e) {}
    }
    res.json(cleanConsultant(user));
  } catch(e) { res.status(500).json({ error:e.message }); }
});

app.put('/api/team/consultants/:id', auth, async (req,res) => {
  try {
    const sc = await consultantManagerScope(req,res); if (!sc) return;
    const c = await db.findOne({ _id:req.params.id });
    if (!c || !c.isConsultant) return res.status(404).json({ error:'Consultant not found' });
    if (sc.depts && !sc.depts.includes(c.department)) return res.status(403).json({ error:'That consultant is not in your department' });
    const { name, firm, contractEnd, active, password } = req.body;
    const update = {};
    if (name) update.name = name;
    if (typeof firm === 'string') update.firm = firm;
    if (contractEnd !== undefined) update.contractEnd = contractEnd || null;
    if (typeof active === 'boolean') update.active = active;
    if (password) {
      if (String(password).length < 8) return res.status(400).json({ error:'Password must be at least 8 characters' });
      update.password = bcrypt.hashSync(password,10);
    }
    await db.update({ _id:c._id }, { $set:update });
    res.json(cleanConsultant({ ...c, ...update }));
  } catch(e) { res.status(500).json({ error:e.message }); }
});

// ── Roles ─────────────────────────────────────────────────────────────────────
app.get('/api/roles', auth, async (req,res) => {
  try { res.json((await rolesDb.find({})).sort(byNameAZ)); }
  catch(e) { res.status(500).json({ error:e.message }); }
});
app.post('/api/roles', auth, adminOnly, async (req,res) => {
  try {
    const { name, canSeeAllDepts, description } = req.body; const accessLevel = normLevel(req.body.accessLevel);
    if (!name) return res.status(400).json({ error:'Role name required' });
    if (await rolesDb.findOne({ name:{ $regex:new RegExp(`^${escapeRegex(name)}$`,'i') } }))
      return res.status(409).json({ error:'Role already exists' });
    res.json(await rolesDb.insert({ name, accessLevel:accessLevel||'analyst', canSeeAllDepts:!!canSeeAllDepts, description:description||'', createdAt:new Date() }));
  } catch(e) { res.status(500).json({ error:e.message }); }
});
app.put('/api/roles/:id', auth, adminOnly, async (req,res) => {
  try {
    const role = await rolesDb.findOne({ _id:req.params.id });
    if (!role) return res.status(404).json({ error:'Role not found' });
    const b = req.body || {};
    const set = {};
    if (typeof b.name === 'string' && b.name.trim() && b.name.trim() !== role.name) {
      const newName = b.name.trim();
      const clash = await rolesDb.findOne({ name:{ $regex:new RegExp('^'+escapeRegex(newName)+'$','i') } });
      if (clash && clash._id !== role._id) return res.status(409).json({ error:'A role with that name already exists' });
      set.name = newName;
    }
    if (b.accessLevel !== undefined) set.accessLevel = normLevel(b.accessLevel);
    if (typeof b.canSeeAllDepts === 'boolean') set.canSeeAllDepts = b.canSeeAllDepts;
    if (typeof b.description === 'string') set.description = b.description;
    // Inactive roles stay on the people who already have them but can't be given to anyone new.
    if (typeof b.active === 'boolean') set.active = b.active;
    await rolesDb.update({ _id:role._id }, { $set:set });
    // A rename must follow the people who hold the role, otherwise they'd be left on a role that no longer exists.
    if (set.name) await db.update({ role:role.name }, { $set:{ role:set.name } }, { multi:true });
    res.json({ success:true });
  } catch(e) { res.status(500).json({ error:e.message }); }
});
app.delete('/api/roles/:id', auth, adminOnly, async (req,res) => {
  try {
    const role = await rolesDb.findOne({ _id:req.params.id });
    if (!role) return res.status(404).json({ error:'Not found' });
    const inUse = await db.count({ role:role.name });
    if (inUse > 0) return res.status(400).json({ error:`Cannot delete — ${inUse} user(s) have this role` });
    await rolesDb.remove({ _id:req.params.id });
    res.json({ success:true });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

// ── Users ─────────────────────────────────────────────────────────────────────
app.get('/api/team/count', auth, async (req,res) => {
  try {
    // Org-wide, by-department headcounts are for genuine executives only — an admin
    // sees their own department plus any department they currently hold an approved
    // access grant for (see getVisibleDepartments), same as for report content.
    const visibleDepts = await getVisibleDepartments(req.user);
    const isOrgWide = visibleDepts === null;
    const users = isOrgWide
      ? await db.find({})
      : await db.find({ department: { $in: visibleDepts } });
    const byDepartment = {};
    if (isOrgWide) {
      (await db.find({})).forEach(u => { byDepartment[u.department] = (byDepartment[u.department]||0) + 1; });
    } else {
      visibleDepts.forEach(d => { byDepartment[d] = users.filter(u => u.department === d).length; });
    }
    res.json({ count: users.length, scope: isOrgWide ? 'organisation' : 'department', byDepartment });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/admin/users', auth, adminOnly, async (req,res) => {
  try { res.json((await db.find({},{ password:0 })).map(u=>({ ...u, id:u._id })).sort(byNameAZ)); }
  catch(e) { res.status(500).json({ error:e.message }); }
});

app.post('/api/admin/users', auth, adminOnly, async (req,res) => {
  try {
    const { name, email, password, role, title, department, org, sendWelcomeEmail, isAdmin } = req.body; const accessLevel = normLevel(req.body.accessLevel);
    if (!name||!email||!password) return res.status(400).json({ error:'Name, email, password required' });
    if (await db.findOne({ email:{ $regex:new RegExp(`^${email}$`,'i') } }))
      return res.status(409).json({ error:'Email already exists' });
    const roleDoc = await rolesDb.findOne({ name:role });
    // The title (level) decides access; fall back to a raw accessLevel only for
    // older callers that don't send one.
    const titleDoc = title ? await findTitle(title) : null;
    if (title && !titleDoc) return res.status(400).json({ error:'Unknown title' });
    const user = await db.insert({
      name, email:email.toLowerCase(), password:bcrypt.hashSync(password,10),
      role:normalizeRole(role)||'Analyst', department:department||'Operations',
      title: titleDoc ? titleDoc.name : null,
      accessLevel: titleDoc ? titleDoc.accessLevel : (accessLevel||(roleDoc?.accessLevel)||'analyst'),
      org:org||'SARE Analytics', active:true, createdAt:new Date(),
      isAdmin: isAdmin === true || normalizeRole(role) === 'admin'
    });
    if (sendWelcomeEmail !== false) {
      await sendEmail(email, 'Welcome to the SARE Workflow Management System — your login details', welcomeEmail(name, email, password, role||'Analyst', department||'Operations'));
    }
    res.json({ ...user, id:user._id, password:undefined, emailSent:!!resend });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

app.put('/api/admin/users/:id', auth, adminOnly, async (req,res) => {
  try {
    const { name, email, role, title, department, org, active, password, onLeave, isAdmin } = req.body; const accessLevel = normLevel(req.body.accessLevel);
    const user = await db.findOne({ _id:req.params.id }, { password:0 });
    const update = { name, email:email?.toLowerCase(), role:normalizeRole(role), department, accessLevel, org, active };
    // Admin rights follow the explicit switch, never the job role. An existing admin
    // keeps them when their role is changed (e.g. to Manager) unless the switch is
    // deliberately turned off — and you can't switch off your own, or the last admin's.
    if (user) {
      const wasAdmin = isAdminUser(user);
      const wantAdmin = typeof isAdmin === 'boolean' ? isAdmin : (wasAdmin || normalizeRole(role) === 'admin');
      if (wasAdmin && !wantAdmin) {
        if (user._id === req.user.id) return res.status(400).json({ error:"You can't remove your own administrator access." });
        const admins = (await db.find({})).filter(u => isAdminUser(u) && u.active !== false);
        if (admins.length <= 1) return res.status(400).json({ error:'There must be at least one active administrator.' });
      }
      update.isAdmin = wantAdmin;
    }
    if (title) {
      const titleDoc = await findTitle(title);
      if (!titleDoc) return res.status(400).json({ error:'Unknown title' });
      update.title = titleDoc.name;
      update.accessLevel = titleDoc.accessLevel;   // the title is what grants access
    }
    if (typeof onLeave === 'boolean') {
      update.onLeave = onLeave;
      if (user && user.onLeave !== onLeave) update.leaveSince = onLeave ? new Date() : null;
    }
    let emailResult = null;
    if (password && password.length >= 8) {
      update.password = bcrypt.hashSync(password,10);
      emailResult = await sendEmail(user.email, 'Your SARE Workflow Management System password has been reset', passwordResetEmail(user.name, user.email, password));
    }
    if (user && user.active !== active) {
      await sendEmail(user.email, `Your SARE Workflow Management System account has been ${active?'activated':'disabled'}`, accountStatusEmail(user.name, active));
    }
    await db.update({ _id:req.params.id }, { $set:update });
    const emailStatus = emailResult ? (emailResult.skipped ? 'skipped' : emailResult.error ? 'failed' : 'sent') : null;
    res.json({ success:true, passwordChanged: !!password && password.length >= 8, emailStatus });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

// ── Self-service leave status — mark yourself out on leave / back from leave ───
app.post('/api/users/me/leave', auth, async (req,res) => {
  try {
    const { onLeave } = req.body;
    if (typeof onLeave !== 'boolean') return res.status(400).json({ error: 'onLeave must be true or false' });
    await db.update({ _id: req.user.id }, { $set: { onLeave, leaveSince: onLeave ? new Date() : null } });
    res.json({ success: true, onLeave });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Dedicated password reset (used by the admin "Reset & send now" action) ─────
app.post('/api/admin/users/:id/reset-password', auth, adminOnly, async (req,res) => {
  try {
    const { password } = req.body;
    if (!password || password.length < 8) return res.status(400).json({ error: 'Password must be at least 8 characters' });
    const user = await db.findOne({ _id: req.params.id }, { password:0 });
    if (!user) return res.status(404).json({ error: 'User not found' });
    await db.update({ _id: req.params.id }, { $set: { password: bcrypt.hashSync(password,10) } });
    const emailResult = await sendEmail(user.email, 'Your SARE Workflow Management System password has been reset', passwordResetEmail(user.name, user.email, password));
    const emailStatus = emailResult.skipped ? 'skipped' : emailResult.error ? 'failed' : 'sent';
    res.json({ success:true, emailStatus });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

app.delete('/api/admin/users/:id', auth, adminOnly, async (req,res) => {
  try {
    if (req.params.id === req.user.id) return res.status(400).json({ error:"Cannot delete your own account" });
    await db.remove({ _id:req.params.id });
    res.json({ success:true });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

app.get('/api/dept/members', auth, async (req,res) => {
  try {
    // Same scoping as everywhere else: a genuine (non-admin) executive sees
    // everyone; anyone else — including a plain admin — sees their own
    // department plus whatever they currently hold an approved access grant
    // for. This feeds the owner/reliever/reviewer pickers on schedules and the
    // offboarding flow, so a looser rule here would quietly reopen the same
    // cross-department leak those are guarded against elsewhere.
    // "My Team" is strictly your own department — nobody else, whatever else you may be
    // allowed to see elsewhere (an "All depts" role, a department grant, an executive
    // level). The pickers still use the wider, permission-based list below.
    if (req.query.scope === 'mine') {
      const mine = await db.find({ department: req.user.department }, { password:0 });
      return res.json(mine.sort(byNameAZ).map(u=>({ id:u._id, name:u.name, email:u.email, role:u.role, jobRole:u.role, department:u.department, accessLevel:u.accessLevel, title:u.title||null, active:u.active, onLeave:!!u.onLeave, lastLogin:u.lastLogin||null })));
    }
    const isExec = await hasOrgWideVisibility(req.user);
    const visibleDepts = isExec ? null : await getVisibleDepartments(req.user);
    const query = visibleDepts ? { department: { $in: visibleDepts } } : {};
    const users = await db.find(query, { password:0 });
    res.json(users.sort(byNameAZ).map(u=>({ id:u._id, name:u.name, email:u.email, role:u.role, department:u.department, accessLevel:u.accessLevel, title:u.title||null, active:u.active, onLeave:!!u.onLeave, lastLogin:u.lastLogin })));
  } catch(e) { res.status(500).json({ error:e.message }); }
});

// ── Mark someone as exited and move their report schedules to a replacement ───
// Same scoping as schedule assignment: a manager (or above) can only do this within
// their own department; executives/admins can do it across departments. The
// replacement must always be in the same department as the person leaving, since
// that's whose work they're inheriting.
app.post('/api/dept/offboard', auth, async (req,res) => {
  try {
    const isAdminOrExec = req.user.role === 'admin' || req.user.accessLevel === 'executive';
    const allowed = isAdminOrExec || ['executive','senior','manager'].includes(req.user.accessLevel);
    if (!allowed) return res.status(403).json({ error: 'Manager role or above required to offboard a team member' });

    const { userId, replacementId } = req.body;
    if (!userId || !replacementId) return res.status(400).json({ error: 'Both the exiting user and a replacement are required' });
    if (userId === replacementId) return res.status(400).json({ error: 'The replacement must be a different person from the one exiting' });

    const exitingUser = await db.findOne({ _id: userId }, { password:0 });
    if (!exitingUser) return res.status(404).json({ error: 'User not found' });
    if (!isAdminOrExec && exitingUser.department !== req.user.department)
      return res.status(403).json({ error: 'You can only offboard people within your own department' });

    const replacementUser = await db.findOne({ _id: replacementId }, { password:0 });
    if (!replacementUser) return res.status(404).json({ error: 'Replacement user not found' });
    if (replacementUser.department !== exitingUser.department)
      return res.status(400).json({ error: 'The replacement must be in the same department as the person exiting' });
    if (replacementUser.active === false)
      return res.status(400).json({ error: 'The replacement must be an active user' });

    // Deactivate the exiting user. Their historical submissions, notes and past report
    // ownership are left alone — only their account access and live assignments change.
    await db.update({ _id: userId }, { $set: {
      active: false, exitedAt: new Date(), exitedBy: req.user.id, exitedByName: req.user.name, replacedBy: replacementId
    } });
    await sendEmail(exitingUser.email, 'Your SARE Workflow Management System account has been disabled', accountStatusEmail(exitingUser.name, false));

    // Move every live schedule where this person was the owner, the reliever, or a
    // reviewer over to the replacement, so nothing is left pointing at someone who can
    // no longer act on it.
    const owned = await schedulesDb.find({ ownerId: userId });
    for (const s of owned) {
      await schedulesDb.update({ _id: s._id }, { $set: {
        ownerId: replacementId, ownerName: replacementUser.name, ownerEmail: replacementUser.email
      } });
    }
    const relieved = await schedulesDb.find({ relieverId: userId });
    for (const s of relieved) {
      await schedulesDb.update({ _id: s._id }, { $set: {
        relieverId: replacementId, relieverName: replacementUser.name, relieverEmail: replacementUser.email
      } });
    }
    const reviewed = await schedulesDb.find({ reviewerIds: userId });
    for (const s of reviewed) {
      const nextReviewers = Array.from(new Set((s.reviewerIds||[]).map(id => id === userId ? replacementId : id)));
      await schedulesDb.update({ _id: s._id }, { $set: { reviewerIds: nextReviewers } });
    }

    // The two transfers above can collide: if the replacement was already the reliever
    // on a schedule the exiting person owned (or vice versa), they'd end up as both
    // owner and reliever — a state the rest of the app won't let anyone save. Find them
    // a stand-in reliever from the same department; if there's truly no one else, leave
    // it for the manager to pick by hand and say so in the response.
    const conflicted = await schedulesDb.find({ ownerId: replacementId, relieverId: replacementId });
    let needsManualReliever = 0;
    if (conflicted.length) {
      const deptMates = (await db.find({ department: exitingUser.department, active: true }, { password:0 }))
        .filter(u => u._id !== replacementId);
      const standIn = deptMates[0] || null;
      for (const s of conflicted) {
        if (standIn) {
          await schedulesDb.update({ _id: s._id }, { $set: { relieverId: standIn._id, relieverName: standIn.name, relieverEmail: standIn.email } });
        } else {
          needsManualReliever++;
        }
      }
    }

    const totalMoved = owned.length + relieved.length + reviewed.length;
    if (totalMoved > 0) {
      await sendEmail(replacementUser.email,
        `You've taken over ${totalMoved} report${totalMoved===1?'':'s'} from ${exitingUser.name}`,
        offboardTransferEmail(replacementUser.name, exitingUser.name, owned.length, relieved.length, reviewed.length)
      );
    }

    res.json({
      success: true,
      deactivatedUser: { id: exitingUser._id, name: exitingUser.name },
      replacement: { id: replacementUser._id, name: replacementUser.name },
      transferred: { owner: owned.length, reliever: relieved.length, reviewer: reviewed.length, total: totalMoved },
      needsManualReliever
    });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Access requests — the admin "back" functionality ──────────────────────────
// Admin accounts no longer see other departments' report content by default
// (schedules/submissions/KPIs/history). An admin who genuinely needs a look into
// another department's reports can request time-boxed access; that department's
// manager, or any genuine (non-admin) executive, can approve or deny it. Every
// request and decision is logged in accessRequestsDb for an audit trail. Grants
// expire automatically after a fixed window rather than lingering indefinitely.
const ACCESS_GRANT_HOURS = 48;

// Admin requests access to a department's reports.
app.post('/api/access-requests', auth, async (req,res) => {
  try {
    if (req.user.role !== 'admin') return res.status(403).json({ error: 'Only admin accounts need to request cross-department access' });
    const { department, reason } = req.body || {};
    if (!department) return res.status(400).json({ error: 'Department is required' });
    if (department === req.user.department) return res.status(400).json({ error: 'You already have access to your own department' });
    const deptExists = await deptDb.findOne({ name: department });
    if (!deptExists) return res.status(400).json({ error: 'Unknown department' });
    const request = {
      requestedBy: req.user.id,
      requestedByName: req.user.name,
      department,
      reason: reason || '',
      status: 'pending',
      createdAt: new Date()
    };
    const saved = await accessRequestsDb.insert(request);
    res.json({ ...saved, id: saved._id });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// The admin's own requests (history of what they've asked for and its status).
app.get('/api/access-requests/mine', auth, async (req,res) => {
  try {
    if (req.user.role !== 'admin') return res.json([]);
    const mine = await accessRequestsDb.find({ requestedBy: req.user.id }).sort({ createdAt: -1 });
    res.json(mine.map(r => ({ ...r, id: r._id })));
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Requests this user can approve: their own department's manager-level+ users, or
// any genuine executive who can approve for any department.
app.get('/api/access-requests/inbox', auth, async (req,res) => {
  try {
    const isExec = await hasOrgWideVisibility(req.user);
    const canApproveOwnDept = ['manager','senior','executive'].includes(req.user.accessLevel) && req.user.role !== 'admin';
    if (!isExec && !canApproveOwnDept) return res.json([]);
    const query = isExec ? { status: 'pending' } : { status: 'pending', department: req.user.department };
    const pending = await accessRequestsDb.find(query).sort({ createdAt: -1 });
    res.json(pending.map(r => ({ ...r, id: r._id })));
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Approve or deny a pending request.
app.post('/api/access-requests/:id/decide', auth, async (req,res) => {
  try {
    const request = await accessRequestsDb.findOne({ _id: req.params.id });
    if (!request) return res.status(404).json({ error: 'Not found' });
    if (request.status !== 'pending') return res.status(400).json({ error: 'This request has already been decided' });

    const isExec = await hasOrgWideVisibility(req.user);
    const canApproveOwnDept = ['manager','senior','executive'].includes(req.user.accessLevel) && req.user.role !== 'admin'
      && req.user.department === request.department;
    if (!isExec && !canApproveOwnDept) return res.status(403).json({ error: 'You are not an approver for this department' });

    const { decision, note } = req.body || {}; // decision: 'approved' | 'denied'
    if (!['approved','denied'].includes(decision)) return res.status(400).json({ error: 'Decision must be approved or denied' });

    const update = {
      status: decision,
      decidedBy: req.user.id,
      decidedByName: req.user.name,
      decidedAt: new Date(),
      note: note || ''
    };
    if (decision === 'approved') {
      update.expiresAt = new Date(Date.now() + ACCESS_GRANT_HOURS * 60 * 60 * 1000);
    }
    await accessRequestsDb.update({ _id: request._id }, { $set: update });

    const requester = await db.findOne({ _id: request.requestedBy });
    if (requester) {
      const subject = decision === 'approved'
        ? `Access approved: ${request.department} reports`
        : `Access request denied: ${request.department} reports`;
      const body = decision === 'approved'
        ? `<p>${req.user.name} approved your request to view <b>${request.department}</b> reports. This access expires in ${ACCESS_GRANT_HOURS} hours.</p>${note ? `<p>Note: ${note}</p>` : ''}`
        : `<p>${req.user.name} denied your request to view <b>${request.department}</b> reports.</p>${note ? `<p>Note: ${note}</p>` : ''}`;
      await sendEmail(requester.email, subject, body).catch(() => {});
    }

    res.json({ success: true, status: decision, expiresAt: update.expiresAt || null });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Revoke an approved (still-active) grant early.
app.post('/api/access-requests/:id/revoke', auth, async (req,res) => {
  try {
    const request = await accessRequestsDb.findOne({ _id: req.params.id });
    if (!request) return res.status(404).json({ error: 'Not found' });
    if (request.status !== 'approved') return res.status(400).json({ error: 'Only an approved grant can be revoked' });

    const isExec = await hasOrgWideVisibility(req.user);
    const canApproveOwnDept = ['manager','senior','executive'].includes(req.user.accessLevel) && req.user.role !== 'admin'
      && req.user.department === request.department;
    if (!isExec && !canApproveOwnDept) return res.status(403).json({ error: 'You are not an approver for this department' });

    await accessRequestsDb.update({ _id: request._id }, { $set: { status: 'revoked', expiresAt: new Date(0), revokedBy: req.user.id, revokedByName: req.user.name, revokedAt: new Date() } });
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Deletion approval ───────────────────────────────────────────────────────────
// A plain user should never be able to make something disappear unilaterally —
// deleting a report, a task, or a schedule needs a manager's sign-off. Anyone at
// manager level or above (and admin, who already needs adminOnly to reach the
// admin-only delete routes in the first place) can still delete immediately,
// since there's no one "above" them in the department to ask. Below that tier,
// a delete click files a request instead of removing anything, and the actual
// removal only happens once a manager/senior/executive (same department) or any
// genuine executive approves it. Every DELETE route in the app funnels through
// this same gate, so the rule is applied consistently rather than per-endpoint.
function canDeleteDirectly(user) {
  return user.role === 'admin' || ['manager','senior','executive'].includes(user.accessLevel);
}
// A reason is mandatory when a task or core task is deleted (duplicates, mistakes...).
function cleanReason(v) { const t = String(v == null ? '' : v).trim(); return t.length >= 3 ? t.slice(0, 300) : null; }
const REASON_ERROR = 'Say why you are deleting it (for example: duplicate)';
async function logDeletion({ entityType, entityId, label, user, reason, department }) {
  return deletionLogDb.insert({ entityType, entityId, label, reason, department: department || user.department, deletedBy: user.id, deletedByName: user.name, createdAt: new Date() });
}
async function requestDeletion({ entityType, entityId, label, department, user, reason }) {
  return deletionRequestsDb.insert({
    reason: reason || '', entityType, entityId, label: label || '(untitled)', department: department || user.department,
    requestedBy: user.id, requestedByName: user.name, requestedByEmail: user.email,
    status: 'pending', createdAt: new Date()
  });
}
async function performEntityDeletion(entityType, entityId) {
  if (entityType === 'task') { await tasksDb.remove({ _id: entityId }); return; }
  if (entityType === 'history') { await historyDb.remove({ _id: entityId }); await notesDb.remove({ historyId: entityId }, { multi: true }); return; }
  if (entityType === 'schedule') { await schedulesDb.remove({ _id: entityId }); return; }
  if (entityType === 'core_task') { await coreTasksDb.remove({ _id: entityId }); await tasksDb.update({ coreId: entityId }, { $unset:{ coreId:true } }, { multi:true }); return; }
  throw new Error('Unknown entity type: ' + entityType);
}
const DELETION_ENTITY_LABELS = { core_task:'core task', task: 'task', history: 'report', schedule: 'schedule' };

// The requester's own deletion requests, so they can see whether something
// they tried to delete is still pending, was approved, or was denied.
app.get('/api/deletion-requests/mine', auth, async (req,res) => {
  try {
    const mine = await deletionRequestsDb.find({ requestedBy: req.user.id }).sort({ createdAt: -1 });
    res.json(mine.map(r => ({ ...r, id: r._id })));
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Requests this user can approve: their own department's manager-level+ users
// (not admin, who has no department-scoped approval role here), or any genuine
// executive / all-depts role, who can approve for any department.
app.get('/api/deletion-requests/inbox', auth, async (req,res) => {
  try {
    const isExec = await hasOrgWideVisibility(req.user);
    const canApproveOwnDept = ['manager','senior','executive'].includes(req.user.accessLevel) && req.user.role !== 'admin';
    if (!isExec && !canApproveOwnDept) return res.json([]);
    const query = isExec ? { status: 'pending' } : { status: 'pending', department: req.user.department };
    const pending = await deletionRequestsDb.find(query).sort({ createdAt: -1 });
    res.json(pending.map(r => ({ ...r, id: r._id, entityLabel: DELETION_ENTITY_LABELS[r.entityType] || r.entityType })));
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Approve or deny a pending deletion request. Approving actually performs the
// deletion; denying leaves the item untouched.
app.post('/api/deletion-requests/:id/decide', auth, async (req,res) => {
  try {
    const request = await deletionRequestsDb.findOne({ _id: req.params.id });
    if (!request) return res.status(404).json({ error: 'Not found' });
    if (request.status !== 'pending') return res.status(400).json({ error: 'This request has already been decided' });

    const isExec = await hasOrgWideVisibility(req.user);
    const canApproveOwnDept = ['manager','senior','executive'].includes(req.user.accessLevel) && req.user.role !== 'admin'
      && req.user.department === request.department;
    if (!isExec && !canApproveOwnDept) return res.status(403).json({ error: 'You are not an approver for this department' });

    const { decision, note } = req.body || {}; // decision: 'approved' | 'denied'
    if (!['approved','denied'].includes(decision)) return res.status(400).json({ error: 'Decision must be approved or denied' });

    if (decision === 'approved') {
      await performEntityDeletion(request.entityType, request.entityId);
    }
    await deletionRequestsDb.update({ _id: request._id }, { $set: {
      status: decision, decidedBy: req.user.id, decidedByName: req.user.name, decidedAt: new Date(), note: note || ''
    } });

    const requester = await db.findOne({ _id: request.requestedBy });
    if (requester) {
      const kind = DELETION_ENTITY_LABELS[request.entityType] || request.entityType;
      const subject = decision === 'approved' ? `Deletion approved: ${request.label}` : `Deletion request denied: ${request.label}`;
      const body = decision === 'approved'
        ? `<p>${req.user.name} approved your request to delete the ${kind} <b>${request.label}</b>. It has been removed.</p>${note ? `<p>Note: ${note}</p>` : ''}`
        : `<p>${req.user.name} denied your request to delete the ${kind} <b>${request.label}</b>. It has not been removed.</p>${note ? `<p>Note: ${note}</p>` : ''}`;
      await sendEmail(requester.email, subject, body).catch(() => {});
    }

    res.json({ success: true, status: decision });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── File parse ────────────────────────────────────────────────────────────────
const upload = multer({ storage:multer.memoryStorage(), limits:{ fileSize:20*1024*1024 } });
app.post('/api/parse', auth, upload.array('files',10), (req,res) => {
  try {
    const results = [];
    for (const file of (req.files||[])) {
      let text = `FILE: ${file.originalname}\n`;
      if (file.originalname.endsWith('.csv')) { text += file.buffer.toString('utf8').slice(0,8000); }
      else {
        const wb = XLSX.read(file.buffer,{ type:'buffer' });
        wb.SheetNames.forEach(sn => { const rows=XLSX.utils.sheet_to_json(wb.Sheets[sn],{header:1}); text+=`SHEET: ${sn}\n`; rows.slice(0,120).forEach(r=>{ text+=r.join('\t')+'\n'; }); });
      }
      results.push({ name:file.originalname, size:file.size, text:text.slice(0,6000) });
    }
    res.json({ files:results });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

// ── AI proxy with robust JSON parsing ──────────────────────────────────────────
app.post('/api/analyse', auth, requireAI, async (req,res) => {
  try {
    if (!process.env.ANTHROPIC_API_KEY) {
      return res.status(503).json({ error: 'AI service not configured. Add ANTHROPIC_API_KEY to environment variables.' });
    }
    const { prompt, maxTokens, expectJson, skipCache } = req.body;
    if (!prompt) return res.status(400).json({ error: 'Prompt required' });

    const consistencyInstruction = '\n\nCRITICAL ACCURACY RULES: (1) The data includes PRE-COMPUTED FACTS with pre-calculated totals — use these numbers directly and exactly, do not re-derive them. (2) Never estimate, invent, or round creatively. Every figure you state must come directly from the PRE-COMPUTED FACTS or a named raw data row. (3) Two users asking the same question about the same file must get the same answer — consistency is mandatory. (4) If a figure is not in the pre-computed facts, identify the exact rows you are summing and show the arithmetic.';
    const fullPrompt = prompt + consistencyInstruction;
    const cacheKey = hashPrompt(fullPrompt + '|' + (maxTokens||1500) + '|' + (expectJson?'json':'text'));

    const callFn = async () => {
      const { text, continuations, truncated } = await callClaudeWithContinuation({
        client: anthropic,
        model: 'claude-sonnet-4-6',
        initialMessages: [{ role: 'user', content: fullPrompt }],
        max_tokens: maxTokens || 1500
      });
      if (continuations > 0) console.log(`[AUTO-CONTINUE] /api/analyse continued ${continuations}x (truncated=${truncated})`);
      if (expectJson) {
        try {
          const parsed = parseAIJson(text);
          return { text, parsed, success: true, continuations, truncated };
        } catch(parseErr) {
          return { text, parseError: parseErr.message, continuations, truncated };
        }
      }
      return { text, continuations, truncated };
    };

    const result = skipCache ? await callFn() : await getCachedOrCall(cacheKey, callFn);
    res.json(result);
  } catch(e) {
    console.error('Analyse error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// ── Dedicated submission analysis (Haiku model, robust parsing) ───────────────
app.post('/api/analyse-submission', auth, requireAI, async (req, res) => {
  try {
    if (!process.env.ANTHROPIC_API_KEY) {
      return res.status(503).json({ error: 'AI service not configured. Add ANTHROPIC_API_KEY to Render environment variables.' });
    }
    const { title, submitter, department, role, data, skipCache } = req.body;
    const finalResult = await runSubmissionAnalysis({ title, submitter, department, role, data, cacheSuffix: 'submission', skipCache });
    res.json(finalResult);
  } catch(e) {
    console.error('analyse-submission error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// ── Download submitted report file ────────────────────────────────────────────
app.get('/api/submissions/:id/download', auth, async (req,res) => {
  try {
    const sub = await submissionsDb.findOne({ _id: req.params.id });
    if (!sub) return res.status(404).json({ error: 'Submission not found' });
    if (!(await canViewSubmission(req.user, sub))) return res.status(403).json({ error: 'You do not have permission to download this report' });
    if (!sub.fileBuffer) return res.status(404).json({ error: 'File not stored — please resubmit' });
    res.setHeader('Content-Disposition', `attachment; filename="${sub.filename||'report.xlsx'}"`);
    res.setHeader('Content-Type', 'application/octet-stream');
    res.send(Buffer.from(sub.fileBuffer, 'base64'));
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Email test ──────────────────────────────────────────────────────────────
app.post('/api/admin/test-email', auth, adminOnly, async (req,res) => {
  try {
    const result = await sendEmail(req.user.email, 'SARE Workflow Management System — email test', emailBase(`
      <div class="greeting">Email is working! ✅</div>
      <p class="text">Your SARE Workflow Management System email system is configured correctly.</p>`));
    res.json({ success:true, result });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

// ── Report History ────────────────────────────────────────────────────────────
app.post('/api/history', auth, async (req,res) => {
  try {
    const { role, perspective, filename, summary, kpis, swot, insights, recommendations, trends, gapChecker, rawData, visibility, sharedWith } = req.body;
    const record = await historyDb.insert({
      userId: req.user.id, userName: req.user.name,
      department: req.user.department, org: req.user.org,
      role, perspective, filename, summary, kpis, swot, insights,
      recommendations, trends, gapChecker, rawData,
      visibility: visibility || 'private',  // private | department | organisation | shared
      sharedWith: sharedWith || [],          // array of user IDs if visibility is 'shared'
      createdAt: new Date()
    });
    res.json({ id: record._id, success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Chat with Reports — server-side storage, tied to account, no delete route ──
app.get('/api/chat-data', auth, async (req,res) => {
  try {
    const doc = await chatDataDb.findOne({ userId: req.user.id });
    res.json({ threads: doc?.threads || [] });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.put('/api/chat-data', auth, async (req,res) => {
  try {
    const { threads } = req.body;
    if (!Array.isArray(threads)) return res.status(400).json({ error: 'threads must be an array' });
    await chatDataDb.update(
      { userId: req.user.id },
      { $set: { userId: req.user.id, threads, updatedAt: new Date() } },
      { upsert: true }
    );
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});
// Intentionally no DELETE /api/chat-data route — chat history cannot be removed by anyone.


// Manager level and above (admin included, who is further limited by access grants).
// Below this, a person only ever sees their own work — department-wide visibility
// of reports and analyses is a manager privilege.
function isManagerLevel(user) {
  return user.role === 'admin' || ['senior','manager','executive'].includes(user.accessLevel);
}
// Single rule for "may this person open this saved analysis?" used by every
// history endpoint so none of them can drift apart.
async function canViewHistoryRecord(user, record) {
  if (record.userId === user.id) return true;
  const vis = record.visibility || 'department';
  if (vis === 'private') return false;
  if (vis === 'shared') return (record.sharedWith||[]).includes(user.id);
  const orgWide = await hasOrgWideVisibility(user);
  if (vis === 'organisation') return orgWide;
  if (vis === 'department') {
    if (orgWide) return true;
    if (!isManagerLevel(user)) return false;
    return (await getVisibleDepartments(user)).includes(record.department);
  }
  return false;
}
// Same rule for a submitted report file/analysis.
async function canViewSubmission(user, sub) {
  if (sub.submittedById === user.id) return true;
  if (sub.delegatedToId === user.id) return true; // a review delegated to this person
  const schedule = await schedulesDb.findOne({ _id: sub.scheduleId });
  if (schedule && (schedule.reviewerIds||[]).includes(user.id)) return true;
  if (await hasOrgWideVisibility(user)) return true;
  const dept = sub.department || schedule?.department;
  return !!dept && (await getGrantedDepartments(user)).includes(dept);
}

app.get('/api/history', auth, async (req,res) => {
  try {
    const allRecords = await historyDb.find({}).sort({ createdAt: -1 });
    const visible = [];
    for (const r of allRecords) { if (await canViewHistoryRecord(req.user, r)) visible.push(r); }

    res.json(visible.map(r => ({ ...r, id: r._id })));
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/history/:id', auth, async (req,res) => {
  try {
    const record = await historyDb.findOne({ _id: req.params.id });
    if (!record) return res.status(404).json({ error: 'Not found' });
    if (!(await canViewHistoryRecord(req.user, record))) return res.status(403).json({ error: 'You do not have permission to view this analysis' });
    res.json({ ...record, id: record._id });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.delete('/api/history/:id', auth, async (req,res) => {
  try {
    const record = await historyDb.findOne({ _id: req.params.id });
    if (!record) return res.status(404).json({ error: 'Not found' });
    if (record.userId !== req.user.id && req.user.role !== 'admin') {
      return res.status(403).json({ error: 'Only the owner or an admin can delete this analysis' });
    }
    if (!canDeleteDirectly(req.user)) {
      const existing = await deletionRequestsDb.findOne({ entityType: 'history', entityId: record._id, status: 'pending' });
      if (existing) return res.json({ success: true, pending: true, message: 'A deletion request for this report is already awaiting manager approval.' });
      await requestDeletion({ entityType: 'history', entityId: record._id, label: record.filename || 'Report', department: record.department, user: req.user });
      return res.json({ success: true, pending: true, message: 'Deletion requires manager approval — a request has been sent.' });
    }
    await historyDb.remove({ _id: req.params.id });
    await notesDb.remove({ historyId: req.params.id }, { multi: true });
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/history/:id/notes', auth, async (req,res) => {
  try {
    const rec = await historyDb.findOne({ _id: req.params.id });
    if (!rec || !(await canViewHistoryRecord(req.user, rec))) return res.status(403).json({ error:'You do not have permission to view this analysis' });
    res.json(await notesDb.find({ historyId: req.params.id }).sort({ createdAt: 1 })); }
  catch(e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/history/:id/notes', auth, async (req,res) => {
  try {
    const rec = await historyDb.findOne({ _id: req.params.id });
    if (!rec || !(await canViewHistoryRecord(req.user, rec))) return res.status(403).json({ error:'You do not have permission to view this analysis' });
    const note = await notesDb.insert({ historyId: req.params.id, userId: req.user.id, userName: req.user.name, text: req.body.text, createdAt: new Date() });
    res.json(note);
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.put('/api/history/:id/visibility', auth, async (req,res) => {
  try {
    const record = await historyDb.findOne({ _id: req.params.id });
    if (!record) return res.status(404).json({ error: 'Not found' });
    if (record.userId !== req.user.id && req.user.role !== 'admin') {
      return res.status(403).json({ error: 'Only the owner can change visibility' });
    }
    const { visibility, sharedWith } = req.body;
    await historyDb.update({ _id: req.params.id }, { $set: { visibility, sharedWith: sharedWith||[] } });
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/history/compare/:id1/:id2', auth, async (req,res) => {
  try {
    const [a, b] = await Promise.all([historyDb.findOne({ _id: req.params.id1 }), historyDb.findOne({ _id: req.params.id2 })]);
    if (!a || !b) return res.status(404).json({ error: 'One or both records not found' });
    if (!(await canViewHistoryRecord(req.user, a)) || !(await canViewHistoryRecord(req.user, b))) return res.status(403).json({ error: 'You do not have permission to view one of these analyses' });
    res.json({ a: { ...a, id: a._id }, b: { ...b, id: b._id } });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Schedule CRUD ─────────────────────────────────────────────────────────────
app.get('/api/schedules', auth, async (req,res) => {
  try {
    const isExec = await hasOrgWideVisibility(req.user);
    let query = {};
    if (!isExec) {
      // Private by default: only the person the work is allocated to (owner), the manager
      // who created it, a designated reviewer, or the reliever covering it can see a
      // schedule — plus, for an admin only, any department they hold an active access
      // grant for (an ordinary manager gets no such blanket department visibility; it
      // was never part of this app's design, and an admin shouldn't get more than that
      // without an explicit, approved grant).
      const orConds = [{ ownerId: req.user.id }, { reviewerIds: req.user.id }, { createdBy: req.user.id }, { relieverId: req.user.id }];
      const grantedDepts = await getGrantedDepartments(req.user);
      if (grantedDepts.length) orConds.push({ department: { $in: grantedDepts } });
      query = { $or: orConds };
    }
    const schedules = await schedulesDb.find(query).sort({ nextDue: 1 });
    res.json(schedules.map(s => ({ ...s, id: s._id })));
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/schedules', auth, async (req,res) => {
  try {
    const isAdminOrExec = req.user.role === 'admin' || req.user.accessLevel === 'executive';
    const allowed = ['executive','senior','manager'].includes(req.user.accessLevel) || req.user.role === 'admin';
    if (!allowed) return res.status(403).json({ error: 'Senior role or above required to create schedules' });
    const { title, description, reportType, frequency, firstDueDate, ownerId, ownerName, ownerEmail, reviewerIds, department, perspective, relieverId, relieverName, relieverEmail } = req.body;
    if (!title || !firstDueDate || !ownerId) return res.status(400).json({ error: 'Title, due date and owner required' });
    if (!relieverId) return res.status(400).json({ error: 'A reliever (backup) is required for every schedule' });

    // A manager (non-admin, non-executive) may only assign work to people in their own
    // department — enforced here server-side, not just by hiding other departments in the
    // dropdown, so a crafted request can't assign across departments either.
    if (!isAdminOrExec) {
      const [ownerUser, relieverUser] = await Promise.all([
        db.findOne({ _id: ownerId }),
        db.findOne({ _id: relieverId })
      ]);
      if (!ownerUser || ownerUser.department !== req.user.department)
        return res.status(403).json({ error: 'You can only assign report owners within your own department' });
      if (!relieverUser || relieverUser.department !== req.user.department)
        return res.status(403).json({ error: 'You can only assign a reliever within your own department' });
      // Same for reviewers: the picker only ever shows same-department people for
      // a plain manager, but a crafted request could still smuggle in someone
      // else's user id, which would hand that person read access into this
      // department's submissions (via the reviewer check on GET /api/submissions)
      // — exactly the kind of cross-department leak that isn't allowed.
      if ((reviewerIds||[]).length) {
        const reviewerUsers = await db.find({ _id: { $in: reviewerIds } });
        if (reviewerUsers.length !== reviewerIds.length || reviewerUsers.some(u => u.department !== req.user.department)) {
          return res.status(403).json({ error: 'You can only assign reviewers within your own department' });
        }
      }
    }

    const schedule = await schedulesDb.insert({
      title, description: description||'', reportType: reportType||'financial',
      frequency, firstDueDate: new Date(firstDueDate),
      nextDue: new Date(firstDueDate),
      ownerId, ownerName, ownerEmail,
      relieverId, relieverName: relieverName||'', relieverEmail: relieverEmail||'',
      reviewerIds: reviewerIds||[], department: department||req.user.department,
      perspective: perspective||'cfo',
      createdBy: req.user.id, createdByName: req.user.name,
      active: true, createdAt: new Date()
    });
    await sendEmail(ownerEmail,
      `Action required: ${title} is due ${new Date(firstDueDate).toLocaleDateString('en-GB',{day:'2-digit',month:'long',year:'numeric'})}`,
      scheduleNotificationEmail(ownerName, title, description||'', new Date(firstDueDate), reportType||'financial', schedule._id)
    );
    if (relieverEmail) {
      await sendEmail(relieverEmail,
        `You're the backup for: ${title}`,
        relieverAssignedEmail(relieverName, title, ownerName, new Date(firstDueDate))
      );
    }
    res.json({ ...schedule, id: schedule._id });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.put('/api/schedules/:id', auth, async (req,res) => {
  try {
    const schedule = await schedulesDb.findOne({ _id: req.params.id });
    if (!schedule) return res.status(404).json({ error: 'Schedule not found' });
    const isOwner = schedule.createdBy === req.user.id;
    const isAdminOrExec = req.user.role === 'admin' || req.user.accessLevel === 'executive';
    if (!isOwner && !isAdminOrExec) return res.status(403).json({ error: 'Only the schedule creator or an admin/executive can edit this schedule' });
    const { title, description, reportType, frequency, nextDue, ownerId, ownerName, ownerEmail, reviewerIds, department, perspective, active, relieverId, relieverName, relieverEmail } = req.body;

    // Same department restriction as creation applies when a non-admin/exec changes who owns
    // or covers a schedule.
    if (!isAdminOrExec) {
      const [ownerUser, relieverUser] = await Promise.all([
        ownerId ? db.findOne({ _id: ownerId }) : null,
        relieverId ? db.findOne({ _id: relieverId }) : null
      ]);
      if (ownerId && (!ownerUser || ownerUser.department !== req.user.department))
        return res.status(403).json({ error: 'You can only assign report owners within your own department' });
      if (relieverId && (!relieverUser || relieverUser.department !== req.user.department))
        return res.status(403).json({ error: 'You can only assign a reliever within your own department' });
      if (reviewerIds !== undefined && reviewerIds.length) {
        const reviewerUsers = await db.find({ _id: { $in: reviewerIds } });
        if (reviewerUsers.length !== reviewerIds.length || reviewerUsers.some(u => u.department !== req.user.department)) {
          return res.status(403).json({ error: 'You can only assign reviewers within your own department' });
        }
      }
    }

    await schedulesDb.update({ _id: req.params.id }, { $set: { title, description, reportType, frequency, nextDue: nextDue ? new Date(nextDue) : undefined, ownerId, ownerName, ownerEmail, reviewerIds, department, perspective, active, relieverId, relieverName, relieverEmail } });
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.delete('/api/schedules/:id', auth, async (req,res) => {
  try {
    const schedule = await schedulesDb.findOne({ _id: req.params.id });
    if (!schedule) return res.status(404).json({ error: 'Schedule not found' });
    const isOwner = schedule.createdBy === req.user.id;
    const isAdminOrExec = req.user.role === 'admin' || req.user.accessLevel === 'executive';
    if (!isOwner && !isAdminOrExec) return res.status(403).json({ error: 'Only the schedule creator or an admin/executive can delete this schedule' });
    if (!canDeleteDirectly(req.user)) {
      const existing = await deletionRequestsDb.findOne({ entityType: 'schedule', entityId: schedule._id, status: 'pending' });
      if (existing) return res.json({ success: true, pending: true, message: 'A deletion request for this schedule is already awaiting manager approval.' });
      await requestDeletion({ entityType: 'schedule', entityId: schedule._id, label: schedule.title, department: schedule.department, user: req.user });
      return res.json({ success: true, pending: true, message: 'Deletion requires manager approval — a request has been sent.' });
    }
    await schedulesDb.remove({ _id: req.params.id });
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Submissions ───────────────────────────────────────────────────────────────
app.get('/api/submissions', auth, async (req,res) => {
  try {
    const isExec = await hasOrgWideVisibility(req.user);
    const allSubs = await submissionsDb.find({}).sort({ createdAt: -1 });
    if (isExec) return res.json(allSubs.map(s => ({ ...s, id: s._id, fileBuffer: undefined, reportText: undefined })));

    // Get schedules to check reviewer status
    const schedules = await schedulesDb.find({});
    const scheduleMap = {};
    schedules.forEach(sc => { scheduleMap[sc._id] = sc; });

    // An admin is no longer an automatic bypass here — only their own submissions,
    // schedules they review, and (if granted) departments they currently hold an
    // approved access grant for.
    const grantedDepts = await getGrantedDepartments(req.user);
    const visible = allSubs.filter(s => {
      if (s.submittedById === req.user.id) return true; // own submissions
      if (s.delegatedToId === req.user.id) return true; // review delegated to me
      const schedule = scheduleMap[s.scheduleId];
      if (schedule && (schedule.reviewerIds||[]).includes(req.user.id)) return true;
      const dept = s.department || schedule?.department;
      return !!dept && grantedDepts.includes(dept);
    });

    res.json(visible.map(s => ({ ...s, id: s._id, fileBuffer: undefined, reportText: undefined })));
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/submissions/pending', auth, async (req,res) => {
  try {
    const now = new Date();
    const windowEnd = new Date(now.getTime() + 3*24*60*60*1000);

    const ownSchedules = await schedulesDb.find({ ownerId: req.user.id, active: true });
    const ownPending = ownSchedules.filter(s => new Date(s.nextDue) <= windowEnd).map(s => ({ ...s, id: s._id, covering: false }));

    // Also include schedules where this user is the designated reliever, but only
    // while the actual owner is currently marked on leave.
    const relieverSchedules = await schedulesDb.find({ relieverId: req.user.id, active: true });
    const relieverPending = [];
    for (const s of relieverSchedules) {
      if (new Date(s.nextDue) > windowEnd) continue;
      const owner = await db.findOne({ _id: s.ownerId });
      if (owner?.onLeave) relieverPending.push({ ...s, id: s._id, covering: true });
    }

    res.json([...ownPending, ...relieverPending]);
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/submissions', auth, upload.single('report'), async (req,res) => {
  try {
    const { scheduleId, notes } = req.body;
    const lateReason = String(req.body.lateReason || '').trim();
    const schedule = await schedulesDb.findOne({ _id: scheduleId });
    if (!schedule) return res.status(404).json({ error: 'Schedule not found' });
    // Past the due DAY, a submission is still accepted — but only with an
    // explanation, so a manager can see why it slipped instead of just that it did.
    const submittedLate = !!schedule.nextDue && !isSubmittedOnTime(schedule.nextDue, new Date());
    if (submittedLate && lateReason.length < 5) {
      return res.status(400).json({ error: 'This report is past its due date — please give a reason for the delay before submitting.', code: 'LATE_REASON_REQUIRED' });
    }
    let reportText = '';
    if (req.file) {
      if (req.file.originalname.endsWith('.csv')) {
        reportText = req.file.buffer.toString('utf8').slice(0, 35000);
      } else {
        const wb = XLSX.read(req.file.buffer, { type: 'buffer' });
        wb.SheetNames.forEach(sn => {
          const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1 });
          reportText += `SHEET: ${sn} (${rows.length} rows)\n`;
          rows.forEach(r => { reportText += r.join('\t') + '\n'; });
        });
        if (reportText.length > 35000) {
          reportText = reportText.slice(0, 35000) + '\n[NOTE: file truncated — very large file]';
        }
      }
    }
    const submission = await submissionsDb.insert({
      scheduleId, scheduleTitle: schedule.title,
      submittedById: req.user.id, submittedByName: req.user.name,
      department: req.user.department,
      filename: req.file?.originalname || 'Manual submission',
      fileBuffer: req.file ? req.file.buffer.toString('base64') : null,
      fileMime: req.file?.mimetype || null,
      notes: notes||'', reportText,
      dueDateAtSubmission: schedule.nextDue ? new Date(schedule.nextDue) : null,
      isLate: submittedLate, lateReason: submittedLate ? lateReason : '',
      status: 'submitted', createdAt: new Date()
    });
    const nextDue = calcNextDue(schedule.frequency, new Date(schedule.nextDue));
    await schedulesDb.update({ _id: scheduleId }, { $set: { nextDue, lastSubmitted: new Date() } });

    // NOTE: AI analysis is no longer run automatically on submission.
    // Reviewers (or the submitter) trigger it manually via POST /api/submissions/:id/analyse.
    const reviewerUsers = await db.find({ _id: { $in: schedule.reviewerIds||[] } });
    for (const reviewer of reviewerUsers) {
      await sendEmail(reviewer.email,
        `Report submitted: ${schedule.title} — ready for review`,
        submissionNotificationEmail(reviewer.name, schedule.title, req.user.name, submission._id, schedule.reportType)
      );
    }
    res.json({ ...submission, id: submission._id, reportText: undefined });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Manually trigger AI analysis for a submission (on demand, not automatic) ───
app.post('/api/submissions/:id/analyse', auth, async (req, res) => {
  try {
    if (!process.env.ANTHROPIC_API_KEY) {
      return res.status(503).json({ error: 'AI service not configured. Add ANTHROPIC_API_KEY to Render environment variables.' });
    }
    const sub = await submissionsDb.findOne({ _id: req.params.id });
    if (!sub) return res.status(404).json({ error: 'Not found' });
    const isOwner = sub.submittedById === req.user.id;
    const schedule = await schedulesDb.findOne({ _id: sub.scheduleId });
    const isReviewer = (schedule && (schedule.reviewerIds||[]).includes(req.user.id)) || sub.delegatedToId === req.user.id;
    const isExec = await hasOrgWideVisibility(req.user);
    let hasGrant = false;
    if (!isOwner && !isReviewer && !isExec) {
      const dept = sub.department || schedule?.department;
      hasGrant = !!dept && (await getGrantedDepartments(req.user)).includes(dept);
    }
    if (!isOwner && !isReviewer && !isExec && !hasGrant) {
      return res.status(403).json({ error: 'You do not have permission to analyse this submission' });
    }

    const cleanData = (sub.reportText||sub.scheduleTitle||'').replace(/['"\\]/g, ' ').replace(/[^a-zA-Z0-9\s.,;:()+\-/%@=]/g, ' ').replace(/\s+/g, ' ');
    const role = schedule?.perspective || 'cfo';
    const { skipCache } = req.body || {};

    try {
      const analysis = await runSubmissionAnalysis({
        title: sub.scheduleTitle, submitter: sub.submittedByName, department: sub.department || 'Finance',
        role, data: cleanData, cacheSuffix: 'submission', skipCache: !!skipCache
      });
      await submissionsDb.update({ _id: sub._id }, { $set: { autoAnalysis: analysis.result, autoAnalysedAt: new Date(), autoAnalysisError: null } });
      res.json({ ready: true, analysis: analysis.result });
    } catch(e) {
      await submissionsDb.update({ _id: sub._id }, { $set: { autoAnalysisError: e.message } });
      res.status(500).json({ error: e.message });
    }
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/submissions/:id', auth, async (req,res) => {
  try {
    const sub = await submissionsDb.findOne({ _id: req.params.id });
    if (!sub) return res.status(404).json({ error: 'Not found' });
    const isOwner = sub.submittedById === req.user.id;
    if (!isOwner) {
      const schedule = await schedulesDb.findOne({ _id: sub.scheduleId });
      const isReviewer = (schedule && (schedule.reviewerIds||[]).includes(req.user.id)) || sub.delegatedToId === req.user.id;
      const isExec = await hasOrgWideVisibility(req.user);
      let hasGrant = false;
      if (!isReviewer && !isExec) {
        const dept = sub.department || schedule?.department;
        hasGrant = !!dept && (await getGrantedDepartments(req.user)).includes(dept);
      }
      if (!isReviewer && !isExec && !hasGrant) return res.status(403).json({ error: 'You do not have permission to view this submission' });
    }
    res.json({ ...sub, id: sub._id });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Get auto-analysis for a submission ────────────────────────────────────────
app.get('/api/submissions/:id/analysis', auth, async (req,res) => {
  try {
    const sub = await submissionsDb.findOne({ _id: req.params.id });
    if (!sub) return res.status(404).json({ error: 'Not found' });
    const isOwner = sub.submittedById === req.user.id;
    if (!isOwner) {
      const schedule = await schedulesDb.findOne({ _id: sub.scheduleId });
      const isReviewer = (schedule && (schedule.reviewerIds||[]).includes(req.user.id)) || sub.delegatedToId === req.user.id;
      const isExec = await hasOrgWideVisibility(req.user);
      let hasGrant = false;
      if (!isReviewer && !isExec) {
        const dept = sub.department || schedule?.department;
        hasGrant = !!dept && (await getGrantedDepartments(req.user)).includes(dept);
      }
      if (!isReviewer && !isExec && !hasGrant) return res.status(403).json({ error: 'Forbidden' });
    }
    if (sub.autoAnalysis) {
      return res.json({ ready: true, analysis: sub.autoAnalysis, analysedAt: sub.autoAnalysedAt });
    }
    if (sub.autoAnalysisError) {
      return res.json({ ready: false, error: sub.autoAnalysisError });
    }
    res.json({ ready: false, status: 'processing' });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Update submission review status ───────────────────────────────────────────
app.put('/api/submissions/:id/status', auth, async (req,res) => {
  try {
    const sub = await submissionsDb.findOne({ _id: req.params.id });
    if (!sub) return res.status(404).json({ error: 'Not found' });
    const schedule = await schedulesDb.findOne({ _id: sub.scheduleId });
    const isReviewer = (schedule && (schedule.reviewerIds||[]).includes(req.user.id)) || sub.delegatedToId === req.user.id;
    const isExec = await hasOrgWideVisibility(req.user);
    let hasGrant = false;
    if (!isReviewer && !isExec) {
      const dept = sub.department || schedule?.department;
      hasGrant = !!dept && (await getGrantedDepartments(req.user)).includes(dept);
    }
    if (!isReviewer && !isExec && !hasGrant) return res.status(403).json({ error: 'Only reviewers can update status' });
    const { status, reviewNote, score } = req.body;
    const allowed = ['submitted','under_review','closed','pending_info'];
    if (!allowed.includes(status)) return res.status(400).json({ error: 'Invalid status' });
    const scoreNum = (score === undefined || score === null || score === '') ? undefined : Number(score);
    if (scoreNum !== undefined && (isNaN(scoreNum) || scoreNum < 1 || scoreNum > 5)) {
      return res.status(400).json({ error: 'Score must be between 1 and 5' });
    }
    const update = {
      reviewStatus: status,
      reviewNote: reviewNote||'',
      reviewedBy: req.user.name,
      reviewedById: req.user.id,
      reviewedAt: new Date()
    };
    if (scoreNum !== undefined) update.score = scoreNum;
    await submissionsDb.update({ _id: req.params.id }, { $set: update });
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Assignee/reviewer KPIs ─────────────────────────────────────────────────────
app.get('/api/kpis/assignees', auth, async (req,res) => {
  try {
    const isAdmin = req.user.role === 'admin';
    const isExec = await hasOrgWideVisibility(req.user);
    const isSenior = ['senior','manager'].includes(req.user.accessLevel);
    if (!isExec && !isSenior && !isAdmin) return res.status(403).json({ error: 'Manager level or above required' });

    // Optional time window — a specific calendar month, or a custom from/to range —
    // so KPIs can be looked at for a period instead of always being all-time.
    const { from, to, assigneeId } = req.query;
    let allSubs = await submissionsDb.find({});
    if (from) { const f = new Date(from); allSubs = allSubs.filter(s => new Date(s.createdAt) >= f); }
    if (to)   { const t = new Date(to);   allSubs = allSubs.filter(s => new Date(s.createdAt) < t); }
    if (assigneeId) allSubs = allSubs.filter(s => s.submittedById === assigneeId);

    // Department-scope the data itself: only a genuine (non-admin) executive sees
    // the whole organisation. Everyone else — including admin — sees their own
    // department plus any departments they currently hold an approved access grant for.
    const visibleDepts = isExec ? null : await getVisibleDepartments(req.user);
    if (visibleDepts) allSubs = allSubs.filter(s => visibleDepts.includes(s.department));

    // Same date window, same department/assignee scoping, but against the weekly
    // task planner — so "what they planned vs. what they actually got done" shows
    // up on the same KPI row as their report timeliness.
    let allTasks = await tasksDb.find({});
    if (from) { const f = new Date(from); allTasks = allTasks.filter(t => taskFilterDate(t) >= f); }
    if (to)   { const toDate = new Date(to); allTasks = allTasks.filter(t => taskFilterDate(t) < toDate); }
    if (assigneeId) allTasks = allTasks.filter(t => t.ownerId === assigneeId);
    if (visibleDepts) allTasks = allTasks.filter(t => visibleDepts.includes(t.department));
    const tasksByOwner = {};
    allTasks.forEach(t => { (tasksByOwner[t.ownerId] = tasksByOwner[t.ownerId] || []).push(t); });

    const byAssignee = {};
    const nowMs = Date.now();
    const ensureRow = (id, name, department) => {
      if (!byAssignee[id]) {
        byAssignee[id] = {
          assigneeId: id, name: name || 'Unknown', department: department || '',
          totalSubmissions: 0, onTimeCount: 0, lateCount: 0, unknownDueCount: 0, totalLateDays: 0,
          reviewedCount: 0, awaitingReviewCount: 0, totalTurnaroundHours: 0, scoreSum: 0, scoreCount: 0,
          oldestAwaitingHours: 0
        };
      }
      return byAssignee[id];
    };
    // Seed a row for anyone who has tasks but no submissions in this window too,
    // so a person who's only been planning their week still shows up.
    Object.keys(tasksByOwner).forEach(ownerId => {
      const t0 = tasksByOwner[ownerId][0];
      ensureRow(ownerId, t0.ownerName, t0.department);
    });

    allSubs.forEach(s => {
      const key = s.submittedById || 'unknown';
      const a = ensureRow(key, s.submittedByName, s.department);
      a.totalSubmissions++;

      const createdAt = new Date(s.createdAt);
      if (s.dueDateAtSubmission) {
        const due = new Date(s.dueDateAtSubmission);
        if (isSubmittedOnTime(due, createdAt)) {
          a.onTimeCount++;
        } else {
          a.lateCount++;
          a.totalLateDays += workingDaysBetween(due, createdAt);
        }
      } else {
        a.unknownDueCount++;
      }

      const reviewStatus = s.reviewStatus || 'submitted';
      const isReviewed = !!s.reviewedAt;
      if (isReviewed) {
        a.reviewedCount++;
        const hours = (new Date(s.reviewedAt).getTime() - createdAt.getTime()) / (1000*60*60);
        a.totalTurnaroundHours += Math.max(0, hours);
        if (typeof s.score === 'number') { a.scoreSum += s.score; a.scoreCount++; }
      } else if (reviewStatus === 'submitted' || reviewStatus === 'under_review') {
        a.awaitingReviewCount++;
        const waitingHours = (nowMs - createdAt.getTime()) / (1000*60*60);
        if (waitingHours > a.oldestAwaitingHours) a.oldestAwaitingHours = waitingHours;
      }
    });

    const result = Object.values(byAssignee).map(a => {
      const ratedCount = a.onTimeCount + a.lateCount;
      return {
        assigneeId: a.assigneeId,
        name: a.name,
        department: a.department,
        totalSubmissions: a.totalSubmissions,
        onTimeCount: a.onTimeCount,
        lateCount: a.lateCount,
        onTimeRate: ratedCount ? Math.round((a.onTimeCount / ratedCount) * 100) : null,
        avgDaysLate: a.lateCount ? +(a.totalLateDays / a.lateCount).toFixed(1) : null,
        reviewedCount: a.reviewedCount,
        awaitingReviewCount: a.awaitingReviewCount,
        oldestAwaitingHours: +a.oldestAwaitingHours.toFixed(1),
        avgReviewTurnaroundHours: a.reviewedCount ? +(a.totalTurnaroundHours / a.reviewedCount).toFixed(1) : null,
        avgScore: a.scoreCount ? +(a.scoreSum / a.scoreCount).toFixed(1) : null,
        ...(() => {
          const s = aggregateTaskSummaries(tasksByOwner[a.assigneeId] || []);
          return {
            tasksPlanned: s.planned,
            tasksCompletedOnTime: s.doneOnTime,
            tasksDelayed: s.delayed,
            tasksPending: s.pending,
            taskCompletionRate: s.completionRate
          };
        })()
      };
    }).sort((a,b) => b.totalSubmissions - a.totalSubmissions);

    res.json(result);
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── KPI trend over time — same scope/date-window as /api/kpis/assignees, but
// bucketed by period instead of by person, so progress (or regression) is visible
// across the selected window. Buckets by week when the window is short (≤ ~60 days,
// which also covers "a single month"), by month otherwise, so a long window doesn't
// produce dozens of noisy weekly points.
app.get('/api/kpis/trend', auth, async (req,res) => {
  try {
    const isAdmin = req.user.role === 'admin';
    const isExec = await hasOrgWideVisibility(req.user);
    const isSenior = ['senior','manager'].includes(req.user.accessLevel);
    // Anyone may pull their own trend (assigneeId === themselves) — this is what
    // powers the chart on "My Ratings & KPIs" so individuals can see their own
    // on-time rate, accuracy and task completion over time, not just managers
    // looking across a team. Looking at anyone else's, or the whole team's
    // (no assigneeId), still requires manager level or above.
    const isSelfLookup = req.query.assigneeId && req.query.assigneeId === req.user.id;
    if (!isSelfLookup && !isExec && !isSenior && !isAdmin) return res.status(403).json({ error: 'Manager level or above required' });

    const { from, to, assigneeId } = req.query;
    let allSubs = await submissionsDb.find({});
    if (from) { const f = new Date(from); allSubs = allSubs.filter(s => new Date(s.createdAt) >= f); }
    if (to)   { const t = new Date(to);   allSubs = allSubs.filter(s => new Date(s.createdAt) < t); }
    if (assigneeId) allSubs = allSubs.filter(s => s.submittedById === assigneeId);

    const visibleDepts = isExec ? null : await getVisibleDepartments(req.user);
    if (visibleDepts) allSubs = allSubs.filter(s => visibleDepts.includes(s.department));

    // An explicit granularity (the Week/Month toggle on "My KPI trend") wins;
    // otherwise it's picked automatically from how wide the selected window is.
    let granularity = req.query.granularity === 'week' || req.query.granularity === 'month' ? req.query.granularity : null;
    if (allSubs.length === 0) return res.json({ granularity: granularity || 'month', buckets: [] });

    if (!granularity) {
      allSubs.sort((a,b) => new Date(a.createdAt) - new Date(b.createdAt));
      const spanDays = (new Date(allSubs[allSubs.length-1].createdAt) - new Date(allSubs[0].createdAt)) / 86400000;
      granularity = spanDays <= 60 ? 'week' : 'month';
    } else {
      allSubs.sort((a,b) => new Date(a.createdAt) - new Date(b.createdAt));
    }

    // Same window/scope, bucketed the same way, so each point on the trend can
    // carry a task-completion rate alongside on-time rate and accuracy score.
    let allTasks = await tasksDb.find({});
    if (from) { const f = new Date(from); allTasks = allTasks.filter(t => taskFilterDate(t) >= f); }
    if (to)   { const toDate = new Date(to); allTasks = allTasks.filter(t => taskFilterDate(t) < toDate); }
    if (assigneeId) allTasks = allTasks.filter(t => t.ownerId === assigneeId);
    if (visibleDepts) allTasks = allTasks.filter(t => visibleDepts.includes(t.department));
    const taskBucketGroups = {};
    allTasks.forEach(t => {
      const key = granularity === 'week' ? t.weekKey : (() => {
        const d = taskFilterDate(t);
        return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`;
      })();
      (taskBucketGroups[key] = taskBucketGroups[key] || []).push(t);
    });

    const buckets = {};
    allSubs.forEach(s => {
      const createdAt = new Date(s.createdAt);
      let key, label;
      if (granularity === 'week') {
        const wi = getIsoWeekInfo(createdAt);
        key = `${wi.year}-W${String(wi.week).padStart(2,'0')}`;
        label = wi.startLabel;
      } else {
        key = `${createdAt.getFullYear()}-${String(createdAt.getMonth()+1).padStart(2,'0')}`;
        label = createdAt.toLocaleDateString('en-GB', { month:'short', year:'numeric' });
      }
      if (!buckets[key]) buckets[key] = { key, label, total:0, onTimeCount:0, lateCount:0, scoreSum:0, scoreCount:0 };
      const b = buckets[key];
      b.total++;
      if (s.dueDateAtSubmission) {
        const due = new Date(s.dueDateAtSubmission);
        if (isSubmittedOnTime(due, createdAt)) b.onTimeCount++; else b.lateCount++;
      }
      if (typeof s.score === 'number') { b.scoreSum += s.score; b.scoreCount++; }
    });

    const result = Object.values(buckets).sort((a,b) => a.key.localeCompare(b.key)).map(b => {
      const rated = b.onTimeCount + b.lateCount;
      const taskGroup = taskBucketGroups[b.key] || [];
      const taskSummary = granularity === 'week' ? weekTaskSummary(taskGroup, b.key) : aggregateTaskSummaries(taskGroup);
      return {
        key: b.key, label: b.label, totalSubmissions: b.total,
        onTimeRate: rated ? Math.round((b.onTimeCount / rated) * 100) : null,
        avgScore: b.scoreCount ? +(b.scoreSum / b.scoreCount).toFixed(1) : null,
        taskCompletionRate: taskSummary.completionRate
      };
    });
    res.json({ granularity, buckets: result });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// SARE's team is in East Africa Time (UTC+3), but the server (Render) runs in UTC.
// A due date is a calendar DAY, not a moment: a report due on the 10th is on time
// at any point on the 10th, and only late from the 11th. Comparing raw timestamps
// (submittedAt <= dueDate-at-midnight) wrongly flagged anything handed in after
// 00:00 on the due day as late. Both sides are reduced to their EAT calendar date
// and compared as dates.
const EAT_OFFSET_MS = 3 * 60 * 60 * 1000;
function eatDayKey(date) {
  return new Date(new Date(date).getTime() + EAT_OFFSET_MS).toISOString().slice(0, 10);
}
function isSubmittedOnTime(dueDate, submittedAt) {
  return eatDayKey(submittedAt) <= eatDayKey(dueDate);
}

// SARE works Monday–Saturday; Sunday is never counted toward "days late" or "days
// until due" so a weekend doesn't distort KPI efficiency or reminder timing. Counts
// whole calendar days between two dates, skipping any Sunday in between. Returns a
// signed number: positive when `to` is after `from`, negative otherwise.
function workingDaysBetween(from, to) {
  const a = new Date(from); a.setHours(0,0,0,0);
  const b = new Date(to); b.setHours(0,0,0,0);
  if (a.getTime() === b.getTime()) return 0;
  const sign = b > a ? 1 : -1;
  const start = sign === 1 ? a : b;
  const end = sign === 1 ? b : a;
  let count = 0;
  const cur = new Date(start);
  while (cur < end) {
    cur.setDate(cur.getDate() + 1);
    if (cur.getDay() !== 0) count++; // 0 = Sunday, never counted
  }
  return count * sign;
}

function getIsoWeekInfo(date) {
  const d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  const dayNum = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const week = Math.ceil((((d - yearStart) / 86400000) + 1) / 7);
  const monday = new Date(date);
  const day = monday.getDay() || 7;
  monday.setDate(monday.getDate() - day + 1);
  const sunday = new Date(monday);
  sunday.setDate(monday.getDate() + 6);
  const fmt = dt => dt.toLocaleDateString('en-GB', { day:'2-digit', month:'short' });
  return { year: d.getUTCFullYear(), week, startLabel: fmt(monday), endLabel: fmt(sunday) };
}

// weekKey ("YYYY-Www") for a given date, using the same ISO week numbering as
// getIsoWeekInfo above, so a task's planned date and its KPI week always agree.
function weekKeyForDate(date) {
  const { year, week } = getIsoWeekInfo(date);
  return `${year}-W${String(week).padStart(2,'0')}`;
}

// The reverse of weekKeyForDate: given "YYYY-Www", the Monday 00:00 and Sunday
// 23:59:59.999 that week spans (local time) — needed to tell whether a task was
// completed within its own planned week or only caught up later.
function isoWeekRange(weekKey) {
  const [yStr, wStr] = String(weekKey).split('-W');
  const year = Number(yStr), week = Number(wStr);
  const jan4 = new Date(year, 0, 4);
  const jan4Day = jan4.getDay() || 7;
  const week1Monday = new Date(jan4);
  week1Monday.setDate(jan4.getDate() - jan4Day + 1);
  const start = new Date(week1Monday);
  start.setDate(week1Monday.getDate() + (week - 1) * 7);
  start.setHours(0,0,0,0);
  const end = new Date(start);
  end.setDate(start.getDate() + 6);
  end.setHours(23,59,59,999);
  return { start, end };
}

// The date a task counts against for date-range filtering: its planned date when
// set, otherwise the Monday of its planned week (for older tasks created before
// per-day planning existed).
function taskFilterDate(t) {
  if (t.plannedDate) return new Date(t.plannedDate + 'T00:00:00');
  return isoWeekRange(t.weekKey).start;
}

// The weekly task-completion summary a KPI cares about: a task is only "on time"
// if it was marked done within its own planned week. A task finished later, in a
// different week, is never retroactively counted as on-time for the week it was
// planned for — it's either still "pending" (this week hasn't ended yet) or
// "delayed" (its week is over and it still wasn't done in time).
function weekTaskSummary(tasks, weekKey) {
  const { end } = isoWeekRange(weekKey);
  const weekHasEnded = end.getTime() < Date.now();
  let planned = 0, doneOnTime = 0, delayed = 0, pending = 0;
  tasks.forEach(t => {
    if (t.weekKey !== weekKey) return;
    planned++;
    const completedOnTime = t.status === 'done' && t.completedAt && new Date(t.completedAt).getTime() <= end.getTime();
    if (completedOnTime) { doneOnTime++; return; }
    if (weekHasEnded) delayed++; else pending++;
  });
  return { weekKey, planned, doneOnTime, delayed, pending, completionRate: planned ? Math.round((doneOnTime / planned) * 100) : null };
}

// Aggregates weekTaskSummary across every distinct week present in `tasks` —
// used wherever a KPI needs one completion-rate number for a whole date range
// rather than a single week.
function aggregateTaskSummaries(tasks) {
  const weekKeys = Array.from(new Set(tasks.map(t => t.weekKey)));
  let planned = 0, doneOnTime = 0, delayed = 0, pending = 0;
  weekKeys.forEach(wk => {
    const s = weekTaskSummary(tasks, wk);
    planned += s.planned; doneOnTime += s.doneOnTime; delayed += s.delayed; pending += s.pending;
  });
  return { planned, doneOnTime, delayed, pending, completionRate: planned ? Math.round((doneOnTime / planned) * 100) : null };
}

// Historical days are locked for planning: a task can only be created (or have
// its plannedDate moved) for today or a day still to come, never a day that's
// already gone. This is what keeps "planned in advance" meaningful — without it,
// someone could backdate a brand-new task onto a day that's already passed.
// Date-only comparison (midnight to midnight), so "today" is always still open.
function isPastDay(dateStr) {
  const d = new Date(dateStr + 'T00:00:00');
  const today = new Date(); today.setHours(0,0,0,0);
  return d.getTime() < today.getTime();
}
// Same idea for a whole week when no specific day is given: a week that has
// already ended entirely is locked too.
function weekAlreadyEnded(weekKey) {
  return isoWeekRange(weekKey).end.getTime() < Date.now();
}

// ── Weekly task planner (Jira-style: To Do / In Progress / Done) ──────────────
// Freeform personal tasks, one board per ISO week (Mon–Sun), owned by whoever
// created them. A manager (or above) can see a read-only summary of what their
// team members have pending/in-progress/done, and drill into any one person's
// board — but cannot edit another person's tasks.
const TASK_STATUSES = ['todo', 'in_progress', 'done'];

function currentWeekKey() {
  return weekKeyForDate(new Date());
}

// Create a task — on my own board by default, or (manager level and above only)
// on a team member's board, so planning work can be assigned rather than only
// self-added. A specific plannedDate pins the task to one day and its week is
// derived from it; without one it falls back to an explicit weekKey or "this week".
// Priority flags: urgent = red, important = orange, good_to_do = green.
const TASK_PRIORITIES = ['urgent','important','good_to_do'];
function cleanEffort(v) {
  if (v === undefined || v === null || v === '') return null;
  const n = Number(v);
  return Number.isFinite(n) && n >= 0 ? Math.min(Math.round(n*4)/4, 200) : NaN;
}

// A working day holds at most 8 planned hours per person. Every task with an effort
// estimate counts against the day it is planned on, whatever its status.
const DAY_CAPACITY_HOURS = 8;
async function dayLoadHours(ownerId, date, excludeId) {
  const q = { ownerId, plannedDate: date };
  const list = await tasksDb.find(q);
  return list.filter(t => t._id !== excludeId).reduce((a, t) => a + (Number(t.effortHours) || 0), 0);
}
function capacityError(date, used, wanted) {
  const left = Math.max(0, DAY_CAPACITY_HOURS - used);
  return `${date} already has ${used}h planned out of ${DAY_CAPACITY_HOURS}h — only ${left}h left, but this task needs ${wanted}h. Shorten it, split it, or pick another day.`;
}

app.post('/api/tasks', auth, async (req,res) => {
  try {
    const { title, description, weekKey, status, plannedDate, ownerId, priority, impact, effortHours, coreId } = req.body || {};
    if (!title || !title.trim()) return res.status(400).json({ error: 'Title is required' });
    if (!TASK_PRIORITIES.includes(priority)) return res.status(400).json({ error: 'Choose a priority: Urgent, Important or Good to do' });
    const effort = cleanEffort(effortHours);
    if (Number.isNaN(effort)) return res.status(400).json({ error: 'Effort must be a number of hours' });
    if (!effort || effort <= 0) return res.status(400).json({ error: 'Estimate the effort in hours (0.25 to 8) so the day’s workload can be checked' });
    if (effort > DAY_CAPACITY_HOURS) return res.status(400).json({ error: `A single task can’t be more than ${DAY_CAPACITY_HOURS}h — split it into smaller tasks` });
    const st = TASK_STATUSES.includes(status) ? status : 'todo';

    let ownerIdVal = req.user.id, ownerNameVal = req.user.name, ownerDeptVal = req.user.department;
    let assignedById = null, assignedByName = null;
    if (ownerId && ownerId !== req.user.id) {
      const isExec = await hasOrgWideVisibility(req.user);
      const isSenior = ['senior','manager'].includes(req.user.accessLevel);
      const isAdmin = req.user.role === 'admin';
      if (!isExec && !isSenior && !isAdmin) return res.status(403).json({ error: 'Only a manager (or above) can assign a task to someone else' });
      const targetUser = await db.findOne({ _id: ownerId }, { password: 0 });
      if (!targetUser) return res.status(404).json({ error: 'That person was not found' });
      if (!isExec) {
        const visibleDepts = await getVisibleDepartments(req.user);
        if (!visibleDepts.includes(targetUser.department)) {
          return res.status(403).json({ error: 'You can only assign tasks to people in a department you can see' });
        }
      }
      ownerIdVal = targetUser._id; ownerNameVal = targetUser.name; ownerDeptVal = targetUser.department;
      assignedById = req.user.id; assignedByName = req.user.name;
    }

    // A secondary task belongs to a core task: same owner, and it must be planned on a
    // day inside the core task's start–end window so the timeline stays honest.
    let coreDoc = null;
    if (!coreId) return res.status(400).json({ error: 'Every task belongs to a core task — choose the core task this sprint task delivers (add a core task first if you have none)' });
    if (coreId) {
      coreDoc = await coreTasksDb.findOne({ _id: coreId });
      if (!coreDoc) return res.status(404).json({ error: 'That core task was not found' });
      if (coreDoc.completedAt) return res.status(400).json({ error: 'That core task is already complete — reopen it to add more sprint tasks' });
      if (coreDoc.ownerId !== ownerIdVal) return res.status(403).json({ error: 'A sprint task must belong to the same person as its core task' });
      if (!plannedDate) return res.status(400).json({ error: 'Pick the day for this sprint task — it must fall within the core task’s dates' });
      if (plannedDate < coreDoc.startDate || plannedDate > coreDoc.endDate)
        return res.status(400).json({ error: `Pick a day between ${coreDoc.startDate} and ${coreDoc.endDate} — the core task’s dates` });
    }
    const plannedDateVal = plannedDate || null;
    // Lock historical days: a new task can only be planned for today or later,
    // never backdated onto a day that's already gone (and, if no specific day
    // is given, not onto a week that's already fully over either).
    if (plannedDateVal && isPastDay(plannedDateVal)) {
      return res.status(400).json({ error: "You can't plan a task for a day that's already passed — pick today or a day ahead." });
    }
    if (!plannedDateVal && weekKey && weekAlreadyEnded(weekKey)) {
      return res.status(400).json({ error: "That week is already over — plan the task for the current week or later." });
    }
    {
      const used = await dayLoadHours(ownerIdVal, plannedDateVal);
      if (plannedDateVal && used + effort > DAY_CAPACITY_HOURS) return res.status(400).json({ error: capacityError(plannedDateVal, used, effort) });
    }
    const derivedWeekKey = plannedDateVal
      ? weekKeyForDate(new Date(plannedDateVal + 'T00:00:00'))
      : (weekKey || currentWeekKey());

    const task = {
      ownerId: ownerIdVal,
      ownerName: ownerNameVal,
      department: ownerDeptVal,
      title: title.trim(),
      description: description || '',
      coreId: coreDoc ? coreDoc._id : undefined,
      priority,
      // Impact and value lives on the core task; a sprint task inherits it.
      effortHours: effort,
      plannedDate: plannedDateVal,
      weekKey: derivedWeekKey,
      status: st,
      assignedById,
      assignedByName,
      completedAt: st === 'done' ? new Date() : null,
      createdAt: new Date(),
      updatedAt: new Date()
    };
    const saved = await tasksDb.insert(task);
    res.json({ ...saved, id: saved._id });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// My own board for a given week (defaults to the current week).
app.get('/api/tasks/mine', auth, async (req,res) => {
  try {
    const weekKey = req.query.week || currentWeekKey();
    const tasks = await tasksDb.find({ ownerId: req.user.id, weekKey }).sort({ createdAt: 1 });
    res.json(tasks.map(t => ({ ...t, id: t._id })));
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Edit one of my own tasks (title/description/status/week).
app.put('/api/tasks/:id', auth, async (req,res) => {
  try {
    const task = await tasksDb.findOne({ _id: req.params.id });
    if (!task) return res.status(404).json({ error: 'Not found' });
    if (task.ownerId !== req.user.id) return res.status(403).json({ error: 'You can only edit your own tasks' });
    const { title, description, status, weekKey, plannedDate, priority, impact, effortHours } = req.body || {};
    const update = { updatedAt: new Date() };
    if (priority !== undefined) {
      if (!TASK_PRIORITIES.includes(priority)) return res.status(400).json({ error: 'Invalid priority' });
      update.priority = priority;
    }
    if (effortHours !== undefined) {
      const e = cleanEffort(effortHours);
      if (Number.isNaN(e)) return res.status(400).json({ error: 'Effort must be a number of hours' });
      update.effortHours = e;
    }
    if (title !== undefined) {
      if (!title.trim()) return res.status(400).json({ error: 'Title cannot be empty' });
      update.title = title.trim();
    }
    if (description !== undefined) update.description = description;
    if (status !== undefined) {
      if (!TASK_STATUSES.includes(status)) return res.status(400).json({ error: 'Invalid status' });
      update.status = status;
      // completedAt is what the weekly KPI checks against the planned week's end —
      // record it the moment a task is actually marked done, and clear it if the
      // task is reopened, so a flip back to "in progress" can't leave a stale
      // completion time behind.
      if (status === 'done' && task.status !== 'done') update.completedAt = new Date();
      if (status !== 'done') update.completedAt = null;
    }
    if (plannedDate !== undefined) {
      // Same historical-day lock as creation — but only when the date is
      // actually moving to a new value. An existing task that's already dated
      // in the past (because time has simply moved on since it was planned)
      // can still have its status/title/description edited freely; it's only
      // re-dating one onto a past day that's blocked.
      if (plannedDate && task.coreId) {
        const core = await coreTasksDb.findOne({ _id: task.coreId });
        if (core && (plannedDate < core.startDate || plannedDate > core.endDate))
          return res.status(400).json({ error: `Pick a day between ${core.startDate} and ${core.endDate} — the core task’s dates` });
      }
      if (plannedDate && plannedDate !== task.plannedDate && isPastDay(plannedDate)) {
        return res.status(400).json({ error: "You can't move a task onto a day that's already passed — pick today or a day ahead." });
      }
      update.plannedDate = plannedDate || null;
      update.weekKey = plannedDate ? weekKeyForDate(new Date(plannedDate + 'T00:00:00')) : (weekKey || task.weekKey);
    } else if (weekKey !== undefined) {
      update.weekKey = weekKey;
    }
    if (update.effortHours !== undefined || update.plannedDate !== undefined) {
      const day = update.plannedDate !== undefined ? update.plannedDate : task.plannedDate;
      const eff = update.effortHours !== undefined ? update.effortHours : task.effortHours;
      if (update.effortHours !== undefined && (!eff || eff > DAY_CAPACITY_HOURS)) return res.status(400).json({ error: `Effort must be between 0.25 and ${DAY_CAPACITY_HOURS} hours` });
      if (day && eff) {
        const used = await dayLoadHours(task.ownerId, day, task._id);
        if (used + eff > DAY_CAPACITY_HOURS) return res.status(400).json({ error: capacityError(day, used, eff) });
      }
    }
    await tasksDb.update({ _id: req.params.id }, { $set: update });
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Delete one of my own tasks.
app.delete('/api/tasks/:id', auth, async (req,res) => {
  try {
    const task = await tasksDb.findOne({ _id: req.params.id });
    if (!task) return res.status(404).json({ error: 'Not found' });
    if (task.ownerId !== req.user.id) return res.status(403).json({ error: 'You can only delete your own tasks' });
    const reason = cleanReason((req.body && req.body.reason) || req.query.reason);
    if (!reason) return res.status(400).json({ error: REASON_ERROR });
    if (!canDeleteDirectly(req.user)) {
      const existing = await deletionRequestsDb.findOne({ entityType: 'task', entityId: task._id, status: 'pending' });
      if (existing) return res.json({ success: true, pending: true, message: 'A deletion request for this task is already awaiting manager approval.' });
      await requestDeletion({ entityType: 'task', entityId: task._id, label: task.title, department: task.department, user: req.user, reason });
      return res.json({ success: true, pending: true, message: 'Deletion requires manager approval — a request has been sent.' });
    }
    await tasksDb.remove({ _id: req.params.id });
    await logDeletion({ entityType: 'task', entityId: task._id, label: task.title, user: req.user, reason, department: task.department });
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Manager+ read-only view of their team's boards for a week: per-person status
// counts, plus (with ?userId=) the full list of that one person's tasks. Scoped
// the same way as everything else — a manager only ever sees their own
// department; a genuine executive (or an admin with a current access grant)
// can see other departments too.
app.get('/api/tasks/team', auth, async (req,res) => {
  try {
    const isExec = await hasOrgWideVisibility(req.user);
    const isSenior = ['senior','manager'].includes(req.user.accessLevel);
    const isAdmin = req.user.role === 'admin';
    if (!isExec && !isSenior && !isAdmin) return res.status(403).json({ error: 'Manager level or above required' });

    const weekKey = req.query.week || currentWeekKey();
    // A from/to window (month or custom range) replaces the single-week view.
    const period = parsePeriod(req.query);
    const inPeriod = t => !period || (taskFilterDate(t) >= period.from && taskFilterDate(t) < period.toExclusive);
    const visibleDepts = isExec ? null : await getVisibleDepartments(req.user);
    const userQuery = visibleDepts ? { department: { $in: visibleDepts } } : {};
    const teamUsers = await db.find(userQuery, { password: 0 });
    const teamIds = teamUsers.map(u => u._id);

    if (req.query.userId) {
      if (!teamIds.includes(req.query.userId)) return res.status(403).json({ error: 'That person is not in a department you can see' });
      if (period) {
        const tasks = (await tasksDb.find({ ownerId: req.query.userId }).sort({ createdAt: 1 })).filter(inPeriod);
        return res.json({ userId: req.query.userId, from: req.query.from, to: req.query.to, tasks: tasks.map(t => ({ ...t, id: t._id })), summary: aggregateTaskSummaries(tasks) });
      }
      const tasks = await tasksDb.find({ ownerId: req.query.userId, weekKey }).sort({ createdAt: 1 });
      const summary = weekTaskSummary(tasks, weekKey);
      return res.json({ userId: req.query.userId, weekKey, tasks: tasks.map(t => ({ ...t, id: t._id })), summary });
    }

    const allTasks = period
      ? (await tasksDb.find({ ownerId: { $in: teamIds } })).filter(inPeriod)
      : await tasksDb.find({ ownerId: { $in: teamIds }, weekKey });
    const byUser = {};
    teamUsers.forEach(u => {
      byUser[u._id] = { userId: u._id, name: u.name, department: u.department, todo: 0, in_progress: 0, done: 0, total: 0, tasks: [] };
    });
    allTasks.forEach(t => {
      const row = byUser[t.ownerId];
      if (!row) return;
      row[t.status] = (row[t.status] || 0) + 1;
      row.total++;
      row.tasks.push(t);
    });
    const members = Object.values(byUser).map(row => {
      const summary = period ? aggregateTaskSummaries(row.tasks) : weekTaskSummary(row.tasks, weekKey);
      return {
        userId: row.userId, name: row.name, department: row.department,
        todo: row.todo, in_progress: row.in_progress, done: row.done, total: row.total,
        completionRate: summary.completionRate, delayed: summary.delayed, pending: summary.pending
      };
    }).sort((a,b) => a.name.localeCompare(b.name));
    const coreTitles = {}; (await coreTasksDb.find({ ownerId: { $in: teamIds } })).forEach(c => { coreTitles[c._id] = c.title; });
    const tasks = allTasks.filter(t => byUser[t.ownerId]).map(t => ({ id: t._id, ownerId: t.ownerId, ownerName: byUser[t.ownerId].name, title: t.title, status: t.status, priority: t.priority || 'good_to_do', effortHours: t.effortHours || null, plannedDate: t.plannedDate || null, coreTitle: t.coreId ? (coreTitles[t.coreId] || null) : null, assignedByName: t.assignedByName || null }));
    res.json({ weekKey: period ? null : weekKey, from: req.query.from, to: req.query.to, members, tasks });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Inclusive from/to (YYYY-MM-DD) -> [from, toExclusive) Date window, or null when
// either end is missing/invalid so callers fall back to their default view.
function parsePeriod(q) {
  if (!q || !q.from || !q.to) return null;
  const from = new Date(q.from + 'T00:00:00');
  const to = new Date(q.to + 'T00:00:00');
  if (isNaN(from) || isNaN(to) || to < from) return null;
  const toExclusive = new Date(to); toExclusive.setDate(toExclusive.getDate() + 1);
  return { from, toExclusive };
}

// Whether `user` may look at `targetId`'s data: always themselves; otherwise only
// manager level and above, and only someone inside a department they can see.
async function canViewMember(user, targetId) {
  if (targetId === user.id) return true;
  const isExec = await hasOrgWideVisibility(user);
  const isSenior = ['senior','manager'].includes(user.accessLevel);
  if (!isExec && !isSenior && user.role !== 'admin') return false;
  const target = await db.findOne({ _id: targetId });
  if (!target) return false;
  if (isExec) return true;
  return (await getVisibleDepartments(user)).includes(target.department);
}

// Any task list over a period — mine by default, or (manager+) one specific
// person's. Same period filter the Week/Month/Custom buttons drive on screen.
// ── Core tasks ─────────────────────────────────────────────────────────────
// A core task is a bigger goal with a start and end date. Its secondary tasks are
// ordinary planner tasks (so they still count in the weekly efficiency) linked by
// coreId. Progress = secondary tasks done, judged against how much of the timeline
// has elapsed, and flagged: on track / at risk / behind / overdue.
const DAY_MS = 86400000;
const dayNum = ymd => Math.floor(Date.parse(ymd + 'T00:00:00Z') / DAY_MS);
const isYmd = v => typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v) && !Number.isNaN(Date.parse(v + 'T00:00:00Z'));

function describeCore(core, secondaries) {
  const today = eatDayKey(new Date());
  const total = secondaries.length;
  const done = secondaries.filter(t => t.status === 'done').length;
  const inProgress = secondaries.filter(t => t.status === 'in_progress').length;
  const span = Math.max(1, dayNum(core.endDate) - dayNum(core.startDate) + 1);
  const elapsedDays = Math.min(span, Math.max(0, dayNum(today) - dayNum(core.startDate) + 1));
  const timePct = Math.round(elapsedDays / span * 100);
  const progressPct = core.completedAt ? 100 : (total ? Math.round(done / total * 100) : 0);
  const daysLeft = dayNum(core.endDate) - dayNum(today);
  let state, message;
  if (core.completedAt) { state = 'complete'; message = 'Completed ' + eatDayKey(core.completedAt) + '.'; }
  else if (today < core.startDate) { state = 'not_started'; message = `Starts in ${dayNum(core.startDate) - dayNum(today)} day(s).`; }
  else if (today > core.endDate) { state = 'overdue'; message = `Past its end date by ${-daysLeft} day(s) and not marked complete.`; }
  else if (total === 0) {
    if (timePct >= 10) { state = 'at_risk'; message = `${timePct}% of the time has passed and no secondary tasks are planned yet.`; }
    else { state = 'on_track'; message = 'Plan the secondary tasks that will deliver this.'; }
  } else {
    const gap = timePct - progressPct;
    if (gap <= 10) { state = 'on_track'; message = `${progressPct}% done with ${timePct}% of the time used — on track.`; }
    else if (gap <= 30) { state = 'at_risk'; message = `${progressPct}% done but ${timePct}% of the time has gone — at risk.`; }
    else { state = 'behind'; message = `Only ${progressPct}% done with ${timePct}% of the time gone — behind.`; }
  }
  return { state, message, timePct, progressPct, total, done, inProgress, daysLeft,
           readyToComplete: !core.completedAt && total > 0 && done === total };
}

async function listCoreTasks(ownerId) {
  const cores = await coreTasksDb.find({ ownerId });
  const out = [];
  for (const c of cores) {
    const secs = await tasksDb.find({ coreId: c._id });
    out.push({ ...c, id: c._id, ...{ progress: describeCore(c, secs) },
      secondaries: secs.sort((a,b) => String(a.plannedDate||'').localeCompare(String(b.plannedDate||''))).map(t => ({ id:t._id, title:t.title, status:t.status, plannedDate:t.plannedDate, priority:t.priority, effortHours:t.effortHours, impact:t.impact })) });
  }
  return out.sort((a,b) => (a.completedAt?1:0) - (b.completedAt?1:0) || String(a.endDate).localeCompare(String(b.endDate)));
}

app.get('/api/core-tasks', auth, async (req,res) => {
  try {
    let ownerId = req.user.id;
    if (req.query.userId && req.query.userId !== req.user.id) {
      if (!(await canViewMember(req.user, req.query.userId))) return res.status(403).json({ error:'You can only view people in your own department' });
      ownerId = req.query.userId;
    }
    res.json(await listCoreTasks(ownerId));
  } catch(e) { res.status(500).json({ error:e.message }); }
});

app.post('/api/core-tasks', auth, async (req,res) => {
  try {
    const { title, impact, priority, startDate, endDate, ownerId } = req.body || {};
    if (!title || !String(title).trim()) return res.status(400).json({ error:'Give the core task a title' });
    if (!impact || String(impact).trim().length < 5) return res.status(400).json({ error:'Fill in the Impact and value of this core task' });
    if (!TASK_PRIORITIES.includes(priority)) return res.status(400).json({ error:'Choose a priority: Urgent, Important or Good to do' });
    if (!isYmd(startDate) || !isYmd(endDate)) return res.status(400).json({ error:'Set a start date and an end date' });
    if (endDate < startDate) return res.status(400).json({ error:'The end date must be on or after the start date' });
    if (endDate < eatDayKey(new Date())) return res.status(400).json({ error:'The end date has already passed — pick a date ahead' });
    let owner = { id:req.user.id, name:req.user.name, department:req.user.department }, assignedById = null, assignedByName = null;
    if (ownerId && ownerId !== req.user.id) {
      const isExec = await hasOrgWideVisibility(req.user);
      const isMgr = ['senior','manager'].includes(req.user.accessLevel) || req.user.role === 'admin';
      if (!isExec && !isMgr) return res.status(403).json({ error:'Only a manager (or above) can set a core task for someone else' });
      const target = await db.findOne({ _id:ownerId }, { password:0 });
      if (!target) return res.status(404).json({ error:'That person was not found' });
      if (!isExec && !(await getVisibleDepartments(req.user)).includes(target.department))
        return res.status(403).json({ error:'You can only set core tasks for people in a department you can see' });
      owner = { id:target._id, name:target.name, department:target.department };
      assignedById = req.user.id; assignedByName = req.user.name;
    }
    const saved = await coreTasksDb.insert({
      title:String(title).trim(), impact:String(impact).trim(), priority, startDate, endDate,
      ownerId:owner.id, ownerName:owner.name, department:owner.department,
      assignedById, assignedByName, completedAt:null, createdAt:new Date(), updatedAt:new Date()
    });
    res.json({ ...saved, id:saved._id });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

app.put('/api/core-tasks/:id', auth, async (req,res) => {
  try {
    const core = await coreTasksDb.findOne({ _id:req.params.id });
    if (!core) return res.status(404).json({ error:'Not found' });
    if (core.ownerId !== req.user.id) return res.status(403).json({ error:'You can only edit your own core tasks' });
    const { title, impact, priority, startDate, endDate, complete } = req.body || {};
    const u = { updatedAt:new Date() };
    if (title !== undefined) { if (!String(title).trim()) return res.status(400).json({ error:'Title cannot be empty' }); u.title = String(title).trim(); }
    if (impact !== undefined) { if (String(impact).trim().length < 5) return res.status(400).json({ error:'Fill in the Impact and value of this core task' }); u.impact = String(impact).trim(); }
    if (priority !== undefined) { if (!TASK_PRIORITIES.includes(priority)) return res.status(400).json({ error:'Invalid priority' }); u.priority = priority; }
    const s = startDate !== undefined ? startDate : core.startDate, e = endDate !== undefined ? endDate : core.endDate;
    if (startDate !== undefined || endDate !== undefined) {
      if (!isYmd(s) || !isYmd(e)) return res.status(400).json({ error:'Set a start date and an end date' });
      if (e < s) return res.status(400).json({ error:'The end date must be on or after the start date' });
      u.startDate = s; u.endDate = e;
    }
    if (complete === true && !core.completedAt) u.completedAt = new Date();
    if (complete === false) u.completedAt = null;
    await coreTasksDb.update({ _id:core._id }, { $set:u });
    res.json({ success:true });
  } catch(e) { res.status(500).json({ error:e.message }); }
});

app.delete('/api/core-tasks/:id', auth, async (req,res) => {
  try {
    const core = await coreTasksDb.findOne({ _id:req.params.id });
    if (!core) return res.status(404).json({ error:'Not found' });
    if (core.ownerId !== req.user.id) return res.status(403).json({ error:'You can only delete your own core tasks' });
    const reason = cleanReason((req.body && req.body.reason) || req.query.reason);
    if (!reason) return res.status(400).json({ error: REASON_ERROR });
    if (!canDeleteDirectly(req.user)) {
      const existing = await deletionRequestsDb.findOne({ entityType:'core_task', entityId:core._id, status:'pending' });
      if (existing) return res.json({ success:true, pending:true, message:'A deletion request for this core task is already awaiting manager approval.' });
      await requestDeletion({ entityType:'core_task', entityId:core._id, label:core.title, department:core.department, user:req.user, reason });
      return res.json({ success:true, pending:true, message:'Deletion requires manager approval — a request has been sent.' });
    }
    await performEntityDeletion('core_task', core._id);
    await logDeletion({ entityType:'core_task', entityId:core._id, label:core.title, user:req.user, reason, department:core.department });
    res.json({ success:true });
  } catch(e) { res.status(500).json({ error:e.message }); }
});


// Every task of one person, whatever its week — the board's default "All" view,
// grouped by status on screen so nothing planned for a later week is hidden.
app.get('/api/tasks/all', auth, async (req,res) => {
  try {
    const targetId = req.query.userId || req.user.id;
    if (!(await canViewMember(req.user, targetId))) return res.status(403).json({ error: 'You can only view your own tasks or those of people in your department' });
    const tasks = await tasksDb.find({ ownerId: targetId }).sort({ createdAt: 1 });
    res.json({ userId: targetId, readOnly: targetId !== req.user.id, tasks: tasks.map(t => ({ ...t, id: t._id })) });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Performance record + outlook, by week or by month: the last six periods (what was
// planned, finished on time, delayed, still pending) and the next four (what is
// already scheduled, how many hours, how many urgent, which core tasks fall due).
app.get('/api/tasks/outlook', auth, async (req,res) => {
  try {
    const gran = req.query.granularity === 'month' ? 'month' : 'week';
    const targetId = req.query.userId || req.user.id;
    if (!(await canViewMember(req.user, targetId))) return res.status(403).json({ error: 'You can only view your own tasks or those of people in your department' });
    const tasks = await tasksDb.find({ ownerId: targetId });
    const cores = await coreTasksDb.find({ ownerId: targetId });
    const ymd = d => d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0');
    const startOf = d => { const x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); if (gran === 'month') x.setDate(1); else x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); return x; };
    const step = (d, n) => { const x = new Date(d); if (gran === 'month') x.setMonth(x.getMonth() + n); else x.setDate(x.getDate() + 7 * n); return x; };
    const label = d => gran === 'month' ? d.toLocaleDateString('en-GB', { month: 'short', year: 'numeric' }) : 'Wk of ' + d.toLocaleDateString('en-GB', { day: '2-digit', month: 'short' });
    const now = new Date(), cur = startOf(now);
    const bucket = (from) => {
      const to = step(from, 1);
      const inB = tasks.filter(t => { const f = taskFilterDate(t); return f >= from && f < to; });
      const s = aggregateTaskSummaries(inB);
      const open = inB.filter(t => t.status !== 'done');
      const f = ymd(from), tt = ymd(to);
      return { label: label(from), from: f, current: from.getTime() === cur.getTime(), planned: s.planned, doneOnTime: s.doneOnTime, delayed: s.delayed, pending: s.pending, completionRate: s.completionRate,
        completed: inB.filter(t => t.status === 'done').length, open: open.length, urgent: open.filter(t => t.priority === 'urgent').length,
        hours: Math.round(open.reduce((a,t) => a + (Number(t.effortHours) || 0), 0) * 100) / 100,
        coresDue: cores.filter(c => !c.completedAt && c.endDate >= f && c.endDate < tt).map(c => c.title) };
    };
    const record = [], outlook = [];
    for (let i = -5; i <= 0; i++) record.push(bucket(step(cur, i)));
    for (let i = 1; i <= 4; i++) outlook.push(bucket(step(cur, i)));
    res.json({ granularity: gran, record, outlook });
  } catch(e) { res.status(500).json({ error: e.message }); }
});


// ── Outlook / calendar feed (read-only ICS link) ─────────────────────────────
// A user pastes the "published calendar" ICS link from Outlook (or any calendar that
// offers one). The server reads it, expands recurring meetings and lets the planner
// warn about meetings when tasks are being planned. Nothing is ever written back.
const WIN_TZ = { 'E. Africa Standard Time':'Africa/Nairobi','South Africa Standard Time':'Africa/Johannesburg','W. Europe Standard Time':'Europe/Berlin','GMT Standard Time':'Europe/London','UTC':'UTC','Greenwich Standard Time':'Atlantic/Reykjavik','Romance Standard Time':'Europe/Paris','Central Europe Standard Time':'Europe/Budapest','Eastern Standard Time':'America/New_York','Central Standard Time':'America/Chicago','Mountain Standard Time':'America/Denver','Pacific Standard Time':'America/Los_Angeles','India Standard Time':'Asia/Kolkata','Arabian Standard Time':'Asia/Dubai','Arab Standard Time':'Asia/Riyadh','Egypt Standard Time':'Africa/Cairo','W. Central Africa Standard Time':'Africa/Lagos','Central Africa Standard Time':'Africa/Maputo','Israel Standard Time':'Asia/Jerusalem','China Standard Time':'Asia/Shanghai','Tokyo Standard Time':'Asia/Tokyo','AUS Eastern Standard Time':'Australia/Sydney' };
function tzOffsetMin(tz, utcMs) {
  try {
    const f = new Intl.DateTimeFormat('en-US', { timeZone: tz, hourCycle: 'h23', year:'numeric', month:'2-digit', day:'2-digit', hour:'2-digit', minute:'2-digit', second:'2-digit' });
    const p = Object.fromEntries(f.formatToParts(new Date(utcMs)).map(x => [x.type, x.value]));
    return (Date.UTC(+p.year, +p.month-1, +p.day, +p.hour, +p.minute, +p.second) - utcMs) / 60000;
  } catch { return null; }
}
function localToUtc(y, mo, d, h, mi, sec, tz, vtz) {
  const naive = Date.UTC(y, mo-1, d, h, mi, sec);
  const iana = WIN_TZ[tz] || tz;
  if (iana && tzOffsetMin(iana, naive) !== null) {
    let off = tzOffsetMin(iana, naive); let ms = naive - off*60000;
    const off2 = tzOffsetMin(iana, ms); if (off2 !== off) ms = naive - off2*60000;
    return ms;
  }
  const v = vtz && vtz[tz]; if (v !== undefined) return naive - v*60000;
  return naive - 180*60000; // default: East Africa Time
}
function parseIcsDate(val, params, vtz) {
  const m = /^(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})?(Z)?)?$/.exec(String(val).trim());
  if (!m) return null;
  const [ , y, mo, d, h, mi, sec, z ] = m;
  if (h === undefined) return { ms: Date.UTC(+y, +mo-1, +d), allDay: true, ymd: `${y}-${mo}-${d}` };
  if (z) return { ms: Date.UTC(+y, +mo-1, +d, +h, +mi, +(sec||0)) };
  return { ms: localToUtc(+y, +mo, +d, +h, +mi, +(sec||0), params.TZID, vtz) };
}
function parseIcs(text) {
  const raw = String(text).replace(/\r\n[ \t]/g, '').replace(/\n[ \t]/g, '').split(/\r?\n/);
  const vtz = {}; const events = [];
  let cur = null, curTz = null;
  for (const line of raw) {
    if (line === 'BEGIN:VEVENT') { cur = { exdates: [] }; continue; }
    if (line === 'END:VEVENT') { if (cur && cur.start) events.push(cur); cur = null; continue; }
    if (line === 'BEGIN:VTIMEZONE') { curTz = { id: null, std: null }; continue; }
    if (line === 'END:VTIMEZONE') { if (curTz && curTz.id && curTz.std !== null) vtz[curTz.id] = curTz.std; curTz = null; continue; }
    const i = line.indexOf(':'); if (i < 0) continue;
    const head = line.slice(0, i), val = line.slice(i + 1);
    const [name, ...ps] = head.split(';'); const params = {};
    ps.forEach(p => { const [k, v] = p.split('='); params[k.toUpperCase()] = (v || '').replace(/"/g, ''); });
    const N = name.toUpperCase();
    if (curTz && !cur) {
      if (N === 'TZID') curTz.id = val;
      if (N === 'TZOFFSETTO') { const mm = /^([+-])(\d{2})(\d{2})/.exec(val); if (mm && curTz.std === null) curTz.std = (mm[1]==='-'?-1:1) * (+mm[2]*60 + +mm[3]); }
      continue;
    }
    if (!cur) continue;
    if (N === 'SUMMARY') cur.summary = val.replace(/\\,/g, ',').replace(/\\n/gi, ' ').replace(/\;/g, ';').replace(/\\\\/g, '\\');
    else if (N === 'UID') cur.uid = val;
    else if (N === 'STATUS') cur.status = val.toUpperCase();
    else if (N === 'TRANSP') cur.transp = val.toUpperCase();
    else if (N === 'DTSTART') { cur.start = parseIcsDate(val, params, vtz); cur.tz = params.TZID; }
    else if (N === 'DTEND') cur.end = parseIcsDate(val, params, vtz);
    else if (N === 'DURATION') { const dm = /P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?)?/.exec(val); cur.durMs = (((+dm[1]||0)*24 + (+dm[2]||0))*60 + (+dm[3]||0)) * 60000; }
    else if (N === 'RRULE') { cur.rrule = Object.fromEntries(val.split(';').map(x => x.split('='))); }
    else if (N === 'EXDATE') val.split(',').forEach(v => { const p = parseIcsDate(v, params, vtz); if (p) cur.exdates.push(p.ms); });
    else if (N === 'RECURRENCE-ID') { const p = parseIcsDate(val, params, vtz); if (p) cur.recurrenceId = p.ms; }
  }
  return events;
}
function expandEvents(events, fromMs, toMs) {
  const out = []; const DAY = 86400000;
  const overrides = new Set(events.filter(e => e.recurrenceId).map(e => (e.uid || '') + '|' + e.recurrenceId));
  const push = (e, startMs, endMs) => {
    if (e.status === 'CANCELLED') return;
    if (endMs <= fromMs || startMs >= toMs) return;
    out.push({ title: e.summary || '(no title)', startMs, endMs, allDay: !!e.start.allDay, free: e.transp === 'TRANSPARENT' });
  };
  for (const e of events) {
    let dur = e.end ? e.end.ms - e.start.ms : (e.durMs !== undefined ? e.durMs : (e.start.allDay ? DAY : 0));
    if (dur < 0) dur = 0;
    if (!e.rrule || e.recurrenceId) { push(e, e.start.ms, e.start.ms + dur); continue; }
    const r = e.rrule, interval = Math.max(1, +r.INTERVAL || 1), freq = r.FREQ;
    const until = r.UNTIL ? (parseIcsDate(r.UNTIL, {}, {}) || {}).ms : Infinity;
    const countMax = r.COUNT ? +r.COUNT : Infinity;
    const dayCodes = ['SU','MO','TU','WE','TH','FR','SA'];
    const byday = r.BYDAY ? r.BYDAY.split(',').map(x => dayCodes.indexOf(x.replace(/^[+-]?\d+/, ''))).filter(x => x >= 0) : null;
    const startD = new Date(e.start.ms); // wall-clock reference in UTC; DST shifts are approximated by anchoring to the original UTC time of day
    let n = 0, guard = 0;
    const emit = (ms) => { if (ms > until) return false; n++; if (n > countMax) return false; if (!e.exdates.includes(ms) && !overrides.has((e.uid||'') + '|' + ms)) push(e, ms, ms + dur); return true; };
    if (freq === 'DAILY') {
      for (let k = 0; guard++ < 4000; k += interval) { const ms = e.start.ms + k*DAY; if (ms > toMs) break; if (!emit(ms)) break; }
    } else if (freq === 'WEEKLY') {
      const days = byday && byday.length ? byday : [startD.getUTCDay()];
      const wkStart = e.start.ms - ((startD.getUTCDay() + 6) % 7) * DAY; // Monday of the first week (same time of day)
      outer: for (let w = 0; guard++ < 2000; w += interval) {
        for (const dcode of [1,2,3,4,5,6,0]) {
          if (!days.includes(dcode)) continue;
          const ms = wkStart + w*7*DAY + ((dcode + 6) % 7) * DAY;
          if (ms < e.start.ms) continue;
          if (ms > toMs) break outer;
          if (!emit(ms)) break outer;
        }
      }
    } else if (freq === 'MONTHLY') {
      for (let k = 0; guard++ < 600; k += interval) { const dt = new Date(e.start.ms); dt.setUTCMonth(dt.getUTCMonth() + k); const ms = dt.getTime(); if (ms > toMs) break; if (!emit(ms)) break; }
    } else if (freq === 'YEARLY') {
      for (let k = 0; guard++ < 60; k += interval) { const dt = new Date(e.start.ms); dt.setUTCFullYear(dt.getUTCFullYear() + k); const ms = dt.getTime(); if (ms > toMs) break; if (!emit(ms)) break; }
    } else push(e, e.start.ms, e.start.ms + dur);
  }
  return out.sort((a,b) => a.startMs - b.startMs);
}
const eatYmd = ms => new Date(ms + 3*3600000).toISOString().slice(0,10);
const eatHm = ms => new Date(ms + 3*3600000).toISOString().slice(11,16);
const calCache = new Map(); // userId -> { at, events }
function isBlockedCalendarHost(u) {
  if (process.env.ALLOW_LOCAL_CAL === '1') return false;
  const h = u.hostname.toLowerCase();
  return h === 'localhost' || h.endsWith('.local') || h.endsWith('.internal') || /^(127\.|10\.|192\.168\.|169\.254\.|172\.(1[6-9]|2\d|3[01])\.|0\.|\[?::1)/.test(h);
}
function cleanCalendarUrl(v) {
  let t = String(v || '').trim().replace(/^webcal:\/\//i, 'https://');
  let u; try { u = new URL(t); } catch { return { error: 'That does not look like a link' }; }
  if (!(u.protocol === 'https:' || (u.protocol === 'http:' && process.env.ALLOW_LOCAL_CAL === '1'))) return { error: 'The calendar link must start with https://' };
  if (isBlockedCalendarHost(u)) return { error: 'That address is not allowed' };
  return { url: u.toString() };
}
async function fetchIcs(url) {
  const ctl = new AbortController(); const timer = setTimeout(() => ctl.abort(), 12000);
  try {
    const r = await fetch(url, { signal: ctl.signal, redirect: 'follow', headers: { 'Accept': 'text/calendar, */*' } });
    if (!r.ok) throw new Error('The calendar link answered with an error (' + r.status + '). Publish the calendar again and copy the new link.');
    const text = await r.text();
    if (text.length > 8*1024*1024) throw new Error('That calendar is too large to read');
    if (!/BEGIN:VCALENDAR/i.test(text)) throw new Error('That link is not a calendar (ICS) feed');
    return text;
  } catch (e) { if (e.name === 'AbortError') throw new Error('The calendar link took too long to answer'); throw e; }
  finally { clearTimeout(timer); }
}
async function userCalendarEvents(userId, url) {
  const c = calCache.get(userId);
  if (c && c.url === url && Date.now() - c.at < 10*60000) return c.events;
  const events = parseIcs(await fetchIcs(url));
  calCache.set(userId, { at: Date.now(), url, events });
  return events;
}

app.get('/api/calendar/status', auth, async (req,res) => {
  const c = await calendarsDb.findOne({ userId: req.user.id });
  let host = ''; try { host = c ? new URL(c.url).hostname : ''; } catch {}
  res.json({ connected: !!c, host });
});
app.put('/api/calendar/connect', auth, async (req,res) => {
  try {
    const c = cleanCalendarUrl(req.body && req.body.url);
    if (c.error) return res.status(400).json({ error: c.error });
    const events = parseIcs(await fetchIcs(c.url));
    await calendarsDb.update({ userId: req.user.id }, { $set: { userId: req.user.id, url: c.url, updatedAt: new Date() } }, { upsert: true });
    calCache.set(req.user.id, { at: Date.now(), url: c.url, events });
    const now = Date.now();
    res.json({ success: true, upcoming: expandEvents(events, now, now + 14*86400000).filter(e => !e.allDay).length });
  } catch(e) { res.status(400).json({ error: e.message }); }
});
app.delete('/api/calendar', auth, async (req,res) => {
  await calendarsDb.remove({ userId: req.user.id }, { multi: true });
  calCache.delete(req.user.id);
  res.json({ success: true });
});
// Meetings between two EAT days (inclusive), for the logged-in user only.
app.get('/api/calendar/events', auth, async (req,res) => {
  try {
    const cal = await calendarsDb.findOne({ userId: req.user.id });
    if (!cal) return res.json({ connected: false, events: [] });
    const from = /^\d{4}-\d{2}-\d{2}$/.test(req.query.from||'') ? req.query.from : eatYmd(Date.now());
    const to = /^\d{4}-\d{2}-\d{2}$/.test(req.query.to||'') ? req.query.to : eatYmd(Date.now() + 30*86400000);
    const fromMs = Date.parse(from + 'T00:00:00Z') - 3*3600000, toMs = Date.parse(to + 'T00:00:00Z') + 21*3600000;
    const inst = expandEvents(await userCalendarEvents(req.user.id, cal.url), fromMs, toMs);
    const events = [];
    inst.forEach(e => {
      if (e.allDay) { events.push({ title:e.title, date:new Date(e.startMs).toISOString().slice(0,10), allDay:true, hours:0 }); return; }
      events.push({ title:e.title, date:eatYmd(e.startMs), startTime:eatHm(e.startMs), endTime:eatHm(e.endMs), startMs:e.startMs, endMs:e.endMs, allDay:false, free:e.free, hours: Math.round((e.endMs - e.startMs)/900000)/4 });
    });
    res.json({ connected: true, events: events.filter(e => e.date >= from && e.date <= to) });
  } catch(e) { res.status(502).json({ error: e.message }); }
});

// ── Rolling a task forward to the next day that can hold it ─────────────────
const addDaysYmd = (ymd, n) => new Date(Date.parse(ymd + 'T00:00:00Z') + n*86400000).toISOString().slice(0,10);
const isWeekendYmd = ymd => { const d = new Date(ymd + 'T00:00:00Z').getUTCDay(); return d === 0 || d === 6; };
// First working day (Mon–Fri) on which the task still fits inside the 8h limit, and inside
// the core task's end date. A task already past its day is looked at from today; otherwise
// from the day after its planned day.
async function findNextFreeDay(task, core) {
  const today = eatDayKey(new Date());
  const start = task.plannedDate && task.plannedDate >= today ? addDaysYmd(task.plannedDate, 1) : today;
  const limit = core ? core.endDate : addDaysYmd(today, 60);
  const eff = Number(task.effortHours) || 0;
  const all = await tasksDb.find({ ownerId: task.ownerId });
  const load = {}; all.forEach(t => { if (t._id !== task._id && t.plannedDate) load[t.plannedDate] = (load[t.plannedDate] || 0) + (Number(t.effortHours) || 0); });
  for (let d = start; d <= limit; d = addDaysYmd(d, 1)) {
    if (isWeekendYmd(d)) continue;
    if ((load[d] || 0) + eff <= DAY_CAPACITY_HOURS) return { date: d, limit };
  }
  return { date: null, limit };
}
app.post('/api/tasks/:id/roll', auth, async (req,res) => {
  try {
    const task = await tasksDb.findOne({ _id: req.params.id });
    if (!task) return res.status(404).json({ error: 'Not found' });
    if (task.ownerId !== req.user.id) return res.status(403).json({ error: 'You can only move your own tasks' });
    if (task.status === 'done') return res.status(400).json({ error: 'A completed task does not need moving' });
    const core = task.coreId ? await coreTasksDb.findOne({ _id: task.coreId }) : null;
    const { date, limit } = await findNextFreeDay(task, core);
    if (!date) {
      return res.status(409).json({ error: `No working day with ${Number(task.effortHours) || 0}h free before ${core ? 'the core task ends on ' + limit : limit}. Extend the core task’s end date, shorten this task, or free up a day.` });
    }
    // The planning week stays as it was originally planned, so moving a task forward never
    // erases a delay from the weekly on-time figures. The move is recorded on the task.
    await tasksDb.update({ _id: task._id }, { $set: { plannedDate: date, updatedAt: new Date() }, $push: { rolledFrom: task.plannedDate || null } });
    res.json({ success: true, from: task.plannedDate || null, date });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Team workload heatmap: hours planned per person per day ──────────────────
app.get('/api/tasks/team-load', auth, async (req,res) => {
  try {
    const isExec = await hasOrgWideVisibility(req.user);
    const isMgr = ['senior','manager'].includes(req.user.accessLevel) || req.user.role === 'admin';
    if (!isExec && !isMgr) return res.status(403).json({ error: 'Manager level or above required' });
    const from = /^\d{4}-\d{2}-\d{2}$/.test(req.query.from || '') ? req.query.from : eatDayKey(new Date());
    const days = Math.min(31, Math.max(1, parseInt(req.query.days, 10) || 14));
    const to = addDaysYmd(from, days - 1);
    const depts = isExec ? null : await getVisibleDepartments(req.user);
    const users = (await db.find(depts ? { department: { $in: depts } } : {}, { password: 0 })).filter(u => u.active !== false);
    const ids = users.map(u => u._id);
    const tasks = (await tasksDb.find({ ownerId: { $in: ids } })).filter(t => t.plannedDate && t.plannedDate >= from && t.plannedDate <= to);
    const coreTitle = {}; (await coreTasksDb.find({ ownerId: { $in: ids } })).forEach(c => { coreTitle[c._id] = c.title; });
    const rows = users.map(u => {
      const byDay = {};
      tasks.filter(t => t.ownerId === u._id).forEach(t => {
        const c = byDay[t.plannedDate] = byDay[t.plannedDate] || { hours: 0, tasks: [] };
        c.hours += Number(t.effortHours) || 0;
        c.tasks.push({ title: t.title, status: t.status, priority: t.priority || 'good_to_do', effortHours: t.effortHours || 0, core: t.coreId ? (coreTitle[t.coreId] || null) : null });
      });
      return { userId: u._id, name: u.name, department: u.department, byDay };
    }).sort((a,b) => a.name.localeCompare(b.name));
    res.json({ from, to, days, capacity: DAY_CAPACITY_HOURS, rows });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Review queue, review capacity and delegation ─────────────────────────────
const isReviewerOf = (user, sub, schedule) => (schedule && (schedule.reviewerIds||[]).includes(user.id)) || sub.delegatedToId === user.id;
function reviewFlags(sub) {
  const ins = (sub.autoAnalysis && sub.autoAnalysis.insights) || [];
  const critical = ins.filter(i => i.type === 'danger' || i.badge === 'Critical').length;
  const warning = ins.filter(i => i.type === 'warning' || i.badge === 'Watch').length;
  return { analysed: !!sub.autoAnalysis, critical, warning };
}
async function buildReviewQueue(user) {
  const [subs, schedules] = await Promise.all([submissionsDb.find({}), schedulesDb.find({})]);
  const sch = {}; schedules.forEach(x => { sch[x._id] = x; });
  const now = Date.now();
  const mine = subs.filter(s => (s.reviewStatus || 'submitted') !== 'closed' && isReviewerOf(user, s, sch[s.scheduleId]));
  const items = mine.map(s => {
    const f = reviewFlags(s);
    const ageDays = Math.max(0, (now - new Date(s.createdAt).getTime()) / 86400000);
    const firstTime = !subs.some(o => o._id !== s._id && o.scheduleId === s.scheduleId && o.submittedById === s.submittedById && new Date(o.createdAt) < new Date(s.createdAt));
    const waiting = (s.reviewStatus === 'pending_info');
    const reasons = [];
    let score = 0;
    if (s.isLate) { score += 30; reasons.push('Submitted late'); }
    if (f.critical) { score += Math.min(40, 25 + 5 * (f.critical - 1)); reasons.push(`${f.critical} critical finding${f.critical===1?'':'s'} flagged by the AI`); }
    if (f.warning) { score += 8; reasons.push(`${f.warning} item${f.warning===1?'':'s'} to watch`); }
    if (firstTime) { score += 15; reasons.push('First report from this person on this schedule'); }
    if (!f.analysed) { score += 5; reasons.push('Not analysed yet'); }
    const ageScore = Math.min(24, Math.round(ageDays * 4)); score += ageScore;
    if (ageDays >= 3) reasons.push(`Waiting ${Math.floor(ageDays)} days`);
    let tier = 'normal';
    if (waiting) tier = 'waiting';
    else if (score >= 40) tier = 'priority';
    else if (f.analysed && !f.critical && !s.isLate && !firstTime) tier = 'routine';
    let mins = 12;
    if (tier === 'routine') mins = 5;
    else { if (f.critical) mins += 15; if (f.warning) mins += 5; if (firstTime) mins += 10; if (s.isLate) mins += 5; if (!f.analysed) mins += 5; if ((s.reportText || '').length > 20000) mins += 10; }
    if (tier === 'waiting') mins = 0;
    return { id: s._id, title: s.scheduleTitle || 'Report', submitter: s.submittedByName, department: s.department, filename: s.filename,
      createdAt: s.createdAt, ageDays: Math.round(ageDays * 10) / 10, status: s.reviewStatus || 'submitted', isLate: !!s.isLate, lateReason: s.lateReason || '',
      analysed: f.analysed, critical: f.critical, warning: f.warning, firstTime, score, tier, estMinutes: Math.min(60, mins), reasons,
      delegatedToId: s.delegatedToId || null, delegatedToName: s.delegatedToName || null, delegatedByName: s.delegatedByName || null, delegatedToMe: s.delegatedToId === user.id,
      delegationNote: s.delegationNote || '' };
  }).sort((a, b) => (a.tier === 'waiting') - (b.tier === 'waiting') || b.score - a.score || new Date(a.createdAt) - new Date(b.createdAt));
  return items;
}
// Free hours for review for the rest of this working week: 8h a day, minus the tasks already
// planned on each day and (when an Outlook link is connected) the meetings.
async function reviewCapacity(user, needMinutes, delegable) {
  const nowMs = Date.now(), today = eatYmd(nowMs), hourNow = new Date(nowMs + 3*3600000).getUTCHours() + new Date(nowMs + 3*3600000).getUTCMinutes() / 60;
  let d = today; let dow = new Date(d + 'T00:00:00Z').getUTCDay();
  if (dow === 6) d = addDaysYmd(d, 2); else if (dow === 0) d = addDaysYmd(d, 1);
  const days = []; let cur = d;
  for (let i = 0; i < 7; i++) { if (!isWeekendYmd(cur)) days.push(cur); if (new Date(cur + 'T00:00:00Z').getUTCDay() === 5) break; cur = addDaysYmd(cur, 1); }
  if (!days.length) days.push(d);
  // Friday evening (or later) leaves nothing this week — look at next week instead.
  if (days.length === 1 && days[0] === today && hourNow >= 17) { let n = addDaysYmd(today, 1); while (isWeekendYmd(n)) n = addDaysYmd(n, 1); days.length = 0; cur = n; for (let i = 0; i < 7; i++) { if (!isWeekendYmd(cur)) days.push(cur); if (new Date(cur + 'T00:00:00Z').getUTCDay() === 5) break; cur = addDaysYmd(cur, 1); } }
  const tasks = (await tasksDb.find({ ownerId: user.id })).filter(t => t.plannedDate && days.includes(t.plannedDate) && t.status !== 'done');
  let meetings = {}, calendarConnected = false;
  try {
    const cal = await calendarsDb.findOne({ userId: user.id });
    if (cal) {
      calendarConnected = true;
      const fromMs = Date.parse(days[0] + 'T00:00:00Z') - 3*3600000, toMs = Date.parse(days[days.length-1] + 'T00:00:00Z') + 21*3600000;
      expandEvents(await userCalendarEvents(user.id, cal.url), fromMs, toMs).forEach(e => { if (!e.allDay && !e.free) { const k = eatYmd(e.startMs); meetings[k] = (meetings[k] || 0) + (e.endMs - e.startMs) / 3600000; } });
    }
  } catch { /* an unreachable calendar must never block the queue */ }
  const perDay = days.map(date => {
    let base = DAY_CAPACITY_HOURS;
    if (date === today) base = Math.min(DAY_CAPACITY_HOURS, Math.max(0, 17 - Math.max(8, hourNow)));
    const planned = tasks.filter(t => t.plannedDate === date).reduce((a, t) => a + (Number(t.effortHours) || 0), 0);
    const free = Math.max(0, base - planned - (meetings[date] || 0));
    return { date, free: Math.round(free * 10) / 10, planned: Math.round(planned * 10) / 10, meetings: Math.round((meetings[date] || 0) * 10) / 10 };
  });
  // Only part of a person's free time realistically goes to reviewing; 60% keeps room for everything else.
  const freeHours = Math.round(perDay.reduce((a, x) => a + x.free, 0) * 10) / 10;
  const usable = Math.round(freeHours * 0.6 * 10) / 10;
  const needHours = Math.round(needMinutes / 6) / 10;
  let level = 'ok';
  if (needHours > usable) level = 'over'; else if (needHours > usable * 0.75) level = 'tight';
  let message = `${needHours}h of review waiting against about ${usable}h you can realistically give it this week.`;
  let suggest = [];
  if (level !== 'ok') {
    let over = needHours - usable * (level === 'over' ? 1 : 0.75), got = 0;
    for (const it of delegable.slice().sort((a,b) => b.estMinutes - a.estMinutes)) { if (got >= over) break; suggest.push(it.id); got += it.estMinutes / 60; }
    message += suggest.length ? ` Delegate or close ${suggest.length} routine item${suggest.length===1?'':'s'} (about ${Math.round(got*10)/10}h) to fit.` : ' Consider delegating or moving other work.';
  }
  return { perDay, freeHours, usableHours: usable, needHours, level, message, suggestIds: suggest, calendarConnected };
}
app.get('/api/review/queue', auth, async (req,res) => {
  try {
    const items = await buildReviewQueue(req.user);
    const mine = items.filter(i => !i.delegatedToId || i.delegatedToMe);       // work that is actually on my desk
    const need = mine.filter(i => i.tier !== 'waiting').reduce((a, i) => a + i.estMinutes, 0);
    const delegable = mine.filter(i => i.tier !== 'priority' && i.tier !== 'waiting' && !i.delegatedToMe);
    const capacity = await reviewCapacity(req.user, need, delegable);
    const delegatedOut = items.filter(i => i.delegatedToId && !i.delegatedToMe);
    res.json({ items: mine, delegatedOut, capacity, canDelegate: isManagerLevel(req.user) });
  } catch(e) { res.status(500).json({ error: e.message }); }
});
// Close a routine report on its summary alone — only if it is genuinely routine.
app.post('/api/review/:id/close-on-summary', auth, async (req,res) => {
  try {
    const sub = await submissionsDb.findOne({ _id: req.params.id });
    if (!sub) return res.status(404).json({ error: 'Not found' });
    const schedule = await schedulesDb.findOne({ _id: sub.scheduleId });
    if (!isReviewerOf(req.user, sub, schedule)) return res.status(403).json({ error: 'Only this report’s reviewer can close it' });
    const queue = await buildReviewQueue(req.user);
    const it = queue.find(i => i.id === sub._id);
    if (!it || it.tier !== 'routine') return res.status(400).json({ error: 'This one needs a proper review: it is late, flagged, from a first-time submitter or has not been analysed yet.' });
    await submissionsDb.update({ _id: sub._id }, { $set: { reviewStatus: 'closed', reviewNote: (req.body && req.body.note) || 'Closed on the AI summary (routine report).', reviewedBy: req.user.name, reviewedById: req.user.id, reviewedAt: new Date(), closedOnSummary: true } });
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});
async function delegateTargetOk(user, targetId) {
  const target = await db.findOne({ _id: targetId }, { password: 0 });
  if (!target || target.active === false) return { error: 'That person is not available' };
  if (target._id === user.id) return { error: 'Pick someone else' };
  if (!(await hasOrgWideVisibility(user))) {
    const depts = await getVisibleDepartments(user);
    if (!depts.includes(target.department)) return { error: 'You can only delegate to someone in a department you manage' };
  }
  return { target };
}
app.put('/api/submissions/:id/delegate', auth, async (req,res) => {
  try {
    if (!isManagerLevel(req.user)) return res.status(403).json({ error: 'Only a manager or above can delegate a review' });
    const sub = await submissionsDb.findOne({ _id: req.params.id });
    if (!sub) return res.status(404).json({ error: 'Not found' });
    const schedule = await schedulesDb.findOne({ _id: sub.scheduleId });
    const isMyReview = (schedule && (schedule.reviewerIds||[]).includes(req.user.id)) || sub.delegatedById === req.user.id;
    if (!isMyReview && !(await hasOrgWideVisibility(req.user))) return res.status(403).json({ error: 'You can only delegate reviews that are yours' });
    const { target, error } = await delegateTargetOk(req.user, req.body && req.body.userId);
    if (error) return res.status(400).json({ error });
    if (target._id === sub.submittedById) return res.status(400).json({ error: 'A report cannot be reviewed by the person who submitted it' });
    const note = String((req.body && req.body.note) || '').trim().slice(0, 300);
    await submissionsDb.update({ _id: sub._id }, { $set: { delegatedToId: target._id, delegatedToName: target.name, delegatedById: req.user.id, delegatedByName: req.user.name, delegatedAt: new Date(), delegationNote: note } });
    try { await sendEmail(target.email, `Review delegated to you: ${sub.scheduleTitle}`, emailBase(`<div class="greeting">A review has been delegated to you</div><p class="text">Hi ${target.name}, <strong>${req.user.name}</strong> asked you to review <strong>${sub.scheduleTitle}</strong> (submitted by ${sub.submittedByName}).${note ? ' Note: ' + note.replace(/</g,'&lt;') : ''}</p><a href="${APP_URL}" class="btn">Open Submissions →</a>`)); } catch {}
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});
app.delete('/api/submissions/:id/delegate', auth, async (req,res) => {
  try {
    const sub = await submissionsDb.findOne({ _id: req.params.id });
    if (!sub || !sub.delegatedToId) return res.status(404).json({ error: 'Not delegated' });
    if (sub.delegatedById !== req.user.id && !(await hasOrgWideVisibility(req.user))) return res.status(403).json({ error: 'Only the person who delegated it can take it back' });
    await submissionsDb.update({ _id: sub._id }, { $unset: { delegatedToId: true, delegatedToName: true, delegatedById: true, delegatedByName: true, delegatedAt: true, delegationNote: true } });
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});
// Hand one of my tasks to someone in my department, onto one of THEIR core tasks.
app.post('/api/tasks/:id/delegate', auth, async (req,res) => {
  try {
    if (!isManagerLevel(req.user)) return res.status(403).json({ error: 'Only a manager or above can delegate a task' });
    const task = await tasksDb.findOne({ _id: req.params.id });
    if (!task) return res.status(404).json({ error: 'Not found' });
    if (task.ownerId !== req.user.id) return res.status(403).json({ error: 'You can only delegate your own tasks' });
    if (task.status === 'done') return res.status(400).json({ error: 'A completed task cannot be delegated' });
    const { userId, coreId, plannedDate, note } = req.body || {};
    const { target, error } = await delegateTargetOk(req.user, userId);
    if (error) return res.status(400).json({ error });
    const core = coreId ? await coreTasksDb.findOne({ _id: coreId }) : null;
    if (!core || core.ownerId !== target._id || core.completedAt) return res.status(400).json({ error: `Choose one of ${target.name}’s open core tasks to anchor it to` });
    const day = plannedDate || task.plannedDate;
    if (!day) return res.status(400).json({ error: 'Pick the day for this task' });
    if (day < core.startDate || day > core.endDate) return res.status(400).json({ error: `Pick a day between ${core.startDate} and ${core.endDate} — that core task’s dates` });
    if (isPastDay(day)) return res.status(400).json({ error: 'Pick today or a day ahead' });
    const eff = Number(task.effortHours) || 0;
    const used = await dayLoadHours(target._id, day);
    if (eff && used + eff > DAY_CAPACITY_HOURS) return res.status(400).json({ error: `${target.name} already has ${used}h planned on ${day} — only ${Math.max(0, DAY_CAPACITY_HOURS - used)}h left, but this task needs ${eff}h. Pick another day.` });
    await tasksDb.update({ _id: task._id }, { $set: { ownerId: target._id, ownerName: target.name, department: target.department, coreId: core._id, plannedDate: day, weekKey: weekKeyForDate(new Date(day + 'T00:00:00')), updatedAt: new Date(),
      delegatedFrom: { id: req.user.id, name: req.user.name, at: new Date(), note: String(note || '').trim().slice(0, 300) }, assignedById: req.user.id, assignedByName: req.user.name } });
    try { await sendEmail(target.email, `Task delegated to you: ${task.title}`, emailBase(`<div class="greeting">A task has been delegated to you</div><p class="text">Hi ${target.name}, <strong>${req.user.name}</strong> delegated <strong>${task.title}</strong> to you, planned for ${day}.${note ? ' Note: ' + String(note).replace(/</g,'&lt;') : ''}</p><a href="${APP_URL}" class="btn">Open Task Planner →</a>`)); } catch {}
    res.json({ success: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});
app.get('/api/delegations/mine', auth, async (req,res) => {
  try {
    const tasks = (await tasksDb.find({ 'delegatedFrom.id': req.user.id })).map(t => ({ id: t._id, title: t.title, status: t.status, ownerName: t.ownerName, plannedDate: t.plannedDate, priority: t.priority, effortHours: t.effortHours, at: t.delegatedFrom.at, note: t.delegatedFrom.note }));
    res.json({ tasks });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/tasks/range', auth, async (req,res) => {
  try {
    const period = parsePeriod(req.query);
    if (!period) return res.status(400).json({ error: 'from and to dates (YYYY-MM-DD) are required' });
    const targetId = req.query.userId || req.user.id;
    if (!(await canViewMember(req.user, targetId))) return res.status(403).json({ error: 'You can only view your own tasks or those of people in your department' });
    const tasks = (await tasksDb.find({ ownerId: targetId }).sort({ createdAt: 1 }))
      .filter(t => taskFilterDate(t) >= period.from && taskFilterDate(t) < period.toExclusive);
    res.json({ userId: targetId, readOnly: targetId !== req.user.id, tasks: tasks.map(t => ({ ...t, id: t._id })), summary: aggregateTaskSummaries(tasks) });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Team efficiency ────────────────────────────────────────────────────────────
// How reliably a team delivers: tasks finished within their planned week plus
// reports submitted by their due day, pooled into one on-time rate per person and
// for the whole team. Tasks still inside their week are "pending" and left out of
// the rate (they haven't had the chance to be late yet); a report counts the day
// it's handed in. Scoped like every other team view — own department only unless
// the viewer can see more.
app.get('/api/efficiency/team', auth, async (req,res) => {
  try {
    const isExec = await hasOrgWideVisibility(req.user);
    const isSenior = ['senior','manager'].includes(req.user.accessLevel);
    if (!isExec && !isSenior && req.user.role !== 'admin') return res.status(403).json({ error: 'Manager level or above required' });
    const period = parsePeriod(req.query);
    if (!period) return res.status(400).json({ error: 'from and to dates (YYYY-MM-DD) are required' });

    const visibleDepts = isExec ? null : await getVisibleDepartments(req.user);
    const teamUsers = (await db.find(visibleDepts ? { department: { $in: visibleDepts } } : {}, { password: 0 })).filter(u => u.active !== false);
    const ids = teamUsers.map(u => u._id);

    const tasks = (await tasksDb.find({ ownerId: { $in: ids } }))
      .filter(t => taskFilterDate(t) >= period.from && taskFilterDate(t) < period.toExclusive);
    const subs = (await submissionsDb.find({ submittedById: { $in: ids } }))
      .filter(s => new Date(s.createdAt) >= period.from && new Date(s.createdAt) < period.toExclusive);

    const blank = () => ({ taskOnTime: 0, taskDelayed: 0, taskPending: 0, reportOnTime: 0, reportLate: 0 });
    const rows = {};
    teamUsers.forEach(u => { rows[u._id] = { userId: u._id, name: u.name, department: u.department, role: u.role, ...blank() }; });

    const tasksByOwner = {};
    tasks.forEach(t => { (tasksByOwner[t.ownerId] = tasksByOwner[t.ownerId] || []).push(t); });
    Object.entries(tasksByOwner).forEach(([ownerId, list]) => {
      const sum = aggregateTaskSummaries(list);
      rows[ownerId].taskOnTime = sum.doneOnTime; rows[ownerId].taskDelayed = sum.delayed; rows[ownerId].taskPending = sum.pending;
    });

    const lateReports = [];
    subs.forEach(s => {
      const row = rows[s.submittedById];
      if (!row || !s.dueDateAtSubmission) return;
      if (isSubmittedOnTime(s.dueDateAtSubmission, s.createdAt)) row.reportOnTime++;
      else {
        row.reportLate++;
        lateReports.push({
          name: row.name, title: s.scheduleTitle || 'Report', submittedAt: s.createdAt,
          daysLate: workingDaysBetween(new Date(s.dueDateAtSubmission), new Date(s.createdAt)),
          reason: s.lateReason || ''
        });
      }
    });

    const finish = r => {
      const onTime = r.taskOnTime + r.reportOnTime;
      const rated = onTime + r.taskDelayed + r.reportLate;
      return {
        ...r,
        taskRate: (r.taskOnTime + r.taskDelayed) ? Math.round(r.taskOnTime / (r.taskOnTime + r.taskDelayed) * 100) : null,
        reportRate: (r.reportOnTime + r.reportLate) ? Math.round(r.reportOnTime / (r.reportOnTime + r.reportLate) * 100) : null,
        efficiency: rated ? Math.round(onTime / rated * 100) : null
      };
    };
    const members = Object.values(rows).map(finish).sort((a,b) => (b.efficiency ?? -1) - (a.efficiency ?? -1) || a.name.localeCompare(b.name));

    const sumRows = list => list.reduce((acc, r) => {
      Object.keys(blank()).forEach(k => { acc[k] += r[k]; });
      return acc;
    }, blank());
    const team = finish({ ...sumRows(members), name: 'Team overall' });
    const byDept = {};
    members.forEach(m => { (byDept[m.department || '—'] = byDept[m.department || '—'] || []).push(m); });
    const departments = Object.entries(byDept).map(([department, list]) => finish({ department, memberCount: list.length, ...sumRows(list) }))
      .sort((a,b) => a.department.localeCompare(b.department));

    res.json({ from: req.query.from, to: req.query.to, team, departments, members, lateReports: lateReports.sort((a,b) => new Date(b.submittedAt) - new Date(a.submittedAt)).slice(0, 25) });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Task-completion trend over time, for the Task Planner's own chart — either my
// own history (any authenticated user) or the combined history of everyone I can
// see (manager level and above, scoped the same way as /api/tasks/team). Buckets
// by week or month; when no granularity is given it's picked automatically from
// how wide the selected window is, same approach as /api/kpis/trend. The "no
// retroactive fix" rule still applies here via weekTaskSummary/aggregateTaskSummaries.
app.get('/api/tasks/trend', auth, async (req, res) => {
  try {
    const scope = req.query.scope === 'team' ? 'team' : 'mine';
    let ownerIds;
    if (scope === 'team') {
      const isExec = await hasOrgWideVisibility(req.user);
      const isSenior = ['senior','manager'].includes(req.user.accessLevel);
      const isAdmin = req.user.role === 'admin';
      if (!isExec && !isSenior && !isAdmin) return res.status(403).json({ error: 'Manager level or above required' });
      const visibleDepts = isExec ? null : await getVisibleDepartments(req.user);
      const teamUsers = await db.find(visibleDepts ? { department: { $in: visibleDepts } } : {}, { password: 0 });
      ownerIds = teamUsers.map(u => u._id);
    } else {
      ownerIds = [req.user.id];
    }

    const { from, to } = req.query;
    let tasks = ownerIds.length ? await tasksDb.find({ ownerId: { $in: ownerIds } }) : [];
    if (from) { const f = new Date(from); tasks = tasks.filter(t => taskFilterDate(t) >= f); }
    if (to)   { const toDate = new Date(to); tasks = tasks.filter(t => taskFilterDate(t) < toDate); }

    let granularity = req.query.granularity === 'week' || req.query.granularity === 'month' ? req.query.granularity : null;
    if (tasks.length === 0) return res.json({ granularity: granularity || 'week', scope, buckets: [] });
    if (!granularity) {
      const dates = tasks.map(t => taskFilterDate(t).getTime());
      const spanDays = (Math.max(...dates) - Math.min(...dates)) / 86400000;
      granularity = spanDays <= 60 ? 'week' : 'month';
    }

    const groups = {};
    tasks.forEach(t => {
      let key, label;
      if (granularity === 'week') {
        key = t.weekKey;
        label = isoWeekRange(t.weekKey).start.toLocaleDateString('en-GB', { day:'2-digit', month:'short' });
      } else {
        const d = taskFilterDate(t);
        key = `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`;
        label = d.toLocaleDateString('en-GB', { month:'short', year:'numeric' });
      }
      (groups[key] = groups[key] || { key, label, tasks: [] }).tasks.push(t);
    });

    const buckets = Object.values(groups).sort((a,b) => a.key.localeCompare(b.key)).map(g => {
      const summary = granularity === 'week' ? weekTaskSummary(g.tasks, g.key) : aggregateTaskSummaries(g.tasks);
      return { key: g.key, label: g.label, planned: summary.planned, doneOnTime: summary.doneOnTime, delayed: summary.delayed, pending: summary.pending, completionRate: summary.completionRate };
    });

    res.json({ granularity, scope, buckets });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── My own KPIs (any authenticated user, own data only) ────────────────────────
app.get('/api/kpis/mine', auth, async (req,res) => {
  try {
    const subs = (await submissionsDb.find({ submittedById: req.user.id })).sort((a,b) => new Date(b.createdAt) - new Date(a.createdAt));

    const reports = subs.map(s => {
      const createdAt = new Date(s.createdAt);
      const due = s.dueDateAtSubmission ? new Date(s.dueDateAtSubmission) : null;
      const onTime = due ? isSubmittedOnTime(due, createdAt) : null;
      return {
        id: s._id,
        title: s.scheduleTitle || 'Report',
        department: s.department || '',
        createdAt: s.createdAt,
        onTime,
        reviewStatus: s.reviewStatus || 'submitted',
        reviewedAt: s.reviewedAt || null,
        reviewedBy: s.reviewedBy || null,
        reviewNote: s.reviewNote || '',
        score: typeof s.score === 'number' ? s.score : null
      };
    });

    const weekMap = {}, monthMap = {};
    reports.forEach(r => {
      const d = new Date(r.createdAt);
      const wi = getIsoWeekInfo(d);
      const wKey = `${wi.year}-W${String(wi.week).padStart(2,'0')}`;
      if (!weekMap[wKey]) weekMap[wKey] = { key: wKey, year: wi.year, week: wi.week, startLabel: wi.startLabel, endLabel: wi.endLabel, count:0, onTimeCount:0, lateCount:0, scoreSum:0, scoreCount:0 };
      const mKey = `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`;
      if (!monthMap[mKey]) monthMap[mKey] = { key: mKey, year: d.getFullYear(), month: d.getMonth()+1, label: d.toLocaleDateString('en-GB',{month:'long',year:'numeric'}), count:0, onTimeCount:0, lateCount:0, scoreSum:0, scoreCount:0 };
      [weekMap[wKey], monthMap[mKey]].forEach(bucket => {
        bucket.count++;
        if (r.onTime === true) bucket.onTimeCount++;
        else if (r.onTime === false) bucket.lateCount++;
        if (typeof r.score === 'number') { bucket.scoreSum += r.score; bucket.scoreCount++; }
      });
    });
    const finalize = bucket => {
      const rated = bucket.onTimeCount + bucket.lateCount;
      return {
        ...bucket,
        onTimeRate: rated ? Math.round((bucket.onTimeCount / rated) * 100) : null,
        avgScore: bucket.scoreCount ? +(bucket.scoreSum / bucket.scoreCount).toFixed(1) : null
      };
    };
    const byWeek = Object.values(weekMap).map(finalize).sort((a,b) => b.key.localeCompare(a.key));
    const byMonth = Object.values(monthMap).map(finalize).sort((a,b) => b.key.localeCompare(a.key));

    const onTimeReports = reports.filter(r => r.onTime !== null);
    const scoredReports = reports.filter(r => typeof r.score === 'number');
    const overall = {
      totalSubmissions: reports.length,
      onTimeCount: onTimeReports.filter(r => r.onTime).length,
      lateCount: onTimeReports.filter(r => !r.onTime).length,
      onTimeRate: onTimeReports.length ? Math.round((onTimeReports.filter(r=>r.onTime).length / onTimeReports.length) * 100) : null,
      avgScore: scoredReports.length ? +(scoredReports.reduce((sum,r)=>sum+r.score,0) / scoredReports.length).toFixed(1) : null,
      reviewedCount: reports.filter(r => r.reviewedAt).length,
      awaitingReviewCount: reports.filter(r => !r.reviewedAt && r.reviewStatus !== 'closed').length
    };

    // My own weekly task-planning record: every week I've planned tasks for, what
    // fraction actually got marked done within that same week. A task finished
    // late (after its week ended) stays counted against the week it was planned
    // for — it never retroactively fixes that week's rate, even once it's done.
    const myTasks = await tasksDb.find({ ownerId: req.user.id });
    const myWeekKeys = Array.from(new Set(myTasks.map(t => t.weekKey))).sort().reverse();
    const tasksByWeek = myWeekKeys.map(wk => {
      const range = isoWeekRange(wk);
      const summary = weekTaskSummary(myTasks, wk);
      return { ...summary, startLabel: range.start.toLocaleDateString('en-GB',{day:'2-digit',month:'short'}), endLabel: range.end.toLocaleDateString('en-GB',{day:'2-digit',month:'short'}) };
    });
    const overallTasks = aggregateTaskSummaries(myTasks);

    res.json({ overall, reports, byWeek, byMonth, overallTasks, tasksByWeek });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/schedules/:id/remind', auth, async (req,res) => {
  try {
    const schedule = await schedulesDb.findOne({ _id: req.params.id });
    if (!schedule) return res.status(404).json({ error: 'Not found' });
    const owner = await db.findOne({ _id: schedule.ownerId });
    const ownerOnLeave = !!owner?.onLeave;
    if (ownerOnLeave && schedule.relieverEmail) {
      await sendEmail(schedule.relieverEmail,
        `Reminder (covering for ${schedule.ownerName}): ${schedule.title} is due ${new Date(schedule.nextDue).toLocaleDateString('en-GB',{day:'2-digit',month:'long',year:'numeric'})}`,
        relieverReminderEmail(schedule.relieverName, schedule.title, schedule.ownerName, new Date(schedule.nextDue), schedule.reportType)
      );
      res.json({ success: true, sentTo: 'reliever', relieverName: schedule.relieverName });
    } else {
      await sendEmail(schedule.ownerEmail,
        `Reminder: ${schedule.title} is due ${new Date(schedule.nextDue).toLocaleDateString('en-GB',{day:'2-digit',month:'long',year:'numeric'})}`,
        scheduleNotificationEmail(schedule.ownerName, schedule.title, schedule.description, new Date(schedule.nextDue), schedule.reportType, schedule._id)
      );
      res.json({ success: true, sentTo: 'owner' });
    }
  } catch(e) { res.status(500).json({ error: e.message }); }
});

function calcNextDue(frequency, from) {
  const d = new Date(from);
  switch(frequency) {
    case 'daily':     d.setDate(d.getDate() + 1); break;
    case 'weekly':    d.setDate(d.getDate() + 7); break;
    case 'monthly':   d.setMonth(d.getMonth() + 1); break;
    case 'quarterly': d.setMonth(d.getMonth() + 3); break;
    case 'annually':  d.setFullYear(d.getFullYear() + 1); break;
    default:          d.setMonth(d.getMonth() + 1);
  }
  return d;
}

async function checkDueReminders() {
  try {
    const now = new Date();
    const todayKey = now.toISOString().slice(0,10); // YYYY-MM-DD
    const in3days = new Date(now.getTime() + 3*24*60*60*1000);
    const dueSoon = await schedulesDb.find({ active: true, nextDue: { $lte: in3days } });
    for (const s of dueSoon) {
      const daysUntil = workingDaysBetween(now, new Date(s.nextDue));
      if ([3,1,0].includes(daysUntil)) {
        // Prevent duplicate sends - only send once per day per schedule
        const lastReminderKey = s.lastReminderKey || '';
        const todayReminderKey = todayKey + '-' + daysUntil;
        if (lastReminderKey === todayReminderKey) continue; // already sent today for this exact day-count

        await sendEmail(s.ownerEmail,
          `${daysUntil === 0 ? 'DUE TODAY' : `Due in ${daysUntil} day${daysUntil>1?'s':''}`}: ${s.title}`,
          scheduleNotificationEmail(s.ownerName, s.title, s.description, new Date(s.nextDue), s.reportType, s._id)
        );
        await schedulesDb.update({ _id: s._id }, { $set: { lastReminderKey: todayReminderKey, lastReminderSent: now } });
      }
    }
  } catch(e) { console.error('Reminder check error:', e.message); }
}
// Run once 30 seconds after server start (not immediately, to avoid restart-loop spam), then every 6 hours
setTimeout(checkDueReminders, 30000);
setInterval(checkDueReminders, 6*60*60*1000);

app.get('/api/health', (req,res) => res.json({ status:'ok', version:'9.0.0', emailEnabled:!!resend, aiEnabled:!!process.env.ANTHROPIC_API_KEY, features:['history','scheduling','query','jsonrepair'] }));
// NOTE: a bare string catch-all ('*' or '/{*path}') is version-specific — '*' alone
// throws at startup on Express 5 (path-to-regexp v7+ requires a named wildcard like
// '/*splat'), while '/{*path}' is that Express 5 syntax and silently never matches on
// Express 4. A raw RegExp bypasses string-pattern parsing entirely and has matched
// every path identically on both Express 4 and 5 since Express 3 — verified against
// both versions directly rather than assumed.
app.get(/.*/, (req,res) => res.sendFile(path.join(__dirname,'public','index.html')));

app.listen(PORT, () => console.log(`SARE Workflow Management System v8 running on http://localhost:${PORT}`));

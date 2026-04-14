const express = require('express');
const cors = require('cors');
const fetch = require('node-fetch');
const multer = require('multer');
const XLSX = require('xlsx');
const cron = require('node-cron');
const fs = require('fs');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;
const DATA_DIR = process.env.RAILWAY_VOLUME_MOUNT_PATH || __dirname;
const DATA_FILE = path.join(DATA_DIR, 'data.json');

app.use(cors());
app.use(express.json({ limit: '10mb' }));
app.use(express.static(path.join(__dirname, 'public')));

const DEST_NAMES = ['Apollo Secunderabad','Lucid Diagnostics','Shenoy Nursing Home','TSRTC Hospital','WordPress Blog'];
const DEST_TYPES = ['GMB','GMB','GMB','GMB','WordPress'];
app.use(express.static(path.join(__dirname, 'public')));

const upload = multer({ storage: multer.memoryStorage() });

// ── Delay helper ─────────────────────────────────────────────
const delay = ms => new Promise(resolve => setTimeout(resolve, ms));

// ── GMB OAuth auto-refresh ───────────────────────────────────
const GMB_CLIENT_ID = process.env.GMB_CLIENT_ID;
const GMB_CLIENT_SECRET = process.env.GMB_CLIENT_SECRET;
const GMB_REFRESH_TOKEN = process.env.GMB_REFRESH_TOKEN;

let cachedAccessToken = null;
let tokenExpiry = 0;

async function getGMBAccessToken() {
  // Return cached token if still valid (with 5 min buffer)
  if (cachedAccessToken && Date.now() < tokenExpiry - 300000) {
    return cachedAccessToken;
  }
  // Refresh the token
  try {
    const res = await fetch('https://oauth2.googleapis.com/token', {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        client_id: GMB_CLIENT_ID,
        client_secret: GMB_CLIENT_SECRET,
        refresh_token: GMB_REFRESH_TOKEN,
        grant_type: 'refresh_token'
      })
    });
    const data = await res.json();
    if (data.access_token) {
      cachedAccessToken = data.access_token;
      tokenExpiry = Date.now() + (data.expires_in || 3600) * 1000;
      console.log('[GMB] Access token refreshed — expires in ' + Math.round((tokenExpiry - Date.now()) / 60000) + ' min');
      return cachedAccessToken;
    } else {
      console.error('[GMB] Token refresh failed:', JSON.stringify(data));
      return null;
    }
  } catch(e) {
    console.error('[GMB] Token refresh error:', e.message);
    return null;
  }
}

// ── Load / Save persistent data ──────────────────────────────
function loadData() {
  try {
    if (fs.existsSync(DATA_FILE)) return JSON.parse(fs.readFileSync(DATA_FILE, 'utf8'));
  } catch(e) {}
  return { config: {}, schedule: {}, published: {}, logs: [], startDate: null };
}

function saveData(data) {
  fs.writeFileSync(DATA_FILE, JSON.stringify(data, null, 2));
}

let appData = loadData();

// ── Cycle helpers ─────────────────────────────────────────────
function getTodayKeywordDay() {
  if (!appData.startDate) {
    appData.startDate = new Date().toISOString().split('T')[0];
    saveData(appData);
  }
  const start = new Date(appData.startDate);
  const today = new Date();
  today.setHours(0,0,0,0);
  start.setHours(0,0,0,0);
  const diff = Math.floor((today - start) / 86400000);
  return (diff % 31) + 1;
}

function getCycleNumber() {
  if (!appData.startDate) return 1;
  const start = new Date(appData.startDate);
  const today = new Date();
  today.setHours(0,0,0,0);
  start.setHours(0,0,0,0);
  const diff = Math.floor((today - start) / 86400000);
  return Math.floor(diff / 31) + 1;
}

function addLog(type, msg) {
  const ts = new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' });
  appData.logs.unshift({ type, msg, ts });
  if (appData.logs.length > 300) appData.logs.pop();
  saveData(appData);
  console.log(`[${type.toUpperCase()}] ${msg}`);
}

// ── Claude API ────────────────────────────────────────────────
async function callClaude(row, destName, isWP, cycle, retries = 3) {
  const cfg = appData.config;
  const drName = cfg.drName || 'Dr. Kalyan Bommakanti';
  const drDesig = cfg.drDesig || 'Senior Neurosurgeon & Endoscopic Spine Surgeon';
  const drHosp = cfg.drHosp || 'Apollo Hospital Secunderabad, Hyderabad';
  const drPhone = cfg.drPhone || '85200 03683';
  const drWeb = cfg.drWeb || 'hyderabadneurosurgeon.co.in';

  const cycleNote = cycle > 1 ? `Cycle ${cycle} — write completely different content from previous cycles.` : '';

  const prompt = isWP
    ? `Medical SEO writer. ${cycleNote}
Keyword: "${row.keyword}" | Condition: ${row.condition} | Angle: ${row.angle}
Doctor: ${drName}, ${drDesig}, ${drHosp}, Phone: ${drPhone}

Write a WordPress post. Return ONLY JSON, no markdown:
{"title":"SEO title 55-65 chars with keyword","h1":"H1 with keyword","body":"HTML 600 words, 3 H2s, keyword 3x, ends with Call ${drPhone}","seoTitle":"Rank Math title 55 chars","metaDesc":"Meta 150 chars with keyword and CTA","focusKeyword":"${row.keyword}","altText":"Alt text for Dr Kalyan image at Apollo Secunderabad","tagline":"Subtitle under 60 chars"}`
    : `GMB writer. ${cycleNote}
Keyword: "${row.keyword}" | Condition: ${row.condition} | Profile: ${destName}
Doctor: ${drName}, ${drHosp}, Phone: ${drPhone}
Return ONLY JSON: {"title":"58 chars max","body":"150-200 words, mentions doctor and Apollo, ends Call ${drPhone}","tagline":"subtitle under 60 chars"}`;

  for (let attempt = 1; attempt <= 4; attempt++) {
    try {
      const res = await fetch('https://api.anthropic.com/v1/messages', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'x-api-key': cfg.claudeKey,
          'anthropic-version': '2023-06-01'
        },
        body: JSON.stringify({
          model: 'claude-haiku-4-5-20251001',
          max_tokens: 1200,
          messages: [{ role: 'user', content: prompt }]
        })
      });

      // Handle overload — wait and retry
      if (res.status === 529 || res.status === 503 || res.status === 529) {
        const waitSec = attempt * 20;
        console.log('[RETRY] Overloaded — waiting ' + waitSec + 's (attempt ' + attempt + '/4)');
        await delay(waitSec * 1000);
        continue;
      }

      if (!res.ok) {
        const err = await res.text();
        throw new Error('Claude API error ' + res.status + ': ' + err);
      }

      const data = await res.json();
      const text = (data.content?.[0]?.text || '').replace(/```json|```/g, '').trim();
      return JSON.parse(text);

    } catch(e) {
      if (attempt < 4) {
        console.log('[RETRY] Error: ' + e.message + ' — retrying in 15s');
        await delay(15000);
      } else {
        console.error('[FAIL] Claude failed after 4 attempts: ' + e.message);
        return null;
      }
    }
  }
  return null;
}

// ── WordPress: upload thumbnail with alt text ────────────────
async function uploadThumbnailToWP(auth, wpBase, thumbnailBase64, altText, title) {
  if (!thumbnailBase64) return null;
  try {
    const base64Data = thumbnailBase64.replace(/^data:image\/\w+;base64,/, '');
    const imgBuffer = Buffer.from(base64Data, 'base64');
    const slug = (title || 'kalyan-thumbnail').toLowerCase().replace(/[^a-z0-9]+/g, '-').substring(0, 60);
    const filename = slug + '.png';

    // Upload image
    const mediaRes = await fetch(wpBase + '/wp-json/wp/v2/media', {
      method: 'POST',
      headers: {
        'Authorization': 'Basic ' + auth,
        'Content-Disposition': 'attachment; filename=' + filename,
        'Content-Type': 'image/png',
      },
      body: imgBuffer
    });
    if (!mediaRes.ok) {
      const err = await mediaRes.text();
      console.log('Thumbnail upload failed:', err.substring(0, 200));
      return null;
    }
    const media = await mediaRes.json();

    // Update alt text, title, caption on the media item
    await fetch(wpBase + '/wp-json/wp/v2/media/' + media.id, {
      method: 'POST',
      headers: { 'Authorization': 'Basic ' + auth, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        alt_text: altText || title || 'Dr. Kalyan Bommakanti Apollo Hospital Secunderabad',
        title: title || 'Dr. Kalyan Thumbnail',
        caption: title || ''
      })
    });

    return media.id;
  } catch(e) {
    console.log('Thumbnail upload error:', e.message);
    return null;
  }
}

// ── WordPress: update Rank Math SEO via post meta ─────────────
async function updateRankMathSEO(auth, wpBase, postId, content) {
  // Rank Math stores SEO data in post meta — update via REST
  try {
    await fetch(wpBase + '/wp-json/wp/v2/posts/' + postId, {
      method: 'POST',
      headers: { 'Authorization': 'Basic ' + auth, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        meta: {
          rank_math_focus_keyword: content.focusKeyword || '',
          rank_math_description: content.metaDesc || '',
          rank_math_title: content.seoTitle || '',
          rank_math_robots: ['index','follow'],
          _yoast_wpseo_focuskw: content.focusKeyword || '',
          _yoast_wpseo_metadesc: content.metaDesc || '',
          _yoast_wpseo_title: content.seoTitle || '',
        }
      })
    });
    addLog('ok', 'SEO meta updated — focus keyword: ' + (content.focusKeyword || ''));
  } catch(e) {
    console.log('SEO meta update error:', e.message);
  }
}

// ── WordPress publish (full SEO) ──────────────────────────────
async function publishWordPress(content) {
  const cfg = appData.config;
  if (!cfg.wpUrl || !cfg.wpUser || !cfg.wpPass) throw new Error('WordPress credentials missing');
  const wpBase = cfg.wpUrl.replace(/\/$/, '');
  const auth = Buffer.from(cfg.wpUser + ':' + cfg.wpPass).toString('base64');
  const postTitle = content.h1 || content.title || 'Untitled';

  // 1. Upload thumbnail with alt text
  let featuredMediaId = null;
  if (content.thumbnail) {
    featuredMediaId = await uploadThumbnailToWP(
      auth, wpBase, content.thumbnail,
      content.altText || postTitle + ' — Dr. Kalyan Bommakanti Apollo Secunderabad',
      postTitle
    );
    if (featuredMediaId) addLog('ok', 'Thumbnail uploaded with alt text: ' + (content.altText || '').substring(0, 50));
  }

  // 2. Wrap content with proper HTML structure
  // Ensure H1 is in the content, then H2/H3 subheadings from Claude
  const fullContent = content.body || '';

  // 3. Build complete post
  const postBody = {
    title: postTitle,
    content: fullContent,
    excerpt: content.metaDesc || '',
    status: 'publish',
    // Rank Math SEO fields via meta
    meta: {
      rank_math_focus_keyword: content.focusKeyword || '',
      rank_math_description: content.metaDesc || '',
      rank_math_title: content.seoTitle || postTitle,
      rank_math_robots: 'index,follow',
      // Yoast fallback (in case Yoast is installed instead)
      _yoast_wpseo_focuskw: content.focusKeyword || '',
      _yoast_wpseo_metadesc: content.metaDesc || '',
      _yoast_wpseo_title: content.seoTitle || postTitle,
    }
  };

  // 4. Featured image
  if (featuredMediaId) postBody.featured_media = featuredMediaId;

  // 5. Category
  if (cfg.wpCategoryId && !isNaN(parseInt(cfg.wpCategoryId))) {
    postBody.categories = [parseInt(cfg.wpCategoryId)];
  }

  // 6. Slug from focus keyword
  if (content.focusKeyword) {
    postBody.slug = content.focusKeyword.toLowerCase()
      .replace(/[^a-z0-9\s-]/g, '')
      .replace(/\s+/g, '-')
      .substring(0, 60);
  }

  // 7. Publish
  const res = await fetch(wpBase + '/wp-json/wp/v2/posts', {
    method: 'POST',
    headers: { 'Authorization': 'Basic ' + auth, 'Content-Type': 'application/json' },
    body: JSON.stringify(postBody)
  });

  if (!res.ok) {
    const err = await res.json().catch(() => ({ message: res.status }));
    throw new Error('WordPress error: ' + (err.message || res.status));
  }
  const result = await res.json();

  // 8. Second pass — update Rank Math directly (some versions need this)
  await updateRankMathSEO(auth, wpBase, result.id, content);

  addLog('ok', 'Post published — SEO: focusKw=' + (content.focusKeyword||'') + ' | metaDesc=' + (content.metaDesc||'').substring(0,40) + '...');
  return { url: result.link, id: result.id };
}

// ── GMB publish — direct location post (no accounts API) ─────
// Uses location names fetched once and saved, or falls back to place ID

async function publishGMB(destName, content) {
  const GMB_LOCATION_IDS = {
    'Apollo Secunderabad': '857365599040048807',
    'Lucid Diagnostics':   '15925636158278760658',
    'Shenoy Nursing Home': '4432334338673266587',
    'TSRTC Hospital':      '9989653036769654001'
  };

  const locationId = GMB_LOCATION_IDS[destName];
  if (!locationId) throw new Error('No location ID for ' + destName);

  const token = await getGMBAccessToken();
  if (!token) throw new Error('GMB token refresh failed');

  const phone = (appData.config.drPhone || '8520003683').replace(/\s/g, '');
  addLog('info', 'Posting to GMB: ' + destName);

  const postBody = JSON.stringify({
    languageCode: 'en-US',
    summary: content.body.substring(0, 1500),
    topicType: 'STANDARD',
    callToAction: { actionType: 'CALL', url: 'tel:+91' + phone }
  });

  const headers = { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' };

  // Get account name (needed for correct location resource path)
  let accountName = appData.gmbAccountId || null;
  if (!accountName) {
    try {
      const accRes = await fetch('https://mybusinessaccountmanagement.googleapis.com/v1/accounts', { headers });
      if (accRes.ok) {
        const accData = await accRes.json();
        accountName = accData.accounts?.[0]?.name;
        if (accountName) { appData.gmbAccountId = accountName; saveData(appData); }
      }
    } catch(e) {}
  }

  // All known current GBP post endpoints to try
  const urlsToTry = [];

  // Correct current domain: mybusinessposts.googleapis.com
  urlsToTry.push('https://mybusinessposts.googleapis.com/v1/locations/' + locationId + '/localPosts');

  if (accountName) {
    urlsToTry.push('https://mybusinessposts.googleapis.com/v1/' + accountName + '/locations/' + locationId + '/localPosts');
  }

  // Legacy fallbacks
  urlsToTry.push('https://mybusiness.googleapis.com/v4/locations/' + locationId + '/localPosts');
  if (accountName) {
    urlsToTry.push('https://mybusiness.googleapis.com/v4/' + accountName + '/locations/' + locationId + '/localPosts');
  }

  let lastErr = 'No URLs tried';
  for (const url of urlsToTry) {
    try {
      addLog('info', 'Trying: ' + url.replace('https://', '').split('/').slice(0,3).join('/'));
      const res = await fetch(url, { method: 'POST', headers, body: postBody });
      const txt = await res.text();
      if (res.ok) {
        addLog('ok', 'GMB posted: ' + destName);
        return JSON.parse(txt);
      }
      // Extract meaningful error from HTML or JSON
      let errMsg = txt;
      try { errMsg = JSON.parse(txt).error?.message || txt; } catch(e) {}
      if (txt.includes('<title>')) {
        const m = txt.match(/<title>([^<]+)<\/title>/);
        errMsg = m ? m[1] : 'HTTP ' + res.status;
      }
      lastErr = 'HTTP ' + res.status + ': ' + errMsg.substring(0, 150);
      addLog('info', 'Failed: ' + lastErr.substring(0, 120));
    } catch(e) {
      lastErr = e.message;
    }
    await delay(500);
  }

  throw new Error('GMB failed: ' + lastErr);
}


async function prefetchGMBLocations() {
  await delay(5000);
  try {
    if (appData.gmbLocations && appData.gmbLocations.length > 0) {
      console.log('[GMB] Loaded saved locations: ' + appData.gmbLocations.filter(Boolean).map(l => l.title).join(', '));
    }
  } catch(e) {}
}

// Manual fetch route helper
async function getGMBLocations(token) {
  const accRes = await fetch('https://mybusinessaccountmanagement.googleapis.com/v1/accounts', {
    headers: { 'Authorization': 'Bearer ' + token }
  });
  if (!accRes.ok) throw new Error('GMB accounts error: ' + await accRes.text());
  const accData = await accRes.json();
  const account = accData.accounts?.[0];
  if (!account) throw new Error('No GMB accounts found');
  await delay(2000);
  const locRes = await fetch(
    'https://mybusinessbusinessinformation.googleapis.com/v1/' + account.name + '/locations?readMask=name,title,storeCode&pageSize=100',
    { headers: { 'Authorization': 'Bearer ' + token } }
  );
  if (!locRes.ok) throw new Error('Locations error: ' + await locRes.text());
  const locData = await locRes.json();
  const locs = locData.locations || [];
  appData.gmbLocations = locs;
  saveData(appData);
  return locs;
}


// ── Cron scheduler ────────────────────────────────────────────
function startCron() {
  cron.schedule('0 * * * *', async () => {
    const now = new Date();
    const istHour = new Date(now.toLocaleString('en-US', { timeZone: 'Asia/Kolkata' })).getHours();
    const pubHour = parseInt(appData.config.pubHour || '9');
    if (istHour === pubHour) {
      addLog('info', '⏰ Cron triggered at ' + istHour + ':00 IST');
      await runPublishEngine(true);
    }
  });
  console.log('✓ Cron scheduler started');
}

// ── Core publish engine ───────────────────────────────────────
async function runPublishEngine(isAuto = false) {
  const day = getTodayKeywordDay();
  const cycle = getCycleNumber();
  addLog('info', (isAuto ? '🤖 Auto' : '▶ Manual') + ' run — Cycle ' + cycle + ', Day ' + day);
  let published = 0, failed = 0;
  const destsWithPlan = DEST_NAMES.filter(d => appData.schedule[d]?.length);
  if (!destsWithPlan.length) { addLog('err', 'No keyword plan loaded'); return; }

  for (const dest of destsWithPlan) {
    const pubKey = cycle + '_' + day + '_' + dest;
    if (appData.published[pubKey]) { addLog('ok', 'Already published today: ' + dest); continue; }
    const row = appData.schedule[dest]?.find(r => r.day === day);
    if (!row) { addLog('warn', 'No row for Day ' + day + ' in ' + dest); continue; }
    const isWP = DEST_TYPES[DEST_NAMES.indexOf(dest)] === 'WordPress';
    if (published + failed > 0) await delay(8000);
    try {
      addLog('info', '⚡ Generating: ' + dest + ' — ' + row.keyword);
      const content = await callClaude(row, dest, isWP, cycle);
      addLog('info', '🚀 Publishing: ' + dest);
      const result = isWP ? await publishWordPress(content) : await publishGMB(dest, content);
      appData.published[pubKey] = { ts: new Date().toISOString(), title: content.title, keyword: row.keyword, cycle, day, result: result?.url || 'ok' };
      saveData(appData);
      addLog('ok', '✓ Published: ' + dest + ' — "' + content.title + '"');
      published++;
    } catch(err) {
      addLog('err', '✗ ' + dest + ': ' + err.message);
      failed++;
    }
  }
  addLog('info', 'Run complete — ' + published + ' published, ' + failed + ' failed');
  return { published, failed, day, cycle };
}

// ── API Routes ────────────────────────────────────────────────

app.get('/api/status', (req, res) => {
  const day = getTodayKeywordDay();
  const cycle = getCycleNumber();
  const total = Object.keys(appData.published).length;
  const destsWithPlan = DEST_NAMES.filter(d => appData.schedule[d]?.length);
  res.json({ day, cycle, total, dests: destsWithPlan.length, pubHour: appData.config.pubHour || '9', logs: appData.logs.slice(0, 80) });
});

app.post('/api/config', (req, res) => {
  appData.config = { ...appData.config, ...req.body };
  saveData(appData);
  const wpOk = !!appData.config.wpPass;
  const clOk = !!appData.config.claudeKey;
  const gmOk = !!appData.config.gmbToken;
  console.log('Config saved — claudeKey:' + (clOk?'SET':'MISSING') + ' wpPass:' + (wpOk?'SET':'MISSING') + ' gmbToken:' + (gmOk?'SET':'MISSING'));
  res.json({ ok: true });
});

app.get('/api/debug-config', (req, res) => {
  const cfg = appData.config;
  res.json({
    claudeKey: cfg.claudeKey ? 'SET (' + cfg.claudeKey.substring(0,12) + '...)' : 'MISSING',
    wpUrl: cfg.wpUrl || 'MISSING', wpUser: cfg.wpUser || 'MISSING',
    wpPass: cfg.wpPass ? 'SET (' + cfg.wpPass.length + ' chars)' : 'MISSING',
    gmbToken: cfg.gmbToken ? 'SET' : 'MISSING (using hardcoded refresh token)',
    allKeys: Object.keys(cfg)
  });
});

app.get('/api/config', (req, res) => {
  const safe = { ...appData.config };
  delete safe.claudeKey; delete safe.wpPass; delete safe.gmbToken;
  res.json(safe);
});

app.post('/api/upload', upload.single('file'), (req, res) => {
  try {
    const wb = XLSX.read(req.file.buffer, { type: 'buffer' });
    const patterns = [
      ['apollo','secunderabad','gmb1','dest1'],
      ['lucid','kharkhana','gmb2','dest2'],
      ['shenoy','marredpally','gmb3','dest3'],
      ['tsrtc','tarnaka','gmb4','dest4'],
      ['wordpress','blog','wp','dest5']
    ];
    let matched = new Array(5).fill(null);
    wb.SheetNames.forEach(sn => {
      const low = sn.toLowerCase();
      patterns.forEach((pats, di) => { if (!matched[di] && pats.some(p => low.includes(p))) matched[di] = sn; });
    });
    wb.SheetNames.forEach((sn, i) => { if (i < 5 && !matched[i]) matched[i] = sn; });
    appData.schedule = {};
    matched.forEach((sn, di) => {
      if (!sn) return;
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { defval: '' });
      appData.schedule[DEST_NAMES[di]] = rows.map((r, idx) => ({
        day: parseInt(r['Day'] || r['day'] || r['Row'] || (idx+1)) || (idx+1),
        condition: r['Condition'] || r['condition'] || '',
        keyword: r['Keyword'] || r['keyword'] || '',
        title: r['Post Title'] || r['Title'] || r['title'] || '',
        angle: r['Content Angle'] || r['GMB Post Text (150-200 words)'] || r['angle'] || '',
      }));
    });
    saveData(appData);
    res.json({ ok: true, sheets: wb.SheetNames, loaded: Object.keys(appData.schedule) });
  } catch(e) { res.status(400).json({ error: e.message }); }
});

app.get('/api/schedule', (req, res) => {
  res.json({ schedule: appData.schedule, published: appData.published, day: getTodayKeywordDay(), cycle: getCycleNumber() });
});

app.post('/api/run', async (req, res) => {
  res.json({ ok: true, message: 'Run started' });
  runPublishEngine(false);
});

app.post('/api/generate', async (req, res) => {
  try {
    const { day, dest, thumbnail } = req.body;
    const row = appData.schedule[dest]?.find(r => r.day === day);
    if (!row) return res.status(404).json({ error: 'No row found' });
    const isWP = DEST_TYPES[DEST_NAMES.indexOf(dest)] === 'WordPress';
    const content = await callClaude(row, dest, isWP, getCycleNumber());
    if (thumbnail) content.thumbnail = thumbnail;
    res.json({ ok: true, content });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/publish-one', async (req, res) => {
  const destName = req.body?.dest || 'unknown';
  try {
    const { day, dest, content } = req.body;
    if (!dest || !content) throw new Error('Missing dest or content');
    const isWP = DEST_TYPES[DEST_NAMES.indexOf(dest)] === 'WordPress';
    const result = isWP ? await publishWordPress(content) : await publishGMB(dest, content);
    const cycle = getCycleNumber();
    const pubKey = cycle + '_' + day + '_' + dest;
    appData.published[pubKey] = { ts: new Date().toISOString(), title: content.title, cycle, day };
    saveData(appData);
    addLog('ok', '✓ Published: ' + dest + ' — "' + content.title + '"');
    res.json({ ok: true, result });
  } catch(e) {
    addLog('err', '✗ ' + destName + ': ' + e.message);
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/gmb-fetch-locations', async (req, res) => {
  try {
    const token = await getGMBAccessToken();
    const locations = await getGMBLocations(token);
    res.json({ ok: true, count: locations.length, locations: locations.map(l => ({ name: l.name, title: l.title })) });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/wp-categories', async (req, res) => {
  const cfg = appData.config;
  if (!cfg.wpUrl || !cfg.wpUser || !cfg.wpPass) return res.json({ error: 'WP credentials missing' });
  try {
    const auth = Buffer.from(cfg.wpUser + ':' + cfg.wpPass).toString('base64');
    const r = await fetch(cfg.wpUrl.replace(/\/$/, '') + '/wp-json/wp/v2/categories?per_page=100', {
      headers: { 'Authorization': 'Basic ' + auth }
    });
    const cats = await r.json();
    res.json(cats.map(c => ({ id: c.id, name: c.name, count: c.count })));
  } catch(e) { res.json({ error: e.message }); }
});

app.get('/api/sample-excel', (req, res) => {
  const wb = XLSX.utils.book_new();
  const kws = [
    {c:'Endoscopic Spine Surgery',k:'endoscopic cervical disc surgery Hyderabad'},
    {c:'Endoscopic Spine Surgery',k:'endoscopic lumbar disc surgery Secunderabad'},
    {c:'Endoscopic Spine Surgery',k:'spine surgery without open cut Apollo Hyderabad'},
    {c:'Pituitary Adenoma',k:'pituitary adenoma surgery Hyderabad'},
    {c:'Pituitary Adenoma',k:'pituitary tumor specialist Apollo Secunderabad'},
    {c:'Meningioma',k:'meningioma surgery Hyderabad'},
    {c:'Glioma',k:'glioma surgery Hyderabad neurosurgeon'},
    {c:'CSF Rhinorrhoea',k:'CSF rhinorrhoea treatment Hyderabad'},
    {c:'BIH',k:'BIH specialist Hyderabad'},
    {c:'Spinal Cord Tumors',k:'spinal cord tumor surgery Hyderabad'},
  ];
  const angles = ['Why this avoids open surgery','What to ask before choosing a surgeon','Why Apollo Secunderabad','Recovery timeline','Signs you need a specialist now','The endoscopic advantage','Patient journey from diagnosis to recovery'];
  DEST_NAMES.forEach((dest, di) => {
    const rows = [['Day','Condition','Keyword','Post Title','Content Angle']];
    for (let d = 1; d <= 31; d++) {
      const item = kws[(d-1) % kws.length];
      rows.push([d, item.c, item.k + (di<4?' '+dest.split(' ')[0]:''), item.c+' in Hyderabad', angles[(d-1)%angles.length]]);
    }
    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, dest.substring(0,31));
  });
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader('Content-Disposition', 'attachment; filename=DrKalyan_Sample.xlsx');
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

app.post('/api/clear-log', (req, res) => {
  appData.logs = [];
  saveData(appData);
  res.json({ ok: true });
});

// ── Start ─────────────────────────────────────────────────────
app.listen(PORT, () => {
  console.log('\n✅ Dr. Kalyan Publisher running at http://localhost:' + PORT);
  console.log('📂 Data stored in: ' + DATA_FILE);
  startCron();
  prefetchGMBLocations();
});

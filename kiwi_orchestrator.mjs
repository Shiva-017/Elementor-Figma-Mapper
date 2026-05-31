// kiwi_orchestrator.mjs
// For each Figma URL not yet in the cache:
//   1. Navigate Chrome via CDP: about:blank -> file URL (forces fresh WebSocket)
//   2. spawn `figma-kiwi-protocol capture` and tree-kill at deadline
//   3. spawn `figma-kiwi-protocol decode-frames` (tree-kill at deadline)
//   4. Extract texts/frames/pages via extract_text_from_kiwi.mjs
//   5. Atomic merge into figma_data_cache.json (with .bak rollback)
//
// Prerequisites:
//   - Chrome running with --remote-debugging-port=9222
//   - User logged into Figma in that Chrome
//   - figma-kiwi-protocol installed in this directory

import { readFileSync, writeFileSync, existsSync, mkdirSync, readdirSync, unlinkSync,
         appendFileSync, copyFileSync, renameSync, statSync } from 'fs';
import { spawn, execSync } from 'child_process';
import path from 'path';

const WORK = 'C:\\Users\\shiva\\FigmaURL';
const URLS_FILE   = path.join(WORK, 'figma_urls.txt');
const CACHE_FILE  = path.join(WORK, 'figma_data_cache.json');
const KIWI_DIR    = path.join(WORK, 'kiwi_capture');
const EXTRACT     = path.join(WORK, 'extract_text_from_kiwi.mjs');
const LOG_FILE    = path.join(WORK, 'kiwi_orchestrator.log');

const NAV_WAIT_MS       = 5000;
const CAPTURE_SECONDS   = 22;
const CAPTURE_KILL_MS   = (CAPTURE_SECONDS + 6) * 1000;
const DECODE_KILL_MS    = 60_000;
const EXTRACT_KILL_MS   = 30_000;
const PER_FILE_DELAY_MS = 1500;
const MAX_RETRIES       = 2;

mkdirSync(KIWI_DIR, { recursive: true });

// ---------- helpers ----------

function log(msg) {
  const line = `[${new Date().toISOString()}] ${msg}`;
  console.log(line);
  try { appendFileSync(LOG_FILE, line + '\n'); } catch {}
}

async function fetchJson(u) { const r = await fetch(u); return r.json(); }

function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }

function extractKey(url) {
  const m = url.match(/figma\.com\/(?:file|design)\/([A-Za-z0-9]+)/);
  return m ? m[1] : null;
}

function fileNameFromUrl(url) {
  const seg = (url.split('?')[0]).replace(/\/$/, '').split('/').pop() || '';
  return decodeURIComponent(seg).replace(/-/g, ' ');
}

function killTree(pid) {
  if (process.platform === 'win32') {
    try { execSync(`taskkill /F /T /PID ${pid}`, { stdio: 'ignore' }); } catch {}
  } else {
    try { process.kill(-pid, 'SIGKILL'); } catch {}
  }
}

function runWithDeadline(cmd, args, opts, killAfterMs) {
  return new Promise((resolve) => {
    const child = spawn(cmd, args, { ...opts, shell: true });
    let stdout = '';
    let stderr = '';
    let killed = false;
    child.stdout?.on('data', d => stdout += d.toString());
    child.stderr?.on('data', d => stderr += d.toString());
    const timer = setTimeout(() => {
      killed = true;
      killTree(child.pid);
      try { child.kill('SIGKILL'); } catch {}
    }, killAfterMs);
    child.on('exit', (code) => { clearTimeout(timer); resolve({ code, stdout, stderr, killed }); });
    child.on('error', (err) => { clearTimeout(timer); resolve({ code: -1, stdout, stderr: stderr + '\nERR:' + err.message, killed }); });
  });
}

function loadCache() {
  for (const p of [CACHE_FILE, CACHE_FILE + '.bak']) {
    if (!existsSync(p)) continue;
    try {
      let raw = readFileSync(p, 'utf-8');
      if (raw.charCodeAt(0) === 0xFEFF) raw = raw.slice(1);
      const meaningful = raw.replace(/\s/g, '');
      if (!meaningful) { log(`${path.basename(p)} is empty/whitespace - skipping.`); continue; }
      const arr = JSON.parse(raw);
      if (Array.isArray(arr)) {
        log(`Loaded cache from ${path.basename(p)}: ${arr.length} entries`);
        return arr;
      }
    } catch (e) { log(`Failed to parse ${path.basename(p)}: ${e.message}`); }
  }
  log('No usable cache found; starting fresh.');
  return [];
}

function saveCache(arr) {
  // Atomic: write to .tmp.<pid>, validate parse, then rename. Backup primary to .bak.
  const tmp = CACHE_FILE + '.tmp.' + process.pid;
  const data = JSON.stringify(arr, null, 2);
  writeFileSync(tmp, data, 'utf-8');
  try { JSON.parse(readFileSync(tmp, 'utf-8')); }
  catch (e) { log(`Refusing tmp cache (parse failed): ${e.message}`); try { unlinkSync(tmp); } catch {} return; }
  if (existsSync(CACHE_FILE)) {
    const bak = CACHE_FILE + '.bak';
    try { if (existsSync(bak)) unlinkSync(bak); } catch {}
    try { copyFileSync(CACHE_FILE, bak); } catch {}
  }
  try { renameSync(tmp, CACHE_FILE); }
  catch { try { copyFileSync(tmp, CACHE_FILE); unlinkSync(tmp); } catch {} }
}

function cleanFrameFiles() {
  if (!existsSync(KIWI_DIR)) return;
  for (const f of readdirSync(KIWI_DIR)) {
    if ((f.startsWith('frame_') && f.endsWith('.bin')) || f === 'frames_decoded.json') {
      try { unlinkSync(path.join(KIWI_DIR, f)); } catch {}
    }
  }
}

function captureSucceededOnDisk() {
  if (!existsSync(KIWI_DIR)) return false;
  const files = readdirSync(KIWI_DIR).filter(f => f.startsWith('frame_') && f.endsWith('.bin'));
  if (files.length < 2) return false;
  // Need at least one large frame (>5KB = schema or data)
  for (const f of files) {
    try { if (statSync(path.join(KIWI_DIR, f)).size > 5000) return true; } catch {}
  }
  return false;
}

// ---------- CDP navigation ----------

async function cdpSendOne(targetWsUrl, method, params, settleMs = 1500) {
  return new Promise((resolve, reject) => {
    const ws = new WebSocket(targetWsUrl);
    let done = false;
    ws.addEventListener('open', () => {
      ws.send(JSON.stringify({ id: 1, method, params }));
      setTimeout(() => { if (!done) { done = true; try { ws.close(); } catch {} resolve(); } }, settleMs);
    });
    ws.addEventListener('error', (e) => { if (!done) { done = true; reject(e); } });
  });
}

async function cdpNavigateFresh(targetWsUrl, url) {
  // Tear down the SPA + WebSocket first by going to about:blank, then to the
  // real URL. This forces Figma to open a brand-new app WebSocket whose frames
  // CDP can intercept (otherwise the long-lived WS is reused and we get 0 frames).
  await cdpSendOne(targetWsUrl, 'Page.navigate', { url: 'about:blank' }, 1500);
  await sleep(700);
  await cdpSendOne(targetWsUrl, 'Page.navigate', { url }, 1800);
}

// ---------- Main ----------

const ver = await fetchJson('http://localhost:9222/json/version');
const CDP_WS_URL = ver.webSocketDebuggerUrl;
log(`CDP_WS_URL = ${CDP_WS_URL}`);

const urls = readFileSync(URLS_FILE, 'utf-8').split(/\r?\n/).map(s => s.trim()).filter(Boolean);
log(`Total URLs: ${urls.length}`);

const cache = loadCache();
const byUrl = new Map(cache.map(e => [e.figma_url, e]));
const startingOk = [...byUrl.values()].filter(e => e.status === 'ok').length;
log(`Cache OK at start: ${startingOk}`);

let done = 0, failed = 0, skipped = 0;

for (let i = 0; i < urls.length; i++) {
  const url = urls[i];
  const existing = byUrl.get(url);
  if (existing && existing.status === 'ok' && (existing.texts?.length || existing.frames?.length)) {
    skipped++; continue;
  }
  const fileKey = extractKey(url);
  if (!fileKey) {
    log(`[${i+1}/${urls.length}] BAD URL: ${url}`);
    byUrl.set(url, { figma_url: url, file_key: null, file_name: fileNameFromUrl(url), status: 'bad_url', texts: [], frames: [], pages: [] });
    failed++;
    saveCache([...byUrl.values()]);
    continue;
  }

  let attempt = 0;
  let success = false;
  let lastError = null;

  while (attempt < MAX_RETRIES && !success) {
    attempt++;
    try {
      log(`[${i+1}/${urls.length}] (try ${attempt}) ${fileKey}  ${fileNameFromUrl(url).slice(0,40)}`);
      const tabs = await fetchJson('http://localhost:9222/json');
      const anyPage = tabs.find(t => t.type === 'page');
      if (!anyPage) throw new Error('No page tab open in Chrome');
      await cdpNavigateFresh(anyPage.webSocketDebuggerUrl, url);
      await sleep(NAV_WAIT_MS);

      cleanFrameFiles();
      const env = { ...process.env, CDP_WS_URL, FIGMA_KIWI_DIR: KIWI_DIR };

      log(`  capturing ${CAPTURE_SECONDS}s (kill at ${CAPTURE_KILL_MS/1000}s) ...`);
      const cap = await runWithDeadline('npx', ['figma-kiwi-protocol', 'capture', String(CAPTURE_SECONDS)],
        { cwd: WORK, env }, CAPTURE_KILL_MS);
      log(`  capture: code=${cap.code} killed=${cap.killed}`);

      if (!captureSucceededOnDisk()) throw new Error('no usable frames on disk');

      log(`  decoding (kill at ${DECODE_KILL_MS/1000}s) ...`);
      const dec = await runWithDeadline('npx', ['figma-kiwi-protocol', 'decode-frames'],
        { cwd: WORK, env }, DECODE_KILL_MS);
      log(`  decode: code=${dec.code} killed=${dec.killed}`);

      const decodedPath = path.join(KIWI_DIR, 'frames_decoded.json');
      if (!existsSync(decodedPath)) throw new Error(`frames_decoded.json missing (stderr=${dec.stderr.slice(-200)})`);

      const ext = await runWithDeadline('node', [EXTRACT, decodedPath], { cwd: WORK, env }, EXTRACT_KILL_MS);
      if (ext.code !== 0) throw new Error(`extract failed: ${ext.stderr.slice(0, 200)}`);

      const data = JSON.parse(ext.stdout);
      const fileName = fileNameFromUrl(url);

      byUrl.set(url, {
        figma_url: url,
        file_key: fileKey,
        file_name: fileName,
        status: 'ok',
        pages: data.pages,
        texts: data.texts,
        frames: data.frames,
        node_changes_total: data.node_changes_total,
        text_nodes_found: data.text_nodes_found,
      });
      saveCache([...byUrl.values()]);
      log(`  OK: texts=${data.unique_texts} frames=${data.unique_frames} pages=${data.unique_pages}`);
      done++;
      success = true;
    } catch (e) {
      lastError = e.message || String(e);
      log(`  attempt ${attempt} FAIL: ${lastError.slice(0, 300)}`);
      if (attempt < MAX_RETRIES) await sleep(3000);
    }
  }

  if (!success) {
    byUrl.set(url, {
      figma_url: url,
      file_key: fileKey,
      file_name: fileNameFromUrl(url),
      status: 'fail_kiwi',
      error: (lastError || 'unknown').slice(0, 300),
      texts: [], frames: [], pages: [],
    });
    saveCache([...byUrl.values()]);
    failed++;
  }

  await sleep(PER_FILE_DELAY_MS);
}

log(`DONE: ok_new=${done} failed=${failed} skipped=${skipped} total=${urls.length}`);
const final = [...byUrl.values()];
const finalOk = final.filter(e => e.status === 'ok').length;
log(`Cache OK at end: ${finalOk}`);

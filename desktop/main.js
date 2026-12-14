// SongPoint for Windows (it was called MMC SongPoint before the other churches joined). It opens the web app (https://mmcsongpoint.github.io) in its own window, so every change
// to the web app arrives without reinstalling, and adds what a browser can't do on its own:
//  - the slideshow opens full screen on the projector straight away (no "manage windows" prompt, no extra click),
//    and moves there if the projector is plugged in later
//  - videos play with sound on the projector without a click first
//  - the PowerPoint helper is built in: it starts with the app (unless one is already running) and stops with it
//  - the computer and projector stay awake while the slideshow is open, and (if turned on in Settings) a laptop keeps
//    going with its lid closed: Windows' "when I close the lid" is set to "do nothing" during the slideshow, then put back
//  - the app updates itself: a new version downloads in the background and installs when the app closes
//  - the icon (window, taskbar, desktop and Start menu shortcuts) is the signed-in person's church's
const { app, BrowserWindow, screen, shell, session, ipcMain, powerSaveBlocker, Menu, nativeImage, net: enet, desktopCapturer } = require('electron');
const path = require('path'), fs = require('fs'), net = require('net'), { spawn } = require('child_process');

const SITE = 'https://mmcsongpoint.github.io/';
const ORIGIN = new URL(SITE).origin;
const HELPER_PORT = 47321;

// the app's data (who's signed in, saved songs, settings) stays in the folder it had as "MMC SongPoint"
app.setPath('userData', path.join(app.getPath('appData'), 'MMC SongPoint'));
app.commandLine.appendSwitch('autoplay-policy', 'no-user-gesture-required');   // video sound on the projector
if (!app.requestSingleInstanceLock()) { app.quit(); process.exit(0); }

let main = null, proj = null, helper = null, awake = -1;

// ---- settings kept between runs (which screen is the projector)
const prefsFile = () => path.join(app.getPath('userData'), 'prefs.json');
function prefs() { try { return JSON.parse(fs.readFileSync(prefsFile(), 'utf8')); } catch { return {}; } }
function savePrefs(p) { try { fs.writeFileSync(prefsFile(), JSON.stringify(p)); } catch {} }

// ---- crash safety. A PC that lost power (or the app crashing) can leave the app's caches half-written, and then it
// crashes a while into use until it's reinstalled. So:
//  - a file marks "the app is running"; if it's still there at the start, the last close wasn't clean, and the
//    graphics and code caches are cleared first (only caches: who's signed in, settings and saved songs stay)
//  - if the page crashes, it reloads (and after a few crashes close together, its web cache is cleared too)
//  - if the graphics side keeps crashing (an old or broken graphics driver), the app restarts with plain graphics
//  - each of these is noted in crash-log.txt in the app's data folder
const runFlag = () => path.join(app.getPath('userData'), 'running.flag');
function crashLog(what) { try { fs.appendFileSync(path.join(app.getPath('userData'), 'crash-log.txt'), new Date().toISOString() + '  ' + what + '\n'); } catch {} }
(() => {
  if (fs.existsSync(runFlag())) {
    for (const d of ['GPUCache', 'Code Cache', 'DawnCache', 'DawnGraphiteCache', 'DawnWebGPUCache', 'ShaderCache', 'GrShaderCache'])
      try { fs.rmSync(path.join(app.getPath('userData'), d), { recursive: true, force: true }); } catch {}
    crashLog('the last close was not clean (power loss or a crash): caches cleared');
  }
  try { fs.writeFileSync(runFlag(), String(Date.now())); } catch {}
  if (prefs().noGpu) app.disableHardwareAcceleration();
})();
app.on('will-quit', () => { try { fs.unlinkSync(runFlag()); } catch {} });
const gpuCrashes = [], pageCrashes = [];
const recent = (l, ms) => { const t = Date.now(); l.push(t); while (l.length && l[0] < t - ms) l.shift(); return l.length; };
app.on('child-process-gone', (e, d) => {
  if (d.reason === 'clean-exit' || d.reason === 'killed') return;
  crashLog(`${d.type} process: ${d.reason} (${d.exitCode})`);
  if (d.type === 'GPU' && !prefs().noGpu && recent(gpuCrashes, 5 * 60000) >= 2) {
    const p = prefs(); p.noGpu = true; savePrefs(p); crashLog('graphics keep crashing: restarting with plain graphics');
    try { stopHelper(); } catch {}
    app.relaunch(); app.exit(0);
  }
});
function healOnCrash(w) {
  w.webContents.on('render-process-gone', (e, d) => {
    if (d.reason === 'clean-exit') return;
    crashLog(`page ${w === main ? 'main window' : 'projector'}: ${d.reason} (${d.exitCode})`);
    const many = recent(pageCrashes, 3 * 60000) >= 3;
    (many ? session.defaultSession.clearCache().catch(() => {}) : Promise.resolve()).then(() => setTimeout(() => { if (!w.isDestroyed()) w.webContents.reload(); }, 700));
  });
}

const ours = u => { try { const x = new URL(u); return x.origin === ORIGIN || x.protocol === 'file:'; } catch { return false; } };

// ---- the projector: the screen picked in Settings, otherwise the biggest screen that isn't the one SongPoint is on
function projectorDisplay() {
  const all = screen.getAllDisplays(), want = prefs().projector;
  const picked = all.find(d => String(d.id) === String(want)); if (picked) return picked;
  const here = main ? screen.getDisplayMatching(main.getBounds()) : screen.getPrimaryDisplay();
  return all.filter(d => d.id !== here.id).sort((a, b) => b.size.width * b.size.height - a.size.width * a.size.height)[0] || null;
}
function placeProjector() {
  if (!proj || proj.isDestroyed()) return;
  let d = projectorDisplay();
  // down to one screen during a show (a laptop's lid closed, its own screen off): the show stays full screen there
  if (!d && proj.isFullScreen() && screen.getAllDisplays().length === 1) d = screen.getAllDisplays()[0];
  if (!d) { if (proj.isFullScreen()) proj.setFullScreen(false); proj.setBounds({ width: 960, height: 540 }); proj.center(); return; }
  if (proj.isFullScreen()) proj.setFullScreen(false);
  proj.setBounds(d.bounds);
  proj.setFullScreen(true);
}
// ---- laptop lid: Windows' lid setting (power plan: Buttons › Lid close action) set to "do nothing" during a show.
// What it was is saved first, and put back when the show ends, when the app closes, or the next time it starts.
const PC = args => new Promise(res => { try { const p = spawn('powercfg', args, { windowsHide: true }); let out = ''; p.stdout.on('data', d => out += d); p.on('close', () => res(out)); p.on('error', () => res('')); } catch { res(''); } });
async function lidHold(on) {
  if (process.platform !== 'win32') return;
  const p = prefs();
  if (on && !p.lidRestore && p.lidAwake) {
    const hex = ((await PC(['/q', 'SCHEME_CURRENT', 'SUB_BUTTONS', 'LIDACTION'])).match(/0x[0-9a-f]{8}/gi) || []).slice(-2);
    if (hex.length < 2) return;
    p.lidRestore = { ac: parseInt(hex[0], 16), dc: parseInt(hex[1], 16) }; savePrefs(p);
    await PC(['/setacvalueindex', 'SCHEME_CURRENT', 'SUB_BUTTONS', 'LIDACTION', '0']);
    await PC(['/setdcvalueindex', 'SCHEME_CURRENT', 'SUB_BUTTONS', 'LIDACTION', '0']);
    await PC(['/setactive', 'SCHEME_CURRENT']);
  } else if (!on && p.lidRestore) {
    await PC(['/setacvalueindex', 'SCHEME_CURRENT', 'SUB_BUTTONS', 'LIDACTION', String(p.lidRestore.ac)]);
    await PC(['/setdcvalueindex', 'SCHEME_CURRENT', 'SUB_BUTTONS', 'LIDACTION', String(p.lidRestore.dc)]);
    await PC(['/setactive', 'SCHEME_CURRENT']);
    delete p.lidRestore; savePrefs(p);
  }
}
function keepAwake(on) {
  if (on && awake < 0) awake = powerSaveBlocker.start('prevent-display-sleep');
  if (!on && awake >= 0) { powerSaveBlocker.stop(awake); awake = -1; }
}

function createMain() {
  main = new BrowserWindow({
    width: 1280, height: 860, minWidth: 380, minHeight: 500, show: false, backgroundColor: '#181316', title: 'SongPoint',
    icon: path.join(__dirname, 'offline', 'icons', 'icon-512.png'),
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, sandbox: true, backgroundThrottling: false },
  });
  main.once('ready-to-show', () => { main.maximize(); main.show(); });
  healOnCrash(main);
  main.loadURL(SITE);
  // Ctrl+R or F5: reload (F5 while presenting refreshes the songs instead) (the app has no menu bar, which is where Electron's own reload shortcut lives); Ctrl+Shift+R
  // also skips the cache, for when an update to the web app hasn't shown yet
  main.webContents.on('before-input-event', (e, i) => {
    if (i.type !== 'keyDown') return;
    const k = String(i.key || '').toLowerCase();
    if (k === 'f5' || ((i.control || i.meta) && k === 'r')) {
      e.preventDefault();
      const reload = () => { if (i.shift || k === 'f5') main.webContents.reloadIgnoringCache(); else main.webContents.reload(); };
      // plain F5 while presenting is the presenter's Refresh (the page says yes through window.__prF5)
      if (k === 'f5' && !i.shift && !i.control) main.webContents.executeJavaScript('!!(window.__prF5 && window.__prF5())', true).then(done => { if (!done) reload(); }).catch(reload);
      else reload();
    }
  });
  // no internet and nothing saved yet: the copy that came with the app
  main.webContents.on('did-fail-load', (e, code, desc, url, isMain) => {
    if (isMain && code !== -3 && !url.startsWith('file:')) main.loadFile(path.join(__dirname, 'offline', 'index.html')).catch(() => {});
  });
  main.webContents.setWindowOpenHandler(({ url, frameName }) => {
    if (!ours(url)) { shell.openExternal(url); return { action: 'deny' }; }
    if (frameName === 'songpoint-projector' || /projector\.html/.test(url)) {
      const d = projectorDisplay(), b = d ? d.bounds : null;
      return { action: 'allow', overrideBrowserWindowOptions: Object.assign({
        backgroundColor: '#000000', autoHideMenuBar: true, title: 'SongPoint · Projector', show: true,
        webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, sandbox: true, backgroundThrottling: false },
      }, b ? { x: b.x, y: b.y, width: b.width, height: b.height, frame: false, fullscreen: true } : { width: 960, height: 540 }) };
    }
    return { action: 'allow' };
  });
  main.webContents.on('did-create-window', (w, { url, frameName }) => {
    if (!(frameName === 'songpoint-projector' || /projector\.html/.test(url))) return;
    proj = w; keepAwake(true); lidHold(true); healOnCrash(w);
    w.setMenuBarVisibility(false);
    setTimeout(placeProjector, 50);
    w.on('closed', () => { proj = null; keepAwake(false); lidHold(false); });
  });
  // links to other sites open in the normal browser
  main.webContents.on('will-navigate', (e, url) => { if (!ours(url)) { e.preventDefault(); shell.openExternal(url); } });
  main.on('closed', () => { main = null; if (proj && !proj.isDestroyed()) proj.close(); });
}

// ---- the PowerPoint helper (the same script as the separate download), started hidden with the app
function portInUse(port) {
  return new Promise(res => {
    const s = net.connect({ host: '127.0.0.1', port }, () => { s.destroy(); res(true); });
    s.on('error', () => res(false)); s.setTimeout(800, () => { s.destroy(); res(false); });
  });
}
async function startHelper() {
  if (process.platform !== 'win32') return;
  const script = path.join(process.resourcesPath, 'helper', 'SongPoint-PowerPoint.ps1');
  if (!fs.existsSync(script) || await portInUse(HELPER_PORT)) return;   // missing, or already running (the separate helper)
  try {
    helper = spawn('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', script, '-Hidden'],
      { windowsHide: true, stdio: 'ignore' });
    helper.on('exit', () => { helper = null; });
  } catch { helper = null; }
}
function stopHelper() {
  if (!helper) return;
  try { spawn('taskkill', ['/pid', String(helper.pid), '/t', '/f'], { windowsHide: true, stdio: 'ignore' }); } catch {}
  helper = null;
}

// ---- updates: checked at start and every few hours; a new version installs when the app is closed
function checkUpdates() {
  if (!app.isPackaged) return;
  let au; try { au = require('electron-updater').autoUpdater; } catch { return; }
  au.autoDownload = true; au.autoInstallOnAppQuit = true;
  au.on('error', () => {});
  const go = () => au.checkForUpdates().catch(() => {});
  go(); setInterval(go, 4 * 3600 * 1000);
}

// ---- the church's icon: from the copy that came with the app (offline/icons/<church>/), else from the website.
// The shortcuts point at a .ico kept in the app's data folder, rewritten when the church changes.
async function churchIconImage(id) {
  const rel = id ? `icons/${id}/icon-512.png` : 'icons/icon-512.png', local = path.join(__dirname, 'offline', ...rel.split('/'));
  if (fs.existsSync(local)) return nativeImage.createFromPath(local);
  try { const r = await enet.fetch(SITE + rel); if (r.ok) return nativeImage.createFromBuffer(Buffer.from(await r.arrayBuffer())); } catch {}
  return null;
}
function icoFrom(img) {   // a .ico holding one 256-pixel PNG (Windows Vista and later read these)
  const png = img.resize({ width: 256, height: 256, quality: 'best' }).toPNG(), h = Buffer.alloc(22);
  h.writeUInt16LE(0, 0); h.writeUInt16LE(1, 2); h.writeUInt16LE(1, 4);
  h.writeUInt8(0, 6); h.writeUInt8(0, 7); h.writeUInt8(0, 8); h.writeUInt8(0, 9);
  h.writeUInt16LE(1, 10); h.writeUInt16LE(32, 12); h.writeUInt32LE(png.length, 14); h.writeUInt32LE(22, 18);
  return Buffer.concat([h, png]);
}
function ourShortcuts() {
  const names = ['MMC SongPoint.lnk', 'SongPoint.lnk'], dirs = [app.getPath('desktop'), path.join(app.getPath('appData'), 'Microsoft', 'Windows', 'Start Menu', 'Programs')];
  const out = []; for (const d of dirs) for (const n of names) { const p = path.join(d, n); if (fs.existsSync(p)) out.push(p); }
  return out;
}
async function setChurchIcon(id) {
  id = /^[a-z0-9-]{0,30}$/.test(id) ? id : '';
  const p = prefs(); if (p.churchIcon === id && fs.existsSync(path.join(app.getPath('userData'), `church-${id || 'none'}.ico`))) { const img = await churchIconImage(id); if (img && main) main.setIcon(img); return true; }
  const img = await churchIconImage(id); if (!img || img.isEmpty()) return false;
  if (main && !main.isDestroyed()) main.setIcon(img);
  if (process.platform !== 'win32') return true;
  const ico = path.join(app.getPath('userData'), `church-${id || 'none'}.ico`);
  try { fs.writeFileSync(ico, icoFrom(img)); } catch { return false; }
  for (const lnk of ourShortcuts()) {
    try { const l = shell.readShortcutLink(lnk); if (path.resolve(l.target).toLowerCase() === path.resolve(process.execPath).toLowerCase()) shell.writeShortcutLink(lnk, 'update', { icon: ico, iconIndex: 0 }); } catch {}
  }
  p.churchIcon = id; savePrefs(p);
  return true;
}
ipcMain.handle('church', (e, id) => setChurchIcon(String(id || '')));
// the old "MMC SongPoint" shortcuts become "SongPoint" (or go, when the new installer already made a "SongPoint" one)
function renameOldShortcuts() {
  if (process.platform !== 'win32') return;
  for (const d of [app.getPath('desktop'), path.join(app.getPath('appData'), 'Microsoft', 'Windows', 'Start Menu', 'Programs')]) {
    const old = path.join(d, 'MMC SongPoint.lnk'), now = path.join(d, 'SongPoint.lnk');
    try {
      if (!fs.existsSync(old)) continue;
      const l = shell.readShortcutLink(old); if (path.resolve(l.target).toLowerCase() !== path.resolve(process.execPath).toLowerCase()) continue;
      if (fs.existsSync(now)) fs.unlinkSync(old); else fs.renameSync(old, now);
    } catch {}
  }
}
ipcMain.handle('version', () => app.getVersion());
// A speaker's deck playing live on the projector (Microsoft's PowerPoint viewer or Google Slides): bring the projector
// to the front and put the keyboard inside the player itself. The player sits a few frames deep, where a web page
// can't reach, so without this the clicker often didn't get to it until someone clicked on the projector screen.
async function focusLive() {
  if (!proj || proj.isDestroyed()) return false;
  try { if (proj.isMinimized()) proj.restore(); proj.show(); proj.focus(); proj.webContents.focus(); } catch (e) {}
  const top = proj.webContents.mainFrame, depth = f => { let n = 0; for (let p = f.parent; p; p = p.parent) n++; return n; };
  let best = null, bestArea = 0, bestDepth = -1;
  for (const f of top.framesInSubtree) {
    if (f === top || !/^https:\/\/[^/]*(officeapps\.live\.com|office\.com|docs\.google\.com)\//.test(f.url || '')) continue;
    let area = 0;   // the player is the deepest frame that fills most of the screen (not a small hidden helper frame)
    try { area = await f.executeJavaScript('innerWidth * innerHeight'); } catch (e) {}
    const big = area >= 0.4 * bestAreaOf(top);
    if (big && (depth(f) > bestDepth || (depth(f) === bestDepth && area > bestArea))) { best = f; bestArea = area; bestDepth = depth(f); }
  }
  if (best) try { await best.executeJavaScript('window.focus(); if (document.body && (!document.activeElement || document.activeElement === document.body)) { document.body.tabIndex = -1; document.body.focus(); } true', true); } catch (e) {}
  return !!best;
}
function bestAreaOf(top) { try { const b = proj.getContentBounds(); return b.width * b.height; } catch (e) { return 0; } }
ipcMain.handle('focus-live', () => focusLive());
// What the projector is showing right now, as a picture: for the iPads following along while a speaker's slides play live
// (their animations and builds, step by step). The slideshow window itself, or the whole projector screen when PowerPoint
// is showing there. sig: a tiny grey copy (to see if anything changed); full: also a small and a sharp JPEG.
async function capProj(o = {}) {
  let img = null;
  try {
    if (o.screen) {
      const d = projectorDisplay() || (proj && !proj.isDestroyed() ? screen.getDisplayMatching(proj.getBounds()) : null); if (!d) return null;
      const sz = o.full ? { width: 1440, height: Math.round(1440 * d.size.height / d.size.width) } : { width: 96, height: 54 };
      const src = (await desktopCapturer.getSources({ types: ['screen'], thumbnailSize: sz })).find(x => String(x.display_id) === String(d.id));
      img = src && src.thumbnail;
    } else if (proj && !proj.isDestroyed()) img = await proj.webContents.capturePage();
  } catch (e) { return null; }
  if (!img || img.isEmpty()) return null;
  const t = img.resize({ width: 48, height: 27, quality: 'good' }).toBitmap();   // BGRA
  let sig = ''; for (let i = 0; i < t.length; i += 4) sig += ((t[i] * 0.11 + t[i + 1] * 0.59 + t[i + 2] * 0.3) >> 4).toString(16);
  if (!o.full) return { sig };
  const jpg = (w, qs, max) => { const r = img.getSize().width > w ? img.resize({ width: w, quality: 'best' }) : img; let out = ''; for (const q of qs) { out = 'data:image/jpeg;base64,' + r.toJPEG(q).toString('base64'); if (out.length < max) break; } return out.length < max ? out : ''; };
  return { sig, small: jpg(720, [62, 50, 40], 45000) || jpg(480, [40], 45000), hi: jpg(1440, [80, 70], 450000) || jpg(1024, [68], 450000) };
}
ipcMain.handle('cap-proj', (e, o) => capProj(o || {}));
// the app's window full screen (over the taskbar): on while presenting, off after; null: just ask
ipcMain.handle('full', (e, on) => { if (!main || main.isDestroyed()) return false; if (on !== null && on !== undefined) main.setFullScreen(!!on); return main.isFullScreen(); });
ipcMain.handle('screens', () => {
  const p = prefs(), primary = screen.getPrimaryDisplay().id, auto = projectorDisplay();
  return { picked: p.projector || '', auto: auto ? String(auto.id) : '', screens: screen.getAllDisplays().map((d, i) => ({
    id: String(d.id), label: d.label || `Screen ${i + 1}`, primary: d.id === primary, width: d.size.width, height: d.size.height })) };
});
ipcMain.handle('set-projector', (e, id) => { const p = prefs(); p.projector = id || ''; savePrefs(p); placeProjector(); return true; });
ipcMain.handle('lid', (e, on) => { const p = prefs(); if (on !== undefined) { p.lidAwake = !!on; savePrefs(p); if (proj) lidHold(!!on); } return !!prefs().lidAwake; });
ipcMain.handle('keep-awake', (e, on) => { keepAwake(on || !!proj); return true; });

app.on('second-instance', () => { if (main) { if (main.isMinimized()) main.restore(); main.focus(); } });
app.whenReady().then(() => {
  Menu.setApplicationMenu(null);
  // the web app may use the screens, full screen, the microphone (voice notes) and this computer's PowerPoint helper
  session.defaultSession.setPermissionRequestHandler((wc, perm, cb, details) => cb(ours((details && details.requestingUrl) || wc.getURL())));
  session.defaultSession.setPermissionCheckHandler((wc, perm, origin) => ours(origin) || origin === 'null');
  lidHold(false);   // the app closed during a show last time: put the lid setting back
  createMain();
  renameOldShortcuts();
  startHelper();
  checkUpdates();
  // a projector plugged in (or unplugged) while the slideshow is open: move it there
  screen.on('display-added', () => setTimeout(placeProjector, 800));
  screen.on('display-removed', () => setTimeout(placeProjector, 800));
});
app.on('window-all-closed', () => app.quit());
let quitting = false;
app.on('before-quit', e => {
  stopHelper();
  if (!quitting && prefs().lidRestore) { quitting = true; e.preventDefault(); lidHold(false).finally(() => app.quit()); }
});

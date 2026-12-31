// eTestMOS – app cài trên máy học viên (Windows 10/11, macOS 13+)
// App mở trang web eTestMOS của thầy cô và thêm cầu nối với Word, Excel, PowerPoint trên máy.
const { app, BrowserWindow, ipcMain, shell, screen, dialog, Menu } = require('electron');
const path = require('path');
const fs = require('fs');
const office = require('./office');

const DEFAULT_URL = 'https://etestmos.lomonoxop.workers.dev';
const CONF_FILE = () => path.join(app.getPath('userData'), 'config.json');
function readConf() {
  let base = {}; try { base = JSON.parse(fs.readFileSync(path.join(__dirname, 'config.json'), 'utf8')); } catch (e) { }
  let user = {}; try { user = JSON.parse(fs.readFileSync(CONF_FILE(), 'utf8')); } catch (e) { }
  const c = Object.assign({ serverUrl: '' }, base, user);
  if (!c.serverUrl) c.serverUrl = base.serverUrl || DEFAULT_URL; // luôn có địa chỉ, học sinh không phải nhập
  return c;
}
function saveConf(c) { fs.mkdirSync(path.dirname(CONF_FILE()), { recursive: true }); fs.writeFileSync(CONF_FILE(), JSON.stringify(c, null, 1)); }
let conf, win, normalBounds = null, barOn = false;
const WORK_ROOT = () => path.join(app.getPath('home'), 'Documents'); // C:\Users\<tên>\Documents: mỗi lượt/dự án một thư mục "Lượt N – tên", xóa khi nộp bài
const OLD_ROOTS = () => [path.join(app.getPath('home'), 'eTestMOS'), path.join(app.getPath('documents'), 'eTestMOS')]; // nơi cũ, vẫn nhận bài làm dở nằm ở đó
const safe = (s) => String(s || '').normalize('NFC').replace(/[\\/:*?"<>|\x00-\x1f]/g, '_').replace(/\s+/g, ' ').trim().slice(0, 80) || 'tep';
const origin = () => { try { return new URL(conf.serverUrl).origin; } catch (e) { return ''; } };

function createWindow() {
  win = new BrowserWindow({
    width: 1280, height: 860, minWidth: 900, minHeight: 240, title: 'eTestMOS', icon: path.join(__dirname, 'build', 'icon.png'),
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false, sandbox: true, partition: 'persist:lomo', spellcheck: false }
  });
  win.removeMenu();
  // chỉ mở trang của máy chủ trong app; link ngoài mở bằng trình duyệt
  win.webContents.setWindowOpenHandler(({ url }) => { if (url.startsWith('http')) shell.openExternal(url); return { action: 'deny' }; });
  win.webContents.on('will-navigate', (e, url) => { if (!url.startsWith('file:') && new URL(url).origin !== origin()) { e.preventDefault(); shell.openExternal(url); } });
  win.webContents.on('did-fail-load', (e, code, desc, url, isMain) => { if (isMain && code !== -3) win.loadFile('setup.html', { query: { err: desc, url: conf.serverUrl } }); });
  win.on('close', (e) => { if (barOn) { e.preventDefault(); setBar(false); } });
  // trang web có thể chặn thoát (onbeforeunload còn sót) → Electron im lặng không đóng. Hỏi một lần rồi cho thoát.
  win.webContents.on('will-prevent-unload', (e) => {
    const r = require('electron').dialog.showMessageBoxSync(win, { type: 'question', buttons: ['Thoát', 'Ở lại'], defaultId: 0, cancelId: 1, title: 'eTestMOS', message: 'Trang đang báo còn dữ liệu chưa lưu. Em vẫn muốn thoát?' });
    if (r === 0) e.preventDefault();
  });
  // tải tệp từ trang (ví dụ bấm link tải) → lưu vào thư mục Tải về như trình duyệt
  win.webContents.session.on('will-download', (e, item) => { item.setSavePath(path.join(app.getPath('downloads'), item.getFilename())); item.once('done', (ev, st) => { if (st === 'completed') shell.showItemInFolder(item.getSavePath()); }); });
  if (conf.serverUrl) win.loadURL(conf.serverUrl); else win.loadFile('setup.html');
}

// thanh nhiệm vụ nằm dưới màn hình, luôn trên cùng (như GMetrix)
const BAR_H = 230, SIDE_W = 400;
let barMode = 'bar';
function boundsFor(wa, mode) { return mode === 'left' ? { x: wa.x, y: wa.y, width: SIDE_W, height: wa.height } : { x: wa.x, y: wa.y + wa.height - BAR_H, width: wa.width, height: BAR_H }; }
function setBar(on, mode) {
  if (!win) return;
  mode = mode === 'left' ? 'left' : 'bar';
  if (on && !barOn) {
    normalBounds = win.getBounds();
    const wa = screen.getDisplayMatching(normalBounds).workArea;
    win.setMinimumSize(mode === 'left' ? 300 : 600, 200);
    win.setBounds(boundsFor(wa, mode));
    win.setAlwaysOnTop(true, 'floating');
    barOn = true; barMode = mode;
  } else if (on && barOn && mode !== barMode) {
    const wa = screen.getDisplayMatching(win.getBounds()).workArea;
    win.setMinimumSize(mode === 'left' ? 300 : 600, 200);
    win.setBounds(boundsFor(wa, mode)); barMode = mode;
  } else if (!on && barOn) {
    win.setAlwaysOnTop(false);
    if (normalBounds) win.setBounds(normalBounds);
    win.setMinimumSize(900, 240);
    barOn = false;
  }
  win.webContents.send('lp:bar', barOn, barOn ? barMode : null);
  return barOn;
}
function officeArea() {
  const wa = screen.getDisplayMatching(win.getBounds()).workArea, sc = screen.getDisplayMatching(win.getBounds()).scaleFactor;
  if (barOn && barMode === 'left') return { x: wa.x + SIDE_W, y: wa.y, width: wa.width - SIDE_W, height: wa.height, scale: sc };
  return { x: wa.x, y: wa.y, width: wa.width, height: wa.height - (barOn ? BAR_H : 0), scale: sc };
}

// ---- cầu nối cho trang web (window.lpApp) ----
const fromThisServer = (e) => { try { return new URL(e.senderFrame.url).origin === origin(); } catch (x) { return false; } };
const allDirs = () => { const out = []; for (const r of [WORK_ROOT(), ...OLD_ROOTS()]) { try { for (const d of fs.readdirSync(r)) out.push(path.join(r, d)); } catch (x) { } } return out; };
const projDir = (attempt, pid, title) => {
  const t = title || 'Dự án ' + pid;
  const n = safe(`eTestMOS ${attempt} – ${t}`), old = safe(`Lượt ${attempt} – ${t}`);
  const roots = [WORK_ROOT(), ...OLD_ROOTS()];
  for (const r of roots) { if (fs.existsSync(path.join(r, n))) return path.join(r, n); }
  for (const r of roots) { if (fs.existsSync(path.join(r, old))) return path.join(r, old); }
  return path.join(WORK_ROOT(), n);
};
// Thư mục chưa xóa được (Word còn giữ tệp...): đánh dấu .lomo.done rồi thử lại nhiều lần, và quét khi mở app / mở dự án mới
const rmDir = (d) => { try { fs.rmSync(d, { recursive: true, force: true, maxRetries: 6, retryDelay: 600 }); } catch (x) { } return !fs.existsSync(d); };
const markDone = (d) => { try { fs.writeFileSync(path.join(d, '.lomo.done'), '1'); } catch (x) { } };
const sweepDone = () => { for (const d of allDirs()) { try { if (fs.existsSync(path.join(d, '.lomo.done'))) rmDir(d); } catch (x) { } } };
const retryDone = () => { [4000, 12000, 30000, 70000, 150000].forEach(ms => setTimeout(sweepDone, ms)); };
ipcMain.handle('lp:info', () => ({ version: app.getVersion(), platform: process.platform, workRoot: WORK_ROOT() }));
ipcMain.handle('lp:open', async (e, a) => {
  if (!fromThisServer(e)) throw new Error('Không có quyền.');
  try { sweepDone(); } catch (x) { }
  const dir = projDir(a.attempt, a.pid, a.title); fs.mkdirSync(dir, { recursive: true });
  const main = path.join(dir, safe(a.file.name));
  if (a.fresh && fs.existsSync(main)) { await office.close(a.kind, main, false).catch(() => { }); fs.rmSync(main, { force: true }); }
  const resDir = path.join(dir, 'GMetrixTemplates'); // tài nguyên (ảnh, tệp để chèn) nằm trong thư mục này, đúng như lời đề
  fs.mkdirSync(resDir, { recursive: true });
  for (const f of a.files) {
    const isMain = f.name === a.file.name;
    const p = isMain ? main : path.join(resDir, safe(f.name));
    if (isMain && fs.existsSync(main)) continue; // không ghi đè bài đang làm
    fs.writeFileSync(p, Buffer.from(f.data));
  }
  fs.writeFileSync(path.join(dir, '.lomo.json'), JSON.stringify({ attempt: a.attempt, pid: a.pid, kind: a.kind, file: main, at: Date.now() }));
  const err = await shell.openPath(main);
  if (err) throw new Error('Không mở được tệp bằng ' + ({ word: 'Word', excel: 'Excel', ppt: 'PowerPoint' }[a.kind]) + ': ' + err + '. Máy đã cài Office chưa?');
  setBar(true, a.layout);
  office.arrange(a.kind, main, officeArea());
  return { dir, file: main };
});
ipcMain.handle('lp:collect', async (e, a) => {
  if (!fromThisServer(e)) throw new Error('Không có quyền.');
  let meta = null; try { const dirs = allDirs(); for (const d of dirs) { try { const m = JSON.parse(fs.readFileSync(path.join(d, '.lomo.json'), 'utf8')); if (m.attempt === a.attempt && m.pid === a.pid) { meta = m; break; } } catch (x) { } } } catch (x) { }
  if (!meta || !fs.existsSync(meta.file)) throw new Error('Chưa thấy tệp bài làm trên máy. Bấm "Mở tệp" trước.');
  const saved = await office.save(meta.kind, meta.file).catch(() => false);
  const view = await office.viewState(meta.kind, meta.file).catch(() => null);
  const data = fs.readFileSync(meta.file);
  let files = []; try { files = fs.readdirSync(path.dirname(meta.file), { withFileTypes: true }).filter(x => x.isFile() && !x.name.startsWith('~$') && !x.name.startsWith('.')).slice(0, 200).map(x => ({ name: x.name, size: fs.statSync(path.join(path.dirname(meta.file), x.name)).size })); } catch (e) { }
  return { name: path.basename(meta.file), bytes: new Uint8Array(data), saved, files, view };
});
ipcMain.handle('lp:closeProject', async (e, a) => {
  if (!fromThisServer(e)) throw new Error('Không có quyền.');
  try {
    for (const d of allDirs()) {
      try { const m = JSON.parse(fs.readFileSync(path.join(d, '.lomo.json'), 'utf8')); if (m.attempt === a.attempt && m.pid === a.pid) { await office.close(m.kind, m.file, a.save !== false).catch(() => { }); return true; } } catch (x) { }
    }
  } catch (x) { }
  return false;
});
// Dự án đã chấm xong: lưu, đóng tài liệu, rồi xóa thư mục bài làm của dự án đó cho gọn (bài đã nộp lên máy chủ)
ipcMain.handle('lp:cleanProject', async (e, a) => {
  if (!fromThisServer(e)) throw new Error('Không có quyền.');
  let removed = false, closed = '', found = false;
  for (const d of allDirs()) {
    let m = null; try { m = JSON.parse(fs.readFileSync(path.join(d, '.lomo.json'), 'utf8')); } catch (x) { continue; }
    if (!(String(m.attempt) === String(a.attempt) && String(m.pid) === String(a.pid))) continue;
    found = true;
    try { closed = String(await office.close(m.kind, m.file, true)); } catch (x) { closed = 'lỗi: ' + String(x && x.message || x).slice(0, 160); }
    await new Promise(r => setTimeout(r, 800));
    removed = rmDir(d);
    if (!removed) { markDone(d); retryDone(); removed = 'later'; }
  }
  return { removed: !!removed, closed, found, later: removed === 'later' };
});
ipcMain.handle('lp:end', async (e, a) => {
  if (!fromThisServer(e)) throw new Error('Không có quyền.');
  // kết thúc phiên: lưu, đóng mọi tài liệu của lượt này rồi xóa các thư mục bài làm (bài đã nộp lên máy chủ trước khi gọi)
  const mine = [];
  try { for (const d of allDirs()) { try { const m = JSON.parse(fs.readFileSync(path.join(d, '.lomo.json'), 'utf8')); if (String(m.attempt) === String(a.attempt)) { mine.push(d); await office.close(m.kind, m.file, a.save !== false).catch(() => { }); } } catch (x) { } } } catch (x) { }
  let removed = 0;
  if (a.remove !== false && mine.length) {
    await new Promise(r => setTimeout(r, 800));
    for (const d of mine) { if (rmDir(d)) removed++; else { markDone(d); retryDone(); } }
  }
  setBar(false);
  return { ok: true, found: mine.length, removed };
});
ipcMain.handle('lp:bar', (e, on, mode) => setBar(!!on, mode));
ipcMain.handle('lp:folder', (e, a) => { let d = WORK_ROOT(); try { if (a && a.attempt) { const pd = projDir(a.attempt, a.pid, a.title); if (fs.existsSync(pd)) d = pd; } } catch (x) { } fs.mkdirSync(d, { recursive: true }); shell.openPath(d); return d; });
ipcMain.handle('lp:setServer', async (e, url) => {
  let u; try { u = new URL(String(url).trim()); } catch (x) { throw new Error('Địa chỉ chưa đúng. Ví dụ: https://etestmos.lomonoxop.workers.dev'); }
  if (u.protocol !== 'https:' && u.hostname !== 'localhost' && u.hostname !== '127.0.0.1') throw new Error('Địa chỉ phải bắt đầu bằng https://');
  conf.serverUrl = u.origin; saveConf({ serverUrl: conf.serverUrl }); win.loadURL(conf.serverUrl); return true;
});
ipcMain.handle('lp:retry', () => { if (conf.serverUrl) win.loadURL(conf.serverUrl); return true; });

const single = app.requestSingleInstanceLock();
if (!single) app.quit();
else {
  app.on('second-instance', () => { if (win) { if (win.isMinimized()) win.restore(); win.focus(); } });
  app.whenReady().then(() => {
    try { sweepDone(); } catch (x) { }
    conf = readConf();
    Menu.setApplicationMenu(process.platform === 'darwin' ? Menu.buildFromTemplate([{ role: 'appMenu' }, { role: 'editMenu' }, { label: 'Xem', submenu: [{ role: 'reload', label: 'Tải lại' }, { label: 'Đổi máy chủ…', click: () => win.loadFile('setup.html', { query: { url: conf.serverUrl, change: '1' } }) }, { label: 'Mở thư mục bài làm', click: () => { fs.mkdirSync(WORK_ROOT(), { recursive: true }); shell.openPath(WORK_ROOT()); } }] }]) : null);
    createWindow();
    if (process.platform === 'win32' && app.isPackaged) { try { require('electron-updater').autoUpdater.checkForUpdatesAndNotify(); } catch (e) { } }
    app.on('activate', () => { if (BrowserWindow.getAllWindows().length === 0) createWindow(); });
  });
  app.on('window-all-closed', () => app.quit());
}

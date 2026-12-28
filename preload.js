// Cầu nối an toàn giữa trang eTestMOS và máy học viên
const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('lpApp', {
  version: () => ipcRenderer.invoke('lp:info'),
  // tải tệp đề + tài nguyên (trang web đọc bằng phiên đăng nhập của em) rồi mở trong Office
  openProject: async (a) => {
    const get = async (u, name) => { const r = await fetch(u, { credentials: 'same-origin' }); if (!r.ok) throw new Error('Không tải được ' + name); return { name, data: new Uint8Array(await r.arrayBuffer()) }; };
    const files = [await get(a.file.url, a.file.name)];
    for (const x of a.resources || []) files.push(await get(x.url, x.name));
    return ipcRenderer.invoke('lp:open', { attempt: a.attempt, pid: a.pid, kind: a.kind, title: a.title, fresh: !!a.fresh, layout: a.layout || 'bar', file: a.file, files });
  },
  collectProject: (a) => ipcRenderer.invoke('lp:collect', { attempt: a.attempt, pid: a.pid, kind: a.kind }),
  cleanProject: (a) => ipcRenderer.invoke('lp:cleanProject', { attempt: a.attempt, pid: a.pid }),
  closeProject: (a) => ipcRenderer.invoke('lp:closeProject', { attempt: a.attempt, pid: a.pid, save: a.save }),
  endAttempt: (a) => ipcRenderer.invoke('lp:end', { attempt: a.attempt, save: a.save }),
  bar: (on, mode) => ipcRenderer.invoke('lp:bar', on, mode),
  openFolder: (a) => ipcRenderer.invoke('lp:folder', a ? { attempt: a.attempt, pid: a.pid, title: a.title } : null),
  onBar: (fn) => ipcRenderer.on('lp:bar', (e, on, mode) => fn(on, mode)),
  setServer: (u) => ipcRenderer.invoke('lp:setServer', u),
  retry: () => ipcRenderer.invoke('lp:retry')
});

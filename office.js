// Điều khiển Word / Excel / PowerPoint đang mở: lưu, đóng, xếp cửa sổ.
// Windows: PowerShell + COM (có sẵn trong Windows). macOS: AppleScript (osascript, có sẵn).
// Mọi việc ở đây là "cố gắng": lỗi thì bỏ qua, học viên vẫn tự bấm Lưu được.
const { execFile } = require('child_process');
const path = require('path');
const PROG = { word: 'Word.Application', excel: 'Excel.Application', ppt: 'PowerPoint.Application' };
const COLL = { word: 'Documents', excel: 'Workbooks', ppt: 'Presentations' };
const MAC = { word: 'Microsoft Word', excel: 'Microsoft Excel', ppt: 'Microsoft PowerPoint' };
const MACDOC = { word: 'document', excel: 'workbook', ppt: 'presentation' };
const psq = (s) => "'" + String(s).replace(/'/g, "''") + "'";
const asq = (s) => '"' + String(s).replace(/\\/g, '\\\\').replace(/"/g, '\\"') + '"';
function run(cmd, args, timeout) { return new Promise((res, rej) => execFile(cmd, args, { timeout: timeout || 15000, windowsHide: true }, (err, out) => err ? rej(err) : res(String(out || '').trim()))); }
const ps = (script) => run('powershell.exe', ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', script]);
const osa = (script) => run('osascript', ['-e', script]);
function winFind(kind, file) {
  // tìm theo đường dẫn đầy đủ; không thấy thì tìm theo tên tệp (phòng đường dẫn khác dạng viết)
  return `$ErrorActionPreference='Stop'; $a=[Runtime.InteropServices.Marshal]::GetActiveObject('${PROG[kind]}'); $d=$null; foreach($x in $a.${COLL[kind]}){ if($x.FullName -ieq ${psq(file)}){ $d=$x } }; if(-not $d){ foreach($x in $a.${COLL[kind]}){ if($x.Name -ieq ${psq(path.basename(file))}){ $d=$x } } };`;
}
async function save(kind, file) {
  if (process.platform === 'win32') { const out = await ps(winFind(kind, file) + ` if($d){ $d.Save(); 'ok' } else { 'none' }`); return out === 'ok'; }
  if (process.platform === 'darwin') { const nm = path.basename(file); const out = await osa(`tell application ${asq(MAC[kind])}\n if it is running then\n repeat with d in (every ${MACDOC[kind]})\n if name of d is ${asq(nm)} then\n save d\n return "ok"\n end if\n end repeat\n end if\n return "none"\nend tell`); return out === 'ok'; }
  return false;
}
async function close(kind, file, doSave) {
  if (process.platform === 'win32') {
    const c = kind === 'word' ? `$d.Close(${doSave ? -1 : 0})` : kind === 'excel' ? `$d.Close(${doSave ? '$true' : '$false'})` : `${doSave ? '$d.Save(); ' : ''}$d.Close()`;
    return ps(winFind(kind, file) + ` if($d){ ${c}; 'ok' } else { 'none' }`);
  }
  if (process.platform === 'darwin') { const nm = path.basename(file); return osa(`tell application ${asq(MAC[kind])}\n if it is running then\n repeat with d in (every ${MACDOC[kind]})\n if name of d is ${asq(nm)} then\n close d saving ${doSave ? 'yes' : 'no'}\n end if\n end repeat\n end if\nend tell`); }
}
// đặt cửa sổ Office ở phần trên màn hình, chừa chỗ cho thanh nhiệm vụ
function arrange(kind, file, area) {
  const tries = [3000, 6000, 10000];
  const once = async () => {
    if (process.platform === 'win32') {
      const k = 0.75 / (area.scale || 1) * (area.scale || 1); // điểm = px * 0.75 (Office tính theo điểm, đã theo tỉ lệ màn hình)
      const pt = (v) => Math.round(v / (area.scale || 1) * 0.75 * (area.scale || 1));
      const st = kind === 'word' ? '$a.WindowState=0' : kind === 'excel' ? '$a.WindowState=-4143' : '$a.WindowState=1';
      const tgt = kind === 'ppt' ? '$w=$a.ActiveWindow' : '$w=$a';
      return ps(`$ErrorActionPreference='Stop'; $a=[Runtime.InteropServices.Marshal]::GetActiveObject('${PROG[kind]}'); ${st}; ${tgt}; $w.Left=${pt(area.x)}; $w.Top=${pt(area.y)}; $w.Width=${pt(area.width)}; $w.Height=${pt(area.height)}; 'ok'`);
    }
    if (process.platform === 'darwin') return osa(`tell application ${asq(MAC[kind])}\n activate\n set bounds of front window to {${area.x}, ${area.y + 25}, ${area.x + area.width}, ${area.y + area.height}}\nend tell`);
  };
  for (const t of tries) setTimeout(() => once().catch(() => { }), t);
}

// Đọc trạng thái cửa sổ (Show/Hide ¶, thước, đường lưới, zoom…) — thứ không lưu trong tệp.
// Chỉ Windows (COM). macOS: không đọc được, trả null.
async function viewState(kind, file) {
  if (process.platform !== 'win32') return null;
  const get = (expr) => `$(try{ ${expr} }catch{ $null })`;
  let body;
  if (kind === 'word') body = `$w=$d.Windows.Item(1); $v=$w.View; [pscustomobject]@{ showAll=(${get('$v.ShowAll')}); tabs=(${get('$v.ShowTabs')}); spaces=(${get('$v.ShowSpaces')}); hidden=(${get('$v.ShowHiddenText')}); rulers=(${get('$w.DisplayRulers')}); tableGrid=(${get('$v.TableGridlines')}); viewType=(${get('$v.Type')}); zoom=(${get('$v.Zoom.Percentage')}); reviewPane=(${get('$v.SplitSpecial')}); navPane=(${get('$w.DocumentMap')}); printBg=(${get('$a.Options.PrintBackground')}) }`;
  else if (kind === 'excel') body = `$w=$d.Windows.Item(1); [pscustomobject]@{ gridlines=(${get('$w.DisplayGridlines')}); headings=(${get('$w.DisplayHeadings')}); formulaBar=(${get('$a.DisplayFormulaBar')}); zoom=(${get('$w.Zoom')}) }`;
  else body = `$w=$a.ActiveWindow; [pscustomobject]@{ zoom=(${get('$w.View.Zoom')}) }`;
  const out = await ps(winFind(kind, file) + ` if($d){ (${body}) | ConvertTo-Json -Compress } else { 'null' }`);
  try { return JSON.parse(out); } catch (e) { return null; }
}
module.exports = { save, close, arrange, viewState };

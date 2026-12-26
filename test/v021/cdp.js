// Yomi-Office v0.2.1 — điều khiển Chrome headless qua CDP, không cần Playwright.  const {launch}=require('./cdp')
'use strict';
const { spawn } = require('child_process'); const fs = require('fs'), os = require('os'), path = require('path');
const CH = ['C:/Program Files/Google/Chrome/Application/chrome.exe', 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe'].find(f => fs.existsSync(f));
async function launch(opts) {
  opts = opts || {}; const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'yomi_cdp_'));
  const p = spawn(CH, ['--headless=new', '--remote-debugging-port=0', '--user-data-dir=' + dir, '--no-first-run', '--window-size=' + (opts.size || '1440,900'), 'about:blank'], { stdio: 'ignore' });
  let port = null; for (let i = 0; i < 150 && !port; i++) { await new Promise(r => setTimeout(r, 100)); try { port = fs.readFileSync(path.join(dir, 'DevToolsActivePort'), 'utf8').split('\n')[0]; } catch (e) {} }
  if (!port) { p.kill(); throw new Error('Chrome không khởi động'); }
  const t = (await (await fetch('http://127.0.0.1:' + port + '/json')).json()).find(x => x.type === 'page');
  const ws = new WebSocket(t.webSocketDebuggerUrl); await new Promise((r, j) => { ws.onopen = r; ws.onerror = j; });
  let id = 0; const wait = {}, on = [];
  ws.onmessage = m => { const d = JSON.parse(m.data); if (d.id) { const w = wait[d.id]; delete wait[d.id]; d.error ? w[1](new Error(d.error.message)) : w[0](d.result); } else on.forEach(f => f(d.method, d.params)); };
  const send = (method, params) => new Promise((r, j) => { wait[++id] = [r, j]; ws.send(JSON.stringify({ id, method, params: params || {} })); });
  await send('Page.enable'); await send('Runtime.enable');
  const ev = async e => { const r = await send('Runtime.evaluate', { expression: e, awaitPromise: true, returnByValue: true }); if (r.exceptionDetails) throw new Error((r.exceptionDetails.exception || {}).description || r.exceptionDetails.text); return r.result.value; };
  return { send, ev, on: f => on.push(f), goto: u => send('Page.navigate', { url: u }),
    shot: async f => fs.writeFileSync(f, Buffer.from((await send('Page.captureScreenshot', { format: 'png' })).data, 'base64')),
    close: async () => { try { await send('Browser.close'); } catch (e) {} setTimeout(() => { try { p.kill(); } catch (e) {} try { fs.rmSync(dir, { recursive: true, force: true }); } catch (e) {} }, 800); } };
}
module.exports = { launch };

/* Yomi-Office Open Source v0.2.0 — tiêm vào trang chat A.I (WebView ẩn trên Android / WebView2 ẩn trên Windows).
 * Chế độ "không đăng nhập" (chủ dự án quyết định 07/12/2026): điền câu hỏi, bấm gửi, đọc câu trả lời khi chữ đứng yên.
 * KHÔNG vượt captcha, KHÔNG lách chặn bot: gặp trang kiểm tra hoặc đăng nhập thì báo state cho ứng dụng để người dùng tự mở trang.
 * window.__yomiAsk(cfg, prompt) → chuỗi JSON {state:"sent"|"login"|"captcha"|"changed"}
 * window.__yomiPoll(cfg)        → chuỗi JSON {state:"busy"|"answer"|"login"|"captcha"|"changed", text}
 * Viết ES5 để chạy được trên WebView cũ. */
(function () {
  if (window.__yomiAsk) return;
  function q(sels, all) { sels = sels || []; for (var i = 0; i < sels.length; i++) { try { var r = all ? document.querySelectorAll(sels[i]) : document.querySelector(sels[i]); if (all ? r.length : r) return r; } catch (e) {} } return all ? [] : null; }
  function visible(el) { if (!el) return false; var r = el.getBoundingClientRect(); var st = window.getComputedStyle(el); return r.width > 0 && r.height > 0 && st.visibility !== 'hidden' && st.display !== 'none'; }
  function captcha() {
    var f = document.querySelectorAll('iframe'); for (var i = 0; i < f.length; i++) { var s = (f[i].src || '') + ' ' + (f[i].title || ''); if (/challenges\.cloudflare|turnstile|recaptcha|hcaptcha|captcha|arkoselabs|funcaptcha/i.test(s)) return true; }
    if (q(['#challenge-form, #cf-challenge-running, .cf-turnstile', '[id*="captcha" i], [class*="captcha" i]', '[id*="captcha"], [class*="captcha"]'])) return true; // cờ "i" lỗi trên WebView cũ → q() bỏ qua
    return /just a moment|checking your browser|verify you are human|xác minh bạn là con người/i.test(document.title + ' ' + (document.body ? document.body.innerText.slice(0, 400) : ''));
  }
  function findInput(cfg) {
    var el = q(cfg.input); if (el && visible(el)) return el;
    var c = document.querySelectorAll('textarea, div[contenteditable="true"], [role="textbox"]'), best = null, bestY = -1;
    for (var i = 0; i < c.length; i++) { if (!visible(c[i])) continue; var y = c[i].getBoundingClientRect().top; if (y > bestY) { best = c[i]; bestY = y; } }
    return best;
  }
  function needLogin(cfg) { var l = q(cfg.login); return !!(l && visible(l)); }
  function setText(el, text) {
    el.focus();
    if (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT') {
      var proto = el.tagName === 'TEXTAREA' ? window.HTMLTextAreaElement.prototype : window.HTMLInputElement.prototype;
      var d = Object.getOwnPropertyDescriptor(proto, 'value'); if (d && d.set) d.set.call(el, text); else el.value = text;
      el.dispatchEvent(new Event('input', { bubbles: true })); el.dispatchEvent(new Event('change', { bubbles: true })); return;
    }
    try { document.execCommand('selectAll', false, null); } catch (e) {}
    var ok = false; try { ok = document.execCommand('insertText', false, text); } catch (e) {}
    if (!ok) { el.textContent = text; try { el.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: text })); } catch (e) { el.dispatchEvent(new Event('input', { bubbles: true })); } }
  }
  function answers(cfg) { var a = q(cfg.answer, true); if (a && a.length) return a; return []; }
  function textOf(el) { var t = el ? (el.innerText || el.textContent || '') : ''; return t.replace(/ /g, ' ').replace(/\n{3,}/g, '\n\n').trim(); }
  var S = { base: 0, last: '', since: 0, sentAt: 0 };
  window.__yomiAsk = function (cfg, prompt) {
    if (captcha()) return JSON.stringify({ state: 'captcha' });
    var inp = findInput(cfg);
    if (!inp) return JSON.stringify({ state: needLogin(cfg) ? 'login' : 'changed' });
    S.base = answers(cfg).length; S.last = ''; S.since = 0; S.sentAt = Date.now();
    setText(inp, prompt);
    setTimeout(function () {
      var b = q(cfg.send);
      if (b && !b.disabled && b.getAttribute('aria-disabled') !== 'true') b.click();
      else { var k = { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true, cancelable: true }; inp.dispatchEvent(new KeyboardEvent('keydown', k)); inp.dispatchEvent(new KeyboardEvent('keypress', k)); inp.dispatchEvent(new KeyboardEvent('keyup', k)); }
    }, 600);
    return JSON.stringify({ state: 'sent' });
  };
  window.__yomiPoll = function (cfg) {
    if (captcha()) return JSON.stringify({ state: 'captcha' });
    var list = answers(cfg); var el = list.length > S.base ? list[list.length - 1] : null;
    if (!el) {
      if (Date.now() - S.sentAt > 25000) { if (needLogin(cfg)) return JSON.stringify({ state: 'login' }); if (!findInput(cfg)) return JSON.stringify({ state: 'changed' }); }
      return JSON.stringify({ state: 'busy', text: '' });
    }
    var t = textOf(el); var busy = q(cfg.busy); busy = busy && visible(busy);
    if (t !== S.last) { S.last = t; S.since = Date.now(); return JSON.stringify({ state: 'busy', text: t }); }
    if (!busy && t && Date.now() - S.since >= (cfg.stableMs || 3000)) return JSON.stringify({ state: 'answer', text: t });
    return JSON.stringify({ state: 'busy', text: t });
  };
})();

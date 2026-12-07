// Yomi-Office Open Source v0.2.0 - Hidden WebView2 bridge for A.I web mode (/api/ai_web_ask, /api/ai_web_show, /api/ai_web_status)
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace OfficeOpenSource
{
    static class AiWebAsk
    {
        static readonly object _askLock = new object();
        static readonly object _uiInitLock = new object();
        static Thread _staThread;
        static Form _form;
        static WebView2 _webView;
        static bool _coreReady;
        static string _initError;
        static ManualResetEventSlim _uiReadyEvent;
        static ManualResetEventSlim _navEvent;
        static bool _navSuccess;
        static string _navError;
        static int _navSeq;

        static string ProfileDir
        {
            get
            {
                string lad = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                if (string.IsNullOrEmpty(lad)) lad = Path.GetTempPath();
                return Path.Combine(Path.Combine(lad, "YomiOfficeOpenSource"), "aiweb");
            }
        }

        // ---------------------------------------------------------------- /api/ai_web_status
        public static string Status()
        {
            string ver = GetWebView2Version();
            return App.Json.Serialize(new Dictionary<string, object>
            {
                { "ok", true },
                { "webview2", !string.IsNullOrEmpty(ver) },
                { "version", ver ?? "" }
            });
        }

        static string GetWebView2Version()
        {
            try
            {
                string v = CoreWebView2Environment.GetAvailableBrowserVersionString();
                return string.IsNullOrEmpty(v) ? null : v.Trim();
            }
            catch
            {
                return null;
            }
        }

        // ---------------------------------------------------------------- /api/ai_web_show
        public static string Show(string provider, string url)
        {
            if (string.IsNullOrEmpty(GetWebView2Version()))
                return MakeError("unsupported", "", "WebView2 Runtime unavailable");

            Dictionary<string, object> cfg = LoadProviderConfig(provider);
            string targetUrl = !string.IsNullOrEmpty(url) ? url : Str(cfg, "url");
            if (!IsAllowedUrl(targetUrl))
                return App.Json.Serialize(new Dictionary<string, object> { { "ok", false }, { "error", "invalid url" } });

            string err;
            if (!EnsureInitialized(out err))
                return App.Json.Serialize(new Dictionary<string, object> { { "ok", false }, { "error", err ?? "WebView2 init failed" } });

            ManualResetEventSlim done = new ManualResetEventSlim(false);
            Exception uiEx = null;
            _form.BeginInvoke((Action)(() =>
            {
                try
                {
                    if (_form.Location.X < -10000 || _form.Location.Y < -10000)
                    {
                        Rectangle wa = Screen.PrimaryScreen.WorkingArea;
                        _form.Size = new Size(Math.Min(1080, Math.Max(780, wa.Width - 120)), Math.Min(820, Math.Max(600, wa.Height - 100)));
                        _form.Location = new Point(wa.Left + (wa.Width - _form.Width) / 2, wa.Top + (wa.Height - _form.Height) / 2);
                    }
                    _form.Opacity = 1;
                    _form.ShowInTaskbar = true;
                    if (!_form.Visible) _form.Show();
                    if (_form.WindowState == FormWindowState.Minimized) _form.WindowState = FormWindowState.Normal;
                    _form.Activate();
                    _form.BringToFront();

                    string cur = _webView.CoreWebView2.Source ?? "";
                    if (!SameUrl(cur, targetUrl))
                        _webView.CoreWebView2.Navigate(targetUrl);
                }
                catch (Exception ex) { uiEx = ex; }
                finally { done.Set(); }
            }));
            done.Wait(10000);
            if (uiEx != null)
                return App.Json.Serialize(new Dictionary<string, object> { { "ok", false }, { "error", uiEx.Message } });
            return "{\"ok\":true}";
        }

        // ---------------------------------------------------------------- /api/ai_web_ask
        public static string Ask(string provider, string url, string prompt, int timeoutSec)
        {
            if (string.IsNullOrEmpty(GetWebView2Version()))
                return MakeError("unsupported", "", "WebView2 Runtime unavailable");

            if (timeoutSec <= 0) timeoutSec = 120;

            lock (_askLock)
            {
                try
                {
                    return AskLocked(provider, url, prompt, timeoutSec);
                }
                catch (Exception ex)
                {
                    return MakeError("error", "", ex.Message);
                }
            }
        }

        static string AskLocked(string provider, string url, string prompt, int timeoutSec)
        {
                Dictionary<string, object> cfg = LoadProviderConfig(provider);
                string targetUrl = !string.IsNullOrEmpty(url) ? url : Str(cfg, "url");
                if (!IsAllowedUrl(targetUrl))
                    return MakeError("error", "", "Invalid URL or unknown provider");

                if (cfg == null) cfg = DefaultConfigFor(provider, targetUrl);
                string cfgJson = App.Json.Serialize(cfg);

                string initErr;
                if (!EnsureInitialized(out initErr))
                    return MakeError("error", "", initErr ?? "WebView2 init failed");

                // 1. Navigate if different from current URL, wait NavigationCompleted + 2s
                string curUrl = OnUi(() => _webView.CoreWebView2 != null ? (_webView.CoreWebView2.Source ?? "") : "");
                if (!SameUrl(curUrl, targetUrl))
                {
                    _navSuccess = false;
                    _navError = null;
                    _navEvent = new ManualResetEventSlim(false);
                    OnUi(() => { _webView.CoreWebView2.Navigate(targetUrl); return 0; });
                    if (!_navEvent.Wait(25000))
                        return MakeError("timeout", "", "Navigation timeout");
                    if (!_navSuccess)
                        return MakeError("error", "", "Navigation failed: " + (_navError ?? "unknown"));
                    Thread.Sleep(2000);
                }

                // 2. Inject ai_webask.js and call __yomiAsk(cfg, prompt)
                string askJs = LoadWebAskJs();
                string injectErr = ExecScriptRaw(askJs, 10000);
                if (injectErr == null)
                {
                    // retry once in case page was still settling
                    Thread.Sleep(400);
                    ExecScriptRaw(askJs, 10000);
                }

                int navAtAsk = Volatile.Read(ref _navSeq);
                string callAsk = "window.__yomiAsk(" + cfgJson + "," + App.Json.Serialize(prompt ?? "") + ")";
                Dictionary<string, object> askRes = ExecScriptJson(callAsk, 15000);
                if (askRes == null)
                    return MakeError("error", "", "__yomiAsk returned empty or invalid response");

                string state = Str(askRes, "state");
                string text = Str(askRes, "text");
                if (state == "login" || state == "captcha" || state == "changed" || state == "error")
                    return MakeError(state, text, Str(askRes, "error"));
                if (state == "answer")
                    return MakeOk(text);

                // 3. Poll __yomiPoll(cfg) once per second until state != "busy" or timeoutSec
                DateTime deadline = DateTime.UtcNow.AddSeconds(timeoutSec);
                string lastText = text ?? "";
                while (DateTime.UtcNow < deadline)
                {
                    Thread.Sleep(1000);
                    if (DateTime.UtcNow >= deadline) break;

                    int curNav = Volatile.Read(ref _navSeq);
                    string hasPoll = ExecScriptRaw("typeof window.__yomiPoll === 'function'", 5000);
                    if (curNav != navAtAsk || hasPoll != "true")
                    {
                        navAtAsk = curNav;
                        if (hasPoll != "true")
                            ExecScriptRaw(askJs, 10000);
                    }

                    Dictionary<string, object> pollRes = ExecScriptJson("window.__yomiPoll(" + cfgJson + ")", 10000);
                    if (pollRes == null) continue;

                    string pState = Str(pollRes, "state");
                    string pText = Str(pollRes, "text");
                    if (!string.IsNullOrEmpty(pText)) lastText = pText;

                    if (pState == "answer")
                        return MakeOk(pText);
                    if (pState == "login" || pState == "captcha" || pState == "changed" || pState == "error")
                        return MakeError(pState, pText, Str(pollRes, "error"));
                }

                return MakeError("timeout", lastText, null);
        }

        // ---------------------------------------------------------------- Hidden WinForms STA + WebView2 host
        static bool EnsureInitialized(out string error)
        {
            error = null;
            if (_coreReady && _form != null && !_form.IsDisposed && _webView != null && !_webView.IsDisposed)
                return true;

            lock (_uiInitLock)
            {
                if (_coreReady && _form != null && !_form.IsDisposed && _webView != null && !_webView.IsDisposed)
                    return true;

                _initError = null;
                _coreReady = false;
                _uiReadyEvent = new ManualResetEventSlim(false);

                _staThread = new Thread(StaLoop)
                {
                    IsBackground = true,
                    Name = "AiWebAsk-STA"
                };
                _staThread.SetApartmentState(ApartmentState.STA);
                _staThread.Start();

                if (!_uiReadyEvent.Wait(30000))
                {
                    error = "Timed out initializing hidden WebView2 window";
                    return false;
                }
                if (!_coreReady)
                {
                    error = _initError ?? "WebView2 initialization failed";
                    return false;
                }
                return true;
            }
        }

        static void StaLoop()
        {
            try
            {
                Application.EnableVisualStyles();
                _form = new Form
                {
                    Text = "Trợ lý A.I (Web) — Yomi-Office Open Source",
                    Size = new Size(1060, 780),
                    StartPosition = FormStartPosition.Manual,
                    Location = new Point(-32000, -32000),
                    ShowInTaskbar = false,
                    Opacity = 0
                };
                try
                {
                    string iconPath = Path.Combine(App.Dir, "app.ico");
                    if (File.Exists(iconPath)) _form.Icon = new Icon(iconPath);
                }
                catch { }

                _form.FormClosing += (s, e) =>
                {
                    if (e.CloseReason == CloseReason.UserClosing)
                    {
                        e.Cancel = true;
                        _form.Hide();
                        _form.ShowInTaskbar = false;
                    }
                };

                _webView = new WebView2 { Dock = DockStyle.Fill };
                _form.Controls.Add(_webView);

                _form.Shown += async (s, e) =>
                {
                    try
                    {
                        string prof = ProfileDir;
                        Directory.CreateDirectory(prof);
                        var opts = new CoreWebView2EnvironmentOptions("--lang=vi");
                        var env = await CoreWebView2Environment.CreateAsync(null, prof, opts);
                        await _webView.EnsureCoreWebView2Async(env);

                        _webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = true;
                        _webView.CoreWebView2.Settings.IsStatusBarEnabled = false;
                        _webView.CoreWebView2.NavigationCompleted += (s2, e2) =>
                        {
                            Interlocked.Increment(ref _navSeq);
                            _navSuccess = e2.IsSuccess;
                            _navError = e2.IsSuccess ? null : e2.WebErrorStatus.ToString();
                            ManualResetEventSlim ev = _navEvent;
                            if (ev != null) ev.Set();
                        };

                        _coreReady = true;
                        _form.Hide();
                    }
                    catch (Exception ex)
                    {
                        _initError = ex.Message;
                        _coreReady = false;
                    }
                    finally
                    {
                        if (_uiReadyEvent != null) _uiReadyEvent.Set();
                    }
                };

                Application.Run(_form);
            }
            catch (Exception ex)
            {
                _initError = ex.Message;
                _coreReady = false;
                if (_uiReadyEvent != null) _uiReadyEvent.Set();
            }
        }

        static T OnUi<T>(Func<T> fn)
        {
            if (_form == null || _form.IsDisposed) throw new InvalidOperationException("WebView2 window is closed");
            if (!_form.InvokeRequired) return fn();
            T res = default(T);
            Exception err = null;
            _form.Invoke((Action)(() => { try { res = fn(); } catch (Exception ex) { err = ex; } }));
            if (err != null) throw err;
            return res;
        }

        static string ExecScriptRaw(string js, int timeoutMs)
        {
            Task<string> task = OnUi(() => _webView.CoreWebView2.ExecuteScriptAsync(js));
            if (!task.Wait(timeoutMs)) return null;
            return task.Result;
        }

        static Dictionary<string, object> ExecScriptJson(string js, int timeoutMs)
        {
            string raw = ExecScriptRaw(js, timeoutMs);
            if (string.IsNullOrEmpty(raw) || raw == "null") return null;
            try
            {
                object parsed = App.Json.Deserialize<object>(raw);
                if (parsed is string)
                {
                    string inner = (string)parsed;
                    if (string.IsNullOrEmpty(inner)) return null;
                    return App.Json.Deserialize<Dictionary<string, object>>(inner);
                }
                return parsed as Dictionary<string, object>;
            }
            catch
            {
                return null;
            }
        }

        // ---------------------------------------------------------------- Config & Script loading (with fallback)
        static string FindStaticFile(string name)
        {
            if (!string.IsNullOrEmpty(App.WebRoot))
            {
                string p1 = Path.Combine(App.WebRoot, name);
                if (File.Exists(p1)) return p1;
            }
            string[] rels = {
                Path.Combine(App.Dir, "app\\" + name),
                Path.Combine(App.Dir, "..\\..\\static\\" + name),
                Path.Combine(App.Dir, "..\\..\\src\\static\\" + name),
                Path.Combine(App.Dir, "..\\..\\..\\src\\static\\" + name),
                Path.Combine(App.Dir, "..\\..\\..\\src\\src\\static\\" + name)
            };
            foreach (string r in rels)
            {
                try { string fp = Path.GetFullPath(r); if (File.Exists(fp)) return fp; }
                catch { }
            }
            return null;
        }

        static Dictionary<string, object> LoadProviderConfig(string provider)
        {
            string pKey = (provider ?? "").Trim();
            string shortKey = pKey.StartsWith("web:", StringComparison.OrdinalIgnoreCase) ? pKey.Substring(4) : pKey;

            Dictionary<string, object> all = null;
            string cfgFile = FindStaticFile("ai_web_providers.json");
            if (cfgFile != null)
            {
                try
                {
                    all = App.Json.Deserialize<Dictionary<string, object>>(File.ReadAllText(cfgFile, System.Text.Encoding.UTF8));
                    if (all != null && all.ContainsKey("providers") && all["providers"] is Dictionary<string, object>)
                        all = (Dictionary<string, object>)all["providers"];
                }
                catch { all = null; }
            }

            if (all != null)
            {
                foreach (string k in new[] { pKey, shortKey, "web:" + shortKey })
                {
                    if (!string.IsNullOrEmpty(k) && all.ContainsKey(k) && all[k] is Dictionary<string, object>)
                        return (Dictionary<string, object>)all[k];
                }
            }

            return DefaultProviderConfig(shortKey);
        }

        static Dictionary<string, object> DefaultProviderConfig(string shortKey)
        {
            string k = (shortKey ?? "").ToLowerInvariant();
            switch (k)
            {
                case "chatgpt":
                    return MakeCfg("https://chatgpt.com/",
                        new[] { "#prompt-textarea", "div[contenteditable=\"true\"][id=\"prompt-textarea\"]", "textarea[name=\"prompt-textarea\"]" },
                        new[] { "button[data-testid=\"send-button\"]", "#composer-submit-button", "button[aria-label*=\"Send\"]" },
                        new[] { "[data-message-author-role=\"assistant\"] .markdown", "[data-message-author-role=\"assistant\"]" },
                        new[] { "button[data-testid=\"stop-button\"]", "button[aria-label*=\"Stop\"]" },
                        new[] { "button[data-testid=\"login-button\"]", "a[href*=\"/auth/login\"]" });
                case "copilot":
                    return MakeCfg("https://copilot.microsoft.com/",
                        new[] { "textarea#userInput", "textarea[placeholder]" },
                        new[] { "button[data-testid=\"submit-button\"]", "button[aria-label*=\"Submit\"]", "button[title*=\"Submit\"]" },
                        new[] { "[data-content=\"ai-message\"]", "div[class*=\"ai-message\"]" },
                        new[] { "button[data-testid=\"stop-button\"]", "button[aria-label*=\"Stop\"]" },
                        new[] { "button[title*=\"Sign in\"]" });
                case "grok":
                    return MakeCfg("https://grok.com/",
                        new[] { "textarea[aria-label]", "div[contenteditable=\"true\"]", "textarea" },
                        new[] { "button[type=\"submit\"]", "button[aria-label*=\"Submit\"]" },
                        new[] { ".message-bubble .response-content-markdown", "div.message-bubble" },
                        new[] { "button[aria-label*=\"Stop\"]" },
                        new[] { "a[href*=\"sign-in\"]" });
                case "gemini":
                    return MakeCfg("https://gemini.google.com/app",
                        new[] { "rich-textarea div[contenteditable=\"true\"]", "div.ql-editor[contenteditable=\"true\"]" },
                        new[] { "button.send-button", "button[aria-label*=\"Send\"]", "button[aria-label*=\"Gửi\"]" },
                        new[] { "model-response message-content .markdown", "message-content .markdown", "model-response" },
                        new[] { "button[aria-label*=\"Stop\"]", "button[aria-label*=\"Dừng\"]" },
                        new[] { "a[href*=\"ServiceLogin\"]", "a[href*=\"accounts.google.com\"]" });
                case "claude":
                    return MakeCfg("https://claude.ai/new",
                        new[] { "div[contenteditable=\"true\"].ProseMirror", "div[contenteditable=\"true\"]" },
                        new[] { "button[aria-label*=\"Send\"]" },
                        new[] { ".font-claude-response", "div.font-claude-message" },
                        new[] { "[data-is-streaming=\"true\"]", "button[aria-label*=\"Stop\"]" },
                        new[] { "input[type=\"email\"]", "a[href*=\"/login\"]" });
                case "deepseek":
                    return MakeCfg("https://chat.deepseek.com/",
                        new[] { "textarea#chat-input", "textarea" },
                        new[] { "div[role=\"button\"][aria-disabled=\"false\"]", "button[type=\"submit\"]" },
                        new[] { ".ds-markdown" },
                        new[] { "div[role=\"button\"] svg rect" },
                        new[] { "input[type=\"password\"]", "a[href*=\"sign_in\"]" });
                case "aihay":
                    return MakeCfg("https://ai-hay.vn/",
                        new[] { "textarea" },
                        new[] { "button[type=\"submit\"]", "button[aria-label*=\"Gửi\"]" },
                        new[] { ".markdown", "[class*=\"answer\"]" },
                        new[] { "[class*=\"loading\"]" },
                        new string[0]);
                default:
                    return null;
            }
        }

        static Dictionary<string, object> DefaultConfigFor(string provider, string url)
        {
            return MakeCfg(url,
                new[] { "#prompt-textarea", "textarea", "div[contenteditable=\"true\"]" },
                new[] { "button[data-testid=\"send-button\"]", "button[type=\"submit\"]", "button[aria-label*=\"Send\"]", "button[aria-label*=\"Gửi\"]" },
                new[] { "[data-message-author-role=\"assistant\"] .markdown", "[data-message-author-role=\"assistant\"]", "[data-content=\"ai-message\"]", ".answer", ".markdown" },
                new[] { "[data-yomi-busy=\"true\"]", "button[data-testid=\"stop-button\"]", "button[aria-label*=\"Stop\"]" },
                new[] { "[data-yomi-login]", ".login-wall", "input[type=\"password\"]" });
        }

        static Dictionary<string, object> MakeCfg(string url, string[] input, string[] send, string[] answer, string[] busy, string[] login)
        {
            return new Dictionary<string, object>
            {
                { "url", url },
                { "input", input },
                { "send", send },
                { "answer", answer },
                { "busy", busy },
                { "login", login }
            };
        }

        static string LoadWebAskJs()
        {
            string f = FindStaticFile("ai_webask.js");
            if (f != null)
            {
                try { return File.ReadAllText(f, System.Text.Encoding.UTF8); }
                catch { }
            }
            return FallbackWebAskJs;
        }

        const string FallbackWebAskJs = @"(function(){
  if (window.__yomiAsk) return;
  function asList(v){ return Array.isArray(v) ? v : (v ? String(v).split(',') : []); }
  function q(sels, all){ sels=asList(sels); for(var i=0;i<sels.length;i++){ var s=String(sels[i]||'').trim(); if(!s) continue; try{ var r=all?document.querySelectorAll(s):document.querySelector(s); if(all?r.length:r) return r; }catch(e){} } return all?[]:null; }
  function vis(el){ if(!el) return false; var r=el.getBoundingClientRect(); var st=window.getComputedStyle(el); return r.width>0 && r.height>0 && st.visibility!=='hidden' && st.display!=='none'; }
  function captcha(){
    var f=document.querySelectorAll('iframe'); for(var i=0;i<f.length;i++){ var s=(f[i].src||'')+' '+(f[i].title||''); if(/challenges\.cloudflare|turnstile|recaptcha|hcaptcha|captcha|arkoselabs|funcaptcha/i.test(s)) return true; }
    if(q(['#challenge-form, #cf-challenge-running, .cf-turnstile','[id*=""captcha"" i], [class*=""captcha"" i]','[id*=""captcha""], [class*=""captcha""]'])) return true;
    return /just a moment|checking your browser|verify you are human/i.test(document.title+' '+(document.body?document.body.innerText.slice(0,400):''));
  }
  function findInput(cfg){
    var el=q(cfg.input||cfg.inputSel); if(el&&vis(el)) return el;
    var c=document.querySelectorAll('textarea, div[contenteditable=""true""], [role=""textbox""]'), best=null, bestY=-1;
    for(var i=0;i<c.length;i++){ if(!vis(c[i])) continue; var y=c[i].getBoundingClientRect().top; if(y>bestY){ best=c[i]; bestY=y; } }
    return best;
  }
  function needLogin(cfg){ var l=q(cfg.login||cfg.loginSel||['[data-yomi-login]','.login-wall','input[type=""password""]']); return !!(l&&vis(l)); }
  function setText(el,text){
    el.focus();
    if(el.tagName==='TEXTAREA'||el.tagName==='INPUT'){
      var proto=el.tagName==='TEXTAREA'?HTMLTextAreaElement.prototype:HTMLInputElement.prototype;
      var d=Object.getOwnPropertyDescriptor(proto,'value'); if(d&&d.set) d.set.call(el,text); else el.value=text;
      el.dispatchEvent(new Event('input',{bubbles:true})); el.dispatchEvent(new Event('change',{bubbles:true})); return;
    }
    try{document.execCommand('selectAll',false,null);}catch(e){}
    var ok=false; try{ok=document.execCommand('insertText',false,text);}catch(e){}
    if(!ok){ el.textContent=text; el.dispatchEvent(new Event('input',{bubbles:true})); }
  }
  function answers(cfg){ var a=q(cfg.answer||cfg.answerSel,true); return (a&&a.length)?a:[]; }
  function textOf(el){ var t=el?(el.innerText||el.textContent||''):''; return t.replace(/\u00a0/g,' ').replace(/\n{3,}/g,'\n\n').trim(); }
  var S={base:0,last:'',since:0,sentAt:0};
  window.__yomiAsk=function(cfg,prompt){
    cfg=cfg||{};
    if(captcha()) return JSON.stringify({state:'captcha'});
    var inp=findInput(cfg);
    if(!inp) return JSON.stringify({state:needLogin(cfg)?'login':'changed'});
    S.base=answers(cfg).length; S.last=''; S.since=0; S.sentAt=Date.now();
    setText(inp,prompt);
    setTimeout(function(){
      var b=q(cfg.send||cfg.sendSel);
      if(b&&!b.disabled&&b.getAttribute('aria-disabled')!=='true') b.click();
      else{ var k={key:'Enter',code:'Enter',keyCode:13,which:13,bubbles:true,cancelable:true}; inp.dispatchEvent(new KeyboardEvent('keydown',k)); inp.dispatchEvent(new KeyboardEvent('keyup',k)); }
    },600);
    return JSON.stringify({state:'sent'});
  };
  window.__yomiPoll=function(cfg){
    cfg=cfg||{};
    if(captcha()) return JSON.stringify({state:'captcha'});
    var list=answers(cfg); var el=list.length>S.base?list[list.length-1]:null;
    if(!el){
      if(Date.now()-S.sentAt>25000){ if(needLogin(cfg)) return JSON.stringify({state:'login'}); if(!findInput(cfg)) return JSON.stringify({state:'changed'}); }
      return JSON.stringify({state:'busy',text:''});
    }
    var t=textOf(el); var busy=q(cfg.busy||cfg.busySel); busy=busy&&vis(busy);
    if(t!==S.last){ S.last=t; S.since=Date.now(); return JSON.stringify({state:'busy',text:t}); }
    if(!busy && t && Date.now()-S.since>=(cfg.stableMs||3000)) return JSON.stringify({state:'answer',text:t});
    return JSON.stringify({state:'busy',text:t});
  };
})();";

        // ---------------------------------------------------------------- Helpers
        static bool IsAllowedUrl(string url)
        {
            if (string.IsNullOrEmpty(url)) return false;
            return url.StartsWith("https://", StringComparison.OrdinalIgnoreCase)
                || url.StartsWith("http://127.0.0.1", StringComparison.OrdinalIgnoreCase)
                || url.StartsWith("http://localhost", StringComparison.OrdinalIgnoreCase);
        }

        static bool SameUrl(string a, string b)
        {
            if (string.IsNullOrEmpty(a) || string.IsNullOrEmpty(b)) return false;
            return string.Equals(a.TrimEnd('/'), b.TrimEnd('/'), StringComparison.OrdinalIgnoreCase);
        }

        static string Str(Dictionary<string, object> d, string k)
        {
            object v;
            return d != null && d.TryGetValue(k, out v) && v != null ? Convert.ToString(v) : "";
        }

        static string MakeOk(string text)
        {
            return App.Json.Serialize(new Dictionary<string, object>
            {
                { "ok", true },
                { "state", "answer" },
                { "text", text ?? "" }
            });
        }

        static string MakeError(string state, string text, string err)
        {
            var d = new Dictionary<string, object>
            {
                { "ok", false },
                { "state", state },
                { "text", text ?? "" }
            };
            if (!string.IsNullOrEmpty(err)) d["error"] = err;
            return App.Json.Serialize(d);
        }
    }
}

package com.officeopensource.office_open_source;

import android.os.Handler;
import android.os.Looper;
import android.view.View;
import android.view.ViewGroup;
import android.webkit.CookieManager;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.FrameLayout;

import org.json.JSONArray;
import org.json.JSONObject;

import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.util.ArrayDeque;

/** v0.2.0 — A.I chế độ "không đăng nhập" (Feature Check #20, chủ dự án quyết định 07/12/2026):
 *  một WebView ẩn nạp trang chat chính thức, tiêm www/ai_webask.js, gửi câu hỏi và đọc câu trả lời khi chữ đứng yên.
 *  Dùng chung kho cookie với AiWebActivity → người dùng đăng nhập một lần ở màn hình "Mở trang" là chế độ tự động dùng được.
 *  Không vượt captcha / chặn bot: gặp trang kiểm tra hay đăng nhập thì trả state cho giao diện. Các câu hỏi chạy tuần tự. */
public class AiWebAsk {
    final MainActivity a; final Handler ui = new Handler(Looper.getMainLooper());
    WebView web; String curUrl; String inject; Runnable onLoaded; boolean busy;
    final ArrayDeque<String[]> queue = new ArrayDeque<>();

    AiWebAsk(MainActivity a) { this.a = a; }

    void ask(String id, String json) { synchronized (queue) { queue.add(new String[] { id, json }); } ui.post(this::next); }

    private void next() {
        if (busy) return; String[] job; synchronized (queue) { job = queue.poll(); } if (job == null) return;
        busy = true; run(job[0], job[1]);
    }

    private void finish(String id, String state, String text) {
        try { JSONObject o = new JSONObject(); o.put("ok", "answer".equals(state)); o.put("state", state); o.put("text", text == null ? "" : text); a.callback(id, o.toString()); }
        catch (Exception e) { a.callback(id, "{\"ok\":false,\"state\":\"error\"}"); }
        busy = false; ui.post(this::next);
    }

    private void ensureWeb() {
        if (web != null) return;
        web = new WebView(a);
        WebSettings s = web.getSettings(); s.setJavaScriptEnabled(true); s.setDomStorageEnabled(true); s.setDatabaseEnabled(true);
        s.setMediaPlaybackRequiresUserGesture(true);
        CookieManager.getInstance().setAcceptCookie(true);
        if (android.os.Build.VERSION.SDK_INT >= 21) CookieManager.getInstance().setAcceptThirdPartyCookies(web, true);
        web.setWebViewClient(new WebViewClient() {
            @Override public void onPageFinished(WebView v, String url) { final Runnable r = onLoaded; onLoaded = null; if (r != null) ui.postDelayed(r, 2500); }
        });
        // gắn ngoài màn hình (kích thước như điện thoại để trang dựng giao diện bình thường), người dùng không thấy
        float dp = a.getResources().getDisplayMetrics().density;
        FrameLayout.LayoutParams lp = new FrameLayout.LayoutParams((int) (400 * dp), (int) (760 * dp));
        web.setTranslationX(-100000f); web.setImportantForAccessibility(View.IMPORTANT_FOR_ACCESSIBILITY_NO_HIDE_DESCENDANTS);
        ((ViewGroup) a.getWindow().getDecorView()).addView(web, lp);
    }

    private String readAsset(String p) throws Exception {
        try (InputStream in = a.getAssets().open(p)) { ByteArrayOutputStream bo = new ByteArrayOutputStream(); byte[] b = new byte[8192]; int n; while ((n = in.read(b)) > 0) bo.write(b, 0, n); return bo.toString("UTF-8"); }
    }

    private static String unq(String r) { // evaluateJavascript trả chuỗi JSON đã bọc ngoặc kép
        try { if (r == null || "null".equals(r)) return null; return new JSONArray("[" + r + "]").getString(0); } catch (Exception e) { return r; }
    }

    private void run(final String id, String json) {
        try {
            JSONObject in = new JSONObject(json);
            final String url = in.getString("url"), prompt = in.optString("prompt", "");
            final String cfg = in.getJSONObject("cfg").toString(); final long deadline = System.currentTimeMillis() + Math.max(20, in.optInt("timeoutSec", 120)) * 1000L;
            ensureWeb(); if (inject == null) inject = readAsset("www/ai_webask.js");
            final Runnable askNow = () -> web.evaluateJavascript(inject + "\n;window.__yomiAsk(" + cfg + "," + JSONObject.quote(prompt) + ")", r -> {
                String st = "changed"; try { st = new JSONObject(unq(r)).optString("state", "changed"); } catch (Exception e) { }
                if (!"sent".equals(st)) { finish(id, st, ""); return; }
                poll(id, cfg, deadline);
            });
            if (!url.equals(curUrl)) { curUrl = url; onLoaded = askNow; web.loadUrl(url);
                ui.postDelayed(() -> { if (onLoaded == askNow) { onLoaded = null; askNow.run(); } }, 30000); } // trang không báo onPageFinished
            else askNow.run();
        } catch (Exception e) { finish(id, "error", String.valueOf(e.getMessage())); }
    }

    private void poll(final String id, final String cfg, final long deadline) {
        ui.postDelayed(() -> {
            if (System.currentTimeMillis() > deadline) { finish(id, "timeout", ""); return; }
            // trang tự chuyển hướng → mất hàm đã tiêm: tiêm lại rồi đọc tiếp
            web.evaluateJavascript("(window.__yomiPoll?'':(" + JSONObject.quote(inject) + ",eval(" + JSONObject.quote(inject) + "),'')) + window.__yomiPoll(" + cfg + ")", r -> {
                String s = unq(r); String st = "busy", text = "";
                try { JSONObject o = new JSONObject(s); st = o.optString("state", "busy"); text = o.optString("text", ""); } catch (Exception e) { }
                if ("busy".equals(st)) poll(id, cfg, deadline); else finish(id, st, text);
            });
        }, 1000);
    }
}

package com.officeopensource.office_open_source;

import android.app.Presentation;
import android.content.Context;
import android.graphics.Color;
import android.hardware.display.DisplayManager;
import android.net.Uri;
import android.os.Bundle;
import android.util.Log;
import android.view.Display;
import android.view.ViewGroup;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import org.json.JSONObject;

/** v0.2.1: trang chiếu trên TV / máy chiếu / màn hình phụ (Android 4.2+), điện thoại giữ ghi chú và nút điều khiển. */
class SecondScreen {
    private static final String TAG = "OOS";
    private final MainActivity a;
    private Presentation show; private WebView web; private DisplayManager dm; private DisplayManager.DisplayListener lis; private boolean ready, wanted;

    SecondScreen(MainActivity a) { this.a = a; }

    Display pick() {
        DisplayManager m = (DisplayManager) a.getSystemService(Context.DISPLAY_SERVICE);
        Display[] d = m.getDisplays(DisplayManager.DISPLAY_CATEGORY_PRESENTATION);
        int mine = a.getWindowManager().getDefaultDisplay().getDisplayId();
        for (Display x : d) if (x.getDisplayId() != mine && x.isValid()) return x;
        return null;
    }
    /** Mở; nếu chưa cắm màn hình thì chờ và tự chiếu khi cắm. */
    void open() {
        wanted = true;
        if (lis == null) {
            dm = (DisplayManager) a.getSystemService(Context.DISPLAY_SERVICE);
            lis = new DisplayManager.DisplayListener() {
                @Override public void onDisplayAdded(int id) { if (wanted && show == null) start(); }
                @Override public void onDisplayRemoved(int id) { if (show != null && show.getDisplay().getDisplayId() == id) { stop(); state(false, ""); } }
                @Override public void onDisplayChanged(int id) { }
            };
            dm.registerDisplayListener(lis, null);
        }
        start();
    }
    private void start() {
        final Display d = pick();
        if (d == null) { state(false, ""); return; }
        if (show != null) return;
        try {
            show = new Presentation(a, d) {
                @Override protected void onCreate(Bundle b) {
                    super.onCreate(b);
                    web = new WebView(getContext()); web.setBackgroundColor(Color.BLACK);
                    WebSettings s = web.getSettings(); s.setJavaScriptEnabled(true); s.setDomStorageEnabled(true); s.setMediaPlaybackRequiresUserGesture(false);
                    web.setWebViewClient(new WebViewClient() {
                        @Override public WebResourceResponse shouldInterceptRequest(WebView v, WebResourceRequest r) { return a.serve(r.getUrl()); }
                        @SuppressWarnings("deprecation") @Override public WebResourceResponse shouldInterceptRequest(WebView v, String url) { return a.serve(Uri.parse(url)); }
                        @SuppressWarnings("deprecation") @Override public boolean shouldOverrideUrlLoading(WebView v, String url) { return true; }
                        @Override public void onPageFinished(WebView v, String url) { ready = true; state(true, d.getName()); }
                    });
                    setContentView(web, new ViewGroup.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.MATCH_PARENT));
                    web.loadUrl(MainActivity.ORIGIN + "index.html?ext=native#extshow");
                }
            };
            show.show();
        } catch (Exception e) { Log.w(TAG, "second screen: " + e); show = null; state(false, ""); }
    }
    void push(String json) { if (web != null && ready) web.evaluateJavascript("window.__ext&&__ext(" + json.replace("\u2028", "\\u2028").replace("\u2029", "\\u2029") + ")", null); }
    private void stop() {
        ready = false;
        try { if (web != null) web.destroy(); } catch (Exception ignored) {}
        web = null; try { if (show != null) show.dismiss(); } catch (Exception ignored) {}
        show = null;
    }
    void close() { wanted = false; stop(); if (lis != null) { dm.unregisterDisplayListener(lis); lis = null; } }
    private void state(boolean on, String name) { a.web.evaluateJavascript("window.__extState&&__extState(" + on + "," + JSONObject.quote(name) + ")", null); }
}

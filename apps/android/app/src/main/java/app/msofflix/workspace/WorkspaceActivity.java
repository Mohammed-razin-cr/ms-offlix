package app.msofflix.workspace;

import android.app.Activity;
import android.app.AlertDialog;
import android.content.ActivityNotFoundException;
import android.content.Intent;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.view.View;
import android.view.WindowInsets;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.FrameLayout;
import android.widget.TextView;
import androidx.webkit.WebViewAssetLoader;
import androidx.webkit.WebViewCompat;
import androidx.webkit.WebViewFeature;
import java.io.IOException;
import java.net.URLConnection;
import java.util.Arrays;
import java.util.Collections;
import java.util.HashMap;
import java.util.Map;
import org.json.JSONException;
import org.json.JSONObject;

public final class WorkspaceActivity extends Activity {
    private static final String ORIGIN = "https://appassets.androidplatform.net";
    private static final int OPEN_FILE = 10;
    private WebView webView;
    private FileSaver saver;
    private ValueCallback<Uri[]> fileChooser;
    private boolean edited;

    @Override
    protected void onCreate(Bundle state) {
        super.onCreate(state);
        if (!WebViewFeature.isFeatureSupported(WebViewFeature.WEB_MESSAGE_LISTENER)) {
            TextView message = new TextView(this);
            message.setText("Update Android System WebView to use ms-Offlix.");
            message.setPadding(32, 64, 32, 32);
            setContentView(message);
            return;
        }

        saver = new FileSaver(this);
        webView = new WebView(this);
        webView.setBackgroundColor(0xfff5f3eb);
        webView.getSettings().setJavaScriptEnabled(true);
        webView.getSettings().setDomStorageEnabled(true);
        webView.getSettings().setAllowFileAccess(false);
        webView.getSettings().setAllowContentAccess(true);
        WebView.setWebContentsDebuggingEnabled((getApplicationInfo().flags & android.content.pm.ApplicationInfo.FLAG_DEBUGGABLE) != 0);

        WebViewAssetLoader assets = new WebViewAssetLoader.Builder()
            .addPathHandler("/", this::readAsset)
            .build();
        webView.setWebViewClient(new WebViewClient() {
            @Override
            public WebResourceResponse shouldInterceptRequest(WebView view, WebResourceRequest request) {
                return isWorkspace(request.getUrl()) ? assets.shouldInterceptRequest(request.getUrl()) : null;
            }

            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest request) {
                Uri uri = request.getUrl();
                if (isWorkspace(uri)) return false;
                if (request.isForMainFrame() && request.hasGesture() && "https".equals(uri.getScheme())) {
                    openExternal(uri);
                }
                return true;
            }
        });
        webView.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onShowFileChooser(WebView view, ValueCallback<Uri[]> callback, FileChooserParams params) {
                if (fileChooser != null || saver.isPickingDestination()) {
                    callback.onReceiveValue(null);
                    return true;
                }
                Intent intent = new Intent(Intent.ACTION_OPEN_DOCUMENT)
                    .addCategory(Intent.CATEGORY_OPENABLE)
                    .setType("*/*")
                    .putExtra(Intent.EXTRA_ALLOW_MULTIPLE, params.getMode() == FileChooserParams.MODE_OPEN_MULTIPLE);
                String[] types = String.join(",", params.getAcceptTypes()).split(",");
                if (Arrays.stream(types).allMatch(type -> "application/pdf".equals(type) || ".pdf".equals(type))) {
                    intent.setType("application/pdf");
                }
                fileChooser = callback;
                try {
                    startActivityForResult(intent, OPEN_FILE);
                } catch (ActivityNotFoundException error) {
                    fileChooser = null;
                    callback.onReceiveValue(null);
                }
                return true;
            }
        });
        WebViewCompat.addWebMessageListener(webView, "OfflixAndroid", Collections.singleton(ORIGIN),
            (view, message, origin, mainFrame, reply) -> {
                if (!mainFrame || !isWorkspace(origin)) return;
                try {
                    JSONObject request = new JSONObject(message.getData());
                    if ("edited".equals(request.optString("op"))) {
                        edited = request.optBoolean("value");
                    } else if ("external".equals(request.optString("op"))) {
                        Uri uri = Uri.parse(request.getString("url"));
                        if ("https".equals(uri.getScheme())) openExternal(uri);
                    } else {
                        saver.receive(request, reply);
                    }
                } catch (JSONException ignored) {
                    // Ignore malformed messages from an outdated page.
                }
            });

        FrameLayout layout = new FrameLayout(this);
        layout.setBackgroundColor(0xfff5f3eb);
        layout.addView(webView, new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));
        if (Build.VERSION.SDK_INT >= 30) {
            getWindow().setDecorFitsSystemWindows(false);
            layout.setOnApplyWindowInsetsListener((view, insets) -> {
                android.graphics.Insets bars = insets.getInsets(WindowInsets.Type.systemBars() | WindowInsets.Type.displayCutout());
                int bottom = Math.max(bars.bottom, insets.getInsets(WindowInsets.Type.ime()).bottom);
                view.setPadding(bars.left, bars.top, bars.right, bottom);
                return WindowInsets.CONSUMED;
            });
        }
        getWindow().getDecorView().setSystemUiVisibility(View.SYSTEM_UI_FLAG_LIGHT_STATUS_BAR | View.SYSTEM_UI_FLAG_LIGHT_NAVIGATION_BAR);
        getWindow().setStatusBarColor(0xfff5f3eb);
        getWindow().setNavigationBarColor(0xfff5f3eb);
        setContentView(layout);
        webView.loadUrl(ORIGIN + "/index.html");
    }

    private WebResourceResponse readAsset(String path) {
        if (path.isEmpty()) path = "index.html";
        if (path.contains("..") || path.contains("\\")) return missingAsset();
        String mime = URLConnection.guessContentTypeFromName(path);
        if (path.endsWith(".js") || path.endsWith(".mjs")) mime = "text/javascript";
        if (path.endsWith(".wasm")) mime = "application/wasm";
        if (mime == null) mime = "application/octet-stream";
        Map<String, String> headers = new HashMap<>();
        headers.put("X-Content-Type-Options", "nosniff");
        try {
            return new WebResourceResponse(mime, null, 200, "OK", headers, getAssets().open(path));
        } catch (IOException missing) {
            return missingAsset();
        }
    }

    private static WebResourceResponse missingAsset() {
        return new WebResourceResponse("text/plain", "UTF-8", 404, "Not Found", Collections.emptyMap(), null);
    }

    private static boolean isWorkspace(Uri uri) {
        return "https".equals(uri.getScheme()) && "appassets.androidplatform.net".equals(uri.getHost())
            && (uri.getPort() == -1 || uri.getPort() == 443);
    }

    private void openExternal(Uri uri) {
        try {
            startActivity(new Intent(Intent.ACTION_VIEW, uri).addCategory(Intent.CATEGORY_BROWSABLE));
        } catch (ActivityNotFoundException ignored) {
            // No browser is available.
        }
    }

    @Override
    protected void onActivityResult(int request, int result, Intent data) {
        super.onActivityResult(request, result, data);
        if (request == OPEN_FILE && fileChooser != null) {
            ValueCallback<Uri[]> callback = fileChooser;
            fileChooser = null;
            callback.onReceiveValue(WebChromeClient.FileChooserParams.parseResult(result, data));
        } else if (request == FileSaver.SAVE_FILE && saver != null) {
            saver.picked(result == RESULT_OK && data != null ? data.getData() : null);
        }
    }

    @Override
    public void onBackPressed() {
        if (!edited) {
            moveTaskToBack(true);
            return;
        }
        new AlertDialog.Builder(this)
            .setMessage("There are unsaved edits. Return to the workspace to save them.")
            .setPositiveButton("Keep editing", null)
            .setNegativeButton("Minimize", (dialog, which) -> moveTaskToBack(true))
            .show();
    }

    @Override
    protected void onDestroy() {
        if (fileChooser != null) fileChooser.onReceiveValue(null);
        if (saver != null) saver.close();
        if (webView != null) webView.destroy();
        super.onDestroy();
    }
}

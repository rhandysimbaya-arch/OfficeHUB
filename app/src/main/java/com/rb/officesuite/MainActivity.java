package com.rb.officesuite;

import android.app.Activity;
import android.content.ContentValues;
import android.content.Intent;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.provider.MediaStore;
import android.util.Base64;
import android.webkit.*;
import android.widget.Toast;

import java.io.File;
import java.io.FileOutputStream;
import java.io.OutputStream;

public class MainActivity extends Activity {
    private WebView web;
    private ValueCallback<Uri[]> filePathCallback;
    private static final int REQ_FILE = 1001;

    @Override
    protected void onCreate(Bundle b) {
        super.onCreate(b);
        web = new WebView(this);
        setContentView(web);
        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setAllowFileAccess(true);
        s.setAllowFileAccessFromFileURLs(true);
        s.setAllowUniversalAccessFromFileURLs(true);
        s.setBuiltInZoomControls(false);
        web.addJavascriptInterface(new Bridge(), "Android");
        web.setWebViewClient(new WebViewClient());
        web.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onShowFileChooser(WebView w, ValueCallback<Uri[]> cb, FileChooserParams p) {
                if (filePathCallback != null) filePathCallback.onReceiveValue(null);
                filePathCallback = cb;
                Intent i = new Intent(Intent.ACTION_GET_CONTENT);
                i.addCategory(Intent.CATEGORY_OPENABLE);
                i.setType("*/*");
                try { startActivityForResult(Intent.createChooser(i, "Open file"), REQ_FILE); }
                catch (Exception e) { filePathCallback = null; return false; }
                return true;
            }
            @Override
            public boolean onJsAlert(WebView v, String url, String msg, final JsResult r) {
                new android.app.AlertDialog.Builder(MainActivity.this).setTitle("Office HUB").setMessage(msg)
                    .setPositiveButton("OK", (d, w) -> r.confirm()).setOnCancelListener(d -> r.confirm()).show();
                return true;
            }
            @Override
            public boolean onJsConfirm(WebView v, String url, String msg, final JsResult r) {
                new android.app.AlertDialog.Builder(MainActivity.this).setTitle("Office HUB").setMessage(msg)
                    .setPositiveButton("OK", (d, w) -> r.confirm()).setNegativeButton("Cancel", (d, w) -> r.cancel())
                    .setOnCancelListener(d -> r.cancel()).show();
                return true;
            }
            @Override
            public boolean onJsPrompt(WebView v, String url, String msg, String def, final JsPromptResult r) {
                final android.widget.EditText et = new android.widget.EditText(MainActivity.this);
                et.setText(def == null ? "" : def);
                new android.app.AlertDialog.Builder(MainActivity.this).setTitle("Office HUB").setMessage(msg).setView(et)
                    .setPositiveButton("OK", (d, w) -> r.confirm(et.getText().toString()))
                    .setNegativeButton("Cancel", (d, w) -> r.cancel()).setOnCancelListener(d -> r.cancel()).show();
                return true;
            }
        });
        if (!handleIntent(getIntent())) web.loadUrl("file:///android_asset/index.html");
    }

    @Override
    protected void onNewIntent(Intent in) {
        super.onNewIntent(in);
        setIntent(in);
        handleIntent(in);
    }

    /** "Open with Office HUB": copy the file to cache and open it in the matching module. Returns true if a file was opened. */
    private boolean handleIntent(Intent in) {
        if (in == null) return false;
        String a = in.getAction();
        Uri u = null;
        if (Intent.ACTION_VIEW.equals(a) || Intent.ACTION_EDIT.equals(a)) u = in.getData();
        else if (Intent.ACTION_SEND.equals(a)) u = (Uri) in.getParcelableExtra(Intent.EXTRA_STREAM);
        if (u == null) return false;
        try {
            String name = null;
            if ("content".equals(u.getScheme())) {
                try (android.database.Cursor c = getContentResolver().query(u, new String[]{android.provider.OpenableColumns.DISPLAY_NAME}, null, null, null)) {
                    if (c != null && c.moveToFirst()) name = c.getString(0);
                }
            }
            if (name == null) name = u.getLastPathSegment() == null ? "file" : u.getLastPathSegment();
            name = name.replaceAll("[\\\\/:*?\"<>|]", "_");
            String low = name.toLowerCase(), mime = String.valueOf(getContentResolver().getType(u));
            if (!low.matches(".*\\.(docx|xlsx|xls|pptx|csv|pdf)$")) { // name has no usable extension: infer from mime type
                if (mime.contains("wordprocessingml")) name += ".docx";
                else if (mime.contains("spreadsheetml")) name += ".xlsx";
                else if (mime.contains("ms-excel")) name += ".xls";
                else if (mime.contains("presentationml")) name += ".pptx";
                else if (mime.contains("csv")) name += ".csv";
                else if (mime.contains("pdf")) name += ".pdf";
                low = name.toLowerCase();
            }
            String page, fn;
            if (low.endsWith(".docx")) { page = "word.html"; fn = "openDoc"; }
            else if (low.endsWith(".xlsx") || low.endsWith(".xls") || low.endsWith(".csv")) { page = "sheet.html"; fn = "openFile"; }
            else if (low.endsWith(".pptx")) { page = "slides.html"; fn = "openPptx"; }
            else if (low.endsWith(".pdf")) { page = "reader.html"; fn = "openPdf"; }
            else { toast("Office HUB can't open this file type: " + name); return false; }
            File[] olds = getCacheDir().listFiles();
            if (olds != null) for (File old : olds) if (old.getName().startsWith("open_")) old.delete();
            File f = new File(getCacheDir(), "open_" + System.nanoTime() + "_" + name);
            try (java.io.InputStream is = getContentResolver().openInputStream(u); FileOutputStream os = new FileOutputStream(f)) {
                byte[] buf = new byte[65536]; int n;
                while ((n = is.read(buf)) > 0) os.write(buf, 0, n);
            }
            web.loadUrl("file:///android_asset/" + page + "?open=" + Uri.encode("file://" + f.getAbsolutePath()) + "&name=" + Uri.encode(name) + "&fn=" + fn);
            return true;
        } catch (Exception e) { toast("Could not open file: " + e.getMessage()); return false; }
    }

    private void toast(String m) { Toast.makeText(this, m, Toast.LENGTH_LONG).show(); }

    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        if (req == REQ_FILE && filePathCallback != null) {
            Uri[] r = null;
            if (res == RESULT_OK && data != null && data.getData() != null) r = new Uri[]{data.getData()};
            filePathCallback.onReceiveValue(r);
            filePathCallback = null;
        }
        super.onActivityResult(req, res, data);
    }

    @Override
    public void onBackPressed() {
        // Module pages: let the page close its own dialogs first, otherwise go to the main menu.
        // Main menu: ask whether to close the app.
        web.evaluateJavascript("(function(){if(window.__back){window.__back();return 'page';}return 'none';})()", v -> {
            if ("\"page\"".equals(v)) return;
            String url = web.getUrl();
            if (url != null && url.contains("index.html")) {
                new android.app.AlertDialog.Builder(MainActivity.this).setTitle("Office HUB")
                    .setMessage("Close the app?")
                    .setPositiveButton("Close", (d, w) -> finish())
                    .setNegativeButton("Stay", null).show();
            } else {
                web.loadUrl("file:///android_asset/index.html");
            }
        });
    }

    class Bridge {
        @JavascriptInterface
        public void saveFile(String name, String base64, String mime) {
            try {
                byte[] bytes = Base64.decode(base64, Base64.DEFAULT);
                if (Build.VERSION.SDK_INT >= 29) {
                    ContentValues v = new ContentValues();
                    v.put(MediaStore.Downloads.DISPLAY_NAME, name);
                    v.put(MediaStore.Downloads.MIME_TYPE, mime);
                    v.put(MediaStore.Downloads.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/OfficeHUB");
                    Uri u = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, v);
                    OutputStream o = getContentResolver().openOutputStream(u);
                    o.write(bytes); o.close();
                } else {
                    File d = new File(Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS), "OfficeHUB");
                    d.mkdirs();
                    FileOutputStream o = new FileOutputStream(new File(d, name));
                    o.write(bytes); o.close();
                }
                toast("Saved to Downloads/OfficeHUB/" + name);
            } catch (Exception e) { toast("Save failed: " + e.getMessage()); }
        }
        void toast(String m) { runOnUiThread(() -> Toast.makeText(MainActivity.this, m, Toast.LENGTH_LONG).show()); }
    }
}

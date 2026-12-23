package fr.airvault.stockparc;

import android.app.Activity;
import android.app.AlertDialog;
import android.app.DownloadManager;
import android.content.ActivityNotFoundException;
import android.content.BroadcastReceiver;
import android.content.Context;
import android.content.Intent;
import android.content.IntentFilter;
import android.content.SharedPreferences;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.text.InputType;
import android.text.TextUtils;
import android.webkit.ConsoleMessage;
import android.webkit.JavascriptInterface;
import android.webkit.URLUtil;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceError;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.EditText;
import android.widget.LinearLayout;
import android.widget.Toast;

/**
 * Stock Airvault : coque Android autour de l'interface mobile servie par l'application PC
 * (http://adresse-du-pc:8765/m/). La base de données reste sur le PC.
 */
public class MainActivity extends Activity {
    private static final int REQ_FILE = 11;

    private WebView web;
    private SharedPreferences prefs;
    private ValueCallback<Uri[]> filePicker;
    private long pendingDownload = -1;
    private int consoleToasts = 0;
    private BroadcastReceiver downloadDone;

    @Override
    protected void onCreate(Bundle state) {
        super.onCreate(state);
        getWindow().setStatusBarColor(0xFF2F6FED);
        prefs = getSharedPreferences("cfg", MODE_PRIVATE);

        web = new WebView(this);
        web.setBackgroundColor(0xFFF2F4F9);
        setContentView(web);

        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setAllowFileAccess(false);
        s.setAllowContentAccess(true);
        web.addJavascriptInterface(new Bridge(), "Android");

        web.setWebViewClient(new WebViewClient() {
            @Override
            public boolean shouldOverrideUrlLoading(WebView v, WebResourceRequest r) {
                Uri u = r.getUrl();
                String scheme = u.getScheme();
                if ("about".equals(scheme) || "data".equals(scheme)) return false;
                String host = Uri.parse("http://" + address()).getAuthority();
                if (host != null && host.equals(u.getAuthority())) return false;  // reste dans l'application
                try { startActivity(new Intent(Intent.ACTION_VIEW, u)); } catch (ActivityNotFoundException ignored) { }
                return true;
            }

            @Override
            public void onReceivedError(WebView v, WebResourceRequest r, WebResourceError e) {
                if (r.isForMainFrame()) showError(e.getErrorCode() + " : " + e.getDescription());
            }

            @Override
            public void onReceivedHttpError(WebView v, WebResourceRequest r, WebResourceResponse resp) {
                if (r.isForMainFrame() && resp.getStatusCode() >= 400) showError("réponse HTTP " + resp.getStatusCode());
            }
        });

        web.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onConsoleMessage(ConsoleMessage m) {  // erreurs de script (ex. WebView trop ancien) : on les affiche pour le diagnostic
                if (m.messageLevel() == ConsoleMessage.MessageLevel.ERROR && !m.message().contains("Failed to load resource") && consoleToasts++ < 3)
                    Toast.makeText(MainActivity.this, "Erreur de page : " + m.message(), Toast.LENGTH_LONG).show();
                return false;
            }

            @Override
            public boolean onShowFileChooser(WebView w, ValueCallback<Uri[]> cb, FileChooserParams p) {
                if (filePicker != null) filePicker.onReceiveValue(null);
                filePicker = cb;
                try {
                    startActivityForResult(p.createIntent(), REQ_FILE);
                } catch (Exception e) {
                    filePicker = null;
                    return false;
                }
                return true;
            }
        });

        // PDF / documents de l'atelier : téléchargement puis ouverture avec le lecteur du téléphone
        web.setDownloadListener((url, userAgent, contentDisposition, mimetype, contentLength) -> {
            try {
                String name = URLUtil.guessFileName(url, contentDisposition, mimetype);
                DownloadManager.Request r = new DownloadManager.Request(Uri.parse(url));
                r.setTitle(name);
                r.setMimeType(mimetype);
                r.setNotificationVisibility(DownloadManager.Request.VISIBILITY_VISIBLE_NOTIFY_COMPLETED);
                r.setDestinationInExternalFilesDir(this, Environment.DIRECTORY_DOWNLOADS, name);
                DownloadManager dm = (DownloadManager) getSystemService(DOWNLOAD_SERVICE);
                pendingDownload = dm.enqueue(r);
                Toast.makeText(this, "Téléchargement du document…", Toast.LENGTH_SHORT).show();
            } catch (Exception e) {
                Toast.makeText(this, "Téléchargement impossible : " + e.getMessage(), Toast.LENGTH_LONG).show();
            }
        });
        downloadDone = new BroadcastReceiver() {
            @Override
            public void onReceive(Context c, Intent i) {
                long id = i.getLongExtra(DownloadManager.EXTRA_DOWNLOAD_ID, -1);
                if (id != pendingDownload) return;
                DownloadManager dm = (DownloadManager) getSystemService(DOWNLOAD_SERVICE);
                Uri uri = dm.getUriForDownloadedFile(id);
                if (uri == null) {
                    Toast.makeText(MainActivity.this, "Échec du téléchargement.", Toast.LENGTH_LONG).show();
                    return;
                }
                Intent view = new Intent(Intent.ACTION_VIEW);
                view.setDataAndType(uri, dm.getMimeTypeForDownloadedFile(id));
                view.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_ACTIVITY_NEW_TASK);
                try {
                    startActivity(view);
                } catch (ActivityNotFoundException e) {
                    Toast.makeText(MainActivity.this, "Document téléchargé (notification). Aucune application pour l’ouvrir.", Toast.LENGTH_LONG).show();
                }
            }
        };
        IntentFilter f = new IntentFilter(DownloadManager.ACTION_DOWNLOAD_COMPLETE);
        if (Build.VERSION.SDK_INT >= 33) registerReceiver(downloadDone, f, Context.RECEIVER_EXPORTED);
        else registerReceiver(downloadDone, f);

        if (configured()) load();
        else showSettings();
    }

    @Override
    protected void onDestroy() {
        try { unregisterReceiver(downloadDone); } catch (Exception ignored) { }
        super.onDestroy();
    }

    @Override
    public void onBackPressed() {
        if (web.canGoBack()) web.goBack();
        else super.onBackPressed();
    }

    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        if (req == REQ_FILE && filePicker != null) {
            filePicker.onReceiveValue(WebChromeClient.FileChooserParams.parseResult(res, data));
            filePicker = null;
        } else {
            super.onActivityResult(req, res, data);
        }
    }

    // ----- connexion au PC -----
    private boolean configured() {
        return !address().isEmpty() && !prefs.getString("code", "").isEmpty();
    }

    /** Adresse saisie normalisée : sans http://, avec le port 8765 par défaut. */
    private String address() {
        String a = prefs.getString("addr", "").trim();
        a = a.replaceFirst("^https?://", "");
        int slash = a.indexOf('/');
        if (slash >= 0) a = a.substring(0, slash);
        if (!a.isEmpty() && !a.contains(":")) a += ":8765";
        return a;
    }

    private void load() {
        web.loadUrl(pageUrl());
    }

    private void showSettings() {
        int p = (int) (20 * getResources().getDisplayMetrics().density);
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        box.setPadding(p, p / 2, p, 0);
        final EditText addr = new EditText(this);
        addr.setHint("Adresse du PC, ex. 192.168.1.20:8765");
        addr.setSingleLine(true);
        addr.setInputType(InputType.TYPE_CLASS_TEXT | InputType.TYPE_TEXT_VARIATION_URI);
        addr.setText(prefs.getString("addr", ""));
        final EditText code = new EditText(this);
        code.setHint("Code d’accès (6 chiffres)");
        code.setSingleLine(true);
        code.setInputType(InputType.TYPE_CLASS_NUMBER);
        code.setText(prefs.getString("code", ""));
        box.addView(addr);
        box.addView(code);

        AlertDialog.Builder b = new AlertDialog.Builder(this)
                .setTitle("Connexion au PC")
                .setMessage("Ces deux informations sont affichées dans l’application PC, onglet « Paramètres ».")
                .setView(box)
                .setCancelable(configured())
                .setPositiveButton("Enregistrer", (d, w) -> {
                    prefs.edit().putString("addr", addr.getText().toString().trim())
                            .putString("code", code.getText().toString().trim()).apply();
                    if (configured()) load();
                    else showSettings();
                });
        if (configured()) b.setNegativeButton("Annuler", null);
        b.show();
    }

    private String webViewVersion() {
        if (Build.VERSION.SDK_INT >= 26) {
            android.content.pm.PackageInfo pi = WebView.getCurrentWebViewPackage();
            if (pi != null) return pi.packageName + " " + pi.versionName;
        }
        return "inconnue";
    }

    private String pageUrl() {
        return "http://" + address() + "/m/?t=" + Uri.encode(prefs.getString("code", "").trim());
    }

    private void showError(String detail) {
        String btn = "font-size:16px;padding:12px 18px;border-radius:10px;margin:4px 4px 4px 0;";
        String html = "<html><head><meta name='viewport' content='width=device-width,initial-scale=1'></head>"
                + "<body style='font-family:sans-serif;padding:24px;background:#f2f4f9;color:#1d2433'>"
                + "<h2 style='color:#2F6FED'>PC injoignable</h2>"
                + "<p>Impossible de joindre <b>" + TextUtils.htmlEncode(address()) + "</b>.</p>"
                + "<p style='background:#fff;border-radius:8px;padding:10px;font-family:monospace;font-size:13px'>Erreur : " + TextUtils.htmlEncode(detail)
                + "<br>WebView : " + TextUtils.htmlEncode(webViewVersion()) + "<br>Android " + Build.VERSION.RELEASE + "</p>"
                + "<ul><li>L’application PC est-elle lancée ?</li>"
                + "<li>Le téléphone est-il sur le même Wi-Fi que le PC ?</li>"
                + "<li>Avec Tailscale : connecté sur le téléphone ET sur le PC ? Utilisez l’adresse 100.x.x.x du PC (pas son nom).</li>"
                + "<li>Le pare-feu Windows autorise-t-il le port (menu Paramètres &gt; Autoriser le pare-feu) ?</li></ul>"
                + "<p><button style='" + btn + "border:0;background:#2F6FED;color:#fff' onclick='Android.retry()'>Réessayer</button> "
                + "<button style='" + btn + "border:1px solid #2F6FED;background:#fff;color:#2F6FED' onclick='Android.openSettings()'>Changer l’adresse</button> "
                + "<button style='" + btn + "border:1px solid #2F6FED;background:#fff;color:#2F6FED' onclick='Android.openBrowser()'>Ouvrir dans le navigateur</button></p>"
                + "</body></html>";
        web.loadDataWithBaseURL("about:blank", html, "text/html", "utf-8", null);
    }

    /** Fonctions appelables depuis la page web (window.Android.*). */
    private class Bridge {
        @JavascriptInterface
        public void openSettings() { runOnUiThread(MainActivity.this::showSettings); }

        @JavascriptInterface
        public void retry() { runOnUiThread(MainActivity.this::load); }

        @JavascriptInterface
        public void openBrowser() {
            runOnUiThread(() -> {
                try { startActivity(new Intent(Intent.ACTION_VIEW, Uri.parse(pageUrl()))); }
                catch (ActivityNotFoundException ignored) { }
            });
        }
    }
}

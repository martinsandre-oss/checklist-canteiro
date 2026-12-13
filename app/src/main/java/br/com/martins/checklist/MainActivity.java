package br.com.martins.checklist;

import android.Manifest;
import android.app.Activity;
import android.content.ActivityNotFoundException;
import android.content.ClipData;
import android.content.ContentResolver;
import android.content.ContentValues;
import android.content.Intent;
import android.content.SharedPreferences;
import android.content.pm.PackageManager;
import android.database.Cursor;
import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.graphics.Matrix;
import android.media.ExifInterface;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.provider.MediaStore;
import android.util.Base64;
import android.webkit.JavascriptInterface;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.Toast;

import org.json.JSONArray;
import org.json.JSONObject;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Set;
import java.util.UUID;

public class MainActivity extends Activity {

    static final String TS_PKG = "com.jeyluta.timestampcamerafree";
    static final String HOST = "app.local";
    static final int REQ_GALLERY = 11;
    static final int REQ_PERM = 12;
    static final int REQ_PDF = 13;
    static final long PENDING_MAX_MS = 30L * 60L * 1000L;

    WebView web;
    SharedPreferences prefs;
    boolean pageReady = false;
    String permThenItem = null;
    String galleryItem = null;
    String pendingPdf = null;

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        prefs = getSharedPreferences("checklist", MODE_PRIVATE);
        galleryItem = prefs.getString("galleryItem", null);
        web = new WebView(this);
        WebSettings ws = web.getSettings();
        ws.setJavaScriptEnabled(true);
        ws.setDomStorageEnabled(true);
        ws.setAllowFileAccess(false);
        ws.setAllowContentAccess(false);
        web.addJavascriptInterface(new Bridge(), "Android");
        web.setWebViewClient(new WebViewClient() {
            @Override
            public WebResourceResponse shouldInterceptRequest(WebView view, WebResourceRequest req) {
                Uri u = req.getUrl();
                if (!HOST.equals(u.getHost())) return null;
                String p = u.getPath();
                if (p == null || p.equals("/") || p.isEmpty()) p = "/index.html";
                try {
                    if (p.startsWith("/fva/")) {
                        File f = new File(fvaDir(), new File(p).getName());
                        if (!f.exists()) return notFound();
                        return new WebResourceResponse("application/pdf", null, new FileInputStream(f));
                    }
                    if (p.startsWith("/photos/")) {
                        File f = new File(photoDir(), new File(p).getName());
                        if (!f.exists()) return notFound();
                        return new WebResourceResponse("image/jpeg", null, new FileInputStream(f));
                    }
                    String a = p.substring(1);
                    return new WebResourceResponse(mime(a), "utf-8", getAssets().open(a));
                } catch (IOException e) {
                    return notFound();
                }
            }

            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest req) {
                return !HOST.equals(req.getUrl().getHost());
            }
        });
        setContentView(web);
        web.loadUrl("https://" + HOST + "/index.html");
        handleIntent(getIntent());
    }

    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        setIntent(intent);
        handleIntent(intent);
    }

    File fvaDir() {
        File d = new File(getCacheDir(), "fva");
        if (!d.exists()) d.mkdirs();
        return d;
    }

    /* PDF recebido pelo "Compartilhar" ou "Abrir com" */
    void handleIntent(Intent in) {
        if (in == null) return;
        Uri u = null;
        String a = in.getAction();
        if (Intent.ACTION_SEND.equals(a)) u = in.getParcelableExtra(Intent.EXTRA_STREAM);
        else if (Intent.ACTION_VIEW.equals(a)) u = in.getData();
        if (u == null) return;
        in.setAction(Intent.ACTION_MAIN);
        final Uri fu = u;
        new Thread(() -> receivePdf(fu)).start();
    }

    void receivePdf(Uri u) {
        try {
            File[] old = fvaDir().listFiles();
            if (old != null) for (File f : old) f.delete();
            String name = "fva-" + System.currentTimeMillis() + ".pdf";
            File out = new File(fvaDir(), name);
            try (InputStream is = getContentResolver().openInputStream(u); OutputStream os = new FileOutputStream(out)) {
                if (is == null) throw new IOException("arquivo vazio");
                byte[] b = new byte[65536];
                int n;
                while ((n = is.read(b)) > 0) os.write(b, 0, n);
            }
            pendingPdf = "fva/" + name;
            if (pageReady) deliverPdf();
        } catch (Exception e) {
            toast("Não foi possível abrir o PDF: " + e.getMessage());
        }
    }

    void deliverPdf() {
        if (pendingPdf == null) return;
        String p = pendingPdf;
        pendingPdf = null;
        js("window.onPdf && window.onPdf(" + JSONObject.quote(p) + ",'')");
    }

    WebResourceResponse notFound() {
        return new WebResourceResponse("text/plain", "utf-8", 404, "Not Found",
                new HashMap<String, String>(), new ByteArrayInputStream(new byte[0]));
    }

    static String mime(String a) {
        if (a.endsWith(".html")) return "text/html";
        if (a.endsWith(".js")) return "application/javascript";
        if (a.endsWith(".css")) return "text/css";
        if (a.endsWith(".png")) return "image/png";
        if (a.endsWith(".jpg")) return "image/jpeg";
        return "application/octet-stream";
    }

    File photoDir() {
        File d = new File(getFilesDir(), "photos");
        if (!d.exists()) d.mkdirs();
        return d;
    }

    @Override
    protected void onResume() {
        super.onResume();
        if (pageReady) scanPending(false);
    }

    @Override
    public void onBackPressed() {
        js("window.onBack && window.onBack()");
    }

    void js(final String code) {
        runOnUiThread(() -> web.evaluateJavascript(code, null));
    }

    void toast(final String m) {
        runOnUiThread(() -> Toast.makeText(this, m, Toast.LENGTH_LONG).show());
    }

    String permName() {
        return Build.VERSION.SDK_INT >= 33 ? Manifest.permission.READ_MEDIA_IMAGES
                : Manifest.permission.READ_EXTERNAL_STORAGE;
    }

    boolean hasPerm() {
        return checkSelfPermission(permName()) == PackageManager.PERMISSION_GRANTED;
    }

    // ---------- Timestamp Camera ----------
    void launchTimestamp(String item) {
        Intent i = getPackageManager().getLaunchIntentForPackage(TS_PKG);
        if (i == null) {
            toast("Timestamp Camera não encontrado. Abrindo a Play Store.");
            try {
                startActivity(new Intent(Intent.ACTION_VIEW, Uri.parse("market://details?id=" + TS_PKG)));
            } catch (ActivityNotFoundException e) {
                startActivity(new Intent(Intent.ACTION_VIEW,
                        Uri.parse("https://play.google.com/store/apps/details?id=" + TS_PKG)));
            }
            return;
        }
        long now = System.currentTimeMillis();
        prefs.edit().putString("pendingItem", item).putLong("pendingSince", now).apply();
        js("window.onPending && window.onPending(" + JSONObject.quote(item) + ")");
        startActivity(i);
    }

    void scanPending(boolean manual) {
        final String item = prefs.getString("pendingItem", null);
        if (item == null) {
            if (manual) toast("Nenhum item aguardando fotos.");
            return;
        }
        final long since = prefs.getLong("pendingSince", 0);
        if (System.currentTimeMillis() - since > PENDING_MAX_MS && !manual) {
            clearPending();
            return;
        }
        if (!hasPerm()) {
            if (manual) requestPermissions(new String[]{permName()}, REQ_PERM);
            return;
        }
        new Thread(() -> {
            JSONArray out = new JSONArray();
            Set<String> seen = new HashSet<>(prefs.getStringSet("imported", new HashSet<String>()));
            String[] proj = {MediaStore.Images.Media._ID, MediaStore.Images.Media.DATE_ADDED,
                    MediaStore.Images.Media.DATE_TAKEN, MediaStore.Images.Media.RELATIVE_PATH};
            String sel = MediaStore.Images.Media.DATE_ADDED + ">=?";
            String[] args = {String.valueOf(since / 1000L - 3)};
            try (Cursor c = getContentResolver().query(MediaStore.Images.Media.EXTERNAL_CONTENT_URI, proj, sel, args,
                    MediaStore.Images.Media.DATE_ADDED + " ASC")) {
                if (c != null) {
                    while (c.moveToNext()) {
                        long id = c.getLong(0);
                        String key = String.valueOf(id);
                        if (seen.contains(key)) continue;
                        String rel = c.isNull(3) ? "" : c.getString(3);
                        if (rel != null && rel.toLowerCase().contains("screenshot")) continue;
                        long taken = c.isNull(2) ? 0 : c.getLong(2);
                        if (taken <= 0) taken = c.getLong(1) * 1000L;
                        Uri u = Uri.withAppendedPath(MediaStore.Images.Media.EXTERNAL_CONTENT_URI, key);
                        String name = copyPhoto(u);
                        if (name != null) {
                            JSONObject o = new JSONObject();
                            o.put("f", name);
                            o.put("t", taken);
                            out.put(o);
                            seen.add(key);
                        }
                    }
                }
            } catch (Exception e) {
                toast("Erro ao buscar fotos: " + e.getMessage());
            }
            prefs.edit().putStringSet("imported", seen).apply();
            if (out.length() > 0) {
                js("window.onPhotos && window.onPhotos(" + JSONObject.quote(item) + "," + out.toString() + ")");
            } else if (manual) {
                toast("Nenhuma foto nova do Timestamp Camera ainda.");
            }
        }).start();
    }

    void clearPending() {
        prefs.edit().remove("pendingItem").remove("pendingSince").apply();
        js("window.onPending && window.onPending(null)");
    }

    // ---------- copia e reduz a foto para a pasta do app ----------
    String copyPhoto(Uri u) {
        ContentResolver cr = getContentResolver();
        try {
            byte[] raw;
            try (InputStream in = cr.openInputStream(u)) {
                if (in == null) return null;
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[65536];
                int n;
                while ((n = in.read(buf)) > 0) bo.write(buf, 0, n);
                raw = bo.toByteArray();
            }
            BitmapFactory.Options b = new BitmapFactory.Options();
            b.inJustDecodeBounds = true;
            BitmapFactory.decodeByteArray(raw, 0, raw.length, b);
            int max = Math.max(b.outWidth, b.outHeight);
            int sample = 1;
            while (max / (sample * 2) >= 2000) sample *= 2;
            BitmapFactory.Options o = new BitmapFactory.Options();
            o.inSampleSize = sample;
            Bitmap bm = BitmapFactory.decodeByteArray(raw, 0, raw.length, o);
            if (bm == null) return null;
            int rot = 0;
            try {
                ExifInterface ex = new ExifInterface(new ByteArrayInputStream(raw));
                int or = ex.getAttributeInt(ExifInterface.TAG_ORIENTATION, ExifInterface.ORIENTATION_NORMAL);
                if (or == ExifInterface.ORIENTATION_ROTATE_90) rot = 90;
                else if (or == ExifInterface.ORIENTATION_ROTATE_180) rot = 180;
                else if (or == ExifInterface.ORIENTATION_ROTATE_270) rot = 270;
            } catch (Exception ignored) {
            }
            int bigger = Math.max(bm.getWidth(), bm.getHeight());
            float k = bigger > 2000 ? 2000f / bigger : 1f;
            if (rot != 0 || k < 1f) {
                Matrix m = new Matrix();
                if (k < 1f) m.postScale(k, k);
                if (rot != 0) m.postRotate(rot);
                Bitmap r = Bitmap.createBitmap(bm, 0, 0, bm.getWidth(), bm.getHeight(), m, true);
                if (r != bm) bm.recycle();
                bm = r;
            }
            String name = UUID.randomUUID().toString().replace("-", "") + ".jpg";
            try (FileOutputStream fo = new FileOutputStream(new File(photoDir(), name))) {
                bm.compress(Bitmap.CompressFormat.JPEG, 88, fo);
            }
            bm.recycle();
            return name;
        } catch (Exception e) {
            return null;
        }
    }

    // ---------- galeria ----------
    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        super.onActivityResult(req, res, data);
        if (req == REQ_PDF) {
            if (res == RESULT_OK && data != null && data.getData() != null) {
                final Uri pu = data.getData();
                new Thread(() -> receivePdf(pu)).start();
            }
            return;
        }
        if (req != REQ_GALLERY || res != RESULT_OK || data == null) return;
        final String item = galleryItem != null ? galleryItem : prefs.getString("galleryItem", null);
        if (item == null) return;
        final List<Uri> uris = new ArrayList<>();
        ClipData cd = data.getClipData();
        if (cd != null) {
            for (int i = 0; i < cd.getItemCount(); i++) uris.add(cd.getItemAt(i).getUri());
        } else if (data.getData() != null) {
            uris.add(data.getData());
        }
        new Thread(() -> {
            JSONArray out = new JSONArray();
            for (Uri u : uris) {
                long t = takenTime(u);
                String name = copyPhoto(u);
                if (name == null) continue;
                try {
                    JSONObject o = new JSONObject();
                    o.put("f", name);
                    o.put("t", t);
                    out.put(o);
                } catch (Exception ignored) {
                }
            }
            if (out.length() > 0) js("window.onPhotos && window.onPhotos(" + JSONObject.quote(item) + "," + out.toString() + ")");
        }).start();
    }

    long takenTime(Uri u) {
        try (Cursor c = getContentResolver().query(u, new String[]{MediaStore.Images.Media.DATE_TAKEN}, null, null, null)) {
            if (c != null && c.moveToFirst() && !c.isNull(0)) {
                long t = c.getLong(0);
                if (t > 0) return t;
            }
        } catch (Exception ignored) {
        }
        return System.currentTimeMillis();
    }

    @Override
    public void onRequestPermissionsResult(int req, String[] perms, int[] results) {
        super.onRequestPermissionsResult(req, perms, results);
        if (req != REQ_PERM) return;
        boolean ok = results.length > 0 && results[0] == PackageManager.PERMISSION_GRANTED;
        if (!ok) {
            toast("Sem acesso às fotos, o app não consegue puxar as imagens do Timestamp Camera. Libere em Configurações > Apps > Checklist Ambiental > Permissões > Fotos.");
        }
        if (permThenItem != null) {
            String it = permThenItem;
            permThenItem = null;
            if (ok) launchTimestamp(it);
        } else if (ok) {
            scanPending(true);
        }
    }

    // ---------- relatório ----------
    void saveReport(String name, String b64) {
        try {
            byte[] bytes = Base64.decode(b64, Base64.DEFAULT);
            ContentValues v = new ContentValues();
            v.put(MediaStore.Downloads.DISPLAY_NAME, name);
            v.put(MediaStore.Downloads.MIME_TYPE,
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
            v.put(MediaStore.Downloads.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/Checklist Ambiental");
            Uri uri = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, v);
            if (uri == null) throw new IOException("sem acesso a Downloads");
            try (OutputStream os = getContentResolver().openOutputStream(uri)) {
                if (os == null) throw new IOException("sem acesso a Downloads");
                os.write(bytes);
            }
            final Uri fu = uri;
            runOnUiThread(() -> {
                Toast.makeText(this, "Relatório salvo em Downloads/Checklist Ambiental", Toast.LENGTH_LONG).show();
                Intent view = new Intent(Intent.ACTION_VIEW);
                view.setDataAndType(fu, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
                view.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                Intent send = new Intent(Intent.ACTION_SEND);
                send.setType("application/vnd.openxmlformats-officedocument.wordprocessingml.document");
                send.putExtra(Intent.EXTRA_STREAM, fu);
                send.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                Intent chooser = Intent.createChooser(send, "Enviar relatório");
                chooser.putExtra(Intent.EXTRA_INITIAL_INTENTS, new Intent[]{view});
                try {
                    startActivity(chooser);
                } catch (Exception ignored) {
                }
            });
        } catch (Exception e) {
            toast("Não foi possível salvar o relatório: " + e.getMessage());
        }
    }

    // ---------- ponte com a tela ----------
    class Bridge {
        @JavascriptInterface
        public String loadState() {
            File f = new File(getFilesDir(), "state.json");
            if (!f.exists()) return "";
            try (FileInputStream in = new FileInputStream(f)) {
                byte[] b = new byte[(int) f.length()];
                int off = 0, n;
                while (off < b.length && (n = in.read(b, off, b.length - off)) > 0) off += n;
                return new String(b, 0, off, StandardCharsets.UTF_8);
            } catch (IOException e) {
                return "";
            }
        }

        @JavascriptInterface
        public boolean saveState(String json) {
            File tmp = new File(getFilesDir(), "state.json.tmp");
            File f = new File(getFilesDir(), "state.json");
            try (FileOutputStream o = new FileOutputStream(tmp)) {
                o.write(json.getBytes(StandardCharsets.UTF_8));
                o.getFD().sync();
            } catch (IOException e) {
                return false;
            }
            return tmp.renameTo(f);
        }

        @JavascriptInterface
        public void ready() {
            pageReady = true;
            String it = prefs.getString("pendingItem", null);
            if (it != null) js("window.onPending && window.onPending(" + JSONObject.quote(it) + ")");
            runOnUiThread(() -> scanPending(false));
            deliverPdf();
        }

        @JavascriptInterface
        public void pickPdf() {
            runOnUiThread(() -> {
                Intent i = new Intent(Intent.ACTION_GET_CONTENT);
                i.setType("application/pdf");
                i.addCategory(Intent.CATEGORY_OPENABLE);
                try {
                    startActivityForResult(Intent.createChooser(i, "Escolher a FVA (PDF)"), REQ_PDF);
                } catch (Exception e) {
                    toast("Não foi possível abrir o seletor de arquivos.");
                }
            });
        }

        @JavascriptInterface
        public boolean hasTimestamp() {
            return getPackageManager().getLaunchIntentForPackage(TS_PKG) != null;
        }

        @JavascriptInterface
        public void openTimestamp(final String item) {
            runOnUiThread(() -> {
                if (!hasPerm()) {
                    permThenItem = item;
                    requestPermissions(new String[]{permName()}, REQ_PERM);
                } else {
                    launchTimestamp(item);
                }
            });
        }

        @JavascriptInterface
        public void scanNow() {
            runOnUiThread(() -> scanPending(true));
        }

        @JavascriptInterface
        public void finishPending() {
            runOnUiThread(MainActivity.this::clearPending);
        }

        @JavascriptInterface
        public void pickGallery(final String item) {
            runOnUiThread(() -> {
                galleryItem = item;
                prefs.edit().putString("galleryItem", item).apply();
                Intent i = new Intent(Intent.ACTION_GET_CONTENT);
                i.setType("image/*");
                i.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true);
                i.addCategory(Intent.CATEGORY_OPENABLE);
                try {
                    startActivityForResult(Intent.createChooser(i, "Escolher fotos"), REQ_GALLERY);
                } catch (Exception e) {
                    toast("Não foi possível abrir a galeria.");
                }
            });
        }

        @JavascriptInterface
        public void deletePhoto(String name) {
            File f = new File(photoDir(), new File(name).getName());
            if (f.exists()) f.delete();
        }

        @JavascriptInterface
        public void saveReport(String name, String b64) {
            MainActivity.this.saveReport(name, b64);
        }

        @JavascriptInterface
        public void toast(String m) {
            MainActivity.this.toast(m);
        }

        @JavascriptInterface
        public void exitApp() {
            runOnUiThread(MainActivity.this::finish);
        }
    }
}

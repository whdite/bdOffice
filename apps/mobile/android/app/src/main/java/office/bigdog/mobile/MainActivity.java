package office.bigdog.mobile;

import android.app.Activity;
import android.app.NotificationChannel;
import android.app.NotificationManager;
import android.app.Notification;
import android.app.PendingIntent;
import android.content.Context;
import android.content.Intent;
import android.os.Bundle;
import android.os.Build;
import android.os.ParcelFileDescriptor;
import android.content.pm.PackageManager;
import android.graphics.Bitmap;
import android.graphics.Color;
import android.graphics.pdf.PdfRenderer;
import android.webkit.*;
import android.net.Uri;
import android.util.Base64;
import android.security.keystore.KeyGenParameterSpec;
import android.security.keystore.KeyProperties;
import java.io.*;
import java.security.*;
import java.security.spec.ECGenParameterSpec;
import javax.crypto.*;
import javax.crypto.spec.GCMParameterSpec;
import org.json.*;

/** Hosts the locally bundled uni-app UI. Native bridges are exposed only to the app's asset origin. */
public class MainActivity extends Activity {
    private WebView web;
    private NativeRtc rtc;
    private NativeNetwork network;
    private NativeQr qr;
    private static final int PICK_OFFICE = 7114, SAVE_OFFICE = 7115;
    private ValueCallback<Uri[]> filePicker;
    private byte[] savingFile;
    private MobileDownload download;
    private volatile File savingPath;
    private android.net.ConnectivityManager.NetworkCallback networkWatch;

    private void watchNetwork() {
        // Android may leave a frozen socket looking connected after a default-route change.
        networkWatch = new android.net.ConnectivityManager.NetworkCallback() {
            private void signal() {
                runOnUiThread(() -> {
                    if (!isDestroyed() && web != null)
                        web.evaluateJavascript("window.dispatchEvent(new Event('bigdog-network-change'))", null);
                });
            }
            @Override public void onAvailable(android.net.Network network) { signal(); }
            @Override public void onLost(android.net.Network network) { signal(); }
        };
        try {
            getSystemService(android.net.ConnectivityManager.class).registerDefaultNetworkCallback(networkWatch);
        } catch (RuntimeException unavailable) { networkWatch = null; }
    }
    private static final String ORIGIN = "https://appassets.androidplatform.net";
    private static final String IDENTITY = "bigdog.mobile.identity.v1";
    private static final String VAULT = "bigdog.mobile.vault.v1";
    @Override public void onCreate(Bundle saved) {
        super.onCreate(saved);
        rememberNotice(getIntent());
        web = new WebView(this); setContentView(web);
        web.setOnApplyWindowInsetsListener((view,insets)->{
            if(Build.VERSION.SDK_INT>=30){android.graphics.Insets bars=insets.getInsets(android.view.WindowInsets.Type.systemBars());view.setPadding(bars.left,bars.top,bars.right,bars.bottom);}
            else view.setPadding(insets.getSystemWindowInsetLeft(),insets.getSystemWindowInsetTop(),insets.getSystemWindowInsetRight(),insets.getSystemWindowInsetBottom());
            return insets;
        });
        web.setSystemUiVisibility(android.view.View.SYSTEM_UI_FLAG_LIGHT_STATUS_BAR|android.view.View.SYSTEM_UI_FLAG_LIGHT_NAVIGATION_BAR);
        WebSettings settings = web.getSettings();
        settings.setJavaScriptEnabled(true); settings.setDomStorageEnabled(true);
        settings.setAllowFileAccess(false); settings.setAllowContentAccess(false);
        settings.setMixedContentMode(WebSettings.MIXED_CONTENT_NEVER_ALLOW);
        rtc = new NativeRtc(this, web);
        network = new NativeNetwork(this, web);
        qr = new NativeQr(this, web);
        download = new MobileDownload(getCacheDir());
        watchNetwork();
        web.addJavascriptInterface(new Bridge(), "BigDogNative");
        web.setWebViewClient(new WebViewClient() {
            @Override public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest request) {
                return !ORIGIN.equals(request.getUrl().getScheme() + "://" + request.getUrl().getHost());
            }
            @Override public WebResourceResponse shouldInterceptRequest(WebView view, WebResourceRequest request) {
                Uri url = request.getUrl();
                if (!"appassets.androidplatform.net".equals(url.getHost())) return null;
                String path = url.getPath();
                if (path == null || path.contains("..") || !path.startsWith("/")) return new WebResourceResponse("text/plain", "UTF-8", new ByteArrayInputStream(new byte[0]));
                if (path.equals("/")) path = "/index.html";
                try {
                    String ext = path.substring(path.lastIndexOf('.') + 1);
                    String mime = switch (ext) { case "js", "mjs" -> "application/javascript"; case "css" -> "text/css"; case "html" -> "text/html"; case "svg" -> "image/svg+xml"; case "png" -> "image/png"; case "woff2" -> "font/woff2"; default -> "application/octet-stream"; };
                    return new WebResourceResponse(mime, "UTF-8", getAssets().open("www" + path));
                } catch (Exception ignored) { return new WebResourceResponse("text/plain", "UTF-8", 404, "Not Found", java.util.Collections.emptyMap(), new ByteArrayInputStream(new byte[0])); }
            }
        });
        web.setWebChromeClient(new WebChromeClient() {
            @Override public boolean onShowFileChooser(WebView view, ValueCallback<Uri[]> callback,
                                                       FileChooserParams params) {
                if (filePicker != null) filePicker.onReceiveValue(null);
                filePicker = callback;
                Intent pick = new Intent(Intent.ACTION_OPEN_DOCUMENT).addCategory(Intent.CATEGORY_OPENABLE)
                        .setType("*/*").putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true);
                try { startActivityForResult(pick, PICK_OFFICE); }
                catch (Exception e) { filePicker = null; callback.onReceiveValue(null); }
                return true;
            }
        });
        web.loadUrl(ORIGIN + "/index.html");
        ((NotificationManager)getSystemService(NOTIFICATION_SERVICE)).createNotificationChannel(new NotificationChannel("tasks", "大狗任务", NotificationManager.IMPORTANCE_DEFAULT));
    }
    @Override public void onBackPressed() {
        web.evaluateJavascript("window.dispatchEvent(new Event('bigdog-back'))", null);
    }
    @Override protected void onActivityResult(int request, int result, android.content.Intent data) {
        if (request == PICK_OFFICE) {
            ValueCallback<Uri[]> callback = filePicker;
            filePicker = null;
            if (callback == null) return;
            java.util.ArrayList<Uri> chosen = new java.util.ArrayList<>();
            if (result == RESULT_OK && data != null) {
                android.content.ClipData clip = data.getClipData();
                for (int i=0; i<(clip == null ? 1 : Math.min(5,clip.getItemCount())); i++) {
                    Uri uri = clip == null ? data.getData() : clip.getItemAt(i).getUri();
                    if (uri != null && "content".equals(uri.getScheme())) chosen.add(uri);
                }
            }
            callback.onReceiveValue(chosen.isEmpty() ? null : chosen.toArray(new Uri[0]));
            return;
        }
        if (request == SAVE_OFFICE) {
            final byte[] bytes = savingFile;
            final File staged = savingPath;
            savingFile = null;
            if (result != RESULT_OK || data == null) {
                clearDownload(staged); saveDone("cancelled"); return;
            }
            Uri target = data.getData();
            if ((bytes == null && staged == null) || target == null || !"content".equals(target.getScheme())) {
                clearDownload(staged);
                saveDone("failed"); return;
            }
            new Thread(() -> {
                try (OutputStream stream = getContentResolver().openOutputStream(target, "wt")) {
                    if (stream == null) throw new IOException();
                    if (staged == null) stream.write(bytes);
                    else try (InputStream input = new FileInputStream(staged)) {
                        byte[] buffer = new byte[64 * 1024];
                        int count;
                        while ((count = input.read(buffer)) != -1) stream.write(buffer, 0, count);
                    }
                } catch (Exception e) { saveDone("failed"); return; }
                finally { clearDownload(staged); }
                saveDone("saved");
            }, "BigDog-document-save").start();
            return;
        }
        if (qr != null && qr.result(request, result, data)) return;
        super.onActivityResult(request, result, data);
    }
    private void clearDownload(File staged) {
        if (staged != null) staged.delete();
        savingPath = null;
    }
    private void saveDone(String state) {
        runOnUiThread(() -> {
            if (!isDestroyed()) web.evaluateJavascript("window.__bigdogSaveDone?.(" + JSONObject.quote(state) + ")", null);
        });
    }
    static PendingIntent noticeIntent(Context context, boolean bot) {
        Intent intent=new Intent(context,MainActivity.class).addFlags(Intent.FLAG_ACTIVITY_SINGLE_TOP);
        if(bot)intent.setAction("office.bigdog.mobile.OPEN_BOT_NOTICES");
        return PendingIntent.getActivity(context,bot?7002:7001,intent,PendingIntent.FLAG_UPDATE_CURRENT|PendingIntent.FLAG_IMMUTABLE);
    }
    private void rememberNotice(Intent intent) {
        if(intent!=null && "office.bigdog.mobile.OPEN_BOT_NOTICES".equals(intent.getAction())){
            getSharedPreferences("bot-ui",MODE_PRIVATE).edit().putBoolean("openNotices",true).apply();
            intent.setAction(null);
        }
    }
    @Override protected void onNewIntent(android.content.Intent intent){super.onNewIntent(intent);setIntent(intent);rememberNotice(intent);if(web!=null)web.evaluateJavascript("window.dispatchEvent(new Event('bigdog-foreground'))",null);}
    @Override protected void onResume(){super.onResume();if(web!=null){web.onResume();web.evaluateJavascript("window.dispatchEvent(new Event('bigdog-foreground'))",null);}}
    @Override protected void onPause(){if(web!=null){web.evaluateJavascript("window.dispatchEvent(new Event('bigdog-background'))",null);web.onPause();}super.onPause();}
    @Override protected void onDestroy() {
        if (networkWatch != null) {
            try { getSystemService(android.net.ConnectivityManager.class).unregisterNetworkCallback(networkWatch); }
            catch (RuntimeException ignored) {}
        }
        rtc.closeAll(); network.close(); web.destroy(); super.onDestroy();
    }
    private synchronized KeyStore keys() throws Exception {
        KeyStore store = KeyStore.getInstance("AndroidKeyStore"); store.load(null);
        if (!store.containsAlias(IDENTITY)) {
            KeyPairGenerator generator = KeyPairGenerator.getInstance("EC", "AndroidKeyStore");
            generator.initialize(new KeyGenParameterSpec.Builder(IDENTITY, KeyProperties.PURPOSE_SIGN | KeyProperties.PURPOSE_VERIFY)
                .setAlgorithmParameterSpec(new ECGenParameterSpec("secp256r1")).setDigests(KeyProperties.DIGEST_SHA256).build());
            generator.generateKeyPair();
        }
        if (!store.containsAlias(VAULT)) {
            KeyGenerator generator = KeyGenerator.getInstance(KeyProperties.KEY_ALGORITHM_AES, "AndroidKeyStore");
            generator.init(new KeyGenParameterSpec.Builder(VAULT, KeyProperties.PURPOSE_ENCRYPT | KeyProperties.PURPOSE_DECRYPT)
                .setBlockModes(KeyProperties.BLOCK_MODE_GCM).setEncryptionPaddings(KeyProperties.ENCRYPTION_PADDING_NONE).build());
            generator.generateKey();
        }
        return store;
    }
    private String encode(byte[] bytes) { return Base64.encodeToString(bytes, Base64.NO_WRAP); }
    private String failure(String code) { return "{\"error\":\"" + code + "\"}"; }
    public class Bridge {
        @JavascriptInterface public synchronized boolean takeBotNotice() {
            android.content.SharedPreferences prefs=getSharedPreferences("bot-ui",MODE_PRIVATE);
            boolean pending=prefs.getBoolean("openNotices",false);
            if(pending)prefs.edit().remove("openNotices").commit();
            return pending;
        }
        @JavascriptInterface public void appearance(String mode) {
            if (!"dark".equals(mode) && !"light".equals(mode)) return;
            final boolean dark = "dark".equals(mode);
            runOnUiThread(() -> {
                int flags = web.getSystemUiVisibility();
                int lightBars = android.view.View.SYSTEM_UI_FLAG_LIGHT_STATUS_BAR | android.view.View.SYSTEM_UI_FLAG_LIGHT_NAVIGATION_BAR;
                web.setSystemUiVisibility(dark ? flags & ~lightBars : flags | lightBars);
                if (Build.VERSION.SDK_INT >= 30 && getWindow().getInsetsController() != null) {
                    int mask = android.view.WindowInsetsController.APPEARANCE_LIGHT_STATUS_BARS | android.view.WindowInsetsController.APPEARANCE_LIGHT_NAVIGATION_BARS;
                    getWindow().getInsetsController().setSystemBarsAppearance(dark ? 0 : mask, mask);
                }
                web.setBackgroundColor(dark ? Color.rgb(34, 39, 53) : Color.rgb(228, 236, 252));
            });
        }
        @JavascriptInterface public int startDownload(String scope, String digest, int size) {
            if (savingPath != null || savingFile != null) return -1;
            return download.start(scope, digest, size);
        }
        @JavascriptInterface public boolean appendDownload(int offset, String encoded) {
            return download.append(offset, encoded);
        }
        @JavascriptInterface public void cancelDownload() { download.discard(); }
        @JavascriptInterface public void finishDownload(String name) {
            if (name == null || name.isEmpty() || name.length() > 240 || name.contains("/") || name.contains("\\")) {
                download.discard(); saveDone("failed"); return;
            }
            final File staged = download.verified();
            if (staged == null) { saveDone("failed"); return; }
            savingPath = staged;
            runOnUiThread(() -> {
                Intent save = new Intent(Intent.ACTION_CREATE_DOCUMENT)
                        .addCategory(Intent.CATEGORY_OPENABLE).setType("application/octet-stream")
                        .putExtra(Intent.EXTRA_TITLE, name);
                try { startActivityForResult(save, SAVE_OFFICE); }
                catch (Exception e) { clearDownload(staged); saveDone("failed"); }
            });
        }
        @JavascriptInterface public void saveFile(String name, String encoded) {
            if (name == null || name.isEmpty() || name.length() > 240 || name.contains("/") ||
                name.contains("\\") || encoded == null || encoded.length() > 32 * 1024 * 1024) {
                saveDone("failed"); return;
            }
            final byte[] bytes;
            try { bytes = Base64.decode(encoded, Base64.DEFAULT); }
            catch (Exception e) { saveDone("failed"); return; }
            runOnUiThread(() -> {
                if (savingFile != null || savingPath != null) { saveDone("failed"); return; }
                savingFile = bytes;
                Intent save = new Intent(Intent.ACTION_CREATE_DOCUMENT)
                        .addCategory(Intent.CATEGORY_OPENABLE).setType("application/octet-stream")
                        .putExtra(Intent.EXTRA_TITLE, name);
                try { startActivityForResult(save, SAVE_OFFICE); }
                catch (Exception e) { savingFile = null; saveDone("failed"); }
            });
        }
        @JavascriptInterface public void scanQr(String id, String mode) { qr.scan(id, mode); }
        @JavascriptInterface public void showNotices(){runOnUiThread(()->{
            try(java.io.InputStream input=getAssets().open("www/static/THIRD-PARTY-NOTICES.txt")){
                java.io.ByteArrayOutputStream bytes=new java.io.ByteArrayOutputStream();byte[] buffer=new byte[8192];int count;
                while((count=input.read(buffer))!=-1)bytes.write(buffer,0,count);
                android.widget.TextView text=new android.widget.TextView(MainActivity.this);text.setText(bytes.toString("UTF-8"));text.setTextSize(12);text.setPadding(24,16,24,16);text.setTextIsSelectable(true);
                android.widget.ScrollView scroll=new android.widget.ScrollView(MainActivity.this);scroll.addView(text);
                new android.app.AlertDialog.Builder(MainActivity.this).setTitle("开源致谢").setView(scroll).setPositiveButton("关闭",(dialog,which)->dialog.dismiss()).show();
            }catch(Exception ignored){}
        });}
        @JavascriptInterface public void closeApp(){runOnUiThread(()->finish());}
        @JavascriptInterface public String identity() {
            try { return encode(keys().getCertificate(IDENTITY).getPublicKey().getEncoded()); }
            catch(Exception e) { throw new IllegalStateException("IDENTITY_UNAVAILABLE"); }
        }
        @JavascriptInterface public String sign(String payload) {
            if (payload == null || !payload.startsWith("bigdog.mobile.auth.v1\n") || payload.length() > 2048) throw new IllegalArgumentException("INVALID_AUTH_PAYLOAD");
            try {
                Signature signature = Signature.getInstance("SHA256withECDSA"); signature.initSign((PrivateKey)keys().getKey(IDENTITY, null));
                signature.update(payload.getBytes(java.nio.charset.StandardCharsets.UTF_8)); return encode(signature.sign());
            } catch(Exception e) { throw new IllegalStateException("SIGNING_FAILED"); }
        }
        @JavascriptInterface public synchronized String secureGet(String key) {
            try {
                String value = getSharedPreferences("vault", MODE_PRIVATE).getString(key, null); if (value == null) return "";
                JSONObject packet = new JSONObject(value); Cipher cipher = Cipher.getInstance("AES/GCM/NoPadding");
                cipher.init(Cipher.DECRYPT_MODE, keys().getKey(VAULT, null), new GCMParameterSpec(128, Base64.decode(packet.getString("iv"), Base64.DEFAULT)));
                cipher.updateAAD(key.getBytes(java.nio.charset.StandardCharsets.UTF_8));
                return new String(cipher.doFinal(Base64.decode(packet.getString("data"), Base64.DEFAULT)), java.nio.charset.StandardCharsets.UTF_8);
            } catch(Exception e) { throw new IllegalStateException("VAULT_READ_FAILED"); }
        }
        @JavascriptInterface public synchronized boolean secureSet(String key, String value) {
            if (key == null || key.length() > 512 || value == null || value.length() > 4 * 1024 * 1024) return false;
            try {
                Cipher cipher = Cipher.getInstance("AES/GCM/NoPadding"); cipher.init(Cipher.ENCRYPT_MODE, keys().getKey(VAULT, null));
                cipher.updateAAD(key.getBytes(java.nio.charset.StandardCharsets.UTF_8));
                JSONObject packet = new JSONObject().put("iv", encode(cipher.getIV())).put("data", encode(cipher.doFinal(value.getBytes(java.nio.charset.StandardCharsets.UTF_8))));
                return getSharedPreferences("vault", MODE_PRIVATE).edit().putString(key, packet.toString()).commit();
            } catch(Exception e) { return false; }
        }
        @JavascriptInterface public String pdfPage(String content, int pageIndex, int width) {
            if (content == null || content.length() > 34 * 1024 * 1024 || pageIndex < 0 || width < 100 || width > 1600) return failure("INVALID_PREVIEW");
            try {
                byte[] bytes = Base64.decode(content, Base64.DEFAULT);
                StringBuilder digestName = new StringBuilder(); for(byte item:MessageDigest.getInstance("SHA-256").digest(bytes))digestName.append(String.format(java.util.Locale.ROOT,"%02x",item&255));
                String name = digestName.toString();
                File directory = new File(getCacheDir(), "pdf"); directory.mkdirs();
                File file = new File(directory, name + ".pdf");
                if (!file.exists()) { File[] old = directory.listFiles(); if (old != null && old.length >= 8) for (File item : old) item.delete(); try(FileOutputStream out = new FileOutputStream(file)) { out.write(bytes); } }
                try (ParcelFileDescriptor descriptor = ParcelFileDescriptor.open(file, ParcelFileDescriptor.MODE_READ_ONLY); PdfRenderer renderer = new PdfRenderer(descriptor)) {
                    if (pageIndex >= renderer.getPageCount()) return failure("PAGE_NOT_FOUND");
                    try (PdfRenderer.Page page = renderer.openPage(pageIndex)) {
                        int height = Math.max(1, Math.min(2400, (int)((long)width * page.getHeight() / page.getWidth())));
                        Bitmap bitmap = Bitmap.createBitmap(width, height, Bitmap.Config.ARGB_8888); bitmap.eraseColor(Color.WHITE);
                        page.render(bitmap, null, null, PdfRenderer.Page.RENDER_MODE_FOR_DISPLAY);
                        ByteArrayOutputStream output = new ByteArrayOutputStream(); bitmap.compress(Bitmap.CompressFormat.PNG, 100, output); bitmap.recycle();
                        return new JSONObject().put("pages", renderer.getPageCount()).put("page", pageIndex).put("image", "data:image/png;base64," + encode(output.toByteArray())).toString();
                    }
                }
            } catch(Exception e) { return failure("PDF_PREVIEW_FAILED"); }
        }
        @JavascriptInterface public void rtc(String request) { rtc.request(request); }
        @JavascriptInterface public void network(String request) { network.request(request); }
        @JavascriptInterface public void notificationPermission() {
            if (Build.VERSION.SDK_INT >= 33) runOnUiThread(() -> requestPermissions(new String[]{"android.permission.POST_NOTIFICATIONS"}, 1));
        }
        @JavascriptInterface public String pushState() {
            try { return new JSONObject().put("endpoint",getSharedPreferences("push",MODE_PRIVATE).getString("endpoint",""))
                .put("error",getSharedPreferences("push",MODE_PRIVATE).getString("error",""))
                .put("distributors",new JSONArray(org.unifiedpush.android.connector.UnifiedPush.getDistributors(MainActivity.this))).toString(); }
            catch(Exception e){return failure("PUSH_UNAVAILABLE");}
        }
        @JavascriptInterface public void registerPush() {
            runOnUiThread(()->org.unifiedpush.android.connector.UnifiedPush.tryUseCurrentOrDefaultDistributor(MainActivity.this, success->{
                if(success)org.unifiedpush.android.connector.UnifiedPush.register(MainActivity.this,org.unifiedpush.android.connector.ConstantsKt.INSTANCE_DEFAULT,"大狗任务通知",null);
                return kotlin.Unit.INSTANCE;
            }));
        }
        @JavascriptInterface public boolean notifyTask(String id, String title, String body) {
            if (Build.VERSION.SDK_INT >= 33 && checkSelfPermission("android.permission.POST_NOTIFICATIONS") != PackageManager.PERMISSION_GRANTED) return false;
            NotificationManager manager=(NotificationManager)getSystemService(NOTIFICATION_SERVICE);
            NotificationChannel channel=manager.getNotificationChannel("tasks");
            if (!manager.areNotificationsEnabled() || channel==null || channel.getImportance()==NotificationManager.IMPORTANCE_NONE) return false;
            boolean bot=id.startsWith("bot-");
            manager.notify(bot?7002:id.hashCode(), new Notification.Builder(MainActivity.this, "tasks")
                .setSmallIcon(android.R.drawable.ic_dialog_info).setContentTitle(title).setContentText(body)
                .setContentIntent(noticeIntent(MainActivity.this,bot)).setOnlyAlertOnce(bot).setAutoCancel(true).build());
            return true;
        }
    }
}

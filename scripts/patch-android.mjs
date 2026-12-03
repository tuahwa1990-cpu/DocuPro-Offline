import fs from 'node:fs';
import path from 'node:path';

const mainActivityPath = path.resolve('android/app/src/main/java/com/docupro/offline/MainActivity.java');
const manifestPath = path.resolve('android/app/src/main/AndroidManifest.xml');
const filePathsXml = path.resolve('android/app/src/main/res/xml/file_paths.xml');
const buildGradlePath = path.resolve('android/app/build.gradle');
const keystorePath = path.resolve('android/app/docupro-release.p12');

const mainActivityCode = `package com.docupro.offline;

import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.provider.OpenableColumns;
import android.provider.Settings;
import android.webkit.JavascriptInterface;
import androidx.core.content.FileProvider;
import com.getcapacitor.BridgeActivity;
import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.net.HttpURLConnection;
import java.net.URL;
import org.json.JSONObject;

public class MainActivity extends BridgeActivity {
    private String pendingFilePath = null;
    private String pendingFileName = null;
    private volatile boolean isDownloadingUpdate = false;

    @Override
    public void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        if (this.bridge != null && this.bridge.getWebView() != null) {
            this.bridge.getWebView().addJavascriptInterface(new DocuProBridge(), "DocuProNative");
        }
        handleIncomingIntent(getIntent());
    }

    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        setIntent(intent);
        if (handleIncomingIntent(intent)) {
            notifyWebIncomingFile();
        }
    }

    private boolean handleIncomingIntent(Intent intent) {
        if (intent == null) return false;
        String action = intent.getAction();
        Uri uri = null;
        if (Intent.ACTION_VIEW.equals(action)) {
            uri = intent.getData();
        } else if (Intent.ACTION_SEND.equals(action)) {
            uri = intent.getParcelableExtra(Intent.EXTRA_STREAM);
        }
        if (uri == null) return false;

        try {
            String name = queryDisplayName(uri);
            if (name == null || name.trim().isEmpty()) name = "dokumen_masuk";
            String safeName = name.replaceAll("[^a-zA-Z0-9._-]", "_");
            File outFile = new File(getCacheDir(), "incoming_" + System.currentTimeMillis() + "_" + safeName);
            try (InputStream in = getContentResolver().openInputStream(uri);
                 FileOutputStream out = new FileOutputStream(outFile)) {
                if (in == null) return false;
                byte[] buf = new byte[8192];
                int len;
                while ((len = in.read(buf)) > 0) out.write(buf, 0, len);
            }
            pendingFilePath = outFile.getAbsolutePath();
            pendingFileName = name;
            return true;
        } catch (Exception e) {
            e.printStackTrace();
            return false;
        }
    }

    private String queryDisplayName(Uri uri) {
        String result = null;
        if ("content".equals(uri.getScheme())) {
            try (Cursor cursor = getContentResolver().query(uri, null, null, null, null)) {
                if (cursor != null && cursor.moveToFirst()) {
                    int idx = cursor.getColumnIndex(OpenableColumns.DISPLAY_NAME);
                    if (idx >= 0) result = cursor.getString(idx);
                }
            } catch (Exception ignored) {}
        }
        if (result == null) {
            String p = uri.getPath();
            if (p != null) {
                int cut = p.lastIndexOf('/');
                result = (cut != -1) ? p.substring(cut + 1) : p;
            }
        }
        return result;
    }

    private void notifyWebIncomingFile() {
        if (this.bridge != null && this.bridge.getWebView() != null) {
            runOnUiThread(() -> this.bridge.getWebView().evaluateJavascript(
                "window.onDocuProIncomingFile && window.onDocuProIncomingFile();", null
            ));
        }
    }

    private void emitUpdateStatus(int pct, String msg) {
        if (this.bridge != null && this.bridge.getWebView() != null) {
            String js = "window.onDocuProUpdateProgress && window.onDocuProUpdateProgress(" + pct + ", " + JSONObject.quote(msg) + ");";
            runOnUiThread(() -> this.bridge.getWebView().evaluateJavascript(js, null));
        }
    }

    private void startApkDownloadAndInstall(String apkUrl) {
        if (isDownloadingUpdate) return;
        if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.O && !getPackageManager().canRequestPackageInstalls()) {
            Intent perm = new Intent(Settings.ACTION_MANAGE_UNKNOWN_APP_SOURCES, Uri.parse("package:" + getPackageName()));
            perm.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
            startActivity(perm);
            emitUpdateStatus(-2, "Sila aktifkan kebenaran 'Allow from this source' untuk DocuPro, kemudian tekan butang kemaskini sekali lagi.");
            return;
        }

        isDownloadingUpdate = true;
        new Thread(() -> {
            HttpURLConnection conn = null;
            try {
                emitUpdateStatus(1, "Menyambung ke server muat turun...");
                String currentUrl = apkUrl;
                for (int i = 0; i < 6; i++) {
                    conn = (HttpURLConnection) new URL(currentUrl).openConnection();
                    conn.setInstanceFollowRedirects(false);
                    conn.setConnectTimeout(15000);
                    conn.setReadTimeout(30000);
                    conn.setRequestProperty("User-Agent", "DocuPro-Android-Updater");
                    int code = conn.getResponseCode();
                    if (code == 301 || code == 302 || code == 303 || code == 307 || code == 308) {
                        String loc = conn.getHeaderField("Location");
                        conn.disconnect();
                        if (loc == null) throw new Exception("Pautan redirect kosong.");
                        currentUrl = loc;
                    } else {
                        break;
                    }
                }

                if (conn == null || conn.getResponseCode() >= 400) {
                    throw new Exception("Gagal muat turun (HTTP " + (conn != null ? conn.getResponseCode() : 0) + ")");
                }

                long total = conn.getContentLengthLong();
                File outFile = new File(getCacheDir(), "DocuPro-Update.apk");
                if (outFile.exists()) outFile.delete();

                try (InputStream in = conn.getInputStream();
                     FileOutputStream out = new FileOutputStream(outFile)) {
                    byte[] buf = new byte[16384];
                    long downloaded = 0;
                    int len;
                    int lastPct = 0;
                    while ((len = in.read(buf)) > 0) {
                        out.write(buf, 0, len);
                        downloaded += len;
                        if (total > 0) {
                            int pct = (int) Math.min(99, (downloaded * 100) / total);
                            if (pct > lastPct) {
                                lastPct = pct;
                                emitUpdateStatus(pct, "Memuat turun kemaskini... " + pct + "%");
                            }
                        }
                    }
                }

                emitUpdateStatus(100, "Muat turun selesai! Membuka pemasang Android...");
                Uri apkUri = FileProvider.getUriForFile(MainActivity.this, getPackageName() + ".fileprovider", outFile);
                Intent install = new Intent(Intent.ACTION_VIEW);
                install.setDataAndType(apkUri, "application/vnd.android.package-archive");
                install.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK | Intent.FLAG_GRANT_READ_URI_PERMISSION);
                startActivity(install);
            } catch (Exception e) {
                emitUpdateStatus(-1, "Gagal muat turun: " + e.getMessage());
            } finally {
                if (conn != null) conn.disconnect();
                isDownloadingUpdate = false;
            }
        }).start();
    }

    public class DocuProBridge {
        @JavascriptInterface
        public String consumePendingFile() {
            if (pendingFilePath == null) return "";
            try {
                JSONObject obj = new JSONObject();
                obj.put("path", pendingFilePath);
                obj.put("name", pendingFileName != null ? pendingFileName : "dokumen");
                pendingFilePath = null;
                pendingFileName = null;
                return obj.toString();
            } catch (Exception e) {
                return "";
            }
        }

        @JavascriptInterface
        public void installUpdate(String apkUrl) {
            startApkDownloadAndInstall(apkUrl);
        }
    }
}
`;

fs.writeFileSync(mainActivityPath, mainActivityCode, 'utf8');

let manifest = fs.readFileSync(manifestPath, 'utf8');
if (!manifest.includes('REQUEST_INSTALL_PACKAGES')) {
  manifest = manifest.replace(
    '<application',
    '    <uses-permission android:name="android.permission.REQUEST_INSTALL_PACKAGES" />\n\n    <application'
  );
}
if (!manifest.includes('android.permission.CAMERA')) {
  manifest = manifest.replace(
    '<application',
    '    <uses-permission android:name="android.permission.CAMERA" />\n    <uses-feature android:name="android.hardware.camera" android:required="false" />\n\n    <application'
  );
}
if (!manifest.includes('DocuPro-File-Intents')) {
  const intentFilters = `
            <!-- DocuPro-File-Intents -->
            <intent-filter>
                <action android:name="android.intent.action.VIEW" />
                <category android:name="android.intent.category.DEFAULT" />
                <category android:name="android.intent.category.BROWSABLE" />
                <data android:scheme="content" />
                <data android:scheme="file" />
                <data android:mimeType="application/pdf" />
                <data android:mimeType="application/vnd.openxmlformats-officedocument.wordprocessingml.document" />
                <data android:mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" />
                <data android:mimeType="application/vnd.ms-excel" />
                <data android:mimeType="application/vnd.oasis.opendocument.spreadsheet" />
                <data android:mimeType="application/vnd.openxmlformats-officedocument.presentationml.presentation" />
                <data android:mimeType="application/epub+zip" />
                <data android:mimeType="application/zip" />
                <data android:mimeType="application/json" />
                <data android:mimeType="application/rtf" />
                <data android:mimeType="text/*" />
                <data android:mimeType="image/*" />
            </intent-filter>
            <intent-filter>
                <action android:name="android.intent.action.SEND" />
                <category android:name="android.intent.category.DEFAULT" />
                <data android:mimeType="*/*" />
            </intent-filter>
        </activity>`;
  manifest = manifest.replace('</activity>', intentFilters);
}
fs.writeFileSync(manifestPath, manifest, 'utf8');

if (fs.existsSync(filePathsXml)) {
  let xml = fs.readFileSync(filePathsXml, 'utf8');
  if (!xml.includes('docupro_cache')) {
    xml = xml.replace('</paths>', '    <cache-path name="docupro_cache" path="." />\n</paths>');
    fs.writeFileSync(filePathsXml, xml, 'utf8');
  }
}

if (fs.existsSync(keystorePath)) {
  let gradle = fs.readFileSync(buildGradlePath, 'utf8');
  if (!gradle.includes('docupro-release.p12')) {
    gradle = gradle.replace(
      /buildTypes\s*\{\s*release\s*\{/,
      `signingConfigs {
        release {
            storeFile file("docupro-release.p12")
            storeType "PKCS12"
            storePassword System.getenv("KEYSTORE_PASSWORD")
            keyAlias System.getenv("KEY_ALIAS")
            keyPassword System.getenv("KEYSTORE_PASSWORD")
        }
    }
    buildTypes {
        release {
            signingConfig signingConfigs.release`
    );
    fs.writeFileSync(buildGradlePath, gradle, 'utf8');
  }
}
console.log('Android native patch v1.3.0 complete');

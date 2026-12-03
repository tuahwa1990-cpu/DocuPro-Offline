import fs from 'node:fs';
import path from 'node:path';

const mainActivityPath = path.resolve('android/app/src/main/java/com/docupro/offline/MainActivity.java');
const manifestPath = path.resolve('android/app/src/main/AndroidManifest.xml');

const mainActivityCode = `package com.docupro.offline;

import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.os.Bundle;
import android.provider.OpenableColumns;
import android.webkit.JavascriptInterface;
import com.getcapacitor.BridgeActivity;
import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import org.json.JSONObject;

public class MainActivity extends BridgeActivity {
    private String pendingFilePath = null;
    private String pendingFileName = null;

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
            if (name == null || name.trim().isEmpty()) {
                name = "dokumen_masuk";
            }
            String safeName = name.replaceAll("[^a-zA-Z0-9._-]", "_");
            File outFile = new File(getCacheDir(), "incoming_" + System.currentTimeMillis() + "_" + safeName);
            try (InputStream in = getContentResolver().openInputStream(uri);
                 FileOutputStream out = new FileOutputStream(outFile)) {
                if (in == null) return false;
                byte[] buf = new byte[8192];
                int len;
                while ((len = in.read(buf)) > 0) {
                    out.write(buf, 0, len);
                }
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
    }
}
`;

fs.writeFileSync(mainActivityPath, mainActivityCode, 'utf8');
console.log('Patched MainActivity.java');

let manifest = fs.readFileSync(manifestPath, 'utf8');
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
  fs.writeFileSync(manifestPath, manifest, 'utf8');
  console.log('Patched AndroidManifest.xml with Open With intent filters');
}

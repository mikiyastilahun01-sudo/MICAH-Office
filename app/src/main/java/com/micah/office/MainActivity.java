package com.micah.office;

import android.Manifest;
import android.annotation.SuppressLint;
import android.content.ClipData;
import android.content.ContentResolver;
import android.content.ContentValues;
import android.content.Context;
import android.content.Intent;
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
import android.print.PrintAttributes;
import android.print.PrintDocumentAdapter;
import android.print.PrintManager;
import android.provider.MediaStore;
import android.provider.OpenableColumns;
import android.util.Base64;
import android.webkit.JavascriptInterface;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.Toast;

import androidx.activity.OnBackPressedCallback;
import androidx.activity.result.ActivityResultLauncher;
import androidx.activity.result.contract.ActivityResultContracts;
import androidx.annotation.NonNull;
import androidx.appcompat.app.AppCompatActivity;
import androidx.core.content.ContextCompat;
import androidx.core.content.FileProvider;
import androidx.webkit.WebViewAssetLoader;

import org.json.JSONObject;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.util.HashMap;
import java.util.Map;

public class MainActivity extends AppCompatActivity {

    private static final String APP_URL = "https://appassets.androidplatform.net/assets/index.html";

    private WebView webView;
    private WebView printWebView;
    private WebViewAssetLoader assetLoader;
    private ValueCallback<Uri[]> filePathCallback;

    private boolean pageLoaded = false;
    private Uri pendingIncomingUri = null;
    private File cameraPhotoFile = null;

    // Instant Zero-Base64 Native File Stream
    private volatile Uri currentNativeUri = null;
    private volatile String currentNativeMime = "application/octet-stream";
    private int nativeFileCounter = 0;

    private final ActivityResultLauncher<String> cameraPermLauncher =
            registerForActivityResult(new ActivityResultContracts.RequestPermission(), granted -> {
                if (granted) launchCameraInternal();
                else Toast.makeText(this, "Camera permission is required to scan", Toast.LENGTH_SHORT).show();
            });

    private final ActivityResultLauncher<Uri> takePictureLauncher =
            registerForActivityResult(new ActivityResultContracts.TakePicture(), success -> {
                if (Boolean.TRUE.equals(success) && cameraPhotoFile != null && cameraPhotoFile.exists()) {
                    processCapturedCameraPhoto(cameraPhotoFile);
                }
            });

    private final ActivityResultLauncher<Intent> filePickerLauncher =
            registerForActivityResult(new ActivityResultContracts.StartActivityForResult(), result -> {
                if (filePathCallback == null) return;
                Uri[] results = null;
                if (result.getResultCode() == RESULT_OK && result.getData() != null) {
                    Intent data = result.getData();
                    ClipData clipData = data.getClipData();
                    if (clipData != null && clipData.getItemCount() > 0) {
                        results = new Uri[clipData.getItemCount()];
                        for (int i = 0; i < clipData.getItemCount(); i++) {
                            results[i] = clipData.getItemAt(i).getUri();
                        }
                    } else if (data.getData() != null) {
                        results = new Uri[]{data.getData()};
                    }
                }
                filePathCallback.onReceiveValue(results);
                filePathCallback = null;
            });
    @SuppressLint("SetJavaScriptEnabled")
    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);

        assetLoader = new WebViewAssetLoader.Builder()
                .addPathHandler("/assets/", new WebViewAssetLoader.AssetsPathHandler(this))
                .build();

        webView = new WebView(this);
        webView.setBackgroundColor(0xFF06142B);
        setContentView(webView);

        WebSettings settings = webView.getSettings();
        settings.setJavaScriptEnabled(true);
        settings.setDomStorageEnabled(true);
        settings.setDatabaseEnabled(true);
        settings.setAllowFileAccess(true);
        settings.setAllowContentAccess(true);
        settings.setBuiltInZoomControls(false);
        settings.setDisplayZoomControls(false);
        settings.setMediaPlaybackRequiresUserGesture(false);
        settings.setCacheMode(WebSettings.LOAD_DEFAULT);

        webView.addJavascriptInterface(new AndroidBridge(), "AndroidBridge");

        webView.setWebViewClient(new WebViewClient() {
            @Override
            public WebResourceResponse shouldInterceptRequest(WebView view, WebResourceRequest request) {
                String path = request.getUrl().getPath();
                if (path != null && path.startsWith("/nativefile/") && currentNativeUri != null) {
                    try {
                        InputStream is = getContentResolver().openInputStream(currentNativeUri);
                        if (is != null) {
                            Map<String, String> headers = new HashMap<>();
                            headers.put("Cache-Control", "no-store");
                            headers.put("Accept-Ranges", "none");
                            return new WebResourceResponse(currentNativeMime, null, 200, "OK", headers, is);
                        }
                    } catch (Exception ignored) {
                    }
                }
                return assetLoader.shouldInterceptRequest(request.getUrl());
            }

            @Override
            public void onPageFinished(WebView view, String url) {
                super.onPageFinished(view, url);
                pageLoaded = true;
                if (pendingIncomingUri != null) {
                    Uri uri = pendingIncomingUri;
                    pendingIncomingUri = null;
                    deliverUriToWebView(uri);
                }
            }

            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest request) {
                String url = request.getUrl().toString();
                if (url.startsWith("https://appassets.androidplatform.net/")) return false;
                try { startActivity(new Intent(Intent.ACTION_VIEW, Uri.parse(url))); } catch (Exception ignored) {}
                return true;
            }
        });

        webView.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onShowFileChooser(WebView webView, ValueCallback<Uri[]> callback, FileChooserParams params) {
                if (filePathCallback != null) filePathCallback.onReceiveValue(null);
                filePathCallback = callback;

                Intent intent = new Intent(Intent.ACTION_OPEN_DOCUMENT);
                intent.addCategory(Intent.CATEGORY_OPENABLE);
                boolean onlyImages = false;
                String[] acceptTypes = params.getAcceptTypes();
                if (acceptTypes != null && acceptTypes.length == 1 && "image/*".equals(acceptTypes[0])) {
                    onlyImages = true;
                }
                intent.setType(onlyImages ? "image/*" : "*/*");
                if (params.getMode() == FileChooserParams.MODE_OPEN_MULTIPLE) {
                    intent.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true);
                }

                try {
                    filePickerLauncher.launch(intent);
                    return true;
                } catch (Exception e) {
                    try {
                        filePickerLauncher.launch(Intent.createChooser(intent, "Select File - MICAH Office"));
                        return true;
                    } catch (Exception ex) {
                        filePathCallback = null;
                        Toast.makeText(MainActivity.this, "Cannot open file picker", Toast.LENGTH_SHORT).show();
                        return false;
                    }
                }
            }
        });

        getOnBackPressedDispatcher().addCallback(this, new OnBackPressedCallback(true) {
            @Override
            public void handleOnBackPressed() {
                if (webView != null && pageLoaded) {
                    webView.evaluateJavascript("window.handleAndroidBack && window.handleAndroidBack()", null);
                } else {
                    finish();
                }
            }
        });

        handleIncomingIntent(getIntent());
        webView.loadUrl(APP_URL);
    }

    private void launchCameraInternal() {
        try {
            File dir = new File(getCacheDir(), "shared");
            if (!dir.exists()) dir.mkdirs();
            cameraPhotoFile = new File(dir, "scan_" + System.currentTimeMillis() + ".jpg");
            Uri photoUri = FileProvider.getUriForFile(this, getPackageName() + ".fileprovider", cameraPhotoFile);
            takePictureLauncher.launch(photoUri);
        } catch (Exception e) {
            Toast.makeText(this, "Camera failed: " + e.getMessage(), Toast.LENGTH_LONG).show();
        }
    }

    private void processCapturedCameraPhoto(File file) {
        new Thread(() -> {
            try {
                BitmapFactory.Options bounds = new BitmapFactory.Options();
                bounds.inJustDecodeBounds = true;
                BitmapFactory.decodeFile(file.getAbsolutePath(), bounds);

                int sample = 1;
                int maxSide = Math.max(bounds.outWidth, bounds.outHeight);
                while (maxSide / sample > 1600) sample *= 2;

                BitmapFactory.Options opts = new BitmapFactory.Options();
                opts.inSampleSize = sample;
                Bitmap bmp = BitmapFactory.decodeFile(file.getAbsolutePath(), opts);
                if (bmp == null) throw new Exception("Cannot decode photo");

                try {
                    ExifInterface exif = new ExifInterface(file.getAbsolutePath());
                    int orient = exif.getAttributeInt(ExifInterface.TAG_ORIENTATION, ExifInterface.ORIENTATION_NORMAL);
                    int rot = 0;
                    if (orient == ExifInterface.ORIENTATION_ROTATE_90) rot = 90;
                    else if (orient == ExifInterface.ORIENTATION_ROTATE_180) rot = 180;
                    else if (orient == ExifInterface.ORIENTATION_ROTATE_270) rot = 270;
                    if (rot != 0) {
                        Matrix m = new Matrix();
                        m.postRotate(rot);
                        Bitmap rotated = Bitmap.createBitmap(bmp, 0, 0, bmp.getWidth(), bmp.getHeight(), m, true);
                        if (rotated != bmp) bmp.recycle();
                        bmp = rotated;
                    }
                } catch (Exception ignored) {}

                ByteArrayOutputStream baos = new ByteArrayOutputStream();
                bmp.compress(Bitmap.CompressFormat.JPEG, 88, baos);
                bmp.recycle();

                String dataUrl = "data:image/jpeg;base64," + Base64.encodeToString(baos.toByteArray(), Base64.NO_WRAP);
                JSONObject payload = new JSONObject();
                payload.put("dataUrl", dataUrl);
                String js = "window.onCameraPhotoCaptured && window.onCameraPhotoCaptured(" + payload.toString() + ");";
                runOnUiThread(() -> webView.evaluateJavascript(js, null));
            } catch (Exception e) {
                runOnUiThread(() -> Toast.makeText(this, "Photo error: " + e.getMessage(), Toast.LENGTH_SHORT).show());
            }
        }).start();
    }
    @Override
    protected void onNewIntent(@NonNull Intent intent) {
        super.onNewIntent(intent);
        setIntent(intent);
        handleIncomingIntent(intent);
    }

    private void handleIncomingIntent(Intent intent) {
        if (intent == null) return;
        if (Intent.ACTION_VIEW.equals(intent.getAction()) && intent.getData() != null) {
            Uri uri = intent.getData();
            if (pageLoaded) deliverUriToWebView(uri);
            else pendingIncomingUri = uri;
        }
    }

    private void deliverUriToWebView(Uri uri) {
        new Thread(() -> {
            try {
                ContentResolver resolver = getContentResolver();
                String fileName = getFileNameFromUri(uri);
                String mimeType = resolver.getType(uri);
                if (mimeType == null) mimeType = "application/octet-stream";

                currentNativeUri = uri;
                currentNativeMime = mimeType;
                nativeFileCounter++;
                String streamUrl = "https://appassets.androidplatform.net/nativefile/" + nativeFileCounter;

                JSONObject payload = new JSONObject();
                payload.put("name", fileName);
                payload.put("mime", mimeType);
                payload.put("url", streamUrl);

                String js = "window.onNativeFileOpened && window.onNativeFileOpened(" + payload.toString() + ");";
                runOnUiThread(() -> webView.evaluateJavascript(js, null));
            } catch (Exception e) {
                runOnUiThread(() -> Toast.makeText(this, "Failed to open file: " + e.getMessage(), Toast.LENGTH_SHORT).show());
            }
        }).start();
    }

    private String getFileNameFromUri(Uri uri) {
        String name = "document";
        Cursor cursor = null;
        try {
            cursor = getContentResolver().query(uri, null, null, null, null);
            if (cursor != null && cursor.moveToFirst()) {
                int idx = cursor.getColumnIndex(OpenableColumns.DISPLAY_NAME);
                if (idx >= 0) name = cursor.getString(idx);
            }
        } catch (Exception ignored) {
        } finally {
            if (cursor != null) cursor.close();
        }
        return name;
    }

    private String sanitizeFileName(String name) {
        if (name == null || name.trim().isEmpty()) return "MICAH_Document.txt";
        return name.replaceAll("[\\\\/:*?\"<>|]", "_").trim();
    }

    private class AndroidBridge {

        @JavascriptInterface
        public void openCamera() {
            runOnUiThread(() -> {
                if (ContextCompat.checkSelfPermission(MainActivity.this, Manifest.permission.CAMERA)
                        == PackageManager.PERMISSION_GRANTED) {
                    launchCameraInternal();
                } else {
                    cameraPermLauncher.launch(Manifest.permission.CAMERA);
                }
            });
        }

        @JavascriptInterface
        public String saveFile(String fileName, String mimeType, String base64Data) {
            JSONObject res = new JSONObject();
            try {
                String safeName = sanitizeFileName(fileName);
                String safeMime = (mimeType == null || mimeType.isEmpty()) ? "application/octet-stream" : mimeType;
                byte[] bytes = Base64.decode(base64Data, Base64.DEFAULT);

                String savedPath;
                if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
                    ContentValues values = new ContentValues();
                    values.put(MediaStore.Downloads.DISPLAY_NAME, safeName);
                    values.put(MediaStore.Downloads.MIME_TYPE, safeMime);
                    values.put(MediaStore.Downloads.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/MICAH Office");
                    Uri uri = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, values);
                    if (uri == null) throw new Exception("MediaStore insert failed");
                    try (OutputStream out = getContentResolver().openOutputStream(uri)) {
                        if (out == null) throw new Exception("Cannot open output stream");
                        out.write(bytes);
                    }
                    savedPath = "Downloads/MICAH Office/" + safeName;
                } else {
                    File dir = new File(Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS), "MICAH Office");
                    if (!dir.exists() && !dir.mkdirs()) {
                        dir = new File(getExternalFilesDir(Environment.DIRECTORY_DOWNLOADS), "MICAH Office");
                        dir.mkdirs();
                    }
                    File outFile = new File(dir, safeName);
                    try (FileOutputStream fos = new FileOutputStream(outFile)) { fos.write(bytes); }
                    savedPath = outFile.getAbsolutePath();
                }

                res.put("ok", true);
                res.put("fileName", safeName);
                res.put("path", savedPath);
            } catch (Exception e) {
                try { res.put("ok", false); res.put("error", e.getMessage()); } catch (Exception ignored) {}
            }
            return res.toString();
        }

        @JavascriptInterface
        public void shareFile(String fileName, String mimeType, String base64Data) {
            try {
                String safeName = sanitizeFileName(fileName);
                String safeMime = (mimeType == null || mimeType.isEmpty()) ? "*/*" : mimeType;
                byte[] bytes = Base64.decode(base64Data, Base64.DEFAULT);
                File shareDir = new File(getCacheDir(), "shared");
                if (!shareDir.exists()) shareDir.mkdirs();
                File file = new File(shareDir, safeName);
                try (FileOutputStream fos = new FileOutputStream(file)) { fos.write(bytes); }
                Uri uri = FileProvider.getUriForFile(MainActivity.this, getPackageName() + ".fileprovider", file);
                Intent shareIntent = new Intent(Intent.ACTION_SEND);
                shareIntent.setType(safeMime);
                shareIntent.putExtra(Intent.EXTRA_STREAM, uri);
                shareIntent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                runOnUiThread(() -> startActivity(Intent.createChooser(shareIntent, "Share via MICAH Office")));
            } catch (Exception e) {
                runOnUiThread(() -> Toast.makeText(MainActivity.this, "Share failed: " + e.getMessage(), Toast.LENGTH_SHORT).show());
            }
        }

        @JavascriptInterface
        public void printHtmlToPdf(String title, String htmlContent) {
            runOnUiThread(() -> {
                try {
                    printWebView = new WebView(MainActivity.this);
                    printWebView.getSettings().setJavaScriptEnabled(false);
                    printWebView.setWebViewClient(new WebViewClient() {
                        @Override
                        public WebResourceResponse shouldInterceptRequest(WebView view, WebResourceRequest request) {
                            return assetLoader.shouldInterceptRequest(request.getUrl());
                        }
                        @Override
                        public void onPageFinished(WebView view, String url) {
                            PrintManager pm = (PrintManager) getSystemService(Context.PRINT_SERVICE);
                            if (pm != null) {
                                String job = (title == null || title.trim().isEmpty()) ? "MICAH_Office_Document" : title.trim();
                                PrintDocumentAdapter adapter = view.createPrintDocumentAdapter(job);
                                PrintAttributes attrs = new PrintAttributes.Builder()
                                        .setMediaSize(PrintAttributes.MediaSize.ISO_A4)
                                        .setResolution(new PrintAttributes.Resolution("pdf", "pdf", 300, 300))
                                        .setMinMargins(PrintAttributes.Margins.NO_MARGINS)
                                        .build();
                                pm.print(job, adapter, attrs);
                            }
                        }
                    });
                    printWebView.loadDataWithBaseURL("https://appassets.androidplatform.net/assets/", htmlContent, "text/html", "UTF-8", null);
                } catch (Exception e) {
                    Toast.makeText(MainActivity.this, "Print failed: " + e.getMessage(), Toast.LENGTH_SHORT).show();
                }
            });
        }

        @JavascriptInterface
        public void openExternalUrl(String url) {
            runOnUiThread(() -> { try { startActivity(new Intent(Intent.ACTION_VIEW, Uri.parse(url))); } catch (Exception ignored) {} });
        }

        @JavascriptInterface
        public void showToast(String message) {
            runOnUiThread(() -> Toast.makeText(MainActivity.this, message, Toast.LENGTH_SHORT).show());
        }

        @JavascriptInterface
        public void exitApp() { runOnUiThread(() -> finish()); }

        @JavascriptInterface
        public String getAppInfo() {
            JSONObject info = new JSONObject();
            try {
                info.put("version", "3.1.0");
                info.put("sdk", Build.VERSION.SDK_INT);
                info.put("device", Build.MANUFACTURER + " " + Build.MODEL);
            } catch (Exception ignored) {}
            return info.toString();
        }
    }
}

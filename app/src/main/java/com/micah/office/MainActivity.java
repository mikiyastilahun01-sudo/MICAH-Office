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
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.Matrix;
import android.graphics.pdf.PdfRenderer;
import android.media.ExifInterface;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.os.ParcelFileDescriptor;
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

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileInputStream;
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

    private volatile boolean pageLoaded = false;
    private volatile boolean jsReady = false;
    private File cameraPhotoFile = null;

    // Two-way handshake queue for cold-start and warm-start external files
    private final Object pendingLock = new Object();
    private String pendingNativeJson = null;

    // Unlimited Native Document & PdfRenderer State
    private final Object pdfLock = new Object();
    private PdfRenderer pdfRenderer = null;
    private ParcelFileDescriptor pdfPfd = null;
    private volatile int currentPdfDocId = 0;
    private volatile long lastPdfOpenedAt = 0L;
    private volatile Uri currentNativeUri = null;
    private volatile File currentNativeTempFile = null;
    private volatile String currentNativeName = "Document.pdf";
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

    private final ActivityResultLauncher<Intent> nativeDocPickerLauncher =
            registerForActivityResult(new ActivityResultContracts.StartActivityForResult(), result -> {
                if (result.getResultCode() == RESULT_OK && result.getData() != null && result.getData().getData() != null) {
                    Uri uri = result.getData().getData();
                    try {
                        int flags = result.getData().getFlags() & Intent.FLAG_GRANT_READ_URI_PERMISSION;
                        getContentResolver().takePersistableUriPermission(uri, flags != 0 ? flags : Intent.FLAG_GRANT_READ_URI_PERMISSION);
                    } catch (Exception ignored) {}
                    deliverUriToWebView(uri, false);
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
                Uri reqUri = request.getUrl();
                String path = reqUri.getPath();

                if (path != null && path.startsWith("/nativepdf/page/")) {
                    return handleNativePdfPageRequest(reqUri, path);
                }
                if (path != null && path.startsWith("/nativefile/")) {
                    try {
                        InputStream is = openCurrentNativeInputStream();
                        if (is != null) {
                            Map<String, String> headers = new HashMap<>();
                            headers.put("Cache-Control", "no-store");
                            return new WebResourceResponse(currentNativeMime, null, 200, "OK", headers, is);
                        }
                    } catch (Exception ignored) {}
                }
                return assetLoader.shouldInterceptRequest(reqUri);
            }

            @Override
            public void onPageFinished(WebView view, String url) {
                super.onPageFinished(view, url);
                pageLoaded = true;
                notifyJsCheckPending();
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

    @Override
    protected void onResume() {
        super.onResume();
        if (pageLoaded) notifyJsCheckPending();
    }

    @Override
    protected void onDestroy() {
        closeNativePdfInternal();
        super.onDestroy();
    }

    private void notifyJsCheckPending() {
        if (webView == null) return;
        runOnUiThread(() -> {
            if (webView != null) {
                webView.evaluateJavascript("window.checkPendingNativeOpen && window.checkPendingNativeOpen();", null);
            }
        });
    }

    private InputStream openCurrentNativeInputStream() throws Exception {
        File tmp = currentNativeTempFile;
        if (tmp != null && tmp.exists()) return new FileInputStream(tmp);
        Uri uri = currentNativeUri;
        if (uri != null) return openStreamForUri(uri);
        return null;
    }

    private InputStream openStreamForUri(Uri uri) throws Exception {
        if ("file".equalsIgnoreCase(uri.getScheme()) && uri.getPath() != null) {
            return new FileInputStream(new File(uri.getPath()));
        }
        return getContentResolver().openInputStream(uri);
    }

    private WebResourceResponse handleNativePdfPageRequest(Uri reqUri, String path) {
        try {
            String[] parts = path.split("/");
            if (parts.length < 5) return null;
            int docId = Integer.parseInt(parts[3]);
            int pageIndex = Integer.parseInt(parts[4]);
            int reqW = 960;
            String wParam = reqUri.getQueryParameter("w");
            if (wParam != null) {
                try { reqW = Math.max(320, Math.min(2200, Integer.parseInt(wParam))); } catch (Exception ignored) {}
            }

            Bitmap bmp;
            synchronized (pdfLock) {
                if (pdfRenderer == null || docId != currentPdfDocId) return null;
                if (pageIndex < 0 || pageIndex >= pdfRenderer.getPageCount()) return null;
                PdfRenderer.Page page = pdfRenderer.openPage(pageIndex);
                try {
                    int pw = Math.max(1, page.getWidth());
                    int ph = Math.max(1, page.getHeight());
                    int targetW = reqW;
                    int targetH = Math.max(1, Math.round(targetW * ((float) ph / pw)));
                    if (targetH > 3200) {
                        targetH = 3200;
                        targetW = Math.max(1, Math.round(targetH * ((float) pw / ph)));
                    }
                    bmp = Bitmap.createBitmap(targetW, targetH, Bitmap.Config.ARGB_8888);
                    Canvas canvas = new Canvas(bmp);
                    canvas.drawColor(Color.WHITE);
                    page.render(bmp, null, null, PdfRenderer.Page.RENDER_MODE_FOR_DISPLAY);
                } finally {
                    page.close();
                }
            }

            ByteArrayOutputStream baos = new ByteArrayOutputStream();
            bmp.compress(Bitmap.CompressFormat.JPEG, 86, baos);
            bmp.recycle();

            Map<String, String> headers = new HashMap<>();
            headers.put("Cache-Control", "no-store");
            return new WebResourceResponse("image/jpeg", null, 200, "OK", headers, new ByteArrayInputStream(baos.toByteArray()));
        } catch (Exception e) {
            return null;
        }
    }

    private void closeNativePdfInternal() {
        synchronized (pdfLock) {
            currentPdfDocId++;
            if (pdfRenderer != null) {
                try { pdfRenderer.close(); } catch (Exception ignored) {}
                pdfRenderer = null;
            }
            if (pdfPfd != null) {
                try { pdfPfd.close(); } catch (Exception ignored) {}
                pdfPfd = null;
            }
        }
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

    private Uri extractUriFromIntent(Intent intent) {
        if (intent == null) return null;
        if (intent.getData() != null) return intent.getData();
        if (intent.getClipData() != null && intent.getClipData().getItemCount() > 0) {
            return intent.getClipData().getItemAt(0).getUri();
        }
        if (Intent.ACTION_SEND.equals(intent.getAction())) {
            Uri extra = intent.getParcelableExtra(Intent.EXTRA_STREAM);
            if (extra != null) return extra;
        }
        return null;
    }

    private void handleIncomingIntent(Intent intent) {
        Uri uri = extractUriFromIntent(intent);
        if (uri != null) {
            deliverUriToWebView(uri, false);
        }
    }

    private boolean hasPdfMagicHeader(Uri uri) {
        try (InputStream is = openStreamForUri(uri)) {
            if (is == null) return false;
            byte[] hdr = new byte[5];
            int n = is.read(hdr);
            return n >= 4 && hdr[0] == '%' && hdr[1] == 'P' && hdr[2] == 'D' && hdr[3] == 'F';
        } catch (Exception e) {
            return false;
        }
    }

    private void deliverUriToWebView(Uri uri, boolean fromHistory) {
        if (jsReady && webView != null) {
            runOnUiThread(() -> webView.evaluateJavascript("window.MicahApp && MicahApp.showLoading('Opening file...');", null));
        }

        new Thread(() -> {
            try {
                ContentResolver resolver = getContentResolver();
                String fileName = getFileNameFromUri(uri);
                long fileSize = getFileSizeFromUri(uri);
                String mimeType = resolver.getType(uri);
                if (mimeType == null) mimeType = "application/octet-stream";

                boolean isPdf = "application/pdf".equalsIgnoreCase(mimeType)
                        || fileName.toLowerCase().endsWith(".pdf")
                        || hasPdfMagicHeader(uri);

                if (isPdf && !fileName.toLowerCase().endsWith(".pdf")) {
                    fileName = fileName + ".pdf";
                    mimeType = "application/pdf";
                }

                currentNativeUri = uri;
                currentNativeName = fileName;
                currentNativeMime = mimeType;
                currentNativeTempFile = null;
                nativeFileCounter++;
                String streamUrl = "https://appassets.androidplatform.net/nativefile/" + nativeFileCounter;

                if (isPdf) {
                    closeNativePdfInternal();
                    ParcelFileDescriptor pfd = null;
                    PdfRenderer renderer = null;
                    File tempFile = null;

                    try {
                        if ("file".equalsIgnoreCase(uri.getScheme()) && uri.getPath() != null) {
                            pfd = ParcelFileDescriptor.open(new File(uri.getPath()), ParcelFileDescriptor.MODE_READ_ONLY);
                        } else {
                            pfd = resolver.openFileDescriptor(uri, "r");
                        }
                        if (pfd != null) renderer = new PdfRenderer(pfd);
                    } catch (Exception directErr) {
                        if (pfd != null) { try { pfd.close(); } catch (Exception ignored) {} }
                        pfd = null;
                        renderer = null;
                    }

                    if (renderer == null) {
                        tempFile = new File(getCacheDir(), "native_pdf_active.pdf");
                        try (InputStream in = openStreamForUri(uri);
                             FileOutputStream out = new FileOutputStream(tempFile)) {
                            if (in == null) throw new Exception("Cannot open PDF stream");
                            byte[] buf = new byte[65536];
                            int n;
                            while ((n = in.read(buf)) != -1) out.write(buf, 0, n);
                        }
                        if (fileSize <= 0) fileSize = tempFile.length();
                        pfd = ParcelFileDescriptor.open(tempFile, ParcelFileDescriptor.MODE_READ_ONLY);
                        renderer = new PdfRenderer(pfd);
                    }

                    int docId, pageCount, pageW = 595, pageH = 842;
                    synchronized (pdfLock) {
                        pdfPfd = pfd;
                        pdfRenderer = renderer;
                        currentNativeTempFile = tempFile;
                        currentPdfDocId++;
                        docId = currentPdfDocId;
                        lastPdfOpenedAt = System.currentTimeMillis();
                        pageCount = pdfRenderer.getPageCount();
                        if (pageCount > 0) {
                            PdfRenderer.Page p0 = pdfRenderer.openPage(0);
                            pageW = Math.max(1, p0.getWidth());
                            pageH = Math.max(1, p0.getHeight());
                            p0.close();
                        }
                    }

                    JSONObject payload = new JSONObject();
                    payload.put("kind", "pdf");
                    payload.put("docId", docId);
                    payload.put("name", fileName);
                    payload.put("pageCount", pageCount);
                    payload.put("pageW", pageW);
                    payload.put("pageH", pageH);
                    payload.put("size", fileSize);
                    payload.put("uri", uri.toString());
                    payload.put("streamUrl", streamUrl);
                    payload.put("fromHistory", fromHistory);

                    synchronized (pendingLock) { pendingNativeJson = payload.toString(); }
                    notifyJsCheckPending();
                    return;
                }

                File tempOther = new File(getCacheDir(), "native_file_active");
                try (InputStream in = openStreamForUri(uri);
                     FileOutputStream out = new FileOutputStream(tempOther)) {
                    if (in == null) throw new Exception("Cannot read file");
                    byte[] buf = new byte[65536];
                    int n;
                    while ((n = in.read(buf)) != -1) out.write(buf, 0, n);
                }
                if (fileSize <= 0) fileSize = tempOther.length();
                currentNativeTempFile = tempOther;

                JSONObject payload = new JSONObject();
                payload.put("kind", "file");
                payload.put("name", fileName);
                payload.put("mime", mimeType);
                payload.put("url", streamUrl);
                payload.put("size", fileSize);
                payload.put("uri", uri.toString());
                payload.put("fromHistory", fromHistory);

                synchronized (pendingLock) { pendingNativeJson = payload.toString(); }
                notifyJsCheckPending();
            } catch (Exception e) {
                runOnUiThread(() -> {
                    if (fromHistory) {
                        webView.evaluateJavascript("window.onNativeUriFailed && window.onNativeUriFailed();", null);
                    } else {
                        webView.evaluateJavascript("window.MicahApp && MicahApp.hideLoading();", null);
                        Toast.makeText(this, "Cannot open file: " + e.getMessage(), Toast.LENGTH_LONG).show();
                    }
                });
            }
        }).start();
    }

    private String getFileNameFromUri(Uri uri) {
        String name = null;
        if ("content".equalsIgnoreCase(uri.getScheme())) {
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
        }
        if (name == null || name.trim().isEmpty()) {
            String last = uri.getLastPathSegment();
            if (last != null) {
                int slash = last.lastIndexOf('/');
                name = slash >= 0 ? last.substring(slash + 1) : last;
            }
        }
        return (name == null || name.trim().isEmpty()) ? "Document" : name;
    }

    private long getFileSizeFromUri(Uri uri) {
        if ("file".equalsIgnoreCase(uri.getScheme()) && uri.getPath() != null) {
            return new File(uri.getPath()).length();
        }
        long size = 0;
        Cursor cursor = null;
        try {
            cursor = getContentResolver().query(uri, null, null, null, null);
            if (cursor != null && cursor.moveToFirst()) {
                int idx = cursor.getColumnIndex(OpenableColumns.SIZE);
                if (idx >= 0) size = cursor.getLong(idx);
            }
        } catch (Exception ignored) {
        } finally {
            if (cursor != null) cursor.close();
        }
        return size;
    }

    private String sanitizeFileName(String name) {
        if (name == null || name.trim().isEmpty()) return "MICAH_Document.txt";
        return name.replaceAll("[\\\\/:*?\"<>|]", "_").trim();
    }
    private class AndroidBridge {

        @JavascriptInterface
        public void markJsReady() {
            jsReady = true;
            boolean hasPending;
            synchronized (pendingLock) { hasPending = (pendingNativeJson != null); }
            if (hasPending) notifyJsCheckPending();
        }

        @JavascriptInterface
        public String consumePendingNativeOpen() {
            synchronized (pendingLock) {
                String out = pendingNativeJson;
                pendingNativeJson = null;
                return out == null ? "" : out;
            }
        }

        @JavascriptInterface
        public void openNativeDocumentPicker() {
            runOnUiThread(() -> {
                Intent intent = new Intent(Intent.ACTION_OPEN_DOCUMENT);
                intent.addCategory(Intent.CATEGORY_OPENABLE);
                intent.setType("*/*");
                intent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION);
                try {
                    nativeDocPickerLauncher.launch(intent);
                } catch (Exception e) {
                    Toast.makeText(MainActivity.this, "Cannot open file picker", Toast.LENGTH_SHORT).show();
                }
            });
        }

        @JavascriptInterface
        public void openNativeUri(String uriStr) {
            if (uriStr == null || uriStr.trim().isEmpty()) return;
            deliverUriToWebView(Uri.parse(uriStr), true);
        }

        @JavascriptInterface
        public void closeNativePdf() {
            if (System.currentTimeMillis() - lastPdfOpenedAt < 1500) return;
            closeNativePdfInternal();
        }

        @JavascriptInterface
        public String saveCurrentNativeFile(String customName) {
            JSONObject res = new JSONObject();
            try {
                String safeName = sanitizeFileName((customName == null || customName.trim().isEmpty()) ? currentNativeName : customName);
                String safeMime = (currentNativeMime == null || currentNativeMime.isEmpty()) ? "application/octet-stream" : currentNativeMime;
                String savedPath;

                try (InputStream in = openCurrentNativeInputStream()) {
                    if (in == null) throw new Exception("No active file stream");
                    byte[] buf = new byte[65536];
                    int n;
                    if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
                        ContentValues values = new ContentValues();
                        values.put(MediaStore.Downloads.DISPLAY_NAME, safeName);
                        values.put(MediaStore.Downloads.MIME_TYPE, safeMime);
                        values.put(MediaStore.Downloads.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/MICAH Office");
                        Uri outUri = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, values);
                        if (outUri == null) throw new Exception("MediaStore insert failed");
                        try (OutputStream out = getContentResolver().openOutputStream(outUri)) {
                            if (out == null) throw new Exception("Cannot open output stream");
                            while ((n = in.read(buf)) != -1) out.write(buf, 0, n);
                        }
                        savedPath = "Downloads/MICAH Office/" + safeName;
                    } else {
                        File dir = new File(Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS), "MICAH Office");
                        if (!dir.exists() && !dir.mkdirs()) {
                            dir = new File(getExternalFilesDir(Environment.DIRECTORY_DOWNLOADS), "MICAH Office");
                            dir.mkdirs();
                        }
                        File outFile = new File(dir, safeName);
                        try (FileOutputStream fos = new FileOutputStream(outFile)) {
                            while ((n = in.read(buf)) != -1) fos.write(buf, 0, n);
                        }
                        savedPath = outFile.getAbsolutePath();
                    }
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
        public void shareCurrentNativeFile() {
            new Thread(() -> {
                try {
                    String safeName = sanitizeFileName(currentNativeName);
                    String safeMime = (currentNativeMime == null || currentNativeMime.isEmpty()) ? "*/*" : currentNativeMime;
                    File shareDir = new File(getCacheDir(), "shared");
                    if (!shareDir.exists()) shareDir.mkdirs();
                    File file = new File(shareDir, safeName);
                    try (InputStream in = openCurrentNativeInputStream();
                         FileOutputStream fos = new FileOutputStream(file)) {
                        if (in == null) throw new Exception("No active file");
                        byte[] buf = new byte[65536];
                        int n;
                        while ((n = in.read(buf)) != -1) fos.write(buf, 0, n);
                    }
                    Uri shareUri = FileProvider.getUriForFile(MainActivity.this, getPackageName() + ".fileprovider", file);
                    Intent shareIntent = new Intent(Intent.ACTION_SEND);
                    shareIntent.setType(safeMime);
                    shareIntent.putExtra(Intent.EXTRA_STREAM, shareUri);
                    shareIntent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                    runOnUiThread(() -> startActivity(Intent.createChooser(shareIntent, "Share via MICAH Office")));
                } catch (Exception e) {
                    runOnUiThread(() -> Toast.makeText(MainActivity.this, "Share failed: " + e.getMessage(), Toast.LENGTH_SHORT).show());
                }
            }).start();
        }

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
                info.put("version", "1.0.0");
                info.put("sdk", Build.VERSION.SDK_INT);
                info.put("device", Build.MANUFACTURER + " " + Build.MODEL);
            } catch (Exception ignored) {}
            return info.toString();
        }
    }
}

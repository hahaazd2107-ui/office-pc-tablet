package com.pcoffice.android

import android.annotation.SuppressLint
import android.app.Activity
import android.content.Intent
import android.graphics.Bitmap
import android.graphics.BitmapFactory
import android.net.Uri
import android.os.Bundle
import android.provider.OpenableColumns
import android.util.Base64
import android.view.ViewGroup
import android.webkit.ValueCallback
import android.webkit.WebChromeClient
import android.webkit.WebResourceRequest
import android.webkit.WebResourceResponse
import android.webkit.WebSettings
import android.webkit.WebView
import android.webkit.WebViewClient
import android.widget.Toast
import androidx.webkit.WebViewAssetLoader
import org.json.JSONObject
import java.io.ByteArrayOutputStream
import kotlin.math.max
import kotlin.math.roundToInt

class MainActivity : Activity() {

    private lateinit var webView: WebView
    private var nativeBridge: NativeBridge? = null
    private var pendingExportBytes: ByteArray? = null
    private var pendingImageCallbackId: String? = null
    private var fileChooserCallback: ValueCallback<Array<Uri>>? = null

    companion object {
        private const val REQ_EXPORT = 1001
        private const val REQ_IMPORT = 1002
        private const val REQ_IMAGE = 1003
        private const val REQ_FILE_CHOOSER = 1004
        private const val APP_URL = "https://appassets.androidplatform.net/assets/office/index.html"
    }

    @SuppressLint("SetJavaScriptEnabled")
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)

        webView = WebView(this).apply {
            layoutParams = ViewGroup.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.MATCH_PARENT
            )
        }
        setContentView(webView)

        val assetLoader = WebViewAssetLoader.Builder()
            .addPathHandler("/assets/", WebViewAssetLoader.AssetsPathHandler(this))
            .build()

        webView.settings.apply {
            javaScriptEnabled = true
            domStorageEnabled = true
            databaseEnabled = true
            allowFileAccess = false
            allowContentAccess = true
            builtInZoomControls = false
            displayZoomControls = false
            useWideViewPort = true
            loadWithOverviewMode = true
            cacheMode = WebSettings.LOAD_DEFAULT
            mediaPlaybackRequiresUserGesture = false
            setSupportMultipleWindows(false)
            textZoom = 100
        }

        webView.webViewClient = object : WebViewClient() {
            override fun shouldInterceptRequest(
                view: WebView,
                request: WebResourceRequest
            ): WebResourceResponse? {
                return assetLoader.shouldInterceptRequest(request.url)
            }

            override fun shouldOverrideUrlLoading(
                view: WebView,
                request: WebResourceRequest
            ): Boolean {
                val url = request.url.toString()
                return !url.startsWith("https://appassets.androidplatform.net/")
            }
        }

        webView.webChromeClient = object : WebChromeClient() {
            override fun onShowFileChooser(
                view: WebView?,
                callback: ValueCallback<Array<Uri>>?,
                params: FileChooserParams?
            ): Boolean {
                fileChooserCallback?.onReceiveValue(null)
                fileChooserCallback = callback
                return try {
                    val intent = params?.createIntent() ?: Intent(Intent.ACTION_GET_CONTENT).apply {
                        addCategory(Intent.CATEGORY_OPENABLE)
                        type = "*/*"
                    }
                    startActivityForResult(intent, REQ_FILE_CHOOSER)
                    true
                } catch (_: Exception) {
                    fileChooserCallback = null
                    false
                }
            }
        }

        nativeBridge = NativeBridge(this, webView)
        webView.addJavascriptInterface(nativeBridge!!, "NativeOffice")
        webView.loadUrl(APP_URL)
    }

    fun launchExportDocument(fileName: String, mimeType: String, bytes: ByteArray) {
        pendingExportBytes = bytes
        val safeName = fileName.replace(Regex("[\\\\/:*?\"<>|]"), "_").ifBlank { "OfficeDocument.doc" }
        val intent = Intent(Intent.ACTION_CREATE_DOCUMENT).apply {
            addCategory(Intent.CATEGORY_OPENABLE)
            type = mimeType.ifBlank { "application/octet-stream" }
            putExtra(Intent.EXTRA_TITLE, safeName)
        }
        try {
            startActivityForResult(intent, REQ_EXPORT)
        } catch (e: Exception) {
            pendingExportBytes = null
            Toast.makeText(this, "Không thể mở trình lưu tệp: ${e.message}", Toast.LENGTH_SHORT).show()
        }
    }

    fun launchImportDocument() {
        val intent = Intent(Intent.ACTION_OPEN_DOCUMENT).apply {
            addCategory(Intent.CATEGORY_OPENABLE)
            type = "*/*"
        }
        try {
            startActivityForResult(intent, REQ_IMPORT)
        } catch (e: Exception) {
            Toast.makeText(this, "Không thể mở trình chọn tệp: ${e.message}", Toast.LENGTH_SHORT).show()
        }
    }

    fun launchImagePicker(callbackId: String) {
        pendingImageCallbackId = callbackId
        val intent = Intent(Intent.ACTION_GET_CONTENT).apply {
            addCategory(Intent.CATEGORY_OPENABLE)
            type = "image/*"
        }
        try {
            startActivityForResult(Intent.createChooser(intent, "Chọn hình ảnh"), REQ_IMAGE)
        } catch (e: Exception) {
            pendingImageCallbackId = null
            Toast.makeText(this, "Không thể mở thư viện ảnh: ${e.message}", Toast.LENGTH_SHORT).show()
        }
    }

    @Deprecated("Deprecated in Java")
    override fun onActivityResult(requestCode: Int, resultCode: Int, data: Intent?) {
        super.onActivityResult(requestCode, resultCode, data)

        if (requestCode == REQ_FILE_CHOOSER) {
            val uris = if (resultCode == RESULT_OK && data?.data != null) arrayOf(data.data!!) else null
            fileChooserCallback?.onReceiveValue(uris)
            fileChooserCallback = null
            return
        }

        if (resultCode != RESULT_OK || data?.data == null) {
            if (requestCode == REQ_EXPORT) pendingExportBytes = null
            if (requestCode == REQ_IMAGE) pendingImageCallbackId = null
            return
        }

        val uri = data.data!!

        when (requestCode) {
            REQ_EXPORT -> {
                val bytes = pendingExportBytes
                pendingExportBytes = null
                if (bytes != null) {
                    Thread {
                        try {
                            contentResolver.openOutputStream(uri)?.use { out ->
                                out.write(bytes)
                                out.flush()
                            }
                            runOnUiThread {
                                Toast.makeText(this, "Đã lưu tệp ra máy tính bảng", Toast.LENGTH_SHORT).show()
                            }
                        } catch (e: Exception) {
                            runOnUiThread {
                                Toast.makeText(this, "Lỗi khi lưu tệp: ${e.message}", Toast.LENGTH_LONG).show()
                            }
                        }
                    }.start()
                }
            }

            REQ_IMPORT -> {
                Thread {
                    try {
                        val fileName = getDisplayName(uri) ?: "imported_file.txt"
                        val content = contentResolver.openInputStream(uri)?.bufferedReader(Charsets.UTF_8)?.use {
                            it.readText()
                        } ?: ""
                        val js = "window.__onNativeFileImported && window.__onNativeFileImported(${JSONObject.quote(fileName)}, ${JSONObject.quote(content)})"
                        runOnUiThread { webView.evaluateJavascript(js, null) }
                    } catch (e: Exception) {
                        runOnUiThread {
                            Toast.makeText(this, "Không thể đọc tệp: ${e.message}", Toast.LENGTH_LONG).show()
                        }
                    }
                }.start()
            }

            REQ_IMAGE -> {
                val cbId = pendingImageCallbackId ?: return
                pendingImageCallbackId = null
                Thread {
                    try {
                        val dataUri = decodeAndDownscaleImage(uri, 1400)
                        if (dataUri != null) {
                            val js = "window.__onNativeImagePicked && window.__onNativeImagePicked(${JSONObject.quote(cbId)}, ${JSONObject.quote(dataUri)})"
                            runOnUiThread { webView.evaluateJavascript(js, null) }
                        } else {
                            runOnUiThread {
                                Toast.makeText(this, "Không thể xử lý hình ảnh này", Toast.LENGTH_SHORT).show()
                            }
                        }
                    } catch (e: Exception) {
                        runOnUiThread {
                            Toast.makeText(this, "Lỗi chèn ảnh: ${e.message}", Toast.LENGTH_SHORT).show()
                        }
                    }
                }.start()
            }
        }
    }

    private fun getDisplayName(uri: Uri): String? {
        return try {
            contentResolver.query(uri, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)?.use { cursor ->
                if (cursor.moveToFirst()) {
                    val idx = cursor.getColumnIndex(OpenableColumns.DISPLAY_NAME)
                    if (idx >= 0) cursor.getString(idx) else null
                } else null
            }
        } catch (_: Exception) {
            null
        }
    }

    private fun decodeAndDownscaleImage(uri: Uri, maxDim: Int): String? {
        val bounds = BitmapFactory.Options().apply { inJustDecodeBounds = true }
        contentResolver.openInputStream(uri)?.use { BitmapFactory.decodeStream(it, null, bounds) }
        if (bounds.outWidth <= 0 || bounds.outHeight <= 0) return null

        var sample = 1
        while (max(bounds.outWidth, bounds.outHeight) / sample > maxDim * 2) {
            sample *= 2
        }

        val decodeOpts = BitmapFactory.Options().apply { inSampleSize = sample }
        val decoded = contentResolver.openInputStream(uri)?.use {
            BitmapFactory.decodeStream(it, null, decodeOpts)
        } ?: return null

        val largest = max(decoded.width, decoded.height)
        val finalBitmap = if (largest > maxDim) {
            val scale = maxDim.toFloat() / largest.toFloat()
            val w = (decoded.width * scale).roundToInt().coerceAtLeast(1)
            val h = (decoded.height * scale).roundToInt().coerceAtLeast(1)
            Bitmap.createScaledBitmap(decoded, w, h, true).also {
                if (it !== decoded) decoded.recycle()
            }
        } else {
            decoded
        }

        val hasAlpha = finalBitmap.hasAlpha()
        val out = ByteArrayOutputStream()
        val mime = if (hasAlpha) {
            finalBitmap.compress(Bitmap.CompressFormat.PNG, 95, out)
            "image/png"
        } else {
            finalBitmap.compress(Bitmap.CompressFormat.JPEG, 82, out)
            "image/jpeg"
        }
        finalBitmap.recycle()

        val encoded = Base64.encodeToString(out.toByteArray(), Base64.NO_WRAP)
        return "data:$mime;base64,$encoded"
    }

    override fun onPause() {
        super.onPause()
        if (::webView.isInitialized) {
            webView.evaluateJavascript("window.__flushAutoSave && window.__flushAutoSave()", null)
        }
    }

    @Deprecated("Deprecated in Java")
    override fun onBackPressed() {
        if (::webView.isInitialized) {
            webView.evaluateJavascript("window.__handleAndroidBack ? window.__handleAndroidBack() : 'exit'") { result ->
                val clean = result?.trim('"') ?: "exit"
                if (clean == "exit") {
                    super.onBackPressed()
                }
            }
        } else {
            super.onBackPressed()
        }
    }

    override fun onDestroy() {
        nativeBridge?.shutdown()
        if (::webView.isInitialized) {
            webView.destroy()
        }
        super.onDestroy()
    }
}

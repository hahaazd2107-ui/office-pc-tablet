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
import android.view.KeyEvent
import android.view.MotionEvent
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
import java.io.File
import kotlin.math.max
import kotlin.math.roundToInt

class MainActivity : Activity() {

    private lateinit var webView: WebView
    private var nativeBridge: NativeBridge? = null
    private var pendingExportBytes: ByteArray? = null
    private var pendingImageCallbackId: String? = null
    private var fileChooserCallback: ValueCallback<Array<Uri>>? = null
    private var pageLoaded = false
    private var pendingViewUri: Uri? = null
    private var barrelHeld = false
    private var tailEraserActive = false

    val blobsDir: File by lazy {
        File(filesDir, "blobs").apply { if (!exists()) mkdirs() }
    }

    companion object {
        private const val REQ_EXPORT = 1001
        private const val REQ_IMPORT = 1002
        private const val REQ_IMAGE = 1003
        private const val REQ_FILE_CHOOSER = 1004
        private const val MAX_IMPORT_BYTES = 80L * 1024L * 1024L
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
            .addPathHandler("/blobs/", WebViewAssetLoader.InternalStoragePathHandler(this, blobsDir))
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

            override fun onPageFinished(view: WebView?, url: String?) {
                super.onPageFinished(view, url)
                pageLoaded = true
                val pending = pendingViewUri
                pendingViewUri = null
                if (pending != null) {
                    stageUriAndDispatchToJs(pending)
                }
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
        handleViewIntent(intent)
        webView.loadUrl(APP_URL)
    }

    override fun onNewIntent(intent: Intent?) {
        super.onNewIntent(intent)
        if (intent != null) {
            setIntent(intent)
            handleViewIntent(intent)
        }
    }

    private fun handleViewIntent(intent: Intent?) {
        if (intent?.action == Intent.ACTION_VIEW) {
            val uri = intent.data ?: return
            if (pageLoaded) {
                stageUriAndDispatchToJs(uri)
            } else {
                pendingViewUri = uri
            }
        }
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
                stageUriAndDispatchToJs(uri)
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

    private fun stageUriAndDispatchToJs(uri: Uri) {
        Thread {
            val fileName = getDisplayName(uri) ?: "imported_file"
            var destFile: File? = null
            try {
                val mimeType = contentResolver.getType(uri) ?: ""
                val inputStream = contentResolver.openInputStream(uri)
                if (inputStream == null) {
                    notifyImportError(fileName, "Không thể mở luồng đọc tệp từ thiết bị.")
                    return@Thread
                }

                val blobName = "blob_${System.currentTimeMillis()}_${(1000..9999).random()}.bin"
                destFile = File(blobsDir, blobName)
                val magicBuf = ByteArray(16)
                var magicLen = 0
                var totalBytes = 0L
                val buffer = ByteArray(64 * 1024)

                inputStream.use { input ->
                    destFile.outputStream().use { out ->
                        while (true) {
                            val read = input.read(buffer)
                            if (read <= 0) break
                            totalBytes += read
                            if (totalBytes > MAX_IMPORT_BYTES) {
                                destFile.delete()
                                notifyImportError(fileName, "Tệp vượt quá giới hạn dung lượng 80 MB.")
                                return@Thread
                            }
                            if (magicLen < 16) {
                                val take = minOf(16 - magicLen, read)
                                System.arraycopy(buffer, 0, magicBuf, magicLen, take)
                                magicLen += take
                            }
                            out.write(buffer, 0, read)
                        }
                        out.flush()
                    }
                }

                val magicHex = magicBuf.copyOf(magicLen).joinToString("") { "%02x".format(it) }
                val payload = JSONObject().apply {
                    put("fileName", fileName)
                    put("mimeType", mimeType)
                    put("byteSize", totalBytes)
                    put("magicHex", magicHex)
                    put("blobName", blobName)
                    put("blobUrl", "https://appassets.androidplatform.net/blobs/$blobName")
                }
                val js = "window.OfficeFileDispatcher && window.OfficeFileDispatcher.dispatchNativeStaged($payload)"
                runOnUiThread { webView.evaluateJavascript(js, null) }
            } catch (e: Exception) {
                try { destFile?.delete() } catch (_: Exception) {}
                notifyImportError(fileName, e.message ?: "Không thể đọc tệp từ thiết bị.")
            }
        }.start()
    }

    private fun notifyImportError(fileName: String, message: String) {
        val js = "window.OfficeFileDispatcher && window.OfficeFileDispatcher.showImportError(" +
            "${JSONObject.quote(fileName)}, ${JSONObject.quote(message)})"
        runOnUiThread { webView.evaluateJavascript(js, null) }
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
        val mimeHint = contentResolver.getType(uri)?.lowercase() ?: ""
        val nameHint = getDisplayName(uri)?.lowercase() ?: ""
        if (mimeHint.contains("svg") || nameHint.endsWith(".svg")) {
            val rawBytes = contentResolver.openInputStream(uri)?.use { it.readBytes() } ?: return null
            if (rawBytes.size > 5 * 1024 * 1024) return null
            val safeSvg = String(rawBytes, Charsets.UTF_8)
                .replace(Regex("<script[\\s\\S]*?</script>", RegexOption.IGNORE_CASE), "")
                .replace(Regex("\\bon[a-z]+\\s*=\\s*\"[^\"]*\"", RegexOption.IGNORE_CASE), "")
            val encoded = Base64.encodeToString(safeSvg.toByteArray(Charsets.UTF_8), Base64.NO_WRAP)
            return "data:image/svg+xml;base64,$encoded"
        }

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

    private fun notifyStylusEvent(kind: String, state: String) {
        if (!pageLoaded || !::webView.isInitialized) return
        val js = "window.OfficeInk && window.OfficeInk.onNativeStylusEvent && window.OfficeInk.onNativeStylusEvent(${JSONObject.quote(kind)}, ${JSONObject.quote(state)})"
        webView.post { webView.evaluateJavascript(js, null) }
    }

    override fun dispatchKeyEvent(event: KeyEvent): Boolean {
        if (pageLoaded && event.action == KeyEvent.ACTION_DOWN && event.repeatCount == 0) {
            when (event.keyCode) {
                308 -> notifyStylusEvent("primary_click", "down")   // KEYCODE_STYLUS_BUTTON_PRIMARY
                309 -> notifyStylusEvent("secondary_click", "down") // KEYCODE_STYLUS_BUTTON_SECONDARY
                311 -> notifyStylusEvent("tail_eraser", "down")     // KEYCODE_STYLUS_BUTTON_TAIL
            }
        } else if (pageLoaded && event.action == KeyEvent.ACTION_UP && event.keyCode == 311) {
            notifyStylusEvent("tail_eraser", "up")
        }
        return super.dispatchKeyEvent(event)
    }

    override fun dispatchTouchEvent(ev: MotionEvent): Boolean {
        if (pageLoaded && ev.pointerCount > 0) {
            val action = ev.actionMasked
            val isEnded = action == MotionEvent.ACTION_UP || action == MotionEvent.ACTION_CANCEL
            val toolType = ev.getToolType(0)

            val nextTail = !isEnded && toolType == MotionEvent.TOOL_TYPE_ERASER
            if (nextTail != tailEraserActive) {
                tailEraserActive = nextTail
                notifyStylusEvent("tail_eraser", if (nextTail) "down" else "up")
            }

            val isStylus = toolType == MotionEvent.TOOL_TYPE_STYLUS
            val btnHeld = (ev.buttonState and MotionEvent.BUTTON_STYLUS_PRIMARY) != 0
            val nextBarrel = !isEnded && isStylus && btnHeld
            if (nextBarrel != barrelHeld) {
                barrelHeld = nextBarrel
                notifyStylusEvent("barrel_hold", if (nextBarrel) "down" else "up")
            }
        }
        return super.dispatchTouchEvent(ev)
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

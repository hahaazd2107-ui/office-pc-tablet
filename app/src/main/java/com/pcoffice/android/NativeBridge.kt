package com.pcoffice.android

import android.content.ClipData
import android.content.ClipboardManager
import android.content.Context
import android.content.Intent
import android.graphics.Bitmap
import android.graphics.BitmapFactory
import android.graphics.Color
import android.net.ConnectivityManager
import android.net.NetworkCapabilities
import android.net.Uri
import android.print.PrintAttributes
import android.print.PrintManager
import android.speech.tts.TextToSpeech
import android.util.Base64
import android.webkit.JavascriptInterface
import android.webkit.WebView
import android.widget.Toast
import androidx.core.content.FileProvider
import org.json.JSONObject
import java.io.ByteArrayOutputStream
import java.io.File
import java.net.HttpURLConnection
import java.net.SocketTimeoutException
import java.net.URL
import java.net.UnknownHostException
import java.util.Locale
import java.util.concurrent.ConcurrentHashMap
import java.util.concurrent.CountDownLatch
import java.util.concurrent.Executors
import java.util.concurrent.Future
import java.util.concurrent.TimeUnit
import kotlin.math.max
import kotlin.math.roundToInt

class NativeBridge(
    private val activity: MainActivity,
    private val webView: WebView
) {
    private val workspaceFile = File(activity.filesDir, "office_workspace_v2.json")
    private val workspaceTmp = File(activity.filesDir, "office_workspace_v2.json.tmp")
    private val aiConfigFile = File(activity.filesDir, "office_ai_config.json")
    private val aiConfigTmp = File(activity.filesDir, "office_ai_config.json.tmp")

    private var tts: TextToSpeech? = null
    private var ttsReady = false

    private val httpExecutor = Executors.newCachedThreadPool()
    private val activeConnections = ConcurrentHashMap<String, HttpURLConnection>()
    private val activeFutures = ConcurrentHashMap<String, Future<*>>()
    private val cancelledReqIds = ConcurrentHashMap.newKeySet<String>()

    private fun ensureTts(onReady: () -> Unit) {
        if (tts != null && ttsReady) {
            onReady()
            return
        }
        tts = TextToSpeech(activity.applicationContext) { status ->
            if (status == TextToSpeech.SUCCESS) {
                val vi = Locale("vi", "VN")
                val res = tts?.setLanguage(vi)
                if (res == TextToSpeech.LANG_MISSING_DATA || res == TextToSpeech.LANG_NOT_SUPPORTED) {
                    tts?.setLanguage(Locale.getDefault())
                }
                ttsReady = true
                onReady()
            } else {
                showToast("Thiết bị chưa bật bộ đọc giọng nói (TTS)")
            }
        }
    }

    fun shutdown() {
        try {
            activeConnections.values.forEach { conn ->
                try { conn.disconnect() } catch (_: Exception) {}
            }
            activeFutures.values.forEach { f -> f.cancel(true) }
            activeConnections.clear()
            activeFutures.clear()
            httpExecutor.shutdownNow()
        } catch (_: Exception) {
        }
        try {
            tts?.stop()
            tts?.shutdown()
            tts = null
            ttsReady = false
        } catch (_: Exception) {
        }
    }

    @JavascriptInterface
    fun isNative(): Boolean = true

    @JavascriptInterface
    fun loadWorkspaceJson(): String {
        return try {
            if (workspaceFile.exists()) workspaceFile.readText(Charsets.UTF_8) else ""
        } catch (_: Exception) {
            ""
        }
    }

    @JavascriptInterface
    fun saveWorkspaceJson(json: String): Boolean {
        return synchronized(this) {
            try {
                workspaceTmp.writeText(json, Charsets.UTF_8)
                if (!workspaceTmp.renameTo(workspaceFile)) {
                    workspaceFile.writeText(json, Charsets.UTF_8)
                    workspaceTmp.delete()
                }
                true
            } catch (_: Exception) {
                false
            }
        }
    }

    @JavascriptInterface
    fun loadAiConfigJson(): String {
        return try {
            if (aiConfigFile.exists()) aiConfigFile.readText(Charsets.UTF_8) else ""
        } catch (_: Exception) {
            ""
        }
    }

    @JavascriptInterface
    fun saveAiConfigJson(json: String): Boolean {
        return synchronized(aiConfigFile) {
            try {
                aiConfigTmp.writeText(json, Charsets.UTF_8)
                if (!aiConfigTmp.renameTo(aiConfigFile)) {
                    aiConfigFile.writeText(json, Charsets.UTF_8)
                    aiConfigTmp.delete()
                }
                true
            } catch (_: Exception) {
                false
            }
        }
    }

    @JavascriptInterface
    fun isNetworkOnline(): Boolean {
        return try {
            val cm = activity.getSystemService(Context.CONNECTIVITY_SERVICE) as? ConnectivityManager
                ?: return true
            val net = cm.activeNetwork ?: return false
            val caps = cm.getNetworkCapabilities(net) ?: return false
            caps.hasCapability(NetworkCapabilities.NET_CAPABILITY_INTERNET)
        } catch (_: Exception) {
            true
        }
    }

    @JavascriptInterface
    fun httpRequestAsync(
        reqId: String,
        urlString: String,
        method: String,
        headersJson: String,
        body: String
    ) {
        cancelledReqIds.remove(reqId)
        val future = httpExecutor.submit {
            var conn: HttpURLConnection? = null
            try {
                if (!isNetworkOnline()) {
                    deliverHttpResult(reqId, 0, "", "NETWORK_OFFLINE", "")
                    return@submit
                }
                val url = URL(urlString)
                conn = (url.openConnection() as HttpURLConnection).apply {
                    requestMethod = method.uppercase(Locale.US)
                    connectTimeout = 15000
                    readTimeout = 60000
                    useCaches = false
                    doInput = true
                }
                activeConnections[reqId] = conn

                if (headersJson.isNotBlank()) {
                    val hdrObj = JSONObject(headersJson)
                    val keys = hdrObj.keys()
                    while (keys.hasNext()) {
                        val k = keys.next()
                        conn.setRequestProperty(k, hdrObj.optString(k, ""))
                    }
                }

                if (method.equals("POST", ignoreCase = true) || method.equals("PUT", ignoreCase = true)) {
                    conn.doOutput = true
                    val bytes = body.toByteArray(Charsets.UTF_8)
                    conn.setFixedLengthStreamingMode(bytes.size)
                    conn.outputStream.use { out ->
                        out.write(bytes)
                        out.flush()
                    }
                }

                if (cancelledReqIds.contains(reqId)) {
                    deliverHttpResult(reqId, 0, "", "ABORTED", "")
                    return@submit
                }

                val status = conn.responseCode
                val retryAfter = conn.getHeaderField("Retry-After") ?: ""
                val stream = if (status in 200..299) conn.inputStream else conn.errorStream
                val respText = stream?.bufferedReader(Charsets.UTF_8)?.use { it.readText() } ?: ""

                if (cancelledReqIds.contains(reqId)) {
                    deliverHttpResult(reqId, 0, "", "ABORTED", "")
                } else {
                    deliverHttpResult(reqId, status, respText, "", retryAfter)
                }
            } catch (e: Exception) {
                val errCode = when {
                    cancelledReqIds.contains(reqId) || Thread.currentThread().isInterrupted -> "ABORTED"
                    e is UnknownHostException -> "NETWORK_OFFLINE"
                    e is SocketTimeoutException -> "NETWORK_TIMEOUT"
                    else -> e.message ?: "NETWORK_ERROR"
                }
                deliverHttpResult(reqId, 0, "", errCode, "")
            } finally {
                activeConnections.remove(reqId)
                activeFutures.remove(reqId)
                cancelledReqIds.remove(reqId)
                try { conn?.disconnect() } catch (_: Exception) {}
            }
        }
        activeFutures[reqId] = future
    }

    @JavascriptInterface
    fun cancelHttpRequest(reqId: String) {
        cancelledReqIds.add(reqId)
        try {
            activeConnections.remove(reqId)?.let { conn ->
                Thread {
                    try { conn.disconnect() } catch (_: Exception) {}
                }.start()
            }
            activeFutures.remove(reqId)?.cancel(true)
        } catch (_: Exception) {
        }
        deliverHttpResult(reqId, 0, "", "ABORTED", "")
    }

    private fun deliverHttpResult(
        reqId: String,
        status: Int,
        body: String,
        error: String,
        retryAfter: String
    ) {
        val js = "window.__onNativeHttpResponse && window.__onNativeHttpResponse(" +
            "${JSONObject.quote(reqId)}, $status, ${JSONObject.quote(body)}, " +
            "${JSONObject.quote(error)}, ${JSONObject.quote(retryAfter)})"
        activity.runOnUiThread {
            try {
                webView.evaluateJavascript(js, null)
            } catch (_: Exception) {
            }
        }
    }

    private fun deliverUrlDownloadResult(reqId: String, payload: JSONObject) {
        val js = "window.__onNativeUrlDownloaded && window.__onNativeUrlDownloaded(" +
            "${JSONObject.quote(reqId)}, $payload)"
        activity.runOnUiThread {
            try {
                webView.evaluateJavascript(js, null)
            } catch (_: Exception) {
            }
        }
    }

    private fun parseFileNameFromDisposition(disposition: String?): String {
        if (disposition.isNullOrBlank()) return ""
        return try {
            val utf8Match = Regex("""filename\*\s*=\s*UTF-8''([^;]+)""", RegexOption.IGNORE_CASE)
                .find(disposition)
            if (utf8Match != null) {
                java.net.URLDecoder.decode(utf8Match.groupValues[1].trim().trim('"'), "UTF-8")
            } else {
                val plainMatch = Regex("""filename\s*=\s*"?([^";]+)"?""", RegexOption.IGNORE_CASE)
                    .find(disposition)
                plainMatch?.groupValues?.get(1)?.trim() ?: ""
            }
        } catch (_: Exception) {
            ""
        }
    }

    private fun inferExtFromMime(mime: String): String {
        val m = mime.lowercase(Locale.US)
        return when {
            m.contains("wordprocessingml") -> ".docx"
            m.contains("presentationml") -> ".pptx"
            m.contains("pdf") -> ".pdf"
            m.contains("markdown") -> ".md"
            m.contains("csv") -> ".csv"
            m.contains("text/plain") -> ".txt"
            else -> ""
        }
    }

    @JavascriptInterface
    fun downloadUrlToBlobAsync(reqId: String, urlString: String, suggestedName: String) {
        cancelledReqIds.remove(reqId)
        val future = httpExecutor.submit {
            var conn: HttpURLConnection? = null
            var destFile: File? = null
            try {
                if (!isNetworkOnline()) {
                    deliverUrlDownloadResult(reqId, JSONObject().apply {
                        put("ok", false)
                        put("error", "Không có kết nối mạng. Vui lòng kiểm tra Wi-Fi/4G.")
                    })
                    return@submit
                }
                var currentUrl = urlString.trim()
                var status = 0
                var hops = 0
                while (hops < 6) {
                    if (cancelledReqIds.contains(reqId)) {
                        deliverUrlDownloadResult(reqId, JSONObject().apply {
                            put("ok", false); put("cancelled", true); put("error", "Đã hủy tải liên kết.")
                        })
                        return@submit
                    }
                    val url = URL(currentUrl)
                    val protocol = url.protocol.lowercase(Locale.US)
                    if (protocol != "http" && protocol != "https") {
                        deliverUrlDownloadResult(reqId, JSONObject().apply {
                            put("ok", false); put("error", "Chỉ hỗ trợ liên kết HTTP/HTTPS.")
                        })
                        return@submit
                    }
                    conn = (url.openConnection() as HttpURLConnection).apply {
                        requestMethod = "GET"
                        instanceFollowRedirects = false
                        connectTimeout = 15000
                        readTimeout = 60000
                        useCaches = false
                        setRequestProperty("User-Agent", "GehihiOfficePC/5.0 Android")
                    }
                    activeConnections[reqId] = conn
                    status = conn.responseCode
                    if (status in listOf(301, 302, 303, 307, 308)) {
                        val loc = conn.getHeaderField("Location")
                        try { conn.disconnect() } catch (_: Exception) {}
                        if (loc.isNullOrBlank()) break
                        currentUrl = URL(url, loc).toString()
                        hops++
                        continue
                    }
                    break
                }

                val activeConn = conn ?: throw Exception("Không thể mở kết nối tới liên kết.")
                if (status !in 200..299) {
                    val hint = when (status) {
                        401, 403 -> "Liên kết bị từ chối quyền truy cập (HTTP $status). Hãy bật chia sẻ \"Bất kỳ ai có liên kết\" trên Google Docs/Drive."
                        404 -> "Không tìm thấy tệp tại liên kết này (HTTP 404)."
                        else -> "Máy chủ trả về lỗi HTTP $status."
                    }
                    deliverUrlDownloadResult(reqId, JSONObject().apply {
                        put("ok", false); put("status", status); put("error", hint)
                    })
                    return@submit
                }

                val contentType = activeConn.contentType ?: ""
                val disposition = activeConn.getHeaderField("Content-Disposition")
                var fileName = parseFileNameFromDisposition(disposition).ifBlank { suggestedName.trim() }
                if (fileName.isBlank()) {
                    fileName = URL(currentUrl).path.substringAfterLast('/').ifBlank { "tai-lieu-tu-lien-ket" }
                }
                if (!fileName.contains('.')) {
                    fileName += inferExtFromMime(contentType)
                }

                val isGoogleLink = urlString.contains("google.com", ignoreCase = true)
                if (contentType.lowercase(Locale.US).contains("text/html") && isGoogleLink) {
                    deliverUrlDownloadResult(reqId, JSONObject().apply {
                        put("ok", false)
                        put("error", "Google yêu cầu đăng nhập để tải tệp này. Hãy mở tệp trên Google Docs/Drive → Chia sẻ → chọn \"Bất kỳ ai có đường liên kết (Người xem)\" rồi thử lại.")
                    })
                    return@submit
                }

                val blobName = "blob_${System.currentTimeMillis()}_${(1000..9999).random()}.bin"
                destFile = File(activity.blobsDir, blobName)
                val magicBuf = ByteArray(16)
                var magicLen = 0
                var totalBytes = 0L
                val buf = ByteArray(64 * 1024)
                val maxBytes = 80L * 1024L * 1024L

                activeConn.inputStream.use { input ->
                    destFile.outputStream().use { out ->
                        while (true) {
                            if (cancelledReqIds.contains(reqId)) {
                                throw InterruptedException("ABORTED")
                            }
                            val read = input.read(buf)
                            if (read <= 0) break
                            totalBytes += read
                            if (totalBytes > maxBytes) {
                                destFile.delete()
                                deliverUrlDownloadResult(reqId, JSONObject().apply {
                                    put("ok", false); put("error", "Tệp vượt quá giới hạn dung lượng 80 MB.")
                                })
                                return@submit
                            }
                            if (magicLen < 16) {
                                val take = minOf(16 - magicLen, read)
                                System.arraycopy(buf, 0, magicBuf, magicLen, take)
                                magicLen += take
                            }
                            out.write(buf, 0, read)
                        }
                        out.flush()
                    }
                }

                val magicHex = magicBuf.copyOf(magicLen).joinToString("") { "%02x".format(it) }
                deliverUrlDownloadResult(reqId, JSONObject().apply {
                    put("ok", true)
                    put("fileName", fileName)
                    put("mimeType", contentType)
                    put("byteSize", totalBytes)
                    put("magicHex", magicHex)
                    put("blobName", blobName)
                    put("blobUrl", "https://appassets.androidplatform.net/blobs/$blobName")
                })
            } catch (e: Exception) {
                try { destFile?.delete() } catch (_: Exception) {}
                val cancelled = cancelledReqIds.contains(reqId) || e is InterruptedException
                val errMsg = when {
                    cancelled -> "Đã hủy tải liên kết."
                    e is UnknownHostException -> "Không thể kết nối tới máy chủ. Kiểm tra mạng Wi-Fi/4G."
                    e is SocketTimeoutException -> "Quá thời gian chờ khi tải tệp từ liên kết."
                    else -> e.message ?: "Không thể tải tệp từ liên kết."
                }
                deliverUrlDownloadResult(reqId, JSONObject().apply {
                    put("ok", false); put("cancelled", cancelled); put("error", errMsg)
                })
            } finally {
                activeConnections.remove(reqId)
                activeFutures.remove(reqId)
                cancelledReqIds.remove(reqId)
                try { conn?.disconnect() } catch (_: Exception) {}
            }
        }
        activeFutures[reqId] = future
    }

    @JavascriptInterface
    fun speakText(text: String, rate: Float) {
        activity.runOnUiThread {
            val clean = text.trim()
            if (clean.isEmpty()) return@runOnUiThread
            ensureTts {
                try {
                    tts?.setSpeechRate(rate.coerceIn(0.5f, 2.0f))
                    val chunks = clean.chunked(3500)
                    chunks.forEachIndexed { idx, part ->
                        val mode = if (idx == 0) TextToSpeech.QUEUE_FLUSH else TextToSpeech.QUEUE_ADD
                        tts?.speak(part, mode, null, "office_tts_$idx")
                    }
                } catch (_: Exception) {
                }
            }
        }
    }

    @JavascriptInterface
    fun stopSpeaking() {
        activity.runOnUiThread {
            try { tts?.stop() } catch (_: Exception) {}
        }
    }

    @JavascriptInterface
    fun printDocument(title: String, landscape: Boolean) {
        activity.runOnUiThread {
            try {
                val safeTitle = title.replace(Regex("[\\\\/:*?\"<>|]"), "_").ifBlank { "Office_Document" }
                val printManager = activity.getSystemService(Context.PRINT_SERVICE) as? PrintManager
                    ?: run {
                        Toast.makeText(activity, "Không tìm thấy dịch vụ in trên thiết bị", Toast.LENGTH_SHORT).show()
                        return@runOnUiThread
                    }
                val adapter = webView.createPrintDocumentAdapter(safeTitle)
                val mediaSize = if (landscape) {
                    PrintAttributes.MediaSize.ISO_A4.asLandscape()
                } else {
                    PrintAttributes.MediaSize.ISO_A4.asPortrait()
                }
                val attrs = PrintAttributes.Builder()
                    .setMediaSize(mediaSize)
                    .setResolution(PrintAttributes.Resolution("pdf", "PDF", 300, 300))
                    .setMinMargins(PrintAttributes.Margins.NO_MARGINS)
                    .build()
                printManager.print(safeTitle, adapter, attrs)
            } catch (e: Exception) {
                Toast.makeText(activity, "Lỗi xuất PDF / In: ${e.message}", Toast.LENGTH_LONG).show()
            }
        }
    }

    @JavascriptInterface
    fun exportFileToDevice(fileName: String, mimeType: String, content: String, isBase64: Boolean) {
        Thread {
            val bytes = try {
                if (isBase64) Base64.decode(content, Base64.DEFAULT) else content.toByteArray(Charsets.UTF_8)
            } catch (_: Exception) {
                showToast("Không thể chuẩn bị dữ liệu tệp")
                return@Thread
            }
            activity.runOnUiThread {
                activity.launchExportDocument(fileName, mimeType, bytes)
            }
        }.start()
    }

    @JavascriptInterface
    fun importFileFromDevice() {
        activity.runOnUiThread {
            activity.launchImportDocument()
        }
    }

    @JavascriptInterface
    fun pickImageFromDevice(callbackId: String) {
        activity.runOnUiThread {
            activity.launchImagePicker(callbackId)
        }
    }

    @JavascriptInterface
    fun shareFile(fileName: String, mimeType: String, content: String) {
        activity.runOnUiThread {
            try {
                val safeName = fileName.replace(Regex("[\\\\/:*?\"<>|]"), "_").ifBlank { "document.doc" }
                val sharedDir = File(activity.cacheDir, "shared")
                if (!sharedDir.exists()) sharedDir.mkdirs()
                val outFile = File(sharedDir, safeName)
                outFile.writeText(content, Charsets.UTF_8)

                val uri = FileProvider.getUriForFile(
                    activity,
                    "com.pcoffice.android.fileprovider",
                    outFile
                )
                val shareIntent = Intent(Intent.ACTION_SEND).apply {
                    type = mimeType.ifBlank { "application/octet-stream" }
                    putExtra(Intent.EXTRA_STREAM, uri)
                    putExtra(Intent.EXTRA_SUBJECT, safeName)
                    addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
                }
                activity.startActivity(Intent.createChooser(shareIntent, "Chia sẻ $safeName"))
            } catch (e: Exception) {
                Toast.makeText(activity, "Không thể chia sẻ tệp: ${e.message}", Toast.LENGTH_LONG).show()
            }
        }
    }

    @JavascriptInterface
    fun shareBase64File(fileName: String, mimeType: String, base64Content: String) {
        Thread {
            try {
                val safeName = fileName.replace(Regex("[\\\\/:*?\"<>|]"), "_").ifBlank { "document.docx" }
                val bytes = Base64.decode(base64Content, Base64.DEFAULT)
                val sharedDir = File(activity.cacheDir, "shared").apply { if (!exists()) mkdirs() }
                val outFile = File(sharedDir, safeName)
                outFile.writeBytes(bytes)
                activity.runOnUiThread {
                    try {
                        val uri = FileProvider.getUriForFile(
                            activity,
                            "com.pcoffice.android.fileprovider",
                            outFile
                        )
                        val shareIntent = Intent(Intent.ACTION_SEND).apply {
                            type = mimeType.ifBlank { "application/octet-stream" }
                            putExtra(Intent.EXTRA_STREAM, uri)
                            putExtra(Intent.EXTRA_SUBJECT, safeName)
                            addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
                        }
                        activity.startActivity(Intent.createChooser(shareIntent, "Chia sẻ $safeName"))
                    } catch (e: Exception) {
                        Toast.makeText(activity, "Không thể chia sẻ tệp: ${e.message}", Toast.LENGTH_LONG).show()
                    }
                }
            } catch (e: Exception) {
                showToast("Không thể chuẩn bị tệp chia sẻ: ${e.message}")
            }
        }.start()
    }

    private fun resolveSafeBlob(blobName: String): File? {
        if (blobName.isBlank()) return null
        val safeBase = File(blobName).name
        if (safeBase.isBlank() || safeBase == "." || safeBase == "..") return null
        return File(activity.blobsDir, safeBase)
    }

    @JavascriptInterface
    fun deleteBlobFile(blobName: String): Boolean {
        return try {
            val f = resolveSafeBlob(blobName) ?: return false
            if (f.exists()) f.delete() else false
        } catch (_: Exception) {
            false
        }
    }

    @JavascriptInterface
    fun cloneBlobFile(srcBlobName: String): String {
        return try {
            val src = resolveSafeBlob(srcBlobName) ?: return ""
            if (!src.exists()) return ""
            val dstName = "blob_${System.currentTimeMillis()}_${(1000..9999).random()}.bin"
            val dst = File(activity.blobsDir, dstName)
            src.copyTo(dst, overwrite = true)
            dstName
        } catch (_: Exception) {
            ""
        }
    }

    @JavascriptInterface
    fun exportBlobToDevice(blobName: String, exportFileName: String, mimeType: String) {
        val src = resolveSafeBlob(blobName)
        if (src == null || !src.exists()) {
            showToast("Không tìm thấy tệp gốc để xuất.")
            return
        }
        Thread {
            try {
                val bytes = src.readBytes()
                activity.runOnUiThread {
                    activity.launchExportDocument(exportFileName, mimeType, bytes)
                }
            } catch (e: Exception) {
                showToast("Lỗi đọc tệp gốc: ${e.message}")
            }
        }.start()
    }

    @JavascriptInterface
    fun shareBlobFile(blobName: String, shareFileName: String, mimeType: String) {
        val src = resolveSafeBlob(blobName)
        if (src == null || !src.exists()) {
            showToast("Không tìm thấy tệp gốc để chia sẻ.")
            return
        }
        Thread {
            try {
                val safeName = shareFileName.replace(Regex("[\\\\/:*?\"<>|]"), "_").ifBlank { "document.pdf" }
                val sharedDir = File(activity.cacheDir, "shared")
                if (!sharedDir.exists()) sharedDir.mkdirs()
                val outFile = File(sharedDir, safeName)
                src.copyTo(outFile, overwrite = true)
                activity.runOnUiThread {
                    try {
                        val uri = FileProvider.getUriForFile(
                            activity,
                            "com.pcoffice.android.fileprovider",
                            outFile
                        )
                        val shareIntent = Intent(Intent.ACTION_SEND).apply {
                            type = mimeType.ifBlank { "application/pdf" }
                            putExtra(Intent.EXTRA_STREAM, uri)
                            putExtra(Intent.EXTRA_SUBJECT, safeName)
                            addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
                        }
                        activity.startActivity(Intent.createChooser(shareIntent, "Chia sẻ $safeName"))
                    } catch (e: Exception) {
                        Toast.makeText(activity, "Không thể chia sẻ tệp: ${e.message}", Toast.LENGTH_LONG).show()
                    }
                }
            } catch (e: Exception) {
                showToast("Không thể chuẩn bị tệp chia sẻ: ${e.message}")
            }
        }.start()
    }

    @JavascriptInterface
    fun writeClipboardHtml(plain: String, html: String): Boolean {
        return try {
            val latch = CountDownLatch(1)
            var ok = false
            activity.runOnUiThread {
                try {
                    val cm = activity.getSystemService(Context.CLIPBOARD_SERVICE) as? ClipboardManager
                    if (cm != null) {
                        val clip = if (html.isNotBlank()) {
                            ClipData.newHtmlText("Gehihi Office", plain, html)
                        } else {
                            ClipData.newPlainText("Gehihi Office", plain)
                        }
                        cm.setPrimaryClip(clip)
                        ok = true
                    }
                } catch (_: Exception) {
                } finally {
                    latch.countDown()
                }
            }
            latch.await(1500, TimeUnit.MILLISECONDS)
            ok
        } catch (_: Exception) {
            false
        }
    }

    @JavascriptInterface
    fun readClipboardJson(): String {
        val result = JSONObject()
        try {
            val latch = CountDownLatch(1)
            var clipUri: Uri? = null
            activity.runOnUiThread {
                try {
                    val cm = activity.getSystemService(Context.CLIPBOARD_SERVICE) as? ClipboardManager
                    val clip = cm?.primaryClip
                    if (clip != null && clip.itemCount > 0) {
                        val item = clip.getItemAt(0)
                        val html = item.htmlText
                        if (!html.isNullOrBlank()) result.put("html", html)
                        val txt = item.coerceToText(activity)?.toString() ?: ""
                        if (txt.isNotEmpty()) result.put("text", txt)
                        clipUri = item.uri
                    }
                } catch (_: Exception) {
                } finally {
                    latch.countDown()
                }
            }
            latch.await(1500, TimeUnit.MILLISECONDS)

            // If clipboard carries an image content:// URI, decode & compress on this background JS bridge thread
            val uri = clipUri
            if (uri != null) {
                val mime = try { activity.contentResolver.getType(uri) ?: "" } catch (_: Exception) { "" }
                if (mime.startsWith("image/")) {
                    activity.contentResolver.openInputStream(uri)?.use { stream ->
                        val bmp = BitmapFactory.decodeStream(stream)
                        if (bmp != null) {
                            val maxDim = 1600
                            val longest = max(bmp.width, bmp.height)
                            val scaled = if (longest > maxDim) {
                                val ratio = maxDim.toFloat() / longest.toFloat()
                                Bitmap.createScaledBitmap(
                                    bmp,
                                    max(1, (bmp.width * ratio).roundToInt()),
                                    max(1, (bmp.height * ratio).roundToInt()),
                                    true
                                )
                            } else bmp
                            val out = ByteArrayOutputStream()
                            scaled.compress(Bitmap.CompressFormat.PNG, 92, out)
                            val b64 = Base64.encodeToString(out.toByteArray(), Base64.NO_WRAP)
                            result.put("imageDataUri", "data:image/png;base64,$b64")
                            if (scaled !== bmp) scaled.recycle()
                            bmp.recycle()
                        }
                    }
                }
            }
        } catch (_: Exception) {
        }
        return result.toString()
    }

    @JavascriptInterface
    fun openExternalUrl(url: String) {
        activity.runOnUiThread {
            try {
                val clean = url.trim()
                if (clean.startsWith("http://") || clean.startsWith("https://") || clean.startsWith("mailto:")) {
                    activity.startActivity(Intent(Intent.ACTION_VIEW, Uri.parse(clean)))
                }
            } catch (e: Exception) {
                Toast.makeText(activity, "Không thể mở liên kết: ${e.message}", Toast.LENGTH_SHORT).show()
            }
        }
    }

    @JavascriptInterface
    fun showToast(msg: String) {
        activity.runOnUiThread {
            Toast.makeText(activity, msg, Toast.LENGTH_SHORT).show()
        }
    }

    @JavascriptInterface
    fun setStatusBarColor(hex: String) {
        activity.runOnUiThread {
            try {
                activity.window.statusBarColor = Color.parseColor(hex)
            } catch (_: Exception) {
            }
        }
    }
}

package com.pcoffice.android

import android.content.Context
import android.content.Intent
import android.graphics.Color
import android.net.ConnectivityManager
import android.net.NetworkCapabilities
import android.print.PrintAttributes
import android.print.PrintManager
import android.speech.tts.TextToSpeech
import android.util.Base64
import android.webkit.JavascriptInterface
import android.webkit.WebView
import android.widget.Toast
import androidx.core.content.FileProvider
import org.json.JSONObject
import java.io.File
import java.net.HttpURLConnection
import java.net.SocketTimeoutException
import java.net.URL
import java.net.UnknownHostException
import java.util.Locale
import java.util.concurrent.ConcurrentHashMap
import java.util.concurrent.Executors
import java.util.concurrent.Future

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
        val bytes = try {
            if (isBase64) Base64.decode(content, Base64.DEFAULT) else content.toByteArray(Charsets.UTF_8)
        } catch (_: Exception) {
            showToast("Không thể chuẩn bị dữ liệu tệp")
            return
        }
        activity.runOnUiThread {
            activity.launchExportDocument(fileName, mimeType, bytes)
        }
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

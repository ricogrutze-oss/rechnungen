package de.rico.belege

import android.annotation.SuppressLint
import android.app.Activity
import android.content.ContentValues
import android.content.Intent
import android.net.Uri
import android.os.Bundle
import android.provider.MediaStore
import android.provider.OpenableColumns
import android.util.Base64
import android.webkit.JavascriptInterface
import android.webkit.ValueCallback
import android.webkit.WebChromeClient
import android.webkit.WebResourceRequest
import android.webkit.WebResourceResponse
import android.webkit.WebView
import android.webkit.WebViewClient
import android.widget.Toast
import org.json.JSONObject
import android.provider.Settings
import androidx.core.content.FileProvider
import com.google.mlkit.vision.documentscanner.GmsDocumentScannerOptions
import com.google.mlkit.vision.documentscanner.GmsDocumentScanning
import com.google.mlkit.vision.documentscanner.GmsDocumentScanningResult
import java.io.File
import java.net.HttpURLConnection
import java.net.URL

/**
 * Belege – Android-Hülle.
 * Die Oberfläche (index.html) liegt in den Assets und wird unter einer festen https-Adresse
 * ausgeliefert, damit Speicher (IndexedDB) und Server-Aufrufe wie in einer echten Web-App funktionieren.
 */
class MainActivity : Activity() {

    private lateinit var web: WebView
    private var fileCallback: ValueCallback<Array<Uri>>? = null
    private var cameraUri: Uri? = null
    private var pageReady = false
    private var pendingShare: Intent? = null
    private var pendingAktion: String? = null

    companion object {
        private const val HOST = "appassets.androidplatform.net"
        private const val START = "https://$HOST/index.html"
        private const val REQ_FILE = 41
        private const val REQ_CAMERA = 42
        private const val REQ_SCAN = 43
    }

    @SuppressLint("SetJavaScriptEnabled")
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        web = WebView(this)
        setContentView(web)
        web.setBackgroundColor(0xFF000000.toInt())

        web.settings.apply {
            javaScriptEnabled = true
            domStorageEnabled = true
            databaseEnabled = true
            allowFileAccess = false
            allowContentAccess = true
            mediaPlaybackRequiresUserGesture = true
            setSupportZoom(false)
        }
        web.addJavascriptInterface(Bridge(), "AndroidBridge")

        web.webViewClient = object : WebViewClient() {
            override fun shouldInterceptRequest(view: WebView, req: WebResourceRequest): WebResourceResponse? {
                val u = req.url
                if (u.host != HOST) return null
                var path = (u.path ?: "/").trimStart('/')
                if (path.isEmpty()) path = "index.html"
                return try {
                    val mime = when (path.substringAfterLast('.', "").lowercase()) {
                        "html" -> "text/html"; "js" -> "application/javascript"; "css" -> "text/css"
                        "json" -> "application/json"; "svg" -> "image/svg+xml"; "png" -> "image/png"
                        else -> "application/octet-stream"
                    }
                    WebResourceResponse(mime, "utf-8", assets.open(path))
                } catch (e: Exception) {
                    WebResourceResponse("text/plain", "utf-8", 404, "Not Found", null, "".byteInputStream())
                }
            }

            override fun shouldOverrideUrlLoading(view: WebView, req: WebResourceRequest): Boolean {
                if (req.url.host == HOST) return false
                openExternal(req.url.toString())
                return true
            }

            override fun onPageFinished(view: WebView, url: String?) {
                pageReady = true
                pendingShare?.let { view.postDelayed({ deliverShare(it) }, 900) }
                pendingShare = null
                pendingAktion?.let { a -> view.postDelayed({ widgetAktion(a) }, 700) }
                pendingAktion = null
            }
        }

        web.webChromeClient = object : WebChromeClient() {
            override fun onShowFileChooser(view: WebView, cb: ValueCallback<Array<Uri>>, params: FileChooserParams): Boolean {
                fileCallback?.onReceiveValue(null)
                fileCallback = cb
                val wantsImage = params.acceptTypes.any { it.startsWith("image") }
                if (params.isCaptureEnabled && wantsImage) {
                    if (startCamera()) return true
                }
                return try {
                    val i = params.createIntent()
                    if (params.mode == FileChooserParams.MODE_OPEN_MULTIPLE) i.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true)
                    startActivityForResult(i, REQ_FILE)
                    true
                } catch (e: Exception) {
                    fileCallback = null
                    toast("Keine Datei-App gefunden")
                    false
                }
            }
        }

        if (savedInstanceState != null) web.restoreState(savedInstanceState) else web.loadUrl(START)
        handleShare(intent)
        handleWidget(intent)
    }

    /** Knöpfe im Widget: Scannen startet direkt den Dokumentenscanner, Suchen öffnet die Suche. */
    private fun handleWidget(i: Intent?) {
        val a = i?.action ?: return
        if (a != BelegeWidget.ACTION_SCAN && a != BelegeWidget.ACTION_SUCHE) return
        if (pageReady) widgetAktion(a) else pendingAktion = a
    }

    private fun widgetAktion(a: String) {
        if (a == BelegeWidget.ACTION_SCAN) startScanner()
        else web.evaluateJavascript("window.show && show('suche')", null)
    }

    private fun startCamera(): Boolean {
        return try {
            val values = ContentValues().apply {
                put(MediaStore.Images.Media.DISPLAY_NAME, "Beleg_${System.currentTimeMillis()}.jpg")
                put(MediaStore.Images.Media.MIME_TYPE, "image/jpeg")
                put(MediaStore.Images.Media.RELATIVE_PATH, "Pictures/Belege")
            }
            cameraUri = contentResolver.insert(MediaStore.Images.Media.EXTERNAL_CONTENT_URI, values)
            val i = Intent(MediaStore.ACTION_IMAGE_CAPTURE).putExtra(MediaStore.EXTRA_OUTPUT, cameraUri)
                .addFlags(Intent.FLAG_GRANT_WRITE_URI_PERMISSION or Intent.FLAG_GRANT_READ_URI_PERMISSION)
            startActivityForResult(i, REQ_CAMERA)
            true
        } catch (e: Exception) {
            cameraUri?.let { runCatching { contentResolver.delete(it, null, null) } }
            cameraUri = null
            false
        }
    }

    /** Google-Dokumentenscanner starten (Play-Dienste). Ergebnis seitenweise an die Oberfläche. */
    private fun startScanner() {
        val options = GmsDocumentScannerOptions.Builder()
            .setGalleryImportAllowed(true)
            .setPageLimit(20)
            .setResultFormats(GmsDocumentScannerOptions.RESULT_FORMAT_JPEG)
            .setScannerMode(GmsDocumentScannerOptions.SCANNER_MODE_FULL)
            .build()
        GmsDocumentScanning.getClient(options).getStartScanIntent(this)
            .addOnSuccessListener { sender ->
                try { startIntentSenderForResult(sender, REQ_SCAN, null, 0, 0, 0) }
                catch (e: Exception) { scanFehler(e.message) }
            }
            .addOnFailureListener { e -> scanFehler(e.message) }
    }

    private fun scanFehler(msg: String?) = runOnUiThread {
        web.evaluateJavascript("window.onScanFehler && window.onScanFehler(${JSONObject.quote(msg ?: "")})", null)
    }

    private fun scanErgebnis(data: Intent?) {
        val res = GmsDocumentScanningResult.fromActivityResultIntent(data) ?: return
        val pages = res.pages ?: return
        Thread {
            pages.forEachIndexed { i, page ->
                try {
                    val bytes = contentResolver.openInputStream(page.imageUri)?.use { it.readBytes() }
                    if (bytes != null) {
                        val url = "data:image/jpeg;base64," + Base64.encodeToString(bytes, Base64.NO_WRAP)
                        runOnUiThread { web.evaluateJavascript("window.onScanPage && window.onScanPage(${JSONObject.quote(url)}, ${i + 1}, ${pages.size})", null) }
                    }
                } catch (e: Exception) { scanFehler(e.message) }
            }
        }.start()
    }

    override fun onActivityResult(requestCode: Int, resultCode: Int, data: Intent?) {
        super.onActivityResult(requestCode, resultCode, data)
        if (requestCode == REQ_SCAN) { if (resultCode == RESULT_OK) scanErgebnis(data); return }
        val cb = fileCallback ?: return
        fileCallback = null
        when (requestCode) {
            REQ_CAMERA -> {
                val u = cameraUri
                cameraUri = null
                if (resultCode == RESULT_OK && u != null) cb.onReceiveValue(arrayOf(u))
                else { u?.let { runCatching { contentResolver.delete(it, null, null) } }; cb.onReceiveValue(null) }
            }
            REQ_FILE -> {
                if (resultCode != RESULT_OK || data == null) { cb.onReceiveValue(null); return }
                val clip = data.clipData
                val uris = if (clip != null) Array(clip.itemCount) { clip.getItemAt(it).uri }
                           else data.data?.let { arrayOf(it) }
                cb.onReceiveValue(uris)
            }
            else -> cb.onReceiveValue(null)
        }
    }

    override fun onNewIntent(intent: Intent) {
        super.onNewIntent(intent)
        setIntent(intent)
        handleShare(intent)
        handleWidget(intent)
    }

    private fun handleShare(i: Intent?) {
        if (i?.action != Intent.ACTION_SEND) return
        if (pageReady) deliverShare(i) else pendingShare = i
    }

    @Suppress("DEPRECATION")
    private fun deliverShare(i: Intent) {
        val uri: Uri = i.getParcelableExtra(Intent.EXTRA_STREAM) ?: return
        try {
            val mime = contentResolver.getType(uri) ?: i.type ?: "application/pdf"
            var name = "Beleg"
            contentResolver.query(uri, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)?.use {
                if (it.moveToFirst()) name = it.getString(0) ?: name
            }
            val bytes = contentResolver.openInputStream(uri)?.use { it.readBytes() } ?: return
            if (bytes.size > 15 * 1024 * 1024) { toast("Datei zu groß (max. 15 MB)"); return }
            val dataUrl = "data:$mime;base64," + Base64.encodeToString(bytes, Base64.NO_WRAP)
            val js = "window.onSharedFile && window.onSharedFile(${JSONObject.quote(name)}, ${JSONObject.quote(mime)}, ${JSONObject.quote(dataUrl)})"
            web.evaluateJavascript(js, null)
        } catch (e: Exception) {
            toast("Datei konnte nicht gelesen werden")
        }
    }

    @Deprecated("Deprecated in Java")
    override fun onBackPressed() {
        web.evaluateJavascript("(window.onAndroidBack && window.onAndroidBack()) ? 'true' : 'false'") { r ->
            if (r?.contains("true") != true) moveTaskToBack(true)
        }
    }

    override fun onSaveInstanceState(outState: Bundle) {
        super.onSaveInstanceState(outState)
        web.saveState(outState)
    }

    private fun openExternal(url: String) {
        try { startActivity(Intent(Intent.ACTION_VIEW, Uri.parse(url))) }
        catch (e: Exception) { toast("Keine App zum Öffnen gefunden") }
    }

    private fun toast(t: String) = runOnUiThread { Toast.makeText(this, t, Toast.LENGTH_LONG).show() }

    /** Lädt die neue APK herunter und startet die Installation. */
    private fun updateInstallieren(url: String) {
        if (!packageManager.canRequestPackageInstalls()) {
            toast("Bitte „Apps aus dieser Quelle zulassen“ aktivieren und dann erneut auf Installieren tippen")
            runOnUiThread { startActivity(Intent(Settings.ACTION_MANAGE_UNKNOWN_APP_SOURCES, Uri.parse("package:$packageName"))) }
            return
        }
        Thread {
            try {
                val dir = File(cacheDir, "updates").apply { mkdirs() }
                val ziel = File(dir, "Belege.apk")
                var con = URL(url).openConnection() as HttpURLConnection
                con.instanceFollowRedirects = true
                var hops = 0
                while (con.responseCode in 300..399 && hops++ < 5) {
                    val next = con.getHeaderField("Location"); con.disconnect()
                    con = URL(next).openConnection() as HttpURLConnection
                }
                val laenge = con.contentLengthLong
                var gelesen = 0L
                var letzte = -1
                con.inputStream.use { inp ->
                    ziel.outputStream().use { out ->
                        val buf = ByteArray(64 * 1024)
                        while (true) {
                            val n = inp.read(buf)
                            if (n < 0) break
                            out.write(buf, 0, n)
                            gelesen += n
                            val pct = if (laenge > 0) (gelesen * 100 / laenge).toInt() else -1
                            if (pct != letzte && pct % 5 == 0) {
                                letzte = pct
                                runOnUiThread { web.evaluateJavascript("window.onUpdateFortschritt && window.onUpdateFortschritt($pct)", null) }
                            }
                        }
                    }
                }
                con.disconnect()
                val uri = FileProvider.getUriForFile(this, "$packageName.files", ziel)
                val i = Intent(Intent.ACTION_VIEW).setDataAndType(uri, "application/vnd.android.package-archive")
                    .addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION or Intent.FLAG_ACTIVITY_NEW_TASK)
                runOnUiThread { startActivity(i) }
            } catch (e: Exception) {
                toast("Update fehlgeschlagen: ${e.message}")
                runOnUiThread { web.evaluateJavascript("window.onUpdateFortschritt && window.onUpdateFortschritt(-2)", null) }
            }
        }.start()
    }

    inner class Bridge {
        @JavascriptInterface
        fun scanDocument(): Boolean {
            runOnUiThread { startScanner() }
            return true
        }

        @JavascriptInterface
        fun getVersion(): String = try {
            val pi = packageManager.getPackageInfo(packageName, 0)
            pi.versionName + "|" + pi.longVersionCode
        } catch (e: Exception) { "?|0" }

        @JavascriptInterface
        fun installUpdate(url: String) = updateInstallieren(url)

        @JavascriptInterface
        fun widgetUpdate(json: String) = BelegeWidget.speichern(this@MainActivity, json)

        @JavascriptInterface
        fun openUrl(url: String) = runOnUiThread { openExternal(url) }

        @JavascriptInterface
        fun saveFile(name: String, base64: String, mime: String) {
            try {
                val bytes = Base64.decode(base64, Base64.DEFAULT)
                val values = ContentValues().apply {
                    put(MediaStore.Downloads.DISPLAY_NAME, name)
                    put(MediaStore.Downloads.MIME_TYPE, mime)
                }
                val uri = contentResolver.insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, values)
                    ?: throw IllegalStateException("kein Speicherort")
                contentResolver.openOutputStream(uri)?.use { it.write(bytes) }
                toast("Gespeichert in Downloads: $name")
            } catch (e: Exception) {
                toast("Speichern fehlgeschlagen: ${e.message}")
            }
        }
    }
}

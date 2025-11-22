package com.example.scanner

import android.content.Intent
import android.graphics.Bitmap
import android.os.Bundle
import android.widget.Button
import android.widget.TextView
import android.widget.Toast
import androidx.appcompat.app.AppCompatActivity
import androidx.core.content.FileProvider
import com.google.gson.Gson
import com.google.gson.JsonObject
import com.google.zxing.BarcodeFormat
import com.google.zxing.MultiFormatWriter
import com.google.zxing.integration.android.IntentIntegrator
import com.journeyapps.barcodescanner.BarcodeEncoder
import kotlinx.coroutines.*
import okhttp3.MediaType.Companion.toMediaType
import okhttp3.OkHttpClient
import okhttp3.Request
import okhttp3.RequestBody.Companion.toRequestBody
import org.apache.poi.ss.usermodel.Workbook
import org.apache.poi.xssf.usermodel.XSSFWorkbook
import java.io.ByteArrayOutputStream
import java.io.File
import java.io.FileInputStream
import java.io.FileOutputStream

class MainActivity : AppCompatActivity() {

    private lateinit var tvLog: TextView
    private val client = OkHttpClient()
    private val gson = Gson()
    private val fileName = "ScanData.xlsx"

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.activity_main)

        tvLog = findViewById(R.id.tvLog)
        val btnScan = findViewById<Button>(R.id.btnScan)
        val btnShare = findViewById<Button>(R.id.btnShare)

        initExcel()

        btnScan.setOnClickListener {
            startScan()
        }

        btnShare.setOnClickListener {
            shareExcelFile()
        }
    }

    private fun startScan() {
        val integrator = IntentIntegrator(this)
        integrator.setDesiredBarcodeFormats(IntentIntegrator.QR_CODE)
        integrator.setPrompt("请扫描二维码")
        integrator.setCameraId(0)
        integrator.setBeepEnabled(true)
        integrator.initiateScan()
    }

    override fun onActivityResult(requestCode: Int, resultCode: Int, data: Intent?) {
        val result = IntentIntegrator.parseActivityResult(requestCode, resultCode, data)
        if (result != null) {
            if (result.contents == null) {
                log("取消扫码")
            } else {
                val scannedCode = result.contents
                log("扫码成功: $scannedCode")
                processData(scannedCode)
            }
        } else {
            super.onActivityResult(requestCode, resultCode, data)
        }
    }

    private fun processData(variableA: String) {
        CoroutineScope(Dispatchers.IO).launch {
            try {
                val spuName = fetchSpuName(variableA)
                val qrBitmap = generateQRCode(variableA)
                writeToExcel(variableA, spuName, qrBitmap)
                
                withContext(Dispatchers.Main) {
                    log("处理完成！SPU: $spuName")
                    Toast.makeText(this@MainActivity, "保存成功", Toast.LENGTH_SHORT).show()
                }
            } catch (e: Exception) {
                withContext(Dispatchers.Main) {
                    log("错误: ${e.message}")
                }
                e.printStackTrace()
            }
        }
    }

    private fun fetchSpuName(code: String): String {
        val url = "https://y2wm.cn/CigaretteQrcodeQuery/CodeQuery/scanCode/v1"
        val json = """
            {
                "qrcode": "$code",
                "clientInfo": "mozilla/5.0 (linux; android 6.0; nexus 5 build/mra58n) applewebkit/537.36 (khtml, like gecko) chrome/141.0.0.0 mobile safari/537.36",
                "latitude": null,
                "longitude": null,
                "ip": ""
            }
        """.trimIndent()

        val body = json.toRequestBody("application/json; charset=utf-8".toMediaType())
        val request = Request.Builder().url(url).post(body).build()

        client.newCall(request).execute().use { response ->
            if (!response.isSuccessful) throw Exception("API 请求失败: ${response.code}")
            val responseBody = response.body?.string() ?: throw Exception("API 返回为空")
            val jsonObject = gson.fromJson(responseBody, JsonObject::class.java)
            return try {
                jsonObject.getAsJsonObject("data")
                    ?.getAsJsonObject("codeData")
                    ?.getAsJsonObject("meta")
                    ?.get("spuName")?.asString ?: "未知商品"
            } catch (e: Exception) {
                "解析失败"
            }
        }
    }

    private fun generateQRCode(text: String): Bitmap {
        val writer = MultiFormatWriter()
        val matrix = writer.encode(text, BarcodeFormat.QR_CODE, 200, 200)
        return BarcodeEncoder().createBitmap(matrix)
    }

    private fun initExcel() {
        val file = File(getExternalFilesDir(null), fileName)
        if (!file.exists()) {
            val workbook = XSSFWorkbook()
            val sheet = workbook.createSheet("ScanData")
            val row = sheet.createRow(0)
            row.createCell(0).setCellValue("变量A (Code)")
            row.createCell(1).setCellValue("固定值")
            row.createCell(2).setCellValue("API响应 (SPU)")
            row.createCell(3).setCellValue("二维码图片")
            val os = FileOutputStream(file)
            workbook.write(os)
            os.close()
            workbook.close()
        }
    }

    private fun writeToExcel(col1: String, col3: String, qrBitmap: Bitmap) {
        val file = File(getExternalFilesDir(null), fileName)
        val fis = FileInputStream(file)
        val workbook = XSSFWorkbook(fis)
        val sheet = workbook.getSheetAt(0) ?: workbook.createSheet("ScanData")

        val rowIndex = sheet.lastRowNum + 1
        val row = sheet.createRow(rowIndex)

        row.createCell(0).setCellValue(col1)
        row.createCell(1).setCellValue("1")
        row.createCell(2).setCellValue(col3)

        val stream = ByteArrayOutputStream()
        qrBitmap.compress(Bitmap.CompressFormat.PNG, 100, stream)
        val bytes = stream.toByteArray()
        val pictureIdx = workbook.addPicture(bytes, Workbook.PICTURE_TYPE_PNG)
        val drawing = sheet.createDrawingPatriarch()
        val helper = workbook.creationHelper
        val anchor = helper.createClientAnchor()
        anchor.setCol1(3)
        anchor.setRow1(rowIndex)
        anchor.setCol2(4)
        anchor.setRow2(rowIndex + 1)
        drawing.createPicture(anchor, pictureIdx)
        
        row.heightInPoints = 100f
        sheet.setColumnWidth(3, 256 * 20)

        fis.close()
        val fos = FileOutputStream(file)
        workbook.write(fos)
        fos.close()
        workbook.close()
    }

    private fun shareExcelFile() {
        val file = File(getExternalFilesDir(null), fileName)
        if (!file.exists()) {
            Toast.makeText(this, "暂无数据文件", Toast.LENGTH_SHORT).show()
            return
        }
        val uri = FileProvider.getUriForFile(this, "${packageName}.provider", file)
        val intent = Intent(Intent.ACTION_SEND)
        intent.type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        intent.putExtra(Intent.EXTRA_STREAM, uri)
        intent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
        startActivity(Intent.createChooser(intent, "分享 Excel 文件"))
    }

    private fun log(msg: String) {
        runOnUiThread {
            tvLog.append("\n$msg")
        }
    }
}
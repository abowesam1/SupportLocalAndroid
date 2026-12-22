package com.local.support;

import android.app.Activity;
import android.content.ActivityNotFoundException;
import android.content.Intent;
import android.net.Uri;
import android.os.Bundle;
import android.util.Base64;
import android.webkit.JavascriptInterface;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.Toast;
import org.json.JSONArray;
import org.json.JSONObject;
import java.io.InputStream;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.HashMap;
import java.util.Map;
import org.xmlpull.v1.XmlPullParser;
import org.xmlpull.v1.XmlPullParserFactory;
import java.io.ByteArrayInputStream;
import java.text.SimpleDateFormat;
import java.util.Calendar;
import java.util.TimeZone;

import androidx.core.content.FileProvider;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;

public class MainActivity extends Activity {
    private static final int FILE_CHOOSER_REQUEST = 4102;
    private static final int EXCEL_IMPORT_REQUEST = 4103;
    private WebView webView;
    private ValueCallback<Uri[]> fileCallback;

    @Override public void onCreate(Bundle state) {
        super.onCreate(state);
        webView = new WebView(this);
        setContentView(webView);
        WebSettings settings = webView.getSettings();
        settings.setJavaScriptEnabled(true);
        settings.setDomStorageEnabled(true);
        settings.setDatabaseEnabled(true);
        settings.setAllowFileAccess(true);
        settings.setAllowContentAccess(true);
        settings.setBuiltInZoomControls(false);
        webView.addJavascriptInterface(new PdfBridge(), "AndroidBridge");
        webView.setWebViewClient(new WebViewClient());
        webView.setWebChromeClient(new WebChromeClient() {
            @Override public boolean onShowFileChooser(WebView view, ValueCallback<Uri[]> callback, FileChooserParams params) {
                if (fileCallback != null) fileCallback.onReceiveValue(null);
                fileCallback = callback;
                Intent intent = new Intent(Intent.ACTION_OPEN_DOCUMENT);
                intent.addCategory(Intent.CATEGORY_OPENABLE);
                intent.setType("application/pdf");
                intent.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true);
                try { startActivityForResult(intent, FILE_CHOOSER_REQUEST); }
                catch (ActivityNotFoundException e) { fileCallback = null; callback.onReceiveValue(null); Toast.makeText(MainActivity.this, "لا يوجد مدير ملفات", Toast.LENGTH_LONG).show(); }
                return true;
            }
        });
        if (state == null) webView.loadUrl("file:///android_asset/index.html");
        else webView.restoreState(state);
    }

    @Override protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        super.onActivityResult(requestCode, resultCode, data);
        if (requestCode == EXCEL_IMPORT_REQUEST) {
            if (resultCode == RESULT_OK && data != null && data.getData() != null) readExcel(data.getData());
            return;
        }
        if (requestCode == FILE_CHOOSER_REQUEST && fileCallback != null) {
            Uri[] results = null;
            if (resultCode == RESULT_OK && data != null) {
                if (data.getClipData() != null) {
                    int n = data.getClipData().getItemCount(); results = new Uri[n];
                    for (int i=0; i<n; i++) results[i] = data.getClipData().getItemAt(i).getUri();
                } else if (data.getData() != null) results = new Uri[]{data.getData()};
            }
            fileCallback.onReceiveValue(results); fileCallback = null;
        }
    }

    private void readExcel(Uri uri) {
        new Thread(() -> {
            try (InputStream input = getContentResolver().openInputStream(uri)) {
                Map<String, byte[]> entries = new HashMap<>();
                try (ZipInputStream zip = new ZipInputStream(input)) {
                    ZipEntry entry;
                    while ((entry = zip.getNextEntry()) != null) {
                        java.io.ByteArrayOutputStream out = new java.io.ByteArrayOutputStream();
                        byte[] buffer = new byte[8192]; int n;
                        while ((n = zip.read(buffer)) > 0) out.write(buffer, 0, n);
                        entries.put(entry.getName(), out.toByteArray());
                    }
                }
                if (!entries.containsKey("xl/worksheets/sheet1.xml")) throw new Exception("لم يتم العثور على ورقة البيانات الأولى في ملف XLSX");
                java.util.List<String> shared = parseSharedStrings(entries.get("xl/sharedStrings.xml"));
                java.util.Set<Integer> dateStyles = parseDateStyles(entries.get("xl/styles.xml"));
                JSONArray matrix = parseWorksheet(entries.get("xl/worksheets/sheet1.xml"), shared, dateStyles);
                if (matrix.length() < 2) throw new Exception("الملف لا يحتوي على صفوف بيانات");
                JSONArray headers = matrix.getJSONArray(0);
                JSONArray rows = new JSONArray();
                for (int i = 1; i < matrix.length(); i++) rows.put(matrix.getJSONArray(i));
                JSONObject result = new JSONObject(); result.put("headers", headers); result.put("rows", rows);
                runOnUiThread(() -> webView.evaluateJavascript("window.onExcelImported(" + JSONObject.quote(result.toString()) + ")", null));
            } catch (Exception e) {
                runOnUiThread(() -> Toast.makeText(this, "تعذر قراءة ملف Excel: " + e.getMessage(), Toast.LENGTH_LONG).show());
            }
        }).start();
    }

    private java.util.List<String> parseSharedStrings(byte[] xml) throws Exception {
        java.util.List<String> values = new java.util.ArrayList<>();
        if (xml == null) return values;
        XmlPullParser parser = XmlPullParserFactory.newInstance().newPullParser();
        parser.setInput(new ByteArrayInputStream(xml), "UTF-8");
        boolean inSi = false; StringBuilder current = new StringBuilder();
        int event;
        while ((event = parser.next()) != XmlPullParser.END_DOCUMENT) {
            if (event == XmlPullParser.START_TAG && "si".equals(parser.getName())) { inSi = true; current.setLength(0); }
            else if (event == XmlPullParser.TEXT && inSi) current.append(parser.getText());
            else if (event == XmlPullParser.END_TAG && "si".equals(parser.getName())) { values.add(current.toString()); inSi = false; }
        }
        return values;
    }

    private java.util.Set<Integer> parseDateStyles(byte[] xml) throws Exception {
        java.util.Set<Integer> result = new java.util.HashSet<>();
        if (xml == null) return result;
        XmlPullParser parser = XmlPullParserFactory.newInstance().newPullParser(); parser.setInput(new ByteArrayInputStream(xml), "UTF-8");
        boolean inXfs = false; int index = 0, event;
        while ((event = parser.next()) != XmlPullParser.END_DOCUMENT) {
            if (event == XmlPullParser.START_TAG && "cellXfs".equals(parser.getName())) inXfs = true;
            else if (event == XmlPullParser.END_TAG && "cellXfs".equals(parser.getName())) inXfs = false;
            else if (event == XmlPullParser.START_TAG && inXfs && "xf".equals(parser.getName())) { String id = parser.getAttributeValue(null, "numFmtId"); int fmt = id == null ? 0 : Integer.parseInt(id); if (fmt >= 14 && fmt <= 22) result.add(index); index++; }
        }
        return result;
    }

    private String excelDate(String serial) {
        try { double days = Double.parseDouble(serial); long millis = (long)(days * 86400000d); Calendar cal = Calendar.getInstance(TimeZone.getTimeZone("UTC")); cal.set(1899, Calendar.DECEMBER, 30, 0, 0, 0); cal.set(Calendar.MILLISECOND, 0); cal.setTimeInMillis(cal.getTimeInMillis() + millis); SimpleDateFormat fmt = new SimpleDateFormat("yyyy-MM-dd'T'HH:mm:ss", java.util.Locale.US); fmt.setTimeZone(TimeZone.getTimeZone("UTC")); return fmt.format(cal.getTime()); } catch (Exception e) { return serial; }
    }

    private JSONArray parseWorksheet(byte[] xml, java.util.List<String> shared, java.util.Set<Integer> dateStyles) throws Exception {
        JSONArray matrix = new JSONArray();
        XmlPullParser parser = XmlPullParserFactory.newInstance().newPullParser();
        parser.setInput(new ByteArrayInputStream(xml), "UTF-8");
        JSONArray currentRow = null; int maxCol = 0, event; String cellType = "", cellRef = ""; int cellStyle = -1; StringBuilder cellText = null; boolean inValue = false;
        while ((event = parser.next()) != XmlPullParser.END_DOCUMENT) {
            if (event == XmlPullParser.START_TAG && "row".equals(parser.getName())) currentRow = new JSONArray();
            else if (event == XmlPullParser.START_TAG && "c".equals(parser.getName()) && currentRow != null) {
                cellRef = parser.getAttributeValue(null, "r"); cellType = parser.getAttributeValue(null, "t"); String style = parser.getAttributeValue(null, "s"); cellStyle = style == null ? -1 : Integer.parseInt(style); cellText = new StringBuilder(); inValue = false;
            } else if (event == XmlPullParser.START_TAG && ("v".equals(parser.getName()) || "t".equals(parser.getName())) && cellText != null) inValue = true;
            else if (event == XmlPullParser.TEXT && inValue && cellText != null) cellText.append(parser.getText());
            else if (event == XmlPullParser.END_TAG && ("v".equals(parser.getName()) || "t".equals(parser.getName()))) inValue = false;
            else if (event == XmlPullParser.END_TAG && "c".equals(parser.getName()) && currentRow != null && cellText != null) {
                int col = columnIndex(cellRef); while (currentRow.length() <= col) currentRow.put("");
                String value = cellText.toString();
                if ("s".equals(cellType) && value.length() > 0) { int index = Integer.parseInt(value); value = index >= 0 && index < shared.size() ? shared.get(index) : ""; }
                else if ((cellType == null || cellType.isEmpty()) && dateStyles.contains(cellStyle) && value.length() > 0) value = excelDate(value);
                currentRow.put(col, value); maxCol = Math.max(maxCol, col + 1); cellText = null;
            } else if (event == XmlPullParser.END_TAG && "row".equals(parser.getName()) && currentRow != null) {
                JSONArray padded = new JSONArray(); boolean any = false; for (int i=0;i<Math.max(maxCol,currentRow.length());i++) { String v=i<currentRow.length()?currentRow.optString(i,""):""; padded.put(v); if (!v.trim().isEmpty()) any=true; }
                if (any) matrix.put(padded); currentRow = null;
            }
        }
        return matrix;
    }

    private int columnIndex(String ref) {
        int value = 0; for (int i=0;i<ref.length();i++) { char c=ref.charAt(i); if (c>='A' && c<='Z') value=value*26+(c-'A'+1); else break; } return Math.max(0,value-1);
    }

    private class PdfBridge {
        @JavascriptInterface public void importExcel() {
            runOnUiThread(() -> {
                Intent intent = new Intent(Intent.ACTION_OPEN_DOCUMENT);
                intent.addCategory(Intent.CATEGORY_OPENABLE);
                intent.setType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
                intent.putExtra(Intent.EXTRA_MIME_TYPES, new String[]{"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "application/vnd.ms-excel", "application/octet-stream"});
                try { startActivityForResult(intent, EXCEL_IMPORT_REQUEST); }
                catch (ActivityNotFoundException e) { Toast.makeText(MainActivity.this, "تعذر فتح مدير الملفات", Toast.LENGTH_LONG).show(); }
            });
        }

        @JavascriptInterface public void openPdfBase64(String base64, String filename) {
            runOnUiThread(() -> {
                try {
                    byte[] bytes = Base64.decode(base64, Base64.DEFAULT);
                    File dir = new File(getCacheDir(), "pdf"); if (!dir.exists()) dir.mkdirs();
                    String safe = filename == null ? "document.pdf" : filename.replaceAll("[^\\p{L}\\p{N}._-]", "_");
                    if (!safe.toLowerCase().endsWith(".pdf")) safe += ".pdf";
                    File file = new File(dir, safe);
                    try (FileOutputStream out = new FileOutputStream(file)) { out.write(bytes); }
                    Uri uri = FileProvider.getUriForFile(MainActivity.this, getPackageName()+".provider", file);
                    Intent view = new Intent(Intent.ACTION_VIEW);
                    view.setDataAndType(uri, "application/pdf");
                    view.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                    try { startActivity(view); }
                    catch (ActivityNotFoundException e) { Toast.makeText(MainActivity.this, "ثبت قارئ PDF لفتح الملف", Toast.LENGTH_LONG).show(); }
                } catch (Exception e) { Toast.makeText(MainActivity.this, "تعذر فتح ملف PDF", Toast.LENGTH_LONG).show(); }
            });
        }
    }

    @Override public void onBackPressed() {
        if (webView != null && webView.canGoBack()) webView.goBack(); else super.onBackPressed();
    }
    @Override protected void onSaveInstanceState(Bundle out) { super.onSaveInstanceState(out); webView.saveState(out); }
}

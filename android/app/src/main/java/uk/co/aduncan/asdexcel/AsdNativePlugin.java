package uk.co.aduncan.asdexcel;

import android.content.ActivityNotFoundException;
import android.content.Context;
import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.print.PrintAttributes;
import android.print.PrintDocumentAdapter;
import android.print.PrintManager;
import android.provider.OpenableColumns;
import android.util.Base64;
import android.webkit.WebView;

import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

import java.io.ByteArrayOutputStream;
import java.io.InputStream;

/** Printing, opening links and reading files shared from other apps, for the web page. */
@CapacitorPlugin(name = "AsdNative")
public class AsdNativePlugin extends Plugin {

    /** Prints the page as laid out for print (the sheet in #print-root). Android's screen also offers Save as PDF. */
    @PluginMethod
    public void print(PluginCall call) {
        String name = call.getString("name", "A.S.D Excel");
        String size = call.getString("size", "A4");
        boolean landscape = "landscape".equals(call.getString("orientation", "portrait"));
        getActivity().runOnUiThread(() -> {
            try {
                PrintManager pm = (PrintManager) getContext().getSystemService(Context.PRINT_SERVICE);
                WebView webView = getBridge().getWebView();
                PrintDocumentAdapter adapter = webView.createPrintDocumentAdapter(name);
                PrintAttributes.MediaSize media = mediaSize(size);
                if (landscape) media = media.asLandscape();
                PrintAttributes attrs = new PrintAttributes.Builder().setMediaSize(media).build();
                pm.print(name, adapter, attrs);
                call.resolve();
            } catch (Exception e) {
                call.reject("Couldn't open printing: " + e.getMessage());
            }
        });
    }

    private static PrintAttributes.MediaSize mediaSize(String size) {
        switch (size) {
            case "A3": return PrintAttributes.MediaSize.ISO_A3;
            case "A5": return PrintAttributes.MediaSize.ISO_A5;
            case "Letter": return PrintAttributes.MediaSize.NA_LETTER;
            case "Legal": return PrintAttributes.MediaSize.NA_LEGAL;
            default: return PrintAttributes.MediaSize.ISO_A4;
        }
    }

    /** Opens a web address (or mailto:) in the app that handles it. */
    @PluginMethod
    public void openUrl(PluginCall call) {
        String url = call.getString("url");
        if (url == null || url.isEmpty()) {
            call.reject("No address given");
            return;
        }
        try {
            Intent intent = new Intent(Intent.ACTION_VIEW, Uri.parse(url));
            intent.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
            getActivity().startActivity(intent);
            call.resolve();
        } catch (ActivityNotFoundException e) {
            call.reject("No app can open " + url);
        }
    }

    /** Reads a content:// or file:// file another app handed over, returning its name and base64 data. */
    @PluginMethod
    public void readUri(PluginCall call) {
        String uriText = call.getString("uri");
        if (uriText == null) {
            call.reject("No file given");
            return;
        }
        Uri uri = Uri.parse(uriText);
        getBridge().execute(() -> {
            try (InputStream in = getContext().getContentResolver().openInputStream(uri)) {
                if (in == null) throw new Exception("The file couldn't be opened");
                ByteArrayOutputStream out = new ByteArrayOutputStream();
                byte[] buf = new byte[64 * 1024];
                int n;
                while ((n = in.read(buf)) > 0) out.write(buf, 0, n);
                JSObject ret = new JSObject();
                ret.put("name", displayName(uri));
                ret.put("data", Base64.encodeToString(out.toByteArray(), Base64.NO_WRAP));
                call.resolve(ret);
            } catch (Exception e) {
                call.reject("Couldn't read the file: " + e.getMessage());
            }
        });
    }

    private String displayName(Uri uri) {
        if ("content".equals(uri.getScheme())) {
            try (Cursor c = getContext().getContentResolver().query(uri, new String[] { OpenableColumns.DISPLAY_NAME }, null, null, null)) {
                if (c != null && c.moveToFirst()) {
                    String name = c.getString(0);
                    if (name != null && !name.isEmpty()) return name;
                }
            } catch (Exception ignored) {
                // fall back to the last part of the address
            }
        }
        String last = uri.getLastPathSegment();
        return last != null ? last : "Workbook";
    }
}

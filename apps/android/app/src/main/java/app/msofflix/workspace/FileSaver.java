package app.msofflix.workspace;

import android.app.Activity;
import android.content.ActivityNotFoundException;
import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.provider.OpenableColumns;
import android.util.Base64;
import androidx.webkit.JavaScriptReplyProxy;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.util.HashMap;
import java.util.Locale;
import java.util.Map;
import java.util.UUID;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import org.json.JSONException;
import org.json.JSONObject;

final class FileSaver {
    static final int SAVE_FILE = 11;
    private static final int MAX_BYTES = 64 * 1024 * 1024;
    private static final int MAX_CHUNK_STRING = 192 * 1024;
    private final Activity activity;
    private final ExecutorService worker = Executors.newSingleThreadExecutor();
    private final Map<String, Destination> destinations = new HashMap<>();
    private Upload upload;
    private volatile Pending pending;

    FileSaver(Activity activity) {
        this.activity = activity;
    }

    private record Destination(Uri uri, String name) {}

    private record Pending(int id, JavaScriptReplyProxy reply) {}

    private static final class Upload {
        final File file;
        final String name;
        final String handle;
        final boolean saveAs;
        OutputStream output;
        int length;

        Upload(File file, JSONObject request, String name) throws IOException {
            this.file = file;
            this.name = name;
            this.handle = request.optString("handle");
            this.saveAs = request.optBoolean("saveAs");
            this.output = new FileOutputStream(file);
        }
    }

    boolean isPickingDestination() {
        return pending != null;
    }

    void receive(JSONObject request, JavaScriptReplyProxy reply) {
        int id = request.optInt("id", -1);
        if (id < 0) return;
        worker.execute(() -> {
            try {
                switch (request.optString("op")) {
                    case "begin" -> begin(request);
                    case "chunk" -> append(request.getString("data"));
                    case "finish" -> {
                        finish(id, reply);
                        return;
                    }
                    case "abort" -> {
                        if (pending == null) clearUpload();
                    }
                    default -> throw new IOException("Unknown save request.");
                }
                answer(id, reply, JSONObject.NULL, null);
            } catch (IOException | JSONException | IllegalArgumentException error) {
                answer(id, reply, null, error.getMessage());
            }
        });
    }

    private void begin(JSONObject request) throws IOException {
        if (upload != null) throw new IOException("Finish the current save first.");
        String name = request.optString("name").replaceAll("[\\p{Cntrl}\\\\/:*?\"<>|]", "").trim();
        if (name.isEmpty() || name.equals(".") || name.equals("..") || name.length() > 240) {
            throw new IOException("Choose a valid file name.");
        }
        File file = File.createTempFile("offlix-save-", ".tmp", activity.getCacheDir());
        try {
            upload = new Upload(file, request, name);
        } catch (IOException error) {
            file.delete();
            throw error;
        }
    }

    private void append(String base64) throws IOException {
        if (upload == null || upload.output == null) throw new IOException("Start the save again.");
        if (base64.length() > MAX_CHUNK_STRING) throw new IOException("The save chunk is too large.");
        byte[] bytes = Base64.decode(base64, Base64.NO_WRAP);
        if (upload.length + bytes.length > MAX_BYTES) throw new IOException("Android saves files up to 64 MB.");
        upload.output.write(bytes);
        upload.length += bytes.length;
    }

    private void finish(int id, JavaScriptReplyProxy reply) throws IOException {
        if (upload == null || upload.output == null) throw new IOException("Start the save again.");
        upload.output.close();
        upload.output = null;
        Destination existing = destinations.get(upload.handle);
        if (!upload.saveAs && existing != null && extension(upload.name).equals(extension(existing.name()))) {
            write(id, reply, existing.uri(), upload.handle, existing.name());
            return;
        }

        String name = upload.name;
        pending = new Pending(id, reply);
        activity.runOnUiThread(() -> {
            if (activity.isDestroyed()) return;
            Intent intent = new Intent(Intent.ACTION_CREATE_DOCUMENT)
                .addCategory(Intent.CATEGORY_OPENABLE)
                .setType(mimeType(name))
                .putExtra(Intent.EXTRA_TITLE, name);
            try {
                activity.startActivityForResult(intent, SAVE_FILE);
            } catch (ActivityNotFoundException error) {
                worker.execute(() -> {
                    pending = null;
                    clearUpload();
                    answer(id, reply, null, "Android’s file picker is unavailable.");
                });
            }
        });
    }

    void picked(Uri uri) {
        worker.execute(() -> {
            Pending result = pending;
            pending = null;
            if (result == null || upload == null) return;
            if (uri == null) {
                clearUpload();
                answer(result.id(), result.reply(), JSONObject.NULL, null);
                return;
            }
            write(result.id(), result.reply(), uri, UUID.randomUUID().toString(), displayName(uri, upload.name));
        });
    }

    private void write(int id, JavaScriptReplyProxy reply, Uri uri, String handle, String name) {
        try (FileInputStream input = new FileInputStream(upload.file)) {
            try (OutputStream output = activity.getContentResolver().openOutputStream(uri, "wt")) {
                if (output == null) throw new IOException("The selected folder could not be written.");
                byte[] buffer = new byte[32 * 1024];
                for (int count; (count = input.read(buffer)) != -1;) output.write(buffer, 0, count);
            }
            destinations.put(handle, new Destination(uri, name));
            answer(id, reply, new JSONObject().put("handle", handle).put("name", name).put("written", true), null);
        } catch (IOException | SecurityException | JSONException error) {
            answer(id, reply, null, "Could not save this file. Try Save As and choose another location.");
        } finally {
            clearUpload();
        }
    }

    private String displayName(Uri uri, String fallback) {
        try (Cursor row = activity.getContentResolver().query(uri, new String[]{ OpenableColumns.DISPLAY_NAME }, null, null, null)) {
            if (row != null && row.moveToFirst() && !row.isNull(0)) return row.getString(0);
        } catch (RuntimeException ignored) {
            // A provider may omit display metadata.
        }
        return fallback;
    }

    private void answer(int id, JavaScriptReplyProxy reply, Object result, String error) {
        try {
            JSONObject message = new JSONObject().put("id", id);
            if (error != null) message.put("error", error);
            else message.put("result", result);
            String json = message.toString();
            activity.runOnUiThread(() -> {
                if (!activity.isDestroyed()) reply.postMessage(json);
            });
        } catch (JSONException ignored) {
            // Response properties are always JSON-compatible.
        }
    }

    private void clearUpload() {
        if (upload == null) return;
        try {
            if (upload.output != null) upload.output.close();
        } catch (IOException ignored) {
            // The temporary file can still be removed.
        }
        upload.file.delete();
        upload = null;
    }

    void close() {
        worker.execute(this::clearUpload);
        worker.shutdown();
    }

    private static String extension(String name) {
        int dot = name.lastIndexOf('.');
        return dot < 0 ? "" : name.substring(dot + 1).toLowerCase(Locale.ROOT);
    }

    private static String mimeType(String name) {
        return switch (extension(name)) {
            case "docx" -> "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
            case "xlsx" -> "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
            case "pptx" -> "application/vnd.openxmlformats-officedocument.presentationml.presentation";
            case "pdf" -> "application/pdf";
            case "csv" -> "text/csv";
            case "txt", "md", "tsv" -> "text/plain";
            default -> "application/octet-stream";
        };
    }
}

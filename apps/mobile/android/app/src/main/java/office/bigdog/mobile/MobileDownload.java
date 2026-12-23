package office.bigdog.mobile;

import android.util.Base64;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.nio.charset.StandardCharsets;
import java.security.MessageDigest;

/** One app-private, resumable original per device. No paths are accepted over the JS bridge. */
final class MobileDownload {
    private static final long MAX_AGE = 15L * 60 * 1000;
    private final File directory;
    private File current;
    private String expected;
    private int total;

    MobileDownload(File cache) {
        directory = new File(cache, "office-downloads");
        prune(null);
    }

    private void prune(File keep) {
        File[] list = directory.listFiles();
        if (list == null) return;
        for (File file : list) {
            long age = System.currentTimeMillis() - file.lastModified();
            if (file.getName().endsWith(".part") && ((keep != null && !file.equals(keep)) || age < 0 || age > MAX_AGE))
                file.delete();
        }
    }

    private static String hex(byte[] bytes) {
        StringBuilder text = new StringBuilder();
        for (byte b : bytes) text.append(Integer.toHexString((b & 255) + 256).substring(1));
        return text.toString();
    }

    synchronized int start(String scope, String digest, int size) {
        current = null;
        if (scope == null || scope.isEmpty() || scope.length() > 2048 || size < 0 ||
            size > 24 * 1024 * 1024 || digest == null || !digest.matches("[a-f0-9]{64}")) return -1;
        try {
            if (!directory.isDirectory() && !directory.mkdirs()) return -1;
            String key = scope + "|" + size + "|" + digest;
            String name = hex(MessageDigest.getInstance("SHA-256").digest(key.getBytes(StandardCharsets.UTF_8)));
            File file = new File(directory, name + ".part");
            prune(file);
            if (file.length() > size && !file.delete()) return -1;
            if (!file.exists() && !file.createNewFile()) return -1;
            current = file;
            expected = digest;
            total = size;
            return (int)file.length();
        } catch (Exception e) { return -1; }
    }

    synchronized boolean append(int offset, String encoded) {
        if (current == null || offset < 0 || current.length() != offset ||
            encoded == null || encoded.length() > 256 * 1024) return false;
        try {
            byte[] part = Base64.decode(encoded, Base64.NO_WRAP);
            if (part.length == 0 || offset + part.length > total) return false;
            try (FileOutputStream output = new FileOutputStream(current, true)) {
                output.write(part);
            }
            return true;
        } catch (Exception e) { discard(); return false; }
    }

    synchronized File verified() {
        if (current == null || current.length() != total) { discard(); return null; }
        try (FileInputStream input = new FileInputStream(current)) {
            MessageDigest digest = MessageDigest.getInstance("SHA-256");
            byte[] buffer = new byte[64 * 1024];
            int read;
            while ((read = input.read(buffer)) != -1) digest.update(buffer, 0, read);
            if (!expected.equals(hex(digest.digest()))) { discard(); return null; }
            File result = current;
            current = null;
            return result;
        } catch (Exception e) { discard(); return null; }
    }

    synchronized void discard() {
        if (current != null) current.delete();
        current = null;
    }
}

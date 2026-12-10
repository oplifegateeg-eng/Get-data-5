package com.example.wagroupsexporter;

import android.Manifest;
import android.app.Activity;
import android.content.ContentValues;
import android.content.Intent;
import android.content.pm.PackageManager;
import android.database.Cursor;
import android.database.sqlite.SQLiteDatabase;
import android.graphics.Color;
import android.net.Uri;
import android.os.Bundle;
import android.os.Environment;
import android.provider.ContactsContract;
import android.provider.DocumentsContract;
import android.provider.MediaStore;
import android.provider.OpenableColumns;
import android.text.InputType;
import android.util.TypedValue;
import android.view.View;
import android.view.ViewGroup;
import android.view.WindowManager;
import android.widget.Button;
import android.widget.CheckBox;
import android.widget.EditText;
import android.widget.LinearLayout;
import android.widget.ProgressBar;
import android.widget.ScrollView;
import android.widget.TextView;
import android.widget.Toast;
import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.text.SimpleDateFormat;
import java.util.Arrays;
import java.util.Date;
import java.util.Locale;

/**
 * Reads the end-to-end encrypted backup that WhatsApp (or WhatsApp Business) makes on this phone.
 * Tab 1 creates the Excel file with groups, members, admins, dates and message counts.
 * Tab 2 checks one phone number and reports every group it is in.
 * Nothing leaves the phone: the app has no internet permission.
 */
public class MainScreen extends Activity {
    private static final int REQ_PICK = 11;
    private static final int REQ_CONTACTS = 12;
    private static final int REQ_LINKS = 13;
    private static final String MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    private static final int GREEN = 0xFF128C7E;
    private static final int GREY = 0xFFD0D0D0;

    /** The backup after it has been decrypted and read (kept in memory so a second action does not repeat the work). */
    private static final class Loaded {
        final String id;
        final BackupReader.Result res;
        final ContactBook book;

        Loaded(String id, BackupReader.Result res, ContactBook book) {
            this.id = id;
            this.res = res;
            this.book = book;
        }
    }

    private String pkg = null;
    private String folder = null;
    private String appName = "";
    private Uri backupUri = null;
    private long backupSize = 0;
    private Uri linksUri = null;
    private Uri resultUri = null;
    private Uri checkUri = null;
    private volatile boolean busy = false;
    private volatile Loaded loaded = null;
    private Runnable afterPermission = null;

    private Button btnWa, btnBiz, btnOpenWa, btnPick, btnLinks, btnGo, btnOpenResult, btnTabExport, btnTabCheck, btnCheck, btnOpenCheck;
    private TextView instrView, fileView, statusView, logView, linksView, checkResultView;
    private EditText keyEdit, numberEdit;
    private CheckBox contactsBox;
    private ProgressBar bar;
    private LinearLayout exportPanel, checkPanel;

    private int dp(int v) {
        return (int) (v * getResources().getDisplayMetrics().density);
    }

    private TextView text(String s, float sp, int color) {
        TextView t = new TextView(this);
        t.setText(s);
        t.setTextSize(TypedValue.COMPLEX_UNIT_SP, sp);
        t.setTextColor(color);
        t.setPadding(0, dp(6), 0, dp(2));
        return t;
    }

    private Button button(String s) {
        Button b = new Button(this);
        b.setText(s);
        b.setAllCaps(false);
        return b;
    }

    private LinearLayout column() {
        LinearLayout l = new LinearLayout(this);
        l.setOrientation(LinearLayout.VERTICAL);
        return l;
    }

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        getWindow().addFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON);

        ScrollView scroll = new ScrollView(this);
        LinearLayout root = column();
        root.setBackgroundColor(Color.WHITE);
        root.setPadding(dp(14), dp(14), dp(14), dp(24));
        scroll.addView(root);
        setContentView(scroll);

        root.addView(text("WhatsApp Groups Exporter", 22, Color.BLACK));
        root.addView(text("Reads the backup file that WhatsApp makes on this phone. Everything stays on the phone: this app has no internet access.", 13, Color.DKGRAY));

        // ---- setup shared by both tabs
        root.addView(text("1. Which app?", 16, Color.BLACK));
        LinearLayout row = new LinearLayout(this);
        row.setOrientation(LinearLayout.HORIZONTAL);
        btnWa = button("WhatsApp");
        btnBiz = button("WhatsApp Business");
        row.addView(btnWa, new LinearLayout.LayoutParams(0, ViewGroup.LayoutParams.WRAP_CONTENT, 1f));
        row.addView(btnBiz, new LinearLayout.LayoutParams(0, ViewGroup.LayoutParams.WRAP_CONTENT, 1f));
        root.addView(row);
        btnWa.setOnClickListener(v -> chooseApp("com.whatsapp", "WhatsApp", "WhatsApp"));
        btnBiz.setOnClickListener(v -> chooseApp("com.whatsapp.w4b", "WhatsApp Business", "WhatsApp Business"));

        instrView = text("", 13, Color.DKGRAY);
        root.addView(instrView);
        btnOpenWa = button("Open the app to make the backup");
        btnOpenWa.setOnClickListener(v -> openWhatsApp());
        root.addView(btnOpenWa);

        root.addView(text("2. Choose the backup file", 16, Color.BLACK));
        btnPick = button("Choose msgstore.db.crypt15");
        btnPick.setOnClickListener(v -> pickFile());
        root.addView(btnPick);
        fileView = text("No file chosen yet.", 13, Color.DKGRAY);
        root.addView(fileView);

        root.addView(text("3. Your 64-digit backup key", 16, Color.BLACK));
        keyEdit = new EditText(this);
        keyEdit.setHint("Paste the 64 digits here");
        keyEdit.setInputType(InputType.TYPE_CLASS_TEXT | InputType.TYPE_TEXT_FLAG_NO_SUGGESTIONS | InputType.TYPE_TEXT_FLAG_MULTI_LINE);
        keyEdit.setMinLines(2);
        root.addView(keyEdit);

        contactsBox = new CheckBox(this);
        contactsBox.setText("Use my phone contacts to show names and \"In My Contacts?\"");
        contactsBox.setChecked(true);
        root.addView(contactsBox);

        // ---- tabs
        LinearLayout tabs = new LinearLayout(this);
        tabs.setOrientation(LinearLayout.HORIZONTAL);
        btnTabExport = button("Excel export");
        btnTabCheck = button("Check a number");
        tabs.addView(btnTabExport, new LinearLayout.LayoutParams(0, ViewGroup.LayoutParams.WRAP_CONTENT, 1f));
        tabs.addView(btnTabCheck, new LinearLayout.LayoutParams(0, ViewGroup.LayoutParams.WRAP_CONTENT, 1f));
        root.addView(text("4. What do you want to do?", 16, Color.BLACK));
        root.addView(tabs);
        btnTabExport.setOnClickListener(v -> showTab(0));
        btnTabCheck.setOnClickListener(v -> showTab(1));

        // ---- tab 1: Excel export
        exportPanel = column();
        exportPanel.addView(text("Group invite links (optional)", 15, Color.BLACK));
        exportPanel.addView(text("WhatsApp does not keep invite links in the backup. To fill the \"Group Invite Link\" column of the Groups sheet, choose the Excel file made by the PC program (its Groups sheet has a \"Group Link\" column). Links are matched by group name.", 12, Color.DKGRAY));
        btnLinks = button("Choose the PC program's Excel file");
        btnLinks.setOnClickListener(v -> pickLinks());
        exportPanel.addView(btnLinks);
        linksView = text("No links file chosen: the link column stays empty.", 13, Color.DKGRAY);
        exportPanel.addView(linksView);
        btnGo = button("Create the Excel file");
        btnGo.setBackgroundColor(GREEN);
        btnGo.setTextColor(Color.WHITE);
        btnGo.setOnClickListener(v -> onExportClicked());
        exportPanel.addView(btnGo);
        root.addView(exportPanel);

        // ---- tab 2: check one number
        checkPanel = column();
        checkPanel.addView(text("Type a phone number with the country code (for example 201012345678). The report shows every group that number is in, who created each group, who the admins are, and whether you are admin.", 13, Color.DKGRAY));
        numberEdit = new EditText(this);
        numberEdit.setHint("201012345678");
        numberEdit.setInputType(InputType.TYPE_CLASS_TEXT);
        checkPanel.addView(numberEdit);
        btnCheck = button("Check this number");
        btnCheck.setBackgroundColor(GREEN);
        btnCheck.setTextColor(Color.WHITE);
        btnCheck.setOnClickListener(v -> onCheckClicked());
        checkPanel.addView(btnCheck);
        checkResultView = text("", 13, Color.BLACK);
        checkPanel.addView(checkResultView);
        btnOpenCheck = button("Open the number report");
        btnOpenCheck.setVisibility(View.GONE);
        btnOpenCheck.setOnClickListener(v -> openUri(checkUri));
        checkPanel.addView(btnOpenCheck);
        root.addView(checkPanel);

        // ---- progress, status, log (shared)
        bar = new ProgressBar(this, null, android.R.attr.progressBarStyleHorizontal);
        bar.setIndeterminate(true);
        bar.setVisibility(View.GONE);
        root.addView(bar);
        statusView = text("", 15, Color.BLACK);
        root.addView(statusView);
        logView = text("", 11, Color.DKGRAY);
        root.addView(logView);
        btnOpenResult = button("Open the Excel file");
        btnOpenResult.setVisibility(View.GONE);
        btnOpenResult.setOnClickListener(v -> openUri(resultUri));
        root.addView(btnOpenResult);

        chooseApp("com.whatsapp", "WhatsApp", "WhatsApp");
        showTab(0);
    }

    private void showTab(int tab) {
        exportPanel.setVisibility(tab == 0 ? View.VISIBLE : View.GONE);
        checkPanel.setVisibility(tab == 1 ? View.VISIBLE : View.GONE);
        btnTabExport.setBackgroundColor(tab == 0 ? GREEN : GREY);
        btnTabExport.setTextColor(tab == 0 ? Color.WHITE : Color.BLACK);
        btnTabCheck.setBackgroundColor(tab == 1 ? GREEN : GREY);
        btnTabCheck.setTextColor(tab == 1 ? Color.WHITE : Color.BLACK);
    }

    // ------------------------------------------------------------------ step 1: choose the app
    private void chooseApp(String packageName, String name, String mediaFolder) {
        pkg = packageName;
        appName = name;
        folder = mediaFolder;
        loaded = null;
        btnWa.setBackgroundColor("com.whatsapp".equals(pkg) ? GREEN : GREY);
        btnWa.setTextColor("com.whatsapp".equals(pkg) ? Color.WHITE : Color.BLACK);
        btnBiz.setBackgroundColor("com.whatsapp.w4b".equals(pkg) ? GREEN : GREY);
        btnBiz.setTextColor("com.whatsapp.w4b".equals(pkg) ? Color.WHITE : Color.BLACK);
        instrView.setText("Make the backup file (once):\n"
                + "1. Open " + name + " > the three dots > Settings > Chats > Chat backup.\n"
                + "2. Tap \"End-to-end encrypted backup\" > Turn on > choose \"Use 64-digit encryption key instead\" > Continue.\n"
                + "3. " + name + " shows a 64-digit key. Copy it or write it down: you paste it below.\n"
                + "4. Finish, then tap BACK UP. Wait until the backup is complete.\n\n"
                + "The backup file is then here (Internal storage):\n"
                + "Android/media/" + packageName + "/" + mediaFolder + "/Databases/msgstore.db.crypt15");
        btnOpenWa.setText("Open " + name);
    }

    private void openWhatsApp() {
        Intent i = getPackageManager().getLaunchIntentForPackage(pkg);
        if (i == null) {
            Toast.makeText(this, appName + " is not installed on this phone.", Toast.LENGTH_LONG).show();
        } else {
            startActivity(i);
        }
    }

    // ------------------------------------------------------------------ files
    private void pickFile() {
        Intent i = new Intent(Intent.ACTION_OPEN_DOCUMENT);
        i.addCategory(Intent.CATEGORY_OPENABLE);
        i.setType("*/*");
        try {
            Uri start = DocumentsContract.buildDocumentUri("com.android.externalstorage.documents",
                    "primary:Android/media/" + pkg + "/" + folder + "/Databases");
            i.putExtra(DocumentsContract.EXTRA_INITIAL_URI, start);
        } catch (Exception ignored) {
            // the hint is optional
        }
        startActivityForResult(i, REQ_PICK);
    }

    private void pickLinks() {
        Intent i = new Intent(Intent.ACTION_OPEN_DOCUMENT);
        i.addCategory(Intent.CATEGORY_OPENABLE);
        i.setType("*/*");
        startActivityForResult(i, REQ_LINKS);
    }

    private String displayName(Uri uri, long[] sizeOut) {
        String name = "(unknown name)";
        Cursor c = getContentResolver().query(uri, null, null, null, null);
        if (c != null) {
            try {
                if (c.moveToFirst()) {
                    int ni = c.getColumnIndex(OpenableColumns.DISPLAY_NAME);
                    int si = c.getColumnIndex(OpenableColumns.SIZE);
                    if (ni >= 0) name = c.getString(ni);
                    if (si >= 0 && sizeOut != null) sizeOut[0] = c.getLong(si);
                }
            } finally {
                c.close();
            }
        }
        return name;
    }

    @Override
    protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        super.onActivityResult(requestCode, resultCode, data);
        if (resultCode != RESULT_OK || data == null || data.getData() == null) return;
        if (requestCode == REQ_LINKS) {
            linksUri = data.getData();
            linksView.setText("Chosen: " + displayName(linksUri, null));
            return;
        }
        if (requestCode != REQ_PICK) return;
        backupUri = data.getData();
        loaded = null;
        long[] size = {0};
        String name = displayName(backupUri, size);
        backupSize = size[0];
        String warn = "";
        String lower = name.toLowerCase(Locale.ROOT);
        if (lower.endsWith(".crypt14") || lower.endsWith(".crypt12") || lower.endsWith(".crypt8")) {
            warn = "\nThis is an older, normal backup that cannot be opened with a 64-digit key. Turn on end-to-end encrypted backup and make a new backup: it creates a .crypt15 file.";
        } else if (!lower.contains("crypt15")) {
            warn = "\nThe file name should contain \"crypt15\" (for example msgstore.db.crypt15).";
        }
        fileView.setText("Chosen: " + name + " (" + (backupSize / (1024 * 1024)) + " MB)" + warn);
    }

    // ------------------------------------------------------------------ actions
    private boolean checkSetup() {
        if (backupUri == null) {
            toast("Choose the backup file first (step 2).");
            return false;
        }
        try {
            Crypt15.parseKey(keyEdit.getText().toString());
        } catch (IllegalArgumentException e) {
            toast(e.getMessage());
            return false;
        }
        return true;
    }

    /** Runs the action, asking for the contacts permission first when it is wanted and not yet given. */
    private void withContacts(Runnable action) {
        if (contactsBox.isChecked() && checkSelfPermission(Manifest.permission.READ_CONTACTS) != PackageManager.PERMISSION_GRANTED) {
            afterPermission = action;
            requestPermissions(new String[] {Manifest.permission.READ_CONTACTS}, REQ_CONTACTS);
            return;
        }
        action.run();
    }

    @Override
    public void onRequestPermissionsResult(int requestCode, String[] permissions, int[] grantResults) {
        super.onRequestPermissionsResult(requestCode, permissions, grantResults);
        if (requestCode != REQ_CONTACTS) return;
        boolean ok = grantResults.length > 0 && grantResults[0] == PackageManager.PERMISSION_GRANTED;
        if (!ok) {
            contactsBox.setChecked(false);
            toast("Without the contacts permission the file will show numbers without names.");
        }
        Runnable a = afterPermission;
        afterPermission = null;
        if (a != null) a.run();
    }

    private void begin() {
        busy = true;
        logView.setText("");
        btnOpenResult.setVisibility(View.GONE);
        btnOpenCheck.setVisibility(View.GONE);
        btnGo.setEnabled(false);
        btnCheck.setEnabled(false);
        bar.setVisibility(View.VISIBLE);
    }

    private void end() {
        busy = false;
        runOnUiThread(() -> {
            btnGo.setEnabled(true);
            btnCheck.setEnabled(true);
            bar.setVisibility(View.GONE);
        });
    }

    private void onExportClicked() {
        if (busy || !checkSetup()) return;
        withContacts(() -> {
            if (busy) return;
            begin();
            final Uri uri = backupUri;
            final String keyText = keyEdit.getText().toString();
            final boolean useContacts = contactsOn();
            final Uri linksFile = linksUri;
            new Thread(() -> doExport(uri, keyText, useContacts, linksFile)).start();
        });
    }

    private void onCheckClicked() {
        if (busy || !checkSetup()) return;
        final String number = numberEdit.getText().toString();
        if (ContactBook.digits(number).length() < 7) {
            toast("Type the full number with the country code, for example 201012345678.");
            return;
        }
        withContacts(() -> {
            if (busy) return;
            begin();
            checkResultView.setText("");
            final Uri uri = backupUri;
            final String keyText = keyEdit.getText().toString();
            final boolean useContacts = contactsOn();
            final Uri linksFile = linksUri;
            new Thread(() -> doCheck(uri, keyText, useContacts, linksFile, number)).start();
        });
    }

    private boolean contactsOn() {
        return contactsBox.isChecked() && checkSelfPermission(Manifest.permission.READ_CONTACTS) == PackageManager.PERMISSION_GRANTED;
    }

    private void toast(String m) {
        Toast.makeText(this, m, Toast.LENGTH_LONG).show();
    }

    private void status(String s) {
        runOnUiThread(() -> statusView.setText(s));
    }

    private void log(String s) {
        runOnUiThread(() -> logView.setText(logView.getText() + s + "\n"));
    }

    private ContactBook loadContacts() {
        ContactBook book = new ContactBook();
        Cursor c = getContentResolver().query(ContactsContract.CommonDataKinds.Phone.CONTENT_URI,
                new String[] {ContactsContract.CommonDataKinds.Phone.DISPLAY_NAME, ContactsContract.CommonDataKinds.Phone.NUMBER},
                null, null, null);
        if (c != null) {
            try {
                while (c.moveToNext()) book.add(c.getString(0), c.getString(1));
            } finally {
                c.close();
            }
        }
        return book;
    }

    private Loaded ensureLoaded(final Uri uri, final String keyText, final boolean useContacts) throws Exception {
        byte[] key = Crypt15.parseKey(keyText);
        String id = uri + "|" + Arrays.hashCode(key) + "|" + useContacts;
        Loaded cur = loaded;
        if (cur != null && cur.id.equals(id)) {
            log("Using the backup that was already read.");
            return cur;
        }
        loaded = null;
        File dbFile = new File(getCacheDir(), "wa-backup-decrypted.db");
        try {
            if (backupSize > 0 && getCacheDir().getUsableSpace() < backupSize * 3) {
                throw new IOException("Not enough free space on the phone. About " + (backupSize * 3 / (1024 * 1024)) + " MB are needed temporarily.");
            }
            status("Step 1: opening the backup (this can take several minutes)...");
            final long total = Math.max(1, backupSize);
            Crypt15.decryptToFile(() -> {
                InputStream in = getContentResolver().openInputStream(uri);
                if (in == null) throw new IOException("Cannot open the chosen file.");
                return in;
            }, key, dbFile, done -> status("Step 1: opening the backup... " + Math.min(99, done * 100 / total) + "%"));

            status("Step 2: reading groups, members and message dates (can take several minutes)...");
            SQLiteDatabase sq = SQLiteDatabase.openDatabase(dbFile.getPath(), null, SQLiteDatabase.OPEN_READONLY);
            BackupReader.Result res;
            try {
                res = BackupReader.read(new AndroidSql(sq), m -> log(m));
            } finally {
                sq.close();
            }
            ContactBook book = useContacts ? loadContacts() : null;
            if (book != null) log("Phone contacts read: " + book.size());
            Loaded l = new Loaded(id, res, book);
            loaded = l;
            return l;
        } finally {
            //noinspection ResultOfMethodCallIgnored
            dbFile.delete();
        }
    }

    private LinkBook readLinks(final Uri linksFile) {
        if (linksFile == null) return null;
        try {
            LinkBook links = LinkBook.fromXlsx(() -> {
                InputStream in = getContentResolver().openInputStream(linksFile);
                if (in == null) throw new IOException("Cannot open the links file.");
                return in;
            });
            log("Group links found in the file: " + links.size());
            return links;
        } catch (Exception e) {
            log("Could not read the links file (" + e.getMessage() + "). The link column stays empty.");
            return null;
        }
    }

    private Uri createDownload(String name) throws IOException {
        ContentValues v = new ContentValues();
        v.put(MediaStore.Downloads.DISPLAY_NAME, name);
        v.put(MediaStore.Downloads.MIME_TYPE, MIME);
        v.put(MediaStore.Downloads.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS);
        Uri out = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, v);
        if (out == null) throw new IOException("Could not create the file in the Downloads folder.");
        return out;
    }

    private String stamp() {
        return new SimpleDateFormat("yyyy-MM-dd-HH-mm", Locale.US).format(new Date());
    }

    private void failed(Throwable t) {
        if (t instanceof OutOfMemoryError) {
            status("Stopped: the phone ran out of memory while reading this backup.");
        } else {
            String m = t.getMessage() == null ? t.getClass().getSimpleName() : t.getMessage();
            status("Stopped: " + m);
        }
    }

    private void doExport(final Uri uri, final String keyText, final boolean useContacts, final Uri linksFile) {
        try {
            Loaded l = ensureLoaded(uri, keyText, useContacts);
            LinkBook links = readLinks(linksFile);
            status("Step 3: creating the Excel file...");
            String name = "whatsapp_groups_backup_" + stamp() + ".xlsx";
            Uri out = createDownload(name);
            OutputStream os = getContentResolver().openOutputStream(out);
            if (os == null) throw new IOException("Could not write to the Downloads folder.");
            try {
                ReportBuilder.write(os, l.res, l.book, links, appName);
            } finally {
                os.close();
            }
            resultUri = out;
            status("Finished. The Excel file is in your Downloads folder: " + name);
            runOnUiThread(() -> btnOpenResult.setVisibility(View.VISIBLE));
        } catch (Throwable t) {
            failed(t);
        } finally {
            end();
        }
    }

    private void doCheck(final Uri uri, final String keyText, final boolean useContacts, final Uri linksFile, final String number) {
        try {
            Loaded l = ensureLoaded(uri, keyText, useContacts);
            LinkBook links = readLinks(linksFile);
            status("Creating the report for this number...");
            String name = "whatsapp_number_report_" + ContactBook.digits(number) + "_" + stamp() + ".xlsx";
            Uri out = createDownload(name);
            OutputStream os = getContentResolver().openOutputStream(out);
            if (os == null) throw new IOException("Could not write to the Downloads folder.");
            final String summary;
            try {
                summary = NumberReport.write(os, l.res, l.book, links, number, appName);
            } finally {
                os.close();
            }
            checkUri = out;
            status("Finished. The report is in your Downloads folder: " + name);
            runOnUiThread(() -> {
                checkResultView.setText(summary);
                btnOpenCheck.setVisibility(View.VISIBLE);
            });
        } catch (Throwable t) {
            failed(t);
        } finally {
            end();
        }
    }

    private void openUri(Uri uri) {
        if (uri == null) return;
        try {
            Intent i = new Intent(Intent.ACTION_VIEW);
            i.setDataAndType(uri, MIME);
            i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_ACTIVITY_NEW_TASK);
            startActivity(i);
        } catch (Exception e) {
            toast("Saved in your Downloads folder. Open it with an Excel app or Google Sheets.");
        }
    }
}

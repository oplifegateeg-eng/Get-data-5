package com.example.wagroupsexporter;

import java.io.IOException;
import java.io.OutputStream;
import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.Date;
import java.util.List;
import java.util.Locale;

/** Report for one phone number: every group it is in, who created each group, who the admins are, and whether you are admin. */
public final class NumberReport {
    private NumberReport() { }

    private static String fmt(long t) {
        return t <= 0 ? "" : new SimpleDateFormat("yyyy-MM-dd HH:mm", Locale.US).format(new Date(t));
    }

    private static String who(BackupReader.Member m) {
        if (m.isMe) return "(you)";
        String n = m.number.isEmpty() ? "Hidden" : m.number;
        return m.savedName.isEmpty() ? n : m.savedName + ":" + n;
    }

    private static boolean same(BackupReader.Member m, String key) {
        return !m.isMe && !m.number.isEmpty() && ContactBook.key(m.number).equals(key);
    }

    /** Writes the Excel report and returns a short text for the screen. */
    public static String write(OutputStream os, BackupReader.Result res, ContactBook book, LinkBook links, String number, String appName)
            throws IOException {
        String digits = ContactBook.digits(number);
        if (digits.length() < 7) {
            throw new IllegalArgumentException("Type the full number with the country code, for example 201012345678.");
        }
        ReportBuilder.applyContacts(res, book);
        String key = ContactBook.key(digits);
        String savedName = book == null ? null : book.lookup(digits);

        List<BackupReader.Group> groups = new ArrayList<>(res.groups);
        groups.sort(Comparator.comparing(g -> g.name.toLowerCase(Locale.ROOT)));

        List<Object[]> rows = new ArrayList<>();
        List<Object[]> adminRows = new ArrayList<>();
        int found = 0, asAdmin = 0, asCreator = 0, iAmAdmin = 0, iAmAdminKnown = 0;
        StringBuilder preview = new StringBuilder();
        for (BackupReader.Group g : groups) {
            BackupReader.Member target = null;
            for (BackupReader.Member m : g.members) {
                if (same(m, key)) {
                    target = m;
                    break;
                }
            }
            if (target == null) continue;
            found++;
            if (target.rank > 0) asAdmin++;
            if (target.rank > 1) asCreator++;
            if (g.meKnown) iAmAdminKnown++;
            if (g.meAdmin) iAmAdmin++;

            String creator = "(the creator is not in the group any more, or unknown)";
            StringBuilder admins = new StringBuilder();
            for (BackupReader.Member m : g.members) {
                if (m.rank > 1) creator = who(m);
                if (m.rank > 0) {
                    if (admins.length() > 0) admins.append(" | ");
                    admins.append(who(m));
                }
            }
            String me = !g.meKnown ? "Unknown" : (g.meAdmin ? "Yes" : "No");
            String role = target.rank > 1 ? "Creator" : (target.rank > 0 ? "Admin" : "Member");
            Object[] row = {g.name, links == null ? "" : (links.lookup(g.name) != null ? links.lookup(g.name) : "(no link for this group in the file)"),
                    fmt(g.created), creator, admins.toString(), me, role, g.members.size(),
                    target.joinTs > 0 ? fmt(target.joinTs) : "(no join event in backup)", Long.valueOf(target.textCount),
                    target.lastMsg > 0 ? fmt(target.lastMsg) : "(no message in backup)"};
            rows.add(row);
            if (g.meAdmin) adminRows.add(row);
            if (found <= 12) {
                preview.append("\n- ").append(g.name).append("  [").append(role).append("; created by ").append(creator)
                        .append("; you: ").append(me.equals("Yes") ? "admin" : (me.equals("No") ? "not admin" : "unknown")).append("]");
            }
        }

        List<XlsxWriter.Sheet> sheets = new ArrayList<>();
        List<Object[]> sum = new ArrayList<>();
        sum.add(new Object[] {"Number checked", "+" + digits});
        sum.add(new Object[] {"Saved in my contacts as", savedName == null ? "(not saved, or contacts permission not used)" : savedName});
        sum.add(new Object[] {"Source", appName + " backup file"});
        sum.add(new Object[] {"Groups this number is in", found});
        sum.add(new Object[] {"  of which this number is admin", asAdmin});
        sum.add(new Object[] {"  of which this number created the group", asCreator});
        sum.add(new Object[] {"  of which I am admin", iAmAdminKnown == 0 && found > 0 ? "unknown" : (Object) Integer.valueOf(iAmAdmin)});
        sum.add(new Object[] {"Groups in the backup in total", groups.size()});
        sum.add(new Object[] {"Note", "Only groups with a chat in the backup are included. If the number is hidden by WhatsApp (not shown as a phone number) it cannot be found."});
        sheets.add(new XlsxWriter.Sheet("Summary", new Object[] {"Check", "Value"}, sum, new int[] {44, 80}));
        Object[] head = {"Group Name", "Group Invite Link", "Group Creation Date", "Who Created The Group", "Admins Of The Group", "Am I Admin?",
                "This Number Is", "Members Count", "Join Date", "Text Messages By This Number", "Last Message By This Number"};
        int[] w = {34, 44, 18, 36, 60, 12, 14, 12, 22, 16, 24};
        sheets.add(new XlsxWriter.Sheet("Groups Of This Number", head, rows, w));
        sheets.add(new XlsxWriter.Sheet("Groups Where I Am Admin", head, adminRows, w));
        XlsxWriter.write(os, sheets);

        StringBuilder text = new StringBuilder();
        text.append("Number +").append(digits);
        if (savedName != null) text.append(" (saved as ").append(savedName).append(")");
        text.append("\nIs in ").append(found).append(" group(s): admin in ").append(asAdmin).append(", created ").append(asCreator)
                .append(", you are admin in ").append(iAmAdminKnown == 0 && found > 0 ? "an unknown number of" : String.valueOf(iAmAdmin)).append(" of them.");
        if (found == 0) text.append("\nThis number is not in any group of this backup (or WhatsApp hides its number).");
        text.append(preview);
        if (found > 12) text.append("\n... and ").append(found - 12).append(" more (see the Excel report).");
        return text.toString();
    }
}

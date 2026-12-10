package com.example.wagroupsexporter;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import javax.xml.parsers.SAXParserFactory;
import org.xml.sax.Attributes;
import org.xml.sax.InputSource;
import org.xml.sax.SAXException;
import org.xml.sax.helpers.DefaultHandler;

/**
 * Group invite links. WhatsApp does not keep them in a backup, so they come from the Excel file made by the PC
 * program (sheet "Groups", columns "Group Name" and "Group Link") and are matched by group name.
 */
public final class LinkBook {
    private final Map<String, Set<String>> byName = new HashMap<>();

    static String norm(String s) {
        return s == null ? "" : s.trim().replaceAll("\\s+", " ").toLowerCase(Locale.ROOT);
    }

    public int size() {
        int n = 0;
        for (Set<String> v : byName.values()) if (v.size() == 1) n++;
        return n;
    }

    /** The link of this group, or null when the file has none (or several groups share the name). */
    public String lookup(String groupName) {
        Set<String> v = byName.get(norm(groupName));
        return v != null && v.size() == 1 ? v.iterator().next() : null;
    }

    public boolean ambiguous(String groupName) {
        Set<String> v = byName.get(norm(groupName));
        return v != null && v.size() > 1;
    }

    void add(String name, String link) {
        if (name == null || link == null) return;
        String l = link.trim();
        if (!l.contains("chat.whatsapp.com/")) return;
        byName.computeIfAbsent(norm(name), k -> new LinkedHashSet<>()).add(l);
    }

    // ------------------------------------------------------------------ xlsx reading
    private static final class Cell {
        int col;
        String type = "";
        String text = "";
    }

    private static int colIndex(String ref) {
        int n = 0;
        for (int i = 0; i < ref.length(); i++) {
            char c = ref.charAt(i);
            if (c < 'A' || c > 'Z') break;
            n = n * 26 + (c - 'A' + 1);
        }
        return n - 1;
    }

    private static byte[] readAll(InputStream in) throws IOException {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        byte[] buf = new byte[1 << 16];
        int r;
        while ((r = in.read(buf)) >= 0) out.write(buf, 0, r);
        return out.toByteArray();
    }

    private static void parse(InputStream in, DefaultHandler h) throws Exception {
        SAXParserFactory f = SAXParserFactory.newInstance();
        f.setNamespaceAware(false);
        f.newSAXParser().parse(new InputSource(in), h);
    }

    /** Opens the zip again from the start (the file can be on a slow content provider, so streams are re-opened). */
    private static byte[] entry(Crypt15.Source src, String name) throws IOException {
        try (ZipInputStream z = new ZipInputStream(src.open())) {
            ZipEntry e;
            while ((e = z.getNextEntry()) != null) {
                if (e.getName().equals(name)) return readAll(z);
            }
        }
        return null;
    }

    private static final class Stop extends SAXException {
        private static final long serialVersionUID = 1L;

        Stop() {
            super("stop");
        }
    }

    public static LinkBook fromXlsx(Crypt15.Source src) throws Exception {
        // 1. which file holds the sheet "Groups"?
        byte[] wb = entry(src, "xl/workbook.xml");
        byte[] rels = entry(src, "xl/_rels/workbook.xml.rels");
        if (wb == null || rels == null) throw new IOException("This is not an Excel (.xlsx) file.");
        List<String[]> sheets = new ArrayList<>();   // {name, rId}
        parse(new ByteArrayInputStream(wb), new DefaultHandler() {
            @Override public void startElement(String u, String l, String q, Attributes a) {
                if (q.equals("sheet") || q.endsWith(":sheet")) {
                    String rid = a.getValue("r:id");
                    if (rid == null) rid = a.getValue("id");
                    sheets.add(new String[] {a.getValue("name"), rid});
                }
            }
        });
        Map<String, String> targets = new HashMap<>();
        parse(new ByteArrayInputStream(rels), new DefaultHandler() {
            @Override public void startElement(String u, String l, String q, Attributes a) {
                if (q.equals("Relationship")) targets.put(a.getValue("Id"), a.getValue("Target"));
            }
        });
        String path = null;
        for (String[] s : sheets) {
            if (s[0] != null && s[0].trim().equalsIgnoreCase("Groups")) {
                String t = targets.get(s[1]);
                if (t != null) path = t.startsWith("/") ? t.substring(1) : "xl/" + t;
            }
        }
        if (path == null) throw new IOException("The Excel file has no sheet named \"Groups\". Choose the file made by the PC program.");

        // 2. read the cells of that sheet
        Map<Integer, List<Cell>> rows = new HashMap<>();
        try (ZipInputStream z = new ZipInputStream(src.open())) {
            ZipEntry e;
            while ((e = z.getNextEntry()) != null) {
                if (!e.getName().equals(path)) continue;
                final int[] counter = {0};
                parse(z, new DefaultHandler() {
                    int row;
                    Cell cell;
                    boolean inV, inT;
                    final StringBuilder text = new StringBuilder();

                    @Override public void startElement(String u, String l, String q, Attributes a) {
                        if (q.equals("row")) {
                            String r = a.getValue("r");
                            row = r != null ? Integer.parseInt(r) : row + 1;
                        } else if (q.equals("c") && counter[0] < 300000) {
                            counter[0]++;
                            cell = new Cell();
                            String ref = a.getValue("r");
                            cell.col = ref != null ? colIndex(ref) : 0;
                            String t = a.getValue("t");
                            cell.type = t == null ? "n" : t;
                            text.setLength(0);
                        } else if (q.equals("v")) {
                            inV = true;
                        } else if (q.equals("t") && cell != null) {
                            inT = true;
                        }
                    }

                    @Override public void characters(char[] ch, int start, int length) {
                        if (cell != null && (inV || inT)) text.append(ch, start, length);
                    }

                    @Override public void endElement(String u, String l, String q) {
                        if (q.equals("v")) {
                            inV = false;
                        } else if (q.equals("t")) {
                            inT = false;
                        } else if (q.equals("c") && cell != null) {
                            cell.text = text.toString();
                            rows.computeIfAbsent(row, k -> new ArrayList<>()).add(cell);
                            cell = null;
                        }
                    }
                });
                break;
            }
        }

        // 3. resolve the shared strings that the sheet uses (the rest of the file is skipped)
        Set<Integer> need = new HashSet<>();
        for (List<Cell> cs : rows.values()) {
            for (Cell c : cs) {
                if (c.type.equals("s")) {
                    try { need.add(Integer.parseInt(c.text.trim())); } catch (NumberFormatException ignored) { }
                }
            }
        }
        Map<Integer, String> shared = new HashMap<>();
        if (!need.isEmpty()) {
            try (ZipInputStream z = new ZipInputStream(src.open())) {
                ZipEntry e;
                while ((e = z.getNextEntry()) != null) {
                    if (!e.getName().equals("xl/sharedStrings.xml")) continue;
                    try {
                        parse(z, new DefaultHandler() {
                            int index = -1, skip;
                            boolean inSi, inT;
                            final StringBuilder text = new StringBuilder();

                            @Override public void startElement(String u, String l, String q, Attributes a) {
                                if (q.equals("si")) {
                                    index++;
                                    inSi = true;
                                    text.setLength(0);
                                } else if (q.equals("rPh")) {
                                    skip++;
                                } else if (q.equals("t") && inSi && skip == 0) {
                                    inT = true;
                                }
                            }

                            @Override public void characters(char[] ch, int start, int length) {
                                if (inT && need.contains(index)) text.append(ch, start, length);
                            }

                            @Override public void endElement(String u, String l, String q) throws SAXException {
                                if (q.equals("t")) {
                                    inT = false;
                                } else if (q.equals("rPh")) {
                                    skip--;
                                } else if (q.equals("si")) {
                                    if (need.contains(index)) shared.put(index, text.toString());
                                    inSi = false;
                                    if (shared.size() >= need.size()) throw new Stop();
                                }
                            }
                        });
                    } catch (Stop ignored) {
                        // found everything that is needed
                    }
                    break;
                }
            }
        }

        // 4. find the columns and collect name -> link
        List<Cell> header = rows.get(1);
        if (header == null) throw new IOException("The sheet \"Groups\" is empty.");
        int nameCol = -1, linkCol = -1;
        for (Cell c : header) {
            String t = norm(valueOf(c, shared));
            if (t.equals("group name")) nameCol = c.col;
            if (t.equals("group link")) linkCol = c.col;
        }
        if (nameCol < 0 || linkCol < 0) throw new IOException("The sheet \"Groups\" needs the columns \"Group Name\" and \"Group Link\".");
        LinkBook book = new LinkBook();
        for (Map.Entry<Integer, List<Cell>> e : rows.entrySet()) {
            if (e.getKey() == 1) continue;
            String name = null, link = null;
            for (Cell c : e.getValue()) {
                if (c.col == nameCol) name = valueOf(c, shared);
                if (c.col == linkCol) link = valueOf(c, shared);
            }
            book.add(name, link);
        }
        return book;
    }

    private static String valueOf(Cell c, Map<Integer, String> shared) {
        if (c.type.equals("s")) {
            try {
                String s = shared.get(Integer.parseInt(c.text.trim()));
                return s == null ? "" : s;
            } catch (NumberFormatException e) {
                return "";
            }
        }
        return c.text;
    }
}

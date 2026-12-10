WhatsApp Groups Exporter (Android) - reads the backup file of WhatsApp / WhatsApp Business on the phone
======================================================================================================

WHAT IT DOES
  You choose WhatsApp or WhatsApp Business. The app opens the end-to-end encrypted backup file that WhatsApp makes
  on the phone (msgstore.db.crypt15) with your own 64-digit key. It has two tabs.

  TAB "Excel export" creates an Excel file in Downloads with these sheets:
    Summary, Groups, My Admin Groups, Members, Saved Contacts Groups, Contacts, Issues
  - Groups: every group in the backup, "Group Invite Link" (from the PC program's file, see below), creation date,
    last activity date, messages in the backup, members, admins, whether you are admin
  - Members: one row per member and group, with the group's creation date, the member's last message in the group,
    and - for members saved in your phone contacts - "Join Date" and "Text Messages In This Group"
  - Saved Contacts Groups: one row per saved contact and group (all groups each saved number is in, whether the
    contact is admin or the creator, join date, number of text messages, last message, and whether you are admin)
  - Contacts: your phone contacts with their groups in one cell

  TAB "Check a number": type any phone number (with the country code). The app reports how many groups that number
  is in, who created each group, who the admins are, whether you are admin, and the number's own role, join date and
  messages. You see a short summary on the screen and get an Excel report in Downloads.

  "Text Messages" means messages that contain text (this includes captions of photos and videos). Photos without
  text, voice notes, stickers, calls and group events are not counted. The Summary sheet shows how many text
  messages could not be given to a current member (people who left the group, or whose number WhatsApp hides).

  The app has NO internet permission. The key and the messages never leave the phone, and the temporary decrypted
  copy is deleted when the work ends.

INVITE LINKS
  WhatsApp does not store invite links in a backup. To fill the "Group Invite Link" column of the Groups sheet,
  tap "Choose the PC program's Excel file" (tab "Excel export") and pick the Excel file made by the PC program
  (its sheet "Groups" has the columns "Group Name" and "Group Link"). Links are matched by group name.
  Without that file the column stays empty.

NOT INCLUDED
  - Names of people who are not in your phone contacts (WhatsApp does not keep them in the backup).
  - Anything newer than the backup: make a fresh backup right before you use the app.
  - Join dates older than the group events that WhatsApp still keeps: the cell says "(no join event in backup)".
    If no join dates appear at all, the Issues sheet lists the event types found in your backup.
  - Adding or removing members, and reading invite links from the WhatsApp screens: not built yet.

UPDATE YOUR GITHUB PROJECT (the repository you already have)
  1. Unzip this file on your PC. It contains a folder named WaGroupsExporterAndroid (same name as before).
  2. In your repository click "Add file" > "Upload files". Drag the folder WaGroupsExporterAndroid into the page
     (the whole folder) and click "Commit changes". Files with the same path are replaced.
  3. Open the "Actions" tab. A new "Build APK" run starts by itself (5-10 minutes).
  4. When it has a green tick, open "Releases" on the repository main page, open the newest release and download
     app-debug.apk. Install it on the phone (allow "Install unknown apps" for your browser if asked).

USE ON THE PHONE
  1. Open the app and choose WhatsApp or WhatsApp Business.
  2. Make the encrypted backup (the app shows the steps): WhatsApp > Settings > Chats > Chat backup >
     End-to-end encrypted backup > Turn on > "Use 64-digit encryption key instead". Copy the 64-digit key, then tap BACK UP.
  3. Tap "Choose msgstore.db.crypt15" and pick the file:
        Android/media/com.whatsapp/WhatsApp/Databases/msgstore.db.crypt15
        (WhatsApp Business: Android/media/com.whatsapp.w4b/WhatsApp Business/Databases/msgstore.db.crypt15)
  4. Paste the 64-digit key. Keep "Use my phone contacts" ticked for names and the saved-contacts sheet.
  5. Choose a tab: "Create the Excel file", or type a number and tap "Check this number".
     Decrypting and reading a big backup can take several minutes; keep the screen on and the phone charging.
     The second action in the same session reuses what was already read.

IF SOMETHING FAILS
  The status line explains the problem. "Could not decrypt" means the key, the file type (crypt14/crypt12 cannot be
  used) or the backup date does not fit; the message shows the first bytes of the file. The Issues sheet of the Excel
  file lists every group that could not be read completely and any database notes. Send me the text you see.

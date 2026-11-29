# ArNotes

Simple notes that live in **your own Google Drive**: each note is a Google Doc, tags and the note list live in a Google Sheet, and attachments sit in a Drive folder. ArNotes is an installable web app (phone or computer) with an Inbox for new notes, a Cabinet for filed ones, nested tags, search, batch actions, and a Drop folder that turns any file into a note.

**App:** https://mtnst8.github.io/ArNotes/

## Using ArNotes

1. Open the app link above on your phone or computer.
2. Paste your **pairing link** (or enter your server address and key) and tap **Connect**.
3. Install it:
   - **Android (Chrome):** ⋮ → *Install app* / *Add to Home screen*. Once installed, you can share photos and files from other apps straight into ArNotes (Share → ArNotes).
   - **iPhone (Safari):** Share → *Add to Home Screen*.
   - **Computer (Chrome/Edge):** the install icon in the address bar.

To add another device, open **Settings → Devices → Copy pairing link** in ArNotes and open that link on the new device. Anyone with the pairing link can open your notes, so keep it private. To cut off every device, run `apiRotateKey` in your server's script editor and pair again.

### Saving web pages and bookmarks

- **Android phone:** in Chrome open the page, then ⋮ → **Share → ArNotes**.
- **Computer:** in ArNotes open **Settings → Getting things in → Save to ArNotes button** and drag the **📌 Save to ArNotes** button to your bookmarks bar (Ctrl+Shift+B shows the bar; do it once per Chrome profile). Click it on any page to save it; select text first to keep it with the page.
- **Anywhere:** email the link to your ArNotes address.

A video played inside Google's search results is saved as its YouTube link (starting where you paused it), not the search page.

A note that is just a link gets the page's title, a short description and its picture. Some big store sites block this; those notes are named after the address.

### Home

Home is a set of boxes: Tasks, Notes, Scratch pad, Pinned note, Inbox, Shortcuts and Tags. Drag a box by its title to move it (on a phone, press and hold the title first). Each device remembers its own layout; **Reset box layout** at the bottom puts it back.

### Receipts: billed

Tick the box in the **Billed** column of the Receipts table (or on a receipt's preview card) to mark it billed to the customer today; untick to mark it not billed. Undo works for a few seconds. To bill many at once, tick the rows on the left and press **✓ Mark billed**.

### No doubles

If the app is put away in the middle of saving several shared photos, the phone may send one again when you come back; ArNotes spots the identical file and keeps just the one note. Keep ArNotes open until it says the photos were added, since uploads pause while it's in the background.

A photo or file shared from your phone is saved straight with the note's attachments, so the 15-minute Drop folder check can never make a second note of it, and a file that is already a note's attachment is never turned into another note. An email is never saved twice, even if its Gmail label is renamed. Phone photos are named with the time to the second (Photo Nov 8, 2026 2:21:05 PM), so pictures taken the same minute don't look like copies.

### It's a business card

ArNotes reads new photos and spots most business cards by itself. For the ones it misses, or anything it filed as something else, you can say so:

- **A photo:** tick it in Photos (or open it) and press **👤 Business card**. Tick several to do them all at once.
- **A note:** press **👤 It's a business card** on the note or its Inbox preview, or tick notes and press **👤 Business card** on the selection bar.

ArNotes reads the picture (the linked photo, a picture attachment, or a picture inside the note; with no picture, the note's own words), names the note **Name — Business**, and tags it **Business Card**. A photo becomes a note in your Inbox that points at the photo (no copy). On a regular note the name, business, phone and email it read are added as text at the end, so they can be searched and copied. If the note was filed as a Receipt or Document, that tag comes off (and it leaves the Receipts table). If no name can be read, the note is still tagged Business Card and keeps its title.

### Tagging a new note

In **＋ Note**, press **🏷 Add tags** under the title to pick tags (or make new ones) before saving. Click a tag chip to take it off. **Save → Inbox** works as before; once the note has a tag, **Save → Cabinet** files it straight away.

### Editing in the Inbox

Click into a note's text in the Inbox preview (or press **✏️ Edit**) and you can type right there in the preview. Press **Save** (or Ctrl+S) when finished, **Cancel** (or Esc) to throw the changes away. On a phone, ✏️ Edit opens ArNotes' full-screen editor. If notes are ticked in the list, the preview is locked until you clear the selection.

On a computer, **✏️ Edit** opens ArNotes' own editor, which works whatever Google account the browser is signed in to. The note looks the way it does in the preview, pictures included; you change the text, and pictures stay as they are (tables and other special content show as grey boxes). To use Google Docs' editor instead, press **Use Google Docs editor instead** at the top of ArNotes' editor (remembered on that computer). If Google's editor then says **You need access**, that browser isn't signed in to your ArNotes Google account: use **Sign in to it** under the editor, or switch back with **✏️ Use ArNotes' editor**.

### New tags

Type a new tag name in a note's **Add tag…** box (or a photo's tag box) and press Enter: ArNotes asks where it goes (pick the parent tag, or *top level*), then creates it and tags the note. Shortcut: type **Parent/Child** (or **Parent > Child**) and it's created straight under that parent, e.g. `Brewing Equipment/Canner`.

### Merging notes

Tick two or more notes and press **Merge**. The note at the top of the list is kept (↑ moves another to the top); the others' text is added to it under their titles, and their tags and attachments come along. The other notes go to **Trash**, where **↩ Restore** brings them back for 30 days.

### Spreadsheet notes

**＋ Note → ▦ Spreadsheet** makes a blank Google Sheet that is a note like any other: title, tags, Inbox, Cabinet, search, Tasks and Trash all work the same. Handy for back-of-the-envelope math, parts lists, logs and counts. On a computer it opens for editing right inside ArNotes (✏️ Edit here); on a phone it opens in the Google Sheets app. The preview shows the sheet as a table (formulas worked out, every tab); Print, Download, Send and Export for AI handle it as a spreadsheet. A spreadsheet note can't be merged with other notes, and ＋ Add text is for regular notes only.

### Editing on a phone

Google's editor won't run inside a web page on a phone, so on a phone **✏️ Edit** (on a note or its Inbox preview) opens ArNotes' own quick editor: the note's text with bold, italic, underline, a heading style and bullet or numbered lists, and **Save**. Pictures, tables and other content stay exactly as they are, shown as grey boxes; the text around them is editable. Only the sections you change are rewritten. If the note was changed somewhere else since you opened it, Save says so instead of overwriting. Spreadsheet notes open in the Google Sheets app. For anything more, use **Edit in Google Docs** (with the Google Docs app installed it opens straight into editing).

### Inviting by text

In **Settings → Sharing & people**, **📱 Text invite** adds the person (no email sent) and shows a short message with their personal setup link; on a phone **📱 Open Messages** puts it in a new text, **Share…** offers WhatsApp, Messenger and the rest, and **Copy** works anywhere. Anyone still waiting to set up has a **📱 Text** button on their row, so an invite email that didn't arrive (check Spam first) can be sent as a text instead. It's the same link the email carries.

### Places and AI answers

**Places:** share a place or dropped pin from Google Maps, Apple Maps, Waze or MapQuest to ArNotes (phone: Share → ArNotes; computer: 📌 Save to ArNotes on the map page, or paste the link into ＋ Note). The note gets 📍 the place name and address, the coordinates, a small map (OpenStreetMap), and **Open in Maps** (opens the Maps app on a phone); it's tagged **Where**. Short links like maps.app.goo.gl are followed to find the place.

**AI answers:** text pasted into ＋ Note or shared to ArNotes that's written in Markdown (what Claude, ChatGPT and Gemini copy out: `**bold**`, `#` headings, `-` lists, tables, code) is turned into real formatting. Plain text is left as it is. On a computer, selecting the answer and clicking 📌 Save to ArNotes keeps the text and a link back to the chat.

### ArNotes Friends (sharing between ArNotes users)

Share a note with friends who use ArNotes: **👥 Share** on a note, on the selection bar for several notes, or **👥 Share with friends** on a tag (its page or ⋯ menu) to share every note with that tag, including ones you tag later (within 15 minutes; taking the tag off unshares it). Pick friends (add them by their Google account email the first time) and **View only** (default) or **Edit**.

How it works with Google Drive: the note's Google Doc and its attachments are shared from your Drive to their Google account; nothing is copied and it doesn't use their storage. View only = Google Viewer with downloading, printing and copying turned off. Edit = Google Editor (you both see changes; Google keeps version history) with re-sharing turned off. Google's own "shared with you" email isn't sent: their ArNotes finds the note by a marker on the file (within 15 minutes, or ⟳ Check for new) and lists it in **Shared with me** on Home, tagged **ArNotes Friends › your name**. Friend's notes open in Google's own viewer (or editor, if you can edit). **⧉ Save a copy** keeps your own copy when they let you edit. Stop sharing from the same 👥 Share box, or remove a friend in **Settings → Sharing & people → ArNotes Friends** (stops sharing everything with them). Your tags are never shared.

### Trash

Deleting a note moves it to **Trash** (left menu), with Undo for a few seconds. It waits there 30 days with its tags and filing, then is deleted for good (its Google Doc goes to Google Drive's trash). In Trash, tick notes and press **↩ Restore** to put them back where they were, or **Delete forever**; **Empty trash** clears it. Notes in the Trash stay out of search, tags, receipts and shared links. Deleted photos still go straight to Google Drive's trash.

### Tasks

Put any note on the to-do list with **☑ Add to Tasks** (on the note, its Inbox preview, or the selection bar for several notes); press it again (**✓ In Tasks**) to take it off. Photos too: **☑ Add to Tasks** in the photo viewer, or on the Photos selection bar, makes one task note with the photo(s) in it.

In the **Tasks** box on Home, type a task and press Enter (or **＋ Add task**); the line clears for the next one. Click a task to open it for editing. The box shows 7 tasks at a time; scroll for the rest. Any note tagged **Tasks** (When › Now › Tasks) appears there too. Tap its tag to move it to another When tag, tick it and press **✓ Completed** (moves it to When › Completed), or **🗑 Delete task** (trash, with Undo). The Tasks and Cash tags come with ArNotes.

Every ArNotes starts with four notes in Tasks: **Welcome to ArNotes** (the overview), **1. Install ArNotes on your phone and computer**, **2. Getting started: everything in one place** and **3. How to use ArNotes**. Their links open parts of your own ArNotes. Each update adds a **What's new in ArNotes: Release N** note to Tasks.

The full how-to for users is the **Getting started** guide inside the app (Settings → Help & backup → Getting started).

## Set up your own ArNotes

Each person runs their own small, free "server" in their own Google account, so nobody else can see your notes, including the person who made the app.

1. Create a new Google Sheet (it becomes your note index) → **Extensions → Apps Script**.
2. In the script editor, create files named `Code.gs`, `Batch.gs` and `Index.html`, and paste in the matching files from the [`server/`](server/) folder.
3. Save, pick the function **`setup`** and click **Run**. Approve the permission prompt (Google will say the app is unverified, because it's your own script: *Advanced → Go to …*). This creates an `ArNotes` folder in your Drive with `Notes` and `Attachments` and a starter tag list.
4. Run **`installDropTrigger`**. This creates `ArNotes/Drop`, where any file you put becomes an Inbox note within 15 minutes.
5. Run **`apiSetup`**. The log shows your **private key**.
6. **Deploy → New deployment → Web app**, with *Execute as: Me* and *Who has access: Anyone*. Copy the **Web app URL**.
7. Open the app, choose **Or enter server address and key**, and paste the URL and key. Then use **Settings → Devices → Copy pairing link** to set up your other devices.

"Who has access: Anyone" only lets the app reach your server. Every request must carry your private key, and anything without it is refused.

### Importing from Evernote

`server/Code.gs` includes an Evernote importer (Sheet menu **ArNotes → Start / resume Evernote import**). It expects an `ArNote-import` folder in Drive with `notes.jsonl` and an `attachments/` folder, produced from your `.enex` export.

## Linked Drive files

Keep files where they are in Drive and still have them in ArNotes:

- **Inbox → 🔗 Link Drive files**: browse My Drive or Shared with me (or search by name), tick files or folders, or paste links.
- Or in Drive (or the Drive phone app): **Organize → Add shortcut → ArNotes › Link**. They show up within 15 minutes.
- A linked **folder** puts every file in it (and its sub-folders) in the Cabinet, tagged with the folder's name. New files are added on each check; stop it in **Settings → Getting things in → Linked Drive folders**.

ArNotes never renames, edits, stars or deletes a linked file. "Remove link" only removes the note.

## Other Google accounts

Linked files are tagged with the Google account that owns them (for example `@brian-mountainstatebrewing`), under the tag **Accounts**. To bring in files from a second account, such as a work account, share its folders from that account with the Google account your ArNotes runs in. Then link them from **🔗 Link Drive files → Shared with me**. Rename account tags like any other tag. **Settings → Getting things in → Google accounts** lists them.

## Sharing a tag with other people

Open a tag and choose **Share…** (or ⋯ → Share… on the Tags page). Type who it's for and **Create link**, then send them the link.

- People with the link see that tag's notes, including sub-tags, read-only. They can search, read, print and download attachments. They don't need a Google account or their own ArNotes.
- Notes you add to the tag later show up for them automatically.
- Give each person or group their own link, so you can **Switch off** or delete one without affecting the others. **Settings → Sharing & people → Shared links** lists them all.
- Renaming the tag keeps its links working. Deleting the tag switches its links off.
- A share link only reaches the notes in that tag. It can't change anything or see the rest of your notes.

## Photos

ArNotes can show photos from a Drive folder without copying them. Put photos in **ArNotes Photos** in your Drive (sub-folders are fine). The **Photos** section then shows:

- a photo inbox to tag and file from
- browsing by tag, by date (year → month) or by folder
- a full-screen viewer with swipe or arrow keys

Only tags and inbox/filed status are stored in ArNotes' Sheet. New photos are picked up every 15 minutes, or press **Check for new**. To bring in an existing library, export it with Google Takeout and copy the folders into ArNotes Photos. To add new phone photos automatically, use a sync app (for example Autosync for Google Drive on Android) pointed at that folder.

## Printing

Select notes and choose **🖨 Print** (or Print on a single note). Google Docs are combined into one PDF; other files come as their own PDFs.

## How it's built

- `index.html`: the whole app (HTML/CSS/JS, no build step). It talks to your server with `fetch` (`{k: key, fn, a: args}`).
- `sw.js`: service worker, which makes the app installable, caches it for fast loading, and receives the Android share sheet.
- `manifest.webmanifest` and `icons/`: install metadata.
- `server/`: the Google Apps Script backend (`doPost` API in `Batch.gs`).

## Planned

- One shared server for several people, plus two-way sharing between ArNotes users.

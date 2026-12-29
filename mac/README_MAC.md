# DocPilot on a Mac

Works on macOS 12 or later. There are two installers:

- **Apple-chip**: MacBooks with M1, M2, M3, M4 or later
- **Intel**: older MacBooks

To check: Apple menu → **About This Mac** → "Chip" or "Processor".

## Install (once)

1. Download the ZIP for your Mac and double-click it. You get **Install DocPilot**.
2. Double-click **Install DocPilot**. macOS says it cannot check the app. Click **Done**.
3. Open **System Settings → Privacy & Security**, scroll down, and click
   **Open Anyway** next to "Install DocPilot". Confirm with your password or Touch ID.
   (On macOS 14 or older: right-click **Install DocPilot** → **Open** → **Open**.)
4. Click **Install**. DocPilot opens in your browser, the same as on Windows.

Next time, open **DocPilot** from Launchpad or the Applications folder.

## Microsoft Word

Install Microsoft Word and sign in to it. DocPilot uses Word to lay out the
pages, as the Windows app does. The first time you run a job, macOS asks two
questions. Click **Allow** on both:

- "DocPilot" wants to control "Microsoft Word"
- "DocPilot" would like to access data from other apps

Without Word, DocPilot downloads the free LibreOffice (about 300 MB, once) and
uses that. Page breaks can then differ from the Windows app, so check the PDF.

Weekly Mains tests do not need Word.

## If something goes wrong

- **"DocPilot is damaged and can't be opened"**: open Terminal, type
  `xattr -cr ` (with a space at the end), drag **Install DocPilot** onto the
  window, press Enter, and open it again.
- **"macOS is not letting DocPilot use Word"**: System Settings → Privacy &
  Security → Automation → DocPilot → switch on Microsoft Word.
- **Anything else**: in Finder choose Go → Go to Folder…, paste
  `~/Library/Logs/DocPilot`, and send the file `app.log`.

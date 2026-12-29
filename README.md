# DocPilot — PW OnlyIAS Document Studio

Turns **raw typed UPSC documents** (Word / Google Docs) into the **official branded
PDF** for the selected category — fully offline, no API keys, pixel-faithful to the
official OnlyIAS design.

![status](https://img.shields.io/badge/engine-Word%20COM-blue) ·
Daily CA verified 1:1 against the official sample.

## Project state — 2026-09-08

Everything below is **local only**: nothing in this repo has been committed or
pushed since `898f4b5`. The running server must be restarted after any code
change (Python imports modules once at start — a stale server silently serves
yesterday's behaviour, which has cost real debugging time twice).

**Six categories are live** (3 Daily CA editions + 3 Prelims booklets); the
three Mains entries are gated off and show "template pending" in the UI.
The delivered desktop build is `E:\Apps Setup\DocPilot-1.0-beta\` (+ `.zip`),
rebuilt 2026-09-08 from this code — it now carries and installs its own fonts.

| Category | Output | Verified against the official sample |
|---|---|---|
| Daily CA English | PDF + DOCX | 17-Aug sample: front page + 13 content pages, no dead bands, side boxes float right, no overlapping images |
| Daily CA Hindi | PDF + DOCX | 17-Aug sample: 14 pages incl. the front page; 2026-09-08: Google-Docs "Tab N" front matter dropped (was leaving a near-empty page 2) and the cover title clears the PW logo on both fonts; index page numbers 2/5/7/8/10 + shorts 10–14 confirmed against the banner positions in the PDF; cover geometry ≤0.5pt from the published cover |
| Daily CA English Xylem | PDF + DOCX | 17-Aug sample: cover identical to the published one line-for-line; footer strip / border / body top within 0.6pt and its outlines pinned to the template's 1.0pt (a raw file's theme was doubling them); numbered 2–12 from Word's PAGE field; no links, no promo |
| Prelims Answer Booklet EN | DOCX + PDF | 42 pages; answer grid **cell-for-cell identical** to the official; title + `PTS 2708` header code read from the file name |
| Prelims Answer Booklet HI | DOCX + PDF | 40 pages; same, with `उत्तर:` labels |
| Prelims Question Booklet Bilingual | DOCX + PDF | 52 pages / 25 page pairs (official 44 / 21); **0 misaligned pairs**, all 100 questions, cover + instruction pages front and back |
| Mains Answer Booklet Hindi | DOCX | 16 headings = official; cover built, human-only facts left as placeholders — **category gated off 2026-08-31** (client), code untouched |
| Mains AB English / Mains QB Bilingual | — | not built (no sample pair) |

**Test status** (run 2026-09-08): `test_suite.py` **33/33** and
`test_series.py` 17/17 (2026-08-27) pass locally. The two API suites need the
server running.

**Desktop build** — `E:\Apps Setup\DocPilot-1.0-beta\DocPilot.exe` (folder,
~346 MB) and `DocPilot-1.0-beta.zip` (162 MB), built 2026-09-08. Carries all
three front pages, the Xylem category, the gated Mains entries and the
bundled fonts. Verified by running a real job through the exe itself, and by
removing Rozha One from this machine and confirming the exe reinstalled it on
startup while leaving the already-present Baloo 2 alone. Rebuild with:

```bat
python -m PyInstaller docpilot.spec --noconfirm --distpath dist --workpath build_tmp
```

One thing to remember when delivering: the exe writes its job scratch to
`_internal\work\` — delete it before zipping, or the user gets your test
files. Fonts no longer need anything on the target PC: Baloo 2 and Rozha One
ship inside the build and install themselves on first run.

**Known gaps, deliberately left:**

- Prelims QB is 52 pages against the official 44. The remaining difference is
  three page pairs carrying a single question; closing it means more fitting
  rounds, and the booklet already takes ~15 min because every round is two real
  Word renders. Everything else about it matches.
- Daily CA Hindi has no `allowOverlap=0` on its illustrations (the English
  styler got that fix; the Hindi pipeline builds its own floats). Two Hindi
  images anchored near each other can still overlap.
- Daily CA Hindi's **macro** edition (`UPSC sample\Macro\`) does not have the
  measured page-fitting the tool has, so its output is looser than the tool's.
- Adobe Devanagari is not installed here (commercial), so the Hindi body is
  set in the bundled Baloo 2 instead. Same page count, tighter median page
  fill; only the typeface differs from the printed copy. The pipeline picks
  Adobe Devanagari up automatically wherever it is installed. See "Matching
  the published Hindi booklet exactly".

**Where the official samples live** — `%DOCPILOT_SAMPLES%\`,
one folder per category, each holding the raw `Input *.docx` and the published
`Output *.docx` / `.pdf`. `tools\make_templates.py` reads exactly these paths;
**if the client replaces a sample, update that file and rebuild the template**,
or every booklet keeps being built from the old design (this is what broke the
Prelims categories until 2026-08-27).

## Quick start

```bat
run.bat            :: starts server on http://localhost:8930 and opens the browser
```

Manual: `python -m uvicorn backend.app:app --port 8930`

Requirements: Windows + Microsoft Word installed, Python 3.13 with
`pip install -r backend\requirements.txt`. Frontend is pre-built in `frontend/dist`
(rebuild with `cd frontend && npm install && npm run build`).

### Fonts

**The app installs its own fonts now (2026-09-08).** `assets/fonts/` ships
**Baloo 2** and **Rozha One** (both Google Fonts, OFL, licences included), and
`backend/fonts.py` registers them per user at startup - no admin, no separate
step, and it works the same in the desktop build. A family that is already on
the machine, system-wide or per user, is **left completely alone**, so an
IT-managed or licensed copy always wins and re-running is a no-op.

This closes a real client bug: the delivered exe carried neither the fonts nor
the installer script, so on their PC Word substituted Nirmala UI and the Hindi
cover title grew 20pt taller and printed straight through the PW logo.

The manual script still exists for a dev machine:

```bat
python tools\install_fonts.py
```

It installs the same two families, per-user, no admin needed, and it is what
produced the files in `assets/fonts/`: Baloo 2 ships as a *variable* font and
Word renders those at the default weight regardless of the weight requested, so
the script cuts real static **Regular** and **Bold** instances out of it — that
is what makes the bold banner text come out right, and those static instances
are what the app now bundles.

Three fonts are deliberately **not** bundled because they are not ours to
redistribute: **Adobe Devanagari** (the official Hindi body face — comes with
Adobe Creative Cloud), **Utsaah** (the Hindi cover's index/date face — a
Microsoft font, part of the Windows "Hindi Supplemental Fonts" optional
feature) and **Swiss721 BT** (only inside the Hindi footer buttons, which are
embedded as images, so it is not needed). Both cover fallbacks are positioned
so a missing font degrades in place instead of colliding with the artwork.

#### Matching the published Hindi booklet exactly

Measured from the client's own PDF, their design is **Adobe Devanagari 11.5pt
for the body** (33,853 characters of it) and **Baloo 2 for headings only**
(1,429). DocPilot targets exactly that pairing and always has — the headings
are now guaranteed because Baloo 2 ships with the app.

Adobe Devanagari is commercial and cannot ship with the app, so the body
chain is **Adobe Devanagari → Baloo 2 → Nirmala UI**:

- on a PC that has Adobe Devanagari (the typesetting team's does, it comes
  with Creative Cloud) the booklet matches the printed copy line for line —
  DocPilot switches to it automatically, no setting to change. Detection is
  tolerant of how the provider names the family and asks Word directly, so a
  font activated through Creative Cloud counts even though it never reaches
  the font registry;
- everywhere else the body is set in **Baloo 2**, which **ships with the app**
  — the face the client asked for by name. Measured on the 17-Aug sample this
  costs nothing: 14 pages either way, and the median page-bottom gap is
  actually tighter than Nirmala UI's (19.8pt against 23.7pt).

Nothing has to be installed by hand for a good result; installing Adobe
Devanagari only buys the last step to an identical match. Every job reports
which fonts it actually used.

## UI density (2026-09-09)

The web UI was reported as "over zoomed". The CSS was not the cause - it is
modest (h1 21px, body 12-14px) and renders normally at 1280x720. The cause is
**display scaling**: this machine runs Windows at 150%, so a 1920px monitor
gives the browser a 1280x600 CSS viewport and every px is drawn 1.5x.

What was genuinely wrong was the density at that viewport: a 400px form column
sat beside a mostly empty Queue, and the form needed heavy scrolling. So the
layout now uses the width it has and spends less height:

| | before | after |
|---|---|---|
| container | `min(1180px, 100%)` | `min(1400px, 100%)` |
| form column | 400px | 460px |
| card padding | 26px | 20px |
| textarea min-height | 92px | 74px |
| empty-queue padding | 60px | 34px |

Font sizes were left alone - shrinking them would only make the app unreadable
for anyone at 100%. Nothing in `App.jsx` changed; this is `styles.css` only.

## Installer — `DocPilot-Setup-1.0-beta.exe` (added 2026-09-09)

A normal Windows setup: wizard, Start-menu entry, **desktop shortcut**, an
Add/Remove Programs entry, and a working uninstaller. Built with Inno Setup 6
from `installer/DocPilot.iss`.

```bat
python toolsuild_installer.py          :: icon + app bundle + setup, ~10 min
python toolsuild_installer.py --skip-app   :: setup only, reuse disttoolsuild_installer.bat                :: double-click wrapper
```

Output: `dist\DocPilot-Setup-1.0-beta.exe` (~118 MB, from a ~350 MB bundle).

**It installs per user, and that is deliberate — do not "fix" it to Program
Files.** Two reasons, both load-bearing:

1. `PrivilegesRequired=lowest` means **no UAC prompt**. PW machines rarely
   grant admin, and a prompt the client cannot answer is a dead end.
2. The app writes its job scratch to `_internal\work\jobs` *inside its own
   folder*. That folder therefore has to stay writable by whoever runs it.
   Program Files is not. The install lands in
   `%LOCALAPPDATA%\Programs\DocPilot` instead.

Setup warns (but still lets you continue) when Microsoft Word is not detected,
since Word is what renders every PDF.

**Upgrading while DocPilot is open** is handled by a named mutex: the app
publishes `DocPilot_PW_OnlyIAS_Running` and Setup declares it as `AppMutex`, so
it names the running app and asks for it to be closed. `CloseApplications` is
deliberately **off** - it delegates to Windows Restart Manager, which only asks
an app to close itself (a Python/Tk process never answers, so Setup reports
"unable to automatically close all applications"), and its `force` mode would
terminate any other process RM thinks holds a file.

### The runner window

Launching DocPilot opens a small dark status window - **not a console**. It
shows `DocPilot (dot) running`, the local address, an **Open in browser**
button, and the reminder that closing it stops the server. The browser still
opens by itself on start; the button is for reopening the tab later.

Because the build is windowed, `sys.stdout` / `sys.stderr` are `None` under
PyInstaller, and any stray `print()` in the backend would raise. The launcher
substitutes a capped ring buffer, which doubles as the text shown in the
window if the server dies before it can bind - a windowed crash otherwise has
nowhere to report itself.

The window is **per-monitor DPI aware**. Without that Windows bitmap-stretches
it on any display above 100% (this machine runs 150%), which is the soft,
fuzzy look a bundled tool gets judged for; every coordinate and font size is
multiplied by the measured scale factor instead.

`DocPilot.exe --console` (or `DOCPILOT_CONSOLE=1`) restores the old terminal
behaviour for troubleshooting.

The app icon is the blue isometric cube, generated by `tools/make_icon.py` into
`assets/icon/docpilot.ico` at 256/128/64/48/32/24/16 px. It is **drawn, not
traced from a screenshot** — a downscaled bitmap turns to mush at 16 px, which
is the size the taskbar actually uses. `tools/version_info.py` stamps the
publisher/version resource Explorer's Properties tab reads.

Verified 2026-09-09 (from PowerShell - see AGENTS.md, testing an installer
through a bash pipe blocks forever): silent install → shortcuts + ARP entry correct → app
launches and serves all 9 categories → silent uninstall removes the folder,
both shortcuts and the registry entry with nothing left behind.

## What it does

1. **Input** — local `.docx` upload (multiple files → separate queue items) or a
   Google Drive / Google Docs share link ("Anyone with the link"). Native Google
   Docs are exported to `.docx` automatically. No Google API keys used.
2. **Transformation** (Daily CA, deterministic — no AI):
   - OnlyIAS page template: paper-texture watermark, PW OnlyIAS header logo, blue
     triple-rule page border, footer WhatsApp/Telegram buttons (hyperlinked), blue
     circle page numbers **starting at 2** (sample convention)
   - Typography: Calibri → Times New Roman 11pt justified; topic titles 16pt
     `#C00000`; `Subject:` line `#00B050`; section headings `#0070C0`; bold runs kept
   - Bullets: list level 0 → ❖ (Wingdings), level 1 → ➢
   - 1×1 tables → blue info-boxes (solid `#0070C0` header bar, white bold title,
     `(UPSC CSE Prelims 20xx)` tag right-aligned)
   - `Title` paragraph → light-blue banner (News In Shorts); N×2 table → bordered
     news table with red topic column
   - Floating images docked right (~52% column), inline cell images capped to fit
   - Typist highlighter marks stripped; Google-export defects fixed (`cantSplit`,
     revision junk, negative table indents, in-table heading styles that block row
     splitting — bisect-verified against Word)
   - Static promo last page appended with continuing page number
3. **Output** — `{input name}_CA Analysis_UPSC_{English|Hindi}.pdf` via Microsoft
   Word COM (print-quality export), post-processed with PyMuPDF.

## Categories

| Category | Output | User supplies | Status |
|---|---|---|---|
| Daily Current Affairs Summary (English) | PDF + DOCX | 1 file (+ optional Date / Index / News-in-Shorts blocks) | ✅ ready — design frozen; page-fit pass 2026-08-26; **front page added 2026-08-31** |
| Daily Current Affairs Summary (Hindi) | PDF + DOCX | 1 file + **Date** (+ optional Index / संक्षेप में समाचार blocks) | ✅ ready — **front page with page-numbered index added 2026-08-31** |
| Daily Current Affairs Summary (English Xylem) | PDF + DOCX | 1 file (same raw file as English; + optional Date / Index / News-in-Shorts blocks) | ✅ ready — **added 2026-08-31**: PW OnlyIAS × Xylem IAS edition |
| Daily Editorial Analysis (English) | PDF + DOCX | 1 file + **Date** (+ optional Topics / Video link) | ✅ ready — **added 2026-09-21** |
| Daily Editorial Analysis (Hindi) | PDF + DOCX | 1 file (+ optional Date / Topics / Video link) | ✅ ready — **added 2026-09-21** |
| Daily Current Affairs + Daily Editorial Analysis (English) | PDF + DOCX | **2 files** (Daily CA + Daily Editorial) (+ optional Date / both indexes) | ✅ ready — **added 2026-09-21** |
| Daily Current Affairs + Daily Editorial Analysis (Hindi) | PDF + DOCX | **2 files** + **Date** (+ optional both indexes) | ✅ ready — **added 2026-09-21** |
| Prelims Test Series (Answer Booklet English) | DOCX **+ PDF** | 1 file + start page | ✅ ready — rebuilt against the 2026-08-27 samples |
| Prelims Test Series (Answer Booklet Hindi) | DOCX **+ PDF** | 1 file + start page | ✅ ready — rebuilt against the 2026-08-27 samples |
| Prelims Test Series (Question Booklet Bilingual) | DOCX **+ PDF** | 2 files + page range | ✅ ready — cover + instruction pages restored |
| Mains Test Series (Answer Booklet Hindi) | DOCX | 1 file + start page | ⏸ gated off on 2026-08-31 at the client's request (shows "template pending"); pipeline intact, flip `ready` to re-enable |
| Mains Test Series (Answer Booklet English) | DOCX | — | ⏳ no sample pair |
| Mains Test Series (Question Booklet Bilingual) | DOCX | — | ⏳ deferred |

**Both formats.** Every Prelims job now writes its PDF next to the Word file
under the same stem, and the Daily CA jobs write a Word file next to the PDF,
so the queue offers a **PDF** and a **WORD** button for each. The pipelines
save the companion themselves; `Job.companion(ext)` just finds it by stem.

### Daily CA English front page (added 2026-08-31)

The English booklet now opens with the official cover: PW OnlyIAS logo, the
"DAILY NEWS ANALYSIS" title, the **date** in the orange pill, and an **index**
with two bullet levels — a ✓ per topic, then a "News in Shorts" ✓ with the
shorts as ▪ items beneath it. The WhatsApp / Telegram buttons on the cover
are live links. The cover carries no page number; the body still starts at 2.

The form shows three optional blocks for this category. **Each block is
independent: empty → taken from the raw file, filled → used verbatim.**

| Block | Read from the raw file when empty |
|---|---|
| Date | the `Title` line ("News In Shorts: 17 August 2026") |
| Index | the `Heading 1` paragraphs, in order |
| News in Shorts | the left column of the 2-column news table, in order |

That is the same detection the body styler uses, so the cover cannot disagree
with the pages behind it. The ordinal suffix (17**th**) is added and
superscripted automatically. If the index is too long for the box, both
bullet sizes step down together (16/15 → 15/14 → …) — measured from a real
render, and only when the text actually overflows (Word hides overflowing
lines, so the check counts the bullet lines on the page as well). The box is
the official cover's 303.6pt, slightly taller than the template's. The cover
is prepended to both the PDF and the Word companion; in the Word file the
cover's sections and styles travel with it (under `cov_` names), so the
DOCX opens on the same cover page and the body still starts on page 2.
(As before, the Word file is the fitted body only: the promo last page and
the drawn page numbers are added in the PDF stage, so the DOCX is one page
shorter than the PDF.) A file with no date line and no typed date gets an
empty pill, never the template's sample date - the job note says so.
Implementation: `backend/pipeline/cover.py`, called once at the end of
`daily_ca.py`; the body pipeline is untouched.

### Daily CA Hindi front page (added 2026-08-31)

The Hindi booklet opens with the published cover: indigo band, PW OnlyIAS
logo, "डेली न्यूज एनालिसिस", the date pill, a red **विषय सूची** with a ✓ per
topic, a ✓ "संक्षेप में समाचार" line with the shorts as ➢ items, **dot leaders
and page numbers on every line**, the four fixed pictures and the faint PW
watermark - the design in `UPSC sample\...\Output_with_frontpage.pdf`. The
client's Word template supplies the artwork; every object is placed at the
coordinates measured from that PDF (the template was drawn on a taller
page), so the cover is Letter like the rest of the booklet.

| Block | Source |
|---|---|
| Date | **required** (red `*` on the form) - the Hindi raw file carries no date line. `17 August 2026`, `17th Aug 2026`, `17/08/2026` or `17 अगस्त 2026` all print as `17 अगस्त 2026`; anything unrecognised is printed verbatim and flagged in the job note |
| Index | empty → the `Heading 2` paragraphs outside tables (exactly the topics the styler turns into banners) |
| संक्षेप में समाचार | empty → the left column of the 2-column news table after the `Heading 1` bar |

**Page numbers are measured, never guessed.** After the body is fitted and
exported, Word is asked which page each topic banner / news-table row sits
on in that very file (`Range.Information(wdActiveEndPageNumber)` on the
table cells), and the printed number is that page plus one for the cover.
PDF text extraction of Devanagari is scrambled and was rejected for this.
Safeguards: Word's page count must equal the PDF's or the index prints
without numbers (and says so); a typed index line that matches no banner
gets a leader with no number and is named in the note. A run is verified
by an independent structural check (the peach banner bars and the red news
bar found on each PDF page match the numbers on the cover).

Fonts: the cover title is **Rozha One** (Google Fonts, OFL - now part of
`tools\install_fonts.py`); the index and date are **Utsaah** when that
Microsoft font is present, else Nirmala UI (the template's own choice) -
the job note reports which. Implementation: `backend/pipeline/cover_hindi.py`,
called once at the end of `daily_ca_hindi.py`; the body pipeline is untouched.

### Daily CA English Xylem (added 2026-08-31)

The co-branded **PW OnlyIAS × Xylem IAS** edition of the English booklet:
the same raw file and the same body design, different page furniture and
front page. It is a **separate pipeline** (`backend/pipeline/daily_ca_xylem.py`
+ `cover_xylem.py`) that imports the English building blocks - styler,
fitter, Word conversion, cover machinery - and changes none of them.

What differs from the English edition, all taken from the client's cover
template (`assets/cover/daily_ca_xylem_cover.docx`, whose second section
holds the body furniture and renders to 0.1pt of the published pages):

- front page: Xylem artwork (both logos, "INDEX", disclaimer), same date
  pill and index box, **no** WhatsApp / Telegram buttons
- green (#00B050) triple-rule page border; no paper watermark, no header
  logo; top margin 42.5pt (the fitter re-paginates for the taller area)
- footer strip: OnlyIAS logo · page number in a green ring (Impact) ·
  Xylem IAS logo - a real PAGE field, so the Word companion shows the
  numbers too; numbering starts at 2 after the cover; no links, no promo page
- output `{stem}_CA Analysis_Xylem_UPSC_English.pdf` (+ `.docx`)

The three front-page blocks work exactly as for English (empty = read from
the file). `furnish()` refuses to produce a booklet if the Xylem
header/footer parts could not be carried, so an OnlyIAS-furnished Xylem
file can never slip out silently.

**Side-box guard.** Two side boxes with too little body text between them
collide in Word: it draws the second over the first and flows the second
box's anchor paragraph straight through it (seen on the 17-Aug file, page 6,
"About District Mineral Foundation"). The Xylem stage reads the rendered
geometry - a box whose top lies inside another box, or a box that body
text runs through - takes that box back into the flow at full width, and
re-fits. It runs once on a cheap render before fitting and once on the
fitted result; the job note names every box it changed. The English fitter
only handles the "box pushes its anchor to the next page" case, so the same
Word behaviour can still appear in the English edition on a file with two
close side boxes - the guard is ready to be applied there on request.

### Daily Editorial Analysis — four editions (added 2026-09-21)

Specification: the four published samples in `UPSC sample\Daily Editorial
Analysis (English|Hindi)\` and `...\Daily Current Affairs+Daily Editorial
Analysis (English|Hindi)\`. Code: `dea_common.py` (shared reading of the raw
files), `dea_english.py`, `dea_hindi.py`, `combo_english.py`,
`combo_hindi.py`, `cover_kit.py` (cover layout); artwork in `assets/dea/`,
cut from the samples by `tools/make_dea_assets.py`. **No existing pipeline was
edited** — the new modules import the Daily CA stylers' helpers read-only, and
the combined editions run the Daily CA stages exactly as that category does.

**What a raw editorial file looks like, and how it is read**

| In the raw file | Becomes |
|---|---|
| a bold red (or ≥2.5pt larger) line, no heading style needed; `Heading 1/2` honoured too | topic title (EN: 16pt #C00000 Times; HI: red icon + peach banner) |
| `GS II: …`, `GS-III: …`, `Subject:` right under a title | the green (EN) / right-aligned (HI) GS line |
| `Context:` / `Conclusion:` / `संदर्भ:` / `निष्कर्ष:` opening a paragraph | its own heading line + the paragraph |
| a short line with no sentence ending that introduces bullets — **bold or not** (the Hindi sample types some headings in plain text) | section heading |
| Word lists, levels 1-3 — or bullets typed as `•`/`➢`/`-` | ❖ ➢ ✓ (EN) / red dot, square, tick (HI) |
| a `Title`-style date line (`17 अगस्त, 2026`) | the cover date, and a **day marker** |
| a picture that decodes as a QR code | lifted out of the body; the cover's video QR |

**Multi-day files.** A raw file can hold several days (the combined Hindi
sample carries 15 Aug then 14 Aug). Each day is split out at its date line,
the days are printed **oldest first** (as published), every later day starts
on a fresh page, and a promo banner fills the space where a day ends short.

**Smart placement.**
- *Promo in the leftover space*: after the last topic the booklet drops its
  promo banner into the space left on the page (EN: the UPSC PYQ banner, HI:
  the FOUNDATION COURSES banner; SRIJAN where a CA half or an earlier day
  ends). It is scaled to the space but never below 72% (EN) / 70% (HI) — the
  banners carry a QR code and small print. When it cannot fit, EN falls back
  to the Daily CA closing page (both promos), HI leaves the page as is.
- *Cover QR*: the video link is read out of the QR picture in the raw file
  (decoded with zxing-cpp) and re-rendered crisp with segno; a link typed in
  the **Video link** block replaces it. The job note names the link used —
  check it: the Hindi sample's raw file carries the *English* video's QR.
  On the English cover the QR moves down and shrinks (never below 118pt)
  before the topic list gives up a type size.
- *Cover lists*: every list is measured in Word before it is framed — a list
  that runs past its space steps down a size (16→11pt EN, 15→10pt combined),
  and a title a hair too long for its line is **letter-spaced up to 4%
  tighter** instead of wrapping (the published combined cover does exactly
  this by hand). Frames are drawn to the measured height, so Word can never
  hide a line.

**The four editions**

| | Cover | Body | End |
|---|---|---|---|
| DEA English | the published plate (DAILY EDITORIAL SUMMARY), date pill, "Topics to be covered", video QR | Daily CA English design; topics flow; margins 77.2/65pt and buttons at 734.7pt as measured | ❍❍❍❍ end mark, PYQ banner in the space left, SRIJAN closing page |
| DEA Hindi | navy plate (दैनिक संपादकीय सारांश), date (Karma), QR in its frame, विषय सूची with page numbers (Bakbak One) | Daily CA Hindi design; topics flow | FOUNDATION banner in the space left, the published "अन्य पुस्तकें एवं कार्यक्रम" page |
| CA + DEA English | DAILY NEWS ANALYSIS plate + both indexes in blue frames | the Daily CA English booklet (its promo page included), then the editorial booklet without its cover | as DEA English |
| CA + DEA Hindi | orange-wave plate + both indexes with page numbers | the Hindi CA half, badge "डेली न्यूज़ एनालिसिस" on its first page; the editorials, badge "दैनिक संपादकीय सारांश" | SRIJAN after the CA half and after each earlier day, FOUNDATION after the last, closing page |

Page numbers run continuously across a combined booklet (the English sample's
editorial half restarts at 2 — the two PDFs were joined by hand; one booklet
should not print the same number twice).

**Known, by design**
- *Page count.* The Daily CA halves keep the Daily CA rule "every topic
  opens a new page", so a combined booklet is longer than the published one
  (English 24 vs 22 pages, Hindi 28 vs 19). The Hindi editions also run
  longer when the commercial **Adobe Devanagari** is not installed: the body
  falls back to Baloo 2, whose line box is 18.5pt against Adobe Devanagari's
  15.7pt — the same trade-off the Hindi Daily CA has. Install Adobe
  Devanagari and they match the published pitch.
- *Promos are PDF-only*, like the Daily CA promo page: the Word companion is
  the editable source.
- *Combined covers carry no video QR*, as published; the job note lists the
  links found in the editorial file.
- *Swapped uploads.* If the Daily Editorial file is put in the Daily CA slot
  (and vice versa), the combined editions notice — the CA file's topics carry
  heading styles, the editorial file's don't — and swap them, with a note.

**Fixed 2026-09-21 (client go-ahead):** `assets/template/promo/pw_webapp_line.png`
was fully transparent, so the Daily CA English closing page (also used by the
English combined edition) printed no "PW Web/App … / subscribe to our Telegram
Channel" line - only invisible link hotspots. Replaced with a transparent
1060×145 PNG of the published line (same size and format, so a drop-in); a
before/after render of the closing page differs ONLY inside that line's box,
and the existing hotspots now sit over the visible URLs.

### Every topic opens a new page (2026-09-08)

The client asked for three things about the **Word companion**: a new topic
must start on a new page, the file must be editable without the formatting
moving, and space must not be wasted. The first two are now true; the third
is what they cost.

Before, the fitter packed topics together and shrank individual topics to
close page-bottom gaps. That produced a Word file with **eight different body
sizes and eight different line heights**, no page breaks at all - so typing
anywhere reflowed the rest of the booklet, and text typed near a boundary
picked up a neighbouring size. That is the "editing disturbs the format"
report.

`fitter._break_between_topics` now starts every topic after the first on a
fresh page (`w:pageBreakBefore` on a paragraph, or a hairline spacer
paragraph before a banner table, which cannot carry the property itself).
Two boundaries that sit back to back - the English "Topics" banner followed
immediately by the first topic title - are deliberately **not** split, or the
banner would be stranded alone.

The squeeze rules then go quiet on their own: every one of them describes a
topic that continues overleaf, which can no longer happen. So the body keeps
its designed size, each topic is internally uniform, and an edit reflows only
its own topic.

Measured on the 17-Aug samples:

| Edition | Pages before | Pages after | Body size after |
|---|---|---|---|
| English | 14 | 17 | one size per topic |
| Hindi | 14 | 18 | 11.5pt - the design size |
| Xylem | 13 | 15 | one size per topic |

The extra pages are the white space at the end of each topic. That is
inherent to "a topic starts on a new page" and cannot be reclaimed by
squeezing - those tails are half-page sized, far beyond what half a point of
leading can recover. It is the trade the client chose; the published samples
do pack topics together, so this is a deliberate divergence from them.

### The governing rule: format, never invent

DocPilot restyles what is in the source file. Where the published sample contains
text that the raw file does not — Mains cover pages, syllabus boxes, difficulty
ratings, word limits, test titles — DocPilot **leaves the gap** and reports it in
the job notes, so a human fills it in Word. It never fabricates content.

### Page inputs

- **Answer booklets** take a **start page**: the page where the answer key begins
  (the `1. (C)` list). Everything before it — the question paper — is skipped.
  DocPilot builds the answer grid from that list *and* cross-checks it against
  each solution's own `Ans:` line, reporting any question where the two disagree.
- **Question booklets** take a **start and end page**.
- **Bilingual** takes **two files** (English + Hindi). Hindi is placed first, then
  the same questions in English on the following page. Because the two languages
  paginate differently, the page range is applied per file and DocPilot falls back
  to a full scan (and says so) if a range would drop questions.

To enable a pending category: drop an input+output sample pair in
`%DOCPILOT_SAMPLES%\<category>\` and ask for the template
to be reverse-engineered (same process as Daily CA, spec in
`docs/TEMPLATE_SPEC_DailyCA.md`).

## Architecture

```
frontend/            React + Vite SPA (dark/light, 3-D cubes, per-category fields)
backend/
  app.py             FastAPI: /api/categories /api/jobs (+stop/download/delete)
  jobs.py            in-memory queue, single worker (Word COM is single-flight)
  drive.py           Drive/Docs share-link downloader (no keys)
  categories.py      registry: pipeline, pages mode, file count, output type
  pipeline/
    daily_ca.py      Daily CA English orchestrator
    styler.py          its design system                | FROZEN
    template.py        its page furniture               | FROZEN
    ooxml.py           raw OOXML helpers                | FROZEN
    postprocess.py     its page numbers + promo page    | FROZEN
    fitter.py          measured pagination pass, English + Hindi FitSpecs
    cover.py           Daily CA English front page (template fill + prepend)
    cover_hindi.py     Daily CA Hindi front page (page-numbered index via Word lookup)
  fonts.py           bundled-font installer, per user, idempotent (startup hook)
    daily_ca_xylem.py  Daily CA English Xylem: English blocks + Xylem furniture swap
    cover_xylem.py     Daily CA English Xylem front page (English cover machinery, Xylem template)
    convert.py       docx -> pdf via Word COM (shared, serialized)
    daily_ca_hindi.py  Daily CA Hindi (own design)
    docx_tools.py    shared: sdt-aware block walking, page->content slicing
    prelims_ab.py    Prelims answer booklet + answer-key cross-check
    prelims_qb.py    Prelims bilingual question booklet (measured page fit)
    mains_ab.py      Mains answer booklet (style mapping)
assets/template/     Daily CA English assets + style_spec.json
assets/templates/    stripped DOCX templates built from the official outputs
assets/hindi_ca/     Daily CA Hindi assets
assets/cover/        front-page templates (English docx, Hindi docx + faint watermark png, Xylem docx)
assets/fonts/        Baloo 2 + Rozha One (OFL) installed on the user's PC at startup
tools/make_templates.py   rebuilds assets/templates from the sample outputs
docs/                reverse-engineering notes
work/                per-job scratch space (gitignored)
```

**Frozen files** implement the signed-off Daily CA English *design* (fonts,
colours, banners, boxes). New categories add their own modules; they never edit
those. `fitter.py` (added on the client's marked-up samples, 2026-08-26) runs
AFTER the styler and changes only *pagination*: it deletes empty paragraphs,
keeps topic heads with their bodies, and then measures real Word pages in a
loop — squeezing an offending topic by half-point steps (down to a 10pt
floor), forwarding a floating illustration's anchor when it pushes text to the
next page, and keeping whichever measured layout scores best (least dead
space, no stray last lines at page tops, no stranded heads). Both Daily CA
editions use it through a `FitSpec` (geometry + topic-boundary detectors):
English topics are red 16pt H1 paragraphs, Hindi topics are the red/peach
banner tables, and the Hindi spec ignores the centred watermark image that
floats inside the content area.

Rebuild the DOCX templates (only needed if the official design changes):

```bat
python tools\make_templates.py
```

## Pipeline stages — what runs, in order

Every job is one queue item handled by a single worker (Word COM cannot be
driven in parallel). `jobs.py` resolves the category to a pipeline module
through an **explicit whitelist** in `_pipeline()` — a new category is not
reachable until its branch is added there — downloads or copies the input,
then calls that module's `process()`, passing only the arguments its
signature accepts (`start_page`, `end_page`, `second_path`, `cover_*`).

### Daily CA English — `daily_ca.py`

| # | Stage | What it does |
|---|---|---|
| 1 | `restyle_docx` (`styler.py` + `template.py`) | design system: fonts, colours, bullets, info-boxes → right-hand side boxes, news table, banner; page furniture: watermark + logo header, blue border, footer buttons |
| 2 | `fit_document` (`fitter.py`, `ENGLISH_SPEC`) | measured pagination: drops empty paragraphs, keeps topic heads with bodies, then renders through Word in a loop — squeezes a topic by half-point steps (11 → 10pt floor), forwards float anchors, moves/unfloats side boxes — and keeps the best-scoring layout |
| 3 | `finalize_pdf` (`postprocess.py`) | blue circle page numbers from 2, footer links, promo last page |
| 4 | copy fitted DOCX | the Word companion beside the PDF (numbers + promo are PDF-only) |
| 5 | `cover.attach_cover` | fills the official cover template (date / index / shorts), renders it, prepends it to **both** deliverables |

### Daily CA Hindi — `daily_ca_hindi.py`

Same five stages with its own design (`daily_ca_hindi.py` builds banner
tables, news bars and floats itself), `HINDI_SPEC` in the fitter, and
`cover_hindi.attach_cover` at the end. The Hindi cover additionally asks
**Word** which page each topic banner and news row sits on in the fitted
document, and prints those numbers in the index (page + 1 for the cover).
If Word's page count and the PDF's disagree, the index is printed without
numbers and the job note says why.

### Daily CA English Xylem — `daily_ca_xylem.py`

The co-branded edition. Imports the English styler / fitter / cover machinery
unchanged and adds two stages of its own:

| # | Stage | What it does |
|---|---|---|
| 1 | `restyle_docx` | identical to English |
| 2 | `furnish` | swaps the page furniture for section 2 of the Xylem cover template: green border, 42.5pt top margin, empty header, footer strip (OnlyIAS · ringed PAGE field · Xylem IAS), numbering from 2. Raises rather than ship OnlyIAS furniture on a Xylem booklet |
| 3 | side-box check (`box_collisions` → `unfloat_colliding`) | renders once, unfloats any side box that another box overprints or that body text runs through |
| 4 | `fit_document` (`XYLEM_SPEC`, content 42.5–710.5) | as English, on the taller text area; the side-box check runs again on the result and re-fits if it changed anything |
| 5 | copy DOCX, then `cover_xylem.attach_cover` | no PDF stamping at all: the numbers are Word's own field, so the Word companion carries them too. No links, no promo page |

### Daily Editorial Analysis English — `dea_english.py`
`restyle` (split days, lift QR, classify, style with the English styler's
own helpers, Topics banner, end mark) → Word → `finalize` (numbers from 2,
PYQ banner into the leftover space or the fallback promo page, SRIJAN closing
page) → Word companion → cover (`render_cover`: measure the list, place the
QR under it).

### Daily Editorial Analysis Hindi — `dea_hindi.py`
`restyle` (same reading, Hindi CA helpers) → Word → page numbers asked of Word
on the same docx → `finalize` (frame + number, SRIJAN at day ends, FOUNDATION
after the last line, closing page) → companion → cover with numbered index.

### Daily CA + Daily Editorial — `combo_english.py` / `combo_hindi.py`
Daily CA half: exactly the Daily CA category's stages (restyle → fitter →
finalize), no cover. Editorial half: `dea_*.build_body`. Then join, number
continuously, (HI) badges + fillers, closing matter, merged Word companion
(`dea_common.merge_docx`), combined cover.

### Prelims Answer Booklet (EN / HI) — `prelims_ab.py`

Reads one file from the **start page** (where the `1. (C)` answer key
begins), builds the answer grid, cross-checks it against each solution's own
`Ans:` line, and pours the result into the stripped template. Title block and
the header paper code come from the **file name**. Writes DOCX + PDF.

### Prelims Question Booklet Bilingual — `prelims_qb.py`

Two files (English + Hindi). The template keeps the official cover and
instruction pages front and back; questions are poured into a
`[[QUESTIONS]]` sentinel, Hindi page then the same questions in English on
the next page. Page pairs are verified by rendering both languages and
comparing the question numbers per page. The question section always ends at
the answer key, so the page range is a hint only — if a range would drop
questions the whole file is rescanned and the job note says so.

### Mains Answer Booklet Hindi — `mains_ab.py`

Built and working, but the category is **gated off** (`ready: False`), so the
UI greys it out and the API refuses jobs for it. Flip that one flag to bring
it back.

## API

- `GET /api/categories`
- `POST /api/jobs` — multipart: `category_id` + (`file` | `link`)
- `GET /api/jobs` — poll queue state
- `POST /api/jobs/{id}/stop` · `DELETE /api/jobs/{id}` · `GET /api/jobs/{id}/download`
  — add `?fmt=docx` on a PDF category to get the editable Word file the PDF was
  built from (page numbers and the promo page are stamped into the PDF only).
  The queue shows a **WORD** button next to the PDF one whenever it exists.

## Tests

```bat
python backend\test_suite.py        :: Daily CA, front pages, Xylem, fonts, layout (33)
python backend\test_api.py          :: API basics, queue, stop, corrupt file      (9)
python backend\test_series.py       :: Test Series pipelines                     (17)
python backend\test_api_series.py   :: Test Series API + page validation           (9)
```

68 tests. Locally re-run on 2026-09-08: `test_suite.py` 33/33 and
`test_series.py` 17/17 pass; the two API suites need the server running.
The 2026-08-31 additions cover the three front pages (extraction rules, date
parsing, template fill — all without Word), the Xylem furniture swap and
side-box collision detector, and a guard that **every ready category resolves
to a pipeline with a `process()`** — the check that would have caught the
"Unknown pipeline" the Xylem category shipped with.
The Prelims suite asserts the generated answer grid is
**cell-for-cell identical to the official booklet**, that every copied picture
and bullet list keeps a valid relationship (no blank frames, no lists silently
renumbered to "1. 2."). The bilingual booklet is verified page-by-page after a
real Word render: every page pair holds the same questions in both languages.
Daily CA English output changed deliberately on 2026-08-26 (client's marked-up
sample): the fitter now packs pages, so the old pixel-identical baseline no
longer applies — the 17-Aug sample renders 13 content pages, every topic head
mid-page with its body, no stray last lines at page tops. Blue info-boxes are
now floated as right-hand SIDE BOXES (240pt, body text wraps down their left,
like the official sample); boxes too tall for one page (>1800 chars) stay
full-width because a floating table cannot split across pages.

### Daily Editorial variant suite — `backend/test_dea.py` (2026-09-21)
17 cases built from the real raw files by mutating them the ways typists'
files differ: heading styles instead of colour, no QR, a typed video link,
typed `•` bullets, titles not bolded, Google-Docs tab front matter + tables,
two days in reverse order, three times the topics, a file with no topics,
Hindi without its date line, swapped combined uploads. Each run is checked
for: PDF + openable Word companion, cover carrying every topic, body pages
numbered 2..N, no banner overlapping text, and the case's own expectation.
`python backend/test_dea.py [case ...]` (needs Word and the samples).

## Notes & known behavior

- **Drive links must be shared "Anyone with the link can view".** PW's default
  domain-restricted sharing (physicswallah.org-only) cannot be fetched without
  login — the app detects this and shows an actionable error suggesting Local
  Upload instead. (Verified against real Drive files.)

- Output page count can differ from a hand-made reference by ±1 page (designers
  sometimes hand-resize images); content and styling are 1:1.
- Runtimes (every fitting pass is a real Word render, so these are inherent):
  Daily CA ~2 min English / ~5 min Hindi, Prelims Answer Booklet under a minute,
  Prelims Question Booklet ~15 min. The progress bar names the pass.
- Word COM requires an installed Microsoft Word; jobs are processed one at a time
  (queue), which also keeps Word stable.
- The UI honors `?theme=dark|light` URL override; preference persists in
  localStorage.

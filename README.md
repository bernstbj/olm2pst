# Outlook OLM to PST Converter
*August 2026, Brian J. Bernstein*

## Why this project?
This is a project that I created to migrate "On My Computer" emails on my local disk from Legacy Outlook for macOS to "New Outlook" on the Mac. Yes, "New Outlook" detects data files from the legacy version and runs a migration tool, but unfortunately I found that it doesn't work very well and only migrated about 10% of my emails despite reporting a successful run and no errors.

Oh, and after that "successful run", it offers to delete your old data files. Yeah - that's bad.

So what this project does is converts an OLM backup of your Legacy Outlook data and converts it to a PST file which can now be imported to either Windows Outlook (new or legacy) or "New Outlook" for macOS.

I found that there were a few solutions out there that did this, but they were all licensed and cost far more than I would be willing to pay for a one-off of my data.


## How It Works

First off, you're going to need two things:

1. Your working "Legacy Outlook" installation that has your local "On My Computer" data intact, so that you can do an "Export" from the `File` menu and create all the data as a single `.olm` file.
2. A Windows machine with a working version of Classic Outlook for Windows, version 2016 or later.

*Wait, why Windows?* you might ask - the situation is because this script is relying on something called COM which is a mechanism for exposing functions between apps. Outlook for Windows exposes an API via COM/MAPI which gives us the functions we need to create a legitimate working PST file and is a much easier route (for me) than trying to create PST files from code, since the format is proprietary and not well documented from what I've seen. Sorry, it's just easier to do it via COM especially since I have Windows installations at my disposal.

But that said, this script works as a two-stage pipeline that converts your **Outlook for Mac** archives (`.olm`) into **Outlook for Windows** data files (`.pst`), preserving folder hierarchy, attachments, sender metadata, and original message timestamps.

- **Stage 1 - OLM -> EML**: Pure Python and cross-platform. Unzips the OLM and reconstructs each message as a standard `.eml` file.
- **Stage 2 - EML -> PST**: Windows-only. Drives a real Outlook instance via COM automation to write messages into a genuine PST.

So the code was written to be two stages since you can at least do part of the work (the OLM extraction) on your Mac and then throw the resulting files over to your Windows machine. Since both stages can take a long time, this might help if you run into issues. For what it's worth, stage 2 on my PC runs at about 9 msgs/sec.

### Stages in a little more detail

#### Stage 1 - OLM -> EML

1. An `.olm` file is really a ZIP archive. The script extracts it to a temp directory.
2. It walks the archive looking for message XML files (`OPFMessageCopy*` elements).
3. Each message is rebuilt as a standard RFC-5322 `.eml`: headers, HTML/plain body, and base64 attachments.
4. The original OLM folder hierarchy is preserved as subfolders under `--eml-dir`.
5. Filenames are prefixed with a timestamp (`YYYYMMDD_HHMMSS_`) for uniqueness and natural sorting.

#### Stage 2 - EML -> PST

1. Connects to Outlook via COM (`win32com`). Launches Outlook if it isn't running.
2. Creates/attaches the target PST as a secondary data store (like mounting an external drive - **your Exchange mailbox is never touched**).
3. For each `.eml`:
   - **Primary path:** `Namespace.OpenSharedItem()` - Outlook natively parses the message, then it's `.Move()`d into the target PST folder.
   - **Fallback path:** if `OpenSharedItem` can't handle the file (e.g. odd characters in the filename), the script parses the MIME in Python and builds the item directly in the PST folder via `Items.Add(0)`.
   - **Timestamp fix:** after the item lands in the PST, the script clears the `UNSENT` message flag and writes the real delivery/sent times (see [Issue 6](#issue-6-all-messages-show-todays-date)).
4. A **checkpoint file** records every successfully imported message so the run can resume after any interruption.
5. When done (or on `Ctrl+C`), the PST is detached to flush it to disk.


## Requirements

To be clear about what is needed to run this:

| Component | Stage 1 (OLM -> EML) | Stage 2 (EML -> PST) |
|-----------|-------------------|-------------------|
| OS | Any (macOS/Linux/Windows) | **Windows only** |
| Python | 3.9+ | 3.9+ |
| `pywin32` | not needed | **required** |
| Microsoft Outlook | not needed | **required** (classic desktop Outlook, *not* "New Outlook") |

> !! **"New Outlook" is not supported.** Stage 2 relies on classic Outlook's COM/MAPI interface. The new Outlook is a web-wrapper app and does not expose it. You need classic desktop Outlook (Microsoft 365 / 2019 / 2016). Fortunately, this version of Outlook hasn't been deprecated by Microsoft yet and is probably what you're using anyway if you have a Windows installation.


## Installation

1. Install Python 3.9 or newer from [python.org](https://www.python.org/). Your Mac probably already has this installed.
2. On your Windows machine, you need to install the Python library `pywin32`:

   ```powershell
   pip install pywin32
   ```

3. Save the `olm2pst.py` script somewhere in a working folder such as `Desktop/migrate`.

That's it - everything else uses the Python standard library.


## Quick Start

### Full pipeline (on Windows, with Outlook installed)

```powershell
python migrate.py --olm archive.olm --eml-dir eml-dir --output "C:\Users\you\Documents\archive.pst"
```

### Split across machines (extract on Mac, import on Windows)

**On your Mac / Linux box:**
```bash
python migrate.py --olm archive.olm --eml-dir ./eml-dir --stage1-only
```
Then copy the `eml-dir` folder to your Windows machine.

**On Windows:**
```powershell
python migrate.py --eml-dir eml-dir --output "C:\Users\you\Documents\archive.pst" --stage2-only
```

> NOTE: **Always send the `--output` PST to a folder Outlook can write to, such as `Documents`.** See the [Issues and Troubleshooting](#issue-3-outlook-refuses-to-create-the-pst) note about this.

---

## Command-Line Options

| Flag | Description |
|------|-------------|
| `--olm PATH` | Path to the source `.olm` file. Required unless `--stage2-only`. |
| `--eml-dir PATH` | Directory for the intermediate `.eml` files. Required. |
| `--output PATH` / `-o PATH` | Path for the output `.pst` **file** (not a directory!). Required unless `--stage1-only`. |
| `--stage1-only` | Run only OLM -> EML (works on any OS). |
| `--stage2-only` | Run only EML -> PST (Windows + Outlook). |
| `--max-pst-gb N` | Max PST size in GB before splitting (default: 15). |
| `--split-by year` | Split output PSTs by year. |
| `--pst-root NAME` | Name of the top-level folder created inside the PST (default: `Imported Mail`). |
| `--quiet` | Suppress progress output. |



---

## Possible Issues and Troubleshooting

I did a lot of debugging and encountered a number of issues that came up. Actual bugs were fixed, but some things just need to be pointed out. As such, if something goes wrong, it's probably here.

### Issue 1: Windows "path too long" during extraction
- **Symptom:** `FileNotFoundError` on a huge attachment filename during Stage 1.
- **Cause:** OLM notification attachments can have 250+ character filenames that blow past Windows' 260-char `MAX_PATH` limit.
- **Handled automatically:** the extractor sanitizes illegal characters, truncates over-long components (keeping extensions), and applies the `\\?\` long-path prefix. Unwritable files are logged and skipped rather than crashing the run.

### Issue 2: Temp dir cleanup error at the end of Stage 1
- **Symptom:** `OSError: [WinError 145] The directory is not empty` during cleanup.
- **Cause:** With 100K+ extracted files, Windows (antivirus, Search indexer) briefly holds file handles, so Python can't delete the temp dir.
- **Handled automatically:** cleanup uses `ignore_errors=True`. **This error is harmless - your EML files are already written.** If you see this, Stage 1 still succeeded, but the temp directory might not have been cleaned up.

### Issue 3: Outlook refuses to create the PST
- **Symptom:** `The Outlook data file (.pst) failed to load for this session.` on `AddStoreEx`.
- **Causes & fixes:**
  - **`--output` was a directory, not a file.** Pass a full path ending in `.pst` (e.g. `...\archive.pst`), not just `...\out`.
  - **The target folder is one Outlook won't write to.** `Documents` works reliably; `Desktop\<project>\out` sometimes doesn't. **Put the PST in `Documents`.**
- **Outlook isn't fully loaded.** Open Outlook manually, wait for the inbox to appear, then run.

### Issue 4: `0x8xxx0111` errors / Outlook wants you to "find" a missing PST
- **Symptom:** Store enumeration fails with `OLE error 0x84140111` (or `0x88340111`, `0x90740111`, ...), or Outlook pops a dialog asking you to locate a `.pst` file that no longer exists.
- **Cause:** A previous crashed run left a **ghost data-file reference** in Outlook's profile pointing at a PST you've since deleted.
- **Fix (one-time profile cleanup):**
  1. Close Outlook completely: `taskkill /f /im OUTLOOK.EXE`
  2. Open **Control Panel -> Mail (Microsoft Outlook) -> Show Profiles -> your profile -> Properties -> Data Files**
   (or run `control mlcfg32.cpl`)
  3. **Remove** every dead PST entry - anything that isn't your primary `@...` account OST.
  4. Restart Outlook, dismiss any "file not found" dialog with **Cancel** (not Browse).

Alternatively, you can remove the data files by going into Outlook, File -> Account Settings -> Account Settings -> Data Files tab, then 'Remove' the errant PST entry. Yes, I said "Account Settings" twice - first time is the button, second time is the option.

### Issue 5: `RPC server is unavailable` - Outlook crashed mid-import
- **Symptom:** `(-2147023174, 'The RPC server is unavailable.')` and progress stalls.
- **Cause:** A specific message (often a large one, ~500 KB+) crashes Outlook's COM server outright.
- **Fix (built in):** this is mostly handled automatically as the script detects the RPC failure, **kills and relaunches Outlook**, re-attaches the PST, and retries the message once. If it crashes again, that message is skipped.
- **Skip-ahead:** because bad messages tend to cluster (same day/thread), after a crash the script skips remaining messages sharing the same date prefix rather than restarting Outlook for each one. This turns ~20 restarts into 1.

> If Outlook keeps looping restart forever on the *same* file, let it - after the retry it will `[SKIP]` that file and move on. You'll see a running `Err:` count in the progress line.

### Issue 6: All messages show today's date
- **Symptom:** Every imported message's Received/Sent time is the day you ran the import.
- **Cause:** `OpenSharedItem` creates the message as an **unsent draft**. For unsent items, Outlook *recomputes* the delivery time to "now" on every save - so setting the timestamp before the `.Move()` gets clobbered by the move.
- **Fix (built in):** after the item is in its final folder, the script (a) clears the `UNSENT` flag and marks the item read, (b) writes `PR_MESSAGE_DELIVERY_TIME` + `PR_CLIENT_SUBMIT_TIME`, then (c) saves. Order matters.
- **Verification:** the first 3 imports print an expected-vs-actual date check:
```
Date expected: 2026-04-23 17:24:41+00:00
Date in PST:   2026-04-23 17:24:41+00:00   OK
```
If you ever see `X MISMATCH`, stop and investigate before committing to a full run.

### Issue 7: Duplicate messages / EML count nearly doubles
- **Symptom:** Stage 1 reports ~2x the expected message count; you see `..._1.eml` twins.
- **Cause:** OLM search roots overlap (`com.microsoft.__Messages` lives inside `Accounts`), so each XML was discovered twice. You might have run stage 1 twice using the same `eml-out` directory and the same emails were discovered more than once.
- **Fix (partially built in):** a resolved-path `seen` set guarantees each physical message is processed exactly once. **If you need to run stage 1 twice, wipe the `eml-dir` first** - don't mix old duplicate-laden output with a fresh run.

### Issue 8: Items briefly appear in Drafts
- **Symptom:** You see messages flicker through the Drafts folder during import.
- **Cause:** `OpenSharedItem` stages the message in the default store's Drafts before it's moved into the PST. This is expected and harmless - nothing is left in Drafts, and nothing is sent.
- **Fix:** None, since this is completely normal.

### Issue 9: Outlook says there are no items in my migrated folders
- **Symptom:** You click in a migrated folder (On My Computer -> Local -> Inbox2025 or something like that) and an icon says "Folder is empty".
- **Cause:** Outlook hasn't scanned the folder yet (not really sure why or if this correct).
- **Fix:** In the folder, hit the 'Sync' button. After a moment, the contents should appear.

---

## Tips & Best Practices

- **Do a small verification run first.** Kick off Stage 2, watch the first 3 `OK` date checks, then decide whether to let the full run continue. The checkpoint means a later full run resumes seamlessly.
- **Put Outlook in "Work Offline"** (Send/Receive tab -> Work Offline) during Stage 2. Items written to a PST never sync to Exchange anyway, but this removes any doubt and reduces noise.
- **Keep Outlook open and don't click around** in the target PST while the import runs.
- **Expect ~6-8 messages/second.** That's ~4 hours per 100K messages - COM automation is inherently slow. Run it overnight for large archives.
- **The run is resumable.** `Ctrl+C` is safe - progress is checkpointed. Re-run the exact same command to continue.
- **Fresh start = delete both files.** To start clean, delete *both* the `.pst` **and** its `.pst.checkpoint` sidecar. Deleting only one causes a mismatch (checkpoint says "done" but PST is empty, or vice-versa).
- **Windows Explorer may show the PST as ~256 KB while Outlook holds it open.** This is normal - the real size appears after the PST is detached at the end of the run. You can also check in Outlook via folder Properties -> Folder Size.
- **Your Exchange mailbox is never modified.** The PST is a standalone, local, offline file. Messages written into it physically cannot reach the server.

---

## Known Limitations

- **Email messages only.** Contacts, calendar items, tasks, and notes stored in the OLM are **not** converted. (The OLM XML schema differs per item type; only mail is handled.)
- **A small number of messages may be skipped.** Occasionally a message reliably crashes Outlook's parser (typically large/malformed ones). These are skipped and tallied in the final `Errors:` count - usually well under 0.1% of the archive.
- **Exotic MIME fidelity.** The Python fallback path (used for files Outlook can't open by path) handles ordinary mail well, but very unusual message classes (e.g. embedded meeting invites) may import as plain notes.
- **Windows + classic Outlook required for Stage 2.** No headless/server operation; Outlook's GUI process must be running.

---

## FAQ

**Q: Does this touch or modify my real (Exchange/M365) mailbox?**
No. The PST is attached as a separate local store. Nothing is uploaded, sent, or synced. Worst case, an item lands in the wrong *folder within the PST* - never in your live mailbox.

**Q: Can I import into an existing PST?**
Yes - point `--output` at it and keep the matching `.checkpoint` file. Without a checkpoint, the script treats it as a fresh start and will delete the existing PST first. However, please make a backup of your PST first since I haven't really tested this - in theory it should work though.

**Q: The PST file size looks stuck. Is it broken?**
No - see Tips section. Outlook doesn't flush the size to Explorer until the store is detached at the end of the run.
TODO

**Q: How do I open the finished PST?**
In Outlook: **File -> Open & Export -> Open Outlook Data File**, then select your `.pst`. It appears as a new folder tree in the sidebar.

**Q: Can I run Stage 1 on my Mac and Stage 2 on Windows?**
Yes - that's the recommended split. Use `--stage1-only` on the Mac, copy the `eml-dir` over, then `--stage2-only` on Windows.

**Q: It crashed on the same message three times and stopped restarting. Bug?**
No - that's the retry cap. After the configured retries it logs `[SKIP]` and moves on. The skip-ahead logic then avoids the rest of that bad cluster. As noted earlier in the documentation, there are some messages which might not convert, but this should be a very small percentage.

---

# Questions, Comments, Support
If you find this tool helpful, let me know! For the most part, this is a one-and-done for me so I don't plan on making any improvements or revisions.
However, you are free to raise a ticket on the github page or email me at brian-removethispart at dronefone dotcom.

# License
I'm releasing this as GPL 3 (see LICENSE file). If you want to include it or my documentation, I prefer if you reference my site, but at a minimum please retain my name in credits.


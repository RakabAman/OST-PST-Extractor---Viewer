# Build 7.1.0 - Phase 1 (performance and fixes) + Windows build pipeline

## 1. Progress report (done)
- One script now: `ost_viewer.py` (was v7). Old v2, v3, v7 files removed.
- Message list rebuilt: fast with 100k+ messages, size and date sort correctly.
- Messages and attachments load in the background, so the window no longer freezes.
- Arrow keys work in the folder tree and the message list.
- Search waits 250 ms after typing.
- Indexing a mailbox writes less to the database (about 30% faster on the database side in my test).
- Folder tree shows message counts and keeps the mailbox's own folder order.
- Big emails (over 2 MB) now show.
- Safer preview: scripts off, remote images/trackers blocked (View > Load remote images turns them on), links open in the normal browser.
- GitHub Action builds a Windows zip with Nuitka (no PyInstaller, no single-file exe).
- README fixed: script name, license now says GPL-3.0 to match the LICENSE file.

## 2. Pending report (not done yet)
- Phase 2: new look (theme, icons, message header card, progress bar).
- Phase 3: export to .eml/PDF, save all attachments, search all folders, date filter.
- "All Attachments" window still uses the old slow list style.
- Extracted-folder scanning (pffexport mode) not sped up yet.
- Two attachments with the same name in one email overwrite each other (old behaviour).
- Code signing of the exe (needs a certificate).

## 3. Module reports
| Module | What changed | How tested here |
|---|---|---|
| Database (MailDB) | one-query folders and counts, light message query, faster bulk writes, new index | run with a fake 30,000-message mailbox |
| Message list (MessageTableModel) | replaces slow item list; numeric sort | 30,000 rows load in 0.06 s; size sort checked |
| Background reader (PffWorker) | bodies and attachments off the main thread, old requests skipped | body and attachment arrived correctly |
| Preview safety | scripts off, remote blocked, links external, big bodies via file | blocking proven with a local test server; 3 MB body shown |
| Scanner (direct) | single insert per message, batched attachments, less progress traffic | 0.80 s -> 0.57 s on fake data |
| Build pipeline | Nuitka workflow plus `--selftest` mode in the app | workflow file syntax checked; selftest run on Linux |

## 4. Things I could NOT test
- Real `pypff` with a real OST/PST (it is Windows-only; I used a fake stand-in).
- The Windows build itself (Nuitka + PyQt5 WebEngine). This is the most likely place for a first-run problem. The workflow's self-test step is there to catch it.
- How it looks on screen (tested without a display).
- Link clicks opening the browser.
- Antivirus results. Nuitka makes false alarms less likely but cannot promise zero.

## 5. Check steps (on your Windows PC)
1. Copy the files from the zip into your repo folder. Delete `ost_viewer_v2.py`, `ost_viewer_v3.py`, `ost_viewer_v7.py`.
2. In the folder run: `py -3.11 -m pip install -r requirements.txt`
3. Run: `py -3.11 ost_viewer.py`
4. Click "Open OST/PST (direct)..." and pick a file. Wait for indexing to finish.
5. Check the folder tree shows counts like `Inbox  (1,234)`.
6. Click a big folder. The list should appear almost at once.
7. Click the "Size" header twice. Order must be by real size (not 10 before 9).
8. Click one message, then press the Down arrow. The next message must load. Do the same in the folder tree.
9. Hold the Down arrow for a few seconds. The window must stay responsive.
10. Type in the search box. Results should update shortly after you stop typing. Click Clear.
11. Open an email with pictures from the internet. Pictures should NOT load. Tick View > Load remote images. They should load now.
12. Click a link inside an email. It should open in your normal browser, not inside the app.
13. Double-click an attachment in the left panel. It should open after a moment.
14. Open a very large email (2 MB or more) if you have one. It should show.
15. Build: on GitHub open Actions > "Build Windows app" > Run workflow. It takes about 15-30 minutes.
16. In the run, open the step "Smoke-test the built exe". It should print `pypff: ok` and `webengine: ok`.
17. Download the zip from the run's Artifacts, unzip, run `OSTMailViewer\OSTMailViewer.exe`, repeat steps 4-6.
18. To publish: `git tag v7.1.0` then `git push origin v7.1.0`. The zip appears under Releases.
If step 15-16 fails, send me the red step's log.

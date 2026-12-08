# Word threaded comments for NVDA

In NVDA 2026.3 and earlier, pressing NVDA+Alt+C on a modern comment in Microsoft Word reads Word's summary of the comment thread, such as "Comment thread started by Jane Doe, with 5 replies by Jane Doe", instead of the comment itself. This add-on fixes that until the fix ships in NVDA.

With the add-on installed, NVDA+Alt+C reads the text of the comment with its author and date, then each reply on its own line. Press NVDA+Alt+C twice quickly to open the whole thread in a window you can read through. The Elements List (NVDA+F7, then Comments) also shows the comment text instead of the thread summary.

## Credit

This is a backport of [NVDA pull request 20894](https://github.com/nvaccess/nvda/pull/20894), "Fix Modern Word comment reporting with NVDA+alt+c and Elements List", by Leonard de Ruijter. That fix merged into NVDA on 2 October 2026 and is planned for NVDA 2027.1. The comment reading code here comes from that pull request.

## Install

1. Download `wordThreadedComments-0.1.0.nvda-addon` from the [latest release](https://github.com/mforzano/nvda-word-threaded-comments/releases/latest).
2. Open the downloaded file. NVDA asks whether you want to install the add-on. Choose Yes.
3. When NVDA asks to restart, choose Yes.
4. In Word, move the cursor into text that has a comment and press NVDA+Alt+C.

The add-on needs NVDA 2026.1 or later and was tested on NVDA 2026.3.2. It changes only how NVDA reads Word through UI Automation, so it has no effect if NVDA is set to read Word documents another way.

## When to remove it

Remove the add-on after you upgrade to NVDA 2027.1, which includes the fix. To remove it, open the NVDA menu (NVDA+N), choose Tools, then Add-on Store, and go to the Installed add-ons tab. If you forget, the add-on detects that NVDA already has the fix and does nothing.

## Limits

The Elements List does not group replies under their comment, and it does not list resolved comments. NVDA 2027.1 does both. Messages such as "Reply" and "Resolved comment" are in English only.

## Build from source

Run `./build.sh` in a shell with `zip` installed. It writes the `.nvda-addon` file to the repository folder.

## License

GNU General Public License, version 2 or later, the same as NVDA. See [LICENSE](LICENSE).

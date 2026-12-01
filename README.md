# Outlook Archive Global

English-language edition of Outlook Archive for macOS, with a blue–teal theme. It works with **classic Microsoft Outlook for Mac**, on **Apple Silicon** and **macOS 15 or later**. It does not support new Outlook, Intel Macs, or Windows. The structured mode needs a working default Exchange account in classic Outlook.

## Getting started

1. Download `Outlook-Archive-Global.zip` from [GitHub Releases](https://github.com/YanAlexey/outlook-archive-macos/releases/latest), unzip it, and open `Outlook Archive Global.app` from Finder. No Python, .NET, or separate converter is required.
2. Open classic Outlook and allow the app to control Microsoft Outlook if macOS asks. If permission was denied, check **System Settings → Privacy & Security → Automation**.
3. Choose a mode, review the preview, and start with a one-message transfer. Verify that the message and its attachments open from **On My Computer**.

The local distribution is ad hoc signed and is **not Apple-notarized**. If macOS or your organization blocks it, ask your administrator for an approved build rather than disabling protection.

## Modes

| Mode | What it does |
| --- | --- |
| **Single folder** | Moves matching messages from the default account's Inbox into a local folder. The default destination is **On My Computer → Local Archive**; create it in Outlook or select another existing local folder. |
| **Preserve folder structure** | Moves matching messages from selected Exchange folders and subfolders. The local tree is created beneath **On My Computer → Structured Archive → your Exchange address**. Use an overall limit or set limits for individual branches. |
| **Import PST** | Passes an existing local `.pst` file to classic Outlook's built-in importer. Check **On My Computer** for the results. The source PST is not deleted. Creating PST files is not supported. |

**By age** accepts days, with calendar-month shortcuts. **By date** excludes the selected date unless **Include selected date** is enabled. **Today** includes the current day. **View messages** is read-only and shows message bodies as plain text.

Transfer uses the list captured during preview, oldest first, in batches of up to 50; one plan supports up to 100,000 messages. You can pause after the current batch and resume a saved plan. An unconfirmed operation is **not** retried automatically. If Outlook stops responding, let it finish and check both folders before resuming.

**Moving is not copying.** Messages moved into **On My Computer** leave their Exchange source folders and their local copies are not synchronized to the web. Importing the same PST again can create duplicates; check **On My Computer** before retrying a failed import.

## Build from source

From this directory, use macOS developer tools with Swift and the AppleScript dictionary of installed classic Outlook:

```bash
mkdir -p release
bash build-outlook-archive.sh "release/Outlook Archive Global.app"
ditto -c -k --sequesterRsrc --keepParent "release/Outlook Archive Global.app" \
  "release/Outlook-Archive-Global.zip"
codesign --verify --deep --strict "release/Outlook Archive Global.app"
```

This edition has its own bundle ID, `local.outlook-archive.global`, and separate saved transfer plans. Outlook folders and messages are still shared with the active Outlook profile. Avoid operating on the same mailbox from both editions at once.

The release ZIP and app are build artifacts. The repository should contain source and documentation, not mailbox archives, diagnostic files, application state, or credentials.

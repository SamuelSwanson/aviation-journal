# Aviation Journal

A working maintenance journal: daily entries, open tasks, parts purchases, and inventory. It is not the official maintenance record.
It runs in any modern browser, including on a phone: https://samuelswanson.github.io/aviation-journal/

## Where the data lives
In an "Aviation Journal" folder in the signed-in person's own Google Drive. Nothing is stored in this repo or on a server, and the page can only see files it created.

- `journal.json`: everything
- `backups/`: a copy from each day it changed (the newest 60), and one before each restore

**Never commit a real journal file.** To restore a backup, download it from Drive, then use **Today > Import and export > Import Excel or backup**.

## Excel
**Export Excel** downloads everything. **Import** reads the original spreadsheet or an export, finds sheets and columns by their headings, and only adds what isn't in the journal yet. It doesn't delete or change existing records.

## Using ChatGPT
**Copy for ChatGPT** copies the question and the journal to the clipboard, to paste into ChatGPT. To save changes ChatGPT suggests, paste its answer back and review them. The page never contacts ChatGPT itself.

## Google setup (once)
1. In the [Google Cloud console](https://console.cloud.google.com), make a project and enable the **Google Drive API**.
2. Set up the **OAuth consent screen** as External, named "Aviation Journal". The only scope is `drive.file`, which covers just the files this app creates.
3. While the app is in testing, add each person's Google account as a test user.
4. Create an **OAuth client ID** of type Web application. Under **Authorized JavaScript origins**, add `https://samuelswanson.github.io`, `http://localhost:8124`, and `http://localhost`.
5. Put the client ID in `js/config.js`. It is not a secret. Don't add the client secret anywhere.

## Development
There are no dependencies and no build step.

- `npm start`, then open http://localhost:8124
- `npm test`

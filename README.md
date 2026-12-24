# MD Edit

MD Edit is a markdown editor that looks and works like a word processor: you type on a formatted page and the file on disk stays plain `.md`. It is for people who write or maintain markdown documents and would rather not type markdown syntax.

![A document open in MD Edit, with the ribbon, the navigation pane and a formatted table](docs/screenshots/window.png)

## Download

1. Open [Releases](https://github.com/ajokerst/md-edit/releases/latest) and download `md-edit-windows.zip`.
2. Right-click the file, click **Extract All**, click **Extract**.
3. In the `mdedit` folder, double-click `mdedit.exe`.

The program is not code-signed, so Windows may show "Windows protected your PC". Click **More info**, then **Run anyway**, only if you downloaded it from this page. Python is not needed for this version. Keep `mdedit.exe` together with the files around it.

## Requirements

- Windows 10 or 11 with the Microsoft Edge WebView2 Runtime.
- To run from source: Python 3.9 or newer, and the packages below.
- Python packages `pywebview`, `markdown`, `pygments`, `python-docx`.
- Optional: [pandoc](https://pandoc.org) for Word export.

The editor library is included in `vendor\`. An internet connection is only needed once, for the diagram library (see below).

## Install (from source)

1. Install Python from https://www.python.org/downloads/. In the installer, tick **Add python.exe to PATH**.
2. Download or clone this repository into a folder, for example `C:\tools\md-edit`. Keep `mdedit.py` and the `vendor` folder together.
3. Open PowerShell (press the Windows key, type `PowerShell`, press Enter) and run:

   ```powershell
   cd C:\tools\md-edit
   python -m pip install -r requirements.txt
   python mdedit.py --selftest
   ```

   The last command runs checks without opening a window. It should end with `ALL CHECKS PASSED`.

### Diagrams (Mermaid)

Mermaid is not included. When a diagram first needs to be drawn, the app downloads `mermaid.min.js` (latest version 11) from `cdn.jsdelivr.net` into `%USERPROFILE%\.mdedit\vendor\`, without checking it against a known fingerprint. To supply it yourself:

```powershell
cd C:\tools\md-edit\vendor
Invoke-WebRequest https://cdn.jsdelivr.net/npm/mermaid@11/dist/mermaid.min.js -OutFile mermaid.min.js
```

If any of the three editor files in `vendor\` is missing, the app tries to download the stock Toast UI Editor 3.2.2 file instead. The stock script lacks this project's line-break changes, so restore the files from the repository rather than relying on that.

## Run

```powershell
python mdedit.py                   # new blank document
python mdedit.py C:\docs\spec.md   # open a file
```

| Option | Meaning |
|---|---|
| `file` | Markdown file to open (optional) |
| `--selftest` | Run the built-in checks and exit |
| `--debug` | Open the web view's developer tools |
| `--serve` | No window: serve the editor to a web browser. For testing only; see Safety |
| `--port N` | Port for `--serve` (default: any free port) |

## Use it

### Write and save

1. Start the app and type on the page.
2. On the **Home** tab, pick a style (**Normal**, **Heading 1** to **Heading 6**), and use **Bold**, **Italic**, **Strikethrough**, **Code**, **Link**, bullets, numbering, checklist, indent, **Quote**, **Code** block and horizontal line. Buttons light up to show the formatting at the cursor.
3. Press **Ctrl+S**. For a new document, choose a folder and a name.

### Open a file

Click **File > Open > Browse**, press **Ctrl+O**, or pick from the recent list under **File**. Click the back arrow or press Esc to leave the File page.

### Insert things

On the **Insert** tab:

- **Table:** move over the grid to choose the size, then click. Right-click a cell to add or remove rows and columns.
- **Picture:** save the document first, then pick the file. A picture outside the document's folder is copied into `<name>_images\` beside the document. Pasted pictures are handled the same way.
- **Diagram:** choose Flowchart, Sequence diagram, Entity relationship, Gantt chart or Pie chart. A starter diagram is inserted as code; edit the text.
- **Link**, **Code**, **Quote**, **Line**, **Date & Time**, **Symbol**.

### Look at the document

On the **View** tab:

- **Edit** is the formatted page. **Markdown** shows the source. **Read** shows the finished document with diagrams drawn.
- **Print Layout** or **Web Layout** (full width).
- **Navigation pane:** a heading outline you can filter; click a heading to jump.
- **Dark mode** and zoom. The status bar also has view buttons, a zoom slider and word and character counts.

In Edit view, Ctrl+click a link to follow it. A link to another `.md` file opens in the editor.

### Find and replace

Press **Ctrl+F** to find or **Ctrl+H** to replace. Tick **Match case** or **Whole words** as needed. Enter and Shift+Enter move between matches. This works in Edit and Markdown view.

### Export

Open **File > Export** and choose:

- **Word document (.docx).** Uses pandoc if it is found, otherwise python-docx. Diagrams become pictures. To use your own Word styles, put a `reference.docx` in `%USERPROFILE%\.mdedit\`.
- **Web page (.html).** One file with pictures and diagrams included.
- **PDF.** Opens Print; choose Microsoft Print to PDF or Save as PDF.
- **Copy Markdown.** Puts the whole document on the clipboard.

### Options

Under **File > Options**:

| Setting | Choices | Default |
|---|---|---|
| Theme | Light, Dark | Light |
| AutoSave to the file | On, Off (also the switch in the title bar) | Off |
| AutoSave delay (seconds) | 3 to 600, counted after you stop typing | 30 |
| Word export engine | Auto, Pandoc only, Built-in (python-docx) | Auto |
| Default layout | Print layout, Web layout | Print layout |

### Keyboard

| Keys | Action |
|---|---|
| Ctrl+N, Ctrl+O, Ctrl+S | New, Open, Save |
| Ctrl+Shift+S or F12 | Save As |
| Ctrl+P | Print or PDF |
| Ctrl+B, Ctrl+I | Bold, Italic |
| Ctrl+Shift+X, Ctrl+Shift+C | Strikethrough, Inline code |
| Ctrl+Space | Clear formatting |
| Ctrl+K | Link |
| Ctrl+Alt+1 to 6 | Heading 1 to 6 |
| Ctrl+Alt+0 or Ctrl+Shift+N | Normal text |
| Ctrl+Shift+L, Ctrl+Shift+Q, Ctrl+Alt+C | Bullets, Quote, Code block |
| Shift+Enter | Line break inside a paragraph |
| Tab, Shift+Tab | Indent, outdent a list |
| Ctrl+F, Ctrl+H, F3, Shift+F3 | Find, Replace, next match, previous match |
| Ctrl+Z, Ctrl+Y | Undo, Redo |
| Ctrl+Home, Ctrl+End | Start, end of document |
| Ctrl+Alt+E, Ctrl+/, Ctrl+Alt+R | Edit view, toggle Markdown view, Read mode |
| Ctrl+Plus, Ctrl+Minus, Ctrl+0, Ctrl+mouse wheel | Zoom |
| Ctrl+F1 | Collapse the ribbon |

## What it writes, and where

| File | When |
|---|---|
| Your `.md` file | When you save, or automatically if AutoSave is on. Line endings (CRLF or LF) and a UTF-8 byte order mark are kept |
| `<name>.md.bak` | Before each save, a copy of the previous version |
| `<name>.md.mdedit.tmp` | Briefly, while saving |
| `<name>_images\` | When you add a picture from outside the document's folder |
| `%USERPROFILE%\.mdedit\recovery\` | A copy of unsaved text, a few seconds after you pause typing |
| `%USERPROFILE%\.mdedit\settings.json` | Settings and the 15 most recent files |
| `%USERPROFILE%\.mdedit\vendor\` | Downloaded files, if any |
| Export files | Where you choose |

## Permissions and safety

- No administrator rights and no accounts are needed. It needs read and write access to the document's folder.
- Recovery copies hold your document's text, unencrypted, in your user profile.
- If another program changed the file after you opened it, you are asked whether to overwrite it or Save As.
- A file that is not valid UTF-8 is shown with replacement characters and cannot be saved over.
- While running, the app has a small web server on `127.0.0.1` (your computer only) with a random port and token. It serves the editor and pictures from the document's folder.
- `--serve` also exposes reading and writing files through that server to anyone who has the address. Use it only for testing and never share the address.
- Links only hand documents, pictures and data files to Windows. Links and pictures on network shares are blocked. A picture with a web address is loaded from that server.

## Known limitations

- **The first edit reformats the file.** After you edit in Edit view and save, the whole file is written in one consistent style (for example, table rules are padded and two-space list indents become four). To keep your exact formatting, edit only in Markdown view. Switch to it before you make any change in Edit view.
- Inline HTML such as `<kbd>` is dropped in Edit view (the text stays). You are warned when such a file opens.
- No underline, alignment, fonts or text colours, because markdown has none.
- Empty paragraphs are not kept.
- Diagrams show as code while editing; they are drawn in Read mode, Print and exports.
- Word export through python-docx can continue numbering from one list into the next.
- There is one recovery slot for unsaved new documents, so a second new document overwrites it. It is offered only when you start without a file.
- The included editor contains an old release of the DOMPurify sanitiser (2.3.3). Be careful with documents from people you do not trust.
- The built-in checks and the window were tested on Windows. File dialogs, printing and Word export through the menus were not re-tested in this version.

## Troubleshooting

| Problem | What to do |
|---|---|
| `python` is not recognised | Reinstall Python with **Add python.exe to PATH** ticked and open a new PowerShell window |
| `pywebview is not installed` | `python -m pip install -r requirements.txt` |
| The window never appears | Install the Evergreen WebView2 Runtime from Microsoft |
| The editor area is empty | Check that the three files are in `vendor\` |
| Diagrams are not drawn | Download `mermaid.min.js` as shown above |
| Word export fails | Run `python -m pip install python-docx markdown`, or install pandoc |
| Something else | Run `python mdedit.py --debug` and read the console |

## Rebuilding the editor bundle

You only need this to change the editor library. It needs Node.js, npm and Python. From `vendor\build`:

```powershell
npm install
python patch_toastui.py node_modules\@toast-ui\editor\dist\esm\index.js
npx esbuild entry.js --bundle --minify --outfile=..\toastui-editor-all.min.js
```

Run the patch once on a fresh `npm install`. The two CSS files are unmodified copies of `node_modules\@toast-ui\editor\dist\toastui-editor.css` and `dist\theme\toastui-editor-dark.css`.

## License

MIT. See [LICENSE](LICENSE). Third-party code is listed in [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

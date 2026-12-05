# Befundungszahlen – local app

Turns a staff statistics file from the RIS into the Excel evaluation, in your browser, on your own computer.
Nothing is sent anywhere and nothing is stored: the only file you get is the Excel you download.

Contributor: [Sumpf4140](https://github.com/Sumpf4140)

## 1. Install and start it

It runs on Windows, macOS and Linux. Choose **one** of three ways:

| Way | For whom | You need |
|---|---|---|
| **A. Ready-made program** (recommended) | everyone | a GitHub account to download it |
| **B. Build the program yourself** | Intel Macs, older Linux, or if you want to build it from the code | Python 3.14 |
| **C. Run it from the code** | developers | Python 3.14 |

### A. Ready-made program

**Step 1: download it.** Sign in to GitHub, open this repository's **Actions** tab, click the newest run of
*Build local app* with a green tick and download the file for your computer under **Artifacts**:

| Your computer | File |
|---|---|
| Windows 10 or 11 (64-bit) | `befundungszahlen-windows-x64.exe` |
| Mac with an Apple chip (M1 or newer) | `befundungszahlen-macos-arm64.tar.gz` |
| Linux, 64-bit (Ubuntu 24.04 or newer, or similar) | `befundungszahlen-linux-x64.tar.gz` |

A build can be downloaded for 30 days. If none is listed, ask the contributor named above for a new build, or use way B.

**Step 2: give it a folder of its own**, for example *Documents → Befundungszahlen*. There is nothing to install: the
one file is the whole program, and deleting it removes it completely.

**Step 3: start it.**

<details>
<summary><b>Windows</b></summary>

1. Double-click the `.exe` file.
2. The first time, Windows says *"Windows protected your PC"* because the program is not signed:
   click **More info**, then **Run anyway**.
3. A black window opens. It stays open as long as the program runs.

</details>

<details>
<summary><b>macOS</b></summary>

1. Double-click the `.tar.gz` file. Finder unpacks it into a program called **befundungszahlen**.
2. Double-click **befundungszahlen**. The first time, macOS refuses to open it because it is not signed:
   click **Done**, open **System Settings → Privacy & Security**, scroll down and click **Open Anyway** next to
   *befundungszahlen*, then confirm with your password. (On macOS 14 or older: right-click the file → **Open**.)
3. A Terminal window opens. It stays open as long as the program runs.

</details>

<details>
<summary><b>Linux</b></summary>

Open a terminal in the folder with the file, unpack it with `tar -xzf befundungszahlen-*.tar.gz`, then start it with
`./befundungszahlen`. The terminal stays busy as long as the program runs.

</details>

**Step 4: work.** Your browser opens the page by itself. **The first start takes up to 10 seconds.** If no browser
opens, copy the address the window shows (`http://127.0.0.1:…`) into your browser.

**Step 5: stop it.** Click **Server beenden**, then **Ja, beenden**. Closing the window stops it too, and after
30 minutes without use it stops by itself.

### B. Build the program yourself (PyInstaller)

This is the same recipe GitHub uses. It builds the program for the system it runs on: a Windows program has to be
built on Windows, a Mac program on a Mac.

1. Install **Python 3.14**: from [python.org](https://www.python.org/downloads/) on Windows and macOS (Windows: tick
   *"Add python.exe to PATH"*), from your package manager on Linux.
2. Get the code of the branch `local`: on GitHub switch to the branch **local**, then **Code → Download ZIP**, and
   unpack it. Keep it out of synced folders (OneDrive, Dropbox, Synology Drive): they can disturb the build.
3. Open a terminal in the unpacked folder. Windows 11: right-click inside the folder → **Open in Terminal** (Windows 10: Shift + right-click →
   **Open PowerShell window here**). macOS:
   right-click the folder → **Services → New Terminal at Folder**.
4. Copy the lines for your system, one after the other:

   macOS and Linux:

   ```bash
   python3.14 -m venv .venv
   source .venv/bin/activate
   pip install -r local_app/requirements-build.txt
   pyinstaller --noconfirm --clean --distpath ../dist --workpath ../work local_app/radiobefund_local.spec
   python local_app/tests/smoke_binary.py ../dist/befundungszahlen
   ```

   Windows (PowerShell):

   ```powershell
   py -3.14 -m venv .venv
   .venv\Scripts\Activate.ps1
   pip install -r local_app\requirements-build.txt
   pyinstaller --noconfirm --clean --distpath ..\dist --workpath ..\work local_app\radiobefund_local.spec
   python local_app\tests\smoke_binary.py ..\dist\befundungszahlen.exe
   ```

5. The last line tests the finished program and ends with *"… checks passed"*. The program is now in the folder
   **dist** next to the code folder: `befundungszahlen` (Windows: `befundungszahlen.exe`). Move it wherever you like
   and start it as in way A, step 3. A program you built yourself needs no unpacking and gets no warning.

### C. Run it from the code

With Python 3.14, in the code folder (best in a `.venv` as in way B):

```bash
pip install -r requirements.txt
python -m local_app.main
```

Options: `--no-browser` (only print the address), `--idle-minutes N` (stop after N minutes without use; 0 = never).

### If it does not start

| What you see | What to do |
|---|---|
| Windows: *"Windows protected your PC"* | **More info** → **Run anyway** |
| Windows: the file disappears or is blocked (antivirus, a managed clinic PC) | Unsigned programs are often blocked. Ask your IT to allow it: it only opens a page on your own computer (127.0.0.1) and sends nothing anywhere. |
| macOS: *"cannot be opened"* or *"could not verify"* | **System Settings → Privacy & Security → Open Anyway** (see step 3) |
| macOS: *"bad CPU type"* | An Intel Mac: build the program yourself (way B). |
| Linux: *"Permission denied"* | `chmod +x befundungszahlen`, then start it again. |
| Linux: *"GLIBC … not found"* | An older Linux: build the program yourself (way B). |
| PowerShell: *"running scripts is disabled"* | `Set-ExecutionPolicy -Scope Process Bypass`, then repeat the line. |
| Nothing happens at first | The first start takes up to 10 seconds. |
| No browser opens | Copy the address from the window into your browser. |
| The page shows **E902** | The program was stopped. Start it again. |

## 2. Use it

1. **Mitarbeiterstatistik**: choose the statistics file, or drag it onto the box.
2. **Was auswerten?**: **Auto** (chosen at the start), **Nur NRAD-Codes** or **Nur Allrad-Codes**.
3. **Leistungsmaps**: choose or drop your map files, one or both at once (see below); they are recognised and listed.
   **Auto** evaluates the departments whose map you chose, as the line under the choice says.
   One field per map instead: **Maps selbst zuordnen**.
4. **Auswerten**, look at the **Vorschau** (the table of the Excel, before you download it), then **Excel herunterladen**.
5. Next person: **Weitere Statistik hochladen** (the maps stay chosen until you reload the page).
6. When you are done: **Server beenden**, then **Ja, beenden**.

The line next to **Auswerten** always says what is still missing. A red box says what went wrong and what to do.

The program stops by itself after 30 minutes without use. The time left is shown at the bottom; every click, key press or scroll
starts the 30 minutes again. To keep it running, use **Automatisches Beenden ausschalten** (it asks once more before it does it).
`--idle-minutes N` changes the time, `--idle-minutes 0` turns it off.

| You choose | Counted | Map used |
|---|---|---|
| Auto, both maps chosen | everything | Allrad map, and the NRAD map for the `N` codes |
| Auto, one map chosen | the codes of that map's department (the hints say how many were left out) | that map |
| Nur NRAD-Codes | codes that start with `N` | NRAD map |
| Nur Allrad-Codes | codes that do **not** start with `N` | Allrad map |

## 3. The files you need

**You need a map file. It is not part of the program** (it is confidential); you choose it yourself.

*Map file* (`.xlsx`, up to 50 MB, no password, no macros):

- Row 1 is the header. **B1 must be `Leist0`** and **F1 must be `DL Gefäße`**.
- **Column B**: the Leistungscode, the same as `Leist-Kurz` in the statistics. Column C: its name (optional).
- **From column F on, every column is one Leistungsbereich**, named in row 1; that name becomes a row of the Excel.
  Columns whose name starts with `_` are ignored. Codes and names must not start with `=`, `+`, `-`, `@` or `|`.
- In a section column: `1` = the code counts once for that section, `2` = twice, empty or `0` = not at all.
  A code may count in several sections. Anything else (`1.5`, `-1`, `x`) is refused (E214), and so is a section name
  used for two columns (E213).
- A code listed twice is merged (the higher value wins) and noted in the Excel. A code missing from the map gets its own row.
- **Two maps**: the Allrad map holds the Allrad codes, the NRAD map the `N` codes. A map is an NRAD map when at least
  half of its codes start with `N`. Two of one kind are refused (E222), a map in the wrong field too (E220). Used
  together, they need the same sections (E221 otherwise).

*Statistics file* (`.xlsx` from the RIS, up to 50 MB and 500,000 rows): labelled `Mitarbeiter` and `Befunddatum`, a header
row with `IND1`, `IND2`, `DokDatum`, `Leistung` and `Leist-Kurz` (row 10 in the RIS export) and one row per Leistung below it.

The Excel also gets a **Benötigt** column; its target values are built in, there is nothing to choose.

## 4. If something goes wrong

The red box shows a code such as `E210`. All codes and what to do: [ERROR_CODES.md](ERROR_CODES.md).
After a successful evaluation, **… Hinweise anzeigen** lists notes (for example codes that are missing from the map). They do not stop anything.

## For developers

- This code lives only on the branch `local` and is never merged into `main`; it uses `core/` and changes no file of it.
- Tests: `pip install -r requirements-dev.txt`, then `python -m pytest`.
- The program is built with PyInstaller, as in way B above (`local_app/radiobefund_local.spec`).

GitHub builds all three systems on every push to `local` (`.github/workflows/build-local.yml`).
Only the page and `reference_amount.xlsx` are inside the program; no map, no statistics.

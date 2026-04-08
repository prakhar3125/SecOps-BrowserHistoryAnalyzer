
# SecOps Browser History Analyzer

> A forensic-grade browser history analysis tool for incident response and security investigations.  
> Built as a standalone Windows EXE — no Python, no dependencies, nothing to install.

**Author:** Prakhar Sinha · [github.com/prakhar3125](https://github.com/prakhar3125)  
**License:** MIT

***

## What It Does

SecOps Browser History Analyzer reads raw browser history SQLite databases (Chrome, Edge, Brave, and any Chromium-based browser), parses them locally, and presents a full forensic interface in your browser — with zero data ever leaving your machine.

- **Timeline View** — every page visit in reverse chronological order, filterable by domain or title
- **Browse Tree View** — full navigation chain reconstruction; trace how a user arrived at any page
- **Downloads View** — every file downloaded, with state, size, MIME type, referrer, and file hash
- **Export to Excel** — one-click `.xlsx` export of all visits and downloads
- **Time filter** — load only the last 6h / 24h / 48h / 7d / 30d of history, or everything
- **IST + UTC** — dual timezone display throughout; built for Indian SOC workflows

***

## Usage

### Download and Run

1. Download `SecOps-HistoryAnalyzer.exe` from [Releases](../../releases)
2. Double-click to run — no installation required
3. The tool opens automatically at `http://127.0.0.1:8847` in your browser
4. Drop any Chromium `History` SQLite file onto the page to begin analysis

> The server runs locally and auto-shuts down when you close the browser tab.

***

### Where to Find the History File

| Browser | Path |
|---------|------|
| Chrome  | `C:\Users\<user>\AppData\Local\Google\Chrome\User Data\Default\History` |
| Edge    | `C:\Users\<user>\AppData\Local\Microsoft\Edge\User Data\Default\History` |
| Brave   | `C:\Users\<user>\AppData\Local\BraveSoftware\Brave-Browser\User Data\Default\History` |

> The browser must be closed, or the file copied first — SQLite locks the file while the browser is open.

***

### Defender Live Response Workflow

For endpoint investigations using Microsoft Defender Live Response:

**Step 1 — Collect from the endpoint**
```powershell
putfile getBrowserHistory.ps1
run getBrowserHistory.ps1
getfile "C:\Windows\Temp\HistoryCollection_.zip"
```

The ZIP contains history databases from all Chrome, Edge, and Brave profiles across every user account on the machine.

Optional flags to limit scope:
```powershell
# Chrome only
run getBrowserHistory.ps1 -Parameters "-Chrome"

# Edge and Brave only
run getBrowserHistory.ps1 -Parameters "-Edge -Brave"
```

**Step 2 — Analyze**
1. Extract the ZIP
2. Run `SecOps-HistoryAnalyzer.exe`
3. Drop any `History` file onto the page

***

### Investigative Tips

**Timeline — start here**  
Primary view for any investigation. Filter by domain, page title, C2 indicator, or keyword (e.g. `mega.nz`, `pastebin`, `wetransfer`). The **Transition** column shows how the user arrived at each page — `TYPED` means direct navigation, `LINK` means clicked from another page.

**Browse Tree — follow the chain**  
Reconstructs navigation chains. Use this to trace phishing redirect chains, see what tabs were opened from a suspicious domain, or identify the origin of a malware download. Use **Depth 1 / 2 / 3** buttons to expand progressively. Search filters nodes but keeps parent context visible.

**Downloads — exfiltration and delivery**  
First stop when investigating data exfiltration or malware delivery. Shows filename, path, size, MIME type, referrer URL, and SHA256 hash of each downloaded file.

***

## Building from Source

### Prerequisites

- Python 3.8 or higher ([download](https://www.python.org/downloads/)) — check **Add Python to PATH** during install
- Windows 10 or 11
- Internet connection (for auto-installing dependencies)

### Step 1 — Clone the repository

```bash
git clone https://github.com/prakhar3125/history-analyzer.git
cd history-analyzer
```

Or download as ZIP from GitHub and extract.

### Step 2 — Generate the build script

```bash
python make_b.py
```

This generates `build.ps1`. Only needs to be done once.

### Step 3 — Run the build script

Right-click `build.ps1` → **Run with PowerShell**, or:

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

The script will automatically:
- Verify `history_analyzer.py` is present
- Detect your Python installation
- Install `flask`, `openpyxl`, and `pyinstaller` if not already installed
- Build the EXE using PyInstaller
- Embed version and author metadata
- Sign the EXE if a code-signing certificate is found
- Copy the final EXE to the project folder

First build takes 1–3 minutes.

### Step 4 — Get your EXE

```

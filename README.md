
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
```
<img width="1092" height="154" alt="image" src="https://github.com/user-attachments/assets/eec1dd42-90c1-461b-83a0-b7817521d599" />


```powershell
run getBrowserHistory.ps1
```
<img width="1093" height="138" alt="image" src="https://github.com/user-attachments/assets/e09d0ccc-3192-4b9c-b65e-ec8774ab81aa" />


```powershell
getfile "C:\Windows\Temp\HistoryCollection_.zip"
```
<img width="1095" height="79" alt="image" src="https://github.com/user-attachments/assets/39b1810c-82b6-4546-b2cd-db6ccd6d3411" />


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
<img width="536" height="229" alt="image" src="https://github.com/user-attachments/assets/b18f6449-8b6f-4d8e-bd9e-971be25f0921" />

***

### Investigative Tips

**Timeline — start here**  
Primary view for any investigation. Filter by domain, page title, C2 indicator, or keyword (e.g. `mega.nz`, `pastebin`, `wetransfer`). The **Transition** column shows how the user arrived at each page — `TYPED` means direct navigation, `LINK` means clicked from another page.

**Browse Tree — follow the chain**  
Reconstructs navigation chains. Use this to trace phishing redirect chains, see what tabs were opened from a suspicious domain, or identify the origin of a malware download. Use **Depth 1 / 2 / 3** buttons to expand progressively. Search filters nodes but keeps parent context visible.
<img width="967" height="461" alt="image" src="https://github.com/user-attachments/assets/3c5ce309-848e-4fe2-ad7e-6584ae5cc511" />

**Downloads — exfiltration and delivery**  
First stop when investigating data exfiltration or malware delivery. Shows filename, path, size, MIME type, referrer URL, and SHA256 hash of each downloaded file.
<img width="686" height="266" alt="image" src="https://github.com/user-attachments/assets/18858006-81a4-4a56-9424-87d7a048d1df" />

**Export to Excel** 
Click the Download icon in the top-right corner of the Timeline view to export all filtered visits as an Excel spreadsheet.
<img width="1054" height="255" alt="image" src="https://github.com/user-attachments/assets/095443d2-dbc6-4462-a712-c78a8512ea82" />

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
SecOps-HistoryAnalyzer.exe
```


That single file is everything. No Python, no dependencies, nothing else to distribute.

### Optional — Custom Icon

Place `icon.ico` in the project folder before running the build script.

### Optional — Code Signing

The build script auto-signs if it finds a certificate named `Prakhar` in your Windows cert store. To create a self-signed certificate (run once as Administrator):

```powershell
New-SelfSignedCertificate -Subject CN=PrakharSinha -Type CodeSigningCert -CertStoreLocation Cert:\CurrentUser\My
```

Self-signed certificates will show a SmartScreen warning on other machines. For trusted signing, use a certificate from DigiCert or Sectigo.

---

## Project Structure
history-analyzer/
├── history_analyzer.py # Main application (single-file)
├── make_b.py # Generates build.ps1
├── build.ps1 # Build script (auto-generated)
├── icon.ico # Optional — custom EXE icon
├── requirements.txt # Python dependencies
└── README.md



---

## Troubleshooting

**"Python 3.8+ not found"**  
Verify Python is installed and on PATH: `python --version`

**"Execution of scripts is disabled"**  
Run in PowerShell as Administrator:
```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

**"Failed to install package"**  
Install manually:
```powershell
pip install flask openpyxl pyinstaller
```

**EXE shows SmartScreen warning**  
Normal for self-signed or unsigned EXEs. Click **More info → Run anyway**. For deployment across an org, whitelist by SHA256 in your EDR/AV platform.

**Browser locks the History file**  
Close the browser first, or copy the file to another location before loading it.

---

## Security & AV False Positives

This tool is PyInstaller-packaged, which causes elevated sandbox scores on some platforms due to standard PyInstaller runtime behavior — not malicious code.

| Behaviour | Cause | Status |
|-----------|-------|--------|
| Drops files to `%TEMP%` | PyInstaller extracts its own Python runtime | Expected — auto-deleted on exit |
| Loads DLLs from `%TEMP%` | Same as above | Expected |
| Reads browser SQLite files | Core tool function | Expected |
| `netstat` / `tasklist` calls | Server health-check loop | Expected |
| `AdjustPrivilegeToken` | Required to read locked browser DB files | Expected |
| No external network connections | All traffic is loopback only | ✅ Verified |
| No persistence mechanism | No Run keys, scheduled tasks, or services | ✅ Verified |

Recommended action for EDR/AV whitelisting: whitelist by SHA256 (see your build's release notes for the current hash).

---

## Dependencies

| Library | Purpose |
|---------|---------|
| Flask | Local web server (port 8847) |
| openpyxl | Excel export |
| sqlite3 | Read browser history databases |
| PyInstaller | EXE packaging |

All processing is local. No telemetry, no analytics, no external connections.

---

## License

MIT License — see [LICENSE](LICENSE) for details.

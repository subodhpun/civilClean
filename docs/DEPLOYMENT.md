# Ministry of Home Affairs — Offline Desktop App & Run Guide

**Application:** CivicRedact Offline Document Sanitization & Reconstruction Workstation  
**Organization:** Ministry of Home Affairs  
**Developer:** Subodh Kiran Pun Magar  

---

## Part A: How to Run This Code Locally (Any Computer)

### Prerequisites
- Install **Node.js 20+ LTS** (`https://nodejs.org`) once on your staging computer.

### First-Time Setup & Verification (While Online)
Open a terminal (Command Prompt / PowerShell / Terminal) inside the extracted project folder and run:

```bash
# 1. Install all libraries & offline PDF/English/Nepali OCR models
npm install

# 2. Run automated privacy & redaction test suite (12 tests)
npm test

# 3. Build the production frontend & PWA bundle into dist/
npm run build
```

### Running the Application Locally
- **Production Offline Mode:**
  ```bash
  npm start
  ```
  Then open **`http://localhost:3000`** (or `http://127.0.0.1:3000`).
- **Development Mode:**
  ```bash
  npm run dev
  ```

---

## Part B: How to Turn This into a Click-to-Open Desktop App (Zero Code / No Terminal)

Choose whichever desktop setup fits your computer:

### Option 1 — One-Click Windows Desktop Shortcut (Fastest, No Extra Installs)
1. After running `npm install` and `npm run build` once, copy the entire folder (including `node_modules/` and `dist/`) to any offline Windows PC or encrypted USB drive (only Node.js 20+ is needed on the target PC).
2. Double-click **`Create-Desktop-App.bat`** once.
3. It creates a **CivicRedact** icon on your Desktop. Double-clicking that icon starts the local server silently (`127.0.0.1:3000`, zero black terminal window) and opens the software in a clean standalone app window.

### Option 2 — Build a Native `.exe` / `.dmg` / `.AppImage` Installer (Electron)
A preconfigured Electron shell (`electron/main.cjs`) is included that launches the local loopback server automatically and blocks every non-loopback network request at the OS session level:

```bash
# 1. Build the production web bundle first
npm run build

# 2. Install Electron desktop packager (one time while online)
npm install -D electron electron-builder

# 3. Test launching the native desktop window directly
npx electron .

# 4. Generate standalone installer(s) inside release/
npx electron-builder --win        # Windows (.exe NSIS installer)
npx electron-builder --mac        # macOS (.dmg)
npx electron-builder --linux      # Linux (.AppImage)
```

### Option 3 — Instant Browser App Install (Chrome / Edge / macOS / Mobile)
1. Open the running app directly in Chrome or Edge (not inside a preview iframe).
2. Click **Desktop App → Pre-Cache Offline PDF & OCR Models**, then click **Install App** (or Chrome/Edge's address-bar install icon).
3. It pins **MoHA Redact** to your Desktop/Taskbar/Dock and runs completely offline from cached storage.

---

## Zero Internet Leakage Verification

- All local workers (`pdf.worker.min.mjs`, `tesseract-worker.min.js`, `tesseract-core` WASM, and `eng`/`nep` traineddata) reside locally inside `node_modules/`.
- Local launchers bind strictly to `127.0.0.1:3000` (loopback only — unreachable over LAN).
- Imported documents stay in browser memory and optional local IndexedDB (`civicredact_local_vault`), and **Strict Air-Gapped Offline Lock** blocks any outbound AI submission by default.

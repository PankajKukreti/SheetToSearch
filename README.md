# SheetToSearch

Instant **Google Drive & Link Search + Drive Storage Analytics** powered by a private Google Sheet — find any project, Figma link, PDF, size, or shortform in under 1 second, plus see which folders fill up your **My Drive quota**.

> **[Try the Live Interactive Demo](https://pankajkukreti.github.io/SheetToSearch/)** *(Enable GitHub Pages on your fork — test instant search, shortform matching, Ask AI, and the Storage Breakdown view!)*
>
> Looking for a 3-column financial/expense/habit dashboard? Check out our companion project: **[SheetToDashboard](https://github.com/PankajKukreti/SheetToDashboard)**.

---

## Why · How · What (The Golden Circle)

* **Why:** Finding a file inside nested Google Drive folders takes forever — you remember *"that landing page PDF"* or *"1080x1920 story"*, not the exact folder path. Meanwhile, Drive fills up silently without telling you which client folder holds 4 GB of old PSDs.
* **How:** Open [script.google.com](https://script.google.com) → **New project**, paste **2 files** (`Code.gs` + `Index.html`), and click **Deploy**. It automatically creates a private index spreadsheet (`SheetToSearch — data`) in your Drive and indexes your files cleanly.
* **What:**
  1. **Instant Fuzzy Search:** Matches file names, folder paths, tags, dimensions (`1080x1920`), and shortforms (`lp` → `landing page`, `vc` → `visiting card`) customized via the Sheet's `Rules` tab.
  2. **Built-in Storage View (`💾 Storage`):** Separates your own **My Drive** quota usage from **Shared with me** folders, shows space by file type (`.PSD`, `.AI`, `PDF`, `Video`), lets you browse subfolders, and highlights **untouched >2-year-old folders** for safe cleanup.
  3. **Ask AI Ready Prompt:** Packages top search matches + naming rules into one clipboard-ready prompt for Gemini, ChatGPT, or Claude.

---

## 5-Minute Plug-and-Play Setup

### 1. Deploy Your Private Google Apps Script App
1. Go to [script.google.com](https://script.google.com) → **New project** (name it `SheetToSearch`).
2. Replace `Code.gs` with `apps-script/Code.gs`.
3. Click **`+` → HTML**, name it **`Index`**, and paste `apps-script/Index.html`.
4. Click **Deploy → New deployment → Web app**:
   * **Execute as:** `Me`
   * **Who has access:** `Only myself` *(zero password setup required — or choose `Anyone` and add `APP_PASSWORD` in Project Settings → Script Properties)*.
5. Open your Web App URL, click **Scan Drive → Scan whole Drive now**, and grant permission when prompted.
6. *(Optional)* To schedule automatic weekly background scans, run `setupNightlyScan()` once inside the Apps Script editor.

*(Optional Script Properties in Project Settings: `APP_PASSWORD`, `MANUAL_URL`, `DASHBOARD_URL`, `SHEET_ID`)*

### 2. Enable Your Public GitHub Pages Demo (2 Minutes)
1. Upload this repository to GitHub (keep `index.html` at the root).
2. Go to **Settings → Pages → Build and deployment** → select **`main`** branch and **`/ (root)`** → **Save**.

---

## License
MIT License — free to use, customize, fork, and share. See [LICENSE](./LICENSE).

Built by [Pankaj Kukreti](https://www.pankajkukreti.com/).

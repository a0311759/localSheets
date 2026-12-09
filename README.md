# localSheets

<div align="center">

<pre>
╭───────────╮
│  sheets   │
├───────────┤
│ A │ B │ C │
├───┼───┼───┤
│ 1 │ 2 │=3 │
│ 4 │ 5 │ 9 │
├───┴───┴───┤
│ fx  0deps │
╰────╶─╴────╯
</pre>

<h1>Sheets Local</h1>

<p><strong>A fast, 100% offline, zero-dependency web spreadsheet built with pure Vanilla JavaScript.</strong></p>

<p>
  <img src="https://img.shields.io/badge/Dependencies-0-188038?style=for-the-badge" alt="Zero Dependencies" />
  <img src="https://img.shields.io/badge/Vanilla-JavaScript-f7df1e?style=for-the-badge&logo=javascript&logoColor=1f1f1f" alt="Vanilla JS" />
  <img src="https://img.shields.io/badge/Offline-100%25-1a73e8?style=for-the-badge" alt="100% Offline" />
  <img src="https://img.shields.io/badge/Mobile-First-0b57d0?style=for-the-badge" alt="Mobile First" />
  <img src="https://img.shields.io/badge/PRs-Welcome-137333?style=for-the-badge" alt="PRs Welcome" />
</p>

<p>
  <a href="#-features">Features</a> •
  <a href="#-zero-setup-quick-start">Quick Start</a> •
  <a href="#-project-architecture">Architecture</a> •
  <a href="#-good-first-issues">Good First Issues</a> •
  <a href="#-contributing">Contribute</a>
</p>

</div>

---

## 🎯 Our Mission

Most modern web spreadsheets ship megabytes of frameworks, bundlers, and cloud trackers. **Sheets Local** proves you can build a responsive, Google Sheets–inspired spreadsheet that runs smoothly even on entry-grade phones—using **zero external libraries, zero build steps, and zero network requests**.

> **Clone it. Open `index.html`. Start coding.**  
> No `npm install`. No Webpack. No Vite. No `node_modules`.

---

## ✨ Features

<table>
  <tr>
    <td width="50%" valign="top">
      <h3>📱 Mobile-First & Touch Smooth</h3>
      <p>60fps single-node selection overlay, draggable corner handle with edge auto-scroll, axis-locked row/column header swiping, and a dedicated <strong>⇄ Slide Bar</strong> for the shortcut toolbar.</p>
    </td>
    <td width="50%" valign="top">
      <h3>🔒 Offline & Private by Design</h3>
      <p>Enforces a strict CSP (<code>connect-src 'none'</code>) blocking all network calls. Data lives strictly in <code>sessionStorage</code> with a <strong>1.5 MB RAM cap</strong> and a leave-site warning to prevent accidental loss.</p>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <h3>🧮 Built-In Formula Engine</h3>
      <p>Supports <code>SUM</code>, <code>AVERAGE</code>, <code>MIN</code>, <code>MAX</code>, <code>COUNT</code>, arithmetic expressions, relative/absolute cell references (<code>$A$1</code>), and smart formula shifting on <strong>Fill ↓</strong> / <strong>Fill →</strong>.</p>
    </td>
    <td width="50%" valign="top">
      <h3>📦 Pure-JS .XLSX & .CSV</h3>
      <p>Import and export multi-sheet <code>.xlsx</code> workbooks and <code>.csv</code> files completely offline using a custom lightweight ZIP & XML parser/writer—no external libraries required.</p>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <h3>📝 Multi-Line & Resizable Grid</h3>
      <p>Enter multi-line text inside any cell with <code>Ctrl+Enter</code> (or mobile <code>↵ Line</code>). Drag any column or row border to resize, or double-tap to auto-fit content.</p>
    </td>
    <td width="50%" valign="top">
      <h3>⌨️ Unified Desktop & Mobile Keys</h3>
      <p>Full keyboard shortcuts (<code>Ctrl+C/V/D/R/Z/Y/B/F/S/A</code>), mobile OS clipboard sync, armable/lockable on-screen <code>Ctrl</code> key, and an offline <code>docs.html</code> guide.</p>
    </td>
  </tr>
</table>

---

## 🚀 Zero-Setup Quick Start

1. **Clone or download the repository:**
   ```bash
   git clone [https://github.com/your-username/sheets-local.git](https://github.com/your-username/sheets-local.git)
   cd sheets-local
   ```
2. **Open `index.html`** directly in any browser (or launch a local static preview).
3. **Edit any file and refresh**—changes take effect immediately.

---

## 🗂️ Project Architecture

The entire app lives in **5 clean files** in the root directory. You can read and understand the full codebase in under 10 minutes:

| File | Role | What Lives Inside |
| :--- | :--- | :--- |
| **`index.html`** | Layout & Styling | Modern grid UI, top title bar, action bar, formula bar, shortcut slider, and strict offline CSP. |
| **`sheet-engine.js`** | Core State & Math | Workbook state, `sessionStorage` 1.5 MB guardrails, Undo/Redo stack, range parser, and formula evaluator. |
| **`sheet-io.js`** | Import, Export & Clipboard | Pure-JS `.xlsx` ZIP/XML engine, quote-aware `.csv` parser, and multi-line safe OS clipboard Copy/Paste. |
| **`sheet-ui.js`** | Interaction & Rendering | O(1) DOM grid updates, 60fps overlay selection, touch/mouse drag resizers, floating multi-line editor, and shortcuts. |
| **`docs.html`** | Offline User Guide | Built-in shortcuts reference and usage documentation linked directly from the toolbar. |

---

<details>
<summary><strong>⌨️ Supported Shortcuts & Guardrails (Click to expand)</strong></summary>

<br />

| Shortcut | Mobile Button | Action |
| :--- | :--- | :--- |
| `Ctrl + Enter` | `↵ Line` | Insert a new line inside the active cell |
| `Ctrl + D` / `R` | `Fill ↓` / `Fill →` | Fill down or right with relative formula shifting |
| `Ctrl + C` / `V` | `Copy` / `Paste` | Copy/paste cells with device OS clipboard sync |
| `Ctrl + Z` / `Y` | `↶ Undo` / `↷ Redo` | Undo or redo (capped at 30 steps for low RAM) |
| `Ctrl + B` | `B` | Toggle bold on selected cell or range |
| `Ctrl + F` | `Find` | Search matching values or formulas in the sheet |
| `Ctrl + S` | `.XLSX` | Download the multi-sheet workbook as `.xlsx` |
| `Ctrl + A` | `Select All` | Select every cell in the active sheet |
| `Esc` | `Esc` | Cancel edit, disarm `Ctrl`, exit `Range` mode, or close Find |

**Hardware Guardrails:** `1.5 MB` max session memory • `600 KB` max file upload • `12` max sheets • `250` rows × `26` columns (`A–Z`).

</details>

---

## 🌱 Good First Issues

Looking for an easy way to jump in? Every task below touches only 1 or 2 files:

| Difficulty | Idea | Target File(s) |
| :---: | :--- | :--- |
| 🟢 **Easy** | Add a **Dark Mode** toggle persisted in `sessionStorage` | `index.html`, `sheet-ui.js` |
| 🟢 **Easy** | Add *Italic* (`Ctrl+I`) and *Underline* (`Ctrl+U`) formatting | `sheet-ui.js`, `index.html` |
| 🟢 **Easy** | Add a **Freeze First Row** toggle for scrolling tables | `index.html`, `sheet-ui.js` |
| 🟡 **Medium** | Support `IF()`, `ROUND()`, and `ABS()` inside the formula evaluator | `sheet-engine.js` |
| 🟡 **Medium** | Auto-increment number series (`1, 2` → `3, 4, 5`) in `fillDown()` | `sheet-ui.js` |
| 🟡 **Medium** | Add column sorting (`A → Z` / `Z → A`) per selected column | `sheet-engine.js`, `sheet-ui.js` |
| 🔴 **Challenge** | Preserve cell styles (bold/alignment) and custom column widths in `.xlsx` export | `sheet-io.js` |

---

## 🤝 Contributing

Contributions of all sizes are welcome—bug fixes, mobile touch tweaks, formulas, or docs improvements.

### The 4 Golden Rules
1. **Zero Dependencies:** Pure HTML, CSS, and Vanilla JS only. No npm packages, frameworks, or external CDNs.
2. **100% Offline:** Never introduce external network calls; keep the strict `Content-Security-Policy` intact.
3. **Low-RAM Friendly:** Keep memory usage light, avoid heavy DOM redraws during drags, and stick to `sessionStorage`.
4. **Touch + Keyboard Parity:** Any new feature should work cleanly on both phones and laptops.

### How to Submit a PR
```bash
# 1. Fork the repo and create a feature branch
git checkout -b feat/your-feature-name

# 2. Make your edits in the root files & test in desktop + mobile view

# 3. Commit and push
git add .
git commit -m "feat: describe your change"
git push origin feat/your-feature-name
```
Then open a **Pull Request** describing what you changed and how you tested it.

---

<div align="center">

**Built with pure Vanilla JS • Zero Dependencies • MIT License**

If you find this project useful, give it a ⭐ on GitHub!

</div>

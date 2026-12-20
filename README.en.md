<div align="center">

<img src="docs/assets/logo.png" alt="AI-Word" width="96" height="96" />

# AI-Word

**Write Word Documents Like Writing Code in Cursor — Live Visual Diffs, Block-by-Block Review, and ~100% Microsoft Word Fidelity**

[**简体中文**](README.md) · **English**

[![Version](https://img.shields.io/badge/Version-v0.7.0-4F46E5?style=flat-square)](https://github.com/weiyuanjiang/AI-Word/releases)
[![License](https://img.shields.io/badge/License-MIT-059669?style=flat-square)](LICENSE)
[![Pure Rust](https://img.shields.io/badge/Pure_Rust_%2B_WASM-19.9_MB_Ultra--Light-0F766E?style=flat-square)](#pure-rust--webassembly-core)
[![Word Parity](https://img.shields.io/badge/Microsoft_Word-~100%25_Fidelity_%7C_18_Languages-1D4ED8?style=flat-square)](#2-near-100-fidelity-with-microsoft-word--18-official-languages)
[![Models](https://img.shields.io/badge/AI_Models-Claude_%7C_DeepSeek_%7C_OpenAI_%7C_Gemini_%7C_Kimi-7C3AED?style=flat-square)](#5-reference-template-training--multi-provider-model-cascade)

</div>

![AI-Word Workspace Overview: Drafting an Engineering Design Specification Live](docs/assets/shot-01-hero-workspace.png)

---

## Why AI-Word?

| Capability | Typical AI Word Tools | **AI-Word** |
| :--- | :--- | :--- |
| **Editing & Review Workflow** | Spit out a brand-new `.docx` file every turn — forcing you to **manually hunt for differences** paragraph by paragraph | **Highlights modified blocks directly in place on the page**; toggle `Before ↔ After` inline and Accept or Reject block by block |
| **Microsoft Word Fidelity** | Crude Markdown conversions with garish blue headings, lost headers/footers, and broken tables or line grids | **Writes native OOXML directly** while preserving the classic Word Ribbon UI — exported `.docx` opens in Microsoft Word with **~100% identical layout** |
| **Multi-Step Rollback & Re-apply** | One bad edit forces a restart; undoing loses subsequent turns | **Immutable `Restore Here` checkpoints after every turn** — jump freely across any project state and re-apply the latest edits even after rolling back |
| **Footprint & Startup Speed** | Heavy desktop wrappers typically exceed **100 MB+** with slow cold starts | **100% Pure Rust + WebAssembly** — single portable binary at **`19.9 MB`** (**82% smaller**), instant cold start, zero external runtime |

---

## Live Feature Showcase

### 1. See Every Edit Live on the Page — Compare & Apply by Block

Say goodbye to *"download a new `.docx` → manually diff two files"*. Ask AI to draft or revise an entire *Project Design Specification*: every insertion and modification is softly highlighted right on the A4 canvas. Click `⇄` to inspect the original state in place, and click `✓ Accept` to finalize:

![Live Generation and Block-Level Visual Review](docs/assets/demo-01-live-edit-and-review.gif)

---

### 2. Near-100% Fidelity with Microsoft Word & 18 Official Languages

Keep the familiar Microsoft Word Ribbon, shortcuts, and mouse interactions on the left while collaborating with AI on the right:

- **Pixel-Calibrated OOXML Engine**: Rich vector-logo headers, book-style dot-leader tables of contents, `15.6pt` East Asian document line grids (`docGrid`), additive `compatibilityMode=15` paragraph spacing, academic 3-line tables, native OMML math equations, and 2-column footers render identically in **AI-Word** and **Microsoft Word**.
- **18 Official Word Display Languages**: Instant, zero-reload UI switching across `English`, `简体中文`, `繁體中文`, `日本語`, `한국어`, `Français`, `Deutsch`, `Español`, `Português`, `Русский`, `Italiano`, `Nederlands`, `Polski`, `Türkçe`, `العربية` (full native RTL mirroring), `हिन्दी`, `Tiếng Việt`, and `ไทย` — matching each locale's official Microsoft Word terminology, two-row `AaBbCcDd` Quick Style cards, and font size conventions.

![Side-by-Side Comparison: AI-Word Live Rendering vs. Microsoft Word Native Opening](docs/assets/shot-02-word-parity-compare.png)

---

### 3. Multi-Step "Restore Here" Time Machine

Every completed AI turn records an immutable document checkpoint. Step back to any earlier version at any time — even if you click `Reject`, press `Ctrl+Z`, or make manual edits on an older state, you can still click **`Restore Here`** on the latest turn to re-apply all subsequent changes in one click:

![Multi-Step Checkpoint Rollback and One-Click Re-application](docs/assets/demo-02-checkpoint-restore.gif)

---

### 4. Native Editable Flowcharts & Office Data Charts

Draw compact **native Word shape-group flowcharts/architecture diagrams** and **native Office data charts** directly on the page — both remain double-click editable when opened in Microsoft Word — plus paste screenshots (`Ctrl+V`) or generate AI illustrations with square text wrapping:

![Native Editable Word Diagrams and Data Charts](docs/assets/demo-03-diagram-and-chart.gif)

---

### 5. Reference Template Training & Multi-Provider Model Cascade

- **Word Template Trainer**: Import any historical `.docx` or extract the active document's margins, header logos, heading hierarchy, and table styles into a named reusable System Template.
- **Two-Stage Model Selector**: Connect **Claude, DeepSeek, OpenAI, Gemini, Kimi, Qwen, GLM, SiliconFlow**, or any custom OpenAI/Anthropic-compatible relay endpoint with a clean *"Vendor → Model"* cascade.

![Two-Stage Vendor/Model Selector and Word Template Trainer](docs/assets/demo-04-template-and-models.gif)

---

## Pure Rust + WebAssembly Core

Rebuilt from the ground up with **Rust (Win32 + WebView2 + Tokio Streaming Gateway) + WebAssembly**:

- **`19.9 MB` Single Portable Executable** (`9.5 MB` zipped): Down **82%** from legacy `108.0 MB` runtimes — no installation required, double-click and run.
- **`~64 MB` Low Resident Memory**: Millisecond cold launch, native DirectWrite system font enumeration, and Rust Myers word-level diffing.

```mermaid
flowchart LR
  A["Multi-Provider Streaming Gateway<br/>(Rust Tokio / Reqwest)"] <--> B["24 Native Word Tools<br/>(Block Review / Checkpoints)"]
  B <--> C["WASM High-Speed Kernel<br/>(Word Diff / Typography Guard)"]
  B --> D["Standard OOXML Engine<br/>(~100% Microsoft Word Parity)"]
```

---

## Quick Start & Shortcuts

```powershell
npm install          # Install frontend build dependencies
npm start            # Launch native Rust desktop app
npm run dist         # Build standalone portable EXE (release/AI-Word-0.7.0-x64.exe)
```

| Shortcut | Action |
| :--- | :--- |
| `Alt + L` | Toggle right-hand AI Assistant sidebar |
| `Alt + K` | Inline AI rewrite on selected text |
| `Alt + Shift + Enter` / `Backspace` | Accept All / Reject All pending block changes |
| `/` (in composer) | Open formatting skills & trained System Templates |
| `Ctrl + V` (in composer) | Paste screenshots or images directly to AI |

---

## License

Released under the [MIT License](LICENSE).

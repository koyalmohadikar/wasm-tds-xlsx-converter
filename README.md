# wasm-tds-xlsx-converter

> High-performance, browser-native TDS/TCS `.txt` to `.xlsx` converter powered by **Rust + WebAssembly**.

---

## Overview

This project converts Indian Income Tax TDS/TCS return files (TRACES/NSDL `^`-delimited `.txt` format) into structured, multi-sheet Excel (`.xlsx`) files — entirely **inside the browser**, with zero backend server.

The core ETL logic is written in Rust and compiled to WebAssembly (WASM) using `wasm-bindgen`. The generated `.xlsx` is written **directly** to the user's local disk using the browser's **File System Access API** (`showSaveFilePicker`), making it memory-efficient even for very large return files.

---

## Features

- Parses `^`-delimited TDS/TCS text files (TRACES/NSDL format)
- Outputs a fully structured `.xlsx` workbook with 4 sheets:
  - **FH** — File Header
  - **BH** — Batch Header
  - **CD** — Challan Detail
  - **DD** — Deductee / Party Detail
- Auto-formats 8-digit date strings (e.g., `26032026` → `26-MAR-2026`)
- XML-escapes all cell content for OOXML compliance
- Dynamic column width auto-calculation per sheet
- Styled headers (bold + border) with thin borders on all data cells
- Shared String Table (SST) deduplication across all cells
- Deflate-compressed ZIP packaging for minimal file size
- Direct streaming to disk via File System Access API — no memory spike

---

## Tech Stack

| Layer            | Technology                         |
| ---------------- | ---------------------------------- |
| Core logic       | Rust (Edition 2021)                |
| Browser runtime  | WebAssembly (WASM via `wasm-pack`) |
| JS ↔ WASM bridge | `wasm-bindgen` 0.2                 |
| Async interop    | `wasm-bindgen-futures` 0.4         |
| XLSX packaging   | `zip` 0.6 (Deflate)                |
| JS runtime       | Vanilla ES Modules (no framework)  |
| File System API  | Browser File System Access API     |
| Build tool       | `wasm-pack`                        |

---

## Project Structure

```
wasm-etl-frontend/
├── src/
│   ├── lib.rs          # Core WASM logic — XLSX builder, ETL, XML generation
│   └── main.rs         # (binary entry point, unused in WASM build)
├── pkg/                # wasm-pack output (generated, do not edit)
│   ├── wasm_excel_conso.js
│   ├── wasm_excel_conso_bg.wasm
│   └── package.json
├── index.html          # Browser UI
├── main.js             # JS glue — WASM init, file picker, timing
├── convert.ts          # (reserved for future TypeScript integration)
├── Cargo.toml          # Rust dependencies
└── README.md
```

---

## Prerequisites

### 1. Rust toolchain

```bash
# Install rustup (if not already installed)
curl --proto '=https' --tlsv1.2 -sSf https://sh.rustup.rs | sh

# Add the WASM compilation target
rustup target add wasm32-unknown-unknown
```

### 2. wasm-pack

```bash
cargo install wasm-pack
```

### 3. A local static file server (for ES module support in browser)

```bash
# Option A — Python (usually pre-installed)
pip install --upgrade pip   # optional

# Option B — Node.js http-server
npm install -g http-server

# Option C — VS Code Live Server extension
# Install "Live Server" from the VS Code Extensions marketplace
```

---

## Build

### Development build (faster compilation, larger WASM)

```bash
wasm-pack build --target web --dev
```

### Release build (optimised WASM, recommended for production)

```bash
wasm-pack build --target web --release
```

Both commands output to the `pkg/` directory and are referenced directly by `main.js`.

---

## Run

After building, serve the project root with a local HTTP server (required because ES modules cannot be loaded via `file://`):

```bash
# Python 3
python -m http.server 8080

# OR Node.js http-server
http-server . -p 8080 --cors
```

Then open your browser and navigate to:

```
http://localhost:8080
```

---

## Usage

1. Open `http://localhost:8080` in a Chromium-based browser (Chrome / Edge recommended — required for File System Access API).
2. Click **Choose File** and select a TDS/TCS `.txt` return file (TRACES/NSDL `^`-delimited format).
3. Click **Generate Excel**.
4. A **Save File** dialog will appear. Choose the destination and filename.
5. The `.xlsx` file will be written directly to your disk. Processing time is displayed in the console.

---

## Input File Format

The tool expects TRACES/NSDL-style TDS return text files where:

- Each line represents one record.
- Fields are separated by `^` (caret).
- The **second field** (`parts[1]`) is the record type: `FH`, `BH`, `CD`, or `DD`.

Example line:

```
1^FH^TDS^R^26032026^1^D^XXXXXXXXXX^1^500^26032026^...
```

---

## Output Format

A valid `.xlsx` workbook conforming to OOXML (ISO/IEC 29500) with:

- 4 worksheets named `FH`, `BH`, `CD`, `DD`
- Row 1 on each sheet contains column headers (bold, bordered)
- All data rows with thin cell borders
- Auto-sized column widths (clamped between 8–60 characters)
- Shared String Table for efficient file size
- Deflate compression on all ZIP entries

---

## Browser Compatibility

| Browser    | Support                                                                 |
| ---------- | ----------------------------------------------------------------------- |
| Chrome 86+ | ✅ Full                                                                 |
| Edge 86+   | ✅ Full                                                                 |
| Firefox    | ⚠️ File System Access API not supported (file download fallback needed) |
| Safari     | ⚠️ Partial (File System Access API limited)                             |

---

## Development Notes

- **Do not edit `pkg/`** — it is regenerated on every `wasm-pack build`.
- The Rust code intentionally avoids `wasm-opt` in release profile (`wasm-opt = false` in `Cargo.toml`) to simplify the build pipeline. Re-enable for maximum WASM binary compression.
- All XML is hand-constructed (no external XML library) for minimal WASM binary footprint.
- The SST (`sharedStrings.xml`) is deduplicated using a `HashMap<String, usize>`, which significantly reduces file size for repetitive TDS data.

---

## License

MIT

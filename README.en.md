# using-mathtype: Compile LaTeX into Editable Native MathType Equations

[![CI](https://github.com/AcaiHi/using-mathtype/actions/workflows/ci.yml/badge.svg)](https://github.com/AcaiHi/using-mathtype/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/AcaiHi/using-mathtype)](https://github.com/AcaiHi/using-mathtype/releases)
[![Go](https://img.shields.io/badge/Go-1.24-00ADD8?logo=go&logoColor=white)](src/go.mod)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

[繁體中文](README.md) | **English**

Moving dozens of LaTeX equations into Word or PowerPoint for theses, technical reports, or slide decks is notoriously painful. Word's built-in OMML equations often violate advisor or publisher requirements for **MathType**; raster images cannot be edited later; and MathType's own TeX input mangles **CJK text (`\text{...}`)** into Mojibake while treating **`\begin{aligned}`** as literal plain text.

`using-mathtype` combines a **zero-dependency Go core CLI (`mathtype-cli`)** with an **Agent Skill** focused on one job: **batch-compiling LaTeX or MathML into genuine, double-click-editable MathType OLE objects (`Equation.DSMT4`)** inside a clean `.docx` or `.doc` equation library (one equation per paragraph). Copy any equation from the container and paste it into Word or PowerPoint — it stays a native `Equation.DSMT4` object with exact font and point size intact.

**Contents**: [What It Can Do](#what-it-can-do) · [How It Works](#how-it-works-pure-go-mtef-v5-engine--thin-com-bridge) · [Evolution & Benchmarks](#evidence-driven-evolution--benchmarks) · [CLI Quick Reference](#cli-quick-reference) · [FAQ](#faq) · [Project Layout](#project-layout) · [Installation](#installation) · [Changelog](CHANGELOG.md)

---

## What It Can Do

| Goal | Ask your agent naturally |
|---|---|
| Batch-compile editable MathType equations | "Convert these 10 LaTeX equations into a MathType `.docx` library in Times New Roman, 12 pt." |
| Preserve CJK text without Mojibake | "This objective function has Chinese `\text{總成本}` and `\text{懲罰項}` — compile it cleanly into MathType." |
| Native multiline alignment & piecewise cases | "Turn this `\begin{aligned}` block with nested `\begin{cases}` into a real MathType aligned equation." |
| Apply journal or lab `.eqp` presets | "Use `Times+Symbol 12.eqp` as the base and export all equations in `eqs.txt` to `.doc`." |
| Diagnose MathType / Word COM failures | "MathType keeps returning `MTAPIConnect -6` — inspect the environment for zombie processes." |
| Validate syntax offline on Linux / macOS | "Check the multiline syntax in `eqs.txt` offline and update `base.eqp` to Cambria Math 11 pt." |

No need to memorize flags or SDK calls. Hand your formulas to your agent and it runs pure-Go syntax preflight, environment diagnostics, and native `Equation.DSMT4` compilation automatically.

---

## How It Works (Pure-Go MTEF v5 Engine + Thin COM Bridge)

MathType 7's native TeX parser has two long-standing blind spots:
1. **No non-ASCII support**: Chinese and other non-ASCII runs inside TeX input are split into corrupted single-byte Latin characters.
2. **Broken multiline environments**: `\begin{aligned}` renders as plain text, while `\begin{align}` produces a wide-gapped multi-column matrix instead of an aligned pile.

`using-mathtype` solves both cleanly with a two-layer architecture — a **zero-dependency Go core (~2.5 MB static binary)** paired with a **minimal Windows COM bridge**:

![using-mathtype Compilation and MTEF v5 Patching Workflow](docs/diagrams/architecture-en.png)

> Architecture workflow compiled from declarative YAML using the native Go diagram tool `actflow v1.1.0` ([pure-vector SVG](docs/diagrams/architecture-en.svg) · [YAML definition](docs/diagrams/architecture-en.yaml)).

### Architecture & Tradeoffs

- **Pure-Go core handles all deterministic logic**: Rewrites 7 multiline environments (`aligned`, `align`, `align*`, `split`, `gathered`, `gather`, `gather*`, preserving nested `\begin{cases}`), parses and patches MTEF v5 binary streams with full bounds checking (converting single-column `MATRIX` to native `PILE`, injecting `0xEF00` alignment marks, and stripping cached `TeX Input Language` comments), edits `.eqp` preferences (overriding Latin styles and `Full` size while leaving Greek, Symbol, and `TextFE` untouched), and runs native Win32 `doctor` probes (Toolhelp32, `EnumWindows`, `RegOpenKeyEx`, and direct `MT6.dll` `MTAPIConnect`).
- **Why keep a minimal Windows COM bridge**: `MT6.dll` requires a raw `IUnknown*` pointer extracted from a live Word `InlineShapes.AddOLEObject("Equation.DSMT4")` instance after `DoVerb(2)`. Retaining the battle-tested 64-bit `comtypes` bridge (`scripts/tex_to_mathtype.py`) guarantees 100% OLE pointer stability while allowing `mathtype-cli` to cross-compile cleanly across Linux, macOS, and Windows with zero CGO and run all offline subcommands everywhere.

---

## Evidence-Driven Evolution & Benchmarks

Every reliability guard in `using-mathtype` comes from real Windows production failures:

- **Eliminated misleading `MTAPIConnect -6` advice (v0.2.0)**: Headless leftover `MathType.exe` / `mathtypelib*` processes cause `MTAPIConnect` to return `-6`. `doctor` uses Win32 `EnumWindows` to list exact headless PIDs and remediation commands (explicitly excluding `mathtype-cli.exe` itself and never blindly killing visible user windows).
- **Guarded 64-bit Word background `SaveAs2 -2146824090` (v0.2.0)**: Probes `C:\Windows\System32\config\systemprofile\Desktop` while gracefully distinguishing missing directories from non-admin `PermissionError`.
- **Zero leaked `WINWORD.EXE` processes (v0.1.0 / v0.2.0)**: Tracks differential PIDs before and after launching Word and reclaims only newly spawned instances in `finally`.

### Automated Tests & Real Micro-Benchmarks (Go 1.24.1, Intel Core i7-14700F, windows/amd64)

- **Cross-platform race tests**: `go test -race -count=1 ./...` passes on both Ubuntu and Windows CI with **78.4% total statement coverage** (`internal/prefs` **100.0%**, `internal/latex` **95.6%**, `internal/mtef` **79.1%**, `internal/env` **69.0%**, `main` **67.6%**).
- **Live Windows E2E verification**: `mathtype-cli build` compiled 4 diverse formulas (ASCII `E=mc^2`, CJK `\text{總成本}`, `aligned` with nested `cases` + CJK, and `gather`) with **4/4 succeeded**, 4 verified `word/embeddings/oleObject*.bin` entries in the `.docx`, and zero leaked `WINWORD.EXE` processes.

| Benchmark | Time (ns/op) | Throughput (MB/s) | Allocations |
|---|---:|---:|---:|
| `BenchmarkEditPrefs` (`.eqp` font & size override) | 568.5 ns | 459.1 MB/s | 424 B / 7 allocs |
| `BenchmarkPatchMTEFPiles` (12-row MTEF v5 binary patch) | 3,910 ns | 170.9 MB/s | 10,112 B / 44 allocs |
| `BenchmarkRewritePileEnvs` (nested `cases` + CJK) | 4,958 ns | 58.3 MB/s | 1,896 B / 17 allocs |
| `BenchmarkConvertMTextSpaces` (MathML spaces to `mspace`) | 2,848 ns | 52.3 MB/s | 2,366 B / 30 allocs |

---

## CLI Quick Reference

### 1. Environment Diagnostics (Pure Go on Windows)

```powershell
# Inspect MathType path, MT6.dll, Registry, systemprofile\Desktop, headless zombies, and MTAPIConnect
mathtype-cli doctor

# Also build a live CJK test equation and verify ProgID == Equation.DSMT4
mathtype-cli doctor --full

# Emit structured JSON diagnostics
mathtype-cli doctor --json
```

### 2. Build a MathType Equation Library (Windows 64-bit)

```powershell
# Compile inline LaTeX (no $ delimiters) with custom Latin font and size
mathtype-cli build out.docx 'E = mc^2' '\frac{a}{b} + \text{總成本}' --font 'Times New Roman' --size 12

# Batch-compile from a UTF-8 file (blank lines and # comments skipped) using a base .eqp preset
mathtype-cli build out.doc --file eqs.txt --prefs 'C:\Program Files (x86)\MathType\Preferences\Times+Symbol 12.eqp'
```

### 3. Cross-Platform Offline Engine (Linux / macOS / Windows — No Word Required)

```bash
# Rewrite and validate 7 multiline environments with sentinel map
mathtype-cli rewrite '\begin{aligned} x &= 1 \\ y &= 2 \end{aligned}' --json

# Patch an MTEF v5 binary stream offline (1-col MATRIX -> native PILE + 0xEF00)
mathtype-cli patch-mtef --in raw.mtef --out patched.mtef --sentinel 0x2663:align

# Edit a MathType .eqp preferences file offline
mathtype-cli prefs --in base.eqp --out custom.eqp --font 'Cambria Math' --size 11

# Print version
mathtype-cli --version
```

---

## FAQ

**Why output a separate equation library instead of inserting directly into an existing Word/PowerPoint slide?**
Document layout and target hosts vary widely. Decoupling equation compilation from document placement keeps the compiler small, deterministic, and reusable both for manual copy-paste and downstream thesis pipelines.

**Why can't MathType objects be saved as standalone files and inserted via "Insert -> Object -> Create from File"?**
Even if you extract `word/embeddings/oleObject*.bin` from a `.docx`, Word fails with "server application not found" when inserting from file because MathType's COM server does not implement file-based object creation. A `.docx` / `.doc` container is required.

**What if MathType is installed in a non-default directory?**
Set the `MATHTYPE_DIR` environment variable (for example, `C:\Tools\MathType`). Otherwise `mathtype-cli` automatically checks Windows Registry keys and common `Program Files` paths.

**Why did my formula with Chinese characters fail?**
All non-ASCII characters in LaTeX input must be placed inside `\text{...}` (e.g., `\text{總成本} = c_1 + c_2`), or supplied directly as MathML (`<mml:math>...</mml:math>`).

---

## Project Layout

```text
using-mathtype/
├── SKILL.md                       Agent Skill instructions (pruned with Progressive Disclosure)
├── README.md / README.en.md       Symmetric Traditional Chinese & English documentation
├── CHANGELOG.md                   Release history, field bug fixes, and Python -> Go tradeoffs
├── LICENSE                        MIT License
├── docs/
│   └── diagrams/                  Bilingual actflow v1.1.0 architecture diagrams (yaml / svg / 2x png)
├── reference/
│   └── sdk-notes.md               MT6.dll API, OLE pointer notes, and MTEF v5 binary internals
├── scripts/
│   ├── tex_to_mathtype.py         Minimal stable Windows MT6.dll + Word COM bridge
│   └── check_env.py               Standalone Python environment check & --full verifier
├── evals/
│   ├── evals.json                 Skill positive & negative trigger scenarios
│   └── eval-record.json           Verified test, benchmark, and live Windows E2E evidence
└── src/                           Zero-dependency Go 1.24 core
    ├── go.mod
    ├── main.go                    CLI entry point (build / doctor / rewrite / patch-mtef / prefs)
    ├── main_test.go               Offline CLI integration tests
    ├── bench_test.go              Reproducible Go micro-benchmarks
    └── internal/
        ├── latex/                 7-env multiline rewriter, CJK placeholders, MathML spaces
        ├── mtef/                  Bounds-checked MTEF v5 binary stream parser & PILE patcher
        ├── prefs/                 .eqp font/size editor & summary parser
        ├── env/                   Pure-Go Win32 doctor, zombie detection, MT6.dll probe
        └── bridge/                Windows COM bridge dispatcher
```

---

## Installation

### Prerequisites
- **Offline syntax preflight, MTEF v5 patching, `.eqp` editing**: Windows, macOS, or Linux — zero runtime dependencies.
- **Building Word `Equation.DSMT4` libraries**: 64-bit Windows 10/11, Microsoft Word desktop, MathType 7 (`System\64\MT6.dll`), 64-bit Python 3.10+, and `pip install comtypes`.

### Option 1: Prebuilt Binaries from GitHub Releases into `PATH` (No Go Required)

1. Download the matching binary from [GitHub Releases](https://github.com/AcaiHi/using-mathtype/releases), rename it to `mathtype-cli` (`mathtype-cli.exe` on Windows), and place it in any directory on your `PATH` (for example `%USERPROFILE%\bin` or `~/.local/bin`). The single binary embeds the minimal Windows COM bridge scripts via `//go:embed` so it works standalone anywhere on `PATH` (while still supporting `--bridge-script` / `MATHTYPE_BRIDGE_DIR` overrides).
2. To also install as an Agent Skill, clone this repository into your Agent skills directory.
3. Run diagnostics on Windows to verify readiness:
   ```powershell
   mathtype-cli doctor
   ```

### Option 2: Build from Source into `PATH` (Go 1.24+)

```bash
git clone https://github.com/AcaiHi/using-mathtype.git
cd using-mathtype/src
# Install into GOPATH/bin (ensure $(go env GOPATH)/bin is on your PATH)
go build -ldflags "-s -w -X main.version=v1.0.1" -o "$(go env GOPATH)/bin/mathtype-cli" .   # append .exe on Windows

# Optional: run full offline race tests and benchmarks
go test -race -v ./...
go test -run=^$ -bench=. -benchmem .
```

## License

Released under the [MIT License](LICENSE).

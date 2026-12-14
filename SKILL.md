---
name: using-mathtype
description: >-
  把 LaTeX（或 MathML）轉成真正的 MathType 方程式物件（Equation.DSMT4，不是圖片也不是 Office 內建 OMML 公式，雙擊可回 MathType 編輯），支援中文 \text{...} 無亂碼與七種多行對齊環境（aligned/align/align*/split/gathered/gather/gather*）原生 MTEF v5 修補，可指定字型與字級，輸出成只裝公式的 .docx 或 .doc 公式庫，並附純 Go 環境與僵屍程序診斷（mathtype-cli doctor）。只能在裝了 MathType 7 與 Word 的 64 位元 Windows 上產生 Word 公式庫（離線語法改寫與 MTEF v5 修補支援跨平台）。當使用者說「公式用 MathType」「LaTeX 轉 MathType」「要能用 MathType 改的公式」「批次產生 MathType 公式」「MathType 字型字級」「檢查 MathType 環境」「MTAPIConnect -6」時使用。邊界：只負責產生公式庫物件，不負責決定放進既有文件的哪個位置，也不負責 Visio 向量圖轉換、整本碩士論文排版組裝或僅需 Office 內建 OMML 公式的情境。
---

# Using MathType（`mathtype-cli`）

只做一件事：**把 LaTeX 或 MathML 編譯成真正可雙擊編輯的 MathType OLE 物件（`Equation.DSMT4`）**，裝在一份 `.docx` 或 `.doc` 公式庫容器裡（一條公式一段），使用者開啟後複製貼上至 Word、PowerPoint 等任何 Office 文件即可維持原字型、原字級與可編輯性。

## 執行前提

以下指令假設 `mathtype-cli` 已安裝於 `PATH`；未安裝請見 [README.md](README.md)（單一執行檔已內嵌最小 Windows COM 橋接腳本，放於任意 `PATH` 目錄即可獨立運作；在 WSL 產生 Word 容器請呼叫 Windows 宿主端 `mathtype-cli.exe` 並使用 Windows 磁碟路徑；macOS / Linux 可執行離線子命令 `rewrite`、`patch-mtef`、`prefs`）。

## 常用指令（直接執行，不用讀原始碼）

### 1. 環境與僵屍程序診斷（第一次使用或出錯時先跑）

```powershell
mathtype-cli doctor            # 純 Go 檢查安裝路徑、MT6.dll、登錄檔、systemprofile\Desktop、無主視窗僵屍程序與 MTAPIConnect
mathtype-cli doctor --full     # 另外實際產生一條含中文公式並讀回驗證 ProgID == Equation.DSMT4（自動回收新增 WINWORD）
mathtype-cli doctor --json     # 輸出結構化 JSON 診斷結果
```

> 若遇到 `MTAPIConnect` 代碼 `-6`，**切勿靜默降級為 Office 內建 OMML 公式**。先執行 `doctor` 檢查是否殘留無主視窗 `MathType.exe` / `mathtypelib*` 程序，並回報具體 PID 與清理指令給使用者。

### 2. 產生 MathType 公式庫

```powershell
mathtype-cli build out.docx 'E = mc^2' '\frac{a}{b} + \text{總成本}' --font 'Times New Roman' --size 12
mathtype-cli build out.docx --file eqs.txt --prefs 'C:\Program Files (x86)\MathType\Preferences\Times+Symbol 12.eqp'
```

- LaTeX **不要加 `$`**；在 Shell 裡以單引號包住，避免反斜線被轉譯。
- 條數多時使用 `--file eqs.txt`（UTF-8，支援 BOM，每行一條，自動略過空行與 `#` 註解）。
- 以 `<` 開頭的條目會自動視為 MathML 輸入。
- 執行前會先由純 Go 引擎完成多行語法預檢；每條印出寬、高與基線距底（pt）；若有單條失敗會在文件留下 `[第 N 條失敗] 原式` 並回傳結束碼 `1`。
- 過程中 Word 不顯示且結束時以差分 PID 自動回收本次新開的 `WINWORD.EXE`；`MathType.exe` 留在背景屬正常現象。

### 3. 跨平台離線引擎（免 Word / MathType）

```powershell
mathtype-cli rewrite '\begin{aligned} x &= 1 \\ y &= 2 \end{aligned}' --json
mathtype-cli patch-mtef --in raw.mtef --out patched.mtef --sentinel 0x2663:align
mathtype-cli prefs --in base.eqp --out custom.eqp --font 'Cambria Math' --size 11
mathtype-cli --version
```

## 字型、字級與環境路徑規則

- **自動偵測安裝路徑**：依序檢查 `MATHTYPE_DIR` 環境變數 → Windows 登錄檔 → 常見安裝路徑（`C:\Program Files (x86)\MathType`、`C:\Program Files\MathType`）。
- **預設偏好**：未指定 `--prefs` 時沿用使用者在 MathType 內的「新方程式預設值」（例如 Times New Roman 或 Arial、12 pt）。
- **`--prefs <檔.eqp>`**：以指定偏好檔為底，例如 MathType 內附的 `Times+Symbol 12.eqp`、`Euclid 12.eqp`、`TeX Look.eqp`。
- **`--font` / `--size`**：覆蓋西文字型（`Text`、`Function`、`Number`、`User2`，自動套用斜體 `Variable` 與粗體 `Vector`）與 `Full` 字級（上下標自動等比縮放）；希臘字母、符號與中文字型（`TextFE`）不受影響。
- **請透過 `--size` 控制大小**：切勿產生後在 Office 手動拉大物件，那只會縮放預覽圖而不會改變公式內部字級。

## 中文與多行對齊環境規範

- **中文必放 `\text{...}`**：MathType 原生 TeX 不吃非 ASCII 字元，工具會自動透過佔位符轉 MathML 再還原（並將 `<mml:mtext>` 內空白轉 `<mml:mspace>` 避開缺字方塊）。若中文寫在數學模式（如 `速度 = v`）會失敗並提示此規則；直接輸入 MathML 則無此限制。
- **原生支援 7 種多行環境**：`\begin{aligned}`、`\begin{align}`、`\begin{align*}`、`\begin{split}`、`\begin{gathered}`、`\begin{gather}`、`\begin{gather*}`，相容中文 `\text{...}` 與巢狀 `\begin{cases}`，由 MTEF v5 修補引擎轉成原生 `PILE` 與 `0xEF00` 對齊標記。
- **對齊限制**：對齊環境每列最多一個頂層 `&`；`gathered`/`gather`/`gather*` 不支援頂層 `&`。多欄矩陣請直接使用 `\begin{array}`。

## 漸進式參考

- 需查詢 `MT6.dll` API 呼叫順序、MTEF v5 二進位流結構、COM 指標細節或已知底層限制時，請參閱 [reference/sdk-notes.md](reference/sdk-notes.md)。

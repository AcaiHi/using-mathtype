# using-mathtype：把 LaTeX 編譯成真正可雙擊編輯的 MathType 公式物件

[![CI](https://github.com/AcaiHi/using-mathtype/actions/workflows/ci.yml/badge.svg)](https://github.com/AcaiHi/using-mathtype/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/AcaiHi/using-mathtype)](https://github.com/AcaiHi/using-mathtype/releases)
[![Go](https://img.shields.io/badge/Go-1.24-00ADD8?logo=go&logoColor=white)](src/go.mod)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

**繁體中文** | [English](README.en.md)

寫理工論文、結案報告或投影片時，最煩人的事之一就是把一堆 LaTeX 公式搬進 Word 或 PowerPoint。直接貼進 Office 內建公式（OMML）常跟指導教授或期刊規定的 **MathType** 格式不合；轉成圖片貼上去又不能雙擊修改；就算打開 MathType 自己的 TeX 輸入，只要公式裡出現**中文 `\text{...}`** 就會變亂碼，寫 **`\begin{aligned}`** 還會直接被當成純文字印出來。

這個專案是一個**純 Go 核心引擎（`mathtype-cli`）**搭配 **Agent Skill**，只專注把一件事做到極致：**把 LaTeX 或 MathML 批次編譯成真正的 MathType OLE 物件（`Equation.DSMT4`）**，裝在一份只放公式的 `.docx` / `.doc` 公式庫容器裡（一條公式一段）。打開文件複製公式，貼到 Word 或 PowerPoint 後依然是原汁原味的 MathType 物件，雙擊就能回 MathType 編輯，字型與字級完全不跑版。

**目錄**：[它能幫你做什麼](#它能幫你做什麼) · [它怎麼運作](#它怎麼運作純-go-mtef-v5-核心--最小-com-橋接) · [實戰演化與實測數據](#實戰演化與實測數據) · [CLI 快速參考](#cli-快速參考) · [常見問題](#常見問題) · [檔案結構](#檔案結構) · [安裝](#安裝) · [版本演進](CHANGELOG.md)

---

## 它能幫你做什麼

| 你想做的事 | 直接這樣跟 Agent 說 |
|---|---|
| 批次產生可編輯 MathType 公式 | 「幫我把這 10 條 LaTeX 轉成 MathType 公式庫，字型 Times New Roman、12 pt」 |
| 含中文的數學模型不亂碼 | 「這條目標函式有中文 `\text{總成本}` 跟 `\text{懲罰項}`，幫我用 MathType 產出來」 |
| 多行對齊與分段函式 | 「這組 `\begin{aligned}` 裡面包了 `\begin{cases}`，幫我做成 MathType 原生對齊公式」 |
| 套用期刊或學校 `.eqp` 偏好檔 | 「用 `Times+Symbol 12.eqp` 當底，把這批公式全部轉成 `.doc` 公式庫」 |
| 排查 MathType / Word COM 卡死 | 「剛才轉公式一直出現 `MTAPIConnect -6`，幫我檢查 MathType 環境哪裡有僵屍程序」 |
| 在 Linux / macOS 預先驗證語法 | 「幫我先離線檢查這份 `eqs.txt` 裡的多行對齊語法，並測試改寫 `.eqp` 字型」 |

你不用記參數或底層 API。把公式直接丟給 Agent，它會先跑純 Go 語法預檢與環境檢查，再自動產出裝滿 `Equation.DSMT4` 物件的公式庫文件。

---

## 它怎麼運作（純 Go MTEF v5 核心 + 最小 COM 橋接）

MathType 7 的 TeX 引擎有兩個華文理工圈最常踩的硬傷：
1. **不吃非 ASCII 字元**：中文送進 TeX 輸入會被拆成多位元組西文亂碼。
2. **不支援 `\begin{aligned}` 等多行環境**：`\begin{aligned}` 會變純文字，`\begin{align}` 則會變成欄距過寬的多欄矩陣。

本工具把流程拆成「**零依賴純 Go 核心（約 2.5 MB 單檔）**」與「**Windows 最小穩定 COM 橋接**」兩層：

![using-mathtype 公式編譯與 MTEF v5 修補工作流程](docs/diagrams/architecture-zh.png)

> 本架構流程圖由原生 Go 繪圖工具 `actflow v1.1.0` 自宣告式 YAML 編譯產生（[查看純向量 SVG](docs/diagrams/architecture-zh.svg) · [YAML 流程定義](docs/diagrams/architecture-zh.yaml)）。

### 核心設計與取捨

- **純 Go 引擎負責所有確定性運算**：7 種多行環境改寫（`aligned`、`align`、`align*`、`split`、`gathered`、`gather`、`gather*`，相容巢狀 `\begin{cases}`）、全邊界檢查的 MTEF v5 二進位流修補（把單欄 `MATRIX` 改寫成原生 `PILE`，注入 `0xEF00` 對齊標記並清除快取 `TeX Input Language` 註解）、`.eqp` 偏好檔編輯（只覆寫西文字型與 `Full` 字級，不動希臘字母、符號與中文字型 `TextFE`），以及純 Go Win32 `doctor`（直接呼叫 Toolhelp32、`EnumWindows`、`RegOpenKeyEx` 與 `MT6.dll`）。
- **為什麼保留最小 Windows COM 橋接層**：`MT6.dll` 的 `MTSetEqnFromLangStr` / `MTSetEqnFromLangBytes` 需要從 Word `InlineShapes.AddOLEObject("Equation.DSMT4")` 經 `DoVerb(2)` 取得底層 `IUnknown*` 原始指標。保留極薄且已實戰驗證的 64-bit `comtypes` 橋接腳本（`scripts/tex_to_mathtype.py`），既能維持 100% OLE 指標相容性，又讓 `mathtype-cli` 在 Linux / macOS / Windows 四平台零 CGO 輕鬆交叉編譯，並在非 Windows 環境直接提供離線語法驗證與 MTEF 修補能力。

---

## 實戰演化與實測數據

工具一路從實戰論文排版的踩坑現場長出來：

- **根治 `MTAPIConnect -6` 誤導診斷（v0.2.0）**：實戰中常遇到背景殘留無主視窗的 `MathType.exe` / `mathtypelib*` 導致連線回傳 `-6`。`doctor` 直接透過 Win32 `EnumWindows` 找出無可見視窗程序並列出精確 PID 與 `taskkill` 指令（同時排除 `mathtype-cli.exe` 自身，且絕不自動強殺使用者正在編輯的可見視窗）。
- **預防 64-bit Word 背景 `SaveAs2 -2146824090`（v0.2.0）**：自動檢查 `C:\Windows\System32\config\systemprofile\Desktop`，並優雅區分「缺少目錄」與「非系統管理員 `PermissionError`」，不誤報假失敗。
- **零殘留 `WINWORD.EXE`（v0.1.0 / v0.2.0）**：建立 Word 前後比對 PID 差集，於 `finally` 僅清理本次新開且未正常退出的程序。

### 自動化測試與真實微基準測試（Go 1.24.1，Intel Core i7-14700F，windows/amd64）

- **跨平台單元測試與競態檢測**：`go test -race -count=1 ./...` 於 Ubuntu 與 Windows CI 全綠通過，總語句覆蓋率 **78.4%**（`internal/prefs` **100.0%**、`internal/latex` **95.6%**、`internal/mtef` **79.1%**、`internal/env` **69.0%**、`main` **67.6%**）。
- **Windows 實機端對端驗證**：以 `mathtype-cli build` 同步編譯 4 條代表公式（純 ASCII `E=mc^2`、中文 `\text{總成本}`、`aligned` 巢狀 `cases` + 中文、`gather`），**4/4 條全數通過**，解開輸出 `.docx` 驗證內含 4 份原生 `word/embeddings/oleObject*.bin` 且無殘留 `WINWORD.EXE`。

| Benchmark 項目 | 單次耗時（ns/op） | 吞吐量（MB/s） | 記憶體配置 |
|---|---:|---:|---:|
| `BenchmarkEditPrefs`（`.eqp` 字型與字級覆寫） | 568.5 ns | 459.1 MB/s | 424 B / 7 allocs |
| `BenchmarkPatchMTEFPiles`（12 列 MTEF v5 二進位修補） | 3,910 ns | 170.9 MB/s | 10,112 B / 44 allocs |
| `BenchmarkRewritePileEnvs`（含巢狀 `cases` 與中文改寫） | 4,958 ns | 58.3 MB/s | 1,896 B / 17 allocs |
| `BenchmarkConvertMTextSpaces`（MathML 空白轉 `mspace`） | 2,848 ns | 52.3 MB/s | 2,366 B / 30 allocs |

---

## CLI 快速參考

### 1. 環境診斷（純 Go，Windows 實機秒級檢查）

```powershell
# 檢查安裝路徑、MT6.dll、登錄檔、systemprofile\Desktop、無主視窗僵屍程序與 MTAPIConnect
mathtype-cli doctor

# 另外實際建立一條含中文公式並驗證 ProgID == Equation.DSMT4
mathtype-cli doctor --full

# 以 JSON 輸出診斷報告（適合自動化腳本解析）
mathtype-cli doctor --json
```

### 2. 產生 MathType 公式庫（Windows 64-bit）

```powershell
# 直接傳入多條 LaTeX（不加 $）並指定西文字型與字級
mathtype-cli build out.docx 'E = mc^2' '\frac{a}{b} + \text{總成本}' --font 'Times New Roman' --size 12

# 從 UTF-8 檔案批次編譯（自動忽略空行與 # 註解），並以 .eqp 偏好檔為底
mathtype-cli build out.doc --file eqs.txt --prefs 'C:\Program Files (x86)\MathType\Preferences\Times+Symbol 12.eqp'
```

### 3. 跨平台離線引擎（Linux / macOS / Windows 皆可免 Word 執行）

```bash
# 驗證與預覽 7 種多行對齊環境改寫結果與哨兵配置
mathtype-cli rewrite '\begin{aligned} x &= 1 \\ y &= 2 \end{aligned}' --json

# 離線修補 MTEF v5 二進位流（單欄 MATRIX -> 原生 PILE + 0xEF00）
mathtype-cli patch-mtef --in raw.mtef --out patched.mtef --sentinel 0x2663:align

# 離線覆寫 .eqp 偏好設定檔西文字型與字級
mathtype-cli prefs --in base.eqp --out custom.eqp --font 'Cambria Math' --size 11

# 查看版本
mathtype-cli --version
```

---

## 常見問題

**為什麼不直接把公式插進我現有的 Word 或 PowerPoint 指定段落？**
文件排版位置與宿主軟體千變萬化，強行耦合「產生物件」與「文件排版」會讓工具既脆弱又難維護。本工具堅持單一職責：產出乾淨的公式庫容器，讓你直接複製貼上（或交給下游論文編譯器抽取 OLE 物件）。

**為什麼不能把 MathType 物件存成獨立檔案再用 Word「由檔案建立」插入？**
即使把 `.docx` 裡的 `word/embeddings/oleObject*.bin` 拆出來，Word 透過「插入 → 物件 → 由檔案建立」放回時仍會報「找不到伺服應用程式」，因為 MathType COM 伺服端不支援從獨立檔案建立。必須以 `.docx` / `.doc` 為容器。

**MathType 安裝在非預設資料夾怎麼辦？**
設定環境變數 `MATHTYPE_DIR`（例如 `C:\Tools\MathType`），`mathtype-cli` 與橋接腳本會優先採用，否則依序自動探測 Windows 登錄檔與常見 `Program Files` 路徑。

**公式裡有中文一直失敗？**
請確認中文全部包在 `\text{...}` 內（例如 `\text{總成本} = c_1 + c_2`），不要把中文裸露在數學模式中；或改以 `<mml:math>...</mml:math>` MathML 直接輸入。

---

## 檔案結構

```text
using-mathtype/
├── SKILL.md                       Agent Skill 主指引（已漸進式揭露瘦身）
├── README.md / README.en.md       對稱中英文說明文件
├── CHANGELOG.md                   版本演進、踩坑記錄與 Python -> Go 架構取捨
├── LICENSE                        MIT 授權條款
├── docs/
│   └── diagrams/                  actflow v1.1.0 編譯之中英文架構圖（yaml / svg / 2x png）
├── reference/
│   └── sdk-notes.md               MT6.dll API、COM 指標與 MTEF v5 底層參考
├── scripts/
│   ├── tex_to_mathtype.py         最小穩定 Windows MT6.dll + Word COM 橋接層
│   └── check_env.py               獨立 Python 環境與 --full 驗證腳本
├── evals/
│   ├── evals.json                 Skill 觸發與負向邊界測項
│   └── eval-record.json           真實測試、基準測試與 Windows 端對端驗證紀錄
└── src/                           零外部依賴 Go 1.24 核心原始碼
    ├── go.mod
    ├── main.go                    CLI 入口（build / doctor / rewrite / patch-mtef / prefs）
    ├── main_test.go               CLI 離線端對端測試
    ├── bench_test.go              真實 Go 微基準測試
    └── internal/
        ├── latex/                 7 種多行對齊改寫、中文佔位與 MathML 空白處理
        ├── mtef/                  全邊界檢查 MTEF v5 二進位流解析與 PILE 修補引擎
        ├── prefs/                 .eqp 偏好檔字型與字級編輯器
        ├── env/                   純 Go Win32 環境檢查、僵屍程序偵測與 MT6.dll 探測
        └── bridge/                Windows 最小 COM 橋接呼叫層
```

---

## 安裝

### 前置需求
- **離線語法預檢、MTEF v5 修補、`.eqp` 編輯**：支援 Windows / macOS / Linux，零執行期依賴。
- **產生 Word `Equation.DSMT4` 公式庫**：需 64 位元 Windows 10/11、Microsoft Word 桌面版、MathType 7（含 `System\64\MT6.dll`）、64 位元 Python 3.10+ 與 `pip install comtypes`。

### 方式一：從 GitHub Releases 下載預編譯執行檔並放入 `PATH`（免安裝 Go）

1. 前往 [GitHub Releases](https://github.com/AcaiHi/using-mathtype/releases) 下載對應平台的執行檔，重新命名為 `mathtype-cli`（Windows 為 `mathtype-cli.exe`），放至任一已加入 `PATH` 的目錄（例如 `%USERPROFILE%\bin` 或 `~/.local/bin`）。執行檔已透過 `//go:embed` 內嵌最小 Windows COM 橋接腳本，單檔即可獨立運作（亦支援 `--bridge-script` / `MATHTYPE_BRIDGE_DIR` 外部覆寫）。
2. 如需同時作為 Agent Skill 使用，將本專案 clone 至你的 Agent 技能目錄即可。
3. 在 Windows 執行一次環境檢查確認就緒：
   ```powershell
   mathtype-cli doctor
   ```

### 方式二：從原始碼自行編譯並安裝到 `PATH`（需 Go 1.24+）

```bash
git clone https://github.com/AcaiHi/using-mathtype.git
cd using-mathtype/src
# 安裝至 GOPATH/bin（確認 $(go env GOPATH)/bin 已加入 PATH）
go build -ldflags "-s -w -X main.version=v1.0.1" -o "$(go env GOPATH)/bin/mathtype-cli" .   # Windows 請加上 .exe 副檔名

# 選用：執行完整離線回歸測試與微基準測試
go test -race -v ./...
go test -run=^$ -bench=. -benchmem .
```

## 授權

本專案採用 [MIT License](LICENSE) 釋出。

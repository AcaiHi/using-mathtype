# Changelog

本檔案記錄 `using-mathtype` 從早期 Python 腳本演進為「純 Go 核心引擎（`mathtype-cli`）+ 最小穩定 Windows COM 橋接層」的完整歷史、現場踩坑修正與關鍵架構取捨。

---

## [1.0.1] - 2026-12-14

### Added
- **單一執行檔 `//go:embed` 內嵌 COM 橋接層（#9）**：透過 `//go:embed assets/*.py` 將本技能的最小 Windows COM 橋接腳本內嵌進 `mathtype-cli`；當單一執行檔被放置於任意 `PATH` 目錄且未指定外部覆寫（`--bridge-script` / `MATHTYPE_BRIDGE_DIR` / 旁側 `scripts/`）時，自動解壓至暫存目錄執行並於結束後清理。補齊內嵌一致性、暫存解壓清理與覆寫優先序單元測試。

### Changed
- **接入共用衛生閘門（`AcaiHi/skill-ci`）**：於 `.github/workflows/ci.yml` 新增 `hygiene` job 執行 `AcaiHi/skill-ci/.github/workflows/skill-hygiene.yml@v1`（#9）。
- **跨平台可攜 `PATH` 命令契約**：改寫 `SKILL.md`、`README.md`、`README.en.md` 與 `evals/eval-record.json`，移除個人目錄與 `& $CLI` 探測樣板，全面改為直接透過 `PATH` 呼叫 `mathtype-cli` 並補齊安裝至 `PATH` 指南；負觸發邊界改以能力語意表述；測試檔改用中性範例路徑。

---

## [1.0.0] - 2026-12-11

完成 Go 核心引擎重構（`mathtype-cli`）、跨平台離線測試套件與微基準測試、中英文 `actflow v1.1.0` 架構圖、雙語文件與自動化 4 平台 Release 管線（#3、#4、#5、#6、#7、#8）。

### Python 到 Go 的重構動機與架構取捨

- **為什麼把核心重寫為 Go**：在 `v0.1.0` 至 `v0.2.0` 期間，`tex_to_mathtype.py` 超過 60% 的程式碼（400+ 行）其實是純粹的狀態機與二進位運算（7 種 LaTeX 多行環境改寫、MTEF v5 記錄解析與 `PILE`/`0xEF00` 修補、`.eqp` 偏好覆寫），加上 Windows 登錄檔／程序樹診斷。全部綁在 Python 腳本裡不僅缺乏型別與越界保護、無法在無 Word 的 Linux/macOS CI 上高速回歸驗證，還讓 `check_env` 依賴多次外部 `tasklist` 子行程呼叫。
- **為什麼保留最小 Windows COM 橋接層**：MathType 7 的 `MT6.dll` 要求傳入 Word 內嵌 `Equation.DSMT4` OLE 物件的原始 `IUnknown*` 指標（`sh.OLEFormat.Object` 經 `DoVerb(2)` 啟動後的指標）。既有 64-bit `comtypes` 橋接層已歷經大量真實論文公式實戰驗證零相容事故；因此在 `v1.0.0` 採取務實分層：
  - **純 Go 零外部依賴核心（`src/`，`~2.5 MB` 單檔）**：承擔所有離線語法預檢與改寫（`internal/latex`）、全邊界檢查的 MTEF v5 二進位流修補（`internal/mtef`）、`.eqp` 偏好編輯（`internal/prefs`）、Win32 Toolhelp32 + `EnumWindows` + 登錄檔 + 直接 `syscall.NewLazyDLL("MT6.dll")` 連線診斷（`internal/env`），以及 CLI 入口與版本注入（`-ldflags`）。
  - **最小穩定橋接層（`scripts/tex_to_mathtype.py`）**：僅負責 Windows 宿主上的 Word `AddOLEObject` + `DoVerb(2)` + `MT6.dll` 指標操作，同時確保 `mathtype-cli` 在 Linux / macOS / Windows 4 平台 100% 無 CGO 交叉編譯綠燈。

### Added
- **純 Go 核心 CLI（`mathtype-cli`）**：新增 `build`、`doctor`（別名 `check-env`）、`rewrite`、`patch-mtef`、`prefs` 與 `--version`（`-ldflags` 注入）。
- **純 Go Win32 環境診斷**：直接以 Go 標準庫 `syscall` 呼叫 Toolhelp32、`EnumWindows`、`RegOpenKeyEx` 與 `MT6.dll`（`MTAPIConnect` / `MTGetPrefsMTDefault`），無需啟動子行程即可完成僵屍程序與授權連線檢測，並明確排除 `mathtype-cli.exe` 自身避免誤報。
- **完整離線測試與真實基準測試**：覆蓋全部 6 個套件（總語句覆蓋率 **78.4%**，`prefs` 100.0%、`latex` 95.6%、`mtef` 79.1%），於 Ubuntu + Windows CI 通過 `go test -race` 與 4 平台交叉編譯驗證；新增 `src/bench_test.go`（`PatchMTEFPiles` 170.9 MB/s、`RewritePileEnvs` 58.3 MB/s、`EditPrefs` 459.1 MB/s）。
- **漸進式揭露文件與雙語門面**：將低階 SDK / COM 細節從 `SKILL.md` 抽離至 `reference/sdk-notes.md`；以 `actflow v1.1.0 --theme clean --strict-uml`（0E/0W）繪製中英文架構流程圖；新增對稱雙語 `README.md`、`README.en.md` 與 `evals/` 實測紀錄。

---

## [0.2.0] - 2026-12-11

針對真實 Windows 現場反覆出現的環境排查盲點與程序殘留問題進行加固（#1、#2）。

### Fixed
- **僵屍程序診斷解決 `MTAPIConnect -6` 誤導**：`check_env.py` 與 `tex_to_mathtype.py` 新增無可見主視窗的 `MathType.exe` / `mathtypelib*` / `WINWORD.EXE` 偵測；連線失敗時直接回報殘留 PID 與 `taskkill` 指令，不再只提示檢查授權。
- **64-bit `systemprofile\Desktop` 預檢**：檢查 `C:\Windows\System32\config\systemprofile\Desktop` 以預防背景 Word COM `SaveAs2` 報 `-2146824090`，並優雅區分「目錄不存在」與「非系統管理員 `PermissionError`」，不造成無權限帳號假失敗。
- **`check_env.py --full` 安全收尾**：補齊 `try/finally` 與 `_winword_pids()` 差分清理，異常時不再漏出新的僵屍 `WINWORD.EXE`。
- **自動偵測 MathType 安裝目錄**：依序支援 `MATHTYPE_DIR` 環境變數、Windows 登錄檔與常見 `Program Files` 路徑，不再寫死單一路徑。

---

## [0.1.0] - 2026-11-27

去敏後的公開開源歷史基線，完整收斂三個真實演進里程碑（零 `__pycache__`、含 MIT `LICENSE` 與基礎 CI/Release 流程）。

### Historical Milestones
- **2026-10-14**：確立單一職責定位為純粹的 `Equation.DSMT4` 公式庫產生器（輸入 LaTeX / MathML，輸出 `.docx` / `.doc` 容器），支援 `--font`、`--size`、`--prefs` 與中文 `\text{...}` 佔位轉 MathML 路徑。
- **2026-11-24**：在 `tex_to_mathtype.py` 導入 `_winword_pids()` 差分追蹤與獨立 `try/finally` 收尾，根治背景批次編譯殘留 `WINWORD.EXE` 鎖死 COM 問題。
- **2026-11-27**：新增 `rewrite_pile_envs()` 與完整 MTEF v5 二進位流修補器 `patch_mtef_piles()`，原生支援 `aligned`、`align`、`align*`、`split`、`gathered`、`gather`、`gather*` 七種多行對齊環境並相容中文與巢狀 `\begin{cases}`。

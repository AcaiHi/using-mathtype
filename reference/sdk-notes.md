# MathType SDK、COM 與 MTEF v5 底層參考

本文件收錄 `using-mathtype` 與 `mathtype-cli` 的底層實作細節，供二次開發、除錯或維護橋接層時查閱；日常呼叫 CLI 轉換公式不需要讀取本檔。

## 1. MathType 7 OLE / `MT6.dll` 呼叫順序

以下步驟對齊 MathType 官方 Word 外掛（`MathType Commands 2016.dotm` 內的 `SetMTTeXData` 與 `SetPrefsForNextEqn`）：

1. `MTAPIConnect(1, 30)`：`1` 代表立即啟動 MathType 伺服端，`30` 為連線逾時秒數；回傳 `0` 代表成功。若回傳 `-6`，常見原因為背景殘留無主視窗的 `MathType.exe` 或 `mathtypelib*` 程序。
2. `MTSetMTPrefs(1, prefs, -1)`：`1`（`mtprfMODE_NEXT_EQN`）代表只套用在**下一個新建的方程式物件**，不改寫使用者在 MathType 內的預設值。必須在建立 OLE 物件之前呼叫。
3. 建立空 OLE 物件：
   - **Word**：`rng.InlineShapes.AddOLEObject("Equation.DSMT4")`
   - **PowerPoint**：`slide.Shapes.AddOLEObject(x, y, -1, -1, "Equation.DSMT4")`（視窗需先切至投影片頁 `View.GotoSlide`）
4. `sh.OLEFormat.DoVerb(2)` 啟動物件後，透過 `comtypes` 取出底層 `IUnknown*` 原始指標：`ctypes.cast(getattr(obj, "_comobj", obj), c_void_p)`（`obj = sh.OLEFormat.Object`）。`pywin32` 無法直接取得可傳入 `MT6.dll` 的原始指標，這也是 Windows 端保留最小 Python `comtypes` 橋接層的主因。
5. 寫入公式內容：
   - 文字通道：`MTSetEqnFromLangStr(ptr, lang, text, len)`（`lang=1` 為 TeX、`lang=2` 為 MathML，UTF-16 `c_wchar_p`，回傳 `0` 成功）。
   - 位元組通道：`MTSetEqnFromLangBytes(ptr, 3, mtef_bytes, len)`（`lang=3` 為原生 MTEF v5 二進位流）。
6. `MTCloseOleObject(1, ptr)` 存回並關閉物件（傳 `0` 代表放棄變更）。
7. `MTGetLastDimension(1/2/3)` 取得剛完成公式的寬度、高度與基線距底（單位 `1/32 pt`）。
8. 批次完成後呼叫 `MTAPIDisconnect()`。

## 2. 偏好設定（`.eqp` / prefs）格式

- prefs 字串結構與 MathType `.eqp` 檔一致，包含 `[Styles]`、`[Sizes]`、`[Spacing]` 三大區段，透過 ANSI（`c_char_p`）傳入。
- 取得方式：先以空緩衝區呼叫 `MTGetPrefsMTDefault(NULL, 0)` 或 `MTGetPrefsFromFile(path, NULL, 0)` 取得長度，再配置緩衝區讀出。
- `--font` 只改寫 `Text`、`Function`、`Number`、`User2`，並將 `Variable` 設為 `<font>,I`、`Vector` 設為 `<font>,B`；`LCGreek`、`UCGreek`、`Symbol` 與中文字型 `TextFE` 維持原樣。
- `--size` 改寫 `[Sizes]` 的 `Full=<size> pt`，上下標百分比會隨之自動縮放。

## 3. 中文 `\text{...}` 轉譯原理

MathType 的 TeX 輸入不支援非 ASCII 字元，直接送入中文會被拆成多位元組西文字元造成亂碼。轉譯流程為：

1. 以 `QZQ<n>QZ` ASCII 佔位符替換每段連續非 ASCII 字元。
2. 建立暫時 OLE 物件，以 `lang=1`（TeX）寫入後，再用 `MTGetLangStrFromEqn(ptr, 2, ...)` 讀回 MathML，隨後關閉並刪除暫時物件。
3. 將 `<mml:mtext>` 內的 Unicode 空白實體（`U+00A0`、`U+2002`、`U+2003` 等）拆出改寫為 `<mml:mspace width="...em"/>`，避免中文字型缺字顯示方塊或問號。
4. 將 `QZQ<n>QZ` 還原為原始中文，再以 `lang=2`（MathML）填入正式物件。

## 4. MTEF v5 多行對齊修補原理

MathType 內建 TeX 輸入不認識 `\begin{aligned}`（直接當純文字），對 `\begin{align}` 則會產生欄距過寬的多欄矩陣。`using-mathtype` 採兩階段純原生修補：

1. **LaTeX 改寫（`internal/latex/pile.go`）**：從候選哨兵池（`\clubsuit` `0x2663`、`\spadesuit` `0x2660`、`\diamondsuit` `0x2666`、`\heartsuit` `0x2665`）挑選原式未出現的符號，將七種環境（`aligned`/`align`/`align*`/`split`/`gathered`/`gather`/`gather*`）改寫為單欄 `\begin{array}{l}`。
2. **MTEF v5 二進位流修補（`internal/mtef/patcher.go`）**：
   - 透過 `MTGetLangBytesFromEqn(..., 3, ...)` 讀出 MTEF v5 二進位流。
   - 掃描全部記錄標籤（`0..19` 與 `>=100` `FUTURE`）：
     - 將含有哨兵字元的單欄 `MATRIX`（tag `5`，`cols == 1`）改寫為原生 `PILE`（tag `4`，保留 nudge 位元組）：對齊環境設 `halign=6`（`pile/al`）、置中環境設 `halign=2`、無 `&` 之對齊環境設 `halign=3`（靠右）。
     - 將 `align` 哨兵 `CHAR` 記錄替換為原生 Alignment Mark（`02 00 97 00 EF`，`fnMARKER` + `0xEF00`），移除 `center`/`right` 標記哨兵。
     - 清除快取的 `TeX Input Language\0` `FUTURE` 註解記錄，確保雙擊開啟後以修補後的原生結構渲染。
   - 透過 `MTSetEqnFromLangBytes(..., 3, ...)` 寫回正式物件。

## 5. 已知限制與不要踩的坑

- **不能單獨存成檔案再插入**：即使從 `.docx` 拆出 `word/embeddings/oleObject*.bin`，在 Word 使用「插入 → 物件 → 由檔案建立」會報「找不到伺服應用程式」。必須透過容器文件複製貼上或由下游工具直接嵌入 OOXML。
- **同一個 OLE 物件不可重複填入**：第二次呼叫 `MTSetEqnFromLangStr` 會附加在原公式後方而非覆寫。
- **`MTXFormEqn` 無法直接將 LaTeX 轉公式**：來源格式 `7` 會將輸入當純文字塞入公式，來源格式 `8` 會回傳 `-9999`。
- **不完整 LaTeX 不一定報錯**：例如 `\frac{` 仍可能回傳代碼 `0` 並產出殘缺公式，交付前應目視或檢查轉換結果。
- **64-bit Word 背景 `SaveAs2` 錯誤 `-2146824090`**：在非互動背景環境呼叫 64 位元 Word 存檔時，系統需存在 `C:\Windows\System32\config\systemprofile\Desktop`。

## 6. SDK 檔案位置與 VBA 參考

- 64 位元 DLL：`<MATHTYPE_DIR>\System\64\MT6.dll`（預設位於 `C:\Program Files (x86)\MathType\System\64\MT6.dll`）。
- 完整 VBA 常數與宣告（`mtlangTEX_INPUT = 1`、`mtprfMODE_NEXT_EQN = 1`、`mtdimWIDTH = 1` 等）可用 `oletools`（`olevba`）自 `<MATHTYPE_DIR>\Office Support\64\MathType Commands 2016.dotm` 萃取參考。

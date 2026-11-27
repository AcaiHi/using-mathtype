---
name: using-mathtype
description: 把 LaTeX（或 MathML）轉成真正的 MathType 方程式物件（Equation.DSMT4，不是圖片也不是 Office 內建公式，雙擊可回 MathType 編輯），可指定字型與字級，輸出成一份只裝公式的 .docx 或 .doc，使用者再複製貼到任何 Office 文件；附環境檢查。只能在裝了 MathType 7 與 Word 的 Windows 上執行。當使用者說「公式用 MathType」「LaTeX 轉 MathType」「要能用 MathType 改的公式」「批次產生 MathType 公式」「MathType 字型字級」「檢查 MathType 環境」時使用。只負責產生物件，不負責放進文件的哪個位置；Visio 圖用 using-visio。
---

# Using MathType

路徑：`$SKILL` = 本檔所在目錄。依賴：Windows 宿主、MathType 7（預設位於 `C:\Program Files (x86)\MathType`）、Word、64 位元 Python 3、`comtypes`。

### WSL / Windows 執行環境說明
- **Windows 原生環境（PowerShell / CMD / Git Bash）**：
  直接使用 `python $SKILL/scripts/...` 執行。
- **WSL (Linux) 環境**：
  因為需要 Windows 的 COM 自動化接口來操作 Word/MathType DLL，**必須使用 Windows 宿主的 Python（`python.exe`）執行腳本**：
  ```bash
  # 在 WSL 中使用 Windows Python 執行腳本：
  python.exe "$SKILL/scripts/tex_to_mathtype.py" out.docx "E = mc^2"
  ```
  輸入與輸出檔案請放在 Windows 磁碟目錄（如 `/mnt/c/...`）。

## 定位

只做一件事：**LaTeX → MathType 方程式物件**。物件一定要有 Office 文件當容器（見下方「做不到的事」），所以輸出是一份公式庫文件，一條公式一段。使用者開啟後點選公式複製，在 Word、PowerPoint 等文件裡按 Ctrl+V，貼上後仍是 `Equation.DSMT4`，字型與大小不變（已實測 Word 與 PowerPoint）。放在哪裡由使用者決定。

## 腳本（直接執行，不用讀）

先檢查環境，第一次使用或出錯時跑：

```bash
python $SKILL/scripts/check_env.py          # 檢查檔案、登錄、MathType 連線（不開 Word）
python $SKILL/scripts/check_env.py --full   # 另外實際產生一條公式，確認整條流程
```

產生公式庫：

```bash
python $SKILL/scripts/tex_to_mathtype.py <out.docx|out.doc> ['<latex>' ...] [--file eqs.txt] \
       [--font 字型] [--size pt] [--prefs 檔.eqp]
```

- LaTeX 不加 `$`；bash 裡用單引號包住，反斜線才不會被吃掉。條數多時用 `--file`：UTF-8，每行一條，空行與 `#` 開頭略過。
- 以 `<` 開頭的一條會當成 MathML 輸入。
- 每條印出寬、高與「基線距底」（pt），可用來和文字行對齊。失敗的條目會在文件裡留下 `[第 N 條失敗] 原式`，結束碼為 1。
- 過程中 Word 不顯示；MathType.exe 之後會留在背景，這是正常的。

## 字型與字級

- 預設沿用使用者在 MathType 的「新方程式預設值」（例如 Times New Roman 或 Arial、12 pt）。
- `--prefs 檔.eqp`：以偏好設定檔為底。MathType 內附 `C:\Program Files (x86)\MathType\Preferences\*.eqp`，例如 `Times+Symbol 12.eqp`、`Euclid 12.eqp`、`TeX Look.eqp`。
- `--font`：換掉西文字型（Text、Function、Number、User2；Variable 會自動加斜體，Vector 自動加粗體）。希臘字母、符號、中文字型（`TextFE`）不動。
- `--size`：整條公式的字級（`Full`）。上下標等字級是相對的百分比，會自動跟著變。
- **物件大小由字級決定**，就是公式本身的外框，沒有多餘邊界。不要產生後再拉大物件：那只是放大圖片，物件裡記錄的字級沒變。

## 中文

MathType 的 TeX 輸入不支援非 ASCII 字元：中文會被拆成 Big5 位元組，當成西文字顯示成亂碼。腳本的處理方式是：遇到非 ASCII 時，先把中文換成佔位字，用暫時物件把 LaTeX 轉成 MathML，換回中文後再填入正式物件。限制是**中文要放在 `\text{...}` 裡**；放在數學模式（例如 `速度 = v`）會失敗，並提示這條規則。直接用 MathML 輸入則沒有這個限制。

## 多行對齊與置中環境

MathType 本身的 TeX 輸入不支援 `\begin{aligned}` 等多行環境（會直接當成純文字，而 `\begin{align}` 則會變成欄距過寬的矩陣）。腳本在偵測到 `\begin{aligned}`、`\begin{align}`、`\begin{align*}`、`\begin{split}`、`\begin{gathered}`、`\begin{gather}`、`\begin{gather*}` 時，會自動改寫為 `\begin{array}{l}` 搭配佔位哨兵送進 MathType，再透過 `MTGetLangBytesFromEqn(..., 3, ...)` 與 `MTSetEqnFromLangBytes(..., 3, ...)` 直接修補原生 MTEF v5 位元組流：將單欄矩陣轉為原生的 `PILE`（對齊記號 `pile/al`、`halign=6` 配 `0xEF00` 對齊標記；無 `&` 的 `aligned` 為靠右 `halign=3`；`gathered`/`gather`/`gather*` 為置中 `halign=2`），與中文 `\text{...}` 及巢狀 `\begin{cases}` 相容。

- 限制：**對齊環境每列最多只支援一個頂層 `&`**（`gathered`/`gather`/`gather*` 不支援頂層 `&`）；多欄對齊請改用 `\begin{array}`。

## 原理（自己寫程式時照這個做）

這是 MathType 自己的 Word 外掛「TeX Toggle」與插入方程式的做法（`MathType Commands 2016.dotm` 裡的 `SetMTTeXData`、`SetPrefsForNextEqn`）：

1. `MTAPIConnect(1, 30)`：1 代表立即啟動 MathType，30 是逾時秒數。
2. `MTSetMTPrefs(1, prefs, -1)`：1 代表只套用在**下一個新物件**，一定要在建立物件之前呼叫。建立之後才設不會作用在這個物件，而是作用在下一個。不會改到使用者的預設值。
3. Word：`rng.InlineShapes.AddOLEObject("Equation.DSMT4")`。PowerPoint 則是 `slide.Shapes.AddOLEObject(x, y, -1, -1, "Equation.DSMT4")`，而且視窗要先停在那一頁（`View.GotoSlide`），否則會出現 "The window must be in slide or notes view"。
4. `sh.OLEFormat.DoVerb(2)` 啟動物件，接著取得物件指標：`ctypes.cast(getattr(obj, "_comobj", obj), c_void_p)`，其中 `obj = sh.OLEFormat.Object`。這一步要用 comtypes，pywin32 拿不到原始指標。
5. `MTSetEqnFromLangStr(物件指標, 語言, 字串, 字元數)`：語言 1 是 TeX、2 是 MathML。字串用 UTF-16（`c_wchar_p`），回傳 0 表示成功。
6. `MTCloseOleObject(1, 物件指標)` 存回並關閉；傳 0 則不存。
7. `MTGetLastDimension(1/2/3)`：取得剛完成那條公式的寬、高、基線距底，單位 1/32 pt。
8. 全部完成後 `MTAPIDisconnect()`。

prefs 字串的格式和 `.eqp` 檔相同（`[Styles]`、`[Sizes]`、`[Spacing]` 三段），用 ANSI（`c_char_p`）傳入。取得方式：`MTGetPrefsMTDefault(緩衝區, 長度)`，或 `MTGetPrefsFromFile(檔名, 緩衝區, 長度)`。兩者都是先傳空緩衝區取得長度，再配置緩衝區讀取。

讀回公式內容：`MTGetLangStrFromEqn(物件指標, 語言, 緩衝區, byref(長度))`，用法同上，緩衝區是 ANSI。已實測可讀回 TeX（會包 `$`）與 MathML。

## 做不到或不要用的事

- **不能單獨存成檔案再插入**：物件可以從 docx 的 `word/embeddings/oleObject*.bin` 拆出來，但用「插入 → 物件 → 由檔案建立」放回時，Word 會回報「找不到伺服應用程式」，因為 MathType 不支援由檔案建立。所以一定要用文件當容器，或複製貼上。
- **同一個物件不能填兩次**：第二次 `MTSetEqnFromLangStr` 會接在原內容後面，不會取代。要換內容就刪掉物件重建。
- **`MTXFormEqn` 不能把 LaTeX 轉成方程式**：來源格式 7（文字）會把輸入原樣當純文字放進方程式，MathML 也一樣；來源格式 8 回傳 -9999。從 MathType 剪貼簿貼上也是同樣的純文字結果。
- **不完整的 LaTeX 不一定會報錯**：例如 `\frac{` 也會回傳成功，產生一個殘缺的公式。產生後要開文件看一眼。
- `\unicode{...}`、HTML 實體都不能拿來輸入中文，只能照上面「中文」一節的方式處理。

## SDK 參考

- DLL：`C:\Program Files (x86)\MathType\System\64\MT6.dll`（64 位元 Python 用這個），32 位元版在 `System\32`。
- ctypes 宣告集中在 `scripts/tex_to_mathtype.py` 的 `load_dll()`。
- 完整的 VBA 宣告與常數（`mtlangTEX_INPUT = 1`、`mtprfMODE_NEXT_EQN = 1`、`mtdimWIDTH = 1` 等）可以用 oletools 從 `C:\Program Files (x86)\MathType\Office Support\64\MathType Commands 2016.dotm` 取出：`olevba` 的 `VBA_Parser(...).extract_macros()`。

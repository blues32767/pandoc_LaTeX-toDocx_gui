# LaTeX 轉 Word 批次轉換工具 (GUI) · 2026 版

[![下載 Windows 執行檔](https://img.shields.io/badge/下載_Windows_執行檔-v2_(20261204)-4F46E5?style=for-the-badge&logo=windows)](https://github.com/blues32767/pandoc_LaTeX-toDocx_gui/releases/download/v1/pandoc_LaTeX_toDocx_gui._20261204.exe)

> **👉 [點此直接下載 Windows 執行檔 `pandoc_LaTeX_toDocx_gui圖形介面_20261204(含文獻引用).exe`](https://github.com/blues32767/pandoc_LaTeX-toDocx_gui/releases/download/v1/pandoc_LaTeX_toDocx_gui._20261204.exe)**

一個專為 **Pandoc** 打造的輕量級 Windows 圖形介面（GUI）批次轉換工具。免背誦終端機指令，透過直覺的視窗操作與滑鼠拖曳，即可一鍵將 LaTeX（`.tex`）文件轉換為 Word（`.docx`）檔案，並**保留文內引用與參考文獻清單**。

---

## 🖼️ 程式畫面預覽

> 新版介面採 2026 簡潔風格：淺灰畫布、白色步驟卡片、單一強調色與即時狀態列。

![LaTeX 轉 Word 2026 版介面預覽](https://github.com/blues32767/pandoc_LaTeX-toDocx_gui/blob/main/%E8%9E%A2%E5%B9%95%E6%93%B7%E5%8F%96%E7%95%AB%E9%9D%A2%202026-12-04%20140529.png?raw=true)

---

## ✨ 功能特色

* **文獻引用支援（新）**：自動讀取 `.tex` 內的 `\bibliography{}` 或 `\addbibresource{}`，搭配 `.bib` 檔將 `\cite{}` 轉為 Word 文獻引用，並於文末產生參考文獻清單。
* **自動偵測參考文獻檔（新）**：找不到 `\bibliography` 設定時，自動使用同資料夾的 `references.bib`；亦可手動指定 `.bib`。
* **引用格式可換（新）**：可選擇 `.csl` 引用樣式（例如 APA），留空則使用 Pandoc 預設格式。
* **轉換結果自動驗證（新）**：轉換後檢查 Word 是否含參考文獻區段，若未找到會在執行紀錄中提醒檢查 `\cite` 的 key 是否與 `.bib` 相符。
* **免指令全圖形介面**：無需開啟 CMD 或 PowerShell 輸入繁瑣參數，點擊按鈕即可完成設定與轉檔。
* **支援滑鼠直接拖曳**：可將單個或多個 `.tex` 檔案直接拖曳進視窗載入（自動過濾非 `.tex` 檔案）。
* **批次多檔轉換**：一次選取多個檔案依序轉檔，於背景執行緒運作，轉檔過程視窗不卡頓，並提供進度條與每個檔案的即時狀態（等待／轉換中／完成／失敗）。
* **環境自動偵測**：啟動時自動檢查本機是否已安裝 Pandoc，未安裝時可一鍵開啟官方下載頁面。
* **自訂輸出與樣式**：可指定輸出資料夾（留空則輸出至原檔案相同目錄），並套用自訂 Word 參考樣式範本（`--reference-doc`）。

---

## ⚙️ 使用前準備（環境需求）

本工具為 Pandoc 的圖形化操作介面，執行轉換前請先安裝 **Pandoc 2.11 以上版本**（citeproc 文獻功能需要）：

1. 前往 Pandoc 官方發布頁面下載 Windows 安裝檔：
   👉 **[https://github.com/jgm/pandoc/releases](https://github.com/jgm/pandoc/releases)**（下載 `pandoc-x.xx-windows-x86_64.msi`）
2. 雙擊安裝檔並依預設步驟完成安裝（系統會自動設定環境變數）。
3. 安裝完成後重新開啟本程式，確認右上角狀態標籤顯示「● 版本號 已就緒」。

---

## 🚀 使用方式

### 方法一：直接執行 Windows 執行檔（推薦）

1. 下載 **`pandoc_LaTeX_toDocx_gui圖形介面_20261204(含文獻引用).exe`**（無需安裝 Python 環境）。
2. 雙擊開啟程式，確認右上角顯示 Pandoc 已就緒。
3. 點擊「＋ 選擇 .tex」或**直接將 `.tex` 檔案拖曳進視窗**。
4. 將 `.tex` 與 `references.bib` 放在**同一資料夾**（建議），程式會自動讀取文獻檔。
5. （選填）在「輸出與文獻設定」中設定：
   * 輸出資料夾
   * 參考文獻檔 (.bib)：手動指定時會覆蓋自動偵測
   * 引用樣式 (.csl)：例如 APA
   * Word 樣式範本 (.docx)
   * 參考文獻標題：預設為「參考文獻」，可切換為 References
6. 點擊 **「開始批次轉換為 Word (.docx)」** 即可完成。

### 方法二：從 Python 原始碼執行

若需自行修改介面或功能，可安裝依賴套件後直接執行 `.py` 原始碼：

```bash
# 安裝拖曳功能支援套件（選用；未安裝時仍可用按鈕選檔）
pip install tkinterdnd2

# 啟動程式
python "pandoc_LaTeX_toDocx_gui圖形介面_20261204(含文獻引用).py"
```

原始碼下載：**[pandoc_LaTeX_toDocx_gui圖形介面_20261204(含文獻引用).py](https://drive.google.com/file/d/1VIhUU6GLEisSplsItOANUtKthZ6dc0DR/view?usp=drivesdk)**

---

## 📚 文獻引用使用說明

1. 在 `.tex` 中使用 `\cite{key}` 引用文獻，並在文末加入：
   ```latex
   \bibliography{references}
   ```
2. 將 `references.bib` 與 `.tex` 放在同一資料夾，或在程式中手動指定 `.bib`。
3. `\cite{}` 的 key 必須與 `.bib` 中的條目名稱完全相同（區分大小寫）。
4. 若日誌出現「偵測到 \cite 但找不到 .bib」，代表程式未找到文獻檔，請按「指定」選擇 `.bib`。

| 轉換前（LaTeX） | 轉換後（Word） |
| --- | --- |
| `…提出互動分析系統 \cite{flanders1970}。` | `…提出互動分析系統 (Flanders 1970)。` |
| `\bibliography{references}` | 文末自動產生「參考文獻」清單 |

---

## ❓ 常見問題

| 問題 | 解決方式 |
| --- | --- |
| 右上角顯示「未偵測到 Pandoc」 | 先安裝 Pandoc（見上方說明），安裝後重新開啟程式。 |
| Word 中文獻沒有出現 | 確認 `.bib` 已被偵測或手動指定；確認 `\cite` 的 key 與 `.bib` 相符。 |
| 日誌出現「未在 Word 找到參考文獻區段」 | 多半是 `\cite` 的 key 拼錯，或 `.bib` 中無此條目。 |
| 引用格式不是想要的樣式 | 到 [Zotero 樣式庫](https://www.zotero.org/styles) 下載 `.csl` 後，在程式中選擇。 |
| 拖曳無反應 | 未安裝 `tkinterdnd2`，請改用「＋ 選擇 .tex」按鈕，或執行 `pip install tkinterdnd2`。 |
| 中文字型在 Word 中顯示異常 | 可使用「Word 樣式範本」指定已設定好中文字型的 `.docx`。 |

---

## 🧾 版本紀錄

| 版本 | 日期 | 主要更新 |
| --- | --- | --- |
| v2 | 20261204 | 新增文獻引用（`\cite` 與參考文獻清單）、.bib／.csl 設定、轉換結果驗證；介面改為 2026 風格並加入進度條。 |
| v1 | 20261127 | 初版發布：GUI 批次轉換、拖曳載入、輸出資料夾與 Word 樣式範本設定。 |

---

## 📄 授權與致謝

* 本工具以 [Pandoc](https://pandoc.org/) 為轉檔引擎，感謝 John MacFarlane 與 Pandoc 社群的開源貢獻。
* 授權條款：MIT License

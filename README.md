# LaTeX 轉 Word 批次轉換工具 (GUI) · 2026 版

[![下載 Windows 執行檔](https://img.shields.io/badge/下載_Windows_執行檔-v3_(20261217)-4F46E5?style=for-the-badge&logo=windows)](https://github.com/blues32767/pandoc_LaTeX-toDocx_gui/releases/download/v3/pandoc_LaTeX_toDocx_gui_20261217.exe)

> **👉 [點此直接下載最新 Windows 執行檔 `pandoc_LaTeX_toDocx_gui_20261217.exe`](https://github.com/blues32767/pandoc_LaTeX-toDocx_gui/releases/download/v3/pandoc_LaTeX_toDocx_gui_20261217.exe)**（或前往 [Releases 頁面](https://github.com/blues32767/pandoc_LaTeX-toDocx_gui/releases) 下載完整版本）

一個專為 **Pandoc** 打造的輕量級 Windows 圖形介面（GUI）批次轉換工具。免背誦終端機指令，透過直覺的三頁籤介面與 Windows 原生檔案拖曳，即可將 LaTeX（`.tex`）文件轉換為符合論文規範的 Word（`.docx`）檔案，完整保留**中英文 APA 7th 文獻引用、參考文獻清單、各階層版面段落格式**，並提供**文獻異常紅字標記與檢核報表**。

---

## ☕ 贊助開發者

這款 APP 完全免費、無廣告，純粹是個人興趣開發。  
如果覺得好用，歡迎請開發者喝杯咖啡，感謝你的支持！❤️

[![Buy Me A Coffee](https://img.shields.io/badge/Buy%20Me%20A%20Coffee-贊助-FFDD57?style=for-the-badge&logo=buy-me-a-coffee&logoColor=black)](https://buymeacoffee.com/blues32767)

---
---

## 🖼️ 程式畫面與轉換結果預覽

### 1. 主介面（轉換作業）
> 2026 簡潔三頁籤設計（轉換作業／版面與格式設定／執行紀錄），支援自由縮放視窗與原生拖曳載入。

![LaTeX 轉 Word 2026 版主介面預覽](https://github.com/blues32767/pandoc_LaTeX-toDocx_gui/blob/main/%E8%9E%A2%E5%B9%95%E6%93%B7%E5%8F%96%E7%95%AB%E9%9D%A2%202026-12-04%20140529.png?raw=true)

### 2. 版面與格式設定分頁（新）
> 可自由調整紙張大小、上下左右邊界、中英文字型，以及 6 個階層（章標題、節標題、小標題、一般正文、條列段落、參考文獻）的字級、粗體、對齊、首行／懸掛縮排、段距與行距，並提供一鍵切換「論文預設」與「A4 統一建議值」。

![版面與格式設定分頁](github-readme/截圖-版面與格式設定.png)

### 3. 轉換為 Word 後的實際排版效果
> 自動套用標楷體＋Times New Roman、各階層字級與首行縮排、數學公式轉換，以及中英文混排 APA 第 7 版引用格式。

![轉成 Word 後的格式預覽](github-readme/截圖-轉成word後的格式.png)

---

## ✨ 功能特色

* **三頁籤可縮放介面（新）**：將「轉換作業」、「版面與格式設定」與「執行紀錄」分頁獨立呈現，視窗可自由拖拉縮放，執行紀錄頁提供一鍵複製與清空功能。
* **論文版面與各階層段落格式套用（新）**：內建純 Python OOXML 格式套用器（免安裝 `python-docx`），轉換後自動套用頁面邊界、中英文字型（標楷體／Times New Roman），以及章標題（H1）、節標題（H2）、小標題（H3）、一般正文（首行縮排）、條列段落（一、二、三）、參考文獻（懸掛縮排）等 6 個階層設定。
* **Windows 原生檔案拖曳（新）**：透過 Windows 原生 Win32 API（`SetWindowSubclass` + `WM_DROPFILES`）支援直接拖曳單個或多個 `.tex` 檔案載入，**免安裝 `tkinterdnd2`** 且支援中文路徑。
* **中英文混排 APA 第 7 版最佳化（新）**：隨附 `csl/apa-7th.csl` 與 `csl/bilingual_apa.lua`，自動將中文引用轉為「、／等／無日期」，參考文獻依中文在前、英文在後排序。
* **文獻品質自動檢核、Word 紅字標記與報表（新）**：
  * 自動掃描 `.tex` 引用與 `.bib` 欄位，偵測缺漏條目、缺少出版年份（無日期）、`@article` 缺卷期或頁碼等問題。
  * 可於 Word 內以**紅字粗體**標記「無日期／n.d.／缺欄位」項目，避免疏漏（繳交定稿前可取消勾選輸出乾淨版本）。
  * 自動在同資料夾產出 `<檔名>_文獻檢核報表.md`，列出問題明細、修正建議與標準 BibTeX 範本。
* **自動偵測 `.bib` 與環境檢查**：自動讀取 `.tex` 內的 `\bibliography{}`／`\addbibresource{}`（找不到時自動回退同資料夾 `references.bib`）；啟動時自動檢查本機或同資料夾的 `pandoc.exe`。

---

## ⚙️ 使用前準備（環境需求）

本工具為 Pandoc 的圖形化操作介面，執行轉換前請先準備 **Pandoc 2.11 以上版本**（citeproc 文獻功能需要）：

1. 前往 Pandoc 官方發布頁面下載 Windows 安裝檔：
   👉 **[https://github.com/jgm/pandoc/releases](https://github.com/jgm/pandoc/releases)**（下載 `pandoc-x.xx-windows-x86_64.msi`）
2. 安裝完成後（或將 `pandoc.exe` 放於本程式同資料夾），重新開啟本程式，確認右上角狀態標籤顯示「● pandoc 版本號 已就緒」。
3. 若要啟用內建 APA 第 7 版與中英文混排最佳化，請保留本專案的 `csl/` 資料夾（含 `apa-7th.csl` 與 `bilingual_apa.lua`）於程式同目錄。

---

## 🚀 使用方式

### 方法一：直接執行 Windows 執行檔（推薦）

1. 前往 [Releases 頁面](https://github.com/blues32767/pandoc_LaTeX-toDocx_gui/releases) 下載最新 **`pandoc_LaTeX_toDocx_gui_20261217.exe`**（無需安裝 Python 環境）。
2. 雙擊開啟程式，確認右上角顯示 Pandoc 已就緒。
3. 點擊「＋ 選擇 .tex」或**直接從檔案總管將 `.tex` 檔案拖曳進視窗**。
4. 將 `.tex` 與 `references.bib` 放在**同一資料夾**（建議），程式會自動讀取文獻檔。
5. （選填）切換至 **「版面與格式設定」** 分頁調整紙張、邊界、字型與各階層縮排／行距；或在 **「輸出與文獻設定」** 中勾選是否啟用紅字異常標記與檢核報表。
6. 點擊 **「開始批次轉換為 Word (.docx)」**，完成後可至 **「執行紀錄」** 分頁檢視詳細結果。

### 方法二：從 Python 原始碼執行

無需安裝任何第三方套件（純 Python 標準函式庫），直接以 Python 3.9+ 執行：

```bash
python "pandoc_LaTeX_toDocx_gui圖形介面_20261217(含文獻引用).py"
```

---

## 📚 文獻引用與 BibTeX 格式規範

1. 在 `.tex` 中使用 `\cite{key}` 引用文獻，並於文末加入 `\bibliography{references}`（或將 `references.bib` 放於同資料夾）。
2. `\cite{}` 的 key 必須與 `.bib` 中的條目名稱完全相同（區分大小寫）。
3. 詳細的 BibTeX 撰寫規範（含 `year` 與 `urldate` 差異、避免「無日期」與各類型標準範本）請參閱本專案隨附文件：**[BibTeX_文獻格式規範.md](BibTeX_文獻格式規範.md)**。

---

## ❓ 常見問題

| 問題 | 解決方式 |
| --- | --- |
| 右上角顯示「未偵測到 Pandoc」 | 先安裝 Pandoc（或將 `pandoc.exe` 置於程式同資料夾），重開程式即可。 |
| Word 內出現紅字「無日期」 | 該筆 `.bib` 條目缺少 `year` 欄位（僅填了 `urldate` 瀏覽日期）。請依檢核報表補上出版／修訂西元年 `year`。 |
| Word 中文獻沒有出現或顯示缺漏 | 查看同資料夾產出的 `*_文獻檢核報表.md` 與「執行紀錄」分頁，確認 `\cite` key 與 `.bib` 相符。 |
| 正式繳交前想移除 Word 紅字標記 | 在「輸出與文獻設定」取消勾選「Word 紅字標記文獻異常」後重新轉換即可。 |
| 引用格式不是想要的樣式 | 預設使用 `csl/apa-7th.csl`；如需其他格式可至 [Zotero 樣式庫](https://www.zotero.org/styles) 下載 `.csl` 後在程式中選擇。 |
| 想要調整頁邊界、字體大小或行距 | 切換至「版面與格式設定」分頁調整各項數值，或點選「套用 A4 統一建議值」一鍵套用。 |

---

## 🧾 版本紀錄

| 版本 | 日期 | 主要更新 |
| --- | --- | --- |
| **v3** | **20261217** | 新增「版面與格式設定」與「執行紀錄」獨立分頁；內建論文 6 階層段落／字型／邊界自動套用；改用 Windows 原生拖曳（免 `tkinterdnd2`）；新增文獻異常 Word 紅字標記、檢核報表與 `BibTeX_文獻格式規範.md`；隨附 `csl/` 中英文 APA 7th 最佳化設定。 |
| v2 | 20261204 | 新增文獻引用（`\cite` 與參考文獻清單）、.bib／.csl 設定、轉換結果驗證；介面改為 2026 風格並加入進度條。 |
| v1 | 20261127 | 初版發布：GUI 批次轉換、拖曳載入、輸出資料夾與 Word 樣式範本設定。 |

---

## 📄 授權與致謝

* 本工具以 [Pandoc](https://pandoc.org/) 為轉檔引擎，感謝 John MacFarlane 與 Pandoc 社群的開源貢獻。
* 授權條款：MIT License

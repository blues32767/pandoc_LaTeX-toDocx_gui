# LaTeX 轉 Word 批次轉換工具 (GUI) · 2026 版

[![下載 Windows 執行檔](https://img.shields.io/badge/下載_Windows_執行檔-v4_(20261218)-4F46E5?style=for-the-badge&logo=windows)](https://github.com/blues32767/pandoc_LaTeX-toDocx_gui/releases/download/v4/pandoc_LaTeX_toDocx_gui_20261218.exe)

> **👉 [點此直接下載最新 Windows 執行檔 `pandoc_LaTeX_toDocx_gui_20261218.exe`](https://github.com/blues32767/pandoc_LaTeX-toDocx_gui/releases/download/v4/pandoc_LaTeX_toDocx_gui_20261218.exe)**（或前往 [Releases 頁面](https://github.com/blues32767/pandoc_LaTeX-toDocx_gui/releases) 下載完整版本）

一個專為 **Pandoc** 打造的輕量級 Windows 圖形介面（GUI）批次轉換工具。免背誦終端機指令，透過直覺的四頁籤介面與 Windows 原生檔案拖曳，即可將 LaTeX（`.tex`）文件合併或批次轉換為符合論文規範的 Word（`.docx`）檔案，完整保留**論文封面、目次／表次／圖次、中英文 APA 7th 文獻引用與參考文獻清單、各階層段落與表格公式格式**，並提供**文獻異常紅字標記與檢核報表**。

---

## ☕ 贊助開發者

這款 APP 完全免費、無廣告，純粹是個人興趣開發。  
如果覺得好用，歡迎請開發者喝杯咖啡，感謝你的支持！❤️

[![Buy Me A Coffee](https://img.shields.io/badge/Buy%20Me%20A%20Coffee-贊助-FFDD57?style=for-the-badge&logo=buy-me-a-coffee&logoColor=black)](https://buymeacoffee.com/blues32767)

---
---

## 🖼️ 程式畫面與轉換結果預覽

### 1. 主介面（轉換作業）
> 2026 簡潔四頁籤設計（轉換作業／封面與目錄／版面與格式設定／執行紀錄），支援自由縮放視窗、自動捲軸不裁切選項、上下調整排序與原生拖曳載入。

![LaTeX 轉 Word 2026 版主介面預覽](https://github.com/blues32767/pandoc_LaTeX-toDocx_gui/blob/main/%E8%9E%A2%E5%B9%95%E6%93%B7%E5%8F%96%E7%95%AB%E9%9D%A2%202026-12-04%20140529.png?raw=true)

### 2. 版面與格式設定分頁（新）
> 可自由調整紙張大小、上下左右邊界、中英文字型，以及 6 個階層（章標題、節標題、小標題、一般正文、條列段落、參考文獻）的字級、粗體、對齊、首行／懸掛縮排、段距與行距，並提供一鍵切換「論文預設」與「A4 統一建議值」。

![版面與格式設定分頁](github-readme/截圖-版面與格式設定.png)

### 3. 轉換為 Word 後的實際排版效果
> 自動套用標楷體＋Times New Roman、各階層字級與首行縮排、數學公式轉換，以及中英文混排 APA 第 7 版引用格式。

![轉成 Word 後的格式預覽](github-readme/截圖-轉成word後的格式.png)

---

## ✨ 功能特色

* **四頁籤可縮放介面與設定自動記憶（v4 新）**：區分為「轉換作業」、「封面與目錄」、「版面與格式設定」與「執行紀錄」四個獨立頁籤；設定面板內建捲軸不裁切任何選項，所有自訂數值自動儲存至 `pandoc_gui_settings.json`，下次開啟程式自動帶入。
* **多檔合併 `.tex` 並轉檔（v4 新）**：清單工具列支援「↑ 上移／↓ 下移」手動調整順序；勾選「合併多個 .tex 為單一檔後再轉為 Word」（預設關閉）即可依序合成 `<首檔名>_合併.tex` 並轉出單一 `.docx`。
* **自動產生論文封面、目次、表次與圖次（v4 新）**：在「封面與目錄」頁籤可個別勾選產生獨立前置頁，自訂學校系所、班別、論文類型、指導教授、中英文題目、研究生、日期與各項字級；內建 Word 原生 `TOC`（含右對齊前導點與頁碼）與隱藏 `TC` 標記，自動將 APA 表編號與表標題合併為單行表次項目。
* **APA 表格與圖表格式、公式單行間距（v4 新）**：
  * 自動取消表格儲存格縮排／凸排並改為單行間距，避免窄欄文字被推擠。
  * 自動依 APA 格式於表／圖標題上方加上獨立編號列（可選 `表 1.1`、`表 1-1`、`表 1`），且表編號／表標題／圖編號／圖標題皆可各自設定粗體與斜體。
  * 遇獨立公式或含分數／加總／矩陣等大型行內公式段落，自動改為**單行間距**並取消獨立公式首行縮排，避免固定行高裁切公式。
* **完成提示一鍵開啟（v4 新）**：轉換完成視窗提供「開啟輸出檔案」與「開啟輸出資料夾」快捷按鈕，方便立即檢視結果。
* **論文版面與各階層段落格式套用**：內建純 Python OOXML 格式套用器（免安裝 `python-docx`），轉換後自動套用頁面邊界、中英文字型（標楷體／Times New Roman），以及章標題（H1）、節標題（H2）、小標題（H3）、一般正文（首行縮排）、條列段落（一、二、三）、參考文獻（懸掛縮排）等 6 個階層設定。
* **Windows 原生檔案拖曳**：透過 Windows 原生 Win32 API（`SetWindowSubclass` + `WM_DROPFILES`）支援直接拖曳單個或多個 `.tex` 檔案載入，**免安裝 `tkinterdnd2`** 且支援中文路徑。
* **中英文混排 APA 第 7 版與文獻紅字檢核**：隨附 `csl/apa-7th.csl` 與 `csl/bilingual_apa.lua`，自動偵測缺漏引用、無日期（缺 `year`）與缺卷期頁碼，於 Word 內以**紅字粗體**標記並產出 `<檔名>_文獻檢核報表.md`。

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

1. 前往 [Releases 頁面](https://github.com/blues32767/pandoc_LaTeX-toDocx_gui/releases) 下載最新 **`pandoc_LaTeX_toDocx_gui_20261218.exe`**（無需安裝 Python 環境）。
2. 雙擊開啟程式，確認右上角顯示 Pandoc 已就緒。
3. 點擊「＋ 選擇 .tex」或**直接從檔案總管將 `.tex` 檔案拖曳進視窗**（多檔合併時可用「↑ 上移／↓ 下移」調整順序）。
4. 將 `.tex` 與 `references.bib` 放在**同一資料夾**（建議），程式會自動讀取文獻檔。
5. （選填）切換至 **「封面與目錄」** 或 **「版面與格式設定」** 分頁調整封面、目次／表次／圖次、紙張邊界、字型、表格／圖表 APA 樣式與各階層段落設定（設定會自動記憶）。
6. 點擊 **「開始批次轉換為 Word (.docx)」**，完成後可直接於提示視窗點選「開啟輸出檔案」或「開啟輸出資料夾」。

### 方法二：從 Python 原始碼執行

無需安裝任何第三方套件（純 Python 標準函式庫），直接以 Python 3.9+ 執行：

```bash
python "pandoc_LaTeX_toDocx_gui圖形介面_20261218.py"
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
| **v4** | **20261218** | 新增多檔合併 `.tex` 並轉檔（支援上下調整順序）；新增「封面與目錄」分頁（自訂論文封面與自動產生含頁碼之目次／表次／圖次）與設定自動記憶；新增表格去縮排、APA 表／圖獨立編號與粗斜體開關；含公式段落自動改為單行間距；優化未最大化視窗捲動與完成視窗一鍵開啟檔案／資料夾。 |
| v3 | 20261217 | 新增「版面與格式設定」與「執行紀錄」獨立分頁；內建論文 6 階層段落／字型／邊界自動套用；改用 Windows 原生拖曳（免 `tkinterdnd2`）；新增文獻異常 Word 紅字標記、檢核報表與 `BibTeX_文獻格式規範.md`；隨附 `csl/` 中英文 APA 7th 最佳化設定。 |
| v2 | 20261204 | 新增文獻引用（`\cite` 與參考文獻清單）、.bib／.csl 設定、轉換結果驗證；介面改為 2026 風格並加入進度條。 |
| v1 | 20261127 | 初版發布：GUI 批次轉換、拖曳載入、輸出資料夾與 Word 樣式範本設定。 |

---

## 📄 授權與致謝

* 本工具以 [Pandoc](https://pandoc.org/) 為轉檔引擎，感謝 John MacFarlane 與 Pandoc 社群的開源貢獻。
* 授權條款：MIT License

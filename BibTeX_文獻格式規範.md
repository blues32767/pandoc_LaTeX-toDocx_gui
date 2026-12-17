# BibTeX 參考文獻格式規範（APA 7th · Pandoc / XeLaTeX 雙相容）

> 本文件可直接提供給專案 AI，用於更新 `.github/copilot-instructions.md` 中的「參考文獻規範」章節，確保 `references.bib` 在 **XeLaTeX** 與 **Pandoc（`--citeproc` + APA 7th + `bilingual_apa.lua`）** 轉 Word 時均能正確排版、不出現「無日期」或格式錯亂。

---

## 一、核心規則（請寫入 `copilot-instructions.md`）

1. **禁止將期刊論文降級為 `@misc`**：
   - 無論中文或英文期刊論文，一律使用 `@article`，並正確拆分填寫 `author`、`title`、`journal`、`volume`、`number`、`pages`、`year`。
   - **禁止**把期刊名、卷期、頁碼塞進 `howpublished = {《期刊》，10(1)，1--20}`（會導致 APA 7th 斜體與標點解析失敗）。
   - 國際期刊與會議論文（`@article` / `@inproceedings`）須附 `doi`；若台灣本地期刊（如華藝線上圖書館）確實未核發 DOI，仍維持 `@article`，改填 `url` 並於 `note` 註明，不可偽造 DOI。
2. **`year` 與 `urldate` 不可混用（避免出現「無日期」）**：
   - `year` 代表**出版／修訂西元年**（例：民國 115 年修訂 → `year = {2026}`）。
   - `urldate` 代表**網頁擷取／瀏覽日期**（`YYYY-MM-DD`），Pandoc citeproc **不會**自動把 `urldate` 當成出版年；若未填 `year`，文中引用與文末清單會顯示「無日期 / n.d.」。
   - 網頁手冊、簡章、公告只要有明確發布或修訂年份，**務必填寫 `year`**；僅在機構首頁等確實無出版日期的網頁才省略 `year`（APA 7th 允許首頁標示「無日期」）。
3. **作者與標題寫法**：
   - 多位作者一律以 `and` 分隔；中文作者直接寫全名（如 `{張民杰 and 曾勤樸 and 楊智翔}`），英文作者用 `姓, 名`（如 `{Flanders, Ned A.}`）。
   - 盡量補齊所有作者，避免留下 `and others`。
   - 標題中需保留大寫的專有名詞或縮寫請以大括號保護，如 `{Flanders}`、`{FIACS}`、`{SUS}`、`{AI}`、`{HTML5}`、`{Dewey}`。
   - 頁碼範圍一律使用雙連字號 `--`（如 `107--124`）。
4. **排序與一致性**：
   - `references.bib` 內以「中文文獻在前、英文文獻在後」分區整理。
   - 不得捏造文獻或 DOI；缺少卷期、頁碼或作者待查證者，應在 `note` 標明待補項目。
   - 新增或修改引用時，務必確認 `.tex` 內的 `\cite{key}` 與 `references.bib` 完全一致。

---

## 二、各類型標準 BibTeX 範本

### 1. 中文期刊論文（`@article`）
```bibtex
@article{chang2010substitute,
  author  = {張民杰},
  title   = {臺北市教學輔導教師方案的功能—代理教師觀點},
  journal = {新竹教育大學教育學報},
  volume  = {27},
  number  = {1},
  pages   = {33--60},
  year    = {2010},
  doi     = {10.7044/NHCUEA.201006.0033},
}
```
> 若台灣期刊無 DOI，改填華藝或期刊官網 `url`：
```bibtex
@article{chang2025digitalobs,
  author  = {張民杰 and 曾勤樸 and 楊智翔},
  title   = {觀議課的數位轉型：數位觀課工具與{AI}助理的開發},
  journal = {台灣教育研究期刊},
  volume  = {6},
  number  = {6},
  pages   = {171--193},
  year    = {2025},
  url     = {https://www.airitilibrary.com/Article/Detail/P20220316001-N202510290012-00009},
  note    = {DOI 未於華藝頁面提供，以華藝文章網址為準},
}
```

### 2. 英文期刊論文（`@article`）
```bibtex
@article{amatari2015flanders,
  author  = {Amatari, Veronica Odiri},
  title   = {The instructional process: A review of {Flanders}' interaction analysis in a classroom setting},
  journal = {International Journal of Secondary Education},
  volume  = {3},
  number  = {5},
  pages   = {43--49},
  year    = {2015},
  doi     = {10.11648/j.ijsedu.20150305.11},
}
```

### 3. 學位論文（`@mastersthesis` / `@phdthesis`）
```bibtex
@mastersthesis{lin2011training,
  author  = {林伯安},
  title   = {教學輔導教師培訓方案之成效評估研究},
  school  = {國立臺灣師範大學教育政策與行政研究所},
  year    = {2011},
  address = {臺北市},
}
```

### 4. 專書（`@book`）
```bibtex
@book{flanders1970,
  author    = {Flanders, Ned A.},
  title     = {Analyzing Teaching Behavior},
  address   = {Reading, MA},
  publisher = {Addison-Wesley},
  year      = {1970},
}
```

### 5. 專書章節（`@incollection`）
```bibtex
@incollection{brooke1996sus,
  author    = {Brooke, John},
  title     = {{SUS}: A `quick and dirty' usability scale},
  booktitle = {Usability Evaluation in Industry},
  editor    = {Jordan, Patrick W. and Thomas, Bruce and McClelland, Ian L. and Weerdmeester, Bernard},
  publisher = {Taylor \& Francis},
  pages     = {189--194},
  year      = {1996},
  doi       = {10.1201/9781498710411-35},
}
```

### 6. 會議論文（`@inproceedings`）
```bibtex
@inproceedings{guo2021speech,
  author    = {Guo, Jie},
  title     = {A Study on the Differences in Speech Interaction Behavior between Teacher and Student in High School Classroom Based on Improved {Flanders} Interaction Analysis System},
  booktitle = {2021 2nd International Conference on Big Data and Informatization Education (ICBDIE)},
  pages     = {527--530},
  year      = {2021},
  doi       = {10.1109/icbdie52740.2021.00126},
}
```

### 7. 網頁、官方手冊與線上文件（`@misc`）
- **有明確發布／修訂年份**（如 115 學年手冊，請填 `year`）：
```bibtex
@misc{taipei_manual,
  author  = {臺北市教學輔導教師網},
  title   = {認證手冊：115學年臺北市教學輔導教師認證手冊（11506修訂）},
  year    = {2026},
  url     = {https://mt.utaipei.edu.tw/%E8%AA%8D%E8%AD%89%E6%89%8B%E5%86%8A},
  urldate = {2026-11-25},
  note    = {臺北市教學輔導教師網「認證手冊」頁面},
}
```
- **機構首頁（無固定出版年）**：
```bibtex
@misc{taipei_teacher_web,
  author  = {臺北市教學輔導教師網},
  title   = {臺北市教學輔導教師網},
  url     = {https://mt.utaipei.edu.tw/},
  urldate = {2026-11-25},
  note    = {臺北市教學輔導教師網首頁，由臺北市立大學維運},
}
```

---

## 三、各類型必填欄位檢核表

| 類型 | 必填欄位 | 建議欄位 | 常見錯誤 |
|---|---|---|---|
| `@article` | `author`, `title`, `journal`, `year`, `volume` 或 `number`, `pages` | `doi`（無 DOI 則填 `url`） | 誤用 `@misc`+`howpublished`；缺卷期或頁碼 |
| `@mastersthesis` / `@phdthesis` | `author`, `title`, `school`, `year` | `address`, `url` | 漏填系所 `school` |
| `@book` | `author` 或 `editor`, `title`, `publisher`, `year` | `address`, `isbn` | 漏填出版社 |
| `@incollection` | `author`, `title`, `booktitle`, `publisher`, `year`, `pages` | `editor`, `doi` | 漏填 `booktitle` 或頁碼 |
| `@inproceedings` | `author`, `title`, `booktitle`, `year`, `doi` | `pages` | 漏填會議名稱或 DOI |
| `@misc` | `author`, `title`, `url` | `year`（有修訂年必填）, `urldate` | 只有 `urldate` 卻漏填 `year` 導致「無日期」 |

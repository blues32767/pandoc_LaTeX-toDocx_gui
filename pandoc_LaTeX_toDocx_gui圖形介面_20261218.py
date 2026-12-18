"""
LaTeX → Word 批次轉換工具（2026 介面版）
- 以 Pandoc + citeproc 轉換 .tex，保留 \\cite{} 文獻引用並輸出參考文獻清單
- 自動讀取 .tex 內的 \\bibliography{} / \\addbibresource{}，找不到時使用同資料夾的 references.bib
- 可手動指定 .bib、CSL 引用樣式（如 APA）與 Word 樣式範本

需求：Pandoc 2.11 以上、Python 3.9 以上（Windows 內建原生檔案拖曳支援，免額外安裝套件）
"""

import copy
import json
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import webbrowser
import xml.etree.ElementTree as ET
import zipfile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_AVAILABLE = True
except ImportError:  # 未安裝 tkinterdnd2 時仍可用按鈕選檔
    DND_FILES = None
    TkinterDnD = None
    DND_AVAILABLE = False


APP_TITLE = "LaTeX → Word 轉換工具"
PANDOC_URL = "https://github.com/jgm/pandoc/releases"
CSL_URL = "https://www.zotero.org/styles"
REF_TITLE_ZH = "參考文獻"
REF_TITLE_DEFAULT = "References"
CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0
APP_DIR = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
DEFAULT_CSL = os.path.join(APP_DIR, "csl", "apa-7th.csl")
BILINGUAL_LUA = os.path.join(APP_DIR, "csl", "bilingual_apa.lua")
SETTINGS_FILE = os.path.join(APP_DIR, "pandoc_gui_settings.json")


def _get_settings_path():
    """優先讀寫程式同資料夾設定檔；若無寫入權限則退回使用者 AppData。"""
    try:
        os.makedirs(APP_DIR, exist_ok=True)
        if os.access(APP_DIR, os.W_OK):
            return SETTINGS_FILE
    except OSError:
        pass
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    fallback_dir = os.path.join(base, "pandoc_tex2docx_gui")
    os.makedirs(fallback_dir, exist_ok=True)
    return os.path.join(fallback_dir, "pandoc_gui_settings.json")


def _deep_merge(base, override):
    out = copy.deepcopy(base)
    if not isinstance(override, dict):
        return out
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _deep_merge(out[k], v)
        else:
            out[k] = copy.deepcopy(v)
    return out


def load_saved_settings():
    path = _get_settings_path()
    if not os.path.isfile(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:  # noqa: BLE001
        return {}


def save_user_settings(data):
    path = _get_settings_path()
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        return path
    except OSError:
        return None

# ---------- 2026 設計系統：Calm Neutral + 單一強調色 ----------
C = {
    "canvas": "#F3F4F6",
    "surface": "#FFFFFF",
    "inset": "#F9FAFB",
    "line": "#E5E7EB",
    "ink": "#111827",
    "ink_soft": "#4B5563",
    "ink_mute": "#9CA3AF",
    "accent": "#4F46E5",
    "accent_hi": "#4338CA",
    "accent_soft": "#EEF2FF",
    "ok": "#059669",
    "ok_soft": "#ECFDF5",
    "warn": "#B45309",
    "warn_soft": "#FFFBEB",
    "err": "#DC2626",
    "err_soft": "#FEF2F2",
    "term_bg": "#0B1220",
    "term_fg": "#D1D5DB",
    "term_dim": "#6B7280",
    "term_ok": "#34D399",
    "term_warn": "#FBBF24",
    "term_err": "#F87171",
    "term_info": "#93C5FD",
}
FONT = "Microsoft JhengHei UI"
F = {
    "h1": (FONT, 20, "bold"),
    "h2": (FONT, 11, "bold"),
    "body": (FONT, 10),
    "small": (FONT, 9),
    "tag": ("Consolas", 8, "bold"),
    "mono": ("Consolas", 9),
}

# ---------- 純邏輯：LaTeX 文獻偵測與 Pandoc 指令組合 ----------
CITE_RE = re.compile(r"\\cite[a-zA-Z*]*\s*(?:\[[^\]]*\]\s*)*\{[^}]+\}")
BIB_CMD_RE = re.compile(r"\\(?:bibliography|addbibresource)\s*(?:\[[^\]]*\])?\s*\{([^}]+)\}")
COMMENT_RE = re.compile(r"(?m)(?<!\\)%.*$")
MISSING_CITE_RE = re.compile(r"citation\s+([^\s]+)\s+not found", re.IGNORECASE)


def find_pandoc():
    """優先尋找 PATH 中的 pandoc，找不到時回退使用程式同資料夾的 pandoc.exe。"""
    exe = shutil.which("pandoc")
    if exe:
        return exe
    local = os.path.join(APP_DIR, "pandoc.exe" if os.name == "nt" else "pandoc")
    return local if os.path.isfile(local) else None


def extract_missing_citations(stderr_text):
    """從 Pandoc stderr 解析找不到的文獻引用 key（去重並保留順序）。"""
    missing = []
    for m in MISSING_CITE_RE.finditer(stderr_text or ""):
        key = m.group(1).strip()
        if key and key not in missing:
            missing.append(key)
    return missing


def read_tex(tex_path):
    """讀取 .tex 內容並移除註解（未跳脫的 %），避免註解中的指令被誤判。"""
    try:
        with open(tex_path, "r", encoding="utf-8", errors="replace") as f:
            return COMMENT_RE.sub("", f.read())
    except OSError:
        return ""


def detect_bib_files(tex_path):
    """依 \\bibliography{} 指令找出 .bib；找不到時回退使用同資料夾的 references.bib。"""
    tex_dir = os.path.dirname(tex_path)
    found = []
    for match in BIB_CMD_RE.finditer(read_tex(tex_path)):
        for name in match.group(1).split(","):
            name = name.strip()
            if not name:
                continue
            if not name.lower().endswith(".bib"):
                name += ".bib"
            candidate = os.path.normpath(os.path.join(tex_dir, name))
            if os.path.isfile(candidate) and candidate not in found:
                found.append(candidate)
    if not found:
        fallback = os.path.normpath(os.path.join(tex_dir, "references.bib"))
        if os.path.isfile(fallback):
            found.append(fallback)
    return found


def has_citations(tex_path):
    return bool(CITE_RE.search(read_tex(tex_path)))


def build_pandoc_command(
    tex_path, docx_path, bib_files=(), csl_path="", template_path="",
    ref_title="", bilingual_apa=True, extra_resource_dirs=(),
):
    """組合 pandoc 指令。有 .bib 時啟用 --citeproc，並預設套用 APA 7th 與中英文混排過濾器。"""
    tex_dir = os.path.dirname(tex_path)
    res_dirs = []
    for d in (tex_dir, *extra_resource_dirs, "."):
        if d and d not in res_dirs:
            res_dirs.append(d)
    pandoc_bin = find_pandoc() or "pandoc"
    cmd = [
        pandoc_bin, tex_path,
        "-f", "latex", "-t", "docx",
        "-o", docx_path,
        f"--resource-path={os.pathsep.join(res_dirs)}",
    ]
    if bib_files:
        cmd.append("--citeproc")
        cmd.extend(f"--bibliography={bib}" for bib in bib_files)
        effective_csl = csl_path or (DEFAULT_CSL if os.path.isfile(DEFAULT_CSL) else "")
        if effective_csl:
            cmd.append(f"--csl={effective_csl}")
        if bilingual_apa and os.path.isfile(BILINGUAL_LUA):
            cmd.append(f"--lua-filter={BILINGUAL_LUA}")
        if ref_title:
            cmd.append(f"--metadata=reference-section-title:{ref_title}")
    if template_path:
        cmd.append(f"--reference-doc={template_path}")
    return cmd


BEGIN_DOC_RE = re.compile(r"\\begin\{document\}")
END_DOC_RE = re.compile(r"\\end\{document\}")


def merge_tex_files(tex_paths, output_tex_path):
    """依清單順序合併多個 .tex 為單一 .tex 檔，同時相容純章節片段與完整 LaTeX 文件。"""
    raw_list = []
    for p in tex_paths:
        with open(p, "r", encoding="utf-8", errors="replace") as f:
            raw_list.append((p, f.read()))

    has_full_doc = any(BEGIN_DOC_RE.search(txt) for _, txt in raw_list)
    preamble = ""
    bib_cmds = []
    body_parts = []

    for idx, (p, txt) in enumerate(raw_list, 1):
        fname = os.path.basename(p)
        m_begin = BEGIN_DOC_RE.search(txt)
        m_end = END_DOC_RE.search(txt)
        if has_full_doc:
            if m_begin and not preamble:
                preamble = txt[:m_begin.end()].rstrip()
            if m_begin:
                body = txt[m_begin.end():m_end.start() if m_end else len(txt)]
            else:
                body = txt[:m_end.start()] if m_end else txt
            # 抽離單章尾端的 \bibliography{} 避免在合併文中重複出現
            for bm in BIB_CMD_RE.finditer(body):
                cmd_str = bm.group(0).strip()
                if cmd_str not in bib_cmds:
                    bib_cmds.append(cmd_str)
            body = BIB_CMD_RE.sub("", body).strip()
        else:
            body = txt.strip()
        body_parts.append(f"% ===== 合併來源 {idx}：{fname} =====\n{body}")

    if has_full_doc:
        sections = [preamble] + body_parts
        if bib_cmds:
            sections.append("\n".join(bib_cmds))
        sections.append("\\end{document}")
        merged = "\n\n".join(sections) + "\n"
    else:
        merged = "\n\n".join(body_parts) + "\n"

    os.makedirs(os.path.dirname(output_tex_path) or ".", exist_ok=True)
    with open(output_tex_path, "w", encoding="utf-8") as f:
        f.write(merged)
    return output_tex_path


def docx_has_bibliography(docx_path, title):
    """驗證輸出的 Word 內是否含參考文獻區段標題。"""
    try:
        with zipfile.ZipFile(docx_path) as z:
            xml = z.read("word/document.xml").decode("utf-8", errors="ignore")
    except (OSError, KeyError, zipfile.BadZipFile):
        return False
    return title in xml


def get_pandoc_version():
    pandoc_bin = find_pandoc()
    if not pandoc_bin:
        return None
    try:
        out = subprocess.run(
            [pandoc_bin, "--version"], capture_output=True, text=True,
            encoding="utf-8", errors="replace", creationflags=CREATE_NO_WINDOW,
        )
        first = out.stdout.splitlines()[0].strip() if out.stdout else ""
        return first or None
    except Exception:
        return None


def pandoc_major_minor(version_line):
    m = re.search(r"(\d+)\.(\d+)", version_line or "")
    return (int(m.group(1)), int(m.group(2))) if m else None


# ---------- 版面與各階層格式預設值（取自 1-3張-20261130.docx 原檔 XML） ----------
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W_TAG = f"{{{W_NS}}}"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
M_TAG = f"{{{M_NS}}}"
TALL_MATH_TAGS = (f"{M_TAG}f", f"{M_TAG}nary", f"{M_TAG}m", f"{M_TAG}rad", f"{M_TAG}limUpp", f"{M_TAG}limLow")
XMLNS_RE = re.compile(rb'xmlns:([A-Za-z0-9_.-]+)="([^"]+)"')
NUMBERED_PARA_RE = re.compile(r"^\s*[一二三四五六七八九十百千]+、")

PAPER_SIZES_TWIPS = {
    "Letter (21.59×27.94 cm)": (12240, 15840),
    "A4 (21.0×29.7 cm)": (11906, 16838),
}
ALIGN_TO_OOXML = {
    "靠左": "left",
    "置中": "center",
    "靠右": "right",
    "左右對齊": "both",
}
LINE_RULES = ("固定行高 (pt)", "倍數行高")

HIERARCHY_LABELS = [
    ("h1", "章標題 (Heading 1)"),
    ("h2", "節標題 (Heading 2)"),
    ("h3", "小標題 (Heading 3 / 壹、貳)"),
    ("body", "一般正文 (Normal)"),
    ("numbered", "條列段落 (一、二、三)"),
    ("bib", "參考文獻 (Bibliography)"),
]

CAPTION_NUM_FORMATS = (
    "章.序號（表 1.1 / 圖 1.1）",
    "章-序號（表 1-1 / 圖 1-1）",
    "全文流水號（表 1 / 圖 1）",
)
ZH_DIGIT_MAP = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
CHAPTER_NUM_RE = re.compile(r"第\s*([0-9]+|[一二三四五六七八九十]+)\s*章")
EXISTING_TBL_LBL_RE = re.compile(r"^\s*表\s*[0-9]+(?:[.\-][0-9]+)?")
EXISTING_FIG_LBL_RE = re.compile(r"^\s*圖\s*[0-9]+(?:[.\-][0-9]+)?")

# 預設數值直接對應 1-3張-20261130.docx 原始 XML 規格
DEFAULT_LAYOUT_SETTINGS = {
    "enabled": True,
    "math_single_space": True,
    "table_figure": {
        "no_table_indent": True,
        "auto_caption_num": True,
        "num_format": "章.序號（表 1.1 / 圖 1.1）",
        "tbl_label_bold": True,
        "tbl_label_italic": False,
        "tbl_title_bold": False,
        "tbl_title_italic": True,
        "fig_label_bold": True,
        "fig_label_italic": False,
        "fig_title_bold": False,
        "fig_title_italic": True,
    },
    "page": {
        "paper_size": "Letter (21.59×27.94 cm)",
        "orientation": "直向",
        "margin_top_cm": 3.0,
        "margin_bottom_cm": 2.0,
        "margin_left_cm": 3.0,
        "margin_right_cm": 3.0,
        "header_cm": 1.27,
        "footer_cm": 1.27,
    },
    "fonts": {
        "chinese": "標楷體",
        "english": "Times New Roman",
        "color_hex": "000000",
    },
    "levels": {
        "h1": {
            "size_pt": 20.0, "bold": True, "align": "置中",
            "left_pt": 0.0, "first_line_pt": 0.0,
            "before_pt": 12.0, "after_pt": 12.0,
            "line_rule": "倍數行高", "line_val": 2.0,
        },
        "h2": {
            "size_pt": 18.0, "bold": True, "align": "置中",
            "left_pt": 0.0, "first_line_pt": 0.0,
            "before_pt": 12.0, "after_pt": 12.0,
            "line_rule": "倍數行高", "line_val": 2.0,
        },
        "h3": {
            "size_pt": 16.0, "bold": True, "align": "靠左",
            "left_pt": 0.0, "first_line_pt": 0.0,
            "before_pt": 12.0, "after_pt": 12.0,
            "line_rule": "倍數行高", "line_val": 2.0,
        },
        "body": {
            "size_pt": 14.0, "bold": False, "align": "靠左",
            "left_pt": 0.0, "first_line_pt": 24.0,
            "before_pt": 0.0, "after_pt": 0.0,
            "line_rule": "固定行高 (pt)", "line_val": 26.0,
        },
        "numbered": {
            "size_pt": 14.0, "bold": False, "align": "靠左",
            "left_pt": 0.0, "first_line_pt": 0.0,
            "before_pt": 12.0, "after_pt": 12.0,
            "line_rule": "固定行高 (pt)", "line_val": 26.0,
        },
        "bib": {
            "size_pt": 14.0, "bold": False, "align": "靠左",
            "left_pt": 28.0, "first_line_pt": -28.0,
            "before_pt": 0.0, "after_pt": 0.0,
            "line_rule": "倍數行高", "line_val": 2.0,
        },
    },
}


def _cm_to_twips(cm):
    return str(int(round(float(cm) * 566.929133858)))


def _pt_to_twips(pt):
    return str(int(round(float(pt) * 20.0)))


def _pt_to_half_pt(pt):
    return str(int(round(float(pt) * 2.0)))


def _register_xml_namespaces(xml_bytes):
    """保留原始 OOXML 所有命名空間前綴，避免 ElementTree 改寫為 ns0/ns1。"""
    for prefix, uri in XMLNS_RE.findall(xml_bytes):
        try:
            ET.register_namespace(prefix.decode("utf-8"), uri.decode("utf-8"))
        except Exception:  # noqa: BLE001
            pass


def _find_or_create(parent, tag_name):
    el = parent.find(f"{W_TAG}{tag_name}")
    if el is None:
        el = ET.SubElement(parent, f"{W_TAG}{tag_name}")
    return el


def _set_rpr_font(rpr, zh_font, en_font, size_pt, bold, color_hex="000000",
                  keep_existing_bold=False, skip_font_family=False, skip_color=False,
                  italic=None):
    if not skip_font_family:
        rfonts = _find_or_create(rpr, "rFonts")
        for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            rfonts.attrib.pop(f"{W_TAG}{attr}", None)
        rfonts.set(f"{W_TAG}ascii", en_font)
        rfonts.set(f"{W_TAG}hAnsi", en_font)
        rfonts.set(f"{W_TAG}cs", en_font)
        rfonts.set(f"{W_TAG}eastAsia", zh_font)

    half_pt = _pt_to_half_pt(size_pt)
    _find_or_create(rpr, "sz").set(f"{W_TAG}val", half_pt)
    _find_or_create(rpr, "szCs").set(f"{W_TAG}val", half_pt)

    if not keep_existing_bold:
        for btag in ("b", "bCs"):
            existing = rpr.find(f"{W_TAG}{btag}")
            if bold:
                if existing is None:
                    ET.SubElement(rpr, f"{W_TAG}{btag}")
                else:
                    existing.attrib.pop(f"{W_TAG}val", None)
            elif existing is not None:
                rpr.remove(existing)

    if italic is not None:
        for itag in ("i", "iCs"):
            existing = rpr.find(f"{W_TAG}{itag}")
            if italic:
                if existing is None:
                    ET.SubElement(rpr, f"{W_TAG}{itag}")
                else:
                    existing.attrib.pop(f"{W_TAG}val", None)
            elif existing is not None:
                rpr.remove(existing)

    if not skip_color and color_hex:
        col = _find_or_create(rpr, "color")
        for attr in ("themeColor", "themeShade", "themeTint"):
            col.attrib.pop(f"{W_TAG}{attr}", None)
        col.set(f"{W_TAG}val", color_hex)

    lang = _find_or_create(rpr, "lang")
    lang.set(f"{W_TAG}eastAsia", "zh-TW")


def _set_ppr_layout(ppr, spec, outline_lvl=None, keep_next=False):
    spacing = _find_or_create(ppr, "spacing")
    spacing.set(f"{W_TAG}before", _pt_to_twips(spec["before_pt"]))
    spacing.set(f"{W_TAG}after", _pt_to_twips(spec["after_pt"]))
    if spec["line_rule"] == "固定行高 (pt)":
        spacing.set(f"{W_TAG}line", _pt_to_twips(spec["line_val"]))
        spacing.set(f"{W_TAG}lineRule", "exact")
    else:
        spacing.set(f"{W_TAG}line", str(int(round(float(spec["line_val"]) * 240.0))))
        spacing.set(f"{W_TAG}lineRule", "auto")

    ind = _find_or_create(ppr, "ind")
    for attr in ("left", "right", "firstLine", "hanging", "firstLineChars", "leftChars"):
        ind.attrib.pop(f"{W_TAG}{attr}", None)
    left_pt = float(spec["left_pt"])
    first_pt = float(spec["first_line_pt"])
    ind.set(f"{W_TAG}left", _pt_to_twips(max(0.0, left_pt)))
    ind.set(f"{W_TAG}right", "0")
    if first_pt < 0:
        ind.set(f"{W_TAG}hanging", _pt_to_twips(abs(first_pt)))
    elif first_pt > 0:
        ind.set(f"{W_TAG}firstLine", _pt_to_twips(first_pt))
    else:
        ind.set(f"{W_TAG}firstLine", "0")

    jc = _find_or_create(ppr, "jc")
    jc.set(f"{W_TAG}val", ALIGN_TO_OOXML.get(spec["align"], "left"))

    if outline_lvl is not None:
        _find_or_create(ppr, "outlineLvl").set(f"{W_TAG}val", str(outline_lvl))
    if keep_next:
        _find_or_create(ppr, "keepNext")
        _find_or_create(ppr, "keepLines")


def _update_styles_xml(styles_bytes, cfg):
    _register_xml_namespaces(styles_bytes)
    root = ET.fromstring(styles_bytes)
    zh_font = cfg["fonts"]["chinese"]
    en_font = cfg["fonts"]["english"]
    color_hex = cfg["fonts"].get("color_hex", "000000")
    levels = cfg["levels"]

    # 更新 docDefaults
    doc_defaults = _find_or_create(root, "docDefaults")
    rpr_def = _find_or_create(_find_or_create(doc_defaults, "rPrDefault"), "rPr")
    _set_rpr_font(rpr_def, zh_font, en_font, levels["body"]["size_pt"], False, color_hex)

    style_map = {
        "Normal": ("body", None, False),
        "BodyText": ("body", None, False),
        "FirstParagraph": ("body", None, False),
        "Heading1": ("h1", 0, True),
        "Heading2": ("h2", 1, True),
        "Heading3": ("h3", 2, True),
        "Bibliography": ("bib", None, False),
    }
    no_tbl_ind = cfg.get("table_figure", {}).get("no_table_indent", True)
    compact_spec = copy.deepcopy(levels["body"])
    if no_tbl_ind:
        compact_spec.update({
            "left_pt": 0.0, "first_line_pt": 0.0,
            "before_pt": 0.0, "after_pt": 0.0,
            "line_rule": "倍數行高", "line_val": 1.0,
        })

    for st in root.findall(f"{W_TAG}style"):
        sid = st.get(f"{W_TAG}styleId")
        if sid == "Compact":
            ppr = _find_or_create(st, "pPr")
            _set_ppr_layout(ppr, compact_spec)
            rpr = _find_or_create(st, "rPr")
            _set_rpr_font(rpr, zh_font, en_font, compact_spec["size_pt"], False, color_hex)
            continue
        if sid not in style_map:
            continue
        lvl_key, outline_lvl, keep_next = style_map[sid]
        spec = levels[lvl_key]
        ppr = _find_or_create(st, "pPr")
        _set_ppr_layout(ppr, spec, outline_lvl=outline_lvl, keep_next=keep_next)
        rpr = _find_or_create(st, "rPr")
        _set_rpr_font(rpr, zh_font, en_font, spec["size_pt"], spec["bold"], color_hex)

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _update_document_xml(doc_bytes, cfg):
    _register_xml_namespaces(doc_bytes)
    root = ET.fromstring(doc_bytes)
    page = cfg["page"]
    zh_font = cfg["fonts"]["chinese"]
    en_font = cfg["fonts"]["english"]
    color_hex = cfg["fonts"].get("color_hex", "000000")
    levels = cfg["levels"]

    # 1. 頁面大小與邊界
    pw, ph = PAPER_SIZES_TWIPS.get(page["paper_size"], (12240, 15840))
    landscape = page["orientation"] == "橫向"
    if landscape:
        pw, ph = ph, pw

    for sect in root.findall(f".//{W_TAG}sectPr"):
        pg_sz = _find_or_create(sect, "pgSz")
        pg_sz.set(f"{W_TAG}w", str(pw))
        pg_sz.set(f"{W_TAG}h", str(ph))
        if landscape:
            pg_sz.set(f"{W_TAG}orient", "landscape")
        else:
            pg_sz.attrib.pop(f"{W_TAG}orient", None)

        pg_mar = _find_or_create(sect, "pgMar")
        pg_mar.set(f"{W_TAG}top", _cm_to_twips(page["margin_top_cm"]))
        pg_mar.set(f"{W_TAG}bottom", _cm_to_twips(page["margin_bottom_cm"]))
        pg_mar.set(f"{W_TAG}left", _cm_to_twips(page["margin_left_cm"]))
        pg_mar.set(f"{W_TAG}right", _cm_to_twips(page["margin_right_cm"]))
        pg_mar.set(f"{W_TAG}header", _cm_to_twips(page["header_cm"]))
        pg_mar.set(f"{W_TAG}footer", _cm_to_twips(page["footer_cm"]))
        pg_mar.set(f"{W_TAG}gutter", "0")

    # 2. 逐段套用段落與字體格式（含條列段落偵測、表格去縮排與 APA 圖表標題編號）
    tf_cfg = cfg.get("table_figure", DEFAULT_LAYOUT_SETTINGS["table_figure"])
    no_tbl_ind = tf_cfg.get("no_table_indent", True)
    auto_cap_num = tf_cfg.get("auto_caption_num", True)
    cap_fmt = tf_cfg.get("num_format", CAPTION_NUM_FORMATS[0])
    cap_size = levels["body"]["size_pt"]

    def _parse_chap_num(heading_txt, current):
        m = CHAPTER_NUM_RE.search(heading_txt)
        if m:
            tok = m.group(1)
            if tok.isdigit():
                return int(tok)
            if tok in ZH_DIGIT_MAP:
                return ZH_DIGIT_MAP[tok]
        return current + 1

    def _format_cap_label(prefix, chap_n, in_chap_n, total_n):
        if "章-序號" in cap_fmt:
            return f"{prefix} {max(1, chap_n)}-{in_chap_n}"
        if "全文流水號" in cap_fmt:
            return f"{prefix} {total_n}"
        return f"{prefix} {max(1, chap_n)}.{in_chap_n}"

    def _make_caption_label_para(label_text, bold_on, italic_on, style_id):
        np = ET.Element(f"{W_TAG}p")
        nppr = ET.SubElement(np, f"{W_TAG}pPr")
        ET.SubElement(nppr, f"{W_TAG}pStyle").set(f"{W_TAG}val", style_id)
        lbl_spec = {
            "align": "靠左", "left_pt": 0.0, "first_line_pt": 0.0,
            "before_pt": 6.0, "after_pt": 0.0,
            "line_rule": "倍數行高", "line_val": 1.0,
        }
        _set_ppr_layout(nppr, lbl_spec, keep_next=True)
        nrpr = _find_or_create(nppr, "rPr")
        _set_rpr_font(nrpr, zh_font, en_font, cap_size, bold_on, color_hex, italic=italic_on)
        nr = ET.SubElement(np, f"{W_TAG}r")
        rrpr = ET.SubElement(nr, f"{W_TAG}rPr")
        _set_rpr_font(rrpr, zh_font, en_font, cap_size, bold_on, color_hex, italic=italic_on)
        nt = ET.SubElement(nr, f"{W_TAG}t")
        nt.text = label_text
        return np

    body = root.find(f"{W_TAG}body")
    if body is not None:
        chap_num = 0
        tbl_in_chap = tbl_total = 0
        fig_in_chap = fig_total = 0

        # 走訪頂層子節點（保留順序以支援在 TableCaption / ImageCaption 上方插入編號列）
        for child in list(body):
            # 2a. 表格內儲存格：取消縮排與凸排，改單行間距
            if child.tag == f"{W_TAG}tbl":
                if no_tbl_ind:
                    for cp in child.findall(f".//{W_TAG}p"):
                        cppr = cp.find(f"{W_TAG}pPr")
                        if cppr is None:
                            cppr = ET.Element(f"{W_TAG}pPr")
                            cp.insert(0, cppr)
                        ind = _find_or_create(cppr, "ind")
                        for attr in ("left", "right", "firstLine", "hanging", "firstLineChars", "leftChars"):
                            ind.attrib.pop(f"{W_TAG}{attr}", None)
                        ind.set(f"{W_TAG}left", "0")
                        ind.set(f"{W_TAG}right", "0")
                        ind.set(f"{W_TAG}firstLine", "0")
                        sp = _find_or_create(cppr, "spacing")
                        sp.set(f"{W_TAG}before", "0")
                        sp.set(f"{W_TAG}after", "0")
                        sp.set(f"{W_TAG}line", "240")
                        sp.set(f"{W_TAG}lineRule", "auto")
                        for r in cp.findall(f".//{W_TAG}r"):
                            rpr = r.find(f"{W_TAG}rPr")
                            if rpr is None:
                                rpr = ET.Element(f"{W_TAG}rPr")
                                r.insert(0, rpr)
                            _set_rpr_font(
                                rpr, zh_font, en_font, cap_size, False, color_hex,
                                keep_existing_bold=True,
                            )
                continue

            if child.tag != f"{W_TAG}p":
                continue

            p = child
            ppr = p.find(f"{W_TAG}pPr")
            pstyle = ppr.find(f"{W_TAG}pStyle") if ppr is not None else None
            sid = pstyle.get(f"{W_TAG}val") if pstyle is not None else ""
            text = "".join(t.text or "" for t in p.findall(f".//{W_TAG}t"))

            # 2b. 表標題 / 圖標題（APA 格式：編號獨佔一行在標題上方，粗體／斜體可自訂）
            if sid in ("TableCaption", "ImageCaption", "Caption"):
                is_table_cap = (sid == "TableCaption")
                if is_table_cap:
                    tbl_in_chap += 1
                    tbl_total += 1
                    lbl_bold = bool(tf_cfg.get("tbl_label_bold", True))
                    lbl_italic = bool(tf_cfg.get("tbl_label_italic", False))
                    ttl_bold = bool(tf_cfg.get("tbl_title_bold", False))
                    ttl_italic = bool(tf_cfg.get("tbl_title_italic", True))
                    has_existing = bool(EXISTING_TBL_LBL_RE.match(text))
                    lbl_text = _format_cap_label("表", chap_num, tbl_in_chap, tbl_total)
                else:
                    fig_in_chap += 1
                    fig_total += 1
                    lbl_bold = bool(tf_cfg.get("fig_label_bold", True))
                    lbl_italic = bool(tf_cfg.get("fig_label_italic", False))
                    ttl_bold = bool(tf_cfg.get("fig_title_bold", False))
                    ttl_italic = bool(tf_cfg.get("fig_title_italic", True))
                    has_existing = bool(EXISTING_FIG_LBL_RE.match(text))
                    lbl_text = _format_cap_label("圖", chap_num, fig_in_chap, fig_total)

                if auto_cap_num and not has_existing:
                    lbl_p = _make_caption_label_para(lbl_text, lbl_bold, lbl_italic, sid)
                    body.insert(list(body).index(p), lbl_p)

                if ppr is None:
                    ppr = ET.Element(f"{W_TAG}pPr")
                    p.insert(0, ppr)
                cap_spec = {
                    "align": "靠左", "left_pt": 0.0, "first_line_pt": 0.0,
                    "before_pt": 0.0 if (auto_cap_num and not has_existing) else 6.0,
                    "after_pt": 3.0,
                    "line_rule": "倍數行高", "line_val": 1.0,
                }
                _set_ppr_layout(ppr, cap_spec, keep_next=is_table_cap)
                p_rpr = _find_or_create(ppr, "rPr")
                _set_rpr_font(p_rpr, zh_font, en_font, cap_size, ttl_bold, color_hex, italic=ttl_italic)
                for r in p.findall(f".//{W_TAG}r"):
                    rpr = r.find(f"{W_TAG}rPr")
                    if rpr is None:
                        rpr = ET.Element(f"{W_TAG}rPr")
                        r.insert(0, rpr)
                    _set_rpr_font(rpr, zh_font, en_font, cap_size, ttl_bold, color_hex, italic=ttl_italic)
                continue

            if sid == "Heading1":
                lvl_key = "h1"
                if text.strip() not in (REF_TITLE_ZH, REF_TITLE_DEFAULT):
                    chap_num = _parse_chap_num(text, chap_num)
                    tbl_in_chap = 0
                    fig_in_chap = 0
            elif sid == "Heading2":
                lvl_key = "h2"
            elif sid == "Heading3":
                lvl_key = "h3"
            elif sid == "Bibliography":
                lvl_key = "bib"
            elif sid in ("", "Normal", "BodyText", "FirstParagraph", "Compact"):
                lvl_key = "numbered" if NUMBERED_PARA_RE.match(text) else "body"
            else:
                continue

            spec = levels[lvl_key]
            if ppr is None:
                ppr = ET.Element(f"{W_TAG}pPr")
                p.insert(0, ppr)
            outline_lvl = {"h1": 0, "h2": 1, "h3": 2}.get(lvl_key)
            _set_ppr_layout(ppr, spec, outline_lvl=outline_lvl, keep_next=(lvl_key in ("h1", "h2", "h3")))

            # 含獨立公式或大型行內公式（分數／加總／矩陣／根號）的段落自動改為單行間距，避免固定行高裁切公式
            if cfg.get("math_single_space", True):
                has_display_math = p.find(f".//{M_TAG}oMathPara") is not None
                has_tall_inline_math = (
                    not has_display_math
                    and p.find(f".//{M_TAG}oMath") is not None
                    and any(p.find(f".//{tag}") is not None for tag in TALL_MATH_TAGS)
                )
                if has_display_math or has_tall_inline_math:
                    sp = _find_or_create(ppr, "spacing")
                    sp.set(f"{W_TAG}line", "240")
                    sp.set(f"{W_TAG}lineRule", "auto")
                if has_display_math:
                    ind = _find_or_create(ppr, "ind")
                    ind.set(f"{W_TAG}left", "0")
                    ind.set(f"{W_TAG}firstLine", "0")

            p_rpr = _find_or_create(ppr, "rPr")
            _set_rpr_font(p_rpr, zh_font, en_font, spec["size_pt"], spec["bold"], color_hex)

            # 更新該段落內所有文字 run（保留斜體與 VerbatimChar 等寬字型）
            for r in p.findall(f".//{W_TAG}r"):
                rpr = r.find(f"{W_TAG}rPr")
                rstyle = rpr.find(f"{W_TAG}rStyle") if rpr is not None else None
                rsid = rstyle.get(f"{W_TAG}val") if rstyle is not None else ""
                is_code = rsid in ("VerbatimChar", "SourceCode")
                is_link = rsid == "Hyperlink"
                if rpr is None:
                    rpr = ET.Element(f"{W_TAG}rPr")
                    r.insert(0, rpr)
                _set_rpr_font(
                    rpr, zh_font, en_font, spec["size_pt"], spec["bold"], color_hex,
                    keep_existing_bold=(lvl_key not in ("h1", "h2", "h3")),
                    skip_font_family=is_code,
                    skip_color=is_link,
                )

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


DEFAULT_FRONT_MATTER = {
    "gen_cover": False,
    "gen_toc": False,
    "gen_lot": False,
    "gen_lof": False,
    "school_dept": "學校系所名稱",
    "school_size_pt": 20.0,
    "program": "碩士在職專班",
    "program_size_pt": 20.0,
    "degree_type": "碩士論文",
    "degree_size_pt": 20.0,
    "advisor": "指導教授：○○○ 博士",
    "advisor_size_pt": 18.0,
    "title_zh": "論文中文題目",
    "title_zh_size_pt": 24.0,
    "title_zh_bold": True,
    "title_en": "",
    "title_en_size_pt": 14.0,
    "author": "研究生：○○○ 撰",
    "author_size_pt": 18.0,
    "date": "中華民國 115 年 12 月",
    "date_size_pt": 20.0,
    "toc_title_size_pt": 20.0,
    "toc_body_size_pt": 14.0,
}


def _make_cover_para(text, zh_font, en_font, size_pt, bold=False, before_pt=0.0, after_pt=0.0,
                     line_val=1.5, page_break_after=False):
    p = ET.Element(f"{W_TAG}p")
    ppr = ET.SubElement(p, f"{W_TAG}pPr")
    spec = {
        "align": "置中", "left_pt": 0.0, "first_line_pt": 0.0,
        "before_pt": before_pt, "after_pt": after_pt,
        "line_rule": "倍數行高", "line_val": line_val,
    }
    _set_ppr_layout(ppr, spec)
    prpr = _find_or_create(ppr, "rPr")
    _set_rpr_font(prpr, zh_font, en_font, size_pt, bold, "000000")
    r = ET.SubElement(p, f"{W_TAG}r")
    rrpr = ET.SubElement(r, f"{W_TAG}rPr")
    _set_rpr_font(rrpr, zh_font, en_font, size_pt, bold, "000000")
    t = ET.SubElement(r, f"{W_TAG}t")
    if text.startswith(" ") or text.endswith(" "):
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    if page_break_after:
        br_r = ET.SubElement(p, f"{W_TAG}r")
        ET.SubElement(br_r, f"{W_TAG}br").set(f"{W_TAG}type", "page")
    return p


def _make_page_break_para():
    p = ET.Element(f"{W_TAG}p")
    r = ET.SubElement(p, f"{W_TAG}r")
    ET.SubElement(r, f"{W_TAG}br").set(f"{W_TAG}type", "page")
    return p


def _make_toc_field_para(instr_text, placeholder, zh_font, en_font, size_pt):
    p = ET.Element(f"{W_TAG}p")
    ppr = ET.SubElement(p, f"{W_TAG}pPr")
    spec = {
        "align": "靠左", "left_pt": 0.0, "first_line_pt": 0.0,
        "before_pt": 0.0, "after_pt": 0.0,
        "line_rule": "倍數行高", "line_val": 1.5,
    }
    _set_ppr_layout(ppr, spec)

    def _r_with_font():
        r = ET.SubElement(p, f"{W_TAG}r")
        rrpr = ET.SubElement(r, f"{W_TAG}rPr")
        _set_rpr_font(rrpr, zh_font, en_font, size_pt, False, "000000")
        return r

    r_begin = _r_with_font()
    fc_begin = ET.SubElement(r_begin, f"{W_TAG}fldChar")
    fc_begin.set(f"{W_TAG}fldCharType", "begin")
    fc_begin.set(f"{W_TAG}dirty", "true")

    r_instr = _r_with_font()
    it = ET.SubElement(r_instr, f"{W_TAG}instrText")
    it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    it.text = f" {instr_text} "

    r_sep = _r_with_font()
    ET.SubElement(r_sep, f"{W_TAG}fldChar").set(f"{W_TAG}fldCharType", "separate")

    r_ph = _r_with_font()
    pt = ET.SubElement(r_ph, f"{W_TAG}t")
    pt.text = placeholder

    r_end = _r_with_font()
    ET.SubElement(r_end, f"{W_TAG}fldChar").set(f"{W_TAG}fldCharType", "end")
    return p


def _enable_update_fields_xml(settings_bytes):
    _register_xml_namespaces(settings_bytes)
    root = ET.fromstring(settings_bytes)
    uf = root.find(f"{W_TAG}updateFields")
    if uf is None:
        uf = ET.SubElement(root, f"{W_TAG}updateFields")
    uf.set(f"{W_TAG}val", "true")
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _make_tc_field_runs(entry_text, flag_char, level=1):
    """建立 Word TC（目錄項目）功能變數 runs，供表次 (\\f t) 與圖次 (\\f f) 100% 精準抓取。
    注意：TC 欄位本身在 Word 中即為不可見項目，不可加上 w:vanish，否則 Word 更新目錄時會忽略。
    """
    safe = entry_text.replace("\\", "\\\\").replace('"', '\\"')
    runs = []

    r1 = ET.Element(f"{W_TAG}r")
    ET.SubElement(r1, f"{W_TAG}fldChar").set(f"{W_TAG}fldCharType", "begin")
    runs.append(r1)

    r2 = ET.Element(f"{W_TAG}r")
    it = ET.SubElement(r2, f"{W_TAG}instrText")
    it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    it.text = f' TC "{safe}" \\f {flag_char} \\l "{level}" '
    runs.append(r2)

    r3 = ET.Element(f"{W_TAG}r")
    ET.SubElement(r3, f"{W_TAG}fldChar").set(f"{W_TAG}fldCharType", "end")
    runs.append(r3)
    return runs


def _update_toc_styles_xml(styles_bytes, zh_font, en_font, toc_size_pt, content_width_twips=8838):
    """確保 word/styles.xml 具備 TOC1/TOC2/TOC3 樣式，含右對齊前導點定位點以正確顯示頁碼。"""
    _register_xml_namespaces(styles_bytes)
    root = ET.fromstring(styles_bytes)
    toc_defs = [
        ("TOC1", "toc 1", 0.0),
        ("TOC2", "toc 2", 42.0),
        ("TOC3", "toc 3", 70.0),
    ]
    existing_by_id = {st.get(f"{W_TAG}styleId"): st for st in root.findall(f"{W_TAG}style")}

    for sid, cname, indent_pt in toc_defs:
        st = existing_by_id.get(sid)
        if st is None:
            st = ET.SubElement(root, f"{W_TAG}style")
            st.set(f"{W_TAG}type", "paragraph")
            st.set(f"{W_TAG}styleId", sid)
            ET.SubElement(st, f"{W_TAG}name").set(f"{W_TAG}val", cname)
            ET.SubElement(st, f"{W_TAG}basedOn").set(f"{W_TAG}val", "Normal")
            ET.SubElement(st, f"{W_TAG}autoRedefine")
        ppr = _find_or_create(st, "pPr")
        spec = {
            "align": "靠左", "left_pt": indent_pt, "first_line_pt": 0.0,
            "before_pt": 0.0, "after_pt": 2.0,
            "line_rule": "倍數行高", "line_val": 1.5,
        }
        _set_ppr_layout(ppr, spec)
        tabs = _find_or_create(ppr, "tabs")
        for old_tab in list(tabs):
            tabs.remove(old_tab)
        tab = ET.SubElement(tabs, f"{W_TAG}tab")
        tab.set(f"{W_TAG}val", "right")
        tab.set(f"{W_TAG}leader", "dot")
        tab.set(f"{W_TAG}pos", str(int(content_width_twips)))
        rpr = _find_or_create(st, "rPr")
        _set_rpr_font(rpr, zh_font, en_font, toc_size_pt, False, "000000")
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _inject_caption_tc_fields(body, gen_lot, gen_lof):
    """掃描內文中的表標題與圖標題，注入隱藏 TC 功能變數（合併兩行式 APA 編號與標題為單行項目）。"""
    if not (gen_lot or gen_lof):
        return
    children = list(body)
    n = len(children)
    i = 0
    while i < n:
        el = children[i]
        if el.tag != f"{W_TAG}p":
            i += 1
            continue
        ps = el.find(f"{W_TAG}pPr/{W_TAG}pStyle")
        sid = ps.get(f"{W_TAG}val") if ps is not None else ""
        txt = "".join(t.text or "" for t in el.findall(f".//{W_TAG}t")).strip()

        if gen_lot and sid == "TableCaption" and txt:
            # 若為兩行式 APA（本段僅「表 X.Y」，下一段為同為 TableCaption 的標題），合併為單一表次項目
            if i + 1 < n and children[i + 1].tag == f"{W_TAG}p":
                nps = children[i + 1].find(f"{W_TAG}pPr/{W_TAG}pStyle")
                nsid = nps.get(f"{W_TAG}val") if nps is not None else ""
                ntxt = "".join(t.text or "" for t in children[i + 1].findall(f".//{W_TAG}t")).strip()
                if nsid == "TableCaption" and ntxt and EXISTING_TBL_LBL_RE.fullmatch(txt):
                    for r in _make_tc_field_runs(f"{txt}　{ntxt}", "t", 1):
                        children[i + 1].append(r)
                    i += 2
                    continue
            for r in _make_tc_field_runs(txt, "t", 1):
                el.append(r)
        elif gen_lof and sid in ("ImageCaption", "Caption") and txt:
            if i + 1 < n and children[i + 1].tag == f"{W_TAG}p":
                nps = children[i + 1].find(f"{W_TAG}pPr/{W_TAG}pStyle")
                nsid = nps.get(f"{W_TAG}val") if nps is not None else ""
                ntxt = "".join(t.text or "" for t in children[i + 1].findall(f".//{W_TAG}t")).strip()
                if nsid in ("ImageCaption", "Caption") and ntxt and EXISTING_FIG_LBL_RE.fullmatch(txt):
                    for r in _make_tc_field_runs(f"{txt}　{ntxt}", "f", 1):
                        children[i + 1].append(r)
                    i += 2
                    continue
            for r in _make_tc_field_runs(txt, "f", 1):
                el.append(r)
        i += 1


def insert_front_matter_docx(docx_path, fm_cfg, layout_cfg=None):
    """依使用者勾選於 Word 文件最前方插入：論文封面、目次、表次、圖次（各自獨立一頁）。"""
    if not fm_cfg:
        return []
    gen_cover = bool(fm_cfg.get("gen_cover"))
    gen_toc = bool(fm_cfg.get("gen_toc"))
    gen_lot = bool(fm_cfg.get("gen_lot"))
    gen_lof = bool(fm_cfg.get("gen_lof"))
    if not (gen_cover or gen_toc or gen_lot or gen_lof):
        return []

    zh_font = (layout_cfg or {}).get("fonts", {}).get("chinese", "標楷體")
    en_font = (layout_cfg or {}).get("fonts", {}).get("english", "Times New Roman")
    toc_title_sz = float(fm_cfg.get("toc_title_size_pt", 20.0))
    toc_body_sz = float(fm_cfg.get("toc_body_size_pt", 14.0))

    front_nodes = []
    added_labels = []

    if gen_cover:
        added_labels.append("封面")
        if fm_cfg.get("school_dept", "").strip():
            front_nodes.append(_make_cover_para(
                fm_cfg["school_dept"].strip(), zh_font, en_font,
                float(fm_cfg.get("school_size_pt", 20.0)), bold=False, before_pt=18.0, after_pt=4.0,
            ))
        if fm_cfg.get("program", "").strip():
            front_nodes.append(_make_cover_para(
                fm_cfg["program"].strip(), zh_font, en_font,
                float(fm_cfg.get("program_size_pt", 20.0)), bold=False, before_pt=0.0, after_pt=4.0,
            ))
        if fm_cfg.get("degree_type", "").strip():
            front_nodes.append(_make_cover_para(
                fm_cfg["degree_type"].strip(), zh_font, en_font,
                float(fm_cfg.get("degree_size_pt", 20.0)), bold=False, before_pt=0.0, after_pt=0.0,
            ))
        if fm_cfg.get("advisor", "").strip():
            front_nodes.append(_make_cover_para(
                fm_cfg["advisor"].strip(), zh_font, en_font,
                float(fm_cfg.get("advisor_size_pt", 18.0)), bold=False, before_pt=48.0, after_pt=0.0,
            ))
        if fm_cfg.get("title_zh", "").strip():
            front_nodes.append(_make_cover_para(
                fm_cfg["title_zh"].strip(), zh_font, en_font,
                float(fm_cfg.get("title_zh_size_pt", 24.0)),
                bold=bool(fm_cfg.get("title_zh_bold", True)), before_pt=60.0, after_pt=8.0,
            ))
        if fm_cfg.get("title_en", "").strip():
            front_nodes.append(_make_cover_para(
                fm_cfg["title_en"].strip(), zh_font, en_font,
                float(fm_cfg.get("title_en_size_pt", 14.0)), bold=False, before_pt=4.0, after_pt=0.0,
            ))
        if fm_cfg.get("author", "").strip():
            front_nodes.append(_make_cover_para(
                fm_cfg["author"].strip(), zh_font, en_font,
                float(fm_cfg.get("author_size_pt", 18.0)), bold=False, before_pt=84.0, after_pt=12.0,
            ))
        if fm_cfg.get("date", "").strip():
            front_nodes.append(_make_cover_para(
                fm_cfg["date"].strip(), zh_font, en_font,
                float(fm_cfg.get("date_size_pt", 20.0)), bold=False, before_pt=18.0, after_pt=0.0,
            ))
        front_nodes.append(_make_page_break_para())

    if gen_toc:
        added_labels.append("目次")
        front_nodes.append(_make_cover_para("目次", zh_font, en_font, toc_title_sz, bold=True, before_pt=0.0, after_pt=12.0))
        front_nodes.append(_make_toc_field_para(
            'TOC \\o "1-3" \\h \\u',
            "（開啟 Word 提示更新功能變數時點「是」，或按右鍵→更新功能變數以顯示目次與頁碼）",
            zh_font, en_font, toc_body_sz,
        ))
        front_nodes.append(_make_page_break_para())

    if gen_lot:
        added_labels.append("表次")
        front_nodes.append(_make_cover_para("表次", zh_font, en_font, toc_title_sz, bold=True, before_pt=0.0, after_pt=12.0))
        front_nodes.append(_make_toc_field_para(
            'TOC \\f t \\h',
            "（開啟 Word 提示更新功能變數時點「是」，或按右鍵→更新功能變數以顯示表次與頁碼）",
            zh_font, en_font, toc_body_sz,
        ))
        front_nodes.append(_make_page_break_para())

    if gen_lof:
        added_labels.append("圖次")
        front_nodes.append(_make_cover_para("圖次", zh_font, en_font, toc_title_sz, bold=True, before_pt=0.0, after_pt=12.0))
        front_nodes.append(_make_toc_field_para(
            'TOC \\f f \\h',
            "（開啟 Word 提示更新功能變數時點「是」，或按右鍵→更新功能變數以顯示圖次與頁碼）",
            zh_font, en_font, toc_body_sz,
        ))
        front_nodes.append(_make_page_break_para())

    # 依頁面寬度與左右邊界計算 TOC 右對齊前導點位置
    page_cfg = (layout_cfg or {}).get("page", DEFAULT_LAYOUT_SETTINGS["page"])
    pw, ph = PAPER_SIZES_TWIPS.get(page_cfg.get("paper_size", ""), (12240, 15840))
    if page_cfg.get("orientation") == "橫向":
        pw = ph
    left_tw = int(_cm_to_twips(page_cfg.get("margin_left_cm", 3.0)))
    right_tw = int(_cm_to_twips(page_cfg.get("margin_right_cm", 3.0)))
    content_width_twips = max(4000, pw - left_tw - right_tw)

    need_fields = gen_toc or gen_lot or gen_lof
    fd, tmp_path = tempfile.mkstemp(suffix=".docx", dir=os.path.dirname(docx_path) or None)
    os.close(fd)
    try:
        with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "word/document.xml":
                    _register_xml_namespaces(data)
                    root = ET.fromstring(data)
                    body = root.find(f"{W_TAG}body")
                    if body is not None:
                        _inject_caption_tc_fields(body, gen_lot, gen_lof)
                        for idx, node in enumerate(front_nodes):
                            body.insert(idx, node)
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                elif need_fields and item.filename == "word/settings.xml":
                    data = _enable_update_fields_xml(data)
                elif need_fields and item.filename == "word/styles.xml":
                    data = _update_toc_styles_xml(data, zh_font, en_font, toc_body_sz, content_width_twips)
                zout.writestr(item, data)
        os.replace(tmp_path, docx_path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
    return added_labels


def apply_docx_layout(docx_path, layout_cfg):
    """將使用者設定的版面、邊界、字型與各階層段落格式寫入 Pandoc 產生的 .docx。"""
    if not layout_cfg or not layout_cfg.get("enabled", True):
        return
    fd, tmp_path = tempfile.mkstemp(suffix=".docx", dir=os.path.dirname(docx_path) or None)
    os.close(fd)
    try:
        with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "word/styles.xml":
                    data = _update_styles_xml(data, layout_cfg)
                elif item.filename == "word/document.xml":
                    data = _update_document_xml(data, layout_cfg)
                zout.writestr(item, data)
        os.replace(tmp_path, docx_path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


# ---------- 文獻品質檢核、Word 紅字標記與問題報表 ----------
CITE_KEYS_RE = re.compile(r"\\cite[a-zA-Z*]*\s*(?:\[[^\]]*\]\s*)*\{([^}]+)\}")
RED_TOKEN_RE = re.compile(r"(無日期[a-z]?|n\.d\.(?:-[a-z])?|\?\?|\[@[^\]]+\])")
BIB_TEMPLATE_MD = """## 採用的標準 BibTeX 文獻格式範本

> **提醒**：`year` 為出版／修訂西元年，`urldate` 為網頁瀏覽日期。Pandoc 不會將 `urldate` 當成出版年；若漏填 `year`，Word 會顯示「無日期 / n.d.」。

### 1. 期刊論文（`@article`，中英文通用）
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
> 若台灣本地期刊無 DOI，維持 `@article` 並改填 `url`（不可降級為 `@misc` + `howpublished`）。

### 2. 學位論文（`@mastersthesis` / `@phdthesis`）
```bibtex
@mastersthesis{lin2011training,
  author  = {林伯安},
  title   = {教學輔導教師培訓方案之成效評估研究},
  school  = {國立臺灣師範大學教育政策與行政研究所},
  year    = {2011},
  address = {臺北市},
}
```

### 3. 專書（`@book`）與專書章節（`@incollection`）
```bibtex
@book{flanders1970,
  author    = {Flanders, Ned A.},
  title     = {Analyzing Teaching Behavior},
  address   = {Reading, MA},
  publisher = {Addison-Wesley},
  year      = {1970},
}

@incollection{brooke1996sus,
  author    = {Brooke, John},
  title     = {{SUS}: A `quick and dirty' usability scale},
  booktitle = {Usability Evaluation in Industry},
  editor    = {Jordan, Patrick W. and Thomas, Bruce and McClelland, Ian L. and Weerdmeester, Bernard},
  publisher = {Taylor \\& Francis},
  pages     = {189--194},
  year      = {1996},
  doi       = {10.1201/9781498710411-35},
}
```

### 4. 會議論文（`@inproceedings`）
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

### 5. 網頁／官方手冊（`@misc`）
```bibtex
@misc{taipei_manual,
  author  = {臺北市教學輔導教師網},
  title   = {認證手冊：115學年臺北市教學輔導教師認證手冊（11506修訂）},
  year    = {2026},
  url     = {https://mt.utaipei.edu.tw/%E8%AA%8D%E8%AD%89%E6%89%8B%E5%86%8A},
  urldate = {2026-11-25},
  note    = {有明確修訂／發布年份時請填 year；僅機構首頁無出版年時才省略},
}
```
"""


def extract_cited_keys(tex_path):
    """擷取 .tex 中所有 \\cite{...} 引用的 key（去重並保留順序）。"""
    keys = []
    for m in CITE_KEYS_RE.finditer(read_tex(tex_path)):
        for k in m.group(1).split(","):
            k = k.strip()
            if k and k not in keys:
                keys.append(k)
    return keys


def _clean_bib_value(val):
    val = val.strip()
    if (val.startswith("{") and val.endswith("}")) or (val.startswith('"') and val.endswith('"')):
        val = val[1:-1]
    return re.sub(r"\s+", " ", val).strip()


def parse_bib_entries(bib_files):
    """解析一或多個 .bib 檔，回傳 {key: {'type': str, 'fields': dict, 'source': str}}。"""
    entries = {}
    for bib_path in bib_files:
        try:
            with open(bib_path, "r", encoding="utf-8", errors="replace") as f:
                raw = f.read()
        except OSError:
            continue
        # 移除行首 % 註解
        text = "\n".join(line for line in raw.splitlines() if not line.lstrip().startswith("%"))
        n = len(text)
        i = 0
        while i < n:
            at = text.find("@", i)
            if at == -1:
                break
            m = re.match(r"@([a-zA-Z]+)\s*\{\s*([^,\s]+)\s*,", text[at:])
            if not m:
                i = at + 1
                continue
            etype = m.group(1).lower()
            key = m.group(2).strip()
            pos = at + m.end()
            depth = 1
            body_start = pos
            while pos < n and depth > 0:
                ch = text[pos]
                if ch == "{":
                    depth += 1
                elif ch == "}":
                    depth -= 1
                pos += 1
            body = text[body_start:pos - 1]
            fields = {}
            # 掃描欄位 key = {value} / "value" / bare
            j = 0
            blen = len(body)
            while j < blen:
                fm = re.match(r"\s*([a-zA-Z0-9_-]+)\s*=\s*", body[j:])
                if not fm:
                    j += 1
                    continue
                fname = fm.group(1).lower()
                j += fm.end()
                if j >= blen:
                    break
                if body[j] == "{":
                    d = 1
                    vstart = j + 1
                    j += 1
                    while j < blen and d > 0:
                        if body[j] == "{":
                            d += 1
                        elif body[j] == "}":
                            d -= 1
                        j += 1
                    fields[fname] = _clean_bib_value(body[vstart:j - 1])
                elif body[j] == '"':
                    vstart = j + 1
                    j += 1
                    while j < blen and body[j] != '"':
                        if body[j] == "\\" and j + 1 < blen:
                            j += 2
                        else:
                            j += 1
                    fields[fname] = _clean_bib_value(body[vstart:j])
                    j += 1
                else:
                    vstart = j
                    while j < blen and body[j] not in ",\r\n":
                        j += 1
                    fields[fname] = _clean_bib_value(body[vstart:j])
                while j < blen and body[j] in " ,\r\n\t":
                    j += 1
            if etype not in ("comment", "preamble", "string"):
                entries[key] = {"type": etype, "fields": fields, "source": os.path.basename(bib_path)}
            i = pos
    return entries


def audit_citations(tex_path, bib_files, pandoc_missing=()):
    """檢核 .tex 引用的所有文獻欄位完整度，回傳結構化檢核結果。"""
    cited = extract_cited_keys(tex_path)
    entries = parse_bib_entries(bib_files)
    missing_set = set(pandoc_missing or ())
    items = []

    for key in cited:
        if key not in entries or key in missing_set:
            items.append({
                "key": key,
                "type": "(缺漏)",
                "title": "",
                "author": "",
                "issues": ["在 .bib 中找不到此引用條目"],
                "suggestions": ["於 .bib 補上此 key 的完整書目，或檢查 .tex 的 \\cite{} 拼字"],
                "missing_entry": True,
            })
            continue

        info = entries[key]
        etype = info["type"]
        f = info["fields"]
        issues = []
        suggestions = []

        if not f.get("author") and not f.get("editor"):
            issues.append("缺少作者（author）")
            suggestions.append("補填 author 欄位")
        elif "and others" in f.get("author", "").lower():
            issues.append("作者清單含 and others（不完整）")
            suggestions.append("依原文補齊所有作者姓名")

        if not f.get("title"):
            issues.append("缺少篇名（title）")
            suggestions.append("補填 title 欄位")

        if not f.get("year") and not f.get("date"):
            if f.get("urldate"):
                issues.append("缺少出版年份 year（僅有瀏覽日期 urldate，Word 會顯示「無日期」）")
                suggestions.append("若文件有出版／修訂西元年請補填 year（如 115 學年→2026）；若為無日期機構首頁可保留")
            else:
                issues.append("缺少出版年份 year（Word 會顯示「無日期」）")
                suggestions.append("補填西元出版年份 year 欄位")

        if etype == "article":
            if not f.get("journal") and not f.get("journaltitle"):
                issues.append("缺少期刊名稱（journal）")
                suggestions.append("補填 journal 欄位")
            if not f.get("volume") and not f.get("number"):
                issues.append("缺少卷期（volume / number）")
                suggestions.append("依原刊物補齊 volume 與 number")
            if not f.get("pages"):
                issues.append("缺少頁碼（pages）")
                suggestions.append("依原刊物補齊 pages（如 1--20）")
        elif etype in ("mastersthesis", "phdthesis"):
            if not f.get("school") and not f.get("institution"):
                issues.append("缺少學校／系所（school）")
                suggestions.append("補填 school 欄位")
        elif etype == "inproceedings":
            if not f.get("booktitle"):
                issues.append("缺少會議論文集名稱（booktitle）")
                suggestions.append("補填 booktitle 欄位")
        elif etype == "incollection":
            if not f.get("booktitle"):
                issues.append("缺少書名（booktitle）")
                suggestions.append("補填 booktitle 欄位")
            if not f.get("publisher"):
                issues.append("缺少出版社（publisher）")
                suggestions.append("補填 publisher 欄位")
        elif etype == "book":
            if not f.get("publisher"):
                issues.append("缺少出版社（publisher）")
                suggestions.append("補填 publisher 欄位")
        elif etype == "misc":
            if "《" in f.get("howpublished", ""):
                issues.append("期刊論文誤用 @misc + howpublished（會破壞 APA 格式）")
                suggestions.append("改用 @article 並拆分 journal / volume / number / pages")
            if not f.get("url") and "http" not in f.get("howpublished", ""):
                issues.append("缺少網址（url）")
                suggestions.append("補填 url 欄位")

        if issues:
            items.append({
                "key": key,
                "type": f"@{etype}",
                "title": re.sub(r"[{}]", "", f.get("title", "")),
                "author": f.get("author", ""),
                "issues": issues,
                "suggestions": suggestions,
                "missing_entry": False,
            })

    return {
        "total_cited": len(cited),
        "missing_count": sum(1 for x in items if x["missing_entry"]),
        "issue_count": len(items),
        "items": items,
    }


def _make_red_rpr(base_rpr=None, zh_font="標楷體", en_font="Times New Roman", size_half_pt="28"):
    rpr = copy.deepcopy(base_rpr) if base_rpr is not None else ET.Element(f"{W_TAG}rPr")
    col = _find_or_create(rpr, "color")
    for attr in ("themeColor", "themeShade", "themeTint"):
        col.attrib.pop(f"{W_TAG}{attr}", None)
    col.set(f"{W_TAG}val", "DC2626")
    _find_or_create(rpr, "b")
    _find_or_create(rpr, "bCs")
    if rpr.find(f"{W_TAG}rFonts") is None:
        rf = _find_or_create(rpr, "rFonts")
        rf.set(f"{W_TAG}ascii", en_font)
        rf.set(f"{W_TAG}hAnsi", en_font)
        rf.set(f"{W_TAG}cs", en_font)
        rf.set(f"{W_TAG}eastAsia", zh_font)
    if rpr.find(f"{W_TAG}sz") is None:
        _find_or_create(rpr, "sz").set(f"{W_TAG}val", size_half_pt)
        _find_or_create(rpr, "szCs").set(f"{W_TAG}val", size_half_pt)
    return rpr


def _make_text_run(text, rpr):
    r = ET.Element(f"{W_TAG}r")
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    t = ET.SubElement(r, f"{W_TAG}t")
    if text.startswith(" ") or text.endswith(" "):
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    return r


def _highlight_red_tokens_in_container(container):
    """將容器（w:p 或 w:hyperlink）內含「無日期 / n.d. / ??」的文字片段切分並標為紅字粗體。"""
    hits = 0
    children = list(container)
    for child in children:
        if child.tag == f"{W_TAG}hyperlink":
            hits += _highlight_red_tokens_in_container(child)
            continue
        if child.tag != f"{W_TAG}r":
            continue
        t_el = child.find(f"{W_TAG}t")
        if t_el is None or not t_el.text:
            continue
        # 若 run 含其他非 rPr/t 子節點（如 tab/br），僅於整段符合時改色
        txt = t_el.text
        if not RED_TOKEN_RE.search(txt):
            continue
        parts = RED_TOKEN_RE.split(txt)
        base_rpr = child.find(f"{W_TAG}rPr")
        idx = list(container).index(child)
        other_children = [c for c in child if c.tag not in (f"{W_TAG}rPr", f"{W_TAG}t")]
        if other_children:
            new_rpr = _make_red_rpr(base_rpr)
            if base_rpr is not None:
                child.remove(base_rpr)
            child.insert(0, new_rpr)
            hits += 1
            continue
        container.remove(child)
        insert_at = idx
        for part in parts:
            if not part:
                continue
            if RED_TOKEN_RE.fullmatch(part):
                new_r = _make_text_run(part, _make_red_rpr(base_rpr))
                hits += 1
            else:
                new_r = _make_text_run(part, base_rpr)
            container.insert(insert_at, new_r)
            insert_at += 1
    return hits


def highlight_issues_in_docx(docx_path, audit_result, layout_cfg=None):
    """於 Word 內將無日期、缺漏引用與參考文獻缺欄位項目以紅字粗體標記。"""
    if not audit_result:
        return 0
    zh_font = (layout_cfg or {}).get("fonts", {}).get("chinese", "標楷體")
    en_font = (layout_cfg or {}).get("fonts", {}).get("english", "Times New Roman")
    bib_size = _pt_to_half_pt((layout_cfg or {}).get("levels", {}).get("bib", {}).get("size_pt", 14.0))

    fd, tmp_path = tempfile.mkstemp(suffix=".docx", dir=os.path.dirname(docx_path) or None)
    os.close(fd)
    marked = 0
    try:
        with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "word/document.xml":
                    _register_xml_namespaces(data)
                    root = ET.fromstring(data)
                    body = root.find(f"{W_TAG}body")
                    if body is not None:
                        # 1. 全文標紅「無日期 / n.d. / ??」
                        for p in body.findall(f".//{W_TAG}p"):
                            marked += _highlight_red_tokens_in_container(p)

                        # 2. 在參考文獻對應條目末端補上紅字缺漏提示
                        field_issues = [x for x in audit_result["items"] if not x["missing_entry"]]
                        last_bib_p = None
                        for p in body.findall(f"{W_TAG}p"):
                            ps = p.find(f"{W_TAG}pPr/{W_TAG}pStyle")
                            if ps is None or ps.get(f"{W_TAG}val") != "Bibliography":
                                continue
                            last_bib_p = p
                            ptxt = "".join(t.text or "" for t in p.findall(f".//{W_TAG}t"))
                            for entry in field_issues:
                                title_probe = entry["title"][:12].strip()
                                if title_probe and title_probe in ptxt:
                                    short_tags = []
                                    for msg in entry["issues"]:
                                        short_tags.append(msg.split("（")[0])
                                    note_txt = f" 【文獻檢核：{ '、'.join(short_tags) }】"
                                    p.append(_make_text_run(note_txt, _make_red_rpr(None, zh_font, en_font, bib_size)))
                                    marked += 1
                                    break

                        # 3. 若有 .bib 完全找不到的引用，於文末附紅字警告段落
                        missing_keys = [x["key"] for x in audit_result["items"] if x["missing_entry"]]
                        if missing_keys:
                            warn_p = ET.Element(f"{W_TAG}p")
                            warn_txt = f"【文獻缺漏警告】以下引用在 .bib 中找不到，請補齊後重新轉換：{', '.join(missing_keys)}"
                            warn_p.append(_make_text_run(warn_txt, _make_red_rpr(None, zh_font, en_font, bib_size)))
                            if last_bib_p is not None:
                                body_children = list(body)
                                body.insert(body_children.index(last_bib_p) + 1, warn_p)
                            else:
                                sect = body.find(f"{W_TAG}sectPr")
                                if sect is not None:
                                    body.insert(list(body).index(sect), warn_p)
                                else:
                                    body.append(warn_p)
                            marked += len(missing_keys)
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                zout.writestr(item, data)
        os.replace(tmp_path, docx_path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
    return marked


def write_audit_report(docx_path, tex_path, bib_files, audit_result):
    """在輸出目錄產出 Markdown 文獻檢核報表（含問題明細與標準 BibTeX 格式範本）。"""
    report_path = os.path.splitext(docx_path)[0] + "_文獻檢核報表.md"
    now_str = time.strftime("%Y-%m-%d %H:%M:%S")
    bib_names = "、".join(os.path.basename(b) for b in bib_files) if bib_files else "（未偵測到 .bib）"

    lines = [
        f"# 文獻檢核報表：{os.path.basename(tex_path)}",
        "",
        f"- **檢核時間**：{now_str}",
        f"- **來源檔案**：`{tex_path}`",
        f"- **輸出 Word**：`{docx_path}`",
        f"- **使用書目檔**：{bib_names}",
        f"- **檢核摘要**：共引用 **{audit_result['total_cited']}** 筆｜"
        f"缺漏條目 **{audit_result['missing_count']}** 筆｜"
        f"需檢視／修正 **{audit_result['issue_count']}** 筆",
        "",
    ]

    if audit_result["items"]:
        lines.extend([
            "## 問題明細（Word 內已同步以紅字粗體標記）",
            "",
            "| Citation Key | 類型 | 問題說明 | 建議修正方式 |",
            "|---|---|---|---|",
        ])
        for it in audit_result["items"]:
            iss = "<br>".join(it["issues"])
            sug = "<br>".join(it["suggestions"])
            lines.append(f"| `{it['key']}` | `{it['type']}` | {iss} | {sug} |")
        lines.append("")
    else:
        lines.extend([
            "## 檢核結果",
            "",
            "所有引用文獻皆存在於 `.bib` 且必填欄位完整，無異常項目。",
            "",
        ])

    lines.append(BIB_TEMPLATE_MD)
    with open(report_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return report_path


# ---------- GUI ----------
class ConverterApp:
    def __init__(self, root):
        self.root = root
        self.events = queue.Queue()
        self.files = []
        self.busy = False

        saved = load_saved_settings()
        gen = saved.get("general", {})

        self.output_dir = tk.StringVar(value=gen.get("output_dir", ""))
        self.template_path = tk.StringVar(value=gen.get("template_path", ""))
        self.csl_path = tk.StringVar(value=gen.get("csl_path", ""))
        self.bib_manual = []
        self.bib_text = tk.StringVar(value=self._bib_auto_text())
        self.ref_title_on = tk.BooleanVar(value=bool(gen.get("ref_title_on", True)))
        self.bilingual_apa_on = tk.BooleanVar(value=bool(gen.get("bilingual_apa_on", os.path.isfile(BILINGUAL_LUA))))
        self.audit_mark_on = tk.BooleanVar(value=bool(gen.get("audit_mark_on", True)))
        self.merge_tex_on = tk.BooleanVar(value=bool(gen.get("merge_tex_on", False)))
        self.count_text = tk.StringVar(value="尚未載入檔案")

        self._init_layout_vars(saved.get("layout"))
        self._init_front_matter_vars(saved.get("front_matter"))

        self.pandoc_version = get_pandoc_version()

        self.dnd_active = False
        self._win_dnd_proc = None
        self._setup_window()
        self._build_layout()
        self._bind_drop()
        self._refresh_pandoc_pill()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.log("程式已啟動。拖曳 .tex 至視窗，或點擊「選擇 .tex」開始。", "info")
        if saved:
            self.log(f"已自動載入上次儲存的設定（{os.path.basename(_get_settings_path())}）。", "dim")
        if not self.dnd_active:
            self.log("拖曳功能未啟用，請使用「＋ 選擇 .tex」按鈕選檔。", "dim")
        ver = pandoc_major_minor(self.pandoc_version)
        if self.pandoc_version and ver and ver < (2, 11):
            self.log("Pandoc 版本過舊，請升級至 2.11 以上以支援 citeproc。", "warn")
        self.root.after(80, self._poll_events)

    # --- 視窗與樣式 ---
    def _setup_window(self):
        self.root.title(APP_TITLE)
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        win_w = min(1180, max(980, sw - 120))
        win_h = min(840, max(700, sh - 100))
        self.root.geometry(f"{win_w}x{win_h}")
        self.root.minsize(960, 660)
        self.root.resizable(True, True)
        self.root.configure(bg=C["canvas"])
        self.style = ttk.Style(self.root)
        self.style.theme_use("clam")
        self.style.configure(
            "Mod.Treeview", background=C["surface"], fieldbackground=C["surface"],
            foreground=C["ink"], rowheight=30, font=F["body"], borderwidth=0,
        )
        self.style.configure(
            "Mod.Treeview.Heading", background=C["inset"], foreground=C["ink_soft"],
            font=F["small"], relief="flat", borderwidth=0, padding=(8, 6),
        )
        self.style.map(
            "Mod.Treeview",
            background=[("selected", C["accent_soft"])],
            foreground=[("selected", C["ink"])],
        )
        self.style.map("Mod.Treeview.Heading", background=[("active", C["line"])])
        self.style.configure(
            "Accent.Horizontal.TProgressbar", troughcolor=C["line"], background=C["accent"],
            bordercolor=C["line"], lightcolor=C["accent"], darkcolor=C["accent"], thickness=6,
        )
        self.style.configure("Vertical.TScrollbar", background=C["line"], troughcolor=C["surface"],
                             bordercolor=C["surface"], arrowcolor=C["ink_mute"])
        self.style.configure("Mod.TNotebook", background=C["canvas"], borderwidth=0)
        self.style.configure(
            "Mod.TNotebook.Tab", background=C["inset"], foreground=C["ink_soft"],
            font=F["body"], padding=(18, 8), borderwidth=0,
        )
        self.style.map(
            "Mod.TNotebook.Tab",
            background=[("selected", C["surface"]), ("active", C["line"])],
            foreground=[("selected", C["accent"])],
        )

    def _init_layout_vars(self, saved_layout=None):
        cfg = _deep_merge(DEFAULT_LAYOUT_SETTINGS, saved_layout or {})
        self.layout_enabled = tk.BooleanVar(value=cfg["enabled"])
        self.math_single_space = tk.BooleanVar(value=cfg.get("math_single_space", True))
        tf = cfg["table_figure"]
        self.tf_vars = {
            "no_table_indent": tk.BooleanVar(value=bool(tf["no_table_indent"])),
            "auto_caption_num": tk.BooleanVar(value=bool(tf["auto_caption_num"])),
            "num_format": tk.StringVar(value=tf["num_format"]),
            "tbl_label_bold": tk.BooleanVar(value=bool(tf["tbl_label_bold"])),
            "tbl_label_italic": tk.BooleanVar(value=bool(tf["tbl_label_italic"])),
            "tbl_title_bold": tk.BooleanVar(value=bool(tf["tbl_title_bold"])),
            "tbl_title_italic": tk.BooleanVar(value=bool(tf["tbl_title_italic"])),
            "fig_label_bold": tk.BooleanVar(value=bool(tf["fig_label_bold"])),
            "fig_label_italic": tk.BooleanVar(value=bool(tf["fig_label_italic"])),
            "fig_title_bold": tk.BooleanVar(value=bool(tf["fig_title_bold"])),
            "fig_title_italic": tk.BooleanVar(value=bool(tf["fig_title_italic"])),
        }
        self.page_vars = {k: tk.StringVar(value=str(v)) for k, v in cfg["page"].items()}
        self.font_vars = {k: tk.StringVar(value=str(v)) for k, v in cfg["fonts"].items()}
        self.level_vars = {}
        for key, _ in HIERARCHY_LABELS:
            spec = cfg["levels"][key]
            self.level_vars[key] = {
                "size_pt": tk.StringVar(value=str(spec["size_pt"])),
                "bold": tk.BooleanVar(value=bool(spec["bold"])),
                "align": tk.StringVar(value=spec["align"]),
                "left_pt": tk.StringVar(value=str(spec["left_pt"])),
                "first_line_pt": tk.StringVar(value=str(spec["first_line_pt"])),
                "before_pt": tk.StringVar(value=str(spec["before_pt"])),
                "after_pt": tk.StringVar(value=str(spec["after_pt"])),
                "line_rule": tk.StringVar(value=spec["line_rule"]),
                "line_val": tk.StringVar(value=str(spec["line_val"])),
            }

    def _apply_layout_preset(self, preset_cfg, label):
        self.layout_enabled.set(bool(preset_cfg.get("enabled", True)))
        self.math_single_space.set(bool(preset_cfg.get("math_single_space", True)))
        for k, v in preset_cfg.get("table_figure", {}).items():
            if k in self.tf_vars:
                self.tf_vars[k].set(v)
        for k, v in preset_cfg["page"].items():
            if k in self.page_vars:
                self.page_vars[k].set(str(v))
        for k, v in preset_cfg["fonts"].items():
            if k in self.font_vars:
                self.font_vars[k].set(str(v))
        for key, _ in HIERARCHY_LABELS:
            spec = preset_cfg["levels"][key]
            lv = self.level_vars[key]
            lv["size_pt"].set(str(spec["size_pt"]))
            lv["bold"].set(bool(spec["bold"]))
            lv["align"].set(spec["align"])
            lv["left_pt"].set(str(spec["left_pt"]))
            lv["first_line_pt"].set(str(spec["first_line_pt"]))
            lv["before_pt"].set(str(spec["before_pt"]))
            lv["after_pt"].set(str(spec["after_pt"]))
            lv["line_rule"].set(spec["line_rule"])
            lv["line_val"].set(str(spec["line_val"]))
        self.log(f"版面設定已套用：{label}", "info")

    def _init_front_matter_vars(self, saved_fm=None):
        fm = _deep_merge(DEFAULT_FRONT_MATTER, saved_fm or {})
        self.fm_vars = {
            "gen_cover": tk.BooleanVar(value=bool(fm["gen_cover"])),
            "gen_toc": tk.BooleanVar(value=bool(fm["gen_toc"])),
            "gen_lot": tk.BooleanVar(value=bool(fm["gen_lot"])),
            "gen_lof": tk.BooleanVar(value=bool(fm["gen_lof"])),
            "school_dept": tk.StringVar(value=str(fm["school_dept"])),
            "school_size_pt": tk.StringVar(value=str(fm["school_size_pt"])),
            "program": tk.StringVar(value=str(fm["program"])),
            "program_size_pt": tk.StringVar(value=str(fm["program_size_pt"])),
            "degree_type": tk.StringVar(value=str(fm["degree_type"])),
            "degree_size_pt": tk.StringVar(value=str(fm["degree_size_pt"])),
            "advisor": tk.StringVar(value=str(fm["advisor"])),
            "advisor_size_pt": tk.StringVar(value=str(fm["advisor_size_pt"])),
            "title_zh": tk.StringVar(value=str(fm["title_zh"])),
            "title_zh_size_pt": tk.StringVar(value=str(fm["title_zh_size_pt"])),
            "title_zh_bold": tk.BooleanVar(value=bool(fm["title_zh_bold"])),
            "title_en": tk.StringVar(value=str(fm["title_en"])),
            "title_en_size_pt": tk.StringVar(value=str(fm["title_en_size_pt"])),
            "author": tk.StringVar(value=str(fm["author"])),
            "author_size_pt": tk.StringVar(value=str(fm["author_size_pt"])),
            "date": tk.StringVar(value=str(fm["date"])),
            "date_size_pt": tk.StringVar(value=str(fm["date_size_pt"])),
            "toc_title_size_pt": tk.StringVar(value=str(fm["toc_title_size_pt"])),
            "toc_body_size_pt": tk.StringVar(value=str(fm["toc_body_size_pt"])),
        }

    def _reset_front_matter_default(self):
        for k, v in DEFAULT_FRONT_MATTER.items():
            if k in self.fm_vars:
                self.fm_vars[k].set(v if isinstance(v, bool) else str(v))
        self.log("封面與目錄設定已重設為預設範本（臺北市立大學教評所碩士論文）。", "info")

    def _collect_front_matter_settings(self):
        def _pos_flt(key, label):
            raw = self.fm_vars[key].get().strip()
            try:
                val = float(raw)
            except ValueError as exc:
                raise ValueError(f"「{label}」須為數字（目前為：{raw!r}）") from exc
            if val <= 0:
                raise ValueError(f"「{label}」須大於 0")
            return val

        return {
            "gen_cover": bool(self.fm_vars["gen_cover"].get()),
            "gen_toc": bool(self.fm_vars["gen_toc"].get()),
            "gen_lot": bool(self.fm_vars["gen_lot"].get()),
            "gen_lof": bool(self.fm_vars["gen_lof"].get()),
            "school_dept": self.fm_vars["school_dept"].get(),
            "school_size_pt": _pos_flt("school_size_pt", "學校系所字級"),
            "program": self.fm_vars["program"].get(),
            "program_size_pt": _pos_flt("program_size_pt", "班別字級"),
            "degree_type": self.fm_vars["degree_type"].get(),
            "degree_size_pt": _pos_flt("degree_size_pt", "學位論文類型字級"),
            "advisor": self.fm_vars["advisor"].get(),
            "advisor_size_pt": _pos_flt("advisor_size_pt", "指導教授字級"),
            "title_zh": self.fm_vars["title_zh"].get(),
            "title_zh_size_pt": _pos_flt("title_zh_size_pt", "中文題目字級"),
            "title_zh_bold": bool(self.fm_vars["title_zh_bold"].get()),
            "title_en": self.fm_vars["title_en"].get(),
            "title_en_size_pt": _pos_flt("title_en_size_pt", "英文題目字級"),
            "author": self.fm_vars["author"].get(),
            "author_size_pt": _pos_flt("author_size_pt", "研究生字級"),
            "date": self.fm_vars["date"].get(),
            "date_size_pt": _pos_flt("date_size_pt", "日期字級"),
            "toc_title_size_pt": _pos_flt("toc_title_size_pt", "目次／表次／圖次標題字級"),
            "toc_body_size_pt": _pos_flt("toc_body_size_pt", "目次／表次／圖次內文字級"),
        }

    def _save_all_settings(self, quiet=True):
        try:
            layout_cfg = self._collect_layout_settings()
            fm_cfg = self._collect_front_matter_settings()
        except ValueError as e:
            if not quiet:
                messagebox.showwarning("設定數值錯誤", str(e))
            return False
        payload = {
            "general": {
                "output_dir": self.output_dir.get(),
                "template_path": self.template_path.get(),
                "csl_path": self.csl_path.get(),
                "ref_title_on": bool(self.ref_title_on.get()),
                "bilingual_apa_on": bool(self.bilingual_apa_on.get()),
                "audit_mark_on": bool(self.audit_mark_on.get()),
                "merge_tex_on": bool(self.merge_tex_on.get()),
            },
            "layout": layout_cfg,
            "front_matter": fm_cfg,
        }
        saved_path = save_user_settings(payload)
        if not quiet:
            if saved_path:
                self.log(f"已儲存所有設定至：{saved_path}", "ok")
                messagebox.showinfo("已儲存", f"設定已儲存！下次開啟程式將自動帶入。\n\n{saved_path}")
            else:
                messagebox.showwarning("儲存失敗", "無法寫入設定檔，請確認資料夾權限。")
        return bool(saved_path)

    def _on_close(self):
        self._save_all_settings(quiet=True)
        self.root.destroy()

    def _reset_layout_thesis_default(self):
        self._apply_layout_preset(copy.deepcopy(DEFAULT_LAYOUT_SETTINGS), "論文原檔預設（1-3張-20261130.docx）")

    def _apply_layout_a4_unified(self):
        cfg = copy.deepcopy(DEFAULT_LAYOUT_SETTINGS)
        cfg["page"].update({
            "paper_size": "A4 (21.0×29.7 cm)",
            "orientation": "直向",
            "margin_top_cm": 2.54,
            "margin_bottom_cm": 2.54,
            "margin_left_cm": 2.54,
            "margin_right_cm": 2.54,
        })
        for key in cfg["levels"]:
            cfg["levels"][key]["before_pt"] = 0.0
            cfg["levels"][key]["after_pt"] = 0.0
            cfg["levels"][key]["line_rule"] = "固定行高 (pt)"
            cfg["levels"][key]["line_val"] = 24.0
        self._apply_layout_preset(cfg, "A4 統一建議值（邊界 2.54 cm、固定行高 24 pt）")

    def _collect_layout_settings(self):
        """讀取並驗證版面與格式設定分頁的各項數值，回傳 dict；若數值無效則拋出 ValueError。"""
        def _flt(var, label, allow_neg=False):
            raw = var.get().strip()
            try:
                val = float(raw)
            except ValueError as exc:
                raise ValueError(f"「{label}」須為數字（目前為：{raw!r}）") from exc
            if not allow_neg and val < 0:
                raise ValueError(f"「{label}」不可小於 0")
            return val

        page = {
            "paper_size": self.page_vars["paper_size"].get(),
            "orientation": self.page_vars["orientation"].get(),
            "margin_top_cm": _flt(self.page_vars["margin_top_cm"], "上邊界 (cm)"),
            "margin_bottom_cm": _flt(self.page_vars["margin_bottom_cm"], "下邊界 (cm)"),
            "margin_left_cm": _flt(self.page_vars["margin_left_cm"], "左邊界 (cm)"),
            "margin_right_cm": _flt(self.page_vars["margin_right_cm"], "右邊界 (cm)"),
            "header_cm": _flt(self.page_vars["header_cm"], "頁首距離 (cm)"),
            "footer_cm": _flt(self.page_vars["footer_cm"], "頁尾距離 (cm)"),
        }
        fonts = {
            "chinese": self.font_vars["chinese"].get().strip() or "標楷體",
            "english": self.font_vars["english"].get().strip() or "Times New Roman",
            "color_hex": "000000",
        }
        levels = {}
        for key, title in HIERARCHY_LABELS:
            lv = self.level_vars[key]
            size_pt = _flt(lv["size_pt"], f"{title} 字級")
            line_val = _flt(lv["line_val"], f"{title} 行距")
            if size_pt <= 0:
                raise ValueError(f"「{title} 字級」須大於 0")
            if line_val <= 0:
                raise ValueError(f"「{title} 行距」須大於 0")
            levels[key] = {
                "size_pt": size_pt,
                "bold": bool(lv["bold"].get()),
                "align": lv["align"].get(),
                "left_pt": _flt(lv["left_pt"], f"{title} 左縮排"),
                "first_line_pt": _flt(lv["first_line_pt"], f"{title} 首行縮排", allow_neg=True),
                "before_pt": _flt(lv["before_pt"], f"{title} 段前"),
                "after_pt": _flt(lv["after_pt"], f"{title} 段後"),
                "line_rule": lv["line_rule"].get(),
                "line_val": line_val,
            }
        return {
            "enabled": bool(self.layout_enabled.get()),
            "math_single_space": bool(self.math_single_space.get()),
            "table_figure": {
                "no_table_indent": bool(self.tf_vars["no_table_indent"].get()),
                "auto_caption_num": bool(self.tf_vars["auto_caption_num"].get()),
                "num_format": self.tf_vars["num_format"].get(),
                "tbl_label_bold": bool(self.tf_vars["tbl_label_bold"].get()),
                "tbl_label_italic": bool(self.tf_vars["tbl_label_italic"].get()),
                "tbl_title_bold": bool(self.tf_vars["tbl_title_bold"].get()),
                "tbl_title_italic": bool(self.tf_vars["tbl_title_italic"].get()),
                "fig_label_bold": bool(self.tf_vars["fig_label_bold"].get()),
                "fig_label_italic": bool(self.tf_vars["fig_label_italic"].get()),
                "fig_title_bold": bool(self.tf_vars["fig_title_bold"].get()),
                "fig_title_italic": bool(self.tf_vars["fig_title_italic"].get()),
            },
            "page": page,
            "fonts": fonts,
            "levels": levels,
        }

    # --- 元件工廠 ---
    def _card(self, parent, step, title):
        outer = tk.Frame(parent, bg=C["surface"], highlightbackground=C["line"], highlightthickness=1)
        head = tk.Frame(outer, bg=C["surface"])
        head.pack(fill="x", padx=20, pady=(16, 10))
        tk.Label(head, text=step, font=F["tag"], fg=C["accent"], bg=C["surface"]).pack(anchor="w")
        tk.Label(head, text=title, font=F["h2"], fg=C["ink"], bg=C["surface"]).pack(anchor="w")
        body = tk.Frame(outer, bg=C["surface"])
        body.pack(fill="both", expand=True, padx=20, pady=(0, 18))
        return outer, body

    def _button(self, parent, text, command, primary=False):
        if primary:
            bg, fg, hover, border = C["accent"], "#FFFFFF", C["accent_hi"], C["accent"]
        else:
            bg, fg, hover, border = C["inset"], C["ink"], C["line"], C["line"]
        return tk.Button(
            parent, text=text, command=command, bg=bg, fg=fg,
            activebackground=hover, activeforeground=fg, relief="flat", bd=0,
            highlightthickness=1, highlightbackground=border, highlightcolor=border,
            padx=14, pady=7, font=F["body"], cursor="hand2",
        )

    def _link(self, parent, text, command, bg, fg=None, font=None):
        lbl = tk.Label(parent, text=text, bg=bg, fg=fg or C["accent"], cursor="hand2",
                       font=font or F["small"])
        lbl.bind("<Button-1>", lambda e: command())
        return lbl

    def _field(self, parent, row, label, var, command, btn_text, hint="", extra=None):
        head = tk.Frame(parent, bg=C["surface"])
        head.grid(row=row, column=0, columnspan=2, sticky="ew", pady=(8 if row > 0 else 0, 0))
        tk.Label(head, text=label, font=F["body"], fg=C["ink"], bg=C["surface"]).pack(side="left")
        if extra:
            extra(head).pack(side="right")
        entry = tk.Entry(
            parent, textvariable=var, state="readonly", readonlybackground=C["inset"],
            fg=C["ink"], relief="flat", highlightthickness=1, highlightbackground=C["line"],
            highlightcolor=C["accent"], font=F["small"],
        )
        entry.grid(row=row + 1, column=0, sticky="ew", pady=(3, 0), ipady=3)
        btn = self._button(parent, btn_text, command)
        btn.configure(padx=12, pady=4, font=F["small"])
        btn.grid(row=row + 1, column=1, padx=(8, 0), pady=(3, 0))
        next_row = row + 2
        if hint:
            lbl_hint = tk.Label(
                parent, text=hint, font=F["small"], fg=C["ink_mute"], bg=C["surface"],
                justify="left", anchor="w",
            )
            lbl_hint.grid(row=next_row, column=0, columnspan=2, sticky="ew", pady=(2, 0))
            lbl_hint.bind("<Configure>", lambda e, w=lbl_hint: w.config(wraplength=max(200, e.width - 4)))
            next_row += 1
        return next_row

    def _bind_mousewheel(self, canvas, widget):
        """滑鼠移入可捲動區域時啟用滾輪捲動。"""
        def _on_wheel(event):
            if canvas.bbox("all") and canvas.bbox("all")[3] > canvas.winfo_height():
                canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        widget.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", _on_wheel))
        widget.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))

    # --- 版面 ---
    def _build_layout(self):
        # Header
        header = tk.Frame(self.root, bg=C["canvas"])
        header.pack(fill="x", padx=28, pady=(22, 10))
        title_box = tk.Frame(header, bg=C["canvas"])
        title_box.pack(side="left")
        tk.Label(title_box, text="LaTeX → Word", font=F["h1"], fg=C["ink"], bg=C["canvas"]).pack(anchor="w")
        tk.Label(title_box, text="Pandoc 批次轉換 · 保留 BibTeX 文獻引用與參考文獻清單",
                 font=F["small"], fg=C["ink_soft"], bg=C["canvas"]).pack(anchor="w", pady=(2, 0))
        self.pill = tk.Label(header, font=F["small"], padx=14, pady=7, cursor="arrow")
        self.pill.pack(side="right", anchor="e")

        # Notebook 分頁容器
        self.notebook = ttk.Notebook(self.root, style="Mod.TNotebook")
        self.notebook.pack(fill="both", expand=True, padx=28, pady=(4, 14))

        # 分頁 1：轉換作業
        tab_convert = tk.Frame(self.notebook, bg=C["canvas"])
        self.notebook.add(tab_convert, text="  轉換作業  ")
        body = tk.Frame(tab_convert, bg=C["canvas"])
        body.pack(fill="both", expand=True, pady=(10, 0))
        body.columnconfigure(0, weight=11, uniform="col")
        body.columnconfigure(1, weight=10, uniform="col")
        body.rowconfigure(0, weight=1)

        self._build_files_card(body)
        self._build_settings_card(body)
        self._build_action_bar(body)

        # 分頁 2：封面與目錄
        tab_front = tk.Frame(self.notebook, bg=C["canvas"])
        self.notebook.add(tab_front, text="  封面與目錄  ")
        self._build_front_matter_tab(tab_front)

        # 分頁 3：版面與格式設定
        tab_layout = tk.Frame(self.notebook, bg=C["canvas"])
        self.notebook.add(tab_layout, text="  版面與格式設定  ")
        self._build_layout_settings_tab(tab_layout)

        # 分頁 4：執行紀錄
        self.tab_log = tk.Frame(self.notebook, bg=C["canvas"])
        self.notebook.add(self.tab_log, text="  執行紀錄  ")
        self._build_log_tab(self.tab_log)

    def _build_front_matter_tab(self, parent):
        canvas = tk.Canvas(parent, bg=C["canvas"], highlightthickness=0, bd=0)
        sb = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview, style="Vertical.TScrollbar")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True, pady=(10, 0))
        sb.pack(side="right", fill="y", pady=(10, 0))

        wrap = tk.Frame(canvas, bg=C["canvas"])
        win_id = canvas.create_window((0, 0), window=wrap, anchor="nw")
        wrap.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(win_id, width=e.width))
        self._bind_mousewheel(canvas, wrap)

        # Card 1: 前置頁面產生開關
        c_sw, b_sw = self._card(wrap, "FRONT MATTER", "前置頁面自動產生開關（各自獨立一頁）")
        c_sw.pack(fill="x", pady=(0, 10))

        row_sw = tk.Frame(b_sw, bg=C["surface"])
        row_sw.pack(fill="x")
        for lbl, key in [
            ("產生論文封面", "gen_cover"),
            ("產生目次（標題 1–3）", "gen_toc"),
            ("產生表次（表標題）", "gen_lot"),
            ("產生圖次（圖標題）", "gen_lof"),
        ]:
            tk.Checkbutton(
                row_sw, text=lbl, variable=self.fm_vars[key],
                bg=C["surface"], activebackground=C["surface"],
                selectcolor=C["surface"], fg=C["ink"], font=F["body"],
            ).pack(side="left", padx=(0, 18))

        self._button(row_sw, "立即儲存設定", lambda: self._save_all_settings(quiet=False), primary=True).pack(side="right")
        self._button(row_sw, "重設為預設範本", self._reset_front_matter_default).pack(side="right", padx=(0, 8))

        tk.Label(
            b_sw,
            text="提示：目次／表次／圖次為 Word 原生功能變數，開啟 Word 跳出「是否更新功能變數」時點選「是」即可載入正確頁碼；關閉程式或轉換時會自動記憶所有設定。",
            font=F["small"], fg=C["ink_mute"], bg=C["surface"], wraplength=960, justify="left",
        ).pack(anchor="w", pady=(8, 0))

        # Card 2: 封面內容與字級設定
        c_cv, b_cv = self._card(wrap, "COVER", "論文封面內容與字體大小設定（依北市大教評所論文規範）")
        c_cv.pack(fill="x", pady=(0, 10))
        b_cv.columnconfigure(1, weight=1)

        def _txt_entry(p, var, width=48):
            return tk.Entry(
                p, textvariable=var, width=width, bg=C["inset"], fg=C["ink"],
                relief="flat", highlightthickness=1, highlightbackground=C["line"],
                highlightcolor=C["accent"], font=F["body"],
            )

        def _sz_entry(p, var):
            return tk.Entry(
                p, textvariable=var, width=6, bg=C["inset"], fg=C["ink"],
                relief="flat", highlightthickness=1, highlightbackground=C["line"],
                highlightcolor=C["accent"], font=F["small"], justify="center",
            )

        cover_fields = [
            ("學校系所名稱", "school_dept", "school_size_pt", None),
            ("班別（選填，留空省略）", "program", "program_size_pt", None),
            ("學位論文類型", "degree_type", "degree_size_pt", None),
            ("指導教授", "advisor", "advisor_size_pt", None),
            ("中文題目", "title_zh", "title_zh_size_pt", "title_zh_bold"),
            ("英文題目（選填）", "title_en", "title_en_size_pt", None),
            ("研究生", "author", "author_size_pt", None),
            ("日期", "date", "date_size_pt", None),
        ]
        for r_i, (lbl, t_key, s_key, bold_key) in enumerate(cover_fields):
            tk.Label(b_cv, text=lbl, font=F["small"], fg=C["ink_soft"], bg=C["surface"]).grid(
                row=r_i, column=0, sticky="w", pady=5, padx=(0, 10))
            _txt_entry(b_cv, self.fm_vars[t_key]).grid(row=r_i, column=1, sticky="ew", pady=5, ipady=4)
            tk.Label(b_cv, text="字級(pt)", font=F["small"], fg=C["ink_soft"], bg=C["surface"]).grid(
                row=r_i, column=2, sticky="e", padx=(14, 4), pady=5)
            _sz_entry(b_cv, self.fm_vars[s_key]).grid(row=r_i, column=3, pady=5, ipady=4)
            if bold_key:
                tk.Checkbutton(
                    b_cv, text="粗體", variable=self.fm_vars[bold_key],
                    bg=C["surface"], activebackground=C["surface"],
                    selectcolor=C["surface"], fg=C["ink"], font=F["small"],
                ).grid(row=r_i, column=4, padx=(10, 0), pady=5, sticky="w")

        # Card 3: 目次／表次／圖次字級設定
        c_toc, b_toc = self._card(wrap, "TOC / LOT / LOF", "目次、表次與圖次字體設定")
        c_toc.pack(fill="x", pady=(0, 12))
        r_toc = tk.Frame(b_toc, bg=C["surface"])
        r_toc.pack(fill="x")
        tk.Label(r_toc, text="頁面標題字級（目次／表次／圖次，pt）：", font=F["small"],
                 fg=C["ink_soft"], bg=C["surface"]).pack(side="left")
        _sz_entry(r_toc, self.fm_vars["toc_title_size_pt"]).pack(side="left", padx=(4, 24), ipady=3)
        tk.Label(r_toc, text="目錄清單內容字級（pt）：", font=F["small"],
                 fg=C["ink_soft"], bg=C["surface"]).pack(side="left")
        _sz_entry(r_toc, self.fm_vars["toc_body_size_pt"]).pack(side="left", padx=(4, 16), ipady=3)
        tk.Label(r_toc, text="（字型沿用「版面與格式設定」之中英文字型，預設標楷體＋Times New Roman）",
                 font=F["small"], fg=C["ink_mute"], bg=C["surface"]).pack(side="left")

    def _build_layout_settings_tab(self, parent):
        # 可捲動容器，避免小螢幕被裁切
        canvas = tk.Canvas(parent, bg=C["canvas"], highlightthickness=0, bd=0)
        sb = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview, style="Vertical.TScrollbar")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True, pady=(10, 0))
        sb.pack(side="right", fill="y", pady=(10, 0))

        inner_wrap = tk.Frame(canvas, bg=C["canvas"])
        win_id = canvas.create_window((0, 0), window=inner_wrap, anchor="nw")
        inner_wrap.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(win_id, width=e.width))
        self._bind_mousewheel(canvas, inner_wrap)

        # 頂部啟用與預設按鈕列
        top_bar = tk.Frame(inner_wrap, bg=C["surface"], highlightbackground=C["line"], highlightthickness=1)
        top_bar.pack(fill="x", pady=(0, 10))
        top_in = tk.Frame(top_bar, bg=C["surface"])
        top_in.pack(fill="x", padx=20, pady=12)
        tk.Checkbutton(
            top_in,
            text="啟用版面與各階層段落格式套用（預設採用utp論文規格）",
            variable=self.layout_enabled, bg=C["surface"], activebackground=C["surface"],
            selectcolor=C["surface"], fg=C["ink"], font=F["h2"], anchor="w",
        ).pack(side="left")
        self._button(top_in, "套用 A4 統一建議值", self._apply_layout_a4_unified).pack(side="right", padx=(8, 0))
        self._button(top_in, "重設為論文預設", self._reset_layout_thesis_default).pack(side="right")

        top_sub = tk.Frame(top_bar, bg=C["surface"])
        top_sub.pack(fill="x", padx=20, pady=(0, 10))
        tk.Checkbutton(
            top_sub,
            text="含公式段落自動改為「單行間距」（避免固定行高裁切分數、加總、矩陣等公式上下緣，獨立公式並自動取消首行縮排）",
            variable=self.math_single_space, bg=C["surface"], activebackground=C["surface"],
            selectcolor=C["surface"], fg=C["ink_soft"], font=F["small"], anchor="w",
        ).pack(side="left")

        # 上排兩張卡片：頁面與邊界 + 字型
        top_grid = tk.Frame(inner_wrap, bg=C["canvas"])
        top_grid.pack(fill="x", pady=(0, 10))
        top_grid.columnconfigure(0, weight=3)
        top_grid.columnconfigure(1, weight=2)

        def _num_entry(p, var, width=8):
            return tk.Entry(
                p, textvariable=var, width=width, bg=C["inset"], fg=C["ink"],
                relief="flat", highlightthickness=1, highlightbackground=C["line"],
                highlightcolor=C["accent"], font=F["small"], justify="center",
            )

        # Card 1: 頁面與邊界
        c_page, b_page = self._card(top_grid, "PAGE", "頁面與邊界設定")
        c_page.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        r0 = tk.Frame(b_page, bg=C["surface"])
        r0.pack(fill="x", pady=(0, 10))
        tk.Label(r0, text="紙張大小", font=F["small"], fg=C["ink_soft"], bg=C["surface"]).pack(side="left")
        ttk.Combobox(
            r0, textvariable=self.page_vars["paper_size"], values=list(PAPER_SIZES_TWIPS.keys()),
            state="readonly", width=23, font=F["small"],
        ).pack(side="left", padx=(6, 16))
        tk.Label(r0, text="方向", font=F["small"], fg=C["ink_soft"], bg=C["surface"]).pack(side="left")
        ttk.Combobox(
            r0, textvariable=self.page_vars["orientation"], values=["直向", "橫向"],
            state="readonly", width=7, font=F["small"],
        ).pack(side="left", padx=(6, 0))

        r1 = tk.Frame(b_page, bg=C["surface"])
        r1.pack(fill="x", pady=(0, 8))
        for lbl, key in [("上邊界 (cm)", "margin_top_cm"), ("下邊界 (cm)", "margin_bottom_cm"),
                         ("左邊界 (cm)", "margin_left_cm"), ("右邊界 (cm)", "margin_right_cm")]:
            tk.Label(r1, text=lbl, font=F["small"], fg=C["ink_soft"], bg=C["surface"]).pack(side="left")
            _num_entry(r1, self.page_vars[key], width=6).pack(side="left", padx=(4, 12), ipady=3)

        r2 = tk.Frame(b_page, bg=C["surface"])
        r2.pack(fill="x")
        for lbl, key in [("頁首距離 (cm)", "header_cm"), ("頁尾距離 (cm)", "footer_cm")]:
            tk.Label(r2, text=lbl, font=F["small"], fg=C["ink_soft"], bg=C["surface"]).pack(side="left")
            _num_entry(r2, self.page_vars[key], width=6).pack(side="left", padx=(4, 14), ipady=3)

        # Card 2: 字型設定
        c_font, b_font = self._card(top_grid, "FONTS", "全文件字型設定")
        c_font.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        b_font.columnconfigure(1, weight=1)
        for row_i, (lbl, key, choices) in enumerate([
            ("中文字型", "chinese", ["標楷體", "新細明體", "微軟正黑體", "思源宋體 TW"]),
            ("英文字型", "english", ["Times New Roman", "Arial", "Calibri", "Cambria"]),
        ]):
            tk.Label(b_font, text=lbl, font=F["small"], fg=C["ink_soft"], bg=C["surface"]).grid(
                row=row_i, column=0, sticky="w", pady=(0, 10))
            ttk.Combobox(
                b_font, textvariable=self.font_vars[key], values=choices,
                font=F["small"],
            ).grid(row=row_i, column=1, sticky="ew", padx=(10, 0), pady=(0, 10))
        tk.Label(
            b_font, text="可直接下拉選擇或手動輸入系統已安裝字型名稱",
            font=F["small"], fg=C["ink_mute"], bg=C["surface"],
        ).grid(row=2, column=0, columnspan=2, sticky="w")

        # Card 3: 各階層字體與段落設定
        c_lvl, b_lvl = self._card(inner_wrap, "HIERARCHY", "各階層字體與段落詳細設定")
        c_lvl.pack(fill="x", pady=(0, 8))

        headers = [
            "階層樣式", "字級(pt)", "粗體", "對齊", "左縮排(pt)",
            "首行縮排(pt)", "段前(pt)", "段後(pt)", "行距模式", "行距值",
        ]
        for col_i, h in enumerate(headers):
            tk.Label(
                b_lvl, text=h, font=F["small"], fg=C["ink_soft"], bg=C["inset"],
                padx=6, pady=6, anchor="center" if col_i > 0 else "w",
            ).grid(row=0, column=col_i, sticky="ew", padx=1, pady=(0, 4))

        for row_i, (key, title) in enumerate(HIERARCHY_LABELS, start=1):
            lv = self.level_vars[key]
            tk.Label(b_lvl, text=title, font=F["small"], fg=C["ink"], bg=C["surface"],
                     anchor="w", padx=4).grid(row=row_i, column=0, sticky="w", pady=4)
            _num_entry(b_lvl, lv["size_pt"], width=6).grid(row=row_i, column=1, padx=3, pady=4, ipady=3)
            tk.Checkbutton(
                b_lvl, variable=lv["bold"], bg=C["surface"], activebackground=C["surface"],
                selectcolor=C["surface"],
            ).grid(row=row_i, column=2, padx=3, pady=4)
            ttk.Combobox(
                b_lvl, textvariable=lv["align"], values=list(ALIGN_TO_OOXML.keys()),
                state="readonly", width=7, font=F["small"],
            ).grid(row=row_i, column=3, padx=3, pady=4)
            _num_entry(b_lvl, lv["left_pt"], width=6).grid(row=row_i, column=4, padx=3, pady=4, ipady=3)
            _num_entry(b_lvl, lv["first_line_pt"], width=7).grid(row=row_i, column=5, padx=3, pady=4, ipady=3)
            _num_entry(b_lvl, lv["before_pt"], width=6).grid(row=row_i, column=6, padx=3, pady=4, ipady=3)
            _num_entry(b_lvl, lv["after_pt"], width=6).grid(row=row_i, column=7, padx=3, pady=4, ipady=3)
            ttk.Combobox(
                b_lvl, textvariable=lv["line_rule"], values=list(LINE_RULES),
                state="readonly", width=11, font=F["small"],
            ).grid(row=row_i, column=8, padx=3, pady=4)
            _num_entry(b_lvl, lv["line_val"], width=6).grid(row=row_i, column=9, padx=3, pady=4, ipady=3)

        b_lvl.columnconfigure(0, weight=1)
        tk.Label(
            b_lvl,
            text="提示：首行縮排輸入負值即為「懸掛縮排」（如參考文獻：左縮排 28 pt、首行縮排 -28 pt）；"
                 "行距模式選「倍數行高」時，2.0 代表 2 倍行高，選「固定行高 (pt)」時則以點數為單位（如 24 或 26）。",
            font=F["small"], fg=C["ink_mute"], bg=C["surface"], wraplength=920, justify="left",
        ).grid(row=len(HIERARCHY_LABELS) + 1, column=0, columnspan=10, sticky="w", pady=(10, 0))

        # Card 4: 表格與圖表標題（APA 格式）
        c_tf, b_tf = self._card(inner_wrap, "TABLES & FIGURES", "表格與圖表標題設定（APA 格式）")
        c_tf.pack(fill="x", pady=(0, 12))

        tf_top = tk.Frame(b_tf, bg=C["surface"])
        tf_top.pack(fill="x", pady=(0, 8))
        tk.Checkbutton(
            tf_top,
            text="表格儲存格取消縮排與凸排（改為零縮排、單行間距，避免窄欄文字被推擠）",
            variable=self.tf_vars["no_table_indent"], bg=C["surface"], activebackground=C["surface"],
            selectcolor=C["surface"], fg=C["ink"], font=F["small"], anchor="w",
        ).pack(anchor="w")

        tf_num = tk.Frame(b_tf, bg=C["surface"])
        tf_num.pack(fill="x", pady=(2, 10))
        tk.Checkbutton(
            tf_num,
            text="依 APA 格式於表／圖標題上方自動加上獨立編號列（表 *.* / 圖 *.*）",
            variable=self.tf_vars["auto_caption_num"], bg=C["surface"], activebackground=C["surface"],
            selectcolor=C["surface"], fg=C["ink"], font=F["small"], anchor="w",
        ).pack(side="left")
        tk.Label(tf_num, text="編號格式：", font=F["small"], fg=C["ink_soft"], bg=C["surface"]).pack(side="left", padx=(14, 4))
        ttk.Combobox(
            tf_num, textvariable=self.tf_vars["num_format"], values=list(CAPTION_NUM_FORMATS),
            state="readonly", width=24, font=F["small"],
        ).pack(side="left")

        tf_grid = tk.Frame(b_tf, bg=C["surface"])
        tf_grid.pack(fill="x")
        for col_i, h in enumerate(["項目", "粗體", "斜體", "說明"]):
            tk.Label(
                tf_grid, text=h, font=F["small"], fg=C["ink_soft"], bg=C["inset"],
                padx=8, pady=5, anchor="center" if col_i in (1, 2) else "w",
            ).grid(row=0, column=col_i, sticky="ew", padx=1, pady=(0, 4))

        tf_rows = [
            ("表編號（表 *.*）", "tbl_label_bold", "tbl_label_italic", "置於表標題上一行（APA 7th 預設：粗體、非斜體）"),
            ("表標題", "tbl_title_bold", "tbl_title_italic", "表格名稱說明（APA 7th 預設：非粗體、斜體）"),
            ("圖編號（圖 *.*）", "fig_label_bold", "fig_label_italic", "置於圖標題上一行（APA 7th 預設：粗體、非斜體）"),
            ("圖標題", "fig_title_bold", "fig_title_italic", "圖片名稱說明（APA 7th 預設：非粗體、斜體）"),
        ]
        for r_i, (label, b_key, i_key, desc) in enumerate(tf_rows, start=1):
            tk.Label(tf_grid, text=label, font=F["small"], fg=C["ink"], bg=C["surface"],
                     padx=6, anchor="w").grid(row=r_i, column=0, sticky="w", pady=3)
            tk.Checkbutton(
                tf_grid, variable=self.tf_vars[b_key], bg=C["surface"], activebackground=C["surface"],
                selectcolor=C["surface"],
            ).grid(row=r_i, column=1, padx=8, pady=3)
            tk.Checkbutton(
                tf_grid, variable=self.tf_vars[i_key], bg=C["surface"], activebackground=C["surface"],
                selectcolor=C["surface"],
            ).grid(row=r_i, column=2, padx=8, pady=3)
            tk.Label(tf_grid, text=desc, font=F["small"], fg=C["ink_mute"], bg=C["surface"],
                     padx=6, anchor="w").grid(row=r_i, column=3, sticky="w", pady=3)
        tf_grid.columnconfigure(3, weight=1)

    def _build_files_card(self, parent):
        card, inner = self._card(parent, "STEP 01", "選擇 LaTeX 檔案")
        card.grid(row=0, column=0, sticky="nsew", padx=(0, 8), pady=(0, 8))

        toolbar = tk.Frame(inner, bg=C["surface"])
        toolbar.pack(fill="x")
        self._button(toolbar, "＋ 選擇 .tex", self.select_files, primary=True).pack(side="left")
        self._button(toolbar, "↑ 上移", self.move_selected_up).pack(side="left", padx=(6, 0))
        self._button(toolbar, "↓ 下移", self.move_selected_down).pack(side="left", padx=(4, 0))
        self._button(toolbar, "移除", self.remove_selected).pack(side="left", padx=(6, 0))
        self._button(toolbar, "清空", self.clear_files).pack(side="left", padx=(4, 0))
        tk.Label(toolbar, textvariable=self.count_text, font=F["small"], fg=C["ink_soft"],
                 bg=C["surface"]).pack(side="right")

        tree_wrap = tk.Frame(inner, bg=C["surface"])
        tree_wrap.pack(fill="both", expand=True, pady=(14, 0))
        self.tree = ttk.Treeview(
            tree_wrap, columns=("name", "status", "dir"), show="headings",
            style="Mod.Treeview", selectmode="extended",
        )
        self.tree.heading("name", text="檔名")
        self.tree.heading("status", text="狀態")
        self.tree.heading("dir", text="所在資料夾")
        self.tree.column("name", width=190, anchor="w")
        self.tree.column("status", width=80, anchor="center", stretch=False)
        self.tree.column("dir", width=300, anchor="w")
        sb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview,
                           style="Vertical.TScrollbar")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.tag_configure("wait", foreground=C["ink_mute"])
        self.tree.tag_configure("run", foreground=C["accent"])
        self.tree.tag_configure("ok", foreground=C["ok"])
        self.tree.tag_configure("warn", foreground=C["warn"])
        self.tree.tag_configure("err", foreground=C["err"])

        self.drop_hint = tk.Label(
            inner, text="提示：可直接拖曳 .tex 至視窗；使用「↑ 上移／↓ 下移」可手動調整合併順序",
            font=F["small"], fg=C["ink_mute"], bg=C["surface"])
        self.drop_hint.pack(anchor="w", pady=(10, 0))

    def _build_settings_card(self, parent):
        card, outer_body = self._card(parent, "STEP 02", "輸出與文獻設定")
        card.grid(row=0, column=1, sticky="nsew", padx=(8, 0), pady=(0, 8))

        # 內建可捲動區域，視窗縮小時不裁切底部選項
        canvas = tk.Canvas(outer_body, bg=C["surface"], highlightthickness=0, bd=0)
        sb = ttk.Scrollbar(outer_body, orient="vertical", command=canvas.yview,
                           style="Vertical.TScrollbar")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y", padx=(4, 0))

        inner = tk.Frame(canvas, bg=C["surface"])
        win_id = canvas.create_window((0, 0), window=inner, anchor="nw")
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(win_id, width=e.width))
        self._bind_mousewheel(canvas, inner)
        inner.columnconfigure(0, weight=1)

        row = 0
        row = self._field(
            inner, row, "輸出資料夾", self.output_dir, self.select_output_dir, "選擇",
            hint="留空則輸出至原 .tex 所在資料夾")
        row = self._field(
            inner, row, "參考文獻檔 (.bib)", self.bib_text, self.select_bib, "指定",
            hint="自動讀取 \\bibliography{…}；找不到時用同資料夾 references.bib",
            extra=lambda p: self._link(p, "改回自動偵測", self.clear_bib, bg=C["surface"]))
        csl_hint = (
            "留空使用內建 APA 第 7 版（csl/apa-7th.csl）"
            if os.path.isfile(DEFAULT_CSL)
            else "留空為 Pandoc 預設（Chicago）；可下載 APA 等 CSL 樣式"
        )
        row = self._field(
            inner, row, "引用樣式 (.csl)", self.csl_path, self.select_csl, "選擇",
            hint=csl_hint,
            extra=lambda p: self._link(p, "Zotero 樣式庫", lambda: webbrowser.open(CSL_URL),
                                       bg=C["surface"]))
        row = self._field(
            inner, row, "Word 樣式範本 (.docx)", self.template_path, self.select_template, "選擇",
            hint="選填：沿用範本的字型、標題與段落樣式")

        # 分隔線 + 功能開關區
        tk.Frame(inner, bg=C["line"], height=1).grid(
            row=row, column=0, columnspan=2, sticky="ew", pady=(10, 8))
        row += 1

        checks = [
            (f"參考文獻標題使用「{REF_TITLE_ZH}」（關閉則為 References）", self.ref_title_on),
            ("中英文混排 APA 最佳化（中文用「、／等／無日期」，中文在前）", self.bilingual_apa_on),
            ("Word 紅字標記文獻異常（無日期／缺欄位）並輸出檢核報表", self.audit_mark_on),
            ("合併多個 .tex 為單一檔後再轉為 Word（依左側檔案順序）", self.merge_tex_on),
        ]
        for text, var in checks:
            cb = tk.Checkbutton(
                inner, text=text, variable=var,
                bg=C["surface"], activebackground=C["surface"],
                selectcolor=C["surface"], fg=C["ink"], font=F["small"],
                anchor="w", justify="left",
            )
            cb.grid(row=row, column=0, columnspan=2, sticky="ew", pady=(3, 0))
            cb.bind("<Configure>", lambda e, w=cb: w.config(wraplength=max(240, e.width - 28)))
            row += 1

    def _build_action_bar(self, parent):
        bar = tk.Frame(parent, bg=C["canvas"])
        bar.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(4, 8))
        self.btn_convert = self._button(bar, "開始批次轉換為 Word (.docx)",
                                        self.start_conversion, primary=True)
        self.btn_convert.configure(font=F["h2"], padx=24, pady=10)
        self.btn_convert.pack(side="left")
        right = tk.Frame(bar, bg=C["canvas"])
        right.pack(side="left", fill="x", expand=True, padx=(18, 0))
        self.progress = ttk.Progressbar(right, style="Accent.Horizontal.TProgressbar",
                                        mode="determinate", maximum=1, value=0)
        self.progress.pack(fill="x")
        self.lbl_progress = tk.Label(right, text="待命中", font=F["small"],
                                     fg=C["ink_soft"], bg=C["canvas"], anchor="w")
        self.lbl_progress.pack(fill="x", pady=(6, 0))
        self._button(bar, "查看執行紀錄 →", lambda: self.notebook.select(self.tab_log)).pack(side="right", padx=(14, 0))

    def _build_log_tab(self, parent):
        wrap = tk.Frame(parent, bg=C["canvas"])
        wrap.pack(fill="both", expand=True, pady=(10, 0))
        card, inner = self._card(wrap, "LOG", "執行紀錄")
        card.pack(fill="both", expand=True)

        toolbar = tk.Frame(inner, bg=C["surface"])
        toolbar.pack(fill="x", pady=(0, 10))
        self._button(toolbar, "複製全部紀錄", self._copy_log).pack(side="left")
        self._button(toolbar, "清空紀錄", self._clear_log).pack(side="left", padx=(8, 0))
        tk.Label(toolbar, text="轉換進度、Pandoc 訊息、紅字標記與檢核報表路徑皆會顯示於此",
                 font=F["small"], fg=C["ink_mute"], bg=C["surface"]).pack(side="right")

        term = tk.Frame(inner, bg=C["term_bg"])
        term.pack(fill="both", expand=True)
        self.log_text = tk.Text(
            term, bg=C["term_bg"], fg=C["term_fg"], relief="flat", bd=0,
            font=F["mono"], padx=14, pady=12, wrap="word", state="disabled",
            insertbackground=C["term_fg"], selectbackground="#1F2937",
        )
        sb = ttk.Scrollbar(term, orient="vertical", command=self.log_text.yview,
                           style="Vertical.TScrollbar")
        self.log_text.configure(yscrollcommand=sb.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.log_text.tag_configure("ok", foreground=C["term_ok"])
        self.log_text.tag_configure("warn", foreground=C["term_warn"])
        self.log_text.tag_configure("err", foreground=C["term_err"])
        self.log_text.tag_configure("info", foreground=C["term_info"])
        self.log_text.tag_configure("dim", foreground=C["term_dim"])

    def _clear_log(self):
        self.log_text.config(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.config(state="disabled")

    def _copy_log(self):
        content = self.log_text.get("1.0", "end-1c")
        self.root.clipboard_clear()
        self.root.clipboard_append(content)
        self.log("已複製全部執行紀錄至剪貼簿。", "info")

    # --- Pandoc 狀態 pill ---
    def _refresh_pandoc_pill(self):
        if self.pandoc_version:
            self.pill.config(text=f"●  {self.pandoc_version} 已就緒", fg=C["ok"], bg=C["ok_soft"],
                             cursor="arrow")
            self.pill.unbind("<Button-1>")
        else:
            self.pill.config(text="●  未偵測到 Pandoc（點此下載安裝）", fg=C["err"],
                             bg=C["err_soft"], cursor="hand2")
            self.pill.bind("<Button-1>", lambda e: webbrowser.open(PANDOC_URL))

    # --- 拖曳 ---
    def _bind_drop(self):
        if DND_AVAILABLE:
            self.root.drop_target_register(DND_FILES)
            self.root.dnd_bind("<<Drop>>", self._on_drop)
            self.dnd_active = True
            return
        if os.name == "nt":
            self.dnd_active = self._enable_windows_dnd()

    def _enable_windows_dnd(self):
        """使用 Windows 原生 comctl32 SetWindowSubclass + WM_DROPFILES 啟用拖曳（免 tkinterdnd2）。"""
        try:
            import ctypes
            from ctypes import wintypes

            user32 = ctypes.windll.user32
            shell32 = ctypes.windll.shell32
            comctl32 = ctypes.windll.comctl32

            WM_DROPFILES = 0x0233
            WM_COPYGLOBALDATA = 0x0049
            WM_NCDESTROY = 0x0082
            MSGFLT_ALLOW = 1
            SUBCLASS_ID = 0x2026

            LRESULT = ctypes.c_ssize_t
            WPARAM = ctypes.c_size_t
            LPARAM = ctypes.c_ssize_t
            UINT_PTR = ctypes.c_size_t
            DWORD_PTR = ctypes.c_size_t

            SUBCLASSPROC = ctypes.WINFUNCTYPE(
                LRESULT, wintypes.HWND, wintypes.UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR
            )

            user32.GetParent.argtypes = [wintypes.HWND]
            user32.GetParent.restype = wintypes.HWND

            comctl32.SetWindowSubclass.argtypes = [wintypes.HWND, SUBCLASSPROC, UINT_PTR, DWORD_PTR]
            comctl32.SetWindowSubclass.restype = wintypes.BOOL
            comctl32.RemoveWindowSubclass.argtypes = [wintypes.HWND, SUBCLASSPROC, UINT_PTR]
            comctl32.RemoveWindowSubclass.restype = wintypes.BOOL
            comctl32.DefSubclassProc.argtypes = [wintypes.HWND, wintypes.UINT, WPARAM, LPARAM]
            comctl32.DefSubclassProc.restype = LRESULT

            shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
            shell32.DragAcceptFiles.restype = None
            shell32.DragQueryFileW.argtypes = [ctypes.c_void_p, wintypes.UINT, wintypes.LPWSTR, wintypes.UINT]
            shell32.DragQueryFileW.restype = wintypes.UINT
            shell32.DragFinish.argtypes = [ctypes.c_void_p]
            shell32.DragFinish.restype = None

            self.root.update_idletasks()
            hwnd = user32.GetParent(self.root.winfo_id()) or self.root.winfo_id()

            # 允許檔案總管拖曳訊息（避免權限差異被 UIPI 阻擋）
            try:
                user32.ChangeWindowMessageFilterEx.argtypes = [
                    wintypes.HWND, wintypes.UINT, wintypes.DWORD, ctypes.c_void_p,
                ]
                user32.ChangeWindowMessageFilterEx.restype = wintypes.BOOL
                user32.ChangeWindowMessageFilterEx(hwnd, WM_DROPFILES, MSGFLT_ALLOW, None)
                user32.ChangeWindowMessageFilterEx(hwnd, WM_COPYGLOBALDATA, MSGFLT_ALLOW, None)
            except Exception:  # noqa: BLE001
                pass

            shell32.DragAcceptFiles(hwnd, True)

            def _subclass_proc(h, msg, wp, lp, uid, ref_data):
                try:
                    if msg == WM_DROPFILES:
                        hdrop = ctypes.c_void_p(wp)
                        try:
                            count = shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
                            paths = []
                            for i in range(count):
                                length = shell32.DragQueryFileW(hdrop, i, None, 0)
                                if length > 0:
                                    buf = ctypes.create_unicode_buffer(length + 1)
                                    shell32.DragQueryFileW(hdrop, i, buf, length + 1)
                                    paths.append(buf.value)
                        finally:
                            shell32.DragFinish(hdrop)
                        # 僅透過純 Python queue 傳回主迴圈，避免在 WNDPROC 內重入 Tcl/Tk 造成閃退
                        if paths:
                            self.events.put(("drop", paths))
                        return 0
                    if msg == WM_NCDESTROY:
                        comctl32.RemoveWindowSubclass(h, self._win_dnd_proc, uid)
                except Exception:  # noqa: BLE001
                    pass
                return comctl32.DefSubclassProc(h, msg, wp, lp)

            self._win_dnd_proc = SUBCLASSPROC(_subclass_proc)
            return bool(comctl32.SetWindowSubclass(hwnd, self._win_dnd_proc, SUBCLASS_ID, 0))
        except Exception:  # noqa: BLE001
            return False

    def _on_drop(self, event):
        self.add_files(self.root.tk.splitlist(event.data))

    # --- 日誌（僅主執行緒操作 Text，背景執行緒透過 queue 傳遞）---
    def log(self, message, tag="info"):
        stamp = time.strftime("%H:%M:%S")
        self.log_text.config(state="normal")
        self.log_text.insert("end", f"[{stamp}] ", "dim")
        self.log_text.insert("end", message + "\n", tag)
        self.log_text.see("end")
        self.log_text.config(state="disabled")

    def _poll_events(self):
        try:
            while True:
                kind, *payload = self.events.get_nowait()
                if kind == "log":
                    self.log(*payload)
                elif kind == "status":
                    self._set_row_status(*payload)
                elif kind == "progress":
                    self._set_progress(*payload)
                elif kind == "drop":
                    self.notebook.select(0)
                    self.add_files(*payload)
                elif kind == "done":
                    self._on_done(*payload)
        except queue.Empty:
            pass
        self.root.after(80, self._poll_events)

    # --- 檔案清單 ---
    def _refresh_count(self):
        n = len(self.files)
        self.count_text.set(f"已載入 {n} 個 .tex" if n else "尚未載入檔案")

    def add_files(self, paths):
        added = 0
        for raw in paths:
            path = os.path.normpath(raw)
            if not (os.path.isfile(path) and path.lower().endswith(".tex")):
                self.log(f"[略過] 非 .tex 檔案：{os.path.basename(path)}", "warn")
                continue
            if path in self.files:
                continue
            self.files.append(path)
            self.tree.insert("", "end", iid=path,
                             values=(os.path.basename(path), "待轉換", os.path.dirname(path)),
                             tags=("wait",))
            added += 1
        self._refresh_count()
        if added:
            self.log(f"已新增 {added} 個 .tex 檔案（共 {len(self.files)} 個）。", "ok")

    def select_files(self):
        files = filedialog.askopenfilenames(
            title="選擇 LaTeX 檔案", filetypes=[("LaTeX 檔案", "*.tex"), ("所有檔案", "*.*")])
        if files:
            self.add_files(files)

    def move_selected_up(self):
        sel = list(self.tree.selection())
        if not sel:
            return
        indices = sorted(self.files.index(iid) for iid in sel if iid in self.files)
        if not indices or indices[0] == 0:
            return
        for idx in indices:
            self.files[idx - 1], self.files[idx] = self.files[idx], self.files[idx - 1]
            self.tree.move(self.files[idx - 1], "", idx - 1)
        self.tree.selection_set(sel)
        self.tree.see(sel[0])

    def move_selected_down(self):
        sel = list(self.tree.selection())
        if not sel:
            return
        indices = sorted((self.files.index(iid) for iid in sel if iid in self.files), reverse=True)
        if not indices or indices[0] >= len(self.files) - 1:
            return
        for idx in indices:
            self.files[idx + 1], self.files[idx] = self.files[idx], self.files[idx + 1]
            self.tree.move(self.files[idx + 1], "", idx + 1)
        self.tree.selection_set(sel)
        self.tree.see(sel[-1])

    def remove_selected(self):
        for iid in self.tree.selection():
            self.tree.delete(iid)
            if iid in self.files:
                self.files.remove(iid)
        self._refresh_count()

    def clear_files(self):
        self.tree.delete(*self.tree.get_children())
        self.files.clear()
        self._refresh_count()
        self.log("已清空待轉換列表。", "dim")

    # --- 設定 ---
    def _bib_auto_text(self):
        return "自動偵測（依 .tex 內的 \\bibliography 指令）"

    def select_output_dir(self):
        d = filedialog.askdirectory(title="選擇輸出資料夾")
        if d:
            self.output_dir.set(d)

    def select_bib(self):
        files = filedialog.askopenfilenames(
            title="選擇參考文獻檔", filetypes=[("BibTeX 檔案", "*.bib"), ("所有檔案", "*.*")])
        if files:
            self.bib_manual = [os.path.normpath(f) for f in files]
            self.bib_text.set("已指定：" + "、".join(os.path.basename(f) for f in self.bib_manual))
            self.log(f"已指定參考文獻檔：{', '.join(os.path.basename(f) for f in self.bib_manual)}", "info")

    def clear_bib(self):
        self.bib_manual = []
        self.bib_text.set(self._bib_auto_text())

    def select_csl(self):
        f = filedialog.askopenfilename(title="選擇引用樣式", filetypes=[("CSL 樣式", "*.csl"), ("所有檔案", "*.*")])
        if f:
            self.csl_path.set(os.path.normpath(f))

    def select_template(self):
        f = filedialog.askopenfilename(title="選擇 Word 參考樣式範本", filetypes=[("Word 文件", "*.docx")])
        if f:
            self.template_path.set(os.path.normpath(f))

    # --- 轉換 ---
    def _set_row_status(self, iid, text, tag):
        if iid in self.tree.get_children():
            self.tree.set(iid, "status", text)
            self.tree.item(iid, tags=(tag,))

    def _set_progress(self, value, text):
        self.progress["value"] = value
        self.lbl_progress.config(text=text)

    def start_conversion(self):
        if self.busy:
            return
        if not self.files:
            messagebox.showwarning("提示", "請先選擇或拖曳至少一個 .tex 檔案。")
            return
        if not find_pandoc():
            messagebox.showerror("缺少 Pandoc", "找不到 pandoc 指令，請先安裝後重新開啟程式。")
            return

        try:
            layout_cfg = self._collect_layout_settings()
            fm_cfg = self._collect_front_matter_settings()
        except ValueError as e:
            messagebox.showwarning("設定數值錯誤", str(e))
            return

        self._save_all_settings(quiet=True)

        settings = {
            "output_dir": self.output_dir.get(),
            "template": self.template_path.get(),
            "csl": self.csl_path.get(),
            "bib_manual": list(self.bib_manual),
            "ref_title": REF_TITLE_ZH if self.ref_title_on.get() else "",
            "ref_title_effective": REF_TITLE_ZH if self.ref_title_on.get() else REF_TITLE_DEFAULT,
            "bilingual_apa": self.bilingual_apa_on.get(),
            "audit_mark": self.audit_mark_on.get(),
            "merge_tex": self.merge_tex_on.get(),
            "layout": layout_cfg,
            "front_matter": fm_cfg,
        }
        self.busy = True
        self.btn_convert.config(state="disabled", text="轉換進行中…")
        for iid in self.files:
            self._set_row_status(iid, "等待", "wait")
        max_steps = 1 if settings["merge_tex"] else len(self.files)
        self.progress.config(maximum=max_steps)
        self._set_progress(0, f"0 / {max_steps}")
        mode_txt = "合併轉檔" if settings["merge_tex"] else "批次轉換"
        self.log(f"—— 開始{mode_txt}（共 {len(self.files)} 個 .tex）——", "info")
        threading.Thread(target=self._worker, args=(list(self.files), settings), daemon=True).start()

    def _worker(self, files, s):
        if s.get("merge_tex"):
            self._worker_merged(files, s)
            return
        ok_n = warn_n = fail_n = 0
        outputs = []
        total = len(files)
        for idx, tex in enumerate(files, 1):
            name = os.path.basename(tex)
            self.events.put(("status", tex, "轉換中", "run"))
            tex_dir = os.path.dirname(tex)
            target_dir = s["output_dir"] or tex_dir
            docx = os.path.join(target_dir, os.path.splitext(name)[0] + ".docx")

            try:
                os.makedirs(target_dir, exist_ok=True)
                bibs = s["bib_manual"] or detect_bib_files(tex)
                if bibs:
                    self.events.put(("log", f"[{name}] 參考文獻檔：{', '.join(os.path.basename(b) for b in bibs)}", "info"))
                elif has_citations(tex):
                    self.events.put(("log", f"[{name}] 偵測到 \\cite 但找不到 .bib，文獻不會出現在 Word。請按「指定」選擇 .bib。", "warn"))

                cmd = build_pandoc_command(
                    tex, docx, bibs, s["csl"], s["template"], s["ref_title"], s["bilingual_apa"],
                )
                self.events.put(("log", f"正在轉換：{name} ...", "dim"))
                result = subprocess.run(
                    cmd, cwd=tex_dir, capture_output=True, text=True,
                    encoding="utf-8", errors="replace", creationflags=CREATE_NO_WINDOW,
                )
            except FileNotFoundError:
                self.events.put(("log", "[嚴重錯誤] 找不到 pandoc，已中止。", "err"))
                break
            except Exception as e:  # noqa: BLE001
                self.events.put(("log", f"[例外錯誤] {name}：{e}", "err"))
                fail_n += 1
                self.events.put(("status", tex, "失敗", "err"))
                self.events.put(("progress", idx, f"{idx} / {total}"))
                continue

            for line in result.stderr.splitlines():
                if line.strip():
                    tag = "warn" if "WARNING" in line else ("err" if "ERROR" in line else "dim")
                    self.events.put(("log", line, tag))

            missing_cites = extract_missing_citations(result.stderr)

            if result.returncode == 0 and os.path.isfile(docx):
                outputs.append(docx)
                if s.get("layout", {}).get("enabled"):
                    try:
                        apply_docx_layout(docx, s["layout"])
                        self.events.put(("log", f"[版面] {name}：已套用論文頁面邊界、字型與各階層段落格式。", "ok"))
                    except Exception as e:  # noqa: BLE001
                        self.events.put(("log", f"[版面警告] {name}：套用版面格式失敗：{e}", "warn"))
                if s.get("front_matter"):
                    try:
                        added_fm = insert_front_matter_docx(docx, s["front_matter"], s.get("layout"))
                        if added_fm:
                            self.events.put(("log", f"[前置頁] {name}：已自動產生 {'、'.join(added_fm)}。", "ok"))
                    except Exception as e:  # noqa: BLE001
                        self.events.put(("log", f"[前置頁警告] {name}：產生封面／目錄失敗：{e}", "warn"))
                if bibs:
                    if docx_has_bibliography(docx, s["ref_title_effective"]):
                        self.events.put(("log", f"[驗證] {name}：Word 內已含參考文獻清單。", "ok"))
                    else:
                        self.events.put(("log", f"[提醒] {name}：未在 Word 找到參考文獻區段，請確認 \\cite 的 key 與 .bib 相符。", "warn"))

                audit_res = audit_citations(tex, bibs, missing_cites) if (bibs or missing_cites) else None
                if audit_res and s.get("audit_mark", True):
                    if audit_res["issue_count"] > 0:
                        try:
                            marked_n = highlight_issues_in_docx(docx, audit_res, s.get("layout"))
                            self.events.put((
                                "log",
                                f"[紅字標記] {name}：發現 {audit_res['issue_count']} 筆文獻異常，已於 Word 內標紅 {marked_n} 處。",
                                "warn",
                            ))
                        except Exception as e:  # noqa: BLE001
                            self.events.put(("log", f"[紅字標記失敗] {name}：{e}", "warn"))
                    try:
                        rpt = write_audit_report(docx, tex, bibs, audit_res)
                        self.events.put(("log", f"[檢核報表] 已輸出：{os.path.basename(rpt)}", "info"))
                    except Exception as e:  # noqa: BLE001
                        self.events.put(("log", f"[報表錯誤] {name}：{e}", "warn"))

                if missing_cites:
                    self.events.put((
                        "log",
                        f"[缺漏文獻] {name}：有 {len(missing_cites)} 筆引用在 .bib 找不到：{', '.join(missing_cites)}",
                        "warn",
                    ))
                    warn_n += 1
                    ok_n += 1
                    self.events.put(("status", tex, f"缺{len(missing_cites)}筆", "warn"))
                elif audit_res and audit_res["issue_count"] > 0:
                    self.events.put(("log", f"[成功·待檢視] {name} → {docx}（有 {audit_res['issue_count']} 筆文獻欄位待補，請見檢核報表）", "warn"))
                    warn_n += 1
                    ok_n += 1
                    self.events.put(("status", tex, f"待補{audit_res['issue_count']}筆", "warn"))
                else:
                    self.events.put(("log", f"[成功] {name} → {docx}", "ok"))
                    ok_n += 1
                    self.events.put(("status", tex, "完成", "ok"))
            else:
                self.events.put(("log", f"[失敗] {name}（返回碼 {result.returncode}）", "err"))
                fail_n += 1
                self.events.put(("status", tex, "失敗", "err"))
            self.events.put(("progress", idx, f"{idx} / {total}　成功 {ok_n}　失敗 {fail_n}"))

        self.events.put(("done", ok_n, fail_n, warn_n, outputs))

    def _worker_merged(self, files, s):
        """依清單順序合併所有 .tex 為單一 .tex 後再轉換為單一 .docx。"""
        ok_n = warn_n = fail_n = 0
        outputs = []
        for tex in files:
            self.events.put(("status", tex, "合併中", "run"))

        first_tex = files[0]
        first_dir = os.path.dirname(first_tex)
        first_stem = os.path.splitext(os.path.basename(first_tex))[0]
        target_dir = s["output_dir"] or first_dir
        merged_tex = os.path.join(target_dir, f"{first_stem}_合併.tex")
        docx = os.path.join(target_dir, f"{first_stem}_合併.docx")
        name = os.path.basename(merged_tex)

        try:
            os.makedirs(target_dir, exist_ok=True)
            order_desc = " → ".join(os.path.basename(p) for p in files)
            self.events.put(("log", f"[合併順序] {order_desc}", "info"))
            merge_tex_files(files, merged_tex)
            self.events.put(("log", f"[合併完成] 已產生合併檔：{merged_tex}", "ok"))

            if s["bib_manual"]:
                bibs = list(s["bib_manual"])
            else:
                bibs = []
                for p in files:
                    for b in detect_bib_files(p):
                        if b not in bibs:
                            bibs.append(b)
            if bibs:
                self.events.put(("log", f"[{name}] 參考文獻檔：{', '.join(os.path.basename(b) for b in bibs)}", "info"))
            elif has_citations(merged_tex):
                self.events.put(("log", f"[{name}] 偵測到 \\cite 但找不到 .bib，文獻不會出現在 Word。請按「指定」選擇 .bib。", "warn"))

            extra_dirs = [os.path.dirname(p) for p in files]
            cmd = build_pandoc_command(
                merged_tex, docx, bibs, s["csl"], s["template"], s["ref_title"],
                s["bilingual_apa"], extra_resource_dirs=extra_dirs,
            )
            self.events.put(("log", f"正在轉換合併檔：{name} ...", "dim"))
            result = subprocess.run(
                cmd, cwd=first_dir, capture_output=True, text=True,
                encoding="utf-8", errors="replace", creationflags=CREATE_NO_WINDOW,
            )
        except FileNotFoundError:
            self.events.put(("log", "[嚴重錯誤] 找不到 pandoc，已中止。", "err"))
            for tex in files:
                self.events.put(("status", tex, "失敗", "err"))
            self.events.put(("done", 0, 1, 0))
            return
        except Exception as e:  # noqa: BLE001
            self.events.put(("log", f"[例外錯誤] 合併轉檔失敗：{e}", "err"))
            for tex in files:
                self.events.put(("status", tex, "失敗", "err"))
            self.events.put(("progress", 1, "1 / 1　成功 0　失敗 1"))
            self.events.put(("done", 0, 1, 0))
            return

        for line in result.stderr.splitlines():
            if line.strip():
                tag = "warn" if "WARNING" in line else ("err" if "ERROR" in line else "dim")
                self.events.put(("log", line, tag))

        missing_cites = extract_missing_citations(result.stderr)

        if result.returncode == 0 and os.path.isfile(docx):
            outputs.append(docx)
            if s.get("layout", {}).get("enabled"):
                try:
                    apply_docx_layout(docx, s["layout"])
                    self.events.put(("log", f"[版面] {name}：已套用論文頁面邊界、字型與各階層段落格式。", "ok"))
                except Exception as e:  # noqa: BLE001
                    self.events.put(("log", f"[版面警告] {name}：套用版面格式失敗：{e}", "warn"))
            if s.get("front_matter"):
                try:
                    added_fm = insert_front_matter_docx(docx, s["front_matter"], s.get("layout"))
                    if added_fm:
                        self.events.put(("log", f"[前置頁] {name}：已自動產生 {'、'.join(added_fm)}。", "ok"))
                except Exception as e:  # noqa: BLE001
                    self.events.put(("log", f"[前置頁警告] {name}：產生封面／目錄失敗：{e}", "warn"))
            if bibs:
                if docx_has_bibliography(docx, s["ref_title_effective"]):
                    self.events.put(("log", f"[驗證] {name}：Word 內已含參考文獻清單。", "ok"))
                else:
                    self.events.put(("log", f"[提醒] {name}：未在 Word 找到參考文獻區段，請確認 \\cite 的 key 與 .bib 相符。", "warn"))

            audit_res = audit_citations(merged_tex, bibs, missing_cites) if (bibs or missing_cites) else None
            if audit_res and s.get("audit_mark", True):
                if audit_res["issue_count"] > 0:
                    try:
                        marked_n = highlight_issues_in_docx(docx, audit_res, s.get("layout"))
                        self.events.put((
                            "log",
                            f"[紅字標記] {name}：發現 {audit_res['issue_count']} 筆文獻異常，已於 Word 內標紅 {marked_n} 處。",
                            "warn",
                        ))
                    except Exception as e:  # noqa: BLE001
                        self.events.put(("log", f"[紅字標記失敗] {name}：{e}", "warn"))
                try:
                    rpt = write_audit_report(docx, merged_tex, bibs, audit_res)
                    self.events.put(("log", f"[檢核報表] 已輸出：{os.path.basename(rpt)}", "info"))
                except Exception as e:  # noqa: BLE001
                    self.events.put(("log", f"[報表錯誤] {name}：{e}", "warn"))

            if missing_cites:
                self.events.put((
                    "log",
                    f"[缺漏文獻] {name}：有 {len(missing_cites)} 筆引用在 .bib 找不到：{', '.join(missing_cites)}",
                    "warn",
                ))
                warn_n = 1
                ok_n = 1
                row_txt, row_tag = f"缺{len(missing_cites)}筆", "warn"
            elif audit_res and audit_res["issue_count"] > 0:
                self.events.put(("log", f"[成功·待檢視] 合併檔 → {docx}（有 {audit_res['issue_count']} 筆文獻欄位待補，請見檢核報表）", "warn"))
                warn_n = 1
                ok_n = 1
                row_txt, row_tag = f"待補{audit_res['issue_count']}筆", "warn"
            else:
                self.events.put(("log", f"[成功] 合併檔 → {docx}", "ok"))
                ok_n = 1
                row_txt, row_tag = "已合併", "ok"
            for tex in files:
                self.events.put(("status", tex, row_txt, row_tag))
        else:
            self.events.put(("log", f"[失敗] {name}（返回碼 {result.returncode}）", "err"))
            fail_n = 1
            for tex in files:
                self.events.put(("status", tex, "失敗", "err"))

        self.events.put(("progress", 1, f"1 / 1　成功 {ok_n}　失敗 {fail_n}"))
        self.events.put(("done", ok_n, fail_n, warn_n, outputs))

    def _open_output_file(self, path):
        if not path or not os.path.isfile(path):
            messagebox.showwarning("找不到檔案", f"檔案不存在：{path}")
            return
        try:
            if os.name == "nt":
                os.startfile(path)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("開啟失敗", f"無法開啟檔案：{e}")

    def _open_output_folder(self, path):
        folder = os.path.dirname(path) if path and os.path.isfile(path) else path
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("找不到資料夾", f"資料夾不存在：{folder}")
            return
        try:
            if os.name == "nt":
                if path and os.path.isfile(path):
                    subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
                else:
                    os.startfile(folder)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", folder])
            else:
                subprocess.Popen(["xdg-open", folder])
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("開啟失敗", f"無法開啟資料夾：{e}")

    def _show_done_dialog(self, ok_n, fail_n, warn_n, outputs):
        dlg = tk.Toplevel(self.root)
        dlg.title("轉換完成")
        dlg.configure(bg=C["surface"])
        dlg.resizable(False, False)
        dlg.transient(self.root)
        dlg.grab_set()

        wrap = tk.Frame(dlg, bg=C["surface"], padx=24, pady=20)
        wrap.pack(fill="both", expand=True)

        title_fg = C["ok"] if fail_n == 0 and warn_n == 0 else (C["warn"] if fail_n == 0 else C["err"])
        tk.Label(wrap, text="轉換完成！", font=F["h1"], fg=title_fg, bg=C["surface"], anchor="w").pack(fill="x")

        summary = f"成功：{ok_n} 筆　　失敗：{fail_n} 筆"
        if warn_n:
            summary += f"\n文獻提醒／待檢視：{warn_n} 筆（請見「執行紀錄」或檢核報表）"
        tk.Label(wrap, text=summary, font=F["body"], fg=C["ink"], bg=C["surface"],
                 justify="left", anchor="w").pack(fill="x", pady=(10, 6))

        target_file = outputs[0] if outputs else ""
        if outputs:
            info_txt = (
                f"輸出檔案：{os.path.basename(target_file)}"
                if len(outputs) == 1
                else f"已輸出 {len(outputs)} 個 Word 檔（首檔：{os.path.basename(target_file)}）"
            )
            tk.Label(wrap, text=info_txt, font=F["small"], fg=C["ink_soft"], bg=C["surface"],
                     anchor="w", wraplength=440, justify="left").pack(fill="x", pady=(2, 14))
        else:
            tk.Frame(wrap, bg=C["surface"], height=10).pack()

        btns = tk.Frame(wrap, bg=C["surface"])
        btns.pack(fill="x")
        if target_file:
            lbl_file = "開啟輸出檔案" if len(outputs) == 1 else "開啟首個輸出檔"
            self._button(
                btns, lbl_file,
                lambda: (self._open_output_file(target_file), dlg.destroy()),
                primary=True,
            ).pack(side="left")
            self._button(
                btns, "開啟輸出資料夾",
                lambda: (self._open_output_folder(target_file), dlg.destroy()),
            ).pack(side="left", padx=(8, 0))
        self._button(btns, "確定", dlg.destroy, primary=(not target_file)).pack(side="right")

        dlg.bind("<Escape>", lambda e: dlg.destroy())
        dlg.bind("<Return>", lambda e: dlg.destroy())

        dlg.update_idletasks()
        px = self.root.winfo_rootx() + (self.root.winfo_width() - dlg.winfo_width()) // 2
        py = self.root.winfo_rooty() + (self.root.winfo_height() - dlg.winfo_height()) // 2
        dlg.geometry(f"+{max(0, px)}+{max(0, py)}")

    def _on_done(self, ok_n, fail_n, warn_n=0, outputs=()):
        self.busy = False
        self.btn_convert.config(state="normal", text="開始批次轉換為 Word (.docx)")
        self.log("—— 批次作業完成 ——", "info")
        self.log(f"成功：{ok_n} 筆（含缺漏文獻警告：{warn_n} 筆），失敗：{fail_n} 筆。",
                 "ok" if fail_n == 0 and warn_n == 0 else "warn")
        self._show_done_dialog(ok_n, fail_n, warn_n, list(outputs or ()))


def main():
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # 高 DPI 螢幕清晰顯示
        except Exception:  # noqa: BLE001
            pass
    root = TkinterDnD.Tk() if DND_AVAILABLE else tk.Tk()
    ConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()

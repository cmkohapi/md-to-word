import re
import io
import streamlit as st
import streamlit.components.v1 as components
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

st.set_page_config(
    page_title="Markdown 轉 Word (.docx) 線上轉換工具",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# 預設國二數學考卷範例
SAMPLE_MATH = """# 國中二年級數學科隨堂小考卷
**單元：十字交乘法與因式分解**

**班級：__________ 　座號：__________ 　姓名：__________ 　得分：__________**

---

### 一、 實戰練習題（每題 10 分，共 100 分）
*請將下列各式因式分解（若為二次多項式，請化為最簡整係數一次因式之乘積）：*

1. $x^2 + 7x + 12 =$  
   <br><br>

2. $x^2 - 9x + 20 =$  
   <br><br>

3. $x^2 + 3x - 28 =$  
   <br><br>

4. $x^2 - 5x - 36 =$  
   <br><br>

5. $2x^2 + 7x + 3 =$  
   <br><br>

6. $3x^2 - 11x + 6 =$  
   <br><br>

7. $4x^2 + 4x - 15 =$  
   <br><br>

8. $6x^2 - 7x - 20 =$  
   <br><br>

9. $-2x^2 + 5x + 12 =$ *(提示：可先提出負號)*  
   <br><br>

10. $3x^2 + 15x - 42 =$ *(提示：記得先提公因式)*  
    <br><br>

---

### 二、 參考解答與解析

1. **$(x + 3)(x + 4)$**  
   *解析：* 找兩數相乘為 $+12$、相加為 $+7$，得 $+3$ 與 $+4$。

2. **$(x - 4)(x - 5)$**  
   *解析：* 找兩數相乘為 $+20$、相加為 $-9$，得 $-4$ 與 $-5$。

3. **$(x + 7)(x - 4)$**  
   *解析：* 找兩數相乘為 $-28$、相加為 $+3$，得 $+7$ 與 $-4$。

4. **$(x - 9)(x + 4)$**  
   *解析：* 找兩數相乘為 $-36$、相加為 $-5$，得 $-9$ 與 $+4$。

5. **$(2x + 1)(x + 3)$**  
   *解析：* $(2x)(3) + (1)(x) = 6x + x = 7x$。

6. **$(3x - 2)(x - 3)$**  
   *解析：* $(3x)(-3) + (-2)(x) = -9x - 2x = -11x$。

7. **$(2x - 3)(2x + 5)$**  
   *解析：* $(2x)(5) + (-3)(2x) = 10x - 6x = 4x$。

8. **$(3x + 4)(2x - 5)$**  
   *解析：* $(3x)(-5) + (4)(2x) = -15x + 8x = -7x$。

9. **$-(2x + 3)(x - 4)$** 或 **$(2x + 3)(4 - x)$**  
   *解析：* 原式 $= -(2x^2 - 5x - 12) = -(2x + 3)(x - 4)$。

10. **$3(x + 7)(x - 2)$**  
    *解析：* 先提公因式 $3$，原式 $= 3(x^2 + 5x - 14) = 3(x + 7)(x - 2)$。
"""

SAMPLE_GENERAL = """# 專案進度與教學規劃報告
**日期：2026年12月 　撰寫人：王老師**

---

### 1. 本週重點摘要
本系統支援標準 Markdown 語法轉換為原生 `.docx` 檔案，包含多層級標題、表格、引用區塊與數學符號。

> **教學提醒：** 匯出的 Word 檔可直接使用 Microsoft Word 或 Google Docs 開啟進行二次微調。

### 2. 課程進度表

| 週次 | 單元主題 | 教學重點 | 評量方式 |
| :--- | :--- | :--- | :--- |
| 第 1 週 | 乘法公式 | 和平方、差平方、平方差 | 隨堂練習 |
| 第 2 週 | 多項式加減 | 同類項合併與升降冪排列 | 學習單 |
| 第 3 週 | 十字交乘法 | 二次三項式因式分解 | 隨堂小考 |

### 3. 待辦事項
- 確認各班級小考卷印製份數
- 彙整學生常見迷思概念解析
"""

# 初始化 Session State
if "md_content" not in st.session_state:
    st.session_state.md_content = SAMPLE_MATH
if "file_stem" not in st.session_state:
    st.session_state.file_stem = "math_quiz_factorization"
if "last_uploaded_id" not in st.session_state:
    st.session_state.last_uploaded_id = None


def latex_to_unicode(text: str) -> str:
    """將行內 LaTeX 公式轉為清晰易讀的 Unicode 數學符號"""
    sup_map = str.maketrans("0123456789+-=()", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾")
    sub_map = str.maketrans("0123456789+-=()", "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎")

    def replace_math(match):
        expr = match.group(1)
        expr = expr.replace(r"\times", "×").replace(r"\div", "÷")
        expr = expr.replace(r"\pm", "±").replace(r"\mp", "∓")
        expr = expr.replace(r"\leq", "≤").replace(r"\geq", "≥").replace(r"\neq", "≠")
        expr = expr.replace(r"\approx", "≈").replace(r"\cdot", "·")
        expr = expr.replace(r"\sqrt", "√").replace(r"\pi", "π").replace(r"\infty", "∞")
        expr = expr.replace(r"\alpha", "α").replace(r"\beta", "β").replace(r"\theta", "θ")
        expr = re.sub(r"\frac\{([^{}]+)\}\{([^{}]+)\}", r"(/)", expr)
        expr = re.sub(r"\^\{([0-9+\-=()]+)\}", lambda m: m.group(1).translate(sup_map), expr)
        expr = re.sub(r"\^([0-9])", lambda m: m.group(1).translate(sup_map), expr)
        expr = re.sub(r"_\{([0-9+\-=()]+)\}", lambda m: m.group(1).translate(sub_map), expr)
        expr = re.sub(r"_([0-9])", lambda m: m.group(1).translate(sub_map), expr)
        expr = expr.replace("{", "").replace("}", "")
        return expr

    text = re.sub(r"\$\$(.+?)\$\$", replace_math, text, flags=re.DOTALL)
    text = re.sub(r"\$([^$
]+?)\$", replace_math, text)
    return text


def set_cell_background(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_paragraph_bottom_border(paragraph, color_hex="94A3B8", sz="6"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color_hex}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


def set_run_font(run, font_name: str, size_pt: float, bold=False, italic=False, color_rgb=None):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    if color_rgb:
        run.font.color.rgb = RGBColor(*color_rgb)


def add_formatted_runs(paragraph, text: str, font_name: str, size_pt: float, base_color=None, convert_math=True):
    """解析行內 **粗體**、*斜體*、`程式碼` 與 <br> 換行標籤"""
    if convert_math:
        text = latex_to_unicode(text)

    # 先依據 <br> / <br/> 切分換行
    br_parts = re.split(r"<br\s*/?>", text, flags=re.IGNORECASE)
    token_pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)")

    for idx, part in enumerate(br_parts):
        if idx > 0:
            paragraph.add_run().add_break()
        tokens = token_pattern.split(part)
        for tok in tokens:
            if not tok:
                continue
            if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
                r = paragraph.add_run(tok[2:-2])
                set_run_font(r, font_name, size_pt, bold=True, color_rgb=base_color)
            elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
                r = paragraph.add_run(tok[1:-1])
                set_run_font(r, font_name, size_pt, italic=True, color_rgb=base_color)
            elif tok.startswith("`") and tok.endswith("`") and len(tok) > 2:
                r = paragraph.add_run(tok[1:-1])
                set_run_font(r, "Consolas", size_pt - 0.5, color_rgb=(180, 35, 24))
            else:
                r = paragraph.add_run(tok)
                set_run_font(r, font_name, size_pt, color_rgb=base_color)


def build_docx(md_text: str, theme: str, font_name: str, font_size: int, line_spacing: float, convert_math: bool) -> bytes:
    """使用 python-docx 生成原生 Word (.docx) 檔案"""
    doc = Document()

    # 設定 A4 邊界
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.2)
        section.right_margin = Cm(2.2)

    # 主題配色設定
    if theme == "現代商務風":
        h1_color = (30, 58, 138)
        h2_color = (29, 78, 216)
        tbl_header_hex = "1E3A8A"
    elif theme == "標準報告風":
        h1_color = (15, 23, 42)
        h2_color = (51, 65, 85)
        tbl_header_hex = "334155"
    else:  # 學術/考卷排版風
        h1_color = (0, 0, 0)
        h2_color = (17, 24, 39)
        tbl_header_hex = "1F2937"

    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        raw_line = lines[i]
        stripped = raw_line.strip()

        # 純 <br> 留白行
        if re.fullmatch(r"(<br\s*/?>\s*)+", stripped, flags=re.IGNORECASE):
            br_count = len(re.findall(r"<br\s*/?>", stripped, flags=re.IGNORECASE))
            for _ in range(br_count):
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(2)
            i += 1
            continue

        # 空行
        if not stripped:
            i += 1
            continue

        # 水平分隔線
        if re.fullmatch(r"[-*_]{3,}", stripped):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(6)
            set_paragraph_bottom_border(p, "64748B", "8")
            i += 1
            continue

        # 標題 H1 ~ H3
        h_match = re.match(r"^(#{1,3})\s+(.+)$", stripped)
        if h_match:
            level = len(h_match.group(1))
            title_text = h_match.group(2)
            p = doc.add_paragraph()
            if level == 1:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if theme == "學術/考卷排版風" else WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.space_before = Pt(4)
                p.paragraph_format.space_after = Pt(8)
                add_formatted_runs(p, title_text, font_name, font_size + 6, base_color=h1_color, convert_math=convert_math)
                for r in p.runs:
                    r.bold = True
            elif level == 2:
                p.paragraph_format.space_before = Pt(10)
                p.paragraph_format.space_after = Pt(4)
                add_formatted_runs(p, title_text, font_name, font_size + 3, base_color=h2_color, convert_math=convert_math)
                for r in p.runs:
                    r.bold = True
            else:
                p.paragraph_format.space_before = Pt(8)
                p.paragraph_format.space_after = Pt(4)
                add_formatted_runs(p, title_text, font_name, font_size + 1.5, base_color=h2_color, convert_math=convert_math)
                for r in p.runs:
                    r.bold = True
            i += 1
            continue

        # 表格解析
        if stripped.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s:|-]+\|$", lines[i + 1].strip()):
            table_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                table_lines.append(lines[i].strip())
                i += 1
            headers = [c.strip() for c in table_lines[0].strip("|").split("|")]
            data_rows = []
            for r_line in table_lines[2:]:
                cells = [c.strip() for c in r_line.strip("|").split("|")]
                while len(cells) < len(headers):
                    cells.append("")
                data_rows.append(cells[:len(headers)])

            table = doc.add_table(rows=1 + len(data_rows), cols=len(headers))
            table.style = "Table Grid"
            table.alignment = WD_TABLE_ALIGNMENT.CENTER

            # 表頭
            for col_idx, h_text in enumerate(headers):
                cell = table.rows[0].cells[col_idx]
                set_cell_background(cell, tbl_header_hex)
                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(3)
                add_formatted_runs(p, h_text, font_name, font_size, base_color=(255, 255, 255), convert_math=convert_math)
                for r in p.runs:
                    r.bold = True

            # 資料列
            for row_idx, r_data in enumerate(data_rows):
                bg_hex = "F8FAFC" if row_idx % 2 == 1 else "FFFFFF"
                for col_idx, c_text in enumerate(r_data):
                    cell = table.rows[row_idx + 1].cells[col_idx]
                    set_cell_background(cell, bg_hex)
                    p = cell.paragraphs[0]
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after = Pt(2)
                    add_formatted_runs(p, c_text, font_name, font_size, base_color=(30, 41, 59), convert_math=convert_math)

            sp = doc.add_paragraph()
            sp.paragraph_format.space_after = Pt(4)
            continue

        # 引用區塊
        if stripped.startswith(">"):
            quote_text = re.sub(r"^>\s*", "", stripped)
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.8)
            p.paragraph_format.line_spacing = line_spacing
            p.paragraph_format.space_after = Pt(6)
            add_formatted_runs(p, quote_text, font_name, font_size, base_color=(71, 85, 105), convert_math=convert_math)
            i += 1
            continue

        # 無序清單
        ul_match = re.match(r"^[-*+]\s+(.+)$", stripped)
        if ul_match:
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.line_spacing = line_spacing
            p.paragraph_format.space_after = Pt(3)
            add_formatted_runs(p, ul_match.group(1), font_name, font_size, convert_math=convert_math)
            i += 1
            continue

        # 有序清單（如考卷題號 1. 2. ...）並合併緊接的縮排解析或 <br><br>
        ol_match = re.match(r"^(\d+\.)\s+(.+)$", stripped)
        if ol_match:
            num_prefix = ol_match.group(1)
            item_body = ol_match.group(2)
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.6)
            p.paragraph_format.first_line_indent = Cm(-0.6)
            p.paragraph_format.line_spacing = line_spacing
            p.paragraph_format.space_after = Pt(4)

            num_run = p.add_run(f"{num_prefix} ")
            set_run_font(num_run, font_name, font_size, bold=True)
            add_formatted_runs(p, item_body, font_name, font_size, convert_math=convert_math)

            # 檢查下一行是否為縮排的續行（例如解析或 <br><br>）
            while i + 1 < len(lines) and (lines[i + 1].startswith("   ") or lines[i + 1].startswith("\t")) and lines[i + 1].strip():
                i += 1
                cont_line = lines[i].strip()
                p.add_run().add_break()
                add_formatted_runs(p, cont_line, font_name, font_size, convert_math=convert_math)

            i += 1
            continue

        # 一般段落
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = line_spacing
        p.paragraph_format.space_after = Pt(5)
        add_formatted_runs(p, stripped, font_name, font_size, convert_math=convert_math)
        i += 1

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def render_a4_preview_html(md_text: str, theme: str, font_name: str, font_size: int, line_spacing: float) -> str:
    """使用 Marked.js + KaTeX 渲染擬真 A4 Word 預覽頁面"""
    if theme == "現代商務風":
        h1_css = "color:#1e3a8a; border-bottom:2px solid #1e3a8a; padding-bottom:6px; text-align:left;"
        h2_css = "color:#1d4ed8;"
        th_bg = "#1e3a8a"
    elif theme == "標準報告風":
        h1_css = "color:#0f172a; border-bottom:1px solid #cbd5e1; padding-bottom:6px; text-align:left;"
        h2_css = "color:#334155;"
        th_bg = "#334155"
    else:
        h1_css = "color:#000000; text-align:center; margin-bottom:6px;"
        h2_css = "color:#111827;"
        th_bg = "#1f2937"

    font_family_css = f"'{font_name}', 'BiauKai', 'DFKai-SB', 'Microsoft JhengHei', serif"
    escaped_md = md_text.replace("\\", "\\\\").replace("`", "\`").replace("${", "\${")

    return f"""
    <!DOCTYPE html>
    <html>
    <head>
      <meta charset="utf-8" />
      <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/katex@0.16.11/dist/katex.min.css">
      <script src="https://cdn.jsdelivr.net/npm/katex@0.16.11/dist/katex.min.js"></script>
      <script src="https://cdn.jsdelivr.net/npm/katex@0.16.11/dist/contrib/auto-render.min.js"></script>
      <script src="https://cdn.jsdelivr.net/npm/marked/marked.min.js"></script>
      <style>
        body {{
          margin: 0;
          padding: 16px;
          background: #e2e8f0;
          display: flex;
          justify-content: center;
          font-family: {font_family_css};
        }}
        .a4-sheet {{
          width: 100%;
          max-width: 794px;
          min-height: 1050px;
          background: #ffffff;
          box-shadow: 0 10px 25px rgba(15, 23, 42, 0.15);
          padding: 48px 54px;
          box-sizing: border-box;
          font-size: {font_size}pt;
          line-height: {line_spacing};
          color: #111827;
          overflow-wrap: break-word;
        }}
        .a4-sheet h1 {{ font-size: {font_size + 6}pt; margin-top: 0; {h1_css} }}
        .a4-sheet h2 {{ font-size: {font_size + 3}pt; {h2_css} margin-top: 16px; }}
        .a4-sheet h3 {{ font-size: {font_size + 1.5}pt; {h2_css} margin-top: 14px; margin-bottom: 6px; }}
        .a4-sheet hr {{ border: none; border-top: 1.5px solid #64748b; margin: 12px 0; }}
        .a4-sheet blockquote {{
          border-left: 4px solid #3b82f6;
          background: #f8fafc;
          margin: 10px 0;
          padding: 8px 14px;
          color: #475569;
        }}
        .a4-sheet table {{
          width: 100%;
          border-collapse: collapse;
          margin: 12px 0;
        }}
        .a4-sheet th {{
          background: {th_bg};
          color: #ffffff;
          padding: 8px 10px;
          border: 1px solid #cbd5e1;
          text-align: left;
        }}
        .a4-sheet td {{
          padding: 7px 10px;
          border: 1px solid #cbd5e1;
        }}
        .a4-sheet tr:nth-child(even) td {{ background: #f8fafc; }}
        .a4-sheet ol, .a4-sheet ul {{ padding-left: 24px; }}
        .a4-sheet li {{ margin-bottom: 6px; }}
      </style>
    </head>
    <body>
      <div class="a4-sheet" id="preview"></div>
      <script>
        const rawMd = `{escaped_md}`;
        marked.setOptions({{ breaks: true, gfm: true }});
        const el = document.getElementById('preview');
        el.innerHTML = marked.parse(rawMd);
        renderMathInElement(el, {{
          delimiters: [
            {{left: '$$', right: '$$', display: true}},
            {{left: '$', right: '$', display: false}}
          ],
          throwOnError: false
        }});
      </script>
    </body>
    </html>
    """


# --- 自訂頁面樣式 ---
st.markdown("""
<style>
  .block-container { padding-top: 1.2rem; padding-bottom: 1.5rem; max-width: 100%; }
  .header-banner {
    background: linear-gradient(135deg, #1e3a8a 0%, #2563eb 100%);
    color: white;
    padding: 14px 20px;
    border-radius: 10px;
    margin-bottom: 14px;
    display: flex;
    justify-content: space-between;
    align-items: center;
  }
  .header-banner h2 { margin: 0; font-size: 1.35rem; color: white; }
  .header-banner p { margin: 2px 0 0 0; font-size: 0.85rem; opacity: 0.9; }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="header-banner">
  <div>
    <h2>📄 Markdown 轉 Word (.docx) 線上轉換工作站</h2>
    <p>支援 .md 檔案上傳、LaTeX 數學公式即時渲染、A4 擬真預覽與原生 Word (.docx) 下載</p>
  </div>
</div>
""", unsafe_allow_html=True)

# --- 頂部控制列（上傳、範例切換、排版設定、下載按鈕） ---
ctrl1, ctrl2, ctrl3, ctrl4, ctrl5, ctrl6 = st.columns([2.2, 1.3, 1.3, 1.2, 1.2, 1.6])

with ctrl1:
    uploaded = st.file_uploader("📂 上傳 .md / .txt 檔案", type=["md", "txt", "markdown"], label_visibility="collapsed")
    if uploaded is not None:
        file_uid = f"{uploaded.name}_{uploaded.size}"
        if st.session_state.last_uploaded_id != file_uid:
            st.session_state.md_content = uploaded.read().decode("utf-8", errors="replace")
            st.session_state.file_stem = uploaded.name.rsplit(".", 1)[0]
            st.session_state.last_uploaded_id = file_uid
            st.rerun()

with ctrl2:
    if st.button("📐 載入數學考卷範例", use_container_width=True):
        st.session_state.md_content = SAMPLE_MATH
        st.session_state.file_stem = "math_quiz_factorization"
        st.session_state.last_uploaded_id = None
        st.rerun()

with ctrl3:
    if st.button("📊 載入報告表格範例", use_container_width=True):
        st.session_state.md_content = SAMPLE_GENERAL
        st.session_state.file_stem = "teaching_report"
        st.session_state.last_uploaded_id = None
        st.rerun()

with ctrl4:
    theme_choice = st.selectbox("排版風格", ["學術/考卷排版風", "標準報告風", "現代商務風"], label_visibility="collapsed")

with ctrl5:
    font_choice = st.selectbox("字體", ["標楷體", "微軟正黑體", "新細明體"], label_visibility="collapsed")

with ctrl6:
    font_size = st.selectbox("字級", [12, 11, 13, 14], format_func=lambda x: f"字級 {x} pt", label_visibility="collapsed")

# 進階微調與匯出列
opt1, opt2, opt3, opt4 = st.columns([2.2, 2.0, 2.2, 2.4])
with opt1:
    line_spacing = st.slider("行距倍數（考卷留白建議 1.3 ~ 1.6）", min_value=1.0, max_value=2.0, value=1.35, step=0.05)
with opt2:
    convert_math = st.checkbox("Word 公式轉 Unicode 符號（如 x²）", value=True)
with opt3:
    out_filename = st.text_input("匯出檔名（免填副檔名）", value=st.session_state.file_stem, label_visibility="collapsed")
with opt4:
    docx_bytes = build_docx(
        st.session_state.md_content,
        theme=theme_choice,
        font_name=font_choice,
        font_size=font_size,
        line_spacing=line_spacing,
        convert_math=convert_math
    )
    st.download_button(
        label="⬇️ 下載 Word (.docx) 檔案",
        data=docx_bytes,
        file_name=f"{out_filename.strip() or 'document'}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True
    )

st.divider()

# --- 左右雙欄並排：左側 Markdown 編輯器 / 右側 Word A4 預覽 ---
left_col, right_col = st.columns([1, 1], gap="medium")

with left_col:
    st.subheader("✍️ 左側：Markdown 原始碼編輯器")
    edited_md = st.text_area(
        "Markdown 內容",
        value=st.session_state.md_content,
        height=760,
        label_visibility="collapsed"
    )
    if edited_md != st.session_state.md_content:
        st.session_state.md_content = edited_md
        st.rerun()

with right_col:
    st.subheader("👁️ 右側：Word A4 擬真即時預覽")
    preview_html = render_a4_preview_html(
        st.session_state.md_content,
        theme=theme_choice,
        font_name=font_choice,
        font_size=font_size,
        line_spacing=line_spacing
    )
    components.html(preview_html, height=760, scrolling=True)

import streamlit as st
import os
import shutil
import tempfile
import time
import re
import json
from docx import Document
from docx.shared import Pt, Cm, Mm
from docx.oxml.ns import qn
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_LINE_SPACING
from docx.enum.style import WD_STYLE_TYPE

import ui_components

# Load configuration
CONFIG_PATH = os.path.join(os.path.dirname(__file__), 'config.json')
if not os.path.exists(CONFIG_PATH):
    CONFIG_PATH = 'config.json'

try:
    with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
        CONFIG = json.load(f)
except Exception as e:
    # Fallback default config if file missing
    CONFIG = {}

# Helper to get config value
def get_config_role(role_name):
    return CONFIG.get('roles', {}).get(role_name, {})

def get_alignment_enum(align_str):
    mapping = {
        'LEFT': WD_PARAGRAPH_ALIGNMENT.LEFT,
        'CENTER': WD_PARAGRAPH_ALIGNMENT.CENTER,
        'RIGHT': WD_PARAGRAPH_ALIGNMENT.RIGHT,
        'JUSTIFY': WD_PARAGRAPH_ALIGNMENT.JUSTIFY
    }
    return mapping.get(align_str, WD_PARAGRAPH_ALIGNMENT.LEFT)

def set_font(run, font_name_chinese, font_name_latin, size_pt, bold=False):
    run.font.name = font_name_latin
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    r = run._element
    rPr = r.get_or_add_rPr()
    # Set East Asia font
    fonts = rPr.get_or_add_rFonts()
    fonts.set(qn('w:eastAsia'), font_name_chinese)

def configure_styles(doc):
    # Ensure styles exist
    styles = doc.styles
    
    # Generic function to configure a style based on role config
    def apply_style_config(style_name, role_name, base_style=None):
        cfg = get_config_role(role_name)
        if not cfg: return
        
        try:
            style = styles[style_name]
        except KeyError:
            style = styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
            if base_style:
                style.base_style = styles[base_style]
        
        style.font.name = cfg.get('latin_font', 'Times New Roman')
        style.font.size = Pt(cfg.get('font_size_pt', 12))
        style.font.bold = cfg.get('bold', False)
        
        style.paragraph_format.line_spacing = Pt(cfg.get('line_spacing_pt', 24))
        style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        style.paragraph_format.alignment = get_alignment_enum(cfg.get('alignment', 'LEFT'))
        style.paragraph_format.first_line_indent = Pt(cfg.get('first_line_indent_pt', 0))
        
        rPr = style.element.get_or_add_rPr()
        fonts = rPr.get_or_add_rFonts()
        fonts.set(qn('w:eastAsia'), cfg.get('chinese_font', 'SimSun'))
        
        from docx.shared import RGBColor
        style.font.color.rgb = RGBColor(0, 0, 0)

    # Configure styles using the config file
    apply_style_config('Normal', 'Body')
    apply_style_config('Heading 1', 'Heading 1', 'Normal')
    apply_style_config('Heading 2', 'Heading 2', 'Normal')
    apply_style_config('Heading 3', 'Heading 3', 'Normal')
    
# Definitions of roles and their formatting descriptions
ROLE_DESCRIPTIONS = {k: v.get('description', k) for k, v in CONFIG.get('roles', {}).items()}

def identify_role(text, para_index, title_processed):
    if not text:
        return None
        
    if not title_processed:
        return 'Title'
    
    if text == "参考文献":
        return 'Reference Title'
        
    if re.match(r'^\d+\s', text):
        return 'Heading 1'
        
    if re.match(r'^\d+\.\d+\s', text):
        return 'Heading 2'
        
    if re.match(r'^\d+\.\d+\.\d+\s', text):
        return 'Heading 3'
        
    if re.match(r'^\d+\.\d+\.\d+\.\d+\s', text):
        return 'Heading 4'

    if text == "摘要":
        return 'Abstract Title'
        
    if text == "结论":
        return 'Heading 1' 
        
    if text.upper() == "ABSTRACT":
        return 'English Abstract Title'
        
    if text.startswith("关键词"):
        return 'Keywords'
        
    if text.upper().startswith("KEYWORDS") or text.upper().startswith("KEY WORDS"):
        return 'English Keywords'
    
    if re.match(r'^(图|Figure)\s*[\d\.]+', text, re.IGNORECASE):
        return 'Figure Caption'
    if re.match(r'^(表|Table)\s*[\d\.]+', text, re.IGNORECASE):
        return 'Table Caption'
        
    return 'Body'

def validate_reference(text):
    if not text.endswith('.'):
        return False, "未以 '.' 结尾"
    return True, "格式正确"

def check_missing_sections(doc, proposals):
    found_roles = set([p['role'] for p in proposals])
    missing = []
    
    if 'Title' not in found_roles: missing.append("论文题目")
    if 'Abstract Title' not in found_roles: missing.append("中文摘要")
    if 'Keywords' not in found_roles: missing.append("中文关键词")
    if 'English Abstract Title' not in found_roles: missing.append("英文摘要")
    if 'English Keywords' not in found_roles: missing.append("英文关键词")
    if 'Heading 1' not in found_roles: missing.append("正文章节 (一级标题)")
    if 'Reference Title' not in found_roles: missing.append("参考文献")
        
    return missing

def get_effective_alignment(para):
    align = para.paragraph_format.alignment
    if align is not None:
        return align
    
    style = para.style
    while style:
        if hasattr(style, 'paragraph_format') and style.paragraph_format.alignment is not None:
            return style.paragraph_format.alignment
        style = getattr(style, 'base_style', None)
    
    return WD_PARAGRAPH_ALIGNMENT.LEFT 

def get_run_font_info(run, style):
    rPr = run._element.rPr
    latin_font = None
    east_asia_font = None
    size_pt = None
    bold = None
    italic = None
    
    if rPr is not None:
        rFonts = rPr.rFonts
        if rFonts is not None:
            latin_font = rFonts.get(qn('w:ascii'))
            if not latin_font:
                latin_font = rFonts.get(qn('w:hAnsi'))
            east_asia_font = rFonts.get(qn('w:eastAsia'))
            
    if not latin_font and run.font.name:
        latin_font = run.font.name
        
    if run.font.size:
        size_pt = run.font.size.pt
        
    if run.font.bold is not None:
        bold = run.font.bold

    if run.font.italic is not None:
        italic = run.font.italic
        
    current_style = style
    while current_style:
        if not latin_font:
            if hasattr(current_style.font, 'name') and current_style.font.name:
                latin_font = current_style.font.name
        
        if not east_asia_font:
            if hasattr(current_style, 'element') and current_style.element is not None:
                rPr_style = current_style.element.get_or_add_rPr()
                rFonts_style = rPr_style.rFonts
                if rFonts_style is not None:
                     east_asia_font = rFonts_style.get(qn('w:eastAsia'))
                     
        if size_pt is None:
            if hasattr(current_style.font, 'size') and current_style.font.size:
                size_pt = current_style.font.size.pt
                
        if bold is None:
            if hasattr(current_style.font, 'bold') and current_style.font.bold is not None:
                bold = current_style.font.bold
                
        if italic is None:
             if hasattr(current_style.font, 'italic') and current_style.font.italic is not None:
                 italic = current_style.font.italic

        current_style = getattr(current_style, 'base_style', None)
        
    if not latin_font: latin_font = "SimSun" # Changed default Latin to SimSun for Body
    if not east_asia_font: east_asia_font = "SimSun" 
    if not size_pt: size_pt = 12.0
    if bold is None: bold = False
    if italic is None: italic = False
    
    # Normalize Times New Roman - Not needed if default is SimSun, but kept for other roles
    if latin_font in ['Times', 'TimesNewRomanPSMT', 'TimesNewRoman']:
        latin_font = 'Times New Roman'
        
    return latin_font, east_asia_font, size_pt, bold, italic

def get_paragraph_formatting(para):
    parts = []
    fonts_seen = set()
    sizes_seen = set()
    bolds_seen = set()
    italics_seen = set()
    
    if not para.runs:
        return para.style.name
    
    for run in para.runs:
        text = run.text
        if not text.strip(): continue
        
        l, e, s, b, i = get_run_font_info(run, para.style)
        
        has_chinese = bool(re.search(r'[\u4e00-\u9fff]', text))
        has_latin = bool(re.search(r'[a-zA-Z0-9]', text))
        
        if has_chinese: fonts_seen.add(e)
        if has_latin: fonts_seen.add(l)
        if not has_chinese and not has_latin: fonts_seen.add(l)
            
        sizes_seen.add(s)
        bolds_seen.add(b)
        italics_seen.add(i)
        
    if fonts_seen: parts.append("/".join(sorted([str(f) for f in fonts_seen if f])))
        
    if sizes_seen: parts.append("/".join(sorted([f"{s}pt" for s in sizes_seen])))
        
    if True in bolds_seen: parts.append("加粗")
    elif False in bolds_seen and len(bolds_seen) == 1: parts.append("未加粗")

    if True in italics_seen: parts.append("倾斜")
        
    line_spacing = para.paragraph_format.line_spacing
    if line_spacing:
        if isinstance(line_spacing, float) or isinstance(line_spacing, int):
             if para.paragraph_format.line_spacing_rule == WD_LINE_SPACING.EXACTLY:
                 parts.append(f"固定行距 {line_spacing.pt}pt")
             elif para.paragraph_format.line_spacing_rule == WD_LINE_SPACING.MULTIPLE:
                 parts.append(f"{line_spacing}倍行距")
             else:
                 try: parts.append(f"行距 {line_spacing.pt}pt")
                 except: parts.append(f"行距 {line_spacing}")
    else:
         parts.append("默认行距")
    
    first_line_indent = para.paragraph_format.first_line_indent
    if first_line_indent:
        try: parts.append(f"首行缩进 {first_line_indent.pt}pt")
        except: parts.append("有首行缩进")
    else:
        parts.append("无首行缩进")

    align = get_effective_alignment(para)
    if align == WD_PARAGRAPH_ALIGNMENT.CENTER: parts.append("居中")
    elif align == WD_PARAGRAPH_ALIGNMENT.RIGHT: parts.append("右对齐")
    elif align == WD_PARAGRAPH_ALIGNMENT.JUSTIFY: parts.append("两端对齐")
    else: parts.append("左对齐")

    before = para.paragraph_format.space_before
    after = para.paragraph_format.space_after
    if before and before.pt > 0: parts.append(f"段前 {before.pt}pt")
    if after and after.pt > 0: parts.append(f"段后 {after.pt}pt")

    if para._element.xpath('.//w:fldChar') or para._element.xpath('.//w:instrText'):
        parts.append("包含域/交叉引用")

    if not parts: return para.style.name
    return ", ".join(parts)

def check_paragraph_compliance(para, expected_role):
    reasons = []
    role_config = get_config_role(expected_role)
    if not role_config: return True, []

    exp_font_chinese = [role_config.get('chinese_font', 'SimSun')]
    if 'SimHei' in exp_font_chinese: exp_font_chinese.append('黑体')
    if 'SimSun' in exp_font_chinese: exp_font_chinese.append('宋体')
    
    latin = role_config.get('latin_font', 'Times New Roman')
    exp_font_latin = [latin, latin.replace(' ', ''), 'Times', 'TimesNewRomanPSMT']
    # If latin font is SimSun, allow aliases
    if latin == 'SimSun':
        exp_font_latin.append('宋体')
    
    exp_size = float(role_config.get('font_size_pt', 12))
    exp_bold = role_config.get('bold', False)
    
    align_str = role_config.get('alignment', 'LEFT')
    exp_align_enum = get_alignment_enum(align_str)
    if align_str == 'JUSTIFY':
        exp_align = [WD_PARAGRAPH_ALIGNMENT.JUSTIFY, WD_PARAGRAPH_ALIGNMENT.LEFT]
    else:
        exp_align = [exp_align_enum]
        
    exp_indent_pt = role_config.get('first_line_indent_pt', 0)
    exp_indent = (exp_indent_pt > 0)
    
    exp_line_spacing_pt = role_config.get('line_spacing_pt', 24)
    exp_spacing_rule = WD_LINE_SPACING.EXACTLY

    font_errors = set()
    size_errors = set()
    bold_errors = set()
    italic_errors = set()
    
    if para.runs:
        for run in para.runs:
            text = run.text
            if not text.strip(): continue
            
            l, e, s, b, i = get_run_font_info(run, para.style)
            
            has_chinese = bool(re.search(r'[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]', text))
            has_latin = bool(re.search(r'[a-zA-Z0-9]', text))
            
            if has_chinese:
                if e not in exp_font_chinese: font_errors.add(f"中文字体不符 ({e})")
            
            if has_latin:
                if l not in exp_font_latin: font_errors.add(f"英文字体不符 ({l})")

            if s is not None and abs(s - exp_size) > 0.5:
                size_errors.add(f"字号不符 ({s}pt, 应为{exp_size}pt)")
                
            if exp_bold:
                if not b: bold_errors.add("未加粗")
            else:
                if b: bold_errors.add("不应加粗")
            
            if i: italic_errors.add("不应倾斜")

    if font_errors: reasons.extend(list(font_errors))
    if size_errors: reasons.extend(list(size_errors))
    if bold_errors: reasons.extend(list(bold_errors))
    if italic_errors: reasons.extend(list(italic_errors))
        
    line_spacing = para.paragraph_format.line_spacing
    line_rule = para.paragraph_format.line_spacing_rule
    if line_spacing is None: 
        style = para.style
        while style and style.paragraph_format.line_spacing is None:
            style = getattr(style, 'base_style', None)
        if style:
            line_spacing = style.paragraph_format.line_spacing
            line_rule = style.paragraph_format.line_spacing_rule

    spacing_ok = False
    if line_rule == exp_spacing_rule and line_spacing:
        try:
            val = line_spacing.pt if hasattr(line_spacing, 'pt') else line_spacing
            if abs(val - exp_line_spacing_pt) < 0.1: spacing_ok = True
        except: pass
    if not spacing_ok: reasons.append(f"行距不符 (应为固定值{exp_line_spacing_pt}磅)")
        
    alignment = get_effective_alignment(para)
    if alignment not in exp_align: reasons.append(f"对齐方式不符")

    first_line_indent = para.paragraph_format.first_line_indent
    if first_line_indent is None:
         style = para.style
         while style and style.paragraph_format.first_line_indent is None:
             style = getattr(style, 'base_style', None)
         if style: first_line_indent = style.paragraph_format.first_line_indent

    if exp_indent:
        has_indent = False
        if first_line_indent and hasattr(first_line_indent, 'pt') and first_line_indent.pt > 0: has_indent = True
        if not has_indent: reasons.append("缺少首行缩进")
    else:
        if first_line_indent and hasattr(first_line_indent, 'pt') and first_line_indent.pt > 10: reasons.append("不应有首行缩进")
             
    space_before = para.paragraph_format.space_before
    space_after = para.paragraph_format.space_after
    
    if space_before and hasattr(space_before, 'pt') and space_before.pt > 1:
        reasons.append(f"段前间距不符 ({space_before.pt}pt, 应为0)")
    if space_after and hasattr(space_after, 'pt') and space_after.pt > 1:
        reasons.append(f"段后间距不符 ({space_after.pt}pt, 应为0)")
        
    return len(reasons) == 0, reasons

def analyze_paper(file_path):
    doc = Document(file_path)
    proposals = []
    title_processed = False
    in_reference_section = False
    
    LINES_PER_PAGE = 30
    current_virtual_line = 0
    current_page = 1
    
    seen_references = {} 
    
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        
        has_page_break = False
        for run in para.runs:
            if 'lastRenderedPageBreak' in run._element.xml or 'w:br' in run._element.xml and 'page' in run._element.xml:
                has_page_break = True
                break
        
        if has_page_break:
            current_page += 1
            current_virtual_line = 0
        
        lines_in_para = max(1, int(len(text) / 45) + (1 if len(text) % 45 > 0 else 0))
        start_page = current_page
        current_virtual_line += lines_in_para
        if current_virtual_line > LINES_PER_PAGE:
            pages_added = current_virtual_line // LINES_PER_PAGE
            current_page += pages_added
            current_virtual_line = current_virtual_line % LINES_PER_PAGE
        
        if not text: continue
            
        if in_reference_section:
            role = 'Reference Content'
        else:
            role = identify_role(text, i, title_processed)

        if role == 'Title': title_processed = True
        if role == 'Reference Title': in_reference_section = True
        if role == 'Reference Content': continue
            
        if role:
            current_fmt_desc = get_paragraph_formatting(para)
            proposed_fmt = ROLE_DESCRIPTIONS.get(role, role)
            is_compliant = False
            warning_msg = None
            reason = ""
            
            fmt_compliant, fmt_reasons = check_paragraph_compliance(para, role)
            
            if not fmt_compliant:
                is_compliant = False
                reason = ", ".join(fmt_reasons)
            else:
                is_compliant = True
            
            if not is_compliant and not reason:
                reason = f"格式不符 (当前: {current_fmt_desc})"

            proposal = {
                'index': i,
                'page': start_page,
                'text': text, 
                'role': role,
                'current_format': current_fmt_desc,
                'proposed_format': proposed_fmt,
                'is_compliant': is_compliant,
                'reason': reason
            }
            if warning_msg: proposal['warning'] = warning_msg
            proposals.append(proposal)
            
    missing_sections = check_missing_sections(doc, proposals)
    return proposals, missing_sections

def format_paper_selective(input_path, output_path, indices_to_apply):
    doc = Document(input_path)
    
    if -1 in indices_to_apply:
        for section in doc.sections:
            section.top_margin = Mm(25)
            section.bottom_margin = Mm(20)
            section.left_margin = Mm(20)
            section.right_margin = Mm(20)
            section.gutter = Mm(0)
            
    apply_formatting(doc, indices_to_apply)
    doc.save(output_path)

def apply_formatting(doc, indices_to_apply):
    configure_styles(doc)
    title_processed = False
    in_reference_section = False
    
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if not text: continue
            
        if in_reference_section:
            role = 'Reference Content'
        else:
            role = identify_role(text, i, title_processed)
            
        if role == 'Title': title_processed = True
        if role == 'Reference Title': in_reference_section = True
        if role == 'Reference Content': continue
            
        if i not in indices_to_apply: continue
            
        cfg = get_config_role(role)
        if not cfg: continue
        
        style_map = {
            'Body': 'Normal',
            'Heading 1': 'Heading 1',
            'Heading 2': 'Heading 2',
            'Heading 3': 'Heading 3',
            'Heading 4': 'Heading 3'
        }
        
        target_style = style_map.get(role, 'Normal')
        para.style = target_style
        
        para.alignment = get_alignment_enum(cfg.get('alignment', 'LEFT'))
        indent_pt = cfg.get('first_line_indent_pt', 0)
        para.paragraph_format.first_line_indent = Pt(indent_pt)
        para.paragraph_format.line_spacing = Pt(cfg.get('line_spacing_pt', 24))
        para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)
        
        if role in ['Keywords', 'English Keywords']: pass 

        latin = cfg.get('latin_font', 'Times New Roman')
        chinese = cfg.get('chinese_font', 'SimSun')
        size = cfg.get('font_size_pt', 12)
        bold = cfg.get('bold', False)
        
        for run in para.runs:
             set_font(run, chinese, latin, size, bold=bold)
             if role == 'English Abstract Title':
                 run.font.all_caps = True
                 
        if role == 'Keywords':
            match = re.match(r"^(关键词[:：]?\s*)", text)
            if match:
                split_index = match.end()
                para.clear()
                run_title = para.add_run(text[:split_index])
                set_font(run_title, 'SimHei', 'Times New Roman', 12, bold=False)
                run_content = para.add_run(text[split_index:])
                set_font(run_content, 'SimSun', 'Times New Roman', 12, bold=False)
                
        elif role == 'English Keywords':
            match = re.match(r"^(KEY\s*WORDS[:：]?\s*|KEYWORDS[:：]?\s*)", text, re.IGNORECASE)
            if match:
                split_index = match.end()
                para.clear()
                run_title = para.add_run(text[:split_index])
                set_font(run_title, 'SimSun', 'Times New Roman', 12, bold=True)
                run_content = para.add_run(text[split_index:])
                set_font(run_content, 'SimSun', 'Times New Roman', 12, bold=False)

st.set_page_config(page_title="论文格式校准工具", page_icon="📄")

# Inject custom CSS
ui_components.inject_custom_css()

st.title("📄 论文格式校准工具")

if "has_seen_welcome" not in st.session_state:
    st.session_state.has_seen_welcome = False

if not st.session_state.has_seen_welcome:
    ui_components.show_welcome_modal()

st.markdown("""
上传您的 Word 论文文档 (`.docx`)，本工具将检测文档结构并建议修改方案。
您可以查看建议的修改内容，并选择是否应用。
""")

if "step" not in st.session_state:
    st.session_state.step = "upload"
if "proposals" not in st.session_state:
    st.session_state.proposals = []
if "input_path" not in st.session_state:
    st.session_state.input_path = None
if "tmpdirname" not in st.session_state:
    st.session_state.tmpdirname = None
if "missing_sections" not in st.session_state:
    st.session_state.missing_sections = []
if "last_file_id" not in st.session_state:
    st.session_state.last_file_id = None
if "initialized" not in st.session_state:
    st.session_state.initialized = True
if "last_active_time" not in st.session_state:
    st.session_state.last_active_time = time.time()
    
def cleanup_resources():
    """Clean up temporary files and reset session state."""
    if st.session_state.tmpdirname and os.path.exists(st.session_state.tmpdirname):
        try:
            shutil.rmtree(st.session_state.tmpdirname)
        except Exception as e:
            st.error(f"清理临时文件失败: {e}")
    
    st.session_state.tmpdirname = None
    st.session_state.input_path = None
    st.session_state.proposals = []
    st.session_state.missing_sections = []
    st.session_state.step = "upload"
    st.session_state.last_file_id = None
    st.session_state.last_active_time = time.time() # Reset time

# 50MB limit in bytes
MAX_FILE_SIZE = 50 * 1024 * 1024

uploaded_file = st.file_uploader("选择 Word 文档", type=["docx"], key="file_uploader")

if uploaded_file is not None:
    if uploaded_file.size > MAX_FILE_SIZE:
        st.error(f"❌ 文件大小超过限制 (50MB)。当前文件大小: {uploaded_file.size / (1024 * 1024):.2f} MB")
        uploaded_file = None # Reject file

    # Check for inactivity (5 minutes = 300 seconds)
    current_time = time.time()
    if (current_time - st.session_state.last_active_time) > 300:
        cleanup_resources()
        st.session_state.last_file_id = None # Force reset
        st.toast("⚠️ 会话已超时 (5分钟未操作)，缓存已自动清理。请重新上传文档。", icon="🕒")
        st.session_state.last_active_time = current_time
    else:
        st.session_state.last_active_time = current_time
else:
    st.session_state.last_active_time = time.time()

# Check for file change or new upload
current_file_id = f"{uploaded_file.name}_{uploaded_file.size}" if uploaded_file else None

# Auto-cleanup on session start if previous session left files
if "tmpdirname" in st.session_state and st.session_state.tmpdirname and not os.path.exists(st.session_state.tmpdirname):
    st.session_state.tmpdirname = None # Handle case where temp dir was deleted by OS or external process

if current_file_id != st.session_state.last_file_id:
    cleanup_resources()
    st.session_state.last_file_id = current_file_id

if uploaded_file is not None:
    if st.session_state.input_path is None:
        tmpdirname = tempfile.mkdtemp()
        st.session_state.tmpdirname = tmpdirname
        input_path = os.path.join(tmpdirname, "input.docx")
        with open(input_path, "wb") as f:
            f.write(uploaded_file.getbuffer())
        st.session_state.input_path = input_path
        st.session_state.step = "analyze"
else:
    if st.session_state.input_path is not None:
        cleanup_resources()
        st.session_state.last_file_id = None
        st.rerun()

if st.session_state.step == "analyze":
    st.info("正在分析文档结构...")
    try:
        proposals, missing_sections = analyze_paper(st.session_state.input_path)
        st.session_state.proposals = proposals
        st.session_state.missing_sections = missing_sections
        st.session_state.step = "review"
        st.rerun()
    except Exception as e:
        st.error(f"分析失败: {str(e)}")

if st.session_state.step == "review":
    selected_indices, page_setup, confirm_clicked = ui_components.render_review_ui(
        st.session_state.proposals, st.session_state.missing_sections
    )
    if confirm_clicked:
        final_indices = set(selected_indices)
        if page_setup:
            final_indices.add(-1)
            
        st.session_state.final_indices = final_indices
        st.session_state.step = "process"
        st.rerun()

if st.session_state.step == "process":
        output_path = os.path.join(st.session_state.tmpdirname, "formatted.docx")
        try:
            with st.spinner("正在应用修改..."):
                format_paper_selective(st.session_state.input_path, output_path, st.session_state.final_indices)
            
            st.success("修改完成！")
            
            with open(output_path, "rb") as f:
                processed_data = f.read()
            
            original_name = uploaded_file.name
            base, ext = os.path.splitext(original_name)
            download_name = f"{base}_formatted{ext}"
            
            # Retrieve proposals from session state
            proposals = st.session_state.proposals
            
            # Generate Markdown Report (ALL proposals, regardless of user selection)
            md_report = f"# 论文格式校准报告 - {original_name}\n\n"
            md_report += f"生成时间: {time.strftime('%Y-%m-%d %H:%M:%S')}\n\n"
            
            # Group proposals by section for report
            headings_p = [p for p in proposals if p['role'] not in ['Body', 'Reference Content', 'Figure Caption', 'Table Caption']]
            body_p = [p for p in proposals if p['role'] == 'Body' and not p['is_compliant']]
            captions_p = [p for p in proposals if p['role'] in ['Figure Caption', 'Table Caption']]
            
            # Always report page setup suggestion if enabled in UI or generally recommended
            md_report += "## 1. 页面设置\n"
            md_report += "- 建议应用标准页面边距 (上25mm, 下/左/右20mm, 无装订线)\n\n"
                
            if headings_p:
                md_report += "## 2. 标题与元数据建议\n"
                for p in headings_p:
                    # Report ALL suggestions
                    md_report += f"- **P.{p['page']}** {p['text']}\n"
                    md_report += f"  - 原格式: {p['current_format']}\n"
                    md_report += f"  - 建议修改为: {p['proposed_format']}\n"
                    if 'warning' in p: md_report += f"  - ⚠️ {p['warning']}\n"
                    if not p['is_compliant'] and p['reason']: md_report += f"  - 原因: {p['reason']}\n"
                md_report += "\n"
                
            if body_p:
                md_report += "## 3. 正文段落建议\n"
                for p in body_p:
                    text_preview = p['text'][:50] + "..." if len(p['text']) > 50 else p['text']
                    md_report += f"- **P.{p['page']}** {text_preview}\n"
                    md_report += f"  - 问题: {p['reason']}\n"
                    md_report += f"  - 建议: {p['proposed_format']}\n"
                md_report += "\n"
                
            if captions_p:
                md_report += "## 4. 图表题目建议\n"
                for p in captions_p:
                    md_report += f"- **P.{p['page']}** {p['text']}\n"
                    md_report += f"  - 建议: {p['proposed_format']}\n"
                md_report += "\n"
            
            ui_components.render_download_ui(
                processed_data, download_name, md_report, f"{base}_report.md", cleanup_resources
            )
            
        except Exception as e:
            st.error(f"处理失败: {str(e)}")

st.markdown("---")
st.caption("基于 python-docx 开发 | 仅供学习交流使用")

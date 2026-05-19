import glob
import os
import re
import subprocess
import unicodedata

import jinja2
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_LINE_SPACING
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor



# --- LATEX SETUP ---
latex_jinja_env = jinja2.Environment(
    block_start_string='\\BLOCK{',
    block_end_string='}',
    variable_start_string='\\VAR{',
    variable_end_string='}',
    comment_start_string='\\#{',
    comment_end_string='}',
    trim_blocks=True,
    autoescape=False,
    auto_reload=True,
    cache_size=0,
    loader=jinja2.FileSystemLoader(os.path.dirname(os.path.abspath(__file__))),
)


LATEX_UNICODE_REPLACEMENTS = {
    "\u00a0": " ",
    "\u00ad": "",
    "\u2010": "-",
    "\u2011": "-",
    "\u2012": "-",
    "\u2013": "-",
    "\u2014": "-",
    "\u2018": "'",
    "\u2019": "'",
    "\u201a": "'",
    "\u201c": '"',
    "\u201d": '"',
    "\u201e": '"',
    "\u2022": "-",
    "\u2026": "...",
    "\u2032": "'",
    "\u2033": "''",
    "\u00b0": r"^\circ",
    "\u00a9": "(c)",
    "\u00ae": "(R)",
    "\u2122": "TM",
    "\ufb00": "ff",
    "\ufb01": "fi",
    "\ufb02": "fl",
    "\ufb03": "ffi",
    "\ufb04": "ffl",
}


ALLOWED_LATEX_MATH_COMMANDS = {
    "alpha", "beta", "gamma", "delta", "epsilon", "zeta", "eta", "theta", "iota",
    "kappa", "lambda", "mu", "nu", "xi", "pi", "rho", "varsigma", "sigma",
    "tau", "upsilon", "phi", "chi", "psi", "omega",
    "Gamma", "Delta", "Theta", "Lambda", "Xi", "Pi", "Sigma", "Upsilon",
    "Phi", "Psi", "Omega",
    "infty", "approx", "neq", "leq", "geq", "pm", "times", "div", "cdot",
    "sqrt", "sum", "prod", "int", "partial", "nabla", "to", "leftrightarrow",
    "downarrow", "ast", "in", "ni", "cap", "cup", "subset", "supset",
    "subseteq", "supseteq", "vec", "frac", "left", "right", "big", "Big",
    "bigg", "Bigg", "sin", "cos", "tan", "log", "ln", "exp", "lim", "min",
    "max", "det", "dim", "arg", "cdots", "ldots", "dots", "circ",
}


def _strip_latex_incompatible_chars(text):
    if not text:
        return ""

    normalized = unicodedata.normalize("NFKC", str(text))
    cleaned = []
    for char in normalized:
        replacement = LATEX_UNICODE_REPLACEMENTS.get(char)
        if replacement is not None:
            cleaned.append(replacement)
            continue

        codepoint = ord(char)
        if codepoint < 128:
            if char in "\n\r\t" or codepoint >= 32:
                cleaned.append(char)
            continue

        category = unicodedata.category(char)
        if category.startswith("C") or category.startswith("M"):
            continue

        # Unknown non-ASCII symbols from PDF extraction often crash pdfLaTeX.
        # Drop them after all known math/text mappings have had a chance to run.
        continue

    return "".join(cleaned)


def _strip_unknown_latex_math_commands(text):
    if not text:
        return ""

    def repl(match):
        name = match.group(1)
        if name in ALLOWED_LATEX_MATH_COMMANDS:
            return match.group(0)
        return name

    return re.sub(r'\\([A-Za-z]+)', repl, text)


def _normalize_mojibake(text):
    if not text:
        return ""
    # Remove problematic zero-width characters and replace bullets
    text = text.replace('\u200B', '')  # Zero-width space
    text = text.replace('\u200C', '')  # Zero-width non-joiner
    text = text.replace('\u200D', '')  # Zero-width joiner
    text = text.replace('\u200E', '')  # Left-to-right mark
    text = text.replace('\u200F', '')  # Right-to-left mark
    text = text.replace('\u25CF', '-')  # Bullet point -> dash
    text = text.replace('\u25A0', '-')  # Square bullet -> dash
    
    if any(m in text for m in ("Ãƒ", "Ã¢", "ÃŽ", "Ã", "Ã‹", "Ã‚")):
        for enc in ("cp1252", "latin1"):
            try:
                text = text.encode(enc).decode("utf-8")
                break
            except Exception:
                continue
    return text


def _normalize_super_subscript(text):
    if not text:
        return ""
    supers_chars = "".join(chr(c) for c in [0x2070, 0x00B9, 0x00B2, 0x00B3, 0x2074, 0x2075, 0x2076, 0x2077, 0x2078, 0x2079, 0x207A, 0x207B, 0x207C, 0x207D, 0x207E])
    subs_chars = "".join(chr(c) for c in [0x2080, 0x2081, 0x2082, 0x2083, 0x2084, 0x2085, 0x2086, 0x2087, 0x2088, 0x2089, 0x208A, 0x208B, 0x208C, 0x208D, 0x208E])
    supers = str.maketrans(supers_chars, "0123456789+-=()")
    subs = str.maketrans(subs_chars, "0123456789+-=()")
    text = re.sub(r'([A-Za-z0-9\)])([' + re.escape(supers_chars) + r']+)', lambda m: m.group(1) + "^{" + m.group(2).translate(supers) + "}", text)
    text = re.sub(r'([A-Za-z0-9\)])([' + re.escape(subs_chars) + r']+)', lambda m: m.group(1) + "_{" + m.group(2).translate(subs) + "}", text)
    return text


def _normalize_math_unicode(text):
    if not text:
        return ""
    
    # Handle combining right arrow (U+20D7) specially - it modifies the previous character
    combining_arrow = chr(0x20D7)
    if combining_arrow in text:
        text = re.sub(f'(.){re.escape(combining_arrow)}', r'\\vec{\1}', text)
    
    symbol_map = {
        # Greek lowercase letters
        chr(0x03B1): r"\alpha", chr(0x03B2): r"\beta", chr(0x03B3): r"\gamma", chr(0x03B4): r"\delta", chr(0x03B5): r"\epsilon",
        chr(0x03B6): r"\zeta", chr(0x03B7): r"\eta", chr(0x03B8): r"\theta", chr(0x03B9): r"\iota", chr(0x03BA): r"\kappa",
        chr(0x03BB): r"\lambda", chr(0x03BC): r"\mu", chr(0x03BD): r"\nu", chr(0x03BE): r"\xi", chr(0x03BF): r"o",
        chr(0x03C0): r"\pi", chr(0x03C1): r"\rho", chr(0x03C2): r"\varsigma", chr(0x03C3): r"\sigma",
        chr(0x03C4): r"\tau", chr(0x03C5): r"\upsilon", chr(0x03C6): r"\phi", chr(0x03C7): r"\chi", chr(0x03C8): r"\psi", chr(0x03C9): r"\omega",
        # Greek uppercase letters
        chr(0x0393): r"\Gamma", chr(0x0394): r"\Delta", chr(0x0398): r"\Theta", chr(0x039B): r"\Lambda", chr(0x039E): r"\Xi",
        chr(0x03A0): r"\Pi", chr(0x03A3): r"\Sigma", chr(0x03A5): r"\Upsilon", chr(0x03A6): r"\Phi", chr(0x03A8): r"\Psi", chr(0x03A9): r"\Omega",
        # Math operators and symbols
        chr(0x221E): r"\infty", chr(0x2248): r"\approx", chr(0x2260): r"\neq", chr(0x2264): r"\leq", chr(0x2265): r"\geq",
        chr(0x00B1): r"\pm", chr(0x00D7): r"\times", chr(0x00F7): r"\div", chr(0x00B7): r"\cdot", chr(0x221A): r"\sqrt{}",
        chr(0x2211): r"\sum", chr(0x220F): r"\prod", chr(0x222B): r"\int", chr(0x2202): r"\partial", chr(0x2206): r"\Delta",
        chr(0x2207): r"\nabla", chr(0x2192): r"\to", chr(0x2194): r"\leftrightarrow", chr(0x2193): r"\downarrow", chr(0x2212): "-",
        # Additional math symbols
        chr(0x2217): r"\ast",  # Asterisk operator
        chr(0x2208): r"\in",   # Element of
        chr(0x220B): r"\ni",   # Contains as member
        chr(0x2229): r"\cap",  # Intersection
        chr(0x222A): r"\cup",  # Union
        chr(0x2282): r"\subset", chr(0x2283): r"\supset", chr(0x2286): r"\subseteq", chr(0x2287): r"\supseteq",
        chr(0x00B2): "^2",  # Superscript 2
        chr(0x00B3): "^3",  # Superscript 3
        chr(0x2070): "^0",  # Superscript 0
    }
    for src, tgt in symbol_map.items():
        text = text.replace(src, tgt)
    return text


def _inject_inline_math(text):
    if not text:
        return ""

    def _process_non_math(seg):
        seg = _normalize_mojibake(seg)
        seg = _normalize_super_subscript(seg)
        seg = _normalize_math_unicode(seg)

        seg = re.sub(
            r'(?<![$\\])\\(alpha|beta|gamma|delta|epsilon|theta|lambda|mu|pi|sigma|rho|tau|omega)\s+([A-Za-z0-9])\b',
            lambda m: f"$\\{m.group(1)}_{{{m.group(2)}}}$",
            seg,
        )

        seg = re.sub(
            r'(?<![$\\])(\\alpha|\\beta|\\gamma|\\delta|\\epsilon|\\theta|\\lambda|\\mu|\\pi|\\sigma|\\rho|\\tau|\\omega|\\infty|\\approx|\\neq|\\leq|\\geq|\\pm|\\times|\\div|\\cdot|\\sum|\\prod|\\int|\\partial|\\Delta|\\nabla|\\to|\\leftrightarrow|\\downarrow)(?![A-Za-z])',
            lambda m: f"${m.group(1)}$",
            seg,
        )

        eq_pattern = re.compile(
            r'(?<![$\\])('
            r'[A-Za-z][A-Za-z0-9]*(?:\([^)]*\))?(?:_[A-Za-z0-9{}()+-]+|\^[A-Za-z0-9{}()+-]+)?'
            r'(?:\s*[+\-*/]\s*[A-Za-z0-9()_^{},.+\-*/]+)*'
            r')\s*'
            r'(=|<=|>=|<|>|\\leq|\\geq|\\neq|\\approx)\s*'
            r'('
            r'[A-Za-z0-9()_^{},.+\-*/]+(?:\s*[+\-*/]\s*[A-Za-z0-9()_^{},.+\-*/]+)*'
            r')'
        )

        def _eq_repl(m):
            expr = f"{m.group(1).strip()}{m.group(2)}{m.group(3).strip()}"
            trailing = ""
            if expr and expr[-1] in ".,;:":
                trailing = expr[-1]
                expr = expr[:-1].rstrip()
            return f"${expr}$" + trailing

        seg = eq_pattern.sub(_eq_repl, seg)

        parts2 = re.split(r'(\$[^$]*\$)', seg)
        rebuilt = []
        for j, p in enumerate(parts2):
            if j % 2 == 1:
                rebuilt.append(p)
            else:
                rebuilt.append(re.sub(
                    r'(?<![$\\])\b([A-Za-z]+(?:_[A-Za-z0-9{}()+-]+|\^[A-Za-z0-9{}()+-]+)+)\b',
                    lambda m: f"${m.group(1)}$",
                    p,
                ))
        return "".join(rebuilt)

    parts = re.split(r'(\$[^$]*\$)', text)
    out = []
    for i, part in enumerate(parts):
        if i % 2 == 1:
            out.append("$" + _normalize_math_unicode(_normalize_super_subscript(part[1:-1])) + "$")
        else:
            out.append(_process_non_math(part))
    return "".join(out)


def escape_latex_special_chars(text):
    if not text:
        return ""
    text = re.sub(r'([A-Za-z]{2,})[-\u2010\u2011\u2012\u2013\u2014\u00AD]\s+([a-z]{2,})', r'\1\2', text)
    text = _inject_inline_math(text)
    text = _strip_latex_incompatible_chars(text)
    parts = text.split('$')
    final = ""
    for i, part in enumerate(parts):
        if i % 2 == 1:
            math_safe = _normalize_math_unicode(_normalize_super_subscript(_normalize_mojibake(part)))
            math_safe = _strip_latex_incompatible_chars(math_safe)
            math_safe = _strip_unknown_latex_math_commands(math_safe)
            math_safe = math_safe.replace('%', r'\%').replace('&', r'\&').replace('#', r'\#')
            final += f"${math_safe}$"
        else:
            part = _strip_latex_incompatible_chars(part)
            latex_reserved = {
                '\\': r'\textbackslash{}', '&': r'\&', '%': r'\%', '$': r'\$', '#': r'\#',
                '_': r'\_', '{': r'\{', '}': r'\}', '~': r'\textasciitilde{}', '^': r'\^{}',
                '<': r'\textless{}', '>': r'\textgreater{}',
            }
            safe = "".join(latex_reserved.get(char, char) for char in part)
            final += safe
    final = re.sub(r'\\{2,}%', r'\\%', final)
    return final


def sanitize_equation_text(text):
    if not text:
        return ""
    eq = _normalize_mojibake(text)
    eq = _normalize_super_subscript(eq)
    eq = _normalize_math_unicode(eq)
    eq = _strip_latex_incompatible_chars(eq)
    eq = _strip_unknown_latex_math_commands(eq)
    eq = re.sub(r'\s+', ' ', eq).strip()
    if len(re.findall(r'\(\d+\)', eq)) > 1:
        parts = [part.strip() for part in re.split(r'(\(\d+\))\s+(?=[A-Za-z])', eq) if part.strip()]
        if len(parts) > 1:
            eq = r' \\ '.join(parts)
    eq = eq.replace('$', '')
    eq = eq.replace('%', r'\%').replace('&', r'\&').replace('#', r'\#')
    return eq


def int_to_roman(num):
    val = [10, 9, 5, 4, 1]
    syb = ["X", "IX", "V", "IV", "I"]
    roman_num = ''
    i = 0
    while num > 0:
        for _ in range(num // val[i]):
            roman_num += syb[i]
            num -= val[i]
        i += 1
    return roman_num


def int_to_alpha(num):
    if 1 <= num <= 26:
        return chr(64 + num)
    return str(num)


def _normalize_reference_text(text):
    if not text:
        return ""
    ref = _normalize_mojibake(text).replace("\n", " ")
    ref = _strip_latex_incompatible_chars(ref)
    ref = re.sub(r'^\s*(?:\[\s*\d+\s*\]|\(\s*\d+\s*\)|\d+\s*[\.\)])\s*', '', ref)
    ref = re.sub(r'\s+', ' ', ref).strip(" ;,")
    return ref


def _normalize_reference_list(refs):
    out = []
    seen = set()
    for ref in refs or []:
        clean_ref = _normalize_reference_text(ref)
        if len(clean_ref) < 10:
            continue
        key = re.sub(r'[^a-z0-9]+', '', clean_ref.lower())
        if len(key) < 12 or key in seen:
            continue
        seen.add(key)
        out.append(clean_ref)
    return out


def _escape_for_bibtex_note(text):
    if not text:
        return ""
    escaped = _strip_latex_incompatible_chars(_normalize_mojibake(text))
    replacements = {
        '\\': r'\textbackslash{}',
        '&': r'\&',
        '%': r'\%',
        '$': r'\$',
        '#': r'\#',
        '_': r'\_',
        '{': r'\{',
        '}': r'\}',
        '~': r'\textasciitilde{}',
        '^': r'\^{}',
    }
    for src, dst in replacements.items():
        escaped = escaped.replace(src, dst)
    return escaped


def _apply_ieee_styles(doc):
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(10)
    font.color.rgb = RGBColor(0, 0, 0)
    para = style.paragraph_format
    para.space_before = Pt(0)
    para.space_after = Pt(0)
    para.line_spacing = 1
    para.line_spacing_rule = WD_LINE_SPACING.SINGLE


def _format_body_paragraph(paragraph, indent=True):
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    paragraph.paragraph_format.first_line_indent = Inches(0.17) if indent else Inches(0)


def _format_caption_paragraph(paragraph):
    paragraph.paragraph_format.space_before = Pt(2)
    paragraph.paragraph_format.space_after = Pt(6)
    paragraph.paragraph_format.line_spacing = 1
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    paragraph.paragraph_format.first_line_indent = Inches(0)


def _is_full_width_item(item):
    item_type = item.get("type")
    if item_type == "image_group":
        return True
    if item_type == "table_note":
        return True
    if item_type != "image":
        return False

    caption = (item.get("caption") or "").strip().lower()
    wide_markers = (
        "model summary",
        "architecture",
        "performance",
        "confusion matrix",
        "table",
        "framework",
        "workflow",
    )
    return any(marker in caption for marker in wide_markers)


def _apply_layout_hints(sections):
    for section in sections:
        for item in section.get("content", []):
            item["full_width"] = _is_full_width_item(item)
    return sections


# --- NATIVE WORD GENERATOR ---
def generate_docx(data_dict, output_path, image_dir='output/images'):
    doc = Document()
    _apply_ieee_styles(doc)
    normalized_refs = _normalize_reference_list(data_dict.get('raw_references', []))
    figure_counter = 0

    # 1. TITLE
    title_text = data_dict.get('title_text', 'Untitled')
    p = doc.add_paragraph()
    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    run = p.add_run(title_text)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(24)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)

    # 2. AUTHORS
    if data_dict.get('authors'):
        auth_text = ""
        for auth in data_dict['authors']:
            auth_text += f"{auth['name']}\n{auth['dept']}, {auth['org']}\n{auth['loc']}\n{auth['email']}\n\n"
        p = doc.add_paragraph(auth_text.strip())
        p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        p.style = doc.styles['Normal']

    doc.add_paragraph()

    # 3. ABSTRACT & KEYWORDS
    if data_dict.get('abstract_text'):
        p = doc.add_paragraph()
        p.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
        _format_body_paragraph(p, indent=False)
        run = p.add_run('Abstract—')
        run.font.name = 'Times New Roman'
        run.font.bold = True
        run = p.add_run(data_dict['abstract_text'])
        run.font.name = 'Times New Roman'
        run.font.bold = True

    if data_dict.get('keywords'):
        p = doc.add_paragraph()
        p.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
        _format_body_paragraph(p, indent=False)
        run = p.add_run('Index Terms—')
        run.font.name = 'Times New Roman'
        run.font.bold = True
        run = p.add_run(data_dict['keywords'])
        run.font.name = 'Times New Roman'
        run.font.italic = True

    doc.add_paragraph()

    section = doc.add_section(WD_SECTION.CONTINUOUS)
    cols = section._sectPr.xpath('./w:cols')[0]
    cols.set(qn('w:num'), '2')
    cols.set(qn('w:space'), '720')

    sec_counter = 0
    subsec_counter = 0
    subsubsec_counter = 0

    for sec in data_dict.get('sections', []):
        h_text = sec.get('heading', '').upper()
        lvl = sec.get('level', 1)

        if lvl <= 1:
            sec_counter += 1
            subsec_counter = 0
            subsubsec_counter = 0
            prefix = f"{sec_counter}. "
            final_head = prefix + h_text
        elif lvl == 2:
            if sec_counter == 0:
                sec_counter = 1
            subsec_counter += 1
            subsubsec_counter = 0
            prefix = f"{sec_counter}.{subsec_counter} "
            final_head = prefix + h_text.title()
        else:
            if sec_counter == 0:
                sec_counter = 1
            if subsec_counter == 0:
                subsec_counter = 1
            subsubsec_counter += 1
            prefix = f"{sec_counter}.{subsec_counter}.{subsubsec_counter} "
            final_head = prefix + h_text.title()

        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.first_line_indent = Inches(0)

        if lvl <= 1:
            p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            run = p.add_run(final_head)
            run.font.name = 'Times New Roman'
            run.font.size = Pt(10)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0, 0, 0)
        else:
            p.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
            run = p.add_run(final_head)
            run.font.name = 'Times New Roman'
            run.font.size = Pt(10)
            run.font.bold = True
            run.font.italic = True

        for item in sec.get('content', []):
            if item['type'] == 'text':
                p = doc.add_paragraph(item['data'])
                p.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
                _format_body_paragraph(p)
            elif item['type'] == 'subheading':
                sub_heading = (item.get('data') or '').strip()
                if not sub_heading:
                    continue
                if lvl <= 1:
                    subsec_counter += 1
                    subsubsec_counter = 0
                    sub_prefix = f"{sec_counter}.{subsec_counter} "
                else:
                    if subsec_counter == 0:
                        subsec_counter = 1
                    subsubsec_counter += 1
                    sub_prefix = f"{sec_counter}.{subsec_counter}.{subsubsec_counter} "
                p = doc.add_paragraph()
                p.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
                p.paragraph_format.space_before = Pt(8)
                p.paragraph_format.space_after = Pt(4)
                p.paragraph_format.first_line_indent = Inches(0)
                run = p.add_run(sub_prefix + sub_heading.title())
                run.font.name = 'Times New Roman'
                run.font.size = Pt(10)
                run.font.bold = True
                run.font.italic = True
                run.font.color.rgb = RGBColor(0, 0, 0)
            elif item['type'] == 'equation':
                p = doc.add_paragraph(item['data'])
                p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                _format_body_paragraph(p, indent=False)
                if p.runs:
                    p.runs[0].italic = True
            elif item['type'] == 'image':
                try:
                    figure_counter += 1
                    p = doc.add_paragraph()
                    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                    _format_body_paragraph(p, indent=False)
                    run = p.add_run()
                    img_path = os.path.join(image_dir, item['filename'])
                    if os.path.exists(img_path):
                        run.add_picture(img_path, width=Inches(3.2))

                    caption_text = (item.get('caption') or 'Figure').strip()
                    caption_text = re.sub(r'^(fig(?:ure)?|table)\.?\s*\d+[:\.\-\s]*', '', caption_text, flags=re.IGNORECASE)
                    final_caption = f'Fig. {figure_counter}. {caption_text}'
                    cap = doc.add_paragraph(final_caption)
                    cap.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                    _format_caption_paragraph(cap)
                    if cap.runs:
                        cap.runs[0].font.name = 'Times New Roman'
                        cap.runs[0].font.size = Pt(8)
                except Exception:
                    pass
            elif item['type'] == 'image_group':
                try:
                    figure_counter += 1
                    group_para = doc.add_paragraph()
                    group_para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                    _format_body_paragraph(group_para, indent=False)
                    subcaps = []
                    subitems = item.get('items', [])
                    for idx, subitem in enumerate(subitems):
                        img_path = os.path.join(image_dir, subitem.get('filename', ''))
                        if os.path.exists(img_path):
                            group_para.add_run().add_picture(img_path, width=Inches(1.5))
                        if idx != len(subitems) - 1:
                            if idx % 2 == 1:
                                group_para.add_run().add_break()
                            else:
                                group_para.add_run('  ')
                        # Strip source subfigure labels like (a), (b), etc. and add proper numbering
                        raw_cap = subitem.get('caption', '').strip()
                        clean_cap = re.sub(r'^[(\[]?\s*[a-z]\s*[)\]]?\s*', '', raw_cap, flags=re.IGNORECASE).strip()
                        if not clean_cap:
                            clean_cap = raw_cap
                        # Use letter notation: Fig. 2a), Fig. 2b), etc.
                        sub_label = chr(97 + idx)  # 'a', 'b', 'c', ...
                        labeled_cap = f'({sub_label}) {clean_cap}' if clean_cap else f'({sub_label})'
                        subcaps.append(labeled_cap)

                    if any(subcaps):
                        label_para = doc.add_paragraph()
                        label_para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                        _format_caption_paragraph(label_para)
                        for idx, subcap in enumerate(subcaps):
                            run = label_para.add_run(subcap)
                            run.font.name = 'Times New Roman'
                            run.font.size = Pt(8)
                            if idx != len(subcaps) - 1:
                                if idx % 2 == 1:
                                    label_para.add_run().add_break()
                                else:
                                    label_para.add_run('    ')

                    overall_caption = (item.get('caption') or 'Figure').strip()
                    overall_caption = re.sub(r'^(fig(?:ure)?|table)\.?\s*\d+[:\.\-\s]*', '', overall_caption, flags=re.IGNORECASE)
                    cap = doc.add_paragraph(f'Fig. {figure_counter}. {overall_caption}')
                    cap.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                    _format_caption_paragraph(cap)
                    if cap.runs:
                        cap.runs[0].font.name = 'Times New Roman'
                        cap.runs[0].font.size = Pt(8)
                except Exception:
                    pass
            elif item['type'] == 'table_note':
                tbl_no = item.get('table_no', '?')
                caption = item.get('caption', '').strip()
                p = doc.add_paragraph(f"Table {tbl_no}. {caption}")
                p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                _format_caption_paragraph(p)
                if p.runs:
                    p.runs[0].font.bold = True
                note = doc.add_paragraph('Table content was not extractable from source formatting.')
                note.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                _format_caption_paragraph(note)
                if note.runs:
                    note.runs[0].font.italic = True

    if normalized_refs:
        p = doc.add_paragraph()
        p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.first_line_indent = Inches(0)
        run = p.add_run('REFERENCES')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(10)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)

        for i, ref in enumerate(normalized_refs):
            clean_ref = _normalize_reference_text(ref)
            p = doc.add_paragraph(f"[{i+1}] {clean_ref}")
            p.style = doc.styles['Normal']
            _format_body_paragraph(p, indent=False)

    doc.save(output_path)
    print(f"[-] Native DOCX Generated: {output_path}")


def _strip_source_subfigure_label(text):
    """Remove source subfigure labels like (a), (b), [a], etc. from caption."""
    if not text:
        return text
    # Remove patterns like (a), (b), [a], a), b), etc. at the start
    cleaned = re.sub(r'^[(\[]?\s*[a-z]\s*[)\]]?\s*', '', text.strip(), flags=re.IGNORECASE)
    return cleaned.strip() or text


# --- PDF GENERATOR ---
def inject_citations_and_sanitize(sections, max_reference_id=None):
    for section in sections:
        section['heading'] = escape_latex_special_chars(section.get('heading', ''))
        for item in section.get('content', []):
            if item['type'] == 'text':
                def repl(m):
                    ref_id = int(m.group(1))
                    if max_reference_id is not None and ref_id > max_reference_id:
                        return m.group(0)
                    return f"\\cite{{ref_{ref_id}}}"

                data = re.sub(r'\[\s*(\d+)\s*\]', repl, item.get('data', ''))
                parts = re.split(r'(\\cite\{[^}]+\})', data)
                safe_data = ""
                for part in parts:
                    if part.startswith(r'\cite{'):
                        safe_data += part
                    else:
                        safe_data += escape_latex_special_chars(part)
                item['data'] = safe_data
            if item['type'] == 'equation':
                item['data'] = sanitize_equation_text(item.get('data', ''))
            if item['type'] == 'image':
                item['caption'] = escape_latex_special_chars(item.get('caption', ''))
            if item['type'] == 'image_group':
                item['caption'] = escape_latex_special_chars(item.get('caption', ''))
                for idx, subitem in enumerate(item.get('items', [])):
                    # Strip source subfigure labels and add proper letter notation
                    raw_cap = subitem.get('caption', '')
                    clean_cap = _strip_source_subfigure_label(raw_cap)
                    sub_label = chr(97 + idx)  # 'a', 'b', 'c', ...
                    labeled_cap = f'({sub_label}) {clean_cap}' if clean_cap and clean_cap != raw_cap else f'({sub_label})'
                    subitem['caption'] = escape_latex_special_chars(labeled_cap)
            if item['type'] == 'table_note':
                item['caption'] = escape_latex_special_chars(item.get('caption', ''))
    return sections


def generate_pdf(data_dict, output_dir='output', base_name='final_paper'):
    output_dir = os.path.abspath(output_dir)
    os.makedirs(output_dir, exist_ok=True)
    errors = []

    for ext in ['*.aux', '*.log', '*.bbl', '*.blg', '*.out', '*.tex', '*.pdf', '*.docx']:
        for f in glob.glob(os.path.join(output_dir, ext)):
            try:
                os.remove(f)
            except Exception:
                pass

    # Normalize references once so DOCX and BibTeX stay consistent.
    data_dict['raw_references'] = _normalize_reference_list(data_dict.get('raw_references', []))
    data_dict['sections'] = _apply_layout_hints(data_dict.get('sections', []))

    # 1. Generate DOCX
    docx_path = os.path.join(output_dir, f'{base_name}.docx')
    try:
        generate_docx(data_dict, docx_path, image_dir=os.path.join(output_dir, 'images'))
    except Exception as e:
        errors.append(f"DOCX generation failed: {e}")

    # 2. PDF Generation
    known_ref_count = len(data_dict.get('raw_references', []) or [])
    data_dict['sections'] = inject_citations_and_sanitize(
        data_dict.get('sections', []),
        max_reference_id=known_ref_count,
    )
    data_dict['abstract_text'] = escape_latex_special_chars(data_dict.get('abstract_text', ''))
    data_dict['title_text'] = escape_latex_special_chars(data_dict.get('title_text', ''))
    data_dict['keywords'] = escape_latex_special_chars(data_dict.get('keywords', ''))

    raw_refs = data_dict.get('raw_references', []) or []
    bib_lines = []
    for i in range(1, len(raw_refs) + 1):
        clean_ref = _escape_for_bibtex_note(_normalize_reference_text(raw_refs[i - 1]))
        bib_lines.append(f"@misc{{ref_{i}, note={{{clean_ref}}} }}")

    if not bib_lines:
        bib_lines = ["@misc{dummy, title={No Refs}, author={Unk}, year={2025}}"]

    with open(os.path.join(output_dir, 'references.bib'), 'w', encoding='utf-8') as f:
        f.write("\n".join(bib_lines) + "\n")

    for author in data_dict.get('authors', []):
        author['name'] = escape_latex_special_chars(author.get('name', ''))
        author['dept'] = escape_latex_special_chars(author.get('dept', ''))
        author['org'] = escape_latex_special_chars(author.get('org', ''))
        author['loc'] = escape_latex_special_chars(author.get('loc', ''))
        author['email'] = escape_latex_special_chars(author.get('email', ''))

    template = latex_jinja_env.get_template('templates/ieee_base.tex')
    rendered = template.render(**data_dict)
    tex_filename = f'{base_name}.tex'
    with open(os.path.join(output_dir, tex_filename), 'w', encoding='utf-8') as f:
        f.write(rendered)

    # Only run bibtex if there are actual references
    commands = [['pdflatex', '-interaction=nonstopmode', tex_filename]]
    if raw_refs:
        commands.extend([
            ['bibtex', base_name],
            ['pdflatex', '-interaction=nonstopmode', tex_filename],
        ])
    commands.append(['pdflatex', '-interaction=nonstopmode', tex_filename])

    hard_fail = False
    for cmd in commands:
        try:
            completed = subprocess.run(
                cmd,
                cwd=output_dir,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                check=False,
                text=True,
            )
        except FileNotFoundError:
            errors.append(f"Missing required command: {cmd[0]}")
            hard_fail = True
            break
        except Exception as e:
            errors.append(f"Failed to run {' '.join(cmd)}: {e}")
            hard_fail = True
            break

        if completed.returncode != 0:
            # bibtex failures are non-fatal (e.g., when there are no citations)
            if cmd[0] == 'bibtex':
                errors.append(f"Warning: {' '.join(cmd)} had issues (likely no citations)")
            else:
                # Try to extract error from log file for pdflatex
                if cmd[0] == 'pdflatex':
                    log_file = os.path.join(output_dir, f'{base_name}.log')
                    log_errors = []
                    if os.path.exists(log_file):
                        try:
                            with open(log_file, 'r', encoding='utf-8', errors='ignore') as f:
                                log_content = f.read()
                                # Extract error lines from log
                                for line in log_content.split('\n'):
                                    if '!' in line or 'Error' in line or 'error' in line:
                                        log_errors.append(line.strip())
                        except Exception as read_err:
                            log_errors.append(f"(Could not read log file: {read_err})")
                    if log_errors:
                        errors.append(f"LaTeX Error: {'; '.join(log_errors[:5])}")
                    else:
                        errors.append(f"Command failed ({completed.returncode}): {' '.join(cmd)}")
                        if completed.stderr:
                            errors.append(f"stderr: {completed.stderr[:500]}")
                else:
                    errors.append(f"Command failed ({completed.returncode}): {' '.join(cmd)}")
                hard_fail = True
                break

    pdf_path = os.path.join(output_dir, f'{base_name}.pdf')
    success = os.path.exists(pdf_path) and not hard_fail
    return {
        "success": success,
        "output_dir": output_dir,
        "pdf_path": pdf_path,
        "docx_path": docx_path,
        "errors": errors,
    }

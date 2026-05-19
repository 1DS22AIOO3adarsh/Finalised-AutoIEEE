import fitz  # PyMuPDF
import docx  # python-docx
import copy
import os
import re
import unicodedata
import uuid
from collections import Counter

KEYWORD_LABEL_RE = re.compile(r'^(?:index\s*terms?|keywords?)\s*[:\-\u2013\u2014]*\s*', flags=re.IGNORECASE)
EMBEDDED_HEADING_RE = re.compile(
    r'(?<!\w)((?:[IVX]+|\d+(?:\.\d+)*)\s*[\.\)]?\s+'
    r'(?:INTRODUCTION|LITERATURE REVIEW|METHODOLOGY|METHODS?|RESULTS(?:\s+AND\s+DISCUSSION)?|'
    r'DISCUSSION|CONCLUSION(?:\s+AND\s+FUTURE\s+SCOPE)?|BACKGROUND))\b',
    flags=re.IGNORECASE,
)

# ==========================================
# 1. SHARED UTILITIES
# ==========================================

def strip_xml_incompatible_chars(text):
    if not text:
        return ""

    cleaned = []
    for char in str(text):
        codepoint = ord(char)
        if char in "\n\r\t":
            cleaned.append(char)
            continue
        if codepoint < 32:
            continue
        category = unicodedata.category(char)
        if category in {"Cs", "Co", "Cn"}:
            continue
        cleaned.append(char)
    return "".join(cleaned)


def clean_text(text):
    if not text:
        return ""

    if any(m in text for m in ("Ãƒ", "Ã¢", "ÃŽ", "Ã", "Ã‹", "Ã‚")):
        for enc in ("cp1252", "latin1"):
            try:
                text = text.encode(enc).decode("utf-8")
                break
            except Exception:
                continue

    text = text.replace("Ã¢â‚¬â€", "—").replace("Ã¢â‚¬â€œ", "–").replace("Ã¢â‚¬Ëœ", "‘").replace("Ã¢â‚¬â„¢", "’")
    text = re.sub(r'(\w)-\s*\n\s*(\w)', r'\1\2', text)
    text = re.sub(r'([A-Za-z])[-\u2010\u2011\u2012\u2013\u2014\u00AD]\s+([a-z])', r'\1\2', text)
    text = strip_xml_incompatible_chars(text)
    text = re.sub(r'[\x00-\x09\x0b\x0c\x0e-\x1f]', '', text)
    text = re.sub(r'[ \t]+', ' ', text)
    return text.strip()


def clean_heading_text(text):
    # Remove leading source numbering so output numbering is generated once.
    cleaned = re.sub(r'^\s*\d+(?:\.\d+)+\s*[:\.\-\)]?\s*', '', text)
    cleaned = re.sub(r'^\s*\d+[\.\)]\s+', '', cleaned)
    cleaned = re.sub(r'^\s*[IVXLCDMivxlcdm]+[\.\)]\s+', '', cleaned)
    cleaned = re.sub(r'^\s*[A-Za-z][\.\)]\s+', '', cleaned)
    return cleaned.strip()


def get_heading_level(text):
    if re.match(r'^\s*\d+(?:\.\d+){2,}\b', text):
        return 3
    if re.match(r'^\s*\d+\.\d+\b', text):
        return 2
    return 1


def is_valid_heading(text):
    text = (text or "").strip()
    if len(text) > 100 or len(text) < 2:
        return False

    text_lower = text.lower()
    if "@" in text_lower:
        return False

    # Reject common author-name patterns that often appear in PDF headers/footers.
    if re.match(r'^[A-Z]\.\s*[A-Za-z][A-Za-z\-]+(?:\s+[A-Za-z][A-Za-z\-]+){0,2}$', text):
        return False
    if text.count('.') >= 2 and re.search(r'\band\b', text_lower) and re.search(r'[A-Z]\.', text):
        return False

    known_single_headings = {
        "introduction",
        "background",
        "method",
        "methods",
        "methodology",
        "results",
        "discussion",
        "conclusion",
        "conclusions",
        "references",
        "acknowledgment",
        "acknowledgements",
        "data availability",
    }
    if text_lower in known_single_headings:
        return True

    blocklist = [
        "table",
        "figure",
        "fig.",
        "arxiv",
        "doi",
        "http",
        "vol.",
        "no.",
        "pp.",
        "index terms",
        "abstract",
        "keywords",
        "authorized licensed use",
        "downloaded on",
    ]
    if any(b in text_lower for b in blocklist):
        return False

    if re.match(r'^[A-Za-z]\)\s+', text) and len(text.split()) <= 8:
        return False
    if re.match(r'^(fig(?:ure)?|table)\.?\s*\d+', text_lower):
        return False
    if re.search(r'\b(ai\(\d+\)|rmse|mae|epe)\b', text_lower):
        return False
    if re.search(r'^\s*[A-Za-z]\s*-\s*\(', text):
        return False
    if re.search(r'[=<>\\]|[_^]|\{|\}', text):
        return False

    if re.match(r'^(?:\d+(\.\d+)*|[IVX]+)\.?\s+[A-Za-z]', text):
        return True

    if text.isupper() and len(text) < 60 and not re.search(r'[0-9]', text):
        tokens = [tok for tok in re.split(r'\s+', text) if tok]
        if len(tokens) >= 2 and sum(1 for t in tokens if len(re.sub(r'[^A-Za-z]', '', t)) >= 3) >= 1:
            return True
        if len(tokens) == 1 and len(re.sub(r'[^A-Za-z]', '', tokens[0])) >= 5:
            return True

    return False


def generate_keywords(text):
    stopwords = {
        "the", "and", "of", "to", "in", "a", "is", "that", "for", "on", "with", "as", "are",
        "this", "by", "it", "from", "an", "be", "at", "or", "which", "can", "paper", "based",
        "using", "system", "proposed", "results", "show", "model", "data", "performance", "analysis",
        "method", "study", "we", "our", "has", "have", "not", "but", "also",
    }
    words = re.findall(r'\b[A-Za-z][a-zA-Z-]{3,}\b', (text or "").lower())
    filtered = [w for w in words if w not in stopwords]
    common = Counter(filtered).most_common(5)
    return ", ".join([w[0].title() for w in common])


def strip_keyword_label(text):
    cleaned = clean_text(text)
    cleaned = KEYWORD_LABEL_RE.sub('', cleaned)
    return cleaned.strip(" :-\u2013\u2014")


def extract_inline_heading_and_body(text):
    raw = (text or "").replace("\r", "\n")
    lines = [clean_text(line) for line in raw.split("\n")]
    lines = [line for line in lines if line]
    if len(lines) >= 2 and is_valid_heading(lines[0]):
        return clean_heading_text(lines[0]), " ".join(lines[1:])
    return None, clean_text(text)


def split_embedded_heading(text):
    cleaned = clean_text(text)
    if not cleaned:
        return "", None, ""
    m = EMBEDDED_HEADING_RE.search(cleaned)
    if not m:
        return cleaned, None, ""
    before = cleaned[:m.start()].strip()
    heading = clean_heading_text(m.group(1))
    after = cleaned[m.end():].strip(" :-\t")
    return before, heading, after


def max_citation_index_in_sections(sections):
    max_idx = 0
    for sec in sections or []:
        for item in sec.get("content", []):
            if item.get("type") != "text":
                continue
            for m in re.finditer(r'\[(\d+)\]', item.get("data", "")):
                try:
                    max_idx = max(max_idx, int(m.group(1)))
                except Exception:
                    continue
    return max_idx


def is_heading_style(paragraph):
    style_name = getattr(getattr(paragraph, "style", None), "name", "") or ""
    return style_name.strip().lower().startswith("heading")


def is_figure_caption_text(text):
    t = (text or "").strip()
    if not t:
        return False
    if re.match(r'^(fig(?:ure)?|table)\.?\s*\d+', t, flags=re.IGNORECASE):
        return True
    if re.match(r'^[a-z]\)\s*[a-z]', t, flags=re.IGNORECASE):
        return True
    if re.match(r'^\([a-z]\)\s*[a-z]', t, flags=re.IGNORECASE):
        return True
    return False


def normalize_figure_caption(text):
    cap = clean_text(text)
    cap = re.sub(r'^(fig(?:ure)?|table)\.?\s*\d+[:\.\-\s]*', '', cap, flags=re.IGNORECASE)
    return cap.strip() or "Figure"


def extract_figure_number(text):
    if not text:
        return None
    m = re.match(r'^\s*fig(?:ure)?\.?\s*(\d+)\b', text, flags=re.IGNORECASE)
    if not m:
        return None
    try:
        return int(m.group(1))
    except Exception:
        return None


def is_subfigure_caption_text(text):
    t = (text or "").strip()
    if not t:
        return False
    return bool(re.match(r'^(?:\([a-z]\)|[a-z]\))\s*\S', t, flags=re.IGNORECASE))


def _set_caption_for_images(content, indices, caption_text, src_no=None):
    clean_caption = normalize_figure_caption(caption_text)
    for idx in indices:
        if 0 <= idx < len(content) and content[idx].get("type") == "image":
            content[idx]["caption"] = clean_caption
            if src_no is not None:
                content[idx]["src_figure_no"] = src_no


def _collapse_image_series_into_group(section, indices, overall_caption, src_no=None):
    valid = []
    for idx in sorted(set(indices)):
        if 0 <= idx < len(section["content"]) and section["content"][idx].get("type") == "image":
            valid.append(idx)

    if len(valid) < 2:
        return False

    first_idx = valid[0]
    last_idx = valid[-1]
    if any(section["content"][idx].get("type") != "image" for idx in range(first_idx, last_idx + 1)):
        return False

    grouped = {
        "type": "image_group",
        "caption": clean_text(overall_caption) or "Figure",
        "items": [],
    }
    if src_no is not None:
        grouped["src_figure_no"] = src_no

    for idx in valid:
        item = section["content"][idx]
        grouped["items"].append(
            {
                "filename": item.get("filename", ""),
                "caption": clean_text(item.get("caption", "")) or "Figure",
            }
        )

    valid_set = set(valid)
    new_content = []
    for idx, item in enumerate(section["content"]):
        if idx == first_idx:
            new_content.append(grouped)
        if idx not in valid_set:
            new_content.append(item)
    section["content"] = new_content
    return True


def _strip_reference_marker(text):
    if not text:
        return ""
    return re.sub(r'^\s*(?:\[\s*\d+\s*\]|\(\s*\d+\s*\)|\d+\s*[\.\)])\s*', '', text).strip()


def _clean_reference_entry(text):
    if not text:
        return ""
    ref = clean_text(text)
    ref = _strip_reference_marker(ref)
    ref = re.sub(r'\s+', ' ', ref).strip(" ;,")
    return ref


def _explode_reference_line(raw_line):
    line = clean_text(raw_line)
    line = re.sub(r'\s+', ' ', line).strip()
    if not line:
        return []

    # Keep adjacent markers parsable: [12]Text -> [12] Text
    line = re.sub(r'(\[\s*\d+\s*\])(?=\S)', r'\1 ', line)
    marker_re = re.compile(r'\[\s*\d{1,4}\s*\]')
    markers = list(marker_re.finditer(line))

    # Fix common PDF->DOCX shuffle: marker pushed to line end ("... ch7 of [3]").
    if markers and not re.match(r'^\s*\[\s*\d+\s*\]', line):
        if len(markers) == 1:
            m = markers[0]
            tail = line[m.end():].strip()
            if len(tail) <= 2:
                prefix = line[:m.start()].strip(" ;,.-")
                line = f"{m.group(0)} {prefix}" if prefix else m.group(0)
                markers = list(marker_re.finditer(line))

    if not markers:
        return [line]

    parts = re.split(r'(\[\s*\d{1,4}\s*\])', line)
    out = []
    lead = (parts[0] or "").strip()
    if lead:
        out.append(lead)

    i = 1
    while i < len(parts):
        marker = (parts[i] or "").strip()
        body = (parts[i + 1] or "").strip() if i + 1 < len(parts) else ""
        segment = f"{marker} {body}".strip()
        if segment:
            out.append(segment)
        i += 2

    return out


def _dedupe_references(refs):
    out = []
    seen = set()
    for ref in refs:
        clean_ref = _clean_reference_entry(ref)
        if len(clean_ref) < 10:
            continue
        key = re.sub(r'[^a-z0-9]+', '', clean_ref.lower())
        if len(key) < 12 or key in seen:
            continue
        seen.add(key)
        out.append(clean_ref)
    return out


def parse_references_from_lines(lines):
    if not lines:
        return []

    marker_re = re.compile(r'^\s*(?:\[\s*\d+\s*\]|\(\s*\d+\s*\)|\d+\s*[\.\)])\s*')
    refs = []
    current = ""
    saw_numbered = False

    expanded_lines = []
    for raw_line in lines:
        expanded_lines.extend(_explode_reference_line(raw_line))

    for raw_line in expanded_lines:
        line = clean_text(raw_line)
        if not line:
            continue
        if marker_re.match(line):
            saw_numbered = True
            if current:
                refs.append(current)
            current = marker_re.sub('', line).strip()
            continue

        if saw_numbered and current:
            current += " " + line
        elif not saw_numbered:
            refs.append(line)

    if current:
        refs.append(current)

    return _dedupe_references(refs)


def parse_references_sequentially(raw_text):
    if not raw_text:
        return []

    by_lines = parse_references_from_lines(raw_text.splitlines())
    if by_lines:
        return by_lines

    count_brackets = len(re.findall(r'\[1\]', raw_text))
    count_dots = len(re.findall(r'(?:^|\s)1\.\s', raw_text))
    use_brackets = count_brackets > count_dots

    references = []
    current_num = 1
    last_idx = 0

    iter_pattern = re.compile(r'\[(\d+)\]') if use_brackets else re.compile(r'(?:^|\s)(\d+)\.\s')
    matches = list(iter_pattern.finditer(raw_text))

    for m in matches:
        found_num = int(m.group(1))
        if found_num == current_num:
            start_of_marker = m.start()
            if current_num > 1:
                ref_content = raw_text[last_idx:start_of_marker].strip()
                if len(ref_content) > 10:
                    references.append(ref_content)
            last_idx = start_of_marker
            current_num += 1

    if last_idx < len(raw_text):
        ref_content = raw_text[last_idx:].strip()
        if len(ref_content) > 10:
            references.append(ref_content)

    if len(references) <= 1 and len(raw_text) > 500:
        lines = [line.strip() for line in raw_text.split('\n') if len(line.strip()) > 20]
        return _dedupe_references(lines)

    return _dedupe_references(references)


def _postprocess_structured_content(data):
    generic_caps = {"figure", "fig", "image", "diagram"}

    for sec in data.get("sections", []):
        new_content = []
        seen_fig_nums = set()
        seen_caps = set()

        for item in sec.get("content", []):
            if item.get("type") == "image_group":
                group_caption = clean_text(item.get("caption", ""))
                if not group_caption or group_caption.lower() in generic_caps:
                    continue
                cleaned_items = []
                for subitem in item.get("items", []):
                    sub_caption = clean_text(subitem.get("caption", ""))
                    if not sub_caption:
                        continue
                    subitem["caption"] = sub_caption
                    cleaned_items.append(subitem)
                if len(cleaned_items) < 2:
                    continue
                item["caption"] = group_caption
                item["items"] = cleaned_items
                new_content.append(item)
                continue

            if item.get("type") != "image":
                new_content.append(item)
                continue

            cap = clean_text(item.get("caption", ""))
            src_no = item.get("src_figure_no")
            cap_key = re.sub(r'\s+', ' ', cap.strip().lower())

            if not cap_key or cap_key in generic_caps:
                continue

            if src_no is not None:
                if src_no in seen_fig_nums:
                    continue
                seen_fig_nums.add(src_no)

            if len(cap_key) > 18 and cap_key in seen_caps:
                continue
            seen_caps.add(cap_key)

            item["caption"] = cap
            new_content.append(item)

        sec["content"] = new_content


def intersects_table(bbox, table_bboxes):
    x0, y0, x1, y1 = bbox
    for tx0, ty0, tx1, ty1 in table_bboxes:
        if y0 >= ty0 and y1 <= ty1 and x0 < tx1 and x1 > tx0:
            return True
    return False


def is_noise_text(text):
    t = (text or "").strip().lower()
    if not t:
        return True
    noise_markers = ["authorized licensed use", "downloaded on", "restrictions apply", "ieice"]
    return any(m in t for m in noise_markers)


def is_equation_like(text):
    t = (text or "").strip()
    if len(t) < 3 or len(t) > 55:
        return False
    if is_noise_text(t):
        return False
    if len(re.findall(r'[A-Za-z]+', t)) > 16:
        return False
    if re.search(r'^\s*(method|table)\b', t, flags=re.IGNORECASE):
        return False
    if re.search(r'\\(alpha|beta|gamma|delta|epsilon|theta|lambda|mu|pi|sigma|rho|tau|omega|sum|int|frac|sqrt|leq|geq|neq|approx)', t):
        return True
    if re.search(r'[=<>+\-*/^_{}|]|[\u03B1-\u03C9\u0391-\u03A9\u221E\u2248\u2260\u2264\u2265\u00B1\u00D7\u00F7\u2211\u222B\u221A\u2192\u2194]', t):
        letters = re.findall(r'[A-Za-z]+', t)
        symbol_hits = len(re.findall(r'[=<>+\-*/^_(){}\[\]|\\]|[\u03B1-\u03C9\u0391-\u03A9\u221E\u2248\u2260\u2264\u2265\u00B1\u00D7\u00F7\u2211\u222B\u221A\u2192\u2194]', t))
        if symbol_hits >= 3 and len(letters) <= 14:
            return True
    if re.search(r'\b[A-Za-z]\s*(=|<=|>=|<|>)\s*[A-Za-z0-9]', t):
        return True
    return False


def append_content_item(section, text):
    if not text or is_noise_text(text):
        return
    normalized = clean_text(text)
    if not normalized:
        return

    # Drop duplicate numbered heading text repeated inside the section body
    # (e.g., "5. CONCLUSION..." right after \section{CONCLUSION...}).
    section_heading = clean_text(section.get("heading", ""))
    heading_body = clean_heading_text(normalized)
    if section_heading and heading_body:
        key_a = re.sub(r'[^a-z0-9]+', '', section_heading.lower())
        key_b = re.sub(r'[^a-z0-9]+', '', heading_body.lower())
        if key_a and key_a == key_b and re.match(r'^\s*(?:\d+(?:\.\d+)*|[IVXivx]+)\.?\s+', normalized):
            return

    # Promote inline numbered items like "5.1Conclusion" / "4.2 Discussion"
    # to subheadings so they are not emitted as plain body text.
    sub_m = re.match(r'^\s*\d+\.\d+\s*[:\.\-\)]?\s*([A-Za-z].{0,80})$', normalized)
    if sub_m:
        sub_title = clean_heading_text(sub_m.group(1)).strip()
        if sub_title:
            section["content"].append({"type": "subheading", "data": sub_title})
            return

    eq = is_equation_like(text)
    content = section["content"]
    if content:
        prev = content[-1]
        eq_fragment = bool(re.match(r'^[A-Za-z](?:\s+[A-Za-z0-9]){1,3}\.?$', text.strip()))
        prev_numbered_eq = bool(re.search(r'\(\d+\)\s*$', prev.get("data", "").strip()))
        curr_numbered_eq = bool(re.search(r'\(\d+\)\s*$', text.strip()))
        if prev.get("type") == "equation" and eq:
            if prev_numbered_eq or curr_numbered_eq:
                content.append({"type": "equation", "data": text})
                return
            merged = (prev["data"] + " " + text).strip()
            if len(merged) <= 220:
                prev["data"] = merged
                return
            content.append({"type": "equation", "data": text})
            return
        if prev.get("type") == "equation" and eq_fragment:
            merged = (prev["data"] + " " + text).strip()
            if len(merged) <= 220:
                prev["data"] = merged
                return
            content.append({"type": "text", "data": text})
            return
    content.append({"type": "equation" if eq else "text", "data": text})


# ==========================================
# 2. PDF PARSER
# ==========================================

def _process_pdf(path, image_output_dir="output/images"):
    print(f"[-] Parsing PDF: {path}")
    doc = fitz.open(path)
    data = {"title_text": "", "abstract_text": "", "keywords": "", "sections": [], "raw_references": []}

    current_section = {"heading": "Introduction", "content": [], "level": 1}
    ref_buffer = []
    full_text_for_keywords = ""

    state = 0
    largest_font_size = 0
    os.makedirs(image_output_dir, exist_ok=True)

    for page_num, page in enumerate(doc):
        table_bboxes = []
        try:
            tabs = page.find_tables()
            for tab in tabs:
                table_bboxes.append(tab.bbox)
        except Exception:
            pass

        page_elements = []
        for img in page.get_images(full=True):
            xref = img[0]
            rects = page.get_image_rects(xref)
            for rect in rects:
                # Lowered threshold from 50x50 to 30x30 for better image extraction
                if rect.width < 30 or rect.height < 30:
                    continue
                page_elements.append({'type': 'image', 'bbox': rect, 'xref': xref, 'y': rect.y0})

        for block in page.get_text("dict")["blocks"]:
            if block["type"] == 0:
                if intersects_table(block['bbox'], table_bboxes):
                    continue
                page_elements.append({'type': 'text', 'bbox': fitz.Rect(block['bbox']), 'lines': block['lines'], 'y': block['bbox'][1]})

        page_w = page.rect.width
        for e in page_elements:
            x0 = e['bbox'].x0
            if x0 < page_w * 0.48:
                e['_col'] = 0
            elif x0 > page_w * 0.52:
                e['_col'] = 1
            else:
                e['_col'] = 0
        page_elements.sort(key=lambda x: (x.get('_col', 0), x['y'], x['bbox'].x0))

        for elem in page_elements:
            if elem['type'] == 'image':
                # Extract images starting from state 2 (abstract/early content) instead of state 3
                # This ensures images in introductory material are captured
                if state >= 2:
                    try:
                        pix = fitz.Pixmap(doc, elem['xref'])
                        if pix.n >= 4:
                            pix = fitz.Pixmap(fitz.csRGB, pix)
                        fname = f"img_p{page_num}_{elem['xref']}.png"
                        pix_path = os.path.join(image_output_dir, fname)
                        pix.save(pix_path)
                        # Only add to section if we're in content state
                        if state >= 3:
                            current_section["content"].append({"type": "image", "filename": fname, "caption": "Figure"})
                    except Exception as e:
                        # Log extraction failures for debugging
                        import sys
                        print(f"[!] Warning: Failed to extract image xref {elem['xref']} on page {page_num}: {str(e)}", file=sys.stderr)
                        pass
                continue

            block_lines = []
            block_max_size = 0
            for line in elem['lines']:
                line_text = " ".join([span["text"] for span in line["spans"]]).strip()
                if not line_text:
                    continue
                fsize = max([span["size"] for span in line["spans"]])
                if fsize > block_max_size:
                    block_max_size = fsize
                block_lines.append(clean_text(line_text))

            full_text = " ".join(block_lines)
            if not full_text:
                continue
            if "arxiv" in full_text.lower() or re.match(r'^\d+$', full_text):
                continue

            if state >= 2:
                full_text_for_keywords += " " + full_text

            if state == 0:
                if block_max_size > largest_font_size:
                    largest_font_size = block_max_size
                    data["title_text"] = full_text
                elif block_max_size < largest_font_size * 0.9:
                    state = 1
                else:
                    data["title_text"] += " " + full_text
                continue

            if state == 1:
                if re.match(r'^\s*abstract\b', full_text, flags=re.IGNORECASE):
                    state = 2
                    clean = re.sub(r'^abstract\s*[-:]?\s*', '', full_text, flags=re.IGNORECASE)
                    if len(clean) > 5:
                        data["abstract_text"] += clean + " "
                    continue
                if is_valid_heading(full_text):
                    state = 3
                    if current_section["content"]:
                        data["sections"].append(current_section)
                    current_section = {"heading": clean_heading_text(full_text), "content": [], "level": 1}
                    continue
                continue

            if state == 2:
                if is_valid_heading(full_text):
                    state = 3
                    if current_section["content"]:
                        data["sections"].append(current_section)
                    current_section = {"heading": clean_heading_text(full_text), "content": [], "level": 1}
                elif KEYWORD_LABEL_RE.match(full_text):
                    clean = strip_keyword_label(full_text)
                    data["keywords"] = clean
                else:
                    data["abstract_text"] += full_text + " "
                continue

            if state == 3:
                is_ref = (full_text.lower() == "references") or (is_valid_heading(full_text) and "references" in full_text.lower())
                if is_ref:
                    state = 4
                    if current_section["content"]:
                        data["sections"].append(current_section)
                    continue
                if is_valid_heading(full_text):
                    data["sections"].append(current_section)
                    lvl = get_heading_level(full_text)
                    current_section = {"heading": clean_heading_text(full_text), "content": [], "level": lvl}
                else:
                    append_content_item(current_section, full_text)
                continue

            if state == 4:
                if len(full_text) > 3:
                    ref_buffer.append(full_text)

    if state == 3:
        data["sections"].append(current_section)

    if not data["abstract_text"] and data["sections"]:
        first_content = ""
        for sec in data["sections"]:
            for item in sec["content"]:
                if item["type"] == 'text':
                    first_content += item["data"] + " "
            if len(first_content) > 50:
                break
        sentences = re.split(r'(?<=[A-Za-z0-9])\.\s+(?=[A-Z])', first_content)
        fallback = ". ".join([s.strip() for s in sentences[:3] if s.strip()])
        if fallback and not fallback.endswith('.'):
            fallback += '.'
        data["abstract_text"] = fallback if len(fallback) > 20 else "Abstract not available."

    if not data["keywords"]:
        data["keywords"] = generate_keywords(full_text_for_keywords)
    if ref_buffer:
        data["raw_references"] = parse_references_sequentially("\n".join(ref_buffer))

    _postprocess_structured_content(data)
    return data


# ==========================================
# 3. DOCX PARSER (Native)
# ==========================================

def _process_docx(path, image_output_dir="output/images"):
    print(f"[-] Parsing DOCX Direct: {path}")
    try:
        doc = docx.Document(path)
    except Exception:
        return {}

    data = {"title_text": "", "abstract_text": "", "keywords": "", "sections": [], "raw_references": []}
    current_section = {"heading": "Introduction", "content": [], "level": 1}
    ref_buffer = []
    full_text_for_keywords = ""
    abstract_buffer = []
    pending_image_indices = []
    open_image_series = []
    state = 0
    os.makedirs(image_output_dir, exist_ok=True)

    for p in doc.paragraphs:
        paragraph_text = clean_text(p.text)
        style_heading = is_heading_style(p) and len(paragraph_text) <= 120

        if 'graphic' in p._element.xml:
            image_indices_this_para = []
            for rid in p._element.xpath('.//a:blip/@r:embed'):
                try:
                    part = doc.part.related_parts[rid]
                    fname = f"docx_img_{rid}.png"
                    img_path = os.path.join(image_output_dir, fname)
                    with open(img_path, "wb") as f:
                        f.write(part.blob)
                    # Extract images starting from state 2 (abstract/early content) instead of state 3
                    if state >= 2:
                        caption = normalize_figure_caption(paragraph_text) if is_figure_caption_text(paragraph_text) else "Figure"
                        current_section["content"].append(
                            {
                                "type": "image",
                                "filename": fname,
                                "caption": caption,
                                "src_figure_no": extract_figure_number(paragraph_text),
                            }
                        )
                        image_indices_this_para.append(len(current_section["content"]) - 1)
                except Exception as e:
                    # Log extraction failures for debugging
                    import sys
                    print(f"[!] Warning: Failed to extract DOCX image {rid}: {str(e)}", file=sys.stderr)
                    pass
            if image_indices_this_para:
                pending_image_indices = image_indices_this_para
                if paragraph_text and is_figure_caption_text(paragraph_text):
                    continue

        text = paragraph_text
        if not text:
            continue
        if re.match(r'^\d+$', text):
            continue
        if state >= 2:
            full_text_for_keywords += " " + text

        inline_heading, inline_body = extract_inline_heading_and_body(text)
        heading_candidate = bool(inline_heading) or is_valid_heading(text) or style_heading
        heading_text = inline_heading or text

        if state == 0:
            if len(text) > 5:
                data["title_text"] = text
                state = 1
            continue

        if state == 1:
            if re.match(r'^\s*abstract\b', text, flags=re.IGNORECASE):
                clean = re.sub(r'^abstract\s*[-:]?\s*', '', text, flags=re.IGNORECASE)
                abstract_part, embedded_heading, embedded_body = split_embedded_heading(clean)
                if len(abstract_part) > 5:
                    data["abstract_text"] += abstract_part + " "
                if embedded_heading:
                    state = 3
                    current_section = {"heading": embedded_heading, "content": [], "level": get_heading_level(embedded_heading)}
                    if embedded_body:
                        append_content_item(current_section, embedded_body)
                else:
                    state = 2
                continue

            if heading_candidate:
                if not data["abstract_text"] and abstract_buffer:
                    data["abstract_text"] = " ".join(abstract_buffer[:3]).strip()
                state = 3
                current_section = {"heading": clean_heading_text(heading_text), "content": [], "level": get_heading_level(heading_text)}
                if inline_body:
                    append_content_item(current_section, inline_body)
                pending_image_indices = []
                continue

            if len(text) > 30:
                abstract_buffer.append(text)
            continue

        if state == 2:
            if heading_candidate:
                state = 3
                current_section = {"heading": clean_heading_text(heading_text), "content": [], "level": get_heading_level(heading_text)}
                if inline_body:
                    append_content_item(current_section, inline_body)
                pending_image_indices = []
            elif KEYWORD_LABEL_RE.match(text):
                clean = strip_keyword_label(text)
                data["keywords"] = clean
            else:
                abstract_part, embedded_heading, embedded_body = split_embedded_heading(text)
                if abstract_part:
                    data["abstract_text"] += abstract_part + " "
                if embedded_heading:
                    state = 3
                    current_section = {"heading": embedded_heading, "content": [], "level": get_heading_level(embedded_heading)}
                    if embedded_body:
                        append_content_item(current_section, embedded_body)
                    pending_image_indices = []
            continue

        if state == 3:
            if not data["keywords"] and KEYWORD_LABEL_RE.match(text):
                data["keywords"] = strip_keyword_label(text)
                continue

            is_ref = (heading_text.lower() == "references") or ((is_valid_heading(heading_text) or style_heading) and "references" in heading_text.lower())
            if is_ref:
                state = 4
                if current_section["content"]:
                    data["sections"].append(current_section)
                if inline_body:
                    ref_buffer.append(inline_body)
                pending_image_indices = []
                open_image_series = []
                continue

            if is_figure_caption_text(text) and (pending_image_indices or open_image_series):
                if re.match(r'^(fig(?:ure)?|table)\.?\s*\d+', text, flags=re.IGNORECASE):
                    src_no = extract_figure_number(text)
                    if len(open_image_series) > 1 and _collapse_image_series_into_group(
                        current_section,
                        open_image_series,
                        normalize_figure_caption(text),
                        src_no,
                    ):
                        pending_image_indices = []
                        open_image_series = []
                        continue

                    target_indices = pending_image_indices or open_image_series[-1:]
                    _set_caption_for_images(current_section["content"], target_indices, text, src_no)
                    open_image_series = []
                else:
                    target_indices = pending_image_indices[-1:] if pending_image_indices else open_image_series[-1:]
                    _set_caption_for_images(current_section["content"], target_indices, text)
                    for idx in target_indices:
                        if idx not in open_image_series:
                            open_image_series.append(idx)
                continue

            if heading_candidate and not is_figure_caption_text(heading_text):
                if current_section["content"]:
                    data["sections"].append(current_section)
                lvl = get_heading_level(heading_text)
                current_section = {"heading": clean_heading_text(heading_text), "content": [], "level": lvl}
                if inline_body:
                    append_content_item(current_section, inline_body)
                pending_image_indices = []
                open_image_series = []
            else:
                table_match = re.match(r'^\s*Table\s+(\d+)\s*[:\.\-]?\s*(.*)$', text, flags=re.IGNORECASE)
                if table_match:
                    tbl_no = table_match.group(1)
                    tbl_caption = table_match.group(2).strip() or f"Table {tbl_no}"
                    current_section["content"].append({"type": "table_note", "table_no": tbl_no, "caption": tbl_caption})
                    pending_image_indices = []
                    open_image_series = []
                    continue
                append_content_item(current_section, text)
                pending_image_indices = []
                open_image_series = []
            continue

        if state == 4:
            ref_buffer.append(text)

    if state == 3 and current_section["content"]:
        data["sections"].append(current_section)

    if not data["abstract_text"] and abstract_buffer:
        data["abstract_text"] = " ".join(abstract_buffer[:3]).strip()
    if not data["keywords"]:
        data["keywords"] = generate_keywords(full_text_for_keywords)
    if ref_buffer:
        data["raw_references"] = parse_references_from_lines(ref_buffer)

    # Fallback for PDFs converted to DOCX where "REFERENCES" block is partially
    # missed by the state machine due layout fragmentation.
    non_empty_lines = [clean_text(p.text) for p in doc.paragraphs if clean_text(p.text)]
    fallback_candidates = []
    ref_heading_re = re.compile(r'^\s*(?:[IVXivx]+[\.\)]?\s*)?references\s*$', flags=re.IGNORECASE)
    ref_idx = next((idx for idx, line in enumerate(non_empty_lines) if ref_heading_re.match(line)), None)
    if ref_idx is not None:
        fallback_candidates = non_empty_lines[ref_idx + 1:]
    else:
        fallback_candidates = non_empty_lines[-90:]

    marker_hits = sum(len(re.findall(r'\[\s*\d+\s*\]', line)) for line in fallback_candidates)
    if marker_hits >= 3:
        fallback_refs = parse_references_from_lines(fallback_candidates)
        cite_ceiling = max_citation_index_in_sections(data.get("sections", []))
        current_refs = data.get("raw_references", []) or []
        if (
            len(fallback_refs) > len(current_refs)
            or (cite_ceiling and len(current_refs) < cite_ceiling <= len(fallback_refs))
        ):
            data["raw_references"] = fallback_refs

    _postprocess_structured_content(data)
    return data


def _process_pdf_via_docx_pipeline(path, image_output_dir="output/images"):
    """
    Convert PDF -> temporary DOCX and parse via DOCX parser so PDF and DOCX
    inputs share the same extraction logic.
    """
    try:
        from pdf2docx import Converter
    except Exception as e:
        print(f"[!] pdf2docx is unavailable, using native PDF parser: {e}")
        return {}

    tmp_dir = os.path.join(os.path.dirname(image_output_dir), "tmp")
    os.makedirs(tmp_dir, exist_ok=True)
    tmp_docx = os.path.join(tmp_dir, f"pdf_pipeline_{uuid.uuid4().hex}.docx")

    cv = None
    try:
        print(f"[-] Converting PDF to DOCX for unified parsing: {path}")
        cv = Converter(path)
        cv.convert(tmp_docx)
        parsed = _process_docx(tmp_docx, image_output_dir=image_output_dir)
        return parsed if parsed else {}
    except Exception as e:
        print(f"[!] PDF->DOCX unified pipeline failed: {e}")
        return {}
    finally:
        try:
            if cv is not None:
                cv.close()
        except Exception:
            pass
        try:
            if os.path.exists(tmp_docx):
                os.remove(tmp_docx)
        except Exception:
            pass


def _score_extracted_pdf_data(data):
    if not data:
        return -10_000
    score = 0
    title = data.get("title_text", "")
    abstract = data.get("abstract_text", "")
    keywords = data.get("keywords", "")
    sections = data.get("sections", []) or []
    refs = data.get("raw_references", []) or []
    cite_max = max_citation_index_in_sections(sections)

    if title and len(title) > 5:
        score += 6
    if 80 <= len(abstract) <= 2600:
        score += 6
    elif len(abstract) > 30:
        score += 2
    if keywords and 2 <= len(keywords) <= 260:
        score += 4
    score += min(len(sections), 15)
    score += min(len(refs), 40)
    if cite_max:
        gap = max(0, cite_max - len(refs))
        score -= min(gap * 2, 40)
    return score


def _merge_pdf_results(primary, secondary):
    if not primary:
        return secondary or {}
    if not secondary:
        return primary

    merged = copy.deepcopy(primary)
    sec = secondary

    primary_refs = merged.get("raw_references", []) or []
    secondary_refs = sec.get("raw_references", []) or []
    primary_cites = max_citation_index_in_sections(merged.get("sections", []))
    secondary_cites = max_citation_index_in_sections(sec.get("sections", []))
    cite_ceiling = max(primary_cites, secondary_cites)

    if (
        len(secondary_refs) > len(primary_refs)
        or (cite_ceiling and len(primary_refs) < cite_ceiling <= len(secondary_refs))
    ):
        merged["raw_references"] = secondary_refs

    if (not merged.get("keywords") or len(merged.get("keywords", "")) > 260) and sec.get("keywords"):
        merged["keywords"] = sec.get("keywords", "")

    if len(merged.get("abstract_text", "")) > 2600 and 80 <= len(sec.get("abstract_text", "")) <= 2600:
        merged["abstract_text"] = sec.get("abstract_text", "")

    if len(merged.get("sections", [])) < 2 and len(sec.get("sections", [])) > len(merged.get("sections", [])):
        merged["sections"] = sec.get("sections", [])

    return merged


def extract_from_file(path, image_output_dir="output/images"):
    ext = path.rsplit('.', 1)[1].lower()
    if ext == 'pdf':
        data_docx = _process_pdf_via_docx_pipeline(path, image_output_dir=image_output_dir)
        data_native = _process_pdf(path, image_output_dir=image_output_dir)

        if not data_docx and not data_native:
            return {}
        if not data_docx:
            return data_native
        if not data_native:
            return data_docx

        score_docx = _score_extracted_pdf_data(data_docx)
        score_native = _score_extracted_pdf_data(data_native)
        if score_docx >= score_native:
            return _merge_pdf_results(data_docx, data_native)
        return _merge_pdf_results(data_native, data_docx)

    if ext == 'docx':
        return _process_docx(path, image_output_dir=image_output_dir)
    return {}


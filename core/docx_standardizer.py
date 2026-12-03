"""
core/docx_standardizer.py
-------------------------
Bộ chuẩn hóa đề thi Toán học Word (.docx) 1-Click thuần Python (in-memory < 50ms):
- Căn trang A4 với 2 preset lề:
  + "compact": Đề thi gọn giấy (Trên 1.5, Dưới 1.5, Trái 2.0, Phải 1.5 cm)
  + "nd30": Chuẩn Nghị định 30 (Trên 2.0, Dưới 2.0, Trái 3.0, Phải 2.0 cm)
  + "keep": Giữ nguyên lề gốc
- Font Times New Roman 12pt, giãn dòng 1.15, cách đoạn thoáng (bảo toàn 100% OMML Cambria Math & MathType OLE).
- Tự động xếp đáp án thông minh (Smart Choice Layout) dựa trên bề rộng thực tế của công thức MathType OLE:
  + "auto": Ngắn -> 4 cột trên 1 hàng (Tab stops chuẩn), Vừa -> 2x2, Dài -> 4 dòng dọc.
  + "4col": Ép 4 phương án trên 1 hàng.
  + "2x2": Ép 2 cột x 2 hàng.
  + "4row": Luôn tách 4 dòng thẳng lề trái.
  + "keep": Giữ nguyên bố cục gốc.
- In đậm có chọn lọc Câu X:, Bài X:, PHẦN..., A. B. C. D., a) b) c) d) (bảo vệ "Chọn A/B/C/D").
- Tùy chọn đánh lại số thứ tự Câu 1:, Câu 2:... tuần tự toàn bài.
- Căn giữa hình ảnh độc lập & bảng biểu (tuyệt đối không căn giữa nhầm MathType inline).
"""

from __future__ import annotations

import copy
import re
from typing import Dict, List, Optional, Tuple

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

MARGIN_PRESETS: Dict[str, Tuple[float, float, float, float]] = {
    # (top_cm, bottom_cm, left_cm, right_cm)
    "compact": (1.5, 1.5, 2.0, 1.5),
    "nd30": (2.0, 2.0, 3.0, 2.0),
}

_OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_TAG_OMATH = f"{{{_OMML_NS}}}oMath"
_TAG_OMATH_PARA = f"{{{_OMML_NS}}}oMathPara"
_VML_NS = "urn:schemas-microsoft-com:vml"
_TAG_VSHAPE = f"{{{_VML_NS}}}shape"

_RE_QUESTION_LEAD = re.compile(
    r"^(\s*(?:Câu|Bài|Ví\s+dụ)\s+\d+(?:\s*\([^)]+\))?\s*[:\.])",
    re.IGNORECASE,
)
_RE_QUESTION_RENUM = re.compile(
    r"^(\s*Câu\s+)(\d+)((?:\s*\([^)]+\))?\s*[:\.])",
    re.IGNORECASE,
)
_RE_SECTION_LEAD = re.compile(
    r"^\s*(?:[IVXLCDM]+\.|\d+\.|[A-Z]\.)?\s*(?:PHẦN|Phần)\b"
)
_RE_CHOICE_LEAD = re.compile(r"^\s*([A-D])\.\s*")
_RE_SUBITEM_LEAD = re.compile(r"^(\s*[a-d]\)\s*)")
_RE_WIDTH_PT = re.compile(r"width\s*:\s*(\d+(?:\.\d+)?)\s*pt", re.IGNORECASE)


def _is_plain_text_run(r_elem) -> bool:
    forbidden = {
        qn("w:drawing"),
        qn("w:pict"),
        qn("w:object"),
        qn("w:fldChar"),
        qn("w:instrText"),
    }
    for ch in r_elem:
        if ch.tag in forbidden:
            return False
    return True


def _has_ole_object(r_elem) -> bool:
    return r_elem.find(qn("w:object")) is not None


def _has_figure_drawing(r_elem) -> bool:
    if _has_ole_object(r_elem):
        return False
    return (r_elem.find(qn("w:drawing")) is not None) or (r_elem.find(qn("w:pict")) is not None)


def _get_run_text(r_elem) -> str:
    return "".join(ch.text for ch in r_elem if ch.tag == qn("w:t") and ch.text)


def _set_run_text(r_elem, new_text: str):
    t_elems = [ch for ch in r_elem if ch.tag == qn("w:t")]
    if not t_elems:
        t = OxmlElement("w:t")
        r_elem.append(t)
        t_elems = [t]
    for extra in t_elems[1:]:
        r_elem.remove(extra)
    t0 = t_elems[0]
    if new_text.startswith(" ") or new_text.endswith(" ") or "  " in new_text:
        t0.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t0.text = new_text


def _set_run_bold(r_elem, bold: bool = True):
    rPr = r_elem.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        r_elem.insert(0, rPr)
    b = rPr.find(qn("w:b"))
    if bold:
        if b is None:
            b = OxmlElement("w:b")
            rPr.append(b)
        b.attrib.pop(qn("w:val"), None)
    else:
        if b is not None:
            rPr.remove(b)


def _set_run_font_tnr12(r_elem, font_name: str = "Times New Roman", font_size_pt: float = 12.0):
    """Đặt font Times New Roman 12pt màu đen cho run văn bản thường (không đụng MathType OLE / OMML)."""
    rPr = r_elem.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        r_elem.insert(0, rPr)

    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)

    half_pts = str(int(round(font_size_pt * 2)))
    for tag in ("w:sz", "w:szCs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set(qn("w:val"), half_pts)

    color = rPr.find(qn("w:color"))
    if color is None:
        color = OxmlElement("w:color")
        rPr.append(color)
    color.set(qn("w:val"), "000000")


def _clone_run_with_text(template_r, text: str):
    new_r = OxmlElement("w:r")
    rPr = template_r.find(qn("w:rPr"))
    if rPr is not None:
        new_r.append(copy.deepcopy(rPr))
    t = OxmlElement("w:t")
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    new_r.append(t)
    return new_r


def _estimate_element_width_pt(el) -> float:
    """Đo chính xác bề rộng (pt) của 1 phần tử con trong <w:p> (MathType OLE, OMML hoặc text)."""
    if el.tag == qn("w:r"):
        if _has_figure_drawing(el):
            return 9999.0
        obj = el.find(qn("w:object"))
        if obj is not None:
            dxa = obj.get(qn("w:dxaOrig"))
            if dxa and dxa.isdigit():
                return int(dxa) / 20.0
            shape = obj.find(_TAG_VSHAPE)
            if shape is not None:
                m = _RE_WIDTH_PT.search(shape.get("style", ""))
                if m:
                    return float(m.group(1))
            return 45.0
        txt = _get_run_text(el)
        if not txt:
            return 0.0
        # Ước lượng độ rộng Times New Roman 12pt (~5.5pt/ký tự thường, rộng hơn nhẹ với chữ hoa)
        w = 0.0
        for ch in txt:
            if ch in " .,;:'|il!":
                w += 3.2
            elif ch.isupper():
                w += 7.5
            else:
                w += 5.8
        return w

    if el.tag in (_TAG_OMATH, _TAG_OMATH_PARA):
        # Ước lượng độ rộng OMML dựa trên ký tự bên trong
        om_texts = [t.text for t in el.iter(f"{{{_OMML_NS}}}t") if t.text]
        joined = "".join(om_texts)
        has_frac = el.find(f".//{{{_OMML_NS}}}f") is not None
        return max(14.0, len(joined) * 6.5 + (14.0 if has_frac else 4.0))

    return 0.0


def _estimate_paragraph_width_pt(p_elem) -> float:
    total = 0.0
    for ch in p_elem:
        if ch.tag == qn("w:pPr"):
            continue
        w = _estimate_element_width_pt(ch)
        if w >= 9999.0:
            return 9999.0
        total += w
    return total


def _paragraph_plain_text(p_elem) -> str:
    return "".join(
        _get_run_text(c) for c in p_elem if c.tag == qn("w:r") and _is_plain_text_run(c)
    )


def _is_paragraph_empty(p_elem) -> bool:
    for ch in p_elem:
        if ch.tag == qn("w:pPr"):
            continue
        if ch.tag in (_TAG_OMATH, _TAG_OMATH_PARA):
            return False
        if ch.tag == qn("w:r"):
            if not _is_plain_text_run(ch):
                return False
            if _get_run_text(ch).strip():
                return False
    return True


def _strip_all_tabs_from_paragraph(p_elem):
    """Xóa sạch 100% ký tự Tab rác (<w:tab/> và '\\t') có sẵn trong file Word gốc trước khi căn cột."""
    for ch in list(p_elem):
        if ch.tag != qn("w:r"):
            continue
        # Xóa mọi thẻ <w:tab/> bên trong run
        for tab_el in list(ch.findall(qn("w:tab"))):
            ch.remove(tab_el)
        # Xóa ký tự '\t' trong <w:t>
        for t_el in ch.findall(qn("w:t")):
            if t_el.text and "\t" in t_el.text:
                t_el.text = t_el.text.replace("\t", " ")
        # Nếu run trở nên rỗng (chỉ còn mỗi w:rPr hoặc không còn gì) thì gỡ bỏ hoàn toàn
        has_payload = any(sub.tag != qn("w:rPr") for sub in ch)
        if not has_payload:
            p_elem.remove(ch)


def _lock_choice_label_nbsp(p_elem):
    """
    Khóa chặt nhãn 'A.', 'B.', 'C.', 'D.' với công thức phía sau bằng non-breaking space (\\u00A0)
    để Word tuyệt đối không bao giờ ngắt dòng tách rời nhãn 'D.' khỏi công thức MathType.
    Đồng thời đảm bảo nhãn luôn in đậm.
    """
    content = [c for c in p_elem if c.tag != qn("w:pPr")]
    for idx, ch in enumerate(content):
        if ch.tag != qn("w:r") or not _is_plain_text_run(ch):
            break
        txt = _get_run_text(ch)
        if not txt or not txt.strip():
            continue
        m = _RE_CHOICE_LEAD.match(txt)
        if not m:
            break
        letter = m.group(1)
        rest = txt[m.end():].lstrip()
        _set_run_bold(ch, True)
        if rest:
            _set_run_text(ch, f"{letter}.\u00A0")
            r_rest = _clone_run_with_text(ch, rest)
            _set_run_bold(r_rest, False)
            pos = list(p_elem).index(ch)
            p_elem.insert(pos + 1, r_rest)
        else:
            _set_run_text(ch, f"{letter}.\u00A0")
            # Xóa khoảng trắng thường ở đầu run kế tiếp (nếu là text run) để tránh ngắt dòng
            if idx + 1 < len(content):
                nxt = content[idx + 1]
                if nxt.tag == qn("w:r") and _is_plain_text_run(nxt):
                    nt = _get_run_text(nxt)
                    if nt and nt != nt.lstrip(" "):
                        _set_run_text(nxt, nt.lstrip(" "))
        break


def _clear_paragraph_indents_and_tabs(p_elem, tab_positions_cm: Optional[List[float]] = None):
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)

    # Xóa đánh số tự động ẩn (numPr) nếu có để tránh thụt lề lạ
    numPr = pPr.find(qn("w:numPr"))
    if numPr is not None:
        pPr.remove(numPr)

    # Xóa thụt lề cũ (kể cả hanging) để các phương án A. B. C. D. luôn thẳng tắp lề trái 0 cm
    ind = pPr.find(qn("w:ind"))
    if ind is not None:
        pPr.remove(ind)
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), "0")
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:hanging"), "0")
    pPr.append(ind)

    # Căn lề trái cho dòng đáp án có Tab (tránh Justify kéo giãn khoảng cách chữ)
    jc = pPr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        pPr.append(jc)
    jc.set(qn("w:val"), "left")

    # Thiết lập Tab stops chuẩn
    old_tabs = pPr.find(qn("w:tabs"))
    if old_tabs is not None:
        pPr.remove(old_tabs)
    if tab_positions_cm:
        tabs = OxmlElement("w:tabs")
        for cm_val in tab_positions_cm:
            tab = OxmlElement("w:tab")
            tab.set(qn("w:val"), "left")
            # 1 cm = 566.929 twips
            tab.set(qn("w:pos"), str(int(round(cm_val * 566.929))))
            tabs.append(tab)
        pPr.append(tabs)


def _make_tab_run():
    r = OxmlElement("w:r")
    r.append(OxmlElement("w:tab"))
    return r


def _trim_edge_spaces_in_paragraph(p_elem):
    """Bỏ khoảng trắng thừa ở đầu và cuối các run text của paragraph trước khi ghép Tab."""
    content = [c for c in p_elem if c.tag != qn("w:pPr")]
    if not content:
        return
    # Trim leading normal spaces (giữ nguyên non-breaking space sau nhãn)
    for c in content:
        if c.tag == qn("w:r") and _is_plain_text_run(c):
            t = _get_run_text(c)
            if t != t.lstrip(" \t"):
                _set_run_text(c, t.lstrip(" \t"))
            if _get_run_text(c):
                break
        else:
            break
    # Trim trailing normal spaces
    for c in reversed(content):
        if c.tag == qn("w:r") and _is_plain_text_run(c):
            t = _get_run_text(c)
            if t != t.rstrip(" \t"):
                _set_run_text(c, t.rstrip(" \t"))
            if _get_run_text(c):
                break
        else:
            break


def _merge_paragraphs_with_tabs(target_p, other_ps: list, tab_positions_cm: List[float]):
    """Gộp `other_ps` vào `target_p` cách nhau bởi `<w:tab/>`, giữ nguyên 100% MathType OLE & bold."""
    _strip_all_tabs_from_paragraph(target_p)
    _lock_choice_label_nbsp(target_p)
    _trim_edge_spaces_in_paragraph(target_p)
    _clear_paragraph_indents_and_tabs(target_p, tab_positions_cm=tab_positions_cm)

    parent = target_p.getparent()
    for op in other_ps:
        _strip_all_tabs_from_paragraph(op)
        _lock_choice_label_nbsp(op)
        _trim_edge_spaces_in_paragraph(op)
        target_p.append(_make_tab_run())
        for ch in list(op):
            if ch.tag == qn("w:pPr"):
                continue
            op.remove(ch)
            target_p.append(ch)
        if parent is not None and op.getparent() is parent:
            parent.remove(op)


def _apply_smart_choice_layout(doc, choice_layout: str, printable_width_cm: float) -> int:
    """
    Tự động gom các bộ 4 phương án A., B., C., D. liên tiếp:
    - "auto": ngắn -> 4 cột 1 hàng, vừa -> 2x2, dài -> 4 dòng thẳng lề.
    - "4col": luôn xếp 4 cột 1 hàng (trừ khi có ảnh lớn).
    - "2x2": luôn xếp 2 cột x 2 hàng.
    - "4row": giữ 4 dòng và căn thẳng lề trái đồng đều.
    - "keep": bỏ qua.
    """
    if choice_layout == "keep":
        return 0

    body = doc.element.body
    p_elems = [c for c in list(body) if c.tag == qn("w:p")]

    printable_pt = printable_width_cm * 28.3465
    # Ngưỡng an toàn rộng rãi hơn để công thức + dấu chấm cuối không bao giờ chạm mép phải gây rớt dòng
    col4_max_pt = (printable_pt / 4.0) - 16.0
    col2_max_pt = (printable_pt / 2.0) - 20.0

    tabs_4col = [
        round(printable_width_cm * 0.25, 2),
        round(printable_width_cm * 0.50, 2),
        round(printable_width_cm * 0.75, 2),
    ]
    tabs_2col = [round(printable_width_cm * 0.50, 2)]

    formatted_groups = 0
    i = 0
    n = len(p_elems)

    while i < n:
        pA = p_elems[i]
        mA = _RE_CHOICE_LEAD.match(_paragraph_plain_text(pA))
        if not mA or mA.group(1) != "A":
            i += 1
            continue

        # Tìm B, C, D ngay sau A (bỏ qua dòng trống nếu có)
        group = [pA]
        expected = ["B", "C", "D"]
        j = i + 1
        empties_between = []
        ok_group = True

        for exp_lbl in expected:
            while j < n and _is_paragraph_empty(p_elems[j]):
                empties_between.append(p_elems[j])
                j += 1
            if j >= n:
                ok_group = False
                break
            mX = _RE_CHOICE_LEAD.match(_paragraph_plain_text(p_elems[j]))
            if not mX or mX.group(1) != exp_lbl:
                ok_group = False
                break
            group.append(p_elems[j])
            j += 1

        if not ok_group or len(group) != 4:
            # Ít nhất dọn tab rác & căn thẳng lề trái cho pA
            _strip_all_tabs_from_paragraph(pA)
            _lock_choice_label_nbsp(pA)
            _clear_paragraph_indents_and_tabs(pA, tab_positions_cm=None)
            i += 1
            continue

        # Dọn sạch tab rác từ file gốc trên cả 4 phương án trước khi đo bề rộng
        for p in group:
            _strip_all_tabs_from_paragraph(p)
            _lock_choice_label_nbsp(p)

        # Kiểm tra xem có phải D. bị dính phần "Lời giải" dài phía sau không
        d_text = _paragraph_plain_text(group[3])
        d_has_solution = bool(re.search(r"(?:Lời\s+giải|Hướng\s+dẫn|Chọn\s+[A-D]\b)", d_text, re.IGNORECASE))

        # Cộng biên an toàn +14pt cho mỗi phương án (kerning nhãn in đậm + dấu chấm cuối)
        widths = [_estimate_paragraph_width_pt(p) + 14.0 for p in group]
        max_w = max(widths)

        # Xóa dòng trống nằm xen giữa A, B, C, D
        for ep in empties_between:
            if ep.getparent() is body:
                body.remove(ep)

        if max_w >= 9999.0 or d_has_solution:
            # Có hình vẽ hoặc dính lời giải -> giữ 4 dòng, chỉ căn thẳng lề
            for p in group:
                _clear_paragraph_indents_and_tabs(p, tab_positions_cm=None)
        elif choice_layout == "4col" or (choice_layout == "auto" and max_w <= col4_max_pt):
            _merge_paragraphs_with_tabs(group[0], group[1:], tab_positions_cm=tabs_4col)
            formatted_groups += 1
        elif choice_layout == "2x2" or (choice_layout == "auto" and max_w <= col2_max_pt):
            _merge_paragraphs_with_tabs(group[0], [group[1]], tab_positions_cm=tabs_2col)
            _merge_paragraphs_with_tabs(group[2], [group[3]], tab_positions_cm=tabs_2col)
            formatted_groups += 1
        else:
            for p in group:
                _clear_paragraph_indents_and_tabs(p, tab_positions_cm=None)
            formatted_groups += 1

        i = j

    return formatted_groups


def _bold_leading_pattern(p_elem, pattern: re.Pattern) -> bool:
    """In đậm đúng phần khớp đầu dòng (VD: 'Câu 1:', 'Bài 2:', 'a) ') trong run đầu tiên."""
    for ch in list(p_elem):
        if ch.tag == qn("w:pPr"):
            continue
        if ch.tag != qn("w:r") or not _is_plain_text_run(ch):
            return False
        txt = _get_run_text(ch)
        if not txt or not txt.strip():
            continue
        m = pattern.match(txt)
        if not m:
            return False
        lead = m.group(1)
        rest = txt[m.end():]
        r_lead = _clone_run_with_text(ch, lead)
        _set_run_bold(r_lead, True)
        idx = list(p_elem).index(ch)
        p_elem.insert(idx, r_lead)
        if rest:
            r_rest = _clone_run_with_text(ch, rest)
            p_elem.insert(idx + 1, r_rest)
        p_elem.remove(ch)
        return True
    return False


def _renumber_leading_question(p_elem, new_num: int) -> bool:
    for ch in list(p_elem):
        if ch.tag == qn("w:pPr"):
            continue
        if ch.tag != qn("w:r") or not _is_plain_text_run(ch):
            return False
        txt = _get_run_text(ch)
        if not txt or not txt.strip():
            continue
        m = _RE_QUESTION_RENUM.match(txt)
        if not m:
            return False
        replaced = f"{m.group(1)}{new_num}{m.group(3)}{txt[m.end():]}"
        _set_run_text(ch, replaced)
        return True
    return False


def _clean_plain_runs_punctuation(p_elem):
    """Dọn khoảng trắng thừa trước dấu câu (.,:;?!) trong các run văn bản thường."""
    for ch in p_elem:
        if ch.tag == qn("w:r") and _is_plain_text_run(ch):
            txt = _get_run_text(ch)
            if not txt:
                continue
            cleaned = re.sub(r"[ \t]{2,}", " ", txt)
            cleaned = re.sub(r" ([,\.;:\?!])", r"\1", cleaned)
            cleaned = cleaned.replace("( ", "(").replace(" )", ")")
            if cleaned != txt:
                _set_run_text(ch, cleaned)


def _is_standalone_figure_paragraph(p_elem) -> bool:
    """Trả về True nếu paragraph chỉ chứa hình vẽ (<w:drawing>/<w:pict> không phải MathType OLE)."""
    has_fig = False
    for ch in p_elem:
        if ch.tag == qn("w:pPr"):
            continue
        if ch.tag in (_TAG_OMATH, _TAG_OMATH_PARA):
            return False
        if ch.tag == qn("w:r"):
            if _has_ole_object(ch):
                return False
            if _has_figure_drawing(ch):
                has_fig = True
            elif _get_run_text(ch).strip():
                return False
    return has_fig


def _set_paragraph_spacing(p_elem, line_spacing: float = 1.15, space_before_pt: float = 0.0, space_after_pt: float = 3.0, align: Optional[str] = None):
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)

    spacing = pPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        pPr.append(spacing)
    spacing.set(qn("w:before"), str(int(round(space_before_pt * 20))))
    spacing.set(qn("w:after"), str(int(round(space_after_pt * 20))))
    spacing.set(qn("w:line"), str(int(round(line_spacing * 240))))
    spacing.set(qn("w:lineRule"), "auto")

    if align:
        jc = pPr.find(qn("w:jc"))
        if jc is None:
            jc = OxmlElement("w:jc")
            pPr.append(jc)
        jc.set(qn("w:val"), align)


def standardize_docx(
    doc,
    margin_preset: str = "compact",
    choice_layout: str = "auto",
    renumber_questions: bool = False,
    font_name: str = "Times New Roman",
    font_size_pt: float = 12.0,
    line_spacing: float = 1.15,
) -> Dict[str, int]:
    """
    Chuẩn hóa đẹp toàn bộ tài liệu Word (.docx) ngay trong RAM:
    - margin_preset: "compact" (1.5-1.5-2.0-1.5cm), "nd30" (2-2-3-2cm), hoặc "keep"
    - choice_layout: "auto" (4 cột / 2x2 / 4 dòng), "4col", "2x2", "4row", hoặc "keep"
    - renumber_questions: True -> đánh lại số thứ tự Câu 1:, Câu 2:... tuần tự
    Bảo toàn 100% MathType OLE (<w:object>) và Word Equation OMML (<m:oMath>).
    """
    from core.mathtype_builder import normalize_choices_in_docx

    # 1. Thiết lập trang in A4 & lề
    printable_width_cm = 16.0
    if margin_preset in MARGIN_PRESETS:
        top_cm, bottom_cm, left_cm, right_cm = MARGIN_PRESETS[margin_preset]
        printable_width_cm = 21.0 - left_cm - right_cm
        for sec in doc.sections:
            sec.page_width = Cm(21.0)
            sec.page_height = Cm(29.7)
            sec.top_margin = Cm(top_cm)
            sec.bottom_margin = Cm(bottom_cm)
            sec.left_margin = Cm(left_cm)
            sec.right_margin = Cm(right_cm)
    else:
        try:
            sec0 = doc.sections[0]
            w_cm = sec0.page_width.cm if sec0.page_width else 21.0
            l_cm = sec0.left_margin.cm if sec0.left_margin else 2.5
            r_cm = sec0.right_margin.cm if sec0.right_margin else 2.0
            printable_width_cm = max(12.0, w_cm - l_cm - r_cm)
        except Exception:
            printable_width_cm = 16.0

    # 2. Tách đáp án dính dòng & in đậm nhãn A. B. C. D. (context-aware)
    if choice_layout != "keep":
        normalize_choices_in_docx(doc)

    # 3. Xóa các dòng trống thừa liên tiếp trong body
    body = doc.element.body
    prev_empty = False
    for ch in list(body):
        if ch.tag != qn("w:p"):
            prev_empty = False
            continue
        if _is_paragraph_empty(ch):
            if prev_empty:
                body.remove(ch)
            prev_empty = True
        else:
            prev_empty = False

    # 4. Định dạng Font, đoạn văn, in đậm Câu/Bài/Phần/ý tự luận, dọn dấu câu & căn giữa hình
    q_counter = 0
    for p_elem in list(body):
        if p_elem.tag != qn("w:p"):
            continue

        # 4a. Nếu là dòng ảnh độc lập -> căn giữa, cách trên dưới 4pt
        if _is_standalone_figure_paragraph(p_elem):
            _set_paragraph_spacing(p_elem, line_spacing=1.0, space_before_pt=4.0, space_after_pt=4.0, align="center")
            continue

        # 4b. Dọn khoảng trắng dấu câu & chuẩn hóa font Times New Roman 12pt trên text run thường
        _clean_plain_runs_punctuation(p_elem)
        for ch in p_elem:
            if ch.tag == qn("w:r") and _is_plain_text_run(ch):
                _set_run_font_tnr12(ch, font_name=font_name, font_size_pt=font_size_pt)

        plain = _paragraph_plain_text(p_elem)

        # 4c. Đánh lại số thứ tự Câu 1:, Câu 2:... (nếu bật)
        if renumber_questions and _RE_QUESTION_RENUM.match(plain):
            q_counter += 1
            _renumber_leading_question(p_elem, q_counter)
            plain = _paragraph_plain_text(p_elem)

        # 4d. In đậm chọn lọc & thiết lập khoảng cách đoạn
        if _RE_SECTION_LEAD.match(plain):
            for ch in p_elem:
                if ch.tag == qn("w:r") and _is_plain_text_run(ch):
                    _set_run_bold(ch, True)
            _set_paragraph_spacing(p_elem, line_spacing=line_spacing, space_before_pt=10.0, space_after_pt=4.0, align="left")
        elif _RE_QUESTION_LEAD.match(plain):
            _bold_leading_pattern(p_elem, _RE_QUESTION_LEAD)
            _set_paragraph_spacing(p_elem, line_spacing=line_spacing, space_before_pt=6.0, space_after_pt=3.0, align="both")
        elif _RE_CHOICE_LEAD.match(plain):
            _set_paragraph_spacing(p_elem, line_spacing=line_spacing, space_before_pt=1.5, space_after_pt=2.5, align="left")
        elif _RE_SUBITEM_LEAD.match(plain):
            _bold_leading_pattern(p_elem, _RE_SUBITEM_LEAD)
            _set_paragraph_spacing(p_elem, line_spacing=line_spacing, space_before_pt=1.5, space_after_pt=2.5, align="both")
        else:
            _set_paragraph_spacing(p_elem, line_spacing=line_spacing, space_before_pt=0.0, space_after_pt=3.0, align="both")

    # 5. Áp dụng bố cục đáp án thông minh (4 cột / 2x2 / 4 dòng)
    groups_formatted = _apply_smart_choice_layout(doc, choice_layout=choice_layout, printable_width_cm=printable_width_cm)

    # 6. Căn giữa các bảng biểu trong tài liệu
    for tbl in doc.tables:
        try:
            tbl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        except Exception:
            pass

    return {
        "choice_groups": groups_formatted,
        "renumbered": q_counter,
    }

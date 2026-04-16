# -*- coding: utf-8 -*-
"""
docx-to-md converter
Usage: python convert.py --input <docx_path> --output <out_dir>
"""
import sys
import os
import re
import argparse

sys.stdout.reconfigure(encoding="utf-8")

from docx import Document
from lxml import etree

NS_W  = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_A  = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

img_counter = [0]
rId_to_fname = {}


def extract_image(part, rId, attachments_dir):
    if rId in rId_to_fname:
        return rId_to_fname[rId]
    rel = part.rels.get(rId)
    if rel and "image" in rel.reltype:
        img_data = rel.target_part.blob
        ct = rel.target_part.content_type
        ext = ct.split("/")[-1].lower()
        if ext == "jpeg":
            ext = "jpg"
        elif ext not in ("png", "gif", "bmp", "tiff", "tif"):
            ext = "png"
        img_counter[0] += 1
        fname = f"image_{img_counter[0]:03d}.{ext}"
        fpath = os.path.join(attachments_dir, fname)
        with open(fpath, "wb") as f:
            f.write(img_data)
        rId_to_fname[rId] = fname
        return fname
    return None


def find_images(elem, part, attachments_dir):
    """iter() 방식으로 중첩된 모든 blip을 탐색 (표 셀 포함)."""
    imgs = []
    for blip in elem.iter(f"{{{NS_A}}}blip"):
        rId = blip.get(f"{{{NS_R}}}embed")
        if rId:
            fname = extract_image(part, rId, attachments_dir)
            if fname:
                imgs.append(fname)
    return imgs


def para_to_md(para, part, attachments_dir):
    style_name = para.style.name if para.style else "Normal"

    heading_map = {
        "Heading 1": "# ", "Heading 2": "## ", "Heading 3": "### ",
        "Heading 4": "#### ", "Heading 5": "##### ", "Heading 6": "###### ",
        "Title": "# ", "Subtitle": "## ",
    }

    # 목록 여부
    numPr = para._p.find(f".//{{{NS_W}}}numPr")
    is_list = numPr is not None
    list_level = 0
    if is_list:
        ilvl = numPr.find(f"{{{NS_W}}}ilvl")
        if ilvl is not None:
            list_level = int(ilvl.get(f"{{{NS_W}}}val", 0))

    # 이미지 (iter 방식)
    imgs = find_images(para._p, part, attachments_dir)

    # 텍스트 런 수집
    text_parts = []
    for child in para._p:
        local = child.tag.split("}")[-1] if "}" in child.tag else child.tag

        if local == "r":
            rpr = child.find(f"{{{NS_W}}}rPr")
            is_bold = is_italic = False
            if rpr is not None:
                b = rpr.find(f"{{{NS_W}}}b")
                i = rpr.find(f"{{{NS_W}}}i")
                if b is not None:
                    is_bold = b.get(f"{{{NS_W}}}val", "true") not in ("false", "0")
                if i is not None:
                    is_italic = i.get(f"{{{NS_W}}}val", "true") not in ("false", "0")
            run_text = "".join(
                (t.text or "") for t in child.findall(f"{{{NS_W}}}t")
            )
            if run_text:
                if is_bold and is_italic:
                    run_text = f"***{run_text}***"
                elif is_bold:
                    run_text = f"**{run_text}**"
                elif is_italic:
                    run_text = f"*{run_text}*"
                text_parts.append(run_text)

        elif local == "hyperlink":
            rId = child.get(f"{{{NS_R}}}id")
            link_text = "".join(
                (t.text or "") for t in child.findall(f".//{{{NS_W}}}t")
            )
            if rId and rId in part.rels:
                url = part.rels[rId].target_ref
                text_parts.append(f"[{link_text}]({url})")
            else:
                text_parts.append(link_text)

    full_text = "".join(text_parts)
    result_lines = [f"![{f}](attachments/{f})" for f in imgs]

    if full_text.strip():
        if style_name in heading_map:
            result_lines.append(f"{heading_map[style_name]}{full_text}")
        elif is_list:
            result_lines.append(f"{'  ' * list_level}- {full_text}")
        else:
            result_lines.append(full_text)
    elif not imgs:
        result_lines.append("")

    return "\n".join(result_lines)


def cell_to_md(tc, part, attachments_dir):
    parts = []
    for child in tc:
        local = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if local == "p":
            # 이미지
            for blip in child.iter(f"{{{NS_A}}}blip"):
                rId = blip.get(f"{{{NS_R}}}embed")
                if rId:
                    fname = extract_image(part, rId, attachments_dir)
                    if fname:
                        parts.append(f"![{fname}](attachments/{fname})")
            # 텍스트
            text = "".join(
                (t.text or "") for t in child.findall(f".//{{{NS_W}}}t")
            ).strip()
            if text:
                parts.append(text)
    return " ".join(parts)


def table_to_md(tbl_elem, part, attachments_dir):
    rows = tbl_elem.findall(f"{{{NS_W}}}tr")
    if not rows:
        return ""

    def get_unique_cells(row_elem):
        seen, cells = set(), []
        for tc in row_elem.findall(f"{{{NS_W}}}tc"):
            if id(tc) not in seen:
                seen.add(id(tc))
                cells.append(tc)
        return cells

    def escape(s):
        return s.replace("|", "\\|")

    header_cells = get_unique_cells(rows[0])
    headers = [escape(cell_to_md(tc, part, attachments_dir)) for tc in header_cells]
    lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join(["---"] * len(headers)) + " |",
    ]
    for row in rows[1:]:
        cells = [escape(cell_to_md(tc, part, attachments_dir)) for tc in get_unique_cells(row)]
        lines.append("| " + " | ".join(cells) + " |")
    return "\n".join(lines)


def postprocess(text):
    """
    후처리:
    1. 닫는 ** 바로 뒤 한글 → 공백 삽입
    2. 단독 대괄호 [텍스트] → 〔텍스트〕  (MD 링크/이미지 제외)
    """
    # ① 볼드 공백: **...** 뒤에 한글/알파벳이 바로 붙는 경우
    text = re.sub(r'\*\*([가-힣a-zA-Z])', r'** \1', text)

    # ② 대괄호: ![ 나 ]( 가 아닌 순수 [텍스트] 패턴
    # MD 이미지/링크는 ![...](...)  또는 [...](...)  형태 → 제외
    def replace_bracket(m):
        before = text[max(0, m.start()-1):m.start()]
        after = text[m.end():m.end()+1]
        # 앞에 ! 있거나, 닫는 ] 뒤에 ( 있으면 MD 링크 → 건드리지 않음
        if before == "!" or after == "(":
            return m.group(0)
        return "〔" + m.group(1) + "〕"

    text = re.sub(r'\[([^\]\[]+)\]', replace_bracket, text)
    return text


def convert(docx_path, out_dir):
    attachments_dir = os.path.join(out_dir, "attachments")
    os.makedirs(attachments_dir, exist_ok=True)

    doc = Document(docx_path)
    part = doc.part
    body = doc.element.body

    # table 요소 → table 객체 매핑
    table_by_elem = {id(t._tbl): t for t in doc.tables}
    para_by_elem = {id(p._p): p for p in doc.paragraphs}

    md_blocks = []

    for child in body:
        local = child.tag.split("}")[-1] if "}" in child.tag else child.tag

        if local == "p":
            para = para_by_elem.get(id(child))
            if para is None:
                from docx.text.paragraph import Paragraph
                para = Paragraph(child, doc)
            md_blocks.append(para_to_md(para, part, attachments_dir))

        elif local == "tbl":
            table = table_by_elem.get(id(child))
            if table is None:
                for t in doc.tables:
                    if t._tbl is child:
                        table = t
                        break
            if table:
                md_blocks.append(table_to_md(child, part, attachments_dir))
                md_blocks.append("")

    md_content = "\n\n".join(md_blocks)
    md_content = re.sub(r"\n{4,}", "\n\n\n", md_content)
    md_content = postprocess(md_content)

    # 출력 파일명 결정
    base_name = os.path.splitext(os.path.basename(docx_path))[0]
    out_path = os.path.join(out_dir, f"{base_name}.md")

    with open(out_path, "w", encoding="utf-8") as f:
        f.write(md_content)

    return out_path, img_counter[0]


def main():
    parser = argparse.ArgumentParser(description="Convert .docx to Markdown")
    parser.add_argument("--input", required=True, help="Path to .docx file")
    parser.add_argument("--output", required=True, help="Output directory")
    args = parser.parse_args()

    print(f"변환 시작: {args.input}")
    out_path, n_imgs = convert(args.input, args.output)
    print(f"완료!")
    print(f"추출된 이미지: {n_imgs}개")
    print(f"MD 파일: {out_path}")
    print(f"이미지 폴더: {os.path.join(args.output, 'attachments')}")


if __name__ == "__main__":
    main()

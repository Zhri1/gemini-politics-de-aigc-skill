#!/usr/bin/env python3
"""Reorder inline citations [n] and 参考文献 entries in GB/T 7714 sequential appearance order.
Supports both Markdown (.md) and Word (.docx) while preserving native OOXML namespaces.
"""

import argparse
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def renumber_markdown(md_path: Path) -> None:
    raw = md_path.read_text(encoding="utf-8")
    parts = re.split(r"^(##\s*参考文献\s*)$", raw, maxsplit=1, flags=re.MULTILINE)
    if len(parts) < 3:
        raise ValueError("未找到 '## 参考文献' 标题，无法自动重排。")

    body, ref_heading, refs_block = parts[0], parts[1], parts[2]
    old_refs = {}
    trailing_lines = []
    for line in refs_block.splitlines():
        s = line.strip()
        if not s:
            continue
        m = re.match(r"^\[(\d+)\]\s*(.+)$", s)
        if m:
            old_refs[int(m.group(1))] = m.group(2)
        else:
            trailing_lines.append(line)

    appearance_order = []
    for m in re.finditer(r"\[(\d+(?:,\s*\d+)*)\]", body):
        for tok in re.split(r",\s*", m.group(1)):
            old_num = int(tok)
            if old_num not in old_refs:
                raise ValueError(f"正文引用了 [{old_num}]，但参考文献列表中不存在该编号。")
            if old_num not in appearance_order:
                appearance_order.append(old_num)

    # Drop uncited references or keep? Keep uncited at end with warning so nothing is lost accidentally
    uncited = [num for num in sorted(old_refs) if num not in appearance_order]
    full_order = appearance_order + uncited
    mapping = {old_num: idx + 1 for idx, old_num in enumerate(full_order)}

    def replace_cite(match: re.Match) -> str:
        old_nums = [int(x) for x in re.split(r",\s*", match.group(1))]
        new_nums = sorted(mapping[n] for n in old_nums)
        return "[" + ",".join(str(n) for n in new_nums) + "]"

    new_body = re.sub(r"\[(\d+(?:,\s*\d+)*)\]", replace_cite, body)
    new_ref_lines = [f"[{mapping[old_num]}] {old_refs[old_num]}" for old_num in full_order]

    out = new_body.rstrip() + f"\n\n{ref_heading.strip()}\n\n" + "\n".join(new_ref_lines)
    if trailing_lines:
        out += "\n" + "\n".join(trailing_lines)
    out += "\n"

    md_path.write_text(out, encoding="utf-8")
    print(f"已完成 Markdown 顺序编码重排，共 {len(new_ref_lines)} 条文献：{mapping}")
    if uncited:
        print(f"提示：原编号 {uncited} 未在正文引用，已顺移至末尾，请确认是否删除。")


def renumber_docx(docx_path: Path) -> None:
    ns = {"w": W_NS}
    with zipfile.ZipFile(docx_path, "r") as zf:
        all_items = [(item.filename, zf.read(item.filename)) for item in zf.infolist()]

    orig_xml_str = dict(all_items)["word/document.xml"].decode("utf-8")
    m_open = re.match(r"^(<\?xml[^>]*\?>\s*<w:document\b[^>]*>)", orig_xml_str)
    if not m_open:
        raise ValueError("无法解析 DOCX 根标签 <w:document>")
    orig_doc_header = m_open.group(1)

    for pfx, uri in re.findall(r'xmlns:([A-Za-z0-9_]+)="([^"]+)"', orig_doc_header):
        ET.register_namespace(pfx, uri)

    root = ET.fromstring(orig_xml_str.encode("utf-8"))
    body = root.find("w:body", ns)

    def para_text(p):
        return "".join(t.text or "" for t in p.findall(".//w:t", ns))

    in_refs = False
    appearance_order = []
    body_cite_t_nodes = []
    ref_paras = {}

    for el in list(body):
        if el.tag != f"{{{W_NS}}}p":
            continue
        ptxt = para_text(el).strip()
        if ptxt == "参考文献":
            in_refs = True
            continue
        if not in_refs:
            for r in el.findall("w:r", ns):
                va = r.find(".//w:vertAlign", ns)
                is_sup = va is not None and va.attrib.get(f"{{{W_NS}}}val") == "superscript"
                if is_sup:
                    t_els = r.findall("w:t", ns)
                    if len(t_els) == 1 and re.match(r"^\[\d+(?:,\s*\d+)*\]$", (t_els[0].text or "").strip()):
                        raw_tok = t_els[0].text.strip()[1:-1]
                        nums = [int(x) for x in re.split(r",\s*", raw_tok)]
                        for n in nums:
                            if n not in appearance_order:
                                appearance_order.append(n)
                        body_cite_t_nodes.append((t_els[0], nums))
        else:
            m_ref = re.match(r"^\[(\d+)\]", ptxt)
            if m_ref:
                ref_paras[int(m_ref.group(1))] = el

    uncited = [num for num in sorted(ref_paras) if num not in appearance_order]
    full_order = appearance_order + uncited
    mapping = {old_num: idx + 1 for idx, old_num in enumerate(full_order)}

    # Update inline superscript numbers
    for t_el, old_nums in body_cite_t_nodes:
        new_nums = sorted(mapping[n] for n in old_nums)
        t_el.text = "[" + ",".join(str(n) for n in new_nums) + "]"

    # Reorder reference paragraphs and update [n] prefix run
    if ref_paras:
        body_children = list(body)
        first_pos = min(body_children.index(p) for p in ref_paras.values())
        for p in ref_paras.values():
            body.remove(p)
        for offset, old_num in enumerate(full_order):
            p = ref_paras[old_num]
            first_t = p.find(".//w:t", ns)
            if first_t is not None and re.match(r"^\[\d+\]", first_t.text or ""):
                first_t.text = re.sub(r"^\[\d+\]", f"[{mapping[old_num]}]", first_t.text, count=1)
            body.insert(first_pos + offset, p)

    ser_str = ET.tostring(root, encoding="unicode")
    ser_after_open = re.sub(r"^<w:document\b[^>]*>", "", ser_str, count=1)
    final_xml_bytes = (orig_doc_header + ser_after_open).encode("utf-8")
    ET.fromstring(final_xml_bytes)

    with zipfile.ZipFile(docx_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for fname, data in all_items:
            zout.writestr(fname, final_xml_bytes if fname == "word/document.xml" else data)

    print(f"已完成 DOCX 顺序编码重排，共 {len(full_order)} 条文献：{mapping}")
    if uncited:
        print(f"提示：原编号 {uncited} 未在正文引用，已顺移至末尾，请确认是否删除。")


def main():
    parser = argparse.ArgumentParser(description="Renumber .md or .docx citations in GB/T 7714 order.")
    parser.add_argument("path", type=Path, help="Path to .md or .docx file")
    args = parser.parse_args()
    if args.path.suffix.lower() == ".docx":
        renumber_docx(args.path)
    else:
        renumber_markdown(args.path)


if __name__ == "__main__":
    main()

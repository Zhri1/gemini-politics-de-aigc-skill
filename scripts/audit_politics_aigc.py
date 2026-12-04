#!/usr/bin/env python3
"""Audit Chinese university politics/ideological papers (.md or .docx) for AIGC fingerprints,
off-register 'weird' rewrites, citation misalignments, and Word OOXML integrity.
"""

import argparse
import json
import re
import statistics
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from pathlib import Path

BANNED_AI_WORDS = [
    "维度", "蝶变", "良性互动", "典型切口", "全方位", "多维度", "赋能", "抓手",
    "闭环", "底层逻辑", "颗粒度", "绘就", "新图景", "新篇章", "可感可及",
    "深刻印证", "生动诠释", "生动写照", "有机统一", "强大执行力", "支撑作用",
    "坚实基础", "有力保障", "广阔的应用前景", "长足进展", "日益受到广泛关注",
    "经验启示", "有益参考",
]

BUREAUCRATIC_CLICHES = [
    "刮骨疗毒", "痛定思痛", "知耻后勇", "背水一战", "沉疴痼疾", "动真格",
    "硬约束", "治理惰性", "清账", "关口", "留一扇正门", "堵死后门",
    "后半篇文章", "民生账", "经济账", "当家产业", "就业底盘", "透支殆尽",
    "屡治屡败", "雪上加霜", "背街小巷", "灯火通明",
]

TRANSITION_CLICHES = [
    "综上所述", "总而言之", "由此可见", "不难看出", "值得注意的是",
    "需要指出的是", "值得一提的是", "在一定程度上", "从某种意义上来说",
]

OFF_REGISTER_SLANG_OR_BAD_GRAMMAR = [
    (r"通过[^。！？\n]{2,35}使(?:我|我们)", "机翻残缺病句【通过……使我……】"),
    (r"老铁|绝绝子|大无语|拉胯|诚不欺我|咱就是说|喝西北风|太牛了", "低幼网络俚语（破坏学术得体度）"),
]

DIALECTICAL_PATTERNS = [
    (r"不是[^。！？\n]{1,35}而是", "不是……而是……"),
    (r"并非[^。！？\n]{1,35}而是", "并非……而是……"),
    (r"绝非[^。！？\n]{1,35}而是", "绝非……而是……"),
    (r"光有[^。！？\n]{1,25}还不够", "光有……还不够"),
    (r"并不代表|并不意味着", "并不代表/并不意味着"),
    (r"不止于[^。！？\n]{1,25}更", "不止于……更……"),
]

TEMPLATE_OPEN_CLOSE = [
    (r"本文(?:结合|围绕|基于|从)[^。！？\n]{2,50}(?:剖析|探讨|展开|分析)", "摘要/引言报幕套话"),
    (r"研究表明[，,：:]", "摘要‘研究表明’套壳"),
    (r"站在[^。！？\n]{2,30}新起点", "结语‘站在……新起点’套话"),
    (r"唯有[^。！？\n]{2,40}方能", "结语‘唯有……方能……’套话"),
    (r"切实将[^。！？\n]{2,30}转化为", "段尾‘切实将……转化为……’拔高盖章句"),
    (r"一个值得思考的问题是|究竟是如何[^。！？\n]{1,15}的呢", "自问自答转场设问套话"),
]

LOCAL_MICRO_KEYWORDS = [
    "邻居", "街坊", "老板", "厂家", "加工厂", "小作坊", "档口", "铺面", "散步", "垃圾袋", "洗碗水", "电商品牌", "发货仓库",
]


def check_docx_ooxml_health(docx_path: Path) -> list[str]:
    """Check Word OOXML header namespaces and paraId uniqueness to prevent Word repair popups."""
    errors = []
    with zipfile.ZipFile(docx_path, "r") as zf:
        bad_crc = zf.testzip()
        if bad_crc:
            errors.append(f"ZIP 压缩条目损坏: {bad_crc}")
        xml_str = zf.read("word/document.xml").decode("utf-8")

    m = re.match(r"^<\?xml[^>]*\?>\s*(<w:document\b[^>]*>)", xml_str)
    if m:
        root_tag = m.group(1)
        declared = set(re.findall(r'xmlns:([A-Za-z0-9_]+)="', root_tag))
        ign = re.search(r'mc:Ignorable="([^"]+)"', root_tag)
        if ign:
            missing = [p for p in ign.group(1).split() if p not in declared]
            if missing:
                errors.append(f"DOCX 根标签缺少 mc:Ignorable 声明的命名空间前缀 {missing}（会导致 Word 弹出无法读取告警）")

    root = ET.fromstring(xml_str.encode("utf-8"))
    pids = [
        el.attrib.get("{http://schemas.microsoft.com/office/word/2010/wordml}paraId")
        for el in root.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p")
    ]
    pids = [x for x in pids if x]
    dups = {k: v for k, v in Counter(pids).items() if v > 1}
    if dups:
        errors.append(f"DOCX 存在重复的 w14:paraId {dups}（克隆段落时须分配新唯一 ID）")
    return errors


def load_document(path: Path) -> tuple[str, list[str]]:
    ooxml_issues = []
    if path.suffix.lower() == ".docx":
        ooxml_issues = check_docx_ooxml_health(path)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        with zipfile.ZipFile(path, "r") as zf:
            root = ET.fromstring(zf.read("word/document.xml"))
        body_el = root.find("w:body", ns)
        out_lines = []
        for child in body_el:
            if child.tag != f"{{{ns['w']}}}p":
                continue
            txt = "".join(t.text or "" for t in child.findall(".//w:t", ns)).strip()
            if not txt:
                continue
            if txt == "参考文献":
                out_lines.append("## 参考文献")
            elif re.match(r"^(?:[一二三四五六七八九十]+、|（[一二三四五六七八九十]+）|\([一二三四五六七八九十]+\))", txt) and len(txt) <= 42:
                prefix = "### " if txt.startswith(("（", "(")) else "## "
                out_lines.append(prefix + txt)
            elif txt.startswith(("关键词：", "关键词:")):
                out_lines.append("**关键词**：" + re.split(r"[：:]", txt, maxsplit=1)[-1])
            elif len(txt) < 42 and "。" not in txt and not txt.startswith(("摘要：", "摘要:")):
                out_lines.append("# " + txt)
            else:
                out_lines.append(txt)
        return "\n\n".join(out_lines), ooxml_issues
    return path.read_text(encoding="utf-8"), ooxml_issues


def audit_paper(path: Path) -> dict:
    raw, ooxml_issues = load_document(path)
    parts = re.split(r"^##\s*参考文献\s*$", raw, maxsplit=1, flags=re.MULTILINE)
    body = parts[0]
    refs_block = parts[1] if len(parts) > 1 else ""

    issues_high = list(ooxml_issues)
    issues_warn = []

    # 1. Heading symmetry, standalone Intro/Conclusion, H1->H2 filler, and "A 与 B" checks
    h1_list = []
    sub_counts = []
    cur_subs = None
    all_headings = []
    non_empty_lines = [l.strip() for l in body.splitlines() if l.strip()]
    for idx_l, s in enumerate(non_empty_lines):
        if s.startswith("## "):
            all_headings.append(s)
            h1_list.append(s)
            if cur_subs is not None:
                sub_counts.append(cur_subs)
            cur_subs = 0
            # Check if there is a short filler paragraph sandwiched right between H1 and first H2
            if idx_l + 2 < len(non_empty_lines):
                mid = non_empty_lines[idx_l + 1]
                nxt = non_empty_lines[idx_l + 2]
                if not mid.startswith("#") and nxt.startswith("### ") and len(mid) < 110:
                    issues_warn.append(f"一级标题与（一）之间疑似存在空泛过渡报幕短段（建议删去直接进小节）: {mid[:45]}...")
        elif s.startswith("### "):
            all_headings.append(s)
            if cur_subs is not None:
                cur_subs += 1
    if cur_subs is not None:
        sub_counts.append(cur_subs)

    for h in h1_list:
        if re.search(r"引言|绪论|结语|结论", h):
            issues_warn.append(f"存在模板化独立首尾标题（建议思政课程论文直接自然起笔收束）: {h}")

    nonzero_subs = [c for c in sub_counts if c > 0]
    if len(nonzero_subs) >= 3 and len(set(nonzero_subs)) == 1:
        issues_warn.append(f"多章二级小标题数量完全对称 {sub_counts}，建议打破机械等分结构（如 3 节 vs 4 节或部分章不设小节）")

    coord_headings = [h for h in all_headings if re.search(r"[与和及]", h)]
    if len(coord_headings) >= 2:
        issues_high.append(f"标题并列同构（含‘与/和/及’共 {len(coord_headings)} 处）: {coord_headings}")
    elif len(coord_headings) == 1:
        issues_warn.append(f"标题含并列连词（1 处）: {coord_headings[0]}")

    comma_policy_headings = [
        h for h in all_headings
        if re.match(r"^#{2,4}\s*(?:[（(][一二三四五六七八九十]+[)）]|[一二三四五六七八九十]+、)?[^，,]{4}[，,]", h)
    ]
    if len(comma_policy_headings) >= 2:
        issues_high.append(f"四字动宾公文对仗小标题（{len(comma_policy_headings)} 处）: {comma_policy_headings}")

    # 2. Extract prose paragraphs & check abstract compression
    lines = [l.strip() for l in body.splitlines() if l.strip()]
    prose_paras = [
        l for l in lines
        if not l.startswith("#")
        and not l.startswith("**学生姓名**")
        and not l.startswith("**关键词**")
    ]

    for p in prose_paras:
        if p.startswith(("摘要：", "摘要:")):
            abs_content = re.split(r"[：:]", p, maxsplit=1)[-1]
            abs_sents = [s.strip() for s in re.split(r"[。！？]+", abs_content) if s.strip()]
            long_abs = [len(s) for s in abs_sents if len(s) > 85]
            if long_abs:
                issues_high.append(f"摘要存在高压缩超长复合句（单句长度 {long_abs} > 85 字），极易触发知网/维普标红，请拆短并适度概括")
            if len(abs_sents) < 4:
                issues_warn.append(f"摘要句数偏少（仅 {len(abs_sents)} 句），建议拆分为 5～6 个平实短句")

    # 3. Paragraph length uniformity check
    para_lengths = [len(p) for p in prose_paras]
    han_count = len(re.findall(r"[\u4e00-\u9fff]", "\n".join(prose_paras)))
    cv = (statistics.pstdev(para_lengths) / statistics.mean(para_lengths)) if len(para_lengths) >= 4 else 1.0
    if len(para_lengths) >= 6 and cv < 0.22:
        issues_high.append(f"段落长度过于均匀（变异系数 CV={cv:.3f} < 0.22），存在机械网格风险")
    elif len(para_lengths) >= 6 and cv < 0.28:
        issues_warn.append(f"段落长度落差偏小（CV={cv:.3f} < 0.28），建议增设 70～130 字短段拉开节奏")

    # 4. Dialectical flip, template sentences & off-register guardrails
    for pat, label in DIALECTICAL_PATTERNS:
        found = re.findall(pat, body)
        if found:
            issues_high.append(f"检测到辩证反转句【{label}】({len(found)} 处): {found[:3]}")

    for pat, label in TEMPLATE_OPEN_CLOSE:
        found = re.findall(pat, body)
        if found:
            issues_high.append(f"检测到首尾模板句【{label}】({len(found)} 处): {found[:3]}")

    for pat, label in OFF_REGISTER_SLANG_OR_BAD_GRAMMAR:
        found = re.findall(pat, body)
        if found:
            issues_high.append(f"检测到失当语体/病句【{label}】: {found[:3]}")

    # 5. Lexical blacklist checks
    ai_hits = {w: body.count(w) for w in BANNED_AI_WORDS if body.count(w) > 0}
    if ai_hits:
        issues_high.append(f"命中高频 AI 套话词: {ai_hits}")

    bur_hits = {w: body.count(w) for w in BUREAUCRATIC_CLICHES if body.count(w) > 0}
    if bur_hits:
        issues_high.append(f"命中官媒评论员/公文熟词: {bur_hits}")

    trans_hits = {w: body.count(w) for w in TRANSITION_CLICHES if body.count(w) > 0}
    if sum(trans_hits.values()) >= 2:
        issues_high.append(f"模板过渡词密集: {trans_hits}")
    elif trans_hits:
        issues_warn.append(f"含少量模板过渡词: {trans_hits}")

    # 6. Punctuation checks
    prose_text = "\n".join(prose_paras)
    semicolons = prose_text.count("；")
    em_dashes = prose_text.count("——")
    questions = prose_text.count("？")
    exclamations = prose_text.count("！")
    if semicolons >= 2:
        issues_high.append(f"正文分号过多（{semicolons} 处），易形成复合排比指纹")
    elif semicolons == 1:
        issues_warn.append("正文存在 1 处分号，建议改为句号或逗号")
    if em_dashes > 0:
        issues_warn.append(f"正文存在破折号‘——’（{em_dashes} 处），建议改为普通标点")
    if questions > 0:
        issues_warn.append(f"正文存在问号‘？’（{questions} 处），注意排查自问自答设问句")
    if exclamations > 0:
        issues_warn.append(f"正文存在感叹号‘！’（{exclamations} 处），课程论文建议改用平实句号以防情绪喊口号")

    # 7. Citation order, frequency, timeline & theory-vs-local alignment checks
    seen_order = []
    cite_counts = Counter()
    for m in re.finditer(r"\[(\d+(?:,\s*\d+)*)\]", body):
        for token in re.split(r",\s*", m.group(1)):
            num = int(token)
            cite_counts[num] += 1
            if num not in seen_order:
                seen_order.append(num)

    if seen_order and seen_order != list(range(1, max(seen_order) + 1)):
        issues_high.append(f"参考文献未按国标顺序编码制首次递增出现: 实际顺序 {seen_order}")

    over_cited = {k: v for k, v in cite_counts.items() if v >= 6}
    if over_cited:
        issues_high.append(f"单篇文献重复引用过密（>=6 次）: {over_cited}")

    ref_years = {}
    pure_theory_refs = set()
    all_ref_indices = set()
    for line in refs_block.splitlines():
        m = re.match(r"^\[(\d+)\]\s*(.+)$", line.strip())
        if m:
            idx = int(m.group(1))
            all_ref_indices.add(idx)
            ref_str = m.group(2)
            if "[EB/OL]" in ref_str and "http" not in ref_str.lower():
                issues_high.append(f"参考文献 [{idx}] 标注 [EB/OL] 但缺少 URL，请补网址或改标 [Z]")
            yrs = [int(y) for y in re.findall(r"\b(19\d{2}|20\d{2})\b", ref_str)]
            if yrs:
                ref_years[idx] = max(yrs)
            if any(k in ref_str for k in ["求是", "中央文献出版社", "高等教育出版社", "代表大会上的报告", "习近平."]):
                pure_theory_refs.add(idx)

    uncited = sorted(all_ref_indices - set(cite_counts.keys()))
    if uncited:
        issues_high.append(f"文末存在未在正文引用的悬空参考文献: {uncited}")

    # Check final sentence of paper for unnecessary trailing citation
    if prose_paras:
        last_para_sents = [s.strip() for s in re.split(r"[。！？]+", prose_paras[-1]) if s.strip()]
        if last_para_sents and re.search(r"\[\d+(?:,\s*\d+)*\]$", last_para_sents[-1]):
            issues_warn.append(f"全文最后一句个人感悟末尾挂有角标，建议删去角标更自然: {last_para_sents[-1]}")

    # Check sentence-level year anachronisms & pure theory citation misplacement on local micro-facts
    for sent in re.split(r"[。！？\n]", body):
        has_quote = ("“" in sent or "\"" in sent)
        for subclause in re.split(r"[，,；;]", sent):
            cite_matches = re.findall(r"\[(\d+(?:,\s*\d+)*)\]", subclause)
            if not cite_matches:
                continue
            cnums = [int(tok) for cm in cite_matches for tok in re.split(r",\s*", cm)]

            # Timeline check
            years_in_sub = [int(y) for y in re.findall(r"(20\d{2})\s*年", subclause)]
            if years_in_sub and not re.search(r"(?:到|力争|锚定|面向)\s*20\d{2}\s*年", subclause):
                max_event_yr = max(years_in_sub)
                for rno in cnums:
                    if rno in ref_years and ref_years[rno] < max_event_yr:
                        issues_high.append(
                            f"引用年份穿帮：分句提及 {max_event_yr} 年，但文献 [{rno}] 发表年份为 {ref_years[rno]} 年 -> {subclause.strip()}"
                        )

            # Theory citation hung on local micro-scene without direct quote
            if not has_quote and any(kw in subclause for kw in LOCAL_MICRO_KEYWORDS):
                misplaced = [rno for rno in cnums if rno in pure_theory_refs]
                if misplaced:
                    issues_warn.append(
                        f"理论文献角标 {misplaced} 疑似挂在地方微观生活事实句尾（任课教师易看出错配）: {subclause.strip()}"
                    )

    return {
        "file": str(path),
        "status": "PASS" if not issues_high else "FAIL",
        "prose_han_count": han_count,
        "paragraph_count": len(prose_paras),
        "section_subheadings": sub_counts,
        "paragraph_length_cv": round(cv, 3),
        "paragraph_lengths": para_lengths,
        "citation_counts": dict(sorted(cite_counts.items())),
        "high_issues": issues_high,
        "warnings": issues_warn,
    }


def main():
    parser = argparse.ArgumentParser(description="Audit Chinese politics/ideological papers for AIGC & alignment issues.")
    parser.add_argument("path", type=Path, help="Path to .md or .docx file")
    parser.add_argument("--json", action="store_true", help="Output JSON")
    args = parser.parse_args()

    report = audit_paper(args.path)
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(f"=== 政治论文 AIGC 与规范审计: {report['status']} ({report['file']}) ===")
        print(
            f"正文+摘要汉字数: {report['prose_han_count']} | 段落数: {report['paragraph_count']} "
            f"| 各章小节分布: {report['section_subheadings']} | 段落 CV: {report['paragraph_length_cv']}"
        )
        print(f"各段长度: {report['paragraph_lengths']}")
        print(f"文献引用频次: {report['citation_counts']}")
        if report["high_issues"]:
            print("\n[HIGH 必改项]")
            for item in report["high_issues"]:
                print(f"  - {item}")
        if report["warnings"]:
            print("\n[WARN 建议关注]")
            for item in report["warnings"]:
                print(f"  - {item}")
        if not report["high_issues"] and not report["warnings"]:
            print("\n完美通过：未检测到高危 AIGC 指纹、语体失当或角标错配。")

    sys.exit(0 if report["status"] == "PASS" else 1)


if __name__ == "__main__":
    main()

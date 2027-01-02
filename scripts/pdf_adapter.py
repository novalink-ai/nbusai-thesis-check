# -*- coding: utf-8 -*-
"""PDF 输入适配层：把文本型 PDF 解析为 check_thesis.py 可用的 blocks 结构。

依赖 pdftotext / pdfinfo / pdffonts（poppler-utils），仅用于 PDF 输入模式。
PDF 无法提供 Word 的段落样式与精确边距，相关项目由 check_thesis.py 列入人工复核。
"""
import re
import shutil
import subprocess
from collections import Counter, defaultdict
from pathlib import Path

HEAD_PAT = re.compile(r"^(?:宁波大学.{0,20}本科毕业设计（论文）|本科毕业设计（论文）)")
TOC_LINE = re.compile(r"\.{3,}\s*([IVX]+|\d+)\s*$")
PAGE_NUM = re.compile(r"^\s*(?:[IVXLC]+|\d+)\s*$")
HEADING = re.compile(r"^(?:\d+(?:\.\d+){0,3}\s+\S|摘\s*要$|Abstract$|目\s*录$|参考文献$|致\s*谢$|附录\s*[A-Z])", re.I)
CAPTION = re.compile(r"^(?:图|表)\s*\d+\s*[-－—]\s*\d+(?!\s*(?:所示|所示[，。：、]|的))")
REF_ENTRY = re.compile(r"^\[\d+\]\s*\S")
KEYWORDS = re.compile(r"^(?:关\s*键\s*词|关键字|Key\s*words)", re.I)


def _run(cmd):
    p = subprocess.run(cmd, capture_output=True)
    return p.stdout.decode("utf-8", errors="replace")


def pdf_meta(pdf_path):
    """返回 pdfinfo 与 pdffonts 解析结果。"""
    meta = {"pages": 0, "w_pt": 0.0, "h_pt": 0.0, "fonts": []}
    if shutil.which("pdfinfo"):
        txt = _run(["pdfinfo", str(pdf_path)])
        m = re.search(r"Pages:\s*(\d+)", txt)
        if m:
            meta["pages"] = int(m.group(1))
        m = re.search(r"Page size:\s*([\d.]+)\s+x\s*([\d.]+)\s+pts", txt)
        if m:
            meta["w_pt"], meta["h_pt"] = float(m.group(1)), float(m.group(2))
    if shutil.which("pdffonts"):
        txt = _run(["pdffonts", str(pdf_path)])
        for line in txt.splitlines()[2:]:
            cols = line.split()
            if len(cols) >= 2:
                meta["fonts"].append(cols[0])
    return meta


def _split_cols(line):
    """按 2 个及以上空格切分列，返回 (列文本, 起始列位置)。"""
    parts = []
    pos = 0
    for m in re.finditer(r" {2,}", line):
        parts.append((line[pos:m.start()].strip(), pos))
        pos = m.end()
    tail = line[pos:].strip()
    if tail:
        parts.append((tail, pos))
    return [p for p in parts if p[0]]


def _is_table_run(lines):
    """判断连续行是否构成表格：每行 ≥2 列且列起始位置在相邻行中基本对齐。"""
    if len(lines) < 3:
        return False
    cols = [_split_cols(ln) for ln in lines]
    if not all(len(c) >= 2 for c in cols):
        return False
    # 检查首列起始位置一致与列数一致
    starts = [c[0][1] for c in cols]
    if max(starts) - min(starts) > 3:
        return False
    lens = {len(c) for c in cols}
    if len(lens) > 2:
        return False
    return True


def parse_pdf(pdf_path):
    """返回 (blocks, page_labels, pdf_meta)。

    blocks 中每个块含 kind/idx/text/ppr/runs/drawings/omml/page；表格块额外含 rows。
    page_labels 为 {pdf页码(1-based): 印刷页码字符串}。
    """
    exe = shutil.which("pdftotext")
    if not exe:
        raise RuntimeError("未找到 pdftotext，无法核查 PDF 输入")
    raw = _run([exe, "-layout", str(pdf_path), "-"])
    pages = raw.split("\f")
    if pages and not pages[-1].strip():
        pages.pop()
    meta = pdf_meta(pdf_path)
    meta["pages"] = len(pages)

    # 1) 统计重复页眉（出现在 ≥3 页顶部 3 行内的相同文本）
    top_counter = Counter()
    for pg in pages:
        top = [ln.strip() for ln in pg.splitlines() if ln.strip()][:3]
        for ln in top:
            top_counter[ln] += 1
    headers = {t for t, n in top_counter.items() if n >= 3 and len(t) < 80}

    # 2) 逐页清洗行，记录印刷页码
    page_lines = []
    page_labels = {}
    for pno, pg in enumerate(pages, 1):
        lines = pg.splitlines()
        nonempty = [ln.strip() for ln in lines if ln.strip()]
        tail = set(nonempty[-2:])  # 页脚页码通常位于最后 1～2 个非空行
        keep = []
        for ln in lines:
            s = ln.strip()
            if not s:
                continue
            if s in headers or HEAD_PAT.match(s):
                continue
            if PAGE_NUM.match(s) and s in tail:
                page_labels[pno] = s
                continue
            keep.append(ln.rstrip())
        page_lines.append((pno, keep))

    # 3) 合并为段落 / 表格块
    blocks = []
    idx = 0

    def push(kind, text, pno, rows=None):
        nonlocal idx
        idx += 1
        b = {
            "kind": kind, "idx": idx, "text": text, "ppr": {}, "runs": [],
            "drawings": 0, "omml": 0, "page": pno,
        }
        if rows is not None:
            b["rows"] = rows
        blocks.append(b)

    in_refs = False
    for pno, lines in page_lines:
        i = 0
        while i < len(lines):
            ln = lines[i]
            s = ln.strip()
            if re.match(r"^参考文献$", s):
                in_refs = True
            elif re.match(r"^致\s*谢$|^附录\s*[A-Z]", s):
                in_refs = False
            # 参考文献续行：拼接到上一条编号条目
            if (in_refs and not REF_ENTRY.match(s) and not HEADING.match(s)
                    and blocks and blocks[-1]["kind"] == "p"):
                blocks[-1]["text"] += " " + s
                i += 1
                continue
            # 表格块
            if _is_table_run(lines[i:i + 4]):
                j = i
                while j < len(lines) and _split_cols(lines[j]) and (
                    j == i or len(_split_cols(lines[j])) >= 2
                ):
                    j += 1
                rows = [[c[0] for c in _split_cols(lines[k])] for k in range(i, j)]
                push("tbl", " ".join(" ".join(r) for r in rows), pno, rows)
                i = j
                continue
            # 独立成段的行
            if (TOC_LINE.search(s) or HEADING.match(s) or CAPTION.match(s)
                    or REF_ENTRY.match(s) or KEYWORDS.match(s)
                    or re.match(r"^\(\d+\.\d+\)", s)):
                push("p", s, pno)
                i += 1
                continue
            # 普通段落：以缩进（≥2 空格）或空行后的首行开始，拼接续行
            cur = [s]
            leading = len(ln) - len(ln.lstrip(" "))
            i += 1
            while i < len(lines):
                nxt = lines[i]
                ns = nxt.strip()
                n_lead = len(nxt) - len(nxt.lstrip(" "))
                if (TOC_LINE.search(ns) or HEADING.match(ns) or CAPTION.match(ns)
                        or REF_ENTRY.match(ns) or KEYWORDS.match(ns)
                        or n_lead >= 2 or PAGE_NUM.match(ns)):
                    break
                # 续行：中文直接拼接，英文补空格
                if re.search(r"[\u4e00-\u9fff]$", cur[-1]) and re.search(r"^[\u4e00-\u9fff]", ns):
                    cur[-1] += ns
                else:
                    cur.append(ns)
                i += 1
            text = " ".join(cur) if any(re.search(r"[A-Za-z]", c) and not re.search(r"[\u4e00-\u9fff]", c) for c in cur) else "".join(cur)
            push("p", text, pno)
    return blocks, page_labels, meta


def check_pdf_specific(rep, blocks, page_labels, meta, pdf_path):
    """PDF 专属确定性核查：页面尺寸、字体、页眉、页码连续性与目录页码。"""
    # 页面尺寸
    w_cm, h_cm = meta.get("w_pt", 0) / 28.3465, meta.get("h_pt", 0) / 28.3465
    if w_cm and (abs(w_cm - 21.0) > 0.15 or abs(h_cm - 29.7) > 0.15):
        rep.add("P1", "页面设置", "PDF 页面", "%.2f × %.2f cm" % (w_cm, h_cm),
                "A4（210 mm × 297 mm）", "在 Word 中改为 A4 后重新导出 PDF")
    elif w_cm:
        rep.ok("页面设置", "PDF 页面尺寸为 A4（%.2f × %.2f cm）" % (w_cm, h_cm))
    rep.todo("页面边距", "PDF 无法精确读取 Word 页边距，须在 .docx 中核对上 2.5 / 下 2.0 / 左 2.5 / 右 2.0 cm")

    # 字体清单
    fonts = meta.get("fonts", [])
    joined = " ".join(fonts)
    cn_ok = any(k in joined for k in ("SimSun", "宋体", "Songti", "NSimSun"))
    en_ok = any(k in joined for k in ("TimesNewRoman", "Times New Roman", "Times"))
    if fonts:
        rep.ok("PDF字体表", "嵌入字体共 %d 种：%s" % (len(fonts), ", ".join(sorted(set(fonts))[:14])))
        if not cn_ok or not en_ok:
            rep.add("P1", "字体", "PDF 字体表",
                    "未发现明确的宋体或 Times New Roman：%s" % ", ".join(sorted(set(fonts))[:8]),
                    "正文中文宋体、西文 Times New Roman", "在 .docx 中核对字体设置并重新导出 PDF")
        for req, keys in (("黑体（一级标题）", ("SimHei", "黑体")), ("楷体（中文摘要）", ("KaiTi", "楷体"))):
            if not any(k in joined for k in keys):
                rep.add("P2", "字体", "PDF 字体表", "未见 %s 对应字体" % req,
                        "按当届模板核对标题与摘要字体", "在 .docx 中确认后重新导出")
    rep.todo("字体字号与行距缩进", "PDF 文本层无法精确区分 Word 段落样式、字号与行距缩进，须在 .docx 中核对正文小四、1.5 倍行距、首行缩进 2 字符、两端对齐")

    # 印刷页码连续性（正文阿拉伯数字部分）
    arabic = [(p, int(lbl)) for p, lbl in sorted(page_labels.items()) if lbl.isdigit()]
    if arabic:
        nums = [n for _, n in arabic]
        gaps = [(a, b) for a, b in zip(nums, nums[1:]) if b != a + 1]
        if gaps:
            rep.add("P1", "页码连续", "PDF 页码", "跳号或倒序：%s" % gaps[:5],
                    "正文页码自 1 起连续编排", "在 Word 中更新页码域并重新导出 PDF")
        else:
            rep.ok("页码连续", "正文页码 %d～%d 连续" % (min(nums), max(nums)))
    else:
        rep.todo("页码连续", "未从 PDF 提取到印刷页码，需人工核对")

    # 目录页码与标题实际所在页比对
    toc_blocks = [b for b in blocks if b["kind"] == "p" and b.get("region") == "目录"]
    body_blocks = [b for b in blocks if b["kind"] == "p" and b.get("region") == "正文"]
    if toc_blocks and body_blocks:
        # 目录条目文本归一化
        toc_items = []
        for b in toc_blocks:
            m = TOC_LINE.search(b["text"].strip())
            if not m:
                continue
            title = re.sub(r"\.{3,}\s*[IVX\d]+\s*$", "", b["text"].strip()).strip()
            title = re.sub(r"\s+", "", title)
            toc_items.append((title, m.group(1), b["idx"]))
        # 正文标题所在页
        title_pages = {}
        for b in body_blocks:
            t = b["text"].strip()
            if not re.match(r"^\d+(?:\.\d+){0,3}\s+\S", t):
                continue
            key = re.sub(r"\s+", "", t)
            if len(key) < 60 and key not in title_pages:
                title_pages[key] = b.get("page")
        checked, bad = 0, []
        for title, label, bidx in toc_items:
            pg = title_pages.get(title)
            if pg is None:
                continue
            actual = page_labels.get(pg, "")
            checked += 1
            if actual != label:
                bad.append((title[:26], label, actual, pg))
        if bad:
            rep.add("P1", "目录页码", "目录与正文",
                    "；".join("%s 目录%s/实际%s(PDF第%d页)" % x for x in bad[:6]),
                    "目录页码与正文实际页码逐条一致",
                    "在 Word 中右键目录「更新域—更新整个目录」后重新导出 PDF")
        elif checked:
            rep.ok("目录页码", "比对 %d 条目录标题，页码与正文实际页码一致" % checked)
        else:
            rep.todo("目录页码", "目录条目与正文标题未能自动匹配，须逐条人工核对")
    else:
        rep.todo("目录页码", "未识别到目录或正文起点，须人工核对目录页码")

    rep.todo("页眉页脚", "PDF 模式下须人工核对奇偶页页眉、首页无页眉及页脚页码位置")

# -*- coding: utf-8 -*-
"""本科生毕业论文完整稿自动核查（宁波大学人工智能学院口径）。

只读解析 .docx 的 OOXML，或直接解析文本型 PDF（经 pdf_adapter.py），输出分级 Markdown / JSON 核查报告。
依赖：仅 Python 标准库；PDF 模式需 pdftotext / pdfinfo / pdffonts（poppler-utils）。

用法：
    python check_thesis.py --docx <论文.docx> [--pdf <同版.pdf>] \
        [--output <报告.md>] [--json <结果.json>]
    python check_thesis.py --pdf <论文.pdf> [--output <报告.md>] [--json <结果.json>]
"""
import argparse
import datetime
import json
import re
import shutil
import subprocess
import sys
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
SKILL_DIR = Path(__file__).resolve().parent.parent
REF_DIR = SKILL_DIR / "references"

# ---------------------------------------------------------------------------
# 规范常量（与 references/format-rules.md 保持一致）
# ---------------------------------------------------------------------------
TARGET_MARGIN_CM = {"top": 2.5, "bottom": 2.0, "left": 2.5, "right": 2.0}
TWIPS_PER_CM = 566.929
BODY_EAST = "宋体"
BODY_LATIN = "Times New Roman"
BODY_SZ = 24  # 小四 12pt

DEFAULT_COLLOQUIAL = [
    "做一下", "搞一下", "看一看", "看看", "搞清楚", "弄明白", "弄懂", "整明白",
    "搞定", "顺手", "顺便说一下", "说白了", "老实说", "说实话", "其实吧",
    "怎么说呢", "话虽如此", "你懂的", "妥妥的", "yyds", "绝了", "干货",
    "踩坑", "太香了", "其实", "反正", "基本上", "大体上", "总的来说",
    "应该说", "可以说", "不妨", "干脆", "最好还是", "是不是", "为啥",
    "一下子", "差不多", "大概", "挺", "蛮", "咱们", "我们", "大家", "同学们",
    "读者朋友", "我觉得", "我认为", "我们觉", "笔者以为", "明显提升",
    "效果不错", "性能很好", "也就是说", "换个说法", "举个例子", "这样的话",
    "另外还有一点", "简单说一下",
]

COLLOQUIAL_SUGGEST = {
    "做一下": "执行 / 实现", "搞一下": "完成 / 实现", "看一看": "考察 / 验证",
    "看看": "考察 / 验证 / 分析", "搞清楚": "阐明 / 确定", "弄明白": "阐明 / 识别",
    "其实": "删去，或改「事实上（附依据）」", "反正": "删去",
    "基本上": "近似 / 在……范围内 / 删去", "大体上": "近似 / 删去",
    "差不多": "约（附数值与误差范围）", "大概": "约（附数值与误差范围）",
    "总的来说": "综上所述 / 总体而言", "应该说": "删去，直接陈述",
    "可以说": "删去，直接陈述", "其实吧": "删去", "说白了": "实质上 / 即",
    "也就是说": "即 / 换言之", "换个说法": "换言之", "举个例子": "例如",
    "这样的话": "因此", "咱们": "本文 / 本研究", "我们": "本文 / 本研究 / 本节", "大家": "删去或改「读者」",
    "我觉得": "本文认为（须有论据）", "我认为": "本文认为（须有论据）",
    "效果不错": "给出量化指标或「满足……要求」", "性能很好": "给出量化指标",
    "明显提升": "给出具体提升幅度与显著性依据", "挺": "删去或给出量化描述",
    "蛮": "删去或给出量化描述",
}

METRIC_KEYWORDS = {
    "准确率": r"准确率|正确率|[Aa]ccuracy",
    "精确率": r"精确率|[Pp]recision",
    "召回率": r"召回率|[Rr]ecall",
    "F1值": r"F1|f1[- ]?score",
    "误报率": r"误报率|假阳性率|[Ff]alse[ ]?[Aa]larm|[Ff]alse[ ]?[Pp]ositive",
    "漏报率": r"漏报率|假阴性率",
    "AUC": r"AUC|auc",
    "样本总数": r"样本(?:总数|共|量|数)|[Dd]ataset|[Ss]amples?",
    "受试者数": r"受试者|志愿者|[Ss]ubjects?",
    "房间数": r"房间|[Rr]ooms?",
    "频段": r"频段|工作频率|5\.8\s*GHz|2\.4\s*GHz",
    "采样率": r"采样率|采样频率|[Ss]ampling",
    "子载波数": r"子载波|[Ss]ubcarriers?",
    "训练轮次": r"训练轮次|轮次|[Ee]pochs?",
    "运行时间": r"运行时间|耗时|推理时间|[Rr]untime|[Ll]atency",
    "学习率": r"学习率|[Ll]earning[ ]?[Rr]ate",
    "复制比": r"复制比|重复率|查重",
    "AI特征值": r"AI\s*特征值",
}

DEIXIS = ["如下图所示", "如下图", "上表所示", "上表", "下表所示", "下面的公式", "如上所述公式", "见图下", "如表上"]


# ---------------------------------------------------------------------------
# OOXML 解析
# ---------------------------------------------------------------------------
def wtext(node):
    return "".join(t.text or "" for t in node.iter(W + "t"))


def parse_rpr(rpr):
    if rpr is None:
        return {}
    fonts = rpr.find(W + "rFonts")
    sz = rpr.find(W + "sz")
    return {
        "east": fonts.get(W + "eastAsia") if fonts is not None else None,
        "ascii": fonts.get(W + "ascii") if fonts is not None else None,
        "sz": int(sz.get(W + "val")) if sz is not None and sz.get(W + "val") else None,
        "bold": rpr.find(W + "b") is not None,
    }


def parse_ppr(ppr):
    if ppr is None:
        return {}
    jc = ppr.find(W + "jc")
    ind = ppr.find(W + "ind")
    sp = ppr.find(W + "spacing")
    st = ppr.find(W + "pStyle")
    return {
        "style": st.get(W + "val") if st is not None else None,
        "jc": jc.get(W + "val") if jc is not None else None,
        "first_line": ind.get(W + "firstLine") if ind is not None else None,
        "first_chars": ind.get(W + "firstLineChars") if ind is not None else None,
        "line": sp.get(W + "line") if sp is not None else None,
        "line_rule": sp.get(W + "lineRule") if sp is not None else None,
        "before": sp.get(W + "before") if sp is not None else None,
        "after": sp.get(W + "after") if sp is not None else None,
        "sect": ppr.find(W + "sectPr") is not None,
    }


def parse_blocks(doc_xml):
    """按文档顺序返回块：[{kind:'p'|'tbl', ...}]。"""
    root = ET.fromstring(doc_xml)
    body = root.find(W + "body")
    blocks = []
    if body is None:
        return blocks
    idx = 0
    for child in body:
        if child.tag == W + "p":
            idx += 1
            ppr = parse_ppr(child.find(W + "pPr"))
            runs = []
            for r in child.findall(W + "r"):
                t = wtext(r)
                if t:
                    runs.append({"text": t, **parse_rpr(r.find(W + "rPr"))})
            blocks.append({
                "kind": "p", "idx": idx, "text": wtext(child),
                "ppr": ppr, "runs": runs,
                "drawings": len(list(child.iter(W + "drawing"))),
                "omml": len(list(child.iter("{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath"))),
            })
        elif child.tag == W + "tbl":
            idx += 1
            rows = []
            for tr in child.findall(W + "tr"):
                rows.append([wtext(tc).strip() for tc in tr.findall(W + "tc")])
            blocks.append({"kind": "tbl", "idx": idx, "rows": rows,
                           "text": " ".join(" ".join(r) for r in rows)})
        elif child.tag == W + "sectPr":
            blocks.append({"kind": "sectPr", "node": child, "idx": idx})
    return blocks


def parse_sections(blocks):
    """提取所有 sectPr 的页面参数。"""
    out = []
    for b in blocks:
        nodes = []
        if b["kind"] == "sectPr":
            nodes.append(b["node"])
        elif b["kind"] == "p" and b["ppr"].get("sect"):
            sp = None
            # 从原始 XML 需重新定位；此处仅记录有分节符
            out.append({"has_sect_break": True})
            continue
        for node in nodes:
            pg_sz = node.find(W + "pgSz")
            pg_mar = node.find(W + "pgMar")
            item = {"has_sect_break": False}
            if pg_sz is not None:
                item["w_cm"] = round(int(pg_sz.get(W + "w", "0")) / TWIPS_PER_CM, 2)
                item["h_cm"] = round(int(pg_sz.get(W + "h", "0")) / TWIPS_PER_CM, 2)
            if pg_mar is not None:
                for k in ("top", "bottom", "left", "right"):
                    item[k] = round(int(pg_mar.get(W + k, "0")) / TWIPS_PER_CM, 2)
            out.append(item)
    # 补充分节符段落中的 sectPr
    return out


def parse_sections_from_xml(doc_xml):
    root = ET.fromstring(doc_xml)
    out = []
    for sp in root.iter(W + "sectPr"):
        pg_sz = sp.find(W + "pgSz")
        pg_mar = sp.find(W + "pgMar")
        item = {}
        if pg_sz is not None:
            item["w_cm"] = round(int(pg_sz.get(W + "w", "0")) / TWIPS_PER_CM, 2)
            item["h_cm"] = round(int(pg_sz.get(W + "h", "0")) / TWIPS_PER_CM, 2)
        if pg_mar is not None:
            for k in ("top", "bottom", "left", "right"):
                item[k] = round(int(pg_mar.get(W + k, "0")) / TWIPS_PER_CM, 2)
        out.append(item)
    return out


def read_custom_rules():
    def grab(fname, tag):
        p = REF_DIR / fname
        if not p.exists():
            return []
        s = p.read_text(encoding="utf-8")
        m = re.search(r"```%s\s*\n(.*?)```" % tag, s, re.S)
        return [ln.strip() for ln in m.group(1).splitlines() if ln.strip()] if m else []

    return (grab("colloquial-rules.md", "CUSTOM_COLLOQUIAL"),
            grab("consistency-rules.md", "CUSTOM_METRICS"))


# ---------------------------------------------------------------------------
# 问题收集
# ---------------------------------------------------------------------------
class Report:
    def __init__(self, docx_path):
        self.docx = str(docx_path)
        self.source_note = ""
        self.issues = []
        self.passed = []
        self.manual = []

    def add(self, level, category, location, excerpt, rule, suggestion):
        self.issues.append({
            "level": level, "category": category, "location": location,
            "excerpt": (excerpt or "").strip()[:180],
            "rule": rule, "suggestion": suggestion,
        })

    def ok(self, category, detail):
        self.passed.append({"category": category, "detail": detail})

    def todo(self, category, detail):
        self.manual.append({"category": category, "detail": detail})

    def counts(self):
        c = Counter(i["level"] for i in self.issues)
        return c["P0"], c["P1"], c["P2"]


# ---------------------------------------------------------------------------
# 区域定位与标题追踪
# ---------------------------------------------------------------------------
def classify_blocks(blocks):
    """给每个段落标注 region 与 chapter，便于定位输出。"""
    region = "前置"
    chapter = ""
    for b in blocks:
        if b["kind"] != "p":
            b["region"] = region
            b["chapter"] = chapter
            continue
        t = b["text"].strip()
        if re.match(r"^(摘\s*要)$", t):
            region = "中文摘要"
        elif re.match(r"^Abstract$", t, re.I):
            region = "英文摘要"
        elif re.match(r"^目\s*录$", t):
            region = "目录"
        elif re.match(r"^参考文献$", t):
            region = "参考文献"
        elif re.match(r"^致\s*谢$", t):
            region = "致谢"
        elif re.match(r"^附录\s*[A-Z]", t):
            region = "附录"
        elif region == "目录" and re.match(r"^([1-9]\d*)\s+\S", t) and re.search(r"\.{3,}|\t\d+$|\s\d+$", t):
            pass  # 目录条目（带点线引导与页码）
        elif re.match(r"^([1-9]\d*)\s+\S", t):
            region = "正文"
            chapter = t.split()[0]
        b["region"] = region
        b["chapter"] = chapter
    return blocks


def loc(b):
    tag = b.get("chapter") or b.get("region") or "全文"
    return "%s / 第%d块（%s）" % (tag, b["idx"], b.get("region", "正文"))


def clip(s, n=100):
    s = re.sub(r"\s+", " ", s).strip()
    return s if len(s) <= n else s[:n] + "…"


# ---------------------------------------------------------------------------
# 各项检查
# ---------------------------------------------------------------------------
def check_page_setup(rep, sections):
    if not sections:
        rep.todo("页面设置", "未解析到 sectPr 页面参数，需人工核对 A4 与上 2.5/下 2.0/左 2.5/右 2.0 cm。")
        return
    for si, s in enumerate(sections, 1):
        if abs(s.get("w_cm", 0) - 21.0) > 0.15 or abs(s.get("h_cm", 0) - 29.7) > 0.15:
            rep.add("P1", "页面设置", "节 %d" % si,
                    "%.2f × %.2f cm" % (s.get("w_cm", 0), s.get("h_cm", 0)),
                    "A4（210 mm × 297 mm）", "在「布局—纸张」中改为 A4")
        for k, target in TARGET_MARGIN_CM.items():
            val = s.get(k)
            if val is None:
                rep.todo("页面设置", "节 %d 缺少 %s 边距参数，需人工核对。" % (si, k))
            elif abs(val - target) > 0.06:
                rep.add("P1", "页面设置", "节 %d · %s 边距" % (si, k),
                        "%.2f cm" % val, "规范值 %.2f cm" % target,
                        "改为 %.2f cm（左右不镜像）" % target)
    if all(abs(s.get(k, -1) - v) <= 0.06 for s in sections for k, v in TARGET_MARGIN_CM.items()):
        rep.ok("页面设置", "各节页边距符合上 2.5 / 下 2.0 / 左 2.5 / 右 2.0 cm")


def check_body_fonts(rep, blocks):
    bad_font, bad_size = [], []
    for b in blocks:
        if b["kind"] != "p" or b.get("region") not in ("正文",):
            continue
        t = b["text"].strip()
        if not t or re.match(r"^(图|表)\d+-\d+", t) or re.match(r"^\(\d+\.\d+\)", t):
            continue
        if re.match(r"^\d+(\.\d+){0,2}\s+\S", t):  # 标题
            continue
        for r in b["runs"]:
            rt = r["text"].strip()
            if not rt:
                continue
            east, ascii_, sz = r["east"], r["ascii"], r["sz"]
            if east and east not in (BODY_EAST, "SimSun") and re.search(r"[\u4e00-\u9fff]", rt):
                bad_font.append((b, "中文用「%s」" % east, rt))
            if ascii_ and ascii_ not in (BODY_LATIN, "Times New Roman") and re.search(r"[A-Za-z0-9]", rt):
                bad_font.append((b, "西文用「%s」" % ascii_, rt))
            if sz and sz != BODY_SZ:
                bad_size.append((b, "%s pt" % (sz / 2), rt))
    for b, why, frag in bad_font[:8]:
        rep.add("P1", "字体", loc(b), "%s｜%s" % (why, clip(frag, 60)),
                "正文中文宋体、西文 Times New Roman", "全选正文统一设为宋体 + Times New Roman")
    if len(bad_font) > 8:
        rep.add("P1", "字体", "正文", "另有 %d 处字体不一致" % (len(bad_font) - 8),
                "正文中文宋体、西文 Times New Roman", "建议全选正文后一次重设字体")
    seen = set()
    for b, why, frag in bad_size:
        key = (b["idx"], why)
        if key in seen:
            continue
        seen.add(key)
        if len(seen) > 8:
            break
        rep.add("P1", "字号", loc(b), "%s｜%s" % (why, clip(frag, 60)),
                "正文小四（12 pt，w:sz=24）", "将该段落改为小四")
    if not bad_font and not bad_size:
        rep.ok("字体字号", "正文中文字体、西文字体与字号抽样一致")


def check_spacing(rep, blocks):
    bad = []
    for b in blocks:
        if b["kind"] != "p" or b.get("region") != "正文":
            continue
        t = b["text"].strip()
        if not t or re.match(r"^(图|表)\d+-\d+", t) or re.match(r"^\(\d+\.\d+\)", t) or re.match(r"^\d+(\.\d+){0,2}\s+\S", t):
            continue
        p = b["ppr"]
        line, lr = p.get("line"), p.get("line_rule")
        if line and (line != "360" or lr not in (None, "auto")):
            bad.append((b, "行距 line=%s rule=%s" % (line, lr), "正文 1.5 倍行距"))
        if p.get("first_line") not in (None, "480") and p.get("first_chars") not in (None, "200"):
            bad.append((b, "首行缩进 firstLine=%s" % p.get("first_line"), "首行缩进 2 字符"))
        if p.get("jc") not in (None, "both"):
            bad.append((b, "对齐方式=%s" % p.get("jc"), "两端对齐"))
    for b, why, rule in bad[:8]:
        rep.add("P1", "行距缩进", loc(b), "%s｜%s" % (why, clip(b["text"], 50)),
                rule, "在「段落」中统一设置 1.5 倍行距、段前后 0、首行 2 字符、两端对齐")
    if len(bad) > 8:
        rep.add("P1", "行距缩进", "正文", "另有 %d 处段落属性偏差" % (len(bad) - 8),
                "正文 1.5 倍行距、首行缩进 2 字符", "全选正文一次性重设段落格式")
    if not bad:
        rep.ok("行距缩进", "正文段落行距、缩进与对齐方式一致")


def check_headings(rep, blocks, pdf_mode=False):
    heads = []
    for b in blocks:
        if b["kind"] != "p" or b.get("region") not in ("正文", "附录"):
            continue
        t = b["text"].strip()
        # 排除代码行（行号 + 代码）与图表题注、参考文献条目
        if re.search(r"(?m)^\s*\d+\s+(?:import |def |class |from |if |for |return |[A-Za-z_]+\s*=|#)", t):
            continue
        if re.search(r"\.\.|={2,}|#|->|http|Tomcat|CVE-", t):
            continue  # 代码块/命令/表格行
        if re.match(r"^(?:图|表)\s*\d+", t) or re.match(r"^\[\d+\]", t):
            continue
        if re.match(r"^\d+(\.\d+){0,3}[、.．\s]", t) and len(t) < 80:
            heads.append((b, t))
        elif re.match(r"^[一二三四五六七八九十]+、|^（[一二三四五六七八九十]+）", t):
            heads.append((b, t))
    for b, t in heads:
        if re.match(r"^[一二三四五六七八九十]+、|^（[一二三四五六七八九十]+）|^\d+[、.．](?!\d)", t):
            rep.add("P1", "标题编号", loc(b), clip(t, 60),
                    "阿拉伯数字分级 1 / 1.1 / 1.1.1，编号后空一格、末尾无标点",
                    "改为阿拉伯数字分级编号并统一全篇体系")
        m = re.match(r"^(\d+(?:\.\d+){0,3})\s*(.*)$", t)
        if m:
            num, rest = m.group(1), m.group(2).strip()
            if len(num.split(".")) > 3:
                rep.add("P1", "标题层级", loc(b), clip(t, 60),
                        "最多三级标题", "合并或降为三级以内")
            if rest and rest[-1] in "。；，、.":
                rep.add("P2", "标题编号", loc(b), clip(t, 60),
                        "标题末尾不加标点", "删去末位标点")
            if re.match(r"^\d+(\.\d+){0,2}\s+\S", t) is None:
                rep.add("P1", "标题编号", loc(b), clip(t, 60),
                        "编号与标题文字之间空一格", "在编号后补一个半角空格")
    # 孤立标题：标题后紧跟另一标题（章标题后直接跟节标题属正常结构；PDF 无分页语义时跳过）
    if not pdf_mode:
        for i in range(len(heads) - 1):
            b1, t1 = heads[i]
            b2, t2 = heads[i + 1]
            if ("." in t1.split()[0]):
                continue
            if b2["idx"] == b1["idx"] + 1 and re.match(r"^\d+(\.\d+){0,2}\s+\S", t2):
                rep.add("P2", "孤行标题", loc(b1), clip(t1, 60),
                        "标题不得孤立留在页末", "调整分页或将标题与后续正文段保持同页")
    if heads and not any(x["level"] == "P1" and x["category"] in ("标题编号", "标题层级") for x in rep.issues):
        rep.ok("标题编号", "共识别 %d 条标题，编号体系合规" % len(heads))


def check_abstract(rep, blocks):
    cn_start = next((i for i, b in enumerate(blocks)
                     if b["kind"] == "p" and re.match(r"^摘\s*要$", b["text"].strip())), None)
    en_start = next((i for i, b in enumerate(blocks)
                     if b["kind"] == "p" and re.match(r"^Abstract$", b["text"].strip(), re.I)), None)
    cn_text, en_text, kw_text = "", "", ""
    if cn_start is not None:
        end = en_start if en_start and en_start > cn_start else len(blocks)
        for b in blocks[cn_start + 1:end]:
            if b["kind"] != "p":
                continue
            t = b["text"].strip()
            if re.match(r"^关\s*键\s*词|^关键字", t):
                kw_text += t
            elif t and re.search(r"[\u4e00-\u9fff]", t) and not re.match(r"^目\s*录$", t):
                cn_text += t
    if en_start is not None:
        for b in blocks[en_start + 1:]:
            if b["kind"] != "p":
                continue
            t = b["text"].strip()
            if re.match(r"^KEY\s*WORDS", t, re.I):
                break
            if t and not re.match(r"^目\s*录$", t):
                en_text += t
    if cn_text:
        n = len(re.sub(r"\s", "", cn_text))
        if not (300 <= n <= 500):
            rep.add("P1", "中文摘要", "中文摘要", "约 %d 字" % n,
                    "300～500 字、不分段", "压缩或补足研究目的、方法、主要结果与结论至 300～500 字")
        if re.search(r"\[\d+(?:-\d+)?\]", cn_text):
            rep.add("P1", "中文摘要", "中文摘要", clip(cn_text, 80),
                    "摘要不引用参考文献", "删去方括号引用编号")
        if re.search(r"(图|表)\d+-\d+|式?\(\d+\.\d+\)", cn_text):
            rep.add("P1", "中文摘要", "中文摘要", clip(cn_text, 80),
                    "摘要不出现图表公式", "用文字表述关键结果，删去图表公式编号")
        if re.search(r"第[一二三四五六]章|第二章写了|参考文献见", cn_text):
            rep.add("P1", "中文摘要", "中文摘要", clip(cn_text, 80),
                    "摘要不写成章节流水账", "按目的—方法—结果—结论重写")
    else:
        rep.add("P0", "中文摘要", "中文摘要页", "未识别到「摘　要」章节及正文",
                "中文摘要 300～500 字、四要素齐全", "补齐独立起页的中文摘要")
        rep.todo("中文摘要", "需人工核对 300～500 字与四要素")
    if kw_text:
        kws = [x for x in re.split(r"[；;]", re.sub(r"^关\s*键\s*词|^关键字[:：]?\s*", "", kw_text)) if x.strip()]
        if not (3 <= len(kws) <= 5):
            rep.add("P1", "关键词", "中文关键词", "共 %d 个：%s" % (len(kws), "；".join(kws)),
                    "3～5 个，中文分号分隔", "增删关键词至 3～5 个")
    elif cn_text:
        rep.add("P1", "关键词", "中文摘要页", "未识别到关键字行",
                "关键词 3～5 个", "补充「关键字」行")
    # 中英摘要数字集合比对
    if cn_text and en_text:
        cn_nums = set(re.findall(r"\d+(?:\.\d+)?%?", cn_text))
        en_nums = set(re.findall(r"\d+(?:\.\d+)?%?", en_text))
        # 过滤年份、章节数字等噪声后比较百分号数值与关键小数
        cn_key = {x for x in cn_nums if "%" in x or ("." in x and len(x.split(".")[1]) == 1)}
        en_key = {x for x in en_nums if "%" in x or ("." in x and len(x.split(".")[1]) == 1)}
        only_cn, only_en = cn_key - en_key, en_key - cn_key
        if only_cn or only_en:
            rep.add("P1", "数据一致性", "中英文摘要",
                    "仅中文有：%s｜仅英文有：%s" % (",".join(sorted(only_cn)) or "无",
                                                ",".join(sorted(only_en)) or "无"),
                    "中英文摘要关键数字一一对应", "核对英文摘要是否遗漏关键结果，或存在数值不一致")
        else:
            rep.ok("数据一致性", "中英文摘要关键百分比/小数数值一致")
    rep.todo("目录", "目录须由 Word 自动目录生成并更新整个目录，逐条核对页码与正文一致（含 Word/PDF 终版一致）")


def check_captions_and_refs(rep, blocks, pdf_mode=False):
    cap_fig, cap_tbl = [], []
    for i, b in enumerate(blocks):
        if b["kind"] != "p":
            continue
        t = b["text"].strip()
        m = re.match(r"^(图|表)\s*(\d+)\s*[-－—]\s*(\d+)", t)
        if m and re.search(r"所示|见图|如表|见表|如下|如下表|如上", t[:len(m.group(0)) + 12]):
            continue  # 正文中的图表引用句，非题注
        if m:
            item = (b, m.group(1), int(m.group(2)), int(m.group(3)), i)
            (cap_fig if m.group(1) == "图" else cap_tbl).append(item)
            if re.match(r"^(图|表)\s*\d+\.\d+", t):
                rep.add("P1", "图表题注", loc(b), clip(t, 60),
                        "按章编号用连字符：图1-1、表1-1", "将点号改为连字符")
            # 位置判定（PDF 无 drawings 信息，跳过以免误报）
            if not pdf_mode:
                if m.group(1) == "图":
                    prev = blocks[i - 1] if i > 0 else None
                    if prev is None or not (prev["kind"] == "p" and prev.get("drawings", 0) > 0):
                        rep.add("P1", "图表题注", loc(b), clip(t, 60),
                                "图题置于图下方居中", "将图题移至图片正下方")
                else:
                    nxt = blocks[i + 1] if i + 1 < len(blocks) else None
                    if nxt is None or nxt["kind"] != "tbl":
                        rep.add("P1", "图表题注", loc(b), clip(t, 60),
                                "表题置于表上方居中", "将表题移至表格正上方")
    if pdf_mode:
        rep.todo("图表位置", "PDF 模式无法精确定位图题与图片的相对位置，须人工核对图题在下、表题在上、居中排版")
    # 编号连续性
    for kind, items in (("图", cap_fig), ("表", cap_tbl)):
        seen = defaultdict(list)
        for b, _, ch, num, _ in items:
            seen[ch].append(num)
        for ch, nums in seen.items():
            expected = list(range(1, len(nums) + 1))
            if sorted(nums) != expected:
                rep.add("P1", "图表编号", "第 %s 章 %s" % (ch, kind),
                        "出现序号 %s" % ",".join(map(str, nums)),
                        "%s按章连续编号" % kind, "重排编号并同步正文引用")
    all_text = " ".join(b["text"] for b in blocks if b["kind"] in ("p", "tbl"))
    for b, kind, ch, num, _ in cap_fig + cap_tbl:
        ref = "%s%d-%d" % (kind, ch, num)
        ref_pat = re.compile(r"%s\s*%d\s*[-－—]\s*%d" % (kind, ch, num))
        rest = all_text.replace(b["text"], "", 1)
        if not ref_pat.search(rest):
            rep.add("P1", "交叉引用", loc(b), ref,
                    "所有图表须在正文中明确引用", "在正文适当位置补充「如%s所示」或「见%s」" % (ref, ref))
    for d in DEIXIS:
        for b in blocks:
            if b["kind"] == "p" and d in b["text"]:
                idx = b["text"].find(d)
                rep.add("P1", "交叉引用", loc(b), clip(b["text"][max(0, idx - 20):idx + 35], 60),
                        "禁用「%s」等指代词" % d, "改为带编号的规范引用（如图1-1所示 / 见表1-1）")
    # 公式编号
    eqs = []
    for b in blocks:
        if b["kind"] != "p":
            continue
        for m in re.finditer(r"\((\d+)\.(\d+)\)", b["text"]):
            eqs.append((b, int(m.group(1)), int(m.group(2))))
        if re.search(r"式\s*\(\d+\s*[-－]\s*\d+\)|式\s*\d+\s*[-－]\s*\d+", b["text"]):
            rep.add("P1", "公式编号", loc(b), clip(b["text"], 60),
                    "公式按 (章.序) 编号", "改为式(1.1)形式")
    if eqs:
        by_ch = defaultdict(list)
        for _, ch, n in eqs:
            by_ch[ch].append(n)
        for ch, nums in by_ch.items():
            if sorted(set(nums)) != list(range(1, len(set(nums)) + 1)):
                rep.add("P1", "公式编号", "第 %s 章公式" % ch, str(sorted(set(nums))),
                        "公式按章连续编号", "重排公式编号并同步正文引用")
    rep.todo("公式与图内数值", "机器无法读取图片像素中的公式与坐标数值，须人工核对公式编辑器、符号说明、图坐标单位与图中数字")


def check_references(rep, blocks):
    ref_blocks = [i for i, b in enumerate(blocks)
                  if b["kind"] == "p" and re.match(r"^参考文献$", b["text"].strip())]
    if not ref_blocks:
        rep.add("P0", "参考文献", "全文", "未找到「参考文献」标题",
                "参考文献单独起页列于正文之后、致谢之前", "补齐参考文献章节")
        return
    start = ref_blocks[-1]
    entries = {}
    for b in blocks[start + 1:]:
        if b["kind"] != "p":
            continue
        t = b["text"].strip()
        if re.match(r"^致\s*谢$|^附录\s*[A-Z]", t):
            break
        m = re.match(r"^\[(\d+)\]\s*(.+)$", t)
        if m:
            num, body = int(m.group(1)), m.group(2)
            entries[num] = body
            if not re.search(r"\[(J|C|D|M|S|R|EB/OL)\]", body):
                rep.add("P1", "参考文献著录", loc(b), clip(t, 90),
                        "GB/T 7714—2015 须含文献类型标识 [J]/[C]/[D]/[M]/[S]/[R]/[EB/OL]",
                        "补齐类型标识与必要页码")
    body_text = " ".join(b["text"] for b in blocks[:start] if b["kind"] == "p")
    cited = set()
    for m in re.finditer(r"\[(\d+(?:\s*[-－,，]\s*\d+)*)\]", body_text):
        for part in re.split(r"[-－,，]", m.group(1)):
            if part.strip().isdigit():
                cited.add(int(part.strip()))
    if not entries:
        rep.add("P0", "参考文献", "参考文献", "未解析到编号条目",
                "GB/T 7714—2015 顺序编码制", "按规范逐条著录")
        return
    expect = set(range(1, max(entries) + 1))
    if set(entries) != expect:
        rep.add("P1", "参考文献", "参考文献", "编号=%s" % sorted(entries),
                "编号 [1]、[2]……连续", "重排编号并同步全文引用")
    miss_ref = cited - set(entries)
    unused = set(entries) - cited
    if miss_ref:
        rep.add("P0", "参考文献", "正文引用", "引用未在文献表列出：%s" % sorted(miss_ref),
                "正文引用与文献表一一对应", "补录文献条目或修正引用编号")
    if unused:
        rep.add("P0", "参考文献", "参考文献", "列出但正文未引：%s" % sorted(unused),
                "正文引用与文献表一一对应", "删除未引条目或在正文补充引用")
    first_appearance = [int(m.group(1)) for m in re.finditer(r"\[(\d+)\]", body_text)]
    if first_appearance and first_appearance != sorted(first_appearance):
        rep.add("P1", "参考文献", "正文引用", "首次出现顺序=%s" % first_appearance[:12],
                "按正文首次引用先后递增编号", "调整文献排序为顺序编码制（sorting=none）")
    en_cnt = sum(1 for v in entries.values() if len(re.findall(r"[A-Za-z]", v)) > 30)
    if len(entries) < 10 or en_cnt < 2:
        rep.add("P2", "参考文献", "参考文献",
                "共 %d 篇，其中英文约 %d 篇" % (len(entries), en_cnt),
                "常见模板口径：≥10 篇且 ≥2 篇英文（以当届学院细则为准）",
                "补充近年 IEEE/ACM 期刊与会议文献")
    if not miss_ref and not unused:
        rep.ok("参考文献", "共 %d 条，正文引用与文献表双向对应" % len(entries))


def check_colloquial(rep, blocks, custom_words):
    words = sorted(set(DEFAULT_COLLOQUIAL + custom_words), key=len, reverse=True)
    pat = re.compile("|".join(re.escape(w) for w in words))
    hits = 0
    for b in blocks:
        if b["kind"] != "p":
            continue
        t = b["text"]
        if not t.strip():
            continue
        # 排除参考文献条目与直接引文
        if b.get("region") == "参考文献" or re.match(r"^\[\d+\]", t.strip()):
            continue
        found = []
        for m in pat.finditer(t):
            w = m.group(0)
            if w == "其实" and "其实质" in t:
                continue
            if w == "绝了" and m.start() > 0 and t[m.start() - 1] in "断拒谢灭":
                continue  # 「断绝了」等正常书面语
            found.append((w, t[max(0, m.start() - 12):m.end() + 18]))
        for w, ctx in found[:4]:
            hits += 1
            level = "P2" if b.get("region") == "致谢" else ("P0" if b.get("region") in ("中文摘要", "英文摘要") else "P1")
            rep.add(level, "口语化", loc(b), "[%s] %s" % (w, clip(ctx, 70)),
                    "学术语言去口语化", COLLOQUIAL_SUGGEST.get(w, "改为客观、准确的学术表述或删去"))
        if len(found) > 4:
            rep.add("P1", "口语化", loc(b), "另有 %d 处命中" % (len(found) - 4),
                    "学术语言去口语化", "逐处替换并通读全段")
    # 标点与网感符号
    for b in blocks:
        if b["kind"] != "p" or b.get("region") in ("致谢", "参考文献"):
            continue
        t = b["text"]
        if "!" in t or "！" in t:
            rep.add("P2", "口语化", loc(b), clip(t, 80), "正文论证不用感叹号", "改为句号并调整语气")
        if re.search(r"[\U0001F300-\U0001FAFF]", t):
            rep.add("P0", "口语化", loc(b), clip(t, 80), "论文不得使用 emoji", "删除表情符号")
    if not hits:
        rep.ok("口语化", "未命中默认与自定义口语词表")


# 指标值类型约束：限制抽取必须带相应单位，避免把页码/年份/相邻列数字误当指标
METRIC_VALUE_RULE = {
    "准确率": r"%", "精确率": r"%", "召回率": r"%", "F1值": r"%",
    "误报率": r"%", "漏报率": r"%", "AUC": r"(?:0?\.\d+|1\.0+)",
    "复制比": r"%", "AI特征值": r"%",
    "频段": r"(?:GHz|Hz|MHz)", "采样率": r"(?:Hz|kHz|MHz)",
    "运行时间": r"(?:ms|s|min|秒|毫秒)", "学习率": r"(?:0?\.\d+|1e-\d+)",
    "样本总数": r"(?:组|个|幅|条|samples?|组样本)?",
    "受试者数": r"(?:名|人|位|subjects?)?",
    "房间数": r"(?:个|间|rooms?)?",
    "子载波数": r"(?:个|路|条|subcarriers?)?",
    "训练轮次": r"(?:轮|次|epochs?)?",
}
COUNT_METRICS = {"样本总数", "受试者数", "房间数", "子载波数", "训练轮次"}
VALID_REGIONS = {"中文摘要", "英文摘要", "正文"}


def extract_metrics(blocks, custom_metrics):
    """返回 {指标: [(值, 位置, 上下文)]}；仅抽取带合规单位/类型的数值，避免跨列噪声。"""
    kws = dict(METRIC_KEYWORDS)
    for i, k in enumerate(custom_metrics):
        kws["自定义%d:%s" % (i + 1, k)] = re.escape(k)
    result = defaultdict(list)
    for b in blocks:
        if b.get("region") not in VALID_REGIONS:
            continue
        if b["kind"] == "p":
            units_list = [(b["text"], loc(b))]
        elif b["kind"] == "tbl":
            units_list = [(" ".join(r), "表格/第%d块/第%d行" % (b["idx"], ri + 1))
                          for ri, r in enumerate(b["rows"])]
        else:
            continue
        for text, position in units_list:
            if not text.strip():
                continue
            # 用全部指标关键词的位置作为边界，避免跨指标/跨列抓取相邻数值
            all_spans = sorted((mm.start(), mm.end())
                               for kw in kws.values() for mm in re.finditer(kw, text))
            for name, kw in kws.items():
                name_only = name.split(":")[0]
                rule = METRIC_VALUE_RULE.get(name_only, r"%|(?:GHz|Hz|ms|dBm|dB|s)")
                num_re = re.compile(r"(\d+(?:[.,]\d+)?)\s*" + rule)
                for m in re.finditer(kw, text):
                    left = max((e for s, e in all_spans if e <= m.start()), default=0)
                    right = min((s for s, e in all_spans if s >= m.end()), default=len(text))
                    chosen = None
                    for is_before, window in ((True, text[left:m.start()]), (False, text[m.end():right])):
                        matches = list(num_re.finditer(window))
                        if not matches:
                            continue
                        nm = matches[-1] if is_before else matches[0]
                        between = window[nm.end():] if is_before else window[:nm.start()]
                        if re.search(r"[,，;；。]", between):
                            continue  # 数值与指标之间跨过并列分隔符，属于另一项
                        val = nm.group(1).replace(",", "")
                        if len(val) > 10 or re.fullmatch(r"19\d\d|20\d\d", val):
                            continue
                        if name_only not in COUNT_METRICS and "%" not in nm.group(0) and not re.search(r"[A-Za-z]", nm.group(0)):
                            continue
                        chosen = val
                        break
                    if chosen:
                        result[name_only].append((chosen, position, clip(text, 90)))
    return result


def check_consistency(rep, blocks, custom_metrics):
    # 题目五处一致（仅比较显式标注「题目」的行；不足两处时转人工复核）
    titles = []
    for b in blocks[:25]:
        if b["kind"] != "p":
            continue
        t = b["text"].strip()
        m = re.search(r"题\s*目[:：]\s*(.+)$", t)
        if m:
            titles.append((loc(b), m.group(1).strip()))
    if len(titles) >= 2:
        uniq = set(t for _, t in titles)
        if len(uniq) > 1:
            rep.add("P0", "题目一致", "前置部分", " || ".join(clip(t, 40) for _, t in titles[:4]),
                    "系统、封面、承诺书、中英摘要页五处题目逐字一致",
                    "以教务系统题目为准同步修改其余四处")
        else:
            rep.ok("题目一致", "前置显式标注的题目共 %d 处，表述一致" % len(titles))
    rep.todo("题目一致", "须人工核对教务系统、封面、承诺书、中文摘要页、英文摘要页五处题目逐字一致（含标点）")

    metrics = extract_metrics(blocks, custom_metrics)
    conflicts = 0
    cond_pat = re.compile(r"条件下|框架|模型|vs\.?|相比|不同|对比|基准|离线|云端", re.I)
    for name, vals in metrics.items():
        uniq = sorted(set(v for v, _, _ in vals))
        if len(uniq) > 1:
            conflicts += 1
            sample = vals[:6]
            detail = "；".join("%s（%s）" % (v, p) for v, p, _ in sample)
            ctx = " ".join(c for _, _, c in vals)
            if cond_pat.search(ctx):
                rep.add("P2", "数据一致性", "四方核对 · %s" % name,
                        "不同实验条件下出现多取值 %s｜%s" % ("/".join(uniq[:6]), detail),
                        "同名指标在不同条件下须显式区分，避免被误读为前后矛盾",
                        "核对是否已在摘要、正文、图表与结论中逐一标明对应模型、框架与实验条件")
            else:
                rep.add("P0", "数据一致性", "四方核对 · %s" % name,
                        "检测到不同取值 %s｜%s" % ("/".join(uniq[:6]), detail),
                        "同一指标在摘要—正文—图表—结论中取值与小数位一致",
                        "核对实验条件是否相同；条件相同则统一数值与小数位，条件不同须在正文显式区分")
    if not conflicts:
        rep.ok("数据一致性", "按指标关键词归组，未发现同名指标多取值候选冲突")

    # 单位大小写与空格
    for b in blocks:
        if b["kind"] == "p":
            texts = [b["text"]]
        elif b["kind"] == "tbl":
            texts = [" ".join(" ".join(r)) for r in b["rows"]]
        else:
            continue
        for t in texts:
            for m in re.finditer(r"\d\s*(GHZ|HZ|DBM|DB|KHZ|MHZ|MB|KB)\b", t):
                rep.add("P1", "计量单位", loc(b), clip(t[max(0, m.start() - 15):m.end() + 10], 60),
                        "计量单位大小写规范且数值与单位间留半角空格",
                        "改为正确大小写（GHz/Hz/dBm/dB/kHz/MHz）并在数值与单位间加空格")

    # 百分比合计检查（表格内）
    for b in blocks:
        if b["kind"] != "tbl":
            continue
        for ri, row in enumerate(b["rows"]):
            pcts = [float(x.strip().rstrip("%")) for x in row if re.fullmatch(r"\d+(?:\.\d+)?%", x.strip())]
            if len(pcts) >= 3 and 98.0 <= sum(pcts) <= 102.0 and abs(sum(pcts) - 100.0) > 0.3:
                rep.add("P1", "数据一致性", "表格/第%d块/第%d行" % (b["idx"], ri + 1),
                        "百分比合计 %.2f%%" % sum(pcts), "分类占比合计为 100%（四舍五入误差 ≤0.2 个百分点）",
                        "核对各项数值与合计口径")
    rep.todo("数据一致性", "人工核对图坐标/图例中的数字、混淆矩阵与样本总数自洽性、百分点与百分比表述区分、同一指标不同实验条件的合理性")


def check_manual(rep):
    rep.todo("检测红线", "核对查重系统报告：总文字复制比 ≤25%、校内互检 ≤25%、AI 特征值 ≤25%、段落复制比 ≤35%；评优另需总复制比 <10% 且段落 <20%")
    rep.todo("诚信与归档", "核对诚信承诺书本人手写签名与日期、13 项过程材料齐全、送审版匿名脱敏")
    rep.todo("当届模板", "核对当届教务处通知与人工智能学院下发的最新模板及细则；2027 届及以后以新通知为准")
    rep.todo("终版一致", "导出 PDF 后核对目录页码、图表公式、分页与 Word 完全一致")


# ---------------------------------------------------------------------------
# PDF 辅助（目录页码）
# ---------------------------------------------------------------------------
def pdf_hint(rep, pdf_path):
    if not pdf_path or not Path(pdf_path).exists():
        return
    exe = shutil.which("pdftotext")
    if not exe:
        rep.todo("目录页码", "已提供 PDF 但未找到 pdftotext，目录页码需人工核对")
        return
    out = subprocess.run([exe, "-layout", str(pdf_path), "-"], capture_output=True)
    text = out.stdout.decode("utf-8", errors="replace")
    pages = text.split("\f")
    rep.todo("目录页码", "已读取 PDF（%d 页），抽查第 1 章首页、参考文献首页、附录首页与目录页码是否逐条一致" % max(1, len(pages) - 1))


# ---------------------------------------------------------------------------
# 报告输出
# ---------------------------------------------------------------------------
def render_markdown(rep, pdf_path=None):
    p0, p1, p2 = rep.counts()
    lines = [
        "# 本科毕业论文完整稿核查报告",
        "",
        "- 核查对象：`%s`" % rep.docx,
    ]
    if rep.source_note:
        lines.append("- 输入说明：%s" % rep.source_note)
    lines += [
        "- 核查口径：宁波大学人工智能学院计算机科学与技术、智能科学与技术专业本科毕业论文规范（以当届学院细则为准）",
        "- 生成时间：%s" % datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "",
        "## 一、核查总览",
        "",
        "| 分级 | 数量 | 说明 |",
        "|---|---:|---|",
        "| P0 硬性红线 | %d | 必须整改后方可提交 |" % p0,
        "| P1 规范不符 | %d | 明确违反格式或语言规范 |" % p1,
        "| P2 建议优化 | %d | 建议改进项 |" % p2,
        "| 机器通过项 | %d | 自动核查未发现问题 |" % len(rep.passed),
        "| 人工复核项 | %d | 机器无法判定，须人工确认 |" % len(rep.manual),
        "",
        "结论：%s" % ("存在 P0 级问题，**暂不可提交**，须先完成 P0 整改。" if p0 else
                     ("无 P0 级问题，建议完成 P1 整改与全部人工复核后提交。" if p1 else
                      "自动核查未发现 P0/P1 问题，完成人工复核后即可提交。")),
        "",
    ]
    for level, title in (("P0", "二、P0 硬性红线"), ("P1", "三、P1 规范不符"), ("P2", "四、P2 建议优化")):
        items = [x for x in rep.issues if x["level"] == level]
        lines += ["## %s（%d 项）" % (title, len(items)), ""]
        if not items:
            lines += ["无。", ""]
            continue
        lines += ["| # | 类别 | 位置 | 原文/现象 | 依据 | 整改建议 |",
                  "|---:|---|---|---|---|---|"]
        for i, x in enumerate(items, 1):
            cells = [str(i), x["category"], x["location"], x["excerpt"], x["rule"], x["suggestion"]]
            cells = [c.replace("|", "｜").replace("\n", " ") for c in cells]
            lines.append("| " + " | ".join(cells) + " |")
        lines.append("")
    lines += ["## 五、机器通过项", ""]
    lines += ["- %s：%s" % (x["category"], x["detail"]) for x in rep.passed] or ["- 无"]
    lines += ["", "## 六、人工复核清单（必须逐项确认）", ""]
    lines += ["- [ ] **%s**：%s" % (x["category"], x["detail"]) for x in rep.manual]
    lines += ["", "---", "",
              "说明：本报告由 `nbusai-thesis-check` 自动核查生成，仅覆盖确定性规则；"
              "语义正确性、实验真实性、查重结果与当届学院细则须由作者与指导教师最终把关。", ""]
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser(description="本科毕业论文完整稿自动核查")
    ap.add_argument("--docx", help="论文 .docx 路径（优先，可精确核查版式）")
    ap.add_argument("--pdf", help="论文 PDF 路径；单独提供时进入 PDF 模式，与 --docx 同提供时作辅助核对")
    ap.add_argument("--output", help="Markdown 报告输出路径")
    ap.add_argument("--json", help="JSON 结果输出路径")
    args = ap.parse_args()
    if not args.docx and not args.pdf:
        ap.error("至少提供 --docx 或 --pdf 之一")

    custom_colo, custom_metrics = read_custom_rules()
    pdf_mode = not args.docx
    if pdf_mode:
        import pdf_adapter
        src = Path(args.pdf)
        if not src.exists():
            raise SystemExit("找不到文件：%s" % src)
        blocks, page_labels, meta = pdf_adapter.parse_pdf(src)
        classify_blocks(blocks)
        rep = Report(src)
        rep.source_note = "PDF 文本层解析（版式类项目见人工复核清单）"
        pdf_adapter.check_pdf_specific(rep, blocks, page_labels, meta, src)
    else:
        docx = Path(args.docx)
        if not docx.exists():
            raise SystemExit("找不到文件：%s" % docx)
        with zipfile.ZipFile(docx) as z:
            doc_xml = z.read("word/document.xml").decode("utf-8")
        blocks = classify_blocks(parse_blocks(doc_xml))
        sections = parse_sections_from_xml(doc_xml)
        rep = Report(docx)
        check_page_setup(rep, sections)
        check_body_fonts(rep, blocks)
        check_spacing(rep, blocks)

    check_headings(rep, blocks, pdf_mode=pdf_mode)
    check_abstract(rep, blocks)
    check_captions_and_refs(rep, blocks, pdf_mode=pdf_mode)
    check_references(rep, blocks)
    check_colloquial(rep, blocks, custom_colo)
    check_consistency(rep, blocks, custom_metrics)
    check_manual(rep)
    if not pdf_mode:
        pdf_hint(rep, args.pdf)

    md = render_markdown(rep, args.pdf)
    src = Path(args.docx) if args.docx else Path(args.pdf)
    out_md = Path(args.output) if args.output else src.with_name(src.stem + "-核查报告.md")
    out_md.write_text(md, encoding="utf-8")
    if args.json:
        payload = {
            "source": str(src), "mode": "pdf" if pdf_mode else "docx",
            "counts": dict(zip(("P0", "P1", "P2"), rep.counts())),
            "issues": rep.issues, "passed": rep.passed, "manual": rep.manual,
        }
        Path(args.json).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    p0, p1, p2 = rep.counts()
    print("核查完成：P0=%d，P1=%d，P2=%d，通过项=%d，人工复核=%d" %
          (p0, p1, p2, len(rep.passed), len(rep.manual)))
    print("报告已写入：%s" % out_md)


if __name__ == "__main__":
    main()

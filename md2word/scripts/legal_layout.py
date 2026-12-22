#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""md2word 法律文书结构识别扩展（由配置 legal_layout.enabled 控制，legal 与 minimal 预设默认开启）。

解决的问题（此前全部按正文两端对齐 + 首行缩进 24pt）：
  1. 抬头（标题之后、正文之前：`致：XX公司` / `尊敬的XX：` / `XX公司：`）→ 加粗、左对齐顶格、首行缩进 0；
  2. 受理机关/受文单位（`此致` 下一行）→ 左对齐顶格、首行缩进 0；
  3. 落款（文末连续的机构名/律所名、人员署名、日期、盖章行、联系方式）→ 整块右对齐、无缩进，
     并在落款首行前补充空行（默认 2 行）。

所有判定只在"头部位置"或"文末连续块"内进行，不做全文逐行关键词匹配，避免误伤正文与文首当事人行。
"""

import re

from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

# ── 角色/机构/日期判定（与「标准格式转换」技能保持同一口径）────────────────────
PARTY_ROLES = (
    r"控告人|被控告人|原告|被告|上诉人|被上诉人|申请人|被申请人|答辩人|"
    r"再审申请人|再审被申请人|异议人|第三人|申请执行人|被执行人|"
    r"异议申请人|复议申请人|案外人|利害关系人|"
    r"委托诉讼代理人|法定代表人|具状人|起诉人|申诉人|被申诉人|"
    r"原审原告|原审被告|原审第三人|申请再审人|被申请再审人|"
    r"附带民事诉讼原告|附带民事诉讼被告|自诉人|被害人|"
    r"辩护人|诉讼代理人|法定代理人|负责人|经营者"
)

SIG_ROLE_PREFIXES = (
    "具状人", "答辩人", "申请人", "被申请人", "上诉人", "被上诉人", "控告人",
    "起诉人", "申诉人", "异议人", "复议申请人", "申请执行人", "被执行人",
    "委托诉讼代理人", "法定代理人", "法定代表人", "委托代理人", "代理人",
    "辩护人", "经办人", "联系人", "出具人", "承诺人", "声明人", "签字人",
    "签署人", "律师", "审判长", "审判员", "书记员",
)

ORG_SUFFIX_RE = re.compile(
    r"(律师事务所|会计师事务所|税务师事务所|事务所|有限责任公司|股份有限公司|"
    r"有限公司|公司|集团|中心|银行|研究院|研究所|设计院|医院|大学|学院|学校|"
    r"协会|学会|基金会|工作室|经营部|商行|个体工商户)$"
)

SIG_CONTACT_PREFIXES = (
    "地址：", "地址:", "联系电话：", "联系电话:", "电话：", "电话:",
    "传真：", "传真:", "邮编：", "邮编:", "邮政编码：", "邮政编码:",
    "邮箱：", "邮箱:", "电子邮箱：", "电子邮箱:", "网址：", "网址:",
)

SEAL_MARKERS = (
    "（盖章）", "(盖章)", "（签章）", "(签章)", "（签字）", "(签字)",
    "（签名）", "(签名)", "（公章）", "(公章)",
)

DATE_PATTERNS = (
    re.compile(r"^\d{4}\s*年\s*(?:\d{1,2})?\s*月\s*(?:\d{1,2})?\s*日?$"),
    re.compile(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}$"),
    re.compile(r"^日期[：:]\s*\d{4}\s*年.*$"),
    re.compile(
        r"^[二〇○零一二三四五六七八九十]{4}年\s*[一二三四五六七八九十〇零]{0,2}\s*月"
        r"\s*[一二三四五六七八九十〇零]{0,3}\s*日?$"
    ),
)

SALUTATION_TARGET_KEYWORDS = (
    "公司", "集团", "中心", "事务所", "银行", "医院", "学校", "大学", "学院",
    "委员会", "法院", "检察院", "公安局", "分局", "支队", "大队", "管理局",
    "人民政府", "政府", "协会", "基金会", "研究院", "研究所", "工作室",
    "先生", "女士", "阁下", "本人", "各位",
)

HEADING_RE = re.compile(r"^(#{1,6})\s+(.*)$")
BULLET_RE = re.compile(r"^([-*+]|\d+\.)\s+")
IMAGE_RE = re.compile(r"^!\[([^\]]*)\]\((.+)\)$")
TABLE_ROW_HINT = re.compile(r"^\|.*\|")


def strip_md(text):
    """去掉行内 markdown 强调标记，返回纯文本"""
    t = re.sub(r"\*{1,3}(.+?)\*{1,3}", r"\1", text or "")
    t = re.sub(r"_{1,3}(.+?)_{1,3}", r"\1", t)
    return t.strip()


def is_date_line(text):
    t = strip_md(text)
    if not t or len(t) > 30:
        return False
    return any(p.match(t) for p in DATE_PATTERNS)


def is_signature_like(text):
    """判断单行是否像落款行（调用方保证只在文末连续块中调用）"""
    t = strip_md(text)
    if not t:
        return False
    if is_date_line(t):
        return True
    if any(mark in t for mark in SEAL_MARKERS) and len(t) <= 50:
        return True
    if t.startswith(SIG_CONTACT_PREFIXES) and len(t) <= 60:
        return True
    for p in SIG_ROLE_PREFIXES:
        if t.startswith(p):
            rest = t[len(p):]
            if (re.match(r"^[一二三四五六七八九十]*\s*[：:\s]", rest)
                    or re.match(r"^[一二三四五六七八九十]*$", rest)):
                if len(t) <= 45:
                    return True
    # 通用"XX律师："/"代理律师（签字）："等署名行
    if len(t) <= 45 and re.match(
            r"^[\u4e00-\u9fa5]{0,8}(律师|代理人|辩护人|经办人|联系人)[一二三四五六七八九十]*\s*"
            r"(（[^）]{1,6}）)?\s*[：:]",
            t):
        return True
    # 机构署名行：以机构后缀结尾的短行（排除当事人行与带标点正文）
    if len(t) <= 45 and not t.endswith(("。", "！", "？", "；")):
        if re.match(r"^(" + PARTY_ROLES + r")[一二三四五六七八九十]*\s*[：:]", t):
            return False
        tail = t.split("：")[-1].split(":")[-1].strip()
        if ORG_SUFFIX_RE.search(tail):
            return True
    return False


def is_salutation(text):
    """判断单行是否像抬头（受文对象/称谓）"""
    t = strip_md(text)
    if not t or len(t) > 40:
        return False
    if re.match(r"^(致函?|敬致|谨致)\s*[：:]", t):
        return True
    if re.match(r"^(致|敬致)\s+\S+", t):
        return True
    if re.match(r"^(尊敬的|敬爱的).{0,30}[：:，,]$", t):
        return True
    if re.match(r"^(" + PARTY_ROLES + r")", t):
        return False
    if t.endswith(("：", ":")) and 2 <= len(t) <= 30 and not re.search(r"[。；，、！？]", t):
        if any(k in t for k in SALUTATION_TARGET_KEYWORDS):
            return True
    return False


def is_authority_line(text):
    """判断是否为法院等受理机关行"""
    t = strip_md(text)
    return any(kw in t for kw in ["公安局", "人民法院", "人民检察院", "仲裁委员会", "监察委员会"])


def looks_like_addressee(text):
    """此致下一行的受文单位：短行、无句内标点（不限法院等机关，含公司/个人）"""
    t = strip_md(text).strip().rstrip("：:")
    if not t or t == "此致" or len(t) > 35:
        return False
    if re.search(r"[。；！？，,]", t):
        return False
    return True


# ── 行类型扫描（复刻 md2word 主循环的块级语法优先级）────────────────────────────

def _scan_nodes(lines):
    """返回与 lines 等长的节点列表：(kind, text)。
    kind: 'blank' / 'other'（代码、表格、列表、HTML、图片、分割线等）/
          'heading1' / 'heading_other' / 'plain'（普通段落行）
    """
    nodes = []
    in_fence = False
    in_svg = False
    in_html_table = False
    html_block_close = None

    for raw in lines:
        s = (raw or "").strip()
        if in_fence:
            nodes.append(("other", s))
            if s.startswith("```"):
                in_fence = False
            continue
        if in_svg:
            nodes.append(("other", s))
            if "</svg>" in s.lower():
                in_svg = False
            continue
        if in_html_table:
            nodes.append(("other", s))
            if "</table>" in s.lower():
                in_html_table = False
            continue
        if html_block_close:
            nodes.append(("other", s))
            if html_block_close in s.lower():
                html_block_close = None
            continue
        if not s:
            nodes.append(("blank", ""))
            continue
        # 代码围栏 / Mermaid
        if s.startswith("```"):
            in_fence = True
            nodes.append(("other", s))
            continue
        # 内联 SVG
        if s.startswith("<svg"):
            nodes.append(("other", s))
            if "</svg>" not in s.lower():
                in_svg = True
            continue
        # HTML 表格 / HTML 块
        if "<table>" in s.lower():
            nodes.append(("other", s))
            if "</table>" not in s.lower():
                in_html_table = True
            continue
        m = re.match(r"^<(div|p|span|section|article)\b([^>]*)>", s, re.IGNORECASE)
        if m:
            tag = m.group(1).lower()
            close = f"</{tag}>"
            nodes.append(("other", s))
            if close not in s.lower():
                html_block_close = close
            continue
        # 全书内部章间边界 marker
        if "MD2WORD_INTERNAL_CHAPTER_BREAK" in s:
            nodes.append(("other", s))
            continue
        # 分割线
        if s in ("---", "***", "___"):
            nodes.append(("other", s))
            continue
        # 表格行
        if TABLE_ROW_HINT.match(s) or "|" in s:
            nodes.append(("other", s))
            continue
        # 列表 / 引用 / 图片
        if s.startswith(("- [ ]", "- [x]", "- [X]", ">")) or BULLET_RE.match(s):
            nodes.append(("other", s))
            continue
        if IMAGE_RE.match(s):
            nodes.append(("other", s))
            continue
        # 标题
        hm = HEADING_RE.match(s)
        if hm:
            level = len(hm.group(1))
            kind = "heading1" if level == 1 else "heading_other"
            nodes.append((kind, hm.group(2).strip()))
            continue
        nodes.append(("plain", s))
    return nodes


def analyze_legal_lines(lines):
    """扫描 Markdown 行，返回提前识别出的法律文书结构行号集合。
    返回 {"salutation": set, "authority": set, "signature": set, "first_signature": int|None}
    """
    nodes = _scan_nodes(lines)
    salutation = set()
    authority = set()
    signature = set()

    # 1) 抬头：一级标题（若存在）之后、正文之前的前 2 条普通段落
    first_h1 = next((k for k, nd in enumerate(nodes) if nd[0] == "heading1"), None)
    start = first_h1 + 1 if first_h1 is not None else 0
    checked = 0
    for k in range(start, len(nodes)):
        kind, text = nodes[k]
        if kind == "blank":
            continue
        if kind != "plain":
            break
        if is_salutation(text):
            salutation.add(k)
            break
        checked += 1
        if checked >= 2:
            break

    # 2) 受理机关/受文单位：仅认"此致"之后紧邻的第一条非空普通段落
    for k, (kind, text) in enumerate(nodes):
        if kind == "plain" and strip_md(text) == "此致":
            j = k + 1
            while j < len(nodes) and nodes[j][0] == "blank":
                j += 1
            if j < len(nodes) and nodes[j][0] == "plain":
                t = strip_md(nodes[j][1])
                if is_authority_line(t) or looks_like_addressee(t):
                    authority.add(j)

    # 3) 落款：从文末向前扫描连续落款块（遇到正文 / 此致 / 受文单位 / 非普通段落即停）
    for k in range(len(nodes) - 1, -1, -1):
        kind, text = nodes[k]
        if kind == "blank":
            continue
        if kind != "plain":
            break
        if k in authority:
            break
        t = strip_md(text)
        if t == "此致":
            break
        if is_signature_like(t):
            signature.add(k)
        else:
            break

    return {
        "salutation": salutation,
        "authority": authority,
        "signature": signature,
        "first_signature": min(signature) if signature else None,
    }


def apply_legal_block_format(paragraph, block_type, salutation_bold=True):
    """对已应用正文/标题格式的段落覆盖抬头/受文单位/落款版式"""
    from docx.shared import Pt

    pf = paragraph.paragraph_format
    if block_type in ("salutation", "authority"):
        # 左对齐顶格：不缩进（禁止首行缩进 2 字符）
        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
        pf.first_line_indent = Pt(0)
        pf.left_indent = Pt(0)
        if block_type == "salutation" and salutation_bold:
            for r in paragraph.runs:
                r.bold = True
    elif block_type == "signature":
        # 落款：整块右对齐，无缩进
        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
        pf.first_line_indent = Pt(0)
        pf.left_indent = Pt(0)


def verify_legal_layout(docx_path, salutation_bold=True):
    """产出后自检：标题居中 / 抬头加粗顶格 / 受文单位顶格 / 落款右对齐且前空两行，并打印报告"""
    from docx import Document

    doc = Document(docx_path)
    all_paras = doc.paragraphs
    paras = [p for p in all_paras if p.text.strip()]
    problems = []

    def indent_pt(p):
        v = p.paragraph_format.first_line_indent
        return v.pt if v is not None else 0.0

    print("🔎 版式自检：")
    if paras:
        title = paras[0]
        ok_center = title.alignment == WD_PARAGRAPH_ALIGNMENT.CENTER
        print(f"  大标题: 「{title.text.strip()[:30]}」 居中={'✅' if ok_center else '❌'}")
        if not ok_center:
            problems.append(f"大标题未居中：{title.text.strip()[:20]}")

    # 抬头：标题后的第一个非空段落若符合抬头特征，必须左对齐 + 首行缩进 0 + 加粗
    if len(paras) > 1 and is_salutation(paras[1].text):
        sp = paras[1]
        fi = indent_pt(sp)
        ok_align = sp.alignment == WD_PARAGRAPH_ALIGNMENT.LEFT and abs(fi) < 0.1
        text_runs = [r for r in sp.runs if r.text.strip()]
        ok_bold = (all(bool(r.bold) for r in text_runs) if text_runs else True) if salutation_bold else True
        ok = ok_align and ok_bold
        print(f"  抬头: 「{sp.text.strip()[:30]}」 顶格={'✅' if ok_align else '❌'} "
              f"加粗={'✅' if ok_bold else '❌'} (align={sp.alignment}, 首行缩进={fi:.1f}pt)")
        if not ok:
            problems.append(f"抬头未顶格/未加粗：{sp.text.strip()[:20]}")

    # 受文单位：此致下一行
    authority_para = None
    for idx, p in enumerate(paras):
        if strip_md(p.text) == "此致":
            if idx + 1 < len(paras):
                authority_para = paras[idx + 1]
            break
    if authority_para is not None:
        fi = indent_pt(authority_para)
        ok = authority_para.alignment == WD_PARAGRAPH_ALIGNMENT.LEFT and abs(fi) < 0.1
        print(f"  受文单位（此致下一行）: 「{authority_para.text.strip()[:30]}」 顶格={'✅' if ok else '❌'}")
        if not ok:
            problems.append(f"受文单位未顶格：{authority_para.text.strip()[:20]}")

    # 落款：文末连续落款行整块右对齐、无缩进，且落款首段之前至少空两行
    sig_paras = []
    for p in reversed(paras):
        if p is authority_para or strip_md(p.text) == "此致":
            break
        if is_signature_like(p.text) or p.alignment == WD_PARAGRAPH_ALIGNMENT.RIGHT:
            sig_paras.append(p)
            if p.alignment != WD_PARAGRAPH_ALIGNMENT.RIGHT or abs(indent_pt(p)) > 0.1:
                problems.append(f"落款未右对齐或无缩进：{p.text.strip()[:30]}")
        else:
            break
    sig_paras.reverse()
    if sig_paras:
        sig_idx = next((i for i, p in enumerate(all_paras) if p._p is sig_paras[0]._p), -1)
        blank_count = 0
        k = sig_idx - 1
        while k >= 0 and not all_paras[k].text.strip():
            blank_count += 1
            k -= 1
        ok_gap = blank_count >= 2
        print(f"  落款（右对齐，{len(sig_paras)} 段）: " + " / ".join(p.text.strip() for p in sig_paras)
              + f" ｜ 落款前空行={blank_count} {'✅' if ok_gap else '❌'}")
        if not ok_gap:
            problems.append(f"落款前未空两行（当前连续空段 {blank_count} 个）")
    else:
        print("  落款: （未检出，若文档应有落款请检查源文末尾格式）")

    if problems:
        print("  ⚠️ 自检发现问题：")
        for x in problems:
            print("    - " + x)
    else:
        print("  ✅ 关键版式检查通过（标题居中 / 抬头加粗顶格 / 受文单位顶格 / 落款右对齐且前空两行）")
    return problems

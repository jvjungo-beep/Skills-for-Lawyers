#!/usr/bin/env python3
"""
md2word 占位符填充脚本（迁移自 ly-legalformatter，见 skills-archive-20260912）

用法:
    python3 fill_template.py --template <模板.docx> --fields <字段.json> --output <输出.docx>
    python3 fill_template.py --template <模板.docx> --inspect          # 打印模板占位符清单
    python3 fill_template.py --template <模板.docx> --fields <字段.json> --output <输出.docx> \
        --strict --required 收函方名称,承办律师姓名

字段 JSON 格式:
    {"字段名1": "字段值1", "字段名2": "字段值2", ...}

行为:
    1. 扫描模板正文、表格（含嵌套）、页眉、页脚中所有 {{字段名}} 占位符。
    2. 用 JSON 中对应字段值替换；多行值按段落拆分写入。
    3. 未提供值的占位符清空（删除标记文字）。
    4. 自检：输出文件可被 python-docx 重新打开；统计填充覆盖率与残留占位符。

注意:
    - 不修改模板文件本身，所有操作在内存副本上进行。
    - 占位符可能被 Word 切分到多个 run，本脚本只把"含占位符的 run"拼接替换后
      写回第一个含占位符的 run（保留其格式），绝不合并整段塞进首 run。
    - 无占位符的模板（结构套打场景）不走本脚本，见 references/fill-template-guide.md。
"""

import argparse
import copy
import json
import re
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.oxml.ns import qn
except ImportError:
    sys.stderr.write(
        "[ERROR] python-docx 未安装，请执行: pip install python-docx\n"
    )
    sys.exit(2)


PLACEHOLDER_RE = re.compile(r"\{\{([^{}]+)\}\}")


def replace_in_paragraph(paragraph, fields):
    """
    替换段落内的占位符。

    关键约束（防"整段被加粗/格式被污染"）：
      - 只处理"含占位符"的 run（文本含 {{ 或 }} 的 run），把它们的文本拼接、替换后
        写回**第一个含占位符的 run**（保留该 run 原有格式），其余含占位符 run 清空；
      - 不含占位符的 run 一律原样保留（文字和格式都不动）。
      绝不把整段文本合并后塞进第一个 run——那会让整段继承第一个 run 的格式。

    多行字段值按 \\n 拆成多段：第一段写入当前 run，其余段落复制该 run 的格式插入。
    """
    if not paragraph.runs:
        # 无 run 的空段落（少见），直接处理 paragraph 的纯文本
        text = paragraph.text
        if not PLACEHOLDER_RE.search(text):
            return
        new_text = _replace_text(text, fields)
        if "\n" in new_text:
            lines = new_text.split("\n")
            paragraph.add_run(lines[0])
            for line in lines[1:]:
                _insert_paragraph_after(paragraph._p, line)
        else:
            paragraph.add_run(new_text)
        return

    # 只挑出"含占位符"的 run（占位符可能被 Word 拆到多个 run）
    involved = [r for r in paragraph.runs if "{{" in r.text or "}}" in r.text]
    if not involved:
        return

    joined = "".join(r.text for r in involved)
    if not PLACEHOLDER_RE.search(joined):
        return

    new_text = _replace_text(joined, fields)

    # 格式参考 run = 第一个含占位符的 run（字段值继承占位符所在位置的格式）
    fmt_run = involved[0]
    anchor_p = fmt_run._r.getparent()  # w:p 段落元素

    if "\n" in new_text:
        lines = new_text.split("\n")
        fmt_run.text = lines[0]
        for run in involved[1:]:
            run.text = ""
        # 其余行作为新段落插入（逆序插入以保持顺序），格式复制自 fmt_run
        for line in reversed(lines[1:]):
            _insert_paragraph_after(anchor_p, line, fmt_run=fmt_run)
    else:
        fmt_run.text = new_text
        for run in involved[1:]:
            run.text = ""


def _replace_text(text, fields):
    """对 text 做占位符替换。未提供值的占位符清空。"""
    def repl(m):
        name = m.group(1).strip()
        return fields.get(name, "")
    return PLACEHOLDER_RE.sub(repl, text)


def _insert_paragraph_after(anchor_p, text, fmt_run=None):
    """在 anchor_p（w:p 元素）之后插入一个新段落，文字为 text。

    - 段落属性 pPr 复制自 anchor_p；
    - run 属性 rPr 复制自 fmt_run（若给出），否则复制 anchor_p 第一个 run。
    """
    new_p = anchor_p.makeelement(qn("w:p"), {})
    pPr = anchor_p.find(qn("w:pPr"))
    if pPr is not None:
        new_p.append(copy.deepcopy(pPr))
    new_r = new_p.makeelement(qn("w:r"), {})
    if fmt_run is not None and fmt_run._r is not None:
        rPr = fmt_run._r.find(qn("w:rPr"))
        if rPr is not None:
            new_r.append(copy.deepcopy(rPr))
    else:
        first_r = anchor_p.find(qn("w:r"))
        if first_r is not None:
            rPr = first_r.find(qn("w:rPr"))
            if rPr is not None:
                new_r.append(copy.deepcopy(rPr))
    new_t = new_r.makeelement(qn("w:t"), {})
    new_t.set(qn("xml:space"), "preserve")
    new_t.text = text
    new_r.append(new_t)
    new_p.append(new_r)
    anchor_p.addnext(new_p)
    return new_p


def process_table(table, fields):
    """遍历表格所有单元格，替换其中的占位符。"""
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_in_paragraph(paragraph, fields)
            # 嵌套表格
            for nested in cell.tables:
                process_table(nested, fields)


def process_section_parts(parts, fields):
    """处理页眉/页脚等 section parts 的段落与表格。"""
    for part in parts:
        # 段落
        for paragraph in part.paragraphs:
            replace_in_paragraph(paragraph, fields)
        # 表格
        for table in part.tables:
            process_table(table, fields)


def collect_placeholders(doc):
    """收集文档中所有占位符字段名（去重，保序）。"""
    seen = []

    def scan_text(text):
        for m in PLACEHOLDER_RE.finditer(text):
            name = m.group(1).strip()
            if name not in seen:
                seen.append(name)

    # 正文段落
    for p in doc.paragraphs:
        scan_text(p.text)
    # 正文表格
    def scan_table(tbl):
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    scan_text(p.text)
                for nt in cell.tables:
                    scan_table(nt)
    for t in doc.tables:
        scan_table(t)
    # 页眉页脚
    for section in doc.sections:
        for part in [section.header, section.footer, section.first_page_header,
                     section.first_page_footer, section.even_page_header, section.even_page_footer]:
            try:
                for p in part.paragraphs:
                    scan_text(p.text)
            except Exception:
                pass
    return seen


def main():
    parser = argparse.ArgumentParser(
        description="md2word 占位符填充脚本"
    )
    parser.add_argument("--template", required=True, help="模板 .docx 路径")
    parser.add_argument("--fields", help="字段 JSON 文件路径")
    parser.add_argument("--output", help="输出 .docx 路径")
    parser.add_argument("--inspect", action="store_true",
                        help="只打印模板中的占位符清单后退出（不需要 --fields/--output）")
    parser.add_argument("--strict", action="store_true",
                        help="严格模式：--required 指定的字段缺失时报错退出")
    parser.add_argument("--required", default="",
                        help="必须字段名列表，逗号分隔（配合 --strict 使用）")
    args = parser.parse_args()

    template_path = Path(args.template).expanduser().resolve()

    if not template_path.exists():
        sys.stderr.write(f"[ERROR] 模板文件不存在: {template_path}\n")
        sys.exit(1)

    # 打开模板（不修改原文件，python-docx 默认就是内存操作）
    doc = Document(str(template_path))

    # 收集模板中的所有占位符
    template_placeholders = collect_placeholders(doc)

    # --inspect：打印占位符清单后退出
    if args.inspect:
        print(f"模板: {template_path.name}")
        print(f"占位符总数: {len(template_placeholders)}")
        if template_placeholders:
            print("占位符清单:")
            for name in template_placeholders:
                print(f"  - {name}")
        else:
            print("[WARN] 模板中未发现任何 {{字段}} 占位符。")
            print("       无占位符的模板应走结构套打模式，见 references/fill-template-guide.md。")
        return

    if not args.fields or not args.output:
        sys.stderr.write("[ERROR] 填充模式需要 --fields 和 --output 参数。\n")
        sys.exit(1)

    fields_path = Path(args.fields).expanduser().resolve()
    output_path = Path(args.output).expanduser().resolve()

    if not fields_path.exists():
        sys.stderr.write(f"[ERROR] 字段 JSON 文件不存在: {fields_path}\n")
        sys.exit(1)

    # 读取字段
    try:
        with open(fields_path, "r", encoding="utf-8") as f:
            fields = json.load(f)
    except json.JSONDecodeError as e:
        sys.stderr.write(f"[ERROR] 字段 JSON 解析失败: {e}\n")
        sys.exit(1)

    if not isinstance(fields, dict):
        sys.stderr.write("[ERROR] 字段 JSON 顶层必须是对象 {{...}}\n")
        sys.exit(1)

    if not template_placeholders:
        sys.stderr.write(
            "[WARN] 模板中未发现任何 {{字段}} 占位符。\n"
            "若模板无占位符，应走结构套打模式而非本脚本（见 references/fill-template-guide.md）。\n"
        )

    # 严格模式：检查 --required 指定的字段是否提供
    if args.strict:
        required_names = [n.strip() for n in args.required.split(",") if n.strip()]
        missing_required = [name for name in required_names
                            if name not in fields or not fields.get(name, "").strip()]
        if missing_required:
            sys.stderr.write(f"[ERROR] 严格模式：必须字段缺失:\n")
            for name in missing_required:
                sys.stderr.write(f"  - {name}\n")
            sys.stderr.write("请补充必须字段后重试，或去掉 --strict 参数。\n")
            sys.exit(5)
        print(f"[INFO] 严格模式检查通过：{len(required_names)} 个必须字段全部已提供")

    # 替换正文段落
    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph, fields)

    # 替换正文表格
    for table in doc.tables:
        process_table(table, fields)

    # 替换页眉页脚
    for section in doc.sections:
        for part in [section.header, section.footer, section.first_page_header,
                     section.first_page_footer, section.even_page_header, section.even_page_footer]:
            try:
                process_section_parts([part], fields)
            except Exception:
                pass

    # 保存输出
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))

    # 自检：重新打开输出文件
    try:
        check_doc = Document(str(output_path))
    except Exception as e:
        sys.stderr.write(f"[ERROR] 输出文件无法重新打开，可能损坏: {e}\n")
        sys.exit(3)

    # 统计残留占位符
    residual = collect_placeholders(check_doc)

    # 统计填充覆盖率
    filled = [name for name in template_placeholders if name in fields and fields[name]]
    missing = [name for name in template_placeholders if name not in fields or not fields[name]]

    print("=" * 60)
    print("填充完成报告")
    print("=" * 60)
    print(f"模板: {template_path.name}")
    print(f"输出: {output_path}")
    print(f"模板占位符总数: {len(template_placeholders)}")
    print(f"已填充字段数: {len(filled)}")
    print(f"未填充字段数: {len(missing)}")
    if missing:
        print("未填充字段列表:")
        for name in missing:
            print(f"  - {name}")
    print(f"残留占位符数（应为 0）: {len(residual)}")
    if residual:
        print("残留占位符列表:")
        for name in residual:
            print(f"  - {name}")
        sys.stderr.write("[ERROR] 仍存在残留占位符，请检查字段抽取是否完整。\n")
        sys.exit(4)
    print("=" * 60)
    print("[OK] 自检通过")


if __name__ == "__main__":
    main()

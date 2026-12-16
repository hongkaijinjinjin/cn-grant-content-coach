#!/usr/bin/env python3
"""基金申请书初稿启发式自检。

只检查可计算信号，不判断学术质量，不替代官方系统校验。
支持 .txt/.md 与 .docx；旧版 .doc 请先另存为 .docx。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from dataclasses import asdict, dataclass
from pathlib import Path
from xml.etree import ElementTree as ET

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

SECTIONS = {
    "nsfc": ["立项依据", "研究内容", "研究基础"],
    "nssfc": ["选题说明", "选题依据", "研究内容", "创新之处", "预期成果", "参考文献"],
    "onsep": ["选题说明", "选题依据", "研究内容", "创新之处", "预期成果", "参考文献"],
    "postdoc": ["选题依据", "研究内容", "研究方案", "特色与创新之处", "研究计划及预期成果", "研究基础"],
    "general": ["立项依据", "研究内容", "研究方案", "创新", "预期成果", "研究基础"],
}

POSTDOC_LIMITS = {
    "选题依据": 1000,
    "研究内容": 2000,
    "研究方案": 2000,
    "特色与创新之处": 1000,
    "研究计划及预期成果": 500,
    "研究基础": 1000,
}

WEAK_PATTERNS = [
    (r"国际领先|国内领先|填补国内外空白|填补国内空白", "绝对化领先/空白表述需要权威检索或直接证据，否则应降级或删除。"),
    (r"首次(?:提出|构建|发现|建立|研制)", "“首次”需要系统文献检索和最接近研究对比支持。"),
    (r"显著(?:提升|提高|改善|降低)", "效果判断需要数据、统计结果或明确的预期验证设计。"),
    (r"大量研究表明|众多学者认为|国内外研究广泛", "笼统综述应替换为具体研究脉络、来源和分歧。"),
    (r"研究基础扎实|团队结构合理|单位高度重视", "评价性表述应替换为具体成果、数据、平台、分工和可得资源。"),
    (r"具有重要的理论意义和现实意义", "意义句应落到具体理论增量、使用主体和应用场景。"),
]

PLACEHOLDER_PATTERNS = [
    r"【待补充[^】]*】", r"待补充", r"TODO", r"TBD", r"XXX+", r"xxx+", r"\[待填写[^\]]*\]", r"占位"
]


@dataclass
class Issue:
    severity: str
    code: str
    location: str
    message: str
    suggestion: str


def read_text(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix in {".txt", ".md", ".csv"}:
        return path.read_text(encoding="utf-8", errors="replace")
    if suffix == ".docx":
        with zipfile.ZipFile(path) as zf:
            xml = zf.read("word/document.xml")
        root = ET.fromstring(xml)
        paragraphs = []
        for para in root.iter(W_NS + "p"):
            texts = [node.text or "" for node in para.iter(W_NS + "t")]
            line = "".join(texts).strip()
            if line:
                paragraphs.append(line)
        return "\n".join(paragraphs)
    if suffix == ".doc":
        raise ValueError("旧版 .doc 不受支持，请用 Word 另存为 .docx 后重试。")
    raise ValueError(f"不支持的文件类型：{suffix}")


def chinese_count(text: str) -> int:
    return len(re.findall(r"[\u4e00-\u9fff]", text))


def line_no(text: str, pos: int) -> int:
    return text.count("\n", 0, pos) + 1


def find_heading_positions(text: str, titles: list[str]) -> dict[str, list[int]]:
    positions: dict[str, list[int]] = {title: [] for title in titles}
    lines = text.splitlines(keepends=True)
    offset = 0
    for line in lines:
        stripped = re.sub(r"^[\s\d一二三四五六七八九十（）()\.、:：-]+", "", line.strip())
        for title in titles:
            # 标题行或“标题：内容”开头；避免正文中偶然提到标题。
            if stripped == title or stripped.startswith(title) and len(stripped) <= len(title) + 30:
                positions[title].append(offset)
        offset += len(line)
    return positions


def section_text(text: str, title: str, all_positions: list[tuple[str, int]]) -> str | None:
    starts = [pos for name, pos in all_positions if name == title]
    if not starts:
        return None
    start = starts[-1]
    later = sorted(pos for name, pos in all_positions if pos > start and name != title)
    end = later[0] if later else len(text)
    return text[start:end]


def audit(text: str, project: str, anonymous: bool, forbidden_names: list[str], huoye: bool) -> list[Issue]:
    issues: list[Issue] = []

    placeholder_spans: list[tuple[int, int]] = []
    for pattern in PLACEHOLDER_PATTERNS:
        for match in re.finditer(pattern, text, flags=re.IGNORECASE):
            start, end = match.span()
            if any(old_start <= start and end <= old_end for old_start, old_end in placeholder_spans):
                continue
            placeholder_spans.append((start, end))
            issues.append(Issue(
                "P0", "PLACEHOLDER", f"第{line_no(text, start)}行",
                f"发现未完成占位符：{match.group(0)[:60]}",
                "提交前补齐事实或删除占位内容；不得保留模板提示。"
            ))

    for pattern, advice in WEAK_PATTERNS:
        for match in re.finditer(pattern, text):
            issues.append(Issue(
                "P2", "UNSUPPORTED_CLAIM", f"第{line_no(text, match.start())}行",
                f"可能缺少证据的表述：{match.group(0)}", advice
            ))

    titles = SECTIONS[project]
    positions_map = find_heading_positions(text, titles)
    all_positions: list[tuple[str, int]] = []
    for title, positions in positions_map.items():
        if not positions:
            issues.append(Issue(
                "P1", "MISSING_SECTION", "全文",
                f"未识别到建议栏目：{title}",
                "若当年官方模板使用近义标题或系统分字段填写，请人工确认；否则补齐该部分。"
            ))
        else:
            all_positions.extend((title, pos) for pos in positions)

    all_positions.sort(key=lambda x: x[1])

    if project == "postdoc":
        for title, limit in POSTDOC_LIMITS.items():
            sec = section_text(text, title, all_positions)
            if sec is None:
                continue
            count = chinese_count(sec)
            if count > limit:
                issues.append(Issue(
                    "P1", "SECTION_LIMIT", title,
                    f"该栏识别到约 {count} 个汉字，超过常见限制 {limit} 字。",
                    "脚本可能把标题、提示语和下一标题前内容计入；请以系统字数统计为准并压缩重复背景。"
                ))
            elif count > limit * 0.9:
                issues.append(Issue(
                    "P3", "NEAR_LIMIT", title,
                    f"该栏识别到约 {count} 个汉字，接近 {limit} 字限制。",
                    "预留系统统计、标点、英文和图表说明占用空间。"
                ))

    if project in {"nssfc", "onsep"}:
        sec = section_text(text, "选题说明", all_positions)
        if sec is not None:
            count = chinese_count(sec)
            if count > 300:
                issues.append(Issue(
                    "P1", "XUANTI_300", "选题说明",
                    f"选题说明识别到约 {count} 个汉字，超过 300 字。",
                    "只保留具体问题、研究视角、核心概念和预期贡献；以官方系统统计为准。"
                ))
        if huoye:
            total = chinese_count(text)
            if total > 7000:
                issues.append(Issue(
                    "P1", "HUOYE_7000", "活页全文",
                    f"活页识别到约 {total} 个汉字，可能超过 7000 字（含图表等规则以官方为准）。",
                    "删除文献罗列、重复背景和过长参考文献；核对官方是否按字符、图表或页数统计。"
                ))

    if anonymous:
        names = [n.strip() for n in forbidden_names if n.strip()]
        common_identity = ["申请人姓名", "导师姓名", "所在单位", "设站单位", "合作导师"]
        for name in names + common_identity:
            if name in {"申请人姓名", "导师姓名", "所在单位", "设站单位", "合作导师"}:
                # 这些词可能是模板提示，只在没有被占位说明包裹时难以判断；降级为人工检查。
                continue
            start = 0
            while True:
                pos = text.find(name, start)
                if pos < 0:
                    break
                issues.append(Issue(
                    "P0", "ANONYMOUS_IDENTITY", f"第{line_no(text, pos)}行",
                    f"匿名稿中发现可能的身份词：{name}",
                    "按当年活页/项目信息规则删除或改为中性表述，并检查页眉页脚、图片、文件名和元数据。"
                ))
                start = pos + len(name)

    years = sorted(set(re.findall(r"20\d{2}\s*年", text)))
    if years:
        issues.append(Issue(
            "P3", "YEAR_MANUAL_CHECK", "全文",
            "识别到年份：" + "、".join(years[:20]),
            "人工核对研究期限、年度计划、项目起止时间和系统自动生成日期是否一致。"
        ))

    return issues


def render_markdown(path: Path, text: str, issues: list[Issue]) -> str:
    counts = {"P0": 0, "P1": 0, "P2": 0, "P3": 0}
    for issue in issues:
        counts[issue.severity] = counts.get(issue.severity, 0) + 1
    lines = [
        f"# 申请书自检报告：{path.name}",
        "",
        f"- 识别汉字数：约 {chinese_count(text)}",
        f"- 问题计数：P0 {counts['P0']}，P1 {counts['P1']}，P2 {counts['P2']}，P3 {counts['P3']}",
        "- 说明：本报告为启发式文本检查，不构成官方形式审查或学术评价。",
        "",
    ]
    if not issues:
        lines.append("未发现脚本覆盖的明显问题；仍需人工核对官方模板、事实证据、附件和系统字段。")
        return "\n".join(lines)

    for i, issue in enumerate(issues, 1):
        lines.extend([
            f"## {i}. [{issue.severity}] {issue.code}｜{issue.location}",
            f"- 发现：{issue.message}",
            f"- 建议：{issue.suggestion}",
            "",
        ])
    return "\n".join(lines)


def main() -> int:
    parser = argparse.ArgumentParser(description="基金申请书初稿启发式自检")
    parser.add_argument("file", help="初稿路径：.txt、.md 或 .docx")
    parser.add_argument("--project", choices=SECTIONS.keys(), default="general")
    parser.add_argument("--anonymous", action="store_true", help="启用匿名身份词检查")
    parser.add_argument("--forbidden-names", default="", help="逗号分隔的姓名、单位、导师等禁用词")
    parser.add_argument("--huoye", action="store_true", help="文件为社科/教育规划匿名活页，检查 7000 字总量")
    parser.add_argument("--json", action="store_true", help="输出 JSON")
    args = parser.parse_args()

    path = Path(args.file).expanduser().resolve()
    if not path.exists():
        print(f"文件不存在：{path}", file=sys.stderr)
        return 2
    try:
        text = read_text(path)
    except Exception as exc:
        print(f"读取失败：{exc}", file=sys.stderr)
        return 2

    names = args.forbidden_names.split(",") if args.forbidden_names else []
    issues = audit(text, args.project, args.anonymous, names, args.huoye)

    if args.json:
        print(json.dumps({
            "file": str(path),
            "chinese_chars": chinese_count(text),
            "issues": [asdict(x) for x in issues],
        }, ensure_ascii=False, indent=2))
    else:
        print(render_markdown(path, text, issues))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

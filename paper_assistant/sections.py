"""论文章节识别模块。

论文结构通常包含：摘要、引言、研究区、研究方法、结果、讨论、结论、
参考文献。不同学校/期刊的标题编号方式差异很大，例如：

    一、引言
    1 引言
    1.1 研究区概况
    ## Methods
    Chapter 2 Study Area

本模块采用“行级启发式识别”而不是机器学习：
1. 只把较短、独立成行的内容视为标题；
2. 去掉常见编号后再匹配中英文关键词；
3. 识别失败时归入“其他”，不影响保存和 AI 功能。

识别结果主要用于：
- 设置页/状态栏显示当前章节；
- 在版本 JSON 中记录章节结构；
- 导出 DOCX 时把章标题设为 Word 标题样式；
- 让 AI 知道当前正在写哪一部分，从而调整措辞。
"""

from __future__ import annotations

import re
from dataclasses import dataclass

# 对外展示与统计使用的标准章节名。顺序也是论文中的常见顺序。
CATEGORIES = (
    "摘要",
    "引言",
    "研究区",
    "研究方法",
    "结果",
    "讨论",
    "结论",
    "参考文献",
    "其他",
)

# 带编号的标题前缀。按“先特殊、后通用”的顺序尝试去除。
_NUMBER_PREFIX_PATTERNS = (
    re.compile(
        r"^\s*第\s*[一二三四五六七八九十百零〇0-9]+\s*[章节篇部分]\s*"
    ),
    # 1   引言 / 1. 引言 / 1、引言
    re.compile(r"^\s*\d+(?:[.．]\d+)*[.、．]?\s+"),
    # 1.1 研究区 / 1.1.2结果（编号后无空格）
    re.compile(r"^\s*\d+(?:[.．]\d+)+[.、．]?\s*"),
    # 一、引言 / （一）研究区
    re.compile(
        r"^\s*(?:[一二三四五六七八九十百零〇]+|[（(][一二三四五六七八九十百零〇0-9]+[)）])"
        r"\s*[、.．]?\s*"
    ),
    # Chapter 2 / Section 3.1
    re.compile(r"^\s*(?:chapter|section)\s+\d+(?:\.\d+)*\s*[:：.\-]?\s*", re.I),
)

# 章节关键词规则。匹配的是“去掉编号、压缩空白、转小写”后的候选标题。
# 顺序有意义：例如“结果与讨论”优先归入“结果”。
_HEADING_RULES: tuple[tuple[str, tuple[re.Pattern[str], ...]], ...] = (
    (
        "参考文献",
        (
            re.compile(r"^(?:参考)?文献$"),
            re.compile(r"^references?$"),
            re.compile(r"^bibliography$"),
            re.compile(r"^文献目录$"),
            re.compile(r"^引用文献$"),
        ),
    ),
    (
        "摘要",
        (
            re.compile(r"^(?:(?:中文|英文|内容)?摘\s*要)(?:与关键词)?$"),
            re.compile(r"^abstract$"),
            re.compile(r"^(?:keywords?|关\s*键\s*词)$"),
            re.compile(r"^(?:中文|英文)?摘要[:：].{0,20}$"),
        ),
    ),
    (
        "引言",
        (
            re.compile(r"^(?:引言|前言|绪论|导论)$"),
            re.compile(r"^introduction$"),
            re.compile(r"^background$"),
            re.compile(r"^(?:研究背景|选题背景|研究背景与意义|研究意义)$"),
            re.compile(r"^文献综述$"),
            re.compile(r"^literature\s+review$"),
        ),
    ),
    (
        "研究区",
        (
            re.compile(r"^研究区(?:域|概况|范围)?$"),
            re.compile(r"^研究区(?:与|和|及)数据$"),
            re.compile(r"^study\s*(?:area|region)(?:\s*(?:and|&)\s*data)?$"),
            re.compile(r"^study\s+area\s+overview$"),
        ),
    ),
    (
        "研究方法",
        (
            re.compile(r"^(?:研究)?方法$"),
            re.compile(r"^(?:材料|数据|资料)(?:与|和|及)?(?:研究)?方法$"),
            re.compile(r"^(?:研究)?方法(?:与技术路线|与技术方案)?$"),
            re.compile(r"^(?:数据来源|数据来源与处理|数据处理|统计分析)$"),
            re.compile(r"^模型(?:构建)?与方法$"),
            re.compile(r"^研究设计与方法$"),
            re.compile(r"^materials?\s*(?:and|&)\s*methods?$"),
            re.compile(r"^methods?$"),
            re.compile(r"^methodology$"),
            re.compile(r"^data\s*(?:and|&)\s*methods?$"),
        ),
    ),
    (
        "结果",
        (
            re.compile(r"^(?:实验|研究|分析)?结果(?:与分析|分析)?$"),
            re.compile(r"^结果与讨论$"),
            re.compile(r"^results?$"),
            re.compile(r"^findings?$"),
            re.compile(r"^results?\s*(?:and|&)\s*discussion$"),
        ),
    ),
    (
        "讨论",
        (
            re.compile(r"^(?:结果)?讨论(?:与分析)?$"),
            re.compile(r"^discussion$"),
        ),
    ),
    (
        "结论",
        (
            re.compile(r"^(?:研究)?(?:结论|结语|总结|结束语)(?:与展望)?$"),
            re.compile(r"^conclusions?$"),
            re.compile(r"^summary(?:\s+and\s+conclusions?)?$"),
        ),
    ),
)

# 明显属于正文句子的标点，出现时不再当作标题。
_BODY_PUNCTUATION = "。；;，,"
_TRIM_CHARS = " \t:：—-–_"


@dataclass(frozen=True)
class Section:
    """识别出的一个章节区间。行号从 1 开始，便于直接显示给用户。"""

    category: str
    heading: str
    start_line: int
    end_line: int
    level: int = 1
    is_heading: bool = True

    def contains_line(self, line_number: int) -> bool:
        """判断某一逻辑行是否位于本章节内。"""
        return self.start_line <= line_number <= self.end_line


def _strip_numbering(line: str) -> str:
    """去掉标题前的常见编号。"""
    cleaned = line.strip()
    # 支持用户从 Markdown 粘贴标题。
    cleaned = re.sub(r"^#{1,6}\s*", "", cleaned)
    changed = True
    # 某些标题可能有“第 2 章 3.1 方法”这类叠加编号，最多循环 3 次。
    for _ in range(3):
        if not changed:
            break
        changed = False
        for pattern in _NUMBER_PREFIX_PATTERNS:
            new_value = pattern.sub("", cleaned, count=1).strip()
            if new_value and new_value != cleaned:
                cleaned = new_value
                changed = True
                break
    return cleaned.strip(_TRIM_CHARS)


def _heading_level(original_line: str) -> int:
    """粗略推断标题层级，用于导出 DOCX 时的标题样式。"""
    match = re.match(r"^\s*(\d+(?:[.．]\d+)*)", original_line)
    if match:
        return min(4, match.group(1).replace("．", ".").count(".") + 1)
    if re.match(r"^\s*第\s*[一二三四五六七八九十百零〇0-9]+\s*[章节]", original_line):
        return 1
    return 1


def _match_category(candidate: str) -> str | None:
    """把候选标题匹配到标准章节。"""
    # 统一全角/半角冒号、压缩空白、英文转小写。
    normalized = candidate.replace("：", ":").strip()
    normalized = re.sub(r"\s+", " ", normalized)
    normalized_lower = normalized.lower()
    for category, patterns in _HEADING_RULES:
        for pattern in patterns:
            if pattern.fullmatch(normalized_lower):
                return category
    return None


def detect_heading(line: str) -> tuple[str, str, int] | None:
    """尝试把一行识别为章节标题。

    返回 ``(标准章节, 清理后的标题, 层级)``；识别失败返回 None。
    """
    raw = line.strip()
    if not raw or len(raw) > 80:
        return None
    # 去掉 Markdown 标题标记后再判断长度，避免正文长行误判。
    candidate = _strip_numbering(raw)
    if not candidate or len(candidate) > 50:
        return None
    if any(mark in candidate for mark in _BODY_PUNCTUATION):
        return None
    # 标题通常不含句号结尾；英文标题允许末尾句点，但长度需充足。
    if candidate.endswith(("。", "；", ";")):
        return None
    category = _match_category(candidate)
    if category is None:
        return None
    return category, candidate, _heading_level(raw)


def detect_sections(text: str) -> list[Section]:
    """扫描全文并返回按行号排序的章节列表。

    - 总是至少返回一个“其他”章节，方便 GUI 统一处理；
    - 第一个正式标题之前若有内容，会生成一个“其他”前置章节；
    - 同一个章节名可以出现多次（例如中英文摘要），不会去重覆盖。
    """
    normalized = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    lines = normalized.split("\n")
    total_lines = max(1, len(lines))

    headings: list[tuple[int, str, str, int]] = []
    for index, line in enumerate(lines, start=1):
        matched = detect_heading(line)
        if matched is None:
            continue
        category, heading, level = matched
        headings.append((index, category, heading, level))

    # 完全没有识别到标题时，整篇归入“其他”。
    if not headings:
        return [
            Section(
                category="其他",
                heading="全文",
                start_line=1,
                end_line=total_lines,
                level=1,
                is_heading=False,
            )
        ]

    sections: list[Section] = []
    first_heading_line = headings[0][0]
    preamble = "\n".join(lines[: first_heading_line - 1])
    if preamble.strip():
        sections.append(
            Section(
                category="其他",
                heading="标题/前置内容",
                start_line=1,
                end_line=first_heading_line - 1,
                level=1,
                is_heading=False,
            )
        )

    for idx, (line_no, category, heading, level) in enumerate(headings):
        next_line = (
            headings[idx + 1][0] - 1
            if idx + 1 < len(headings)
            else total_lines
        )
        sections.append(
            Section(
                category=category,
                heading=heading,
                start_line=line_no,
                end_line=next_line,
                level=level,
                is_heading=True,
            )
        )
    return sections


def section_at_line(sections: list[Section], line_number: int) -> Section:
    """返回指定行所在的章节；越界时回退到第一个/最后一个章节。"""
    if not sections:
        return Section("其他", "全文", 1, 1, is_heading=False)
    line = max(1, int(line_number))
    for section in sections:
        if section.contains_line(line):
            return section
    if line < sections[0].start_line:
        return sections[0]
    return sections[-1]


def section_at_char_index(text: str, char_index: int) -> tuple[str, int]:
    """根据字符索引返回章节名和行号。

    Tk Text 使用 "行.列" 索引，这里传入的是逻辑行号更直接；
    提供该函数是便于未来支持其他编辑器或测试。
    """
    safe_index = max(0, min(int(char_index), len(text or "")))
    line_no = (text or "")[:safe_index].count("\n") + 1
    sections = detect_sections(text)
    return section_at_line(sections, line_no).category, line_no


def section_names(sections: list[Section]) -> list[str]:
    """返回去重后的章节名列表，用于版本元数据。"""
    result: list[str] = []
    for section in sections:
        if section.category not in result:
            result.append(section.category)
    return result


def sections_for_metadata(text: str) -> list[dict[str, object]]:
    """把章节列表转为可 JSON 序列化的摘要（不包含正文）。"""
    return [
        {
            "category": section.category,
            "heading": section.heading,
            "start_line": section.start_line,
            "end_line": section.end_line,
            "level": section.level,
        }
        for section in detect_sections(text)
    ]

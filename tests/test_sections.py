"""章节识别单元测试。"""

from __future__ import annotations

import unittest

from paper_assistant.sections import (
    detect_heading,
    detect_sections,
    section_at_line,
    section_names,
)


class SectionDetectTests(unittest.TestCase):
    def test_chinese_numbered_headings(self) -> None:
        text = """论文标题
作者：张三

摘要
本文研究……

关键词：遥感；城市

1 引言
研究背景……

1.1 研究区概况
研究区位于……

二、研究方法
本文采用……

3 结果与分析
结果显示……

4 讨论
讨论如下……

5 结论
结论是……

参考文献
[1] 某文献
"""
        sections = detect_sections(text)
        categories = [item.category for item in sections]
        self.assertEqual(
            categories,
            [
                "其他",
                "摘要",
                "引言",
                "研究区",
                "研究方法",
                "结果",
                "讨论",
                "结论",
                "参考文献",
            ],
        )
        self.assertEqual(sections[0].end_line, 3)
        self.assertTrue(sections[1].is_heading)
        self.assertEqual(sections[3].level, 2)

    def test_english_headings_and_combined_sections(self) -> None:
        text = """Abstract
This is an abstract.

1. Introduction
Text.

2. Study Area and Data
Text.

3. Materials and Methods
Text.

4. Results and Discussion
Text.

5. Conclusions
Text.

References
[1] Example.
"""
        sections = detect_sections(text)
        self.assertEqual(
            [item.category for item in sections],
            ["摘要", "引言", "研究区", "研究方法", "结果", "结论", "参考文献"],
        )

    def test_no_heading_falls_back_to_other(self) -> None:
        sections = detect_sections("只有正文，没有任何章节标题。")
        self.assertEqual(len(sections), 1)
        self.assertEqual(sections[0].category, "其他")
        self.assertFalse(sections[0].is_heading)

    def test_section_at_line(self) -> None:
        text = "摘要\n内容\n\n1 引言\n内容\n\n2 研究方法\n方法"
        sections = detect_sections(text)
        self.assertEqual(section_at_line(sections, 1).category, "摘要")
        self.assertEqual(section_at_line(sections, 4).category, "引言")
        self.assertEqual(section_at_line(sections, 99).category, "研究方法")
        self.assertEqual(section_names(sections), ["摘要", "引言", "研究方法"])

    def test_heading_false_positive_guard(self) -> None:
        # 长正文即便以“结果”开头，也不应被当成标题。
        long_line = "结果" + "表" * 60
        self.assertIsNone(detect_heading(long_line))
        self.assertIsNone(detect_heading("1 引言：本文研究了城市热岛效应，结果如下。"))


if __name__ == "__main__":
    unittest.main()

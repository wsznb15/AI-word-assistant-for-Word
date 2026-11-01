"""通用工具与并排差异对比测试。"""

from __future__ import annotations

import unittest

from paper_assistant.utils import build_side_by_side_diff


class SideBySideDiffTests(unittest.TestCase):
    def test_identical_text(self) -> None:
        result = build_side_by_side_diff("第一行\n第二行", "第一行\n第二行")
        self.assertTrue(result.identical)
        self.assertEqual(result.added_chars, 0)
        self.assertEqual(result.deleted_chars, 0)
        self.assertEqual(result.changed_rows, 0)
        self.assertEqual([row.kind for row in result.rows], ["equal", "equal"])
        self.assertEqual([row.old_line_no for row in result.rows], [1, 2])
        self.assertEqual([row.new_line_no for row in result.rows], [1, 2])

    def test_both_empty(self) -> None:
        result = build_side_by_side_diff("", "")
        self.assertTrue(result.identical)
        self.assertEqual(result.rows, [])
        self.assertEqual(result.changed_rows, 0)

    def test_insert_all_and_delete_all(self) -> None:
        inserted = build_side_by_side_diff("", "甲\n乙")
        self.assertEqual([row.kind for row in inserted.rows], ["insert", "insert"])
        self.assertTrue(all(row.old_line_no is None for row in inserted.rows))
        self.assertEqual([row.new_line_no for row in inserted.rows], [1, 2])

        deleted = build_side_by_side_diff("甲\n乙", "")
        self.assertEqual([row.kind for row in deleted.rows], ["delete", "delete"])
        self.assertTrue(all(row.new_line_no is None for row in deleted.rows))
        self.assertEqual([row.old_line_no for row in deleted.rows], [1, 2])

    def test_insert_line_in_middle(self) -> None:
        result = build_side_by_side_diff("甲\n丙", "甲\n乙\n丙")
        self.assertEqual(
            [row.kind for row in result.rows], ["equal", "insert", "equal"]
        )
        inserted = result.rows[1]
        self.assertIsNone(inserted.old_line_no)
        self.assertEqual(inserted.new_line_no, 2)
        self.assertEqual(result.added_chars, 1)
        self.assertEqual(result.deleted_chars, 0)
        self.assertEqual(result.changed_rows, 1)

    def test_delete_line_in_middle(self) -> None:
        result = build_side_by_side_diff("甲\n乙\n丙", "甲\n丙")
        self.assertEqual(
            [row.kind for row in result.rows], ["equal", "delete", "equal"]
        )
        deleted = result.rows[1]
        self.assertEqual(deleted.old_line_no, 2)
        self.assertIsNone(deleted.new_line_no)
        self.assertEqual(result.deleted_chars, 1)

    def test_char_level_replacement(self) -> None:
        result = build_side_by_side_diff("abc", "axc")
        self.assertEqual(len(result.rows), 1)
        row = result.rows[0]
        self.assertEqual(row.kind, "replace")
        self.assertEqual(
            [(seg.kind, seg.text) for seg in row.old_segments],
            [("equal", "a"), ("delete", "b"), ("equal", "c")],
        )
        self.assertEqual(
            [(seg.kind, seg.text) for seg in row.new_segments],
            [("equal", "a"), ("insert", "x"), ("equal", "c")],
        )
        self.assertEqual(result.added_chars, 1)
        self.assertEqual(result.deleted_chars, 1)

    def test_unequal_replace_block(self) -> None:
        result = build_side_by_side_diff("a\nb\nc", "x")
        self.assertEqual(
            [row.kind for row in result.rows], ["replace", "delete", "delete"]
        )
        self.assertEqual(result.rows[0].old_line_no, 1)
        self.assertEqual(result.rows[0].new_line_no, 1)
        self.assertEqual(result.rows[1].old_line_no, 2)
        self.assertEqual(result.rows[2].old_line_no, 3)
        self.assertIsNone(result.rows[1].new_line_no)

    def test_multiple_hunks(self) -> None:
        result = build_side_by_side_diff(
            "a\nb\nc\nd\ne", "a\nB\nc\nD\ne"
        )
        self.assertEqual(
            [row.kind for row in result.rows],
            ["equal", "replace", "equal", "replace", "equal"],
        )
        self.assertEqual(result.changed_rows, 2)

    def test_crlf_is_normalized(self) -> None:
        result = build_side_by_side_diff("a\r\nb", "a\nb")
        self.assertTrue(result.identical)
        self.assertEqual(result.changed_rows, 0)

    def test_trailing_newline_only(self) -> None:
        result = build_side_by_side_diff("a\n", "a")
        self.assertFalse(result.identical)
        self.assertEqual([row.kind for row in result.rows], ["equal"])
        self.assertEqual(result.added_chars, 0)
        self.assertEqual(result.deleted_chars, 0)
        self.assertEqual(result.changed_rows, 0)

    def test_inline_fallback_for_long_lines(self) -> None:
        result = build_side_by_side_diff(
            "abcdefghij", "abcdefghik", max_inline_chars=5
        )
        self.assertEqual(len(result.rows), 1)
        row = result.rows[0]
        self.assertEqual(
            [(seg.kind, seg.text) for seg in row.old_segments],
            [("delete", "abcdefghij")],
        )
        self.assertEqual(
            [(seg.kind, seg.text) for seg in row.new_segments],
            [("insert", "abcdefghik")],
        )
        self.assertEqual(result.added_chars, 10)
        self.assertEqual(result.deleted_chars, 10)

    def test_segments_do_not_contain_newlines_and_reconstruct(self) -> None:
        old_lines = ["第一行", "第二行", "第三行"]
        new_lines = ["第一行", "第二行改", "第三行", "新增行"]
        result = build_side_by_side_diff(
            "\n".join(old_lines), "\n".join(new_lines)
        )
        for row in result.rows:
            if row.old_line_no is not None:
                self.assertEqual(
                    "".join(seg.text for seg in row.old_segments),
                    old_lines[row.old_line_no - 1],
                )
            if row.new_line_no is not None:
                self.assertEqual(
                    "".join(seg.text for seg in row.new_segments),
                    new_lines[row.new_line_no - 1],
                )
            for segment in row.old_segments + row.new_segments:
                self.assertNotIn("\n", segment.text)


if __name__ == "__main__":
    unittest.main()

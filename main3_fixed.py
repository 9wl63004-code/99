"""Run the corrected work-progress app using the adjacent original main3.py.

This launcher applies the requested focused fixes in memory and then runs the
application. Keep main3.py beside this file; it is not modified.
"""
from __future__ import annotations

import re
from pathlib import Path


HERE = Path(__file__).resolve().parent
SOURCE = HERE / "main3.py"


def replace_once(text: str, old: str, new: str, description: str) -> str:
    count = text.count(old)
    if count != 1:
        raise RuntimeError(
            f"Expected one occurrence for {description}, found {count}. "
            "The adjacent main3.py may not be the expected source version."
        )
    return text.replace(old, new, 1)


def corrected_source(source: str) -> str:
    # Color each date segment according to the deepest expanded ancestor that
    # produced it. Siblings from one expansion therefore share one color.
    header_fill = '''        # 展開同一父格所產生的日期格使用一致底色。\n        x = g.label_width\n        for segment in g.segments:\n            width = g.unit_width(segment)\n            color = g.expansion_color_for_segment(segment)\n            if color:\n                painter.fillRect(\n                    QRectF(x, 0, width, self.height()),\n                    QColor(color),\n                )\n            x += width\n\n'''
    source = replace_once(
        source,
        '''        painter.fillRect(\n            self.rect(),\n            QColor("#F0F3F6"),\n        )\n''',
        '''        painter.fillRect(\n            self.rect(),\n            QColor("#F0F3F6"),\n        )\n\n''' + header_fill,
        "GanttHeader background",
    )

    body_fill = '''        # 以淡色標示日期格的細化來源；使用半透明以保留列底色。\n        x = g.label_width\n        for segment in g.segments:\n            width = g.unit_width(segment)\n            color = g.expansion_color_for_segment(segment)\n            if color:\n                fill = QColor(color)\n                fill.setAlpha(85)\n                painter.fillRect(\n                    QRectF(x, 0, width, self.height()),\n                    fill,\n                )\n            x += width\n\n'''
    source = replace_once(
        source,
        "        # 日期格線。\n",
        body_fill + "        # 日期格線。\n",
        "GanttBody date grid insertion point",
    )

    # Use every task's date range for the project bar, regardless of whether
    # an individual task is selected for display. Rows still honor visibility.
    source = replace_once(
        source,
        '''            self.visible_tasks[project["id"]] = tasks\n''',
        '''            self.visible_tasks[project["id"]] = project["tasks"]\n''',
        "project task date range source",
    )
    source, project_range_replacements = re.subn(
        r'project_range\(\s*record,\s*'
        r'g\.visible_tasks\.get\(record\["id"\],\s*\[\]\),?\s*\)',
        "project_range(record)",
        source,
    )
    if project_range_replacements != 3:
        raise RuntimeError(
            "Expected to update three project_range calls, found "
            f"{project_range_replacements}."
        )

    # Align yellow project/task connectors under the project number area.
    source = replace_once(
        source,
        "            branch_x = 48\n",
        "            branch_x = 90\n",
        "yellow branch x coordinate",
    )
    source = replace_once(
        source,
        "                    76,\n                    center_y,\n",
        "                    96,\n                    center_y,\n",
        "yellow branch horizontal endpoint",
    )

    # The row triangle is inset by the cell widget's 6 px left margin.
    source = replace_once(
        source,
        "            header.sectionPosition(2) + 2,\n",
        "            header.sectionPosition(2) + 6,\n",
        "table header triangle alignment",
    )

    # Preserve the styled first-row Excel headings when applying body formats.
    source = replace_once(
        source,
        "        for row in sheet.iter_rows():\n",
        "        for row in sheet.iter_rows(min_row=2):\n",
        "Excel body formatting range",
    )

    # Add helpers immediately after the existing date containment helper.
    helper_methods = '''\n    def expansion_group_for_segment(self, segment):\n        """Return the deepest expanded ancestor that produced this segment."""\n        levels = {\n            "年": 0,\n            "半年": 1,\n            "季": 2,\n            "月": 3,\n            "週": 4,\n            "日": 5,\n        }\n        segment_level = levels[segment["kind"]]\n        candidates = [\n            group\n            for group in self.expanded_groups\n            if (\n                levels[group["kind"]] < segment_level\n                and group["start"] <= segment["start"]\n                and segment["end"] <= group["end"]\n            )\n        ]\n        if not candidates:\n            return None\n        return max(\n            candidates,\n            key=lambda group: levels[group["kind"]],\n        )\n\n    def expansion_color_for_segment(self, segment):\n        group = self.expansion_group_for_segment(segment)\n        return group["color"] if group else None\n\n'''
    anchor = '''    def segment_contains_date(self, segment, group):\n        return (\n            group["start"] >= segment["start"]\n            and group["end"] <= segment["end"]\n        )\n\n'''
    source = replace_once(
        source,
        anchor,
        anchor + helper_methods,
        "expansion color helpers insertion point",
    )

    # Right-click a child segment to fold its nearest expanded parent and any
    # nested expansions inside that parent, preserving unrelated date groups.
    collapse_start = source.index("    def collapse_segment(self, segment):\n")
    collapse_end = source.index("    def segment_label(self, segment):\n", collapse_start)
    collapse_method = '''    def collapse_segment(self, segment):\n        levels = {\n            "年": 0,\n            "半年": 1,\n            "季": 2,\n            "月": 3,\n            "週": 4,\n            "日": 5,\n        }\n        segment_level = levels[segment["kind"]]\n        parents = [\n            group\n            for group in self.expanded_groups\n            if (\n                levels[group["kind"]] < segment_level\n                and group["start"] <= segment["start"]\n                and segment["end"] <= group["end"]\n            )\n        ]\n        if not parents:\n            return\n\n        target = max(\n            parents,\n            key=lambda group: levels[group["kind"]],\n        )\n        target_level = levels[target["kind"]]\n        self.expanded_groups = [\n            group\n            for group in self.expanded_groups\n            if not (\n                group["key"] == target["key"]\n                or (\n                    levels[group["kind"]] > target_level\n                    and target["start"] <= group["start"]\n                    and group["end"] <= target["end"]\n                )\n            )\n        ]\n\n        self.segments = self.make_segments(self.start, self.end)\n        self.update_geometry()\n        self.header.update()\n        self.body.update()\n\n'''
    source = source[:collapse_start] + collapse_method + source[collapse_end:]
    return source


def main() -> None:
    if not SOURCE.is_file():
        raise FileNotFoundError(
            f"Cannot find {SOURCE.name}. Keep main3.py beside main3_fixed.py."
        )

    original = SOURCE.read_text(encoding="utf-8-sig")
    patched = corrected_source(original)
    namespace = {
        "__name__": "__main__",
        "__file__": str(SOURCE),
        "__package__": None,
    }
    exec(compile(patched, str(SOURCE), "exec"), namespace)


if __name__ == "__main__":
    main()

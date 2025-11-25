#!/usr/bin/env python3
"""Generate CC歩留まり 改善KPIツリー（暫定版） presentation with python-pptx."""

from __future__ import annotations

from pathlib import Path
from typing import Iterable, Sequence

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


NAVY = RGBColor(0x1F, 0x3A, 0x93)
DARK_NAVY = RGBColor(0x15, 0x28, 0x66)
LIGHT_GRAY = RGBColor(0xDC, 0xE2, 0xF0)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def set_paragraph(paragraph, text: str, level: int = 0, bold: bool = False, size: int = 20):
    paragraph.text = text
    paragraph.level = level
    font = paragraph.font
    font.size = Pt(size)
    font.bold = bold
    font.color.rgb = NAVY


def fill_text_frame(text_frame, rows: Sequence[dict]):
    text_frame.clear()
    for idx, row in enumerate(rows):
        paragraph = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
        set_paragraph(
            paragraph,
            text=row["text"],
            level=row.get("level", 0),
            bold=row.get("bold", False),
            size=row.get("size", 20),
        )


def add_title_slide(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = "CC歩留まり 改善KPIツリー（暫定案）"
    subtitle = slide.placeholders[1]
    lines = [
        "目的：11/28経営会議でのKGI/KPI定義の共通言語化",
        "作成者：打越さん",
        "更新日：2025/11/27",
    ]
    subtitle.text = "\n".join(lines)


def add_bullet_slide(prs: Presentation, title: str, rows: Sequence[dict]):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = title
    body = slide.shapes.placeholders[1]
    fill_text_frame(body.text_frame, rows)


def add_kpi_tree_slide(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[5])  # blank layout
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), prs.slide_width - Inches(1), Inches(0.6))
    title_frame = title_box.text_frame
    set_paragraph(title_frame.paragraphs[0], "KPIツリー（KGI↔KPI連動イメージ）", bold=True, size=28)

    def add_round_box(left, top, width, height, text, fill_rgb, font_rgb=WHITE, font_size=20):
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_rgb
        shape.line.color.rgb = NAVY
        tf = shape.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.text = text
        p.alignment = PP_ALIGN.CENTER
        font = p.font
        font.size = Pt(font_size)
        font.bold = True
        font.color.rgb = font_rgb
        return shape

    slide_width = prs.slide_width
    margin = Inches(0.7)
    gap = Inches(0.35)
    kpi_width = (slide_width - (margin * 2) - (gap * 2)) // 3
    column_tops = Inches(2.3)
    kpi_height = Inches(1.0)

    kgi_shape = add_round_box(
        left=(slide_width - Inches(5.5)) // 2,
        top=Inches(1.0),
        width=Inches(5.5),
        height=Inches(1.2),
        text="KGI：CC歩留まり\n（実来店数 / 顧客フォーム送付数）",
        fill_rgb=DARK_NAVY,
    )

    col_lefts = [margin + idx * (kpi_width + gap) for idx in range(3)]

    kpi_shapes = [
        add_round_box(col_lefts[0], column_tops, kpi_width, kpi_height, "KPI①：顧客フォーム送付数", NAVY),
        add_round_box(col_lefts[1], column_tops, kpi_width, kpi_height, "KPI②：見積メール後受電率", DARK_NAVY),
        add_round_box(col_lefts[2], column_tops, kpi_width, kpi_height, "KPI③：実来店数", NAVY),
    ]

    def add_stack_items(base_left, base_top, width, item_texts: Iterable[str], box_height=Inches(0.7)):
        current_top = base_top
        boxes = []
        for text in item_texts:
            box = add_round_box(base_left, current_top, width, box_height, text, LIGHT_GRAY, font_rgb=NAVY, font_size=16)
            boxes.append(box)
            current_top += box_height + Inches(0.15)
        return boxes

    def add_row_items(base_left, base_top, width, item_texts: Iterable[str]):
        spacing = Inches(0.15)
        total_spacing = spacing * (len(item_texts) - 1)
        item_width = (width - total_spacing) / len(item_texts)
        boxes = []
        left = base_left
        for text in item_texts:
            box = add_round_box(left, base_top, item_width, Inches(0.7), text, LIGHT_GRAY, font_rgb=NAVY, font_size=16)
            boxes.append(box)
            left += item_width + spacing
        return boxes

    add_stack_items(
        base_left=col_lefts[0],
        base_top=column_tops + kpi_height + Inches(0.3),
        width=kpi_width,
        item_texts=["顧客フォーム案内数", "HP直入力数", "誘導率"],
    )

    add_row_items(
        base_left=col_lefts[1],
        base_top=column_tops + kpi_height + Inches(0.3),
        width=kpi_width,
        item_texts=["見積メール送付数", "開封率", "架電なし率", "応答率"],
    )

    add_stack_items(
        base_left=col_lefts[2],
        base_top=column_tops + kpi_height + Inches(0.3),
        width=kpi_width,
        item_texts=["来店予約決定数", "キャンセル率"],
    )

    kgi_center_x = kgi_shape.left + kgi_shape.width / 2
    kgi_bottom = kgi_shape.top + kgi_shape.height
    for shape in kpi_shapes:
        target_x = shape.left + shape.width / 2
        target_y = shape.top
        connector = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, kgi_center_x, kgi_bottom, target_x, target_y)
        connector.line.width = Pt(2)
        connector.line.color.rgb = NAVY


def build_presentation(output_path: Path):
    prs = Presentation()
    add_title_slide(prs)

    add_bullet_slide(
        prs,
        "KGI",
        [
            {"text": "KGI：CC歩留まり", "bold": True, "size": 24},
            {"text": "定義：実来店数 / 顧客フォーム送付数"},
            {"text": "週次レビューの基準指標"},
        ],
    )

    add_bullet_slide(
        prs,
        "KPI①：顧客フォーム送付数",
        [
            {"text": "ファネル入口（顧客行動の共通母数）"},
            {"text": "指標定義：HPまたは電話案内でのフォーム提出数"},
            {"text": "データソース：Gmail / シート"},
            {"text": "補助項目：", "bold": True},
            {"text": "顧客フォーム案内数（Miitel）", "level": 1},
            {"text": "HP直入力数", "level": 1},
            {"text": "誘導率", "level": 1},
        ],
    )

    add_bullet_slide(
        prs,
        "KPI②：見積メール後受電率",
        [
            {"text": "“CC介在価値”を表す核心指標"},
            {"text": "指標定義：見積メール送付後の受電割合"},
            {"text": "データソース：Miitel"},
            {"text": "要因分解：", "bold": True},
            {"text": "見積メール送付数", "level": 1},
            {"text": "メール開封率", "level": 1},
            {"text": "架電なし率", "level": 1},
            {"text": "応答率（Miitelタグ）", "level": 1},
        ],
    )

    add_bullet_slide(
        prs,
        "KPI③：実来店数",
        [
            {"text": "経営インパクトの最終成果"},
            {"text": "指標定義：実来店数 = 来店誘導 − キャンセル（事前 / 無断）"},
            {"text": "データソース：シート"},
            {"text": "補助項目：", "bold": True},
            {"text": "来店予約決定数", "level": 1},
            {"text": "キャンセル率", "level": 1},
        ],
    )

    add_kpi_tree_slide(prs)

    add_bullet_slide(
        prs,
        "データソース一覧",
        [
            {"text": "Miitel：案内率 / 受電 / 折返し / タグ"},
            {"text": "Gmail：フォーム送付件数"},
            {"text": "シート：見積数 / 来店数 / キャンセル"},
        ],
    )

    add_bullet_slide(
        prs,
        "週次レビューで見る主要3指標",
        [
            {"text": "顧客フォーム送付数（入口）"},
            {"text": "見積メール後受電率（中間）"},
            {"text": "実来店数（出口）"},
        ],
    )

    add_bullet_slide(
        prs,
        "次ステップ",
        [
            {"text": "KPI定義の最終合意（11/27〜28）"},
            {"text": "週次レビュー会議体の開始"},
            {"text": "Miitelタグ運用の定着化"},
        ],
    )

    prs.save(output_path)
    print(f"PPTX generated: {output_path}")


def main():
    output_path = Path("cc_kpi_tree.pptx")
    build_presentation(output_path)


if __name__ == "__main__":
    main()

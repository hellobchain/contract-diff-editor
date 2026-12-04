"""Generate large contract fixtures for stress testing.

Produces two pairs with in-place edits, inserted clauses and deleted paragraphs:
- large-old/new.docx: roughly 850 body paragraphs (~20 pages) and a 12-row table.
- huge-old/new.docx: roughly 5,000 body paragraphs (~200 pages) and a 12-row table.

Requires Python 3 and python-docx.
"""

from pathlib import Path

from docx import Document
from docx.shared import Pt

HERE = Path(__file__).resolve().parent
CLAUSES = 40
PARAGRAPHS_PER_CLAUSE = 20
TABLE_ROWS = 12

HUGE_CLAUSES = 125
HUGE_PARAGRAPHS_PER_CLAUSE = 40


def amount(clause: int, index: int) -> int:
    return clause * 1000 + index * 17


def duration(clause: int, index: int) -> int:
    return 30 + (index % 5) * 10


def paragraph_text(clause: int, index: int) -> str:
    return (
        f"第{clause}条第{index}款：双方确认本条款项下第{index}项义务按约履行，"
        f"涉及金额人民币{amount(clause, index):,}元，履行期限为{duration(clause, index)}日，"
        f"验收标准以附件约定为准。"
    )


def should_add(clause: int) -> bool:
    return clause % 10 == 9


def should_delete(clause: int, index: int) -> bool:
    return index == 7 and clause % 8 == 4


def build_document(
    revised: bool,
    clauses: int = CLAUSES,
    paragraphs_per_clause: int = PARAGRAPHS_PER_CLAUSE,
    table_rows: int = TABLE_ROWS,
) -> Document:
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal.font.size = Pt(10.5)
    normal.element.rPr.rFonts.set(qn_east_asia(), "宋体")

    title = doc.add_paragraph()
    run = title.add_run("大型采购合同（压测样例）")
    run.bold = True
    run.font.size = Pt(16)
    doc.add_paragraph("本合同用于验证大文档下的加载、切分、对齐与导航性能。")

    for clause in range(1, clauses + 1):
        doc.add_paragraph(f"第{clause}条 约定事项")
        for index in range(1, paragraphs_per_clause + 1):
            if revised and should_delete(clause, index):
                continue
            text = paragraph_text(clause, index)
            if revised and index % 10 == 5:
                text = (
                    f"第{clause}条第{index}款：双方确认本条款项下第{index}项义务按约履行，"
                    f"涉及金额人民币{amount(clause, index) + 500:,}元，"
                    f"履行期限为{duration(clause, index) + 15}日，验收标准以附件约定为准。"
                )
            doc.add_paragraph(text)
        if revised and should_add(clause):
            doc.add_paragraph(
                f"第{clause}条补充约定：双方同意新增第{clause}条的履约保证金条款，"
                f"金额为人民币{clause * 2000:,}元。"
            )

    table = doc.add_table(rows=table_rows, cols=3)
    table.style = "Table Grid"
    for row in range(table_rows):
        values = [f"阶段{row + 1}", str(10 * (row + 1)), f"第{row + 1}期"]
        if revised and row == 4:
            values[1] = str(int(values[1]) + 4)
        for column, value in enumerate(values):
            table.cell(row, column).text = value

    return doc


def qn_east_asia() -> str:
    from docx.oxml.ns import qn

    return qn("w:eastAsia")


def write_pair(prefix: str, **kwargs) -> None:
    old_path = HERE / f"{prefix}-old.docx"
    new_path = HERE / f"{prefix}-new.docx"
    build_document(False, **kwargs).save(old_path)
    build_document(True, **kwargs).save(new_path)
    print(f"wrote {old_path.name} and {new_path.name}")


def main() -> None:
    write_pair("large")
    write_pair(
        "huge",
        clauses=HUGE_CLAUSES,
        paragraphs_per_clause=HUGE_PARAGRAPHS_PER_CLAUSE,
    )


if __name__ == "__main__":
    main()

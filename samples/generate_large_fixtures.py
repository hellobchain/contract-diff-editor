"""Generate large contract fixtures for stress testing.

Produces large-old.docx and large-new.docx with roughly 850 body paragraphs and a
12-row table. The pair mixes in-place edits, inserted clauses and deleted paragraphs
so alignment has to work across the whole document.

Requires Python 3 and python-docx.
"""

from pathlib import Path

from docx import Document
from docx.shared import Pt

HERE = Path(__file__).resolve().parent
CLAUSES = 40
PARAGRAPHS_PER_CLAUSE = 20
TABLE_ROWS = 12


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
    return clause in {9, 19, 29, 39}


def should_delete(clause: int, index: int) -> bool:
    return index == 7 and clause % 8 == 4


def build_document(revised: bool) -> Document:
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

    for clause in range(1, CLAUSES + 1):
        doc.add_paragraph(f"第{clause}条 约定事项")
        for index in range(1, PARAGRAPHS_PER_CLAUSE + 1):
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

    table = doc.add_table(rows=TABLE_ROWS, cols=3)
    table.style = "Table Grid"
    for row in range(TABLE_ROWS):
        values = [f"阶段{row + 1}", str(10 * (row + 1)), f"第{row + 1}期"]
        if revised and row == 4:
            values[1] = str(int(values[1]) + 4)
        for column, value in enumerate(values):
            table.cell(row, column).text = value

    return doc


def qn_east_asia() -> str:
    from docx.oxml.ns import qn

    return qn("w:eastAsia")


def main() -> None:
    old_path = HERE / "large-old.docx"
    new_path = HERE / "large-new.docx"
    build_document(False).save(old_path)
    build_document(True).save(new_path)
    print(f"wrote {old_path.name} and {new_path.name}")


if __name__ == "__main__":
    main()

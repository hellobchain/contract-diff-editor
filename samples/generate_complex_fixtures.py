"""Generate the complex regression fixtures (table, image, header, footer).

Run from the repository root:
    python samples/generate_complex_fixtures.py
"""

from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt
from PIL import Image, ImageDraw

HERE = Path(__file__).resolve().parent
IMAGE_PATH = HERE / "fixture-device.png"

HEADER_TEXT = "华信科技有限公司 · 设备采购合同（机密）"
HEADER_TEXT_NEW = "华信科技有限公司 · 设备采购合同（机密 · 第二版）"
FOOTER_TEXT = "合同编号：HX-2026-001 · 法务部存档"


def make_image() -> None:
    image = Image.new("RGB", (320, 180), "#f2f5fa")
    draw = ImageDraw.Draw(image)
    draw.rectangle([20, 30, 120, 150], fill="#4a78c2", outline="#1f3f74", width=3)
    draw.rectangle([150, 60, 290, 120], fill="#c95b5b", outline="#7a2f2f", width=3)
    draw.line([20, 160, 300, 160], fill="#666666", width=2)
    image.save(IMAGE_PATH)


def add_header_footer(doc: Document, new: bool) -> None:
    section = doc.sections[0]
    section.header.paragraphs[0].text = HEADER_TEXT_NEW if new else HEADER_TEXT
    section.footer.paragraphs[0].text = FOOTER_TEXT


def add_table(doc: Document, rows: list[list[str]]) -> None:
    table = doc.add_table(rows=len(rows), cols=len(rows[0]))
    table.style = "Table Grid"
    for row_index, row in enumerate(rows):
        for col_index, value in enumerate(row):
            table.cell(row_index, col_index).text = value


def build(path: Path, variant: str) -> None:
    new = variant == "new"
    doc = Document()
    add_header_footer(doc, new)

    doc.add_heading("设备采购合同", level=0)
    doc.add_paragraph("合同编号：HX-2026-001")
    doc.add_paragraph("甲方：华信科技有限公司")
    doc.add_paragraph("乙方：恒远设备制造有限公司" if not new else "乙方：恒远智能装备有限公司")

    doc.add_paragraph("第一条 合同标的")
    doc.add_paragraph("乙方向甲方供应下列设备，具体规格以附件为准。")
    add_table(
        doc,
        [
            ["设备名称", "数量", "单价（元）", "交付日期"],
            ["服务器", "12" if new else "10", "55,000" if new else "50,000", "2026-01-20" if new else "2026-01-15"],
            ["工作站", "6" if new else "5", "12,000", "2026-02-01"],
            ["显示器", "20", "1,500", "2026-02-10"],
        ],
    )
    doc.add_paragraph("以上价格含税、运输及安装调试费用。")

    doc.add_paragraph("第二条 付款方式")
    if new:
        doc.add_paragraph("合同签订后 45 日内支付合同总价的 60%，验收合格后支付余款。")
    else:
        doc.add_paragraph("合同签订后 30 日内支付合同总价的 50%，验收合格后支付余款。")

    doc.add_paragraph("第三条 交付与验收")
    doc.add_paragraph("设备外观示意图如下：")
    doc.add_picture(str(IMAGE_PATH), width=Inches(2.4))
    if new:
        doc.add_paragraph("乙方应于 2026 年 3 月 10 日前完成交付并通过甲方验收。")
    else:
        doc.add_paragraph("乙方应于 2026 年 3 月 1 日前完成交付并通过甲方验收。")

    if not new:
        doc.add_paragraph("第四条 保密义务")
        doc.add_paragraph("双方对合同履行过程中知悉的对方商业信息负有保密义务。")

    doc.add_paragraph("第五条 特别约定")
    paragraph = doc.add_paragraph()
    run = paragraph.add_run("乙方应在收到预付款后 5 个工作日内开具增值税专用发票。")
    if new:
        run.bold = True
        run.font.size = Pt(13)

    if new:
        doc.add_paragraph("第六条 争议解决")
        doc.add_paragraph(
            "因本合同引起的争议，双方应友好协商解决；协商不成的，提交甲方所在地人民法院诉讼解决。"
        )

    doc.add_paragraph("（以下无正文）")
    doc.save(path)


def main() -> None:
    make_image()
    build(HERE / "complex-old.docx", "old")
    build(HERE / "complex-new.docx", "new")
    print("generated:", HERE / "complex-old.docx", HERE / "complex-new.docx")


if __name__ == "__main__":
    main()

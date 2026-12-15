"""
销售合同与样品寄送单 PDF 生成器（基于 BSD 宽松许可的 ReportLab 流式跨页排版）
V1.2 加固：
1. 彻底消除长地址 Table 单行超高 LayoutError：收货地址、客户信息、条款与备注全部采用顶层可跨页拆分的 Paragraph 流，哪怕 3,000 字超长地址也能自动跨多页完整渲染，单号、电话、地址首尾一字不漏！
2. 原地原子覆盖作废版：同一单号始终对应唯一 PDF 文件名，撤单时通过唯一临时文件原子覆盖原文件并打上每页醒目红色【已撤销 / 作废 VOID】水印，绝不在目录留下无标记旧件。
"""
from __future__ import annotations

import html
import os
import tempfile
from io import BytesIO
from pathlib import Path
from typing import Any

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfgen import canvas
from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


_FONT_NAME = "STSong-Light"
try:
    pdfmetrics.getFont(_FONT_NAME)
except KeyError:
    pdfmetrics.registerFont(UnicodeCIDFont(_FONT_NAME))


def _esc(text: Any) -> str:
    return html.escape(str(text or "")).replace("\n", "<br/>")


def generate_order_pdf(
    output_path: Path | str,
    settings: dict[str, str],
    order: dict[str, Any],
    lines: list[dict[str, Any]],
) -> Path:
    """生成支持任意长度地址跨页与作废红印的中文单据 PDF。"""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    doc_type = order.get("doc_type", "销售")
    is_sample = doc_type == "寄样"
    is_void = order.get("ship_status") == "已撤销"

    company_name = settings.get("company_name") or "供货方"
    company_contact = settings.get("company_contact") or ""
    bank_info = settings.get("bank_info") or ""
    terms = settings.get("contract_terms") or ""
    seal_path_str = "" if is_void else (settings.get("seal_image_path") or "")

    title_style = ParagraphStyle(
        "TitleCN",
        fontName=_FONT_NAME,
        fontSize=16,
        leading=22,
        alignment=1,
        textColor=colors.HexColor("#C0392B") if is_void else colors.HexColor("#1F4E78"),
    )
    meta_box_style = ParagraphStyle(
        "MetaBoxCN",
        fontName=_FONT_NAME,
        fontSize=10,
        leading=15,
        backColor=colors.HexColor("#F7F9FC"),
        borderColor=colors.HexColor("#D0D7DE"),
        borderWidth=0.5,
        borderPadding=6,
        textColor=colors.HexColor("#222222"),
    )
    body_style = ParagraphStyle(
        "BodyCN",
        fontName=_FONT_NAME,
        fontSize=10,
        leading=15,
        wordWrap="CJK",
        textColor=colors.HexColor("#222222"),
    )
    th_style = ParagraphStyle(
        "ThCN",
        fontName=_FONT_NAME,
        fontSize=10,
        leading=13,
        alignment=1,
        textColor=colors.white,
    )
    td_center = ParagraphStyle(
        "TdCenterCN",
        fontName=_FONT_NAME,
        fontSize=9.5,
        leading=13.5,
        alignment=1,
        wordWrap="CJK",
    )
    td_left = ParagraphStyle(
        "TdLeftCN",
        fontName=_FONT_NAME,
        fontSize=9.5,
        leading=13.5,
        alignment=0,
        wordWrap="CJK",
    )
    sum_style = ParagraphStyle(
        "SumCN",
        fontName=_FONT_NAME,
        fontSize=10.5,
        leading=15,
        alignment=2,
    )

    story: list[Any] = []

    doc_label = "样品寄送单" if is_sample else "销售合同暨发货单"
    if is_void:
        doc_label += "【已撤销 / 已作废 VOID】"
    story.append(Paragraph(f"{_esc(company_name)}<br/>{_esc(doc_label)}", title_style))
    story.append(Spacer(1, 10))

    # 顶层可跨页拆分的流式头部段落（即便收货地址有 2,000~10,000 字也能自动跨多页，绝不触发 Table LayoutError！）
    ship_disp = f"{order.get('ship_status', '待发货')} {order.get('tracking_no', '')}".strip()
    story.append(
        Paragraph(
            f"<b>单据编号：</b>{_esc(order['order_no'])} &nbsp;&nbsp;&nbsp;&nbsp; "
            f"<b>开单日期：</b>{_esc(str(order.get('created_at', ''))[:10])} &nbsp;&nbsp;&nbsp;&nbsp; "
            f"<b>单据状态：</b>{_esc(ship_disp)}",
            meta_box_style,
        )
    )
    story.append(Spacer(1, 6))
    story.append(
        Paragraph(
            f"<b>供货方：</b>{_esc(company_name)} &nbsp;&nbsp;&nbsp;&nbsp; "
            f"<b>供方联系：</b>{_esc(company_contact or '（未填）')}",
            body_style,
        )
    )
    story.append(
        Paragraph(
            f"<b>购买/收件方：</b>{_esc(order['customer_name'])} &nbsp;&nbsp;&nbsp;&nbsp; "
            f"<b>联系电话：</b>{_esc(order.get('phone') or '（未填）')}",
            body_style,
        )
    )
    story.append(
        Paragraph(
            f"<b>收货地址：</b>{_esc(order.get('address') or '（未填）')}",
            body_style,
        )
    )
    story.append(Spacer(1, 10))

    # 明细表格（支持跨页自动重复表头 repeatRows=1）
    table_rows: list[list[Any]] = [
        [
            Paragraph("序号", th_style),
            Paragraph("产品名称", th_style),
            Paragraph("单位", th_style),
            Paragraph("数量", th_style),
            Paragraph("单价(元)", th_style),
            Paragraph("金额(元)", th_style),
        ]
    ]
    for idx, ln in enumerate(lines, start=1):
        qty = float(ln["qty"])
        qty_str = str(int(qty)) if qty.is_integer() else f"{qty:.2f}"
        up = float(ln.get("unit_price") or 0)
        amt = float(ln.get("line_amount") or 0)
        table_rows.append(
            [
                Paragraph(str(idx), td_center),
                Paragraph(_esc(ln["item_name"])[:300], td_left),
                Paragraph(_esc(ln["unit"])[:40], td_center),
                Paragraph(qty_str, td_center),
                Paragraph("免费样品" if is_sample else f"{up:.2f}", td_center),
                Paragraph("0.00" if is_sample else f"{amt:,.2f}", td_center),
            ]
        )

    items_tbl = Table(table_rows, colWidths=[38, 187, 52, 68, 75, 85], repeatRows=1)
    items_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CCCCCC")),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    story.append(items_tbl)

    tot_qty = float(order.get("total_qty") or 0)
    tot_qty_s = str(int(tot_qty)) if tot_qty.is_integer() else f"{tot_qty:.2f}"
    tot_amt = float(order.get("total_amount") or 0)
    sum_txt = (
        f"<b>合计数量：{tot_qty_s} &nbsp;&nbsp;&nbsp;&nbsp; 样品免费寄送</b>"
        if is_sample
        else f"<b>合计数量：{tot_qty_s} &nbsp;&nbsp;&nbsp;&nbsp; 合同总金额：¥ {tot_amt:,.2f} 元</b>"
    )
    if is_void:
        sum_txt += " &nbsp;&nbsp;<font color='#C0392B'><b>（已撤销作废）</b></font>"

    sum_tbl = Table([[Paragraph(sum_txt, sum_style)]], colWidths=[505])
    sum_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F5F7FA")),
                ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#CCCCCC")),
                ("TOPPADDING", (0, 0), (-1, -1), 7),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
            ]
        )
    )
    story.append(sum_tbl)
    story.append(Spacer(1, 12))

    if not is_sample:
        if bank_info:
            story.append(Paragraph(f"<b>【供方收款账户】</b>{_esc(bank_info)}", body_style))
            story.append(Spacer(1, 6))
        if terms:
            story.append(Paragraph(f"<b>【合同约定条款】</b><br/>{_esc(terms)}", body_style))
            story.append(Spacer(1, 8))
        if order.get("note"):
            story.append(Paragraph(f"<b>【备注】</b>{_esc(order['note'])}", body_style))
            story.append(Spacer(1, 8))

    story.append(Spacer(1, 10))
    seal = None
    if seal_path_str:
        try:
            seal_data = BytesIO(Path(seal_path_str).read_bytes())
            # 在排版前解码；旧账本缺章或图片损坏时仍能生成手签版。
            ImageReader(seal_data).getRGBData()
            seal_data.seek(0)
            seal = Image(seal_data, width=105, height=105, kind="proportional", hAlign="LEFT")
        except (OSError, ValueError, SyntaxError):
            pass

    sign_line = "签字 / 盖章：____________________"
    sign_rows = [
        [
            Paragraph(f"<b>供货方（卖方）：</b>{_esc(company_name)[:120]}", body_style),
            "",
            Paragraph(f"<b>购货/收件方：</b>{_esc(order['customer_name'])[:120]}", body_style),
        ],
        [
            Paragraph("签字 / 盖章：" if seal else sign_line, body_style),
            seal or "",
            Paragraph(sign_line, body_style),
        ],
        [
            Paragraph(f"日期：{_esc(str(order.get('created_at', ''))[:10])}", body_style),
            "",
            Paragraph("日期：____________________", body_style),
        ],
    ]
    # 签章、名称和日期整组跨页；公章与卖方签章标签占同一行。
    sign_tbl = Table(sign_rows, colWidths=[77, 188, 240])
    sign_style = [
        ("SPAN", (0, 0), (1, 0)),
        ("SPAN", (0, 2), (1, 2)),
        ("NOSPLIT", (0, 0), (-1, -1)),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 1), (-1, 1), 7),
        ("BOTTOMPADDING", (0, 1), (-1, 1), 7),
    ]
    if seal is None:
        sign_style.append(("SPAN", (0, 1), (1, 1)))
    sign_tbl.setStyle(TableStyle(sign_style))
    story.append(sign_tbl)

    def _draw_overlays(canv: canvas.Canvas, doc_obj: Any) -> None:
        if is_void:
            canv.saveState()
            canv.setFont(_FONT_NAME, 44)
            canv.setFillColor(colors.Color(0.8, 0.1, 0.1, alpha=0.25))
            canv.translate(297, 420)
            canv.rotate(32)
            canv.drawCentredString(0, 0, "已 撤 销 / 作 废 VOID")
            canv.restoreState()

    fd, tmp_str = tempfile.mkstemp(prefix=f".tmp_{out.stem}_", suffix=".pdf", dir=str(out.parent))
    os.close(fd)
    tmp_pdf = Path(tmp_str)
    try:
        doc = SimpleDocTemplate(
            str(tmp_pdf),
            pagesize=A4,
            leftMargin=45,
            rightMargin=45,
            topMargin=36,
            bottomMargin=36,
        )
        doc.build(story, onFirstPage=_draw_overlays, onLaterPages=_draw_overlays)
        tmp_pdf.replace(out)
    except Exception:
        tmp_pdf.unlink(missing_ok=True)
        raise
    return out

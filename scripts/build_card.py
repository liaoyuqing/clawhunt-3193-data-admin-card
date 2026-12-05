# -*- coding: utf-8 -*-
"""生成 3193 数据管理员速查卡（A4 双面，Word 源文件）。"""
import os
from docx import Document
from docx.shared import Pt, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FONT = "微软雅黑"
NAVY = RGBColor(0x1F, 0x38, 0x64)
DARK = RGBColor(0x26, 0x26, 0x26)
GREY = RGBColor(0x59, 0x59, 0x59)
ACCENT = RGBColor(0xB0, 0x3A, 0x2E)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
HEADER_FILL = "1F3864"
BAND_FILL = "EAF0F8"
ZEBRA_FILL = "F6F8FB"
TIP_FILL = "FDF1E3"

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT_DIR = os.path.join(HERE, "build")
OUT = os.path.join(OUT_DIR, "3193-data-admin-card.docx")


def _rfonts(run):
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), FONT)


def R(p, text, size, bold=False, color=DARK, italic=False):
    r = p.add_run(text)
    r.font.name = FONT
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    _rfonts(r)
    return r


def P(container, text="", size=10, bold=False, color=DARK, before=0, after=0,
      align=None, line=1.0, keep=False):
    p = container.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if align is not None:
        p.alignment = align
    if keep:
        pf.keep_with_next = True
    if text:
        R(p, text, size, bold, color)
    return p


def bottom_border(paragraph, color="1F3864", sz=8):
    pPr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz))
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    pPr.append(pbdr)


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def cell_margins(table, left=1.1, right=1.1, top=0.4, bottom=0.4):
    tblPr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for tag, val in (("left", left), ("right", right), ("top", top), ("bottom", bottom)):
        el = OxmlElement("w:" + tag)
        el.set(qn("w:w"), str(int(val * 56.7)))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)


def borders(table, color="B7C4D8", sz=4):
    tblPr = table._tbl.tblPr
    el = OxmlElement("w:tblBorders")
    for tag in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement("w:" + tag)
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), str(sz))
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), color)
        el.append(b)
    tblPr.append(el)


def no_split(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:cantSplit")
    trPr.append(el)


def fixed_layout(table):
    tblPr = table._tbl.tblPr
    el = OxmlElement("w:tblLayout")
    el.set(qn("w:type"), "fixed")
    tblPr.append(el)


def cell_text(cell, text, size=9.5, bold=False, color=DARK, align=None, line=1.0,
              before=0, after=0):
    p = cell.paragraphs[0]
    p.text = ""
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if align is not None:
        p.alignment = align
    for i, seg in enumerate(str(text).split("\n")):
        if i:
            p.add_run().add_break()
        r = p.add_run(seg)
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
        _rfonts(r)


def make_table(doc, headers, rows, widths, size=10, header_size=10, zebra=True,
               align_cols=None, header_fill=HEADER_FILL):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    fixed_layout(table)
    for i, wd in enumerate(widths):
        table.columns[i].width = Mm(wd)
    borders(table)
    cell_margins(table)
    total = sum(widths)
    # header
    hdr = table.rows[0]
    no_split(hdr)
    for i, h in enumerate(headers):
        c = hdr.cells[i]
        c.width = Mm(widths[i])
        shade(c, header_fill)
        a = (align_cols[i] if align_cols else WD_ALIGN_PARAGRAPH.LEFT)
        cell_text(c, h, size=header_size, bold=True, color=WHITE, align=a, line=1.0)
    for ri, row in enumerate(rows):
        r = table.add_row()
        no_split(r)
        for i, val in enumerate(row):
            c = r.cells[i]
            c.width = Mm(widths[i])
            if zebra and ri % 2 == 1:
                shade(c, ZEBRA_FILL)
            a = (align_cols[i] if align_cols else WD_ALIGN_PARAGRAPH.LEFT)
            cell_text(c, val, size=size, align=a, line=1.0)
    # enforce width on every cell and the tblGrid (LibreOffice honours gridCol)
    for i, wd in enumerate(widths):
        table.columns[i].width = Mm(wd)
    for row in table.rows:
        for i, c in enumerate(row.cells):
            c.width = Mm(widths[i])
    return table


def section(doc, title, before=6, after=3):
    p = P(doc, "", before=before, after=after, keep=True)
    R(p, title, 12, True, NAVY)
    bottom_border(p, "1F3864", 8)
    return p


def tip_box(doc, title, body, fill=TIP_FILL):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    fixed_layout(t)
    borders(t, "E3C08D", 4)
    cell_margins(t, 2.0, 2.0, 1.0, 1.0)
    c = t.rows[0].cells[0]
    c.width = Mm(186)
    shade(c, fill)
    p = c.paragraphs[0]
    p.text = ""
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    R(p, title, 9.5, True, RGBColor(0x8A, 0x4B, 0x08))
    R(p, "  " + body, 9.5, False, DARK)


def build():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.orientation = 0
    sec.top_margin = Mm(11)
    sec.bottom_margin = Mm(9)
    sec.left_margin = Mm(12)
    sec.right_margin = Mm(12)
    sec.header_distance = Mm(6)
    sec.footer_distance = Mm(4)

    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(10)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.0

    # ---------- 页眉条 ----------
    p = P(doc, "", before=0, after=0, keep=True)
    R(p, "会员空间平台 · 数据管理员速查卡", 17, True, NAVY)
    p2 = P(doc, "", before=2, after=5)
    R(p2, "导入校验 · 查重合并 · 脱敏与导出审批", 10.5, False, GREY)
    R(p2, "          正面 / FRONT", 9.5, True, ACCENT)
    bottom_border(p2, "1F3864", 12)

    # ---------- ① 5 步 ----------
    section(doc, "① 批量导入：5 步走完（菜单均为虚构「数据」菜单）", before=5, after=3)
    rows5 = [
        ("1", "下载模板\n数据 > 批量导入 > 下载模板",
         "按业务选「企业客户 / 联系人」模板；表头、工作表名不可改"),
        ("2", "填写\n数据 > 批量导入 > 填写说明",
         "单元格先设为文本格式；日期统一 YYYY-MM-DD；一个文件只放一张表"),
        ("3", "上传\n数据 > 批量导入 > 上传文件",
         "支持 .xlsx / .csv（UTF-8）；单文件 ≤ 5 万行、≤ 20 MB"),
        ("4", "查看校验报告\n数据 > 批量导入 > 校验报告",
         "报告保留 7 天，可下载失败明细；每页只显示前 500 条错误"),
        ("5", "修正失败行后重传\n数据 > 批量导入 > 重传失败行",
         "只勾选失败行重传，按「批次号 + 行号」覆盖，成功行不重复入库"),
    ]
    make_table(doc, ["步骤", "操作路径", "操作要点"], rows5, [12, 58, 116],
               size=10, align_cols=[WD_ALIGN_PARAGRAPH.CENTER, None, None])

    # ---------- ② 8 类错误 ----------
    section(doc, "② 8 类常见校验错误与修正方法", before=8, after=3)
    rows8 = [
        ("1", "手机号格式错误", "第 12 行「手机号」应为 11 位数字",
         "去掉空格、横线与 +86 前缀，只填 11 位数字；座机改填「电话」字段"),
        ("2", "统一社会信用代码校验位错误", "第 8 行「统一社会信用代码」第 18 位校验不通过",
         "核对 18 位与证照原件是否一致；含 O/I/Z/S/V 的按原件重录，末位校验码按规则重算"),
        ("3", "枚举值不合法", "第 21 行「客户等级」取值不在可选范围",
         "只填模板下拉值（如 A / B / C），不要自造「重点客户」；注意全半角与大小写"),
        ("4", "日期格式错误", "第 5 行「成立日期」不是 YYYY-MM-DD",
         "改为 2024-06-01 形式；Excel 先把该列设为文本，避免被识别成日期序列号"),
        ("5", "必填项为空", "第 33 行「所属行业」不能为空",
         "补填带 * 的必填字段；确无数据按字典填「未知」，不要留空或填「-」"),
        ("6", "文件内重复行", "第 17 行与第 42 行疑似重复（手机号相同）",
         "保留信息最全的一条，差异写入备注列，删除其余行后重传"),
        ("7", "字段超长", "第 9 行「详细地址」超过 100 字符",
         "精简到 100 字符内，补充说明移到「备注」列，不要拆成多行"),
        ("8", "文件编码错误", "文件编码不是 UTF-8，中文显示为乱码",
         "CSV 用 UTF-8（无 BOM）另存后重传；或直接上传 .xlsx 文件"),
    ]
    make_table(doc, ["#", "错误类型", "典型报错文案（虚构）", "修正方法"], rows8,
               [8, 32, 66, 80], size=10,
               align_cols=[WD_ALIGN_PARAGRAPH.CENTER, None, None, None])

    tip_box(doc, "提示",
            "校验通过的行会立即入库，失败行单独留在报告里；修复后走第 5 步重传即可，不必整表重来。")

    # ---------- 分页 ----------
    # 正面底部脚注
    pnote1 = P(doc, "", before=3, after=0)
    R(pnote1, "批次号在「数据 > 批量导入 > 批次记录」查询；同一文件重复上传会生成新批次，旧批次报告仍可查。", 9, False, GREY)
    pnote2 = P(doc, "", before=1.5, after=0)
    R(pnote2, "口径：模板 = 按数据字典生成的 .xlsx；批次 = 一次上传对应一个批次号；校验报告 = 逐行错误清单（行号、字段、原因、建议值）。", 9, False, GREY)

    f1 = P(doc, "", before=6, after=0, align=WD_ALIGN_PARAGRAPH.CENTER)
    R(f1, "第 1 页 / 共 2 页 · 示例企业、单号与人名均为虚构数据 · 仅限内部培训使用", 9, False, GREY)

    # ---------- 背面 ----------
    p = P(doc, "", before=0, after=0, keep=True)
    p.paragraph_format.page_break_before = True
    R(p, "会员空间平台 · 数据管理员速查卡", 17, True, NAVY)
    p2 = P(doc, "", before=2, after=5)
    R(p2, "查重合并 · 导出审批 · 脱敏规则 · AI 使用边界", 10.5, False, GREY)
    R(p2, "          背面 / BACK", 9.5, True, ACCENT)
    bottom_border(p2, "1F3864", 12)

    # ③ 6 步
    section(doc, "③ 查重合并：6 步 + 30 天撤销时限", before=5, after=3)
    rows6 = [
        ("1", "进入查重合并\n数据 > 查重合并 > 新建任务", "选择数据范围：全量 / 指定导入批次"),
        ("2", "选择查重维度\n数据 > 查重合并 > 维度设置",
         "默认「手机号 + 统一社会信用代码」，可按需加「名称 + 地址」"),
        ("3", "预览重复组\n数据 > 查重合并 > 重复组预览", "每组指定 1 条主记录，其余标记为待合并"),
        ("4", "确认字段取值\n数据 > 查重合并 > 字段取舍", "逐字段选保留值；空值不覆盖已有值"),
        ("5", "提交合并\n数据 > 查重合并 > 提交", "生成合并批次号，记录影响行数与操作人"),
        ("6", "查看与撤销\n数据 > 合并记录 > 撤销",
         "合并后 30 天内可撤销，每批次限 1 次；超期不可恢复"),
    ]
    make_table(doc, ["步骤", "操作路径", "操作要点"], rows6, [12, 58, 116],
               size=10, align_cols=[WD_ALIGN_PARAGRAPH.CENTER, None, None])
    pnote = P(doc, "", before=2, after=0)
    R(pnote, "撤销时限 30 天，自合并提交时刻起算；撤销会回滚关联关系与主记录标记，已按合并结果导出的文件不受影响。",
      9, False, GREY)

    # ④ 导出审批
    section(doc, "④ 导出审批：谁能申请、谁审批、有效期、水印", before=5, after=3)
    rows4 = [
        ("谁能申请", "数据管理员、数据分析岗可申请；须完成脱敏培训，并在申请单写明用途、字段范围、接收方"),
        ("谁审批", "数据安全负责人审批；含证件号或单次超过 1000 行的导出，加签法务负责人"),
        ("文件有效期", "默认 7 天，最长 30 天；到期自动失效并回收下载链接，不另行通知"),
        ("文件水印", "导出即加水印：申请人、用途、批次号、导出时间；水印不可关闭、不可编辑"),
    ]
    make_table(doc, ["要素", "规则"], rows4, [26, 160], size=10,
               align_cols=[None, None])

    # ⑤ 脱敏
    section(doc, "⑤ 脱敏规则：默认打码方式与例外", before=5, after=3)
    rows3 = [
        ("手机号", "保留前 3 位与后 4 位，中间 4 位打 *", "138****5678",
         "审批后可查看完整值，须在导出审批留痕（申请单号 + 用途）"),
        ("微信号", "保留前 6 位，其余打 *；不足 6 位保留前 2 位", "wxid_ab****",
         "审批后可查看完整值并留痕；对外一律使用脱敏值"),
        ("证件号", "保留前 6 位与后 4 位，中间 8 位打 *", "110101********1234",
         "仅法务 / 合规审批后可查看，需双人复核并留痕"),
    ]
    make_table(doc, ["字段", "默认打码", "示例", "例外（审批后查看须留痕）"], rows3,
               [18, 48, 42, 78], size=10,
               align_cols=[None, None, WD_ALIGN_PARAGRAPH.CENTER, None])

    # ⑥ AI 规则
    section(doc, "⑥ AI 清洗建议：三条使用边界", before=5, after=3)
    ai = [
        ("1. AI 输出先进入复核队列。",
         "AI 的字段补全、标准化、标签建议一律进入「数据 > AI 建议 > 复核队列」，人工确认后才写回主数据。"),
        ("2. 不得直接对外发送。",
         "AI 输出不得直接发给客户、供应商或群聊；对外材料须走导出审批、套用水印并保留复核记录。"),
        ("3. AI 不计算金额。",
         "AI 不参与金额、税额、折扣、返点的计算与修改；金额一律由系统规则计算，并由人工复核后确认。"),
    ]
    for i, (head, body) in enumerate(ai):
        p = P(doc, "", before=(0 if i == 0 else 3), after=0, line=1.05)
        R(p, head, 10, True, NAVY)
        R(p, body, 10, False, DARK)

    f2 = P(doc, "", before=6, after=0, align=WD_ALIGN_PARAGRAPH.CENTER)
    R(f2, "第 2 页 / 共 2 页 · 示例企业、单号与人名均为虚构数据 · 仅限内部培训使用", 9, False, GREY)

    doc.core_properties.title = "会员空间平台 · 数据管理员速查卡"
    doc.core_properties.author = "CedarWorks"
    doc.core_properties.subject = "S4-TRAIN-036 A4 双面速查卡"
    os.makedirs(OUT_DIR, exist_ok=True)
    doc.save(OUT)
    print("SAVED", OUT)


if __name__ == "__main__":
    build()
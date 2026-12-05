# -*- coding: utf-8 -*-
"""3193 速查卡自检：源文件字号、正反面内容、脱敏示例、禁词与 PDF 版面。

用法：python scripts/verify_card.py
末行输出 CARD_CHECK_OK 表示全部断言通过；任一失败输出 CARD_CHECK_FAILED 且退出码 1。
"""
import os
import re
import sys
import collections

try:
    import pymupdf as fitz  # PyMuPDF >= 1.24
except ImportError:  # pragma: no cover
    import fitz
from docx import Document

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCX = os.path.join(HERE, "build", "3193-data-admin-card.docx")
PDF = os.path.join(HERE, "build", "3193-data-admin-card.pdf")
LOG = os.path.join(HERE, "docs", "checks", "verify_card.log")

MIN_FONT_PT = 9.0
A4_W, A4_H = 595.28, 841.89

lines = []
results = []


def out(text=""):
    print(text)
    lines.append(text)


def check(name, ok, detail):
    results.append((name, bool(ok), detail))
    out(("[PASS] " if ok else "[FAIL] ") + name + " | " + detail)
    return ok


def iter_cell_tables(cell, seen):
    for t in cell.tables:
        yield t
        for row in t.rows:
            for c in row.cells:
                yield from iter_cell_tables(c, seen)


def iter_paragraphs(doc):
    for p in doc.paragraphs:
        yield p
    seen = set()
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p
                for nt in iter_cell_tables(cell, seen):
                    for row2 in nt.rows:
                        for c2 in row2.cells:
                            for p in c2.paragraphs:
                                yield p
    for sec in doc.sections:
        for part in (sec.header, sec.footer):
            for p in part.paragraphs:
                yield p
            for t in part.tables:
                for row in t.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            yield p


def table_headers(t):
    return [c.text.strip().replace("\n", "") for c in t.rows[0].cells]


def find_table(doc, required):
    for t in doc.tables:
        hdr = table_headers(t)
        if all(r in hdr for r in required):
            return t, hdr
    return None, None


def rows_of(t):
    return [[c.text.strip() for c in r.cells] for r in t.rows]


def main():
    out("CARD VERIFY — 3193 数据管理员速查卡")
    out("DOCX: " + os.path.relpath(DOCX, HERE).replace(os.sep, "/"))
    out("PDF : " + os.path.relpath(PDF, HERE).replace(os.sep, "/"))
    out("")
    out("")

    # ---------- 0. 文件存在 ----------
    check("files.exists", os.path.isfile(DOCX) and os.path.isfile(PDF),
          "docx=%s pdf=%s" % (os.path.isfile(DOCX), os.path.isfile(PDF)))
    doc = Document(DOCX)
    pdf = fitz.open(PDF)

    # ---------- 1. 页面设置 A4 ----------
    sec = doc.sections[0]
    w_mm = sec.page_width.mm
    h_mm = sec.page_height.mm
    check("docx.a4_portrait", abs(w_mm - 210) < 0.6 and abs(h_mm - 297) < 0.6,
          "page=%.1f x %.1f mm" % (w_mm, h_mm))

    # ---------- 2. 源文件字号 ----------
    hist = collections.Counter()
    visible = 0
    missing_size = []
    too_small = []
    for p in iter_paragraphs(doc):
        for r in p.runs:
            if not r.text.strip():
                continue
            visible += 1
            if r.font.size is None:
                missing_size.append(r.text[:20])
                continue
            pt = round(r.font.size.pt, 2)
            hist[pt] += 1
            if pt < MIN_FONT_PT:
                too_small.append((pt, r.text[:20]))
    min_pt = min(hist) if hist else 0
    check("docx.explicit_font_size", len(missing_size) == 0,
          "visible_runs=%d missing_size=%d" % (visible, len(missing_size)))
    check("docx.min_font_ge_9pt", min_pt >= MIN_FONT_PT and not too_small,
          "min_font_pt=%.1f visible_runs=%d sizes=%s" %
          (min_pt, visible, dict(sorted(hist.items()))))
    out("  font_histogram: " + ", ".join("%.1fpt x %d" % (k, v) for k, v in sorted(hist.items())))

    # ---------- 3. PDF 页数与尺寸 ----------
    check("pdf.page_count", pdf.page_count == 2, "pages=%d" % pdf.page_count)
    sizes = []
    for i, page in enumerate(pdf):
        r = page.rect
        sizes.append((r.width, r.height))
        check("pdf.page%d.a4" % (i + 1),
              abs(r.width - A4_W) <= 2 and abs(r.height - A4_H) <= 2,
              "%.2f x %.2f pt" % (r.width, r.height))
    out("  page_sizes: " + "; ".join("%.1fx%.1f" % s for s in sizes))

    # ---------- 4. 文本可提取 ----------
    page_text = [p.get_text() for p in pdf]
    check("pdf.text_extractable",
          all(len(t) > 300 for t in page_text),
          "chars_per_page=%s" % [len(t) for t in page_text])

    # ---------- 5. PDF 内字号（排版后复核） ----------
    pdf_sizes = collections.Counter()
    for page in pdf:
        for block in page.get_text("dict")["blocks"]:
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    if span.get("text", "").strip():
                        pdf_sizes[round(span["size"], 1)] += 1
    pmin = min(pdf_sizes) if pdf_sizes else 0
    check("pdf.min_span_ge_9pt", pmin >= 8.9,
          "pdf_min_span_pt=%.1f spans=%d" % (pmin, sum(pdf_sizes.values())))

    # ---------- 6. 正面：5 步 ----------
    t5, hdr5 = find_table(doc, ["步骤", "操作路径", "操作要点"])
    ok5 = t5 is not None and len(t5.rows) == 6
    steps = ["下载模板", "填写", "上传", "查看校验报告", "重传"]
    detail5 = "table_found=%s rows=%s" % (t5 is not None, (len(t5.rows) - 1) if t5 else 0)
    if ok5:
        r5 = rows_of(t5)
        for i, kw in enumerate(steps):
            ok5 = ok5 and kw in r5[i + 1][1] and r5[i + 1][0] == str(i + 1)
        detail5 += " order=" + " > ".join(steps)
    check("front.import_5_steps", ok5, detail5)

    # ---------- 7. 正面：8 类校验错误 + 修正列 ----------
    t8, hdr8 = find_table(doc, ["错误类型", "修正方法"])
    errs = ["手机号", "统一社会信用代码", "枚举", "日期", "必填", "重复行", "超长", "编码"]
    ok8 = t8 is not None and len(t8.rows) == 9
    missing_err = []
    if ok8:
        idx_err = hdr8.index("错误类型")
        idx_fix = hdr8.index("修正方法")
        r8 = rows_of(t8)[1:]
        for kw in errs:
            hit = [r for r in r8 if kw in r[idx_err]]
            if not hit:
                missing_err.append(kw)
                ok8 = False
            elif len(hit[0][idx_fix].strip()) < 6:
                missing_err.append(kw + "(no_fix)")
                ok8 = False
        out("  error_rows: " + " / ".join(r[idx_err] for r in r8))
    check("front.8_errors_with_fix", ok8,
          "rows=%s missing=%s" % ((len(t8.rows) - 1) if t8 else 0, missing_err or "none"))

    # ---------- 8. 背面：6 步查重 + 30 天撤销 ----------
    t6 = None
    for t in doc.tables:
        hdr = table_headers(t)
        if "步骤" in hdr and "操作路径" in hdr and len(t.rows) == 7:
            if "查重合并" in t.rows[1].cells[1].text:
                t6 = t
                break
    merge_kw = ["进入查重合并", "选择查重维度", "预览重复组", "确认字段取值", "提交合并", "查看与撤销"]
    ok6 = t6 is not None
    if ok6:
        r6 = rows_of(t6)[1:]
        for i, kw in enumerate(merge_kw):
            ok6 = ok6 and kw in r6[i][1] and r6[i][0] == str(i + 1)
    back_text = page_text[1] if len(page_text) > 1 else ""
    ok6 = ok6 and "30 天" in back_text and "撤销" in back_text
    check("back.dedupe_6_steps_30d", ok6,
          "rows=%s has_30d=%s" % ((len(t6.rows) - 1) if t6 else 0, "30 天" in back_text))

    # ---------- 9. 导出审批四要素 ----------
    t4, hdr4 = find_table(doc, ["要素", "规则"])
    four = ["谁能申请", "谁审批", "文件有效期", "文件水印"]
    ok4 = t4 is not None
    if ok4:
        first_col = [r[0] for r in rows_of(t4)[1:]]
        ok4 = first_col == four
        for kw in ["申请", "审批", "有效期", "水印"]:
            ok4 = ok4 and kw in page_text[1]
    check("back.export_approval_4", ok4,
          "rows=%s" % (rows_of(t4)[1:] if t4 else "none")[:1])

    # ---------- 10. 脱敏三类 + 打码示例 ----------
    td, hdrd = find_table(doc, ["字段", "默认打码", "示例"])
    fields = {"手机号": r"^1[3-9]\d\*{4}\d{4}$",
              "微信号": r"^wxid_[a-z]\*{4}$",
              "证件号": r"^\d{6}\*{8}\d{4}$"}
    okd = td is not None
    seen_fields = {}
    if okd:
        idx_f = hdrd.index("字段")
        idx_e = hdrd.index("示例")
        rd = rows_of(td)[1:]
        for name, pat in fields.items():
            hits = [r for r in rd if name in r[idx_f]]
            if not hits:
                okd = False
                continue
            val = hits[0][idx_e]
            seen_fields[name] = val
            if not re.match(pat, val):
                okd = False
        okd = okd and len(rd) == 3 and "例外" in " ".join(hdrd)
    check("back.masking_3_fields", okd,
          "examples=" + ", ".join("%s=%s" % (k, v) for k, v in seen_fields.items()))

    # ---------- 11. AI 三条规则 ----------
    full = "\n".join(p.text for p in iter_paragraphs(doc))
    ai_rules = ["复核队列", "不得直接对外", "不计算金额"]
    okai = all(k in full for k in ai_rules)
    check("back.ai_3_rules", okai, "rules=" + " / ".join(ai_rules))

    # ---------- 12. 禁词：客户名 / 真实企业 / 个人信息 ----------
    all_text = full + "\n" + "\n".join(page_text)
    real_companies = ["字节跳动", "腾讯", "阿里巴巴", "蚂蚁集团", "华为", "美团", "京东",
                      "百度", "小米", "滴滴", "拼多多", "网易", "新浪", "中国移动",
                      "中国联通", "中国电信", "工商银行", "建设银行", "招商银行"]
    hit_companies = [c for c in real_companies if c in all_text]
    bad_patterns = {
        "company_suffix": r"[\u4e00-\u9fa5]{2,}(有限公司|股份有限公司|集团)",
        "unmasked_mobile": r"(?<!\d)1[3-9]\d{9}(?!\d)",
        "unmasked_id18": r"(?<!\d)\d{17}[\dXx](?!\d)",
        "email": r"[\w.+-]+@[\w-]+\.[a-z]{2,}",
        "api_key": "cp" "h_[" "0-9a-f]{8}",
        "bearer": "Bear" "er\\s+[A-Za-z0-9._-]+",
        "todo": r"\bTODO\b",
    }
    viol = {}
    for name, pat in bad_patterns.items():
        m = re.search(pat, all_text)
        if m:
            viol[name] = m.group(0)
    check("policy.no_client_or_pii", not hit_companies and not viol,
          "companies=%s patterns=%s" % (hit_companies or "none", viol or "none"))

    # ---------- 13. 正反面不串页 ----------
    # 不同 PDF 生成器（LibreOffice / Word）对「① 标题」的空格保留不一致，比对前压掉全部空白
    def flat(s):
        return re.sub(r"\s+", "", s)

    front_markers = ["① 批量导入", "② 8 类常见校验错误"]
    back_markers = ["③ 查重合并", "④ 导出审批", "⑤ 脱敏规则", "⑥ AI 清洗建议"]
    fp0, bpt = flat(page_text[0]), flat(back_text)
    ok_split = (all(flat(m) in fp0 for m in front_markers)
                and all(flat(m) in bpt for m in back_markers)
                and all(flat(m) not in fp0 for m in back_markers))
    check("layout.front_back_split", ok_split,
          "front_markers=%s back_markers=%s" % (
              [flat(m) in fp0 for m in front_markers], [flat(m) in bpt for m in back_markers]))

    # ---------- 汇总 ----------
    passed = sum(1 for _, ok, _ in results if ok)
    out("")
    out("CHECKS: %d/%d passed" % (passed, len(results)))
    out("MIN_FONT_PT(源文件): %.1f | PDF_PAGES: %d | PAGE_SIZE: %.2f x %.2f pt" %
        (min_pt, pdf.page_count, sizes[0][0] if sizes else 0, sizes[0][1] if sizes else 0))
    ok_all = all(ok for _, ok, _ in results)
    out("CARD_CHECK_OK" if ok_all else "CARD_CHECK_FAILED")
    os.makedirs(os.path.dirname(LOG), exist_ok=True)
    with open(LOG, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(lines) + "\n")
    return 0 if ok_all else 1


if __name__ == "__main__":
    sys.exit(main())
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


SRC = "董成名_AI产品经理_优化简历.docx"
OUT = "董成名_AI产品经理_优化简历_含AI培训.docx"

FONT = "Microsoft YaHei"
FONT_EA = "微软雅黑"
BLUE = RGBColor(31, 78, 121)
DARK = RGBColor(30, 30, 30)
MUTED = RGBColor(95, 95, 95)


def set_run_font(run, size=None, bold=False, color=None):
    run.font.name = FONT
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_EA)
    run._element.rPr.rFonts.set(qn("w:ascii"), FONT)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), FONT)
    if size is not None:
        run.font.size = Pt(size)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color


def set_para(p, before=0, after=2, line=1.05, align=None):
    fmt = p.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = line
    if align is not None:
        p.alignment = align


def format_section_title(p):
    set_para(p, before=5, after=2, line=1.0)
    for run in p.runs:
        set_run_font(run, size=11, bold=True, color=BLUE)
    p_pr = p._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "8")
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), "B7C9DC")
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def format_role_line(p):
    set_para(p, before=2, after=1, line=1.0)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(7.05), WD_ALIGN_PARAGRAPH.RIGHT)
    if p.runs:
        set_run_font(p.runs[0], size=8.8, bold=True, color=DARK)
    if len(p.runs) > 1:
        set_run_font(p.runs[-1], size=8.2, color=MUTED)


def add_bullet_before(target, text):
    p = target.insert_paragraph_before(style="List Bullet")
    set_para(p, after=1, line=1.06)
    p.paragraph_format.left_indent = Cm(0.42)
    p.paragraph_format.first_line_indent = Cm(-0.18)
    r = p.add_run(text)
    set_run_font(r, size=8.35, color=DARK)
    return p


def main():
    doc = Document(SRC)
    target = None
    for p in doc.paragraphs:
        if p.text.strip() == "作品集与可验证材料":
            target = p
            break
    if target is None:
        raise RuntimeError("Could not find insertion target")

    title = target.insert_paragraph_before()
    title.add_run("AI技术培训经历")
    format_section_title(title)

    role = target.insert_paragraph_before()
    r1 = role.add_run("上海科大讯飞深蓝科技｜AI技术培训")
    role.add_run().add_tab()
    r2 = role.add_run("2025.09-2026.05")
    format_role_line(role)

    bullets = [
        "系统学习AI技术与大模型应用相关能力，覆盖大模型基础、Prompt工程、AIGC工具、智能体/工作流、文档智能、数据处理与项目实战等方向。",
        "结合AI技术标文件生成系统、AI漫剧生成等项目实践，完成从需求拆解、工具选型、提示词设计、效果评估到可演示产物的训练闭环。",
        "将培训经历与既有线上运营/服务场景结合，补强AI工具产品所需的技术理解、产品化表达和跨研发沟通能力。",
    ]
    for item in bullets:
        add_bullet_before(target, item)

    doc.save(OUT)


if __name__ == "__main__":
    main()

from pathlib import Path
from datetime import date, timedelta

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = ROOT / "word"


TODAY = date.today()
MONTH_START = TODAY.replace(day=1)
REPORT_DATE = TODAY.isoformat()
MONTH_LABEL = TODAY.strftime("%Y-%m")
LOOKBACK_START = TODAY - timedelta(days=31)
LOOKBACK_LABEL = LOOKBACK_START.isoformat()


def set_default_style(document: Document) -> None:
    normal = document.styles["Normal"]
    normal.font.name = "Calibri"
    ensure_east_asia_font(normal._element, "Microsoft YaHei")
    normal.font.size = Pt(10.5)


def ensure_east_asia_font(style_or_run_element, font_name: str) -> None:
    rpr = style_or_run_element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), font_name)


def add_title(document: Document, title: str, subtitle: str) -> None:
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(title)
    run.bold = True
    run.font.size = Pt(18)
    ensure_east_asia_font(run._element, "Microsoft YaHei")

    s = document.add_paragraph()
    s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = s.add_run(subtitle)
    run.font.size = Pt(10.5)
    run.font.color.rgb = RGBColor(90, 90, 90)
    ensure_east_asia_font(run._element, "Microsoft YaHei")


def add_section(document: Document, heading: str, bullets: list[str]) -> None:
    p = document.add_paragraph()
    run = p.add_run(heading)
    run.bold = True
    run.font.size = Pt(12)
    ensure_east_asia_font(run._element, "Microsoft YaHei")
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)

    for item in bullets:
        bullet = document.add_paragraph(style="List Bullet")
        bullet.paragraph_format.space_after = Pt(2)
        run = bullet.add_run(item)
        ensure_east_asia_font(run._element, "Microsoft YaHei")


def save_template() -> Path:
    document = Document()
    set_default_style(document)
    add_title(
        document,
        "GoldenDB 月度调研报告模板",
        "适用于月度简版专业调研输出，建议控制在 1 至 2 页",
    )
    add_section(
        document,
        "一、报告信息",
        [
            "报告日期：YYYY-MM-DD",
            "观察窗：YYYY-MM-01 至 YYYY-MM-DD（本月）",
            "本次已检索来源范围：国务院及国家层面公开渠道；中国人民银行及分支机构相关公开渠道；行业权威机构、研究机构、标准组织；北京金融科技产业联盟公众号及相关公开成果；年度可持续发展报告、年报、社会责任报告、技术白皮书等系统性材料；金融行业客户、合作伙伴、厂商官方渠道；全网公开信息（新闻、漏洞库、行业故障、社区博客、微信转载页、论坛与舆情线索）",
        ],
    )
    add_section(
        document,
        "二、重点事项",
        [
            "提炼本期最值得汇报的 2 至 4 条事项。",
            "只纳入观察窗内的新增公开信息或本月最重要的延续性事项。",
        ],
    )
    add_section(
        document,
        "三、本周重点事项",
        [
            "统一汇总本周产品与版本、商业与客户、漏洞与风险、关键新闻、行业标准与研究。",
            "固定重点关注：北京金融科技产业联盟公众号及其发布的研究、标准、白皮书、会议成果。",
            "系统性材料如年度可持续发展报告、年报、社会责任报告、技术白皮书，适合用于补充公司贡献、行业参与度与长期价值。",
            "微信原文无法直接获取时，优先使用官网、权威转载、搜索摘要页、行业聚合站等公开替代来源交叉印证。",
            "未经核验的线索只能写为“待核验”。",
        ],
    )
    add_section(
        document,
        "四、本月重点事项",
        [
            "提炼本月最重要的产品、研究、标准与长期贡献事项，控制在 2 至 4 条。",
        ],
    )
    add_section(
        document,
        "五、信息来源",
        [
            "仅保留正文已引用的来源，并按正文出现顺序排列。",
            "每条来源应直接支撑上文某一项重点事项或月度事项。",
        ],
    )

    path = OUTPUT_DIR / "goldendb-月报模板.docx"
    document.save(path)
    return path


def save_monthly_report() -> Path:
    document = Document()
    set_default_style(document)
    add_title(
        document,
        "GoldenDB 月度调研报告",
        f"报告日期：{REPORT_DATE}",
    )
    add_section(
        document,
        "一、报告信息",
        [
            f"观察窗：{MONTH_START.isoformat()} 至 {REPORT_DATE}（本月）",
            "本次已检索来源范围：行业权威机构、研究机构、标准组织；北京金融科技产业联盟官网研究报告栏目及相关公开成果；年度可持续发展报告、技术白皮书等系统性材料；厂商官方渠道；全网公开信息（漏洞预警、安全情报周报、数据库社区、微信文章）",
        ],
    )
    add_section(
        document,
        "二、重点事项",
        [
            "本期最重要的外部研究信号是：北京金融科技产业联盟官网正文显示，农业银行、工商银行、网联清算、中兴通讯等机构参与《基于大模型的金融数据库智能运维场景建设研究》编制，这是一条与中兴数据库能力直接相关的行业研究动态。[S1]",
            "本次已检索到的公开来源中，尚未发现新的国家级或央行级公开材料直接点名 GoldenDB。",
            "本月公开信息面相对平稳，除 2026-04-09 向量版本发布外，尚未检索到新的官方重大产品发布或客户公告。[S2]",
        ],
    )
    add_section(
        document,
        "三、本周重点事项",
        [
            "产品与版本：本月未检索到晚于 2026-04-09 的官方版本发布、补丁公告或白皮书更新，产品侧仍以向量版本后续材料释放为主。[S2]",
            "商业与客户：近一个月内，除光大银行 GoldenDB 原厂现场服务采购项目结果外，未检索到新的大额中标、采购结果或客户上线公告。[S3]",
            "漏洞与风险：近一个月范围内未检索到新增的 GoldenDB 公开漏洞编号、厂商安全公告或高置信故障通报。",
            "行业标准与研究：北京金融科技产业联盟官网正文显示，《基于大模型的金融数据库智能运维场景建设研究》由农业银行、工商银行、网联清算、中兴通讯等机构参与编制，直接说明中兴已参与金融数据库智能运维研究议题。[S1]",
        ],
    )
    add_section(
        document,
        "四、本月重点事项",
        [
            f"{MONTH_LABEL} 月度主线仍是 2026-04-09 GoldenDB 向量版本发布，后续重点看是否出现技术白皮书、版本说明或客户案例延伸。[S2]",
            "本月行业侧最强新增信号来自北京金融科技产业联盟，中兴通讯已参与《基于大模型的金融数据库智能运维场景建设研究》编制，说明其数据库能力已进入金融智能运维研究议题。[S1]",
            "本月商业侧新增信号来自墨天轮《2026年3月国产数据库大事记》：2026-03-05 中国光大银行 GoldenDB 原厂现场服务采购项目结果公布，中标金额 1598.38 万元，说明 GoldenDB 在金融机构中的服务投入仍具规模。[S3]",
            "本月技术侧新增信号来自墨天轮《GoldenDB：全栈 SQL 智能分析与自治调优，重新定义分布式数据库效率》，表明近一个月公开传播重点已开始转向 SQL 分析、自治调优等智能化能力。[S4]",
            "本月长期贡献重点：中兴通讯《2025年度可持续发展报告》显示，GoldenDB 参与并输出 22 项行业课题及白皮书、12 项数据库行业标准、9 项行业测试规范，可作为判断其长期行业参与度与标准贡献的核心底稿。[S5]",
        ],
    )
    add_section(
        document,
        "五、信息来源",
        [
            "[S1] 北京金融科技产业联盟：基于大模型的金融数据库智能运维场景建设研究｜官网正文页｜https://bfia.org.cn/sites/home/MsgView.jsp?msgId=29674",
            "[S2] 中兴通讯发布全栈AI基础设施与智能终端矩阵，持续深化“连接与算力”战略布局｜2026-04-09｜https://www.zte.com.cn/china/about/news/20260409C3.html",
            "[S3] 2026年3月国产数据库大事记：光大银行1598.38万采购GoldenDB服务｜墨天轮｜2026-04-03｜https://www.modb.pro/db/2040002234738630656",
            "[S4] GoldenDB：全栈 SQL 智能分析与自治调优，重新定义分布式数据库效率｜墨天轮｜近一个月发布｜https://www.modb.pro/db/2029013312395616256",
            "[S5] 中兴通讯2025年度可持续发展报告｜2026-03｜https://qxb-pdf-osscache.qixin.com/AnBaseinfo/ed91ecca057ff634e6d19f7fa0a7adf5.pdf",
        ],
    )

    path = OUTPUT_DIR / f"goldendb-月报-{MONTH_LABEL}.docx"
    document.save(path)
    return path


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    template = save_template()
    report = save_monthly_report()
    print(template)
    print(report)


if __name__ == "__main__":
    main()

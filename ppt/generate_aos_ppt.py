from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


OUTPUT = Path(__file__).resolve().parents[1] / "output" / "AOS项目——用于PCB铜线高度测量的3D形貌成像方案.pptx"

# Color palette (deep blue + cyan)
BG = RGBColor(11, 25, 47)
TITLE = RGBColor(230, 245, 255)
TEXT = RGBColor(222, 235, 247)
ACCENT = RGBColor(0, 191, 255)
ACCENT_2 = RGBColor(38, 166, 154)
WARN = RGBColor(255, 183, 77)


def set_slide_bg(slide, color=BG):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_title(slide, text):
    box = slide.shapes.add_textbox(Inches(0.6), Inches(0.3), Inches(12.2), Inches(0.8))
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(30)
    p.font.bold = True
    p.font.color.rgb = TITLE
    p.font.name = "Microsoft YaHei"

    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.15), Inches(3.0), Inches(0.06))
    line.fill.solid()
    line.fill.fore_color.rgb = ACCENT
    line.line.fill.background()


def add_bullets(slide, items, left=0.8, top=1.6, width=11.6, height=5.4, font_size=20):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.clear()
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(font_size)
        p.font.color.rgb = TEXT
        p.font.name = "Microsoft YaHei"
        p.space_after = Pt(8)


def add_card(slide, x, y, w, h, title, lines, color=ACCENT_2):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(19, 45, 80)
    shape.line.color.rgb = color
    shape.line.width = Pt(1.5)

    tf = shape.text_frame
    tf.clear()
    p0 = tf.paragraphs[0]
    p0.text = title
    p0.font.bold = True
    p0.font.size = Pt(18)
    p0.font.color.rgb = color
    p0.font.name = "Microsoft YaHei"

    for line in lines:
        p = tf.add_paragraph()
        p.text = f"- {line}"
        p.font.size = Pt(14)
        p.font.color.rgb = TEXT
        p.font.name = "Microsoft YaHei"


def add_footer(slide, text="据项目材料/内部评估整理，内部应用页为规划建议，不代表既有量产成果"):
    box = slide.shapes.add_textbox(Inches(0.6), Inches(6.85), Inches(12.0), Inches(0.4))
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(10)
    p.font.color.rgb = RGBColor(157, 192, 220)
    p.font.name = "Microsoft YaHei"


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # 1 封面
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "AOS项目——用于PCB铜线高度测量的3D形貌成像方案")
    add_bullets(
        s,
        [
            "技术报告（研究背景｜应用场景｜技术进展｜内部应用）",
            "面向PCB铜线高度测量与缺陷检测/修复一体化场景",
            "版本：V1.0（项目材料整合稿）",
        ],
        top=2.3,
        font_size=22,
    )
    add_footer(s)

    # 2 目录/执行摘要
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "目录与执行摘要")
    add_card(s, 0.8, 1.7, 2.8, 3.8, "研究背景", ["国内外现状", "竞争格局", "趋势判断"])
    add_card(s, 3.9, 1.7, 2.8, 3.8, "应用场景", ["PCB/SMT/封装", "产线集成需求", "产品定位"])
    add_card(s, 7.0, 1.7, 2.8, 3.8, "技术进展", ["网格投影+高速相机", "核心指标", "创新点"])
    add_card(s, 10.1, 1.7, 2.5, 3.8, "内部应用", ["规划方向", "验证路径", "风险对策"])
    add_bullets(
        s,
        [
            "执行摘要：以3D AOI+激光修复一体化为方向，补齐国产高端AOS整机能力。",
            "关键目标：在≥1.5mm×1.5mm视野下实现1μm级高度精度与1s单视野速度。",
        ],
        top=5.8,
        font_size=15,
    )
    add_footer(s)

    # 3 研究背景-痛点
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "研究背景：行业痛点与项目切入")
    add_bullets(
        s,
        [
            "高密度互连（HDI）与细线宽工艺提升，对铜线高度与缺陷检测精度要求快速上升。",
            "传统焦点堆叠方案在平坦基底纹理不足时，三维重构稳定性受限。",
            "低倍率测量精度不足，难以兼顾大视野与微米级高度测量。",
            "量产端同时要求高速检测与闭环修复，单点能力已难满足需求。",
        ],
        font_size=19,
    )
    add_footer(s)

    # 4 国外现状
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "研究背景：国外现状")
    add_card(
        s,
        0.8,
        1.7,
        4.0,
        4.8,
        "Orbotech / KLA",
        [
            "AOI + 激光修复整线方案成熟",
            "精密定位与过程闭环控制能力领先",
            "Precise系列（含Precise 800X）在项目材料中被评估为优势明显",
        ],
        ACCENT,
    )
    add_card(
        s,
        5.1,
        1.7,
        3.6,
        4.8,
        "Camtek",
        ["3D AOI传感器能力强", "缺陷分类算法工程化经验丰富"],
        ACCENT_2,
    )
    add_card(
        s,
        9.0,
        1.7,
        3.5,
        4.8,
        "CyberOptics",
        ["3D光学检测积累深厚", "在高精度检测场景具备竞争力"],
        WARN,
    )
    add_footer(s)

    # 5 国内现状
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "研究背景：国内现状与机会窗口")
    add_bullets(
        s,
        [
            "国内厂商多集中于纯AOI检测或单一激光修复，3D AOI+激光修复深度一体化量产整机相对不足。",
            "在性价比、本地服务响应方面具备优势，但高端工艺库与系统集成深度仍待提升。",
            "据项目材料/内部评估：国产设备当前市场占有率较低，国产替代空间较大。",
            "项目切入点：以“微米级测高 + 高速扫描 + 模块化产线集成”建立差异化能力。",
        ],
        font_size=18,
    )
    add_footer(s)

    # 6 竞争格局
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "研究背景：竞争格局（客观对比）")
    rows, cols = 5, 4
    table = s.shapes.add_table(rows, cols, Inches(0.8), Inches(1.8), Inches(11.9), Inches(4.8)).table
    headers = ["维度", "Orbotech Precise 800X", "Camtek/CyberOptics", "国内同类厂商（普遍）"]
    for i, h in enumerate(headers):
        c = table.cell(0, i)
        c.text = h
        c.fill.solid()
        c.fill.fore_color.rgb = RGBColor(24, 58, 102)
    data = [
        ["方案定位", "3D AOI + 激光微修复整机", "偏3D AOI检测/传感", "多为AOI或激光单能力"],
        ["工艺成熟度", "高（据项目材料）", "高（检测侧）", "中等，整机一体化不足"],
        ["算法能力", "缺陷分类与闭环控制成熟", "3D传感与分类强", "需持续补齐高端工艺库"],
        ["市场判断", "显著优势（据项目材料）", "细分领域有竞争力", "国产替代潜力大"],
    ]
    for r in range(1, rows):
        for c in range(cols):
            cell = table.cell(r, c)
            cell.text = data[r - 1][c]
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(16, 36, 66)
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(12)
                p.font.color.rgb = TEXT
                p.font.name = "Microsoft YaHei"
    for c in range(cols):
        for p in table.cell(0, c).text_frame.paragraphs:
            p.font.size = Pt(13)
            p.font.bold = True
            p.font.color.rgb = TITLE
            p.font.name = "Microsoft YaHei"
    add_footer(s)

    # 7 发展趋势
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "研究背景：技术发展趋势")
    add_card(s, 0.8, 1.8, 2.9, 3.8, "智能算法", ["深度学习/自适应分类", "降低误报", "提升自动判定率"], ACCENT)
    add_card(s, 3.9, 1.8, 2.9, 3.8, "成像升级", ["高分辨率3D", "多角度融合", "更稳健重构"], ACCENT_2)
    add_card(s, 7.0, 1.8, 2.9, 3.8, "激光修复", ["ps/fs超短脉冲", "紫外波段", "低损伤高重复性"], WARN)
    add_card(s, 10.1, 1.8, 2.5, 3.8, "产线融合", ["与印刷/回流/测试联动", "由单机走向多功能集成"], ACCENT)
    add_footer(s)

    # 8 应用场景
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "应用场景：适用范围")
    add_bullets(
        s,
        [
            "PCB制造：刚性板、柔性板、HDI板铜线高度测量与表面缺陷筛查。",
            "缺陷类型：焊点、锡珠、桥连、空洞、开路等3D检测与定位。",
            "SMT后段：关键点位检测、返修闭环与质量追溯。",
            "IC封装：封装表面形貌异常检测。",
            "金属层微加工：局部缺陷修复与微区质量评估。",
        ],
        font_size=18,
    )
    add_footer(s)

    # 9 总体方案原理
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "技术进展：总体方案与技术逻辑")
    add_card(s, 0.8, 1.8, 3.8, 4.5, "传统瓶颈", ["平坦基底纹理不足", "焦点堆叠重构不稳定", "低倍率精度不足"], WARN)
    add_card(s, 4.9, 1.8, 3.8, 4.5, "方案核心", ["网格投影增强结构细节", "提升测量信噪比", "实现平坦面3D重构"], ACCENT)
    add_card(s, 9.0, 1.8, 3.5, 4.5, "效率提升", ["配合高速相机", "单视野扫描时间1s", "兼顾精度与吞吐"], ACCENT_2)
    add_footer(s)

    # 10 核心创新
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "技术进展：核心技术与创新点")
    add_bullets(
        s,
        [
            "创新1：网格投影结构光增强平坦面细节，解决弱纹理场景重构难题。",
            "创新2：3D测高与彩色图像融合，提高缺陷识别与定位一致性。",
            "创新3：检测与原位/离线激光修复一体化，缩短工艺闭环路径。",
            "创新4：模块化系统架构，支持按产线节拍灵活扩展与嵌入。",
        ],
        font_size=18,
    )
    add_footer(s)

    # 11 技术指标
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "技术进展：主要技术指标")
    metric_data = [
        ("视野范围", "≥ 1.5 mm × 1.5 mm"),
        ("高度测量精度", "1 μm"),
        ("单视野扫描时间", "1 s"),
        ("单像素精度", "≤ 0.5 μm"),
        ("高度测量范围", "200 μm"),
    ]
    for i, (k, v) in enumerate(metric_data):
        y = 1.8 + i * 1.0
        card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(y), Inches(11.3), Inches(0.75))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(17, 42, 74)
        card.line.color.rgb = ACCENT
        tf = card.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.text = f"{k}：{v}"
        p.font.name = "Microsoft YaHei"
        p.font.size = Pt(20)
        p.font.bold = True
        p.font.color.rgb = TITLE
    add_footer(s)

    # 12 产品形态与集成
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "技术进展：产品形态与产线集成")
    add_card(s, 0.8, 1.8, 3.9, 4.8, "产品形态", ["高精度检测 + 原位/离线激光修复", "3D测高与彩色图像融合", "支持独立站点与产线嵌入式部署"], ACCENT)
    add_card(s, 5.0, 1.8, 3.8, 4.8, "产线接口", ["与MES/工艺数据库联动", "检测结果驱动返修策略", "支持流程追溯与统计分析"], ACCENT_2)
    add_card(s, 9.1, 1.8, 3.4, 4.8, "部署模式", ["离线工艺验证", "在线抽检", "全量在线检测（规划）"], WARN)
    add_footer(s)

    # 13 内部应用规划
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "内部应用（规划建议）：方向与实施路径")
    add_bullets(
        s,
        [
            "建议方向A：在样板线导入“检测+修复”联动单元，优先覆盖HDI高价值工单。",
            "建议方向B：建立标准缺陷样本库，联动算法与工艺参数共同优化。",
            "实施路径（建议）：需求冻结 → 样机联调 → 小批验证 → 量产导入评审。",
            "说明：本页为规划建议，不代表既有量产成果。",
        ],
        font_size=18,
    )
    add_footer(s, "【规划/建议性质】内部应用内容用于研发落地路径设计，非已上线成果")

    # 14 验证计划与风险
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "内部应用（规划建议）：验证计划、阶段目标、风险对策")
    add_card(s, 0.8, 1.8, 3.8, 4.9, "验证计划（建议）", ["阶段1：光学标定与重复性测试", "阶段2：典型缺陷检出率验证", "阶段3：节拍与稳定性验证"], ACCENT)
    add_card(s, 4.9, 1.8, 3.8, 4.9, "阶段目标（建议）", ["实现1μm高度精度", "单视野1s节拍达标", "建立工艺参数推荐表"], ACCENT_2)
    add_card(s, 9.0, 1.8, 3.5, 4.9, "风险与对策（建议）", ["弱纹理场景鲁棒性：优化投影参数", "节拍波动：并行采集与缓存", "工艺适配成本：模块化部署"], WARN)
    add_footer(s, "【规划/建议性质】阶段目标与风险对策基于当前项目材料推导")

    # 15 经济效益与总结
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_title(s, "经济效益与总结")
    add_card(s, 0.8, 1.8, 5.8, 2.6, "主要经济指标（据项目材料/内部评估）", ["Orbotech Precise 800X单台售价约800万元", "年均销量评估约10–30台", "预计销售额约2亿元"], ACCENT)
    add_card(s, 6.9, 1.8, 5.6, 2.6, "市场空间判断", ["国内设备当前市场占有率较低", "国产替代空间较大", "具备中长期增长潜力"], ACCENT_2)
    add_bullets(
        s,
        [
            "结论：以网格投影+高速相机的3D形貌方案，有望在精度、速度和产线可集成性上形成竞争力。",
            "建议：按“先验证、再导入、逐步放量”节奏推进，持续补齐高端工艺库与算法闭环能力。",
        ],
        top=4.8,
        font_size=17,
    )
    add_footer(s)

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUTPUT))
    print(f"Generated: {OUTPUT}")
    print(f"Slides: {len(prs.slides)}")


if __name__ == "__main__":
    build()

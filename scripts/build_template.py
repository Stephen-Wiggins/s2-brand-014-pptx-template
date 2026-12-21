#!/usr/bin/env python3
"""Build S2-BRAND-014 deliverables:
- output/会员空间平台-16x9模板与使用指南.pptx (21 slides: 16 layouts showcase + 5-page usage guide)
- output/会员空间平台-16x9模板.potx (OOXML PowerPoint template with all 16 named layouts & 12 theme colors)
- output/会员空间平台-5页使用指南.pptx (standalone 5-page usage guide)
- docs/color_system.csv (12 theme color slots, DataViz palette, contrast ratios)
- docs/USAGE_GUIDE.md (5-page guide markdown documentation)
"""

from __future__ import annotations

import csv
import shutil
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from scripts.generate_brand_icons import generate_all_assets  # noqa: E402
from scripts.ooxml_builder import (  # noqa: E402
    convert_pptx_to_potx,
    create_base_template_pptx,
    load_palette,
)


def _rgb(hex_str: str) -> RGBColor:
    return RGBColor.from_string(hex_str.lstrip("#").upper())


def _set_lines(placeholder: Any, lines: list[tuple[str, int, bool, str | None]]) -> None:
    """Populate a text placeholder with explicit (text, pt_size, bold, hex_color) lines."""
    from lxml import etree

    ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    tf = placeholder.text_frame
    tf.clear()
    tf.word_wrap = True
    for i, (text, sz, bold, col_hex) in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(6)
        is_bullet = text.startswith("• ")
        clean_text = text[2:] if is_bullet else text
        if not is_bullet:
            ppr = p._p.get_or_add_pPr()
            if ppr.find(f"{{{ns_a}}}buNone") is None:
                etree.SubElement(ppr, f"{{{ns_a}}}buNone")
        run = p.add_run()
        run.text = clean_text
        run.font.size = Pt(sz)
        run.font.bold = bold
        if col_hex:
            run.font.color.rgb = _rgb(col_hex)


def _apply_footer(slide: Any, slide_num: int, *, dark: bool = False) -> None:
    import copy

    from lxml import etree

    ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    ns_p = "http://schemas.openxmlformats.org/presentationml/2006/main"
    col_hex = "D6E0EE" if dark else "4E5969"

    sp_tree = slide.shapes._spTree
    used_ids = {int(el.get("id", "0")) for el in sp_tree.findall(f".//{{{ns_p}}}cNvPr") if (el.get("id") or "").isdigit()}
    next_id = max(used_ids, default=10) + 1

    layout_phs = {ph.placeholder_format.idx: ph for ph in slide.slide_layout.placeholders}
    existing_idxs = {ph.placeholder_format.idx for ph in slide.placeholders}

    for ph_idx, text_val in ((11, "会员空间平台"), (12, str(slide_num))):
        if ph_idx not in existing_idxs and ph_idx in layout_phs:
            cloned = copy.deepcopy(layout_phs[ph_idx]._element)
            cnv = cloned.find(f"./{{{ns_p}}}nvSpPr/{{{ns_p}}}cNvPr")
            if cnv is not None:
                cnv.set("id", str(next_id))
                next_id += 1
            sp_tree.append(cloned)

    for ph_idx, text_val in ((11, "会员空间平台"), (12, str(slide_num))):
        if ph_idx not in slide.placeholders:
            continue
        el = slide.placeholders[ph_idx]._element
        tx_body = el.find(f"./{{{ns_p}}}txBody")
        if tx_body is None:
            continue
        for t_node in tx_body.findall(f".//{{{ns_a}}}t"):
            t_node.text = text_val
        for rpr in tx_body.findall(f".//{{{ns_a}}}rPr") + tx_body.findall(f".//{{{ns_a}}}defRPr"):
            sf = rpr.find(f"{{{ns_a}}}solidFill")
            if sf is None:
                sf = etree.SubElement(rpr, f"{{{ns_a}}}solidFill")
            for ch in list(sf):
                sf.remove(ch)
            etree.SubElement(sf, f"{{{ns_a}}}srgbClr", val=col_hex)


def _style_table(table: Any, col_widths: list[float], palette: dict[str, Any]) -> None:
    colors = palette["theme_colors_12"]
    dk2 = _rgb(colors["dk2"]["hex"])
    lt2 = _rgb(colors["lt2"]["hex"])
    white = _rgb("FFFFFF")
    dk1 = _rgb(colors["dk1"]["hex"])

    for idx, w in enumerate(col_widths):
        table.columns[idx].width = Inches(w)

    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.fill.solid()
            if r_idx == 0:
                cell.fill.fore_color.rgb = dk2
            elif r_idx % 2 == 1:
                cell.fill.fore_color.rgb = white
            else:
                cell.fill.fore_color.rgb = lt2
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(12 if r_idx == 0 else 11)
                    run.font.bold = r_idx == 0 or c_idx == 0
                    run.font.color.rgb = white if r_idx == 0 else dk1


def _add_16_showcase_slides(prs: Presentation, palette: dict[str, Any], asset_dir: Path) -> None:
    by_name = {lay.name: lay for lay in prs.slide_layouts}
    colors = palette["theme_colors_12"]
    dv = [item["hex"] for item in palette["dataviz_categorical_palette"]]
    dk1 = colors["dk1"]["hex"]
    dk2 = colors["dk2"]["hex"]
    acc1 = colors["accent1"]["hex"]
    acc2 = colors["accent2"]["hex"]
    acc3 = colors["accent3"]["hex"]
    lt1 = colors["lt1"]["hex"]
    lt2 = colors["lt2"]["hex"]

    # 1. 封面
    s1 = prs.slides.add_slide(by_name["封面"])
    _set_lines(s1.placeholders[0], [("会员空间平台 · 产业资源连接平台", 38, True, lt1)])
    _set_lines(s1.placeholders[1], [("16:9 品牌演示文稿母版与标准化应用指南", 20, False, lt2)])
    _set_lines(s1.placeholders[2], [("阶段 S2-BRAND-014 · 示范汇报模板（全虚构示例数据） · 版本 v1.0", 13, False, "C9D6EA")])
    _apply_footer(s1, 1, dark=True)

    # 2. 目录
    s2 = prs.slides.add_slide(by_name["目录"])
    s2.placeholders[0].text = "目录 / Agenda"
    agenda_items = [
        ("空间运营与会员增长全景", "P03 – P06 · 核心能力与阶段亮点"),
        ("企业资源对接与商机转化", "P07 – P09 · 场景图解与关键指标"),
        ("季度经营数据可视化分析", "P10 – P12 · 柱状图 / 折线图 / 环形图"),
        ("运营台账与服务指标明细", "P13 · 标准化数据表格版式"),
        ("平台演进路线与协作流程", "P14 – P15 · 时间线与端到端流程图"),
        ("模板使用指南（5 页规范）", "P17 – P21 · 版式 / 字数 / 裁切 / 用色 / 避坑"),
    ]
    for i, (t, sub) in enumerate(agenda_items):
        _set_lines(s2.placeholders[i + 1], [(t, 16, True, dk2), (sub, 12, False, "4E5969")])
    _apply_footer(s2, 2)

    # 3. 章节页
    s3 = prs.slides.add_slide(by_name["章节页"])
    _set_lines(s3.placeholders[0], [("01 · 平台战略与生态底座", 36, True, lt1)])
    _set_lines(s3.placeholders[1], [("从「物理工位与场地运营」升级为「100+ 会员企业产业资源连接网络」", 18, False, lt2)])
    _apply_footer(s3, 3, dark=True)

    # 4. 标题加正文
    s4 = prs.slides.add_slide(by_name["标题加正文"])
    s4.placeholders[0].text = "核心业务定位与平台架构"
    s4.placeholders[1].text = "通过统一会员数据中台与 AI 助手工具链，打通「入驻—对接—交易—复购」闭环"
    _set_lines(
        s4.placeholders[2],
        [
            ("• 会员数据中台与 CRM：统一企业画像、联系人与合同台账（含软删除与租户隔离）。", 16, False, dk1),
            ("• 知识库与 SOP 工作台：沉淀招商、运营与活动标准化流程，支持多端即时检索。", 16, False, dk1),
            ("• 资源对接与商机流转：基于标签与供需匹配模型，自动推送高相关度企业合作线索。", 16, False, dk1),
            ("• 双端协作触点：员工工作台 + 会员端微信小程序 + 创始人内容矩阵联动运营。", 16, False, dk1),
        ],
    )
    _apply_footer(s4, 4)

    # 5. 两栏
    s5 = prs.slides.add_slide(by_name["两栏"])
    s5.placeholders[0].text = "平台升级前后运营模式对比"
    _set_lines(
        s5.placeholders[1],
        [
            ("传统场地运营模式", 18, True, acc1),
            ("• 关注工位出租率与基础物业缴费，客户粘性有限", 14, False, dk1),
            ("• 企业资源分散在表格与个人通讯录，难以沉淀复用", 14, False, dk1),
            ("• 活动报名与签到依赖人工统计，转化闭环断裂", 14, False, dk1),
            ("• 缺乏统一数据看板，招商决策缺少实时指标支撑", 14, False, dk1),
        ],
    )
    _set_lines(
        s5.placeholders[2],
        [
            ("产业资源连接平台（目标态）", 18, True, acc2),
            ("• 空间入驻与产业资源服务双轮驱动，提升会员生命周期价值", 14, False, dk1),
            ("• 标准化数据中台沉淀商机流转，AI 助手自动辅助跟进", 14, False, dk1),
            ("• 小程序端在线报名、签到、播客确认全流程线上留痕", 14, False, dk1),
            ("• 管理驾驶舱实时监控核心 KPI，辅助招商策略快速迭代", 14, False, dk1),
        ],
    )
    _apply_footer(s5, 5)

    # 6. 三栏卡片
    s6 = prs.slides.add_slide(by_name["三栏卡片"])
    s6.placeholders[0].text = "三大核心能力支柱（虚构示范）"
    s6.placeholders[1].text = "围绕会员企业成长周期构建标准化数字化能力矩阵"
    cards = [
        ("会员数据中台", acc1, ["• 100+ 虚构企业档案统一建模", "• 合同 / 租约 / 工位全景关联", "• 权限分级与审计留痕合规"]),
        ("资源对接网络", acc2, ["• 供需标签自动匹配合作商机", "• 跨园区企业活动联合承办", "• 商机跟进状态透明可追踪"]),
        ("AI 提效工具链", acc3, ["• 员工 AI 助手辅助招商问答", "• 会员端管家全天候响应需求", "• 创始人播客智能剪辑与确认"]),
    ]
    for i, (ctitle, col, bullets) in enumerate(cards):
        _set_lines(
            s6.placeholders[i + 2],
            [(ctitle, 18, True, col), *[(b, 14, False, dk1) for b in bullets]],
        )
    # Place brand PNG icons subtly at top-right of each card (non-text visual icons)
    icon_names = ["ic-enterprise-line.png", "ic-network-line.png", "ic-ai-assistant-line.png"]
    for i, icon_file in enumerate(icon_names):
        p = asset_dir / "icons" / "png" / icon_file
        if p.exists():
            s6.shapes.add_picture(str(p), Inches(3.75 + i * 4.10), Inches(2.18), width=Inches(0.50))
    _apply_footer(s6, 6)

    # 7. 左图右文
    s7 = prs.slides.add_slide(by_name["左图右文"])
    s7.placeholders[0].text = "示范空间枢纽规划与功能分区"
    s7.placeholders[1].insert_picture(str(asset_dir / "images" / "scene_space_hub.png"))
    _set_lines(
        s7.placeholders[2],
        [
            ("一体化空间与数字连接设计", 18, True, acc2),
            ("• 共享路演大厅：承载会员企业新品发布、投融资路演与行业沙龙。", 14, False, dk1),
            ("• 模块化办公单元：支持 5–50 人成长型团队弹性扩缩工位与独立办公室。", 14, False, dk1),
            ("• 数字资源触点：线下工位二维码直连小程序管家，即时预约会议室与对接需求。", 14, False, dk1),
        ],
    )
    _apply_footer(s7, 7)

    # 8. 全幅图片
    s8 = prs.slides.add_slide(by_name["全幅图片"])
    s8.placeholders[1].insert_picture(str(asset_dir / "images" / "scene_full_bleed.png"))
    _set_lines(s8.placeholders[0], [("连接 100+ 会员企业，激发产业协同网络效应", 28, True, lt1)])
    _set_lines(s8.placeholders[2], [("示范愿景页 · 虚构示例：2026 年度园区跨企业联合创新合作规模同比增长 2.4 倍", 15, False, lt2)])
    _apply_footer(s8, 8, dark=True)

    # 9. 关键数字大字报
    s9 = prs.slides.add_slide(by_name["关键数字大字报"])
    s9.placeholders[0].text = "年度运营核心里程碑指标（虚构示例）"
    _set_lines(s9.placeholders[1], [("128 家", 42, True, acc1)])
    _set_lines(s9.placeholders[2], [("在网会员企业总数", 16, True, dk2), ("覆盖智能制造、现代服务与数字科创赛道", 13, False, "4E5969")])
    _set_lines(s9.placeholders[3], [("86.4%", 42, True, acc2)])
    _set_lines(s9.placeholders[4], [("商机对接月度响应率", 16, True, dk2), ("平均首次响应耗时缩短至 2.1 小时", 13, False, "4E5969")])
    _set_lines(s9.placeholders[5], [("3.2x", 42, True, acc3)])
    _set_lines(s9.placeholders[6], [("活动跨企互动转化倍数", 16, True, dk2), ("线上报名与签到全流程数字化率 98%", 13, False, "4E5969")])
    _set_lines(s9.placeholders[7], [("核心洞察：平台从「物理租赁」转型为「资源撮合」后，会员年度续约率提升 14 个百分点（虚构示例数据）。", 15, False, lt1)])
    _apply_footer(s9, 9)

    # 10. 柱状图 (Native editable Column Chart + DataViz categorical palette)
    s10 = prs.slides.add_slide(by_name["柱状图"])
    s10.placeholders[0].text = "各季度新增资源对接商机对比（柱状图）"
    cd1 = CategoryChartData()
    cd1.categories = ["Q1（虚构）", "Q2（虚构）", "Q3（虚构）", "Q4（虚构）"]
    cd1.add_series("产业链协同", (42, 58, 76, 94))
    cd1.add_series("渠道合作", (28, 39, 51, 68))
    cd1.add_series("金融与服务", (19, 25, 34, 45))
    chart1 = s10.placeholders[1].insert_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, cd1).chart
    chart1.has_legend = True
    chart1.legend.position = XL_LEGEND_POSITION.TOP
    for idx, series in enumerate(chart1.series):
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = _rgb(dv[idx])
    _set_lines(
        s10.placeholders[2],
        [
            ("关键结论（按分类色板）", 17, True, dk2),
            ("• 产业链协同全年增长 124%，成为最高频的会员互助场景。", 14, False, dk1),
            ("• Q3 起上线智能匹配标签后，渠道合作季度环比提速明显。", 14, False, dk1),
            ("• 建议 Q1 继续扩大高活跃企业的案例共创与线下沙龙。", 14, False, dk1),
        ],
    )
    _apply_footer(s10, 10)

    # 11. 折线图 (Native editable Line Chart + DataViz categorical palette)
    s11 = prs.slides.add_slide(by_name["折线图"])
    s11.placeholders[0].text = "平台月度活跃会员与 AI 助手使用趋势（折线图）"
    cd2 = CategoryChartData()
    cd2.categories = ["7月", "8月", "9月", "10月", "11月", "12月"]
    cd2.add_series("会员端活跃率(%)", (54, 61, 67, 74, 81, 88))
    cd2.add_series("员工AI辅助使用率(%)", (38, 46, 58, 69, 77, 85))
    cd2.add_series("商机闭环率(%)", (22, 27, 33, 41, 49, 57))
    chart2 = s11.placeholders[1].insert_chart(XL_CHART_TYPE.LINE_MARKERS, cd2).chart
    chart2.has_legend = True
    chart2.legend.position = XL_LEGEND_POSITION.TOP
    for idx, series in enumerate(chart2.series):
        series.format.line.color.rgb = _rgb(dv[idx])
        series.format.line.width = Pt(2.5)
    _set_lines(
        s11.placeholders[2],
        [
            ("趋势解读", 17, True, dk2),
            ("• 会员活跃度连续 6 个月稳步攀升，12 月达到 88%（虚构）。", 14, False, dk1),
            ("• 员工 AI 助手渗透率提升带动线索首响效率翻倍。", 14, False, dk1),
            ("• 商机闭环率仍有 40%+ 提升空间，需强化回访 SOP。", 14, False, dk1),
        ],
    )
    _apply_footer(s11, 11)

    # 12. 环形图 (Native editable Doughnut Chart + DataViz categorical palette)
    s12 = prs.slides.add_slide(by_name["环形图"])
    s12.placeholders[0].text = "会员企业所属行业分布构成（环形图）"
    cd3 = CategoryChartData()
    cd3.categories = ["智能制造", "数字科创", "现代服务", "供应链物流", "文化创意"]
    cd3.add_series("企业占比", (32, 26, 19, 14, 9))
    chart3 = s12.placeholders[1].insert_chart(XL_CHART_TYPE.DOUGHNUT, cd3).chart
    chart3.has_legend = True
    chart3.legend.position = XL_LEGEND_POSITION.BOTTOM
    for idx, pt in enumerate(chart3.series[0].points):
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = _rgb(dv[idx % len(dv)])
    _set_lines(
        s12.placeholders[2],
        [
            ("结构洞察", 17, True, dk2),
            ("• 智能制造（32%）与数字科创（26%）合计占比近六成。", 14, False, dk1),
            ("• 现代服务与供应链企业提供强互补的交付配套能力。", 14, False, dk1),
            ("• 扇区严格按数据可视化分类色板第 1–5 顺序着色。", 14, False, dk1),
        ],
    )
    _apply_footer(s12, 12)

    # 13. 表格 (Native Table placeholder)
    s13 = prs.slides.add_slide(by_name["表格"])
    s13.placeholders[0].text = "虚构园区服务指标与达成台账（表格）"
    tbl_shape = s13.placeholders[1].insert_table(6, 5)
    tbl = tbl_shape.table
    rows_data = [
        ["服务模块", "责任团队", "月度目标（虚构）", "当前达成", "状态"],
        ["会员入驻建档", "招商运营组", "100% 档案完整", "98.5%", "正常推进"],
        ["商机智能匹配", "资源连接组", "响应 ≤ 4 小时", "2.1 小时", "超额达成"],
        ["活动报名签到", "社区服务组", "线上化 ≥ 90%", "96.0%", "超额达成"],
        ["知识库 SOP 更新", "标准建设组", "月增 ≥ 15 篇", "18 篇", "正常推进"],
        ["工位合约续签", "资产管理组", "续约率 ≥ 82%", "85.2%", "正常推进"],
    ]
    for r_i, row_vals in enumerate(rows_data):
        for c_i, val in enumerate(row_vals):
            tbl.cell(r_i, c_i).text = val
    _style_table(tbl, [2.6, 2.2, 2.6, 2.2, 2.43], palette)
    s13.placeholders[2].text = "注：以上表格内数据与团队名均为虚构测试示例，不含任何真实企业或个人信息。"
    _apply_footer(s13, 13)

    # 14. 时间线
    s14 = prs.slides.add_slide(by_name["时间线"])
    s14.placeholders[0].text = "一期平台建设关键里程碑时间线"
    s14.placeholders[1].text = "30 周分 6 个阶段推进，实现数据底座与业务应用平滑上线"
    milestones = [
        ("Stage 1–2\n基础与权限底座", ["• 组织/站点/软删除模型", "• 品牌规范与视觉母版", "• RBAC 权限与审计日志"]),
        ("Stage 3–4\n核心业务工作台", ["• 会员 CRM 与合同台账", "• 知识库与 SOP 检索", "• 商机流转与对接工作台"]),
        ("Stage 5\n双端触点上线", ["• 微信小程序会员端", "• 官网与活动报名签到", "• AI 助手与管家服务"]),
        ("Stage 6\n驾驶舱与验收", ["• 管理驾驶舱经营分析", "• 私有云部署与压测", "• 全面集成验收交付"]),
    ]
    for i, (mtitle, bullets) in enumerate(milestones):
        _set_lines(
            s14.placeholders[i + 2],
            [(mtitle, 15, True, dk2), *[(b, 13, False, dk1) for b in bullets]],
        )
    _apply_footer(s14, 14)

    # 15. 流程图
    s15 = prs.slides.add_slide(by_name["流程图"])
    s15.placeholders[0].text = "会员企业资源对接端到端业务流程"
    s15.placeholders[1].text = "全流程线上留痕、AI 辅助初筛、关键节点由业务专员人工确认"
    steps = [
        ("发布需求", ["会员在小程序或工作台提交合作意向与标签"]),
        ("AI 初筛匹配", ["模型基于行业/区域/能力生成推荐清单"]),
        ("专员核实", ["运营专员电话或工作台确认双方真实意愿"]),
        ("到场撮合", ["预约空间会议室完成三方对接与纪要沉淀"]),
        ("签约归档", ["回写商机状态与成果案例，进入复购培育"]),
    ]
    for i, (stitle, bullets) in enumerate(steps):
        _set_lines(
            s15.placeholders[i + 2],
            [(stitle, 15, True, acc1 if i % 2 == 0 else acc2), *[(b, 13, False, dk1) for b in bullets]],
        )
    _apply_footer(s15, 15)

    # 16. 结束页
    s16 = prs.slides.add_slide(by_name["结束页"])
    _set_lines(s16.placeholders[0], [("感谢聆听 · 共建产业连接生态", 40, True, lt1)])
    _set_lines(s16.placeholders[1], [("会员空间平台 · 示范演示文稿（请通过内部工作台发起协作与反馈）", 17, False, lt2)])
    _apply_footer(s16, 16, dark=True)


def _add_5_guide_slides(prs: Presentation, palette: dict[str, Any], *, start_num: int = 17) -> None:
    """Append the mandatory 5-page usage guide using ONLY real layout placeholders."""
    by_name = {lay.name: lay for lay in prs.slide_layouts}
    colors = palette["theme_colors_12"]
    dk1 = colors["dk1"]["hex"]
    dk2 = colors["dk2"]["hex"]
    acc1 = colors["accent1"]["hex"]
    acc2 = colors["accent2"]["hex"]
    acc3 = colors["accent3"]["hex"]
    fonts = palette["fonts"]["fallbacks"]

    # Guide 1/5: 版式选择
    g1 = prs.slides.add_slide(by_name["表格"])
    g1.placeholders[0].text = "使用指南 1/5：16 种版式选择决策矩阵"
    t1 = g1.placeholders[1].insert_table(7, 4).table
    rows1 = [
        ["信息类型", "推荐版式（从版式列表选取）", "适用场景", "核心要点"],
        ["开场与过渡", "封面 / 目录 / 章节页 / 结束页", "开篇定调、议程导航、主题切换", "每页控制在 1 个主题，不堆砌正文"],
        ["观点与对比", "标题加正文 / 两栏 / 三栏卡片", "方案阐述、现状对比、三大支柱", "每栏 ≤ 4 条要点，保持留白"],
        ["视觉与空间", "左图右文 / 全幅图片", "空间实景、架构配图、品牌愿景", "优先 4:3 或 16:9 高清图"],
        ["核心指标", "关键数字大字报", "经营成果汇报、季度亮点总结", "严格 3 组 KPI，配一句结论"],
        ["数据图表", "柱状图 / 折线图 / 环形图", "对比 / 趋势 / 占比结构分析", "使用原生图表，按分类色板配色"],
        ["明细与流程", "表格 / 时间线 / 流程图", "台账对比、里程碑与业务流", "表格 ≤ 6 行 5 列，流程 ≤ 5 步"],
    ]
    for r_i, rv in enumerate(rows1):
        for c_i, v in enumerate(rv):
            t1.cell(r_i, c_i).text = v
    _style_table(t1, [2.1, 3.6, 3.2, 3.13], palette)
    g1.placeholders[2].text = "提示：切换或新建页面时请使用「版式」列表的 16 个命名版式，切勿复制空白页手动堆砌。"
    _apply_footer(g1, start_num)

    # Guide 2/5: 文字量上限 & 字体回退
    g2 = prs.slides.add_slide(by_name["两栏"])
    g2.placeholders[0].text = "使用指南 2/5：文字量上限与字体回退规范"
    _set_lines(
        g2.placeholders[1],
        [
            ("各区域文字量建议上限", 17, True, acc1),
            ("• 页面主标题：≤ 18 个汉字（单行展示，不折行）", 14, False, dk1),
            ("• 导语 / 结论句：≤ 35 个汉字（先讲结论再展开）", 14, False, dk1),
            ("• 正文要点：单页 ≤ 5 条，每条 ≤ 28 字（不超过 2 行）", 14, False, dk1),
            ("• 三栏卡片：每卡标题 ≤ 10 字，要点 ≤ 3 条", 14, False, dk1),
            ("• 流程图 / 时间线：每节点 ≤ 25 字，避免大段粘贴", 14, False, dk1),
        ],
    )
    _set_lines(
        g2.placeholders[2],
        [
            ("中西文主题字体与缺失回退方案", 17, True, acc2),
            ("• 主题主字体：中文 PingFang SC / 英文 Inter", 14, False, dk1),
            (f"• macOS 回退：{fonts['macos']}", 14, False, dk1),
            (f"• Windows 回退：{fonts['windows']}", 14, False, dk1),
            (f"• Linux / 开源环境：{fonts['linux_opensource']}", 14, False, dk1),
            ("• 对外分发 PDF 时建议勾选嵌入字体或输出高清图片确认版式", 14, False, dk1),
        ],
    )
    _apply_footer(g2, start_num + 1)

    # Guide 3/5: 图片裁切与图标使用
    g3 = prs.slides.add_slide(by_name["两栏"])
    g3.placeholders[0].text = "使用指南 3/5：图片裁切比例与品牌图标规范"
    _set_lines(
        g3.placeholders[1],
        [
            ("图片裁切与占位符填充规则", 17, True, acc1),
            ("• 「左图右文」占位区：固定 6.10×5.28 英寸，建议原图 ≥ 1200×900", 14, False, dk1),
            ("• 「全幅图片」占位区：16:9（1920×1080），底部 2.75 英寸为暗色遮罩区", 14, False, dk1),
            ("• 人物或建筑主体须避开底部遮罩区，禁止强行拉伸变形（保持等比裁切）", 14, False, dk1),
            ("• 严禁使用含第三方真实商标或未经授权的网图", 14, False, dk1),
        ],
    )
    _set_lines(
        g3.placeholders[2],
        [
            ("品牌图标组使用规范（对齐 S2-BRAND-010/011）", 17, True, acc2),
            ("• 全部图标源自统一 24px 网格 SVG（viewBox 0 0 24 24，currentColor）", 14, False, dk1),
            ("• 卡片/列表图标建议尺寸 0.35–0.55 英寸，保持线性或面性风格一致", 14, False, dk1),
            ("• 图标着色仅允许使用主题着色 1–3 或深海蓝 dk2，禁止彩虹混色", 14, False, dk1),
            ("• 若上游交付新版 SVG 图标包，可放回 assets/icons/ 一键重新生成", 14, False, dk1),
        ],
    )
    _apply_footer(g3, start_num + 2)

    # Guide 4/5: 主题色 12 槽位与图表用色
    g4 = prs.slides.add_slide(by_name["表格"])
    g4.placeholders[0].text = "使用指南 4/5：12 主题色槽位与图表分类色板规范"
    t4 = g4.placeholders[1].insert_table(7, 4).table
    rows4 = [
        ["主题槽位 / 色板", "当前 HEX（参数化）", "对比度 / 适用范围", "图表系列顺序"],
        ["dk1 / lt1", f"#{colors['dk1']['hex']} / #{colors['lt1']['hex']}", "15.9:1（正文与纯白背景）", "仅作文字与底色，不作数据系列"],
        ["dk2 / lt2", f"#{colors['dk2']['hex']} / #{colors['lt2']['hex']}", "13.3:1（封面底色 / 卡片底纹）", "表头底色 / 斑马纹浅底"],
        ["accent1 / accent2", f"#{colors['accent1']['hex']} / #{colors['accent2']['hex']}", "6.6:1 / 4.3:1（主蓝 / 青碧）", "第 1 系列（#0052D9）、第 2 系列（#0E8A78）"],
        ["accent3 / accent4", f"#{colors['accent3']['hex']} / #{colors['accent4']['hex']}", "大字与图形 ≥ 3:1（琥珀 / 靛紫）", "第 3 系列（#D97706）、第 4 系列（#5E4AE3）"],
        ["accent5 / accent6", f"#{colors['accent5']['hex']} / #{colors['accent6']['hex']}", "信息天蓝 / 成功绿", "第 5 系列（#0284C7）、第 6 系列（#16A34A）"],
        ["hlink / folHlink", f"#{colors['hlink']['hex']} / #{colors['folHlink']['hex']}", "超链接 / 已访问链接", "引用与外部链接状态色"],
    ]
    for r_i, rv in enumerate(rows4):
        for c_i, v in enumerate(rv):
            t4.cell(r_i, c_i).text = v
    _style_table(t4, [2.4, 2.7, 3.5, 3.43], palette)
    g4.placeholders[2].text = "说明：本表数值存放在 config/brand_palette.json，接入 S2-BRAND-005/006 正式色值表后可一键全量刷新。"
    _apply_footer(g4, start_num + 3)

    # Guide 5/5: 常见错误与自检清单
    g5 = prs.slides.add_slide(by_name["三栏卡片"])
    g5.placeholders[0].text = "使用指南 5/5：常见错误与交付前自检清单"
    g5.placeholders[1].text = "严守版式占位符、原生图表与数据脱敏红线"
    _set_lines(
        g5.placeholders[2],
        [
            ("错误 1：用文本框代替占位符", 16, True, acc3),
            ("• 反例：在空白页手拉普通文本框填标题与正文。", 13, False, dk1),
            ("• 问题：切换版式或重置母版时样式完全错乱。", 13, False, dk1),
            ("• 正解：全部可编辑文字必须落在版式占位符内。", 13, False, dk2),
        ],
    )
    _set_lines(
        g5.placeholders[3],
        [
            ("错误 2：图表截图贴图或乱改配色", 16, True, acc3),
            ("• 反例：把 Excel 图表截成静态图粘贴，或自选高饱和荧光色。", 13, False, dk1),
            ("• 问题：无法二次改数，且破坏品牌一致性。", 13, False, dk1),
            ("• 正解：使用柱状/折线/环形原生图表并按分类色板排序。", 13, False, dk2),
        ],
    )
    _set_lines(
        g5.placeholders[4],
        [
            ("错误 3：泄露真实数据与体积超标", 16, True, acc1),
            ("• 反例：出现真实客户名/手机号，或嵌入未压缩几十 MB 大图。", 13, False, dk1),
            ("• 检查：页脚含「会员空间平台」与页码，整包 ≤ 20 MB。", 13, False, dk1),
            ("• 检查：示范内容 100% 虚构，交付同时附 .pptx 与 .potx。", 13, False, dk2),
        ],
    )
    _apply_footer(g5, start_num + 4)


def _export_color_system_csv(out_csv: Path, palette: dict[str, Any]) -> None:
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    with out_csv.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["category", "slot_or_index", "name", "hex", "usage"])
        for slot, meta in palette["theme_colors_12"].items():
            w.writerow(["theme_12_slot", slot, meta["name"], f"#{meta['hex']}", meta["usage"]])
        for item in palette["dataviz_categorical_palette"]:
            w.writerow(["dataviz_categorical", f"series_{item['index']}", item["name"], f"#{item['hex']}", "原生图表系列按序使用"])
        for k, hx in palette["neutral_scale"].items():
            w.writerow(["neutral_scale", k, f"中性灰 {k}", f"#{hx}", "文字/边框/分割线/底色"])


def _export_usage_guide_md(out_md: Path, palette: dict[str, Any]) -> None:
    fonts = palette["fonts"]["fallbacks"]
    lines = [
        "# 会员空间平台 · 16:9 演示文稿模板 5 页使用指南",
        "",
        "## 1. 版式选择决策指南",
        "- 共内置 16 个命名版式：`封面`、`目录`、`章节页`、`标题加正文`、`两栏`、`三栏卡片`、`左图右文`、`全幅图片`、`关键数字大字报`、`柱状图`、`折线图`、`环形图`、`表格`、`时间线`、`流程图`、`结束页`。",
        "- 新建或切换页面时请直接从「版式」列表选择，严禁复制空白页手拉普通文本框。",
        "",
        "## 2. 文字量上限与字体回退",
        "- 主标题 ≤ 18 字、导语 ≤ 35 字、正文每页 ≤ 5 条（每条 ≤ 28 字）。",
        "- 主题中西文字体：`PingFang SC` + `Inter`。",
        f"- 缺少品牌字体时的回退字体：macOS `{fonts['macos']}` / Windows `{fonts['windows']}` / Linux 开源 `{fonts['linux_opensource']}`。",
        "",
        "## 3. 图片裁切与品牌图标",
        "- 「左图右文」图框 `6.10×5.28\"`（建议 ≥1200×900），「全幅图片」`13.333×7.5\"`（1920×1080）。",
        "- 图标取自 `assets/icons/`（24×24 `viewBox=" + '"0 0 24 24"' + "` `currentColor`），仅使用主题着色或深海蓝。",
        "",
        "## 4. 主题色 12 槽位与图表用色",
        "- 12 个主题色槽位完整填入 `ppt/theme/theme1.xml`，见 [`docs/color_system.csv`](color_system.csv)。",
        "- 柱状图 / 折线图 / 环形图均为原生可编辑图表，系列颜色依次使用数据可视化分类色板 1–8。",
        "",
        "## 5. 常见错误与合规红线",
        "- 禁止用普通文本框替代占位符；禁止静态图替代原生图表；禁止出现真实客户名、真实个人手机号/邮箱；模板总体积 ≤ 20 MB；页脚统一保留「会员空间平台」与页码。",
        "",
    ]
    out_md.write_text("\n".join(lines), encoding="utf-8")


def build_all() -> dict[str, Path]:
    palette = load_palette()
    asset_dir = generate_all_assets()
    out_dir = ROOT / "output"
    out_dir.mkdir(parents=True, exist_ok=True)

    base_pptx = out_dir / "_base_16layouts.pptx"
    create_base_template_pptx(base_pptx, palette)

    # 1. Main deliverable: 21-slide .pptx (16 layout showcases + 5-page usage guide)
    prs_main = Presentation(str(base_pptx))
    _add_16_showcase_slides(prs_main, palette, asset_dir)
    _add_5_guide_slides(prs_main, palette)
    main_pptx = out_dir / "会员空间平台-16x9模板与使用指南.pptx"
    prs_main.save(str(main_pptx))

    # 2. Clean .potx template (all 16 named layouts + 1 starter cover slide)
    prs_potx_src = Presentation(str(base_pptx))
    by_name = {lay.name: lay for lay in prs_potx_src.slide_layouts}
    s_cover = prs_potx_src.slides.add_slide(by_name["封面"])
    _set_lines(s_cover.placeholders[0], [("会员空间平台 · 演示文稿标题", 38, True, palette["theme_colors_12"]["lt1"]["hex"])])
    _set_lines(s_cover.placeholders[1], [("请从「新建幻灯片 / 版式」选择 16 种命名版式开始编写", 20, False, palette["theme_colors_12"]["lt2"]["hex"])])
    _set_lines(s_cover.placeholders[2], [("汇报部门 · 日期 · 版本号（示例占位）", 13, False, "C9D6EA")])
    _apply_footer(s_cover, 1, dark=True)
    potx_src_pptx = out_dir / "_potx_src.pptx"
    prs_potx_src.save(str(potx_src_pptx))
    main_potx = out_dir / "会员空间平台-16x9模板.potx"
    convert_pptx_to_potx(potx_src_pptx, main_potx)

    # 3. Standalone 5-page usage guide .pptx
    prs_guide = Presentation(str(base_pptx))
    _add_5_guide_slides(prs_guide, palette, start_num=1)
    guide_pptx = out_dir / "会员空间平台-5页使用指南.pptx"
    prs_guide.save(str(guide_pptx))

    # Clean up temporary intermediate files
    base_pptx.unlink(missing_ok=True)
    potx_src_pptx.unlink(missing_ok=True)

    # 4. Export color system CSV & markdown usage guide
    color_csv = ROOT / "docs" / "color_system.csv"
    usage_md = ROOT / "docs" / "USAGE_GUIDE.md"
    _export_color_system_csv(color_csv, palette)
    _export_usage_guide_md(usage_md, palette)

    # Keep a clean ASCII copy/symlink alias in docs? No, Chinese filenames work natively in UTF-8 zip/git/LibreOffice.
    return {
        "main_pptx": main_pptx,
        "main_potx": main_potx,
        "guide_pptx": guide_pptx,
        "color_csv": color_csv,
        "usage_md": usage_md,
    }


if __name__ == "__main__":
    # Clean previous temp output if any
    shutil.rmtree(ROOT / "output", ignore_errors=True)
    outputs = build_all()
    for k, p in outputs.items():
        sz_kb = round(p.stat().st_size / 1024, 1)
        print(f"BUILT {k}: {p} ({sz_kb} KB)")

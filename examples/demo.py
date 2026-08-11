"""DocGen Kit 演示 — 生成真实的商业文档。

运行方式:
    python demo.py                          # 生成默认示例
    python demo.py --project "智慧园区管理系统" --company "云创科技"   # 自定义

输出:
    examples/output/demo_proposal.docx     # 完整项目提案
    examples/output/demo_pitch.pptx        # 路演PPT
"""

import sys
import os
import argparse
from datetime import datetime

# 让 demo 能找到 docgen_kit 包
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from docgen_kit import DocxBuilder, PptxBuilder
from docgen_kit.pptx_builder import Palette


OUTPUT_DIR = os.path.join(os.path.dirname(__file__), "output")
os.makedirs(OUTPUT_DIR, exist_ok=True)


def generate_proposal(project_name: str, company_name: str) -> str:
    """生成一份完整的项目提案文档."""
    doc = DocxBuilder()
    doc.set_line_spacing(1.4)

    # ── 封面 ──
    doc.empty_line(6)
    doc.centered(project_name, size=24, bold=True)
    doc.empty_line()
    doc.centered(f"项目解决方案", size=16, bold=False)
    doc.empty_line(3)
    doc.centered(f"{company_name}", size=12, bold=True)
    doc.centered(f"{datetime.now().strftime('%Y年%m月')}", size=10)
    doc.page_break()

    # ── 第一章：项目背景 ──
    doc.h1("一、项目背景")
    doc.body(
        f"随着企业数字化转型的深入推进，{company_name}在业务快速发展的过程中，"
        f"面临以下核心挑战：现有系统难以支撑日益增长的业务需求，数据孤岛问题突出，"
        f'运营效率亟待提升。经管理层研究决定，启动“{project_name}”项目，'
        f'旨在构建统一的数字化管理平台，实现业务流程的全面优化。'
    )

    doc.h2("1.1 现状分析")
    doc.body("当前业务运营中存在的主要问题包括：")
    doc.table(
        ["序号", "问题领域", "现状描述", "影响程度"],
        [
            ["1", "数据管理", "多系统数据不互通，人工汇总耗时", "高"],
            ["2", "流程审批", "纸质单据流转，平均审批周期 5 天", "高"],
            ["3", "客户服务", "无统一服务平台，响应时效不稳定", "中"],
            ["4", "报表统计", "月度经营报告需 3 人天完成", "中"],
        ],
    )

    doc.h2("1.2 建设目标")
    doc.body(
        f"本项目计划在 6 个月内完成{project_name}的一期建设，"
        f"实现以下核心目标：打通核心业务数据链路，将审批效率提升 60% 以上，"
        f"客户服务响应时间缩短至 2 小时内，经营报表实现自动生成和实时推送。"
    )

    # ── 第二章：技术方案 ──
    doc.page_break()
    doc.h1("二、技术方案")

    doc.h2("2.1 总体架构")
    doc.body(
        f"{project_name}采用前后端分离的微服务架构。"
        f"前端基于 React 框架构建响应式管理后台，"
        f"后端采用 Node.js + Express 提供 RESTful API，"
        f"数据层使用 MySQL 关系数据库配合 Redis 缓存层，"
        f"集成 AI 大模型能力实现智能审批和异常预警。"
    )

    doc.h2("2.2 核心功能模块")
    doc.table(
        ["模块", "功能说明", "技术选型", "优先级"],
        [
            ["数据中台", "多源数据汇聚、清洗与可视化", "ETL + 数据仓库", "P0"],
            ["智能审批", "规则引擎 + AI 辅助决策", "Node.js + LLM API", "P0"],
            ["客户门户", "统一服务入口、工单追踪", "React + PWA", "P1"],
            ["报表引擎", "自动生成经营分析报告", "python-docx + 定时任务", "P1"],
        ],
    )

    doc.h2("2.3 安全保障")
    doc.body(
        "系统采用 JWT + RBAC 权限模型，所有接口强制认证。"
        "数据传输使用 TLS 1.3 加密，关键业务数据落盘加密。"
        "完整的操作审计日志，满足等保三级合规要求。"
    )

    # ── 第三章：实施计划 ──
    doc.page_break()
    doc.h1("三、实施计划")

    doc.h2("3.1 项目排期")
    doc.table(
        ["阶段", "时间", "交付物", "负责人"],
        [
            ["需求调研", "第 1-2 周", "需求文档、原型设计", "产品团队"],
            ["系统开发", "第 3-10 周", "核心功能模块开发", "研发团队"],
            ["联调测试", "第 11-14 周", "测试报告、性能基准", "测试团队"],
            ["上线部署", "第 15-16 周", "生产环境部署", "运维团队"],
            ["试运行", "第 17-20 周", "用户培训、问题修复", "全体"],
        ],
    )

    doc.h2("3.2 费用估算")
    doc.table(
        ["费用类别", "预算（万元）", "说明"],
        [
            ["软件研发", "45", "含前端、后端、测试"],
            ["服务器及基础设施", "8", "云服务器、数据库、CDN"],
            ["第三方服务", "5", "AI API 调用费用"],
            ["培训与运维", "4", "用户培训与 3 个月运维"],
            ["合计", "62", "含税总价"],
        ],
    )

    # ── 第四章：预期收益 ──
    doc.page_break()
    doc.h1("四、预期收益")
    doc.body(f"{project_name}上线后，预计将带来以下可量化的业务价值：")
    doc.empty_line()
    doc.table(
        ["指标", "现状", "目标值", "提升幅度"],
        [
            ["审批效率", "5 天/单", "2 天/单", "↑ 60%"],
            ["客户响应时间", "4 小时", "2 小时以内", "↑ 50%"],
            ["报表生成周期", "3 人天", "30 分钟", "↑ 99%"],
            ["数据准确率", "85%", "99%", "↑ 14%"],
        ],
    )
    doc.empty_line()
    doc.body(
        f"以上收益基于{company_name}当前业务量估算。"
        f"项目上线 3 个月后将进行实际效果评估并出具 ROI 报告。"
    )

    path = os.path.join(OUTPUT_DIR, "demo_proposal.docx")
    return doc.save(path)


def generate_pitch(project_name: str, company_name: str) -> str:
    """生成一份路演 PPT."""
    ppt = PptxBuilder(16, 9)

    # Slide 1: 封面
    s = ppt.add_blank_slide()
    ppt.bg(s, Palette.WHITE)
    ppt.title(s, 1.5, 2.5, project_name, size=48)
    ppt.line(s, 1.5, 4.2, width=1.5)
    ppt.subtitle(s, 1.5, 4.5, f"{company_name} · {datetime.now().strftime('%Y.%m')}")

    # Slide 2: 问题
    s = ppt.add_blank_slide()
    ppt.bg(s, Palette.WHITE)
    ppt.title(s, 1.0, 0.5, "我们面对的问题", size=40)
    ppt.line(s, 1.0, 1.5, width=1.0)
    ppt.body(s, 1.0, 2.0, "数据孤岛：多系统互不联通，人工汇总效率低下", size=20)
    ppt.body(s, 1.0, 2.6, "审批瓶颈：纸质流转，平均 5 天完成一个审批", size=20)
    ppt.body(s, 1.0, 3.2, "服务滞后：缺少统一平台，客户体验不可控", size=20)
    ppt.body(s, 1.0, 3.8, "报表困难：月度报告需 3 人天，且易出错", size=20)

    # Slide 3: 方案
    s = ppt.add_blank_slide()
    ppt.bg(s, Palette.WHITE)
    ppt.title(s, 1.0, 0.5, "我们的解决方案", size=40)
    ppt.line(s, 1.0, 1.5, width=1.0)
    # 四个卡片
    cards = [
        ("数据中台", "多源汇聚\n实时可视"),
        ("智能审批", "规则引擎\nAI辅助"),
        ("客户门户", "统一入口\n工单追踪"),
        ("报表引擎", "自动生成\n一键导出"),
    ]
    for i, (title, desc) in enumerate(cards):
        x = 1.0 + i * 3.2
        ppt.card(s, x, 2.2, 2.8, 2.5)
        ppt.textbox(
            s, x + 0.3, 2.4, 2.2, 0.6,
            title, size=20, bold=True, color=Palette.DARK_BLUE,
        )
        ppt.textbox(
            s, x + 0.3, 3.1, 2.2, 1.2,
            desc, size=14, color=Palette.BODY,
        )

    # Slide 4: 实施
    s = ppt.add_blank_slide()
    ppt.bg(s, Palette.WHITE)
    ppt.title(s, 1.0, 0.5, "实施路线图", size=40)
    ppt.line(s, 1.0, 1.5, width=1.0)
    phases = [
        ("第 1-2 周", "需求调研\n原型设计"),
        ("第 3-10 周", "系统开发\n核心模块"),
        ("第 11-14 周", "联调测试\n性能基准"),
        ("第 15-20 周", "上线部署\n试运行"),
    ]
    for i, (time, task) in enumerate(phases):
        x = 1.0 + i * 3.2
        ppt.textbox(
            s, x, 2.3, 3.0, 0.5,
            time, size=18, bold=True, color=Palette.DARK_BLUE,
        )
        ppt.line(s, x, 2.9, width=2.5)
        ppt.textbox(
            s, x, 3.1, 2.8, 1.0,
            task, size=14, color=Palette.BODY,
        )

    # Slide 5: 收益
    s = ppt.add_blank_slide()
    ppt.bg(s, Palette.WHITE)
    ppt.title(s, 1.0, 0.5, "预期收益", size=40)
    ppt.line(s, 1.0, 1.5, width=1.0)
    metrics = [
        ("审批效率", "↑ 60%", "5天 → 2天"),
        ("响应时间", "↑ 50%", "4h → 2h以内"),
        ("报表周期", "↑ 99%", "3人天 → 30分钟"),
        ("数据准确", "↑ 14%", "85% → 99%"),
    ]
    for i, (metric, delta, desc) in enumerate(metrics):
        x = 1.0 + i * 3.2
        ppt.card(s, x, 2.2, 2.8, 2.5)
        ppt.textbox(
            s, x + 0.3, 2.4, 2.2, 0.6,
            metric, size=16, bold=True, color=Palette.DGRAY,
        )
        ppt.textbox(
            s, x + 0.3, 3.2, 2.2, 0.6,
            delta, size=28, bold=True, color=Palette.DARK_BLUE,
        )
        ppt.textbox(
            s, x + 0.3, 3.8, 2.2, 0.5,
            desc, size=12, color=Palette.MUTE,
        )

    # Slide 6: 结尾
    s = ppt.add_blank_slide()
    ppt.bg(s, Palette.LGRAY)
    ppt.title(s, 1.5, 2.5, "谢谢", size=56)
    ppt.body(s, 1.5, 3.8, f"{company_name} · 期待与您的合作", size=18)

    path = os.path.join(OUTPUT_DIR, "demo_pitch.pptx")
    return ppt.save(path)


def main():
    parser = argparse.ArgumentParser(
        description="DocGen Kit 演示 — 一键生成项目方案和路演PPT"
    )
    parser.add_argument(
        "--project", default="智慧园区管理系统",
        help="项目名称 (默认: 智慧园区管理系统)"
    )
    parser.add_argument(
        "--company", default="云创科技",
        help="公司名称 (默认: 云创科技)"
    )
    args = parser.parse_args()

    print(f"🚀 DocGen Kit 演示")
    print(f"   项目: {args.project}")
    print(f"   公司: {args.company}")
    print()

    docx_path = generate_proposal(args.project, args.company)
    print(f"✅ Word 提案已生成: {docx_path}")

    pptx_path = generate_pitch(args.project, args.company)
    print(f"✅ PPT 路演已生成:  {pptx_path}")

    print()
    print("📁 所有输出文件在 examples/output/ 目录下")
    print("   可以发给客户/同事/领导，效果跟花了3天手写的一样。")


if __name__ == "__main__":
    main()

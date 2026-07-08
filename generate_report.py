"""
测试报告自动生成脚本
读取 CSV/Excel 测试数据 → 生成格式化的 Excel 和 Word 报告

依赖安装：pip install pandas openpyxl python-docx
"""

import pandas as pd
from datetime import datetime
from pathlib import Path

# ============================================================
# 1. 读取数据（这里用 CSV，实际工作中也可以读 Excel、数据库、API）
# ============================================================
DATA_FILE = Path(__file__).parent / "test_data.csv"
df = pd.read_csv(DATA_FILE)

# ============================================================
# 2. 数据概览统计
# ============================================================
total    = len(df)
passed   = (df["状态"] == "PASS").sum()
failed   = (df["状态"] == "FAIL").sum()
pass_rate = passed / total * 100

# 按测试项目分组统计
project_stats = df.groupby("测试项目").agg(
    总数=("状态", "count"),
    通过=("状态", lambda x: (x == "PASS").sum()),
    失败=("状态", lambda x: (x == "FAIL").sum())
)
project_stats["通过率"] = (project_stats["通过"] / project_stats["总数"] * 100).round(1)

# 找出失败用例
failed_cases = df[df["状态"] == "FAIL"][["测试项目", "测试用例", "预期结果", "实际结果", "耗时(ms)"]]

# 耗时分析
avg_time  = df["耗时(ms)"].mean()
max_time  = df["耗时(ms)"].max()
min_time  = df["耗时(ms)"].min()

# ============================================================
# 3. 生成 Excel 报告（多 Sheet）
# ============================================================
excel_path = Path(__file__).parent / f"测试报告_{datetime.now():%Y%m%d}.xlsx"

with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
    # Sheet1: 概览
    summary_df = pd.DataFrame({
        "指标": ["总用例数", "通过", "失败", "通过率", "平均耗时(ms)", "最大耗时(ms)", "最小耗时(ms)"],
        "数值": [total, passed, failed, f"{pass_rate:.1f}%", f"{avg_time:.0f}", max_time, min_time]
    })
    summary_df.to_excel(writer, sheet_name="概览", index=False)

    # Sheet2: 各项目通过率
    project_stats.to_excel(writer, sheet_name="项目统计")

    # Sheet3: 全部数据明细
    df.to_excel(writer, sheet_name="数据明细", index=False)

    # Sheet4: 失败用例
    failed_cases.to_excel(writer, sheet_name="失败用例", index=False)

    # ---- 美化格式 ----
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    workbook = writer.book

    # 样式定义
    header_fill  = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font  = Font(name="微软雅黑", bold=True, color="FFFFFF", size=11)
    fail_fill    = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    pass_fill    = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    thin_border  = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )

    for sheet_name in workbook.sheetnames:
        ws = workbook[sheet_name]
        # 表头样式
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")

        # 自适应列宽
        for col_idx in range(1, ws.max_column + 1):
            max_width = 0
            for row in ws.iter_rows(min_col=col_idx, max_col=col_idx):
                for cell in row:
                    if cell.value:
                        # 中文字符按 2.2 宽度计算
                        char_width = sum(2.2 if '\u4e00' <= c <= '\u9fff' else 1 for c in str(cell.value))
                        max_width = max(max_width, char_width)
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_width + 4, 50)

        # 状态列上色（查找"状态"列或"通过率"列）
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                val = str(cell.value).strip() if cell.value else ""
                if val == "FAIL":
                    cell.fill = fail_fill
                elif val == "PASS":
                    cell.fill = pass_fill

    print(f"[Excel] 已生成: {excel_path}")

# ============================================================
# 4. 生成 Word 报告
# ============================================================
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

doc = Document()

# ---- 标题 ----
title = doc.add_heading("数字化测试报告", level=0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
doc.add_paragraph(f"生成时间：{datetime.now():%Y-%m-%d %H:%M:%S}").alignment = WD_ALIGN_PARAGRAPH.CENTER
doc.add_paragraph("─" * 50)

# ---- 1. 测试概览 ----
doc.add_heading("一、测试概览", level=1)
summary_data = [
    ["总用例数", str(total)],
    ["通过", f"{passed} ({pass_rate:.1f}%)"],
    ["失败", f"{failed} ({failed/total*100:.1f}%)"],
    ["平均耗时", f"{avg_time:.0f} ms"],
    ["耗时范围", f"{min_time} ~ {max_time} ms"],
]
table = doc.add_table(rows=len(summary_data), cols=2, style="Light Grid Accent 1")
table.alignment = WD_TABLE_ALIGNMENT.CENTER
for i, (key, val) in enumerate(summary_data):
    table.cell(i, 0).text = key
    table.cell(i, 1).text = val

doc.add_paragraph()

# ---- 2. 各项目统计 ----
doc.add_heading("二、各项目通过率", level=1)
table = doc.add_table(rows=len(project_stats) + 1, cols=4, style="Light Grid Accent 1")
table.alignment = WD_TABLE_ALIGNMENT.CENTER
for j, col_name in enumerate(["测试项目", "总数", "通过", "通过率"]):
    table.cell(0, j).text = col_name
for i, (proj, row) in enumerate(project_stats.iterrows()):
    table.cell(i + 1, 0).text = proj
    table.cell(i + 1, 1).text = str(row["总数"])
    table.cell(i + 1, 2).text = str(row["通过"])
    table.cell(i + 1, 3).text = f"{row['通过率']}%"

doc.add_paragraph()

# ---- 3. 失败用例分析 ----
doc.add_heading("三、失败用例分析", level=1)
if failed > 0:
    doc.add_paragraph(f"本次测试共 {failed} 个用例失败，详情如下：")
    table = doc.add_table(rows=failed + 1, cols=5, style="Light Grid Accent 1")
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, col_name in enumerate(["测试项目", "测试用例", "预期结果", "实际结果", "耗时(ms)"]):
        table.cell(0, j).text = col_name
        # 表头加粗
        for paragraph in table.cell(0, j).paragraphs:
            for run in paragraph.runs:
                run.bold = True
    for i, (_, row) in enumerate(failed_cases.iterrows()):
        table.cell(i + 1, 0).text = row["测试项目"]
        table.cell(i + 1, 1).text = row["测试用例"]
        table.cell(i + 1, 2).text = row["预期结果"]
        table.cell(i + 1, 3).text = row["实际结果"]
        table.cell(i + 1, 4).text = str(row["耗时(ms)"])
else:
    doc.add_paragraph("所有用例均通过 ✓")

doc.add_paragraph()

# ---- 4. 建议与结论 ----
doc.add_heading("四、结论与建议", level=1)
if pass_rate >= 95:
    doc.add_paragraph("✓ 本次测试通过率达标，建议进入下一阶段。")
elif pass_rate >= 80:
    doc.add_paragraph("⚠ 通过率偏低，建议优先修复失败用例后重新测试。")
else:
    doc.add_paragraph("✗ 通过率严重偏低，本次测试不予通过，请全面排查问题。")

# 针对具体失败用例给建议
for _, row in failed_cases.iterrows():
    case = row["测试用例"]
    if "超时" in str(row["实际结果"]):
        doc.add_paragraph(f"  → [{case}] 超时问题：检查网络稳定性，确认服务器认证配置。")
    if "0°C" in str(row["实际结果"]) or "0错误" in str(row["实际结果"]):
        doc.add_paragraph(f"  → [{case}] 数据异常：检查传感器供电和接线。")

word_path = Path(__file__).parent / f"测试报告_{datetime.now():%Y%m%d}.docx"
doc.save(word_path)
print(f"[Word] 已生成: {word_path}")

# ============================================================
# 5. 打印摘要（跑完脚本直接看结果）
# ============================================================
print(f"\n{'='*50}")
print(f"  报告生成完成！")
print(f"  总用例: {total} | 通过: {passed} | 失败: {failed} | 通过率: {pass_rate:.1f}%")
print(f"{'='*50}")

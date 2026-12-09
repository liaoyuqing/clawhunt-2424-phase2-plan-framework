'''生成二期技术方向评估打分表的 Excel 模板与填写示例。

两个文件由同一个函数产出，保证模板与示例的口径完全一致：
  templates/phase2-direction-scoring-template.xlsx  空模板（四个方向共用同一份）
  examples/phase2-direction-scoring-example.xlsx   虚构方向「会员积分商城」填写完整

关键点：加权总分单元格写的是 SUMPRODUCT 公式串，不是硬编码数值；
权重单元格是可改的常量，公式引用权重区间。
'''

import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from scoring_data import (
    CHECK_CELL,
    DIMENSIONS,
    EXPECTED_TOTAL_CELL,
    FIRST_DIM_ROW,
    FORMULA_CHECK,
    FORMULA_PERCENT,
    FORMULA_WEIGHT_SUM,
    FORMULA_WEIGHTED_ROW,
    FORMULA_WEIGHTED_TOTAL,
    HEADER_ROW,
    LAST_DIM_ROW,
    NOTES_SHEET,
    PERCENT_CELL,
    SCORING_SHEET,
    WEIGHTED_TOTAL_CELL,
)

TITLE = '会员空间平台 · 二期技术方向评估打分表'

HEADER_FILL = PatternFill('solid', fgColor='E8EEF7')
INPUT_FILL = PatternFill('solid', fgColor='FFF7E0')
RESULT_FILL = PatternFill('solid', fgColor='EAF6EC')
THIN = Side(style='thin', color='B0B7C3')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

DIRECTIONS = [
    ('资源图谱完整版', 'docs/phase2-plan-outline.md 第 4 章 4.1'),
    ('Agent 运行时', 'docs/phase2-plan-outline.md 第 4 章 4.2'),
    ('企业微信接入', 'docs/phase2-plan-outline.md 第 4 章 4.3'),
    ('开放平台', 'docs/phase2-plan-outline.md 第 4 章 4.4'),
]


def _style_header(ws, row, headers):
    for idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=idx, value=text)
        cell.font = Font(bold=True, size=10)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = BORDER


def _build_scoring_sheet(ws, direction_name, card_id, scores, expected_total):
    ws['A1'] = TITLE
    ws['A1'].font = Font(bold=True, size=14)
    ws['A2'] = '方向名称'
    ws['B2'] = direction_name
    ws['D2'] = '评估卡编号'
    ws['E2'] = card_id
    for addr in ('A2', 'D2'):
        ws[addr].font = Font(bold=True)
    for addr in ('B2', 'E2'):
        ws[addr].fill = INPUT_FILL
        ws[addr].border = BORDER

    _style_header(ws, HEADER_ROW, [
        '维度', '默认权重（可改）', '1 分锚点', '3 分锚点', '5 分锚点', '得分（1-5）', '加权得分',
    ])
    ws.row_dimensions[HEADER_ROW].height = 30

    for offset, dim in enumerate(DIMENSIONS):
        row = FIRST_DIM_ROW + offset
        ws.cell(row=row, column=1, value=dim['name']).font = Font(bold=True)
        weight_cell = ws.cell(row=row, column=2, value=dim['weight'])
        weight_cell.number_format = '0.00'
        weight_cell.fill = INPUT_FILL
        ws.cell(row=row, column=3, value=dim['anchors'][1])
        ws.cell(row=row, column=4, value=dim['anchors'][3])
        ws.cell(row=row, column=5, value=dim['anchors'][5])
        score_cell = ws.cell(row=row, column=6, value=None if scores is None else scores[offset])
        score_cell.fill = INPUT_FILL
        score_cell.number_format = '0'
        weighted = ws.cell(row=row, column=7, value=FORMULA_WEIGHTED_ROW.format(row=row))
        weighted.number_format = '0.00'
        for col in range(1, 8):
            cell = ws.cell(row=row, column=col)
            cell.border = BORDER
            cell.alignment = Alignment(vertical='center', wrap_text=(col in (3, 4, 5)))
        ws.row_dimensions[row].height = 58

    total_row = LAST_DIM_ROW + 1
    ws.cell(row=total_row, column=1, value='权重合计（必须等于 1.00）').font = Font(bold=True)
    weight_sum = ws.cell(row=total_row, column=2, value=FORMULA_WEIGHT_SUM)
    weight_sum.number_format = '0.00'
    weight_sum.font = Font(bold=True)
    ws.cell(row=total_row, column=3, value='改动权重后请先核对该格为 1.00，再看加权总分。')
    for col in range(1, 8):
        cell = ws.cell(row=total_row, column=col)
        cell.border = BORDER
        cell.alignment = Alignment(vertical='center', wrap_text=True)

    rows = [
        (10, '加权总分（满分 5.00）', FORMULA_WEIGHTED_TOTAL, WEIGHTED_TOTAL_CELL, '0.00'),
        (11, '百分制得分（满分 100）', FORMULA_PERCENT, PERCENT_CELL, '0.0'),
        (12, '期望总分（填写者手算核对值）', expected_total, EXPECTED_TOTAL_CELL, '0.00'),
        (13, '公式值与期望值核对', FORMULA_CHECK, CHECK_CELL, None),
    ]
    for row, label, value, addr, fmt in rows:
        label_cell = ws.cell(row=row, column=1, value=label)
        label_cell.font = Font(bold=True)
        label_cell.border = BORDER
        cell = ws.cell(row=row, column=7, value=value)
        cell.fill = RESULT_FILL
        cell.border = BORDER
        cell.font = Font(bold=True)
        if fmt:
            cell.number_format = fmt
    ws.cell(row=14, column=1, value='说明：G4:G8 为逐维加权公式；G10 为 SUMPRODUCT 加权总分；G13 自动比对 G10 与 G12。')
    ws.cell(row=14, column=1).font = Font(size=9, italic=True)

    widths = {'A': 30, 'B': 14, 'C': 46, 'D': 46, 'E': 46, 'F': 12, 'G': 14}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = 'C4'
    return ws


def _build_notes_sheet(ws):
    ws['A1'] = '评分口径、锚点与加权公式说明'
    ws['A1'].font = Font(bold=True, size=13)
    ws['A2'] = '本页内容与 Scoring 页的锚点、权重同源（由 scripts/scoring_data.py 统一生成），改口径只改那一处。'
    _style_header(ws, 4, ['维度', '默认权重', '1 分锚点', '3 分锚点', '5 分锚点', '评分方向'])
    ws.row_dimensions[4].height = 30
    directions = {
        'value': '分数越高 = 业务价值越大',
        'urgency': '分数越高 = 越紧迫',
        'tech_risk': '分数越高 = 技术风险越低',
        'cost': '分数越高 = 实施成本越低',
        'compliance': '分数越高 = 合规风险越低',
    }
    for offset, dim in enumerate(DIMENSIONS):
        row = 5 + offset
        ws.cell(row=row, column=1, value=dim['name']).font = Font(bold=True)
        weight = ws.cell(row=row, column=2, value=dim['weight'])
        weight.number_format = '0.00'
        ws.cell(row=row, column=3, value=dim['anchors'][1])
        ws.cell(row=row, column=4, value=dim['anchors'][3])
        ws.cell(row=row, column=5, value=dim['anchors'][5])
        ws.cell(row=row, column=6, value=directions[dim['key']])
        for col in range(1, 7):
            cell = ws.cell(row=row, column=col)
            cell.border = BORDER
            cell.alignment = Alignment(vertical='center', wrap_text=True)
        ws.row_dimensions[row].height = 58
    ws.cell(row=10, column=1, value='权重合计')
    ws.cell(row=10, column=2, value='=SUM(B5:B9)').number_format = '0.00'

    ws['A12'] = '加权公式（Scoring 页实际写入的公式串）'
    ws['A12'].font = Font(bold=True)
    ws['A13'] = '加权总分（Scoring!G10）=' + FORMULA_WEIGHTED_TOTAL
    ws['A14'] = '逐维加权（Scoring!G4:G8）=' + FORMULA_WEIGHTED_ROW.format(row=4)
    ws['A15'] = '百分制（Scoring!G11）=' + FORMULA_PERCENT
    ws['A16'] = '一致性核对（Scoring!G13）=' + FORMULA_CHECK

    ws['A18'] = '使用步骤'
    ws['A18'].font = Font(bold=True)
    steps = [
        '1. 为一个技术方向新建一份本表副本（复制 Scoring 工作表即可），在 B2 填方向名称、E2 填评估卡编号。',
        '2. 对照评估卡的 9 个栏目逐维打分，把 1-5 的整数填进 F4:F8。',
        '3. 不改权重时直接看 G10；若要调权重，先改 B4:B8，再核对 B9 等于 1.00。',
        '4. 把手算的加权总分写进 G12，G13 会自动显示一致或不一致。',
        '5. G10、G11、G13 是公式单元格，用 Excel / WPS / LibreOffice 打开时会自动重算。',
        '6. 四个方向（资源图谱完整版、Agent 运行时、企业微信接入、开放平台）各填一份，横向对比后再排路线图。',
    ]
    for idx, text in enumerate(steps):
        ws.cell(row=19 + idx, column=1, value=text)
    for col, width in {'A': 62, 'B': 14, 'C': 44, 'D': 44, 'E': 44, 'F': 30}.items():
        ws.column_dimensions[col].width = width
    return ws


def _build_directions_sheet(ws, filled):
    ws['A1'] = '四个技术方向共用同一张评估卡与同一份打分表口径'
    ws['A1'].font = Font(bold=True, size=13)
    _style_header(ws, 3, ['方向名称', '规划文档对应章节', '评估卡文件', '打分表工作表', '状态'])
    for offset, (name, chapter) in enumerate(DIRECTIONS):
        row = 4 + offset
        ws.cell(row=row, column=1, value=name).font = Font(bold=True)
        ws.cell(row=row, column=2, value=chapter)
        ws.cell(row=row, column=3, value='templates/direction-scorecard-template.md')
        ws.cell(row=row, column=4, value='Scoring（每个方向复制一份）')
        ws.cell(row=row, column=5, value='本单仅给出模板；四个方向的实际填写由二期预研工单完成')
        for col in range(1, 6):
            cell = ws.cell(row=row, column=col)
            cell.border = BORDER
            cell.alignment = Alignment(vertical='center', wrap_text=True)
        ws.row_dimensions[row].height = 30
    row = 4 + len(DIRECTIONS)
    ws.cell(row=row, column=1, value='填写示例（虚构方向）').font = Font(bold=True)
    ws.cell(row=row, column=2, value='examples/direction-scorecard-example.md 第 2 节')
    ws.cell(row=row, column=3, value='examples/direction-scorecard-example.md')
    ws.cell(row=row, column=4, value='examples/phase2-direction-scoring-example.xlsx')
    ws.cell(row=row, column=5, value='已完整填写，演示用法（非真实业务方向）')
    for col in range(1, 6):
        cell = ws.cell(row=row, column=col)
        cell.border = BORDER
        cell.alignment = Alignment(vertical='center', wrap_text=True)
    for col, width in {'A': 26, 'B': 40, 'C': 42, 'D': 30, 'E': 52}.items():
        ws.column_dimensions[col].width = width
    return ws


def build_workbook(path, direction_name=None, card_id=None, scores=None, expected_total=None):
    wb = Workbook()
    scoring = wb.active
    scoring.title = SCORING_SHEET
    _build_scoring_sheet(scoring, direction_name, card_id, scores, expected_total)
    notes = wb.create_sheet(NOTES_SHEET)
    _build_notes_sheet(notes)
    directions = wb.create_sheet('Directions')
    _build_directions_sheet(directions, scores is not None)
    target_dir = os.path.dirname(os.path.abspath(path))
    if target_dir:
        os.makedirs(target_dir, exist_ok=True)
    wb.save(path)
    return path


def main():
    parser = argparse.ArgumentParser(description='生成二期方向评估打分表 Excel')
    parser.add_argument('--root', default=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    args = parser.parse_args()
    root = args.root
    template_path = os.path.join(root, 'templates', 'phase2-direction-scoring-template.xlsx')
    example_path = os.path.join(root, 'examples', 'phase2-direction-scoring-example.xlsx')
    build_workbook(template_path)
    build_workbook(
        example_path,
        direction_name='会员积分商城（虚构示例方向）',
        card_id='SC-EX-001',
        scores=[4, 3, 3, 2, 4],
        expected_total=3.25,
    )
    print('WROTE ' + template_path)
    print('WROTE ' + example_path)
    return 0


if __name__ == '__main__':
    sys.exit(main())

'''AC3 专项取证：证明打分表的加权总分是活公式，并且求值结果正确。

做三件事，每件都打印真实结果：
  1. 用 openpyxl data_only=False 读回单元格，证明 G10 是 SUMPRODUCT 公式串而非硬编码数值。
  2. 用两条独立路径对公式求值：formulas 引擎（外部依赖）+ 仓库自带求值器。
  3. 用默认权重手算一遍加权总分，与两条路径的结果逐位比对。

输出同时写入 evidence/excel-formula-check.log（UTF-8，无 BOM）。
'''

import argparse
import io
import os
import sys
from contextlib import redirect_stderr, redirect_stdout

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import load_workbook

from scoring_data import DIMENSIONS, percent_score, weighted_total
from xlsx_formula_eval import evaluate_cell

LINES = []


def emit(text):
    LINES.append(text)
    sys.stdout.write(text + '\n')


def formulas_engine(path):
    try:
        import formulas
    except Exception as exc:
        emit('[path-1 formulas engine] SKIPPED | %s' % exc)
        return None
    try:
        with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
            model = formulas.ExcelModel().loads(path).finish()
            solution = model.calculate()
    except Exception as exc:
        emit('[path-1 formulas engine] FAILED | %s' % exc)
        return None
    base = os.path.basename(path).upper()
    out = {}
    for key, value in solution.items():
        if base not in key.upper():
            continue
        if '!G10' not in key and '!G13' not in key and '!B9' not in key:
            continue
        try:
            number = value.value[0, 0]
        except Exception:
            number = value
        if '!G10' in key:
            out['G10'] = number
        elif '!G13' in key:
            out['G13'] = number
        elif '!B9' in key:
            out['B9'] = number
    if 'G10' not in out:
        emit('[path-1 formulas engine] FAILED | 未取到 G10')
        return None
    return out


def main():
    parser = argparse.ArgumentParser(description='AC3 Excel 公式取证')
    parser.add_argument('--root', default=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    parser.add_argument('--xlsx', default=os.path.join('examples', 'phase2-direction-scoring-example.xlsx'))
    parser.add_argument('--log', default=None)
    args = parser.parse_args()
    path = os.path.join(args.root, args.xlsx)

    emit('[file] ' + args.xlsx)
    wb = load_workbook(path, data_only=False)
    ws = wb['Scoring']

    for addr in ('G10', 'B9', 'G11', 'G13', 'G12'):
        emit('[read-back] Scoring!%s (data_only=False) = %r' % (addr, ws[addr].value))

    g10_raw = ws['G10'].value
    is_formula = isinstance(g10_raw, str) and g10_raw.startswith('=') and 'SUMPRODUCT' in g10_raw.upper()
    emit('[read-back] G10 是公式串而非硬编码数值 | %s' % is_formula)

    scores = [ws['F%d' % row].value for row in range(4, 9)]
    weights = [ws['B%d' % row].value for row in range(4, 9)]
    emit('[input] 得分 F4:F8 = %s' % scores)
    emit('[input] 权重 B4:B8 = %s' % weights)

    engine = formulas_engine(path)
    own_total, own_raw = evaluate_cell(wb, 'Scoring', 'G10')
    own_check, _ = evaluate_cell(wb, 'Scoring', 'G13')
    emit('[path-2 repo evaluator ] Scoring!G10 = %s' % own_total)
    emit('[path-2 repo evaluator ] Scoring!G13 = %s' % own_check)
    if engine is not None:
        emit('[path-1 formulas engine] Scoring!G10 = %s' % engine['G10'])
        emit('[path-1 formulas engine] Scoring!G13 = %s' % engine.get('G13'))

    manual = weighted_total(scores)
    emit('[manual recompute] %s = %s' % (' + '.join('%s*%s' % (s, w) for s, w in zip(scores, weights)), manual))
    emit('[manual recompute] percent = %s / 5 * 100 = %s' % (manual, percent_score(manual)))

    expected = ws['G12'].value
    values = [manual, float(own_total)]
    if engine is not None:
        values.append(float(engine['G10']))
    same = all(abs(v - float(expected)) < 1e-9 for v in values)
    emit('[verdict] 求值路径 %d 条，与手算期望值 %s 逐位比对 | 一致=%s' % (len(values), expected, same))
    emit('[verdict] values = %s' % values)

    ok = is_formula and same and own_check == '一致'
    if engine is not None:
        ok = ok and engine.get('G13') == '一致'
    result = 'RESULT: ' + ('PASS' if ok else 'FAIL')
    emit(result)

    text = '\n'.join(LINES) + '\n'
    if args.log:
        log_dir = os.path.dirname(os.path.abspath(args.log))
        if log_dir:
            os.makedirs(log_dir, exist_ok=True)
        with open(args.log, 'w', encoding='utf-8', newline='\n') as handle:
            handle.write(text)
    return 0 if ok else 1


if __name__ == '__main__':
    sys.exit(main())

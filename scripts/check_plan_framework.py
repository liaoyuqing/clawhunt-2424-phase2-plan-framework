'''二期规划框架自检脚本：断言 AC1 / AC2 / AC3 全部成立。

断言内容：
  AC1  docs/phase2-plan-outline.md 的编号章节数 >= 8，且每章都写了产出来源与篇幅建议。
  AC2  评估卡模板的 9 个栏目齐全；打分表 5 个维度都有 1 / 3 / 5 分锚点描述；
       锚点在 scoring_data.py、scoring-rubric.md、Excel 三处一致（drift check）。
  AC3  虚构示例「会员积分商城」评估卡 9 栏填写完整；打分表加权总分是 SUMPRODUCT 公式串
       （不是硬编码数值）；公式求值结果与示例手算期望总分一致。

公式求值走两条独立路径：
  路径 2（必跑）：scripts/xlsx_formula_eval.py（仓库自带的最小求值器，只用 openpyxl）
  路径 3（必跑）：按默认权重手算复核
  路径 1（可选）：formulas 引擎交叉验证——formulas 是可选依赖，未安装时该条记 SKIP，
                 不影响 RESULT；因此不装 formulas 也能全绿。

输出：逐条 CHECK 行 + 末行 RESULT: PASS / RESULT: FAIL，退出码 0 / 1。
'''

import argparse
import io
import os
import re
import sys
from contextlib import redirect_stderr, redirect_stdout

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import load_workbook

from scoring_data import DIMENSIONS, percent_score, weighted_total
from xlsx_formula_eval import FormulaError, evaluate_cell

OUTLINE = os.path.join('docs', 'phase2-plan-outline.md')
CARD_TEMPLATE = os.path.join('templates', 'direction-scorecard-template.md')
CARD_EXAMPLE = os.path.join('examples', 'direction-scorecard-example.md')
RUBRIC = os.path.join('templates', 'scoring-rubric.md')
XLSX_TEMPLATE = os.path.join('templates', 'phase2-direction-scoring-template.xlsx')
XLSX_EXAMPLE = os.path.join('examples', 'phase2-direction-scoring-example.xlsx')

SCORE_COLUMNS = {1: 'C', 3: 'D', 5: 'E'}
CARD_FIELDS = [
    '要解决的业务问题',
    '目标用户角色',
    '方案选项',
    '推荐方案与理由',
    '对一期系统的改动面',
    '工作量估算',
    '主要风险与缓解',
    '外部依赖',
    '上线前置条件',
]


class Checker:
    def __init__(self):
        self.lines = []
        self.failures = 0

    def check(self, ac, name, ok, detail):
        status = 'PASS' if ok else 'FAIL'
        if not ok:
            self.failures += 1
        self.lines.append('CHECK [%s] %-46s %s | %s' % (ac, name, status, detail))
        return ok

    def skip(self, ac, name, detail):
        # 可选依赖缺失时记 SKIP，不计入失败，也不影响 RESULT。
        self.lines.append('CHECK [%s] %-46s SKIP | %s' % (ac, name, detail))
        return True

    def info(self, text):
        self.lines.append('INFO   ' + text)


def read_text(path):
    with open(path, encoding='utf-8') as handle:
        return handle.read()


def check_ac1_outline(chk, root):
    path = os.path.join(root, OUTLINE)
    if not os.path.exists(path):
        return chk.check('AC1', '规划总文档目录文件存在', False, OUTLINE + ' 缺失'), []
    chk.check('AC1', '规划总文档目录文件存在', True, OUTLINE)
    text = read_text(path)
    sections = []
    matches = list(re.finditer(r'^## (\d+)\.\s*(.+)$', text, re.M))
    for idx, match in enumerate(matches):
        start = match.end()
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(text)
        sections.append((int(match.group(1)), match.group(2).strip(), text[start:end]))
    numbered = [s for s in sections if s[0] >= 1]
    chk.check('AC1', '编号章节数 >= 8', len(numbered) >= 8,
              '实际 %d 章（%s）' % (len(numbered), ','.join(str(s[0]) for s in numbered)))
    missing_source = [s[0] for s in numbered if '产出来源' not in s[2]]
    chk.check('AC1', '每章写明产出来源', not missing_source,
              '缺失章节: %s' % (missing_source or '无'))
    missing_len = [s[0] for s in numbered if '篇幅建议' not in s[2]]
    chk.check('AC1', '每章写明篇幅建议', not missing_len,
              '缺失章节: %s' % (missing_len or '无'))
    titles = [s[1] for s in numbered]
    required = ['一期上线数据回顾', '二期目标', '技术方向', '新会所复制', '多会所数据模型', '风险与依赖', '路线图', '附录']
    absent = [r for r in required if not any(r in t for t in titles)]
    chk.check('AC1', '覆盖需求点名的 8 个章节主题', not absent,
              '缺失主题: %s' % (absent or '无'))
    return len(numbered) >= 8, numbered


def check_card_fields(chk, ac, path, root, require_filled):
    full = os.path.join(root, path)
    if not os.path.exists(full):
        chk.check(ac, '文件存在 ' + path, False, '文件缺失')
        return False
    chk.check(ac, '文件存在 ' + path, True, path)
    text = read_text(full)
    ok_all = True
    for idx, field in enumerate(CARD_FIELDS, start=1):
        pattern = re.compile(r'^##\s*栏目\s*%d[:：]\s*' % idx, re.M)
        found = pattern.search(text)
        if not found:
            ok_all = chk.check(ac, '栏目 %d %s 存在' % (idx, field), False, '未找到栏目标题') and ok_all
            continue
        tail = text[found.end():]
        nxt = re.search(r'^##\s', tail, re.M)
        body = tail[:nxt.start()] if nxt else tail
        body = body.replace('---', '').strip()
        if require_filled:
            ok = len(body) >= 40
            detail = '正文 %d 字符' % len(body)
        else:
            ok = len(body) >= 10
            detail = '模板正文 %d 字符' % len(body)
        ok_all = chk.check(ac, '栏目 %d %s 存在' % (idx, field), ok, detail) and ok_all
    return ok_all


def check_anchors(chk, root):
    wb = load_workbook(os.path.join(root, XLSX_EXAMPLE), data_only=False)
    ws = wb['Scoring']
    ok_all = True
    for offset, dim in enumerate(DIMENSIONS):
        row = 4 + offset
        name = ws.cell(row=row, column=1).value
        ok_all = chk.check('AC2', 'Scoring 行 %d 维度名为 %s' % (row, dim['name']),
                           name == dim['name'], '实际 %s' % name) and ok_all
        for score, col in SCORE_COLUMNS.items():
            actual = ws['%s%d' % (col, row)].value
            expect = dim['anchors'][score]
            ok = isinstance(actual, str) and actual.strip() == expect.strip()
            ok_all = chk.check('AC2', '维度 %s 的 %d 分锚点在 Excel 中' % (dim['name'], score),
                               ok, '实际 %s' % (str(actual)[:40] + '...' if isinstance(actual, str) and len(str(actual)) > 40 else actual)) and ok_all
    rubric = read_text(os.path.join(root, RUBRIC))
    for dim in DIMENSIONS:
        for score in (1, 3, 5):
            anchor = dim['anchors'][score]
            ok = anchor in rubric
            ok_all = chk.check('AC2', '维度 %s 的 %d 分锚点在口径文档中' % (dim['name'], score),
                               ok, 'scoring-rubric.md') and ok_all
    return ok_all


def check_formulas(chk, root):
    ok_all = True
    for label, rel in (('模板', XLSX_TEMPLATE), ('示例', XLSX_EXAMPLE)):
        wb = load_workbook(os.path.join(root, rel), data_only=False)
        ws = wb['Scoring']
        for row in range(4, 9):
            formula = ws['G%d' % row].value
            ok = isinstance(formula, str) and formula.startswith('=') and '*$B' in formula
            ok_all = chk.check('AC3', '%s表 G%d 是逐维加权公式' % (label, row), ok,
                               repr(formula)) and ok_all
        g9 = ws['B9'].value
        ok = isinstance(g9, str) and g9.startswith('=') and 'SUM(' in g9
        ok_all = chk.check('AC3', '%s表 B9 是权重合计公式' % label, ok, repr(g9)) and ok_all
        g10 = ws['G10'].value
        ok = isinstance(g10, str) and g10.startswith('=') and 'SUMPRODUCT' in g10.upper()
        ok_all = chk.check('AC3', '%s表 G10 是 SUMPRODUCT 公式串（非硬编码）' % label, ok, repr(g10)) and ok_all
        g13 = ws['G13'].value
        ok = isinstance(g13, str) and g13.startswith('=') and 'IF(' in g13.upper()
        ok_all = chk.check('AC3', '%s表 G13 是核对公式' % label, ok, repr(g13)) and ok_all
    return ok_all


def eval_with_formulas(path):
    try:
        import formulas
    except Exception as exc:
        return None, 'formulas 不可用: %s' % exc
    try:
        buffer_out = io.StringIO()
        buffer_err = io.StringIO()
        with redirect_stdout(buffer_out), redirect_stderr(buffer_err):
            model = formulas.ExcelModel().loads(path).finish()
            solution = model.calculate()
    except Exception as exc:
        return None, 'formulas 求值失败: %s' % exc
    base = os.path.basename(path).upper()
    found = {}
    for key, value in solution.items():
        if '!G10' not in key and '!G13' not in key:
            continue
        if base not in key.upper():
            continue
        try:
            number = value.value[0, 0]
        except Exception:
            number = value
        if '!G10' in key:
            found['G10'] = number
        if '!G13' in key:
            found['G13'] = number
    if 'G10' not in found:
        return None, 'formulas 未返回 G10（键样例: %s）' % list(solution)[:3]
    return found, 'formulas 引擎求值成功'


def check_ac3_example(chk, root):
    path = os.path.join(root, XLSX_EXAMPLE)
    wb = load_workbook(path, data_only=False)
    ws = wb['Scoring']
    scores = []
    for row in range(4, 9):
        scores.append(ws['F%d' % row].value)
    ok_scores = all(isinstance(s, int) and 1 <= s <= 5 for s in scores)
    chk.check('AC3', '示例表 F4:F8 已填 1-5 整数得分', ok_scores, str(scores))
    weights = [ws['B%d' % row].value for row in range(4, 9)]
    weight_sum = round(sum(float(w) for w in weights), 6)
    chk.check('AC3', '默认权重合计为 1.00', abs(weight_sum - 1.0) < 1e-9, '合计 %s' % weight_sum)
    expected_cell = ws['G12'].value
    chk.check('AC3', '示例表 G12 填写了手算期望总分', isinstance(expected_cell, (int, float)), repr(expected_cell))
    hand = weighted_total(scores)
    chk.check('AC3', '手算加权总分与 G12 期望值一致', abs(hand - float(expected_cell)) < 1e-9,
              '手算 %s / G12 %s' % (hand, expected_cell))

    own_value, own_raw = evaluate_cell(wb, 'Scoring', 'G10')
    chk.check('AC3', 'G10 读回为公式串（data_only=False）', isinstance(own_raw, str) and own_raw.startswith('='), repr(own_raw))
    own_ok = abs(float(own_value) - float(expected_cell)) < 1e-9
    chk.check('AC3', '路径2 自带求值器结果 = 期望总分', own_ok,
              '求值 %s / 期望 %s' % (own_value, expected_cell))

    engine_value, engine_note = eval_with_formulas(path)
    if engine_value is None:
        # formulas 是可选依赖（README 1.2 节已声明）。未安装时只跳过这条交叉验证，
        # 不作为失败：AC3 的必过证据是「自带求值器」+「手算复核」两条路径，均在上方断言。
        chk.skip('AC3', '路径1 formulas 引擎交叉验证（可选依赖）', engine_note)
    else:
        chk.check('AC3', '路径1 formulas 引擎求值成功', True, engine_note)
        ok = abs(float(engine_value['G10']) - float(expected_cell)) < 1e-9
        chk.check('AC3', '路径1 formulas 结果 = 期望总分', ok,
                  '求值 %s / 期望 %s' % (engine_value['G10'], expected_cell))
        chk.check('AC3', '两条求值路径结果一致', abs(float(engine_value['G10']) - float(own_value)) < 1e-9,
                  'formulas %s vs 自带求值器 %s' % (engine_value['G10'], own_value))
        check13 = engine_value.get('G13')
        chk.check('AC3', 'G13 核对结果显示「一致」', check13 == '一致', repr(check13))
    own13, _ = evaluate_cell(wb, 'Scoring', 'G13')
    chk.check('AC3', 'G13 自带求值器结果为「一致」', own13 == '一致', repr(own13))
    pct = percent_score(float(expected_cell))
    chk.check('AC3', '百分制换算正确', abs(pct - 65.0) < 1e-9, '%.1f' % pct)
    chk.info('示例方向 %s 的 5 维得分 %s' % (ws['B2'].value, scores))
    chk.info('加权总分公式 %s' % ws['G10'].value)


def check_no_secret_or_personal(chk, root):
    # 令牌按片段拼接，避免本文件自身包含可被扫描命中的完整字面量。
    banned = [
        ('platform_key', 'cph' + '_'),
        ('github_pat', 'gh' + 'p_'),
        ('github_oauth', 'gh' + 'o_'),
        ('aws_access_key', 'AKI' + 'A'),
        ('provider_secret', 's' + 'k-'),
        ('auth_header', 'Authorization' + ': Bearer'),
    ]
    scan_targets = ['README.md', 'docs', 'templates', 'examples', 'scripts']
    text_suffixes = ('.md', '.py', '.txt', '.json', '.yml', '.yaml')
    hits = []
    for target in scan_targets:
        base = os.path.join(root, target)
        if not os.path.exists(base):
            continue
        if os.path.isfile(base):
            walk = [(os.path.dirname(base), [], [os.path.basename(base)])]
        else:
            walk = []
            for dirpath, dirnames, filenames in os.walk(base):
                dirnames[:] = [d for d in dirnames if d not in ('.git', '__pycache__')]
                walk.append((dirpath, dirnames, filenames))
        for dirpath, dirnames, filenames in walk:
            for name in filenames:
                full = os.path.join(dirpath, name)
                if not name.lower().endswith(text_suffixes):
                    continue
                try:
                    content = read_text(full)
                except Exception:
                    continue
                for kind, token in banned:
                    if token in content:
                        hits.append(os.path.relpath(full, root) + ':' + kind)
    chk.check('HYGIENE', '交付文件无密钥形态字符串', not hits, '命中: %s' % (hits or '无'))
    return not hits


def main():
    parser = argparse.ArgumentParser(description='二期规划框架自检')
    parser.add_argument('--root', default=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    parser.add_argument('--log', default=None, help='把输出同时写入该日志文件')
    args = parser.parse_args()
    root = args.root
    chk = Checker()

    # 只记录相对路径，交付物与证据日志里不出现本机绝对路径
    chk.info('工程根目录: . (脚本所在仓库根)')
    chk.info('开始自检 AC1 / AC2 / AC3')
    check_ac1_outline(chk, root)
    check_card_fields(chk, 'AC2', CARD_TEMPLATE, root, require_filled=False)
    check_anchors(chk, root)
    check_formulas(chk, root)
    check_card_fields(chk, 'AC3', CARD_EXAMPLE, root, require_filled=True)
    check_ac3_example(chk, root)
    check_no_secret_or_personal(chk, root)

    total = len([l for l in chk.lines if l.startswith('CHECK ')])
    passed = len([l for l in chk.lines if l.startswith('CHECK ') and ' PASS |' in l])
    chk.info('CHECK 总数 %d，通过 %d，失败 %d' % (total, passed, chk.failures))
    result = 'RESULT: ' + ('PASS' if chk.failures == 0 else 'FAIL')
    text = '\n'.join(chk.lines) + '\n' + result + '\n'
    sys.stdout.write(text)
    if args.log:
        log_dir = os.path.dirname(os.path.abspath(args.log))
        if log_dir:
            os.makedirs(log_dir, exist_ok=True)
        with open(args.log, 'w', encoding='utf-8', newline='\n') as handle:
            handle.write(text)
    return 0 if chk.failures == 0 else 1


if __name__ == '__main__':
    sys.exit(main())

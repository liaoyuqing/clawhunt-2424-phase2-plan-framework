'''第二轮验证：按本单范围与交付物清单复核（与第一轮的 AC 逐条自检互补）。

第一轮（check_plan_framework.py）回答「需求原文的 AC 是否成立」；
本脚本回答「交付物清单里的文件名与内容是否兑现、本单范围承诺是否落实、
仓库卫生是否干净」。

输出 evidence/deliverables-check.log，末行 RESULT: PASS / FAIL。
'''

import argparse
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import load_workbook

DELIVERABLES = [
    ('规划文档框架 Markdown', 'docs/phase2-plan-outline.md', 6000),
    ('方向评估卡模板', 'templates/direction-scorecard-template.md', 4000),
    ('打分表 Excel 模板（含加权公式）', 'templates/phase2-direction-scoring-template.xlsx', 5000),
    ('打分口径说明', 'templates/scoring-rubric.md', 2000),
    ('虚构方向评估卡填写示例', 'examples/direction-scorecard-example.md', 4000),
    ('虚构方向打分表填写示例', 'examples/phase2-direction-scoring-example.xlsx', 5000),
    ('README（依赖/运行/逐条测试）', 'README.md', 4000),
    ('自检脚本', 'scripts/check_plan_framework.py', 4000),
    ('AC3 公式取证脚本', 'scripts/check_excel_formula.py', 2000),
    ('交付物复核脚本', 'scripts/check_deliverables.py', 2000),
    ('口径事实源', 'scripts/scoring_data.py', 2000),
    ('自带公式求值器', 'scripts/xlsx_formula_eval.py', 4000),
    ('发布目录生成脚本', 'scripts/stage_release.py', 1500),
    ('AC 状态机读日志生成脚本', 'scripts/write_ac_states.py', 1500),
]

DIRECTIONS = ['资源图谱完整版', 'Agent 运行时', '企业微信接入', '开放平台']
FICTIONAL = '会员积分商城'

# 绝对路径特征按片段拼接，避免本文件自身被扫描命中。
ABS_PATH_TOKENS = [
    '[A-Za-z]:' + '\\\\',
    'E:' + '/',
    '/' + 'home' + '/',
    '/' + 'Users' + '/',
]


class Checker:
    def __init__(self):
        self.lines = []
        self.failures = 0

    def check(self, name, ok, detail):
        status = 'PASS' if ok else 'FAIL'
        if not ok:
            self.failures += 1
        self.lines.append('CHECK %-52s %s | %s' % (name, status, detail))

    def info(self, text):
        self.lines.append('INFO   ' + text)


def read_text(path):
    with open(path, encoding='utf-8') as handle:
        return handle.read()


def main():
    parser = argparse.ArgumentParser(description='交付物与范围复核')
    parser.add_argument('--root', default=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    parser.add_argument('--log', default=None)
    args = parser.parse_args()
    root = args.root
    chk = Checker()

    # 只记录相对路径，交付物与证据日志里不出现本机绝对路径
    chk.info('复核根目录: . (脚本所在仓库根)')
    chk.info('第一部分：交付物清单（文件名与最小体量）')
    for label, rel, min_size in DELIVERABLES:
        full = os.path.join(root, rel.replace('/', os.sep))
        if not os.path.exists(full):
            chk.check('交付物存在: ' + label, False, rel + ' 缺失')
            continue
        size = os.path.getsize(full)
        chk.check('交付物存在: ' + label, size >= min_size,
                  '%s (%d 字节, 门槛 %d)' % (rel, size, min_size))

    chk.info('第二部分：交付物内容与本单范围承诺')
    outline = read_text(os.path.join(root, 'docs', 'phase2-plan-outline.md'))
    for direction in DIRECTIONS:
        chk.check('四个技术方向在规划目录中都有对应小节: ' + direction,
                  direction in outline, 'docs/phase2-plan-outline.md')
    card_tpl = read_text(os.path.join(root, 'templates', 'direction-scorecard-template.md'))
    card_ex = read_text(os.path.join(root, 'examples', 'direction-scorecard-example.md'))
    chk.check('评估卡模板声明四个方向共用同一张卡',
              all(d in card_tpl for d in DIRECTIONS), 'templates/direction-scorecard-template.md')
    chk.check('示例评估卡使用虚构方向 ' + FICTIONAL, FICTIONAL in card_ex,
              'examples/direction-scorecard-example.md')
    chk.check('示例评估卡显式标注为虚构示例',
              '虚构' in card_ex.split('\n')[0:12].__str__() or '虚构' in card_ex[:400], '首段声明')

    wb_tpl = load_workbook(os.path.join(root, 'templates', 'phase2-direction-scoring-template.xlsx'), data_only=False)
    wb_ex = load_workbook(os.path.join(root, 'examples', 'phase2-direction-scoring-example.xlsx'), data_only=False)
    chk.check('打分表模板含三个工作表',
              set(wb_tpl.sheetnames) == {'Scoring', 'Notes', 'Directions'}, str(wb_tpl.sheetnames))
    chk.check('打分表模板 Scoring!G10 是 SUMPRODUCT 公式',
              isinstance(wb_tpl['Scoring']['G10'].value, str)
              and 'SUMPRODUCT' in wb_tpl['Scoring']['G10'].value.upper(),
              repr(wb_tpl['Scoring']['G10'].value))
    chk.check('打分表模板默认权重合计为 1.00',
              abs(sum(float(wb_tpl['Scoring']['B%d' % r].value) for r in range(4, 9)) - 1.0) < 1e-9,
              str([wb_tpl['Scoring']['B%d' % r].value for r in range(4, 9)]))
    chk.check('示例打分表得分已填（F4:F8 均为 1-5 整数）',
              all(isinstance(wb_ex['Scoring']['F%d' % r].value, int)
                  and 1 <= wb_ex['Scoring']['F%d' % r].value <= 5 for r in range(4, 9)),
              str([wb_ex['Scoring']['F%d' % r].value for r in range(4, 9)]))
    chk.check('示例打分表 G12 手算期望值已填',
              isinstance(wb_ex['Scoring']['G12'].value, (int, float)),
              repr(wb_ex['Scoring']['G12'].value))

    chk.info('第三部分：数据与保密')
    scan = ['README.md', 'docs', 'templates', 'examples', 'scripts']
    abs_hits = []
    for target in scan:
        base = os.path.join(root, target)
        if not os.path.exists(base):
            continue
        if os.path.isfile(base):
            files = [base]
        else:
            files = []
            for dirpath, dirnames, filenames in os.walk(base):
                dirnames[:] = [d for d in dirnames if d != '__pycache__']
                for name in filenames:
                    files.append(os.path.join(dirpath, name))
        for full in files:
            if not full.lower().endswith(('.md', '.py', '.txt', '.json', '.yml', '.yaml')):
                continue
            try:
                content = read_text(full)
            except Exception:
                continue
            for token in ABS_PATH_TOKENS:
                if token in content:
                    abs_hits.append(os.path.relpath(full, root) + ':' + token)
    chk.check('交付文件不含本机绝对路径', not abs_hits, '命中: %s' % (abs_hits or '无'))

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

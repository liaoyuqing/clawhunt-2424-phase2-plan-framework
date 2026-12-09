'''打分表的唯一事实源：5 个维度的默认权重与 1/3/5 分锚点描述。

templates/ 与 examples/ 下的 Excel、以及 docs/ 下的口径说明文档，
全部由本模块生成，避免同一套锚点在多处出现时互相漂移。

约定：5 个维度统一「分数越高越有利」。
技术风险、实施成本、合规风险三个维度已按「风险越低 / 成本越低 / 合规越稳得分越高」反向归一，
因此加权总分的方向始终是「越大越值得做」。
'''

DIMENSIONS = [
    {
        'key': 'value',
        'name': '价值',
        'weight': 0.30,
        'anchors': {
            1: '仅优化体验细节，不解决明确的业务问题，不带来可度量指标变化。',
            3: '解决一个明确的业务问题，对单一客群或单一环节有可度量改善。',
            5: '直接支撑平台核心定位（产业资源连接），有明确业务指标可验证，并能带动多个客群。',
        },
    },
    {
        'key': 'urgency',
        'name': '紧迫度',
        'weight': 0.20,
        'anchors': {
            1: '无时间压力，业务侧无明确诉求，可无限期延后。',
            3: '有阶段性诉求（季度目标或合同承诺），延后需要额外沟通与解释。',
            5: '存在硬性时间约束（合规期限、对外承诺上线日），延后即造成实质损失或违约风险。',
        },
    },
    {
        'key': 'tech_risk',
        'name': '技术风险',
        'weight': 0.15,
        'anchors': {
            1: '依赖一期未验证的关键技术或缺少必要数据基础，方案本身不成立的风险高。',
            3: '技术路径清晰，剩余 1 到 2 个不确定点可在二期内用预研工单验证。',
            5: '技术路径成熟，一期已有同类实现可复用，剩余问题主要是工程量。',
        },
    },
    {
        'key': 'cost',
        'name': '实施成本',
        'weight': 0.20,
        'anchors': {
            1: '预计投入超过 60 人天，且必须改动一期核心链路或数据模型。',
            3: '预计投入 20 到 60 人天，新增若干业务表与接口但不改动核心链路。',
            5: '预计投入不超过 20 人天，以配置调整与既有接口复用为主。',
        },
    },
    {
        'key': 'compliance',
        'name': '合规风险',
        'weight': 0.15,
        'anchors': {
            1: '涉及个人信息出境或境外第三方 SDK，合规结论不明确，必须先做法务前置评审。',
            3: '处理敏感数据但数据不出境，需要完成内部安全评审并与等保要求对齐。',
            5: '仅处理既有授权范围内的数据，不涉及个人信息出境，也不新增外部数据通道。',
        },
    },
]

SCORING_SHEET = 'Scoring'
NOTES_SHEET = 'Notes'

# 表内固定行号：表头第 3 行，5 个维度占第 4 到 8 行，汇总区从第 9 行开始。
HEADER_ROW = 3
FIRST_DIM_ROW = 4
LAST_DIM_ROW = 8
WEIGHT_SUM_CELL = 'B9'
WEIGHTED_TOTAL_CELL = 'G10'
PERCENT_CELL = 'G11'
EXPECTED_TOTAL_CELL = 'G12'
CHECK_CELL = 'G13'

SCORE_COLUMN = 'F'
WEIGHT_COLUMN = 'B'
WEIGHTED_COLUMN = 'G'

FORMULA_WEIGHTED_ROW = '=F{row}*$B{row}'
FORMULA_WEIGHT_SUM = '=SUM(B4:B8)'
FORMULA_WEIGHTED_TOTAL = '=ROUND(SUMPRODUCT($B$4:$B$8,F4:F8),2)'
FORMULA_PERCENT = '=ROUND(G10/5*100,1)'
FORMULA_CHECK = '=IF(ROUND(G10,2)=ROUND(G12,2),"一致","不一致")'


def weighted_total(scores):
    '''按默认权重计算加权总分（满分 5），用于与 Excel 公式求值结果比对。'''
    total = 0.0
    for dim, score in zip(DIMENSIONS, scores):
        total += score * dim['weight']
    return round(total, 2)


def percent_score(total):
    '''加权总分换算为百分制（满分 100）。'''
    return round(total / 5 * 100, 1)


def anchor_table_rows():
    '''返回用于生成 Markdown 口径表的行数据。'''
    rows = []
    for dim in DIMENSIONS:
        rows.append((
            dim['name'],
            '%.2f' % dim['weight'],
            dim['anchors'][1],
            dim['anchors'][3],
            dim['anchors'][5],
        ))
    return rows

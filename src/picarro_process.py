# -*- coding: utf-8 -*-
"""
Picarro 水同位素数据自动处理脚本 v1.0

用法：
    1) 直接把 CSV 文件拖到“运行.bat”上；或
    2) 命令行：python Picarro水同位素处理.py <CSV路径>；或
    3) 双击“运行.bat”，把 CSV 路径粘贴进窗口后回车。

输入：Picarro Coordinator 导出的 CSV
      （如 HKDS2101_IsoWater_20260804_210458.csv）
输出：{输出目录}\\{源文件日期}结果.xlsx

内置规则（与人工流程逐条一致）：
    - 取 F/G/K 三列（δ18O、δD、样品名），样品名删除全部空格
    - 删除开头“有数据无名称”的水行
    - 同一名称连续 7 针 → 标样；删每组标样第 1 针
    - 每组 6 针：前 2 针不用，候选后 4 针，默认取后 3 针
    - H>0.06 或 I>0.5 标黄；标样/样品均按“换针”规则处理
    - 标样可用 = 调整后不再标黄 且 R²≥0.9999
    - 按标样块（开始/中间）分别校准样品，公式系数按图上显示四舍五入
    - Sheet2 汇总：两位小数，A 列/问题值标黄
"""

import csv
import math
import itertools
import os
import re
import statistics
import sys
import datetime
import time
import shutil

import openpyxl
from openpyxl.chart import ScatterChart, Series, Reference
from openpyxl.chart.trendline import Trendline
from openpyxl.chart.marker import Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

# -*- coding: utf-8 -*-
import base64, zlib

CHART_TMPL = ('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')

STYLE_TMPL = ('eJztWm1v2jAQ/iuRf8BCYNAXjUldq0mT6FZtk/bZJA54c+zsbEbpr985CSEBU8oWKFn3Lb6c7bvn'\
    'zs/Zcd6E+jKcUjBfzEIw7z4REgV6SKbGpJe+r8MpS6h+lfAQlFaxeRWqxFdxzEPmR0DnXE78bifo'\
    '+qtRSDEM3RhFpUziu1hBQg02YbIcIxE4SmfgJ5RL4vFoSLqvO+TtGzSP3nP9lRvBspaQn1mMCvdD'\
    '0iF+Joq5EBtCFscsNJu6Sq6ECZcKcBJ6mRnIrgV4v6gYEnMfZGIxS25VlMsG/U4nGyUTf4rjXNxb'\
    'iv3KKNhazZXNG7H48x14+mFIAtvB+8FA4nO36LzhZ0gNmyhYXKG0zY7r9A6yrtKbD8lFv9snXkjT'\
    'IYkFNfiYpBhrLSfEo2KCiISmMEwJHr1HB59oZddt5dkWK9cmADWTUa4lZO5Ebng9dBfuyG3EKlsL'\
    'V8Col6gIFxMVQs0/Kjvbp18MgEfMK2QjLtlSRo4baH97tB5DfzwJloBWtQ4d4MAd4PNGA7xtbZYB'\
    'zTtQQ0d0zMTzLswzNyLdvRlpS1rX3Sxb1zZzZ+Z4vkc/DkVKj+WgMFvSfFdHl7l/w077cxIqjFW0'\
    'QAVQxqLt6TR8z0GbEdXmjgJW5oB4yDrGUk+MRITrUvCUeFMFD+syq4elHN8Qbw52aeufMwpY58UH'\
    'iezWG/TPBsQzWSM4756fEw+qb8bVN1SGOFTOA0Xj2oA1KMMyvZoZJEpT5GDux1o+VjPQCu8Ul0/L'\
    'xyCnWG23KWXAKM5YkmGufRiC9TfsLVu9m7bZX1hctm0h2/Rhh7mZrsvNw5e4vF4FF51+pyhYIKOd'\
    'lSmd4qOLF7YWGN8JUim5pYCLtzngnjM/3Nu9P4T0cSArsK3JRnSB3ODpRTJWOHrIIbRHEs0f2JD0'\
    'Cx/LPt84sBho0ljqNlbxngbu0TK3DpQVf6Xjdp/JlnDKbGPu/zOb2Ee2c6uYRWou31EH8ZzgicO1'\
    'o9pz83vkw8qeibnXiqwELgKVuuvuM0Xx0Lj23LgOmsC1iiWexxWc0vJoccLWsMRzhTodVGvMXxM4'\
    'PVkZPwEeCUyWW/r9hNxpafXynYCWEgvGi4HYjfBFkwiXeE75SL2o6mFRdKBbiv8C3TqWjEZ4EHlJ'\
    '0B6wMK+jySZMRm0+d+zeqld8TIVq302CXzG85kXvprV+FN+7NAPOdNtv5Xan4JqfefM/pTVDaWto'\
    'mn/pdvu1zadxdutQySp7A5HJxlQzuw0pjPZr7htA2hMNfkg+Xh429iE5BW1uqJ7manqhb5Qh2xKp'\
    'DljZOoHLyUPzk8PXWXpKJ/Y/ults7SF/hT0OOWNtr48v4a+VeqDmVByZMZr7LpPbXv6nkf2E9vY3'\
    'aeqwmA==')

COLORS_TMPL = ('eJylk0FuwyAQRa9icYCM7SRuZcXZdF110ROMxhAjARMBTZvbFzvNwm2CVIfdzOe9ASR2FFpiw/49'\
    'no0svqxxqRE6McR4bAECDdJiWFlNngOruCK2wEppktB7/NTuAHVZ1UAD+jhZxI8G/1j4KF3KFHuL'\
    'MZX+cHVYkyxlAxa1E4WVcegEnWmU6b4TVSn2O2wnj3wxvjih6QQSSRcrAXezOpOtM9kmk20zWTNm'\
    '6UlP6DVGze5XOYLmw75yf6GaMq2RgfmuHPN8Zab2m1KXdv2I6h9Mc3v8ZoFqu4B5uj1+/YhqyZHn'\
    '4+/dBGbfa/8NqqIlmg==')

THEME_TMPL = ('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')

def load(var):
    return zlib.decompress(base64.b64decode(var))

# ========================= 配置区（可被 config.json 覆盖）=========================
SCRIPT_VERSION = '2.0.0'
OUT_DIR = '结果'
TH_H = 0.06            # δ18O SD 超标阈值
TH_I = 0.5             # δD SD 超标阈值
R2_MIN = 0.9999        # 标样 R² 可用下限（按 4 位小数显示值判定）
STD_INJECTIONS = 7     # 标样识别：同一名称连续 7 针
STD_DISCARD_FIRST = 1  # 每组标样删除第 1 针
USE_LAST = 3           # 默认取后 3 针
CAND_CNT = 4           # 换针候选：后 4 针
STD_NAME_KEYWORDS = ['GBW']   # 标样名称关键字（辅助识别中断导致不足7针的标样组）
STANDARD_VALUES = {    # 标样名称 -> (δ18O标准值, δD标准值)，可随批次修改
    'GBW-60': (-19.13, -144.0),
    'GBW-59': (-8.61, -63.4),
    'GBW-58': (-0.15, -1.7),
}
MIN_DATA_ROWS = 20         # 数据行数低于此值提示可能不完整
MAX_LEADING_WASH = 12      # 开头水行超过此值提示
TIME_JUMP_MIN = 15         # 进针时间跳变阈值（分钟）
COEF_SLOPE_MIN, COEF_SLOPE_MAX = 0.90, 1.10   # 校准斜率合理范围
COEF_INTER18_MAX = 5.0     # δ18O 截距合理上限（绝对值）
COEF_INTERD_MAX = 30.0     # δD 截距合理上限（绝对值）
D18_RANGE = (-50.0, 10.0)  # 校准后 δ18O 合理范围
DD_RANGE = (-400.0, 100.0) # 校准后 δD 合理范围
DEXCESS_RANGE = (-20.0, 30.0)  # d-excess 合理范围
OUTLIER_MULT = 3.0         # 离群针：偏离其余针均值超过 3 倍 SD
OUTLIER_D18 = 1.0          # 离群针：δ18O 绝对偏差阈值（‰）
BACKUP_ENABLED = True       # 覆盖旧结果前是否生成“_旧版_时间戳”备份
DEFAULT_FLOW = True         # 默认流程开关：True=严格按默认结构（水10针/标样7针/样品6针/2个标样块）
SAMPLE_INJECTIONS = 6       # 样品默认每组针数
BLOCKS_DEFAULT = 2          # 默认标样块数量（用户演示流程为 2 块，可在 UI 中调整）
WASH_INJECTIONS = 10        # 默认开头水针数（无名称行）
WASH_ENABLED = True         # 本次数据中是否包含水（开头无名称行）
SAMPLES_ENABLED = True      # 本次数据中是否包含样品
STANDARD_ORDER = ['GBW-60', 'GBW-59', 'GBW-58']       # 默认块内标样顺序
STANDARDS_ENABLED = ['GBW-60', 'GBW-59', 'GBW-58']    # 本次数据中应包含的标样
YELLOW = PatternFill(start_color='FFFFFF00', end_color='FFFFFF00', fill_type='solid')
NO_FILL = PatternFill()
# ===============================================================================


def load_config(path=None):
    """读取 config.json，覆盖默认配置（为 UI 预留配置持久化）。
    默认读取脚本同目录的 config.json；GUI 可通过 --config-file 指定临时配置。"""
    import json
    try:
        cfg_path = path or os.path.join(os.path.dirname(os.path.abspath(__file__)), 'config.json')
        if os.path.isfile(cfg_path):
            with open(cfg_path, 'r', encoding='utf-8-sig') as f:
                cfg = json.load(f)
            for k, v in cfg.items():
                if k in globals() and k not in ('YELLOW', 'NO_FILL'):
                    globals()[k] = v
            print(f'已加载配置文件：{cfg_path}')
        elif path:
            print(f'警告：指定的配置文件不存在：{cfg_path}')
    except Exception as e:
        print(f'配置文件加载失败（使用默认配置）：{e}')


def dump_config():
    """返回当前生效配置（供日志/快照）。"""
    keys = ['SCRIPT_VERSION', 'OUT_DIR', 'TH_H', 'TH_I', 'R2_MIN', 'STD_INJECTIONS',
            'STD_DISCARD_FIRST', 'USE_LAST', 'CAND_CNT', 'STD_NAME_KEYWORDS',
            'STANDARD_VALUES', 'MIN_DATA_ROWS', 'MAX_LEADING_WASH', 'TIME_JUMP_MIN',
            'COEF_SLOPE_MIN', 'COEF_SLOPE_MAX', 'COEF_INTER18_MAX', 'COEF_INTERD_MAX',
            'D18_RANGE', 'DD_RANGE', 'DEXCESS_RANGE', 'OUTLIER_MULT', 'OUTLIER_D18']
    keys = keys + ['BACKUP_ENABLED', 'DEFAULT_FLOW', 'SAMPLE_INJECTIONS', 'BLOCKS_DEFAULT']
    keys = keys + ['WASH_INJECTIONS', 'WASH_ENABLED', 'SAMPLES_ENABLED',
                   'STANDARD_ORDER', 'STANDARDS_ENABLED']
    return {k: globals()[k] for k in keys}


def z_tier(ratio):
    """精密度非线性分层：按 SD/阈值 的比例（类 Z 评分）分段降级。
    参考 EQA Z 评分（|Z|≤2 合格、2~3 可疑、>3 不合格）的思路，
    比例越接近或超过阈值，降级越陡，而不是线性扣分。"""
    if ratio is None:
        return 1.0
    if ratio <= 0.75:
        return 1.0
    if ratio <= 0.95:
        return 0.95
    if ratio <= 1.00:
        return 0.90
    if ratio <= 1.20:
        return 0.70
    if ratio <= 1.50:
        return 0.45
    return 0.25


def coverage_tier(cov):
    """完整性/覆盖率非线性分层（参考数据质量框架的 95%/80% 通行阈值）。"""
    if cov is None:
        return 0.0
    if cov >= 0.95:
        return 1.0
    if cov >= 0.80:
        return 0.90
    if cov >= 0.60:
        return 0.70
    if cov >= 0.40:
        return 0.45
    return 0.20


def geom_mean(vals):
    """几何平均：任一因子为 0 都会显著拉低整体（非线性、保守）。"""
    vals = [v for v in vals if v is not None and v > 0]
    if not vals:
        return 0.0
    return math.exp(sum(math.log(v) for v in vals) / len(vals))


def evaluate_quality(ctx):
    """分维度、分块、非线性评估数据可用度（0~100）并给出分级。

    设计依据（权威方法/开源实现）：
      - 标样/校准有效性：硬门控（Westgard 多规则“run acceptance”思路），
        R² 不达标、标样仍标黄、标样不足 3 组 → 该块样品不可信；
      - 样品精密度：按 SD/阈值比例做 Z 式分段分层（EQA Z 评分思路）；
      - 完整性/覆盖率：95%/80% 阈值分层（数据质量框架通用做法），
        实验中断导致的数据不全只影响覆盖率与中断邻近样品，不整体扣分；
      - 中断邻近性：紧邻中断段的样品按记忆效应折减；
      - 结果合理性：超合理范围/异常 d-excess 按样品折减；
      - 常规流程偏离（块数、水/样品针数与默认不同）：仅作提示，
        不进入可用度评分（视具体情况，不因“组数不一样”误伤）。
    """
    blocks = ctx.get('blocks') or []
    samples = ctx.get('samples') or []
    total_samples = ctx.get('total_sample_groups') or len(samples)
    problems = ctx.get('problems') or []

    # ---- 1) 校准有效性：按样品数加权的块门控因子 ----
    gate_weights = {}
    for s in samples:
        bi = s.get('block')
        if bi:
            gate_weights[bi] = gate_weights.get(bi, 0) + 1
    if gate_weights:
        calib_factor = sum(
            gate_weights.get(b.get('block'), 0) * (1.0 if b.get('gate') else 0.0)
            for b in blocks) / sum(gate_weights.values())
    elif blocks:
        calib_factor = sum(1.0 for b in blocks if b.get('gate')) / len(blocks)
    else:
        calib_factor = 0.0

    # ---- 2) 覆盖率：有完整统计的样品组 / 数据中出现的全部样品组 ----
    usable_count = sum(1 for s in samples if s.get('ok'))
    cov = (usable_count / total_samples) if total_samples else 0.0

    # ---- 3) 精密度 / 邻近性 / 合理性：只对“可用且所在块通过”的样品统计 ----
    trusted = [s for s in samples if s.get('ok') and s.get('block_gate')]
    precision_geom = geom_mean([s.get('precision') for s in trusted]) if trusted else 1.0
    adjacency_geom = geom_mean([s.get('adjacency') for s in trusted]) if trusted else 1.0
    plausibility_geom = geom_mean([s.get('plausibility') for s in trusted]) if trusted else 1.0

    # ---- 4) 数据完整性（文件级，只针对真实数据异常，不含流程偏离）----
    integrity = 1.0
    for p in problems:
        code = p.get('code')
        if code == 'PORT_NAME_MISMATCH':
            integrity *= 0.85
        elif code == 'INJ_NUMBER_ISSUE':
            integrity *= 0.90
        elif code == 'TIME_NOT_INCREASING':
            integrity *= 0.85
        elif code == 'CSV_PARSE':
            integrity *= 0.90
        elif code == 'MID_WASH_ROWS':
            integrity *= 0.95
        elif code == 'OUTPUT_SELF_CHECK':
            integrity *= 0.50
    integrity = max(0.30, integrity)

    if not trusted:
        score = 0.0
    else:
        score = (100.0 * calib_factor * (coverage_tier(cov) ** 0.5)
                 * precision_geom * adjacency_geom * plausibility_geom * integrity)
    score = int(round(max(0.0, min(100.0, score))))
    if score >= 85:
        tier = '高'
    elif score >= 65:
        tier = '中'
    elif score >= 40:
        tier = '低'
    else:
        tier = '不可用'

    return {
        'score': score,
        'tier': tier,
        'dimensions': {
            'calib_factor': round(calib_factor, 3),
            'coverage': round(cov, 3),
            'coverage_tier': coverage_tier(cov),
            'precision': round(precision_geom, 3),
            'adjacency': round(adjacency_geom, 3),
            'plausibility': round(plausibility_geom, 3),
            'integrity': round(integrity, 3),
        },
        'trusted_samples': len(trusted),
        'usable_samples': usable_count,
        'total_samples': total_samples,
        'blocks': [
            {'block': b.get('block'), 'gate': bool(b.get('gate')),
             'stds': b.get('stds', []), 'r2_ok': b.get('r2_ok'),
             'std_flagged': b.get('std_flagged')}
            for b in blocks],
        'sample_notes': [
            {'name': s.get('name'), 'block': s.get('block'),
             'score': round(s.get('composite', 0.0), 3),
             'reasons': s.get('reasons', [])}
            for s in samples
            if not s.get('ok') or not s.get('block_gate') or s.get('reasons')],
    }


def compute_confidence(problems, deviations, stats=None):
    """兼容入口：返回 0~100 可用度（由 evaluate_quality 计算）。"""
    q = evaluate_quality(stats or {})
    return q['score']


def note_deviation(deviations, problems, code, message, detail=None,
                   severity='minor', suggestion=''):
    """记录一次“与默认/配置流程的偏离”。
    deviations 永远收集（供置信度计算）；
    仅当 DEFAULT_FLOW=True 时，同时写入 problems 强制提示。
    severity: 'minor' -> 默认流程下提示级别 warning；'major' -> error。"""
    detail = dict(detail or {})
    detail['deviation'] = code
    d = {'code': code, 'severity': severity, 'message': message, 'detail': detail}
    deviations.append(d)
    if DEFAULT_FLOW:
        problems.append({
            'level': 'error' if severity == 'major' else 'warning',
            'code': 'DEFAULT_FLOW_DEVIATION',
            'message': f'[默认流程] {message}',
            'detail': detail,
            'suggestion': suggestion or '本次数据结构与默认流程不一致，请人工确认后决定是否调整参数重新运行。',
        })


def check_config_vs_default(deviations, problems):
    """DEFAULT_FLOW=True 时，若运行参数本身不是默认值，也视为“非默认流程”并提示。"""
    defs = {
        'WASH_INJECTIONS': (WASH_INJECTIONS, 10),
        'STD_INJECTIONS': (STD_INJECTIONS, 7),
        'SAMPLE_INJECTIONS': (SAMPLE_INJECTIONS, 6),
        'BLOCKS_DEFAULT': (BLOCKS_DEFAULT, 2),
        'STANDARD_ORDER': (list(STANDARD_ORDER), ['GBW-60', 'GBW-59', 'GBW-58']),
        'STANDARDS_ENABLED': (list(STANDARDS_ENABLED), ['GBW-60', 'GBW-59', 'GBW-58']),
    }
    for key, (actual, default) in defs.items():
        if actual != default:
            note_deviation(deviations, problems, 'CONFIG_NOT_DEFAULT',
                           f'当前配置 {key} = {actual}，与默认值 {default} 不一致（本次为非默认流程）。',
                           {'key': key, 'actual': actual, 'default': default},
                           severity='minor',
                           suggestion='若需严格按默认流程，请在界面恢复默认参数并勾选“默认流程”。')


def excel_display(x):
    """把回归系数格式化为 Excel 趋势线标签样式：4 位小数、去掉尾零。"""
    s = f'{x:.4f}'
    if '.' in s:
        s = s.rstrip('0').rstrip('.')
    return s


def excel_round2(x):
    """Excel 风格四舍五入到两位小数（远离零进位）。"""
    return math.copysign(math.floor(abs(x) * 100 + 0.5), x) / 100


def excel_round(x, nd):
    """Excel 风格四舍五入到 nd 位小数（远离零进位）。"""
    factor = 10 ** nd
    return math.copysign(math.floor(abs(x) * factor + 0.5), x) / factor


def flagged_h(h):
    """H（δ18O SD）是否标黄：按两位小数四舍五入后 > 0.06。"""
    # 加 1e-12 容差：与 Excel 计算值在 0.065 等边界上保持一致（避免浮点 ULP 差异漏标）
    return excel_round2(h + 1e-12) > TH_H


def flagged_i(i):
    """I（δD SD）是否标黄：按两位小数四舍五入后 > 0.5。"""
    return excel_round2(i + 1e-12) > TH_I


def linfit(xs, ys):
    n = len(xs)
    mx = sum(xs) / n
    my = sum(ys) / n
    sxy = sum((x - mx) * (y - my) for x, y in zip(xs, ys))
    sxx = sum((x - mx) ** 2 for x in xs)
    if sxx == 0:
        slope = 0.0
    else:
        slope = sxy / sxx
    intercept = my - slope * mx
    if sxx == 0 or sxy == 0:
        r2 = 1.0
    else:
        syy = sum((y - my) ** 2 for y in ys)
        r2 = sxy * sxy / (sxx * syy) if syy else 1.0
    return slope, intercept, r2


def ref_style(excel_rows, col):
    """把选中的 Excel 行号写成参考文件风格：升序、连续行合并为区间。"""
    excel_rows = sorted(excel_rows)
    parts = []
    start = prev = excel_rows[0]
    for r in excel_rows[1:]:
        if r == prev + 1:
            prev = r
        else:
            parts.append(f'{col}{start}' if start == prev else f'{col}{start}:{col}{prev}')
            start = prev = r
    parts.append(f'{col}{start}' if start == prev else f'{col}{start}:{col}{prev}')
    return ','.join(parts)


def inter_str(inter):
    return f'+{excel_display(inter)}' if inter >= 0 else f'{excel_display(inter)}'


def check_standard_position(std_info):
    """用标样已知参考值初步判断托盘位置是否放错。
    返回问题列表（结构化，供后续 UI 直接展示）：
      {level, code, message, detail, suggestion}
    仅提示、不自动修改，由用户决定如何处理。"""
    problems = []
    matches = {}   # gname -> (other_name, dev) 用于两两互换检测
    for gname, _last, st in std_info:
        if gname not in STANDARD_VALUES:
            continue
        D, F = st['D'], st['F']
        own = (abs(D - STANDARD_VALUES[gname][0]), abs(F - STANDARD_VALUES[gname][1]))
        own_score = own[0] / 2.0 + own[1] / 20.0   # 归一化：δ18O 权重 /2，δD 权重 /20
        best = None
        for other, (o18, oD) in STANDARD_VALUES.items():
            if other == gname:
                continue
            dev = (abs(D - o18), abs(F - oD))
            score = dev[0] / 2.0 + dev[1] / 20.0
            if best is None or score < best[0]:
                best = (score, other, dev)
        # 自身偏差明显异常，且另一个标样的标准值吻合度远高于自身 -> 疑似位置放错
        if own_score > 1.0 and best[0] < own_score * 0.5:
            matches[gname] = (best[1], best[2])
            problems.append({
                'level': 'error',
                'code': 'STANDARD_POSITION_MISMATCH',
                'message': (f'疑似标样位置放错：{gname} 实测均值 δ18O={D:.2f}‰、δD={F:.1f}‰，'
                            f'与自身标准值({STANDARD_VALUES[gname][0]:.2f},{STANDARD_VALUES[gname][1]:.1f})偏差过大'
                            f'（δ18O 差 {own[0]:.2f}‰、δD 差 {own[1]:.1f}‰），'
                            f'反而与 {best[1]} 的标准值高度吻合'
                            f'（δ18O 差 {best[2][0]:.2f}‰、δD 差 {best[2][1]:.1f}‰）。'),
                'detail': {'standard': gname, 'measured': [round(D, 4), round(F, 4)],
                           'own_certified': list(STANDARD_VALUES[gname]),
                           'matched_standard': best[1],
                           'matched_certified': list(STANDARD_VALUES[best[1]])},
                'suggestion': ('请核对自动进样器托盘上该标样瓶的实际位置与样品描述文件是否一致'
                               '（常见原因是两个标样瓶放反）。确认后修正样品描述或重新放置标样再运行。'),
            })
    # 两两互换增强：A 的实测匹配 B、B 的实测匹配 A -> 合并提示“疑似互换”
    for a in list(matches):
        if a not in matches:
            continue
        b, dev_ab = matches[a]
        if b in matches and matches[b][0] == a:
            dev_ba = matches[b][1]
            problems.append({
                'level': 'error',
                'code': 'STANDARD_SWAP',
                'message': (f'检测到 {a} 与 {b} 的实测值互相与对方标准值吻合'
                            f'（{a} 偏差 δ18O {dev_ab[0]:.2f}‰/δD {dev_ab[1]:.1f}‰，'
                            f'{b} 偏差 δ18O {dev_ba[0]:.2f}‰/δD {dev_ba[1]:.1f}‰），'
                            f'高度疑似这两个标样瓶位置互换。'),
                'detail': {'pair': [a, b], 'dev_a_to_b': dev_ab, 'dev_b_to_a': dev_ba},
                'suggestion': '请核对这两个瓶位是否放反；确认后修正样品描述或重新放置标样再运行。',
            })
            matches.pop(a, None)
            matches.pop(b, None)
    return problems


def load_csv(path):
    """读取 Picarro CSV，返回 (headers, rows, warnings)。
    编码失败时回退 GB18030；rows 每行含 name/d18/dD/port/inj/time。"""
    warnings = []
    raw = None
    for enc in ('utf-8-sig', 'gb18030', 'mbcs'):
        try:
            with open(path, encoding=enc, errors='strict', newline='') as f:
                raw = list(csv.reader(f))
            if enc != 'utf-8-sig':
                warnings.append(f'文件编码不是 UTF-8，已按 {enc} 成功读取。')
            break
        except (UnicodeDecodeError, UnicodeError):
            continue
    if raw is None:
        # 最后兜底：replace 模式，尽量读出来
        with open(path, encoding='utf-8', errors='replace', newline='') as f:
            raw = list(csv.reader(f))
        warnings.append('文件编码无法识别，已用容错模式读取（部分字符可能乱码）。')
    if not raw:
        raise ValueError('CSV 为空')
    headers = [h.strip() for h in raw[0]]
    idx = {h: i for i, h in enumerate(headers)}
    for need in ['d(18_16)Mean', 'd(D_H)Mean', 'Identifier 1']:
        if need not in idx:
            raise ValueError(f'CSV 缺少列: {need}（实际表头: {headers}）')
    rows = []
    line_no = 1
    for line in raw[1:]:
        line_no += 1
        if not any(str(c).strip() for c in line):
            continue
        name = (line[idx['Identifier 1']] or '')
        # 名称清洗：删除半角/全角空格、制表符、不可见控制字符
        name = ''.join(ch for ch in name if not ch.isspace() and ord(ch) >= 32)
        if name.isdigit():
            name = int(name)
        d18 = line[idx['d(18_16)Mean']].strip().replace('，', '.').replace(',', '.')
        dd = line[idx['d(D_H)Mean']].strip().replace('，', '.').replace(',', '.')
        port = line[idx['Port']].strip() if 'Port' in idx else ''
        inj = line[idx['Inj Nr']].strip() if 'Inj Nr' in idx else ''
        time_code = line[idx['Time Code']].strip() if 'Time Code' in idx else ''
        def to_float(s):
            try:
                return float(s) if s else None
            except ValueError:
                return None
        d18v = to_float(d18)
        ddv = to_float(dd)
        if d18 and d18v is None:
            warnings.append(f'第 {line_no} 行 δ18O 数值无法解析：{d18!r}，已按空值处理。')
        if dd and ddv is None:
            warnings.append(f'第 {line_no} 行 δD 数值无法解析：{dd!r}，已按空值处理。')
        t = None
        if time_code:
            for fmt in ('%Y/%m/%d %H:%M:%S', '%Y-%m-%d %H:%M:%S', '%Y/%m/%d %H:%M'):
                try:
                    t = datetime.datetime.strptime(time_code, fmt)
                    break
                except ValueError:
                    continue
        rows.append({
            'name': name,
            'd18': d18v,
            'dD': ddv,
            'port': port,
            'inj': inj,
            'time': t,
        })
    return headers, rows, warnings


def output_name(src):
    """源文件名日期 + 结果，如 20260804结果.xlsx。"""
    stem = os.path.splitext(os.path.basename(src))[0]
    dates = re.findall(r'(\d{8})', stem)
    if len(dates) > 1:
        base = dates[0]
        print(f'[提示] 文件名含多个日期 {dates}，采用第一个：{base}')
    elif dates:
        base = dates[0]
    else:
        base = stem
        print(f'[提示] 文件名未识别到 8 位日期，输出名使用文件名本身：{base}结果.xlsx')
    return f'{base}结果.xlsx'


def build_workbook(rows):
    """rows: 处理后的数据行（步骤1-3之后）。返回 wb, groups, std_info。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Sheet1'

    # ---- 表头与版式（与案例一致）----
    ws['A1'] = 'Identifier1'
    ws['B1'] = '  d(18_16)Mean'
    ws['C1'] = '    d(D_H)Mean'
    for col in 'DEFGHI':
        ws[f'{col}1'] = None
    for col in 'ABCDEFGHI':
        cell = ws[f'{col}1']
        cell.font = Font()
        cell.fill = PatternFill()
    ws.sheet_format.defaultRowHeight = 14
    ws.sheet_format.baseColWidth = None
    ws.column_dimensions['A'].width = 21.33203125
    for col in 'BCDEFGHI':
        if col in ws.column_dimensions:
            del ws.column_dimensions[col]
    ws.page_margins = PageMargins(left=0.7, right=0.7, top=0.75, bottom=0.75, header=0.3, footer=0.3)
    ws.page_setup.paperSize = 9
    ws.page_setup.orientation = 'portrait'

    for r in rows:
        ws.append([r['name'], r['d18'], r['dD'], None, None, None, None, None, None])

    # ---- 分组（连续同名非空）----
    groups = []
    for i, r in enumerate(rows):
        if groups and groups[-1][0] == r['name'] and r['name'] != '':
            groups[-1][1].append(i)
        else:
            groups.append([r['name'], [i]])
    return wb, ws, groups


def group_rows(rows, idxs):
    return [rows[i] for i in idxs]



ANCHORS = [
    (11, 577850, 4, 15875, 18, 527050, 19, 92075),
    (11, 603250, 20, 123825, 18, 552450, 36, 22225),
    (10, 336550, 60, 161925, 17, 285750, 76, 60325),
    (10, 355600, 77, 3175, 17, 304800, 92, 79375),
]
LABELS = [
    ('-0.52855752405949252', '-0.17113444152814231'),
    ('-0.6622010061242345', '-0.16650481189851268'),
    ('-0.5197147856517935', '-0.16650481189851268'),
    ('-0.6868976377952756', '-0.16650481189851268'),
]


def patch_chart_parts(tmp_path, out_path, specs):
    """用案例模板生成与 Excel 处理结果一致的图表部件并替换。"""
    import re
    import shutil
    import uuid
    import zipfile

    chart_tmpl = load(CHART_TMPL).decode('utf-8')
    style_tmpl = load(STYLE_TMPL)
    colors_tmpl = load(COLORS_TMPL)
    theme_tmpl = load(THEME_TMPL)

    charts = {}
    n = len(specs)
    for i, sp in enumerate(specs, start=1):
        xml = chart_tmpl
        xml = xml.replace('Sheet1!$D$7:$D$19',
                          f'Sheet1!${sp["xcol"]}${sp["r1"]}:${sp["xcol"]}${sp["r2"]}')
        xml = xml.replace('Sheet1!$E$7:$E$19',
                          f'Sheet1!${sp["ycol"]}${sp["r1"]}:${sp["ycol"]}${sp["r2"]}')
        xml = re.sub(r'<c:numCache>.*?</c:numCache>', '', xml, flags=re.S)
        lx, ly = sp.get('label', LABELS[(i - 1) % 4])
        xml = xml.replace('val="-0.52855752405949252"', f'val="{lx}"')
        xml = xml.replace('val="-0.17113444152814231"', f'val="{ly}"')
        xml = re.sub(r'<c16:uniqueId val="\{[^}]*\}"/>',
                     f'<c16:uniqueId val="{{{uuid.uuid4()}}}"/>', xml)
        charts[f'xl/charts/chart{i}.xml'] = xml.encode('utf-8')
        charts[f'xl/charts/style{i}.xml'] = style_tmpl
        charts[f'xl/charts/colors{i}.xml'] = colors_tmpl
        charts[f'xl/charts/_rels/chart{i}.xml.rels'] = (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" Target="colors{i}.xml"/>'
            f'<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="style{i}.xml"/>'
            '</Relationships>').encode('utf-8')

    anchors_xml = []
    for i in range(1, n + 1):
        a = specs[i - 1].get('anchor', ANCHORS[(i - 1) % 4])
        anchors_xml.append(
            '<xdr:twoCellAnchor>'
            f'<xdr:from><xdr:col>{a[0]}</xdr:col><xdr:colOff>{a[1]}</xdr:colOff>'
            f'<xdr:row>{a[2]}</xdr:row><xdr:rowOff>{a[3]}</xdr:rowOff></xdr:from>'
            f'<xdr:to><xdr:col>{a[4]}</xdr:col><xdr:colOff>{a[5]}</xdr:colOff>'
            f'<xdr:row>{a[6]}</xdr:row><xdr:rowOff>{a[7]}</xdr:rowOff></xdr:to>'
            f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{3 + i}" name="图表 {i + 1}">'
            f'<a:extLst><a:ext uri="{{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}}">'
            f'<a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{{{uuid.uuid4()}}}"/>'
            '</a:ext></a:extLst></xdr:cNvPr><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
            '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            f'<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId{i}"/>'
            '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>')
    charts['xl/drawings/drawing1.xml'] = (
        '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        + ''.join(anchors_xml) + '</xdr:wsDr>').encode('utf-8')

    rels = ''.join(
        f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{i}.xml"/>'
        for i in range(1, n + 1))
    charts['xl/drawings/_rels/drawing1.xml.rels'] = (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + rels + '</Relationships>').encode('utf-8')
    charts['xl/theme/theme1.xml'] = theme_tmpl

    # [Content_Types].xml 补上 chart style/color 部件声明（否则 Excel 打不开）
    content_types = None
    with zipfile.ZipFile(tmp_path, 'r') as zin:
        content_types = zin.read('[Content_Types].xml').decode('utf-8')
    add_ov = ''
    for i in range(1, n + 1):
        add_ov += (f'<Override PartName="/xl/charts/style{i}.xml" '
                   'ContentType="application/vnd.ms-office.chartstyle+xml"/>')
        add_ov += (f'<Override PartName="/xl/charts/colors{i}.xml" '
                   'ContentType="application/vnd.ms-office.chartcolorstyle+xml"/>')
    if add_ov and '</Types>' in content_types:
        content_types = content_types.replace('</Types>', add_ov + '</Types>')
    charts['[Content_Types].xml'] = content_types.encode('utf-8')

    tmp2 = out_path + '.tmp2'
    seen = set()
    with zipfile.ZipFile(tmp_path, 'r') as zin:
        with zipfile.ZipFile(tmp2, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename in charts:
                    data = charts[item.filename]
                zout.writestr(item, data)
                seen.add(item.filename)
            for name, data in charts.items():
                if name not in seen:
                    zout.writestr(name, data)
    shutil.move(tmp2, out_path)



def process_one(src, batch_mode=False, used_outputs=None):
    if used_outputs is None:
        used_outputs = set()
    start_time = datetime.datetime.now()
    if not os.path.isfile(src):
        print(f'错误：找不到文件 {src}')
        return None

    print(f'读取文件：{src}')
    _, rows, csv_warnings = load_csv(src)
    problems = []   # 问题清单（结构化为 {level, code, message, detail, suggestion}，供后续 UI 使用）
    notices = []
    deviations = []   # 与默认/配置流程的偏离清单（供置信度与 UI 使用）
    check_config_vs_default(deviations, problems)
    for w in csv_warnings:
        problems.append({'level': 'warning', 'code': 'CSV_PARSE',
                         'message': w, 'detail': {},
                         'suggestion': '请检查原始 CSV 文件。'})

    # ---- 数据完整性提示 ----
    if len(rows) < MIN_DATA_ROWS:
        problems.append({'level': 'warning', 'code': 'FEW_ROWS',
                         'message': f'数据行数仅 {len(rows)} 行（少于 {MIN_DATA_ROWS}），文件可能不完整或格式异常。',
                         'detail': {'rows': len(rows)},
                         'suggestion': '请确认拖入的是完整原始 CSV，而不是部分数据。'})

    # ---- 中间水行检测（非开头位置的无名称行）----
    leading = 0
    for r in rows:
        if r['name'] == '':
            leading += 1
        else:
            break
    mid_wash = [i for i, r in enumerate(rows[leading:], start=leading) if r['name'] == '']
    if mid_wash:
        problems.append({'level': 'warning', 'code': 'MID_WASH_ROWS',
                         'message': f'数据中部发现 {len(mid_wash)} 行无名称（疑似中途冲洗/异常行），已自动删除。',
                         'detail': {'rows': [i + 1 for i in mid_wash[:10]]},
                         'suggestion': '若这些行是样品，请检查样品描述文件。'})
        note_deviation(deviations, problems, 'MID_WASH_UNEXPECTED',
                       f'数据中部出现 {len(mid_wash)} 行无名称行（默认流程不应出现），已自动删除。',
                       {'count': len(mid_wash)}, severity='minor',
                       suggestion='若这些行是样品，请检查样品描述文件；若是计划外的冲洗，可忽略。')
        rows = [r for i, r in enumerate(rows) if i not in set(mid_wash)]

    # ---- 时间戳校验（严格递增；跳变提示）----
    jump_count = 0
    back_count = 0
    prev_time = None
    for r in rows:
        if r['time'] is None:
            continue
        if prev_time is not None:
            delta = (r['time'] - prev_time).total_seconds() / 60
            if delta < 0:
                back_count += 1
            elif delta > TIME_JUMP_MIN:
                jump_count += 1
        prev_time = r['time']
    if back_count:
        problems.append({'level': 'warning', 'code': 'TIME_NOT_INCREASING',
                         'message': f'发现 {back_count} 处时间倒退（非递增），疑似文件拼接或数据错乱。',
                         'detail': {'count': back_count},
                         'suggestion': '请人工核对原始数据顺序。'})
    if jump_count:
        problems.append({'level': 'warning', 'code': 'TIME_JUMP',
                         'message': f'发现 {jump_count} 处进针间隔超过 {TIME_JUMP_MIN} 分钟（疑似实验中断/停机）。',
                         'detail': {'count': jump_count},
                         'suggestion': '中断处前后的数据请留意记忆效应与标样覆盖。'})

    # ---- 中断段统计（连续无数据行）----
    empty_runs = []
    run_start = None
    for i, r in enumerate(rows):
        if r['d18'] is None or r['dD'] is None:
            if run_start is None:
                run_start = i
        else:
            if run_start is not None:
                empty_runs.append((run_start, i - 1))
                run_start = None
    if run_start is not None:
        empty_runs.append((run_start, len(rows) - 1))
    if empty_runs:
        total_empty = sum(b - a + 1 for a, b in empty_runs)
        problems.append({'level': 'warning', 'code': 'INTERRUPTION',
                         'message': f'检测到 {len(empty_runs)} 处数据中断段（共 {total_empty} 行无数据），'
                                    f'中断处前后的样品请留意记忆效应与标样覆盖。',
                         'detail': {'segments': [[a + 1, b + 1] for a, b in empty_runs], 'rows': total_empty},
                         'suggestion': '中断相关组已按“数据不全”规则处理；若需复核请人工查看原始数据。'})

    # ---- Port-名称一致性（同一瓶位出现多个名称）----
    port_names = {}
    for r in rows:
        if r['name'] != '' and r['port']:
            port_names.setdefault(r['port'], set()).add(r['name'])
    bad_ports = {p: n for p, n in port_names.items() if len(n) > 1}
    if bad_ports:
        problems.append({'level': 'warning', 'code': 'PORT_NAME_MISMATCH',
                         'message': f'发现 {len(bad_ports)} 个瓶位出现多个不同名称（疑似样品描述与托盘位置错位）：'
                                    + '；'.join(f'{p}->{sorted(n)}' for p, n in list(bad_ports.items())[:5]),
                         'detail': {'ports': {p: sorted(n) for p, n in bad_ports.items()}},
                         'suggestion': '请核对自动进样器样品描述文件与托盘实际放置是否一致。'})

    # ---- 进针序号校验（同一组内跳号/重号）----
    tmp_grp = []
    for r in rows:
        if tmp_grp and tmp_grp[-1][0] == r['name'] and r['name'] != '':
            tmp_grp[-1][1].append(r)
        else:
            tmp_grp.append([r['name'], [r]])
    inj_issues = 0
    for name, grp in tmp_grp:
        if name == '':
            continue
        injs = [r['inj'] for r in grp if r['inj']]
        if not injs:
            continue
        try:
            nums = [int(x) for x in injs]
        except ValueError:
            continue
        if nums != list(range(1, len(nums) + 1)):
            inj_issues += 1
    if inj_issues:
        problems.append({'level': 'warning', 'code': 'INJ_NUMBER_ISSUE',
                         'message': f'发现 {inj_issues} 个组的进针序号不连续（跳号/重号），请留意。',
                         'detail': {'count': inj_issues},
                         'suggestion': '进针序号异常可能对应实验中断或漏针。'})

    # ---- 步骤1-2：样品名已去空格，行序保持 ----
    # ---- 步骤3a：删除开头“无名称”的水行（不论该针有无数据）----
    cut = 0
    for r in rows:
        if r['name'] == '':
            cut += 1
        else:
            break
    if cut:
        print(f'删除开头水行：{cut} 行')
        if cut > MAX_LEADING_WASH:
            problems.append({'level': 'info', 'code': 'MANY_WASH_ROWS',
                             'message': f'开头水行达 {cut} 行（超过 {MAX_LEADING_WASH}），请留意是否异常。',
                             'detail': {'wash_rows': cut},
                             'suggestion': '若为两轮冲洗或异常重复，请人工确认。'})
        rows = rows[cut:]
    if WASH_ENABLED:
        if cut != WASH_INJECTIONS:
            note_deviation(deviations, problems, 'WASH_COUNT',
                           f'本次开头水针数 {cut}，与配置的默认 {WASH_INJECTIONS} 针不一致。',
                           {'expected': WASH_INJECTIONS, 'actual': cut}, severity='minor',
                           suggestion='若实际进样序列确为这个水针数，可在界面“水-针数”中同步修改。')
    elif cut:
        note_deviation(deviations, problems, 'WASH_UNEXPECTED',
                       f'配置为本次不含水，但数据开头仍有 {cut} 行水。',
                       {'actual': cut}, severity='minor',
                       suggestion='请在界面确认“本次包含水”选项是否勾选正确。')

    # ---- 步骤3b：识别标样（连续7针同名）并删除每组第1针 ----
    std_names = set()
    groups = []
    for r in rows:
        if groups and groups[-1][0] == r['name'] and r['name'] != '':
            groups[-1][1].append(r)
        else:
            groups.append([r['name'], [r]])
    for name, grp in groups:
        if name != '' and len(grp) == STD_INJECTIONS:
            std_names.add(name)
    # 增强：名称含标样关键字的组（≥5 针）也识别为标样（覆盖中断导致的标样针数不足）
    for name, grp in groups:
        if name == '' or name in std_names:
            continue
        if isinstance(name, str) and any(k in name.upper() for k in STD_NAME_KEYWORDS) and len(grp) >= 5:
            std_names.add(name)
    # 默认流程校验：标样每瓶针数
    for name, grp in groups:
        if name in std_names and len(grp) != STD_INJECTIONS:
            note_deviation(deviations, problems, 'STD_INJECTIONS',
                           f'标样 {name} 实际 {len(grp)} 针，与配置的每瓶 {STD_INJECTIONS} 针不一致。',
                           {'standard': str(name), 'expected': STD_INJECTIONS, 'actual': len(grp)},
                           severity='minor',
                           suggestion='可能由实验中断导致；该组已按现有针数处理，请留意。')
    if not std_names:
        raise ValueError('未识别到标样（没有连续 7 针的同名组，或名称含标样关键字但针数不足）。'
                         '请检查数据、界面“标样-每瓶针数”设置，或确认该批次是否真的包含标样。')
    # 未知标样名报错（不在标准值配置中，无法校准）
    unknown = sorted(n for n in std_names if n not in STANDARD_VALUES)
    if unknown:
        raise ValueError(f'标样名称不在标准值配置中：{unknown}。请先在 config.json 的 STANDARD_VALUES 中补充标准值。')
    kept = []
    for name, grp in groups:
        if name in std_names:
            kept.extend(grp[STD_DISCARD_FIRST:])
        else:
            kept.extend(grp)
    rows = kept
    print('识别标样：', sorted(std_names))

    # ---- 步骤3c：删除数据不全的组（默认后3针位置必须全部有效，否则整组删除）----
    tmp_groups = []
    total_sample_groups = 0
    for r in rows:
        if tmp_groups and tmp_groups[-1][0] == r['name'] and r['name'] != '':
            tmp_groups[-1][1].append(r)
        else:
            tmp_groups.append([r['name'], [r]])
    total_sample_groups = sum(1 for name, _grp in tmp_groups if name != '' and name not in std_names)
    drop_ids = set()
    for name, grp in tmp_groups:
        valid_last3 = sum(1 for r in grp[-USE_LAST:] if r['d18'] is not None and r['dD'] is not None)
        if name != '' and valid_last3 < USE_LAST:
            drop_ids.update(id(r) for r in grp)
        if name != '' and name not in std_names and len(grp) != SAMPLE_INJECTIONS:
            note_deviation(deviations, problems, 'SAMPLE_INJECTIONS',
                           f'样品 {name} 实际 {len(grp)} 针，与配置的每组 {SAMPLE_INJECTIONS} 针不一致。',
                           {'sample': str(name), 'expected': SAMPLE_INJECTIONS, 'actual': len(grp)},
                           severity='minor',
                           suggestion='可能由实验中断或漏针导致；该组已按实际针数规则处理，请留意。')
    if drop_ids:
        rows = [r for r in rows if id(r) not in drop_ids]
        print(f'删除数据不全的组：{len(drop_ids)} 行')

    # ---- 重新分组 ----
    wb, ws, groups = build_workbook(rows)
    # 分块：连续标样组归为一块，样品出现后结束该块；每个块 = 标样 + 其后样品
    std_blocks = []
    cur_block = {'stds': [], 'samples': []}
    for name, idxs in groups:
        if name in std_names:
            if cur_block['samples']:
                std_blocks.append(cur_block)
                cur_block = {'stds': [], 'samples': []}
            cur_block['stds'].append(idxs)
        else:
            cur_block['samples'].append((name, idxs))
    if cur_block['stds'] or cur_block['samples']:
        std_blocks.append(cur_block)
    # 分块完整性：每个块应有 3 个标样；开头无标样的样品块提示
    for bi, b in enumerate(std_blocks, start=1):
        std_names_in_block = [rows[i[0]]['name'] for i in b['stds']]
        if not std_names_in_block and b['samples']:
            problems.append({'level': 'warning', 'code': 'NO_STANDARD_BEFORE_SAMPLES',
                             'message': f'块{bi} 只有样品没有标样（开头无标样），该块样品无法校准。',
                             'detail': {'block': bi, 'samples': len(b['samples'])},
                             'suggestion': '请检查是否缺少该段标样数据。'})
        if 0 < len(std_names_in_block) != 3:
            problems.append({'level': 'warning', 'code': 'BLOCK_STANDARD_COUNT',
                             'message': f'块{bi} 标样数量为 {len(std_names_in_block)}（应为 3 组齐全）：{std_names_in_block}。',
                             'detail': {'block': bi, 'stds': std_names_in_block},
                             'suggestion': '标样缺失或重复都会影响校准，请人工核对。'})
        if len(std_names_in_block) != len(set(std_names_in_block)):
            problems.append({'level': 'warning', 'code': 'BLOCK_STANDARD_DUPLICATE',
                             'message': f'块{bi} 内出现重复标样名称：{std_names_in_block}。',
                             'detail': {'block': bi, 'stds': std_names_in_block},
                             'suggestion': '同一块内标样名称不应重复，请核对托盘安排。'})
    # 连续标样超过 3 个且无样品分隔时，按 3 个一组拆分为多个块（样品归属最后一块）
    if any(len(b['stds']) > 3 for b in std_blocks):
        new_blocks = []
        for b in std_blocks:
            stds, samples = b['stds'], b['samples']
            if len(stds) > 3:
                n_chunks = (len(stds) + 2) // 3
                for i in range(n_chunks):
                    chunk = stds[i * 3:(i + 1) * 3]
                    chunk_samples = samples if i == n_chunks - 1 else []
                    new_blocks.append({'stds': chunk, 'samples': chunk_samples})
            else:
                new_blocks.append(b)
        std_blocks = new_blocks

    # ---- 默认流程校验：标样块数、标样存在性与顺序、样品存在性 ----
    if len(std_blocks) != BLOCKS_DEFAULT:
        note_deviation(deviations, problems, 'BLOCK_COUNT',
                       f'本次识别到 {len(std_blocks)} 个标样块，与配置的 {BLOCKS_DEFAULT} 块不一致。',
                       {'expected': BLOCKS_DEFAULT, 'actual': len(std_blocks)},
                       severity='major' if abs(len(std_blocks) - BLOCKS_DEFAULT) > 1 else 'minor',
                       suggestion='标样块数异常通常对应实验中断或标样安排变化，请人工核对。')
    for bi, block in enumerate(std_blocks, start=1):
        names_in_block = [rows[i[0]]['name'] for i in block['stds']]
        enabled = [s for s in STANDARD_ORDER if s in STANDARDS_ENABLED]
        missing = [s for s in enabled if s not in names_in_block]
        extra = [n for n in names_in_block if n not in enabled]
        if missing or extra:
            note_deviation(deviations, problems, 'STD_PRESENCE',
                           f'块{bi} 标样与本次配置不一致：缺失 {missing or "无"}，'
                           f'多余 {extra or "无"}（实际顺序：{names_in_block}）。',
                           {'block': bi, 'missing': missing, 'extra': extra,
                            'actual': names_in_block, 'enabled': enabled},
                           severity='major',
                           suggestion='请核对托盘标样放置与界面勾选的标样集合是否一致。')
        elif names_in_block != enabled:
            note_deviation(deviations, problems, 'STD_ORDER',
                           f'块{bi} 标样顺序与配置不一致：实际 {names_in_block}，'
                           f'配置 {enabled}。',
                           {'block': bi, 'actual': names_in_block, 'expected': enabled},
                           severity='minor',
                           suggestion='标样顺序变化会改变校准曲线，请核对托盘顺序。')
    total_samples = sum(len(b['samples']) for b in std_blocks)
    if SAMPLES_ENABLED and total_samples == 0:
        note_deviation(deviations, problems, 'NO_SAMPLES',
                       '本次配置为包含样品，但数据中未识别到任何样品组。',
                       {'samples': 0}, severity='major',
                       suggestion='请确认是否选错文件，或本次数据确实只有标样。')
    elif not SAMPLES_ENABLED and total_samples > 0:
        note_deviation(deviations, problems, 'SAMPLES_UNEXPECTED',
                       f'本次配置为不含样品，但数据中仍有 {total_samples} 个样品组。',
                       {'samples': total_samples}, severity='minor',
                       suggestion='请在界面确认“本次包含样品”选项是否勾选正确。')

    # ---- 每组的统计与换针 ----
    def get_vals(idxs):
        v18 = [rows[i]['d18'] for i in idxs if rows[i]['d18'] is not None and rows[i]['dD'] is not None]
        vd = [rows[i]['dD'] for i in idxs if rows[i]['d18'] is not None and rows[i]['dD'] is not None]
        return v18, vd

    group_stats = {}   # (name, last_row) -> dict
    outlier_noted = False
    for name, idxs in groups:
        last = idxs[-1] + 2   # Excel 行号（表头+1）
        valid18, validD = get_vals(idxs)
        # ---- 离群针检测（同组内某针偏离其余针过大）----
        if not outlier_noted and len(valid18) >= 4:
            vals = [(rows[i]['d18'], rows[i]['dD']) for i in idxs
                    if rows[i]['d18'] is not None and rows[i]['dD'] is not None]
            for k, (v18, _) in enumerate(vals):
                others = [x for j, (x, _) in enumerate(vals) if j != k]
                m = sum(others) / len(others)
                sd = statistics.stdev(others) if len(others) > 1 else 0.0
                if abs(v18 - m) > max(OUTLIER_MULT * sd, OUTLIER_D18):
                    problems.append({'level': 'info', 'code': 'OUTLIER_NEEDLE',
                                     'message': f'组 {name} 中存在离群针（δ18O={v18:.3f}，偏离其余针 {abs(v18 - m):.3f}‰），'
                                                f'疑似气泡/错针/进样异常，已按正常流程处理（不自动剔除）。',
                                     'detail': {'group': name, 'd18': v18, 'dev': abs(v18 - m)},
                                     'suggestion': '如需剔除该针请人工调整后重跑。'})
                    outlier_noted = True
                    break
        if len(valid18) < USE_LAST:
            group_stats[(name, last)] = {'ok': False, 'reason': '有效针不足'}
            continue
        selected = idxs[-USE_LAST:]
        sel18, selD = get_vals(selected)
        if len(sel18) < USE_LAST:
            # 默认后3针（第4/5/6针）位置含空值：不再回退到前面针，直接判无效
            group_stats[(name, last)] = {'ok': False, 'reason': '后3针数据不全'}
            continue
        D = sum(sel18) / USE_LAST
        F = sum(selD) / USE_LAST
        H = statistics.stdev(sel18)
        I = statistics.stdev(selD)
        flag_h = flagged_h(H)
        flag_i = flagged_i(I)
        need_h = H > TH_H + 1e-12   # 换针触发：原始值超过阈值（含 0.06~0.065 边界区）
        need_i = I > TH_I + 1e-12
        # 标黄（Sheet1 的 H/I 列）
        if flag_h:
            ws.cell(row=last, column=8).fill = YELLOW
        if flag_i:
            ws.cell(row=last, column=9).fill = YELLOW
        # 换针
        applied = None
        if need_h or need_i:
            cand_idxs = [i for i in idxs[-CAND_CNT:] if rows[i]['d18'] is not None and rows[i]['dD'] is not None]
            if len(cand_idxs) >= USE_LAST:
                combos = []
                for comb in itertools.combinations(cand_idxs, USE_LAST):
                    c18, cD = get_vals(comb)
                    combos.append((comb, statistics.stdev(c18), statistics.stdev(cD)))
                if need_h and not need_i:
                    passing = [c for c in combos if not flagged_h(c[1]) and not flagged_i(c[2])]
                    if passing:
                        best = min(passing, key=lambda x: (x[1], x[2]))   # 都达标：优先 δ18O SD 最小
                    else:
                        best = min(combos, key=lambda x: x[1])            # 无达标组合：最小化 δ18O（证明无效）
                    do_apply = True
                elif need_i and not need_h:
                    passing = [c for c in combos if not flagged_h(c[1]) and not flagged_i(c[2])]
                    if passing:
                        best = min(passing, key=lambda x: (x[2], x[1]))   # 都达标：优先 δD SD 最小
                    else:
                        best = min(combos, key=lambda x: x[2])            # 无达标组合：最小化 δD（证明无效）
                    do_apply = True
                else:
                    passing = [c for c in combos if not flagged_h(c[1]) and not flagged_i(c[2])]
                    if passing:
                        best = min(passing, key=lambda c: c[1] + c[2])
                        do_apply = True
                    else:
                        best, do_apply = None, False
                if do_apply:
                    applied = best[0]
                    # 换针无效提示：最优组合与默认后3针相同且仍超标
                    if set(applied) == set(idxs[-USE_LAST:]):
                        problems.append({'level': 'info', 'code': 'NEEDLE_SWAP_NO_IMPROVE',
                                         'message': f'组 {name} 换针选择与默认后3针相同，且仍无法达标，'
                                                    f'已证明无法通过换针改善。',
                                         'detail': {'group': name},
                                         'suggestion': '该组数据本身离散过大，请人工核对进样质量。'})
                    sel18, selD = get_vals(applied)
                    D = sum(sel18) / USE_LAST
                    F = sum(selD) / USE_LAST
                    H = statistics.stdev(sel18)
                    I = statistics.stdev(selD)
                    sel_excel = [x + 2 for x in applied]
                    ws.cell(row=last, column=4).value = f'=AVERAGE({ref_style(sel_excel, "B")})'
                    ws.cell(row=last, column=6).value = f'=AVERAGE({ref_style(sel_excel, "C")})'
                    ws.cell(row=last, column=8).value = f'=STDEV({ref_style(sel_excel, "B")})'
                    ws.cell(row=last, column=9).value = f'=STDEV({ref_style(sel_excel, "C")})'
                    # 换针后按新值重新同步 H/I 两个格子的标黄（防止另一物种换针后超标却漏标）
                    ws.cell(row=last, column=8).fill = YELLOW if flagged_h(H) else NO_FILL
                    ws.cell(row=last, column=9).fill = YELLOW if flagged_i(I) else NO_FILL
            else:
                problems.append({'level': 'info', 'code': 'SWAP_CANDIDATES_LIMITED',
                                 'message': f'组 {name} 需换针但候选有效针仅 {len(cand_idxs)} 个（< {USE_LAST}），'
                                            f'换针选择受限。',
                                 'detail': {'group': name, 'candidates': len(cand_idxs)},
                                 'suggestion': '该组数据不完整，请人工核对。'})
        if applied is None:
            # 默认后3针（参考风格：连续区间写法）
            sel_excel = [x + 2 for x in selected]
            ws.cell(row=last, column=4).value = f'=AVERAGE({ref_style(sel_excel, "B")})'
            ws.cell(row=last, column=6).value = f'=AVERAGE({ref_style(sel_excel, "C")})'
            ws.cell(row=last, column=8).value = f'=STDEV({ref_style(sel_excel, "B")})'
            ws.cell(row=last, column=9).value = f'=STDEV({ref_style(sel_excel, "C")})'
        group_stats[(name, last)] = {
            'ok': True,
            'D': D, 'F': F, 'H': H, 'I': I,
            'still_h': flagged_h(H),
            'still_i': flagged_i(I),
            'applied': applied,
            'last': last,
        }

    # ---- 步骤5：标样标准值填入 E/G ----
    for name, idxs in groups:
        if name in std_names:
            last = idxs[-1] + 2
            st = group_stats.get((name, last))
            if st and st['ok']:
                ws.cell(row=last, column=5).value = STANDARD_VALUES[name][0]
                ws.cell(row=last, column=7).value = STANDARD_VALUES[name][1]

    # ---- 步骤10-11：按块校准（先标样修正后校准）----
    calib = {}
    for bi, block in enumerate(std_blocks, start=1):
        std_info = []
        for idxs in block['stds']:
            gname = rows[idxs[0]]['name']
            last = idxs[-1] + 2
            st = group_stats.get((gname, last))
            if st and st['ok'] and gname in STANDARD_VALUES:
                std_info.append((gname, last, st))
        # ---- 用参考值初步判断标样位置是否放错（只提示，不自动改）----
        block_mismatches = check_standard_position(std_info)
        if block_mismatches:
            problems.extend(block_mismatches)
        r2_ok = True
        if len(std_info) == 3:
            x18 = [s['D'] for _, _, s in std_info]
            y18 = [STANDARD_VALUES[n][0] for n, _, _ in std_info]
            xD = [s['F'] for _, _, s in std_info]
            yD = [STANDARD_VALUES[n][1] for n, _, _ in std_info]
            s18, b18, r2_18 = linfit(x18, y18)
            sD, bD, r2_D = linfit(xD, yD)
            r2_ok = excel_round(r2_18, 4) >= R2_MIN and excel_round(r2_D, 4) >= R2_MIN
            r2_adjusted = False
            # ---- R² 不达标时，若标样均有效且未标黄，尝试换针使 R² 达标 ----
            if (not r2_ok and len(std_info) == 3 and not block_mismatches
                    and not any(s['still_h'] or s['still_i'] for _, _, s in std_info)):
                std_combos = []
                for gname, last, st in std_info:
                    gidxs = None
                    for n, idxs in groups:
                        if n == gname and idxs[-1] + 2 == last:
                            gidxs = idxs
                            break
                    if gidxs is None:
                        break
                    cand_idxs = [i for i in gidxs[-CAND_CNT:]
                                 if rows[i]['d18'] is not None and rows[i]['dD'] is not None]
                    combos = []
                    for comb in itertools.combinations(cand_idxs, USE_LAST):
                        v18 = [rows[i]['d18'] for i in comb]
                        vD = [rows[i]['dD'] for i in comb]
                        H = statistics.stdev(v18)
                        I = statistics.stdev(vD)
                        if not flagged_h(H) and not flagged_i(I):
                            combos.append((comb, sum(v18) / USE_LAST, sum(vD) / USE_LAST))
                    std_combos.append((gname, last, combos))
                if all(c[2] for c in std_combos):
                    y18b = [STANDARD_VALUES[n][0] for n, _, _ in std_info]
                    yDb = [STANDARD_VALUES[n][1] for n, _, _ in std_info]
                    best = None
                    for combo_set in itertools.product(*[c[2] for c in std_combos]):
                        x18b = [c[1] for c in combo_set]
                        xDb = [c[2] for c in combo_set]
                        _, _, r2_18t = linfit(x18b, y18b)
                        _, _, r2_Dt = linfit(xDb, yDb)
                        r18d = excel_round(r2_18t, 4)
                        rDd = excel_round(r2_Dt, 4)
                        if r18d >= R2_MIN and rDd >= R2_MIN:
                            key = (min(r18d, rDd), r18d + rDd)
                            if best is None or key > best[0]:
                                best = (key, combo_set, r2_18t, r2_Dt)
                    if best:
                        _, combo_set, r2_18, r2_D = best
                        for (gname, last, _), (comb, D, F) in zip(std_combos, combo_set):
                            bv = [rows[i]['d18'] for i in comb]
                            cv = [rows[i]['dD'] for i in comb]
                            H = statistics.stdev(bv)
                            I = statistics.stdev(cv)
                            sel_excel = [x + 2 for x in comb]
                            ws.cell(row=last, column=4).value = f'=AVERAGE({ref_style(sel_excel, "B")})'
                            ws.cell(row=last, column=6).value = f'=AVERAGE({ref_style(sel_excel, "C")})'
                            ws.cell(row=last, column=8).value = f'=STDEV({ref_style(sel_excel, "B")})'
                            ws.cell(row=last, column=9).value = f'=STDEV({ref_style(sel_excel, "C")})'
                            ws.cell(row=last, column=8).fill = NO_FILL
                            ws.cell(row=last, column=9).fill = NO_FILL
                            st2 = group_stats[(gname, last)]
                            st2['D'], st2['F'], st2['H'], st2['I'] = D, F, H, I
                            st2['still_h'], st2['still_i'] = False, False
                        s18, b18, _ = linfit([s['D'] for _, _, s in std_info], y18b)
                        sD, bD, _ = linfit([s['F'] for _, _, s in std_info], yDb)
                        r2_ok = True
                        r2_adjusted = True
            calib[bi] = {
                'slope18': excel_display(s18), 'inter18': inter_str(b18),
                'slopeD': excel_display(sD), 'interD': inter_str(bD),
                'r2_18': r2_18, 'r2_D': r2_D, 'ok': r2_ok,
                'stds': [n for n, _, _ in std_info],
                'std_flagged': any(s['still_h'] or s['still_i'] for _, _, s in std_info),
            }
            print(f'标样块{bi} {[n for n,_,_ in std_info]}: '
                  f'd18O y={excel_display(s18)}x{inter_str(b18)} R2={r2_18:.6f} | '
                  f'dD y={excel_display(sD)}x{inter_str(bD)} R2={r2_D:.6f} | '
                  f'{"可用" if r2_ok else "不可用"}{"（经换针调整）" if r2_adjusted else ""}')
            # ---- 线性严重异常提示（R² 远低于 0.9999，疑似错放或数据异常）----
            if not r2_ok and min(excel_round(r2_18, 4), excel_round(r2_D, 4)) < 0.99:
                problems.append({
                    'level': 'warning',
                    'code': 'R2_ABNORMAL',
                    'message': (f'标样块{bi} 的回归 R2 仅为 '
                                f'{min(excel_round(r2_18, 4), excel_round(r2_D, 4)):.4f}（要求 ≥0.9999），'
                                f'标样线性严重异常，疑似标样位置放错或该批标样数据不可靠。'),
                    'detail': {'block': bi, 'r2_18': r2_18, 'r2_D': r2_D,
                               'standards': [n for n, _, _ in std_info]},
                    'suggestion': '请先检查该块标样瓶位置与样品描述是否一致；若无错放，请核对标样是否污染或仪器是否正常。',
                })
            # ---- 校准系数合理性（斜率/截距异常提示）----
            if r2_ok:
                if not (COEF_SLOPE_MIN <= s18 <= COEF_SLOPE_MAX and COEF_SLOPE_MIN <= sD <= COEF_SLOPE_MAX):
                    problems.append({'level': 'warning', 'code': 'COEF_ABNORMAL',
                                     'message': f'块{bi} 校准斜率异常（δ18O={s18:.4f}，δD={sD:.4f}，'
                                                f'合理范围 {COEF_SLOPE_MIN}~{COEF_SLOPE_MAX}），疑似标样错放或数据异常。',
                                     'detail': {'block': bi, 'slope18': s18, 'slopeD': sD},
                                     'suggestion': '请核对标样位置与标准值。'})
                if abs(b18) > COEF_INTER18_MAX or abs(bD) > COEF_INTERD_MAX:
                    problems.append({'level': 'warning', 'code': 'COEF_INTERCEPT_ABNORMAL',
                                     'message': f'块{bi} 校准截距偏大（δ18O={b18:.3f}，δD={bD:.2f}），'
                                                f'请留意标样错放或数据异常。',
                                     'detail': {'block': bi, 'inter18': b18, 'interD': bD},
                                     'suggestion': '请核对标样位置与标准值。'})
            elif min(excel_round(r2_18, 4), excel_round(r2_D, 4)) >= 0.99:
                problems.append({'level': 'info', 'code': 'R2_LOW',
                                 'message': f'块{bi} 的 R2 显示值为 '
                                            f'{min(excel_round(r2_18, 4), excel_round(r2_D, 4)):.4f}（略低于 0.9999），'
                                            f'标样线性偏低，请注意。',
                                 'detail': {'block': bi, 'r2_18': r2_18, 'r2_D': r2_D},
                                 'suggestion': '可人工复核标样进针质量。'})
        else:
            calib[bi] = {'ok': False, 'reason': '标样不足（需3组标样齐全）'}
            print(f'标样块{bi}: 标样不足（需 3 组齐全），无法校准')

        # 样品校准
        for sname, sidxs in block['samples']:
            slast = sidxs[-1] + 2
            st = group_stats.get((sname, slast))
            if os.environ.get('PICARRO_DEBUG'):
                print(f'DEBUG bi={bi} sname={sname!r} slast={slast} st_ok={bool(st and st["ok"])} calib_ok={calib.get(bi, {}).get("ok")}', file=sys.stderr)
            if not st or not st['ok']:
                continue
            if calib[bi]['ok']:
                ws.cell(row=slast, column=5).value = f"={calib[bi]['slope18']}*D{slast}{calib[bi]['inter18']}"
                ws.cell(row=slast, column=7).value = f"={calib[bi]['slopeD']}*F{slast}{calib[bi]['interD']}"

    # ---- 图表：用案例模板生成（与 Excel 处理结果一致）----
    chart_specs = []
    last_anchor_bottom = 92   # 块2 案例锚点的底部行（0-based），后续块锚点不得与其重叠
    for bi, block in enumerate(std_blocks, start=1):
        std_last_rows = [idxs[-1] + 2 for idxs in block['stds']
                         if group_stats.get((rows[idxs[0]]['name'], idxs[-1] + 2), {}).get('ok')]
        if len(std_last_rows) < 2:
            continue
        r_min, r_max = min(std_last_rows), max(std_last_rows)
        # 锚点：块1/2 用案例位置；块3 及以上动态放置到右侧下方
        if bi <= 2:
            slot_anchors = ANCHORS[(bi - 1) * 2:(bi - 1) * 2 + 2]
            slot_labels = LABELS[(bi - 1) * 2:(bi - 1) * 2 + 2]
        else:
            std_first_excel_row = block['stds'][0][0] + 2
            # 优先按标样位置放置；若与前一块图表重叠则往下顺延
            row1 = max(std_first_excel_row + 2, last_anchor_bottom + 4)
            slot_anchors = [
                (9, 336550, row1, 161925, 16, 285750, row1 + 16, 60325),
                (9, 355600, row1 + 7, 3175, 16, 304800, row1 + 23, 79375),
            ]
            slot_labels = [LABELS[2], LABELS[3]]
        last_anchor_bottom = max(last_anchor_bottom, slot_anchors[0][6], slot_anchors[1][6])
        for k, (xcol, ycol) in enumerate([('D', 'E'), ('F', 'G')]):
            chart_specs.append({
                'r1': r_min, 'r2': r_max, 'xcol': xcol, 'ycol': ycol,
                'anchor': slot_anchors[k], 'label': slot_labels[k],
            })

    # 占位图：让 openpyxl 生成图表部件（随后由模板替换）
    for i in range(len(chart_specs)):
        chart = ScatterChart()
        chart.scatterStyle = 'lineMarker'
        xs = Reference(ws, min_col=4, min_row=7, max_row=19)
        ys = Reference(ws, min_col=5, min_row=7, max_row=19)
        series = Series(ys, xs, title=None)
        series.marker = Marker(symbol='circle', size=5)
        chart.series.append(series)
        chart.legend = None
        ws.add_chart(chart, f'L{5 + i * 20}')

    # ---- Sheet2：表头 + A/E/G/H/I，两位小数，A列/问题值标黄 ----
    ws2 = wb.create_sheet('Sheet2')
    ws2.cell(row=1, column=1).value = 'Identifier1'
    # 按组末行位置映射所属标样块（避免同名样品跨块时找错块）
    group_block = {}
    for bi, block in enumerate(std_blocks, start=1):
        for sidxs in block['stds']:
            group_block[sidxs[-1]] = bi
        for _sname, sidxs in block['samples']:
            group_block[sidxs[-1]] = bi
    row2 = 2
    for name, idxs in groups:
        last = idxs[-1] + 2
        st = group_stats.get((name, last))
        if name in std_names:
            E = STANDARD_VALUES[name][0]
            G = STANDARD_VALUES[name][1]
        else:
            E = G = None
        H = I = None
        still_h = still_i = False
        if st and st['ok']:
            if name not in std_names:
                bi = group_block.get(idxs[-1])
                if bi and calib.get(bi, {}).get('ok'):
                    E = st['D'] * float(calib[bi]['slope18']) + float(calib[bi]['inter18'])
                    G = st['F'] * float(calib[bi]['slopeD']) + float(calib[bi]['interD'])
                    # ---- 结果范围与 d-excess 合理性校验 ----
                    if not (D18_RANGE[0] <= E <= D18_RANGE[1] and DD_RANGE[0] <= G <= DD_RANGE[1]):
                        problems.append({'level': 'warning', 'code': 'RESULT_OUT_OF_RANGE',
                                         'message': f'样品 {name} 校准结果超出合理范围（δ18O={E:.2f}，δD={G:.1f}），'
                                                    f'请人工核对。',
                                         'detail': {'sample': name, 'E': E, 'G': G},
                                         'suggestion': '检查该样品数据质量或对应标样块。'})
                    dexcess = G - 8.0 * E
                    if not (DEXCESS_RANGE[0] <= dexcess <= DEXCESS_RANGE[1]):
                        problems.append({'level': 'info', 'code': 'DEXCESS_ABNORMAL',
                                         'message': f'样品 {name} 的 d-excess={dexcess:.1f}‰ 超出合理范围'
                                                    f'（{DEXCESS_RANGE[0]}~{DEXCESS_RANGE[1]}），请留意。',
                                         'detail': {'sample': name, 'dexcess': dexcess},
                                         'suggestion': 'd-excess 异常可能提示 δ18O 与 δD 配对异常或数据质量差。'})
            H, I = st['H'], st['I']
            still_h, still_i = st['still_h'], st['still_i']
        ws2.cell(row=row2, column=1).value = name
        ws2.cell(row=row2, column=2).value = E
        ws2.cell(row=row2, column=3).value = G
        ws2.cell(row=row2, column=4).value = H
        ws2.cell(row=row2, column=5).value = I
        for c in range(2, 6):
            ws2.cell(row=row2, column=c).number_format = '0.00_ '
        # A 列标黄：标样块不可用 或 块内标样仍标黄 或 样品自身超标（仅 Sheet2）
        block_ok = True
        block_flagged = False
        if name not in std_names:
            bi = group_block.get(idxs[-1])
            block_ok = calib.get(bi, {}).get('ok', False)
            block_flagged = calib.get(bi, {}).get('std_flagged', False)
        if (name not in std_names and (not block_ok or block_flagged or still_h or still_i)):
            ws2.cell(row=row2, column=1).fill = YELLOW
        if still_h:
            ws2.cell(row=row2, column=4).fill = YELLOW
        if still_i:
            ws2.cell(row=row2, column=5).fill = YELLOW
        row2 += 1

    # ---- 保存（用模板替换图表部件；带重试与旧版备份）----
    os.makedirs(OUT_DIR, exist_ok=True)
    out = os.path.join(OUT_DIR, output_name(src))
    if batch_mode:
        # 同一批次内不同源文件同名时才加 _2/_3 后缀（重复运行仍覆盖）
        n = 2
        base, ext = os.path.splitext(out)
        while out in used_outputs:
            out = f'{base}_{n}{ext}'
            n += 1
        used_outputs.add(out)
    # 覆盖前备份旧结果（可在 config.json 中关闭）
    if BACKUP_ENABLED and os.path.exists(out):
        ts = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        backup = os.path.splitext(out)[0] + f'_旧版_{ts}' + os.path.splitext(out)[1]
        try:
            shutil.copyfile(out, backup)
            print(f'已备份旧结果：{backup}')
        except Exception as e:
            print(f'旧结果备份失败（继续处理）：{e}')
    tmp = out + '.tmp'
    wb.save(tmp)
    saved = False
    for attempt in range(1, 4):   # 文件被占用时自动重试
        try:
            if chart_specs:
                patch_chart_parts(tmp, out, chart_specs)
                if os.path.exists(tmp):
                    os.remove(tmp)
            else:
                shutil.move(tmp, out)
            saved = True
            break
        except Exception as e:
            if attempt < 3 and 'WinError 32' in str(e):
                print(f'输出文件被占用，3 秒后重试（{attempt}/3）...')
                time.sleep(3)
            else:
                if chart_specs:
                    # 图表模板生成失败回退默认图表
                    shutil.move(tmp, out)
                    print('警告：图表模板生成失败，已使用默认图表。', e)
                else:
                    raise
                saved = True
                break
    if not saved:
        raise RuntimeError(f'输出文件保存失败（可能被其他程序占用）：{out}')
    print(f'完成！已保存：{out}')
    print(f'Sheet2 共 {row2 - 1} 行')
    # ---- 输出自检：重新打开校验行数 ----
    try:
        check_wb = openpyxl.load_workbook(out)
        check_rows = check_wb['Sheet2'].max_row
        if check_rows != row2 - 1:
            problems.append({'level': 'warning', 'code': 'OUTPUT_SELF_CHECK',
                             'message': f'输出自检异常：Sheet2 实际 {check_rows} 行，预期 {row2 - 1} 行。',
                             'detail': {'actual': check_rows, 'expected': row2 - 1},
                             'suggestion': '文件可能未完整生成，请重新运行。'})
    except Exception as e:
        problems.append({'level': 'warning', 'code': 'OUTPUT_SELF_CHECK',
                         'message': f'输出自检失败：{e}', 'detail': {},
                         'suggestion': '请确认文件可正常打开。'})
    # ---- 默认/自定义流程提示 ----
    if DEFAULT_FLOW and not deviations:
        problems.append({'level': 'info', 'code': 'DEFAULT_FLOW_OK',
                         'message': '本次数据符合默认流程（水10针/标样7针/样品6针/2个标样块），'
                                    '本次走的是默认流程。',
                         'detail': {'deviations': 0},
                         'suggestion': '无需调整，可直接使用输出结果。'})
    elif not DEFAULT_FLOW:
        problems.append({'level': 'info', 'code': 'CUSTOM_FLOW',
                         'message': '默认流程校验已关闭，本次按自定义配置处理。',
                         'detail': {'deviations': len(deviations)},
                         'suggestion': '如需严格校验，请在界面重新勾选“默认流程”。'})

    # ---- 可用度评分（分维度、分块、非线性；常规流程偏离不直接扣分）----
    bad_range = {p.get('detail', {}).get('sample') for p in problems
                 if p.get('code') == 'RESULT_OUT_OF_RANGE'}
    bad_dex = {p.get('detail', {}).get('sample') for p in problems
               if p.get('code') == 'DEXCESS_ABNORMAL'}

    def group_adjacency(idxs, segments, cut):
        """样品组与中断段的行级距离：紧邻 0.90，隔一组 0.97，否则 1.0。"""
        f = 1.0
        for a, b in segments:
            a2, b2 = a - cut, b - cut
            if b2 < 0 or a2 < 0:
                continue
            gap = min(a2 - (idxs[-1] + 1), idxs[0] - (b2 + 1))
            if gap <= 0:
                return 0.90
            if gap <= 6:
                f = min(f, 0.97)
        return f

    quality_blocks = []
    for bi, block in enumerate(std_blocks, start=1):
        cb = calib.get(bi, {})
        quality_blocks.append({
            'block': bi,
            'gate': bool(cb.get('ok') and not cb.get('std_flagged')),
            'r2_ok': bool(cb.get('ok')),
            'std_flagged': bool(cb.get('std_flagged')),
            'stds': [rows[i[0]]['name'] for i in block['stds']],
            'samples': len(block['samples']),
        })

    quality_samples = []
    for name, idxs in groups:
        if name in std_names:
            continue
        last = idxs[-1] + 2
        st = group_stats.get((name, last))
        bi = group_block.get(idxs[-1])
        gate = bool(bi and calib.get(bi, {}).get('ok')
                    and not calib.get(bi, {}).get('std_flagged'))
        entry = {'name': name, 'block': bi, 'ok': bool(st and st['ok']),
                 'block_gate': gate, 'reasons': []}
        if st and st['ok']:
            ratio18 = st['H'] / TH_H if TH_H else None
            ratioD = st['I'] / TH_I if TH_I else None
            precision = math.sqrt(z_tier(ratio18) * z_tier(ratioD))
            entry['precision'] = precision
            if st['still_h'] or st['still_i']:
                entry['reasons'].append('SD超标(调整后仍黄)')
            elif st['H'] > TH_H * 0.95 or st['I'] > TH_I * 0.95:
                entry['reasons'].append('SD接近阈值')
            entry['adjacency'] = group_adjacency(idxs, empty_runs, cut)
            if entry['adjacency'] < 1.0:
                entry['reasons'].append('邻近中断段(记忆效应)')
            entry['plausibility'] = 1.0
            if name in bad_range:
                entry['plausibility'] *= 0.70
                entry['reasons'].append('校准结果超合理范围')
            if name in bad_dex:
                entry['plausibility'] *= 0.90
                entry['reasons'].append('d-excess异常')
            entry['composite'] = precision * entry['adjacency'] * entry['plausibility']
        else:
            entry['reasons'].append('数据不全/有效针不足')
            entry['composite'] = 0.0
        quality_samples.append(entry)

    quality = evaluate_quality({
        'blocks': quality_blocks,
        'samples': quality_samples,
        'total_sample_groups': total_sample_groups,
        'problems': problems,
        'deviations': deviations,
    })
    confidence = quality['score']
    confidence_tier = quality['tier']

    # ---- 问题报告（人性化提示，不自动处理，供用户判断）----
    serious = [p for p in problems if p['level'] in ('error', 'warning')]
    if serious:
        print()
        flow_note = (f'（偏离默认流程 {len(deviations)} 处，可用度 {confidence}·{confidence_tier}）'
                     if deviations else f'（符合默认流程，可用度 {confidence}·{confidence_tier}）')
        print(f'[注意] 发现 {len(serious)} 个问题{flow_note}，请人工确认后决定如何处理：')
        for i, p in enumerate(serious, start=1):
            tag = {'error': '严重', 'warning': '提示', 'info': '信息'}.get(p['level'], '提示')
            print(f'  {i}. [{tag}] {p["message"]}')
            print(f'     建议：{p["suggestion"]}')
        # 同时生成 UTF-8 问题报告文件（Notepad 可读，后续 UI 可直接展示）
        report_path = os.path.splitext(out)[0] + '_问题报告.txt'
        report_json = os.path.splitext(out)[0] + '_问题报告.json'
        try:
            with open(report_path, 'w', encoding='utf-8') as rf:
                rf.write(f'文件：{os.path.basename(src)}\n')
                rf.write(f'发现问题：{len(serious)} 条\n\n')
                for i, p in enumerate(serious, start=1):
                    tag = {'error': '严重', 'warning': '提示', 'info': '信息'}.get(p['level'], '提示')
                    rf.write(f'{i}. [{tag}] {p["message"]}\n')
                    rf.write(f'   建议：{p["suggestion"]}\n\n')
            import json
            with open(report_json, 'w', encoding='utf-8') as jf:
                json.dump({'file': os.path.basename(src),
                           'out': out,
                           'flow_status': ('default' if DEFAULT_FLOW and not deviations
                                           else 'deviated' if DEFAULT_FLOW else 'custom'),
                           'confidence': confidence,
                           'confidence_tier': confidence_tier,
                           'quality': quality,
                           'deviations': deviations,
                           'problems': serious}, jf,
                          ensure_ascii=False, indent=2)
            print(f'问题报告已保存：{report_path}')
        except Exception as e:
            print(f'问题报告保存失败：{e}')
    elif not problems:
        print(f'[提示] 未发现标样位置错放或线性异常问题（可用度 {confidence}·{confidence_tier}）。')
    else:
        # 仅有信息级提示：删除残留的旧问题报告（避免误导）
        for suffix in ('_问题报告.txt', '_问题报告.json'):
            stale = os.path.splitext(out)[0] + suffix
            if os.path.exists(stale):
                try:
                    os.remove(stale)
                except OSError:
                    pass
    # 返回处理统计（供批次汇总）
    return {
        'ok': True,
        'src': src,
        'out': out,
        'groups': len(groups),
        'samples': sum(1 for n, _ in groups if n not in std_names),
        'problems': len(problems),
        'problem_list': problems,
        'deviations': deviations,
        'confidence': confidence,
        'confidence_tier': confidence_tier,
        'quality': quality,
        'flow_status': ('default' if DEFAULT_FLOW and not deviations
                        else 'deviated' if DEFAULT_FLOW else 'custom'),
        'default_flow': DEFAULT_FLOW,
        'start': start_time,
    }


def main():
    import json
    report_mode = '--report-json' in sys.argv
    args = [a.strip().strip('"') for a in sys.argv[1:]]
    cfg_path = None
    if '--config-file' in args:
        i = args.index('--config-file')
        if i + 1 < len(args):
            cfg_path = args[i + 1]
            args = args[:i] + args[i + 2:]
        else:
            print('警告：--config-file 缺少路径参数，已忽略')
            args.remove('--config-file')
    load_config(cfg_path)
    if report_mode:
        try:
            sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass
    watch_mode = '--watch' in args
    args = [a for a in args if a not in ('--watch', '--report-json')]
    if not args and not watch_mode:
        args = [input('请把 Picarro CSV 文件路径粘贴到这里（可多个，用空格分隔），然后回车：\n').strip().strip('"')]
    raw_files = []
    for a in args:
        if os.path.isdir(a):
            raw_files.append((a, True))
        elif os.path.isfile(a):
            raw_files.append((a, False))
        else:
            print(f'警告：找不到 {a}，已跳过')
    if not raw_files and not watch_mode:
        print('没有可处理的 CSV 文件。')
        return

    def collect_files():
        """收集并过滤 CSV：排除 ~$ 锁文件/.tmp/隐藏文件；按 路径+大小+修改时间 去重。"""
        files = []
        seen = set()
        for item, is_dir in raw_files:
            if is_dir:
                candidates = [os.path.join(item, f) for f in sorted(os.listdir(item))]
            else:
                candidates = [item]
            for f in candidates:
                base = os.path.basename(f)
                if base.startswith('~$') or base.startswith('.'):
                    continue
                if not f.lower().endswith('.csv'):
                    if os.path.isfile(f):
                        print(f'[提示] 跳过非 CSV 文件：{f}')
                    continue
                try:
                    key = (os.path.abspath(f), os.path.getsize(f), os.path.getmtime(f))
                except OSError:
                    continue
                if key in seen:
                    print(f'[提示] 跳过重复文件：{f}')
                    continue
                seen.add(key)
                files.append(f)
        return files

    def run_batch(files):
        if not files:
            print('没有可处理的 CSV 文件。')
            return 0
        # 处理前预览清单
        print('=' * 60)
        print(f'本次将处理 {len(files)} 个文件：')
        for f in files:
            print(f'  - {f}  ->  {output_name(f)}')
        print('=' * 60)
        batch = len(files) > 1
        ok = 0
        used_outputs = set()
        results = []
        for i, src in enumerate(files, start=1):
            print(f'[{i}/{len(files)}] 处理 {src}')
            t0 = datetime.datetime.now()
            try:
                stats = process_one(src, batch_mode=batch, used_outputs=used_outputs)
                t1 = datetime.datetime.now()
                if stats:
                    stats['seconds'] = round((t1 - t0).total_seconds(), 1)
                    results.append(stats)
                    ok += 1
                else:
                    results.append({'ok': False, 'src': src, 'out': '', 'groups': 0,
                                    'samples': 0, 'problems': 0, 'seconds': 0, 'reason': '未生成结果'})
                if report_mode:
                    payload = {
                        'ok': bool(stats and stats.get('ok')),
                        'src': src,
                        'out': stats.get('out', '') if stats else '',
                        'confidence': stats.get('confidence') if stats else None,
                        'confidence_tier': stats.get('confidence_tier') if stats else None,
                        'quality': stats.get('quality') if stats else None,
                        'flow_status': stats.get('flow_status') if stats else 'failed',
                        'default_flow': DEFAULT_FLOW,
                        'groups': stats.get('groups', 0) if stats else 0,
                        'samples': stats.get('samples', 0) if stats else 0,
                        'problems': (stats.get('problem_list', []) if stats else
                                     [{'level': 'error', 'code': 'PROCESS_FAILED',
                                       'message': '处理失败', 'detail': {},
                                       'suggestion': ''}]),
                        'deviations': stats.get('deviations', []) if stats else [],
                        'reason': stats.get('reason', '') if stats else '',
                    }
                    print('<<<PICARRO_REPORT_BEGIN>>>')
                    print(json.dumps(payload, ensure_ascii=False, default=str))
                    print('<<<PICARRO_REPORT_END>>>')
            except Exception as e:
                t1 = datetime.datetime.now()
                print(f'!!! 处理失败：{src} -> {e}')
                print('    （如果提示文件被占用，请先关闭 Excel 中打开的结果文件再重试）')
                results.append({'ok': False, 'src': src, 'out': '', 'groups': 0,
                                'samples': 0, 'problems': 0,
                                'seconds': round((t1 - t0).total_seconds(), 1), 'reason': str(e)})
                if report_mode:
                    print('<<<PICARRO_REPORT_BEGIN>>>')
                    print(json.dumps({'ok': False, 'src': src, 'out': '',
                                      'confidence': None, 'flow_status': 'failed',
                                      'confidence_tier': None, 'quality': None,
                                      'default_flow': DEFAULT_FLOW, 'groups': 0, 'samples': 0,
                                      'problems': [{'level': 'error', 'code': 'PROCESS_FAILED',
                                                    'message': f'处理失败：{e}', 'detail': {},
                                                    'suggestion': '请检查文件是否被占用或数据格式是否异常。'}],
                                      'deviations': [], 'reason': str(e)},
                                     ensure_ascii=False, default=str))
                    print('<<<PICARRO_REPORT_END>>>')
        print(f'批量完成：成功 {ok}/{len(files)}')
        failed = [r for r in results if not r['ok']]
        if failed:
            print('未成功文件：')
            for r in failed:
                print(f'  - {r["src"]}  ({r.get("reason", "未知原因")})')
        # 批次处理汇总（CSV + JSON）
        os.makedirs(OUT_DIR, exist_ok=True)
        summary_csv = os.path.join(OUT_DIR, '批次处理汇总.csv')
        summary_json = os.path.join(OUT_DIR, '批次处理汇总.json')
        try:
            with open(summary_csv, 'w', encoding='utf-8-sig', newline='') as f:
                w = csv.writer(f)
                w.writerow(['源文件', '输出文件', '状态', '组数', '样品数', '问题数', '耗时(秒)', '原因'])
                for r in results:
                    w.writerow([r.get('src', ''), r.get('out', ''), '成功' if r.get('ok') else '失败',
                                r.get('groups', 0), r.get('samples', 0), r.get('problems', 0),
                                r.get('seconds', 0), r.get('reason', '')])
            with open(summary_json, 'w', encoding='utf-8') as f:
                json.dump({'time': datetime.datetime.now().isoformat(),
                           'config': dump_config(), 'results': results}, f,
                          ensure_ascii=False, indent=2, default=str)
            print(f'批次汇总已保存：{summary_csv}')
        except Exception as e:
            print(f'批次汇总保存失败：{e}')
        # 处理日志（追加）
        try:
            with open(os.path.join(OUT_DIR, '处理日志.txt'), 'a', encoding='utf-8') as f:
                f.write(f'\n=== {datetime.datetime.now().isoformat()} ===\n')
                f.write(json.dumps(dump_config(), ensure_ascii=False, indent=2) + '\n')
                for r in results:
                    f.write(f"{'OK ' if r.get('ok') else 'FAIL'} | {r.get('src')} -> {r.get('out')} "
                            f"| 组数={r.get('groups')} 问题数={r.get('problems')} "
                            f"| {r.get('reason', '')}\n")
        except Exception as e:
            print(f'处理日志写入失败：{e}')
        return ok

    if watch_mode:
        watch_dirs = [item for item, is_dir in raw_files if is_dir]
        if not watch_dirs:
            print('--watch 模式需要一个文件夹参数，如：脚本.py --watch "原数据目录"')
            return
        processed = set()
        print('进入监视模式（Ctrl+C 退出）：')
        while True:
            files = collect_files()
            new_files = [f for f in files if f not in processed]
            if new_files:
                run_batch(new_files)
                processed.update(new_files)
            try:
                time.sleep(5)
            except KeyboardInterrupt:
                print('\n监视模式已退出。')
                break
    else:
        run_batch(collect_files())


if __name__ == '__main__':
    main()


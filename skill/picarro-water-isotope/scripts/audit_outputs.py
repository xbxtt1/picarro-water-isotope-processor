# -*- coding: utf-8 -*-
"""审计“每次结果”目录下所有脚本输出：
1) 数据正确性：按 Sheet1 公式引用的针重新计算 均值/标准差，与 Sheet2 对比；
   按标样块重新回归校准系数，与样品 E/G 公式及 Sheet2 校准结果对比。
2) 标黄正确性：按已确认规则（四舍五入后 H>0.06 / I>0.5；样品 A 列规则）逐格审计。
"""

import glob
import math
import os
import re
import statistics
import sys

import openpyxl

RES_DIR = os.environ.get('PIC_AUDIT_DIR', '')
OUT_JSON = os.environ.get('PIC_AUDIT_JSON', '')
TH_H = 0.06
TH_I = 0.5
R2_MIN = 0.9999
STANDARD_VALUES = {'GBW-60': (-19.13, -144.0), 'GBW-59': (-8.61, -63.4),
                   'GBW-58': (-0.15, -1.7)}


def excel_round2(x):
    return math.copysign(math.floor(abs(x) * 100 + 0.5), x) / 100


def flagged_h(h):
    return excel_round2(h + 1e-12) > TH_H


def flagged_i(i):
    return excel_round2(i + 1e-12) > TH_I


def excel_display(x):
    s = f'{x:.4f}'
    if '.' in s:
        s = s.rstrip('0').rstrip('.')
    return s


def inter_str(x):
    return f'+{excel_display(x)}' if x >= 0 else f'{excel_display(x)}'


def linfit(xs, ys):
    n = len(xs)
    mx = sum(xs) / n
    my = sum(ys) / n
    sxy = sum((x - mx) * (y - my) for x, y in zip(xs, ys))
    sxx = sum((x - mx) ** 2 for x in xs)
    slope = sxy / sxx if sxx else 0.0
    inter = my - slope * mx
    if sxx == 0 or sxy == 0:
        r2 = 1.0
    else:
        syy = sum((y - my) ** 2 for y in ys)
        r2 = sxy * sxy / (sxx * syy) if syy else 1.0
    return slope, inter, r2


def parse_refs(formula):
    """从 =AVERAGE(B4,B6:B7) 提取 B/C 引用行集合。"""
    rows = set()
    for m in re.finditer(r'([BC])(\$?)(\d+)(?::[BC]\$?(\d+))?', formula):
        r1 = int(m.group(3))
        r2 = int(m.group(4)) if m.group(4) else r1
        for r in range(min(r1, r2), max(r1, r2) + 1):
            rows.add((m.group(1), r))
    return rows


def parse_calib(formula):
    """从样品校准公式 =0.98*D25-0.9168 提取 (slope, inter)。"""
    m = re.match(r'=\s*(-?\d+(?:\.\d+)?)\s*\*([DF])(\d+)\s*([+-]\s*\d+(?:\.\d+)?)?', formula or '')
    if not m:
        return None
    slope = float(m.group(1))
    inter = float(m.group(4).replace(' ', '')) if m.group(4) else 0.0
    return slope, inter


def is_yellow(cell):
    f = cell.fill
    if f and f.patternType:
        rgb = str(f.fgColor.rgb or '')
        return 'FFFF00' in rgb.upper() or rgb.upper() == 'FFFFFF00'
    return False


def audit_file(path):
    wb = openpyxl.load_workbook(path, data_only=False)
    ws1, ws2 = wb['Sheet1'], wb['Sheet2']
    out = {'file': os.path.basename(path), 'groups': 0, 'stats_checked': 0,
           'stat_mismatch': [], 'calib_checked': 0, 'calib_mismatch': [],
           'yellow_checked': 0, 'yellow_mismatch': []}

    # 分组（Sheet1 连续同名）
    groups = []
    for row in range(2, ws1.max_row + 1):
        name = ws1.cell(row=row, column=1).value
        if name is None or name == '':
            continue
        if groups and groups[-1][0] == name:
            groups[-1][1].append(row)
        else:
            groups.append([name, [row]])
    out['groups'] = len(groups)

    # Sheet2 行号映射：行 i+1 <-> groups[i]
    if ws2.max_row - 1 != len(groups):
        out['sheet2_row_mismatch'] = (ws2.max_row - 1, len(groups))
        return out

    std_names = set(STANDARD_VALUES)
    group_blocks = []      # (block_id, is_std, name, rows, last)
    block_id = 0
    cur_has_std = False
    for name, rows in groups:
        if name in std_names:
            if not cur_has_std:
                block_id += 1
                cur_has_std = True
            group_blocks.append((block_id, True, name, rows))
        else:
            group_blocks.append((block_id, False, name, rows))
            cur_has_std = False

    # 1) 均值/标准差审计
    stats_info = {}   # (block_id, name, last_row) -> dict
    for idx, (bid, is_std, name, rows) in enumerate(group_blocks):
        last = rows[-1]
        d_f = ws1.cell(row=last, column=4).value
        h_f = ws1.cell(row=last, column=8).value
        i_f = ws1.cell(row=last, column=9).value
        if not (isinstance(d_f, str) and d_f.startswith('=')):
            continue  # 无统计（无效组）
        refs = parse_refs(d_f)
        refs_h = parse_refs(h_f) if isinstance(h_f, str) else refs
        refs_i = parse_refs(i_f) if isinstance(i_f, str) else refs
        b_vals = [ws1.cell(row=r, column=2).value for c, r in refs_h if c == 'B']
        c_vals = [ws1.cell(row=r, column=3).value for c, r in refs_i if c == 'C']
        if len(b_vals) < 2 or len(c_vals) < 2:
            continue
        h_calc = statistics.stdev(b_vals)
        i_calc = statistics.stdev(c_vals)
        s2 = ws2.cell(row=idx + 2, column=4).value
        s2i = ws2.cell(row=idx + 2, column=5).value
        out['stats_checked'] += 2
        if s2 is None or abs(s2 - h_calc) > 1e-9:
            out['stat_mismatch'].append((name, last, 'H', h_calc, s2))
        if s2i is None or abs(s2i - i_calc) > 1e-9:
            out['stat_mismatch'].append((name, last, 'I', i_calc, s2i))
        b_mean = sum(b_vals) / len(b_vals)
        c_mean = sum(c_vals) / len(c_vals)
        stats_info[(bid, name, last)] = {
            'D': b_mean, 'F': c_mean, 'H': h_calc, 'I': i_calc,
            'flag_h': flagged_h(h_calc), 'flag_i': flagged_i(i_calc),
        }

    # 2) 标样块回归与样品校准审计
    block_stds = {}
    for bid, is_std, name, rows in group_blocks:
        last = rows[-1]
        if is_std and (bid, name, last) in stats_info:
            block_stds.setdefault(bid, []).append((name, stats_info[(bid, name, last)]))
    block_calib = {}
    for bid, stds in block_stds.items():
        if len(stds) != 3:
            continue
        xs18 = [s['D'] for _, s in stds]
        ys18 = [STANDARD_VALUES[n][0] for n, _ in stds]
        xsD = [s['F'] for _, s in stds]
        ysD = [STANDARD_VALUES[n][1] for n, _ in stds]
        s18, b18, r2_18 = linfit(xs18, ys18)
        sD, bD, r2_D = linfit(xsD, ysD)
        ok = (round(r2_18, 4) >= R2_MIN and round(r2_D, 4) >= R2_MIN
              and not any(s['flag_h'] or s['flag_i'] for _, s in stds))
        block_calib[bid] = {
            'ok': ok, 'slope18': s18, 'inter18': b18,
            'slopeD': sD, 'interD': bD,
            'std_flagged': any(s['flag_h'] or s['flag_i'] for _, s in stds),
        }

    for idx, (bid, is_std, name, rows) in enumerate(group_blocks):
        last = rows[-1]
        if is_std or (bid, name, last) not in stats_info:
            continue
        st = stats_info[(bid, name, last)]
        cb = block_calib.get(bid)
        e_f = ws1.cell(row=last, column=5).value
        g_f = ws1.cell(row=last, column=7).value
        if cb and cb['ok'] and isinstance(e_f, str) and e_f.startswith('='):
            out['calib_checked'] += 2
            # 脚本写入公式用的是 4 位小数显示系数，审计按同样的显示值还原
            sl18 = float(excel_display(cb['slope18']))
            it18 = float(inter_str(cb['inter18']))
            slD = float(excel_display(cb['slopeD']))
            itD = float(inter_str(cb['interD']))
            e_expected = st['D'] * sl18 + it18
            g_expected = st['F'] * slD + itD
            s2b = ws2.cell(row=idx + 2, column=2).value
            s2c = ws2.cell(row=idx + 2, column=3).value
            if s2b is None or abs(s2b - e_expected) > 1e-6:
                out['calib_mismatch'].append((name, last, 'E', e_expected, s2b))
            if s2c is None or abs(s2c - g_expected) > 1e-6:
                out['calib_mismatch'].append((name, last, 'G', g_expected, s2c))
            pc = parse_calib(e_f)
            if pc:
                sl, it = pc
                if abs(sl - sl18) > 5e-5 or abs(it - it18) > 5e-5:
                    out['calib_mismatch'].append((name, last, 'Eformula',
                                                  (sl18, it18), (sl, it)))
            pc2 = parse_calib(g_f)
            if pc2:
                sl, it = pc2
                if abs(sl - slD) > 5e-5 or abs(it - itD) > 5e-5:
                    out['calib_mismatch'].append((name, last, 'Gformula',
                                                  (slD, itD), (sl, it)))

    # 3) 标黄审计
    for idx, (bid, is_std, name, rows) in enumerate(group_blocks):
        last = rows[-1]
        st = stats_info.get((bid, name, last))
        if st is None:
            continue
        out['yellow_checked'] += 2
        cell_h = ws2.cell(row=idx + 2, column=4)
        cell_i = ws2.cell(row=idx + 2, column=5)
        if is_yellow(cell_h) != st['flag_h']:
            out['yellow_mismatch'].append((name, last, 'D', st['flag_h'], is_yellow(cell_h)))
        if is_yellow(cell_i) != st['flag_i']:
            out['yellow_mismatch'].append((name, last, 'E', st['flag_i'], is_yellow(cell_i)))
        if not is_std:
            cb = block_calib.get(bid)
            expected_a = (not cb or not cb['ok'] or cb['std_flagged']
                          or st['flag_h'] or st['flag_i'])
            out['yellow_checked'] += 1
            cell_a = ws2.cell(row=idx + 2, column=1)
            if is_yellow(cell_a) != expected_a:
                out['yellow_mismatch'].append((name, last, 'A', expected_a, is_yellow(cell_a)))
    return out


def main():
    files = sorted(f for f in glob.glob(os.path.join(RES_DIR, '*.xlsx'))
                   if '旧版' not in os.path.basename(f))
    if not files:
        print('no xlsx')
        return
    total = {'stats': 0, 'stat_mis': 0, 'calib': 0, 'calib_mis': 0,
             'yellow': 0, 'yellow_mis': 0}
    per_file = []
    for f in files:
        try:
            r = audit_file(f)
        except Exception as e:
            print('ERR', f, e)
            continue
        per_file.append(r)
        total['stats'] += r['stats_checked']
        total['stat_mis'] += len(r['stat_mismatch'])
        total['calib'] += r['calib_checked']
        total['calib_mis'] += len(r['calib_mismatch'])
        total['yellow'] += r['yellow_checked']
        total['yellow_mis'] += len(r['yellow_mismatch'])
        print(f"{os.path.basename(f)}: 统计{len(r['stat_mismatch'])}/"
              f"{r['stats_checked']} 校准{len(r['calib_mismatch'])}/"
              f"{r['calib_checked']} 标黄{len(r['yellow_mismatch'])}/{r['yellow_checked']}")
    print('==== 合计 ====')
    for k in ('stats', 'calib', 'yellow'):
        mis = {'stats': 'stat_mis', 'calib': 'calib_mis', 'yellow': 'yellow_mis'}[k]
        print(f"{k}: 检查 {total[k]}，错误 {total[mis]}，"
              f"正确率 {100 * (1 - total[mis] / total[k] if total[k] else 0):.4f}%")
    import json
    with open(OUT_JSON, 'w', encoding='utf-8') as fp:
        json.dump({'total': total, 'per_file': per_file}, fp,
                  ensure_ascii=False, indent=2, default=str)


if __name__ == '__main__':
    main()

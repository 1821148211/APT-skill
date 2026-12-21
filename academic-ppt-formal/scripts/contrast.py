"""从 UTF-8 原表复算两端变化、权重和可能改判的条件。只核已声明的比较。"""
import argparse
from copy import deepcopy
import csv
from decimal import Decimal
from fractions import Fraction
from hashlib import sha256
from io import StringIO
import json
import operator
from pathlib import Path
import re


SIDES = ('baseline', 'final')
OPS = {'>': operator.gt, '>=': operator.ge, '<': operator.lt, '<=': operator.le}
OPTIONS = {'file', 'where', 'by', *SIDES, 'value', 'unit', 'counts', 'weight',
           'weights', 'frequency', 'places', 'threshold', 'nested', 'bounds',
           'group_threshold', 'mix'}


def require(ok, message):
    if not ok:
        raise ValueError(message)


def name(s):
    return isinstance(s, str) and s and s.strip() == s


def labels(obj):
    return isinstance(obj, dict) and all(name(k) and name(v) for k, v in obj.items())


def number(s, where):
    """Never accept binary floats or round before a decision."""
    require(type(s) in (str, int), f'{where} 请用整数或十进制字符串')
    token = str(s).strip().replace('−', '-')
    require(len(token) <= 128 and re.fullmatch(
        r'[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]{1,3})?', token),
        f'{where} 需有限十进制数，读到 {s!r}')
    return Fraction(Decimal(token))


def count(s, where):
    require(re.fullmatch(r'[0-9]+', s) and len(s) <= 128, f'{where} 需非负整数')
    return int(s)


def rounded(x, places):
    # Round the rational directly, including negative half ties.
    power = 10 ** places
    q, r = divmod(abs(x.numerator) * power, x.denominator)
    q += 2 * r >= x.denominator
    sign = '-' if q and x < 0 else ''
    return sign + str(q // power) + (f'.{q % power:0{places}d}' if places else '')


def parse_spec(spec):
    require(isinstance(spec, dict) and all(map(name, spec)), '方案应为 JSON 对象')
    require(not set(spec) - OPTIONS, f'未知字段 {sorted(set(spec) - OPTIONS)}')
    require(name(spec.get('file')), '请指定原表 file')
    by = spec.get('by', [])
    require(isinstance(by, list) and all(map(name, by)) and len(set(by)) == len(by),
            'by 请写不重复的条件列名数组')
    where, a, b = (spec.get(k, {}) for k in ('where', *SIDES))
    require(all(map(labels, (where, a, b))), '筛选条件需用列名和原文字符串')
    require((set(a) == set(b) and a != b) or not (a or b),
            'baseline 与 final 须用同一组列区分两端。同一行的两列请省略这两项')
    require(not (set(by) & set(where) or set(a) & (set(where) | set(by))),
            'where、by 和两端筛选的列不得重叠')
    require(type(spec.get('places', 2)) is int and 0 <= spec.get('places', 2) <= 12,
            'places 需为 0 到 12 的整数')
    for option in ('nested', 'group_threshold', 'mix'):
        require(type(spec.get(option, False)) is bool, f'{option} 请写 true 或 false')
    require('group_threshold' not in spec or 'threshold' in spec, 'group_threshold 需同时给出 threshold')
    require(('counts' in spec) != ('value' in spec), '请在 counts 和 value 中选一项')
    if 'counts' in spec:
        cols = spec['counts']
        require(a and isinstance(cols, list) and len(cols) == 2 and all(map(name, cols))
                and cols[0] != cols[1], 'counts 需分行筛选及 [分子列,有效分母列]')
        require('unit' not in spec and 'frequency' not in spec, '计数占比已按百分数和有效分母计算')
    else:
        value = spec['value']
        cols = [value] if a else value
        require(isinstance(cols, list) and len(cols) == (1 if a else 2)
                and all(map(name, cols)) and len(cols) == len(set(cols)),
                '分行比较用 value 列名。同一行请用 [基准列,终值列]')
        require(name(spec.get('unit')), 'value 须指明 unit。无量纲纯数用 "1"')
        require('nested' not in spec, 'nested 仅限二元计数')
    require(not ('weight' in spec and 'weights' in spec), 'weight 与 weights 只能选一项')
    extra = [spec[k] for k in ('weight', 'frequency') if k in spec]
    require(all(map(name, extra)), 'weight 和 frequency 用原表列名')
    require(not set(cols + extra) & (set(where) | set(a) | set(by)),
            '不可用读数、计数或权重列筛行或分组')
    require(not set(cols) & set(extra) and len(extra) == len(set(extra)),
            '条件权重、频数和待核读数请分别指定')
    return by, where, (a, b), cols, extra


def index_rows(path, spec):
    by, where, selectors, cols, extra = parse_spec(spec)
    suffix = path.suffix.lower()
    require(suffix in ('.csv', '.tsv'), '原表只接受 UTF-8 CSV 或 TSV')
    raw = path.read_bytes()
    reader = csv.reader(StringIO(raw.decode('utf-8-sig'), newline=''),
                        delimiter=',' if suffix == '.csv' else '\t', strict=True)
    header = [s.strip() for s in next(reader, [])]
    require(header and all(header) and len(set(header)) == len(header), '表头不能为空或重复')
    needed = set(by + cols + extra) | set(where) | set(selectors[0])
    require(not needed - set(header), f'缺少原表列 {sorted(needed - set(header))}')
    groups = {}
    total = selected = 0
    while True:
        start = reader.line_num + 1
        row = next(reader, None)
        if row is None:
            break
        if not row:
            continue
        total += 1
        require(len(row) == len(header), f'原表第 {start} 行列数与表头不符')
        data = dict(zip(header, row))
        matches = [i for i, terms in enumerate(selectors)
                   if all(data[k].strip() == v for k, v in (where | terms).items())]
        if not matches:
            continue
        selected += 1
        key = tuple(data[k].strip() for k in by)
        require(all(key), f'原表第 {start} 行分组键为空')
        pair = groups.setdefault(key, [None, None])
        for i in matches:
            if pair[i] is not None:
                raise ValueError(f'{key} {SIDES[i]} 命中多行 {pair[i]["lines"][0]} 和 {start}，请补条件')
            pair[i] = dict(lines=[start, reader.line_num],
                           raw={k: data[k] for k in header if k in needed})
    require(groups, '原表无匹配记录，请核对筛选条件')
    meta = dict(file=spec['file'], sha256=sha256(raw).hexdigest(), columns=header,
                data_rows=total, selected_rows=selected)
    return groups, meta


def target_weights(spec, groups):
    """A target roster can expose strata missing from both arms."""
    if 'weights' not in spec:
        return {}
    rows = spec['weights']
    by = spec.get('by', [])
    require(by and isinstance(rows, list) and rows, 'weights 需 by 和非空条件权重表')
    weights = {}
    for row in rows:
        require(isinstance(row, dict) and set(row) == {'key', 'weight'}
                and labels(row['key']) and set(row['key']) == set(by),
                'weights 每项需 key（与 by 完全对应）和 weight')
        key = tuple(row['key'][k] for k in by)
        require(key not in weights, f'{key} 目标条件重复')
        weights[key] = number(row['weight'], f'{key} 权重')
        require(weights[key] > 0, f'{key} 权重须为正')
        groups.setdefault(key, [None, None])
    require(groups.keys() <= weights.keys(), '目标权重未覆盖原表所选条件')
    return weights


def read_end(spec, i, item):
    """A known denominator is useful even when the number of successes is unknown."""
    if item is None:
        return None, None
    raw = item['raw']
    line = f'原表第 {item["lines"][0]} 行'
    if 'counts' in spec:
        a, b = spec['counts']
        x, n = raw[a].strip(), raw[b].strip()
        if not x and not n:
            return None, None
        n = count(n, line + b)
        require(n > 0, line + ' 需分母为正')
        if not x:
            return None, n
        x = count(x, line + a)
        require(x <= n, line + ' 分子不能超过分母')
        return Fraction(100 * x, n), n
    col = spec['value'] if isinstance(spec['value'], str) else spec['value'][i]
    s = raw[col].strip()
    n = None
    if 'frequency' in spec:
        frequency = raw[spec['frequency']].strip()
        if s or frequency:
            n = count(frequency, line + spec['frequency'])
            require(n > 0, line + ' 频数须为正')
    if not s:
        return None, n
    unit = spec['unit']
    if unit == '%':
        require(s.endswith('%'), line + col + ' 应带 %。纯数占比请指定 fraction 或 percent')
        s = s[:-1]
    x = number(s, line + col) * (100 if unit == 'fraction' else 1)
    return x, n


class Comparison:
    """All percentages are expressed on the 0–100 scale before differencing."""

    def __init__(self, spec):
        self.places = spec.get('places', 2)
        rate = 'counts' in spec or spec.get('unit') in ('%', 'percent', 'fraction')
        unit = '%' if rate else spec['unit']
        self.change = 'pp' if rate else 'delta'
        self.units = dict(baseline=unit, final=unit, relative='%')
        self.units[self.change] = '百分点' if rate else unit
        self.bounds = (0, 100) if rate else None
        if 'bounds' in spec:
            values = spec['bounds']
            require(not rate and isinstance(values, list) and len(values) == 2,
                    'bounds 仅限纯数，用 [物理下界,物理上界]。占比已限定在 0 至 100%')
            lo, hi = (number(v, 'bounds') for v in values)
            require(lo < hi, 'bounds 下界应小于上界')
            self.bounds = lo, hi
        self.metric = None
        self.group_threshold = spec.get('group_threshold', False)
        if 'threshold' in spec:
            t = spec['threshold']
            require(isinstance(t, list) and len(t) == 3 and name(t[0]) and name(t[1])
                    and t[0] in ('level', self.change, 'relative') and t[1] in OPS,
                    f'threshold 用 [level、{self.change} 或 relative, 比较符, 门槛]')
            self.metric, op, limit = t
            self.test = OPS[op]
            if self.metric == 'relative' or (rate and self.metric == 'level'):
                require(isinstance(limit, str) and limit.endswith('%'), '百分比门槛需带 %')
                limit = limit[:-1]
            self.limit = number(limit, 'threshold')
            if self.metric == 'level' and self.bounds:
                require(self.bounds[0] <= self.limit <= self.bounds[1], '水平门槛超出取值范围')

    def record(self, **values):
        result = {k: rounded(v, self.places) if v is not None else None for k, v in values.items()}
        result['exact'] = {k: str(v) if v is not None else None for k, v in values.items()}
        return result

    def compare(self, a, b, *, group=False):
        values = dict(baseline=a, final=b)
        paired = a is not None and b is not None
        if paired:
            values[self.change] = b - a
            values['relative'] = 100 * (b - a) / a if a > 0 else None
        result = self.record(**values)
        if paired:
            result['direction'] = 'higher' if b > a else 'lower' if b < a else 'equal'
            if a <= 0:
                result['relative_unavailable'] = '基准非正，未报相对变化'
        if self.metric is not None and (not group or self.group_threshold):
            targets = SIDES if self.metric == 'level' else (self.metric,)
            tests = result['meets'] = {k: self.test(values[k], self.limit)
                                       if values.get(k) is not None else None for k in targets}
            if self.metric == 'level' and paired:
                result['threshold_flip'] = tests['baseline'] != tests['final']
        return result

    def extremes(self, ranges, *, group=False):
        # The two corners bound changes. Never equate missing values to observations.
        (amin, amax), (bmin, bmax) = ranges
        low = self.compare(amax, bmin, group=group)
        high = self.compare(amin, bmax, group=group)
        result = dict(min_change=low, max_change=high,
                      direction_can_change=low['direction'] != high['direction'])
        if 'meets' in low:
            if self.metric == 'relative' and (amin <= 0 or bmin < 0):
                result['decision_can_change'] = None
            else:
                result['decision_can_change'] = decision_changes(low, high)
        return result


def decision_changes(a, b):
    return [k for k, v in a.get('meets', {}).items() if v is not None
            and b['meets'][k] is not None and v != b['meets'][k]]


def availability_changes(a, b):
    return [k for k, v in a.get('meets', {}).items() if (v is None) != (b['meets'][k] is None)]


def weighted_bounds(calc, intervals, weights):
    ranges = []
    for i in range(2):
        total = sum(weights[k][i] for k in intervals)
        ranges.append(tuple(sum(intervals[k][i][j] * weights[k][i] for k in intervals) / total
                            for j in range(2)))
    return calc.extremes(ranges)


def common_counts(calc, values, sizes):
    """Conditional on a documented subset. No assumption of matched individual outcomes."""
    n = min(sizes)
    intervals, counts = [], []
    for rate, size in zip(values, sizes):
        successes = rate * size / 100
        lo = max(0, successes - (size - n))
        hi = min(n, successes)
        counts.append([int(lo), int(hi)])
        intervals.append((Fraction(100 * lo, n), Fraction(100 * hi, n)))
    return dict(common_n=n, successes=dict(zip(SIDES, counts)), **calc.extremes(intervals, group=True))


def aggregate(calc, values, weights, keys):
    """Normalize each endpoint separately, then subtract and divide once."""
    total = [sum(weights[k][i] for k in keys) for i in range(2)]
    sums = [sum(values[k][i] * weights[k][i] for k in keys) for i in range(2)]
    result = calc.compare(*(sums[i] / total[i] for i in range(2)))
    result['weight_sums'] = [str(v) for v in total]
    result['different_mix'] = any(weights[k][0] * total[1] != weights[k][1] * total[0] for k in keys)
    direction = sums[1] * total[0] - sums[0] * total[1]
    result['opposite_keys'] = [list(k) for k in keys if (values[k][1] - values[k][0]) * direction < 0]
    if len(keys) > 1:
        changes = result['leave_one_out'] = []
        for key in keys:
            other = calc.compare(*((sums[i] - values[key][i] * weights[key][i]) /
                                   (total[i] - weights[key][i]) for i in range(2)))
            altered = decision_changes(result, other)
            availability = availability_changes(result, other)
            if altered or availability or result['direction'] != other['direction']:
                changes.append(dict(omitted=list(key), decision_changes=altered,
                                    availability_changes=availability, result=other))
    return result


def mixture(calc, values, keys):
    """Solve for the first stratum's common share. No extrapolation beyond [0, 1]."""
    require(len(keys) == 2, 'mix 仅适用于两个指定条件')
    first, second = keys
    result = dict(first=list(first), second=list(second), boundaries={})
    if any(None in values[k] for k in keys):
        return dict(result, unavailable='存在缺测，不推算权重分界')
    a, b = zip(*(values[k] for k in keys))
    delta = [y - x for x, y in zip(a, b)]
    margins = {'direction': delta}
    if calc.metric == 'level':
        for side, v in zip(SIDES, (a, b)):
            margins[side] = [x - calc.limit for x in v]
    elif calc.metric == 'relative':
        if min(a) <= 0:
            result['relative_unavailable'] = '有非正基准，未解相对变化门槛'
        else:
            margins['relative'] = [100 * d - calc.limit * x for x, d in zip(a, delta)]
    elif calc.metric:
        margins[calc.change] = [x - calc.limit for x in delta]
    for label, (x, y) in margins.items():
        if x == y or x * y > 0:
            continue
        share = y / (y - x)
        bound = result['boundaries'][label] = calc.record(first_share_pct=100 * share)
        bound['above_share'] = ('greater' if x > y else 'less') if share < 1 else None
        bound['below_share'] = ('less' if x > y else 'greater') if share > 0 else None
        if label != 'direction':
            bound['meets_at_boundary'] = calc.test(0, 0)
    return result


def audit(spec, *, base_dir='.'):
    """Audit one comparison. Relative source paths use base_dir. No input is modified."""
    require(isinstance(spec, dict) and name(spec.get('file')), '请指定原表 file')
    path = Path(base_dir) / spec['file']
    try:
        groups, meta = index_rows(path, spec)
    except (csv.Error, UnicodeError) as exc:
        raise ValueError(f'{path.name} 请核对 UTF-8 编码和分隔符。{exc}') from exc
    calc = Comparison(spec)
    targets = target_weights(spec, groups)
    entries, matched, missing = [], [], []
    values, frequencies, subsets = {}, {}, {}
    schemes = {'equal': {k: (1, 1) for k in groups}}
    if targets or 'weight' in spec:
        schemes['weighted'] = {}
    if 'counts' in spec or 'frequency' in spec:
        schemes['pooled'] = frequencies
    for key, rows in groups.items():
        pair, sizes = zip(*(read_end(spec, i, item) for i, item in enumerate(rows)))
        if calc.bounds:
            require(all(x is None or calc.bounds[0] <= x <= calc.bounds[1] for x in pair),
                    f'{key} 原值超出声明范围 {calc.bounds}，请核口径')
        values[key], frequencies[key] = pair, sizes
        item = dict(key=dict(zip(spec.get('by', []), key)), inputs=dict(zip(SIDES, rows)),
                    result=calc.compare(*pair, group=True))
        if 'pooled' in schemes:
            item['frequencies'] = dict(zip(SIDES, sizes))
        entries.append(item)
        if 'weighted' in schemes:
            if targets:
                w = targets[key]
            else:
                ws = {number(r['raw'][spec['weight']], f'{key} 权重') for r in rows if r}
                require(len(ws) == 1 and min(ws) > 0, f'{key} 条件权重须为正且两侧一致')
                w = ws.pop()
            schemes['weighted'][key] = (w, w)
            item['weight'] = str(w)
        if None in pair:
            missing.append(dict(key=list(key), reasons={
                side: 'no_row' if rows[i] is None else 'blank'
                for i, side in enumerate(SIDES) if pair[i] is None}))
        else:
            matched.append(key)
            if spec.get('nested'):
                subset = common_counts(calc, pair, sizes)
                subsets[key] = [tuple(Fraction(100 * x, subset['common_n']) for x in interval)
                                for interval in subset['successes'].values()]
                if sizes[0] != sizes[1]:
                    item['subset_bounds'] = subset
    report = dict(status='PARTIAL' if missing else 'COMPLETE', source=meta, plan=deepcopy(spec),
                  units=calc.units, places=calc.places, rounding='HALF_UP', pairs=entries,
                  paired_count=len(matched), missing=missing, aggregates={})
    report['formulas'] = {calc.change: 'final - baseline', 'relative': '100 * (final - baseline) / baseline'}
    if spec.get('mix'):
        report['mix'] = mixture(calc, values, list(groups))
    if not matched:
        report['status'] = 'NO_PAIRS'
    for label, weights in schemes.items():
        if matched:
            result = aggregate(calc, values, weights, matched)
            report['aggregates'][label] = result
            if label != 'equal':
                equal = report['aggregates']['equal']
                result['vs_equal'] = dict(direction_changed=equal['direction'] != result['direction'],
                                          decision_changes=decision_changes(equal, result),
                                          availability_changes=availability_changes(equal, result))
            if subsets:
                common = {k: (min(frequencies[k]),) * 2 for k in matched} if label == 'pooled' else weights
                result['subset_bounds'] = weighted_bounds(calc, subsets, common)
        if not missing:
            continue
        # Keep all observed endpoints distinct from a comparison on common support.
        observed = {}
        for i, side in enumerate(SIDES):
            keys = [k for k in groups if values[k][i] is not None]
            total = sum(weights[k][i] for k in keys)
            value = sum(values[k][i] * weights[k][i] for k in keys) / total if keys else None
            observed[side] = dict(keys=len(keys), weight_sum=str(total), **calc.record(value=value))
        report.setdefault('observed_separately', {})[label] = observed
        if calc.bounds and all(None not in w for w in weights.values()):
            limits = tuple(map(Fraction, calc.bounds))
            intervals = {k: [limits if x is None else (x, x) for x in pair] for k, pair in values.items()}
            report.setdefault('missing_bounds', {})[label] = weighted_bounds(calc, intervals, weights)
    return report


def unique_object(pairs):
    obj = {}
    for k, v in pairs:
        require(k not in obj, f'JSON 字段重复 {k}')
        obj[k] = v
    return obj


def ratio_check(denominator,pairs,*,factor='1',counts=False):
    """Cross-check positive reported ratios with one *assumed* denominator.
    Treat printed values as nearest-rounded at their printed precision. Boundaries
    are closed for screening only. Never infer an actual denominator or uncertainty.
    """
    def positive(token,where):
        value=number(token,where)
        require(value>0,where+' 应大于零。零值或减量请另按定义核算。')
        return value
    def half(token):
        precision=Decimal(str(token)).as_tuple().exponent
        return Fraction(10)**precision/2
    def show(x):
        from decimal import localcontext
        with localcontext() as c:
            c.prec=12
            return str(Decimal(x.numerator)/Decimal(x.denominator))
    def interval(lo,hi):
        return [show(lo),show(hi)] if lo<=hi else None
    assumed=positive(denominator,'假设分母')
    k=positive(factor,'换算因子')
    require(pairs and isinstance(counts,bool),'至少提供一组原报值')
    results={}
    lo=hi=None
    for label,total,reported in pairs:
        require(name(label) and label not in results,'每组用不同的对象或条件名，不能留空')
        x=positive(total,label+' 分子')
        r=positive(reported,label+' 原报比值')
        if counts:require(x.denominator==1,label+' 计数须为整数')
        dx=0 if counts else half(total)
        dr=half(reported)
        a=k*(x-dx)/(r+dr)
        b=k*(x+dx)/(r-dr)
        lo=max(lo,a) if lo is not None else a
        hi=min(hi,b) if hi is not None else b
        results[label]=dict(numerator=total,reported=reported,recomputed=show(k*x/assumed),
            implied=show(k*x/r),denominator_range=interval(a,b),compatible=a<=assumed<=b)
    fits=all(item['compatible'] for item in results.values())
    return dict(status='COMPATIBLE' if fits else 'CHECK_ASSUMPTION',assumed=denominator,
        factor=factor,exact_counts=counts,rows=results,common_range=interval(lo,hi),
        scope='比值 = 换算因子 × 分子 ÷ 假设分母。分母按给定值，计数模式的分子按精确整数。其余输入按所给末位四舍五入，含端点保守筛查。范围不是误差区间。'
              '判定用分数精算，输出最多 12 位有效数。无交集时需核对逐组分母、单位、算法及舍入过程。不能据此断言原文有错。')


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('plan', nargs='?', type=Path, help='UTF-8 JSON，原表路径相对此方案')
    parser.add_argument('--denominator',help='另查正比值时假设的共同分母，与方案文件二选一')
    parser.add_argument('--pair',action='append',nargs=3,metavar=('名称','分子','原报比值'),help='可重复，保留原始小数位')
    parser.add_argument('--factor',help='单位换算乘数，默认为 1')
    parser.add_argument('--counts',action='store_true',help='分子为精确计数，须为正整数')
    parser.add_argument('-o', '--output', type=Path, help='新建 JSON 结果文件，默认标准输出')
    args = parser.parse_args(argv)
    try:
        if args.plan is not None:
            require(not (args.pair or args.denominator is not None or args.counts or args.factor is not None),
                    '原表方案与单独核对比值请分开运行')
            spec = json.loads(args.plan.read_text(encoding='utf-8-sig'), object_pairs_hook=unique_object)
            report = audit(spec, base_dir=args.plan.parent)
        else:
            require(args.denominator is not None and args.pair,'给出原表方案，或 --denominator 分母 --pair 名称 分子 原报比值')
            report=ratio_check(args.denominator,args.pair,factor=args.factor if args.factor is not None else '1',counts=args.counts)
        body = json.dumps(report, ensure_ascii=False, indent=2, allow_nan=False)
        if args.output:
            with args.output.open('x', encoding='utf-8') as out:
                out.write(body + '\n')
            if args.plan is not None:
                print(f'{report["status"]} 共同条件 {report["paired_count"]}，缺测条件 {len(report["missing"])}。{args.output}')
            else:
                print(report['status'],args.output,'假设不合时，先查不同组的实际分母。')
        else:
            print(body)
    except (OSError, ValueError) as error:
        parser.error(str(error))
    return 0 if report['status'] in ('COMPLETE','COMPATIBLE') else 3


if __name__ == '__main__':
    raise SystemExit(main())

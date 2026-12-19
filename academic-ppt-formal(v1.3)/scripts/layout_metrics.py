"""Plan a span with minimum sizes, or diagnose measured divider clearances. Read-only."""
import argparse
import json
import math
from pathlib import Path


def positive(value, name, allow_zero=False):
    if (type(value) not in (float, int) or not math.isfinite(value)
            or value < 0 or (value == 0 and not allow_zero)):
        raise ValueError(f"Invalid {name}: {value!r}")
    return value


def split(span, gap, weights, minimum=None, origin=0):
    """Reserve the gutter, then redistribute proportionally around binding minima."""
    positive(span, "span")
    positive(gap, "gap", True)
    positive(origin, "origin", True)
    count = len(weights)
    if not count or (minimum is not None and len(minimum) != count):
        raise ValueError("Give one weight and, if used, one minimum per region.")
    for w in weights:
        positive(w, "weight")
    floors = [0] * count if minimum is None else minimum
    for m in floors:
        positive(m, "minimum", True)
    net = span - gap * (count - 1)
    required = sum(floors) + gap * (count - 1)
    if net <= 0 or net < sum(floors):
        return dict(status="reflow", required_pt=required, shortage_pt=max(0, required - span),
                    reason="No positive content span or minima cannot fit. Change the layout.")
    active = list(range(count))
    sizes = [0.] * count
    remaining = net
    while active:
        total = sum(weights[i] for i in active)
        bound = [i for i in active if remaining * weights[i] / total < floors[i]]
        if not bound:
            for i in active:
                sizes[i] = remaining * weights[i] / total
            break
        for i in bound:
            sizes[i] = floors[i]
            remaining -= floors[i]
            active.remove(i)
    if min(sizes) <= 0:
        return dict(status="reflow", reason="Minimum sizes leave a zero-width region.")
    x = origin
    slots = []
    for size in sizes:
        slots.append(dict(start_pt=round(x, 4), size_pt=round(size, 4), end_pt=round(x + size, 4),
                          share_percent=round(100 * size / net, 3)))
        x += size + gap
    return dict(status="trial", net_pt=net, gap_pt=gap, slots=slots)


def spacing(data, body, warn_ratio):
    """Estimate the signed line movement along the measurement axis, never edit the file."""
    limit = positive(body, "body") * positive(warn_ratio, "warn_ratio", True)
    rows = data["measurements"]
    if not isinstance(rows, list) or not rows:
        raise ValueError("Missing measurements.")
    results = []
    seen = set()
    for row in rows:
        key = row["slide"], row["shape_id"]
        if key in seen or any(type(i) != int or i < 1 for i in key):
            raise ValueError("Expected unique positive slide and shape IDs.")
        seen.add(key)
        step = positive(row["step_pt"], "step")
        prev, near, far, nxt = (positive(row[k], k, True) for k in
                               ("previous_end_pt", "line_near_pt", "line_far_pt", "next_start_pt"))
        if near >= far or prev >= nxt or step > .5:
            raise ValueError("Check edge order and use a reading step of at most 0.5 pt.")
        before, after = near - prev, nxt - far
        half = (before + after) / 2
        shift = (after - before) / 2
        flags = []
        if min(before, after) <= 0:
            flags.append("touch_or_overlap")
        if abs(shift) > step + 1e-8:
            flags.append("off_center")
        if min(before, after) < limit:
            flags.append("tight")
        if half < limit or half <= 0:
            flags.append("review_group_spacing")
        results.append(dict(slide=key[0], shape_id=key[1], gaps_pt=[round(before, 4), round(after, 4)],
                            centered_gap_pt=round(half, 4),
                            center_shift_pt=round(shift, 4) if half > 0 else None,
                            extra_span_for_target_pt=round(max(0, 2*(limit-half)), 4),
                            flags=flags))
    return dict(scope="Advisory only. Verify source hashes, rendered boundaries and edit scope.",
                pptx_sha256=data.get("pptx_sha256"), pdf_sha256=data.get("pdf_sha256"),
                review_below_pt=limit, rows=results)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="action", required=True)
    plan = sub.add_parser("split", help="All lengths in pt. Span excludes outer margins.")
    plan.add_argument("--span", required=True, type=float)
    plan.add_argument("--origin", type=float, default=0)
    plan.add_argument("--gap", type=float, required=True)
    plan.add_argument("--weights", type=float, nargs="+", required=True)
    plan.add_argument("--minimum", type=float, nargs="+")
    check = sub.add_parser("spacing", help="Read measure_pdf_edges.py output. Review hints only.")
    check.add_argument("measurements", type=Path)
    check.add_argument("--body", type=float, required=True)
    check.add_argument("--warn-ratio", type=float, default=.4)
    a = parser.parse_args()
    try:
        if a.action == "split":
            answer = split(a.span, a.gap, a.weights, a.minimum, a.origin)
        else:
            answer = spacing(json.loads(a.measurements.read_text("utf-8-sig")), a.body, a.warn_ratio)
        print(json.dumps(answer, indent=2, allow_nan=False))
    except (ValueError, KeyError, OSError, TypeError, OverflowError) as error:
        parser.error(str(error))


if __name__ == "__main__":
    main()

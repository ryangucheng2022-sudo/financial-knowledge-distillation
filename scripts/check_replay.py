"""Compare independently computed CSV with an audited CSV. Never calculates the model."""
import argparse
import csv
import json
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path


def load(path, keys, measures):
    rows = {}
    with path.open(encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f, strict=True)
        cols = reader.fieldnames or []
        if len(cols) != len(set(cols)) or not set(keys + measures) <= set(cols):
            raise ValueError('duplicate or missing columns')
        for row in reader:
            if None in row or None in row.values():
                raise ValueError(f'malformed row at line {reader.line_num}')
            key = tuple(row[k] for k in keys)
            if any(not k.strip() for k in key) or key in rows:
                raise ValueError(f'empty or duplicate key at line {reader.line_num}')
            values = tuple(Decimal(row[m]) for m in measures)
            if not all(v.is_finite() for v in values):
                raise ValueError(f'non-finite measure at line {reader.line_num}')
            rows[key] = values
    if not rows:
        raise ValueError('no data rows')
    return rows


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('audited', type=Path)
    p.add_argument('recomputed', type=Path)
    p.add_argument('--key', action='append', required=True, help='repeat for composite key; include periods/version as applicable')
    p.add_argument('--measure', action='append', required=True)
    args = p.parse_args()
    try:
        cols = args.key + args.measure
        if len(cols) != len(set(cols)) or args.audited.samefile(args.recomputed):
            raise ValueError('repeated column or same input file')
        left, right = [load(x, args.key, args.measure) for x in (args.audited, args.recomputed)]
        issues = []
        for k in sorted(left.keys() | right.keys()):
            if k not in left or k not in right:
                issues.append({'key': k, 'issue': 'unexpected' if k not in left else 'missing'})
            else:
                for m,a,b in zip(args.measure,left[k],right[k]):
                    if a != b:
                        issues.append({'key': k,'measure': m,'audited': str(a),'recomputed': str(b)})
        print(json.dumps({'status': 'DIFFERENCES' if issues else 'MATCH_ONLY', 'audited_rows':len(left),'recomputed_rows':len(right),'issues':issues},ensure_ascii=False))
        return int(bool(issues))
    except (OSError, ValueError, InvalidOperation, csv.Error) as e:
        print(f'BLOCK: {e}',file=sys.stderr)
        return 2

if __name__ == '__main__':
    sys.exit(main())

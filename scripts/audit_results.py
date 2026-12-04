"""Audit adjudicated SDK cases. Does not execute SDKs or inspect image contents."""
import argparse
import json
from collections import Counter, defaultdict
from pathlib import Path
from urllib.parse import urlsplit

FINAL = {'pass', 'conditional', 'partial', 'fail'}
PENDING = {'unverified', 'blocked'}
STATUSES = FINAL | PENDING | {'na'}


def audit(data, root, final=False):
    errors = []
    products = data.get('products', [])
    if (not isinstance(products, list) or len(products) != 2
            or not all(isinstance(p, str) and p for p in products)
            or len(set(products)) != 2):
        return {'ok': False, 'errors': ['products must name exactly two distinct products']}
    versions = data.get('versions', {})
    for product in products:
        if not isinstance(versions.get(product), str) or not versions[product].strip():
            errors.append(f'missing runtime version: {product}')
    cases = data.get('cases')
    if not isinstance(cases, list) or not cases:
        return {'ok': False, 'errors': errors + ['cases must be a nonempty list']}
    root = Path(root).resolve()
    seen, summaries = set(), defaultdict(lambda: {
        'denominator': 0, 'excluded': [],
        'achieved': {p: 0 for p in products},
        'counts': {p: Counter() for p in products},
    })
    for case in cases:
        if not isinstance(case, dict):
            errors.append('case must be an object')
            continue
        case_id, module = case.get('id'), case.get('module')
        if not isinstance(case_id, str) or not case_id or not isinstance(module, str) or not module:
            errors.append('case requires nonempty id and module')
            continue
        label = f'{module}/{case_id}'
        if label in seen:
            errors.append(f'duplicate case: {label}')
        seen.add(label)
        if not isinstance(case.get('baseline'), bool):
            errors.append(f'{label}: baseline must be explicit true/false')
        if not isinstance(case.get('goal'), str) or not case['goal'].strip():
            errors.append(f'{label}: missing observable goal')
        if case.get('baseline') is False and not case.get('exclusionReason'):
            errors.append(f'{label}: excluded case requires exclusionReason')
        targets = case.get('targets', [])
        if (not isinstance(targets, list) or not targets
                or not all(isinstance(t, str) and t for t in targets)
                or len(set(targets)) != len(targets)):
            errors.append(f'{label}: targets must be distinct named checks')
            targets = []
        results = case.get('results', {})
        if not isinstance(results, dict):
            errors.append(f'{label}: results must be an object')
            results = {}
        if set(results) != set(products):
            errors.append(f'{label}: both products must have a result')
        states = []
        for product in products:
            result = results.get(product, {})
            if not isinstance(result, dict):
                result = {}
            status = result.get('status')
            prefix = f'{label}/{product}'
            states.append(status)
            if status not in STATUSES:
                errors.append(f'{prefix}: invalid or missing status')
                continue
            summaries[module]['counts'][product][status] += 1
            if not isinstance(result.get('observation'), str) or not result['observation'].strip():
                errors.append(f'{prefix}: missing concrete observation/reason')
            if status == 'na' and case.get('baseline') is True:
                errors.append(f'{prefix}: missing product capability is not N/A in a common baseline')
            if status in PENDING:
                if final and case.get('baseline') is True:
                    errors.append(f'{prefix}: unfinished baseline case cannot pass final audit')
                continue
            if status == 'na':
                continue
            checks = result.get('checks', {})
            valid_checks = (isinstance(checks, dict) and set(checks) == set(targets)
                            and bool(targets) and all(type(v) is bool for v in checks.values()))
            if not valid_checks:
                errors.append(f'{prefix}: checks must cover all targets with boolean outcomes')
            else:
                outcomes = list(checks.values())
                if status in {'pass', 'conditional'} and not all(outcomes):
                    errors.append(f'{prefix}: full achievement requires every target')
                if status == 'partial' and not (any(outcomes) and not all(outcomes)):
                    errors.append(f'{prefix}: partial requires both achieved and unmet targets')
                if status == 'fail' and all(outcomes):
                    errors.append(f'{prefix}: fail contradicts achieved targets')
            if status in {'partial', 'fail'} and result.get('failureReviewComplete') is not True:
                errors.append(f'{prefix}: unmet targets need harness/API/environment review')
            if status == 'conditional':
                if not result.get('condition') or result.get('conditionVerified') is not True:
                    errors.append(f'{prefix}: condition must be described and actually verified')
            if status == 'pass' and result.get('condition'):
                errors.append(f'{prefix}: use conditional for an added condition')
            if status in {'pass', 'conditional'} and result.get('assertion') == 'noThrow':
                errors.append(f'{prefix}: noThrow is not evidence of task effect')
            evidence = result.get('evidence', [])
            if not isinstance(evidence, list) or not evidence:
                errors.append(f'{prefix}: missing local evidence files')
            else:
                for item in evidence:
                    if not isinstance(item, str) or not item:
                        errors.append(f'{prefix}: evidence path must be a nonempty string')
                        continue
                    path = (root / item).resolve()
                    try:
                        path.relative_to(root)
                    except ValueError:
                        errors.append(f'{prefix}: evidence escapes root: {item}')
                        continue
                    if not path.is_file():
                        errors.append(f'{prefix}: evidence file missing: {item}')
            if case.get('requiresPublicApi') and status in {'pass', 'conditional'}:
                documents = result.get('documents', [])
                if (not isinstance(documents, list) or not documents
                        or not all(isinstance(url, str) and urlsplit(url).scheme in {'http', 'https'}
                                   and urlsplit(url).netloc for url in documents)):
                    errors.append(f'{prefix}: public API achievement needs document URLs')
        summary = summaries[module]
        if case.get('baseline') is True and all(s in FINAL for s in states):
            summary['denominator'] += 1
            for product, status in zip(products, states):
                if status in {'pass', 'conditional'}:
                    summary['achieved'][product] += 1
        else:
            summary['excluded'].append(case_id)
    return {'ok': not errors, 'errors': errors, 'modules': dict(summaries),
            'limits': 'Checks declared results and files; does not verify image semantics, document content or SDK behavior.'}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', type=Path)
    parser.add_argument('--root', type=Path, required=True, help='Root containing evidence files')
    parser.add_argument('--final', action='store_true', help='Reject unfinished baseline cases')
    args = parser.parse_args()
    result = audit(json.loads(args.input.read_text(encoding='utf-8-sig')), args.root, args.final)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    raise SystemExit(0 if result['ok'] else 1)


if __name__ == '__main__':
    main()

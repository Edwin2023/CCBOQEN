#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Q&A Classification & Summary Generator / 

Converts bilingual Q&A markdown files into classified bilingual summaries
with cost impact labels. Outputs both .md and .xlsx.

Usage:
    # Two responding parties (default)
    python qa_classify.py file1.md file2.md -o output_dir --project "Project Name"

    # Single responding party
    python qa_classify.py file1.md -o output_dir --project "Project Name"

Input format per file:
    | Item | Query Ref | Question (EN) | Answer (EN) | Question (CN) | Answer (CN) |
"""
import re, sys, os, json
from collections import Counter

# ============================================================
# Classification Configuration — adjust per project as needed
# ============================================================

CATEGORIES = {
    '/': 'Commercial & Contractual',
    '/': 'Technical & Design',
    '/': 'Scope & Interface',
    '/': 'Construction Planning & Site Conditions',
    '/': 'Tender Documents & Procedures',
}
CAT_ORDER = list(CATEGORIES.keys())

# Keywords: Chinese + English mixed, lowercased during matching
CONTRACT_KW = [
    '', 'governing law', '', 'arbitration', '', 'force majeure',
    '', 'termination', '', 'insurance', '', 'performance security',
    '', 'retention', '', 'delay damage', '', 'time for completion',
    '', 'DNP', '', 'claim', '', 'cost adjustment', '',
    'advance payment', '', 'financial arrangement', '', 'anti-corruption',
    '', 'export control', '', 'supplier code', '', 'safety procedure',
    '', 'taking over', 'sub-clause', 'particular condition', '',
    'contract condition', '', '', 'extension of time', 'eot',
    '', 'milestone payment', '', 'payment schedule', 'lump sum',
    '', 'concession agreement', '', 'accepted contract amount',
]

SCOPE_KW = [
    '', 'scope', '', 'interface', '', 'boundary', '',
    'not in the scope', 'not in scope', 'out of scope', '', '',
    'excluded', 'exclude', 'by others', '', '', 'other contractor',
    '', 'different package', '', '', '',
    'building contractor', '',
]
SCOPE_RE = [
    r'.*', r'', r'.*', r'', r'.*',
    r'other.*contract.*scope', r'scope.*contract', r'not.*in.*scope',
]

TECH_KW = [
    '', 'design', '', 'technical', '', 'spec', '', 'drawing',
    '', 'structural', '', 'geotechnical', '', 'seismic', '', 'load',
    '', 'material', '', 'pile', '', 'concrete', '', 'steel',
    '', 'calculation', '', 'analysis', '', 'crane', '', 'STS',
    'RTG', '', 'fender', '', 'bollard', '', 'revetment', '',
    'dredging', '', '', 'settlement', '', 'liquefaction', '',
    'drainage', '', 'electrical', '', 'fire', 'UPS', '', 'transformer',
    '', 'substation', '', 'cable', '', 'pipe', '', 'slope',
    '', 'stability', 'FOS', 'PGA', '', '', 'acceleration',
    '', 'soil', 'PVD', 'SPMT', '', 'reefer', '', 'superstructure',
    '', 'pavement', '', 'culvert', '', 'sluice', '', 'navigation',
    '', 'PHC', '', 'strength', '', '', 'seawall', '',
    'survey', '', 'datum', '', 'mooring', '', 'UKC', '',
    'sediment', '', 'wave', 'HT', 'LT', 'DG', '', 'CCTV', '',
    '', 'network', 'IT', 'WiFi', '', '', 'lightning', '',
    'earthing', '', 'switchgear', '', 'breaker', '', 'feeder',
    '', 'distribution', '', 'SCADA', 'PLC', '', 'solar', 'BESS',
    '', 'battery', '', 'HVAC', '', '', 'ventilation', '',
    'plumbing', '', '', '', 'lighting', '', 'socket',
    '', 'potable', '', 'sewage', 'WTP', 'STP',
]

CONST_KW = [
    '', '', 'methodology', 'construction method', '',
    'temporary facilit', '', 'site office', '', 'camp', 'compound',
    'yard', 'storage', '', '', '', 'precast yard', '',
    'batching plant', '', '', 'labor', '', '', 'accommodation',
    '', '', '', '', 'water', 'power', 'connection point', '',
    'access', '', 'route', '', '', 'height restriction', '',
    'airport', '', 'monsoon', '', '', 'weather', '', 'programme',
    '', 'schedule', 'WBS', 'PEP', 'execution plan', '', '',
    'relocate', '', '', 'reinstatement', '', '',
    'commencement date', '', 'geophysical', '', 'obstruction',
    '', 'shipwreck', 'UXO', '', '', 'disposal', '', '',
    '', 'permit', '', 'pile barge', '', '', '', 'approval',
    '', 'independent engineer',
]

BID_KW = [
    '', '', 'tender', 'bid', '', 'submission', '', 'deadline',
    '', 'clarification', '', '', 'pre-qualification', '',
    'template', '', 'format', 'Keelvar', '', '', '', 'proposal',
    '', 'organization', '', 'personnel', '', 'key personnel', 'CV',
    '', 'credential', '', '', '', 'requirement', '',
    'instruction', '', 'procedure', '', 'inconsistency', '',
    'discrepancy', '', '', '', '', 'provide', 'RFP', '',
    '', 'schedule', '', 'appendix', '', 'annex', '', 'confirm',
    '', 'understanding', '', '', 'org chart', 'WBS ID', 'level',
    'CAD', '', 'as-built', '', '', 'study', '', 'report',
    '', 'data', '', 'information', '', 'share', 'available',
    'to be provided', '', 'pending', '', 'conceptual design', 'DPR',
]

HIGH_COST_PATS = [
    'seismic', '', 'PGA', 'response spectra', '', 'design criteria',
    '.*', '.*', 'not in.*scope', '.*',
    'dredging.*disposal', '', 'damage.*day', 'delay.*damage', '',
    '', 'bond', 'retention', '', 'insurance', 'indemnity', '',
    'claim', 'arbitration', '', '.*', 'respectfully.*amend',
    '.*', '', 'will not be considered', 'amendment.*not',
    'clause.*remain', '', 'answer pending', 'to be provided',
    'UPS.*', '', 'navigation aid', '', 'berth pocket',
    '', 'height restriction', '.*', 'additional.*area',
    '.*.*',
]

MED_COST_PATS = [
    '', 'method', '', 'temporary', 'compound', 'yard', '', 'access',
    '', '', '', '', 'water', 'power', '', 'load',
    'specification', '', 'parameter', 'criteria', '', 'inconsistency',
    '', 'programme', 'schedule', '', 'permit', 'approval', '',
    'spare', '',
]

# Manual overrides: {item_number: category}
MANUAL_OVERRIDES = {
    '1': '/', '2': '/',
    '26': '/', '27': '/',
    '28': '/', '29': '/',
    '42': '/', '80': '/',
}

PENDING_MARKERS = ['answer pending', '']


# ============================================================
# Core logic
# ============================================================

def parse_rows(lines):
    rows = []
    for line in lines:
        line = line.strip()
        if not line.startswith('|') or not re.match(r'\|\s*\d+\s*\|', line):
            continue
        parts = line.split('|')
        if len(parts) >= 7:
            rows.append({
                'item': parts[1].strip(),
                'query_ref': parts[2].strip(),
                'question_en': parts[3].strip(),
                'answer_en': parts[4].strip(),
                'question_cn': parts[5].strip(),
                'answer_cn': parts[6].strip(),
            })
    return rows


def classify_item(text_bundle, query_ref='', question_text=''):
    """Keyword scoring across 5 categories. Returns (category, cost_impact)."""
    text = text_bundle.lower()
    rl = query_ref.lower()
    qt = question_text.lower()

    # Score each category (full text)
    contract_score = sum(1 for kw in CONTRACT_KW if kw in text)
    if 'part ii - volume a - contract agreement' in rl:
        contract_score += 5

    scope_score = sum(1 for kw in SCOPE_KW if kw in text)
    for pat in SCOPE_RE:
        if re.search(pat, text): scope_score += 1

    tech_score = sum(1 for kw in TECH_KW if kw in text)
    if any(x in rl for x in ['per #', 'drawing', 'technical', 'material', 'seismic', 'design', 'electrical']):
        tech_score += 2

    const_score = sum(1 for kw in CONST_KW if kw in text)
    bid_score = sum(1 for kw in BID_KW if kw in text)

    # Priority decision tree
    if contract_score >= 3: cat = '/'
    elif scope_score >= 3: cat = '/'
    elif scope_score >= 2 and '' in qt: cat = '/'
    elif const_score >= 4 and const_score > tech_score: cat = '/'
    elif tech_score >= 3: cat = '/'
    elif contract_score >= 1: cat = '/'
    elif bid_score >= 2: cat = '/'
    elif const_score >= 2: cat = '/'
    elif scope_score >= 1: cat = '/'
    else:
        # Fallback based on query_ref
        if 'contract' in rl or 'condition' in rl or 'agreement' in rl:
            cat = '/'
        elif 'drawing' in rl or 'per' in rl:
            cat = '/'
        elif any(x in rl for x in ['annex', 'schedule', 'instruction', 'proposal']):
            cat = '/'
        else:
            cat = '/'

    # Cost impact
    high_score = sum(1 for kw in HIGH_COST_PATS if re.search(kw, text))
    med_score = sum(1 for kw in MED_COST_PATS if re.search(kw, text))

    if cat == '/':
        cost = '' if high_score >= 1 else ''
    elif cat == '/':
        cost = '' if high_score >= 3 else ('' if high_score >= 1 or med_score >= 3 else '')
    elif cat == '/':
        cost = '' if high_score >= 3 else ('' if high_score >= 1 or med_score >= 4 else '')
    elif cat == '/':
        cost = '' if high_score >= 2 else ('' if high_score >= 1 or med_score >= 2 else '')
    elif cat == '/':
        cost = '' if high_score >= 2 else ('' if high_score >= 1 or med_score >= 2 else '')
    else:
        cost = ''

    return cat, cost


def esc(text):
    """Escape pipe characters, preserve line breaks as spaces."""
    return text.replace('\n', ' ').replace('|', '\\|')


def process_data(file1, file2=None):
    """Parse input files, merge, classify. Returns list of dicts."""
    with open(file1, 'r', encoding='utf-8') as f:
        rows1 = parse_rows(f.read().split('\n'))

    dual_mode = file2 is not None
    if dual_mode:
        with open(file2, 'r', encoding='utf-8') as f:
            rows2 = parse_rows(f.read().split('\n'))
        if len(rows1) != len(rows2):
            raise ValueError(f"Row count mismatch: {len(rows1)} vs {len(rows2)}")

    data = []
    for i in range(len(rows1)):
        d = {
            'item': rows1[i]['item'],
            'query_ref': rows1[i]['query_ref'],
            'question_cn': rows1[i]['question_cn'],
            'question_en': rows1[i]['question_en'],
            'answer1_cn': rows1[i]['answer_cn'],
            'answer1_en': rows1[i]['answer_en'],
        }
        if dual_mode:
            d['answer2_cn'] = rows2[i]['answer_cn']
            d['answer2_en'] = rows2[i]['answer_en']
        data.append(d)

    for d in data:
        text_bundle = ' '.join([
            d['question_cn'], d['question_en'], d['query_ref'],
            d['answer1_cn'], d['answer1_en'],
        ])  # answer2 excluded: mostly identical, would distort scoring

        qt = d['question_cn'] + ' ' + d['question_en']
        cat, cost = classify_item(text_bundle, d['query_ref'], qt)
        d['category'] = cat
        d['cost_impact'] = cost

    # Manual overrides
    for d in data:
        if d['item'] in MANUAL_OVERRIDES:
            d['category'] = MANUAL_OVERRIDES[d['item']]
        # Bump cost for pending answers
        if any(m in d['answer1_en'].lower() or m in d['answer1_cn'] for m in PENDING_MARKERS):
            if d['cost_impact'] == '': d['cost_impact'] = ''
            elif d['cost_impact'] == '': d['cost_impact'] = ''

    return data


def generate_markdown(data, output_path, project_name, dual_mode):
    """Generate bilingual classified markdown summary."""
    cost_order = {'': 0, '': 1, '': 2}

    data_sorted = sorted(data, key=lambda d: (
        CAT_ORDER.index(d['category']) if d['category'] in CAT_ORDER else 99,
        cost_order.get(d['cost_impact'], 9),
        int(d['item'])
    ))

    if dual_mode:
        diff_items = [d['item'] for d in data if d.get('answer1_en') != d.get('answer2_en')]
    else:
        diff_items = []

    md = []
    md.append(f"# {project_name} — Query Classification Summary / ")
    md.append("")
    nc = len(data)
    md.append(f"**Total Queries**: {nc}  |  **Classification**: 5 Categories + Cost Impact (High/Medium/Low)"
              + (f"  |  **Responses**: Two parties" if dual_mode else ""))
    md.append("")
    md.append("---")
    md.append("")
    md.append("## 1. Overview / ")
    md.append("")
    md.append("| Category /  | Total /  | High /  | Medium /  | Low /  |")
    md.append("|-----------------|-------------|-----------|-------------|----------|")

    totals = {'': 0, '': 0, '': 0}
    for cat in CAT_ORDER:
        items = [d for d in data if d['category'] == cat]
        c = Counter(d['cost_impact'] for d in items)
        n = len(items)
        for k in ['', '', '']:
            totals[k] += c.get(k, 0)
        md.append(f"| {CATEGORIES[cat]} / {cat} | {n} | {c.get('', 0)} | {c.get('', 0)} | {c.get('', 0)} |")

    md.append(f"| **Total / ** | **{nc}** | **{totals['']}** | **{totals['']}** | **{totals['']}** |")
    md.append("")
    md.append("---")
    md.append("")
    md.append("## 2. Detailed Classification / ")
    md.append("")

    current_cat = None
    for d in data_sorted:
        cat = d['category']
        if cat != current_cat:
            current_cat = cat
            items = [x for x in data_sorted if x['category'] == cat]
            c = Counter(x['cost_impact'] for x in items)
            n = len(items)
            md.append(f"### {CATEGORIES[cat]} / {cat} (Total: {n} | High: {c.get('',0)} | Medium: {c.get('',0)} | Low: {c.get('',0)})")
            md.append("")

            if dual_mode:
                md.append("| # | Query (CN) /  | Cost /  | Response 1 (CN) / 1 | Response 2 (CN) / 2 | Question (EN) /  | Response 1 (EN) / 1 | Response 2 (EN) / 2 |")
                md.append("|---|-------------------|-------------|-------------------------|-------------------------|---------------------|---------------------------|---------------------------|")
            else:
                md.append("| # | Query (CN) /  | Cost /  | Response (CN) /  | Question (EN) /  | Response (EN) /  |")
                md.append("|---|-------------------|-------------|----------------------|---------------------|-------------------------|")

        cost_label = d['cost_impact']
        if dual_mode and d['item'] in diff_items:
            cost_label += ' *'

        if dual_mode:
            md.append(f"| {d['item']} | {esc(d['question_cn'])} | {cost_label} | {esc(d['answer1_cn'])} | {esc(d.get('answer2_cn', ''))} | {esc(d['question_en'])} | {esc(d['answer1_en'])} | {esc(d.get('answer2_en', ''))} |")
        else:
            md.append(f"| {d['item']} | {esc(d['question_cn'])} | {cost_label} | {esc(d['answer1_cn'])} | {esc(d['question_en'])} | {esc(d['answer1_en'])} |")

    if diff_items:
        md.append("")
        md.append(f"*Items marked with \\* have differing responses ({len(diff_items)} item(s): Q{', Q'.join(diff_items)}). / \\**")
    md.append("")

    with open(output_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(md))

    return len(data_sorted)


def generate_excel(md_path, xlsx_path):
    """Convert generated markdown to Excel via md_to_xlsx.py."""
    script_dir = os.path.dirname(os.path.abspath(__file__))
    md_to_xlsx = os.path.join(script_dir, '..', '..', 'xlsx', 'scripts', 'md_to_xlsx.py')
    if not os.path.exists(md_to_xlsx):
        print(f"Warning: md_to_xlsx.py not found at {md_to_xlsx}, skipping Excel generation.")
        return False
    import subprocess
    result = subprocess.run(
        [sys.executable, md_to_xlsx, md_path, xlsx_path, '--one-sheet'],
        capture_output=True, text=True
    )
    if result.returncode != 0:
        print(f"Excel generation failed: {result.stderr}")
        return False
    print(result.stdout.strip())
    return True


def main():
    import argparse
    parser = argparse.ArgumentParser(
        description='Q&A Classification & Summary Generator / ')
    parser.add_argument('file1', help='First Q&A markdown file (primary)')
    parser.add_argument('file2', nargs='?', default=None,
                        help='Second Q&A markdown file (optional, for dual-party mode)')
    parser.add_argument('-o', '--output', default='.',
                        help='Output directory (default: current dir)')
    parser.add_argument('--project', default='Project',
                        help='Project name for report title')
    parser.add_argument('--prefix', default='',
                        help='Output filename prefix (e.g. "20250423_")')
    args = parser.parse_args()

    if not os.path.exists(args.file1):
        sys.exit(f"File not found: {args.file1}")
    if args.file2 and not os.path.exists(args.file2):
        sys.exit(f"File not found: {args.file2}")

    dual_mode = args.file2 is not None
    data = process_data(args.file1, args.file2)

    os.makedirs(args.output, exist_ok=True)
    prefix = args.prefix
    md_path = os.path.join(args.output, f'{prefix}Query_Classification_Summary.md')
    xlsx_path = os.path.join(args.output, f'{prefix}Query_Classification_Summary.xlsx')

    n = generate_markdown(data, md_path, args.project, dual_mode)
    print(f"Markdown: {md_path} ({n} entries)")

    # Print stats
    for cat in CAT_ORDER:
        items = [d for d in data if d['category'] == cat]
        c = Counter(d['cost_impact'] for d in items)
        print(f"  {CATEGORIES[cat]}: {len(items)} | H:{c.get('',0)} M:{c.get('',0)} L:{c.get('',0)}")

    if dual_mode:
        diff = [d['item'] for d in data if d.get('answer1_en') != d.get('answer2_en')]
        print(f"Differing responses: {diff if diff else 'None'}")

    # Generate Excel
    if generate_excel(md_path, xlsx_path):
        print(f"Excel: {xlsx_path}")


if __name__ == '__main__':
    main()

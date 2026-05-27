# -*- coding: utf-8 -*-
"""
 BOQ 


1. 
2. /
3. 

Usage:
    python match_quota.py <boq_file> <quota_file> [-o output.xlsx]
"""
import re
import sys
from pathlib import Path
from difflib import SequenceMatcher

import openpyxl
import xlsxwriter

# ──  ──────────────────────────────
# 

BILINGUAL_CONCEPTS = [
    #  / Preparatory
    {"", "ground clearance", "clearance", "clearing", "site clearance", "site clearing"},
    {"", "demolition", "demolish", "dismantl"},
    {"", "fence", "wall", "boundary wall", "compound wall"},
    {"", "pavement", "road", "paving"},
    {"", "building", "structure", "built structure"},
    {"", "light tower", "light pole", "lighting mast"},
    {"", "seawall", "sea wall", "sea defence"},
    {"", "revetment", "coastal protection"},
    {"", "services trench", "service trench", "trench"},
    {"", "concrete fence", "concrete barrier"},
    {"", "ferry terminal", "ferry ghat", "ferry"},

    #  / Surveys
    {"", "bathymetric survey", "bathymetry", "hydrographic survey"},
    {"", "topographic survey", "topography"},
    {"", "geotechnical investigation", "soil investigation", "ground investigation", "borehole"},
    {"", "nautical chart", "chart survey", "hydrographic chart"},
    {"", "underwater obstruction", "uxo", "unexploded ordnance", "obstruction"},
    {"", "silt curtain", "turbidity curtain", "environmental curtain"},

    #  / Dredging
    {"", "dredging", "dredge", "dredged"},
    {"", "berth", "berthing", "berthing pocket"},
    {"", "basin", "water area", "water"},
    {"", "turning basin", "turning circle", "turning area"},
    {"", "channel", "navigation channel", "access channel"},
    {"", "mobilisation", "mobilization", "demobilisation", "demobilization"},
    {"", "dredging equipment", "dredger", "dredging plant"},

    #  / Fill & Reclamation
    {"", "backfill", "filling", "reclamation"},
    {"", "hydraulic fill", "hydraulic backfill", "reclamation fill"},
    {"", "controlled fill", "engineered fill"},
    {"", "surcharge", "preloading", "preload"},
    {"", "surcharge material", "surcharge fill"},
    {"", "drainage blanket", "drainage layer", "draining blanket"},
    {"", "imported fill", "imported backfill", "purchased fill"},
    {"", "settlement compensation", "subsidence"},
    {"", "sand backfill", "backfill sand"},

    #  / Geosynthetics
    {"", "geotextile", "geofabric", "filter fabric"},
    {"", "geogrid", "geosynthetic"},
    {"", "non-woven geotextile", "nonwoven geotextile"},
    {"", "mattress", "geotextile mattress"},

    #  / Ground Improvement
    {"", "pvd", "prefabricated vertical drain", "wick drain", "band drain"},
    {"", "dynamic compaction", "heavy tamping", "drop weight"},
    {"", "compaction", "rolling compaction", "grading"},
    {"DCM", "dcm", "deep cement mixing", "deep soil mixing", "cdm"},
    {"", "cutoff wall", "barrier wall", "containment"},
    {"", "sand compaction pile", "scp", "sand pile", "sand drain"},
    {"", "deep cement mixing", "dcm", "cdm"},

    #  / Piling
    {"PHC", "phc pile", "prestressed concrete pile", "spun pile", "precast concrete pile"},
    {"", "steel pile", "steel tube pile", "steel pipe pile", "tubular steel pile"},
    {"", "pile core concrete", "pile plug", "concrete plug", "pile infill"},
    {"", "", "concrete sheet pile", "sheet pile", "precast sheet pile"},
    {"", "bored pile", "bored cast-in-situ pile", "drilled pile"},

    #  / Superstructure
    {"", "pile cap", "pilecap"},
    {"", "beam", "cross beam", "transverse beam"},
    {"", "slab", "deck", "deck slab"},
    {"", "topping", "surface", "wearing course", "wearing surface"},
    {"", "berthing member", "fender support", "dolphin"},
    {"", "beam system", "beam grid", "longitudinal beam"},
    {"", "reinforcement", "rebar", "steel bar", "reinforcing steel"},
    {"", "formwork", "shuttering", "mould"},
    {"", "concrete"},

    #  / Ancillary & Fittings
    {"", "fender", "rubber fender", "fender system"},
    {"", "bollard", "mooring bollard", "mooring post"},
    {"", "crane rail", "gantry rail", "quay crane rail", "crane track"},
    {"", "cable trench", "cable duct", "cable tray"},
    {"", "crane buffer", "crane stop", "end stop"},
    {"", "storm mooring", "storm anchor", "typhoon mooring"},
    {"", "life buoy", "life ring", "life saving"},
    {"", "wheel guard", "kerb", "curb"},
    {"", "guardrail", "railing", "handrail", "safety barrier"},
    {"", "expansion joint", "movement joint"},
    {"", "marking", "line marking", "pavement marking"},
    {"", "shore power pit", "shore power socket", "shore connection"},
    {"RTG", "rtg storm", "rtg mooring", "rtg tie down"},

    #  / Scour Protection
    {"", "scour protection", "scour prevention", "erosion protection"},
    {"", "sand bag", "sand filled bag", "geobag", "geotextile bag"},
    {"", "armour rock", "armor stone", "riprap", "rock armour"},
    {"", "gravel bedding", "crushed stone", "granular bedding"},
    {"", "filter layer", "filter", "granular filter"},
    {"", "inverted filter", "reverse filter"},

    #  / Yard
    {"", "container yard", "stacking yard", "storage yard", "yard"},
    {"", "road", "pavement", "access road", "roadway"},
    {"", "drainage", "storm water", "stormwater"},
    {"", "water supply", "potable water"},
    {"", "fire fighting", "fire hydrant", "fire protection"},
    {"", "sewerage", "sewage", "wastewater"},
    {"", "fencing", "security fence", "perimeter fence"},
    {"", "gate", "door"},
    {"", "lighting", "illumination", "light"},
    {"", "paving", "pavement", "block paving", "interlock"},
    {"", "kerb", "curb", "edge"},
    {"", "sign", "signage", "sign board"},

    #  / Buildings
    {"", "steel structure", "structural steel", "steel frame"},
    {"", "roof", "roofing", "roof cover"},
    {"", "wall", "masonry", "blockwork"},
    {"", "door", "window", "doors and windows"},
    {"", "finishing", "fit out", "architectural finish"},
    {"", "electrical", "electric", "power"},
    {"", "plumbing", "sanitary", "water supply and drainage"},
    {"", "hvac", "ventilation", "air conditioning"},
    {"", "fire alarm", "fire detection", "fire safety"},
    {"", "lift", "elevator"},

    #  / MEP
    {"", "transformer", "electrical transformer"},
    {"", "generator", "diesel generator", "standby generator"},
    {"", "switchboard", "distribution board", "panel board"},
    {"", "cable", "power cable", "electrical cable"},
    {"", "pipe", "pipeline", "piping", "duct"},
    {"", "pump", "water pump"},
    {"", "valve"},
    {"", "fire extinguisher", "extinguisher"},

    #  / Site Formation
    {"", "sand fill", "sand backfill"},
    {"", "site grading", "leveling", "site formation"},
    {"", "compaction", "rolling", "compacted"},

    # 
    {"", "monitoring", "instrumentation", "observation"},
    {"", "testing", "inspection", "test"},
    {"", "temporary works", "temporary", "temp"},
    {"", "traffic management", "traffic control"},
    {"", "safety protection", "safety barrier", "safety"},

    # 
    {"", "static load test", "pile load test", "static test"},
    {"", "dynamic test", "pda test", "pile dynamic test"},
    {"PIT", "pit test", "pile integrity test", "integrity test"},
    {"", "sonic logging", "cross hole", "sonic tube"},

    # CDM/DCM ()
    {"CDM", "cdm pile", "cdm column", "deep mixing column"},
    {"CDM", "cdm non-grouted", "non-grouted zone"},
    {"CDM", "cdm ground improvement", "cdm treatment"},

    # /
    {"", "submarine cable", "subsea cable", "marine cable"},
    {"", "pipeline", "pipelines", "services"},
    {"", "obstruction survey", "obstruction investigation"},
    {"", "trial pit", "trial trench", "test pit"},

    #  ()
    {"", "testing and inspection", "testing", "ndt", "non-destructive"},
    {"", "testing for fill", "fill testing", "earthwork testing"},
    {"", "testing for revetment", "revetment testing"},
    {"", "ground treatment testing", "ground improvement testing"},

    # 
    {"", "temporary support", "temporary works", "temporary prop"},
    {"", "temporary cofferdam", "cofferdam"},
    {"", "temporary drainage", "dewatering"},

    # /
    {"", "formwork", "shuttering", "formwork system"},
    {"", "scaffolding", "scaffold", "access platform"},

    # /
    {"", "steel structure", "structural steel", "steelwork", "steel frame"},
    {"", "embedded part", "embed", "cast-in fitting", "sole plate", "baseplate", "base plate"},
    {"", "bolt", "screw", "anchor bolt", "holding down bolt"},
    {"", "galvanised", "galvanized", "hot dip", "hdg"},

    # /
    {"", "barbed wire", "concertina coil", "razor wire"},
    {"", "fencing", "fence", "perimeter fence", "security fence"},

    # /
    {"", "signage", "sign", "sign board", "traffic sign"},
    {"", "weighbridge", "truck scale", "weigh scale"},
    {"", "barrier gate", "boom gate", "boom barrier"},
    {"", "canopy", "shed", "shelter", "roof cover"},

    # /
    {"", "socket", "outlet", "power socket", "plug socket"},
    {"", "cable tray", "cable ladder", "cable rack"},
    {"", "reefer", "refrigerated container", "reefer container"},

    # /
    {"", "canopy steel", "canopy structure"},
    {"", "canopy electrical", "canopy lighting"},

    # 
    {"", "cast in situ slab", "in-situ slab", "insitu deck"},
    {"", "cast in situ concrete", "in-situ concrete", "insitu concrete"},
    {"", "precast element", "precast unit", "prefabricated"},

    # 
    {"", "crane rail", "gantry rail", "crane beam"},
    {"", "fixing system", "fastening", "rail clamp"},

    #  / Gate Complex
    {"", "gate", "main gate", "entrance gate"},
    {"", "guard house", "security booth", "gate house"},
    {"", "boundary wall", "compound wall", "perimeter wall"},
    {"", "weighbridge", "truck scale", "weigh bridge"},
]

#  → 
_CONCEPT_INDEX = {}
for i, concept_set in enumerate(BILINGUAL_CONCEPTS):
    for term in concept_set:
        key = term.lower().strip()
        if key not in _CONCEPT_INDEX:
            _CONCEPT_INDEX[key] = []
        _CONCEPT_INDEX[key].append(i)

# 
# """"
_GENERIC_CONCEPT_GROUPS = {
    i for i, s in enumerate(BILINGUAL_CONCEPTS)
    if s in (
        {'', 'concrete'},
        {'', 'drainage', 'storm water', 'stormwater'},
    )
}


def _tokenize_cn(text):
    """2-gram + 3-gram  + """
    text = text.lower()
    text = re.sub(r'[()\s,./·:;\-+]+', ' ', text)
    tokens = set()
    # 
    for w in text.split():
        w = w.strip()
        if len(w) >= 1:
            tokens.add(w)
    # 2-gram + 3-gram
    clean = text.replace(' ', '')
    for i in range(len(clean) - 1):
        tokens.add(clean[i:i+2])
    for i in range(len(clean) - 2):
        tokens.add(clean[i:i+3])
    return tokens


def _tokenize_en(text):
    """"""
    #  B.1.1 
    text = re.sub(r'\b[A-I]\.\d+(?:\.\d+)*\b', '', text)
    text = text.lower()
    text = re.sub(r'[^\w\s/]', ' ', text)
    tokens = set()
    for w in text.split():
        w = w.strip()
        if len(w) >= 2:
            tokens.add(w)
    return tokens


def extract_concepts(text, is_chinese):
    """ ID """
    tokens = _tokenize_cn(text) if is_chinese else _tokenize_en(text)
    concepts = set()
    for token in tokens:
        # 
        if token in _CONCEPT_INDEX:
            concepts.update(_CONCEPT_INDEX[token])

    # 
    if not is_chinese:
        #  _tokenize_en 
        cleaned = re.sub(r'[^\w\s/]', ' ', text.lower())
        text_words = set(cleaned.split())
        for key, idxs in _CONCEPT_INDEX.items():
            if len(key) <= 5:
                continue
            if ' ' in key:
                #  key  
                if key in cleaned:
                    concepts.update(idxs)
                else:
                    key_words = key.split()
                    if all(kw in text_words for kw in key_words):
                        concepts.update(idxs)
            else:
                #  keykey  token 
                for token in tokens:
                    if len(token) >= 5 and key in token:
                        concepts.update(idxs)
                        break
    return concepts


def name_similarity(quota_name, boq_desc, section_concepts=None):
    """ BOQ  (0~1)
     (jaccard, intersection_count) 
    section_concepts: / BOQ """
    cn_concepts = extract_concepts(quota_name, is_chinese=True)
    en_concepts = extract_concepts(boq_desc, is_chinese=False)

    # / BOQ 
    # 
    if section_concepts:
        en_concepts = en_concepts | section_concepts

    if not cn_concepts and not en_concepts:
        return 0.0, 0, 0
    if not cn_concepts or not en_concepts:
        return 0.0, 0, 0

    intersection = cn_concepts & en_concepts
    union = cn_concepts | en_concepts
    jaccard = len(intersection) / len(union) if union else 0.0
    # 
    non_overlap = len(union) - len(intersection)
    # 
    if intersection and intersection.issubset(_GENERIC_CONCEPT_GROUPS):
        jaccard *= 0.5
    return jaccard, len(intersection), non_overlap


def normalize_unit(u):
    """"""
    if u is None:
        return None
    u = str(u).strip().lower()
    u = re.sub(r'\s+', '', u)
    # 
    u = u.rstrip('.')
    # 
    mapping = {
        'm3': 'm³', 'm2': 'm²', 'm³': 'm³', 'm²': 'm²',
        '㎡': 'm²',
        'no': 'no.', 'nos': 'no.',
        'nr': 'no.',
        'ton': 't', 'tons': 't', 'tonne': 't', 'tonnes': 't',
        'lumpsum': 'ls', 'ls': 'ls', 'l.s': 'ls',
        'item': 'item',
        'sqm': 'm²', 'sq.m': 'm²',
        'cum': 'm³', 'cu.m': 'm³',
        'meter': 'm', 'meters': 'm',
        'm.': 'm', 'm': 'm',
        'kg': 'kg',
        'set': '', 'sets': '',
        'piece': 'no.', 'pieces': 'no.',
        '': 'no.',
        'hr': 'hr', 'hour': 'hr', 'hours': 'hr',
        'day': 'day', 'days': 'day',
        'month': 'month', 'months': 'month',
        'week': 'week', 'weeks': 'week',
        'lot': 'lot',
        'l.s.': 'ls', 'l.s': 'ls',
        'mm': 'mm', 'cm': 'cm', 'km': 'km',
        'ha': 'ha',
        '': '', '': '', '': '',
        '': '',
        '': '',
        'points': 'no.', 'point': 'no.',
    }
    return mapping.get(u, u)

# BOQ → 
UNIT_BRIDGE = {
    'kg': ['t', 'kg'],       #  kg ↔ t 
    '': ['', 'no.', 'lot'],
    'no.': ['no.', '', '', '', '', ''],
    'hr': ['hr'], 'day': ['day'], 'month': ['month'],
}


def read_quota_db(path):
    """ [(, , ), ...]"""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    entries = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        vals = list(row) + [None] * 4
        code = str(vals[0]).strip() if vals[0] is not None else ""
        name = str(vals[2]).strip() if vals[2] is not None else ""
        unit = str(vals[3]).strip() if vals[3] is not None else ""
        #  Class  (), Section (), ({), 
        if not code or code.startswith('') or code.startswith('') or code.startswith('{'):
            continue
        if not name:
            continue
        if '' in name:
            continue
        entries.append((code, name, normalize_unit(unit)))
    wb.close()
    return entries


def code_prefix_depth(boq_code, quota_code):
    """ BOQ 
    1 =  Class , 2 =  Class + , 3+ = """
    if not boq_code or not quota_code:
        return 0
    b_class = boq_code[0].upper()
    q_class = quota_code[0].upper()
    if b_class != q_class:
        return 0
    b_nums = re.findall(r'\d+', boq_code)
    q_nums = re.findall(r'\d+', quota_code)
    depth = 1  # class 
    for i in range(min(len(b_nums), len(q_nums))):
        if int(b_nums[i]) == int(q_nums[i]):
            depth += 1
        else:
            break
    return depth


def match_boq_to_quota(boq_rows, quota_entries, min_score=0.30):
    """
     BOQ → 
    boq_rows: [(item_code, desc, unit, section_concepts), ...]
    : [(, , match_score), ...]   (None, None, 0)
    """
    results = []
    for item_code, desc, unit, section_concepts in boq_rows:
        if not desc or not unit:
            results.append((None, None, 0.0))
            continue

        norm_unit = normalize_unit(unit)
        if not norm_unit:
            results.append((None, None, 0.0))
            continue

        # 
        acceptable_units = {norm_unit}
        if norm_unit in UNIT_BRIDGE:
            acceptable_units.update(UNIT_BRIDGE[norm_unit])

        # +
        unit_matches = [(qcode, qname, qunit) for qcode, qname, qunit in quota_entries
                       if qunit in acceptable_units]

        if not unit_matches:
            results.append((None, None, 0.0))
            continue

        # 
        scored = []
        for qcode, qname, qunit in unit_matches:
            sim, intersect_count, non_overlap = name_similarity(qname, desc, section_concepts)

            # 
            if intersect_count == 0:
                continue

            # 
            sim -= 0.12 * non_overlap

            # 
            if section_concepts:
                cn_concepts = extract_concepts(qname, is_chinese=True)
                if not (section_concepts & cn_concepts):
                    sim -= 0.15

            # 
            prefix_depth = code_prefix_depth(item_code, qcode)
            if prefix_depth == 1:
                sim += 0.03
            elif prefix_depth == 2:
                sim += 0.06
            elif prefix_depth >= 3:
                sim += 0.09

            # 
            if qunit == norm_unit:
                sim += 0.05

            scored.append((qcode, qname, sim))

        if not scored:
            results.append((None, None, 0.0))
            continue

        scored.sort(key=lambda x: x[2], reverse=True)
        best = scored[0]

        if best[2] >= min_score:
            results.append((best[0], best[1], best[2]))
        else:
            results.append((None, None, 0.0))

    return results


def main():
    import argparse
    parser = argparse.ArgumentParser(description=" BOQ ")
    parser.add_argument("boq", help="BOQ  xlsx")
    parser.add_argument("quota", help=" xlsx")
    parser.add_argument("-o", "--output", default=None, help="")
    parser.add_argument("--min-score", type=float, default=0.30,
                       help=" (default: 0.30)")
    args = parser.parse_args()

    boq_path = Path(args.boq)
    quota_path = Path(args.quota)

    if args.output:
        output_path = Path(args.output)
    else:
        output_path = boq_path.parent / f"{boq_path.stem}_with_quota.xlsx"

    print("=" * 60)
    print("")
    print("=" * 60)

    # 1. 
    print("\n[1/4] ...")
    quota_entries = read_quota_db(quota_path)
    print(f"  : {len(quota_entries)}")

    # 2.  BOQ
    print("\n[2/4]  BOQ ...")
    wb = openpyxl.load_workbook(boq_path, data_only=True)
    ws = wb["MergedBOQ"]

    boq_data = []  # [(item, desc, unit, ...row_data), ...]
    boq_rows_for_match = []  # [(item, desc, unit, section_concepts), ...]

    # /
    current_class = ""     # ...
    current_section = ""   # ...
    current_subsection = ""  # {...}

    for row_idx, row in enumerate(ws.iter_rows(min_row=1, values_only=True), start=1):
        vals = list(row) + [None] * (10 - len(row))
        item = str(vals[0]).strip() if vals[0] is not None else ""
        desc = str(vals[1]).strip() if vals[1] is not None else ""
        unit = str(vals[2]).strip() if vals[2] is not None else ""

        boq_data.append({
            'row': row_idx,
            'item': item,
            'desc': desc,
            'unit': unit,
            'rest': list(vals[3:10])  # D-J columns
        })

        # {}
        is_header = desc.startswith('') or desc.startswith('') or desc.startswith('{')
        if row_idx == 1:
            is_header = True  # 

        # /
        if is_header and row_idx > 1:
            if desc.startswith(''):
                current_class = desc
                current_section = ""
                current_subsection = ""
            elif desc.startswith(''):
                current_section = desc
                current_subsection = ""
            elif desc.startswith('{'):
                current_subsection = desc

        # 
        section_text = " ".join(filter(None, [current_class, current_section, current_subsection]))
        section_concepts = extract_concepts(section_text, is_chinese=False) if section_text else set()

        if is_header or not unit:
            boq_rows_for_match.append((item, desc, None, set()))  # 
        else:
            boq_rows_for_match.append((item, desc, unit, section_concepts))

    wb.close()
    print(f"  BOQ : {len(boq_data)}")

    # 3. 
    print("\n[3/4] ...")
    match_results = match_boq_to_quota(boq_rows_for_match, quota_entries, min_score=args.min_score)

    matched = sum(1 for r in match_results if r[0] is not None)
    total_matchable = sum(1 for r in boq_rows_for_match if r[2] is not None)
    print(f"  : {matched}/{total_matchable} ({matched/total_matchable*100:.1f}%)")

    # 4. 
    print("\n[4/4]  Excel...")
    out_wb = xlsxwriter.Workbook(str(output_path))
    out_ws = out_wb.add_worksheet("MergedBOQ")

    # 
    header_fill = out_wb.add_format({
        'bold': True, 'font_color': '#FFFFFF', 'bg_color': '#1F4E79',
        'font_name': 'Microsoft YaHei UI', 'font_size': 9,
        'border': 1, 'border_color': '#D9D9D9',
        'text_wrap': True, 'valign': 'vcenter', 'align': 'center',
    })
    data_fmt = out_wb.add_format({
        'font_name': 'Microsoft YaHei UI', 'font_size': 9,
        'border': 1, 'border_color': '#D9D9D9',
        'valign': 'vcenter', 'font_color': '#1A1A1A',
    })
    num_fmt = out_wb.add_format({
        'font_name': 'Microsoft YaHei UI', 'font_size': 9,
        'border': 1, 'border_color': '#D9D9D9',
        'valign': 'vcenter', 'font_color': '#1A1A1A',
        'num_format': '#,##0.00',
    })
    title_fmt = out_wb.add_format({
        'font_name': 'Microsoft YaHei UI', 'font_size': 11,
        'bold': True, 'font_color': '#1A1A1A',
        'bg_color': '#C6D9F1',
        'border': 1, 'border_color': '#D9D9D9',
        'valign': 'vcenter',
    })
    section_fmt = out_wb.add_format({
        'font_name': 'Microsoft YaHei UI', 'font_size': 10,
        'bold': True, 'font_color': '#1A1A1A',
        'bg_color': '#EEF2FA',
        'border': 1, 'border_color': '#D9D9D9',
        'valign': 'vcenter',
    })
    sub_fmt = out_wb.add_format({
        'font_name': 'Microsoft YaHei UI', 'font_size': 9,
        'font_color': '#1A1A1A',
        'bg_color': '#FBE5D6',
        'border': 1, 'border_color': '#D9D9D9',
        'valign': 'vcenter',
    })
    low_score_fmt = out_wb.add_format({
        'font_name': 'Microsoft YaHei UI', 'font_size': 9,
        'font_color': '#1A1A1A',
        'bg_color': '#FFF2CC',
        'border': 1, 'border_color': '#D9D9D9',
        'valign': 'vcenter',
    })

    # 
    new_headers = ["", "", "Item", "Item Description", "Unit",
                   "", "WTCC Design", "WTCC Bid",
                   "FHDI ", "FHDI ", "SGHCC", "Main Specification"]

    for c, h in enumerate(new_headers):
        out_ws.write(0, c, h, header_fill)
    out_ws.set_row(0, 28)

    # 
    col_widths = [14, 30, 18, 55, 8, 14, 14, 14, 14, 14, 14, 40]
    for c, w in enumerate(col_widths):
        out_ws.set_column(c, c, w)

    # 
    for i, (data, (qcode, qname, score)) in enumerate(zip(boq_data, match_results)):
        r = i + 1
        desc = data['desc']

        # 
        if i == 0:  # 
            continue

        is_num_col = lambda c: c >= 5  # D

        # 
        if desc.startswith(''):
            row_fmt = title_fmt
            row_height = 24
        elif desc.startswith(''):
            row_fmt = section_fmt
            row_height = 20
        elif desc.startswith('{'):
            row_fmt = sub_fmt
            row_height = 18
        else:
            if score > 0 and score < 0.25:
                row_fmt = low_score_fmt
            else:
                row_fmt = data_fmt
            row_height = 16

        out_ws.set_row(r, row_height)

        #  (A)
        out_ws.write(r, 0, qcode if qcode else "", row_fmt)
        #  (B)
        out_ws.write(r, 1, qname if qname else "", row_fmt)
        # Item (C)
        out_ws.write(r, 2, data['item'], row_fmt)
        # Description (D)
        out_ws.write(r, 3, desc, row_fmt)
        # Unit (E)
        out_ws.write(r, 4, data['unit'], row_fmt)

        #  (F-L,  D-J)
        for ci, val in enumerate(data['rest']):
            col = 5 + ci
            if val is None:
                continue
            if isinstance(val, (int, float)):
                out_ws.write_number(r, col, val, num_fmt)
            else:
                out_ws.write(r, col, val, row_fmt)

    #  + 
    out_ws.freeze_panes(1, 0)
    out_ws.autofilter(0, 0, len(boq_data), len(new_headers) - 1)

    out_wb.close()
    print(f"\n: {output_path}")
    print(f": {matched}/{total_matchable} ({matched/total_matchable*100:.1f}%)")


if __name__ == "__main__":
    main()

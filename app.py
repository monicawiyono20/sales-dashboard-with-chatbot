from flask import Flask, jsonify, request, send_file, Response, stream_with_context
import openpyxl
import requests
from collections import defaultdict
from datetime import datetime, timedelta
import os
import json

from dotenv import load_dotenv
load_dotenv()

try:
    from groq import Groq as _Groq
    GROQ_AVAILABLE = True
except ImportError:
    GROQ_AVAILABLE = False

app = Flask(__name__)

# - Config -
EXCEL_PATH   = os.path.join(os.path.dirname(__file__), 'dumdum.xlsx')
FX_API_URL   = 'https://api.frankfurter.app/latest?from=USD&to=IDR'  # ← swap URL here when you have your own
FX_FIELD     = ('rates', 'IDR')   # ← path to the rate value in the API response  e.g. ('result',) or ('rates','IDR')
FX_FALLBACK  = 16000
GROQ_API_KEY = os.environ.get('GROQ_API_KEY', '')   # ← set env var GROQ_API_KEY
GROQ_MODEL   = 'llama-3.3-70b-versatile'            # ← swap model name here if needed

MONTH_MAP = {name: i + 1 for i, name in enumerate([
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December',
])}

# ── Load Excel (once at startup) ──────────────────────────────────────────────
def load_excel():
    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)

    # OUTPUT sheet
    ws_out = wb['OUTPUT']
    output_rows = []
    for row in ws_out.iter_rows(min_row=2, max_row=ws_out.max_row, values_only=True):
        if row[0] is None or row[17] is None:
            continue
        output_rows.append({
            'policyNumber':    row[1],
            'policyHolderCode': str(int(row[2])) if row[2] and str(row[2]).replace('.','').isdigit() else str(row[2] or ''),
            'year':            row[17].year,
            'month':           row[17].month,
            'sellerType':      row[5],
            'faCode':       row[6],
            'faName':       row[7],
            'faLevel':      row[8],
            'branchCode':   row[9],
            'branchName':   row[10],
            'regionCode':   row[11],
            'regionName':   row[12],
            'twns':         row[16] or 0,
            'currency':     row[20],
            'status':       row[19],
            'productCode':  row[14],
            'productName':  row[15],
        })

    # SALES TARGET sheet
    ws_tgt = wb['SALES TARGET']
    target_data = {}  # {month_num: {fa_level: amount}}
    for row in ws_tgt.iter_rows(min_row=2, max_row=ws_tgt.max_row, values_only=True):
        if not row[0]:
            continue
        m = MONTH_MAP.get(row[0])
        if not m:
            continue
        target_data.setdefault(m, {})[row[1]] = row[2] or 0

    # SELLER sheet — FA counts per region
    ws_sel = wb['SELLER']
    fa_per_region = defaultdict(lambda: defaultdict(set))
    region_names = {}
    for row in ws_sel.iter_rows(min_row=2, max_row=ws_sel.max_row, values_only=True):
        if row[0] is None:
            continue
        region_code = row[8]
        region_name = row[9]
        fa_code     = row[3]
        fa_level    = str(row[5]).strip() if row[5] else ''
        if region_code and fa_code:
            fa_per_region[region_code][fa_level].add(fa_code)
            region_names[region_code] = region_name

    fa_counts = {
        region: {level: len(fas) for level, fas in levels.items()}
        for region, levels in fa_per_region.items()
    }

    years          = sorted({r['year']  for r in output_rows})
    months_in_data = sorted({(r['year'], r['month']) for r in output_rows})

    return {
        'output_rows':    output_rows,
        'target_data':    target_data,
        'fa_counts':      fa_counts,
        'region_names':   region_names,
        'years':          years,
        'months_in_data': months_in_data,
    }

DATA = load_excel()

# ── FX rate (cached, refreshed every hour) ────────────────────────────────────
_fx_cache = {
    'rate':       FX_FALLBACK,
    'date':       'N/A',
    'source':     'fallback',
    'fetched_at': None,
}

def get_fx_rate():
    now = datetime.now()
    if _fx_cache['fetched_at'] and (now - _fx_cache['fetched_at']) < timedelta(hours=1):
        return _fx_cache
    try:
        resp = requests.get(FX_API_URL, timeout=5)
        resp.raise_for_status()
        body = resp.json()
        # Walk the configured field path
        rate = body
        for key in FX_FIELD:
            rate = rate[key]
        _fx_cache['rate']       = float(rate)
        _fx_cache['date']       = body.get('date', str(now.date()))
        _fx_cache['source']     = 'live'
        _fx_cache['fetched_at'] = now
    except Exception:
        _fx_cache['source']     = 'fallback'
        _fx_cache['fetched_at'] = now   # don't hammer the API on repeated failures
    return _fx_cache

# ── Routes ────────────────────────────────────────────────────────────────────
@app.route('/')
def index():
    return send_file('sales_dashboard.html')


@app.route('/api/fx')
def api_fx():
    fx = get_fx_rate()
    return jsonify({
        'rate':   fx['rate'],
        'date':   fx['date'],
        'source': fx['source'],
    })


@app.route('/api/meta')
def api_meta():
    return jsonify({
        'years':        DATA['years'],
        'monthsInData': [[y, m] for y, m in DATA['months_in_data']],
        'regionNames':  DATA['region_names'],
    })


@app.route('/api/data')
def api_data():
    years       = [int(y) for y in request.args.get('years',       '').split(',') if y]
    months      = [int(m) for m in request.args.get('months',      '').split(',') if m]
    sellertypes = [s.strip() for s in request.args.get('sellertypes', '').split(',') if s.strip()]

    if not years or not months:
        return jsonify({'ranked': [], 'usdToIdr': _fx_cache['rate']})

    fx = get_fx_rate()
    usd_to_idr      = fx['rate']
    year_set        = set(years)
    month_set       = set(months)
    sellertype_set  = set(sellertypes) if sellertypes else None   # None = all types
    all_regions     = sorted(DATA['region_names'].keys())

    # Initialise per-region buckets (including EA / Premier splits)
    subm_twns         = {r: 0.0 for r in all_regions}
    inf_twns          = {r: 0.0 for r in all_regions}
    ea_twns           = {r: 0.0 for r in all_regions}
    premier_twns      = {r: 0.0 for r in all_regions}
    ea_subm_twns      = {r: 0.0 for r in all_regions}
    premier_subm_twns = {r: 0.0 for r in all_regions}
    case_subm         = {r: 0   for r in all_regions}
    case_inf          = {r: 0   for r in all_regions}
    target            = {r: 0.0 for r in all_regions}

    # Aggregate OUTPUT rows
    for row in DATA['output_rows']:
        if row['year']       not in year_set:                          continue
        if row['month']      not in month_set:                         continue
        if row['regionCode'] not in subm_twns:                         continue
        if sellertype_set and row['sellerType'] not in sellertype_set: continue

        twns_idr = row['twns'] * usd_to_idr if row['currency'] == 'USD' else row['twns']

        subm_twns[row['regionCode']] += twns_idr
        case_subm[row['regionCode']] += 1

        if row['sellerType'] == 'EA':
            ea_subm_twns[row['regionCode']] += twns_idr
        elif row['sellerType'] == 'Premier':
            premier_subm_twns[row['regionCode']] += twns_idr

        if row['status'] == 'Inforce':
            inf_twns[row['regionCode']] += twns_idr
            case_inf[row['regionCode']] += 1
            if row['sellerType'] == 'EA':
                ea_twns[row['regionCode']] += twns_idr
            elif row['sellerType'] == 'Premier':
                premier_twns[row['regionCode']] += twns_idr

    # Aggregate targets (target is not split by seller type)
    for year in years:
        for month in months:
            monthly_targets = DATA['target_data'].get(month, {})
            for region in all_regions:
                fa_counts = DATA['fa_counts'].get(region, {})
                for level, count in fa_counts.items():
                    target[region] += count * monthly_targets.get(level, 0)

    # Rank by budget achievement (highest → lowest)
    ranked = sorted(
        [
            {
                'code':        r,
                'name':        DATA['region_names'][r],
                'submTwns':    subm_twns[r],
                'infTwns':     inf_twns[r],
                'eaInfTwns':      ea_twns[r],
                'premierInfTwns': premier_twns[r],
                'eaSubmTwns':     ea_subm_twns[r],
                'premierSubmTwns': premier_subm_twns[r],
                'caseSubm':    case_subm[r],
                'caseInf':     case_inf[r],
                'target':      target[r],
                'achievement': inf_twns[r] / target[r] if target[r] > 0 else 0,
            }
            for r in all_regions
        ],
        key=lambda x: x['achievement'],
        reverse=True,
    )

    return jsonify({'ranked': ranked, 'usdToIdr': usd_to_idr})


@app.route('/api/quadrant')
def api_quadrant():
    years    = [int(y) for y in request.args.get('years',    '').split(',') if y]
    months   = [int(m) for m in request.args.get('months',   '').split(',') if m]
    regions  = [r.strip() for r in request.args.get('regions',  '').split(',') if r.strip()]
    sellertypes = [s.strip() for s in request.args.get('sellertypes', '').split(',') if s.strip()]

    if not years or not months or not regions:
        return jsonify({'branches': [], 'medianX': 0, 'medianY': 0})

    fx              = get_fx_rate()
    usd_to_idr      = fx['rate']
    year_set        = set(years)
    month_set       = set(months)
    region_set      = set(regions)
    sellertype_set  = set(sellertypes) if sellertypes else None

    # Aggregate per (regionCode, branchCode)
    branch_data = {}

    for row in DATA['output_rows']:
        if row['year']       not in year_set:                          continue
        if row['month']      not in month_set:                         continue
        if row['regionCode'] not in region_set:                        continue
        if sellertype_set and row['sellerType'] not in sellertype_set: continue

        key = (row['regionCode'], row['branchCode'])
        if key not in branch_data:
            branch_data[key] = {
                'branchCode':  row['branchCode'],
                'branchName':  row['branchName'],
                'regionCode':  row['regionCode'],
                'regionName':  row['regionName'],
                'twnsInforce': 0.0,
                'caseInforce': 0,
                'activeFAs':   set(),
                'fas':         {},
            }

        bd  = branch_data[key]
        fa  = row['faCode']

        if fa not in bd['fas']:
            bd['fas'][fa] = {
                'name':        row['faName'],
                'level':       row['faLevel'],
                'twnsInforce': 0.0,
                'caseInforce': 0,
            }

        if row['status'] == 'Inforce':
            twns_idr = row['twns'] * usd_to_idr if row['currency'] == 'USD' else row['twns']
            bd['twnsInforce']            += twns_idr
            bd['caseInforce']            += 1
            bd['activeFAs'].add(fa)
            bd['fas'][fa]['twnsInforce'] += twns_idr
            bd['fas'][fa]['caseInforce'] += 1

    def median(vals):
        s = sorted(vals)
        n = len(s)
        if n == 0: return 0
        return (s[n // 2 - 1] + s[n // 2]) / 2 if n % 2 == 0 else s[n // 2]

    result = []
    for (rc, bc), bd in sorted(branch_data.items()):
        active_count = len(bd['activeFAs'])
        case_inf     = bd['caseInforce']
        twns_inf     = bd['twnsInforce']

        avg_case_size = twns_inf / case_inf     if case_inf     > 0 else 0   # X
        avg_case      = case_inf / active_count if active_count > 0 else 0   # Y

        fas_list = sorted(
            [
                {
                    'code':   str(fa_code),
                    'name':   fi['name'],
                    'level':  fi['level'],
                    'twns':   fi['twnsInforce'],
                    'cases':  fi['caseInforce'],
                    'active': fa_code in bd['activeFAs'],
                }
                for fa_code, fi in bd['fas'].items()
            ],
            key=lambda x: x['twns'],
            reverse=True,
        )

        total_fa_count = sum(DATA['fa_counts'].get(rc, {}).values())

        result.append({
            'branchCode':    bc,
            'branchName':    bd['branchName'],
            'regionCode':    rc,
            'regionName':    bd['regionName'],
            'twnsInforce':   twns_inf,
            'caseInforce':   case_inf,
            'activeFACount': active_count,
            'totalFACount':  total_fa_count,
            'avgCaseSize':   avg_case_size,   # X
            'avgCase':       avg_case,         # Y
            'fas':           fas_list,
        })

    xs = [b['avgCaseSize'] for b in result if b['avgCaseSize'] > 0]
    ys = [b['avgCase']     for b in result if b['avgCase']     > 0]

    return jsonify({
        'branches': result,
        'medianX':  median(xs),
        'medianY':  median(ys),
    })


@app.route('/api/products')
def api_products():
    years       = [int(y) for y in request.args.get('years',   '').split(',') if y]
    months      = [int(m) for m in request.args.get('months',  '').split(',') if m]
    regions     = [r.strip() for r in request.args.get('regions', '').split(',') if r.strip()]
    sellertypes = [s.strip() for s in request.args.get('sellertypes', '').split(',') if s.strip()]

    if not years or not months:
        return jsonify({'regions': []})

    fx              = get_fx_rate()
    usd_to_idr      = fx['rate']
    year_set        = set(years)
    month_set       = set(months)
    region_set      = set(regions) if regions else set(DATA['region_names'].keys())
    sellertype_set  = set(sellertypes) if sellertypes else {'EA', 'Premier'}

    # product_data[region][seller_type][product_code] = {name, twns, cases}
    product_data = defaultdict(lambda: defaultdict(lambda: defaultdict(lambda: {'name': '', 'twns': 0.0, 'cases': 0})))

    for row in DATA['output_rows']:
        if row['year']       not in year_set:   continue
        if row['month']      not in month_set:  continue
        if row['regionCode'] not in region_set: continue
        if row['sellerType'] not in sellertype_set: continue
        if row['status']     != 'Inforce':      continue
        if not row['productCode']:              continue

        twns_idr = row['twns'] * usd_to_idr if row['currency'] == 'USD' else row['twns']
        p = product_data[row['regionCode']][row['sellerType']][row['productCode']]
        p['name']   = row['productName'] or row['productCode']
        p['twns']  += twns_idr
        p['cases'] += 1

    result = []
    for region_code in sorted(region_set):
        if region_code not in DATA['region_names']:
            continue
        segments = {}
        for st in sorted(sellertype_set):
            prods = product_data[region_code].get(st, {})
            total = sum(p['twns'] for p in prods.values())
            segments[st] = sorted(
                [
                    {
                        'code':  pc,
                        'name':  p['name'],
                        'twns':  p['twns'],
                        'cases': p['cases'],
                        'share': p['twns'] / total if total > 0 else 0,
                    }
                    for pc, p in prods.items()
                ],
                key=lambda x: x['twns'],
                reverse=True,
            )
        result.append({
            'code':     region_code,
            'name':     DATA['region_names'][region_code],
            'segments': segments,
        })

    return jsonify({'regions': result})


# ── RAG — config ─────────────────────────────────────────────────────────────
CHROMA_PATH     = os.path.join(os.path.dirname(__file__), 'chroma_db')
MTIME_FILE      = os.path.join(CHROMA_PATH, 'excel_mtime.txt')
COLLECTION_NAME = 'sales_data'
_ALWAYS_IDS_BASE = ['overview', 'monthly_totals', 'fa_ranking_overall',
                    'cross_sell_detail', 'region_comparison',
                    'branch_ranking', 'product_comparison',
                    'fa_products_overall']
ALWAYS_IDS       = None   # computed after DATA is loaded (includes per-month & per-region chunks)
TOP_K            = 15     # retrieved chunks per query

MONTH_NAMES = ['', 'January', 'February', 'March', 'April', 'May', 'June',
               'July', 'August', 'September', 'October', 'November', 'December']

_rag_col         = None   # ChromaDB collection
_rag_embed_model = None   # SentenceTransformer


# ── RAG — chunk builders ──────────────────────────────────────────────────────
def _build_chunks(data):
    rows     = data['output_rows']
    usd_rate = FX_FALLBACK   # use fallback at index-build time; retrieval is semantic

    def to_idr(r):
        return r['twns'] * usd_rate if r['currency'] == 'USD' else r['twns']

    # ── aggregate FA stats ────────────────────────────────────────────────────
    fa_info        = {}
    fa_twns        = defaultdict(float)
    fa_cases       = defaultdict(int)
    fa_month_twns  = defaultdict(lambda: defaultdict(float))
    fa_month_cases = defaultdict(lambda: defaultdict(int))
    fa_phc_prods   = defaultdict(lambda: defaultdict(set))

    for r in rows:
        fa  = r['faCode']
        phc = r['policyHolderCode']
        mo  = (r['year'], r['month'])
        if fa not in fa_info:
            fa_info[fa] = {
                'name': r['faName'], 'level': r['faLevel'],
                'sellerType': r['sellerType'], 'branch': r['branchName'],
                'region': r['regionName'], 'regionCode': r['regionCode'],
            }
        if r['status'] == 'Inforce':
            twns = to_idr(r)
            fa_twns[fa]               += twns
            fa_cases[fa]              += 1
            fa_month_twns[fa][mo]     += twns
            fa_month_cases[fa][mo]    += 1
            fa_phc_prods[fa][phc].add(r['productCode'])

    fa_cross = {fa: sum(1 for prods in phc_d.values() if len(prods) >= 2)
                for fa, phc_d in fa_phc_prods.items()}

    # ── aggregate region+month stats ──────────────────────────────────────────
    reg_mo = defaultdict(lambda: {
        'inforce_twns': 0.0, 'inforce_cases': 0, 'subm_twns': 0.0,
        'ea_twns': 0.0, 'ea_cases': 0, 'premier_twns': 0.0, 'premier_cases': 0,
    })
    for r in rows:
        key  = (r['regionCode'], r['regionName'], r['year'], r['month'])
        twns = to_idr(r)
        reg_mo[key]['subm_twns'] += twns
        if r['status'] == 'Inforce':
            reg_mo[key]['inforce_twns']  += twns
            reg_mo[key]['inforce_cases'] += 1
            if r['sellerType'] == 'EA':
                reg_mo[key]['ea_twns']  += twns
                reg_mo[key]['ea_cases'] += 1
            elif r['sellerType'] == 'Premier':
                reg_mo[key]['premier_twns']  += twns
                reg_mo[key]['premier_cases'] += 1

    # ── aggregate branch stats ────────────────────────────────────────────────
    branch_agg = {}
    for r in rows:
        key = (r['regionCode'], r['branchCode'])
        if key not in branch_agg:
            branch_agg[key] = {
                'branchName': r['branchName'], 'regionCode': r['regionCode'],
                'regionName': r['regionName'], 'twns': 0.0, 'cases': 0, 'activeFAs': set(),
            }
        if r['status'] == 'Inforce':
            branch_agg[key]['twns']      += to_idr(r)
            branch_agg[key]['cases']     += 1
            branch_agg[key]['activeFAs'].add(r['faCode'])

    # ── aggregate product stats ───────────────────────────────────────────────
    prod_agg = defaultdict(lambda: {'twns': 0.0, 'cases': 0, 'name': ''})
    for r in rows:
        if r['status'] != 'Inforce' or not r['productCode']:
            continue
        pk = (r['regionCode'], r['sellerType'], r['productCode'])
        prod_agg[pk]['twns']  += to_idr(r)
        prod_agg[pk]['cases'] += 1
        prod_agg[pk]['name']   = r['productName'] or r['productCode']

    # ── aggregate FA × month × product stats ─────────────────────────────────
    fa_mo_prod = defaultdict(lambda: defaultdict(lambda: defaultdict(lambda: {'twns': 0.0, 'cases': 0, 'name': ''})))
    for r in rows:
        if r['status'] != 'Inforce' or not r['productCode']:
            continue
        fa_mo_prod[r['faCode']][(r['year'], r['month'])][r['productCode']]['twns']  += to_idr(r)
        fa_mo_prod[r['faCode']][(r['year'], r['month'])][r['productCode']]['cases'] += 1
        fa_mo_prod[r['faCode']][(r['year'], r['month'])][r['productCode']]['name']   = r['productName'] or r['productCode']

    # ── aggregate FA × product overall ───────────────────────────────────────
    fa_prod_overall = defaultdict(lambda: defaultdict(lambda: {'twns': 0.0, 'cases': 0, 'name': ''}))
    for fa, mo_data in fa_mo_prod.items():
        for mo, prods in mo_data.items():
            for pc, d in prods.items():
                fa_prod_overall[fa][pc]['twns']  += d['twns']
                fa_prod_overall[fa][pc]['cases'] += d['cases']
                fa_prod_overall[fa][pc]['name']   = d['name']

    # ── aggregate monthly totals ──────────────────────────────────────────────
    mo_totals = defaultdict(lambda: {
        'inf_twns': 0.0, 'inf_cases': 0, 'subm_twns': 0.0, 'subm_cases': 0,
        'ea_twns': 0.0, 'ea_cases': 0, 'premier_twns': 0.0, 'premier_cases': 0,
    })
    for r in rows:
        mo  = (r['year'], r['month'])
        twns = to_idr(r)
        mo_totals[mo]['subm_twns']  += twns
        mo_totals[mo]['subm_cases'] += 1
        if r['status'] == 'Inforce':
            mo_totals[mo]['inf_twns']  += twns
            mo_totals[mo]['inf_cases'] += 1
            if r['sellerType'] == 'EA':
                mo_totals[mo]['ea_twns']  += twns
                mo_totals[mo]['ea_cases'] += 1
            elif r['sellerType'] == 'Premier':
                mo_totals[mo]['premier_twns']  += twns
                mo_totals[mo]['premier_cases'] += 1

    # ── pre-compute region totals (all months combined) ──────────────────────
    reg_total = defaultdict(lambda: {'twns': 0.0, 'cases': 0, 'subm_twns': 0.0,
                                     'ea_twns': 0.0, 'premier_twns': 0.0})
    for (rc, rn, yr, mo), d in reg_mo.items():
        reg_total[rc]['twns']        += d['inforce_twns']
        reg_total[rc]['cases']       += d['inforce_cases']
        reg_total[rc]['subm_twns']   += d['subm_twns']
        reg_total[rc]['ea_twns']     += d['ea_twns']
        reg_total[rc]['premier_twns'] += d['premier_twns']

    chunks = []

    # ── chunk: overview (always included) ────────────────────────────────────
    total_fa = sum(sum(v.values()) for v in data['fa_counts'].values())
    overview = (
        f"SALES DATA OVERVIEW\n"
        f"Regions: {', '.join(f'{c} ({n})' for c, n in data['region_names'].items())}\n"
        f"Products: LUSD=Great Legacy USD, LIDR=Great Legacy IDR, WIDR=Great Wealth IDR\n"
        f"Seller Types: EA (Employee Agent), Premier\n"
        f"Total submitted policies: {len(rows)}\n"
        f"Total FAs (all regions): {total_fa}\n"
        f"FA counts by region: {', '.join(f'{rc}: {sum(v.values())}' for rc, v in data['fa_counts'].items())}\n"
        f"Cross-sell definition: same FA sells ≥2 products to same policy holder\n"
        f"Total cross-sells: {sum(fa_cross.values())}"
    )
    chunks.append({'id': 'overview', 'text': overview})

    # ── chunk: monthly totals (always included) ───────────────────────────────
    lines = ['MONTHLY TOTALS']
    grand_twns = 0.0; grand_cases = 0
    for (yr, mo) in sorted(mo_totals):
        t  = mo_totals[(yr, mo)]
        ir = t['inf_twns'] / t['subm_twns'] * 100 if t['subm_twns'] else 0
        lines.append(
            f"{MONTH_NAMES[mo]} {yr}: "
            f"Inforce IDR {t['inf_twns']/1e9:.4f}B ({t['inf_cases']} cases) | "
            f"Submission IDR {t['subm_twns']/1e9:.4f}B ({t['subm_cases']} cases) | "
            f"Inforce Rate {ir:.1f}% | "
            f"EA IDR {t['ea_twns']/1e9:.4f}B ({t['ea_cases']} cases) | "
            f"Premier IDR {t['premier_twns']/1e9:.4f}B ({t['premier_cases']} cases)"
        )
        grand_twns  += t['inf_twns']
        grand_cases += t['inf_cases']
    lines.append(f"Grand Total Inforce: IDR {grand_twns/1e9:.4f}B ({grand_cases} cases)")
    grand_ir = grand_twns / sum(mo_totals[k]['subm_twns'] for k in mo_totals) * 100 if mo_totals else 0
    lines.append(f"Overall Inforce Rate: {grand_ir:.1f}%")
    chunks.append({'id': 'monthly_totals', 'text': '\n'.join(lines)})

    # ── chunk: FA ranking overall (always included) ───────────────────────────
    lines = ['FA RANKING — ALL MONTHS COMBINED (by Inforce TWNS)']
    for rank, (fa, twns) in enumerate(sorted(fa_twns.items(), key=lambda x: -x[1]), 1):
        info  = fa_info[fa]
        cross = fa_cross.get(fa, 0)
        lines.append(
            f"#{rank} FA {fa} ({info['name']}) [{info['sellerType']}, {info['level']}, "
            f"{info['branch']}, {info['region']} ({info['regionCode']})]: "
            f"IDR {twns/1e9:.3f}B | {fa_cases[fa]} cases | {cross} cross-sell(s)"
        )
    lines.append(f"\nFA ranking by cases:")
    for rank, (fa, cnt) in enumerate(sorted(fa_cases.items(), key=lambda x: -x[1]), 1):
        info = fa_info[fa]
        lines.append(f"  #{rank} FA {fa} ({info['name']}): {cnt} cases")
    chunks.append({'id': 'fa_ranking_overall', 'text': '\n'.join(lines)})

    # ── chunk: FA ranking per month (one per month, retrievable) ─────────────
    all_months = sorted({mo for fa_d in fa_month_twns.values() for mo in fa_d})
    for (yr, mo) in all_months:
        lines = [f'FA RANKING — {MONTH_NAMES[mo].upper()} {yr} (by Inforce TWNS)']
        month_fas = [(fa, fa_month_twns[fa][(yr, mo)]) for fa in fa_info if (yr, mo) in fa_month_twns[fa]]
        for rank, (fa, twns) in enumerate(sorted(month_fas, key=lambda x: -x[1]), 1):
            info  = fa_info[fa]
            cases = fa_month_cases[fa].get((yr, mo), 0)
            lines.append(
                f"#{rank} FA {fa} ({info['name']}) [{info['sellerType']}, {info['level']}, "
                f"{info['branch']}, {info['region']} ({info['regionCode']})]: "
                f"IDR {twns/1e9:.3f}B | {cases} cases"
            )
        no_inforce = [fa for fa in fa_info if (yr, mo) not in fa_month_twns[fa]]
        if no_inforce:
            lines.append(f"\nFAs with no inforce in {MONTH_NAMES[mo]} {yr}: "
                         + ', '.join(f"{fa} ({fa_info[fa]['name']})" for fa in no_inforce))
        chunks.append({'id': f'fa_ranking_{yr}_{mo}', 'text': '\n'.join(lines)})

    # ── chunk: cross-sell detail (always included) ────────────────────────────
    lines = ['CROSS-SELL DETAILS (same FA sells ≥2 products to same policy holder)']
    lines.append(f"Total cross-sells: {sum(fa_cross.values())}")
    has_cross = [(fa, cnt) for fa, cnt in fa_cross.items() if cnt > 0]
    if has_cross:
        lines.append('\nFAs WITH cross-sells:')
        for fa, cnt in sorted(has_cross, key=lambda x: -x[1]):
            info = fa_info[fa]
            lines.append(f"  FA {fa} ({info['name']}) [{info['sellerType']}, {info['region']} ({info['regionCode']})]: {cnt} cross-sell(s)")
            for phc, prods in fa_phc_prods[fa].items():
                if len(prods) >= 2:
                    lines.append(f"    - Policy holder {phc}: {' + '.join(sorted(prods))}")
    no_cross = [fa for fa in fa_info if fa_cross.get(fa, 0) == 0]
    if no_cross:
        lines.append('\nFAs with NO cross-sells: ' + ', '.join(
            f"{fa} ({fa_info[fa]['name']})" for fa in no_cross))
    chunks.append({'id': 'cross_sell_detail', 'text': '\n'.join(lines)})

    # ── chunk: region comparison (always included) ────────────────────────────
    lines = ['REGION PERFORMANCE COMPARISON (all months combined, ranked by Inforce TWNS)']
    sorted_regions = sorted(reg_total.items(), key=lambda x: -x[1]['twns'])
    for rank, (rc, rt) in enumerate(sorted_regions, 1):
        rn = data['region_names'].get(rc, rc)
        ir = rt['twns'] / rt['subm_twns'] * 100 if rt['subm_twns'] else 0
        ea_pct = rt['ea_twns'] / rt['twns'] * 100 if rt['twns'] else 0
        pr_pct = rt['premier_twns'] / rt['twns'] * 100 if rt['twns'] else 0
        lines.append(
            f"#{rank} Region {rc} ({rn}): IDR {rt['twns']/1e9:.3f}B | {rt['cases']} cases | "
            f"Inforce Rate {ir:.1f}% | EA {ea_pct:.0f}% / Premier {pr_pct:.0f}%"
        )
        for (r2, rn2, yr, mo), d in sorted(reg_mo.items()):
            if r2 != rc:
                continue
            lines.append(
                f"  {MONTH_NAMES[mo]} {yr}: IDR {d['inforce_twns']/1e9:.3f}B ({d['inforce_cases']} cases)"
            )
    # growth comparison across months
    months_sorted = sorted(mo_totals.keys())
    if len(months_sorted) >= 2:
        (y1, m1), (y2, m2) = months_sorted[0], months_sorted[1]
        lines.append(f"\nRegion growth {MONTH_NAMES[m1]}→{MONTH_NAMES[m2]}:")
        for rc, rn in data['region_names'].items():
            t1 = reg_mo.get((rc, rn, y1, m1), {}).get('inforce_twns', 0)
            t2 = reg_mo.get((rc, rn, y2, m2), {}).get('inforce_twns', 0)
            if t1 > 0:
                growth = (t2 - t1) / t1 * 100
                lines.append(f"  {rc} ({rn}): {'+' if growth >= 0 else ''}{growth:.1f}%  "
                             f"({MONTH_NAMES[m1]}: IDR {t1/1e9:.3f}B → {MONTH_NAMES[m2]}: IDR {t2/1e9:.3f}B)")
    chunks.append({'id': 'region_comparison', 'text': '\n'.join(lines)})

    # ── chunk: branch ranking (retrievable) ───────────────────────────────────
    lines = ['BRANCH RANKING — ALL BRANCHES (by Inforce TWNS)']
    sorted_branches = sorted(branch_agg.items(), key=lambda x: -x[1]['twns'])
    for rank, ((rc, bc), bd) in enumerate(sorted_branches, 1):
        active        = len(bd['activeFAs'])
        avg_case_size = bd['twns'] / bd['cases'] if bd['cases'] > 0 else 0
        avg_case      = bd['cases'] / active     if active > 0      else 0
        lines.append(
            f"#{rank} Branch {bc} ({bd['branchName']}), Region {rc} ({bd['regionName']}): "
            f"IDR {bd['twns']/1e9:.3f}B | {bd['cases']} cases | "
            f"{active} active FAs | Avg Case Size IDR {avg_case_size/1e6:.1f}M | Avg Cases/FA {avg_case:.2f}"
        )
    chunks.append({'id': 'branch_ranking', 'text': '\n'.join(lines)})

    # ── chunk: product comparison (retrievable) ───────────────────────────────
    prod_by_code = defaultdict(lambda: {'twns': 0.0, 'cases': 0, 'name': '',
                                         'ea_twns': 0.0, 'premier_twns': 0.0, 'regions': defaultdict(float)})
    for (rc, st, pc), d in prod_agg.items():
        prod_by_code[pc]['twns']    += d['twns']
        prod_by_code[pc]['cases']   += d['cases']
        prod_by_code[pc]['name']     = d['name']
        prod_by_code[pc]['regions'][rc] += d['twns']
        if st == 'EA':
            prod_by_code[pc]['ea_twns'] += d['twns']
        elif st == 'Premier':
            prod_by_code[pc]['premier_twns'] += d['twns']
    lines = ['PRODUCT COMPARISON ACROSS ALL REGIONS (Inforce only)']
    for pc, pd in sorted(prod_by_code.items(), key=lambda x: -x[1]['twns']):
        ea_pct = pd['ea_twns'] / pd['twns'] * 100 if pd['twns'] else 0
        pr_pct = pd['premier_twns'] / pd['twns'] * 100 if pd['twns'] else 0
        lines.append(
            f"{pd['name']} ({pc}): Total IDR {pd['twns']/1e9:.3f}B | {pd['cases']} cases | "
            f"EA {ea_pct:.0f}% / Premier {pr_pct:.0f}%"
        )
        for rc, twns in sorted(pd['regions'].items(), key=lambda x: -x[1]):
            rn = data['region_names'].get(rc, rc)
            lines.append(f"  Region {rc} ({rn}): IDR {twns/1e9:.3f}B")
    chunks.append({'id': 'product_comparison', 'text': '\n'.join(lines)})

    # ── chunk: all FAs per region (one per region, retrievable) ──────────────
    fa_by_region = defaultdict(list)
    for fa, info in fa_info.items():
        fa_by_region[info['regionCode']].append(fa)

    for rc, fa_list in sorted(fa_by_region.items()):
        rn    = data['region_names'].get(rc, rc)
        lines = [f'ALL FAs IN REGION {rc} ({rn})']
        total_reg_fa  = sum(data['fa_counts'].get(rc, {}).values())
        active_in_reg = [fa for fa in fa_list if fa_twns[fa] > 0]
        lines.append(f"Total FAs (SELLER sheet): {total_reg_fa} | FAs with inforce: {len(active_in_reg)}")
        lines.append('\nFAs with inforce cases (ranked by TWNS):')
        for fa in sorted(fa_list, key=lambda x: -fa_twns[x]):
            info  = fa_info[fa]
            cross = fa_cross.get(fa, 0)
            if fa_twns[fa] > 0:
                lines.append(
                    f"  FA {fa} ({info['name']}) [{info['sellerType']}, {info['level']}, {info['branch']}]: "
                    f"IDR {fa_twns[fa]/1e9:.3f}B | {fa_cases[fa]} cases | {cross} cross-sell(s)"
                )
            else:
                lines.append(f"  FA {fa} ({info['name']}) [{info['sellerType']}, {info['level']}, {info['branch']}]: no inforce cases")
        chunks.append({'id': f'region_{rc}_fas', 'text': '\n'.join(lines)})

    # ── chunk: FA product breakdown overall (always included) ────────────────
    lines = ['FA TOP PRODUCTS — ALL MONTHS COMBINED (Inforce only, ranked by TWNS)']
    for fa in sorted(fa_prod_overall, key=lambda x: -fa_twns[x]):
        info  = fa_info[fa]
        prods = fa_prod_overall[fa]
        if not prods:
            continue
        lines.append(
            f"FA {fa} ({info['name']}) [{info['sellerType']}, {info['region']} ({info['regionCode']})]:"
        )
        for rank, (pc, d) in enumerate(sorted(prods.items(), key=lambda x: -x[1]['twns']), 1):
            lines.append(f"  #{rank} {d['name']} ({pc}): IDR {d['twns']/1e9:.3f}B | {d['cases']} cases")
    chunks.append({'id': 'fa_products_overall', 'text': '\n'.join(lines)})

    # ── chunk: FA product breakdown per month (one per month, always included) ─
    for (yr, mo) in sorted({mo for fa_d in fa_mo_prod.values() for mo in fa_d}):
        lines = [f'FA TOP PRODUCTS — {MONTH_NAMES[mo].upper()} {yr} (Inforce only, ranked by TWNS)']
        for fa in sorted(fa_mo_prod, key=lambda x: -fa_month_twns[x].get((yr, mo), 0)):
            if (yr, mo) not in fa_mo_prod[fa]:
                continue
            info  = fa_info[fa]
            prods = fa_mo_prod[fa][(yr, mo)]
            lines.append(
                f"FA {fa} ({info['name']}) [{info['sellerType']}, {info['region']} ({info['regionCode']})]:"
            )
            for rank, (pc, d) in enumerate(sorted(prods.items(), key=lambda x: -x[1]['twns']), 1):
                lines.append(f"  #{rank} {d['name']} ({pc}): IDR {d['twns']/1e9:.3f}B | {d['cases']} cases")
        chunks.append({'id': f'fa_products_{yr}_{mo}', 'text': '\n'.join(lines)})

    # ── chunk: one per FA (retrievable, for individual FA lookups) ────────────
    for fa, info in fa_info.items():
        monthly = '\n'.join(
            f"  {MONTH_NAMES[mo]} {yr}: IDR {fa_month_twns[fa][(yr,mo)]/1e9:.3f}B | {fa_month_cases[fa][(yr,mo)]} cases"
            for yr, mo in sorted(fa_month_twns[fa])
        )
        cross = fa_cross.get(fa, 0)
        if fa_twns[fa] > 0:
            text = (
                f"FA {fa} ({info['name']}) [{info['sellerType']}, {info['level']}, "
                f"{info['branch']}, {info['region']} ({info['regionCode']})]\n"
                f"Total Inforce TWNS: IDR {fa_twns[fa]/1e9:.3f}B | Total Cases: {fa_cases[fa]}\n"
                f"Cross-sells: {cross}\n"
                f"Monthly breakdown:\n{monthly}"
            )
        else:
            text = (
                f"FA {fa} ({info['name']}) [{info['sellerType']}, {info['level']}, "
                f"{info['branch']}, {info['region']} ({info['regionCode']})]\n"
                f"No inforce cases."
            )
        chunks.append({'id': f'fa_{fa}', 'text': text})

    # ── chunk: one per region+month (retrievable) ─────────────────────────────
    for (rc, rn, yr, mo), d in sorted(reg_mo.items()):
        ir = d['inforce_twns'] / d['subm_twns'] * 100 if d['subm_twns'] else 0
        text = (
            f"Region {rc} ({rn}), {MONTH_NAMES[mo]} {yr}\n"
            f"Inforce TWNS: IDR {d['inforce_twns']/1e9:.3f}B ({d['inforce_cases']} cases)\n"
            f"Submission TWNS: IDR {d['subm_twns']/1e9:.3f}B | Inforce Rate: {ir:.1f}%\n"
            f"EA: IDR {d['ea_twns']/1e9:.3f}B ({d['ea_cases']} cases)\n"
            f"Premier: IDR {d['premier_twns']/1e9:.3f}B ({d['premier_cases']} cases)"
        )
        chunks.append({'id': f'region_{rc}_{yr}_{mo}', 'text': text})

    # ── chunk: one per branch (retrievable) ───────────────────────────────────
    for (rc, bc), bd in sorted(branch_agg.items()):
        active        = len(bd['activeFAs'])
        avg_case_size = bd['twns'] / bd['cases'] if bd['cases'] > 0 else 0
        avg_case      = bd['cases'] / active     if active > 0      else 0
        text = (
            f"Branch {bc} ({bd['branchName']}), Region {rc} ({bd['regionName']})\n"
            f"Inforce TWNS: IDR {bd['twns']/1e9:.3f}B | Cases: {bd['cases']}\n"
            f"Active FAs: {active} | Avg Case Size: IDR {avg_case_size/1e6:.1f}M | Avg Cases per FA: {avg_case:.2f}"
        )
        chunks.append({'id': f'branch_{rc}_{bc}', 'text': text})

    # ── chunk: one per product+region+sellertype (retrievable) ────────────────
    for (rc, st, pc), d in sorted(prod_agg.items(), key=lambda x: -x[1]['twns']):
        rn   = data['region_names'].get(rc, rc)
        text = (
            f"Product {d['name']} ({pc}), {st}, Region {rc} ({rn})\n"
            f"Inforce TWNS: IDR {d['twns']/1e9:.3f}B | Cases: {d['cases']}"
        )
        chunks.append({'id': f'product_{rc}_{st}_{pc}', 'text': text})

    return chunks


# ── RAG — index build / load ──────────────────────────────────────────────────
def _build_or_load_index():
    import chromadb
    from fastembed import TextEmbedding

    os.makedirs(CHROMA_PATH, exist_ok=True)

    current_mtime = str(os.path.getmtime(EXCEL_PATH))
    stored_mtime  = ''
    if os.path.exists(MTIME_FILE):
        with open(MTIME_FILE) as f:
            stored_mtime = f.read().strip()

    client = chromadb.PersistentClient(path=CHROMA_PATH)
    embed  = TextEmbedding('sentence-transformers/all-MiniLM-L6-v2')

    if current_mtime == stored_mtime:
        try:
            col = client.get_collection(COLLECTION_NAME)
            print(f'[RAG] Loaded existing index ({col.count()} chunks)')
            return col, embed
        except Exception:
            pass   # collection missing — fall through to rebuild

    print('[RAG] Building index...')
    try:
        client.delete_collection(COLLECTION_NAME)
    except Exception:
        pass

    col    = client.create_collection(COLLECTION_NAME)
    chunks = _build_chunks(DATA)

    batch_size = 50
    for i in range(0, len(chunks), batch_size):
        batch      = chunks[i:i + batch_size]
        ids        = [c['id']   for c in batch]
        texts      = [c['text'] for c in batch]
        embeddings = [e.tolist() for e in embed.embed(texts)]
        col.add(ids=ids, documents=texts, embeddings=embeddings)

    with open(MTIME_FILE, 'w') as f:
        f.write(current_mtime)

    print(f'[RAG] Index built: {len(chunks)} chunks')
    return col, embed


_rag_col, _rag_embed_model = _build_or_load_index()

ALWAYS_IDS = (
    _ALWAYS_IDS_BASE
    + [f'fa_ranking_{yr}_{mo}'  for yr, mo in DATA['months_in_data']]
    + [f'fa_products_{yr}_{mo}' for yr, mo in DATA['months_in_data']]
    + [f'region_{rc}_fas'       for rc in DATA['region_names']]
)


# ── Chatbot ───────────────────────────────────────────────────────────────────
@app.route('/api/chat', methods=['POST'])
def api_chat():
    if not GROQ_AVAILABLE:
        return jsonify({'error': 'groq package not installed. Run: pip install groq'}), 500
    if not GROQ_API_KEY:
        return jsonify({'error': 'GROQ_API_KEY environment variable not set.'}), 500

    body    = request.json or {}
    message = body.get('message', '').strip()
    history = body.get('history', [])

    if not message:
        return jsonify({'error': 'Empty message'}), 400

    # Retrieve relevant chunks via semantic search
    q_vec     = next(_rag_embed_model.embed([message])).tolist()
    results   = _rag_col.query(query_embeddings=[q_vec], n_results=TOP_K)
    retrieved = results['documents'][0]

    # Always include overview + monthly_totals regardless of query
    always = _rag_col.get(ids=ALWAYS_IDS)['documents']
    seen   = set(always)
    context_chunks = always + [c for c in retrieved if c not in seen]
    context = '\n\n---\n\n'.join(context_chunks)

    system = (
        'You are a sales analytics assistant for an Indonesian insurance company. '
        'Answer questions based strictly on the data below. Be concise and specific. '
        'Format IDR amounts as X.XX B (billions) or X.XX M (millions). '
        'If a question cannot be answered from the data, say so clearly.\n\n'
        + context
    )

    messages = [{'role': m['role'], 'content': m['content']} for m in history]
    messages.append({'role': 'user', 'content': message})

    def generate():
        try:
            client = _Groq(api_key=GROQ_API_KEY)
            stream = client.chat.completions.create(
                model=GROQ_MODEL,
                messages=[{'role': 'system', 'content': system}] + messages,
                max_tokens=1024,
                stream=True,
            )
            for chunk in stream:
                delta = chunk.choices[0].delta.content or ''
                if delta:
                    yield f'data: {json.dumps({"delta": delta})}\n\n'
            yield 'data: [DONE]\n\n'
        except Exception as e:
            yield f'data: {json.dumps({"error": str(e)})}\n\n'

    return Response(stream_with_context(generate()), mimetype='text/event-stream',
                    headers={'X-Accel-Buffering': 'no', 'Cache-Control': 'no-cache'})


if __name__ == '__main__':
    print("Starting Sales Dashboard at http://localhost:5000")
    app.run(debug=True, port=5000)

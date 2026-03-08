from flask import Flask, render_template, request, jsonify, send_file
from scipy.optimize import brentq
import math
import io
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

app = Flask(__name__)

# ─── Production schedule (% of mineable reserves per year) ───────────────────
# Standard 15-year gold mine ramp-up → plateau → wind-down
PRODUCTION_SCHEDULE_15YR = {
    1:  0.0,   # construction, no ore
    2:  2.0,
    3:  4.0,
    4:  6.0,
    5:  8.0,
    6:  8.5,
    7:  8.5,
    8:  8.5,
    9:  8.5,
    10: 8.5,
    11: 8.5,
    12: 8.0,
    13: 7.0,
    14: 7.0,
    15: 7.0,
    16: 0.0,   # post-closure — performance security returned
}

# Performance security renewal and return years
PERF_SECURITY_RENEWAL_YEARS = {6, 11}   # new installment paid, previous returned (net zero)
PERF_SECURITY_RETURN_YEAR   = 16        # final return after mine closure


def calculate_cashflow(params: dict) -> dict:
    """
    Computes the complete 16-period cash-flow model for a gold mine and
    returns all intermediate values plus summary statistics (NPV, IRR, etc.).

    All monetary inputs/outputs are in Indian Rupees (Rs).
    """
    # ── Unpack inputs ──────────────────────────────────────────────────────────
    sale_price          = float(params['sale_price'])          # Rs / kg gold
    cost_per_ton        = float(params['cost_per_ton'])        # Rs / ton ROM
    royalty_pct         = float(params['royalty_pct'])  / 100  # fraction of revenue
    dmf_pct             = float(params['dmf_pct'])      / 100  # fraction of royalty
    nmet_pct            = float(params['nmet_pct'])     / 100  # fraction of royalty
    bid_premium_pct     = float(params['bid_premium_pct']) / 100
    upfront_pct         = float(params['upfront_pct'])  / 100  # fraction of total gold value
    perf_security_pct   = float(params['perf_security_pct']) / 100
    geological_resource = float(params['geological_resource'])  # tons
    grade_gm            = float(params['grade_gm'])             # g / ton
    resource_recovery   = float(params['resource_recovery'])  / 100  # fraction
    mill_recovery       = float(params['mill_recovery'])       / 100
    stope_recovery      = float(params['stope_recovery'])      / 100
    capex_yr1           = float(params['capex_yr1']) * 1e7     # Cr → Rs
    capex_yr2           = float(params['capex_yr2']) * 1e7     # Cr → Rs
    discount_rate       = float(params['discount_rate'])  / 100
    mine_name           = params.get('mine_name', 'MINE-A')

    # ── Derived base values ────────────────────────────────────────────────────
    grade_kg              = grade_gm / 1000.0
    total_gold_kg         = geological_resource * grade_kg
    mineable_reserves     = geological_resource * resource_recovery
    total_gold_clean_kg   = mineable_reserves * stope_recovery * mill_recovery * grade_kg
    total_gold_value      = total_gold_kg * sale_price          # Rs

    # Theoretical (statutory) totals for summary display only
    upfront_total_rs      = total_gold_value * upfront_pct
    perf_security_total_rs= total_gold_value * perf_security_pct

    # Actual installment amounts used in cash-flow
    # (matches M-series models: advance = capex_yr1)
    upfront_advance           = capex_yr1
    perf_security_installment = capex_yr1

    # ── Year-by-year calculation ───────────────────────────────────────────────
    rows            = []
    cash_flows      = []
    cumulative_cf   = 0.0
    cumulative_dcf  = 0.0
    balance_geo     = geological_resource
    balance_mine    = mineable_reserves
    upfront_used    = False    # True once upfront advance fully absorbed

    for year in range(1, 17):
        prod_pct = PRODUCTION_SCHEDULE_15YR.get(year, 0.0)

        # ── Production volumes ────────────────────────────────────────────────
        annual_rom    = (prod_pct / 100.0) * mineable_reserves  if prod_pct > 0 else 0.0
        stope_rom     = annual_rom * stope_recovery
        processed_ore = stope_rom  * mill_recovery
        annual_gold   = processed_ore * grade_kg                 # kg

        if prod_pct > 0:
            balance_mine -= annual_rom
            balance_geo  -= (prod_pct / 100.0) * geological_resource

        # ── Revenue & levies ──────────────────────────────────────────────────
        value             = annual_gold * sale_price
        opex              = annual_rom  * cost_per_ton
        royalty           = royalty_pct * value
        nmet              = nmet_pct    * royalty
        dmf               = dmf_pct     * royalty
        calc_bid_premium  = bid_premium_pct * value

        # ── Year-specific cash items ──────────────────────────────────────────
        capex               = 0.0
        upfront_paid        = 0.0
        upfront_balance_val = 0.0
        perf_paid           = 0.0
        perf_returned       = 0.0
        adj_bid_premium     = calc_bid_premium  # default: full bid premium

        if year == 1:
            # Construction: pay CAPEX + advance on upfront + first perf security
            capex        = capex_yr1
            upfront_paid = upfront_advance
            perf_paid    = perf_security_installment
            adj_bid_premium     = 0.0
            upfront_balance_val = upfront_advance   # positive = advance held

        elif year == 2:
            # Second CAPEX + first production; upfront advance offsets bid premium
            capex = capex_yr2
            if calc_bid_premium <= upfront_advance:
                adj_bid_premium     = 0.0
                upfront_balance_val = upfront_advance - calc_bid_premium
            else:
                adj_bid_premium     = calc_bid_premium - upfront_advance
                upfront_balance_val = -(calc_bid_premium - upfront_advance)  # advance exhausted
            upfront_used = True

        else:
            # Year 3 onward: no CAPEX, full bid premium, performance security logic
            if year in PERF_SECURITY_RENEWAL_YEARS:
                perf_paid     = perf_security_installment
                perf_returned = perf_security_installment   # previous installment returned
            elif year == PERF_SECURITY_RETURN_YEAR:
                perf_returned = perf_security_installment   # final return

        # ── Net cash flow ─────────────────────────────────────────────────────
        cf = (value
              - opex
              - royalty
              - nmet
              - dmf
              - adj_bid_premium
              - capex
              - upfront_paid
              - perf_paid
              + perf_returned)

        cumulative_cf += cf
        discount_factor = 1.0 / (1.0 + discount_rate) ** year
        dcf              = cf * discount_factor
        cumulative_dcf  += dcf
        cash_flows.append(cf)

        rows.append({
            'year':             year,
            'balance_geo':      balance_geo,
            'balance_mine':     balance_mine,
            'prod_pct':         prod_pct,
            'annual_rom':       annual_rom,
            'stope_rom':        stope_rom,
            'processed_ore':    processed_ore,
            'annual_gold_kg':   annual_gold,
            'capex':            capex,
            'upfront_paid':     upfront_paid,
            'upfront_balance':  upfront_balance_val,
            'perf_paid':        perf_paid,
            'perf_returned':    perf_returned,
            'value':            value,
            'opex':             opex,
            'royalty':          royalty,
            'nmet':             nmet,
            'dmf':              dmf,
            'calc_bid_premium': calc_bid_premium,
            'adj_bid_premium':  adj_bid_premium,
            'cash_flow':        cf,
            'cumulative_cf':    cumulative_cf,
            'discount_factor':  discount_factor,
            'dcf':              dcf,
            'cumulative_dcf':   cumulative_dcf,
        })

    # ── IRR ───────────────────────────────────────────────────────────────────
    def npv_at_rate(r):
        return sum(cf / (1.0 + r) ** (i + 1) for i, cf in enumerate(cash_flows))

    irr = None
    try:
        if npv_at_rate(-0.99) * npv_at_rate(5.0) < 0:
            irr = brentq(npv_at_rate, -0.99, 5.0, xtol=1e-8)
    except Exception:
        pass

    # ── Summary ───────────────────────────────────────────────────────────────
    CR = 1e7   # 1 Crore = 10,000,000 Rs

    return {
        'mine_name':               mine_name,
        'rows':                    rows,
        'cash_flows_cr':           [cf / CR for cf in cash_flows],
        # Summary items (for the 14-row DOCX-style table)
        'sale_price':              sale_price,
        'cost_per_ton':            cost_per_ton,
        'geological_resource_mt':  geological_resource / 1e6,   # million tons
        'resource_recovery_pct':   resource_recovery * 100,
        'mill_recovery_pct':       mill_recovery * 100,
        'stope_recovery_pct':      stope_recovery * 100,
        'grade_gm':                grade_gm,
        'bid_premium_pct':         bid_premium_pct * 100,
        'capex_yr1_cr':            capex_yr1 / CR,
        'capex_yr2_cr':            capex_yr2 / CR,
        'capex_total_cr':          (capex_yr1 + capex_yr2) / CR,
        'upfront_total_rs':        upfront_total_rs,
        'upfront_total_cr':        upfront_total_rs / CR,
        'perf_security_total_rs':  perf_security_total_rs,
        'perf_security_total_cr':  perf_security_total_rs / CR,
        'total_gold_kg':           total_gold_kg,
        'mineable_reserves_mt':    mineable_reserves / 1e6,
        'total_gold_clean_kg':     total_gold_clean_kg,
        'cumulative_cf_cr':        cumulative_cf / CR,
        'npv_cr':                  cumulative_dcf / CR,
        'irr_pct':                 (irr * 100) if irr is not None else None,
        'discount_rate_pct':       discount_rate * 100,
        'royalty_pct':             royalty_pct * 100,
        'dmf_pct':                 dmf_pct * 100,
        'nmet_pct':                nmet_pct * 100,
        'upfront_pct':             upfront_pct * 100,
        'perf_security_pct':       perf_security_pct * 100,
    }


def fmt_cr(value, decimals=2):
    """Format a Crore value with Indian-style comma grouping."""
    if value is None:
        return 'N/A'
    return f"{value:,.{decimals}f}"

def fmt_rs(value):
    """Format a full Rupee value with Indian-style grouping."""
    if value is None:
        return 'N/A'
    return f"{value:,.0f}"


# ── Routes ─────────────────────────────────────────────────────────────────────

@app.route('/')
def index():
    # Default values matching M1 (Case 1 parameters from the DOCX)
    defaults = {
        'mine_name':          'MINE-A',
        'sale_price':         1_30_00_000,    # Rs 1.3 Cr / kg
        'cost_per_ton':       4000,
        'royalty_pct':        4.0,
        'dmf_pct':            10.0,
        'nmet_pct':           3.0,
        'bid_premium_pct':    65.3,
        'upfront_pct':        0.5,
        'perf_security_pct':  0.5,
        'geological_resource_mt': 113.52,   # million tons
        'grade_gm':           1.96,
        'resource_recovery':  70.0,
        'mill_recovery':      76.0,
        'stope_recovery':     85.0,
        'capex_yr1_cr':       500,
        'capex_yr2_cr':       500,
        'discount_rate':      10.0,
    }
    return render_template('index.html', defaults=defaults)


def _parse_params(f):
    """Extract and validate form fields into the params dict."""
    geo_mt = float(f.get('geological_resource_mt', 113.52))
    return {
        'mine_name':           f.get('mine_name', 'MINE-A'),
        'sale_price':          float(f.get('sale_price', 1_30_00_000)),
        'cost_per_ton':        float(f.get('cost_per_ton', 4000)),
        'royalty_pct':         float(f.get('royalty_pct', 4.0)),
        'dmf_pct':             float(f.get('dmf_pct', 10.0)),
        'nmet_pct':            float(f.get('nmet_pct', 3.0)),
        'bid_premium_pct':     float(f.get('bid_premium_pct', 65.3)),
        'upfront_pct':         float(f.get('upfront_pct', 0.5)),
        'perf_security_pct':   float(f.get('perf_security_pct', 0.5)),
        'geological_resource': geo_mt * 1e6,
        'grade_gm':            float(f.get('grade_gm', 1.96)),
        'resource_recovery':   float(f.get('resource_recovery', 70.0)),
        'mill_recovery':       float(f.get('mill_recovery', 76.0)),
        'stope_recovery':      float(f.get('stope_recovery', 85.0)),
        'capex_yr1':           float(f.get('capex_yr1_cr', 500)),
        'capex_yr2':           float(f.get('capex_yr2_cr', 500)),
        'discount_rate':       float(f.get('discount_rate', 10.0)),
    }


@app.route('/calculate', methods=['POST'])
def calculate():
    params = _parse_params(request.form)
    result = calculate_cashflow(params)
    # to_dict(flat=False) gives {'key': ['value']} lists so the template
    # {% for v in values %} iterates correctly (not over string characters)
    form_data = request.form.to_dict(flat=False)
    return render_template('result.html', r=result, fmt_cr=fmt_cr,
                           fmt_rs=fmt_rs, form_data=form_data)


@app.route('/download', methods=['POST'])
def download():
    params = _parse_params(request.form)
    result = calculate_cashflow(params)
    buf = build_excel(result)
    safe_name = result['mine_name'].replace(' ', '_').replace('/', '-')
    filename = f"Economic_Assessment_{safe_name}_{date.today()}.xlsx"
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )


# ── Excel builder ──────────────────────────────────────────────────────────────

def build_excel(r: dict) -> io.BytesIO:
    """Build a formatted .xlsx workbook from the calculation result dict."""

    CR = 1e7  # 1 Crore = 10,000,000 Rs

    # ── Shared style helpers ──────────────────────────────────────────────────
    DARK_BLUE  = '1A3A5C'
    GOLD       = 'C8A84B'
    LIGHT_BLUE = 'EAF0F8'
    ALT_ROW    = 'F7F9FC'
    OUTCOME_BG = 'FFFBE6'
    POS_GREEN  = '155724'
    NEG_RED    = '721C24'
    WHITE      = 'FFFFFF'
    GREY_TEXT  = '6B7A90'

    def fill(hex_color):
        return PatternFill('solid', fgColor=hex_color)

    def font(bold=False, color='000000', size=10, italic=False):
        return Font(bold=bold, color=color, size=size, italic=italic,
                    name='Calibri')

    def border_thin():
        s = Side(style='thin', color='D0D7E2')
        return Border(left=s, right=s, top=s, bottom=s)

    def border_medium_bottom():
        thin = Side(style='thin', color='D0D7E2')
        med  = Side(style='medium', color=DARK_BLUE)
        return Border(left=thin, right=thin, top=thin, bottom=med)

    def align(h='left', v='center', wrap=False):
        return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

    NUM_CR   = '#,##0.00'       # 2-decimal crore
    NUM_CR4  = '#,##0.0000'     # 4-decimal crore
    NUM_RS   = '#,##0'          # full rupees, no decimal
    NUM_PCT  = '0.00%'
    NUM_PLAIN= '#,##0.00'

    wb = Workbook()

    # ══════════════════════════════════════════════════════════════════════════
    # SHEET 1 — SUMMARY
    # ══════════════════════════════════════════════════════════════════════════
    ws1 = wb.active
    ws1.title = 'Summary'
    ws1.sheet_view.showGridLines = False
    ws1.column_dimensions['A'].width = 6
    ws1.column_dimensions['B'].width = 58
    ws1.column_dimensions['C'].width = 42

    def s1_header(row_num, text):
        """Dark-blue section header spanning B:C."""
        cell = ws1.cell(row=row_num, column=2, value=text)
        cell.font      = font(bold=True, color=WHITE, size=11)
        cell.fill      = fill(DARK_BLUE)
        cell.alignment = align('left', 'center')
        cell.border    = border_thin()
        ws1.merge_cells(start_row=row_num, start_column=2,
                        end_row=row_num,   end_column=3)
        ws1.row_dimensions[row_num].height = 22

    def s1_row(row_num, sno, label, value, outcome=False, positive=None):
        """One data row: [sno | label | value]."""
        c_sno   = ws1.cell(row=row_num, column=1, value=sno)
        c_label = ws1.cell(row=row_num, column=2, value=label)
        c_val   = ws1.cell(row=row_num, column=3, value=value)

        bg = fill(OUTCOME_BG) if outcome else (
             fill(ALT_ROW)    if row_num % 2 == 0 else fill(WHITE))

        val_color = WHITE if outcome else '1E2533'
        if outcome and positive is True:
            val_color = POS_GREEN
        elif outcome and positive is False:
            val_color = NEG_RED

        for c in (c_sno, c_label, c_val):
            c.fill   = bg
            c.border = border_thin()
            c.alignment = align('left', 'center', wrap=True)

        c_sno.font   = font(color=GREY_TEXT, size=9)
        c_label.font = font(bold=outcome, size=10)
        c_val.font   = font(bold=outcome, color=val_color, size=10)
        c_val.alignment = align('right', 'center')
        ws1.row_dimensions[row_num].height = 20

    # ── Title ────────────────────────────────────────────────────────────────
    ws1.merge_cells('A1:C1')
    t = ws1.cell(row=1, column=1,
                 value=f'ECONOMIC ASSESSMENT — {r["mine_name"].upper()}')
    t.font      = font(bold=True, color=WHITE, size=14)
    t.fill      = fill(DARK_BLUE)
    t.alignment = align('center', 'center')
    ws1.row_dimensions[1].height = 36

    ws1.merge_cells('A2:C2')
    sub = ws1.cell(row=2, column=1,
                   value=f'15-Year Cash Flow Result Sheet  |  Generated: {date.today()}')
    sub.font      = font(color=GOLD, size=10, italic=True)
    sub.fill      = fill(DARK_BLUE)
    sub.alignment = align('center', 'center')
    ws1.row_dimensions[2].height = 18

    # ── Column headers ───────────────────────────────────────────────────────
    for col, label in [(1, 'S.No.'), (2, 'Item'), (3, 'Value / Outcome')]:
        c = ws1.cell(row=3, column=col, value=label)
        c.font      = font(bold=True, color=DARK_BLUE, size=9)
        c.fill      = fill(LIGHT_BLUE)
        c.alignment = align('center' if col == 1 else 'left', 'center')
        c.border    = border_medium_bottom()
    ws1.row_dimensions[3].height = 20

    irr_val  = r['irr_pct']
    irr_str  = (f"{irr_val:.0f}%  ({irr_val:.2f}% exact)"
                if irr_val is not None else 'Not determinable')

    # ── 14 Summary rows ──────────────────────────────────────────────────────
    rows_data = [
        (1,  'Average sale price of gold',
              f"Rs {r['sale_price']:,.0f} per kg  "
              f"[Rs {r['sale_price']/1e7:.2f} Cr/kg]"),
        (2,  'Cost of mining & beneficiation per tonne of ROM',
              f"Rs {r['cost_per_ton']:,.0f} / tonne"),
        (3,  'Total quantum of geological resource',
              f"{r['geological_resource_mt']:.2f} Million MT  "
              f"[{r['geological_resource_mt']*1e6:,.0f} MT]"),
        (4,  '% recovery of mineable reserves from total geological resource',
              f"{r['resource_recovery_pct']:.0f}%"),
        (5,  '% recovery of saleable ore (clean ore) from Mineable reserve',
              f"{r['mill_recovery_pct']:.0f}%"),
        (6,  'Grade of gold ore',
              f"{r['grade_gm']} g/tonne (ppm)"),
        (7,  'Auction Bid Premium (offered)',
              f"{r['bid_premium_pct']:.1f}%"),
        (8,  'Life of mine',
              '15 years'),
        (9,  'Initial investment for mine & plant development',
              f"Rs {(r['capex_total_cr']*1e7):,.0f}  [{r['capex_total_cr']:.0f} Cr]  "
              f"(Yr1: {r['capex_yr1_cr']:.0f} Cr | Yr2: {r['capex_yr2_cr']:.0f} Cr)"),
        (10, 'Performance security (% of value of reassessed resources)',
              f"Rs {r['perf_security_total_rs']:,.0f}  [{r['perf_security_total_cr']:.2f} Cr]"),
        (11, 'Upfront payment (% of value of geological resources)',
              f"Rs {r['upfront_total_rs']:,.0f}  [{r['upfront_total_cr']:.2f} Cr]"),
        (12, 'Cumulative cash flow obtained',
              f"{r['cumulative_cf_cr']:.4f} Cr"),
        (13, f"NPV (@ {r['discount_rate_pct']:.0f}% discount rate)",
              f"{r['npv_cr']:.4f} Cr"),
        (14, 'IRR on above parameters', irr_str),
    ]

    for i, (sno, label, val) in enumerate(rows_data):
        row_num = 4 + i
        outcome  = sno in (12, 13, 14)
        positive = None
        if sno == 12: positive = r['cumulative_cf_cr'] >= 0
        if sno == 13: positive = r['npv_cr'] >= 0
        if sno == 14: positive = (irr_val or 0) >= r['discount_rate_pct']
        s1_row(row_num, sno, label, val, outcome=outcome, positive=positive)

    # ── Derived quantities ───────────────────────────────────────────────────
    s1_header(19, 'Derived Resource Quantities')
    derived = [
        ('A', 'Grade of ore (kg/tonne)',
               f"{r['grade_gm']/1000:.5f} kg/tonne"),
        ('B', 'Total gold metal contained in geological resource',
               f"{r['total_gold_kg']:,.2f} kg  [{r['total_gold_kg']/1000:.3f} MT]"),
        ('C', 'Mineable reserves',
               f"{r['mineable_reserves_mt']:.3f} Million MT"),
        ('D', 'Total gold in clean ore (after stope & mill recovery)',
               f"{r['total_gold_clean_kg']:,.2f} kg"),
    ]
    for j, (sno, label, val) in enumerate(derived):
        s1_row(20 + j, sno, label, val)

    # ── Statutory levy rates ─────────────────────────────────────────────────
    s1_header(25, 'Statutory Levy Rates Applied')
    levies = [
        ('i',   'Royalty rate',
                 f"{r['royalty_pct']:.1f}% of value of contained gold metal"),
        ('ii',  'DMF (District Mineral Foundation)',
                 f"{r['dmf_pct']:.0f}% of Royalty"),
        ('iii', 'NMET (National Mineral Exploration Trust)',
                 f"{r['nmet_pct']:.0f}% of Royalty"),
        ('iv',  'Upfront Payment',
                 f"{r['upfront_pct']:.1f}% of total value of geological gold resource"),
        ('v',   'Performance Security',
                 f"{r['perf_security_pct']:.1f}% of value of reassessed resources"),
        ('vi',  'Stope Recovery (mine efficiency)',
                 f"{r['stope_recovery_pct']:.0f}%"),
        ('vii', 'Discount Rate (NPV computation)',
                 f"{r['discount_rate_pct']:.1f}% per annum"),
    ]
    for j, (sno, label, val) in enumerate(levies):
        s1_row(26 + j, sno, label, val)

    # Gold top-border accent on row 1
    ws1.row_dimensions[1].height = 36

    # ══════════════════════════════════════════════════════════════════════════
    # SHEET 2 — CASH FLOW
    # ══════════════════════════════════════════════════════════════════════════
    ws2 = wb.create_sheet('Cash Flow')
    ws2.sheet_view.showGridLines = False

    CF_HEADERS = [
        ('Year',                    8),
        ('Production\n% Rate',      10),
        ('Annual ROM\n(Million MT)', 13),
        ('Stope ROM\n(Million MT)',  13),
        ('Processed\nOre (Mn MT)',   13),
        ('Annual Gold\n(kg)',        12),
        ('Revenue\n(Rs Cr)',         13),
        ('OpEx\n(Rs Cr)',            12),
        ('Royalty\n(Rs Cr)',         12),
        ('NMET\n(Rs Cr)',            10),
        ('DMF\n(Rs Cr)',             10),
        ('Bid Premium\nAdj. (Rs Cr)',14),
        ('CAPEX\n(Rs Cr)',           12),
        ('Upfront\nPaid (Rs Cr)',    13),
        ('Perf. Sec.\nNet (Rs Cr)',  13),
        ('Cash Flow\n(Rs Cr)',       14),
        ('Cum. CF\n(Rs Cr)',         14),
        ('Disc.\nFactor',            10),
        ('Disc. CF\n(Rs Cr)',        14),
        ('Cum. DCF\n(Rs Cr)',        14),
    ]

    # Title
    ws2.merge_cells(f'A1:{get_column_letter(len(CF_HEADERS))}1')
    t2 = ws2.cell(row=1, column=1,
                  value=f'YEAR-BY-YEAR CASH FLOW — {r["mine_name"].upper()}  '
                        f'(All monetary values in Rs Crores)')
    t2.font      = font(bold=True, color=WHITE, size=12)
    t2.fill      = fill(DARK_BLUE)
    t2.alignment = align('center', 'center')
    ws2.row_dimensions[1].height = 30

    # Column headers
    for col, (label, width) in enumerate(CF_HEADERS, start=1):
        c = ws2.cell(row=2, column=col, value=label)
        c.font      = font(bold=True, color=WHITE, size=8)
        c.fill      = fill(DARK_BLUE)
        c.alignment = align('center', 'center', wrap=True)
        c.border    = border_thin()
        ws2.column_dimensions[get_column_letter(col)].width = width
    ws2.row_dimensions[2].height = 36

    # Data rows
    for i, row in enumerate(r['rows']):
        excel_row = 3 + i
        perf_net  = row['perf_returned'] - row['perf_paid']
        is_yr1    = row['year'] == 1
        is_yr16   = row['year'] == 16

        row_bg = fill('FEF9EC') if is_yr1 else (
                 fill('F0F8F0') if is_yr16 else (
                 fill(ALT_ROW)  if i % 2 == 1 else fill(WHITE)))

        values = [
            row['year'],
            row['prod_pct'],
            row['annual_rom']    / 1e6,
            row['stope_rom']     / 1e6,
            row['processed_ore'] / 1e6,
            row['annual_gold_kg'],
            row['value']          / CR,
            row['opex']           / CR,
            row['royalty']        / CR,
            row['nmet']           / CR,
            row['dmf']            / CR,
            row['adj_bid_premium']/ CR,
            row['capex']          / CR,
            row['upfront_paid']   / CR,
            perf_net              / CR,
            row['cash_flow']      / CR,
            row['cumulative_cf']  / CR,
            row['discount_factor'],
            row['dcf']            / CR,
            row['cumulative_dcf'] / CR,
        ]

        fmts = [
            None,        # year
            '0.0',       # prod %
            NUM_PLAIN,   # ROM
            NUM_PLAIN,   # stope
            NUM_PLAIN,   # processed
            '#,##0.00',  # gold kg
            NUM_CR, NUM_CR, NUM_CR, NUM_CR, NUM_CR,  # revenue, opex, royalty, nmet, dmf
            NUM_CR,      # bid premium
            NUM_CR,      # capex
            NUM_CR,      # upfront
            NUM_CR,      # perf net
            NUM_CR,      # CF
            NUM_CR,      # cum CF
            '0.0000',    # discount factor
            NUM_CR,      # DCF
            NUM_CR,      # cum DCF
        ]

        for col, (val, fmt) in enumerate(zip(values, fmts), start=1):
            c = ws2.cell(row=excel_row, column=col, value=val if val != 0 else None)
            c.fill   = row_bg
            c.border = border_thin()
            c.alignment = align('center' if col == 1 else 'right', 'center')

            # Year column: bold blue
            if col == 1:
                c.font  = font(bold=True, color=DARK_BLUE, size=10)
                c.value = row['year']   # always show year even if 0
            else:
                # Colour positive/negative monetary columns
                is_money_col = col >= 7
                is_pos = (val or 0) >= 0
                color = '1A7A3C' if (is_money_col and is_pos) else (
                        'C0392B' if (is_money_col and not is_pos) else '1E2533')
                c.font = font(color=color, size=9)
                if fmt:
                    c.number_format = fmt
                if val == 0:
                    c.value = None   # show blank instead of 0.00

        ws2.row_dimensions[excel_row].height = 16

    # Totals row
    total_row = 3 + len(r['rows'])
    ws2.row_dimensions[total_row].height = 20

    total_values = [
        'TOTAL', 100.0,
        sum(row['annual_rom']     for row in r['rows']) / 1e6,
        sum(row['stope_rom']      for row in r['rows']) / 1e6,
        sum(row['processed_ore']  for row in r['rows']) / 1e6,
        sum(row['annual_gold_kg'] for row in r['rows']),
        sum(row['value']          for row in r['rows']) / CR,
        sum(row['opex']           for row in r['rows']) / CR,
        sum(row['royalty']        for row in r['rows']) / CR,
        sum(row['nmet']           for row in r['rows']) / CR,
        sum(row['dmf']            for row in r['rows']) / CR,
        sum(row['adj_bid_premium']for row in r['rows']) / CR,
        sum(row['capex']          for row in r['rows']) / CR,
        sum(row['upfront_paid']   for row in r['rows']) / CR,
        None,                                          # perf net
        r['cumulative_cf_cr'],
        None,                                          # cum CF (same)
        None,                                          # disc factor
        r['npv_cr'],
        None,
    ]

    for col, val in enumerate(total_values, start=1):
        c = ws2.cell(row=total_row, column=col, value=val)
        c.font      = font(bold=True, color=WHITE, size=9)
        c.fill      = fill(DARK_BLUE)
        c.alignment = align('center' if col == 1 else 'right', 'center')
        c.border    = border_thin()
        if col > 2 and val is not None:
            c.number_format = NUM_CR

    # Footnotes
    note_row = total_row + 2
    ws2.merge_cells(f'A{note_row}:{get_column_letter(len(CF_HEADERS))}{note_row}')
    n = ws2.cell(row=note_row, column=1,
                 value='Year 1: Construction — CAPEX + Upfront Advance + Perf. Security paid, no production.  '
                       'Year 16: Post-closure — final Perf. Security returned.  '
                       'All values in Rs Crores (1 Cr = Rs 1,00,00,000).')
    n.font      = font(color=GREY_TEXT, size=8, italic=True)
    n.alignment = align('left', 'center')

    # ── Return as in-memory bytes ─────────────────────────────────────────────
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


if __name__ == '__main__':
    app.run(debug=True, port=5000)

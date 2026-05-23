from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

doc = Document()

# Page margins
for section in doc.sections:
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(1.8)
    section.right_margin = Cm(1.8)

# ── colour palette ──────────────────────────────────────────────
DARK_BLUE   = RGBColor(0x1F, 0x3A, 0x5F)
MID_BLUE    = RGBColor(0x2E, 0x75, 0xB6)
LIGHT_BLUE  = RGBColor(0xBD, 0xD7, 0xEE)
GREEN       = RGBColor(0x37, 0x86, 0x44)
GREEN_LIGHT = RGBColor(0xE2, 0xEF, 0xDA)
RED         = RGBColor(0xC0, 0x00, 0x00)
RED_LIGHT   = RGBColor(0xFF, 0xE7, 0xE7)
AMBER       = RGBColor(0xFF, 0xC0, 0x00)
AMBER_LIGHT = RGBColor(0xFF, 0xF2, 0xCC)
GREY_DARK   = RGBColor(0x40, 0x40, 0x40)
GREY_LIGHT  = RGBColor(0xF2, 0xF2, 0xF2)
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
TEAL        = RGBColor(0x00, 0x70, 0x70)
TEAL_LIGHT  = RGBColor(0xD6, 0xF0, 0xF0)
PURPLE      = RGBColor(0x5A, 0x28, 0x7A)
PURPLE_LIGHT= RGBColor(0xEE, 0xE0, 0xF8)

def set_cell_bg(cell, rgb: RGBColor):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    hex_color = f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)

def set_cell_border(cell, top=None, bottom=None, left=None, right=None):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for side, val in [('top',top),('bottom',bottom),('left',left),('right',right)]:
        if val:
            el = OxmlElement(f'w:{side}')
            el.set(qn('w:val'), val.get('val','single'))
            el.set(qn('w:sz'), val.get('sz','4'))
            el.set(qn('w:space'), '0')
            el.set(qn('w:color'), val.get('color','000000'))
            tcBorders.append(el)
    tcPr.append(tcBorders)

def para_fmt(para, bold=False, size=11, color=GREY_DARK, align=WD_ALIGN_PARAGRAPH.LEFT,
             space_before=0, space_after=0, italic=False):
    para.alignment = align
    para.paragraph_format.space_before = Pt(space_before)
    para.paragraph_format.space_after  = Pt(space_after)
    for run in para.runs:
        run.bold   = bold
        run.italic = italic
        run.font.size  = Pt(size)
        run.font.color.rgb = color

def add_para(doc, text, bold=False, size=11, color=GREY_DARK,
             align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=4, italic=False):
    p = doc.add_paragraph(text)
    para_fmt(p, bold=bold, size=size, color=color, align=align,
             space_before=space_before, space_after=space_after, italic=italic)
    return p

def add_run(para, text, bold=False, size=11, color=GREY_DARK, italic=False):
    r = para.add_run(text)
    r.bold   = bold
    r.italic = italic
    r.font.size  = Pt(size)
    r.font.color.rgb = color
    return r


# ══════════════════════════════════════════════════════════════════
# COVER PAGE
# ══════════════════════════════════════════════════════════════════
def add_cover(doc):
    # Top accent bar — via a 1-row, 1-col table
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = t.cell(0,0)
    set_cell_bg(cell, DARK_BLUE)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("INDEPENDENT PORTFOLIO REVIEW")
    r.bold = True; r.font.size = Pt(22); r.font.color.rgb = WHITE

    doc.add_paragraph()

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(sub, "Fresh Thesis Assessment  |  Trailing SL Framework  |  Reallocation Suggestions",
            size=12, color=MID_BLUE, bold=True)

    doc.add_paragraph()

    meta_tbl = doc.add_table(rows=1, cols=4)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    labels = ["May 2026", "26 Stocks", "Long-Term Horizon", "BSE-500 Benchmark"]
    for i, label in enumerate(labels):
        c = meta_tbl.cell(0, i)
        set_cell_bg(c, LIGHT_BLUE)
        cp = c.paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r2 = cp.add_run(label)
        r2.bold = True; r2.font.size = Pt(11); r2.font.color.rgb = DARK_BLUE

    doc.add_paragraph()

    # Summary quadrant table
    quad = doc.add_table(rows=2, cols=4)
    quad.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["✅  Strong Hold / Add", "✂️  Trim / Switch", "🚨  Hard SL / Exit", "🔒  No SL – Hold Thesis"]
    hcolors = [GREEN, TEAL, RED, PURPLE]
    hbg     = [GREEN_LIGHT, TEAL_LIGHT, RED_LIGHT, PURPLE_LIGHT]
    contents = [
        "Hind Copper (ADD)\nICICI AMC (STRONG HOLD)\nRR Kabel (HOLD)\nL&T (HOLD)\nShipping Corp (HOLD)\nCochin Shipyard (HOLD)\nMeesho (HOLD)",
        "Vedanta → NALCO\nGulf Oil → Castrol\nSammaan → Aavas\nCDSL (trim 2–3%)",
        "TAC Infosec (EXIT NOW)\nCarTrade Tech (EXIT)\nAjax Engineering (EXIT)\nCapillary Tech (–10% SL)\nKross (–8% SL)\nTilaknagar (–10% SL)\nRBL Bank (–8% SL)",
        "Engineers India\n(FEED award – wait)\nAnant Raj\n(Data centre thesis)"
    ]
    for i in range(4):
        hc = quad.cell(0, i)
        set_cell_bg(hc, hcolors[i])
        hp = hc.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hr = hp.add_run(headers[i])
        hr.bold = True; hr.font.size = Pt(10); hr.font.color.rgb = WHITE
        bc = quad.cell(1, i)
        set_cell_bg(bc, hbg[i])
        bp = bc.paragraphs[0]
        bp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        br = bp.add_run(contents[i])
        br.font.size = Pt(9); br.font.color.rgb = GREY_DARK

    doc.add_page_break()

add_cover(doc)


# ══════════════════════════════════════════════════════════════════
# SECTION HEADING helper
# ══════════════════════════════════════════════════════════════════
def section_heading(doc, number, title):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = t.cell(0,0)
    set_cell_bg(cell, DARK_BLUE)
    p = cell.paragraphs[0]
    r = p.add_run(f"{number}.   {title}")
    r.bold = True; r.font.size = Pt(13); r.font.color.rgb = WHITE
    doc.add_paragraph()

# ══════════════════════════════════════════════════════════════════
# SECTION 1 — Advisory Methodology
# ══════════════════════════════════════════════════════════════════
section_heading(doc, 1, "Advisory Methodology & Guiding Principles")

intro = ("This review is prepared as an independent assessment of the portfolio imported from "
         "Moneycontrol (May 23, 2026). Each stock's thesis has been evaluated on its own merits "
         "against three criteria: (a) fundamental quality, (b) sector tailwind durability, and "
         "(c) portfolio sizing appropriateness. The portfolio of 26 stocks carries significant "
         "concentration of losses — TAC Infosec and Vedanta alone account for the majority of "
         "unrealized P&L damage.")
add_para(doc, intro, size=10, space_after=6)

# Principles table
principles = [
    ("Trailing SL vs Hard SL",
     "Trailing SL applies to profitable positions in structurally sound sectors — it follows the "
     "stock up and exits on a reversal of defined magnitude. Hard SL applies to loss-making "
     "positions or low-conviction holdings — it is a fixed price floor below which you exit "
     "regardless of thesis."),
    ("No SL on Thesis-Driven Positions",
     "Where the position was entered on a catalyst-based thesis with a specific trigger event "
     "pending (e.g. EIL awaiting FEED award), a price-based SL is counterproductive. Use "
     "catalyst-failure as the exit trigger, not price action."),
    ("SL Calibration — Sector Volatility",
     "Large cap PSUs / Blue chips: 12–15% trailing.  Mid-cap quality: 15–18% trailing.  "
     "Small-cap momentum / recent IPOs: 18–20% trailing.  Loss-making / low-conviction: "
     "7–10% hard SL from current."),
    ("Long-Term Investor SL Philosophy",
     "A 15–20% trailing SL on a fundamentally sound business is NOT a short-term trade. It "
     "protects against permanent capital loss (thesis breakdown) while allowing normal market "
     "volatility. Exit when the BUSINESS has changed, not when the PRICE has dipped."),
    ("Position Sizing Rule",
     "Highest conviction + highest growth CAGR = highest weight. TAC Infosec at 9% investment "
     "weight has destroyed capital — that single position has consumed disproportionate risk "
     "budget. Concentrated loss positions must be exited first; freed capital reallocated to "
     "high-conviction holdings."),
    ("Portfolio Concentration Risk",
     "26 stocks is too many for active management. After the recommended exits and switches, the "
     "portfolio should consolidate to 15–18 high-conviction positions. Diversification beyond "
     "18 stocks dilutes returns without proportionate risk reduction."),
]

ptbl = doc.add_table(rows=len(principles)+1, cols=2)
ptbl.alignment = WD_TABLE_ALIGNMENT.CENTER
# Header row
for i, h in enumerate(["Principle", "Application"]):
    hc = ptbl.cell(0, i)
    set_cell_bg(hc, MID_BLUE)
    hp = hc.paragraphs[0]
    hr = hp.add_run(h)
    hr.bold = True; hr.font.size = Pt(10); hr.font.color.rgb = WHITE

for row_idx, (p, a) in enumerate(principles):
    bg = GREY_LIGHT if row_idx % 2 == 0 else WHITE
    c0 = ptbl.cell(row_idx+1, 0)
    c1 = ptbl.cell(row_idx+1, 1)
    set_cell_bg(c0, bg); set_cell_bg(c1, bg)
    r0 = c0.paragraphs[0].add_run(p)
    r0.bold = True; r0.font.size = Pt(9); r0.font.color.rgb = DARK_BLUE
    r1 = c1.paragraphs[0].add_run(a)
    r1.font.size = Pt(9); r1.font.color.rgb = GREY_DARK

# column widths
ptbl.columns[0].width = Cm(5)
ptbl.columns[1].width = Cm(12)

doc.add_page_break()


# ══════════════════════════════════════════════════════════════════
# SECTION 2 — Stock-by-stock helper
# ══════════════════════════════════════════════════════════════════
section_heading(doc, 2, "Stock-by-Stock Independent Review")
add_para(doc,
    "Each stock reviewed independently. 'Agree' = thesis confirmed. "
    "'Counter' = independent view differs from implied holding rationale.",
    size=10, italic=True, color=GREY_DARK, space_after=6)

SL_COLORS = {
    "EXIT":         (RED,    RED_LIGHT),
    "HARD SL":      (AMBER,  AMBER_LIGHT),
    "TRAILING SL":  (MID_BLUE, LIGHT_BLUE),
    "NO SL":        (GREEN,  GREEN_LIGHT),
    "SWITCH":       (TEAL,   TEAL_LIGHT),
}

def stock_card(doc, number, name, sector, weight, gain_pct, sl_type, sl_level, sl_rationale,
               thesis, assessment, counter, gain_color=None):
    """Render one stock card as a compact table block."""
    # ── header bar ──────────────────────────────────────────────
    action_color, action_bg = SL_COLORS.get(sl_type, (GREY_DARK, GREY_LIGHT))
    if gain_color is None:
        gain_color = GREEN if "+" in str(gain_pct) else RED

    hdr = doc.add_table(rows=1, cols=3)
    hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    # col 0: number + name
    c0 = hdr.cell(0,0)
    set_cell_bg(c0, DARK_BLUE)
    p0 = c0.paragraphs[0]
    r0 = p0.add_run(f"{number}.  {name}")
    r0.bold = True; r0.font.size = Pt(11); r0.font.color.rgb = WHITE
    sub0 = p0.add_run(f"\n{sector}")
    sub0.font.size = Pt(8); sub0.font.color.rgb = LIGHT_BLUE
    # col 1: weight + gain
    c1 = hdr.cell(0,1)
    set_cell_bg(c1, GREY_LIGHT)
    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1a = p1.add_run(f"Wt: {weight}")
    r1a.bold = True; r1a.font.size = Pt(10); r1a.font.color.rgb = DARK_BLUE
    r1b = p1.add_run(f"   |   Gain: {gain_pct}")
    r1b.bold = True; r1b.font.size = Pt(10); r1b.font.color.rgb = gain_color
    # col 2: action badge
    c2 = hdr.cell(0,2)
    set_cell_bg(c2, action_color)
    p2 = c2.paragraphs[0]
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = p2.add_run(sl_type)
    r2.bold = True; r2.font.size = Pt(11); r2.font.color.rgb = WHITE

    hdr.columns[0].width = Cm(7)
    hdr.columns[1].width = Cm(7)
    hdr.columns[2].width = Cm(3)

    # ── body ────────────────────────────────────────────────────
    body = doc.add_table(rows=3, cols=2)
    body.alignment = WD_TABLE_ALIGNMENT.CENTER
    rows_data = [
        ("Your Thesis",     thesis,     GREY_LIGHT, WHITE),
        ("My Assessment",   assessment, WHITE,       GREY_LIGHT),
        ("Counter View",    counter,    GREY_LIGHT,  WHITE),
    ]
    for ri, (label, text, bg0, bg1) in enumerate(rows_data):
        lc = body.cell(ri, 0)
        tc = body.cell(ri, 1)
        set_cell_bg(lc, bg0); set_cell_bg(tc, bg1)
        lr = lc.paragraphs[0].add_run(label)
        lr.bold = True; lr.font.size = Pt(9); lr.font.color.rgb = DARK_BLUE
        tr = tc.paragraphs[0].add_run(text)
        tr.font.size = Pt(9); tr.font.color.rgb = GREY_DARK
    body.columns[0].width = Cm(3.5)
    body.columns[1].width = Cm(13.5)

    # ── SL footer ───────────────────────────────────────────────
    sl_tbl = doc.add_table(rows=1, cols=3)
    sl_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    sl_cells = [
        ("SL Type",   sl_type,      action_bg,  action_color),
        ("Level",     sl_level,     action_bg,  action_color),
        ("Rationale", sl_rationale, GREY_LIGHT, GREY_DARK),
    ]
    for ci, (lbl, val, bg, fc) in enumerate(sl_cells):
        cc = sl_tbl.cell(0, ci)
        set_cell_bg(cc, bg)
        cp = cc.paragraphs[0]
        rl = cp.add_run(f"{lbl}: ")
        rl.bold = True; rl.font.size = Pt(8.5); rl.font.color.rgb = DARK_BLUE
        rv = cp.add_run(val)
        rv.font.size = Pt(8.5); rv.font.color.rgb = fc; rv.bold = False

    sl_tbl.columns[0].width = Cm(3)
    sl_tbl.columns[1].width = Cm(5)
    sl_tbl.columns[2].width = Cm(9)

    doc.add_paragraph()  # spacing between cards


# ══════════════════════════════════════════════════════════════════
# All 25 stock cards (MOENERGY removed — moved to ETF section)
# ══════════════════════════════════════════════════════════════════
stocks = [
  (1,"Ajax Engineering","Construction Equipment","1.6%","-19.69%","EXIT",
   "Exit now — already in loss, no clear catalyst",
   "Loss-making position with no identifiable recovery trigger. Stop holding for sentiment.",
   "Construction capex / infrastructure beneficiary — machinery play on India's capex push.",
   "Ajax Engineering makes mini concrete batching plants — a niche construction equipment play. "
   "The infrastructure capex thesis is real, but Ajax lacks the scale and order book visibility "
   "of a BEML or Machineries manufacturer. The stock has broken down through your cost basis "
   "with no near-term recovery catalyst visible. There is no structural moat differentiator here.",
   "COUNTER: The construction equipment cycle benefits larger players (BEML, Action Construction) "
   "more directly. At 1.6% weight and -20% loss, the position is too small to matter if it "
   "recovers and too persistent a drag to justify holding. Clean exit — redeploy to L&T."),
  (2,"Anant Raj","Real Estate / Data Centres","3.1%","-9.18%","NO SL",
   "Thesis-based exit only",
   "Data centre infrastructure is capital-intensive, long-lead-time. Exit trigger: cancellation "
   "or significant deferral of hyperscaler capex commitments to India.",
   "Real estate upcycle play with emerging data centre angle — long-term capital appreciation.",
   "Anant Raj's data centre pivot is a genuine structural re-rating story. The -9.18% loss does "
   "NOT invalidate this thesis. Data centre infrastructure buildout in India (Microsoft, Google, "
   "AWS, Meta all announced India investments) is a 5–7 year secular demand story.",
   "HOLD through drawdown. Monitor pace of data centre project completion announcements — any "
   "material delay in hyperscaler leasing commitments is the exit signal, not price."),
  (3,"Astral Ltd","Pipes / Adhesives / Chemicals","2.2%","-3.14%","TRAILING SL",
   "15% from recent high",
   "Quality mid-cap with moderate beta. 15% trail balances thesis patience with capital "
   "protection. Consider adding to 4% on any 15–20% sector-wide correction.",
   "Housing and construction upcycle — premium pipes and adhesives play.",
   "Astral is a high-quality business — premium CPVC pipes, Resinova adhesives, multi-brand "
   "building products. The -3.14% loss is within normal noise. Near-term risk is real estate "
   "slowdown compressing volumes and competitive pressure from Supreme Industries.",
   "SLIGHT COUNTER: At 2.2% weight, this will not be a meaningful contributor even if it "
   "performs well. Either add to 4% on correction, or apply trailing SL and free capital "
   "for higher-conviction ideas."),
  (4,"Billionbrains Garage (Groww)","Fintech / Broking","1.1%","+0.32%","TRAILING SL",
   "18% from recent high",
   "Recent listing with limited price history — 18% trail gives room for volatility. Either "
   "size up with conviction or exit on SL trigger.",
   "Digital broking and fintech democratisation — play on India's retail investor growth.",
   "Groww is a legitimate fintech platform with 11 cr+ registered users. However, broking is "
   "commoditised with zero-brokerage competition from Zerodha. At +0.32% gain and 1.1% weight, "
   "this position has not generated meaningful portfolio impact.",
   "COUNTER: A 1.1% weight is noise regardless of direction. If conviction on fintech, size up "
   "to 3–4%. If not high conviction, apply trailing SL and redeploy. Half-hearted 1.1% "
   "positions are a portfolio anti-pattern."),
  (5,"Capillary Technologies","Enterprise SaaS / Retail Tech","3.5%","-16.11%","HARD SL",
   "-10% from current price",
   "Already in loss, loss-making business, global SaaS de-rating ongoing. A further -10% "
   "signals market rejection. Exit. Redeploy to ICICI AMC.",
   "Enterprise SaaS play — loyalty and CRM platform for retail and consumer brands.",
   "Capillary is a genuine enterprise SaaS company but is loss-making at EBITDA level, and "
   "global SaaS multiples have compressed significantly. Significant exposure to Southeast "
   "Asian geographies adds forex risk.",
   "COUNTER: Loss-making SaaS at -16% in a compressed multiple environment is a tough hold. "
   "The turnaround-to-profitability journey is unclear. Do NOT average down. Proceeds to "
   "profitable, cash-generating businesses."),
  (6,"CarTrade Tech","Auto Marketplace / Internet","3.5%","-42.12%","EXIT",
   "Exit now — thesis failed at current multiples",
   "-42% loss on a loss-making internet company with no near-term profitability timeline. "
   "Do not wait for SL — exit now and redeploy.",
   "Structural play on India's used-car and auto classifieds market — digital transition.",
   "CarTrade at -42.12% is one of the worst performers. Used-car marketplace thesis has not "
   "played out. Profitability remains elusive despite 10+ years of operation. The internet "
   "re-rating story has been replaced by a 'show me the profits' regime.",
   "COUNTER: Exit immediately. -42% is past the point of thesis defense. Capital should be "
   "redeployed to businesses with proven earnings. Opportunity cost vs L&T or Hind Copper "
   "is significant every month."),
  (7,"CDSL","Capital Markets / Depository","4.4%","-22.40%","TRAILING SL",
   "15% from high — TRIM to 3% first",
   "Structurally sound but overweight for current P&L. Trim 2–3% proactively. Set 15% "
   "trailing SL on remaining position.",
   "Play on India's capital market deepening — depository services monopoly / duopoly.",
   "CDSL is structurally irreplaceable — one of only two depositories in India, mandatory "
   "infrastructure for every demat account, toll-road economics. Issue is valuation: CDSL "
   "was priced for perfection, and SEBI's F&O restructuring has hurt trading volumes.",
   "COUNTER: Worth holding but not at 4.4% weight with -22% loss. Trim to 3% now. The "
   "long-term structural story (India's equity participation still only 3–4% of households) "
   "is intact and will eventually re-rate."),
  (8,"Cochin Shipyard","Shipbuilding / Defence Maritime","4.6%","-6.34%","TRAILING SL",
   "15% from recent high",
   "Mid-cap PSU with significant order book floor. 15% trail gives buffer through defence "
   "budget cycle. Exit trigger: material cut to defence shipbuilding allocation or IAC-2 deferral.",
   "Defence maritime and commercial shipbuilding — India's largest shipbuilder, order book driven.",
   "Cochin Shipyard is India's premier shipbuilder — IAC-2 aircraft carrier programme, fleet "
   "replenishment vessels, commercial LNG tanker orders. Order book provides multi-year revenue "
   "visibility. Government's push to develop Indian shipbuilding capability is firmly in place.",
   "AGREE with holding. The only risk is execution delay on defence orders — which is typically "
   "absorbed by the market as the thesis is programme-driven. At 4.6% weight this is "
   "appropriately sized."),
  (9,"Engineers India (EIL)","Engineering Consultancy / EPC","3.5%","-12.64%","NO SL",
   "Catalyst-based exit only",
   "FEED award = immediate re-rating to ₹280–300 target. Only exit if GoI formally defers "
   "India-Oman pipeline beyond 18 months. Current loss is a buying opportunity.",
   "GoI energy infrastructure play — mandated engineering consultant for hydrocarbon projects.",
   "EIL is GoI's designated consultant for the India-Oman subsea gas pipeline (FEED award "
   "pending), Strategic Petroleum Reserve Phase 2/3, LNG terminals, green hydrogen plants. "
   "FII buying at ₹215 VWAP confirms institutional validation. The thesis is intact.",
   "NO COUNTER — thesis confirmed. The re-rating event is the FEED award. Do not exit a "
   "thesis-based position before the trigger fires. Price is -12.64% but the business "
   "rationale has not changed."),
  (10,"Gulf Oil Lubricants","Lubricants / Auto Aftermarket","5.0%","-29.01%","SWITCH",
   "Exit Gulf Oil — enter Castrol India at 4–5% weight",
   "-29% loss justifies redeployment to a better-positioned player in the same sector. "
   "Castrol's dividend yield and margin stability offer downside protection Gulf Oil lacks.",
   "Auto aftermarket beneficiary — industrial and automotive lubricants.",
   "Gulf Oil at -29.01% with 5% portfolio weight is a significant drag. Gulf Oil's market "
   "share position vs Castrol and Shell is structurally weaker. HPCL and BPCL's retail "
   "lubricant push is increasing competition. At -29% holding through structural de-rating.",
   "COUNTER: SWITCH to Castrol India. Castrol has BP's global formulation advantage, 25%+ "
   "market share, stronger brand recall, and consistently superior EBITDA margins (30%+). "
   "The lubricants thesis is better expressed through Castrol."),
  (11,"Hindustan Copper","Copper / Mining","2.9%","+57.68%","TRAILING SL",
   "20% from recent high — ADD FIRST to 5%",
   "Commodity cycles are volatile. 20% trail gives room for copper price corrections. "
   "But first action is ADD — fund from CarTrade and TAC Infosec exits.",
   "Copper demand upcycle — EV adoption, power infrastructure, renewable energy buildout.",
   "Hind Copper is your best performer and deserves to be treated as such. +57.68% confirms "
   "the thesis. EV transition (4x copper vs ICE vehicle), India's power grid expansion (HVDC), "
   "supply disruptions. Hind Copper is the only listed pure-play copper miner in India.",
   "COUNTER to any SL exit: ADD to 5%. At 2.9% weight you are significantly underweight "
   "your best-performing thesis. The copper upcycle has 3–5 years of structural tailwind."),
  (12,"ICICI Prudential AMC","Asset Management / Wealth","0.7%","+49.03%","TRAILING SL",
   "15% from high — ADD FIRST to 3.5%",
   "Structural wealth management compounder. 15% trail for large-cap financial. "
   "First action: ADD 3x current weight from exits of loss-making positions.",
   "India's wealth management growth — SIP inflows and AUM expansion.",
   "STRONGLY AGREE — and STRONGLY DISAGREE with the current 0.7% weight. ICICI AMC at +49% "
   "with only 0.7% weight is a textbook case of letting a winner ride too light. Monthly SIP "
   "flows crossed ₹26,000 crore. India's AUM-to-GDP ratio is 18% vs global average of 60%+.",
   "COUNTER: 0.7% is not even a real position — it is a speculative nibble. Either size up "
   "to 3.5–4% or exit. Fund the add from TAC Infosec and CarTrade exits."),
  (13,"Kotak Nifty Bank ETF","Banking / ETF","5.1%","-1.48%","TRAILING SL",
   "10% from recent high",
   "ETF with broad sector risk — 10% trail is tighter since diversification reduces "
   "single-name blow-up risk. Monitor RBI rate trajectory.",
   "Passive banking sector exposure — Nifty Bank index tracking.",
   "ETF approach is sound for broad banking exposure. Private banks have faced NIM compression "
   "as RBI rate cuts begin to flow through. However, as rate cycle bottoms and credit growth "
   "resumes, bank earnings should accelerate. ETF structure removes individual bank NPA risk.",
   "SLIGHT COUNTER: At 5.1% weight, banking concentration across Kotak ETF + PFC + SBI is "
   "15%+ of portfolio — review if that concentration is intentional."),
  (14,"Kross Ltd","Auto Components / Trailers","1.2%","-13.5%","HARD SL",
   "-8% from current price",
   "Recent IPO in loss, weak sector. A further -8% from current signals full thesis failure. "
   "Exit. Redeploy to Hind Copper add.",
   "Auto component play — commercial vehicle and trailer segment growth.",
   "Kross is a recent IPO (FY25) — trailer and suspension components for commercial vehicles. "
   "At -13.5%, the issue is valuation on listing. Commercial vehicle volumes under pressure. "
   "Thin margins and limited brand moat.",
   "COUNTER: Exit or hard SL. Small-cap recent IPO at -13.5% in a weak commercial vehicle "
   "environment is not worth the risk. At 1.2% weight, the cost of a full exit is minimal — "
   "free the capital for Hind Copper."),
  (15,"Larsen & Toubro (L&T)","Engineering & Construction","6.6%","-0.02%","TRAILING SL",
   "12% from recent high",
   "Large-cap blue chip compounder. 12% trail appropriate. This is a 5–7 year hold — "
   "tighten SL only if order book growth decelerates for two consecutive quarters.",
   "India's infrastructure capex anchor — EPC, power, defence, real estate.",
   "L&T is essentially flat at -0.02% — not a loss but not a gain yet. L&T's order book of "
   "₹5.7 lakh crore (Dec 2025) provides 3+ year revenue visibility. Saudi Aramco projects, "
   "Mumbai Metro, ONGC offshore, Indian defence — no other company positioned across all these.",
   "AGREE. L&T's flat performance is frustrating but the business is compounding. The stock "
   "tends to move in large, sudden jumps after extended consolidation. Do not exit on "
   "impatience."),
  (16,"Meesho","E-Commerce / Consumer Internet","5.5%","+2.12%","TRAILING SL",
   "18% from recent high",
   "Consumer internet, recent listing — 18% trail gives room for post-listing volatility. "
   "Target: grow to 6–7% on consistent quarterly profit delivery.",
   "India's Tier-2/3 digital commerce play — value e-commerce disruption.",
   "Meesho is a genuine structural play on India's mass-market e-commerce serving "
   "price-sensitive consumers in smaller towns. +2.12% gain suggests stable listing. Path "
   "to profitability is the key variable — cost cuts made but not yet EBITDA positive.",
   "HOLD with monitoring. Watch for quarterly profitability progression. Meesho at 5.5% is "
   "appropriately sized. Key risk: competitive counter-response from Flipkart/Nykaa at the "
   "low-price-point segment."),
  (17,"Power Finance Corp (PFC)","NBFC / Power Lending","5.1%","-5.47%","TRAILING SL",
   "12% from recent high",
   "Finance/NBFC sector — tighter trail than industrial. 12% trail at -5.47% means SL "
   "approximately at cost. Appropriate risk management.",
   "GoI energy capex lender — primary financer for India's power sector expansion.",
   "PFC remains correctly positioned as a core power sector lender. ₹9 lakh crore loan book, "
   "government backing, and dividend yield make PFC a core holding. Hormuz disruption adds "
   "urgency to India's domestic energy security spending — all flowing through PFC's loan book.",
   "AGREE with holding. ONE WATCH: NPA trajectory from state DISCOMs. If state electricity "
   "board defaults rise in Q1 FY27 results — credit cost will spike. Keep as monitored hold, "
   "not a set-and-forget position."),
  (18,"RR Kabel","Cables / Power Infrastructure","4.7%","+4.71%","TRAILING SL",
   "12% from recent high",
   "Small gain position in right sector. 12% trail locks in profit while allowing upside. "
   "If capital needed for ICICI AMC or Hind Copper add, RR Kabel is a source of funds.",
   "Power capex beneficiary — cables and wires for power transmission and real estate.",
   "RR Kabel is a legitimate play on India's cable infrastructure buildout. +4.71% at 4.7% "
   "weight is modest but directionally correct. Polycab and KEI Industries have consistently "
   "outperformed RR Kabel as cable sector plays.",
   "SLIGHT COUNTER: If you want cable sector exposure, Polycab is the better single-stock "
   "expression. However, switching incurs transaction costs and tax. Hold RR Kabel with "
   "trailing SL and redirect any new cable investment to Polycab."),
  (19,"RBL Bank","Private Banking / NBFC","1.9%","-1.18%","HARD SL",
   "-8% from current price",
   "Loss-making position in a bank with persistent credit quality concerns. Exit if SL fires "
   "— redeploy to SBI or Kotak ETF for cleaner banking exposure.",
   "Private banking value play — undervalued relative to larger private banks.",
   "RBL Bank has faced persistent NPA issues, management changes, and credit card portfolio "
   "stress. At -1.18% the position is only barely in loss, but the fundamental concern is "
   "that RBL has not demonstrated consistent credit quality improvement.",
   "COUNTER: Low conviction, small weight, pressured sector-specific issues. Apply hard SL. "
   "The 1.9% weight is too small to justify active monitoring of an NPA-challenged bank."),
  (20,"Sammaan Capital","Housing Finance / NBFC","1.7%","+8.11%","SWITCH",
   "Exit Sammaan — enter Aavas Financiers at same weight",
   "+8% is a good exit point on a lower-quality name. Upgrade to a structurally better "
   "housing finance play.",
   "Affordable housing finance NBFC — India's housing demand structural play.",
   "Sammaan Capital (ex-Indiabulls Housing Finance) has baggage — regulatory concerns, "
   "management controversies, and a balance sheet that required significant restructuring. "
   "+8.11% gain is encouraging but underlying NBFC quality is inferior.",
   "SWITCH: Exit Sammaan and enter Aavas Financiers or Aptus Value Housing Finance. Both "
   "are pure-play affordable housing lenders with cleaner balance sheets, proven management "
   "track records, and no legacy regulatory overhang."),
  (21,"State Bank of India (SBI)","PSU Banking","5.6%","-3.82%","TRAILING SL",
   "12% from recent high",
   "Large cap PSU bank. 12% trail balances patience with protection. At -3.82% current loss, "
   "the SL at 12% from the high provides a floor near cost.",
   "India's largest bank — PSU banking anchor, government capex cycle beneficiary.",
   "SBI is the right PSU bank to hold if you hold only one. -3.82% at 5.6% weight is "
   "manageable. ₹60 lakh crore balance sheet, 500+ million customers, YONO digital "
   "transformation, capital adequacy well above RBI minimums.",
   "AGREE. Hold through underperformance. Government capex multiplier effect will lift "
   "SBI's credit growth and NIM expansion. Watch loan growth in infrastructure and "
   "renewable energy segments."),
  (22,"Shipping Corp (SCI)","Shipping / Logistics","4.9%","+9.18%","TRAILING SL",
   "15% from recent high",
   "Shipping sector inherent volatility warrants generous trail. 15% trail gives buffer "
   "through freight rate cycles. Hold through normal -10 to -15% corrections.",
   "Hormuz disruption and FTA tailwind — India's largest state-owned shipping line.",
   "FULLY AGREE — SCI is one of the most well-positioned names in this portfolio. +9.18% "
   "confirms directional correctness. Hormuz rerouting adds voyage days and ton-miles. "
   "India-UAE FTA and upcoming India-UK FTA drive trade volume growth. GoI divestment "
   "optionality provides re-rating that is NOT priced in currently.",
   "AGREE on all counts. If anything, increase SL from 15% to 18% — don't let a single "
   "bad freight rate week exit you from a multi-year macro thesis."),
  (23,"TAC Infosec","Cybersecurity (Small Cap)","9.0%","-51.36%","EXIT",
   "EXIT IMMEDIATELY — redeploy to high-conviction ideas",
   "-51% loss, 9% portfolio weight, small-cap with no institutional validation. This is "
   "permanent capital impairment risk. The opportunity cost of NOT exiting is colossal. "
   "Sell at open tomorrow.",
   "Cybersecurity growth theme — India's increasing digital security spend.",
   "TAC Infosec is your single most damaging position. -51.36% loss on 9% investment weight "
   "(₹1.6 lakh invested, now ₹77,900) = ₹82,266 unrealized loss. TAC is a small-cap "
   "cybersecurity firm with limited disclosure quality, thin revenue base, and no "
   "institutional investor validation.",
   "EXIT IMMEDIATELY — NO COUNTER. This position must be exited. The capital recovered "
   "(even at 50 paise on the rupee) is worth more deployed in Hind Copper, ICICI AMC, or "
   "L&T than sitting in a -51% position waiting for recovery that may never come."),
  (24,"Tilaknagar Industries","IMFL / Spirits / Beverages","3.3%","-14.93%","HARD SL",
   "-10% from current price",
   "Loss-making position in sector with policy risk. -10% from current provides defined exit. "
   "Switch proceeds to Radico Khaitan or exit alcohol sector entirely.",
   "India's premiumisation of spirits — IMFL sector structural growth.",
   "Tilaknagar makes Mansion House and other IMFL brands. Premiumisation theme is valid but "
   "Tilaknagar is not well-positioned in the premium segment. State-level excise policy "
   "changes are a persistent overhang on IMFL stocks.",
   "COUNTER: The IMFL theme is better expressed through United Spirits (Diageo India) or "
   "Radico Khaitan — both have cleaner premium brand portfolios. Apply hard SL on "
   "Tilaknagar and switch proceeds to Radico if you want the alcohol sector theme."),
  (25,"Vedanta","Diversified Metals / Mining","6.1%","-54.23%","SWITCH",
   "Exit Vedanta — enter NALCO at 4% weight",
   "-54% loss does not prevent switching if the alternative has better risk/reward. "
   "NALCO = same theme, zero debt, government backing, Gulf supply disruption beneficiary.",
   "Non-ferrous metals play — diversified mining exposure through the metals upcycle.",
   "Vedanta at -54.23% on 6.1% weight (₹1.08 lakh cost, now ₹49,492) is the second-largest "
   "source of portfolio losses after TAC Infosec. Vedanta Limited is essentially a leveraged "
   "bet on Anil Agarwal's ability to refinance parent-company debt.",
   "SWITCH TO NALCO. NALCO is a clean, debt-free PSU aluminium play with Gulf smelter "
   "shutdown tailwind from Hormuz disruption. Exit Vedanta (even at this loss) and enter "
   "NALCO at 4% weight. Same theme, zero debt, government backing."),
]

for s in stocks:
    stock_card(doc, *s)

doc.add_page_break()


# ══════════════════════════════════════════════════════════════════
# SECTION 3 — Master SL Reference Table (25 stocks, no MOENERGY)
# ══════════════════════════════════════════════════════════════════
section_heading(doc, 3, "Trailing SL / Stop Loss — Master Reference")
add_para(doc,
    "Single-page reference for all 25 equity positions. For trailing SL: level is measured from "
    "the 52-week high or the recent trend high, whichever is more recent. Positions marked EXIT "
    "should be liquidated at market open without waiting for an SL trigger.",
    size=10, italic=True, space_after=6)

sl_headers = ["Stock", "Inv. Wt.", "Gain/Loss", "SL Type", "SL Level", "Action if SL Fires"]
sl_data = [
    ("Ajax Engineering",      "1.6%",  "-19.69%",  "EXIT",         "Exit now",              "Exit fully. Reallocate to Hind Copper or L&T."),
    ("Anant Raj",             "3.1%",  "-9.18%",   "No SL",        "Thesis hold",           "Hold through drawdown — data centre thesis pending."),
    ("Astral Ltd",            "2.2%",  "-3.14%",   "Trailing SL",  "15% from high",         "Exit. Re-enter on consolidation if thesis intact."),
    ("Billionbrains G",       "1.1%",  "+0.32%",   "Trailing SL",  "18% from high",         "Exit. Too small weight to move portfolio meaningfully."),
    ("Capillary Tech",        "3.5%",  "-16.11%",  "Hard SL",      "-10% from current",     "Exit fully on SL trigger. Redeploy to ICICI AMC."),
    ("CarTrade Tech",         "3.5%",  "-42.12%",  "EXIT",         "Exit now",              "Exit fully. Capital destruction — no re-rating catalyst."),
    ("CDSL",                  "4.4%",  "-22.40%",  "Trailing SL",  "15% from high",         "Trim to 3%. Structurally sound but weight too high."),
    ("Cochin Shipyard",       "4.6%",  "-6.34%",   "Trailing SL",  "15% from high",         "Hold. Order book driven — exit only if defence budget cut."),
    ("Engineers India",       "3.5%",  "-12.64%",  "NO SL",        "Catalyst-only",         "Exit ONLY if FEED award deferred >18 months by GoI."),
    ("Gulf Oil Lubric.",      "5.0%",  "-29.01%",  "Switch",       "Switch now",            "Switch to Castrol India at same weight."),
    ("Hind Copper",           "2.9%",  "+57.68%",  "Trailing SL",  "20% from high",         "Exit 30% on SL. Copper upcycle long-duration — hold core."),
    ("ICICI AMC",             "0.7%",  "+49.03%",  "Trailing SL",  "15% from high",         "ADD to 3–4%. Best structural wealth management play."),
    ("Kotak Nifty Bank ETF",  "5.1%",  "-1.48%",   "Trailing SL",  "10% from high",         "Hold. ETF — exit if banking sector macro deteriorates."),
    ("Kross",                 "1.2%",  "-13.5%",   "Hard SL",      "-8% from current",      "Exit on SL. Small-cap auto components — insufficient clarity."),
    ("Larsen & Toubro",       "6.6%",  "-0.02%",   "Trailing SL",  "12% from high",         "HOLD CORE. Flat but compounding — 5-year infrastructure anchor."),
    ("Meesho",                "5.5%",  "+2.12%",   "Trailing SL",  "18% from high",         "Hold. New listing — consumer internet needs 12–18 months."),
    ("Power Finance",         "5.1%",  "-5.47%",   "Trailing SL",  "12% from high",         "Hold. Core energy capex lender — watch NPA in Q1 FY27."),
    ("R R Kabel",             "4.7%",  "+4.71%",   "Trailing SL",  "12% from high",         "Hold. Power capex beneficiary — exit if capital needed."),
    ("RBL Bank",              "1.9%",  "-1.18%",   "Hard SL",      "-8% from current",      "Exit on SL. Private bank NPA overhang — insufficient conviction."),
    ("Sammaan Capital",       "1.7%",  "+8.11%",   "Switch",       "Switch now",            "Switch to Aavas Financiers for cleaner NBFC play."),
    ("SBI",                   "5.6%",  "-3.82%",   "Trailing SL",  "12% from high",         "Hold. PSU banking anchor — patience needed for capex cycle."),
    ("Shipping Corp",         "4.9%",  "+9.18%",   "Trailing SL",  "15% from high",         "Hold through trail. Hormuz + FTA thesis multi-year play."),
    ("TAC Infosec",           "9.0%",  "-51.36%",  "EXIT",         "Exit now",              "EXIT IMMEDIATELY. Thesis broken. Redeploy to Hind Copper, ICICI AMC."),
    ("Tilaknagar Ind.",       "3.3%",  "-14.93%",  "Hard SL",      "-10% from current",     "Exit on SL. IMFL sector under margin pressure."),
    ("Vedanta",               "6.1%",  "-54.23%",  "Switch",       "Switch now",            "Switch to NALCO. Exit Vedanta — complexity, debt."),
]

def sl_type_color(sl):
    m = {"EXIT": RED, "Hard SL": AMBER, "Trailing SL": MID_BLUE,
         "NO SL": GREEN, "No SL": GREEN, "Switch": TEAL}
    return m.get(sl, GREY_DARK)

def gain_color_fn(g):
    return GREEN if g.startswith("+") else (RED if g.startswith("-") else GREY_DARK)

sl_tbl = doc.add_table(rows=len(sl_data)+1, cols=6)
sl_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
widths = [Cm(3.5), Cm(1.6), Cm(1.8), Cm(2.4), Cm(3.2), Cm(5.5)]
for i, w in enumerate(widths):
    for row in sl_tbl.rows:
        row.cells[i].width = w

for i, h in enumerate(sl_headers):
    hc = sl_tbl.cell(0, i)
    set_cell_bg(hc, DARK_BLUE)
    hp = hc.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hr = hp.add_run(h)
    hr.bold = True; hr.font.size = Pt(9); hr.font.color.rgb = WHITE

for ri, row in enumerate(sl_data):
    bg = GREY_LIGHT if ri % 2 == 0 else WHITE
    for ci, val in enumerate(row):
        cell = sl_tbl.cell(ri+1, ci)
        set_cell_bg(cell, bg)
        cp = cell.paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci < 5 else WD_ALIGN_PARAGRAPH.LEFT
        r = cp.add_run(val)
        r.font.size = Pt(8.5)
        if ci == 2:
            r.font.color.rgb = gain_color_fn(val)
            r.bold = True
        elif ci == 3:
            r.font.color.rgb = sl_type_color(val)
            r.bold = True
        else:
            r.font.color.rgb = GREY_DARK

doc.add_page_break()


# ══════════════════════════════════════════════════════════════════
# SECTION 4 — Priority Action Plan
# ══════════════════════════════════════════════════════════════════
section_heading(doc, 4, "Priority Action Plan")

actions = [
    ("Week 1 — IMMEDIATE",
     "Exit TAC Infosec (9.0% weight, -51%) and CarTrade Tech (3.5%, -42%). "
     "These two exits free up ~12.5% of portfolio capital."),
    ("Week 1 — IMMEDIATE",
     "Exit Ajax Engineering (1.6%, -20%). Small position, clean exit."),
    ("Week 2",
     "Switch Vedanta → NALCO at 4% weight. Switch Gulf Oil → Castrol India at 4–5% weight. "
     "Switch Sammaan Capital → Aavas Financiers."),
    ("Week 2–3",
     "Redeploy freed capital — ADD Hind Copper to 5% target weight. "
     "ADD ICICI AMC from 0.7% to 3.5% target weight."),
    ("Week 3–4",
     "Trim CDSL from 4.4% to 3%. Apply hard SLs on Capillary Tech, Kross, Tilaknagar, "
     "and RBL Bank."),
    ("Ongoing",
     "Hold Engineers India with NO SL through FEED award cycle. Hold Anant Raj through data "
     "centre execution. Hold L&T, SCI, PFC, Cochin Shipyard with trailing SLs."),
    ("Portfolio Target",
     "Reduce from 26 stocks to 18–20 positions. The exits and switches recommended above will "
     "achieve this while materially improving the quality of the remaining portfolio."),
]

act_tbl = doc.add_table(rows=len(actions), cols=2)
act_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
act_tbl.columns[0].width = Cm(4)
act_tbl.columns[1].width = Cm(13)

priority_colors = [RED, RED, AMBER, GREEN, MID_BLUE, TEAL, PURPLE]
priority_bg     = [RED_LIGHT, RED_LIGHT, AMBER_LIGHT, GREEN_LIGHT, LIGHT_BLUE, TEAL_LIGHT, PURPLE_LIGHT]

for ri, (label, text) in enumerate(actions):
    c0 = act_tbl.cell(ri, 0)
    c1 = act_tbl.cell(ri, 1)
    set_cell_bg(c0, priority_colors[ri])
    set_cell_bg(c1, priority_bg[ri])
    r0 = c0.paragraphs[0].add_run(label)
    r0.bold = True; r0.font.size = Pt(9); r0.font.color.rgb = WHITE
    c0.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = c1.paragraphs[0].add_run(text)
    r1.font.size = Pt(9.5); r1.font.color.rgb = GREY_DARK

doc.add_page_break()


# ══════════════════════════════════════════════════════════════════
# SECTION 5 — ETF & Small-Cap Satellite Portfolio
# (Mutual Fund ETFs from screenshots + MOENERGY + BANKNIFTY1)
# ══════════════════════════════════════════════════════════════════
section_heading(doc, 5, "ETF & Satellite Holdings — Separate Review")

add_para(doc,
    "The following positions comprise the ETF / Mutual Fund portfolio (imported from the MF "
    "tracker screenshots) and the MOENERGY equity holding (reclassified here as a satellite / "
    "thematic position). BANKNIFTY1 ETF position is also captured below for completeness. "
    "These are reviewed separately from the core equity portfolio.",
    size=10, italic=True, space_after=8)

# ── 5A  Mutual Fund ETF Table ──────────────────────────────────
add_para(doc, "5A.  Mutual Fund / ETF Portfolio", bold=True, size=11,
         color=DARK_BLUE, space_after=4)

mf_headers = ["Scheme Name", "Latest NAV\nChange", "Day's Gain\n% Change",
              "Qty / Unit Cost", "Inv. Cost\nWeight %", "Latest Value\nWeight %",
              "Unrealized Gain\n% Change", "Realized\nP&L", "View / Action"]

mf_data = [
    ("ICICI Prudential Nifty Metal ETF",
     "13.344\n▲ 0.06", "250.26\n▲ 0.44%",
     "4,300 units\n₹11.640",
     "₹50,054\n20.7%", "₹57,380.5\n21.3%",
     "7,326\n▲ 14.64%", "—",
     "HOLD — Metal sector ETF. Copper / steel upcycle play. Complements Hind Copper. "
     "Trailing SL: 15% from high."),
    ("Motilal Oswal Digital India Fund\n(Regular Payout Inc Dist cum Cap Wdrl)",
     "8.673\n▲ 0.07", "561.57\n▲ 0.82%",
     "7,920.586 units\n₹8.206",
     "₹65,000\n26.9%", "₹68,693.7\n25.4%",
     "3,694\n▲ 5.68%", "—",
     "HOLD — Digital India thematic. IT sector recovery play. Highest inv. weight at 26.9%. "
     "Trailing SL: 15% from high. Monitor IT earnings trajectory."),
    ("Nippon India ETF Gold BeES",
     "129.818\n▼ -0.24", "-47.5\n▼ -0.18%",
     "200 units\n₹134.970",
     "₹26,994\n11.2%", "₹25,963.6\n9.6%",
     "-1,030\n▼ -3.82%", "—",
     "HOLD — Gold hedge / safe-haven allocation. -3.82% unrealized is within gold's normal "
     "range. Gold serves as portfolio insurance vs geopolitical risk. Trailing SL: 12%."),
    ("Nippon India Multi Cap Fund – Growth",
     "296.597\n▲ 0.57", "106.23\n▲ 0.19%",
     "185 units\n₹212.865",
     "₹39,380\n16.3%", "₹54,870.4\n20.3%",
     "15,490\n▲ 39.34%", "—",
     "STRONG HOLD — Best performer in MF book at +39.34%. Multi-cap diversification. "
     "Trailing SL: 15% from high. Consider adding on dips."),
    ("Nippon India Silver ETF",
     "252.417\n▲ 1.37", "343.47\n▲ 0.55%",
     "250 units\n₹241.550",
     "₹60,387.5\n25.0%", "₹63,104.2\n23.4%",
     "2,717\n▲ 4.5%", "14,210",
     "HOLD — Silver ETF. Industrial metal / precious metal hybrid. +4.5% unrealized + "
     "₹14,210 realized gain. Largest weight at 25.0%. Trailing SL: 15% from high. "
     "Silver benefits from solar panel and EV demand."),
    ("TOTAL", "—", "1,214.03\n▲ 0.45%",
     "—", "₹2,41,815", "₹2,70,012",
     "28,197\n▲ 11.66%", "14,210.00", "Portfolio well-diversified across gold, silver, metal, digital, multi-cap."),
]

mf_tbl = doc.add_table(rows=len(mf_data)+1, cols=len(mf_headers))
mf_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
mf_widths = [Cm(4.2), Cm(1.6), Cm(1.8), Cm(2.2), Cm(2.2), Cm(2.2), Cm(2.2), Cm(1.5), Cm(5.0)]
for ci, w in enumerate(mf_widths):
    for row in mf_tbl.rows:
        row.cells[ci].width = w

for ci, h in enumerate(mf_headers):
    hc = mf_tbl.cell(0, ci)
    set_cell_bg(hc, DARK_BLUE)
    hp = hc.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hr = hp.add_run(h)
    hr.bold = True; hr.font.size = Pt(8); hr.font.color.rgb = WHITE

for ri, row in enumerate(mf_data):
    is_total = row[0] == "TOTAL"
    bg = DARK_BLUE if is_total else (GREY_LIGHT if ri % 2 == 0 else WHITE)
    for ci, val in enumerate(row):
        cell = mf_tbl.cell(ri+1, ci)
        set_cell_bg(cell, bg)
        cp = cell.paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci < 8 else WD_ALIGN_PARAGRAPH.LEFT
        r = cp.add_run(val)
        r.font.size = Pt(8)
        if is_total:
            r.bold = True; r.font.color.rgb = WHITE
        elif ci == 6:
            txt = val.replace("\n","")
            r.font.color.rgb = GREEN if "▲" in txt else (RED if "▼" in txt else GREY_DARK)
        else:
            r.font.color.rgb = GREY_DARK

doc.add_paragraph()


# ── 5B  MOENERGY — reclassified ────────────────────────────────
add_para(doc, "5B.  MOENERGY — Reclassified as Satellite / Thematic Position",
         bold=True, size=11, color=DARK_BLUE, space_after=4)

stock_card(
    doc,
    number="5B", name="MOENERGY", sector="Energy / Utilities (Small Cap)",
    weight="3.1%", gain_pct="+0.25%", sl_type="TRAILING SL",
    sl_level="15% from recent high",
    sl_rationale=("Marginal gainer with no clear differentiation. 15% trail protects the small "
                  "gain. Consider switching to NTPC or JSW Energy for cleaner energy sector exposure."),
    thesis="Energy sector play — exposure to India's energy transition and power demand growth.",
    assessment=("Position is barely above flat at +0.25% on 3.1% portfolio weight with a ₹40 "
                "price point. This has not generated meaningful returns. The energy theme is strong "
                "in India but this specific name has not been a beneficiary. India's energy capex "
                "is flowing to listed names with clearer earnings visibility — NTPC, JSW Energy, "
                "and Tata Power at the mid-large cap level."),
    counter=("COUNTER: Monitor closely. At ₹40 price and 1,350 qty, this has limited upside "
             "potential without a significant catalyst. If you cannot articulate a specific catalyst "
             "for re-rating within 12 months, apply a 15% trailing SL and exit on trigger. Detailed "
             "data: Qty 1,350 | Avg cost ₹40.30 | Inv. ₹54,406.23 | LTP ₹40.40 | Mkt Val ₹54,540 "
             "| Unrealized gain ₹134 (+0.25%).")
)

doc.add_paragraph()

# ── 5C  BANKNIFTY1 ETF ────────────────────────────────────────
add_para(doc, "5C.  BANKNIFTY1 — Bank Nifty ETF Position",
         bold=True, size=11, color=DARK_BLUE, space_after=4)

bn_tbl = doc.add_table(rows=2, cols=6)
bn_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
bn_headers = ["Instrument", "Type / Qty", "Buy Price", "LTP", "Market Value", "P&L"]
bn_vals    = ["BANKNIFTY1", "ETF  |  Qty: 800", "56.95", "56.35", "₹91,113.90", "▼ -₹953.90"]
for ci, h in enumerate(bn_headers):
    hc = bn_tbl.cell(0, ci)
    set_cell_bg(hc, DARK_BLUE)
    hp = hc.paragraphs[0]; hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hr = hp.add_run(h)
    hr.bold = True; hr.font.size = Pt(9); hr.font.color.rgb = WHITE
for ci, v in enumerate(bn_vals):
    vc = bn_tbl.cell(1, ci)
    set_cell_bg(vc, LIGHT_BLUE)
    vp = vc.paragraphs[0]; vp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    vr = vp.add_run(v)
    vr.font.size = Pt(9)
    vr.font.color.rgb = RED if "▼" in v else GREY_DARK

doc.add_paragraph()
note = doc.add_paragraph()
add_run(note, "ℹ️  Advisory Note — BANKNIFTY1: ", bold=True, size=9.5, color=MID_BLUE)
add_run(note,
    "This is a Bank Nifty ETF position (avg buy ₹56.95, LTP ₹56.35, unrealized -₹953.90). "
    "Apply a standard trailing SL of 10% from the recent high — same treatment as the Kotak "
    "Nifty Bank ETF held in the main portfolio. Both positions give broad banking sector "
    "exposure; monitor for overlap and review if combined banking ETF weight is intentional. "
    "Trailing SL: 10% from recent high. Exit on SL if banking sector macro deteriorates.",
    size=9.5, color=GREY_DARK)

doc.add_page_break()


# ══════════════════════════════════════════════════════════════════
# SECTION 6 — ETF Master Reference
# ══════════════════════════════════════════════════════════════════
section_heading(doc, 6, "ETF & MF Portfolio — SL Master Reference")

etf_sl_headers = ["Scheme / Stock", "Inv. Wt.", "Gain/Loss", "SL Type", "SL Level", "Action"]
etf_sl_data = [
    ("ICICI Pru Nifty Metal ETF", "20.7%", "+14.64%",  "Trailing SL", "15% from high",
     "Hold. Metal upcycle — Hind Copper synergy. Exit on SL if metal sector turns."),
    ("Motilal Oswal Digital India", "26.9%", "+5.68%", "Trailing SL", "15% from high",
     "Hold. IT recovery theme. Monitor quarterly earnings. Largest MF weight."),
    ("Nippon Gold BeES",           "11.2%", "-3.82%",  "Trailing SL", "12% from high",
     "Hold as portfolio hedge. Gold insurance vs geopolitical risk."),
    ("Nippon Multi Cap – Growth",  "16.3%", "+39.34%", "Trailing SL", "15% from high",
     "STRONG HOLD. Best performer. Consider adding on dips."),
    ("Nippon Silver ETF",          "25.0%", "+4.5%",   "Trailing SL", "15% from high",
     "Hold. Solar + EV silver demand. ₹14,210 realized gain locked."),
    ("MOENERGY (Equity)",          "3.1%",  "+0.25%",  "Trailing SL", "15% from high",
     "Monitor. No clear catalyst. Switch to NTPC/JSW Energy if SL fires."),
    ("BANKNIFTY1 (ETF)",           "—",     "-₹953",   "Trailing SL", "10% from high",
     "Bank Nifty ETF. Hold with 10% trailing SL — same treatment as Kotak Bank ETF. Monitor banking sector overlap."),
]

etf_sl_tbl = doc.add_table(rows=len(etf_sl_data)+1, cols=6)
etf_sl_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
etf_widths = [Cm(4.0), Cm(1.8), Cm(1.8), Cm(2.4), Cm(3.0), Cm(5.0)]
for ci, w in enumerate(etf_widths):
    for row in etf_sl_tbl.rows:
        row.cells[ci].width = w

for ci, h in enumerate(etf_sl_headers):
    hc = etf_sl_tbl.cell(0, ci)
    set_cell_bg(hc, TEAL)
    hp = hc.paragraphs[0]; hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hr = hp.add_run(h)
    hr.bold = True; hr.font.size = Pt(9); hr.font.color.rgb = WHITE

for ri, row in enumerate(etf_sl_data):
    bg = TEAL_LIGHT if ri % 2 == 0 else WHITE
    for ci, val in enumerate(row):
        cell = etf_sl_tbl.cell(ri+1, ci)
        set_cell_bg(cell, bg)
        cp = cell.paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci < 5 else WD_ALIGN_PARAGRAPH.LEFT
        r = cp.add_run(val)
        r.font.size = Pt(8.5)
        if ci == 2:
            r.font.color.rgb = GREEN if "+" in val else (RED if ("-" in val and val != "—") else GREY_DARK)
            r.bold = True
        elif ci == 3:
            r.font.color.rgb = MID_BLUE if "Trailing" in val else (AMBER if "F&O" in val else GREY_DARK)
            r.bold = True
        else:
            r.font.color.rgb = GREY_DARK

doc.add_page_break()


# ══════════════════════════════════════════════════════════════════
# DISCLAIMER PAGE
# ══════════════════════════════════════════════════════════════════
disc_tbl = doc.add_table(rows=1, cols=1)
disc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
dc = disc_tbl.cell(0,0)
set_cell_bg(dc, GREY_LIGHT)
dp = dc.paragraphs[0]
dr = dp.add_run("DISCLAIMER")
dr.bold = True; dr.font.size = Pt(10); dr.font.color.rgb = DARK_BLUE
dp.alignment = WD_ALIGN_PARAGRAPH.CENTER

disc_text = (
    "\n\nThis report is prepared for informational and educational purposes only. It does not "
    "constitute investment advice, a solicitation to buy or sell any security, or a guarantee "
    "of future performance. The analysis is based on publicly available information as of May "
    "2026 and reflects the independent views of the analyst. Past performance is not indicative "
    "of future results.\n\n"
    "All investments carry risk. The value of investments and income from them may go down as "
    "well as up. You may not recover the full amount invested. Stop-loss levels are not "
    "guaranteed execution prices — market gaps and liquidity conditions may result in execution "
    "at materially different prices.\n\n"
    "This review is prepared as an independent assessment. The analyst may or may not hold "
    "positions in the securities mentioned. Please consult a SEBI-registered investment advisor "
    "before making investment decisions."
)
dc2 = dc.add_paragraph()
r2 = dc2.add_run(disc_text)
r2.font.size = Pt(9); r2.font.color.rgb = GREY_DARK; r2.italic = True

# ══════════════════════════════════════════════════════════════════
# SAVE
# ══════════════════════════════════════════════════════════════════
out_path = "/projects/sandbox/123/Portfolio_Review_May2026.docx"
doc.save(out_path)
print(f"✅  Saved: {out_path}")

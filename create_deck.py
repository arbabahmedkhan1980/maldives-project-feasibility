from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# Colors
NAVY = RGBColor(0x0A, 0x16, 0x28)
OCEAN = RGBColor(0x0F, 0x28, 0x47)
GOLD = RGBColor(0xC9, 0xA9, 0x6E)
CORAL = RGBColor(0xD4, 0x95, 0x6A)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SAND = RGBColor(0xF5, 0xF0, 0xE8)
LIGHT_GRAY = RGBColor(0x99, 0x99, 0x99)
DARK_TEXT = RGBColor(0x1A, 0x1A, 0x1A)
MUTED = RGBColor(0x6B, 0x6B, 0x6B)

def add_bg(slide, color=NAVY):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_text_box(slide, left, top, width, height, text, font_size=12, color=WHITE, bold=False, alignment=PP_ALIGN.LEFT, font_name='Arial'):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txBox

def add_shape_bg(slide, left, top, width, height, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def add_gold_line(slide, left, top, width):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Pt(2))
    shape.fill.solid()
    shape.fill.fore_color.rgb = GOLD
    shape.line.fill.background()

# ═══ SLIDE 1: COVER ═══
slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank
add_bg(slide, NAVY)
add_text_box(slide, 1, 0.5, 4, 0.5, 'MULK PROPERTIES', 11, GOLD, True)
add_gold_line(slide, 1, 2.5, 1.5)
add_text_box(slide, 1, 2.8, 8, 2, 'Emboodhoo Lagoon\nInvestment Opportunity', 44, WHITE, True, font_name='Georgia')
add_text_box(slide, 1, 5.0, 8, 0.8, 'Crossroads Maldives — Phase II  |  Individual Island Ownership', 16, LIGHT_GRAY, font_name='Arial')
add_text_box(slide, 1, 6.2, 6, 0.5, 'Confidential — For Qualified Investors Only  |  March 2026', 10, RGBColor(0x66, 0x66, 0x66))
# Add image on right side
img_path = '/Users/arbabkhan/Desktop/new maldives folder /web-presentation/images/luxury-villa.png'
if os.path.exists(img_path):
    slide.shapes.add_picture(img_path, Inches(8), Inches(0), Inches(5.333), Inches(7.5))

# ═══ SLIDE 2: EXECUTIVE SUMMARY ═══
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_text_box(slide, 0.8, 0.4, 3, 0.3, '001 — EXECUTIVE SUMMARY', 9, CORAL, True)
add_text_box(slide, 0.8, 0.9, 7, 1.2, 'A Rare Opportunity in\nInstitutional-Grade Island Assets', 36, DARK_TEXT, True, font_name='Georgia')
add_text_box(slide, 0.8, 2.4, 6, 1.5, 'The Emboodhoo Lagoon Phase II offers individual undeveloped islands within an established luxury entertainment complex — just 15 minutes from Velana International Airport. Each island priced at USD $20/sq ft on dry land only.', 13, MUTED)

# Key metrics boxes
metrics = [('3', 'Islands Available'), ('1.88M', 'Sq Ft Dry Land'), ('$10–16M', 'Per Island'), ('89 Yrs', 'Lease Term'), ('15 Min', 'To Airport')]
for i, (val, label) in enumerate(metrics):
    x = 0.8 + (i * 2.4)
    add_shape_bg(slide, x, 4.2, 2.1, 1.8, NAVY)
    add_text_box(slide, x + 0.2, 4.4, 1.7, 0.8, val, 28, GOLD, True, PP_ALIGN.LEFT, 'Georgia')
    add_text_box(slide, x + 0.2, 5.2, 1.7, 0.5, label, 9, LIGHT_GRAY)

add_text_box(slide, 0.8, 6.5, 10, 0.5, 'Investment Thesis: 75% occupancy benchmark, $800 blended ADR, 89-year lease under SIAC arbitration — institutional-grade legal security.', 10, MUTED, font_name='Arial')

# ═══ SLIDE 3: MARKET OPPORTUNITY ═══
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, NAVY)
add_text_box(slide, 0.8, 0.4, 3, 0.3, '002 — MARKET OPPORTUNITY', 9, GOLD, True)
add_text_box(slide, 0.8, 0.9, 8, 1.2, 'The Maldives: World\'s Premier\nLuxury Destination', 36, WHITE, True, font_name='Georgia')
add_text_box(slide, 0.8, 2.3, 6, 0.7, 'Over 2 million visitors in 2024–2025. Tourism = 28% of GDP. Luxury ADRs among the highest in Asia-Pacific.', 13, LIGHT_GRAY)

advantages = [
    ('15 Min from Airport', 'One of the closest resort developments to Velana International Airport'),
    ('Integrated Complex', 'Part of Crossroads with marina, ferry terminal, and 3 operating resorts'),
    ('64,000 SQM Lagoon', 'Largest privately owned lagoon with 14km coral reef'),
    ('Direct Head Lease', 'Government head lease through Ministry of Tourism'),
    ('SIAC Arbitration', 'Singapore International Arbitration Centre for dispute resolution'),
    ('Individual Islands', 'Flexible investment sizing with full autonomy over concept'),
]
for i, (title, desc) in enumerate(advantages):
    row = i // 3
    col = i % 3
    x = 0.8 + col * 4
    y = 3.5 + row * 1.8
    add_shape_bg(slide, x, y, 3.7, 1.5, OCEAN)
    add_text_box(slide, x + 0.3, y + 0.2, 3.1, 0.5, title, 13, WHITE, True)
    add_text_box(slide, x + 0.3, y + 0.7, 3.1, 0.6, desc, 9, LIGHT_GRAY)

# ═══ SLIDE 4: LOCATION ═══
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_text_box(slide, 0.8, 0.4, 3, 0.3, '003 — LOCATION ADVANTAGE', 9, CORAL, True)
add_text_box(slide, 0.8, 0.9, 6, 1, 'Heart of Greater Malé', 36, DARK_TEXT, True, font_name='Georgia')
add_text_box(slide, 0.8, 2.0, 5, 0.7, '8 KM and 15 minutes to Velana International Airport — one of the closest resort developments in the Maldives.', 13, MUTED)

loc_data = [('15 min', 'To Malé City'), ('15 min', 'To Hulhumalé'), ('10 min', 'To MIFC'), ('8 km', 'To Airport')]
for i, (val, label) in enumerate(loc_data):
    x = 0.8 + i * 1.8
    add_text_box(slide, x, 3.2, 1.6, 0.6, val, 24, OCEAN, True, font_name='Georgia')
    add_text_box(slide, x, 3.9, 1.6, 0.3, label, 9, MUTED)

img_path = '/Users/arbabkhan/Desktop/new maldives folder /web-presentation/images/location-map.jpg'
if os.path.exists(img_path):
    slide.shapes.add_picture(img_path, Inches(7), Inches(0.5), Inches(5.8), Inches(3.5))

# Infrastructure
add_text_box(slide, 0.8, 4.8, 6, 0.5, 'Established Infrastructure — Crossroads Maldives', 14, DARK_TEXT, True)
infra = ['The Marina', 'Hard Rock Hotel Maldives', 'SAii Lagoon (Hilton)', 'Waldorf Astoria', 'Taj Exotica Resort & Spa', 'Atlantis the Royal Maldives']
for i, name in enumerate(infra):
    col = i % 3
    row = i // 3
    add_text_box(slide, 0.8 + col * 4, 5.4 + row * 0.5, 3.5, 0.4, '• ' + name, 10, MUTED)

# ═══ SLIDE 5: ISLAND ECONOMICS ═══
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, NAVY)
add_text_box(slide, 0.8, 0.4, 3, 0.3, '004 — ISLAND ECONOMICS', 9, GOLD, True)
add_text_box(slide, 0.8, 0.9, 8, 1, 'Land & Lagoon — Pay Only for Dry Land', 36, WHITE, True, font_name='Georgia')
add_text_box(slide, 0.8, 2.0, 6, 0.7, 'Pricing based exclusively on dry island land area at USD $20/sq ft. Sea area included at no additional cost — ideal for water villa development.', 13, LIGHT_GRAY)

# Island 6 example
econ_data = [
    ('Dry Land Area', '636,630 sq ft'),
    ('Lagoon / Sea Area (1.5m depth)', '20,431,787 sq ft'),
    ('Total Allocated Area', '21,068,417 sq ft'),
    ('Cost (Dry Land Only)', '$12.73M'),
    ('Effective Rate on Total Area', '$0.60 / sq ft'),
]
add_text_box(slide, 0.8, 3.2, 5, 0.4, 'Island 6 Example', 14, GOLD, True)
for i, (label, val) in enumerate(econ_data):
    y = 3.8 + i * 0.5
    add_text_box(slide, 0.8, y, 4, 0.4, label, 11, LIGHT_GRAY)
    add_text_box(slide, 5, y, 2.5, 0.4, val, 11, WHITE, True)

# Water villa callout
add_shape_bg(slide, 8, 2.5, 4.5, 4, OCEAN)
add_text_box(slide, 8.3, 2.8, 4, 0.3, 'WATER VILLA UPSIDE', 9, GOLD, True)
add_text_box(slide, 8.3, 3.3, 4, 0.6, '40–60%', 36, WHITE, True, font_name='Georgia')
add_text_box(slide, 8.3, 4.0, 4, 0.3, 'Higher ADR vs Beach Villas', 10, LIGHT_GRAY)
add_text_box(slide, 8.3, 4.6, 4, 0.6, '$900–$1,800', 28, GOLD, True, font_name='Georgia')
add_text_box(slide, 8.3, 5.3, 4, 0.3, 'Per Night Rate Range', 10, LIGHT_GRAY)
add_text_box(slide, 8.3, 5.8, 4, 0.5, 'Shallow lagoon (1.5m) enables 20–30 premium water villas per island.', 9, LIGHT_GRAY)

# ═══ SLIDE 6: ISLAND 6 FEASIBILITY ═══
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_text_box(slide, 0.8, 0.4, 4, 0.3, '005 — ISLAND 6 FEASIBILITY STUDY', 9, CORAL, True)
add_text_box(slide, 0.8, 0.9, 8, 1, 'Ultra-Luxury 131-Key Resort\nDevelopment', 36, DARK_TEXT, True, font_name='Georgia')

# Pipeline
pipeline = [
    ('01', 'Land Acquisition', '$12.73M', '636,630 sq ft @ $20/sq ft'),
    ('02', 'Construction', '$75.45M', '80 Beach + 30 Water Villas + Infrastructure'),
    ('03', 'Soft Costs', '$15.70M', 'Design, Permits, FF&E, Working Capital'),
    ('04', 'Total Investment', '$103.88M', 'Blended cost per key: $793K'),
]
for i, (num, title, val, desc) in enumerate(pipeline):
    x = 0.8 + i * 3.1
    add_shape_bg(slide, x, 2.5, 2.8, 2.5, SAND)
    add_text_box(slide, x + 0.2, 2.6, 0.5, 0.5, num, 24, CORAL, True, font_name='Georgia')
    add_text_box(slide, x + 0.2, 3.1, 2.4, 0.4, title, 13, DARK_TEXT, True)
    add_text_box(slide, x + 0.2, 3.6, 2.4, 0.5, val, 22, OCEAN, True, font_name='Georgia')
    add_text_box(slide, x + 0.2, 4.2, 2.4, 0.5, desc, 8, MUTED)

# Budget breakdown
budget = [
    ('Land Acquisition (636,630 sq ft × $20)', '$12.73M', '12.3%'),
    ('Beach Villa Construction (80 keys × $400K)', '$32.00M', '30.8%'),
    ('Water Villa Construction (30 keys × $575K)', '$17.25M', '16.6%'),
    ('Common Areas & Infrastructure', '$26.20M', '25.2%'),
    ('Soft Costs & Pre-Opening', '$15.70M', '15.1%'),
]
add_text_box(slide, 0.8, 5.3, 5, 0.4, 'Development Budget Breakdown', 12, DARK_TEXT, True)
for i, (item, cost, pct) in enumerate(budget):
    y = 5.8 + i * 0.32
    add_text_box(slide, 0.8, y, 5.5, 0.3, item, 9, MUTED)
    add_text_box(slide, 6.5, y, 1.5, 0.3, cost, 9, DARK_TEXT, True)
    add_text_box(slide, 8.2, y, 1, 0.3, pct, 9, MUTED)

# Total
add_gold_line(slide, 0.8, 7.4, 8.5)

# ═══ SLIDE 7: REVENUE MODEL ═══
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, NAVY)
add_text_box(slide, 0.8, 0.4, 3, 0.3, '006 — REVENUE MODEL', 9, GOLD, True)
add_text_box(slide, 0.8, 0.9, 8, 1, 'Stabilized Year 3 Projections', 36, WHITE, True, font_name='Georgia')
add_text_box(slide, 0.8, 1.9, 6, 0.4, '131-Key Ultra-Luxury Resort — Conservative 75% Occupancy', 13, LIGHT_GRAY)

# Assumptions
assumptions = [
    ('Total Keys', '110'), ('Occupancy Rate', '75%'), ('Blended ADR', '$800'),
    ('RevPAR', '$600'), ('GOP Margin', '50%'), ('NOI Margin', '40%'),
]
for i, (label, val) in enumerate(assumptions):
    y = 2.8 + i * 0.45
    add_text_box(slide, 0.8, y, 3.5, 0.35, label, 11, LIGHT_GRAY)
    add_text_box(slide, 4.5, y, 2, 0.35, val, 11, WHITE, True)

# Revenue highlights
add_shape_bg(slide, 7.5, 2.5, 5, 2, OCEAN)
add_text_box(slide, 7.8, 2.7, 4.5, 0.3, 'TOTAL GROSS REVENUE', 9, GOLD, True)
add_text_box(slide, 7.8, 3.1, 4.5, 0.6, '$27.7M', 36, WHITE, True, font_name='Georgia')
add_text_box(slide, 7.8, 3.8, 4.5, 0.3, 'Annual (Stabilized Year 3)', 10, LIGHT_GRAY)

add_shape_bg(slide, 7.5, 4.8, 5, 2, OCEAN)
add_text_box(slide, 7.8, 5.0, 4.5, 0.3, 'STABILIZED NOI', 9, GOLD, True)
add_text_box(slide, 7.8, 5.4, 4.5, 0.6, '$11.08M', 36, WHITE, True, font_name='Georgia')
add_text_box(slide, 7.8, 6.1, 4.5, 0.3, '40% NOI Margin  |  10.67% Yield on Cost', 10, LIGHT_GRAY)

# ═══ SLIDE 8: 10-YEAR PROJECTIONS ═══
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, OCEAN)
add_text_box(slide, 0.8, 0.4, 4, 0.3, '007 — 10-YEAR CASH FLOW', 9, GOLD, True)
add_text_box(slide, 0.8, 0.9, 8, 0.8, '10-Year Cash Flow Projection', 36, WHITE, True, font_name='Georgia')
add_text_box(slide, 0.8, 1.8, 8, 0.4, '3% annual revenue growth  |  5% asset appreciation  |  6.5% exit cap rate', 11, LIGHT_GRAY)

# NOI by year
noi_data = [
    ('Y1', '$6.4M'), ('Y2', '$8.6M'), ('Y3', '$10.2M'), ('Y4', '$10.5M'), ('Y5', '$10.8M'),
    ('Y6', '$11.2M'), ('Y7', '$11.5M'), ('Y8', '$11.9M'), ('Y9', '$12.2M'), ('Y10', '$12.6M'),
]
for i, (yr, noi) in enumerate(noi_data):
    x = 0.8 + i * 1.2
    add_text_box(slide, x, 2.8, 1, 0.3, yr, 9, LIGHT_GRAY, False, PP_ALIGN.CENTER)
    add_shape_bg(slide, x, 3.2, 0.9, 0.6, RGBColor(0xC9, 0xA9, 0x6E))
    add_text_box(slide, x, 3.3, 0.9, 0.4, noi, 9, NAVY, True, PP_ALIGN.CENTER)

# Return metrics
metrics = [
    ('$103.88M', 'Total Investment'),
    ('$105.9M', 'Cumulative 10-Yr NOI'),
    ('$199.2M', 'Exit Valuation'),
    ('2.94x', 'MOIC'),
    ('18–22%', 'Projected IRR'),
    ('6–7 Yrs', 'Payback Period'),
]
for i, (val, label) in enumerate(metrics):
    col = i % 3
    row = i // 3
    x = 0.8 + col * 4
    y = 4.5 + row * 1.5
    add_shape_bg(slide, x, y, 3.7, 1.2, NAVY)
    add_text_box(slide, x + 0.3, y + 0.15, 3.1, 0.6, val, 28, GOLD, True, PP_ALIGN.LEFT, 'Georgia')
    add_text_box(slide, x + 0.3, y + 0.8, 3.1, 0.3, label, 9, LIGHT_GRAY)

# ═══ SLIDE 9: AVAILABLE ISLANDS ═══
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_text_box(slide, 0.8, 0.4, 3, 0.3, '008 — PORTFOLIO', 9, CORAL, True)
add_text_box(slide, 0.8, 0.9, 8, 0.8, 'Available Islands at a Glance', 36, DARK_TEXT, True, font_name='Georgia')
add_text_box(slide, 0.8, 1.8, 8, 0.4, 'Each island can be acquired independently at USD $20 per sq ft on dry land', 12, MUTED)

islands = [
    ('Island 4', '5-Star Boutique', '592,044', '$11.8M', '90', 'RESERVED'),
    ('Island 5', 'Upper Luxury', '598,059', '$12.0M', '93', 'RESERVED'),
    ('Island 6', 'Ultra-Luxury', '636,630', '$12.7M', '106', 'RESERVED'),
    ('Island 7', 'Lifestyle Resort', '802,055', '$16.0M', '130', 'AVAILABLE'),
    ('Island 8', 'Wellness Retreat', '512,126', '$10.2M', '104', 'AVAILABLE'),
    ('Island 9', 'Family Premium', '569,710', '$11.4M', '125', 'AVAILABLE'),
]
for i, (name, pos, area, price, keys, status) in enumerate(islands):
    col = i % 3
    row = i // 3
    x = 0.8 + col * 4
    y = 2.6 + row * 2.5
    bg_color = SAND if status == 'RESERVED' else RGBColor(0xE8, 0xF4, 0xF4)
    add_shape_bg(slide, x, y, 3.7, 2.2, bg_color)
    status_color = MUTED if status == 'RESERVED' else RGBColor(0x2B, 0xA5, 0xB5)
    add_text_box(slide, x + 0.2, y + 0.1, 2, 0.3, status, 8, status_color, True)
    add_text_box(slide, x + 0.2, y + 0.4, 3.3, 0.4, name, 16, DARK_TEXT, True, font_name='Georgia')
    add_text_box(slide, x + 0.2, y + 0.8, 3.3, 0.3, pos, 9, CORAL, True)
    add_text_box(slide, x + 0.2, y + 1.2, 1.5, 0.25, f'Land: {area} sq ft', 8, MUTED)
    add_text_box(slide, x + 0.2, y + 1.45, 1.5, 0.25, f'Price: {price}', 8, MUTED)
    add_text_box(slide, x + 0.2, y + 1.7, 1.5, 0.25, f'Keys: {keys}', 8, MUTED)

# ═══ SLIDE 10: LEASE & LEGAL ═══
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_text_box(slide, 0.8, 0.4, 4, 0.3, '009 — LEASE STRUCTURE & LEGAL', 9, CORAL, True)
add_text_box(slide, 0.8, 0.9, 8, 0.8, 'Institutional-Grade Legal Security', 36, DARK_TEXT, True, font_name='Georgia')

legal = [
    ('Lease Type', 'Head Lease from Government of Maldives (Ministry of Tourism)'),
    ('Original Term', '50 years (commenced February 2016)'),
    ('Extension', '49-year extension option (total: 99 years to Feb 2115)'),
    ('Remaining Term', '40 years + 49-year extension = 89 years total'),
    ('Lease Separation', 'Head lease allows separation into individual sub-leases per island'),
    ('Dispute Resolution', 'SIAC (Singapore International Arbitration Centre)'),
]
for i, (label, val) in enumerate(legal):
    col = i % 2
    row = i // 2
    x = 0.8 + col * 6
    y = 2.2 + row * 1.5
    add_text_box(slide, x, y, 2, 0.3, label, 9, CORAL, True)
    add_text_box(slide, x, y + 0.35, 5.5, 0.6, val, 12, DARK_TEXT)

add_text_box(slide, 0.8, 6.5, 10, 0.5, 'All properties are freehold-equivalent under Maldivian Tourism Act with comprehensive legal protections.', 10, MUTED, True)

# ═══ SLIDE 11: RISK FACTORS ═══
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, NAVY)
add_text_box(slide, 0.8, 0.4, 4, 0.3, '010 — RISK FACTORS & MITIGANTS', 9, GOLD, True)
add_text_box(slide, 0.8, 0.9, 8, 0.8, 'Transparent Risk Assessment', 36, WHITE, True, font_name='Georgia')

# Header
add_text_box(slide, 0.8, 2.2, 3.5, 0.3, 'Risk Factor', 9, GOLD, True)
add_text_box(slide, 4.5, 2.2, 1.5, 0.3, 'Severity', 9, GOLD, True)
add_text_box(slide, 6.2, 2.2, 6.5, 0.3, 'Mitigant', 9, GOLD, True)
add_gold_line(slide, 0.8, 2.55, 11.8)

risks = [
    ('Construction Cost Overruns', 'Medium', 'Fixed-price EPC contracts; 10% contingency budget included'),
    ('Occupancy Below Projections', 'Low–Med', '75% conservative vs 85%+ achieved by Hard Rock & Taj next door'),
    ('Regulatory / Political Risk', 'Low', 'Tourism = 28% of GDP (protected sector); SIAC arbitration'),
    ('Climate / Environmental', 'Medium', 'Maldives investing $1.4B in climate adaptation; resilient design'),
    ('Currency / Repatriation', 'Low', 'USD-denominated revenues; full capital repatriation allowed'),
    ('Development Delays', 'Low', 'Same team delivered Crossroads Phase I on-time'),
]
for i, (factor, severity, mitigant) in enumerate(risks):
    y = 2.8 + i * 0.7
    add_text_box(slide, 0.8, y, 3.5, 0.5, factor, 11, WHITE)
    sev_color = RGBColor(0x4A, 0xDE, 0x80) if 'Low' in severity else GOLD
    add_text_box(slide, 4.5, y, 1.5, 0.5, severity, 10, sev_color, True)
    add_text_box(slide, 6.2, y, 6.5, 0.5, mitigant, 10, LIGHT_GRAY)

# ═══ SLIDE 12: INVESTMENT HIGHLIGHTS ═══
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_text_box(slide, 0.8, 0.4, 4, 0.3, '011 — INVESTMENT HIGHLIGHTS', 9, CORAL, True)
add_text_box(slide, 0.8, 0.9, 8, 1, 'The Investment Opportunity', 36, DARK_TEXT, True, font_name='Georgia')

highlights = [
    ('Individual Island Ownership', 'Acquire your own island from $10M–$16M. Full autonomy over resort concept, brand, and timeline.'),
    ('Pay Only for Land', 'At just $20/sq ft on dry land, the surrounding shallow lagoon is included at no extra cost.'),
    ('Proven Location', '15 minutes from international airport, alongside Hard Rock, Hilton, and Taj Exotica.'),
    ('89-Year Security', 'Government head lease with 49-year extension, SIAC arbitration, and clear boundary coordinates.'),
    ('Water Villa Upside', '1.5m lagoon depth enables 20–30 premium water villas per island at 40–60% higher ADR.'),
    ('18–22% IRR Potential', 'Conservative underwriting with 75% occupancy and $800 ADR yields compelling returns.'),
]
for i, (title, desc) in enumerate(highlights):
    col = i % 2
    row = i // 2
    x = 0.8 + col * 6
    y = 2.3 + row * 1.7
    add_shape_bg(slide, x, y, 5.5, 1.4, SAND)
    add_text_box(slide, x + 0.3, y + 0.15, 5, 0.4, title, 14, OCEAN, True)
    add_text_box(slide, x + 0.3, y + 0.6, 5, 0.6, desc, 10, MUTED)

# ═══ SLIDE 13: NEXT STEPS ═══
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, NAVY)
add_text_box(slide, 0.8, 0.4, 3, 0.3, '012 — NEXT STEPS', 9, GOLD, True)
add_text_box(slide, 0.8, 0.9, 8, 1, 'Four Steps to\nIsland Ownership', 44, WHITE, True, font_name='Georgia')

steps = [
    ('01', 'NDA & Data Room', 'Sign NDA, pay refundable deposit. Receive complete financial models, legal documents, and architectural plans.'),
    ('02', 'Site Visit & Due Diligence', 'Speedboat tour of Emboodhoo Lagoon with project team walkthrough of individual islands.'),
    ('03', 'Island Selection & LOI', 'Choose your island, negotiate terms, and submit a binding Letter of Intent.'),
    ('04', 'SPA Execution & Closing', 'Finalize Sale and Purchase Agreement with sub-lease transfer from head lease holder.'),
]
for i, (num, title, desc) in enumerate(steps):
    x = 0.8 + i * 3.1
    add_shape_bg(slide, x, 3.0, 2.8, 3.5, OCEAN)
    add_text_box(slide, x + 0.3, 3.2, 1, 0.6, num, 36, GOLD, True, font_name='Georgia')
    add_text_box(slide, x + 0.3, 3.9, 2.2, 0.5, title, 14, WHITE, True)
    add_text_box(slide, x + 0.3, 4.5, 2.2, 1.5, desc, 9, LIGHT_GRAY)

add_text_box(slide, 3, 6.8, 7, 0.5, 'invest@mulkproperties.com  |  www.mulkproperties.com', 12, GOLD, False, PP_ALIGN.CENTER)

# Save
output = '/Users/arbabkhan/Desktop/new maldives folder /Emboodhoo_Lagoon_Investor_Deck_Final.pptx'
prs.save(output)
print(f'Saved: {output}')

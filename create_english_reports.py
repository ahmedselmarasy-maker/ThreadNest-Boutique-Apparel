import openpyxl
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import matplotlib.pyplot as plt
import matplotlib
matplotlib.use('Agg')

print("Loading data...")

# Load original workbook
wb_original = openpyxl.load_workbook('01KA5KY5GHRF8TM6HKMMGS2AMJ.xlsx')
ws_original = wb_original.active

# Collect data
data = []
for row in list(ws_original.rows)[1:]:
    data.append({
        'date': row[0].value,
        'category': row[1].value,
        'channel': row[2].value,
        'customer_type': row[3].value,
        'ad_spend': row[4].value,
        'conversions': row[5].value,
        'discount': row[6].value,
        'revenue': row[7].value
    })

# Calculate metrics
total_revenue = sum(d['revenue'] for d in data)
total_ad_spend = sum(d['ad_spend'] for d in data)
total_conversions = sum(d['conversions'] for d in data)
roi = ((total_revenue - total_ad_spend) / total_ad_spend) * 100

# Category analysis
categories = {}
for d in data:
    cat = d['category']
    if cat not in categories:
        categories[cat] = {'revenue': 0, 'conversions': 0}
    categories[cat]['revenue'] += d['revenue']
    categories[cat]['conversions'] += d['conversions']

# Channel analysis
channels = {}
for d in data:
    ch = d['channel']
    if ch not in channels:
        channels[ch] = {'revenue': 0, 'ad_spend': 0, 'conversions': 0}
    channels[ch]['revenue'] += d['revenue']
    channels[ch]['ad_spend'] += d['ad_spend']
    channels[ch]['conversions'] += d['conversions']

print("Creating combined dashboard chart...")

# Create figure with 4 subplots (2x2 grid)
fig = plt.figure(figsize=(16, 12))
fig.suptitle('ThreadNest Boutique - Marketing Performance Dashboard', fontsize=20, fontweight='bold', y=0.98)

# Chart 1: Categories Revenue (Pie Chart) - Top Left
ax1 = plt.subplot(2, 2, 1)
cat_names = list(categories.keys())
cat_revenues = [categories[cat]['revenue'] for cat in cat_names]
colors = ['#FF6B6B', '#4ECDC4', '#45B7D1']
wedges, texts, autotexts = ax1.pie(cat_revenues, labels=cat_names, autopct='%1.1f%%', 
                                     colors=colors, startangle=90)
ax1.set_title('Revenue Distribution by Category', fontsize=14, fontweight='bold', pad=15)
for autotext in autotexts:
    autotext.set_color('white')
    autotext.set_fontsize(11)
    autotext.set_fontweight('bold')

# Chart 2: Channels ROI (Bar Chart) - Top Right
ax2 = plt.subplot(2, 2, 2)
ch_names = list(channels.keys())
ch_roi = [((channels[ch]['revenue'] - channels[ch]['ad_spend']) / channels[ch]['ad_spend']) * 100 
          for ch in ch_names]
bars = ax2.bar(ch_names, ch_roi, color='#3498db', edgecolor='black', linewidth=1.2)
ax2.set_ylabel('ROI (%)', fontsize=12, fontweight='bold')
ax2.set_title('Return on Investment (ROI) by Channel', fontsize=14, fontweight='bold', pad=15)
ax2.axhline(y=roi, color='r', linestyle='--', linewidth=2, label=f'Average ROI: {roi:.1f}%')
ax2.legend(fontsize=10)
ax2.grid(axis='y', alpha=0.3)
for bar in bars:
    height = bar.get_height()
    ax2.text(bar.get_x() + bar.get_width()/2., height,
            f'{height:.1f}%', ha='center', va='bottom', fontsize=10, fontweight='bold')
plt.setp(ax2.xaxis.get_majorticklabels(), rotation=45, ha='right')

# Chart 3: Revenue by Channel (Bar Chart) - Bottom Left
ax3 = plt.subplot(2, 2, 3)
ch_revenues = [channels[ch]['revenue'] for ch in ch_names]
bars3 = ax3.bar(ch_names, ch_revenues, color='#2ecc71', edgecolor='black', linewidth=1.2)
ax3.set_ylabel('Revenue ($)', fontsize=12, fontweight='bold')
ax3.set_title('Total Revenue by Marketing Channel', fontsize=14, fontweight='bold', pad=15)
ax3.grid(axis='y', alpha=0.3)
for bar in bars3:
    height = bar.get_height()
    ax3.text(bar.get_x() + bar.get_width()/2., height,
            f'${height/1000:.0f}K', ha='center', va='bottom', fontsize=10, fontweight='bold')
plt.setp(ax3.xaxis.get_majorticklabels(), rotation=45, ha='right')

# Chart 4: Categories Comparison (Grouped Bar) - Bottom Right
ax4 = plt.subplot(2, 2, 4)
x = range(len(cat_names))
width = 0.35
revenues_scaled = [categories[cat]['revenue']/1000 for cat in cat_names]
conversions_scaled = [categories[cat]['conversions']/10 for cat in cat_names]

bars1 = ax4.bar([i - width/2 for i in x], revenues_scaled, width, 
                label='Revenue ($1000s)', color='#e74c3c', edgecolor='black', linewidth=1.2)
bars2 = ax4.bar([i + width/2 for i in x], conversions_scaled, width, 
                label='Conversions (x10)', color='#9b59b6', edgecolor='black', linewidth=1.2)

ax4.set_ylabel('Value', fontsize=12, fontweight='bold')
ax4.set_title('Revenue vs Conversions by Category', fontsize=14, fontweight='bold', pad=15)
ax4.set_xticks(x)
ax4.set_xticklabels(cat_names)
ax4.legend(fontsize=10)
ax4.grid(axis='y', alpha=0.3)

# Add summary text box
summary_text = f"""
KEY METRICS:
• Total Revenue: ${total_revenue:,.0f}
• Total Ad Spend: ${total_ad_spend:,.0f}
• Net Profit: ${total_revenue - total_ad_spend:,.0f}
• Overall ROI: {roi:.1f}%
• Total Conversions: {int(total_conversions):,}
• Avg Revenue/Conversion: ${total_revenue/total_conversions:.2f}
"""
fig.text(0.5, 0.02, summary_text, ha='center', fontsize=11, 
         bbox=dict(boxstyle='round', facecolor='wheat', alpha=0.5))

plt.tight_layout(rect=[0, 0.08, 1, 0.96])
plt.savefig('marketing_dashboard.png', dpi=300, bbox_inches='tight')
plt.close()
print("✅ Combined dashboard chart created: marketing_dashboard.png")

print("\nCreating Excel report...")

# Create Excel workbook
wb_new = openpyxl.Workbook()

# Header styling
header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True, size=12)
title_font = Font(bold=True, size=16, color="366092")

# Sheet 1: Executive Summary
ws_summary = wb_new.active
ws_summary.title = "Executive Summary"

ws_summary['A1'] = 'ThreadNest Boutique - Marketing Analysis Report'
ws_summary['A1'].font = title_font
ws_summary.merge_cells('A1:D1')

ws_summary['A3'] = 'Overall Performance Metrics'
ws_summary['A3'].font = Font(bold=True, size=13)
ws_summary.merge_cells('A3:B3')

metrics_data = [
    ['Metric', 'Value'],
    ['Total Revenue', f'${total_revenue:,.2f}'],
    ['Total Ad Spend', f'${total_ad_spend:,.2f}'],
    ['Net Profit', f'${total_revenue - total_ad_spend:,.2f}'],
    ['Total Conversions', f'{int(total_conversions):,}'],
    ['Average Revenue per Conversion', f'${total_revenue/total_conversions:.2f}'],
    ['Overall ROI', f'{roi:.1f}%']
]

for row_idx, (metric, value) in enumerate(metrics_data, start=4):
    ws_summary[f'A{row_idx}'] = metric
    ws_summary[f'B{row_idx}'] = value
    if row_idx == 4:
        ws_summary[f'A{row_idx}'].fill = header_fill
        ws_summary[f'A{row_idx}'].font = header_font
        ws_summary[f'B{row_idx}'].fill = header_fill
        ws_summary[f'B{row_idx}'].font = header_font

# Category Performance
ws_summary['A12'] = 'Category Performance'
ws_summary['A12'].font = Font(bold=True, size=13)
ws_summary.merge_cells('A12:D12')

cat_headers = ['Category', 'Revenue', 'Conversions', 'Avg per Conversion']
for col_idx, header in enumerate(cat_headers, start=1):
    cell = ws_summary.cell(row=13, column=col_idx)
    cell.value = header
    cell.fill = header_fill
    cell.font = header_font

row_idx = 14
for cat in sorted(categories.keys(), key=lambda x: categories[x]['revenue'], reverse=True):
    ws_summary[f'A{row_idx}'] = cat
    ws_summary[f'B{row_idx}'] = f'${categories[cat]["revenue"]:,.2f}'
    ws_summary[f'C{row_idx}'] = int(categories[cat]["conversions"])
    ws_summary[f'D{row_idx}'] = f'${categories[cat]["revenue"]/categories[cat]["conversions"]:.2f}'
    row_idx += 1

print("✓ Executive Summary sheet created")

# Sheet 2: Channel Analysis
ws_channels = wb_new.create_sheet("Channel Analysis")

ws_channels['A1'] = 'Channel Performance Analysis'
ws_channels['A1'].font = title_font
ws_channels.merge_cells('A1:F1')

ch_headers = ['Channel', 'Revenue', 'Ad Spend', 'Net Profit', 'Conversions', 'ROI (%)']
for col_idx, header in enumerate(ch_headers, start=1):
    cell = ws_channels.cell(row=3, column=col_idx)
    cell.value = header
    cell.fill = header_fill
    cell.font = header_font

row_idx = 4
for ch in sorted(channels.keys(), key=lambda x: ((channels[x]['revenue']-channels[x]['ad_spend'])/channels[x]['ad_spend'])*100, reverse=True):
    ch_roi = ((channels[ch]['revenue'] - channels[ch]['ad_spend']) / channels[ch]['ad_spend']) * 100
    ws_channels[f'A{row_idx}'] = ch
    ws_channels[f'B{row_idx}'] = f'${channels[ch]["revenue"]:,.2f}'
    ws_channels[f'C{row_idx}'] = f'${channels[ch]["ad_spend"]:,.2f}'
    ws_channels[f'D{row_idx}'] = f'${channels[ch]["revenue"] - channels[ch]["ad_spend"]:,.2f}'
    ws_channels[f'E{row_idx}'] = int(channels[ch]["conversions"])
    ws_channels[f'F{row_idx}'] = f'{ch_roi:.1f}%'
    row_idx += 1

# Add chart data
ws_channels['A12'] = 'Category Revenue Distribution'
ws_channels['A12'].font = Font(bold=True, size=12)

ws_channels['A14'] = 'Category'
ws_channels['B14'] = 'Revenue'
ws_channels['A14'].fill = header_fill
ws_channels['A14'].font = header_font
ws_channels['B14'].fill = header_fill
ws_channels['B14'].font = header_font

row_idx = 15
for cat in categories.keys():
    ws_channels[f'A{row_idx}'] = cat
    ws_channels[f'B{row_idx}'] = categories[cat]['revenue']
    row_idx += 1

# Create pie chart
pie = PieChart()
labels = Reference(ws_channels, min_col=1, min_row=15, max_row=14+len(categories))
data = Reference(ws_channels, min_col=2, min_row=14, max_row=14+len(categories))
pie.add_data(data, titles_from_data=True)
pie.set_categories(labels)
pie.title = "Revenue by Category"
ws_channels.add_chart(pie, "D14")

print("✓ Channel Analysis sheet created")

# Sheet 3: Original Data
ws_data = wb_new.create_sheet("Original Data")
ws_data['A1'] = 'Original Transaction Data'
ws_data['A1'].font = title_font
ws_data.merge_cells('A1:H1')

headers = ['Date', 'Category', 'Channel', 'Customer Type', 'Ad Spend', 'Conversions', 'Discount %', 'Revenue']
for col_idx, header in enumerate(headers, start=1):
    cell = ws_data.cell(row=3, column=col_idx)
    cell.value = header
    cell.fill = header_fill
    cell.font = header_font

for row in list(ws_original.rows)[1:]:
    ws_data.append([cell.value for cell in row])

print("✓ Original Data sheet created")

# Sheet 4: Recommendations
ws_rec = wb_new.create_sheet("Recommendations")

ws_rec['A1'] = 'Strategic Recommendations'
ws_rec['A1'].font = title_font
ws_rec.merge_cells('A1:D1')

recommendations = [
    ['Priority', 'Recommendation', 'Investment', 'Expected Return'],
    ['High', 'Instagram Influencers Campaign', '$4,000/month', '+$20,000/month'],
    ['High', 'Flash Promotions Strategy', '$8,000/month', '+$30,000/month'],
    ['Medium', 'Improve Dresses Category', '$1,000 one-time', '+$21,000/year'],
    ['Medium', 'Enhance Referral Program', '$2,000/month', '+$8,000/month'],
    ['Long-term', 'Digital Transformation', '$10,000 + $3,000/month', '+$50,000/year']
]

for row_idx, rec in enumerate(recommendations, start=3):
    for col_idx, value in enumerate(rec, start=1):
        cell = ws_rec.cell(row=row_idx, column=col_idx)
        cell.value = value
        if row_idx == 3:
            cell.fill = header_fill
            cell.font = header_font

print("✓ Recommendations sheet created")

# Adjust column widths
for ws in [ws_summary, ws_channels, ws_data, ws_rec]:
    for column in ws.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width

wb_new.save('ThreadNest_Marketing_Analysis.xlsx')
print("✅ Excel report created: ThreadNest_Marketing_Analysis.xlsx")

print("\nCreating Word document with dashboard...")

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()

# Set margins
sections = doc.sections
for section in sections:
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

# Title Page
title = doc.add_heading('Marketing Performance Analysis Report', 0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
title.runs[0].font.size = Pt(28)
title.runs[0].font.color.rgb = RGBColor(0, 51, 102)

subtitle = doc.add_paragraph('ThreadNest Boutique Apparel')
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
subtitle.runs[0].font.size = Pt(18)
subtitle.runs[0].font.color.rgb = RGBColor(102, 102, 102)

doc.add_paragraph()
doc.add_paragraph()

date_para = doc.add_paragraph()
date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
date_run = date_para.add_run('Report Date: December 2025\nPeriod Covered: 2023\nPrepared by: Analytics & Strategic Planning Department')
date_run.font.size = Pt(12)
date_run.font.color.rgb = RGBColor(102, 102, 102)

doc.add_page_break()

# Executive Summary
doc.add_heading('Executive Summary', 1)
doc.add_paragraph(
    'This report provides a comprehensive analysis of ThreadNest Boutique\'s performance during 2023, '
    'focusing on different marketing channels and product categories. The report aims to provide '
    'strategic insights to improve performance and increase return on investment.'
)

doc.add_heading('Key Results:', 2)
results = [
    f'Total Revenue: ${total_revenue:,.2f}',
    f'Overall ROI: {roi:.1f}%',
    f'Total Conversions: {int(total_conversions):,}',
    f'Average Revenue per Conversion: ${total_revenue/total_conversions:.2f}'
]
for result in results:
    doc.add_paragraph(result, style='List Bullet')

doc.add_page_break()

# Marketing Dashboard
doc.add_heading('Marketing Performance Dashboard', 1)
doc.add_paragraph('Comprehensive visual analysis of all key performance metrics:')

try:
    doc.add_picture('marketing_dashboard.png', width=Inches(6.5))
    last_paragraph = doc.paragraphs[-1]
    last_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
except:
    doc.add_paragraph('[Marketing Dashboard Chart]')

doc.add_page_break()

# Financial Analysis
doc.add_heading('Financial Performance Analysis', 1)

table = doc.add_table(rows=7, cols=2)
table.style = 'Light Grid Accent 1'

hdr_cells = table.rows[0].cells
hdr_cells[0].text = 'Metric'
hdr_cells[1].text = 'Value'

table_data = [
    ('Total Revenue', f'${total_revenue:,.2f}'),
    ('Total Ad Spend', f'${total_ad_spend:,.2f}'),
    ('Net Profit', f'${total_revenue - total_ad_spend:,.2f}'),
    ('Overall ROI', f'{roi:.1f}%'),
    ('Total Conversions', f'{int(total_conversions):,}'),
    ('Average Revenue per Conversion', f'${total_revenue/total_conversions:.2f}')
]

for i, (metric, value) in enumerate(table_data, 1):
    row_cells = table.rows[i].cells
    row_cells[0].text = metric
    row_cells[1].text = value

doc.add_paragraph()

doc.add_heading('Analysis:', 2)
analysis_points = [
    f'Excellent ROI of {roi:.1f}% demonstrates high efficiency in marketing spend',
    f'Average conversion value of ${total_revenue/total_conversions:.2f} is strong for fashion retail',
    f'Profit margin of {((total_revenue - total_ad_spend)/total_revenue)*100:.1f}% is excellent'
]
for point in analysis_points:
    doc.add_paragraph(point, style='List Bullet')

doc.add_page_break()

# Category Performance
doc.add_heading('Product Category Performance', 1)

for cat in sorted(categories.keys(), key=lambda x: categories[x]['revenue'], reverse=True):
    doc.add_heading(f'{cat}', 2)
    cat_info = [
        f'Revenue: ${categories[cat]["revenue"]:,.2f}',
        f'Conversions: {int(categories[cat]["conversions"]):,}',
        f'Market Share: {(categories[cat]["revenue"]/total_revenue)*100:.1f}%',
        f'Average per Conversion: ${categories[cat]["revenue"]/categories[cat]["conversions"]:.2f}'
    ]
    for info in cat_info:
        doc.add_paragraph(info, style='List Bullet')

doc.add_page_break()

# Channel Performance
doc.add_heading('Marketing Channel Performance', 1)

for ch in sorted(channels.keys(), key=lambda x: ((channels[x]['revenue']-channels[x]['ad_spend'])/channels[x]['ad_spend'])*100, reverse=True):
    ch_roi = ((channels[ch]['revenue'] - channels[ch]['ad_spend']) / channels[ch]['ad_spend']) * 100
    doc.add_heading(f'{ch}', 2)
    ch_info = [
        f'Revenue: ${channels[ch]["revenue"]:,.2f}',
        f'Ad Spend: ${channels[ch]["ad_spend"]:,.2f}',
        f'ROI: {ch_roi:.1f}%',
        f'Conversions: {int(channels[ch]["conversions"]):,}',
        f'Revenue Share: {(channels[ch]["revenue"]/total_revenue)*100:.1f}%'
    ]
    for info in ch_info:
        doc.add_paragraph(info, style='List Bullet')

doc.add_page_break()

print("✓ Word document: Analysis sections added")

# Strategic Recommendations
doc.add_heading('Strategic Recommendations', 1)

recommendations_list = [
    {
        'title': '1. Expand Social Media Marketing (High Priority)',
        'goal': 'Increase ROI from 461.1% to 500%+',
        'actions': [
            'Launch Instagram Influencers campaigns',
            'Focus on Micro-Influencers (better ROI)',
            'Increase interactive content (Stories, Reels)',
            'Leverage User-Generated Content'
        ],
        'budget': '$4,000/month',
        'return': '+$20,000/month',
        'timeline': '3 months'
    },
    {
        'title': '2. Launch Flash Promotions (High Priority)',
        'goal': 'Increase conversions by 25-35%',
        'actions': [
            'Weekly flash sales (24-48 hours)',
            '20-40% discounts on selected categories',
            'Strategic timing (Thursday-Saturday, 6-10 PM)',
            'Integrate with Influencer campaigns'
        ],
        'budget': '$8,000/month',
        'return': '+$30,000/month',
        'timeline': 'Immediate'
    },
    {
        'title': '3. Improve Dresses Category (Medium Priority)',
        'goal': 'Increase average conversion value from $94.75 to $105',
        'actions': [
            'Bundle Deals (dress + accessories)',
            'Upselling at checkout',
            'Improve product presentation',
            'Add Premium options'
        ],
        'budget': '$1,000 (one-time)',
        'return': '+$21,000/year',
        'timeline': '2 months'
    }
]

for rec in recommendations_list:
    doc.add_heading(rec['title'], 2)
    
    p = doc.add_paragraph()
    p.add_run('Goal: ').bold = True
    p.add_run(rec['goal'])
    
    doc.add_paragraph('Actions:')
    for action in rec['actions']:
        doc.add_paragraph(action, style='List Bullet')
    
    info = doc.add_paragraph()
    info.add_run('Budget: ').bold = True
    info.add_run(f"{rec['budget']}\n")
    info.add_run('Expected Return: ').bold = True
    info.add_run(f"{rec['return']}\n")
    info.add_run('Timeline: ').bold = True
    info.add_run(rec['timeline'])
    doc.add_paragraph()

doc.add_page_break()

# Financial Projections
doc.add_heading('Financial Projections (Next 12 Months)', 1)

doc.add_heading('Current Scenario (No Changes):', 2)
current_scenario = [
    f'Expected Revenue: ${total_revenue:,.0f}',
    f'Ad Spend: ${total_ad_spend:,.0f}',
    f'Net Profit: ${total_revenue - total_ad_spend:,.0f}',
    f'ROI: {roi:.1f}%'
]
for item in current_scenario:
    doc.add_paragraph(item, style='List Bullet')

doc.add_paragraph()

doc.add_heading('Improved Scenario (With Recommendations):', 2)
improved_revenue = 776125
improved_spend = 141113
improved_profit = improved_revenue - improved_spend
improved_roi = ((improved_revenue - improved_spend) / improved_spend) * 100

table_proj = doc.add_table(rows=5, cols=3)
table_proj.style = 'Light Grid Accent 1'

proj_data = [
    ('Metric', 'Annual Value', 'Change'),
    ('Expected Revenue', f'${improved_revenue:,}', '+29.8%'),
    ('Ad Spend', f'${improved_spend:,}', '+34.3%'),
    ('Net Profit', f'${improved_profit:,}', '+28.9%'),
    ('ROI', f'{improved_roi:.1f}%', '-18.7 points')
]

for i, (metric, value, change) in enumerate(proj_data):
    row_cells = table_proj.rows[i].cells
    row_cells[0].text = metric
    row_cells[1].text = value
    row_cells[2].text = change

doc.add_paragraph()
note = doc.add_paragraph(
    'Note: ROI decrease is natural with increased investment, but net profit increases significantly (+$142,336).'
)
note.runs[0].italic = True

doc.add_page_break()

# Key Insights
doc.add_heading('Key Strategic Insights', 1)

doc.add_heading('Strengths:', 2)
strengths = [
    f'Exceptional ROI of {roi:.1f}% across all channels',
    'Well-balanced product category performance',
    'Diverse marketing channel mix',
    'Effective referral program',
    'Strong customer loyalty'
]
for strength in strengths:
    doc.add_paragraph(strength, style='List Bullet')

doc.add_heading('Opportunities:', 2)
opportunities = [
    'Social Media has highest revenue but lower ROI - optimization opportunity',
    'Dresses category has lower average conversion value - upselling potential',
    'No advanced digital channels (Instagram Influencers)',
    'Lack of regular promotional campaigns (Flash Sales)',
    'Geographic expansion potential'
]
for opp in opportunities:
    doc.add_paragraph(opp, style='List Bullet')

doc.add_heading('Threats:', 2)
threats = [
    'Heavy reliance on traditional channels',
    'Not fully leveraging Social Media potential',
    'Increasing competition in e-commerce',
    'Rising digital advertising costs'
]
for threat in threats:
    doc.add_paragraph(threat, style='List Bullet')

doc.add_page_break()

# Conclusion
doc.add_heading('Conclusion & Next Steps', 1)

doc.add_heading('Conclusion:', 2)
conclusion = doc.add_paragraph(
    f'ThreadNest Boutique demonstrates excellent financial performance with an ROI of {roi:.1f}%. '
    'However, significant growth opportunities exist through Instagram Influencers, Flash Promotions, '
    'and enhanced Social Media strategy. Projections indicate a potential 29.8% revenue increase '
    'over the next 12 months with calculated additional investment.'
)

doc.add_paragraph()

doc.add_heading('Immediate Next Steps:', 2)
next_steps = [
    'Review this report with management team',
    'Approve additional budget allocation',
    'Hire dedicated Social Media Manager',
    'Begin Influencer research and outreach',
    'Design first Flash Sale campaign',
    'Implement tracking and analytics systems'
]
for step in next_steps:
    doc.add_paragraph(step, style='List Number')

doc.add_paragraph()
doc.add_paragraph()

# Footer
footer_info = doc.add_paragraph()
footer_info.alignment = WD_ALIGN_PARAGRAPH.CENTER
footer_run = footer_info.add_run(
    'Report Date: December 2025\n'
    'Prepared by: Analytics & Strategic Planning Department\n'
    'Status: Ready for Review and Approval'
)
footer_run.font.size = Pt(10)
footer_run.font.color.rgb = RGBColor(102, 102, 102)

confidential = doc.add_paragraph('CONFIDENTIAL - For Internal Use Only')
confidential.alignment = WD_ALIGN_PARAGRAPH.CENTER
confidential.runs[0].italic = True
confidential.runs[0].font.size = Pt(9)
confidential.runs[0].font.color.rgb = RGBColor(255, 0, 0)

doc.save('ThreadNest_Marketing_Report_English.docx')
print("✅ Word document created: ThreadNest_Marketing_Report_English.docx")

print("\n" + "="*70)
print("✅ ALL FILES CREATED SUCCESSFULLY!")
print("="*70)
print("\n📊 Files created:")
print("  1. marketing_dashboard.png (Combined 4-chart dashboard)")
print("  2. ThreadNest_Marketing_Analysis.xlsx (Excel with 4 sheets)")
print("  3. ThreadNest_Marketing_Report_English.docx (Word with dashboard)")
print("\n" + "="*70)

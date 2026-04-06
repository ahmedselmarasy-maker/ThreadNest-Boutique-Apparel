import openpyxl
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import matplotlib.pyplot as plt
import matplotlib
matplotlib.use('Agg')  # Use non-interactive backend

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

print("Creating charts...")

# Chart 1: Categories Revenue (Pie Chart)
fig1, ax1 = plt.subplots(figsize=(10, 6))
cat_names = list(categories.keys())
cat_revenues = [categories[cat]['revenue'] for cat in cat_names]
colors = ['#FF6B6B', '#4ECDC4', '#45B7D1']
ax1.pie(cat_revenues, labels=cat_names, autopct='%1.1f%%', colors=colors, startangle=90)
ax1.set_title('توزيع الإيرادات حسب فئات المنتجات', fontsize=16, pad=20)
plt.tight_layout()
plt.savefig('chart_categories_pie.png', dpi=300, bbox_inches='tight')
plt.close()
print("✓ Chart 1: Categories Pie Chart created")

# Chart 2: Channels ROI (Bar Chart)
fig2, ax2 = plt.subplots(figsize=(12, 6))
ch_names = list(channels.keys())
ch_roi = [((channels[ch]['revenue'] - channels[ch]['ad_spend']) / channels[ch]['ad_spend']) * 100 
          for ch in ch_names]
bars = ax2.bar(ch_names, ch_roi, color='#3498db')
ax2.set_ylabel('ROI (%)', fontsize=12)
ax2.set_title('عائد الاستثمار (ROI) حسب القنوات التسويقية', fontsize=16, pad=20)
ax2.axhline(y=roi, color='r', linestyle='--', label=f'Average ROI: {roi:.1f}%')
ax2.legend()
for bar in bars:
    height = bar.get_height()
    ax2.text(bar.get_x() + bar.get_width()/2., height,
            f'{height:.1f}%', ha='center', va='bottom', fontsize=10)
plt.xticks(rotation=45, ha='right')
plt.tight_layout()
plt.savefig('chart_channels_roi.png', dpi=300, bbox_inches='tight')
plt.close()
print("✓ Chart 2: Channels ROI Bar Chart created")


# Chart 3: Revenue by Channel (Bar Chart)
fig3, ax3 = plt.subplots(figsize=(12, 6))
ch_revenues = [channels[ch]['revenue'] for ch in ch_names]
bars3 = ax3.bar(ch_names, ch_revenues, color='#2ecc71')
ax3.set_ylabel('Revenue ($)', fontsize=12)
ax3.set_title('الإيرادات حسب القنوات التسويقية', fontsize=16, pad=20)
for bar in bars3:
    height = bar.get_height()
    ax3.text(bar.get_x() + bar.get_width()/2., height,
            f'${height:,.0f}', ha='center', va='bottom', fontsize=9)
plt.xticks(rotation=45, ha='right')
plt.tight_layout()
plt.savefig('chart_channels_revenue.png', dpi=300, bbox_inches='tight')
plt.close()
print("✓ Chart 3: Channels Revenue Bar Chart created")

# Chart 4: Categories Comparison (Grouped Bar)
fig4, ax4 = plt.subplots(figsize=(12, 6))
x = range(len(cat_names))
width = 0.35
revenues_scaled = [categories[cat]['revenue']/1000 for cat in cat_names]
conversions_scaled = [categories[cat]['conversions']/10 for cat in cat_names]

bars1 = ax4.bar([i - width/2 for i in x], revenues_scaled, width, label='Revenue (x$1000)', color='#e74c3c')
bars2 = ax4.bar([i + width/2 for i in x], conversions_scaled, width, label='Conversions (x10)', color='#9b59b6')

ax4.set_ylabel('Value', fontsize=12)
ax4.set_title('مقارنة الإيرادات والتحويلات حسب الفئات', fontsize=16, pad=20)
ax4.set_xticks(x)
ax4.set_xticklabels(cat_names)
ax4.legend()
plt.tight_layout()
plt.savefig('chart_categories_comparison.png', dpi=300, bbox_inches='tight')
plt.close()
print("✓ Chart 4: Categories Comparison Chart created")

print("\nCreating Excel report with charts...")

# Create new Excel workbook with analysis
wb_new = openpyxl.Workbook()

# Sheet 1: Summary
ws_summary = wb_new.active
ws_summary.title = "Summary"

# Header styling
header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True, size=14)
title_font = Font(bold=True, size=18, color="366092")

# Title
ws_summary['A1'] = 'ThreadNest Boutique - Marketing Analysis Report'
ws_summary['A1'].font = title_font
ws_summary.merge_cells('A1:D1')

# Overall Metrics
ws_summary['A3'] = 'Overall Performance Metrics'
ws_summary['A3'].font = Font(bold=True, size=14)
ws_summary.merge_cells('A3:B3')

metrics_data = [
    ['Metric', 'Value'],
    ['Total Revenue', f'${total_revenue:,.2f}'],
    ['Total Ad Spend', f'${total_ad_spend:,.2f}'],
    ['Net Profit', f'${total_revenue - total_ad_spend:,.2f}'],
    ['Total Conversions', f'{int(total_conversions):,}'],
    ['Average Revenue per Conversion', f'${total_revenue/total_conversions:.2f}'],
    ['ROI', f'{roi:.1f}%']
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
ws_summary['A12'].font = Font(bold=True, size=14)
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

print("✓ Summary sheet created")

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

# Add Excel chart for categories
ws_channels['A12'] = 'Category Revenue Distribution'
ws_channels['A12'].font = Font(bold=True, size=12)

# Prepare data for chart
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

# Create pie chart in Excel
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

# Copy headers
headers = ['Date', 'Category', 'Channel', 'Customer Type', 'Ad Spend', 'Conversions', 'Discount %', 'Revenue']
for col_idx, header in enumerate(headers, start=1):
    cell = ws_data.cell(row=3, column=col_idx)
    cell.value = header
    cell.fill = header_fill
    cell.font = header_font

# Copy data from original workbook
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

# Save Excel file
wb_new.save('ThreadNest_Analysis_Report.xlsx')
print("\n✅ Excel report created: ThreadNest_Analysis_Report.xlsx")

# Now create enhanced Word document with charts
print("\nCreating enhanced Word document with charts...")

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()

# Set margins
sections = doc.sections
for section in sections:
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

# Title Page
title = doc.add_heading('تقرير تحليل الأداء التسويقي', 0)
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
date_run = date_para.add_run('تاريخ التقرير: ديسمبر 2025\nالفترة المشمولة: 2023\nإعداد: قسم التحليل والتخطيط الاستراتيجي')
date_run.font.size = Pt(12)
date_run.font.color.rgb = RGBColor(102, 102, 102)

doc.add_page_break()

# Executive Summary
doc.add_heading('الملخص التنفيذي', 1)
doc.add_paragraph(
    'يقدم هذا التقرير تحليلاً شاملاً لأداء ThreadNest Boutique خلال عام 2023، '
    'مع التركيز على القنوات التسويقية المختلفة وفئات المنتجات.'
)

doc.add_heading('النتائج الرئيسية:', 2)
results = [
    f'إجمالي إيرادات: ${total_revenue:,.2f}',
    f'عائد استثمار إجمالي: {roi:.1f}%',
    f'إجمالي تحويلات: {int(total_conversions):,} عملية',
    f'متوسط قيمة التحويل: ${total_revenue/total_conversions:.2f}'
]
for result in results:
    doc.add_paragraph(result, style='List Bullet')

doc.add_page_break()

# Financial Analysis with Table
doc.add_heading('تحليل الأداء المالي', 1)

table = doc.add_table(rows=7, cols=2)
table.style = 'Light Grid Accent 1'

hdr_cells = table.rows[0].cells
hdr_cells[0].text = 'المؤشر'
hdr_cells[1].text = 'القيمة'

table_data = [
    ('إجمالي الإيرادات', f'${total_revenue:,.2f}'),
    ('إجمالي الإنفاق الإعلاني', f'${total_ad_spend:,.2f}'),
    ('صافي الربح', f'${total_revenue - total_ad_spend:,.2f}'),
    ('عائد الاستثمار (ROI)', f'{roi:.1f}%'),
    ('إجمالي التحويلات', f'{int(total_conversions):,}'),
    ('متوسط الإيراد لكل تحويل', f'${total_revenue/total_conversions:.2f}')
]

for i, (metric, value) in enumerate(table_data, 1):
    row_cells = table.rows[i].cells
    row_cells[0].text = metric
    row_cells[1].text = value

doc.add_page_break()

# Categories Performance with Chart
doc.add_heading('أداء فئات المنتجات', 1)

# Add pie chart
doc.add_paragraph('توزيع الإيرادات حسب الفئات:')
try:
    doc.add_picture('chart_categories_pie.png', width=Inches(6))
except:
    doc.add_paragraph('[الرسم البياني: توزيع الإيرادات حسب الفئات]')

doc.add_paragraph()

# Category details table
for cat in sorted(categories.keys(), key=lambda x: categories[x]['revenue'], reverse=True):
    doc.add_heading(f'{cat}', 3)
    cat_info = [
        f'الإيرادات: ${categories[cat]["revenue"]:,.2f}',
        f'التحويلات: {int(categories[cat]["conversions"]):,}',
        f'متوسط قيمة التحويل: ${categories[cat]["revenue"]/categories[cat]["conversions"]:.2f}'
    ]
    for info in cat_info:
        doc.add_paragraph(info, style='List Bullet')

doc.add_page_break()

print("✓ Word document: Executive summary and categories added")

# Channels Performance with Charts
doc.add_heading('أداء القنوات التسويقية', 1)

# Add ROI chart
doc.add_paragraph('عائد الاستثمار (ROI) حسب القنوات:')
try:
    doc.add_picture('chart_channels_roi.png', width=Inches(6))
except:
    doc.add_paragraph('[الرسم البياني: ROI حسب القنوات]')

doc.add_paragraph()

# Add Revenue chart
doc.add_paragraph('الإيرادات حسب القنوات:')
try:
    doc.add_picture('chart_channels_revenue.png', width=Inches(6))
except:
    doc.add_paragraph('[الرسم البياني: الإيرادات حسب القنوات]')

doc.add_page_break()

# Channel details
doc.add_heading('تفاصيل أداء القنوات:', 2)

for ch in sorted(channels.keys(), key=lambda x: ((channels[x]['revenue']-channels[x]['ad_spend'])/channels[x]['ad_spend'])*100, reverse=True):
    ch_roi = ((channels[ch]['revenue'] - channels[ch]['ad_spend']) / channels[ch]['ad_spend']) * 100
    doc.add_heading(f'{ch}', 3)
    ch_info = [
        f'الإيرادات: ${channels[ch]["revenue"]:,.2f}',
        f'الإنفاق الإعلاني: ${channels[ch]["ad_spend"]:,.2f}',
        f'ROI: {ch_roi:.1f}%',
        f'التحويلات: {int(channels[ch]["conversions"]):,}'
    ]
    for info in ch_info:
        doc.add_paragraph(info, style='List Bullet')

doc.add_page_break()

# Strategic Recommendations
doc.add_heading('التوصيات الاستراتيجية', 1)

recommendations_list = [
    {
        'title': '1. التوسع في Social Media (أولوية عالية)',
        'goal': 'زيادة ROI من 461.1% إلى 500%+',
        'actions': [
            'إطلاق حملات Instagram Influencers',
            'التركيز على Micro-Influencers',
            'زيادة المحتوى التفاعلي (Stories, Reels)',
            'استخدام User-Generated Content'
        ],
        'budget': '$4,000 شهرياً',
        'return': '+$20,000 شهرياً'
    },
    {
        'title': '2. إطلاق Flash Promotions (أولوية عالية)',
        'goal': 'زيادة التحويلات بنسبة 25-35%',
        'actions': [
            'عروض سريعة أسبوعية (24-48 ساعة)',
            'خصومات 20-40% على فئات محددة',
            'توقيت استراتيجي (الخميس-السبت)',
            'دمج مع حملات Influencers'
        ],
        'budget': '$8,000 شهرياً',
        'return': '+$30,000 شهرياً'
    },
    {
        'title': '3. تحسين فئة Dresses (أولوية متوسطة)',
        'goal': 'رفع متوسط قيمة التحويل من $94.75 إلى $105',
        'actions': [
            'Bundle Deals (فستان + إكسسوار)',
            'Upselling عند الشراء',
            'تحسين عرض المنتجات',
            'إضافة خيارات Premium'
        ],
        'budget': '$1,000 (مرة واحدة)',
        'return': '+$21,000 سنوياً'
    }
]

for rec in recommendations_list:
    doc.add_heading(rec['title'], 2)
    p = doc.add_paragraph()
    p.add_run('الهدف: ').bold = True
    p.add_run(rec['goal'])
    
    doc.add_paragraph('الإجراءات:')
    for action in rec['actions']:
        doc.add_paragraph(action, style='List Bullet')
    
    info = doc.add_paragraph()
    info.add_run('الميزانية: ').bold = True
    info.add_run(f"{rec['budget']}\n")
    info.add_run('العائد المتوقع: ').bold = True
    info.add_run(rec['return'])
    doc.add_paragraph()

doc.add_page_break()

# Financial Projections
doc.add_heading('التوقعات المالية (12 شهر قادم)', 1)

doc.add_heading('السيناريو المحسّن:', 2)
table_proj = doc.add_table(rows=5, cols=3)
table_proj.style = 'Light Grid Accent 1'

proj_data = [
    ('المؤشر', 'القيمة السنوية', 'الزيادة'),
    ('الإيرادات المتوقعة', '$776,125', '+29.8%'),
    ('الإنفاق الإعلاني', '$141,113', '+34.3%'),
    ('صافي الربح', '$635,012', '+28.9%'),
    ('ROI', '450.0%', '-18.7 نقطة')
]

for i, (metric, value, change) in enumerate(proj_data):
    row_cells = table_proj.rows[i].cells
    row_cells[0].text = metric
    row_cells[1].text = value
    row_cells[2].text = change

doc.add_paragraph()
note = doc.add_paragraph('ملاحظة: انخفاض ROI طبيعي مع زيادة الاستثمار، لكن صافي الربح يزيد بشكل كبير (+$142,336).')
note.runs[0].italic = True

doc.add_page_break()

# Conclusion
doc.add_heading('الخلاصة', 1)

conclusion = doc.add_paragraph(
    f'ThreadNest Boutique يتمتع بأداء مالي ممتاز مع ROI يبلغ {roi:.1f}%. '
    'التوصيات المقترحة يمكن أن تزيد الإيرادات بنسبة 29.8% خلال 12 شهر القادم '
    'مع استثمار إضافي محسوب يبلغ $36,000 سنوياً.'
)

doc.add_heading('الخطوات التالية الفورية:', 2)
next_steps = [
    'مراجعة التقرير مع الإدارة',
    'الموافقة على الميزانية الإضافية',
    'تعيين Social Media Manager',
    'البدء في البحث عن Influencers',
    'تصميم أول حملة Flash Sale'
]
for step in next_steps:
    doc.add_paragraph(step, style='List Number')

doc.add_paragraph()
doc.add_paragraph()

# Footer
footer_info = doc.add_paragraph()
footer_info.alignment = WD_ALIGN_PARAGRAPH.CENTER
footer_run = footer_info.add_run(
    'تاريخ إعداد التقرير: ديسمبر 2025\n'
    'إعداد: قسم التحليل والتخطيط الاستراتيجي\n'
    'الحالة: جاهز للمراجعة والموافقة'
)
footer_run.font.size = Pt(10)
footer_run.font.color.rgb = RGBColor(102, 102, 102)

confidential = doc.add_paragraph('هذا التقرير سري ومخصص للاستخدام الداخلي فقط')
confidential.alignment = WD_ALIGN_PARAGRAPH.CENTER
confidential.runs[0].italic = True
confidential.runs[0].font.size = Pt(9)
confidential.runs[0].font.color.rgb = RGBColor(255, 0, 0)

# Save Word document
doc.save('ThreadNest_Report_with_Charts.docx')
print("✅ Enhanced Word document created: ThreadNest_Report_with_Charts.docx")

print("\n" + "="*60)
print("✅ ALL FILES CREATED SUCCESSFULLY!")
print("="*60)
print("\n📊 Charts created:")
print("  - chart_categories_pie.png")
print("  - chart_channels_roi.png")
print("  - chart_channels_revenue.png")
print("  - chart_categories_comparison.png")
print("\n📄 Reports created:")
print("  - ThreadNest_Analysis_Report.xlsx (Excel with 4 sheets)")
print("  - ThreadNest_Report_with_Charts.docx (Word with charts)")
print("\n" + "="*60)

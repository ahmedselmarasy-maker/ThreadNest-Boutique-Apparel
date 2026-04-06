from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# Create document
doc = Document()

# Set document margins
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

# Date info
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
    'مع التركيز على القنوات التسويقية المختلفة وفئات المنتجات. '
    'يهدف التقرير إلى تقديم رؤى استراتيجية لتحسين الأداء وزيادة العائد على الاستثمار.'
)

doc.add_heading('النتائج الرئيسية:', 2)
results = [
    'إجمالي إيرادات: $597,788.46',
    'عائد استثمار إجمالي: 468.7%',
    'إجمالي تحويلات: 6,089 عملية',
    'متوسط قيمة التحويل: $98.18'
]
for result in results:
    p = doc.add_paragraph(result, style='List Bullet')
    p.runs[0].font.size = Pt(11)

doc.add_page_break()

print("Creating financial analysis section...")

# Financial Analysis
doc.add_heading('تحليل الأداء المالي', 1)

doc.add_heading('نظرة عامة على الإيرادات', 2)

# Create table
table = doc.add_table(rows=7, cols=2)
table.style = 'Light Grid Accent 1'

# Header
hdr_cells = table.rows[0].cells
hdr_cells[0].text = 'المؤشر'
hdr_cells[1].text = 'القيمة'

# Data
data = [
    ('إجمالي الإيرادات', '$597,788.46'),
    ('إجمالي الإنفاق الإعلاني', '$105,112.58'),
    ('صافي الربح', '$492,675.88'),
    ('عائد الاستثمار (ROI)', '468.7%'),
    ('إجمالي التحويلات', '6,089'),
    ('متوسط الإيراد لكل تحويل', '$98.18')
]

for i, (metric, value) in enumerate(data, 1):
    row_cells = table.rows[i].cells
    row_cells[0].text = metric
    row_cells[1].text = value

doc.add_paragraph()

doc.add_heading('التحليل:', 3)
analysis_points = [
    'العائد على الاستثمار ممتاز (468.7%) مما يدل على كفاءة عالية في الإنفاق التسويقي',
    'متوسط قيمة التحويل ($98.18) يعتبر جيد لقطاع الأزياء',
    'نسبة الربح إلى الإيرادات: 82.4% (ممتاز)'
]
for point in analysis_points:
    doc.add_paragraph(point, style='List Bullet')

doc.add_page_break()

# Product Categories Performance
doc.add_heading('أداء فئات المنتجات', 1)

doc.add_heading('الترتيب حسب الإيرادات:', 2)

# Accessories
doc.add_heading('1. Accessories (إكسسوارات)', 3)
acc_data = [
    'الإيرادات: $204,885.66',
    'التحويلات: 2,045',
    'الحصة السوقية: 34.3%',
    'متوسط قيمة التحويل: $100.19'
]
for item in acc_data:
    doc.add_paragraph(item, style='List Bullet')
doc.add_paragraph('التحليل: الفئة الأعلى أداءً، تمثل أكثر من ثلث الإيرادات الإجمالية.').italic = True

# Jackets
doc.add_heading('2. Jackets (جاكيتات)', 3)
jac_data = [
    'الإيرادات: $201,204.24',
    'التحويلات: 2,021',
    'الحصة السوقية: 33.7%',
    'متوسط قيمة التحويل: $99.56'
]
for item in jac_data:
    doc.add_paragraph(item, style='List Bullet')
doc.add_paragraph('التحليل: أداء قوي ومتوازن، قريب جداً من الإكسسوارات.').italic = True

# Dresses
doc.add_heading('3. Dresses (فساتين)', 3)
dre_data = [
    'الإيرادات: $191,698.56',
    'التحويلات: 2,023',
    'الحصة السوقية: 32.1%',
    'متوسط قيمة التحويل: $94.75'
]
for item in dre_data:
    doc.add_paragraph(item, style='List Bullet')
doc.add_paragraph('التحليل: أداء جيد لكن أقل قليلاً في متوسط قيمة التحويل.').italic = True

doc.add_page_break()

print("Creating channels performance section...")

# Marketing Channels Performance
doc.add_heading('أداء القنوات التسويقية', 1)

doc.add_heading('الترتيب حسب عائد الاستثمار (ROI):', 2)

channels_data = [
    ('Flyers (المنشورات الورقية)', '$120,878.84', '$20,783.71', '481.6%', '20.2%'),
    ('Walk-in (الزيارات المباشرة)', '$115,743.85', '$19,986.42', '479.1%', '19.4%'),
    ('Referral (الإحالات)', '$115,356.72', '$20,451.82', '464.2%', '19.3%'),
    ('Social Media (وسائل التواصل)', '$129,280.94', '$23,044.04', '461.1%', '21.6%'),
    ('Local Ads (الإعلانات المحلية)', '$116,528.11', '$20,846.59', '458.7%', '19.5%')
]

for i, (channel, revenue, spend, roi, share) in enumerate(channels_data, 1):
    doc.add_heading(f'{i}. {channel}', 3)
    channel_info = [
        f'الإيرادات: {revenue}',
        f'الإنفاق الإعلاني: {spend}',
        f'ROI: {roi}',
        f'الحصة من الإيرادات: {share}'
    ]
    for info in channel_info:
        doc.add_paragraph(info, style='List Bullet')

doc.add_page_break()

# Strategic Insights
doc.add_heading('الرؤى الاستراتيجية', 1)

doc.add_heading('نقاط القوة:', 2)
strengths = [
    'عائد استثمار مرتفع عبر جميع القنوات (>450%)',
    'توازن جيد بين فئات المنتجات',
    'تنوع في القنوات التسويقية',
    'برنامج إحالات فعال'
]
for strength in strengths:
    doc.add_paragraph(strength, style='List Bullet')

doc.add_heading('فرص التحسين:', 2)
opportunities = [
    'Social Media لديها أعلى إيرادات لكن ROI أقل - فرصة للتحسين',
    'متوسط قيمة التحويل للفساتين أقل - فرصة لزيادته',
    'لا توجد قنوات رقمية متقدمة (Instagram Influencers)',
    'عدم وجود عروض ترويجية سريعة (Flash Sales)'
]
for opp in opportunities:
    doc.add_paragraph(opp, style='List Bullet')

doc.add_heading('التهديدات المحتملة:', 2)
threats = [
    'الاعتماد الكبير على القنوات التقليدية',
    'عدم استغلال الإمكانيات الكاملة لـ Social Media',
    'المنافسة المتزايدة في التجارة الإلكترونية'
]
for threat in threats:
    doc.add_paragraph(threat, style='List Bullet')

doc.add_page_break()

print("Creating recommendations section...")

# Strategic Recommendations
doc.add_heading('التوصيات الاستراتيجية', 1)

# Recommendation 1
doc.add_heading('1. التوسع في Social Media (أولوية عالية)', 2)
doc.add_paragraph('الهدف: زيادة ROI من 461.1% إلى 500%+').bold = True

doc.add_paragraph('الإجراءات:')
actions1 = [
    'إطلاق حملات Instagram Influencers',
    'التركيز على Micro-Influencers (أفضل ROI)',
    'زيادة المحتوى التفاعلي (Stories, Reels)',
    'استخدام User-Generated Content'
]
for action in actions1:
    doc.add_paragraph(action, style='List Bullet')

info1 = doc.add_paragraph()
info1.add_run('الميزانية المقترحة: ').bold = True
info1.add_run('$4,000 شهرياً\n')
info1.add_run('العائد المتوقع: ').bold = True
info1.add_run('+$20,000 شهرياً\n')
info1.add_run('الجدول الزمني: ').bold = True
info1.add_run('3 أشهر')

# Recommendation 2
doc.add_heading('2. إطلاق Flash Promotions (أولوية عالية)', 2)
doc.add_paragraph('الهدف: زيادة التحويلات بنسبة 25-35%').bold = True

doc.add_paragraph('الإجراءات:')
actions2 = [
    'عروض سريعة أسبوعية (24-48 ساعة)',
    'خصومات 20-40% على فئات محددة',
    'توقيت استراتيجي (الخميس-السبت، 6-10 مساءً)',
    'دمج مع حملات Influencers'
]
for action in actions2:
    doc.add_paragraph(action, style='List Bullet')

info2 = doc.add_paragraph()
info2.add_run('الاستثمار المتوقع: ').bold = True
info2.add_run('$8,000 شهرياً\n')
info2.add_run('العائد المتوقع: ').bold = True
info2.add_run('+$30,000 شهرياً\n')
info2.add_run('الجدول الزمني: ').bold = True
info2.add_run('فوري')

# Recommendation 3
doc.add_heading('3. تحسين فئة Dresses (أولوية متوسطة)', 2)
doc.add_paragraph('الهدف: رفع متوسط قيمة التحويل من $94.75 إلى $105').bold = True

doc.add_paragraph('الإجراءات:')
actions3 = [
    'Bundle Deals (فستان + إكسسوار)',
    'Upselling عند الشراء',
    'تحسين عرض المنتجات',
    'إضافة خيارات Premium'
]
for action in actions3:
    doc.add_paragraph(action, style='List Bullet')

doc.add_page_break()

print("Creating financial projections section...")

# Financial Projections
doc.add_heading('التوقعات المالية (12 شهر قادم)', 1)

doc.add_heading('السيناريو الحالي (بدون تغيير):', 2)
table1 = doc.add_table(rows=5, cols=2)
table1.style = 'Light Grid Accent 1'

current_scenario = [
    ('المؤشر', 'القيمة السنوية'),
    ('الإيرادات المتوقعة', '$597,788'),
    ('الإنفاق الإعلاني', '$105,113'),
    ('صافي الربح', '$492,676'),
    ('ROI', '468.7%')
]

for i, (metric, value) in enumerate(current_scenario):
    row_cells = table1.rows[i].cells
    row_cells[0].text = metric
    row_cells[1].text = value

doc.add_paragraph()

doc.add_heading('السيناريو المحسّن (مع تطبيق التوصيات):', 2)
table2 = doc.add_table(rows=5, cols=3)
table2.style = 'Light Grid Accent 1'

improved_scenario = [
    ('المؤشر', 'القيمة السنوية', 'الزيادة'),
    ('الإيرادات المتوقعة', '$776,125', '+29.8%'),
    ('الإنفاق الإعلاني', '$141,113', '+34.3%'),
    ('صافي الربح', '$635,012', '+28.9%'),
    ('ROI', '450.0%', '-18.7 نقطة')
]

for i, (metric, value, change) in enumerate(improved_scenario):
    row_cells = table2.rows[i].cells
    row_cells[0].text = metric
    row_cells[1].text = value
    row_cells[2].text = change

doc.add_paragraph()
note = doc.add_paragraph('ملاحظة: انخفاض ROI طبيعي مع زيادة الاستثمار، لكن صافي الربح يزيد بشكل كبير.')
note.runs[0].italic = True
note.runs[0].font.size = Pt(10)

doc.add_page_break()

# Action Plan
doc.add_heading('خطة العمل (الـ 90 يوم القادمة)', 1)

doc.add_heading('الشهر الأول (أيام 1-30):', 2)
doc.add_paragraph('الأسبوع 1-2:').bold = True
month1_week1 = [
    'اختيار 3-4 Micro-Influencers',
    'تصميم أول حملة Flash Sale',
    'إعداد المحتوى التسويقي',
    'تدريب الفريق'
]
for item in month1_week1:
    doc.add_paragraph(item, style='List Bullet')

doc.add_paragraph('الأسبوع 3-4:').bold = True
month1_week2 = [
    'إطلاق أول حملة Influencer',
    'تنفيذ أول Flash Sale',
    'جمع البيانات والتحليل',
    'تعديل الاستراتيجية'
]
for item in month1_week2:
    doc.add_paragraph(item, style='List Bullet')

doc.add_paragraph('المؤشرات المستهدفة:').bold = True
targets1 = [
    '150+ تحويل إضافي',
    'ROI > 400%',
    'Engagement Rate > 3%'
]
for target in targets1:
    doc.add_paragraph(target, style='List Bullet')

doc.add_paragraph()

doc.add_heading('الشهر الثاني (أيام 31-60):', 2)
month2_actions = [
    'زيادة عدد Influencers إلى 6-8',
    'Flash Sales أسبوعية منتظمة',
    'إطلاق Bundle Deals للفساتين',
    'تحسين برنامج الإحالات'
]
for item in month2_actions:
    doc.add_paragraph(item, style='List Bullet')

doc.add_paragraph('المؤشرات المستهدفة:').bold = True
targets2 = [
    '300+ تحويل إضافي',
    'ROI > 420%',
    'متوسط قيمة الطلب > $100'
]
for target in targets2:
    doc.add_paragraph(target, style='List Bullet')

doc.add_page_break()

print("Creating KPIs section...")

# KPIs
doc.add_heading('مؤشرات الأداء الرئيسية (KPIs)', 1)

doc.add_heading('مؤشرات شهرية:', 2)
table_kpi = doc.add_table(rows=7, cols=4)
table_kpi.style = 'Light Grid Accent 1'

kpi_data = [
    ('المؤشر', 'الحالي', 'المستهدف', 'التحسين'),
    ('إجمالي الإيرادات', '$49,816', '$64,677', '+29.8%'),
    ('عدد التحويلات', '507', '660', '+30.2%'),
    ('متوسط قيمة الطلب', '$98.18', '$98.00', '-0.2%'),
    ('ROI', '468.7%', '450.0%', '-18.7 نقطة'),
    ('معدل التحويل', '-', '3.5%', 'جديد'),
    ('Engagement Rate', '-', '4-6%', 'جديد')
]

for i, (metric, current, target, improvement) in enumerate(kpi_data):
    row_cells = table_kpi.rows[i].cells
    row_cells[0].text = metric
    row_cells[1].text = current
    row_cells[2].text = target
    row_cells[3].text = improvement

doc.add_paragraph()

doc.add_heading('مؤشرات ربع سنوية:', 2)
quarterly = [
    'زيادة الإيرادات: +30%',
    'نمو قاعدة العملاء: +25%',
    'تحسين Customer Lifetime Value: +20%',
    'زيادة المتابعين على Social Media: +50%'
]
for item in quarterly:
    doc.add_paragraph(item, style='List Bullet')

doc.add_page_break()

# SWOT Analysis
doc.add_heading('تحليل SWOT', 1)

doc.add_heading('Strengths (نقاط القوة):', 2)
strengths_swot = [
    'ROI مرتفع جداً (468.7%)',
    'توازن ممتاز بين فئات المنتجات',
    'تنوع في القنوات التسويقية',
    'برنامج إحالات فعال',
    'قاعدة عملاء مخلصين'
]
for item in strengths_swot:
    doc.add_paragraph(item, style='List Bullet')

doc.add_heading('Weaknesses (نقاط الضعف):', 2)
weaknesses = [
    'اعتماد كبير على القنوات التقليدية',
    'عدم استغلال كامل لـ Social Media',
    'متوسط قيمة طلب الفساتين منخفض',
    'غياب استراتيجية Influencer Marketing'
]
for item in weaknesses:
    doc.add_paragraph(item, style='List Bullet')

doc.add_heading('Opportunities (الفرص):', 2)
opportunities_swot = [
    'نمو سوق التجارة الإلكترونية',
    'شعبية Instagram Shopping',
    'فعالية Micro-Influencers',
    'Flash Sales تخلق urgency',
    'إمكانية التوسع الجغرافي'
]
for item in opportunities_swot:
    doc.add_paragraph(item, style='List Bullet')

doc.add_heading('Threats (التهديدات):', 2)
threats_swot = [
    'منافسة متزايدة من المتاجر الإلكترونية',
    'تغير سلوك المستهلكين',
    'ارتفاع تكاليف الإعلانات الرقمية',
    'تشبع سوق Influencers'
]
for item in threats_swot:
    doc.add_paragraph(item, style='List Bullet')

doc.add_page_break()

print("Creating conclusion section...")

# Conclusion
doc.add_heading('الخلاصة والخطوات التالية', 1)

doc.add_heading('الخلاصة:', 2)
conclusion_text = doc.add_paragraph(
    'ThreadNest Boutique يتمتع بأداء مالي ممتاز مع ROI يبلغ 468.7%. '
    'ومع ذلك، هناك فرص كبيرة للنمو من خلال:'
)

conclusion_points = [
    'استغلال Instagram Influencers',
    'إطلاق Flash Promotions منتظمة',
    'تحسين استراتيجية Social Media',
    'تعزيز برنامج الإحالات'
]
for point in conclusion_points:
    doc.add_paragraph(point, style='List Number')

doc.add_paragraph(
    'التوقعات تشير إلى إمكانية زيادة الإيرادات بنسبة 29.8% خلال 12 شهر القادم '
    'مع استثمار إضافي محسوب.'
)

doc.add_paragraph()

doc.add_heading('الخطوات التالية الفورية:', 2)

doc.add_paragraph('هذا الأسبوع:').bold = True
week1_steps = [
    'مراجعة هذا التقرير مع الإدارة',
    'الموافقة على الميزانية',
    'تعيين Social Media Manager',
    'البدء في البحث عن Influencers'
]
for step in week1_steps:
    doc.add_paragraph(step, style='List Bullet')

doc.add_paragraph('الأسبوع القادم:').bold = True
week2_steps = [
    'التواصل مع 5-7 Influencers',
    'تصميم أول Flash Sale',
    'إعداد المحتوى التسويقي',
    'تدريب الفريق'
]
for step in week2_steps:
    doc.add_paragraph(step, style='List Bullet')

doc.add_paragraph('خلال شهر:').bold = True
month_steps = [
    'إطلاق أول حملة Influencer',
    'تنفيذ أول Flash Sale',
    'قياس النتائج وتحليلها',
    'تعديل الاستراتيجية حسب الحاجة'
]
for step in month_steps:
    doc.add_paragraph(step, style='List Bullet')

doc.add_page_break()

# Approvals
doc.add_heading('الموافقات المطلوبة', 1)

table_approvals = doc.add_table(rows=4, cols=4)
table_approvals.style = 'Light Grid Accent 1'

approvals_data = [
    ('الموافقة', 'المسؤول', 'التاريخ', 'التوقيع'),
    ('الموافقة على التقرير', 'المدير العام', '___/___/___', '_______'),
    ('الموافقة على الميزانية', 'المدير المالي', '___/___/___', '_______'),
    ('الموافقة على التنفيذ', 'مدير التسويق', '___/___/___', '_______')
]

for i, (approval, responsible, date, signature) in enumerate(approvals_data):
    row_cells = table_approvals.rows[i].cells
    row_cells[0].text = approval
    row_cells[1].text = responsible
    row_cells[2].text = date
    row_cells[3].text = signature

doc.add_paragraph()
doc.add_paragraph()

# Footer info
footer_info = doc.add_paragraph()
footer_info.alignment = WD_ALIGN_PARAGRAPH.CENTER
footer_run = footer_info.add_run(
    'تاريخ إعداد التقرير: ديسمبر 2025\n'
    'المراجعة القادمة: يناير 2026\n'
    'إعداد: قسم التحليل والتخطيط الاستراتيجي\n'
    'الحالة: جاهز للمراجعة والموافقة'
)
footer_run.font.size = Pt(10)
footer_run.font.color.rgb = RGBColor(102, 102, 102)

doc.add_paragraph()

confidential = doc.add_paragraph('هذا التقرير سري ومخصص للاستخدام الداخلي فقط')
confidential.alignment = WD_ALIGN_PARAGRAPH.CENTER
confidential.runs[0].italic = True
confidential.runs[0].font.size = Pt(9)
confidential.runs[0].font.color.rgb = RGBColor(255, 0, 0)

# Save document
doc.save('ThreadNest_Marketing_Report.docx')
print("\n✅ Word document created successfully: ThreadNest_Marketing_Report.docx")

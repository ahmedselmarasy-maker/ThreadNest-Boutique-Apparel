import openpyxl

# Load workbook
wb = openpyxl.load_workbook('01KA5KY5GHRF8TM6HKMMGS2AMJ.xlsx')
ws = wb.active

# Collect data
data = []
for row in list(ws.rows)[1:]:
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

# Calculate key metrics
total_revenue = sum(d['revenue'] for d in data)
total_ad_spend = sum(d['ad_spend'] for d in data)
total_conversions = sum(d['conversions'] for d in data)
roi = ((total_revenue - total_ad_spend) / total_ad_spend) * 100

# Category analysis
categories = {}
for d in data:
    cat = d['category']
    if cat not in categories:
        categories[cat] = {'revenue': 0, 'conversions': 0, 'count': 0}
    categories[cat]['revenue'] += d['revenue']
    categories[cat]['conversions'] += d['conversions']
    categories[cat]['count'] += 1

# Channel analysis
channels = {}
for d in data:
    ch = d['channel']
    if ch not in channels:
        channels[ch] = {'revenue': 0, 'ad_spend': 0, 'conversions': 0}
    channels[ch]['revenue'] += d['revenue']
    channels[ch]['ad_spend'] += d['ad_spend']
    channels[ch]['conversions'] += d['conversions']

print('=== CURRENT PERFORMANCE ===')
print(f'Total Revenue: ${total_revenue:,.2f}')
print(f'Total Ad Spend: ${total_ad_spend:,.2f}')
print(f'Total Conversions: {int(total_conversions)}')
print(f'ROI: {roi:.1f}%')
print(f'Avg Revenue per Conversion: ${total_revenue/total_conversions:.2f}')

print('\n=== TOP CATEGORIES ===')
for cat, metrics in sorted(categories.items(), key=lambda x: x[1]['revenue'], reverse=True):
    print(f'{cat}: ${metrics["revenue"]:,.2f} ({int(metrics["conversions"])} conversions)')

print('\n=== CHANNEL PERFORMANCE ===')
for ch, metrics in sorted(channels.items(), key=lambda x: x[1]['revenue'], reverse=True):
    ch_roi = ((metrics['revenue'] - metrics['ad_spend']) / metrics['ad_spend']) * 100
    print(f'{ch}: ${metrics["revenue"]:,.2f} revenue, ROI: {ch_roi:.1f}%')

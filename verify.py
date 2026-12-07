import json, math, os, urllib.request

cron_secret = os.environ.get('CRON_SECRET', '')
req = urllib.request.Request('https://frido-navigator.vercel.app/inv-data-7d.json')
req.add_header('x-cron-secret', cron_secret)
with urllib.request.urlopen(req, timeout=60) as r:
    data = json.load(r)

skus = data['skus']

def rtd_doi(rtd, avg):
    d = math.ceil(avg or 0)
    return math.floor((rtd or 0) / d) if d > 0 else None

LOCS = ['PNQ','GGN','BLR','MUM','KOL','HYD','CHN']

results = []
for s in skus:
    if s.get('isDead'): continue
    if s.get('websiteStatus') != 'Live': continue
    avg = s.get('avgSale', 0) or 0
    rtd = s.get('rtdInvt', 0) or 0
    total = s.get('totalInvt', 0) or 0
    doi_overall = s.get('doi', 0) or 0
    rdoi = rtd_doi(rtd, avg)
    if rdoi is None or rdoi <= 15 or avg == 0: continue
    results.append({
        'sku': s.get('sku'),
        'category': s.get('category'),
        'overall_rtd': round(rtd),
        'overall_avg': round(avg, 1),
        'overall_rtd_doi': rdoi,
        'overall_total': round(total),
        'overall_doi': doi_overall,
        'locations': [
            {'loc': l.get('location'), 'rtd': round(l.get('rtdInvt',0) or 0),
             'avg': round(l.get('avgSale',0) or 0, 1), 'doi': l.get('doi',0),
             'rtd_doi': rtd_doi(l.get('rtdInvt',0) or 0, l.get('avgSale',0) or 0)}
            for l in s.get('locations', []) if l.get('location') in LOCS
        ]
    })
    if len(results) >= 5:
        break

for r in results:
    print(f"\nSKU: {r['sku']}  |  {r['category']}")
    print(f"  Overall  -> RTD:{r['overall_rtd']}  AvgSale:{r['overall_avg']}  RTD_DOI:{r['overall_rtd_doi']}  Total:{r['overall_total']}  DOI:{r['overall_doi']}")
    for l in r['locations']:
        print(f"  {l['loc']:5} -> RTD:{l['rtd']}  AvgSale:{l['avg']}  DOI:{l['doi']}  RTD_DOI:{l['rtd_doi']}")

#!/usr/bin/env python3
"""Independent checks of the generated CSV evidence (standard library)."""
import csv,json,sys,math
from pathlib import Path
p=Path(sys.argv[1] if len(sys.argv)>1 else 'outputs')
def read(n):
 with (p/(n+'.csv')).open(encoding='utf-8-sig',newline='') as f:return list(csv.DictReader(f))
def total(rr,k):return sum(float(r[k]) for r in rr)
def eq(a,b):assert math.isclose(a,b,abs_tol=1e-6,rel_tol=1e-9),(a,b)
s=json.loads((p/'summary.json').read_text()); b=read('reconciliation'); f=read('forecast'); d=read('deal_forecast'); m=read('motion_plan')
for r in b:
 eq(float(r['board_bookings_cr']),sum(float(r[k]) for k in ['crm_rows_bookings_cr','unsupported_excluded_cr','line_item_adjustment_cr','finance_residual_cr']))
 eq(float(r['clean_open_cr']),sum(float(r[k]) for k in ['snapshot_open_cr','snapshot_to_rows_cr','unsupported_open_exclusion_cr','open_line_adjustment_cr']))
eq(total(b,'board_bookings_cr'),s['actual_cr']);eq(total(b,'clean_open_cr'),s['clean_pipeline_cr']);eq(total(f,'base_cr')+s['actual_cr'],s['base_cr'])
for pod in {r['pod'] for r in f}:
 ff=[r for r in f if r['pod']==pod]; dd=[r for r in d if r['pod']==pod]
 for i,r in enumerate(ff,1):eq(total(dd,f'm{i}_expected_inr')/1e7,float(r['open_expected_cr']))
 for r in ff: assert float(r['low_cr'])<=float(r['base_cr'])<=float(r['high_cr'])
sets=[]
for name in ['existing_client_targets','linkedin_targets','outbound_targets']:
 r=read(name); ids=[x['account_id'] for x in r];assert len(ids)==len(set(ids));sets.append(set(ids));assert [int(x['rank']) for x in r]==list(range(1,len(r)+1))
assert not any(sets[i]&sets[j] for i in range(3) for j in range(i));assert len(sets[0])>=50
out=read('top20_outreach');assert len(out)==20;assert all(r['account_id'] in sets[0] and r['call_script'] and r['linkedin_day_1'] and 'DRAFT' in r['status'] for r in out)
assert len(read('top50_crq_pilot'))==50;assert len(read('proposed_pilot_pairs'))==50
v=read('scoring_validation');assert len(v)==s['validation']['n'];eq(total(v,'subsequent_sku_win_180d'),s['validation']['wins'])
eq(total(m,'incremental_bookings_cr'),s['motion_increment_cr']);eq(total(read('capacity_inputs'),'capacity_bookings_cr'),s['capacity_cr'])
print('PASS: pod bridges, deal-to-forecast roll-up, scenario ordering, rankings, disjoint lists, 50 targets, 20 drafts, 50 proposed pairs, historical validation and capacity/motion totals.')

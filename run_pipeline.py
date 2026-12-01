#!/usr/bin/env python3
"""Offline, rerunnable assessment pipeline. No network, no customer contact."""
import argparse,csv,json,math,re,statistics as S,datetime as dt,collections as C
from pathlib import Path
from read_xlsx import read_book
BASE=dt.date(1899,12,30); CUT=dt.date(2026,10,31); START=dt.date(2026,4,1); END=dt.date(2027,3,31); CR=1e7
PODS=['Enterprise Pod','Mid-Market Pod','SMB Pod','International Pod','Partnerships Pod']
STAGES=['Lead','Meeting Fixed','Demo & Requirements','Questionnaire','Scoping (Sales Ops)','Procurement','Negotiation','Signed PO Received','Invoice Request','Invoice Sent']; EXIT={'Closed Won','Closed Lost','Cold'}
MONTHS=[dt.date(2026,11,1),dt.date(2026,12,1),dt.date(2027,1,1),dt.date(2027,2,1),dt.date(2027,3,1)]
def date(x):
 if isinstance(x,(int,float)): return BASE+dt.timedelta(days=int(x))
 if x:
  for f in ('%d/%m/%Y','%Y-%m-%d','%Y-%m-%d %H:%M:%S'):
   try:return dt.datetime.strptime(str(x),f).date()
   except ValueError:pass
 return None
def mon(x):return x.replace(day=1) if x else None
def lag(a,b):return (b.year-a.year)*12+b.month-a.month
def mean(x,default=0):return S.mean(x) if x else default
def med(x,default=0):return S.median(x) if x else default
def norm(x):return re.sub('[^a-z0-9]','',str(x or '').lower())
def num(x):return x if isinstance(x,(int,float)) else 0
def uniq(rows,key):
 out={}; conflicts=[]
 for r in rows:
  k=tuple(r.get(x) for x in key)
  if k in out and out[k]!=r:conflicts.append((k,out[k],r))
  out.setdefault(k,r)
 return list(out.values()),conflicts
def write(path,rows):
 if not rows:return
 with open(path,'w',newline='',encoding='utf-8-sig') as f:
  w=csv.DictWriter(f,fieldnames=list(rows[0]),extrasaction='ignore');w.writeheader();w.writerows(rows)
def source(x):
 n=norm(x)
 for name,variants in {'LinkedIn':['linkedin','sales navigator','linkedin ads','li','linkedin inbound','linkedin dm'],'Outbound Calling':['outbound calling','ob','cold call','outbound','tele-calling','cold calling','sdr call'],'Partner':['partner','broker','channel','partner referral'],'Referral':['referral','ref','word of mouth','customer referral'],'Existing Client':['existing client','upsell','crq','account mining','cross-sell'],'Event':['event','events','conference','expo']}.items():
  if n in map(norm,variants):return name
 return 'Unknown' if not n else 'Other'
def industry(x):
 n=norm(x)
 for v,aliases in {'BFSI':['bfsi','bankingfinancialservices','financialservices'],'IT/ITES':['itites','informationtechnology','it'],'Manufacturing':['manufacturing','mfg'],'Healthcare':['healthcare'],'Retail/E-commerce':['retailecommerce','retail','ecommerce']}.items():
  if n in aliases:return v
 return x or 'Unknown'
def country(x):
 n=norm(x)
 for c,a in {'India':['india','bharat','in','ind'],'USA':['usa','us','unitedstates'],'UAE':['uae','unitedarabemirates','dubai'],'UK':['uk','gb','england','unitedkingdom'],'Singapore':['singapore','sg','sgp']}.items():
  if n in a:return c
 return x or 'Unknown'
def main(input_path,output):
 out=Path(output);out.mkdir(parents=True,exist_ok=True)
 raw=read_book(input_path); b={k:[dict(zip(v[0],r+[None]*max(0,len(v[0])-len(r)))) for r in v[1:]] for k,v in raw.items() if k!='README'}
 fx={r['currency']:r['inr_per_unit'] for r in b['FX Rates']}; money=lambda r,k:num(r.get(k))*fx.get(r.get('currency'),0)
 reps={r['rep_id']:r for r in b['Reps']}; products={r['sku_code']:r for r in b['Products']}; acc={r['account_id']:r for r in b['Accounts']}; domains=C.defaultdict(list)
 for a in acc.values():domains[norm(a['domain']) or a['account_id']].append(a)
 canon={}; accounts={}
 for group in domains.values():
  a=min(group,key=lambda r:r['account_id']); a=dict(a);a['industry']=industry(a['industry']);a['country']=country(a['country']);a['segment']=a['segment'] or 'Unknown'; accounts[a['account_id']]=a
  for r in group:canon[r['account_id']]=a['account_id']
 lines=C.defaultdict(float); line_skus=C.defaultdict(set); line_rows,_=uniq(b['Line Items'],['line_item_id'])
 for r in line_rows:lines[r['deal_id']]+=money(r,'net_amount');line_skus[r['deal_id']].add(r['sku_code'])
 hist=C.defaultdict(list)
 for r in b['Stage History']:
  t=date(r['entered_date'])
  if t and t<=CUT:hist[r['deal_id']].append((t,r['stage'],r['history_id']))
 for h in hist.values():h.sort(key=lambda z:(z[0],z[2]))
 activity={}
 for r in b['Activities']:
  t=date(r['activity_date']);k=r['deal_id']
  if t and t<=CUT:activity[k]=max(activity.get(k,dt.date.min),t)
 deals=[]; audit=[]
 for r in b['Deals']:
  x=dict(r);k=x['deal_id'];h=hist[k]; x['canonical_account']=canon.get(x['account_id'],x['account_id']);x['source']=source(x['lead_source']); x['segment']=accounts.get(x['canonical_account'],{}).get('segment','Unknown'); x['created']=date(x['create_date']);x['closed']=date(x['close_date']);x['entered']=date(x['stage_entered_date']);x['raw_inr']=money(x,'amount');x['line_inr']=lines.get(k);x['value_inr']=lines.get(k,x['raw_inr']);x['last_activity']=activity.get(k); x['supported']=bool(h);x['owner_ok']=x['owner_rep_id'] in reps and reps[x['owner_rep_id']]['status']=='Active'; x['stage_clean']=x['stage'];x['reason']=''
  # Missing history rows are unsupported, not presumed fake; retain for review but exclude decision layer.
  if not h:x['reason']='No stage history'
  elif x['value_inr']<=0 or (k not in lines and num(x['amount'])<=100):x['reason']='Missing/placeholder value without lines'
  elif not x['created'] or x['created']>CUT:x['reason']='Invalid creation date'
  x['valid']=not x['reason'];x['open']=x['stage'] in STAGES;x['won']=x['stage']=='Closed Won';x['stale']=x['open'] and ((CUT-(x['last_activity'] or x['created'] or CUT)).days>60 or (CUT-(x['entered'] or CUT)).days>120); x['age']=(CUT-(x['entered'] or CUT)).days
  deals.append(x)
  audit.append({'deal_id':k,'canonical_account_id':x['canonical_account'],'pod':x['pod'],'stage':x['stage'],'source':x['source'],'created':x['created'],'close_date':x['closed'],'raw_inr':round(x['raw_inr'],2),'line_inr':x['line_inr'],'clean_inr':round(x['value_inr'],2),'included':x['valid'],'exclusion':x['reason'],'stale':x['stale'],'active_owner':x['owner_ok'],'last_activity':x['last_activity'],'stage_history_last':h[-1][1] if h else ''})
 write(out/'deal_audit.csv',audit)
 write(out/'canonical_accounts.csv',[{'raw_account_id':k,'canonical_account_id':v,'normalized_country':accounts[v]['country'],'normalized_industry':accounts[v]['industry'],'segment':accounts[v]['segment']} for k,v in canon.items()])
 good=[x for x in deals if x['valid']]; byid={x['deal_id']:x for x in deals}; gbyacc=C.defaultdict(list)
 for x in good:gbyacc[x['canonical_account']].append(x)
 fin=b['Finance Bookings']; actual={p:sum(r['bookings_inr'] for r in fin if r['fiscal_year']=='FY27' and r['pod']==p) for p in PODS}; target={p:sum(r['bookings_target_inr'] for r in b['Annual Plan'] if r['fiscal_year']=='FY27' and r['pod']==p) for p in PODS}
 invoices,ic=uniq(b['Invoices'],['invoice_id']); # conflicting IDs quarantined rather than choose arbitrary
 badinv={k[0] for k,_,_ in ic}; inv=[r for r in invoices if r['invoice_id'] not in badinv and date(r['invoice_date']) and date(r['invoice_date'])<=CUT and r['deal_id'] in byid]
 quota,qc=uniq(b['Targets'],['rep_id','month']); badq={k for k,_,_ in qc}; # conflicts: use lower non-null amount; missing quota inferred later
 qgroups=C.defaultdict(list)
 for r in b['Targets']:qgroups[(r['rep_id'],date(r['month']))].append(r)
 fullquota={p:med([num(r['quota_inr']) for r in quota if r['pod']==p and r['ramp_pct']==1 and num(r['quota_inr'])>0 and date(r['month'])>=START]) for p in PODS}
 def qval(group,p):
  vals=[r['quota_inr'] for r in group if isinstance(r['quota_inr'],(float,int))];return min(vals) if vals else fullquota[p]*min(r['ramp_pct'] for r in group)
 write(out/'invoice_audit.csv',[{'invoice_id':r['invoice_id'],'deal_id':r['deal_id'],'amount_inr':money(r,'amount_ex_tax'),'status':r['status'],'invoice_date':date(r['invoice_date']),'paid_date':date(r['paid_date']),'included':r in inv if r['invoice_id'] in badinv else r['deal_id'] in byid and bool(date(r['invoice_date'])) and date(r['invoice_date'])<=CUT,'conflicting_id':r['invoice_id'] in badinv} for r in invoices])
 write(out/'quota_audit.csv',[{'rep_id':rid,'month':m,'pod':g[0]['pod'],'source_rows':len(g),'chosen_quota_inr':qval(g,g[0]['pod']),'ramp_pct':min(r['ramp_pct'] for r in g),'rule':'minimum non-null' if any(isinstance(r['quota_inr'],(int,float)) for r in g) else 'pod median x ramp'} for (rid,m),g in qgroups.items()])
 metrics=[]; bridge=[]
 for p in PODS:
  rows=[x for x in deals if x['pod']==p]; rawwon=[x for x in rows if x['won'] and x['closed'] and START<=x['closed']<=CUT]; cw=[x for x in rawwon if x['valid']]; rawop=[x for x in rows if x['open']]; op=[x for x in rawop if x['valid']]; closed=[x for x in rows if x['valid'] and x['stage'] in EXIT and x['closed'] and START<=x['closed']<=CUT]; rc=[x for x in rows if x['stage'] in EXIT and x['closed'] and START<=x['closed']<=CUT]
  iv=[r for r in inv if byid[r['deal_id']]['pod']==p and START<=date(r['invoice_date'])<=CUT]; ir=[r for r in b['Invoices'] if r['deal_id'] in byid and byid[r['deal_id']]['pod']==p and date(r['invoice_date']) and START<=date(r['invoice_date'])<=CUT]; paid=lambda a:sum(money(r,'amount_ex_tax') for r in a if r['status']=='Paid' and date(r['paid_date']) and date(r['paid_date'])<=CUT)
  raw_book=sum(x['raw_inr'] for x in rawwon); ex=-sum(x['raw_inr'] for x in rawwon if not x['valid']); adj=sum(x['value_inr']-x['raw_inr'] for x in cw); corrected=raw_book+ex+adj
  snap=sum(r['open_value_inr'] for r in b['Pipeline Snapshots'] if r['pod']==p and date(r['snapshot_date'])==CUT)
  pipe_raw=sum(x['raw_inr'] for x in rawop);pipe_clean=sum(x['value_inr'] for x in op)
  metrics.append({'pod':p,'target_cr':target[p]/CR,'finance_actual_cr':actual[p]/CR,'crm_bookings_cr':raw_book/CR,'clean_deal_bookings_cr':corrected/CR,'snapshot_pipeline_cr':snap/CR,'crm_row_pipeline_cr':pipe_raw/CR,'clean_pipeline_cr':pipe_clean/CR,'open_deals':len(op),'stale_deals':sum(x['stale'] for x in op),'raw_win_rate':len(rawwon)/len(rc) if rc else 0,'clean_win_rate':len(cw)/len(closed) if closed else 0,'closed_n':len(closed),'wins_n':len(cw),'raw_cycle_days':med([(x['closed']-x['created']).days for x in rawwon if x['created'] and x['closed']>=x['created']]),'cycle_days':med([(x['closed']-x['created']).days for x in cw if x['closed']>=x['created']]),'raw_paid_cr':paid(ir)/CR,'paid_cr':paid(iv)/CR,'net_invoiced_cr':sum(money(r,'amount_ex_tax') for r in iv)/CR,'overdue_cr':sum(money(r,'amount_ex_tax') for r in iv if r['status'] in ('Open','Overdue') and date(r['due_date']) and date(r['due_date'])<CUT)/CR})
  bridge.append({'pod':p,'crm_rows_bookings_cr':raw_book/CR,'unsupported_excluded_cr':ex/CR,'line_item_adjustment_cr':adj/CR,'booking_missing_amount_recovery_cr':sum(x['value_inr']-x['raw_inr'] for x in cw if x['amount'] is None)/CR,'booking_nonmissing_line_adjustment_cr':sum(x['value_inr']-x['raw_inr'] for x in cw if x['amount'] is not None)/CR,'reconciled_deals_cr':corrected/CR,'finance_residual_cr':(actual[p]-corrected)/CR,'board_bookings_cr':actual[p]/CR,'snapshot_open_cr':snap/CR,'snapshot_to_rows_cr':(pipe_raw-snap)/CR,'unsupported_open_exclusion_cr':-sum(x['raw_inr'] for x in rawop if not x['valid'])/CR,'open_line_adjustment_cr':sum(x['value_inr']-x['raw_inr'] for x in op)/CR,'open_missing_amount_recovery_cr':sum(x['value_inr']-x['raw_inr'] for x in op if x['amount'] is None)/CR,'open_nonmissing_line_adjustment_cr':sum(x['value_inr']-x['raw_inr'] for x in op if x['amount'] is not None)/CR,'clean_open_cr':pipe_clean/CR})
 write(out/'pod_metrics.csv',metrics);write(out/'reconciliation.csv',bridge)
 # Diagnostics: close-event rates, count, median cycle, total won value by segment/source/pillar/SKU/stage behaviour.
 diagnostics=[]
 closed=[x for x in good if x['stage'] in EXIT and x['closed'] and START<=x['closed']<=CUT]
 for dim in ['pod','segment','source','pillar','primary_sku_code','close_date_push_count']:
  groups=C.defaultdict(list)
  for x in closed:groups[str(x[dim])].append(x)
  for k,rr in groups.items():
   w=[x for x in rr if x['won']];diagnostics.append({'dimension':dim,'group':k,'n':len(rr),'wins':len(w),'win_rate':len(w)/len(rr),'won_cr':sum(x['value_inr'] for x in w)/CR,'median_cycle':med([(x['closed']-x['created']).days for x in w if x['closed']>=x['created']]),'median_ticket_cr':med([x['value_inr']/CR for x in w])})
 write(out/'diagnostics.csv',diagnostics)
 stage_rows=[]
 for p in PODS:
  for stage in STAGES:
   rr=[x for x in good if x['pod']==p and x['stage']==stage]; stage_rows.append({'pod':p,'stage':stage,'n':len(rr),'value_cr':sum(x['value_inr'] for x in rr)/CR,'stale_n':sum(x['stale'] for x in rr),'stale_cr':sum(x['value_inr'] for x in rr if x['stale'])/CR,'missing_or_past_close_n':sum(not x['closed'] or x['closed']<=CUT for x in rr),'no_active_owner_n':sum(not x['owner_ok'] for x in rr)})
 write(out/'open_stage_diagnostics.csv',stage_rows)
 # Landmark cohort: three historical non-overlapping-ish snapshots, five-month observed outcomes; stage via history only, no future features.
 landmarks=[dt.date(2025,5,31),dt.date(2025,8,31),dt.date(2025,11,30),dt.date(2026,1,31),dt.date(2026,5,31)]
 stat=C.defaultdict(lambda:[0,[0]*5]); pool=C.defaultdict(lambda:[0,[0]*5]); valid_landmarks=[]
 for t in landmarks:
  if lag(t,CUT)<5:continue
  valid_landmarks.append(t)
  for x in good:
   if x['created']>t:continue
   h=[z for z in hist[x['deal_id']] if z[0]<=t]; stage=h[-1][1] if h else None
   if stage not in STAGES:continue
   # outcome based on subsequent stage-history won event (not edited expected close date)
   wins=[z[0] for z in hist[x['deal_id']] if z[0]>t and z[1]=='Closed Won']; l=lag(t,min(wins))-1 if wins else -1
   for g in [stat[(x['pod'],stage)],pool[stage]]:
    g[0]+=1
    if 0<=l<5:g[1][l]+=1
 rates=[]
 for p in PODS:
  for s in STAGES:
   n,w=stat[p,s];pn,pw=pool[s]; probs=[(v+30*(pv/pn if pn else 0))/(n+30) for v,pv in zip(w,pw)];rates.append({'pod':p,'stage':s,'n':n,'pooled_n':pn,**{f'm{i+1}':v for i,v in enumerate(probs)},'total_probability':sum(probs)})
 write(out/'stage_calibration.csv',rates); rm={(r['pod'],r['stage']):r for r in rates}
 # New-flow estimate: eligible mature creation cohorts Apr25-May26, win value per cohort and lag; recent inflow May-Oct26.
 mature=[x for x in good if x['created']<=dt.date(2026,5,31)]; flow=C.defaultdict(list); cohort=C.defaultdict(list)
 for x in mature:cohort[x['pod']].append(x)
 for x in good:
  if dt.date(2026,5,1)<=x['created']<=CUT:flow[x['pod']].append(x)
 forecast=[]; cap=[]; monthactual=[]; dealforecast=[]; flowcal=[]
 for p in PODS:
  historical=[x for x in cohort[p] if x['won'] and x['closed'] and x['closed']>=x['created']]; n=len(cohort[p]); monthly_new=len(flow[p])/6; winlag=[]
  for j in range(5):winlag.append(sum(x['value_inr'] for x in historical if lag(x['created'],x['closed'])==j)/n if n else 0)
  flowcal.append({'pod':p,'mature_n':n,'recent_monthly_new':monthly_new,**{f'win_value_per_created_lag_{i}_inr':v for i,v in enumerate(winlag)}})
  for x in good:
   if x['pod']!=p or not x['open']:continue
   pr=rm[p,x['stage']]; factor=(.55 if x['stale'] else 1)*(.8 if not x['owner_ok'] else 1)
   dealforecast.append({'deal_id':x['deal_id'],'pod':p,'stage':x['stage'],'value_inr':x['value_inr'],'stale':x['stale'],'active_owner':x['owner_ok'],'adjustment_factor':factor,**{f'm{i+1}_expected_inr':x['value_inr']*pr[f'm{i+1}']*factor for i in range(5)}})
  pastq=sum(qval(g,p) for (rid,m),g in qgroups.items() if m and START<=m<=CUT and g[0]['pod']==p);att=actual[p]/pastq if pastq else 0
  for r in fin:
   if r['pod']==p and r['fiscal_year']=='FY27':monthactual.append({'pod':p,'month':date(r['month']).isoformat(),'motion':r['motion'],'actual_cr':r['bookings_inr']/CR})
  for i,m in enumerate(MONTHS):
   op=[x for x in good if x['pod']==p and x['open']]; current=sum(x['value_inr']*rm[p,x['stage']][f'm{i+1}']*(.55 if x['stale'] else 1)*(.8 if not x['owner_ok'] else 1) for x in op)/CR
   new=monthly_new*sum(winlag[:i+1])/CR
   forecast.append({'pod':p,'month':m.isoformat(),'open_expected_cr':current,'new_flow_cr':new,'low_cr':.75*current+.65*new,'base_cr':current+new,'high_cr':1.15*current+1.25*new,'monthly_new_deals':monthly_new,'mature_cohort_n':n})
   qs=[g for (rid,mm),g in qgroups.items() if mm==m and g[0]['pod']==p and reps.get(rid,{}).get('status')=='Active' and date(reps[rid]['hire_date'])<=m]; existing=sum(qval(g,p) for g in qs)/CR
   hires=[r for r in b['Hiring Plan'] if r['pod']==p and date(r['planned_start_month']) and date(r['planned_start_month'])<=m and r['status']!='On hold']; hq=sum(fullquota[p]*min(1,max(0,lag(date(r['planned_start_month']),m))*.25)*({'Offer accepted':1,'Interviewing':.5,'Open, no pipeline':.2}[r['status']]) for r in hires)/CR
   quarter='Q3' if m.month in (11,12) else 'Q4'; plan=next(r for r in b['Annual Plan'] if r['fiscal_year']=='FY27' and r['pod']==p and r['quarter']==quarter)
   cap.append({'pod':p,'month':m.isoformat(),'active_ae_with_quota':len(qs),'planned_ae':plan['planned_ae_headcount'],'existing_quota_cr':existing,'expected_hire_quota_cr':hq,'full_rep_quota_cr':fullquota[p]/CR,'historical_attainment':att,'capacity_bookings_cr':(existing+hq)*att,'quarter_plan_monthly_cr':plan['bookings_target_inr']/3/CR})
 write(out/'deal_forecast.csv',dealforecast);write(out/'new_flow_calibration.csv',flowcal);write(out/'forecast.csv',forecast);write(out/'capacity_inputs.csv',cap);write(out/'monthly_actual.csv',monthactual)
 # Compare rep calls to finance by month (raw snapshots; missing reps not imputed).
 calls=[]
 for m in sorted({date(r['month']) for r in fin if r['fiscal_year']=='FY27'}):
  for p in PODS:
   rr=[r for r in b['Forecast Snapshots'] if date(r['snapshot_date'])==m and r['pod']==p]; ff=sum(r['bookings_inr'] for r in fin if date(r['month'])==m and r['pod']==p)
   calls.append({'pod':p,'month':m,'rep_call_rows':len(rr),'commit_cr':sum(num(r['commit_inr']) for r in rr)/CR,'best_case_cr':sum(num(r['best_case_inr']) for r in rr)/CR,'finance_cr':ff/CR})
 write(out/'rep_forecast_calls.csv',calls)
 # Time-held-out May 2026 open-pipeline calibration; retrospective because archived deal values are unavailable.
 test=dt.date(2026,5,31); train=[t for t in valid_landmarks if lag(t,test)>=5]; tr=C.defaultdict(lambda:[0,0]); tp=C.defaultdict(lambda:[0,0]); hold=[]
 for t in train+[test]:
  for x in good:
   if x['created']>t:continue
   h=[z for z in hist[x['deal_id']] if z[0]<=t]; stage=h[-1][1] if h else None
   if stage not in STAGES:continue
   win=int(any(z[1]=='Closed Won' and 1<=lag(t,z[0])<=5 for z in hist[x['deal_id']] if z[0]>t))
   if t==test:hold.append((x,stage,win))
   else:
    for a in (tr[x['pod'],stage],tp[stage]):a[0]+=1;a[1]+=win
 back=[]
 for p in PODS:
  rr=[(x,stg,win) for x,stg,win in hold if x['pod']==p]; ev=0
  for x,stg,win in rr:
   n,w=tr[p,stg];pn,pw=tp[stg];ev+=x['value_inr']*(w+30*(pw/pn if pn else 0))/(n+30)
  back.append({'pod':p,'holdout_snapshot':test,'n':len(rr),'predicted_open_win_cr':ev/CR,'observed_open_win_cr':sum(x['value_inr']*win for x,stg,win in rr)/CR})
 write(out/'forecast_backtest.csv',back)
 # CRQ targeting: latest response per canonical account, do not score missing as failed except VAPT date per dictionary.
 crq={}; allcrq=[]
 for r in b['CRQ Questionnaire']:
  t=date(r['submitted_date']); aid=canon.get(r['account_id']);
  if not aid or not t or t>CUT:continue
  rr=dict(r,aid=aid,submitted=t);allcrq.append(rr)
  if aid not in crq or (t,r['crq_id'])>(crq[aid]['submitted'],crq[aid]['crq_id']):crq[aid]=rr
 def signals(r,asof):
  v=date(r['last_vapt_date']);s=[]
  if r['cyber_insurance_in_place']=='No':s.append(('cyber_ins','No cyber insurance reported',25))
  if r['ir_retainer_in_place']=='No':s.append(('ir_retainer','No incident response retainer reported',20+15*(r['incident_in_last_24m']=='Yes')))
  if r['soc_monitoring'] in ('None','In-house, business hours'):s.append(('managed_soc','No 24x7 SOC monitoring reported',24))
  if not v or (asof-v).days>365:s.append(('vapt','VAPT absent or older than 12 months',23))
  if r['backup_restore_tested_12m']=='No':s.append(('managed_backup','No backup restore test in last 12 months',19))
  if r['ai_tools_in_production']=='Yes' and r['ai_governance_policy']=='No':s.append(('ai_governance','Production AI without governance policy',22))
  concern={'Ransomware and downtime':'ir_retainer','No one monitoring alerts at night':'managed_soc','AI tools being used without controls':'ai_governance','Regulatory inspection due':'vapt','Board wants a number for cyber risk':'cyber_ins'}
  return [(sku,reason,weight+10*(concern.get(r['top_concern'])==sku)) for sku,reason,weight in s]
 def score(r,asof,weight):return round(weight+0.35*(100-num(r['crq_risk_score']))+min(15,5*math.log1p(max(0,num(r['estimated_annual_loss_inr_cr']))))+max(0,10-(asof-r['submitted']).days/36.5)+5*(r['incident_in_last_24m']=='Yes'),2)
 # historical validation: first response <= Apr30, 180-day forward window fully observed; same SKU wins, no open-deal filtering to avoid hindsight.
 validation=[]; histq={}
 for r in allcrq:
  if r['submitted']<=CUT-dt.timedelta(days=180) and (r['aid'] not in histq or r['submitted']<histq[r['aid']]['submitted']):histq[r['aid']]=r
 for aid,r in histq.items():
  ss=signals(r,r['submitted']);
  if not ss:continue
  sku,reason,weight=max(ss,key=lambda x:x[2]); win=any(x['won'] and x['closed'] and r['submitted']<x['closed']<=r['submitted']+dt.timedelta(days=180) and x['created']>=r['submitted'] and (sku==x['primary_sku_code'] or sku in line_skus[x['deal_id']]) for x in gbyacc[aid]); validation.append({'account_id':aid,'as_of':r['submitted'],'sku':sku,'score':score(r,r['submitted'],weight),'subsequent_sku_win_180d':int(win),'any_subsequent_win_180d':int(any(x['won'] and x['closed'] and r['submitted']<x['closed']<=r['submitted']+dt.timedelta(days=180) and x['created']>=r['submitted'] for x in gbyacc[aid]))})
 validation.sort(key=lambda r:-r['score']);write(out/'scoring_validation.csv',validation)
 vs=[r['subsequent_sku_win_180d'] for r in validation]; top=vs[:max(1,len(vs)//5)]; val={'n':len(vs),'wins':sum(vs),'overall_rate':mean(vs),'top_quintile_n':len(top),'top_quintile_wins':sum(top),'top_rate':mean(top),'any_win_rate':mean([r['any_subsequent_win_180d'] for r in validation]),'top_any_win_rate':mean([r['any_subsequent_win_180d'] for r in validation[:max(1,len(vs)//5)]])}
 # Contacts: choose security/IT leadership, no email output, never contact.
 contacts=C.defaultdict(list)
 for r in b['Contacts']:
  a=canon.get(r['account_id']);
  if a:contacts[a].append(r)
 def persona(aid):
  cs=contacts[aid]; best=max(cs,key=lambda c:(('security' in str(c['job_title']).lower() or 'ciso' in str(c['job_title']).lower())*4+('cio' in str(c['job_title']).lower() or 'it' in str(c['department']).lower())*2+(c['seniority'] in ('C-Level','Director','VP'))),default=None);return best['job_title'] if best else 'CISO / IT Head'
 ticket={sku:med([x['value_inr']/CR for x in good if x['won'] and x['primary_sku_code']==sku],.05) for sku in products}
 targetrows=[]
 for aid,r in crq.items():
  a=accounts[aid]; existing=gbyacc[aid]; blocked={sku for x in existing if x['open'] or (x['won'] and x['closed'] and (CUT-x['closed']).days<365) for sku in (line_skus[x['deal_id']]|{x['primary_sku_code']})}; ss=[s for s in signals(r,CUT) if s[0] not in blocked and s[0] in products]
  if not ss:continue
  sku,reason,weight=max(ss,key=lambda x:x[2]); pod=max(C.Counter(x['pod'] for x in existing),key=C.Counter(x['pod'] for x in existing).get) if existing else ('International Pod' if a['country']!='India' else {'SMB':'SMB Pod','Mid-Market':'Mid-Market Pod','Enterprise':'Enterprise Pod'}.get(a['segment'],'Mid-Market Pod'))
  targetrows.append({'account_id':aid,'account_name':a['account_name'],'pod':pod,'segment':a['segment'],'industry':a['industry'],'persona':persona(aid),'crq_id':r['crq_id'],'crq_date':r['submitted'],'risk_score_higher_is_better':r['crq_risk_score'],'signal':reason,'sku':sku,'product':products[sku]['product_name'],'score':score(r,CUT,weight),'historical_median_ticket_cr':ticket[sku],'owner':'Existing client AE / '+pod})
 targetrows.sort(key=lambda x:(-x['score'],x['account_id']));
 for i,r in enumerate(targetrows,1):r['rank']=i
 write(out/'existing_client_targets.csv',targetrows)
 write(out/'top50_crq_pilot.csv',targetrows[:50])
 remaining=targetrows[50:]; pairs=[]
 for i,r in enumerate(targetrows[:50],1):
  if not remaining:break
  other=min(remaining,key=lambda v:(v['pod']!=r['pod'],v['segment']!=r['segment'],v['sku']!=r['sku'],abs((v['crq_date']-r['crq_date']).days),abs(v['score']-r['score']),v['account_id']))
  remaining.remove(other);pairs.append({'pair_id':i,'priority_account_id':r['account_id'],'comparison_account_id':other['account_id'],'same_pod':r['pod']==other['pod'],'same_segment':r['segment']==other['segment'],'same_sku':r['sku']==other['sku'],'score_difference':round(r['score']-other['score'],2),'status':'PROPOSED PAIR - randomize assignment at activation; no outreach'})
 write(out/'proposed_pilot_pairs.csv',pairs)
 outreach=[]
 for r in targetrows[:20]:
  co=r['account_name'];prod=r['product'];sig=r['signal']; role=r['persona']; q=f'Has this changed since your {r["crq_date"]} assessment?'; call=f'Hello, I am calling from Mitigata about your cyber resilience review. After verifying I am speaking with the authorized account owner, may I revisit this confidential CRQ finding: {sig}? {q} If still relevant, could we schedule a 20-minute review with your {role} to validate scope, timing and budget? No commitment required.'; lm=f'Hello, I work with Mitigata on cyber resilience. Would a short review of {prod} for {co} be useful? Happy to share a practical checklist for {r["industry"]} teams.'; follow=f'Following up on {prod}. We can compare current controls against your requirements and agree whether a deeper assessment makes sense. Would next week work?'
  outreach.append({'rank':r['rank'],'account_id':r['account_id'],'account_name':co,'persona':role,'internal_signal_do_not_send':sig,'sku':r['sku'],'call_script':call,'linkedin_day_1':lm,'linkedin_day_4':follow,'linkedin_day_9':'If this is not a priority right now, I will close the loop. Happy to reconnect when the timing is right.','status':'DRAFT / human approval required'})
 write(out/'top20_outreach.csv',outreach)
 # New logos: exclude CRQ clients, any prior wins, any open deals; assign distinct channels with historical segment/pillar signal, contact coverage.
 new=[]
 for aid,a in accounts.items():
  rr=gbyacc[aid]
  if aid in crq or any(x['won'] or x['open'] for x in rr):continue
  sku='vapt' if a['is_regulated']=='Yes' else 'managed_soc' if a['segment']=='Enterprise' else 'cyber_ins'
  s=25*(a['is_regulated']=='Yes')+{'Tier 1':25,'Tier 2':15,'Tier 3':5}.get(a['account_tier'],0)+10*bool(contacts[aid])+5*(a['segment']!='Unknown')
  new.append({'account_id':aid,'account_name':a['account_name'],'segment':a['segment'],'industry':a['industry'],'country':a['country'],'persona':persona(aid),'score':s,'signal':f'{a["account_tier"]}; regulated={a["is_regulated"]}; no active or won deal in supported data; confirm need','sku':sku,'product':products[sku]['product_name'],'historical_median_ticket_cr':ticket[sku]})
 new.sort(key=lambda r:(-r['score'],r['account_id'])); li=[];ob=[]
 for r in new:
  group=li if r['segment'] in ('Enterprise','Mid-Market') else ob
  r['rank']=len(group)+1;r['owner']='SDR + segment AE';group.append(r)
 write(out/'linkedin_targets.csv',li);write(out/'outbound_targets.csv',ob)
 # Incremental experiment funnel: distinct target pools; no booked/open accounts overlap; volume limited to first 50 or 100 each; phased monthly closes.
 motions=[]
 for name,rr,limit,contact,meeting,qual,win,months,owner in [('CRQ expansion',targetrows,200,.65,.45,.65,.35,[0,.05,.2,.35,.4],'Client AE + pod lead'),('LinkedIn',li,250,.35,.3,.6,.25,[0,0,.15,.35,.5],'SDR lead + AE'),('Outbound',ob,250,.4,.25,.6,.175,[0,0,.2,.35,.45],'SDR lead + AE')]:
  selected=rr[:limit]; n=len(selected); av=mean([r['historical_median_ticket_cr'] for r in selected]); gross=n*contact*meeting*qual; book=gross*win*av; pipeline=gross*av; 
  for m,share in zip(MONTHS,months):motions.append({'motion':name,'month':m.isoformat(),'target_accounts':n,'contact_rate':contact,'meeting_rate':meeting,'qualification_rate':qual,'win_rate':win,'ticket_cr':av,'pipeline_cr_total':pipeline,'pipeline_created_cr':pipeline*([.4,.35,.2,.05,0][MONTHS.index(m)]),'close_share':share,'incremental_bookings_cr':book*share,'owner':owner})
 write(out/'motion_plan.csv',motions)
 # Raw/clean aggregate metrics; median combined not average of pod medians.
 allwin=[x for x in closed if x['won']]; rawclosed=[x for x in deals if x['stage'] in EXIT and x['closed'] and START<=x['closed']<=CUT]; ra=[x for x in rawclosed if x['won']]
 summary={'snapshot':CUT.isoformat(),'target_cr':sum(target.values())/CR,'actual_cr':sum(actual.values())/CR,'raw_book_cr':sum(x['crm_bookings_cr'] for x in metrics),'clean_deal_book_cr':sum(x['clean_deal_bookings_cr'] for x in metrics),'raw_pipeline_cr':sum(x['crm_row_pipeline_cr'] for x in metrics),'snapshot_pipeline_cr':sum(x['snapshot_pipeline_cr'] for x in metrics),'clean_pipeline_cr':sum(x['clean_pipeline_cr'] for x in metrics),'raw_win_rate':len(ra)/len(rawclosed),'win_rate':len(allwin)/len(closed),'closed_n':len(closed),'wins':len(allwin),'raw_cycle':med([(x['closed']-x['created']).days for x in ra if x['created'] and x['closed']>=x['created']]),'cycle':med([(x['closed']-x['created']).days for x in allwin if x['closed']>=x['created']]),'paid_cr':sum(x['paid_cr'] for x in metrics),'raw_paid_cr':sum(x['raw_paid_cr'] for x in metrics),'overdue_cr':sum(x['overdue_cr'] for x in metrics),'accounts_raw':len(acc),'canonical_accounts':len(accounts),'deal_count':len(deals),'excluded_deals':len(deals)-len(good),'exclusion_counts':dict(C.Counter(x['reason'] for x in deals if not x['valid'])),'no_history':sum(not x['supported'] for x in deals),'missing_amount':sum(x['amount'] is None for x in deals),'line_value_mismatch':sum(x['line_inr'] is not None and abs(x['raw_inr']-x['line_inr'])>=1 for x in deals),'invoice_duplicate_rows':len(b['Invoices'])-len(invoices),'invoice_conflicting_ids':len(badinv),'quota_duplicate_rows':len(b['Targets'])-len(quota),'quota_conflicts':len(badq),'stale_open':sum(x['stale'] for x in good),'open_n':sum(x['open'] for x in good),'missing_owner':sum(not x['owner_rep_id'] for x in deals),'base_cr':sum(actual.values())/CR+sum(r['base_cr'] for r in forecast),'low_cr':sum(actual.values())/CR+sum(r['low_cr'] for r in forecast),'high_cr':sum(actual.values())/CR+sum(r['high_cr'] for r in forecast),'capacity_cr':sum(r['capacity_bookings_cr'] for r in cap),'motion_increment_cr':sum(r['incremental_bookings_cr'] for r in motions),'validation':val,'targets':{'crq':len(targetrows),'linkedin':len(li),'outbound':len(ob)},'landmarks':[x.isoformat() for x in valid_landmarks]}
 # QA: no silent overlap or broken bridges
 assert len(targetrows)>=50 and len(outreach)==20
 assert not(set(r['account_id'] for r in li)&set(r['account_id'] for r in ob))
 assert not(set(r['account_id'] for r in targetrows)&set(r['account_id'] for r in new))
 for r in bridge:
  assert abs(r['crm_rows_bookings_cr']+r['unsupported_excluded_cr']+r['line_item_adjustment_cr']+r['finance_residual_cr']-r['board_bookings_cr'])<1e-6
  assert abs(r['snapshot_open_cr']+r['snapshot_to_rows_cr']+r['unsupported_open_exclusion_cr']+r['open_line_adjustment_cr']-r['clean_open_cr'])<1e-6
 assert all(r['low_cr']<=r['base_cr']<=r['high_cr'] for r in forecast)
 (out/'summary.json').write_text(json.dumps(summary,indent=2));print(json.dumps(summary,indent=2))
if __name__=='__main__':
 p=argparse.ArgumentParser();p.add_argument('input');p.add_argument('--output',default='outputs');a=p.parse_args();main(a.input,a.output)

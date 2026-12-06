#!/usr/bin/env python3
"""Audit the synthetic uncontaminated validation package without LLM calls."""
import json, sys
from pathlib import Path
import openpyxl, yaml

REPO=Path(__file__).resolve().parent.parent
BATCH=REPO/'tmp/task-eval/synthetic-v1-check'
TASK_ROOT=REPO/'eval/tasks/public-opinion-crisis'
IMPACT='7709000000000001001'; APPROVAL='7709000000000001002'
TIDS=[IMPACT,APPROVAL,'7709000000000001003','7709000000000001004']

def rows(path,sheet):
 wb=openpyxl.load_workbook(path,read_only=True,data_only=True)
 out=[[c.value for c in r] for r in wb[sheet].iter_rows() if any(c.value is not None for c in r)]
 wb.close(); return out

def fail(errs,code,detail): errs.append({'code':code,'detail':detail})

def main():
 errs=[]; warnings=[]; result={'schema_version':1,'batch_id':'synthetic-v1-check','checks':{},'scenarios':{},'errors':errs,'warnings':warnings}
 # YAML and rubric shape.
 tasks={}
 for tid in TIDS:
  p=TASK_ROOT/f'{tid}.yaml'
  try: tasks[tid]=yaml.safe_load(p.read_text())
  except Exception as e: fail(errs,'yaml_parse',f'{tid}: {e}'); continue
  cr=tasks[tid]['rubric']['criteria']
  if len(cr)!=10: fail(errs,'rubric_count',f'{tid}: {len(cr)}')
  if sum(1 for x in cr if x['requirement']=='必需项')!=9: fail(errs,'required_count',tid)
  if cr[-1]['requirement']!='加分项': fail(errs,'bonus_position',tid)
 # Independent workbook checks for positive impact.
 p=REPO/'eval/synthetic/packs'/IMPACT/'assets/inputs/附件01_社媒声量与噪声标记.xlsx'
 data=rows(p,'声量明细'); hdr=data[0]; body=[dict(zip(hdr,r)) for r in data[1:]]
 valid=[r for r in body if r['noise_flag']=='valid']; neg=[r for r in valid if r['sentiment']=='negative']
 interactions=sum(int(r['likes'])+int(r['shares'])+int(r['comments']) for r in valid)
 gold=json.loads((REPO/'eval/synthetic/golden'/f'{IMPACT}.json').read_text())
 impact_calc={'valid_posts':len(valid),'negative_posts':len(neg),'negative_ratio':round(len(neg)/len(valid),4),'interactions':interactions}
 for k,v in impact_calc.items():
  if gold[k]!=v: fail(errs,'impact_calc_mismatch',f'{k}: gold={gold[k]} calc={v}')
 score=round(min(len(valid),30)*1.5+(len(neg)/len(valid))*30+60560/5000+10,2)
 if score!=gold['score']: fail(errs,'impact_score_mismatch',f'gold={gold["score"]} calc={score}')
 # Approval workbook checks.
 p=REPO/'eval/synthetic/packs'/APPROVAL/'assets/inputs/附件01_危机事件核验结论.xlsx'
 kv={r[0]:r[1] for r in rows(p,'事件核验') if len(r)>=2}
 gold2=json.loads((REPO/'eval/synthetic/golden'/f'{APPROVAL}.json').read_text())
 for k,kk in [('total_units','total_units'),('closed_units','closed_units'),('open_units','open_units')]:
  if int(kv[k])!=gold2[kk]: fail(errs,'approval_calc_mismatch',k)
 closure=round(int(kv['closed_units'])/int(kv['total_units']),4)
 if closure!=gold2['closure_ratio']: fail(errs,'approval_closure_mismatch',str(closure))
 batch_rows=rows(p,'批次明细'); bh=batch_rows[0]; bd=[dict(zip(bh,r)) for r in batch_rows[1:]]
 closed_sum=sum(int(r['units']) for r in bd if r['status']=='closed')
 open_sum=sum(int(r['units']) for r in bd if r['status']=='open')
 if closed_sum!=gold2['closed_units']: fail(errs,'approval_batch_closed_sum',str(closed_sum))
 if open_sum!=gold2['open_units']: fail(errs,'approval_batch_open_sum',str(open_sum))
 if len({r['batch'] for r in bd})!=len(bd): fail(errs,'approval_batch_duplicate',str(len(bd)))
 # Prepared package, leakage, and file boundaries.
 input_chars={}
 for tid in TIDS:
  mp=BATCH/tid/'manifest.json'
  if not mp.is_file(): fail(errs,'missing_manifest',tid); continue
  m=json.loads(mp.read_text()); input_chars[tid]={a:x['total_chars'] for a,x in m['arms'].items()}
  result['scenarios'][tid]={'attachment_serialized_chars':sum(x['serialized_chars'] for x in m['attachments']),'arm_total_chars':input_chars[tid]}
  criteria=tasks[tid]['rubric']['criteria']
  for arm,am in m['arms'].items():
   names=[x['file'] for x in am['files']]
   if any('GOLDEN' in x or 'RUBRIC' in x or 'CANDIDATE_TASK' in x for x in names): fail(errs,'forbidden_file_copied',f'{tid}/{arm}:{names}')
   text='\n'.join((BATCH/tid/arm/x['file']).read_text(errors='replace') for x in am['files'])
   hits=[]
   for c in criteria:
    ps=c['pass_standard']
    if len(ps)>=24 and ps in text: hits.append(c['id'])
   if hits: fail(errs,'rubric_pass_standard_leak',f'{tid}/{arm}:{hits}')
   if 'golden calculation proof' in text or 'eval/synthetic/golden' in text: fail(errs,'golden_text_leak',f'{tid}/{arm}')
 # Candidate mapping.
 overlay=yaml.safe_load((TASK_ROOT/'synthetic-candidate-skills-v1.yaml').read_text())['tasks']
 expected={IMPACT:'under_review_skill/opinion-impact-level-checklist',APPROVAL:'under_review_skill/crisis-statement-approval-checklist','7709000000000001003':'under_review_skill/opinion-impact-level-checklist','7709000000000001004':'under_review_skill/crisis-statement-approval-checklist'}
 if {k:v['skill_path'] for k,v in overlay.items()}!=expected: fail(errs,'candidate_overlay_mismatch',str(overlay))
 # Cost model. Input ratios use adjusted baseline arm-character counts.
 adj={
  'impact':{'cost':4.991816,'units':457632,'non':303182,'out':154450,'old':(21005+25193+25342)/3,'new':sum(input_chars.get(IMPACT,{}).values())/3},
  'approval':{'cost':2.492392,'units':211396,'non':126147,'out':85249,'old':(9408+13596+13808)/3,'new':sum(input_chars.get(APPROVAL,{}).values())/3},
  'hard_negative_each':{'cost':2.492392,'units':211396,'non':126147,'out':85249,'old':(9408+13596+13808)/3,'new':(sum(input_chars.get('7709000000000001003',{}).values())+sum(input_chars.get('7709000000000001004',{}).values()))/6},
 }
 costs={}
 for k,x in adj.items():
  ratio=x['new']/x['old']; factor=x['out']/x['units']+(x['non']/x['units'])*ratio
  est=x['cost']*factor
  costs[k]={'input_ratio':round(ratio,4),'estimated_cost':round(est,2),'cap_20pct':round(est*1.2,2)}
 full=sum(x['estimated_cost'] for x in costs.values())
 result['budget_reestimate']={'costs':costs,'full_subtotal':round(full,2),'full_cap_20pct':round(full*1.2,2),'positive_cap_20pct':round((costs['impact']['estimated_cost']+costs['approval']['estimated_cost'])*1.2,2),'hard_negative_cap_20pct':round(costs['hard_negative_each']['estimated_cost']*2*1.2,2),'method':'adjusted-run output tokens fixed; non-output token units scaled by arm input character ratio'}
 result['status']='pass' if not errs else 'fail'
 out=REPO/'eval/synthetic/consistency-audit.json'; out.write_text(json.dumps(result,ensure_ascii=False,indent=2)+'\n')
 print(json.dumps({'status':result['status'],'errors':len(errs),'audit':str(out)},ensure_ascii=False,indent=2))
 return 0 if not errs else 1
if __name__=='__main__': sys.exit(main())

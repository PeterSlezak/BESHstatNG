"""Graph-bound, append-only C9 original-case recorder route.
Requested, attempted, validated and complete are separate facts. Full29424 is true
only after all12 ordered authentic corpora produce every validated fresh row.
No old body substitution, original oracle rewrite, tolerance or normalization.
"""
import pathlib,json,csv,collections,time,sys,argparse,shutil,datetime,os
from component_driver_c9_v2 import need,checked,identity,hashfile,canonical,no_reparse,absolute,rel,check_graph,write,process,fresh_file,ROOT
COUNTS=collections.OrderedDict([('preedit-main',24732),('public-options-v1',2508),('public-primitives-v1',226),('model-inputs-v2',882),('math-edges-v1',618),('A',432),('B',12),('C',2),('D',4),('E',2),('F',2),('G',4)])
def validate_plan(path,plan_sha,trust_path,trust_sha):
 need(sys.flags.optimize==0,'Python -O forbidden')
 need(hashfile(no_reparse(path))==plan_sha,'Wrong independent surface plan SHA');need(hashfile(no_reparse(trust_path))==trust_sha,'Wrong independent surface trust SHA')
 plan=json.loads(pathlib.Path(path).read_bytes());trust=json.loads(pathlib.Path(trust_path).read_bytes())
 need(plan.get('schema')=='C9_SURFACE272_ORIGINAL29424_PLAN_V1'and trust.get('schema')=='C9_SURFACE272_INDEPENDENT_TRUST_V1','Wrong surface schema')
 need(plan['configuration']=='Debug'and plan['MayRunNative']is False,'Only safe Debug allowed')
 need(trust['plan_sha256']==plan_sha and plan['graph']==trust['graph'],'Independent plan/graph mismatch')
 checked(trust['driver']);need(hashfile(__file__)==trust['driver']['sha256'],'Wrong surface driver')
 checked(trust['process_driver']);need(hashfile(pathlib.Path(__file__).with_name('component_driver_c9_v2.py'))==trust['process_driver']['sha256'],'Wrong owned-process implementation')
 need([(r['corpus'],r['cases'])for r in plan['rows']]==list(COUNTS.items()),'Authentic complete12 ordered corpus/count contract required')
 need({r['corpus']:canonical(r)for r in plan['rows']}==trust['row_sha256'],'Changed independent recorder/input/oracle/identity contract')
 check_graph(plan['graph']);return plan,trust
def input_contract(row):
 p=checked(row['inputs']);original=checked(row['original_oracle']);checked(row['original_recorder']);checked(row['versioned_recorder']);checked(row['recorder_executable'])
 lines=p.read_text(encoding='utf-8-sig').splitlines();ids=[json.loads(line)['case_id']for line in lines]
 need(ids==row['ordered_case_ids']and len(ids)==len(set(ids))==row['cases'],'Original ordered input identities/multiplicity changed')
 with original.open(encoding='utf-8-sig',newline='')as f:old=list(csv.DictReader(f,delimiter='\t'))
 need([r['case_id']for r in old]==ids,'Original oracle identity/order mismatch')
 return p,old
def receipt_check(raw,proc,assembly_contract,corpus):
 need(raw.get('native_attempts')==0,'Native attempts are forbidden')
 for key in ['started_utc','completed_utc']:
  need(key in raw,'Missing fresh recorder time')
  ns=datetime.datetime.fromisoformat(raw[key].replace('Z','+00:00')).timestamp()*1e9
  need(proc['start_time_ns']-2e9<=ns<=proc['end_time_ns']+2e9,'Stale recorder embedded time')
 if corpus in ['preedit-main','public-options-v1','public-primitives-v1','model-inputs-v2','math-edges-v1']:
  need('assemblies'not in raw,'Unexpected assembly receipt schema for original primary recorder')
  need(raw.get('core_mvid')==assembly_contract['BESHStat.Core']['mvid']and raw.get('library_mvid')==assembly_contract['BESHStat.Core.Tests']['mvid'],'Recorded runtime MVID differs from independently pinned current graph')
 else:
  expected={'BESHStat.Core','BESHStat.Excel.Common','BESHStat.Core.Tests'} | ({'BESHStatNG'} if corpus in ['A','C']else set())
  entries=raw.get('assemblies');need(isinstance(entries,list)and len(entries)==len(expected),'Missing/empty/extra recorded assembly population')
  need(len({a['name']for a in entries})==len(entries)and {a['name']for a in entries}==expected,'Wrong/duplicate recorded assembly identities')
  for a in entries:
   need(a['name']in assembly_contract,'Unknown recorded assembly')
   expected_pin=assembly_contract[a['name']]
   need((a['bytes'],a['sha256'],a.get('mvid'))==(expected_pin['bytes'],expected_pin['sha256'],expected_pin['mvid']),'Recorded assembly differs from independent current graph')
def run_corpus(row,folder,plan,execute_actual):
 folder.mkdir();input_path,old=input_contract(row);r=dict(corpus=row['corpus'],requested_cases=row['cases'],attempted=False,observed_raw_rows=0,validated_complete_rows=0,complete=False,classification='STATIC_PIN_ORDER_VALIDATION',status='VALIDATED_NOT_EXECUTED',EXACT=None,STRICT_NONPASS=None)
 if not execute_actual:return r
 r['attempted']=True;r['classification']='FRESH_EXECUTION_ATTEMPT';owned=folder/'b';owned.mkdir()
 for x in row['runtime_files']:
  src=checked(x['source']);dst=owned/pathlib.Path(*rel(x['destination']).parts);dst.parent.mkdir(parents=True,exist_ok=True);need(not dst.exists(),'Duplicate runtime target');shutil.copyfile(src,dst);need(hashfile(dst)==x['source']['sha256'],'Runtime copy mismatch')
 origin=checked(row['recorder_executable']);exe=owned/origin.name;need(exe.is_file()and hashfile(exe)==row['recorder_executable']['sha256'],'Owned recorder differs from pinned origin')
 tsv=folder/'results.tsv';receipt=folder/'execution.json';need(not tsv.exists()and not receipt.exists(),'Fresh recorder evidence already exists')
 command=[str(exe),str(owned),str(input_path),str(tsv),str(receipt)]+(['current']if row['corpus']in list('ABCDEFG')else[])
 p=process(command,folder/'process',absolute(plan['cwd']),{'BESHSTAT_LATE38_CONFIGURATION':'Debug'},row.get('timeout_seconds',1200));r['process']=p
 if tsv.is_file():
  r['raw_tsv']=identity(tsv)
  try:
   with tsv.open(encoding='utf-8-sig',newline='')as f:now=list(csv.DictReader(f,delimiter='\t'))
   r['observed_raw_rows']=len(now)
  except Exception as ex:r['raw_parse_error']=repr(ex)
 try:
  fresh_file(tsv,folder,p);fresh_file(receipt,folder,p)
  need(not p['error']and not p['timeout'],'Recorder execution error/timeout')
  need(p['exit_code']==0,'Recorder nonzero exit retained; no complete claim')
  raw=json.loads(receipt.read_bytes());r['raw_process_receipt']=identity(receipt);receipt_check(raw,p,plan['runtime_assembly_contract'],row['corpus'])
  need(raw.get('rows',raw.get('cases'))==row['cases'],'Recorded case count mismatch')
  need([q['case_id']for q in now]==row['ordered_case_ids']and len(now)==row['cases'],'Missing/duplicate/out-of-order actual rows')
  changes=[]
  for index,(a,b)in enumerate(zip(old,now)):
   need(list(a)==list(b),'Original all-column typed schema changed')
   if a!=b:changes.append(dict(case_id=a['case_id'],row=index,changed_columns=[k for k in a if a[k]!=b[k]],original=a,current=b))
  same_bytes=checked(row['original_oracle']).read_bytes()==tsv.read_bytes()
  r.update(complete=True,classification='FRESH_COMPLETE_VALIDATED_ORIGINAL_CORPUS',status='COMPLETE',validated_complete_rows=len(now),EXACT=len(now)-len(changes),STRICT_NONPASS=len(changes),typed_all_column_differences=changes,whole_file_bytes_equal=same_bytes,original_accepted_whole_file_equality_verdict='EXACT'if same_bytes else'STRICT_NONPASS',comparison='Original frozen raw-file equality retained; per-row equality covers ALL original typed columns with no normalization/tolerance/approval projection.',recorder_frozen_source_commit_label='Inherited frozen recorder source_commit metadata, if present, is not the live C9 HEAD; exact current physical graph is separately pinned.')
 except Exception as ex:r.update(status='TIMEOUT'if p['timeout']else'ERROR_OR_INCOMPLETE',error=repr(ex))
 for x in row['runtime_files']:
  target=owned/pathlib.Path(*rel(x['destination']).parts)
  if hashfile(target)!=x['source']['sha256']:r.update(complete=False,status='ERROR_RUNTIME_MUTATION',validated_complete_rows=0,error='Owned runtime modified during recorder execution')
 return r
def execute(plan_path,new_output,plan_sha,trust_path,trust_sha,requested='all',execute_actual=False):
 plan,trust=validate_plan(plan_path,plan_sha,trust_path,trust_sha)
 names=list(COUNTS)if requested=='all'else requested
 need(names and len(names)==len(set(names))and all(n in COUNTS for n in names),'Unknown/duplicate/empty requested corpus')
 # Preserve original corpus order even when caller supplies an unordered subset.
 names=[n for n in COUNTS if n in names];selected=[r for r in plan['rows']if r['corpus']in names]
 need('..'not in pathlib.Path(new_output).parts,'Unsafe output traversal');out=no_reparse(new_output);parent=no_reparse(absolute(trust['output_parent']))
 need(out.parent.resolve()==parent.resolve()and not out.exists(),'Owned direct new output required');out.mkdir();rows=[]
 write(out/'OWNERSHIP.json',dict(plan=identity(plan_path),trust=identity(trust_path),driver_pid=os.getpid(),started_time_ns=time.time_ns(),requested_corpora=names,execute_requested=execute_actual))
 for i,row in enumerate(selected):
  folder=out/str(i);r=dict(corpus=row['corpus'],attempted=False,complete=False,status='NOT_RUN',validated_complete_rows=0,observed_raw_rows=0)
  try:check_graph(plan['graph']);r=run_corpus(row,folder,plan,execute_actual);r['graph_after']=check_graph(plan['graph'])
  except Exception as ex:
   folder.mkdir(exist_ok=True);r.update(complete=False,status='ERROR_GATE',validated_complete_rows=0,error=repr(ex))
  write(folder/'CORPUS_RECEIPT.json',r);rows.append(r)
 completed=[r['corpus']for r in rows if r['complete']];attempted=[r['corpus']for r in rows if r['attempted']];validated=sum(r['validated_complete_rows']for r in rows)
 full=bool(requested=='all'and execute_actual and names==list(COUNTS)and completed==list(COUNTS)and validated==29424)
 result=dict(schema='C9_FRESH272_ORIGINAL29424_REQUEST_ATTEMPT_COMPLETION_V2',plan=identity(plan_path),trust=identity(trust_path),requested_full29424=requested=='all'and execute_actual,requested_corpora=names,execute_requested=execute_actual,attempted_corpora=attempted,completed_corpora=completed,observed_raw_rows=sum(r['observed_raw_rows']for r in rows),validated_complete_rows=validated,full29424execution=full,all_requested_complete=bool(execute_actual and completed==names),rows=rows,EXACT=sum(r['EXACT']for r in rows if r['complete'])if execute_actual else None,STRICT_NONPASS=sum(r['STRICT_NONPASS']for r in rows if r['complete'])if execute_actual else None,original_268_guard='SEPARATE_UNCHANGED_ORIGINAL_FAIL; additive272isnot268PASS',original_inputs_oracles_budgets_comparator_unchanged=True,Release='NOT_RUN',MayRunNative=False,tracked_adoption=False)
 write(out/'SUMMARY.json',result);return result
if __name__=='__main__':
 import os
 p=argparse.ArgumentParser(description=__doc__);p.add_argument('plan');p.add_argument('new_output');p.add_argument('--plan-sha256',required=True);p.add_argument('--trust',required=True);p.add_argument('--trust-sha256',required=True);p.add_argument('--all',action='store_true');p.add_argument('--corpus',action='append');p.add_argument('--execute',action='store_true');q=p.parse_args();r=execute(q.plan,q.new_output,q.plan_sha256,q.trust,q.trust_sha256,'all'if q.all else q.corpus,q.execute);print(json.dumps(dict(full29424execution=r['full29424execution'],attempted=r['attempted_corpora'],completed=r['completed_corpora'],validated_rows=r['validated_complete_rows']),indent=2));sys.exit(0 if not q.execute or r['all_requested_complete']else 1)

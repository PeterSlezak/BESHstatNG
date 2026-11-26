"""Isolated C9 fresh-evidence runner; explicit checks remain active under python -O.

Caller supplies independent plan and trust SHA-256 values. Fresh managed/Python routes
construct canonical pinned commands and component-owned new output paths. An arbitrary
command cannot supply a test-result path. Reused results are separately classified.
No tracked adoption, native Office execution, Release, installation or Git mutation.
"""
import argparse,pathlib,subprocess,json,sys,os,time,hashlib,collections,secrets,shutil,stat,datetime,ctypes,threading
import xml.etree.ElementTree as ET
ROOT=pathlib.Path(__file__).resolve().parents[5]
NS={'t':'http://microsoft.com/schemas/VisualStudio/TeamTest/2010'}
def need(ok,message):
 if not ok:raise ValueError(message)
def hashfile(path):
 h=hashlib.sha256()
 with pathlib.Path(path).open('rb')as f:
  for b in iter(lambda:f.read(1048576),b''):h.update(b)
 return h.hexdigest()
def canonical(value):return hashlib.sha256(json.dumps(value,ensure_ascii=False,sort_keys=True,separators=(',',':')).encode('utf8')).hexdigest()
def no_reparse(path):
 p=pathlib.Path(path).absolute()
 for q in reversed([p,*p.parents]):
  if q.exists()or q.is_symlink():
   s=q.lstat();need(not stat.S_ISLNK(s.st_mode)and not getattr(s,'st_file_attributes',0)&getattr(stat,'FILE_ATTRIBUTE_REPARSE_POINT',0x400),'Symlink/reparse path rejected: '+str(q))
 return p
def absolute(path,root=ROOT):
 p=pathlib.Path(path);return p if p.is_absolute()else root/p
def identity(path):
 p=pathlib.Path(path);return dict(path=str(p),bytes=p.stat().st_size,sha256=hashfile(p))
def checked(pin):
 need(isinstance(pin,dict)and set(['path','bytes','sha256'])<=pin.keys(),'Physical pin required')
 p=no_reparse(absolute(pin['path']));need(p.is_file(),'Missing required physical pin: '+str(p))
 need((p.stat().st_size,hashfile(p))==(pin['bytes'],pin['sha256']),'Physical pin mismatch: '+str(p));return p
def write(path,value):
 with pathlib.Path(path).open('x',encoding='utf8',newline='\n')as f:json.dump(value,f,indent=2,ensure_ascii=False,allow_nan=False);f.write('\n')
def rel(name):
 need(isinstance(name,str)and name and '\\'not in name and ':'not in name,'Invalid relative path')
 p=pathlib.PurePosixPath(name);need(not p.is_absolute()and '..'not in p.parts and str(p)==name,'Unsafe relative path');return p
def check_graph(graph_pin):
 p=checked(graph_pin);g=json.loads(p.read_bytes());need(g.get('schema')=='C9_PHYSICAL_SOURCE_ASSEMBLY_INPUT_GRAPH_V1','Wrong graph schema')
 need(g.get('configuration')=='Debug'and g.get('MayRunNative')is False,'Wrong graph configuration')
 rows=g.get('physical_inputs');need(isinstance(rows,list)and rows,'Empty graph inputs')
 need(len({str(absolute(r['path'])).casefold()for r in rows})==len(rows),'Duplicate physical graph pin')
 for row in rows:checked(row)
 return dict(pin=identity(p),physical_inputs=len(rows),configuration='Debug',MayRunNative=False)
class OwnedJob:
 """Windows job object owns descendants; closing kills any remaining children."""
 def __init__(self):self.handle=None;self.assigned=False
 def attach(self,proc):
  if os.name!='nt':self.assigned=True;return
  class BASIC(ctypes.Structure):_fields_=[('PerProcessUserTimeLimit',ctypes.c_int64),('PerJobUserTimeLimit',ctypes.c_int64),('LimitFlags',ctypes.c_uint32),('MinimumWorkingSetSize',ctypes.c_size_t),('MaximumWorkingSetSize',ctypes.c_size_t),('ActiveProcessLimit',ctypes.c_uint32),('Affinity',ctypes.c_size_t),('PriorityClass',ctypes.c_uint32),('SchedulingClass',ctypes.c_uint32)]
  class IO(ctypes.Structure):_fields_=[(n,ctypes.c_uint64)for n in ['ReadOperationCount','WriteOperationCount','OtherOperationCount','ReadTransferCount','WriteTransferCount','OtherTransferCount']]
  class EXTENDED(ctypes.Structure):_fields_=[('BasicLimitInformation',BASIC),('IoInfo',IO),('ProcessMemoryLimit',ctypes.c_size_t),('JobMemoryLimit',ctypes.c_size_t),('PeakProcessMemoryUsed',ctypes.c_size_t),('PeakJobMemoryUsed',ctypes.c_size_t)]
  k=ctypes.WinDLL('kernel32',use_last_error=True);self.k=k;k.CreateJobObjectW.restype=ctypes.c_void_p;k.SetInformationJobObject.argtypes=[ctypes.c_void_p,ctypes.c_int,ctypes.c_void_p,ctypes.c_uint32];k.AssignProcessToJobObject.argtypes=[ctypes.c_void_p,ctypes.c_void_p];k.CloseHandle.argtypes=[ctypes.c_void_p];k.TerminateJobObject.argtypes=[ctypes.c_void_p,ctypes.c_uint32]
  self.handle=k.CreateJobObjectW(None,None);need(bool(self.handle),'CreateJobObject failed')
  info=EXTENDED();info.BasicLimitInformation.LimitFlags=0x2000
  need(bool(k.SetInformationJobObject(self.handle,9,ctypes.byref(info),ctypes.sizeof(info))),'SetInformationJobObject failed')
  need(bool(k.AssignProcessToJobObject(self.handle,int(proc._handle))),'AssignProcessToJobObject failed: '+str(ctypes.get_last_error()));self.assigned=True
 def terminate(self,proc):
  if self.handle and self.assigned:self.k.TerminateJobObject(self.handle,124)
  elif os.name!='nt':
   import signal
   try:os.killpg(proc.pid,signal.SIGKILL)
   except ProcessLookupError:pass
  elif proc.poll()is None:proc.kill()
 def close(self):
  if self.handle:self.k.CloseHandle(self.handle);self.handle=None
def process(command,folder,cwd,environment,timeout):
 need(timeout>0,'Positive timeout required');folder.mkdir();start_ns=time.time_ns();start=time.perf_counter();proc=None;job=OwnedJob();code=None;error=None;timed=False;stdout=b'';stderr=b''
 try:
  # Windows child is created suspended; it cannot run/spawn before assignment.
  thread_handle=None;duplicate_process=None
  if os.name=='nt':
   import _winapi
   need(threading.active_count()==1,'Suspended-launch handle scope requires a single-threaded driver process')
   original_create=_winapi.CreateProcess
   captured={}
   def capture_primary_thread(*args,**kwargs):
    hp,ht,pid,tid=original_create(*args,**kwargs)
    current=_winapi.GetCurrentProcess()
    captured['thread']=_winapi.DuplicateHandle(current,ht,current,0,False,_winapi.DUPLICATE_SAME_ACCESS)
    captured['process']=_winapi.DuplicateHandle(current,hp,current,0,False,_winapi.DUPLICATE_SAME_ACCESS)
    return hp,ht,pid,tid
   _winapi.CreateProcess=capture_primary_thread
   try:
    proc=subprocess.Popen(command,cwd=cwd,env={**os.environ,'PYTHONDONTWRITEBYTECODE':'1',**environment},stdout=subprocess.PIPE,stderr=subprocess.PIPE,creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0)|0x4)
   except Exception:
    if captured.get('process'):_winapi.TerminateProcess(captured['process'],124)
    raise
   finally:
    _winapi.CreateProcess=original_create
    thread_handle=captured.get('thread');duplicate_process=captured.get('process')
   try:
    need(thread_handle is not None,'Primary thread handle not captured')
    job.attach(proc)
    kernel=ctypes.WinDLL('kernel32',use_last_error=True);kernel.ResumeThread.argtypes=[ctypes.c_void_p];kernel.ResumeThread.restype=ctypes.c_uint32
    need(kernel.ResumeThread(thread_handle)!=0xffffffff,'ResumeThread failed')
   finally:
    if thread_handle is not None:_winapi.CloseHandle(thread_handle)
    if duplicate_process is not None:_winapi.CloseHandle(duplicate_process)
  else:
   proc=subprocess.Popen(command,cwd=cwd,env={**os.environ,'PYTHONDONTWRITEBYTECODE':'1',**environment},stdout=subprocess.PIPE,stderr=subprocess.PIPE,start_new_session=True)
   job.attach(proc)
  try:stdout,stderr=proc.communicate(timeout=timeout)
  except subprocess.TimeoutExpired:
   timed=True;job.terminate(proc);stdout,stderr=proc.communicate(timeout=15)
  code=proc.returncode
 except Exception as ex:
  error=repr(ex)
  if proc:
   job.terminate(proc)
   try:stdout,stderr=proc.communicate(timeout=15);code=proc.returncode
   except Exception:pass
 finally:job.close()
 end_ns=time.time_ns();(folder/'stdout.txt').write_bytes(stdout);(folder/'stderr.txt').write_bytes(stderr)
 row=dict(command=command,cwd=str(cwd),start_time_ns=start_ns,end_time_ns=end_ns,wall_seconds=time.perf_counter()-start,pid=None if proc is None else proc.pid,exit_code=code,error=error,timeout=timed,owned_descendant_job_assigned=job.assigned,windows_suspended_until_job_assignment=os.name=='nt',owned_job_closed=True,stdout=identity(folder/'stdout.txt'),stderr=identity(folder/'stderr.txt'))
 write(folder/'process.json',row);return row
def fresh_file(path,folder,proc):
 p=no_reparse(path);base=no_reparse(folder);need(p.resolve().is_relative_to(base.resolve()),'Evidence outside component-owned root')
 need(p.is_file(),'Fresh evidence file missing');s=p.stat();need(s.st_nlink==1,'Hardlinked evidence rejected')
 need(s.st_mtime_ns>=proc['start_time_ns']-2000000000 and s.st_mtime_ns<=proc['end_time_ns']+2000000000,'Evidence mtime outside owned process interval')
 return p
def parse_trx(path):
 root=ET.parse(path).getroot();definitions={};rows=[]
 for u in root.findall('.//t:UnitTest',NS):
  need(u.attrib['id']not in definitions,'Duplicate UnitTest definition');m=u.find('t:TestMethod',NS);need(m is not None,'Missing test method metadata')
  definitions[u.attrib['id']]=(m.attrib['className'].split(',')[0],m.attrib['name'],m.attrib.get('codeBase',''))
 for r in root.findall('.//t:UnitTestResult',NS):
  need(r.attrib['testId']in definitions,'Unknown test definition');cls,method,codebase=definitions[r.attrib['testId']]
  rows.append(dict(fqn=cls+'.'+method,test_name=r.attrib['testName'],execution_id=r.attrib['executionId'],test_id=r.attrib['testId'],outcome=r.attrib['outcome'],message=r.findtext('.//t:Message','',NS),code_base=codebase))
 c=root.find('.//t:Counters',NS);need(c is not None,'Missing TRX counters');counters={k:int(v)for k,v in c.attrib.items()};times=root.find('t:Times',NS)
 return dict(records=rows,counters=counters,run_id=root.attrib.get('id'),times={}if times is None else dict(times.attrib))
def validate_trx(data,expected,assembly,proc):
 rows=data['records'];need(rows,'Zero actual test executions');need(len({r['execution_id']for r in rows})==len(rows),'Duplicate test execution')
 want=collections.Counter((r['fqn'],r['test_name'])for r in expected);actual=collections.Counter((r['fqn'],r['test_name'])for r in rows)
 need(want and actual==want,'Wrong/missing/duplicate fully-qualified test identity or multiplicity')
 c=data['counters'];need(c.get('total')==c.get('executed')==len(rows),'Incomplete/mismatched TRX population')
 need(c.get('passed')==sum(r['outcome']=='Passed'for r in rows)and c.get('failed')==sum(r['outcome']=='Failed'for r in rows),'TRX outcome counter mismatch')
 need(all(r['outcome']in ['Passed','Failed']for r in rows),'Not-run/skipped/incomplete test outcome')
 need(all(c.get(k,0)==0 for k in ['notExecuted','notRunnable','timeout','aborted','error','inconclusive','pending','inProgress','disconnected','passedButRunAborted']),'Incomplete TRX counters')
 for r in rows:need(pathlib.Path(r['code_base']).resolve()==assembly.resolve(),'TRX test source is not owned exact assembly')
 need(data['run_id'],'Missing TRX run identity')
 for name in ['start','finish']:
  need(name in data['times'],'Missing TRX time');stamp=datetime.datetime.fromisoformat(data['times'][name].replace('Z','+00:00')).timestamp()*1e9
  need(proc['start_time_ns']-2000000000<=stamp<=proc['end_time_ns']+2000000000,'Stale TRX embedded run time')
 return dict(executed=len(rows),passed=c['passed'],failed=c['failed'],records=rows,counters=c)
def launch_managed(component,folder,cwd,nonce):
 tool=checked(component['tool']);need(component['runner']in ['vstest','dotnet-vstest'],'Unsupported managed runner')
 need(tool.name.lower()==('dotnet.exe'if component['runner']=='dotnet-vstest'else'vstest.console.exe'),'No-op/non-test executable cannot be a managed runner')
 need(component.get('expected_records'),'Independent expected test population required')
 need(component.get('expected_discovery_names'),'Independent discovery population required')
 need('command'not in component and 'evidence'not in component,'Fresh route cannot supply arbitrary command/evidence path')
 target=folder/'sandbox';target.mkdir()
 for f in component['sandbox_files']:
  src=checked(f['source']);dst=target/pathlib.Path(*rel(f['destination']).parts);dst.parent.mkdir(parents=True,exist_ok=True);need(not dst.exists(),'Duplicate sandbox destination');shutil.copyfile(src,dst);need(hashfile(dst)==f['source']['sha256'],'Sandbox copy mismatch')
 origin=checked(component['assembly']);assembly=target/pathlib.Path(*rel(component['assembly_destination']).parts);need(assembly.is_file()and hashfile(assembly)==component['assembly']['sha256'],'Wrong/missing sandbox assembly')
 settings=folder/'serial.runsettings';settings.write_text('<RunSettings><RunConfiguration><MaxCpuCount>1</MaxCpuCount></RunConfiguration><MSTest><Parallelize><Workers>1</Workers><Scope>ClassLevel</Scope></Parallelize></MSTest></RunSettings>',encoding='utf8')
 prefix=[str(tool)]+(['vstest']if component['runner']=='dotnet-vstest'else[])
 base=prefix+[str(assembly),'/Settings:'+str(settings)]
 if component.get('framework'):base+=['/Framework:'+component['framework']]
 if component.get('adapter_directory'):
  for p in component['adapter_files']:checked(p)
  base+=['/TestAdapterPath:'+str(no_reparse(absolute(component['adapter_directory'])))]
 env=component.get('env',{});spec=component['structured_discovery']
 helper=checked(spec['executable']);checked(spec['source']);console=checked(spec['console'])
 for sdk_pin in spec['sdk_files']:checked(sdk_pin)
 discovery_json=folder/'discovery.json';need(not discovery_json.exists(),'Pre-existing structured discovery evidence')
 discovery_command=[str(helper),str(no_reparse(absolute(spec['sdk_directory']))),str(console),str(assembly),str(settings),str(discovery_json),nonce,str(no_reparse(absolute(component['adapter_directory'])))if component.get('adapter_directory')else'']
 recipes=component.get('exact_dynamic_provider_expansions',[])
 if recipes:
  need(len(recipes)==2,'Only the exact two independently source-bound provider expansions are supported')
  for recipe in recipes:
   source=checked(recipe['source_pin']);need(recipe['literal_source_snippet']in source.read_text(encoding='utf8'),'Missing exact dynamic provider source declaration')
  recipe_path=folder/'exact-owned-provider-recipes.json';write(recipe_path,recipes);discovery_command.append(str(recipe_path))
 discovery=process(discovery_command,folder/'discovery-process',cwd,env,component['timeout_seconds'])
 need(not discovery['error']and not discovery['timeout']and discovery['exit_code']==0,'Discovery process failed')
 fresh_file(discovery_json,folder,discovery);discovered=json.loads(discovery_json.read_bytes())
 need(discovered.get('schema')=='C9_FRESH_STRUCTURED_MANAGED_DISCOVERY_V1'and discovered.get('run_nonce')==nonce and discovered.get('pid')==discovery['pid'],'Stale/fabricated structured discovery nonce/PID')
 need(discovered.get('completed')is True and discovered.get('aborted')is False and discovered.get('error')is None,'Incomplete/aborted structured discovery')
 need(discovered.get('console_sha256')==spec['console']['sha256'],'Wrong discovery console')
 for key in ['start_utc','end_utc']:
  stamp=datetime.datetime.fromisoformat(discovered[key].replace('Z','+00:00')).timestamp()*1e9
  need(discovery['start_time_ns']-2e9<=stamp<=discovery['end_time_ns']+2e9,'Stale structured discovery embedded time')
 cases=discovered['cases'];need(cases and discovered['total']==len(cases),'Zero/incomplete structured discovery population')
 expected_discovery=component.get('expected_discovery_records',component['expected_records'])
 correspondences=component.get('source_qualified_discovery_presentations',[])
 for correspondence in correspondences:
  source=checked(correspondence['source_pin'])
  need(correspondence['literal_source_snippet']in source.read_text(encoding='utf8'),'Discovery presentation source literal not found')
 def declared_case_key(case):
  name=case['display_name']
  matches=[c for c in correspondences if c['fqn']==case['fqn']and c['discovery_display_name']==name]
  need(len(matches)<=1,'Ambiguous source-qualified discovery presentation')
  return case['fqn'],matches[0]['expected_trx_name']if matches else name
 need(collections.Counter(declared_case_key(c)for c in cases)==collections.Counter((c['fqn'],c['test_name'])for c in expected_discovery),'Wrong/missing/duplicate structured discovered cases')
 for case in cases:need(pathlib.Path(case['source']).resolve()==assembly.resolve(),'Discovered source is not owned exact assembly')
 wanted=collections.Counter((c['fqn'],c['test_name'])for c in component['expected_records']);selected_ids=[]
 for case in cases:
  key=declared_case_key(case)
  if wanted[key]>0:selected_ids.append(case['id']);wanted[key]-=1
 need(not any(wanted.values()),'Requested execution population missing from discovery')
 names=[c['display_name']for c in cases]
 results=folder/'results';results.mkdir();trx=results/(component['name']+'.trx');need(not trx.exists(),'Pre-existing evidence')
 command=base+['/ResultsDirectory:'+str(results),'/Logger:trx;LogFileName='+trx.name]
 if component.get('test_filter'):command+=['/TestCaseFilter:'+component['test_filter']]
 p=process(command,folder/'execution-process',cwd,env,component['timeout_seconds']);data=None;validated=None;error=None
 try:
  fresh_file(trx,folder,p);data=parse_trx(trx);validated=validate_trx(data,component['expected_records'],assembly,p);need(collections.Counter(r['test_id']for r in data['records'])==collections.Counter(selected_ids),'Actual raw TestId population differs from independent structured discovery')
 except Exception as ex:error=repr(ex)
 # Even on nonzero exit, parse/preserve the actual complete or partial raw population.
 return dict(process=p,discovery=discovery,structured_discovery=identity(discovery_json),discovery_source_presentations=correspondences,discovered=names,raw_evidence=identity(trx)if trx.is_file()else None,observed=data,validated=validated,evidence_error=error,owned_assembly=identity(assembly),origin_assembly=identity(origin))
def python_json(path,folder,proc,nonce,phase):
 fresh_file(path,folder,proc);x=json.loads(path.read_bytes());need(x.get('schema')=='C9_FRESH_PYTHON_UNITTEST_WORKER_V1'and x.get('phase')==phase,'Wrong worker/phase')
 need(x.get('run_nonce')==nonce and x.get('pid')==proc['pid'],'Stale/fabricated Python worker nonce/PID')
 need(proc['start_time_ns']<=x.get('start_time_ns',0)<=x.get('end_time_ns',0)<=proc['end_time_ns'],'Stale Python execution times');return x
def launch_python(component,folder,cwd,nonce,worker_pin,graph_pin):
 tool=checked(component['tool']);need(tool.name.lower().startswith('python')and tool.suffix.lower()=='.exe','Exact Python executable required')
 worker=checked(worker_pin);need('command'not in component and 'evidence'not in component,'Fresh Python route cannot accept arbitrary command/evidence')
 config=folder/'owned-unittest-config.json';write(config,dict(unittest=component['unittest'],source_root=str(ROOT)));cache=folder/'new-no-bytecode-cache';need(not cache.exists(),'Fresh bytecode prefix already exists')
 env={**component.get('env',{}),'PYTHONPATH':'','PYTHONPYCACHEPREFIX':str(cache),'PYTHONDONTWRITEBYTECODE':'1'}
 d=folder/'discovery.json';p=process([str(tool),'-B',str(worker),'discover',str(config),str(d),nonce],folder/'discovery-process',cwd,env,component['timeout_seconds'])
 need(p['exit_code']==0 and not p['error']and not p['timeout'],'Python discovery failed');discoveryproc=p;discovery=python_json(d,folder,p,nonce,'discover')
 expected=component['expected_tests'];need(expected and collections.Counter(discovery['discovered'])==collections.Counter(expected),'Wrong discovered Python identity/multiplicity')
 graph=json.loads(checked(graph_pin).read_bytes());allowed={str(absolute(r['path']).resolve()).casefold():r for r in graph['physical_inputs']}
 expected_modules={str(checked(r).resolve()).casefold():r['sha256']for r in component['unittest']['module_sources']}
 def source_check(data):
  actual_modules={str(pathlib.Path(r['path']).resolve()).casefold():r['sha256']for r in data['test_module_sources']};need(actual_modules==expected_modules,'Python test module origin/source hash mismatch')
  need(data['pycache_prefix']==str(cache),'Unowned Python bytecode cache prefix')
  for r in data['loaded_project_modules']:
   key=str(pathlib.Path(r['path']).resolve()).casefold();need(key in allowed and allowed[key]['sha256']==r['sha256'],'Imported project module not in exact pinned graph: '+r['path'])
 source_check(discovery)
 out=folder/'actual.json';p=process([str(tool),'-B',str(worker),'execute',str(config),str(out),nonce],folder/'execution-process',cwd,env,component['timeout_seconds']);actual=None;error=None;valid=None
 try:
  actual=python_json(out,folder,p,nonce,'execute');source_check(actual);need(collections.Counter(actual['discovered'])==collections.Counter(expected),'Changed discovery during execution')
  need(collections.Counter(actual['actual_tests'])==collections.Counter(expected)and actual['executed']==len(expected)>0,'Wrong/missing/duplicate/zero Python executions')
  need(actual['skipped']==actual['expected_failures']==actual['unexpected_successes']==0,'Not-run/skipped/unexpected Python execution')
  valid=dict(executed=actual['executed'],failure_events=actual['failure_events'],error_events=actual['error_events'],events=actual['events'])
 except Exception as ex:error=repr(ex)
 return dict(process=p,discovery=discoveryproc,raw_evidence=identity(out)if out.is_file()else None,observed=actual,validated=valid,evidence_error=error)
def execute(manifest,new_output,expected_plan_sha,trust_path,expected_trust_sha):
 need(sys.flags.optimize==0,'Python -O is not an authorized execution mode')
 manifest=no_reparse(manifest);trust_path=no_reparse(trust_path)
 need(hashfile(manifest)==expected_plan_sha,'Wrong independently supplied manifest SHA')
 need(hashfile(trust_path)==expected_trust_sha,'Wrong independently supplied trust SHA')
 plan=json.loads(manifest.read_bytes());trust=json.loads(trust_path.read_bytes())
 need(plan.get('schema')=='C9_HARDENED_COMPONENT_PLAN_V1'and trust.get('schema')=='C9_INDEPENDENT_EXECUTION_TRUST_V1','Wrong plan/trust schema')
 need(trust['plan_sha256']==expected_plan_sha,'Trust/plan mismatch');need(plan['configuration']=='Debug'and plan['MayRunNative']is False,'Only safe Debug supported')
 need(plan['graph']==trust['graph'],'Independent graph mismatch');graph=check_graph(plan['graph']);checked(trust['driver']);need(hashfile(__file__)==trust['driver']['sha256'],'Wrong executing driver')
 components=plan['components'];need(components and len({c['name']for c in components})==len(components),'Empty/duplicate component plan')
 need({c['name']:canonical(c)for c in components}==trust['component_sha256'],'Changed independent command/identity/assembly/input component contract')
 need('..'not in pathlib.Path(new_output).parts,'Traversal in output path rejected');out=no_reparse(new_output);allowed=no_reparse(absolute(trust['output_parent']));need(out.parent.resolve()==allowed.resolve(),'Output must be direct new child of trusted physical parent');need(not out.exists(),'Fresh root already exists')
 out.mkdir();nonce=secrets.token_hex(32);write(out/'OWNERSHIP.json',dict(schema='C9_NEW_COMPONENT_ROOT_OWNERSHIP_V1',run_nonce=nonce,driver_pid=os.getpid(),plan=identity(manifest),trust=identity(trust_path),start_time_ns=time.time_ns()))
 results=[]
 for c in components:
  need(len(rel(c['name']).parts)==1,'Unsafe component name');folder=out/c['name'];folder.mkdir();row=dict(name=c['name'],route=c['route'],classification=c.get('classification','FRESH_EXECUTION'),attempted=False,verdict='NOT_RUN',actual_executions=0);start=time.perf_counter()
  try:
   check_graph(plan['graph'])
   if c['route']=='managed_trx':row['attempted']=True;row['execution']=launch_managed(c,folder,absolute(plan['cwd']),nonce)
   elif c['route']=='python_unittest':row['attempted']=True;row['execution']=launch_python(c,folder,absolute(plan['cwd']),nonce,trust['python_worker'],plan['graph'])
   elif c['route']=='command':
    need('expected_records'not in c and 'expected_tests'not in c and 'evidence'not in c,'Command route cannot claim test executions')
    for p in c['physical_inputs']:checked(p)
    tool=checked(c['tool']);need(c['command'][0]==str(tool),'Command tool differs from independent pin');row['attempted']=True;p=process(c['command'],folder/'execution-process',absolute(plan['cwd']),c.get('env',{}),c['timeout_seconds']);row['execution']=dict(process=p);row['verdict']='COMMAND_PASS'if p['exit_code']==0 and not p['error']and not p['timeout']else'COMMAND_FAIL_OR_ERROR'
   elif c['route']=='authenticated_reused':
    need(c.get('classification')=='AUTHENTICATED_REUSED','Reuse requires explicit classification');p=checked(c['evidence_pin']);row.update(verdict='AUTHENTICATED_REUSED_NOT_FRESH',reused_evidence=identity(p),actual_executions=0)
   else:raise ValueError('Unknown route; no arbitrary fresh result producer')
   if c['route']in ['managed_trx','python_unittest']:
    ex=row['execution'];proc=ex['process'];valid=ex['validated'];row['actual_executions']=0 if valid is None else valid['executed'];row['reported_raw_records']=len((ex.get('observed')or{}).get('records',[]))if c['route']=='managed_trx'else(ex.get('observed')or{}).get('executed',0)
    if proc['timeout']:row['verdict']='TIMEOUT'
    elif proc['error']:row['verdict']='ERROR_PROCESS'
    elif ex['evidence_error']:row['verdict']='ERROR_EVIDENCE_INCOMPLETE_OR_INVALID'
    elif valid is not None:
     failed=valid.get('failed',0)+valid.get('failure_events',0)+valid.get('error_events',0)
     row['verdict']='FAIL'if failed else 'PASS'if proc['exit_code']==0 else'ERROR_EXIT_RESULT_INCONSISTENCY'
    else:row['verdict']='ERROR_NO_VALIDATED_RESULT'
   row['graph_after']=check_graph(plan['graph'])
  except Exception as ex:row.update(verdict='ERROR_GATE_OR_LAUNCH',error=repr(ex))
  row['wall_seconds']=time.perf_counter()-start;write(folder/'receipt.json',row);results.append(row)
 result=dict(schema='C9_HARDENED_COMPONENT_EXECUTION_V3',plan=identity(manifest),trust=identity(trust_path),graph=graph,components=results,all_components_recorded=len(results)==len(components),fresh_test_executions=sum(r['actual_executions']for r in results),fresh_test_components=sum(r['route']in ['managed_trx','python_unittest']for r in results),all_fresh_test_populations_complete=bool([r for r in results if r['route']in ['managed_trx','python_unittest']])and all(r['verdict']in ['PASS','FAIL']for r in results if r['route']in ['managed_trx','python_unittest']),overall='PASS'if all(r['verdict']in ['PASS','COMMAND_PASS','AUTHENTICATED_REUSED_NOT_FRESH']for r in results)else'FAIL_ERROR_OR_INCOMPLETE_RETAINED',reused_can_satisfy_fresh=False,Release='NOT_RUN',MayRunNative=False,tracked_adoption=False)
 write(out/'COMPONENT_EXECUTION_INDEX.json',result);return result
if __name__=='__main__':
 a=argparse.ArgumentParser(description=__doc__);a.add_argument('manifest');a.add_argument('new_output');a.add_argument('--plan-sha256',required=True);a.add_argument('--trust',required=True);a.add_argument('--trust-sha256',required=True);q=a.parse_args();result=execute(q.manifest,q.new_output,q.plan_sha256,q.trust,q.trust_sha256);print(json.dumps(result,indent=2));sys.exit(0 if result['overall']=='PASS'else 1)

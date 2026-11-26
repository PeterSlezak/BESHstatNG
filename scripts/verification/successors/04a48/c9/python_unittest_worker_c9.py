"""Pinned fresh Python discovery/execution worker. No archived JSON input accepted."""
import pathlib,json,os,sys,time,datetime,unittest,traceback,hashlib
def need(ok,message):
 if not ok:raise ValueError(message)
def flatten(suite):
 for t in suite:
  if isinstance(t,unittest.TestSuite):yield from flatten(t)
  else:yield t
def source_identity(module):
 p=pathlib.Path(module.__file__).resolve()
 if p.suffix=='.pyc'and p.with_suffix('.py').is_file():p=p.with_suffix('.py')
 return dict(module=module.__name__,path=str(p),bytes=p.stat().st_size,sha256=hashlib.sha256(p.read_bytes()).hexdigest())
class Recorded(unittest.TextTestResult):
 def __init__(self,*a,**k):super().__init__(*a,**k);self.actual=[];self.events=[]
 def startTest(self,test):self.actual.append(test.id());super().startTest(test)
 def addSuccess(self,test):self.events.append(dict(id=test.id(),outcome='Passed'));super().addSuccess(test)
 def addFailure(self,test,err):self.events.append(dict(id=test.id(),outcome='Failed',message=self._exc_info_to_string(err,test)));super().addFailure(test,err)
 def addError(self,test,err):self.events.append(dict(id=test.id(),outcome='Error',message=self._exc_info_to_string(err,test)));super().addError(test,err)
 def addSkip(self,test,reason):self.events.append(dict(id=test.id(),outcome='Skipped',reason=reason));super().addSkip(test,reason)
 def addExpectedFailure(self,test,err):self.events.append(dict(id=test.id(),outcome='ExpectedFailure'));super().addExpectedFailure(test,err)
 def addUnexpectedSuccess(self,test):self.events.append(dict(id=test.id(),outcome='UnexpectedSuccess'));super().addUnexpectedSuccess(test)
 def addSubTest(self,test,subtest,err):
  self.events.append(dict(id=test.id(),subtest=str(subtest),outcome='Passed'if err is None else 'Failed'if issubclass(err[0],test.failureException)else'Error',message=''if err is None else self._exc_info_to_string(err,test)))
  super().addSubTest(test,subtest,err)
def main():
 need(sys.flags.optimize==0,'Optimized Python is not permitted')
 phase=sys.argv[1];config=json.loads(pathlib.Path(sys.argv[2]).read_bytes());out=pathlib.Path(sys.argv[3]);token=sys.argv[4]
 need(phase in ['discover','execute']and len(token)==64,'Invalid phase/nonce');need(not out.exists()and out.parent.is_dir(),'Owned new output required')
 start=time.time_ns();spec=config['unittest'];loader=unittest.TestLoader()
 suite=loader.discover(spec['start_dir'],pattern=spec.get('pattern','test_*.py'),top_level_dir=spec.get('top_level_dir'))if spec['mode']=='discover'else loader.loadTestsFromNames(spec['names'])
 tests=list(flatten(suite));discovered=[t.id()for t in tests];modules={t.__class__.__module__ for t in tests};test_sources=[source_identity(sys.modules[n])for n in sorted(modules)]
 result=dict(schema='C9_FRESH_PYTHON_UNITTEST_WORKER_V1',pid=os.getpid(),run_nonce=token,phase=phase,start_time_ns=start,discovered=discovered,test_module_sources=test_sources,pycache_prefix=sys.pycache_prefix)
 code=0
 if phase=='execute':
  r=unittest.TextTestRunner(verbosity=2,resultclass=Recorded).run(suite);result.update(actual_tests=r.actual,events=r.events,executed=r.testsRun,failure_events=len(r.failures),error_events=len(r.errors),skipped=len(r.skipped),expected_failures=len(r.expectedFailures),unexpected_successes=len(r.unexpectedSuccesses));code=0 if r.wasSuccessful() else 1
 result['end_time_ns']=time.time_ns()
 root=pathlib.Path(config['source_root']).resolve();result['loaded_project_modules']=[source_identity(m)for m in list(sys.modules.values())if getattr(m,'__file__',None)and pathlib.Path(m.__file__).resolve().is_relative_to(root)and pathlib.Path(m.__file__).is_file()]
 with out.open('x',encoding='utf8',newline='\n')as f:json.dump(result,f,indent=2,ensure_ascii=False);f.write('\n')
 return code
if __name__=='__main__':sys.exit(main())

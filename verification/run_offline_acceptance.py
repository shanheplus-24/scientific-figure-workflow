"""Run the installed skill's synthetic suites in isolated subprocesses; persist full logs and coverage counts.
Use a new output directory. Optional Office integration is tested separately from these offline suites.
"""
import os, sys, subprocess, json, re, time, hashlib
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import unittest

ROOT=Path(__file__).resolve().parents[1]/'skills'
S=ROOT/'vector-ppt-word-pdf/scripts'
N=ROOT/'nature-figure/scripts'

def main(out):
    out.mkdir(parents=True,exist_ok=False)
    tests={}
    for test in sorted((S.parent).rglob('test_*.py')):
        if '__pycache__' in test.parts:continue
        key=str(test.relative_to(S.parent).with_suffix('')).replace('\\','-').replace('/','-')
        tests[key]=[sys.executable,'-B','-m','unittest','discover','-v','-s',str(test.parent),'-p',test.name]
    tests.update({'figure-fallback':[sys.executable,'-B',str(N/'test_pdf_fallback.py'),'-v'],'figure-validator':[sys.executable,'-B',str(N/'validate_figure.py'),'--self-test'],'figure-layout':[sys.executable,'-B',str(N/'house_layout.py'),'--self-test'],'profile':[sys.executable,'-B',str(S/'profile_check.py')],'palette':[sys.executable,'-B',str(S/'recolour/palette.py'),'--selftest'],'font-installer-simulated':['powershell.exe','-NoProfile','-ExecutionPolicy','Bypass','-File',str(S/'install_fonts_hkcu.ps1'),'-SelfTest']})
    if not any('unittest' in c for c in tests.values()):
        raise SystemExit('Missing primary regression suites')
    for f in ROOT.glob('*/tests/test_*.py'):
        if f.parent.parent==S.parent: continue
        tests[f.stem]=[sys.executable,'-B','-m','unittest','discover','-v','-s',str(f.parent),'-p',f.name]
    def one(item):
        name,cmd=item;t=time.perf_counter();env={**os.environ,'PYTHONIOENCODING':'utf-8','PYTHONDONTWRITEBYTECODE':'1','OPENBLAS_NUM_THREADS':'1','OMP_NUM_THREADS':'1','MPLBACKEND':'Agg'};env.pop('SVG_TEST_POWERPOINT',None); env['VECTOR_TEST_NATURE']='1'; temp=out/(name+'-tmp');temp.mkdir();env['TEMP']=env['TMP']=str(temp.resolve());env['PYTHONPATH']=os.pathsep.join([str(S),str(S/'word'),str(S/'vectorize'),str(S/'layout'),str(S/'recolour'),env.get('PYTHONPATH','')]);
        try:
            p=subprocess.run(cmd,env=env,stdout=subprocess.PIPE,stderr=subprocess.STDOUT,encoding='utf-8',errors='replace',timeout=150);rc=p.returncode; text=p.stdout
        except subprocess.TimeoutExpired as err: rc=124;text='Timed out\n'+str(err.stdout)
        (out/(name+'.log')).write_text(text,encoding='utf-8');m=re.search(r'^Ran (\d+) tests?',text,re.M);s=re.search(r'skipped=(\d+)',text);unittest_job='unittest' in cmd or name=='figure-fallback';count=int(m[1]) if m else None
        return {'name':name,'rc':rc,'tests':count,'skipped':int(s[1]) if s else 0,'checked':rc==0 and (not unittest_job or bool(count)),'sec':round(time.perf_counter()-t,2)}
    with ThreadPoolExecutor(max_workers=min(os.cpu_count() or 1, len(tests), int(os.getenv("WORKFLOW_WORKERS", "6")))) as ex: results=list(ex.map(one,tests.items()))
    for row in results:print(row)
    (out/'summary.json').write_text(json.dumps(results,indent=2),encoding='utf-8'); return 0 if all(r['checked'] for r in results) else 1
if __name__=='__main__':sys.exit(main(Path(sys.argv[1]).resolve()))

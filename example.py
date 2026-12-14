"""Synthetic smoke test. Run in a scratch directory, never in the submission folder."""
import copy, json, subprocess, sys
from pathlib import Path
from pptx import Presentation

tool=Path(__file__).resolve().with_name('ledger.py')
Presentation().save('template.pptx')
Path('sample.txt').write_text('Fixture only. Table A. Error rate: A 15%, B 12%. No replicates.',encoding='utf8')
def evidence():
    return [{'file':'sample.txt','loc':'Table A','quote':'Error rate: A 15%, B 12%.','exact':['15%','12%']}]
plan=dict(case_id='synthetic-demo',base='template.pptx',count=2,seconds=45,pages=[
    dict(layout=1,role='comparison',claim='B has lower observed error',seconds=25,
         blocks=[dict(slot=0,text='B recorded fewer errors per trial'),
                 dict(slot=1,text='A recorded 15% and B recorded 12%.\nSource: Table A (synthetic)')],
         notes='Compare the observed rates before discussing generalization.',evidence=evidence()),
    dict(layout=5,role='limit',claim='Replication is unknown',seconds=20,
         blocks=[dict(slot=0,text='One comparison cannot establish reliability'),
                 dict(box=[1,2,8,2],rows=[['Table A','Error rate'],['A','15%'],['B','12%']],pt=20)],
         notes='The fixture contains no replicates. Repeat the comparison before making a recommendation.',
         evidence=evidence()+[dict(file='sample.txt',loc='Last sentence',quote='No replicates.')])])
def run(p,d):
    Path(d+'.json').write_text(json.dumps(p),encoding='utf8')
    subprocess.run([sys.executable,str(tool),'build',d+'.json',d]+sys.argv[1:],check=True)
    return json.loads(Path(d,'ledger.json').read_text(encoding='utf8'))
a=run(plan,'v1')
edit=copy.deepcopy(plan)
edit['base']='v1/deck.pptx'
for n,page in enumerate(edit['pages'],1):
    page['from']=n
    page['blocks']=[]
    del page['notes']
edit['pages'][0]['locked']=True
edit['pages'][1]['blocks']=[dict(slot=0,text='The test needs replication')]
edit['pages'][1]['reason']='Shorten title for oral delivery'
b=run(edit,'v2')
assert b['pages'][0]['before']==b['pages'][0]['after']
assert len(b['pages'][1]['changed_ids'])==1
bad=copy.deepcopy(plan)
bad['pages'][0]['blocks'][1]['text']='A recorded 5% and B recorded 12%.'
c=run(bad,'negative')
assert [1,'literal mismatch','15%'] in c['review']
assert not any('literal mismatch' in str(x) for x in a['review']+b['review'])
print('Edit isolation and negative control passed. Inspect review lists separately.')

from pathlib import Path
import tempfile,runpy
env=runpy.run_path('album.py')['action_api'].__globals__
with tempfile.TemporaryDirectory() as td:
 env['ROOT']=Path(td)
 c=env['app'].test_client()
 base='http://'+env['HOST']
 c.get('/',base_url=base)
 db=env['database']()
 with db:
  for i in range(171):
   db.execute("insert into media values(?,?,?,?,?,?,1,'')",(f'DCIM/Camera/{i}.jpg','',10,str(i),str(i),'2026-01-01'))
 db.close()
 for cap in range(30,121,15):
  ids=[]
  for p in range((171+cap-1)//cap):
   rows=c.get('/photos',base_url=base,query_string={'page':p,'perPage':cap,'sort':'arrival'}).json['items']
   ids.extend(r['id'] for r in rows)
  assert ids==list(range(1,172))
 print('PASS 7 page sizes')
 calls=[]
 env['guarded_import']=lambda db,only,timeout,list_timeout:calls.append((only,timeout,list_timeout))
 scopes=[]
 def start(job,importing,scope):
  assert importing
  scopes.append(scope)
  job(None)
 env['start']=start
 def post(act,payload):
  return c.post('/action/'+act,base_url=base,json=payload,headers={'Origin':base,'X-Album':'1'}).status_code
 assert post('import',{})==200
 assert post('camera',dict(idleSeconds=135,listSeconds=480))==200
 env['save_pending']({'Pictures':'pending'})
 assert post('rescan',dict(path='Pictures',idleSeconds=240,listSeconds=720))==200
 assert post('import',dict(idleSeconds=-100))==400
 assert post('camera',dict(listSeconds=60))==400
 assert scopes==['import','camera','rescan']
 assert calls==[(None,90,360),(['DCIM/Camera'],135,480),(['Pictures'],240,720)]
 print('PASS all import options, bounds')

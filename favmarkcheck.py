from pathlib import Path
import tempfile,runpy,threading,time
app=runpy.run_path('album.py')
env=app['start'].__globals__
with tempfile.TemporaryDirectory(dir='.') as temp:
 env['ROOT']=Path(temp)
 db=env['database']()
 with db:
  for i in range(6):
   name='DCIM/Camera/'+str(i)+'.jpg'
   db.execute("insert into media values(?,?,?,?,?,?,1,?)",(name,'',10,name,name,'2026-01-01','delete' if i<2 else ''))
 db.close()
 base='http://'+env['HOST']
 c=env['app'].test_client()
 def post(action,**args):
  return c.post('/action/'+action,json=args,base_url=base,headers={'Origin':base,'X-Album':'1'})
 def get(path):return c.get(path,base_url=base).json
 def mark(items,kind):return post('mark',scope='selected',items=items,mark=kind)
 get('/')
 items=sorted(get('/photos')['items'],key=lambda x:x['id'])
 begin,release=threading.Event(),threading.Event()

 assert post('favorite',scope='selected',items=items[2:3]).status_code==200
 def fake_copy(db):
  begin.set()
  assert release.wait(5)
  raise RuntimeError('fake phone timeout')
 env['start'](fake_copy,task='favorites')
 assert begin.wait(2)
 try:
  assert get('/state')['task']=='favorites'
  assert mark(items[2:3],'delete').json['marked']==3
  assert mark(items[2:3],'maybe').json['maybe']==1
  assert mark(items[2:3],'').status_code==200
  assert mark(items[2:4],'delete').json['marked']==4
  assert post('favorite',scope='selected',items=items[3:4]).status_code==200
  assert post('review',scope='filter',view='marked').status_code==409
  assert post('remove',target='both').status_code==409
 finally:release.set()
 for _ in range(100):
  if not get('/state')['busy']:break
  time.sleep(.02)
 assert post('review',scope='filter',view='marked').json['waiting']==2
 assert get('/photos?view=marked')['count']==4
 print('PASS favorite busy, mark/undo, queue, warning, failed sync')

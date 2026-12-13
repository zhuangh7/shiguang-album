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
 touched=[]
 def fake_delete(db,rows,target,report):
  begin.set()
  assert release.wait(5)
  for r in rows:
   touched.append(r['id'])
   with db:db.execute('delete from media where rowid=?',(r['id'],))
  return '已处理 2 项'
 env['cleanup']=fake_delete
 rev=post('review',scope='filter',view='marked').json
 assert rev['count']==2
 assert post('remove',token=rev['token'],target='both').status_code==200
 assert begin.wait(2)
 try:
  assert get('/state')['task']=='cleanup'
  assert mark(items[2:3],'delete').json['marked']==3
  assert mark(items[3:5],'maybe').json['maybe']==2
  assert mark(items[4:5],'').json['maybe']==1
  assert mark([items[1],items[5]],'delete').status_code==409
  assert mark(items[:1],'').status_code==409
  assert post('remove',token=rev['token'],target='both').status_code==409
  assert post('review',scope='filter',view='marked').status_code==409
  assert post('import').status_code==409
 finally:release.set()
 for _ in range(100):
  if not get('/state')['busy']: break
  time.sleep(.02)
 assert touched==[1,2] and not env['cleanup_ids']
 assert get('/photos?view=marked')['items'][0]['id']==3
 assert get('/photos?view=maybe')['items'][0]['id']==4
 assert post('review',scope='filter',view='marked').json['count']==1
 print('PASS: fixed deletion batch, single and bulk marks, undo, conflicting rows, next review')

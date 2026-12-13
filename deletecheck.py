from pathlib import Path
import runpy,tempfile
ns=runpy.run_path('album.py')
globals().update(ns)
with tempfile.TemporaryDirectory(dir='.') as td:
 td=Path(td).resolve()
 ROOT=td/'archive'
 ROOT.mkdir()
 env=database.__globals__
 env['ROOT']=ROOT
 camera=td/'phone/DCIM/Camera'
 camera.mkdir(parents=True)
 (td/'phone/Pictures').mkdir()
 for i in range(5):
  Image.new('RGB',(120,120),(20*i,0,0)).save(camera/f'{i}.jpg')
 src=win32com.client.Dispatch('Shell.Application').NameSpace(str(td/'phone'))
 env['connect']=lambda:src
 db=database()
 try:
  print(ingest(db,src,lambda _:None))
  c=app.test_client()
  def get(path): return c.get(path,base_url='http://'+HOST)
  def post(action,**data): return c.post('/action/'+action,base_url='http://'+HOST,json=data,headers={'Origin':'http://'+HOST,'X-Album':'1'})
  assert get('/').status_code==200
  items=get('/photos').json['items']
  for i in range(5):
   assert post('mark',scope='selected',items=[items[i]],mark='maybe' if i==4 else 'delete').json['ok']
  assert get('/photos?view=marked').json['count']==4
  assert get('/photos?view=maybe').json['count']==1
  assert post('review',scope='filter',view='marked',q='1.jpg').json['count']==1
  assert post('review',scope='filter',view='all').status_code==400
  assert post('remove',token='bad',target='both').status_code==409
  env['start']=lambda fn, **kwargs:fn(db)
  for i,target in enumerate(['phone','pc','both']):
   item=items[i]
   rev=post('review',scope='selected',items=[item]).json
   r=post('remove',token=rev['token'],target=target)
   assert r.status_code==200,r.data
   assert (td/'phone'/item['rel']).exists()==(target=='pc')
   assert bool(db.execute('select 1 from media where rel=?',(item['rel'],)).fetchone())==(target=='phone')
   print(target,'OK')
  print(ingest(db,src,lambda _:None))
  assert get('/photos').json['count']==3
  print('filters and reimport OK')
 finally:db.close()

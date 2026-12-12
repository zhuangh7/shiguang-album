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

  def queue_rows():
   assert post('favorite',scope='selected',items=items[:2]).json['count']==2
  queue_rows()
  print(sync_favorites(db,src,print))
  dest=td/'phone/Pictures/拾光收藏'
  assert len(list(dest.iterdir()))==2
  assert get('/photos?view=favorites').json['count']==2
  assert get('/photos?view=favorites').json['items'][0]['favorite']=='saved'
  queue_rows()
  print(sync_favorites(db,src,print))
  assert len(list(dest.iterdir()))==2
  print(ingest(db,src,lambda _:None))
  assert get('/photos').json['count']==5
 finally:db.close()

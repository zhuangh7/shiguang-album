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
 for i in ['IMG_20200101_100000','Z_20210506_110000','A_20210506_170000']:
  Image.new('RGB',(120,120),(20,0,0)).save(camera/f'{i}.jpg')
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

  for order in ['arrival','new']:
   names=[Path(r['rel']).name for r in get('/photos?sort='+order).json['items']]
   print(order,names)
   assert names==['A_20210506_170000.jpg','Z_20210506_110000.jpg','IMG_20200101_100000.jpg']
  Image.new('RGB',(120,120),'pink').save(camera/'IMG_20240101_170000.jpg')
  print(ingest(db,src,lambda _:None))
  assert '20240101' in get('/photos?sort=arrival').json['items'][-1]['rel']
  assert '20240101' in get('/photos?sort=new').json['items'][0]['rel']
 finally:db.close()

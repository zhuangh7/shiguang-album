from pathlib import Path
import runpy,tempfile
from PIL import Image
env=runpy.run_path('album.py')['listing'].__globals__
with tempfile.TemporaryDirectory(dir='.') as td:
 root=Path(td).resolve()
 env['ROOT']=root
 db=env['database']()
 (root/'原片').mkdir()
 Image.new('RGB',(200,100),'green').save(root/'原片/x.jpg')
 with db:
  for i in range(301):
   db.execute("insert into media values(?,?,?,?,?,?,1,'')",(f'DCIM/Camera/{i}.jpg','',10,str(i),'原片/x.jpg' if not i else str(i),'2026-01-01'))
 reader=env['open_reader']()
 env['catalog_reader']=reader
 c=env['app'].test_client()
 base='http://'+env['HOST']
 def get(url):return c.get(url,base_url=base)
 get('/')
 try:
  a=get('/photos?page=5').json
  assert a['page']==5 and a['count']==301
  assert get('/photos?page=1').json['count']==301 and len(env['catalog_pages'])==1
  print('epoch',a['version'])
  with db:db.execute("delete from media where rowid=301")
  b=get('/photos?page=5').json
  assert b['page']==4 and b['count']==300 and b['version']!=a['version']
  with db:db.execute("update media set mark='delete' where rowid=1")
  assert get('/photos?view=marked').json['count']==1
  assert get('/photos').json['stats'][3]==1
  im=get('/file/1/0?thumb')
  assert im.status_code==200 and env['thumb_bytes']>0 and get('/file/1/0?thumb').data==im.data
  assert get('/file/1/0').status_code==200
  assert get('/file/1/dead?thumb').status_code==404
  for i in range(12):get('/photos?q='+str(i))
  assert len(env['catalog_pages'])==8
  print('PASS live DB invalidation, clamp, LRU, thumbnails')
 finally:
  db.close()
  reader.close()

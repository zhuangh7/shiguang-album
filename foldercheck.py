from pathlib import Path
import tempfile,runpy
d=runpy.run_path('album.py')
with tempfile.TemporaryDirectory(dir='.') as root:
 env=d['database'].__globals__
 env['ROOT']=Path(root)
 db=d['database']()
 paths=['Pictures/WeiXin','tencent/MicroMsg/WeiXin','Pictures/WeiXinExtra','Pictures/WeiXin/sub','Pictures','DCIM/相册_100%']
 with db:
  for i,path in enumerate(paths):
   for j in range(63 if not i else 1):
    rel=path+'/IMG_'+str(j)+'.jpg'
    db.execute("insert into media values(?,?,?,?,?,?,1,'delete')",(rel,'',1024,rel,rel,'2025-02-03'))
 db.close()
 c=d['app'].test_client()
 base='http://'+d['HOST']
 def get(url,**args):return c.get(url,base_url=base,query_string=args).json
 def post(url,**args):return c.post('/action/'+url,base_url=base,json=args,headers={'Origin':base,'X-Album':'1'})
 get('/')
 assert len(get('/folders'))==6
 for path,tree,n in [(paths[0],'0',63),(paths[0],'1',64),(paths[4],'1',66),(paths[4],'0',1),(paths[-1],'0',1),(paths[1],'0',1)]:
  args=dict(folder=path,tree=tree,view='marked')
  a=get('/photos',**args)
  assert a['stats'][3]==a['count']==n,(path,a['stats'])
  assert post('review',scope='filter',**args).json['count']==n
  assert post('review',scope='filter',q='IMG_0.',**args).json['count']==(n-62 if n>60 else 1)
 assert len(get('/photos',folder=paths[0],page=1)['items'])==3
 x=get('/photos',folder=paths[1])['items'][0]
 assert post('review',scope='selected',folder=paths[0],items=[x]).status_code==409
 assert post('mark',scope='selected',folder=paths[1],items=[x],mark='maybe').json['maybe']==1
 assert get('/photos',folder=paths[0])['stats'][3]==63
 print('PASS folder, tree, selection, pagination, mark, filter review')

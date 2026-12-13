"""Check scoped media filtering without touching a device or the user's library."""
from pathlib import Path
import runpy
import tempfile

app = runpy.run_path(str(Path(__file__).with_name('album.py')))
with tempfile.TemporaryDirectory() as temp:
    env = app['database'].__globals__
    env['ROOT'] = Path(temp)
    db = env['database']()
    files = [f'DCIM/Camera/take{i}.JpG' for i in range(62)]
    files += ['DCIM/Camera/take.HEIC', 'DCIM/Camera/take.mp4', 'DCIM/Camera/take.WeBm',
              'DCIM/Camera/take.xmp', 'DCIM/Camera/take.aae', 'DCIM/Camera/sub/clip.MTS',
              'Pictures/Camera/take.MOV', 'Pictures/Camera/still.livp']
    with db:
        for name in files:
            db.execute("insert into media values(?,?,?,?,?,?,1,'delete')",
                       (name, '', 10, name, name, '2026-01-01'))
    db.close()
    c = app['app'].test_client()
    base = 'http://' + env['HOST']
    c.get('/', base_url=base)

    def photos(**args):
        return c.get('/photos', query_string=args, base_url=base).get_json()

    def review(**args):
        return c.post('/action/review', json=args, base_url=base,
                      headers={'Origin': base, 'X-Album': '1'})

    assert photos()['count'] == len(files)
    assert photos(kind='photo')['count'] == 64
    assert photos(kind='video')['count'] == photos(view='video')['count'] == 4
    scope = dict(folder='DCIM/Camera', view='marked', kind='photo', q='take')
    assert len(photos(**scope, page=1)['items']) == 3
    assert photos(**scope)['stats'][3] == 63
    assert review(scope='filter', **scope).json['count'] == 63
    scope['kind'] = 'video'
    assert review(scope='filter', **scope).json['count'] == 2
    assert photos(**scope, tree='1')['count'] == 2
    scope['q'] = ''
    assert photos(**scope, tree='1')['count'] == 3
    item = photos(**scope)['items'][0]
    assert review(scope='selected', items=[item], kind='photo').status_code == 409
    assert review(scope='filter', view='marked', kind='unknown').status_code == 400
    print('PASS media filters, sidecars, scoped pagination and deletion review')

"""Exercise the reader over its real pipe using a disposable Windows Shell folder."""
from pathlib import Path
import runpy
import subprocess
import sys
import tempfile
import time
from PIL import Image


def fixture(root):
    app = runpy.run_path('album.py')
    env = app['reader'].__globals__
    env['ROOT'] = root
    return env


def fake_reader(root):
    env = fixture(root)
    dispatch = env['win32com'].client.Dispatch
    env['connect'] = lambda: dispatch('Shell.Application').NameSpace(str(root / 'phone'))
    snapshot = env['snapshot']

    def slow_folder(src, base, report):
        if base == 'Pictures' and (root / 'stall').exists():
            time.sleep(20)
        if base == 'DCIM/Camera':
            report('读取目录 ' + base + ' · 等待手机返回列表')
            time.sleep(3.4)
        if base == 'Movies':
            for _ in range(6):
                env['pulse'](1000)
                time.sleep(.55)
        return snapshot(src, base, report)

    env['snapshot'] = slow_folder
    env['reader']()


def run(root):
    def spawn():
        return subprocess.Popen([sys.executable, '-X', 'utf8', __file__, str(root)],
                                stdin=subprocess.PIPE, stdout=subprocess.PIPE, encoding='utf8')

    env = fixture(root)
    env['spawn_reader'] = spawn
    with env['closing'](env['database']()) as db:
        def count():
            return db.execute('select count(*) from media').fetchone()[0]

        run_import = env['guarded_import']
        print(run_import(db, ['DCIM', 'Pictures', 'Movies', 'Download'], timeout=3, list_timeout=5))
        assert list(env['pending']()) == ['Pictures']
        reason=env['pending']()['Pictures']
        assert reason.endswith('打开目录 · 5 秒无进展') and reason[:4].isdigit()
        assert '其他目录待补扫' in run_import(db,['DCIM/Camera'],timeout=3,list_timeout=5)
        assert env['pending']()['Pictures']==reason
        assert count() == 3
        (root / 'stall').rename(root / 'clear')
        env = fixture(root)
        env['spawn_reader'] = spawn
        print(env['guarded_import'](db, list(env['pending']()), timeout=3))
        assert not env['pending']() and count() == 4
        print(run_import(db, ['DCIM'], timeout=3, list_timeout=5))
        assert count() == 4


if __name__ == '__main__':
    if len(sys.argv) == 2:
        fake_reader(Path(sys.argv[1]))
    else:
        with tempfile.TemporaryDirectory(dir='.') as temp:
            root = Path(temp).resolve()
            for name in ['DCIM/Camera', 'Pictures', 'Movies', 'Download']:
                path = root / 'phone' / name
                path.mkdir(parents=True)
                Image.new('RGB', (60, 60), 'pink').save(path / 'demo.jpg')
            (root / 'stall').touch()
            run(root)
            print('PASS timeout, heartbeat, restart, retry, incremental import')

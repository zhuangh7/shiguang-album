import os, sys, re, hashlib, sqlite3, tempfile, shutil, threading, time
from pathlib import Path
import pythoncom, win32api, win32com.client, win32event
from win32com.shell import shell
from PIL import Image, ImageOps
import webbrowser, secrets, logging, io, json
from flask import Flask, request, abort, jsonify, send_file, make_response

ROOT = None
CONFIG = Path(os.environ['LOCALAPPDATA']) / 'ShiguangAlbum' / 'device.json'
SOURCES = ['DCIM','Pictures','Movies','Download','Android/media','tencent/MicroMsg/WeiXin']
MEDIA = set('jpg jpeg png gif webp heif heic dng raw avif bmp tif tiff mp4 mov m4v mkv avi 3gp webm mpg mts livp xmp aae'.split())
MODEL = None
DEVICE = None

def configure():
    """Bind one phone and one archive volume on first launch."""
    global ROOT, MODEL, DEVICE
    if not CONFIG.exists():
        print('解锁手机，USB 选择传输文件，确保可在资源管理器中打开 DCIM/Camera。')
        name = input('输入此电脑中显示的完整手机名称：').strip()
        phones = [d for d in win32com.client.Dispatch('Shell.Application').NameSpace(17).Items()
                  if name and d.Name == name and not d.IsFileSystem]
        if len(phones) != 1 or phones[0].GetFolder.Items().Count != 1:
            sys.exit('请确认设备名唯一且只有一个内部存储。')
        if not folder(phones[0].GetFolder.Items().Item(0).GetFolder, 'DCIM/Camera'):
            sys.exit('找不到相机目录。请检查 USB 模式。')
        path = Path(input('输入新的本地相册目录（绝对路径，必须为空）：').strip().strip('"'))
        if not path.is_absolute() or len(path.drive)!=2:
            sys.exit('请使用本地盘符和完整路径。')
        path = path.resolve()
        if path.is_relative_to(Path(__file__).resolve().parent) or (path.exists() and any(path.iterdir())):
            sys.exit('请选择代码目录之外的空目录。')
        if input(f'绑定 {name} 到 {path}？输入 YES 确认：') != 'YES':
            sys.exit('已取消')
        path.mkdir(parents=True, exist_ok=True)
        config = dict(model=name, device=hashlib.sha256(phones[0].Path.encode()).hexdigest(),
                      root=str(path), volume=win32api.GetVolumeInformation(path.anchor)[1])
        CONFIG.parent.mkdir(parents=True, exist_ok=True)
        with CONFIG.open('x', encoding='utf8') as handle:
            json.dump(config, handle, ensure_ascii=False, indent=2)
    config = json.loads(CONFIG.read_text(encoding='utf8'))
    ROOT, MODEL, DEVICE = Path(config['root']), config['model'], config['device']
    if not ROOT.is_dir() or win32api.GetVolumeInformation(ROOT.anchor)[1] != config['volume']:
        sys.exit('找不到原相册或磁盘身份不匹配，请检查存储位置。')


def database():
    db = sqlite3.connect(ROOT/'目录.sqlite',timeout=30)
    db.row_factory = sqlite3.Row
    db.execute('pragma journal_mode=WAL')
    db.execute('pragma synchronous=NORMAL')
    db.execute('''create table if not exists media(
      rel text, stamp text, size integer, digest text, local text unique, day text,
      present integer default 1, mark text default '', primary key(rel,digest))''')
    db.execute('create index if not exists dates on media(day)')
    db.execute('create table if not exists capture_clock(local text primary key,clock text)')
    db.execute('''create table if not exists excluded(
        rel text, digest text, size integer, stamp text, primary key(rel,digest))''')
    db.execute('create table if not exists favorites(digest text primary key,status text not null)')
    db.execute('create index if not exists media_digest on media(digest)')
    return db

def connect():
    desktop = win32com.client.Dispatch('Shell.Application')
    devices = [p for p in desktop.NameSpace(17).Items() if p.Name == MODEL]
    if len(devices)!=1 or devices[0].GetFolder.Items().Count != 1:
        raise RuntimeError('请只连接已绑定的手机，解锁并选择传输文件')
    if hashlib.sha256(devices[0].Path.encode()).hexdigest()!=DEVICE:
        raise RuntimeError('USB 设备身份发生变化，已停止')
    return devices[0].GetFolder.Items().Item(0).GetFolder

def folder(root,path):
    for part in Path(path).parts:
        item = root.ParseName(part)
        if not item or not item.IsFolder:
            return None
        root = item.GetFolder
    return root

def shell_item(item):
    return shell.SHCreateItemFromIDList(shell.SHGetIDListFromObject(item._oleobj_),shell.IID_IShellItem)

pulse=lambda n=0:None

def transfer(item,out=None):
    stream = shell_item(item).BindToHandler(None,shell.BHID_Stream,pythoncom.IID_IStream)
    digest = hashlib.sha256()
    total = 0
    while True:
        block = stream.Read(1024*1024)
        if not block: break
        digest.update(block)
        total += len(block)
        pulse(len(block))
        if out: out.write(block)
    return total,digest.hexdigest()

def sha(path):
    h = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda:f.read(2**20),b''):
            h.update(chunk)
            pulse()
    return h.hexdigest()

def inferred_day(name,stamp):
    # Numeric IDs in chat filenames may contain unrelated date-like substrings.
    match=re.search(r'(?<!\d)(20\d{2})[-_]?([01]\d)[-_]?([0-3]\d)(?=\D|\d{6}(?:\D|$)|$)',name)
    candidates=['-'.join(match.groups()) if match else '',stamp[:10]]
    for date in candidates:
        try:
            if date.startswith('20') and date<=time.strftime('%Y-%m-%d') and time.strptime(date,'%Y-%m-%d'):
                return date
        except ValueError:
            continue
    return '待定'

def import_order(entry):
    rel,item=entry
    name=Path(rel).name
    try:
        stamp=str(item.ExtendedProperty('System.DateModified') or '')
        taken=str(item.ExtendedProperty('System.Photo.DateTaken') or '')
    except Exception:
        stamp=taken=''
    day=inferred_day('',taken)
    if day=='待定':
        day=inferred_day(name,stamp)
    named_time=re.search(r'(?<!\d)20\d{6}[_ -]?([0-2]\d[0-5]\d[0-5]\d)',name)
    clock=taken[11:19].replace(':','') if taken.startswith(day) else ''
    if not clock:
        clock=named_time.group(1) if named_time else stamp[11:19].replace(':','')
    return (day!='待定',day,clock,rel)

def photo_day(path,name,stamp):
    try:
        with Image.open(path) as im:
            value = im.getexif().get_ifd(34665).get(36867,'')
            if value: return time.strftime('%Y-%m-%d',time.strptime(value[:10],'%Y:%m:%d'))
    except Exception: pass
    return inferred_day(name,stamp)

def store(db,item,rel,clock=None):
    name = Path(rel).name
    size = int(item.ExtendedProperty('System.Size') or 0)
    stamp = str(item.ExtendedProperty('System.DateModified') or '')
    if not size: raise ValueError('长度未知或为空')
    if stamp.startswith('20') and db.execute(
        'select 1 from excluded where rel=? and size=? and stamp=?',(rel,size,stamp)).fetchone():
        return 0
    old = db.execute('select * from media where rel=? and present=1',(rel,)).fetchone()
    if old and stamp.startswith('20') and old['stamp']==stamp and old['size']==size:
        path = ROOT/old['local']
        if path.is_file() and path.stat().st_size==size: return 0
    with tempfile.NamedTemporaryFile(dir=ROOT,prefix=f'sg-import-{os.getpid()}-',suffix='.part',delete=False) as output:
        temp = Path(output.name)
        try:
            count,digest = transfer(item,output)
        except Exception:
            output.close()
            temp.unlink(missing_ok=True)
            raise
    try:
        if count!=size or sha(temp)!=digest: raise IOError('校验失败')
        if db.execute('select 1 from excluded where rel=? and digest=?',(rel,digest)).fetchone():
            return 0
        day = photo_day(temp,name,stamp)
        existing = db.execute('select local from media where rel=? and digest=?',(rel,digest)).fetchone()
        path = ROOT/existing[0] if existing else ROOT/'原片'/day[:7]/rel
        path.parent.mkdir(exist_ok=True,parents=True)
        if path.exists() and sha(path)!=digest:
            if existing: raise IOError('本地原片有变动，已跳过')
            path = path.with_name(path.stem+'_'+digest[:12]+path.suffix)
        if path.exists():
            if sha(path)!=digest: raise IOError('文件冲突')
        else: temp.rename(path)
        with db:
            db.execute("update media set present=0,mark='' where rel=?",(rel,))
            db.execute('insert or replace into media values(?,?,?,?,?,?,1,?)',
                       (rel,stamp,size,digest,str(path.relative_to(ROOT)),day,''))
            if clock is not None:
                db.execute('insert or replace into capture_clock values(?,?)',(str(path.relative_to(ROOT)),clock))
        return 1
    finally: temp.unlink(missing_ok=True)

def snapshot(src,base,report):
    # A Windows Shell MTP enumerator may finish without reporting an error.
    # Keep the collection alive and finish listing before opening any streams.
    for attempt in range(3):
        report(f'读取目录 {base} · 等待手机返回列表')
        items=src.Items()
        count=items.Count
        if count<0:
            raise IOError(f'{base} 无法取得项目数')
        report(f'列出 {base} · {count} 个条目')
        entries=[]
        stream=iter(items) if not attempt else (items.Item(i) for i in range(count))
        for entry in stream:
            entries.append(entry)
            pulse()
        if len(entries)==count==items.Count and all(x is not None for x in entries):
            if count or base!='DCIM/Camera':
                return entries
        time.sleep(1)
    raise IOError(f'{base} 目录清单不完整，系统报告 {count} 项，读到 {len(entries)} 项')

def ingest(db,root,report,one=None,tally=None,strict=False):
    added=scanned=failures=0
    if tally: scanned,added,failures=tally
    initial=failures
    if not one and not folder(root,'DCIM/Camera'):
        raise RuntimeError('相机目录不可访问，请解锁手机并选择传输文件')
    def log(text):
        with (ROOT/'导入记录.log').open('a',encoding='utf8') as out:
            print(time.strftime('%Y-%m-%d %H:%M:%S'),text,file=out)
    if not one: log('开始导入')
    queue=[(one,None)] if one else [(base,None) for base in SOURCES]
    while queue:
        base,entry=queue.pop(0)
        src=entry.GetFolder if entry is not None else folder(root,base)
        if not src:
            if strict or entry is not None or base in ('DCIM','DCIM/Camera','Pictures'):
                raise IOError(f'{base} 未返回目录，已暂停')
            log(f'{base} 不可见')
            if one: return tally,[],False
            continue
        entries=snapshot(src,base,report)
        log(f'{base} 目录项 {len(entries)}')
        if not entries and one and strict and db.execute(
                'select 1 from media where present=1 and instr(rel,?)=1 limit 1',(base+'/',)).fetchone():
            raise IOError('手机返回空目录，但曾有记录，请核对后重新补扫')
        files=[]
        dirs=[]
        seen=set()
        for item in entries:
            pulse()
            is_dir=item.IsFolder
            name=item.Name if is_dir else item.ExtendedProperty('System.FileName') or item.Name
            if not name or any(ch in name for ch in '/\\:') or Path(name).is_reserved():
                raise IOError(f'{base} 出现不可用文件名')
            if name.startswith('.'): continue
            if name in seen: raise IOError(f'{base} 目录返回重复条目，请重试')
            seen.add(name)
            rel=base+'/'+name
            if is_dir:
                if rel.casefold()==('Pictures/'+FAVORITES).casefold(): continue
                dirs.append((rel,item))
            elif name.rsplit('.',1)[-1].lower() in MEDIA:
                files.append((rel,item))
        if base=='DCIM' and not any(path=='DCIM/Camera' for path,_ in dirs):
            raise IOError('DCIM 未列出已知的相机目录，已停止')
        dirs.sort(key=lambda pair:pair[0]!='DCIM/Camera')
        queue[0:0]=dirs
        log(f'{base} 媒体 {len(files)} 子目录 {len(dirs)}')
        order_keys={}
        if len(files)>1:
            report(f'按日期排序 {base} · {len(files)} 项')
            for pair in files:
                order_keys[pair[0]]=import_order(pair)
                pulse()
            files.sort(key=lambda pair:order_keys[pair[0]],reverse=True)
        for index,(rel,item) in enumerate(files,1):
            report(f'{base} · {index}/{len(files)} · 已检查 {scanned} · 新增 {added} · 异常 {failures}')
            try:
                added+=store(db,item,rel,order_keys[rel][2] if order_keys else import_order((rel,item))[2])
            except Exception as exc:
                failures+=1
                log(f'异常 {rel} {exc}')
                if not folder(root,'DCIM/Camera'):
                    raise IOError('手机连接中断，已保存进度')
            scanned+=1
        log(f'完成 {base} · 累计检查 {scanned} 新增 {added} 异常 {failures}')
        if one: return [scanned,added,failures],[path for path,_ in dirs],failures>initial
    if not scanned: raise IOError('没有读取到媒体，检查手机授权后重试')
    msg=f'检查 {scanned}   新增 {added}   异常 {failures}'+('，见导入记录.log' if failures else '')
    log(msg)
    return msg

import subprocess, queue as ipc, collections

# Only the isolated reader touches MTP during an import.
def reader():
    global pulse
    sent=0
    last=0
    def emit(*event):
        print(json.dumps(event),flush=True)
    def heartbeat(n=0):
        nonlocal sent,last
        sent+=n
        if time.monotonic()-last>=.45:
            emit('beat',sent)
            last=time.monotonic()
    pulse=heartbeat
    pythoncom.CoInitialize()
    try:
        with closing(database()) as db:
            root=None
            for line in sys.stdin:
                base,tally,strict=json.loads(line)
                try:
                    if root is None:
                        root=connect()
                        if not folder(root,'DCIM/Camera'):
                            raise RuntimeError('请解锁手机并选择传输文件')
                    emit('ready')
                    def note(msg):
                        emit('progress',msg,sent)
                    result=ingest(db,root,note,base,tally,strict)
                    emit('done',result,sent)
                except Exception as exc:
                    emit('error',str(exc))
    finally:
        pythoncom.CoUninitialize()

def driver_errors(since):
    import win32evtlog as evt
    query=evt.EvtQuery('Microsoft-Windows-WPD-MTPClassDriver/Operational',
        evt.EvtQueryChannelPath | evt.EvtQueryReverseDirection,
        "*[System[(EventID=1007) and TimeCreated[timediff(@SystemTime) <= %d]]]"%max(1,int((time.time()-since)*1000)))
    count=0
    while True:
        batch=evt.EvtNext(query,64)
        if not batch: return count
        count+=len(batch)

def pending():
    p=ROOT/'待补扫.json'
    return json.loads(p.read_text('utf8')) if p.exists() else {}

def save_pending(data):
    p=ROOT/'待补扫.json'
    tmp=p.with_suffix('.tmp')
    tmp.write_text(json.dumps(data,ensure_ascii=False,indent=2),'utf8')
    tmp.replace(p)
    with lock: state['skipped']=dict(data)

def events(proc,q):
    try:
        for line in proc.stdout:
            q.put(json.loads(line))
    finally:
        q.put(('error','读取进程已退出'))

def spawn_reader():
    return subprocess.Popen([sys.executable,'-X','utf8',str(Path(__file__).resolve()),'--reader'],
        stdin=subprocess.PIPE,stdout=subprocess.PIPE,stderr=subprocess.DEVNULL,
        encoding='utf8',creationflags=subprocess.CREATE_NO_WINDOW)

def guarded_import(db,only=None,timeout=90,list_timeout=None):
    if list_timeout is None: list_timeout=360 if timeout==90 else timeout
    todo=pending()
    explicit=set(todo)
    queue=list(only if only is not None else SOURCES)
    for path in queue: todo.setdefault(path,'尚未扫描')
    save_pending(todo)
    tally=[0,0,0]
    proc=None
    begin=time.time()
    next_check=0
    stalled=0
    def stop():
        nonlocal proc
        if proc is None: return
        try: proc.stdin.close()
        except OSError: pass
        try: proc.wait(timeout=1)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait(timeout=5)
        for part in ROOT.glob(f'sg-import-{proc.pid}-*.part'):
            try: part.unlink()
            except OSError: pass
        proc=None
    def log(text):
        with (ROOT/'导入记录.log').open('a',encoding='utf8') as f:
            print(time.strftime('%Y-%m-%d %H:%M:%S'),text,file=f)
    log('单独补扫' if only else '开始导入')
    with lock: state.update(speed=0,progressAt=begin,driver=0,started=begin)
    try:
        while queue:
            base=queue.pop(0)
            ready=False
            if proc is None:
                proc=spawn_reader()
                q=ipc.Queue()
                threading.Thread(target=events,args=(proc,q),daemon=True).start()
                samples=collections.deque()
                offset=0
            phase='连接手机'
            report('连接手机 · '+base)
            last=time.monotonic()
            limit=timeout
            with lock: state.update(directory=base,progressAt=time.time(),speed=0,limit=limit)
            try:
                proc.stdin.write(json.dumps([base,tally,base in explicit or base not in SOURCES])+'\n')
                proc.stdin.flush()
                while True:
                    now=time.monotonic()
                    if now>=next_check:
                        try: errors=driver_errors(begin)
                        except Exception: errors=None
                        with lock: state['driver']=errors
                        next_check=now+5
                    try: event=q.get(timeout=.5)
                    except ipc.Empty:
                        if time.monotonic()-last>=limit:
                            raise TimeoutError(f'{phase} · {limit} 秒无进展')
                        continue
                    kind=event[0]
                    if kind=='error': raise RuntimeError(event[1])
                    if kind=='ready':
                        ready=True
                        phase='打开目录'
                        limit=list_timeout
                        with lock: state.update(message='读取目录 '+base+' · 正在打开目录',limit=limit)
                    else: offset=event[-1]
                    last=time.monotonic()
                    samples.append((last,offset))
                    while len(samples)>1 and last-samples[0][0]>5: samples.popleft()
                    with lock:
                        state.update(progressAt=time.time(),speed=round((offset-samples[0][1])/max(.5,last-samples[0][0])/1048576,1))
                    if kind=='progress':
                        # Shell FolderItems.Count may block until the entire MTP listing is ready.
                        phase=('等待目录列表' if event[1].startswith('读取目录 ') else
                               '枚举目录' if event[1].startswith('列出 ') else
                               '按日期排序' if event[1].startswith('按日期排序 ') else '检查或传输文件')
                        limit=list_timeout if phase in ('等待目录列表','枚举目录') else timeout
                        with lock: state.update(message=event[1],limit=limit)
                        counters=re.search(r'已检查 (\d+) · 新增 (\d+) · 异常 (\d+)$',event[1])
                        if counters: tally=list(map(int,counters.groups()))
                    if kind!='done': continue
                    counts,children,failed=event[1]
                    if counts: tally=counts
                    if failed: todo[base]=time.strftime('%Y-%m-%d %H:%M:%S · 有文件读取失败')
                    else: todo.pop(base,None)
                    for child in children: todo.setdefault(child,'尚未扫描')
                    queue[:0]=[child for child in children if child not in queue]
                    stalled=0
                    break
            except (RuntimeError,OSError) as exc:
                stop()
                todo[base]=time.strftime('%Y-%m-%d %H:%M:%S · ')+str(exc)[:200]
                log('待补扫 '+base+' '+todo[base])
                stalled+=1
                if not ready or stalled>=3:
                    save_pending(todo)
                    break
            save_pending(todo)
    finally:
        stop()
    msg='已检查 {} · 新增 {} · 文件异常 {}'.format(*tally)
    if todo:
        if only and not any(path==parent or path.startswith(parent+'/') for parent in only for path in todo):
            msg+=f' · 另有 {len(todo)} 个其他目录待补扫'
        else: msg+=f' · {len(todo)} 个目录待补扫'
    log(msg)
    return msg


def remove_phone(db,root,rows,report):
    for index,row in enumerate(rows,1):
        path = original(row)
        rel = Path(row['rel'])
        report(f'正在核验 {index}/{len(rows)}   {rel.name}')
        parent = folder(root,rel.parent)
        if not parent or sha(path)!=row['digest']: raise RuntimeError('原片变化或手机目录缺失，已停止')
        remote = parent.ParseName(rel.name)
        expected = (row['size'],row['digest'])
        operation = pythoncom.CoCreateInstance(shell.CLSID_FileOperation,None,pythoncom.CLSCTX_ALL,shell.IID_IFileOperation)
        if row['present'] and rel.as_posix().startswith(tuple(s+'/' for s in SOURCES)) and '..' not in rel.parts:
            if not remote or remote.IsFolder or transfer(remote)!=expected:
                raise RuntimeError('手机文件缺失或已修改，已停止，请重新导入')
            operation.SetOperationFlags(0x414)
            operation.DeleteItem(shell_item(remote),None)
            present=0
        else: raise ValueError('未知操作')
        operation.PerformOperations()
        if operation.GetAnyOperationsAborted(): raise RuntimeError('操作已取消')
        check=folder(root,rel.parent).ParseName(rel.name)
        if check:
            raise RuntimeError('无法确认手机变更，请重新检查')
        with db:
            db.execute("update media set present=?,mark='' where local=?",(present,row['local']))
    return f'已核验并处理 {len(rows)} 项'

def recycle(db,row,exclude):
    path=original(row)
    if not path.is_file() or sha(path)!=row['digest']:
        raise RuntimeError('电脑原片缺失或已更改，请重新检查')
    # Preserve the exact version excluded by a PC-only cleanup across imports.
    if exclude:
        with db:
            db.execute('insert or replace into excluded values(?,?,?,?)',
                       (row['rel'],row['digest'],row['size'],row['stamp']))
    result,aborted=shell.SHFileOperation((0,3,str(path),None,0x40|0x4|0x10|0x400))
    if result or aborted or path.exists():
        if exclude and path.exists():
            with db:
                db.execute('delete from excluded where rel=? and digest=?',(row['rel'],row['digest']))
        raise IOError('电脑文件移除未完成，请关闭占用文件的窗口后重试')
    with db:
        db.execute('delete from capture_clock where local=?',(row['local'],))
        db.execute('delete from media where rel=? and digest=?',(row['rel'],row['digest']))
    if not db.execute('select 1 from media where digest=?',(row['digest'],)).fetchone():
        (ROOT/'预览'/(row['digest']+'.jpg')).unlink(missing_ok=True)

def cleanup(db,rows,target,report):
    phone=connect() if target!='pc' and any(r['present'] for r in rows) else None
    completed=0
    for row in rows:
        report(f'清理中 · 完成 {completed} / {len(rows)}')
        if target!='pc' and row['present']:
            remove_phone(db,phone,[row],lambda _:None)
            if target=='both':
                with db:
                    db.execute("update media set mark='delete' where local=?",(row['local'],))
        if target!='phone':
            recycle(db,row,target=='pc' and row['present'])
        completed+=1
    return f'已处理 {completed} 项'

FAVORITES='拾光收藏'

def phone_operation():
    op=pythoncom.CoCreateInstance(shell.CLSID_FileOperation,None,pythoncom.CLSCTX_ALL,shell.IID_IFileOperation)
    # Silent, no error dialogs, rename on collision rather than replacing another file.
    op.SetOperationFlags(0x40c)
    return op

def find_item(parent,name):
    for _ in range(12):
        item=parent.ParseName(name)
        if item: return item
        time.sleep(.25)
    raise IOError('未能核实手机端写入，请重新连接后重试')

def favorite_folder(root):
    pictures=folder(root,'Pictures')
    if not pictures: raise IOError('请解锁手机并允许传输文件')
    album=pictures.ParseName(FAVORITES)
    if not album:
        op=phone_operation()
        op.NewItem(shell_item(pictures.Self),16,FAVORITES,None,None)
        op.PerformOperations()
        if op.GetAnyOperationsAborted(): raise IOError('创建收藏相册失败')
        album=find_item(pictures,FAVORITES)
    if not album.IsFolder: raise IOError('手机相册名称冲突')
    return album.GetFolder

def sync_favorites(db,root,report):
    rows=db.execute("""select m.* from media m join favorites f using(digest)
                       where f.status='queued' group by m.digest order by m.rel""").fetchall()
    if not rows: return '没有待写入的收藏'
    album=favorite_folder(root)
    existing={}
    for item in snapshot(album,'Pictures/'+FAVORITES,report):
        if not item.IsFolder:
            existing.setdefault(int(item.ExtendedProperty('System.Size') or 0),[]).append(item)
    copied=skipped=0
    for i,row in enumerate(rows,1):
        report(f'写入拾光收藏 · {i}/{len(rows)}')
        expected=(row['size'],row['digest'])
        if any(transfer(f)==expected for f in existing.get(row['size'],[])):
            skipped+=1
        else:
            path=original(row)
            if sha(path)!=row['digest']: raise IOError('原片内容有变化，已停止写入')
            name=path.name
            if album.ParseName(name):
                name=path.stem+'_'+row['digest'][:12]+path.suffix
            if album.ParseName(name): raise IOError('手机已有同名异内容文件，未覆盖')
            src=shell.SHCreateItemFromParsingName(str(path),None,shell.IID_IShellItem)
            op=phone_operation()
            op.CopyItem(src,shell_item(album.Self),name,None)
            op.PerformOperations()
            if op.GetAnyOperationsAborted() or transfer(find_item(album,name))!=expected:
                raise IOError('手机收藏写入未通过校验，请重试')
            copied+=1
        with db:
            db.execute("update favorites set status='saved' where digest=?",(row['digest'],))
    return f'拾光收藏 · 新增 {copied} 项，已存在 {skipped} 项'

def queued_count(db):
    return db.execute("""select count(*) from favorites where status='queued'
          and digest in (select digest from media)""").fetchone()[0]


def mirror(db,drive,report):
    count=0
    for row in db.execute('select * from media'):
        src=original(row)
        dst=drive/'拾光备份'/src.relative_to(ROOT)
        if dst.exists() and dst.stat().st_size==row['size'] and sha(dst)==row['digest']: continue
        if dst.exists(): raise IOError('备份盘有同名冲突，已停止')
        dst.parent.mkdir(parents=True,exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=dst.parent,delete=False) as f: temp=Path(f.name)
        try:
            shutil.copyfile(src,temp)
            if sha(temp)!=row['digest']: raise IOError('外盘校验失败')
            temp.rename(dst)
        finally: temp.unlink(missing_ok=True)
        count+=1
        if count%25==1: report(f'移动硬盘已补齐 {count} 项')
    return f'移动硬盘新增 {count} 项'


from contextlib import closing, contextmanager
from werkzeug.serving import make_server

app = Flask(__name__,static_folder=None)
app.config['MAX_CONTENT_LENGTH']=16*1024*1024
PORT=37893
HOST=f'127.0.0.1:{PORT}'
TOKEN=secrets.token_hex(24)
lock=threading.RLock()
class MediaQueue:
    """Foreground reads bypass workers. Waiting jobs run in priority/FIFO order."""
    def __init__(self, workers):
        self.workers = workers
        self.condition = threading.Condition()
        self.foreground = 0
        self.running = 0
        self.waiting = []
        self.sequence = 0

    def begin_read(self):
        with self.condition:
            self.foreground += 1

    def end_read(self):
        with self.condition:
            self.foreground -= 1
            self.condition.notify_all()

    @contextmanager
    def worker(self, background):
        with self.condition:
            self.sequence += 1
            job = (int(background), self.sequence)
            self.waiting.append(job)
            try:
                self.condition.wait_for(lambda: not self.foreground and
                    self.running < self.workers and job == min(self.waiting))
                self.running += 1
            finally:
                self.waiting.remove(job)
                self.condition.notify_all()
        try:
            yield
        finally:
            with self.condition:
                self.running -= 1
                self.condition.notify_all()

media_queue = MediaQueue(3)

state=dict(task='',busy=False,message='准备就绪',revision=0)
last_drive=None
plan=None
favorite_retry=threading.Event()

def original(row):
    path=(ROOT/row['local']).resolve()
    if not path.is_relative_to((ROOT/'原片').resolve()):
        raise ValueError('文件不在原片目录')
    return path

@app.before_request
def local_only():
    if request.host!=HOST: abort(403)
    if request.path in ('/','/healthz'): return
    if request.cookies.get('album'+str(PORT))!=TOKEN: abort(403)
    if request.method=='POST' and (request.headers.get('Origin')!='http://'+HOST or request.headers.get('X-Album')!='1'):
        abort(403)

# Bounded local diagnostics. Only fixed metrics and short status codes are accepted.
trace_dir = Path(os.environ['LOCALAPPDATA']) / 'ShiguangHub' / 'logs'
trace_lock = threading.Lock()
trace_limit = 8 * 1024 * 1024
trace_fields = set('at id delta page bytes input write locate render read decode display total cpu free used cap pending busy thumbs headers transfer queue ttfb'.split())

@app.route('/diagnostics', methods=['GET','POST'])
def diagnostics():
    paths = [trace_dir / ('viewer-%d.jsonl' % n) for n in range(4)]
    if request.method == 'POST':
        if not request.content_length or request.content_length > 32768: abort(413)
        rows = request.get_json()
        if not isinstance(rows,list) or not 1 <= len(rows) <= 32: abort(400)
        lines = []
        for row in rows:
            if not isinstance(row,dict): abort(400)
            clean = {k:v for k,v in row.items() if k in trace_fields and type(v) is int and abs(v)<10**15}
            for k in ('source','phase','result'):
                v = row.get(k)
                if not isinstance(v,str) or not re.fullmatch('[a-z-]{1,24}',v): abort(400)
                clean[k]=v
            if not {'at','total'} <= clean.keys(): abort(400)
            lines.append(json.dumps(clean,separators=(',',':'))+'\n')
        block = ''.join(lines).encode('ascii')
        with trace_lock:
            trace_dir.mkdir(parents=True,exist_ok=True)
            if paths[0].exists() and paths[0].stat().st_size+len(block)>trace_limit:
                for i in (2,1,0):
                    if paths[i].exists(): paths[i].replace(paths[i+1])
            with paths[0].open('ab') as out: out.write(block)
        return '',204
    export = request.args.get('export')=='1'
    with trace_lock:
        parts=[]
        for path in paths:
            if not path.exists(): continue
            with path.open('rb') as src:
                if not export: src.seek(max(0,path.stat().st_size-65536))
                parts.append(src.read())
            if not export and sum(part.count(b'\n') for part in parts)>=100: break
    blob=b''.join(reversed(parts))
    if export:
        res=send_file(io.BytesIO(blob),mimetype='application/x-ndjson',as_attachment=True,download_name='shiguang-viewer.jsonl')
    else:
        res=app.response_class(b'\n'.join(blob.splitlines()[-100:]),mimetype='application/x-ndjson')
    res.headers['Cache-Control']='no-store'
    return res


@app.get('/healthz')
def health():
    return jsonify(status='ok',service='album',busy=state['busy'])

@app.get('/')
def home():
    if request.headers.get('Sec-Fetch-Site')=='cross-site' and request.headers.get('Sec-Fetch-Mode')!='navigate': abort(403)
    res=make_response(Path(__file__).with_name('index.html').read_text('utf-8'))
    res.set_cookie('album'+str(PORT),TOKEN,httponly=True,samesite='Strict')
    res.headers['Referrer-Policy']='no-referrer'
    res.headers['Cache-Control']='no-store'
    res.headers['X-Frame-Options']='DENY'
    return res

# Sample system load off the request threads.
resources={'level':0}
def sample_resources():
    global resources
    try:
        import psutil
        cores=psutil.cpu_count(logical=False) or max(1,(os.cpu_count() or 2)//2)
        psutil.cpu_percent()
        previous=psutil.disk_io_counters()
        stamp=time.monotonic()
        while True:
            time.sleep(2)
            ram=psutil.virtual_memory()
            available=ram.available//1048576
            cpu=psutil.cpu_percent()
            disk=psutil.disk_io_counters()
            now=time.monotonic()
            rate=0
            if disk and previous:
                rate=(disk.read_bytes+disk.write_bytes-previous.read_bytes-previous.write_bytes)/1048576/max(.1,now-stamp)
            stamp,previous=now,disk
            level=3 if cores>=6 and available>=8192 else 2 if cores>=4 and available>=4096 else 1
            if cpu>=65 or rate>=55 or ram.percent>=78: level=min(1,level)
            elif cpu>=45 or rate>=30: level=min(2,level)
            if cpu>=82 or available<2048 or ram.percent>=88 or rate>=100: level=0
            resources=dict(level=level,available=available,cores=cores,cpu=cpu)
    except Exception:
        resources={'level':0}

import ctypes as ct, uuid
def usb_present():
    guid='6ac27878-a6fa-4155-ba85-f98f491d4f33'
    cls=ct.create_string_buffer(uuid.UUID(guid).bytes_le)
    cfg=ct.windll.cfgmgr32
    length=ct.c_ulong()
    if cfg.CM_Get_Device_Interface_List_SizeW(ct.byref(length),cls,None,0):return None
    buffer=ct.create_unicode_buffer(length.value)
    if cfg.CM_Get_Device_Interface_ListW(cls,None,buffer,length,0):return None
    for name in buffer[:].split(chr(0)):
        if not name:continue
        path='::{20D04FE0-3AEA-1069-A2D8-08002B30309D}'+chr(92)+name.lower()
        if hashlib.sha256(path.encode()).hexdigest()==DEVICE:return True
    return False


def last_import():
    try:
        with (ROOT/'导入记录.log').open('rb') as stream:
            stream.seek(max(0,stream.seek(0,2)-65536))
            for line in reversed(stream.read().decode('utf8','replace').splitlines()):
                if line[20:].startswith('已检查 '):
                    return dict(message=line[20:],at=time.mktime(time.strptime(line[:19],'%Y-%m-%d %H:%M:%S')))
    except (OSError,ValueError):
        pass

def phone_watch():
    # Windows device interfaces remain queryable while an MTP listing blocks.
    previous=None
    while True:
        try: present=usb_present()
        except Exception: present=None
        with lock:
            state['usb']=present
            if present is True and previous is False:
                favorite_retry.set()
            if present is not None: previous=present
        time.sleep(2)

@app.get('/state')
def status():
    version=catalog_version()
    with closing(open_reader()) as db:
        total,waiting=db.execute("select count(*),coalesce(sum(status='queued'),0) from favorites f where exists(select 1 from media m where m.digest=f.digest)").fetchone()
    with lock: return jsonify(**state,model=MODEL,phoneFavorites=[total,waiting],resources=resources,version=version,bound=(ROOT/'备份盘.txt').exists())

def report(message):
    with lock: state.update(message=message)

# Guard only the confirmed rows while cleanup runs. Never expand a running batch.
cleanup_ids=set()

def start(job,importing=False,cleaning=(),task='write',scope=''):
    def worker():
        global last_drive
        pythoncom.CoInitialize()
        try:
            with closing(database()) as db: message=job(db)
        except Exception as exc:
            message='任务中止 · '+str(exc)
        finally:
            pythoncom.CoUninitialize()
        with lock:
            cleanup_ids.clear()
            if importing:
                last_drive=None
                state['lastImport']=dict(scope=scope,message=message,at=time.time(),problem=state.get('skipped',{}).get(state.get('directory')) if scope=='camera' else None)
                if not message.startswith('任务中止') and state.get('directory') not in state.get('skipped',{}):
                    favorite_retry.set()
            if task=='favorites':
                state['favoriteError']=message if message.startswith('任务中止') else ''
            state.update(task='',busy=False,message=message,revision=state['revision']+1)
    with lock:
        if state['busy']: abort(409)
        state.update(scope=scope,started=time.time(),directory='',progressAt=None)
        if task=='favorites':state['favoriteError']=''
        cleanup_ids.update(r['id'] for r in cleaning)
        state.update(task='cleanup' if cleaning else 'import' if importing else task,
                     busy=True,message='正在连接设备…')
        threading.Thread(target=worker).start()

# Match the final extension, including the dot. Sidecar files only appear in All.
VIDEO_SUFFIXES = ('.mp4','.mov','.mkv','.avi','.3gp','.m4v','.webm','.mpg','.mts')
PHOTO_SUFFIXES = tuple('.'+ext for ext in sorted(MEDIA-{'aae','xmp'}) if '.'+ext not in VIDEO_SUFFIXES)

def suffix_sql(suffixes):
    clauses=[]
    for length in sorted(set(map(len,suffixes))):
        values=','.join(repr(s) for s in suffixes if len(s)==length)
        clauses.append(f'lower(substr(rel,-{length})) in ({values})')
    return '('+' or '.join(clauses)+')'

KINDS={'all':'1','photo':suffix_sql(PHOTO_SUFFIXES),'video':suffix_sql(VIDEO_SUFFIXES)}

def scope_sql(args):
    kind=args.get('kind','all')
    if not isinstance(kind,str) or kind not in KINDS: abort(400)
    zone,values=folder_sql(args)
    return zone+' and '+KINDS[kind],values

def folder_sql(args):
    path=args.get('folder','')
    if not isinstance(path,str) or (path and any(part in ('','.','..') for part in path.split('/'))):
        abort(400)
    if not path: return '1',()
    prefix=path+'/'
    if args.get('tree')=='1':
        return 'instr(rel,?)=1',(prefix,)
    return "(instr(rel,?)=1 and instr(substr(rel,?),'/')=0)",(prefix,len(prefix)+1)

@app.get('/folders')
def albums():
    groups={}
    with closing(database()) as db:
        for key,rel,digest,size,mark,day in db.execute('select rowid,rel,digest,size,mark,day from media'):
            path=rel.rpartition('/')[0]
            g=groups.setdefault(path,dict(path=path,count=0,bytes=0,marked=0,maybe=0))
            g['count']+=1
            g['bytes']+=size
            g['marked']+=mark=='delete'
            g['maybe']+=mark=='maybe'
            rank=(Path(rel).suffix.lower() in ('.jpg','.jpeg','.png','.webp'),day<=time.strftime('%Y-%m-%d'),day,key)
            if 'rank' not in g or rank>g['rank']:
                g.update(rank=rank,id=key,digest=digest)
    for g in groups.values(): del g['rank']
    return jsonify(sorted(groups.values(),key=lambda g:(-g['count'],g['path'])))


# A single read connection gives PRAGMA data_version a stable reference.
# Cache only sorted rowids and totals. Mutation and deletion review use fresh SQL.
catalog_lock=threading.RLock()
catalog_reader=None
catalog_epoch=None
catalog_pages=collections.OrderedDict()

def open_reader():
    db=sqlite3.connect((ROOT/'目录.sqlite').absolute().as_uri()+'?mode=ro',uri=True,
                       timeout=8,check_same_thread=False)
    db.row_factory=sqlite3.Row
    return db

def catalog_version():
    global catalog_epoch
    with catalog_lock:
        if catalog_reader is None: return None
        version=catalog_reader.execute('pragma data_version').fetchone()[0]
        if catalog_epoch!=version:
            catalog_pages.clear()
            catalog_epoch=version
        return version

def page_result(db,args,zone,values,query,params,order,version):
    key=(query,params,order)
    cached=catalog_pages.pop(key,None) if version is not None else None
    if cached is None:
        stats=db.execute("select count(*),sum(size),sum(present),sum(mark='delete'),sum(mark='maybe'),sum(mark='仅电脑'),sum(digest in (select digest from favorites)),sum(digest in (select digest from favorites where status='queued')) from media where "+zone,values).fetchone()
        ids=[r[0] for r in db.execute('select rowid'+query+' order by '+order+',rel desc,rowid',params)]
        cached=([v or 0 for v in stats],ids)
    stats,ids=cached
    if version is not None and len(ids)<=150000:
        catalog_pages[key]=cached
        while len(catalog_pages)>8: catalog_pages.popitem(last=False)
    limit=args.get('perPage',60,type=int)
    if limit not in range(30,121,15): abort(400)
    page=max(0,min(args.get('page',0,type=int),(len(ids)-1)//limit))
    keys=ids[page*limit:(page+1)*limit]
    rows={}
    if keys:
        marks=','.join('?' for _ in keys)
        rows={r['id']:dict(r) for r in db.execute('select rowid as id,rel,day,size,present,mark,digest,(select status from favorites f where f.digest=media.digest) favorite from media where rowid in ('+marks+')',keys)}
    return jsonify(kind=args.get('kind','all'),items=[rows[i] for i in keys],count=len(ids),
                   page=page,stats=stats,version=version)

# Small JPEG LRU above the disk thumbnail cache, bounded by total bytes.
thumb_lock=threading.Lock()
thumb_data=collections.OrderedDict()
thumb_bytes=0

def thumb_response(digest,blob=None):
    global thumb_bytes
    with thumb_lock:
        cached=thumb_data.pop(digest,None)
        if cached is None:
            if blob is None: return None
            cached=blob
            thumb_bytes+=len(cached)
        thumb_data[digest]=cached
        while thumb_bytes>32*1024*1024:
            thumb_bytes-=len(thumb_data.popitem(last=False)[1])
    res=make_response(cached)
    res.mimetype='image/jpeg'
    res.set_etag('thumb-'+digest)
    res.headers['Cache-Control']='private, max-age=3600'
    return res.make_conditional(request)

@app.get('/photos')
def photos():
    return listing(request.args)

def listing(args,db=None):
    filters={'favorites':'digest in (select digest from favorites)','all':'1','phone':'present=1','local':'present=0','marked':"mark='delete'",'maybe':"mark='maybe'",'legacy':"mark='仅电脑'",
             'video':KINDS['video'],
             'screen':"lower(rel) like '%screen%'"}
    if args.get('view','all') not in filters: abort(400)
    where=filters[args.get('view','all')]
    clock="coalesce((select clock from capture_clock c where c.local=media.local),replace(substr(stamp,12,8),':',''))"
    order={'big':'size desc','old':'day asc,'+clock+' asc','arrival':'rowid asc'}.get(
        args.get('sort'),"(day='待定') asc,day desc,"+clock+' desc')
    term=args.get('q','').strip()
    zone,values=scope_sql(args)
    params=values+(term,term)
    query=' from media where '+zone+' and '+where+' and (instr(lower(rel),lower(?)) or instr(day,?))'
    if db is not None:
        return db.execute('select rowid as id,*'+query+' order by rowid',params).fetchall()
    if catalog_reader is None:
        with closing(database()) as db:
            return page_result(db,args,zone,values,query,params,order,None)
    with catalog_lock, catalog_reader as db:
        db.execute('begin')
        return page_result(db,args,zone,values,query,params,order,catalog_version())

@app.get('/file/<int:key>/<digest>')
def media(key,digest):
    warm = request.headers.get('X-Album-Warm') == '1'
    if 'thumb' in request.args:
        return serve_media(key,digest,warm)
    if warm:
        with media_queue.worker(True):
            return serve_media(key,digest,warm)
    media_queue.begin_read()
    try:
        res = serve_media(key,digest,warm)
        # Keep priority through the original image transfer, never across video playback.
        if res.mimetype.startswith('image/') and request.method == 'GET':
            res.direct_passthrough = False
            res.call_on_close(media_queue.end_read)
        else:
            media_queue.end_read()
        return res
    except BaseException:
        media_queue.end_read()
        raise

def serve_media(key,digest,warm):
    with closing(open_reader()) as db:
        row=db.execute('select * from media where rowid=? and digest=?',(key,digest)).fetchone()
    if not row: abort(404)
    path=original(row)
    if not path.is_file(): abort(404)
    if 'thumb' not in request.args:
        res=send_file(path,conditional=True)
        res.headers['Cache-Control']='private, max-age=300'
        return res
    fast=thumb_response(digest)
    if fast is not None: return fast
    cache=ROOT/'预览'/(row['digest']+'.jpg')
    with media_queue.worker(warm):
        if not cache.exists():
            cache.parent.mkdir(exist_ok=True)
            try:
                if path.suffix.lower() in ('.mp4','.mov','.avi','.mkv','.webm','.m4v','.3gp','.mts','.mpg'):
                    import cv2
                    video=cv2.VideoCapture(str(path))
                    try:
                        ok,frame=video.read()
                        if not ok: abort(415)
                        image=Image.fromarray(cv2.cvtColor(frame,cv2.COLOR_BGR2RGB))
                    finally: video.release()
                else:
                    with Image.open(path) as source:
                        source.thumbnail((540,540))
                        image=ImageOps.exif_transpose(source).convert('RGB')
                image.thumbnail((540,540))
                with tempfile.NamedTemporaryFile(dir=cache.parent,delete=False) as f:
                    image.save(f,'JPEG',quality=84)
                os.replace(f.name,cache)
            except Exception: abort(415)
    try: return thumb_response(digest,cache.read_bytes())
    except FileNotFoundError: abort(404)

def selection(db,data):
    if data.get('scope')=='filter':
        if data.get('view') not in ('marked','maybe','legacy'): abort(400)
        return listing(data,db)
    if data.get('scope')!='selected' or not data.get('items'): abort(400)
    rows=[]
    zone,values=scope_sql(data)
    for item in data['items']:
        row=db.execute('select rowid as id,* from media where rowid=? and digest=? and rel=? and '+zone,
                       (item['id'],item['digest'],item['rel'])+values).fetchone()
        if row is None: abort(409)
        rows.append(row)
    if len({r['id'] for r in rows})!=len(rows): abort(400)
    return rows

def fingerprint(rows):
    return hashlib.sha256(json.dumps([list(r) for r in rows]).encode()).hexdigest()

@app.post('/action/<action>')
def action_api(action):
    global plan,last_drive
    data=request.get_json()
    with lock,closing(database()) as db:
        allow_mark=action=='mark'  # local transaction; active cleanup rows are checked below
        allow_favorite=action=='favorite' and state['task'] in ('import','favorites')
        if state['busy'] and not (allow_mark or allow_favorite):
            return jsonify(error='请等待当前任务完成'),409
        if action in ('import','camera','rescan'):
            listing_wait=data.get('listSeconds',360)
            idle_wait=data.get('idleSeconds',90)
            if type(listing_wait)!=int or listing_wait not in range(240,721,60): abort(400)
            if type(idle_wait)!=int or idle_wait not in range(60,241,15): abort(400)
            only=['DCIM/Camera'] if action=='camera' else None
            if action=='rescan':
                path=data.get('path')
                if not isinstance(path,str) or path not in pending(): abort(400)
                only=[path]
            start(lambda db:guarded_import(db,only,timeout=idle_wait,list_timeout=listing_wait),True,scope=action)
        elif action=='favorite':
            if data.get('scope')!='selected': abort(400)
            with db:
                db.execute('begin immediate')
                rows=selection(db,data)
                if any(Path(r['rel']).suffix.lower() in ('.aae','.xmp') for r in rows):
                    return jsonify(error='请只选照片或视频'),400
                db.executemany("insert or replace into favorites values(?,'queued')",[(r['digest'],) for r in rows])
            favorite_retry.set()
            return jsonify(ok=True,count=queued_count(db))
        elif action=='retryFavorites':
            if not data.get('pendingOnly'):
                with db:
                    db.execute("update favorites set status='queued' where digest in (select digest from media)")
            state['favoriteError']=''
            favorite_retry.set()
            return jsonify(ok=True,count=queued_count(db))
        elif action=='mark':
            if state['task']=='cleanup':
                if data.get('scope')!='selected': abort(400)
                if any(item.get('id') in cleanup_ids for item in data.get('items',[])):
                    return jsonify(error='所选照片中有本批正在清理的项目，请取消选中这些照片后再标记。'),409
            mark=data.get('mark')
            if mark not in ('delete','maybe',''): abort(400)
            with db:
                db.execute('begin immediate')
                rows=selection(db,data)
                if any(r['id'] in cleanup_ids for r in rows):
                    return jsonify(error='本批正在清理的照片无法修改标记。'),409
                db.executemany('update media set mark=? where rowid=?',[(mark,r['id']) for r in rows])
            plan=None
            zone,values=scope_sql(data)
            return jsonify(ok=True,marked=db.execute("select count(*) from media where mark='delete' and "+zone,values).fetchone()[0],
                           maybe=db.execute("select count(*) from media where mark='maybe' and "+zone,values).fetchone()[0])
        elif action=='review':
            rows=selection(db,data)
            if not rows: abort(409)
            plan=(secrets.token_hex(20),fingerprint(rows),time.time()+300,data)
            waiting=sum(bool(db.execute("select 1 from favorites where digest=? and status='queued'",(r['digest'],)).fetchone()) for r in rows)
            return jsonify(token=plan[0],waiting=waiting,favorites=sum(bool(db.execute('select 1 from favorites where digest=?',(r['digest'],)).fetchone()) for r in rows),count=len(rows),size=sum(r['size'] for r in rows),
                           phone=sum(r['present'] for r in rows),phoneSize=sum(r['size'] for r in rows if r['present']),
                           maybe=sum(r['mark']=='maybe' for r in rows))
        elif action=='remove':
            target=data.get('target')
            if target not in ('both','pc','phone'): abort(400)
            if not plan or data.get('token')!=plan[0] or time.time()>plan[2]:
                return jsonify(error='清单已过期，请重新核对'),409
            rows=selection(db,plan[3])
            if plan[1]!=fingerprint(rows): return jsonify(error='清单已变化，请重新核对'),409
            if target=='phone': rows=[r for r in rows if r['present']]
            if not rows: abort(409)
            plan=None
            start(lambda db:cleanup(db,rows,target,report),cleaning=rows)
        elif action=='bind':
            drives=available()
            if data.get('drive') not in drives: return jsonify(error='请先接入指定移动硬盘'),400
            (ROOT/'备份盘.txt').write_text(str(drives[data['drive']][1]))
            last_drive=None
        elif action=='open': os.startfile(ROOT)
        else: abort(404)
    return jsonify(ok=True)

def available():
    drives={}
    for drive in win32api.GetLogicalDriveStrings().strip(chr(0)).split(chr(0)):
        if drive[:2].upper() in (os.environ.get('SystemDrive','C:').upper(),ROOT.drive.upper()): continue
        try:
            if shutil.disk_usage(drive).total>1024**3:
                drives[drive]=win32api.GetVolumeInformation(drive)[:2]
        except Exception: continue
    return drives

@app.get('/drives')
def drives():
    return jsonify({d:v[0] for d,v in available().items()})

def monitor():
    global last_drive
    failed_batch=None
    while True:
        time.sleep(5)
        try:
            if state['busy']: continue
            with lock,closing(database()) as db:
                if state['busy']: continue
                batch=db.execute("select max(rowid),count(*) from favorites where status='queued' and digest in (select digest from media)").fetchone()
                if state.get('usb') is not False and batch[1] and (tuple(batch)!=failed_batch or favorite_retry.is_set()):
                    favorite_retry.clear()
                    failed_batch=tuple(batch)
                    start(lambda db:sync_favorites(db,connect(),report),task='favorites')
                    continue
                if not batch[1]: failed_batch=None
            binding=ROOT/'备份盘.txt'
            if not binding.exists() or state['busy']: continue
            serial=binding.read_text()
            drive=next((d for d,v in available().items() if str(v[1])==serial),None)
            with lock:
                if state['busy']: continue
                if drive and last_drive!=drive:
                    start(lambda db:mirror(db,Path(drive),report),task='backup')
                last_drive=drive
        except Exception as exc: report(str(exc))

if __name__=='__main__':
    if '--reader' in sys.argv:
        if not CONFIG.is_file():
            sys.exit('请先完成设备绑定')
        configure()
        reader()
        sys.exit()
    mutex=win32event.CreateMutex(None,False,'Local\\ShiguangAlbumPublic')
    if win32api.GetLastError()==183:
        if '--background' not in sys.argv: webbrowser.open('http://'+HOST+'/')
        sys.exit()
    configure()
    with closing(database()) as db,db:
        db.execute("update media set mark='' where mark not in ('','仅电脑','delete','maybe')")
    state.update(skipped=pending(),lastImport=last_import())
    catalog_reader=open_reader()
    threading.Thread(target=sample_resources,daemon=True).start()
    logging.getLogger('werkzeug').setLevel(logging.ERROR)
    server=make_server('127.0.0.1',PORT,app,threaded=True)
    threading.Thread(target=phone_watch,daemon=True).start()
    threading.Thread(target=monitor,daemon=True).start()
    if '--background' not in sys.argv: webbrowser.open('http://'+HOST+'/')
    print('拾光运行中。关闭此窗口会停止服务，请等待传输完成。')
    server.serve_forever()

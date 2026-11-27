# 竞品筛选系统 · 本地网页服务
#   python server.py   ->  http://127.0.0.1:8765
import os, sys, io, json, glob, time, uuid, shutil, socket, threading, traceback, webbrowser, logging, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from flask import Flask, jsonify, request, send_file, send_from_directory, abort
from core import paths as PT, config as C, pipeline as P, analysis as A, compare as X
from core.rules import Classifier

PORT = 8765
WEB = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'web')
app = Flask(__name__, static_folder=None)
logging.getLogger('werkzeug').setLevel(logging.WARNING)


# ---------------- 后台任务（同一时间只跑一个）----------------
class Router(io.TextIOBase):
    """把后台任务线程里的 print 输出转到该任务的日志"""
    def __init__(self, orig): self.orig = orig; self.local = threading.local()
    def write(self, s):
        job = getattr(self.local, 'job', None)
        if job: job.write(s)
        try: self.orig.write(s)
        except Exception: pass
        return len(s)
    def flush(self):
        try: self.orig.flush()
        except Exception: pass


ROUTER = Router(sys.stdout); sys.stdout = ROUTER
JOBS, LOCK = {}, threading.Lock()
CURRENT = {'id': None}


class Job:
    def __init__(self, title, cat, tasks):
        self.id = uuid.uuid4().hex[:8]; self.title = title; self.cat = cat; self.tasks = tasks
        self.lines, self.buf = [], ''; self.status = 'running'; self.error = None
        self.start = time.time(); self.end = None; self.done_tasks = 0; self.cur = ''; self.result = None
    def write(self, s):
        self.buf += s
        while '\n' in self.buf:
            line, self.buf = self.buf.split('\n', 1)
            if line.strip(): self.lines.append(line)
    def info(self, since=0):
        return {'id': self.id, 'title': self.title, 'cat': self.cat, 'status': self.status, 'error': self.error,
                'lines': self.lines[since:], 'n': len(self.lines), 'total': len(self.tasks), 'done': self.done_tasks,
                'cur': self.cur, 'elapsed': round((self.end or time.time()) - self.start), 'result': self.result}


def start_job(title, cat, tasks):
    """tasks: [(说明, 函数)]"""
    with LOCK:
        cj = JOBS.get(CURRENT['id'])
        if cj and cj.status == 'running': return None
        job = Job(title, cat, tasks); JOBS[job.id] = job; CURRENT['id'] = job.id

    def worker():
        ROUTER.local.job = job
        try:
            for label, fn in tasks:
                job.cur = label; print(f'━━ {label}', flush=True)
                r = fn()
                if r is not None: job.result = r
                job.done_tasks += 1
            job.status = 'done'; print('━━ 全部完成', flush=True)
        except Exception as e:
            job.status = 'error'; job.error = str(e)
            print(f'✗ 出错：{e}', flush=True)
            for l in traceback.format_exc().splitlines()[-6:]: job.lines.append('   ' + l)
        finally:
            job.end = time.time(); job.cur = ''; ROUTER.local.job = None
    threading.Thread(target=worker, daemon=True).start()
    return job


def step_task(cat, b, step):
    def fn():
        t0 = len(JOBS[CURRENT['id']].lines)
        try:
            P.run_step(cat, b, step)
        finally:  # 保存这一步的运行日志，方便事后审查
            job = JOBS[CURRENT['id']]
            p = os.path.join(PT.ensure(PT.web_dir(cat, b)), f'log_{step}.txt')
            open(p, 'w', encoding='utf-8').write('\n'.join(job.lines[t0:]))
    return (f'{b} · {P.STEP_NAMES[step]}', fn)


# ---------------- 工具 ----------------
def ok(**kw): return jsonify({'ok': True, **kw})
def bad(msg, code=400): return jsonify({'ok': False, 'error': msg}), code


def need_cat(cat):
    if cat not in C.list_cats(): abort(404)
    return cat


def need_batch(cat, b):
    need_cat(cat)
    if not os.path.isdir(PT.batch_dir(cat, b)): abort(404)
    return b


def list_batches(cat):
    d = PT.batches_dir(cat)
    return sorted(os.path.basename(p) for p in glob.glob(os.path.join(d, '*')) if os.path.isdir(p))


def batch_summary(cat, b, cfg):
    st = P.status(cat, b, cfg)
    return {'name': b, 'steps': {k: v['status'] for k, v in st.items()},
            'files': st['import']['stats']['files'], 'raw': st['merge']['stats'].get('raw'),
            'kept': st['merge']['stats'].get('kept'), 'final': st['export']['stats'].get('keep'),
            'time': max([v.get('time') or '' for v in st.values()] or [''])}


# ---------------- 页面 / 静态 ----------------
@app.route('/')
def index(): return send_from_directory(WEB, 'index.html')


@app.route('/web/<path:p>')
def web(p): return send_from_directory(WEB, p)


@app.route('/img/<name>')
def img(name):
    if not os.path.exists(os.path.join(PT.IMGD, name)): abort(404)
    r = send_from_directory(PT.IMGD, name); r.cache_control.max_age = 86400 * 30; return r


# ---------------- 品类 ----------------
@app.get('/api/cats')
def api_cats():
    out = []
    for c in C.list_cats():
        cfg = C.load(c); bs = list_batches(c)
        out.append({'name': c, 'desc': cfg.get('描述', ''), 'batches': len(bs), 'rules': len(cfg.get('规则', [])),
                    'brands': [x['名称'] for x in cfg.get('分析', {}).get('重点品牌', [])]})
    return jsonify(out)


@app.post('/api/cats')
def api_cat_new():
    d = request.json or {}
    try: name = C.create(d.get('name', ''), d.get('desc', ''), d.get('copy_from') or None)
    except ValueError as e: return bad(str(e))
    return ok(name=name)


@app.get('/api/cat/<cat>')
def api_cat(cat):
    need_cat(cat); cfg = C.load(cat)
    return jsonify({'name': cat, 'config': cfg, 'batches': [batch_summary(cat, b, cfg) for b in list_batches(cat)],
                    'lib': len(C.load_lib(cat)), 'refs': sorted(os.listdir(PT.ref_dir(cat))) if os.path.isdir(PT.ref_dir(cat)) else []})


@app.put('/api/cat/<cat>/config')
def api_cat_save(cat):
    need_cat(cat); cfg = request.json
    cfg['名称'] = cat
    errs = C.save(cat, cfg)
    return bad('；'.join(errs)) if errs else ok()


@app.post('/api/cat/<cat>/trial')
def api_trial(cat):
    """规则试跑：用草稿配置重新判定已跑过规则筛选的批次，列出判定变化的商品"""
    need_cat(cat); d = request.json or {}
    draft = d.get('config'); from core.rules import validate
    errs = validate(draft)
    if errs: return bad('；'.join(errs))
    old_c, new_c = Classifier(C.load(cat)), Classifier(draft); lib = C.load_lib(cat); idx = C.lib_index(lib)
    out, n = [], 0
    for b in (d.get('batches') or list_batches(cat)):
        data = P.jload(os.path.join(PT.web_dir(cat, b), 'classify.json'))
        if not data: continue
        for r in data['rows']:
            n += 1
            o = old_c.classify(r['t'], r['cat'], r['sub']); w = new_c.classify(r['t'], r['cat'], r['sub'])
            if o[:2] != w[:2]:
                e = C.lib_get(lib, idx, r['a'], r.get('p'))[0]
                out.append({'batch': b, 'a': r['a'], 't': r['t'], 'img': r['img'], 'u': r['u'], 's': r['s'], 'b': r['b'],
                            'old': o, 'new': w, 'lib': e['判定'] if e else None})
    return ok(total=n, changes=out[:3000], count=len(out))


@app.get('/api/cat/<cat>/ref/<name>')
def api_ref(cat, name):
    need_cat(cat); return send_from_directory(PT.ref_dir(cat), name)


@app.post('/api/cat/<cat>/ref')
def api_ref_up(cat):
    need_cat(cat); d = PT.ensure(PT.ref_dir(cat)); kind = request.form.get('kind', '相关')
    for f in request.files.getlist('files'):
        ext = os.path.splitext(f.filename)[1].lower() or '.png'
        f.save(os.path.join(d, f'{kind}_{datetime.datetime.now():%m%d%H%M%S}_{uuid.uuid4().hex[:4]}{ext}'))
    return ok()


@app.delete('/api/cat/<cat>/ref/<name>')
def api_ref_del(cat, name):
    need_cat(cat); p = os.path.join(PT.ref_dir(cat), os.path.basename(name))
    if os.path.exists(p): os.remove(p)
    return ok()


@app.post('/api/cat/<cat>/lib')
def api_lib(cat):
    """人工核查：直接写入判定库。判定为空 = 撤销人工判定（恢复规则判定）"""
    need_cat(cat); d = request.json or {}
    lib = C.load_lib(cat); now = datetime.datetime.now().strftime('%Y-%m-%d %H:%M')
    items = d.get('items') or [d]
    for x in items:
        a = x.get('asin'); p = x.get('parent')
        if not a: continue
        # 一个商品（父体）只留一条判定：先删掉同父体其他子体的旧判定
        if p:
            for k in [k for k, e in lib.items() if k != a and e.get('父ASIN') == p]: lib.pop(k)
        if x.get('decision') in ('保留', '边界', '剔除'):
            lib[a] = {'判定': x['decision'], '备注': x.get('note') or '人工核查改判', '批次': x.get('batch', ''), '时间': now}
            if p: lib[a]['父ASIN'] = p
        else: lib.pop(a, None)
    C.save_lib(cat, lib)
    return ok(n=len(lib))


@app.get('/api/cat/<cat>/libitems')
def api_lib_items(cat):
    need_cat(cat); lib = C.load_lib(cat)
    return jsonify([{'a': a, **v} for a, v in sorted(lib.items(), key=lambda kv: kv[1].get('时间', ''), reverse=True)])


@app.post('/api/cat/<cat>/sync')
def api_sync(cat):
    """所有批次：把需要重跑的步骤重跑到「导出结果」"""
    need_cat(cat); cfg = C.load(cat); tasks = []
    for b in list_batches(cat):
        st = P.status(cat, b, cfg)
        if st['import']['status'] != 'done': continue
        todo = [s for s in P.STEPS if st[s]['status'] != 'done']
        if todo:
            first = P.STEPS.index(todo[0])
            tasks += [step_task(cat, b, s) for s in P.STEPS[first:]]
    if not tasks: return ok(job=None, msg='所有批次都是最新的')
    job = start_job(f'{cat} · 同步所有批次', cat, tasks)
    return ok(job=job.id) if job else bad('已有任务在运行，请等它结束', 409)


# ---------------- 批次 ----------------
@app.post('/api/cat/<cat>/batches')
def api_batch_new(cat):
    need_cat(cat)
    try: b = PT.safe_name((request.json or {}).get('name', ''))
    except ValueError as e: return bad(str(e))
    if os.path.exists(PT.batch_dir(cat, b)): return bad(f'批次「{b}」已存在')
    PT.ensure(PT.raw_dir(cat, b), PT.out_dir(cat, b), PT.web_dir(cat, b))
    return ok(name=b)


@app.get('/api/cat/<cat>/batch/<b>')
def api_batch(cat, b):
    need_batch(cat, b); cfg = C.load(cat); st = P.status(cat, b, cfg)
    outs = sorted(os.listdir(PT.out_dir(cat, b))) if os.path.isdir(PT.out_dir(cat, b)) else []
    logs = {s: os.path.exists(os.path.join(PT.web_dir(cat, b), f'log_{s}.txt')) for s in P.STEPS}
    return jsonify({'name': b, 'status': st, 'outputs': [o for o in outs if not o.startswith('~$')], 'logs': logs,
                    'step_names': P.STEP_NAMES})


@app.get('/api/cat/<cat>/batch/<b>/files')
def api_files(cat, b):
    need_batch(cat, b); return jsonify(P.scan_files(cat, b))


@app.post('/api/cat/<cat>/batch/<b>/upload')
def api_upload(cat, b):
    need_batch(cat, b); d = PT.ensure(PT.raw_dir(cat, b)); n = 0
    for f in request.files.getlist('files'):
        name = os.path.basename(f.filename)
        if not name.lower().endswith('.xlsx') or name.startswith('~$'): continue
        f.save(os.path.join(d, name)); n += 1
    return ok(n=n, files=P.scan_files(cat, b))


@app.delete('/api/cat/<cat>/batch/<b>/file/<name>')
def api_file_del(cat, b, name):
    need_batch(cat, b); p = os.path.join(PT.raw_dir(cat, b), os.path.basename(name))
    if os.path.exists(p):
        trash = PT.ensure(os.path.join(PT.batch_dir(cat, b), '已移除的原始表'))
        shutil.move(p, os.path.join(trash, os.path.basename(name)))
    return ok()


@app.get('/api/cat/<cat>/batch/<b>/view/<step>')
def api_view(cat, b, step):
    need_batch(cat, b)
    if step not in ('merge', 'images', 'classify', 'export'): abort(404)
    data = P.jload(os.path.join(PT.web_dir(cat, b), f'{step}.json'))
    return jsonify(data or {})


@app.get('/api/cat/<cat>/batch/<b>/log/<step>')
def api_log(cat, b, step):
    need_batch(cat, b); p = os.path.join(PT.web_dir(cat, b), f'log_{os.path.basename(step)}.txt')
    return jsonify({'text': open(p, encoding='utf-8').read() if os.path.exists(p) else ''})


@app.get('/api/cat/<cat>/batch/<b>/review')
def api_review(cat, b):
    need_batch(cat, b)
    data = P.jload(os.path.join(PT.web_dir(cat, b), 'classify.json'))
    if not data: return bad('请先运行「规则筛选」')
    lib = C.load_lib(cat); idx = C.lib_index(lib)
    for r in data['rows']:
        e, via = C.lib_get(lib, idx, r['a'], r.get('p'))
        r['lib'] = e['判定'] if e else None
        r['libnote'] = (f"{'同父体 ' + via + ' 的判定 · ' if via else ''}{e.get('批次', '')} {e.get('时间', '')}" if e else '')
    return jsonify({'rows': data['rows']})


@app.post('/api/cat/<cat>/batch/<b>/run')
def api_run(cat, b):
    need_batch(cat, b); steps = [s for s in (request.json or {}).get('steps', []) if s in P.STEPS]
    if not steps: return bad('没有要运行的步骤')
    job = start_job(f'{cat} · {b}', cat, [step_task(cat, b, s) for s in steps])
    return ok(job=job.id) if job else bad('已有任务在运行，请等它结束', 409)


@app.get('/api/cat/<cat>/batch/<b>/out/<name>')
def api_out(cat, b, name):
    need_batch(cat, b); p = os.path.join(PT.out_dir(cat, b), os.path.basename(name))
    if not os.path.exists(p): abort(404)
    return send_file(p, as_attachment=True, download_name=os.path.basename(name))


@app.post('/api/open')
def api_open():
    """在资源管理器 / Excel 中打开（只允许系统目录内）"""
    d = request.json or {}; cat = d.get('cat'); b = d.get('batch'); what = d.get('what'); name = d.get('name')
    if cat: need_cat(cat)
    m = {'raw': lambda: PT.raw_dir(cat, b), 'out': lambda: PT.out_dir(cat, b), 'batch': lambda: PT.batch_dir(cat, b),
         'report': lambda: PT.report_dir(cat), 'compare': lambda: X.cmp_dir(cat), 'cat': lambda: PT.cat_dir(cat), 'ref': lambda: PT.ref_dir(cat)}
    if what not in m: return bad('参数错误')
    p = PT.ensure(m[what]())
    if name: p = os.path.join(p, os.path.basename(name))
    if not os.path.exists(p): return bad('文件不存在')
    try: os.startfile(p)
    except OSError as e: return bad(f'打开失败：{e}')
    return ok()


# ---------------- 分析 ----------------
@app.get('/api/cat/<cat>/reports')
def api_reports(cat):
    need_cat(cat); d = PT.ensure(PT.report_dir(cat)); out = []
    for p in sorted(glob.glob(os.path.join(d, '*.xlsx')), key=os.path.getmtime, reverse=True):
        n = os.path.basename(p)
        if n.startswith('~$'): continue
        sj = P.jload(os.path.splitext(p)[0] + '.json')
        out.append({'name': n, 'time': datetime.datetime.fromtimestamp(os.path.getmtime(p)).strftime('%Y-%m-%d %H:%M'),
                    'size': os.path.getsize(p), 'summary': sj})
    return jsonify(out)


@app.post('/api/cat/<cat>/analysis')
def api_analysis(cat):
    need_cat(cat); bs = [b for b in (request.json or {}).get('batches', []) if b in list_batches(cat)]
    if not bs: return bad('请至少选择一个批次')
    miss = [b for b in bs if not os.path.exists(os.path.join(PT.out_dir(cat, b), f'04_最终结果_{b}.xlsx'))]
    if miss: return bad(f'这些批次还没有导出结果：{"、".join(miss)}')

    def fn():
        p, s = A.run(cat, bs, C.load(cat))
        P.jdump(s, os.path.splitext(p)[0] + '.json')
        return {'report': os.path.basename(p)}
    job = start_job(f'{cat} · 竞品分析', cat, [(f'生成竞品分析（{"、".join(bs)}）', fn)])
    return ok(job=job.id) if job else bad('已有任务在运行，请等它结束', 409)


@app.get('/api/cat/<cat>/report/<name>')
def api_report_dl(cat, name):
    need_cat(cat); p = os.path.join(PT.report_dir(cat), os.path.basename(name))
    if not os.path.exists(p): abort(404)
    return send_file(p, as_attachment=True, download_name=os.path.basename(name))


# ---------------- 批次对比 ----------------
@app.get('/api/cat/<cat>/compares')
def api_compares(cat):
    need_cat(cat); d = X.cmp_dir(cat); out = []
    for p in sorted(glob.glob(os.path.join(d, '*.xlsx')), key=os.path.getmtime, reverse=True):
        n = os.path.basename(p)
        if n.startswith('~$'): continue
        out.append({'name': n, 'time': datetime.datetime.fromtimestamp(os.path.getmtime(p)).strftime('%Y-%m-%d %H:%M'),
                    'summary': P.jload(os.path.splitext(p)[0] + '.json')})
    return jsonify(out)


@app.post('/api/cat/<cat>/compare')
def api_compare(cat):
    need_cat(cat); d = request.json or {}; ba, bb = d.get('a'), d.get('b'); bs = list_batches(cat)
    if ba not in bs or bb not in bs: return bad('请选择两个批次')
    if ba == bb: return bad('基准批次和对比批次不能是同一个')
    miss = [b for b in (ba, bb) if not os.path.exists(os.path.join(PT.out_dir(cat, b), f'04_最终结果_{b}.xlsx'))]
    if miss: return bad(f'这些批次还没有导出结果：{"、".join(miss)}')

    def fn():
        p, s = X.run(cat, ba, bb, C.load(cat), d.get('mode') or None)
        return {'compare': os.path.basename(p)}
    job = start_job(f'{cat} · 批次对比', cat, [(f'批次对比（{ba} vs {bb}）', fn)])
    return ok(job=job.id) if job else bad('已有任务在运行，请等它结束', 409)


@app.get('/api/cat/<cat>/compare/<name>')
def api_compare_dl(cat, name):
    need_cat(cat); p = os.path.join(X.cmp_dir(cat), os.path.basename(name))
    if not os.path.exists(p): abort(404)
    return send_file(p, as_attachment=True, download_name=os.path.basename(name))


# ---------------- 任务 ----------------
@app.get('/api/job')
def api_job_current():
    j = JOBS.get(CURRENT['id'])
    return jsonify(j.info(int(request.args.get('since', 0))) if j else None)


@app.get('/api/job/<jid>')
def api_job(jid):
    j = JOBS.get(jid)
    if not j: abort(404)
    return jsonify(j.info(int(request.args.get('since', 0))))


@app.errorhandler(404)
def nf(e): return (bad('找不到', 404) if request.path.startswith('/api/') else (e, 404))


def port_in_use(port):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        return s.connect_ex(('127.0.0.1', port)) == 0


if __name__ == '__main__':
    url = f'http://127.0.0.1:{PORT}/'
    if port_in_use(PORT):
        print('系统已经在运行，直接打开浏览器：', url); webbrowser.open(url); sys.exit(0)
    PT.ensure(PT.CATS, PT.IMGD)
    print('=' * 60); print(' 竞品筛选系统已启动：', url); print(' 使用期间请不要关闭这个窗口（关闭 = 停止系统）'); print('=' * 60)
    if '--no-browser' not in sys.argv: threading.Timer(1.2, lambda: webbrowser.open(url)).start()
    app.run('127.0.0.1', PORT, threaded=True, debug=False, use_reloader=False)

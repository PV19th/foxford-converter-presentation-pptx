# -*- coding: utf-8 -*-
"""Очередь задач. Обработка строго по одной: soffice нельзя запускать параллельно.

Каждая задача — папка data/jobs/<id>/ с job.json; результаты переживают перезапуск сайта.
Старые папки удаляются через JOB_TTL_HOURS часов."""
import json, logging, queue, shutil, threading, time, uuid
from . import ai, clean_layouts, config, pipeline, texts

log = logging.getLogger('jobs')
_jobs = {}        # id → состояние задачи (то же, что в job.json)
_pending = []     # id задач конвертации/ИИ в очереди, по порядку
_clean_pending = []  # id задач очистки макетов в отдельной быстрой очереди (LibreOffice им не нужен)
_lock = threading.Lock()
_queue = queue.Queue()
_clean_queue = queue.Queue()


def _dir(jid): return config.JOBS / jid


def _save(job):
    p = _dir(job['id']) / 'job.json'
    tmp = p.with_suffix('.tmp')
    tmp.write_text(json.dumps(job, ensure_ascii=False), 'utf8')
    tmp.replace(p)


def create(filename, template, lesson, choices=None):
    """Новая задача; файл презентации вызывающий кладёт в source_path(id) и затем вызывает submit."""
    jid = uuid.uuid4().hex
    _dir(jid).mkdir(parents=True)
    job = {'id': jid, 'filename': filename, 'template': template, 'lesson': lesson, 'choices': choices or {},
           'status': 'queued', 'step': None, 'error': None, 'created': time.time()}
    _save(job)
    return job


def create_clean(filename, compress=False):
    """Новая задача очистки лишних макетов (без конвертации и LibreOffice)."""
    jid = uuid.uuid4().hex
    _dir(jid).mkdir(parents=True)
    job = {'id': jid, 'kind': 'clean', 'filename': filename, 'compress': bool(compress),
           'status': 'queued', 'step': None, 'error': None, 'created': time.time()}
    _save(job)
    return job


def source_path(jid): return _dir(jid) / 'source.pptx'


def result_path(jid): return _dir(jid) / 'result.pptx'


def submit(job):
    _save(job)
    with _lock:
        _jobs[job['id']] = job
        _pending.append(job['id'])
    _queue.put(job['id'])
    log.info('задача %s: в очереди (%s, %s, %s, %s, %s)', job['id'], job['filename'], job['template'], job['lesson'],
             job.get('subject'), job['choices'])


def submit_clean(job):
    _save(job)
    with _lock:
        _jobs[job['id']] = job
        _clean_pending.append(job['id'])
    _clean_queue.put(job['id'])
    log.info('задача %s: в очереди очистки (%s, compress=%s)', job['id'], job['filename'], job.get('compress'))


def submit_ai(jid):
    """ИИ-доработка готового результата — в ту же очередь (LibreOffice рисует превью строго по одной задаче).
    Возвращает False, если задача уже в работе, удалена или ещё не готова."""
    with _lock:
        job = _jobs.get(jid)
        if job is None or job['status'] != 'done':
            return False
        job.update(status='queued', kind='ai', step=None, ai_error=None)
        _save(job)
        _pending.append(jid)
    _queue.put(jid)
    log.info('задача %s: в очереди (ИИ)', jid)
    return True


def discard(jid): shutil.rmtree(_dir(jid), ignore_errors=True)


def get(jid):
    """Состояние задачи для страницы или None."""
    with _lock:
        job = _jobs.get(jid)
        if job is None: return None
        out = dict(job)
        if job['status'] == 'queued':
            if job.get('kind') == 'clean':
                busy = any(j['status'] == 'running' and j.get('kind') == 'clean' for j in _jobs.values())
                out['ahead'] = (_clean_pending.index(jid) if jid in _clean_pending else 0) + (1 if busy else 0)
            else:
                busy = any(j['status'] == 'running' and j.get('kind') != 'clean' for j in _jobs.values())
                out['ahead'] = (_pending.index(jid) if jid in _pending else 0) + (1 if busy else 0)
    if out['status'] == 'done':
        try:
            out['result'] = json.loads((_dir(jid) / 'result.json').read_text('utf8'))
        except (OSError, ValueError):
            return None
        out['ai_slides'] = ai.flagged(out['result']) if (out.get('kind') != 'clean' and ai.available()) else []
    return out


def _worker():
    while True:
        jid = _queue.get()
        with _lock:
            if jid in _pending: _pending.remove(jid)
            job = _jobs.get(jid)
            if job is None: continue
            kind = job.get('kind')
            job.update(status='running', step=None)
            _save(job)
        log.info('задача %s: начата (%s)', jid, kind or 'конвертация')

        def progress(step):
            with _lock:
                job['step'] = step
                _save(job)
        if kind == 'ai':
            _run_ai(job, progress)
            continue
        err = None
        try:
            pipeline.process(source_path(jid), _dir(jid), job['lesson'], job['template'], progress, job.get('choices'), job.get('subject'), job.get('exam'))
            (_dir(jid) / 'converted.pptx').unlink(missing_ok=True)  # source.pptx нужен ИИ-доработке
        except pipeline.ConversionError as e:
            err = str(e)
        except Exception:
            log.exception('задача %s: непредвиденная ошибка', jid)
            err = texts.UNEXPECTED
        with _lock:
            if err is None:
                job.update(status='done', step=None, finished=time.time())
            else:
                job.update(status='error', error=err, finished=time.time())
            _save(job)
        log.info('задача %s: %s', jid, job['status'])


def _clean_worker():
    while True:
        jid = _clean_queue.get()
        with _lock:
            if jid in _clean_pending: _clean_pending.remove(jid)
            job = _jobs.get(jid)
            if job is None: continue
            job.update(status='running', step=None)
            _save(job)
        log.info('задача %s: начата (очистка макетов)', jid)

        def progress(step):
            with _lock:
                job['step'] = step
                _save(job)

        err = None
        try:
            data = clean_layouts.clean_pptx(
                source_path(jid), result_path(jid),
                compress=job.get('compress', False),
                progress=progress,
            )
            data['kind'] = 'clean'
            (_dir(jid) / 'result.json').write_text(json.dumps(data, ensure_ascii=False, indent=1), 'utf8')
            source_path(jid).unlink(missing_ok=True)  # исходник до 200 МБ больше не нужен
        except (clean_layouts.CleanupError, pipeline.ConversionError) as e:
            err = str(e)
        except Exception:
            log.exception('задача %s: очистка — непредвиденная ошибка', jid)
            err = texts.UNEXPECTED
        with _lock:
            if err is None:
                job.update(status='done', step=None, finished=time.time())
            else:
                job.update(status='error', error=err, finished=time.time())
            _save(job)
        log.info('задача %s: очистка — %s', jid, job['status'])


def _run_ai(job, progress):
    """ИИ-доработка. Если она не удалась, результат конвертера остаётся как был, а на странице — понятная причина."""
    ai_err = None
    try:
        ai.improve(_dir(job['id']), progress)
    except ai.AIError as e:
        ai_err = str(e)
    except Exception:
        log.exception('задача %s: ИИ — непредвиденная ошибка', job['id'])
        ai_err = texts.AI_UNEXPECTED
    with _lock:
        job.update(status='done', kind=None, step=None, ai_error=ai_err, finished=time.time())
        _save(job)
    log.info('задача %s: ИИ — %s', job['id'], ai_err or 'готово')


def _cleanup():
    while True:
        try:
            limit = time.time() - config.JOB_TTL_HOURS * 3600
            for d in list(config.JOBS.iterdir()):
                try:
                    if not d.is_dir(): continue
                    if d.stat().st_mtime >= limit: continue
                except OSError:
                    continue
                with _lock:
                    if _jobs.get(d.name, {}).get('status') in ('queued', 'running'):
                        continue
                    _jobs.pop(d.name, None)
                shutil.rmtree(d, ignore_errors=True)
                log.info('задача %s: удалена по сроку хранения', d.name)
        except Exception:
            log.exception('ошибка при очистке старых задач')
        time.sleep(15 * 60)


def start():
    """Восстановить задачи с диска и запустить исполнителя и уборку."""
    config.JOBS.mkdir(parents=True, exist_ok=True)
    for f in config.JOBS.glob('*/job.json'):
        try: job = json.loads(f.read_text('utf8'))
        except ValueError: continue
        if job['status'] in ('queued', 'running'):
            if job.get('kind') == 'ai':  # прервалась ИИ-доработка — результат конвертера цел
                job.update(status='done', kind=None, step=None, ai_error=texts.AI_INTERRUPTED)
            else:
                job.update(status='error', error=texts.INTERRUPTED)
            _save(job)
        _jobs[job['id']] = job
    threading.Thread(target=_worker, daemon=True, name='worker').start()
    threading.Thread(target=_clean_worker, daemon=True, name='clean-worker').start()
    threading.Thread(target=_cleanup, daemon=True, name='cleanup').start()

# -*- coding: utf-8 -*-
"""Сайт: вход по общему паролю, загрузка презентации, очередь, результат.

Запуск: uvicorn app.main:app --host 0.0.0.0 --port 8000 --workers 1
(только один процесс — очередь живёт в памяти)."""
import asyncio, hashlib, hmac, json, logging, re, time, unicodedata
from contextlib import asynccontextmanager
from logging.handlers import RotatingFileHandler
from pathlib import Path
from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from . import ai, config, jobs, pipeline, texts

WEB = Path(__file__).resolve().parent / 'web'
COOKIE = 'fx_session'
SLIDE_RE = re.compile(r'^\d{3}\.jpg$')

config.LOGS.mkdir(parents=True, exist_ok=True)
logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(name)s: %(message)s',
                    handlers=[logging.StreamHandler(),
                              RotatingFileHandler(config.LOGS / 'app.log', maxBytes=5_000_000, backupCount=5)])
log = logging.getLogger('site')



@asynccontextmanager
async def lifespan(app):
    if not config.APP_PASSWORD and not config.LOCAL_MODE: log.error('APP_PASSWORD не задан — войти на сайт будет нельзя')
    jobs.start()
    yield


app = FastAPI(lifespan=lifespan, docs_url=None, redoc_url=None, openapi_url=None)
app.mount('/static', StaticFiles(directory=WEB / 'static'), name='static')


# ---------------------------------------------------------------- вход
def _token():
    return hmac.new(config.SECRET_KEY.encode(), config.APP_PASSWORD.encode(), hashlib.sha256).hexdigest()


def _authed(request):
    if config.LOCAL_MODE: return True
    return bool(config.APP_PASSWORD) and hmac.compare_digest(request.cookies.get(COOKIE, ''), _token())


_fails = {}  # ip → время неудачных попыток входа


@app.middleware('http')
async def _auth(request, call_next):
    path = request.url.path
    if path == '/login' or path.startswith('/static/') or _authed(request):
        return await call_next(request)
    if path.startswith('/api/'): return JSONResponse({'error': 'Нужно войти заново.'}, 401)
    return RedirectResponse('/login', 303)


def version(paths):
    """Короткий хэш содержимого файлов. Он стоит в адресе (?v=…) и меняется вместе с файлами —
    после обновления сайта или шаблона браузер не покажет старую копию из кеша."""
    h = hashlib.sha1()
    for p in paths: h.update(p.read_bytes())
    return h.hexdigest()[:8]


def page(name):
    html = (WEB / name).read_text('utf8')
    for f in ('style.css', 'app.js', 'theme.js', 'favicon.svg'):
        html = html.replace('/static/%s"' % f, '/static/%s?v=%s"' % (f, version([WEB / 'static' / f])))
    if config.LOCAL_MODE:  # в приложении на компьютере входа нет — и кнопки «Выйти» тоже
        html = re.sub(r'<form method="post" action="/logout">.*?</form>', '', html)
    return HTMLResponse(html)


@app.get('/login')
def login_page():
    if config.LOCAL_MODE: return RedirectResponse('/', 303)
    return page('login.html')


@app.post('/login')
def login(request: Request, password: str = Form('')):
    ip = request.client.host if request.client else '?'
    now = time.time()
    if len(_fails) > 1000:
        for k in [k for k, ts in _fails.items() if not any(t > now - 600 for t in ts)]:
            _fails.pop(k, None)
    recent = [t for t in _fails.get(ip, []) if t > now - 600]
    if len(recent) >= 10:
        return RedirectResponse('/login?e=wait', 303)
    if not config.APP_PASSWORD or not hmac.compare_digest(password, config.APP_PASSWORD):
        _fails[ip] = recent + [now]
        log.warning('неверный пароль с %s', ip)
        return RedirectResponse('/login?e=1', 303)
    _fails.pop(ip, None)
    r = RedirectResponse('/', 303)
    r.set_cookie(COOKIE, _token(), max_age=30 * 24 * 3600, httponly=True, samesite='lax',
                 secure=request.url.scheme == 'https')
    return r


@app.post('/logout')
def logout():
    r = RedirectResponse('/login', 303); r.delete_cookie(COOKIE); return r


# ---------------------------------------------------------------- страница и данные
@app.get('/')
def index(): return page('index.html')


@app.get('/api/meta')
def meta():
    tpls = [{'id': k, 'name': v['name'], 'grades': pipeline.profile_grades(v),
             'group': v.get('group'),  # «Индивидуальные шаблоны» — выпадающий список в полосе шаблонов
             'lesson': pipeline.uses_lesson(v),  # нужны ли класс, номер урока и предмет
             'exams': v.get('exams'),            # ['ОГЭ', 'ЕГЭ'] для Фоксфорд.Экзамены
             'choices': [dict(c, key=key) for key, c in v.get('choices', {}).items()],
             'ratio': v.get('ratio', '4 / 3'),
             'thumbs_v': version(sorted((pipeline.TEMPLATES / k / 'thumbs').glob('*.jpg')))}
            for k, v in sorted(pipeline.load_templates().items(), key=lambda kv: kv[1].get('order', 99))
            if not v.get('hidden')]  # "hidden": профиль только для тестов, на сайте его нет
    return {'templates': tpls, 'steps': texts.STEPS, 'clean_steps': texts.CLEAN_STEPS,
            'manual_checks': texts.MANUAL_CHECKS, 'subjects': texts.SUBJECTS,
            'contact': config.SUPPORT_CONTACT, 'max_upload_mb': config.MAX_UPLOAD_MB,
            'max_cleanup_mb': config.MAX_CLEANUP_MB,
            'ttl_hours': config.JOB_TTL_HOURS, 'ai': {'available': ai.available(), 'steps': texts.AI_STEPS}}


def _bad(msg): return JSONResponse({'error': msg}, 400)


@app.post('/api/jobs')
async def create_job(file: UploadFile = File(...), template: str = Form(...), lesson: str = Form(''),
                     choices: str = Form('{}'), subject: str = Form(''), exam: str = Form('')):
    # macOS присылает «й» двумя символами — приводим, чтобы имя скачанного файла было обычным
    name = unicodedata.normalize('NFC', Path(file.filename or 'presentation.pptx').name)
    if not name.lower().endswith('.pptx'):
        return _bad('Нужен файл PowerPoint с расширением .pptx. Старый формат .ppt сначала пересохраните в .pptx.')
    tpl = pipeline.load_templates().get(template)
    if tpl is None or tpl.get('hidden'): return _bad('Такого шаблона нет.')
    if not pipeline.uses_lesson(tpl):
        lesson = ''  # индивидуальный шаблон: теги переносятся со старого титула
    elif not pipeline.LESSON_RE.match(lesson):
        return _bad('Номер урока нужно писать так: класс.урок, например 5.21.')
    elif pipeline.grade_settings(tpl, lesson.split('.')[0]) is None:
        return _bad('Шаблон «%s» пока не поддерживает этот класс.' % tpl['name'])
    try:
        choices = {str(k): int(v) for k, v in json.loads(choices).items()}
        pipeline.check_choices(tpl, choices)
    except (ValueError, TypeError, AttributeError, pipeline.ConversionError):
        return _bad('Такого варианта слайда нет. Обновите страницу.')
    subject = re.sub(r'\s+', ' ', subject).strip()[:40]
    exam = exam.strip().upper()
    if tpl.get('exams') and exam and exam not in tpl['exams']:
        return _bad('Выберите экзамен: %s.' % ' или '.join(tpl['exams']))
    job = jobs.create(name, template, lesson, choices)
    limit, size = config.MAX_UPLOAD_MB * 1024 * 1024, 0
    try:
        with open(jobs.source_path(job['id']), 'wb') as f:
            while chunk := await file.read(1024 * 1024):
                size += len(chunk)
                if size > limit:
                    f.close(); jobs.discard(job['id'])
                    return _bad('Файл больше %d МБ. Сожмите картинки или напишите автору.' % config.MAX_UPLOAD_MB)
                f.write(chunk)
        await asyncio.to_thread(pipeline.check_input, jobs.source_path(job['id']), tpl)
        if not pipeline.uses_lesson(tpl):
            jobs.submit(job)
            return {'id': job['id']}
        job['subject'] = subject or await asyncio.to_thread(
            pipeline.detect_subject, jobs.source_path(job['id']), texts.SUBJECTS)
        if not job['subject']:
            jobs.discard(job['id'])
            return _bad('Не нашли предмет на титуле старой презентации — впишите его в поле «Предмет».')
        if tpl.get('exams'):
            job['exam'] = exam or await asyncio.to_thread(
                pipeline.detect_exam, jobs.source_path(job['id']), name, tpl['exams'])
            if not job['exam']:
                jobs.discard(job['id'])
                return _bad('Не нашли ОГЭ или ЕГЭ в презентации — выберите экзамен в поле «Экзамен».')
    except pipeline.ConversionError as e:
        jobs.discard(job['id']); return _bad(str(e))
    except Exception:
        jobs.discard(job['id']); raise
    jobs.submit(job)
    return {'id': job['id']}


@app.post('/api/clean')
async def create_clean_job(file: UploadFile = File(...), compress: bool = Form(False)):
    name = unicodedata.normalize('NFC', Path(file.filename or 'presentation.pptx').name)
    if not name.lower().endswith('.pptx'):
        return _bad('Нужен файл PowerPoint с расширением .pptx. Старый формат .ppt сначала пересохраните в .pptx.')
    job = jobs.create_clean(name, compress=compress)
    limit, size = config.MAX_CLEANUP_MB * 1024 * 1024, 0
    try:
        with open(jobs.source_path(job['id']), 'wb') as f:
            while chunk := await file.read(1024 * 1024):
                size += len(chunk)
                if size > limit:
                    f.close(); jobs.discard(job['id'])
                    return _bad('Файл больше %d МБ. Напишите автору.' % config.MAX_CLEANUP_MB)
                f.write(chunk)
    except Exception:
        jobs.discard(job['id']); raise
    jobs.submit_clean(job)
    return {'id': job['id']}


@app.get('/api/templates/{tid}/thumbs/{n}.jpg')
def template_thumb(tid: str, n: int):
    p = pipeline.TEMPLATES / tid / 'thumbs' / ('%d.jpg' % n)
    if tid not in pipeline.load_templates() or not p.exists(): return JSONResponse({'error': 'Нет такой картинки.'}, 404)
    # при новой версии шаблона меняется ?v= в адресе (см. version), поэтому кешировать можно надолго
    return FileResponse(p, media_type='image/jpeg', headers={'Cache-Control': 'private, max-age=86400'})


def _find(jid):
    return jobs.get(jid) if re.fullmatch(r'[0-9a-f]{32}', jid) else None


@app.get('/api/jobs/{jid}')
def job_status(jid: str):
    job = _find(jid)
    if job is None: return JSONResponse({'error': 'Задача не найдена — возможно, её уже удалили по сроку хранения.'}, 404)
    return job


@app.get('/api/jobs/{jid}/download')
def download(jid: str, version: str = ''):
    """version=rules — файл до ИИ-доработки."""
    job = _find(jid)
    if not job or job['status'] != 'done': return JSONResponse({'error': 'Файл не готов.'}, 404)
    p = config.JOBS / jid / 'result_rules.pptx' if version == 'rules' else jobs.result_path(jid)
    if not p.exists(): return JSONResponse({'error': 'Такого файла нет.'}, 404)
    if job.get('kind') == 'clean':
        suffix = '_очищенная.pptx'
    else:
        suffix = '_новый_без_ИИ.pptx' if version == 'rules' else '_новый.pptx'
    return FileResponse(p, filename=Path(job['filename']).stem + suffix,
                        media_type='application/vnd.openxmlformats-officedocument.presentationml.presentation')


@app.post('/api/jobs/{jid}/ai')
def start_ai(jid: str):
    job = _find(jid)
    if not job or job['status'] != 'done': return _bad('Результат не готов или уже удалён.')
    if not ai.available(): return _bad('ИИ не подключён: на сервере не задан ключ API.')
    if not job.get('ai_slides'): return _bad('Нечего дорабатывать: конвертер не пометил слайдов.')
    if not (config.JOBS / jid / 'source.pptx').exists(): return _bad('Старая презентация уже удалена — загрузите её ещё раз.')
    if not jobs.submit_ai(jid): return _bad('ИИ-доработка уже запущена или задача удалена.')
    return {'id': jid}


@app.get('/api/jobs/{jid}/{kind}/{name}')
def slide_image(jid: str, kind: str, name: str):
    job = _find(jid)
    if not job or kind not in ('slides', 'thumbs') or not SLIDE_RE.match(name):
        return JSONResponse({'error': 'Нет такого слайда.'}, 404)
    p = config.JOBS / jid / kind / name
    if not p.exists(): return JSONResponse({'error': 'Нет такого слайда.'}, 404)
    return FileResponse(p, media_type='image/jpeg', headers={'Cache-Control': 'private, max-age=86400'})

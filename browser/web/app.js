// Версия «в браузере» (browser/README.md): форма → обработка в этой вкладке → результат.
// Форма — копия сайта (app/web/static/app.js); вместо сервера и очереди — поток worker.js с Python внутри.
(function () {
  'use strict';
  var $ = function (id) { return document.getElementById(id); };
  var NBSP = '\u00A0';
  var meta = null;          // шаблоны, шаги, тексты памятки — из meta.json (его делает browser/build.py)
  var state = { mode: 'convert', template: null, grade: null, exam: '', file: null, choices: {}, cleanFile: null };
  var worker = null;        // поток с Python: один на одну презентацию
  var job = null;           // что сейчас обрабатывается: { kind, filename, lesson, compress }
  var workerFailed = false;
  var downloadUrl = null;

  function el(tag, attrs, text) {
    var e = document.createElement(tag);
    for (var k in attrs || {}) e.setAttribute(k, attrs[k]);
    if (text != null) e.textContent = text;
    return e;
  }

  function show(view) {
    ['form', 'clean-form', 'progress', 'error', 'result', 'clean-result'].forEach(function (v) {
      $('view-' + v).hidden = v !== view;
    });
    window.scrollTo(0, 0);
  }

  function setMode(mode, updateHash) {
    if (job) return;
    state.mode = mode === 'clean' ? 'clean' : 'convert';
    document.querySelectorAll('[data-mode]').forEach(function (b) {
      b.setAttribute('aria-pressed', String(b.getAttribute('data-mode') === state.mode));
    });
    $('templates').hidden = state.mode === 'clean' || meta.templates.length < 2;
    if (updateHash) {
      history.replaceState(null, '', state.mode === 'clean' ? location.pathname + '#clean' : location.pathname);
      show(state.mode === 'clean' ? 'clean-form' : 'form');
    }
  }

  // ---------------------------------------------------------------- форма (как на сайте)
  function currentTemplate() {
    return meta.templates.filter(function (t) { return t.id === state.template; })[0];
  }

  function chevronSvg() {
    var ns = 'http://www.w3.org/2000/svg';
    var svg = document.createElementNS(ns, 'svg');
    svg.setAttribute('width', '12'); svg.setAttribute('height', '12');
    svg.setAttribute('viewBox', '0 0 12 12'); svg.setAttribute('fill', 'none');
    svg.setAttribute('stroke', 'currentColor'); svg.setAttribute('stroke-width', '1.5');
    svg.setAttribute('stroke-linecap', 'square'); svg.setAttribute('aria-hidden', 'true');
    var p = document.createElementNS(ns, 'path');
    p.setAttribute('d', 'M2.5 4.25L6 7.75L9.5 4.25');
    svg.appendChild(p);
    return svg;
  }

  // шаблоны — вкладками; шаблоны с "group" (индивидуальные) — выпадающим списком в той же полосе
  function renderTemplates() {
    var box = $('templates'), host = box.querySelector('.subbar__inner') || box, groups = {};
    meta.templates.forEach(function (t) {
      if (!t.group) {
        var b = el('button', { type: 'button', class: 'tab', 'data-id': t.id }, t.name);
        b.addEventListener('click', function () { selectTemplate(t.id); });
        host.appendChild(b);
        return;
      }
      var g = groups[t.group];
      if (!g) {
        g = groups[t.group] = el('div', { class: 'dd' });
        var btn = el('button', { type: 'button', class: 'tab dd__btn', 'aria-haspopup': 'true', 'aria-expanded': 'false',
                                 'data-group': t.group });
        btn.appendChild(el('span', { class: 'dd__label' }, t.group));
        var arrow = el('span', { class: 'dd__arrow', 'aria-hidden': 'true' });
        arrow.appendChild(chevronSvg());
        btn.appendChild(arrow);
        btn.addEventListener('click', function (e) { e.stopPropagation(); toggleMenu(g); });
        btn.addEventListener('keydown', function (e) {
          if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
            e.preventDefault();
            toggleMenu(g, e.key === 'ArrowUp' ? 'last' : 'first', true);
          }
        });
        var menu = el('div', { class: 'dd__menu', role: 'menu' });
        menu.inert = true;
        menu.addEventListener('keydown', function (e) {
          var items = Array.prototype.slice.call(menu.querySelectorAll('.dd__item'));
          if (!items.length) return;
          var idx = items.indexOf(document.activeElement);
          if (e.key === 'ArrowDown') { e.preventDefault(); items[(idx + 1) % items.length].focus(); }
          else if (e.key === 'ArrowUp') { e.preventDefault(); items[(idx - 1 + items.length) % items.length].focus(); }
          else if (e.key === 'Home') { e.preventDefault(); items[0].focus(); }
          else if (e.key === 'End') { e.preventDefault(); items[items.length - 1].focus(); }
          else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); closeMenus(btn); }
          else if (e.key === 'Tab') { closeMenus(); }
        });
        g.appendChild(btn);
        g.appendChild(menu);
        host.appendChild(g);
      }
      var item = el('button', { type: 'button', class: 'dd__item', role: 'menuitemradio', 'data-id': t.id }, t.name);
      item.addEventListener('click', function (e) {
        var btn = g.querySelector('.dd__btn');
        closeMenus(e.detail === 0 ? btn : null);
        selectTemplate(t.id);
      });
      g.querySelector('.dd__menu').appendChild(item);
    });
    document.addEventListener('click', function () { closeMenus(); });
    document.addEventListener('keydown', function (e) {
      if (e.key !== 'Escape') return;
      var activeDd = document.activeElement && document.activeElement.closest && document.activeElement.closest('#templates .dd');
      var openBtn = activeDd && activeDd.querySelector('.dd__menu').classList.contains('is-open') ? activeDd.querySelector('.dd__btn') : null;
      closeMenus(openBtn);
    });
    box.hidden = meta.templates.length < 2;  // выбирать не из чего — полосу не показываем
    selectTemplate(meta.templates[0].id);
  }

  function toggleMenu(g, focusPos, forceOpen) {
    var menu = g.querySelector('.dd__menu');
    var open = forceOpen ? true : !menu.classList.contains('is-open');
    closeMenus();
    menu.classList.toggle('is-open', open);
    menu.inert = !open;
    g.querySelector('.dd__btn').setAttribute('aria-expanded', String(open));
    if (open) {
      menu.classList.remove('dd__menu--right');
      if (menu.getBoundingClientRect().right > window.innerWidth - 8) menu.classList.add('dd__menu--right');
      if (focusPos) {
        var items = menu.querySelectorAll('.dd__item');
        if (items.length) items[focusPos === 'last' ? items.length - 1 : 0].focus();
      }
    }
  }

  function closeMenus(restoreEl) {
    document.querySelectorAll('#templates .dd').forEach(function (g) {
      var menu = g.querySelector('.dd__menu');
      menu.classList.remove('is-open');
      menu.inert = true;
      g.querySelector('.dd__btn').setAttribute('aria-expanded', 'false');
    });
    if (restoreEl && typeof restoreEl.focus === 'function') restoreEl.focus();
  }

  // пропорции слайдов шаблона (4 / 3 или 16 / 9) — для плиток выбора
  function setRatio(r) { document.body.style.setProperty('--ratio', r || '4 / 3'); }

  function selectTemplate(id) {
    state.template = id;
    var t = currentTemplate();
    setRatio(t.ratio);
    document.querySelectorAll('#templates .tab[data-id]').forEach(function (b) {
      b.setAttribute('aria-pressed', String(b.getAttribute('data-id') === id));
    });
    // выпадающий список: выбран шаблон из него — кнопка в рамке и с его названием
    document.querySelectorAll('#templates .dd').forEach(function (g) {
      var btn = g.querySelector('.dd__btn'), group = btn.getAttribute('data-group'), on = t.group === group;
      btn.setAttribute('aria-pressed', String(on));
      btn.querySelector('.dd__label').textContent = on ? group + ' · ' + t.name : group;
      g.querySelectorAll('.dd__item').forEach(function (i) {
        i.setAttribute('aria-checked', String(i.getAttribute('data-id') === id));
      });
    });
    // индивидуальным шаблонам класс, номер урока и предмет не нужны: теги переносятся со старого титула
    ['row-grade', 'row-lesson', 'row-subject'].forEach(function (r) { $(r).hidden = !t.lesson; });
    if (!t.lesson) setLessonError('');
    var hasExams = Boolean(t.lesson && t.exams && t.exams.length);
    $('row-exam').hidden = !hasExams;
    var ebox = $('exams'); ebox.innerHTML = '';
    if (hasExams) {
      [''].concat(t.exams).forEach(function (ex) {
        var b = el('button', { type: 'button', 'data-exam': ex }, ex || 'Авто');
        b.addEventListener('click', function () { selectExam(ex); });
        ebox.appendChild(b);
      });
      selectExam(t.exams.indexOf(state.exam) >= 0 ? state.exam : '');
    } else {
      state.exam = '';
    }
    var box = $('grades'); box.innerHTML = '';
    t.grades.forEach(function (g) {
      var b = el('button', { type: 'button', 'data-grade': g, 'aria-label': g + ' класс' }, g);
      b.addEventListener('click', function () { selectGrade(g); });
      box.appendChild(b);
    });
    if (t.grades.length) selectGrade(t.grades.indexOf(state.grade) >= 0 ? state.grade : t.grades[0]);
    renderChoices();
  }

  // варианты слайдов шаблона (титул, прощание…): строка формы с миниатюрами на каждый.
  // Необязательный выбор (optional) начинается с плитки «Как в старой»: слайд останется из старой презентации;
  // выбор с "auto_label" — с плитки «По экзамену»: вариант подберётся сам (контакты ОГЭ / ЕГЭ)
  function renderChoices() {
    var t = currentTemplate(), rows = $('choice-rows');
    rows.innerHTML = ''; state.choices = {};
    var first = t.lesson ? (t.exams && t.exams.length ? 6 : 5) : 2;  // номера строк формы идут после «Файла» (и класса, урока, предмета, экзамена)
    t.choices.forEach(function (c, ci) {
      var row = el('div', { class: 'row' });
      var lab = el('div', { class: 'row__label mono muted' }, ('0' + (first + ci)).slice(-2));
      lab.appendChild(el('b', null, c.label));
      var body = el('div'), grid = el('div', { class: 'titles', role: 'radiogroup', 'aria-label': c.label });
      var zero = c.optional ? 'Как в старой' : c.auto_label;
      if (zero) {
        var old = el('button', { type: 'button', class: 'title-opt title-opt--old', role: 'radio', 'data-n': 0,
                                 'aria-label': c.label + ': ' + zero.toLowerCase() });
        old.appendChild(el('i', { class: 'mono' }, zero));
        old.addEventListener('click', function () { selectChoice(grid, c.key, 0); });
        grid.appendChild(old);
      }
      c.slides.forEach(function (n, i) {
        var b = el('button', { type: 'button', class: 'title-opt', role: 'radio', 'data-n': n,
                               'aria-label': c.label + ' ' + (i + 1) });
        b.appendChild(el('img', { src: 'thumbs/' + t.id + '/' + n + '.jpg?v=' + t.thumbs_v, alt: '', loading: 'lazy' }));
        b.appendChild(el('span', { class: 'mono' }, ('0' + (i + 1)).slice(-2)));
        b.addEventListener('click', function () { selectChoice(grid, c.key, n); });
        grid.appendChild(b);
      });
      body.appendChild(grid);
      if (c.hint) body.appendChild(el('p', { class: 'hint' }, c.hint));
      row.appendChild(lab); row.appendChild(body); rows.appendChild(row);
      selectChoice(grid, c.key, zero ? 0 : c.default);
    });
  }

  function selectChoice(grid, key, n) {
    if (n) state.choices[key] = n; else delete state.choices[key];
    grid.querySelectorAll('.title-opt').forEach(function (b) {
      b.setAttribute('aria-checked', String(+b.getAttribute('data-n') === n));
    });
  }

  function selectExam(ex) {
    state.exam = ex || '';
    document.querySelectorAll('#exams button').forEach(function (b) {
      b.setAttribute('aria-pressed', String(b.getAttribute('data-exam') === state.exam));
    });
  }

  function selectGrade(g) {
    state.grade = g;
    document.querySelectorAll('#grades button').forEach(function (b) {
      b.setAttribute('aria-pressed', String(b.getAttribute('data-grade') === g));
    });
    $('lesson-prefix').textContent = g + '.';
  }

  function sizeMb(n) { return (n / 1024 / 1024).toFixed(1).replace('.', ',') + NBSP + 'МБ'; }

  function setFieldError(inputEl, boxEl, errEl, msg, baseDescId) {
    errEl.textContent = msg || '';
    errEl.hidden = !msg;
    if (boxEl) boxEl.classList.toggle('is-invalid', Boolean(msg));
    if (msg) {
      inputEl.setAttribute('aria-invalid', 'true');
      inputEl.setAttribute('aria-describedby', errEl.id + (baseDescId ? ' ' + baseDescId : ''));
    } else {
      inputEl.removeAttribute('aria-invalid');
      if (baseDescId) inputEl.setAttribute('aria-describedby', baseDescId);
      else inputEl.removeAttribute('aria-describedby');
    }
  }

  function focusInvalid(inputEl, scrollEl) {
    var target = scrollEl || inputEl;
    if (target && target.scrollIntoView) target.scrollIntoView({ block: 'center', behavior: 'auto' });
    if (inputEl && inputEl.focus) {
      try { inputEl.focus({ preventScroll: true }); } catch (_) { inputEl.focus(); }
    }
  }

  function setFileError(msg) { setFieldError($('file'), $('drop'), $('file-error'), msg, 'drop-sub'); }
  function setLessonError(msg) { setFieldError($('lesson'), $('lesson-box'), $('lesson-error'), msg, 'lesson-hint'); }
  function setCleanFileError(msg) { setFieldError($('c-file'), $('c-drop'), $('c-file-error'), msg, 'c-drop-sub'); }

  function setFile(f) {
    formError('');
    setFileError('');
    if (!f) return;
    if (!/\.pptx$/i.test(f.name)) {
      setFileError('Нужен файл .pptx. Старый формат .ppt сначала пересохраните в .pptx.');
      focusInvalid($('file'), $('drop'));
      return;
    }
    if (f.size > meta.max_upload_mb * 1024 * 1024) {
      setFileError('Файл больше ' + meta.max_upload_mb + NBSP + 'МБ.');
      focusInvalid($('file'), $('drop'));
      return;
    }
    state.file = f;
    $('drop').classList.add('has-file');
    $('drop-main').textContent = f.name;
    $('drop-sub').textContent = sizeMb(f.size) + ' · нажмите, чтобы заменить';
    // «5.21 Религия….pptx», «Урок 9.23 Конституция….pptx» → класс и номер урока
    var m = /(?:^|\D)(\d{1,2})\.(\d{1,2})(?!\d)/.exec(f.name);
    if (m && currentTemplate().grades.indexOf(m[1]) >= 0) {
      selectGrade(m[1]);
      $('lesson').value = String(+m[2]);
      setLessonError('');
    }
    if (currentTemplate().exams && currentTemplate().exams.length) {
      var hits = currentTemplate().exams.filter(function (ex) {
        return new RegExp('(?:^|[^А-Яа-яЁёA-Za-z0-9])' + ex + '(?=$|[^А-Яа-яЁёA-Za-z0-9])', 'i').test(f.name);
      });
      if (hits.length === 1) selectExam(hits[0]);
    }
  }

  function dropHint() { return 'или нажмите, чтобы выбрать файл · до ' + meta.max_upload_mb + NBSP + 'МБ'; }
  function cleanDropHint() { return 'или нажмите, чтобы выбрать файл · до ' + meta.max_cleanup_mb + NBSP + 'МБ'; }

  function formError(msg) { $('form-error').textContent = msg; $('form-error').hidden = !msg; }
  function cleanError(msg) { $('c-error').textContent = msg; $('c-error').hidden = !msg; }

  function setCleanFile(f) {
    cleanError('');
    setCleanFileError('');
    if (!f) return;
    if (!/\.pptx$/i.test(f.name)) {
      setCleanFileError('Нужен файл .pptx. Старый формат .ppt сначала пересохраните в .pptx.');
      focusInvalid($('c-file'), $('c-drop'));
      return;
    }
    if (f.size > meta.max_cleanup_mb * 1024 * 1024) {
      setCleanFileError('Файл больше ' + meta.max_cleanup_mb + NBSP + 'МБ.');
      focusInvalid($('c-file'), $('c-drop'));
      return;
    }
    state.cleanFile = f;
    $('c-drop').classList.add('has-file');
    $('c-drop-main').textContent = f.name;
    $('c-drop-sub').textContent = sizeMb(f.size) + ' · нажмите, чтобы заменить';
  }

  function bindDrop(drop, input, onFile) {
    input.addEventListener('change', function () { onFile(input.files[0]); });
    ['dragenter', 'dragover'].forEach(function (t) {
      drop.addEventListener(t, function (e) { e.preventDefault(); drop.classList.add('is-over'); });
    });
    ['dragleave', 'drop'].forEach(function (t) {
      drop.addEventListener(t, function (e) { e.preventDefault(); drop.classList.remove('is-over'); });
    });
    drop.addEventListener('drop', function (e) { onFile(e.dataTransfer.files[0]); });
  }

  function bindForm() {
    bindDrop($('drop'), $('file'), setFile);
    $('lesson').addEventListener('input', function () {
      this.value = this.value.replace(/\D/g, '').slice(0, 2);
      if (this.value && +this.value >= 1) setLessonError('');
    });
    $('form').addEventListener('submit', function (e) { e.preventDefault(); submit(); });

    bindDrop($('c-drop'), $('c-file'), setCleanFile);
    $('c-form').addEventListener('submit', function (e) { e.preventDefault(); submitClean(); });
  }

  // ---------------------------------------------------------------- поток с Python
  // Запускается заранее, пока человек заполняет форму: Python и библиотеки (~15 МБ) успевают загрузиться
  function startWorker() {
    worker = new Worker('worker.js?v=' + meta.version, { type: 'module' });
    worker.onmessage = function (e) { onWorker(e.data); };
    worker.onerror = function (e) {
      console.error(e);
      workerFailed = true;  // поток не запустился (обрыв сети, старый браузер): при переносе попробуем ещё раз
      if (job) showError('Не удалось запустить конвертер в этом браузере. Обновите браузер (Chrome, Edge, Яндекс Браузер, ' +
                         'Safari, Firefox) или воспользуйтесь сайтом.', e.message || '');
    };
    worker.postMessage({ type: 'init', meta: { version: meta.version, packages: meta.packages, wheels: meta.wheels } });
  }

  function restartWorker() { if (worker) worker.terminate(); workerFailed = false; startWorker(); }

  function submit() {
    var n = $('lesson').value, t = currentTemplate(), lesson = '', firstInvalid = null;
    formError('');
    setFileError('');
    setLessonError('');
    if (!state.file) {
      setFileError('Выберите файл презентации.');
      firstInvalid = [$('file'), $('drop')];
    }
    if (t.lesson) {
      if (!n || +n < 1) {
        setLessonError('Укажите номер урока.');
        if (!firstInvalid) firstInvalid = [$('lesson'), $('lesson-box')];
      } else {
        lesson = state.grade + '.' + (+n);
      }
    }
    if (firstInvalid) { focusInvalid(firstInvalid[0], firstInvalid[1]); return; }
    job = { kind: 'convert', filename: state.file.name.normalize('NFC'), lesson: lesson };
    showProgress({ status: 'load' });
    if (workerFailed) restartWorker();
    worker.postMessage({ type: 'convert', file: state.file, template: state.template, lesson: lesson, choices: state.choices,
                         subject: t.lesson ? $('subject').value.trim() : '', exam: t.lesson && t.exams ? state.exam : '',
                         base: t.bases[t.lesson ? state.grade : ''] });
  }

  function submitClean() {
    cleanError('');
    setCleanFileError('');
    if (!state.cleanFile) {
      setCleanFileError('Выберите файл презентации.');
      focusInvalid($('c-file'), $('c-drop'));
      return;
    }
    var compress = $('c-compress').checked;
    job = { kind: 'clean', filename: state.cleanFile.name.normalize('NFC'), compress: compress };
    showProgress({ status: 'load' });
    if (workerFailed) restartWorker();
    worker.postMessage({ type: 'clean', file: state.cleanFile, compress: compress });
  }

  function onWorker(m) {
    if (m.status === 'ready') return;
    if (!job) return;
    if (m.status === 'done') {
      if (job.kind === 'clean') showCleanResult(m.result, m.file);
      else showResult(m.result, m.file);
      restartWorker();
      return;
    }
    if (m.status === 'error') {
      if (m.trace) console.error(m.trace);
      var memory = /memory|alloc/i.test(m.trace || '');
      showError(m.error || (memory
        ? 'Браузеру не хватило памяти на эту презентацию. Закройте лишние вкладки и попробуйте ещё раз или воспользуйтесь сайтом.'
        : 'Что-то пошло не так при обработке.'), m.trace);
      restartWorker();
      return;
    }
    showProgress(m);
  }

  // ---------------------------------------------------------------- ход работы
  function cleanStepsFor(compress) {
    return meta.clean_steps.filter(function (s) { return compress || s[0] !== 'shrink'; });
  }

  function showProgress(m) {
    show('progress');
    var isClean = job.kind === 'clean';
    $('p-file').textContent = (job.lesson ? 'Урок ' + job.lesson + ' · ' : '') + job.filename;
    var tail = isClean ? cleanStepsFor(job.compress) : meta.steps;
    var steps = [['load', isClean ? 'Загрузка модуля очистки' : 'Загрузка конвертера и шаблона']].concat(tail), now = 0, pct = 0.02;
    if (m.status === 'base') {
      $('p-status').textContent = 'Загрузка шаблона · ' + Math.round(m.pct * 100) + NBSP + '%';
      pct = 0.05 + 0.2 * m.pct;
    } else if (m.status === 'step') {
      now = steps.map(function (s) { return s[0]; }).indexOf(m.step);
      $('p-status').textContent = now >= 0 ? steps[now][1] : 'Обработка';
      pct = 0.25 + 0.75 * Math.max(now - 1, 0) / tail.length;
    } else {
      $('p-status').textContent = isClean ? 'Загрузка модуля очистки' : 'Загрузка конвертера';
    }
    $('p-sub').textContent = now === 0
      ? (isClean ? 'В первый раз загружается около 15' + NBSP + 'МБ. Потом браузер берёт их из своей памяти.'
                 : 'В первый раз это дольше: загружается около 65' + NBSP + 'МБ. Потом браузер берёт их из своей памяти.')
      : (isClean ? 'Обычно это занимает несколько секунд. Файл обрабатывается на вашем компьютере.'
                 : 'Обычно это занимает 1–3' + NBSP + 'минуты. Файл обрабатывается на вашем компьютере.');
    $('p-bar').style.transform = 'scaleX(' + Math.max(0, Math.min(1, pct)) + ')';
    var ol = $('p-steps'); ol.innerHTML = '';
    steps.forEach(function (s, i) {
      var li = el('li', { class: i < now ? 'is-done' : i === now ? 'is-now' : '' });
      li.appendChild(el('span', { class: 'mono' }, ('0' + (i + 1)).slice(-2)));
      li.appendChild(el('span', null, s[1]));
      li.appendChild(el('span', { class: 'mark', 'aria-hidden': 'true' }));
      ol.appendChild(li);
    });
  }

  function showError(msg, trace) {
    show('error');
    $('e-file').textContent = job ? (job.lesson ? 'Урок ' + job.lesson + ' · ' : '') + job.filename : '';
    $('e-message').textContent = msg;
    var c = $('e-contact'); c.innerHTML = '';
    if (meta.contact) {
      c.appendChild(document.createTextNode('Если ошибка повторяется, сообщите автору: '));
      var isMail = /@/.test(meta.contact) && !/^@/.test(meta.contact);
      c.appendChild(isMail ? el('a', { href: 'mailto:' + meta.contact }, meta.contact) : el('b', null, meta.contact));
    }
    // журнала, как на сайте, здесь нет — подробности для автора можно скопировать прямо со страницы
    $('e-details').hidden = !trace; $('e-trace').textContent = trace || '';
    job = null;
  }

  // ---------------------------------------------------------------- результат
  function capital(t) { return t.charAt(0).toUpperCase() + t.slice(1); }
  function fmtMb(v) { return String(v).replace('.', ',') + NBSP + 'МБ'; }

  function addStatRow(ul, label, val) {
    var li = el('li');
    li.appendChild(el('span', { class: 'muted' }, label));
    li.appendChild(el('span', { class: 'mono' }, val));
    ul.appendChild(li);
  }

  function showCleanResult(r, file) {
    show('clean-result');
    $('cr-meta').textContent = [r.slides + NBSP + 'сл.', fmtMb(r.size_before_mb) + ' → ' + fmtMb(r.size_after_mb)].join(' · ');
    $('cr-file').textContent = job.filename;
    if (downloadUrl) URL.revokeObjectURL(downloadUrl);
    downloadUrl = URL.createObjectURL(new Blob([file],
      { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }));
    $('cr-download').href = downloadUrl;
    $('cr-download').download = job.filename.replace(/\.pptx$/i, '') + '_очищенная.pptx';

    var sizeEl = $('cr-size');
    sizeEl.textContent = fmtMb(r.size_before_mb) + ' → ' + fmtMb(r.size_after_mb);
    if (r.saved_pct > 0) sizeEl.appendChild(el('span', { class: 'clean-badge mono' }, '−' + r.saved_pct + NBSP + '%'));

    if (r.compressed) {
      $('cr-size-note').textContent = 'После очистки макетов было ' + fmtMb(r.size_after_clean_mb) + ', затем дополнительно сжаты тяжёлые картинки.';
    } else if (r.layouts_removed === 0 && r.masters_removed === 0 && r.media_removed === 0 && r.media_deduplicated === 0) {
      $('cr-size-note').textContent = 'Лишних макетов и неиспользуемых картинок не нашлось — презентация уже аккуратная.';
    } else {
      $('cr-size-note').textContent = 'Качество картинок не менялось — удалены только лишние макеты, пустые шаблоны и дубли.';
    }

    var ul = $('cr-stats'); ul.innerHTML = '';
    addStatRow(ul, 'Шаблоны (образцы)', r.masters_before + ' → ' + r.masters_after + (r.masters_removed ? ' · −' + r.masters_removed : ''));
    addStatRow(ul, 'Макеты', r.layouts_before + ' → ' + r.layouts_after + (r.layouts_removed ? ' · −' + r.layouts_removed : ''));
    addStatRow(ul, 'Медиафайлы', r.media_before + ' → ' + r.media_after + (r.media_removed ? ' · −' + r.media_removed : ''));
    if (r.media_deduplicated) addStatRow(ul, 'Дубли картинок', 'объединено ' + r.media_deduplicated);
    addStatRow(ul, 'Слайды', r.slides + ' · без изменений');

    var note = $('cr-note');
    if (r.masters_after > 1) {
      note.textContent = 'В презентации осталось шаблонов: ' + r.masters_after +
        ' — на макетах каждого из них есть слайды, поэтому мы сохранили их, чтобы не потерялось оформление.';
      note.hidden = false;
    } else {
      note.hidden = true;
    }
    job = null;
  }

  function showResult(r, file) {
    show('result');
    $('r-meta').textContent = [r.template_name, r.subject, r.exam, r.lesson && 'урок ' + r.lesson, r.slides.length + NBSP + 'сл.',
      String(r.size_mb).replace('.', ',') + NBSP + 'МБ'].filter(Boolean).join(' · ');
    $('r-file').textContent = job.filename;
    if (downloadUrl) URL.revokeObjectURL(downloadUrl);
    downloadUrl = URL.createObjectURL(new Blob([file],
      { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }));
    $('r-download').href = downloadUrl;
    $('r-download').download = job.filename.replace(/\.pptx$/i, '') + '_новый.pptx';

    // превью нет — все замечания списком: сначала общие, потом по слайдам
    var notes = r.checks.concat(r.stickers.map(function (s) { return { slide: s.slide, text: 'стикер: ' + s.text }; }));
    notes.sort(function (a, b) { return (a.slide || 0) - (b.slide || 0); });
    var box = $('r-checks'); box.innerHTML = '';
    if (!notes.length) box.appendChild(el('p', { class: 'empty' }, 'Конвертер ничего не отметил.'));
    else {
      var ul = el('ul');
      notes.forEach(function (it) {
        var li = el('li');
        if (it.slide) li.appendChild(el('span', { class: 'slide-no' }, 'Слайд ' + it.slide));
        li.appendChild(document.createTextNode(capital(it.text)));
        ul.appendChild(li);
      });
      box.appendChild(ul);
    }

    var words = Object.keys(r.missing); box = $('r-words');
    box.innerHTML = '';
    if (!words.length) box.appendChild(el('p', { class: 'empty' }, 'Все слова из старой презентации на месте.'));
    else {
      box.appendChild(el('p', { class: 'words__lead' }, 'Эти слова есть в старой презентации, но не нашлись в новой:'));
      var w = el('div', { class: 'words' });
      words.forEach(function (k) { w.appendChild(el('span', null, r.missing[k] > 1 ? k + ' ×' + r.missing[k] : k)); });
      box.appendChild(w);
      box.appendChild(el('p', { class: 'muted words__note' },
        'Если это кнопки старого шаблона («Вернуться к навигации» и т. п.) или слова, разбитые в исходнике на части, — всё в порядке.'));
    }

    var list = $('r-manual'); list.innerHTML = '';
    meta.manual_checks.forEach(function (t) {
      var li = el('li'), lab = el('label');
      lab.appendChild(el('input', { type: 'checkbox' })); lab.appendChild(el('span', null, t));
      li.appendChild(lab); list.appendChild(li);
    });
    job = null;
  }

  // ---------------------------------------------------------------- запуск
  function reset() {
    job = null; state.file = null; state.cleanFile = null;
    $('file').value = ''; $('lesson').value = ''; $('subject').value = '';
    if (currentTemplate() && currentTemplate().exams) selectExam('');
    $('drop').classList.remove('has-file');
    $('drop-main').textContent = 'Перетащите .pptx сюда';
    $('drop-sub').textContent = dropHint();
    formError(''); setFileError(''); setLessonError('');
    $('c-file').value = '';
    $('c-drop').classList.remove('has-file');
    $('c-drop-main').textContent = 'Перетащите .pptx сюда';
    $('c-drop-sub').textContent = cleanDropHint();
    cleanError(''); setCleanFileError('');
    show(state.mode === 'clean' ? 'clean-form' : 'form');
  }

  function route() {
    if (job) return;
    if (location.hash === '#clean') { setMode('clean', false); show('clean-form'); }
    else { setMode('convert', false); show('form'); }
  }

  // страницу нельзя закрывать, пока идёт обработка: всё происходит в этой вкладке
  window.addEventListener('beforeunload', function (e) { if (job) { e.preventDefault(); e.returnValue = ''; } });

  fetch('meta.json', { cache: 'no-cache' }).then(function (r) { return r.json(); }).then(function (d) {
    meta = d;
    $('drop-sub').textContent = dropHint();
    $('c-drop-sub').textContent = cleanDropHint();
    meta.subjects.forEach(function (s) { $('subjects').appendChild(el('option', { value: s })); });
    renderTemplates(); bindForm();
    document.querySelectorAll('[data-mode]').forEach(function (b) {
      b.addEventListener('click', function () { setMode(b.getAttribute('data-mode'), true); });
    });
    document.querySelectorAll('[data-new]').forEach(function (b) { b.addEventListener('click', reset); });
    window.addEventListener('hashchange', route);
    route();
    startWorker();
  }).catch(function () { document.body.textContent = 'Страница не загрузилась. Обновите её; если не помогло — напишите автору.'; });
})();

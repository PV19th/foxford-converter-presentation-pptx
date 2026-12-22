// Конвертер презентаций: форма → загрузка → очередь → результат.
(function () {
  'use strict';
  var $ = function (id) { return document.getElementById(id); };
  var NBSP = '\u00A0';
  var meta = null;          // шаблоны, шаги, тексты памятки — с сервера
  var state = { mode: 'convert', template: null, grade: null, exam: '', file: null, choices: {}, cleanFile: null };
  var job = null;           // последнее состояние задачи
  var pollTimer = null;
  var slides = [];          // имена картинок слайдов результата
  var notesBySlide = {};    // номер слайда → замечания
  var viewerIndex = 0;
  var viewerTrigger = null;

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
    state.mode = mode === 'clean' ? 'clean' : 'convert';
    document.querySelectorAll('[data-mode]').forEach(function (b) {
      b.setAttribute('aria-pressed', String(b.getAttribute('data-mode') === state.mode));
    });
    $('templates').hidden = state.mode === 'clean' || meta.templates.length < 2;
    if (updateHash) {
      clearTimeout(pollTimer); job = null;
      history.replaceState(null, '', state.mode === 'clean' ? location.pathname + '#clean' : location.pathname);
      show(state.mode === 'clean' ? 'clean-form' : 'form');
    }
  }

  function api(method, url, body) {
    return fetch(url, { method: method, body: body, credentials: 'same-origin' }).then(function (r) {
      if (r.status === 401) { location.href = '/login'; throw new Error('auth'); }
      return r.json().then(function (d) { if (!r.ok) throw new Error(d.error || 'Ошибка сервера.'); return d; });
    });
  }

  // ---------------------------------------------------------------- форма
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

  // пропорции слайдов шаблона (4 / 3 или 16 / 9) — для плиток выбора и превью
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
        b.appendChild(el('img', { src: '/api/templates/' + t.id + '/thumbs/' + n + '.jpg?v=' + t.thumbs_v, alt: '' }));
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

  function submitClean() {
    cleanError('');
    setCleanFileError('');
    if (!state.cleanFile) {
      setCleanFileError('Выберите файл презентации.');
      focusInvalid($('c-file'), $('c-drop'));
      return;
    }
    var compress = $('c-compress').checked;
    var fd = new FormData();
    fd.append('file', state.cleanFile);
    fd.append('compress', compress ? 'true' : 'false');

    showProgress({ filename: state.cleanFile.name, kind: 'clean', compress: compress, status: 'upload' });
    var xhr = new XMLHttpRequest();
    xhr.open('POST', '/api/clean');
    xhr.upload.onprogress = function (e) {
      if (e.lengthComputable) showProgress({ filename: state.cleanFile.name, kind: 'clean', compress: compress, status: 'upload', pct: e.loaded / e.total });
    };
    xhr.onload = function () {
      var d = {}; try { d = JSON.parse(xhr.responseText); } catch (_) {}
      if (xhr.status === 401) { location.href = '/login'; return; }
      if (xhr.status !== 200) { show('clean-form'); cleanError(d.error || 'Не удалось загрузить файл.'); return; }
      location.hash = 'job=' + d.id;
    };
    xhr.onerror = function () { show('clean-form'); cleanError('Не удалось загрузить файл. Проверьте интернет и попробуйте ещё раз.'); };
    xhr.send(fd);
  }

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
    var fd = new FormData();
    fd.append('file', state.file); fd.append('template', state.template); fd.append('lesson', lesson);
    fd.append('choices', JSON.stringify(state.choices));
    fd.append('subject', t.lesson ? $('subject').value.trim() : '');
    fd.append('exam', t.lesson && t.exams ? state.exam : '');

    showProgress({ filename: state.file.name, lesson: lesson, status: 'upload' });
    var xhr = new XMLHttpRequest();
    xhr.open('POST', '/api/jobs');
    xhr.upload.onprogress = function (e) {
      if (e.lengthComputable) showProgress({ filename: state.file.name, lesson: lesson, status: 'upload', pct: e.loaded / e.total });
    };
    xhr.onload = function () {
      var d = {}; try { d = JSON.parse(xhr.responseText); } catch (_) {}
      if (xhr.status === 401) { location.href = '/login'; return; }
      if (xhr.status !== 200) { show('form'); formError(d.error || 'Не удалось загрузить файл.'); return; }
      location.hash = 'job=' + d.id;  // дальше — route() по событию hashchange
    };
    xhr.onerror = function () { show('form'); formError('Не удалось загрузить файл. Проверьте интернет и попробуйте ещё раз.'); };
    xhr.send(fd);
  }

  // ---------------------------------------------------------------- ход работы
  function cleanStepsFor(compress) {
    return meta.clean_steps.filter(function (s) { return compress || s[0] !== 'shrink'; });
  }

  function showProgress(j) {
    if (j.kind === 'clean') setMode('clean', false);
    else if (j.kind !== 'ai') setMode('convert', false);
    show('progress');
    $('p-file').textContent = (j.lesson ? 'Урок ' + j.lesson + ' · ' : '') + j.filename;
    var steps = j.kind === 'ai' ? meta.ai.steps : j.kind === 'clean' ? cleanStepsFor(j.compress) : meta.steps, now = -1, pct = 0;
    if (j.status === 'upload') {
      $('p-status').textContent = 'Загрузка файла' + (j.pct != null ? ' · ' + Math.round(j.pct * 100) + NBSP + '%' : '');
      $('p-sub').textContent = 'Не закрывайте страницу, пока файл загружается.';
      pct = (j.pct || 0) * 0.15;
    } else if (j.status === 'queued') {
      $('p-status').textContent = 'В очереди';
      $('p-sub').textContent = j.ahead
        ? 'Перед вами презентаций: ' + j.ahead + (j.kind === 'clean' ? '. Очистка обычно занимает несколько секунд.' : '. Обработка одной занимает около минуты.')
        : 'Сейчас начнём.';
      pct = 0.15;
    } else {
      now = steps.map(function (s) { return s[0]; }).indexOf(j.step);
      $('p-status').textContent = now >= 0 ? steps[now][1] : 'Обработка';
      $('p-sub').textContent = j.kind === 'ai' ? 'ИИ-доработка обычно занимает 1–3' + NBSP + 'минуты.'
        : j.kind === 'clean' ? 'Обычно это занимает несколько секунд.' : 'Обычно это занимает около минуты.';
      pct = 0.15 + 0.85 * Math.max(now, 0) / steps.length;
    }
    $('p-bar').style.transform = 'scaleX(' + Math.max(0, Math.min(1, pct)) + ')';
    var ol = $('p-steps'); ol.innerHTML = '';
    steps.forEach(function (s, i) {
      var li = el('li', { class: i < now ? 'is-done' : i === now ? 'is-now' : '' });
      li.appendChild(el('span', { class: 'mono' }, ('0' + (i + 1)).slice(-2)));
      li.appendChild(el('span', null, s[1]));
      li.appendChild(el('span', { class: 'mark', 'aria-hidden': 'true' }));
      ol.appendChild(li);
    });
    var waiting = j.status !== 'upload';
    $('p-note').textContent = waiting ? 'Можно закрыть страницу и вернуться по ссылке — результат хранится ' + hours() + '.' : '';
    $('copy-link').hidden = !waiting;
  }

  function hours() {
    var h = meta.ttl_hours;
    return h % 24 === 0 ? (h / 24 === 1 ? 'сутки' : h / 24 + NBSP + 'сут.') : h + NBSP + 'ч';
  }

  function poll(id) {
    clearTimeout(pollTimer);
    api('GET', '/api/jobs/' + id).then(function (j) {
      job = j;
      if (j.status === 'done') return j.kind === 'clean' ? showCleanResult(j) : showResult(j);
      if (j.status === 'error') {
        if (j.kind === 'clean') setMode('clean', false);
        return showError(j.error, j);
      }
      showProgress(j);
      pollTimer = setTimeout(function () { poll(id); }, 1500);
    }).catch(function (e) {
      if (e.message !== 'auth') showError(e.message);
    });
  }

  function showError(msg, j) {
    show('error');
    $('e-file').textContent = j ? (j.lesson ? 'Урок ' + j.lesson + ' · ' : '') + j.filename : '';
    $('e-message').textContent = msg;
    var c = $('e-contact'); c.innerHTML = '';
    if (meta.contact) {
      c.appendChild(document.createTextNode('Если ошибка повторяется, сообщите автору: '));
      var isMail = /@/.test(meta.contact) && !/^@/.test(meta.contact);
      c.appendChild(isMail ? el('a', { href: 'mailto:' + meta.contact }, meta.contact) : el('b', null, meta.contact));
    }
  }

  // ---------------------------------------------------------------- результат
  function slideButton(n) {
    var b = el('button', { type: 'button', class: 'slide-link' }, 'Слайд ' + n);
    b.addEventListener('click', function () { openViewer(n - 1); });
    return b;
  }

  function noteList(items, emptyText) {
    if (!items.length) return el('p', { class: 'empty' }, emptyText);
    var ul = el('ul');
    items.forEach(function (it) {
      var li = el('li');
      if (it.slide) li.appendChild(slideButton(it.slide));
      li.appendChild(document.createTextNode(it.slide ? it.text : it.text.charAt(0).toUpperCase() + it.text.slice(1)));
      ul.appendChild(li);
    });
    return ul;
  }

  function fmtMb(v) { return String(v).replace('.', ',') + NBSP + 'МБ'; }

  function addStatRow(ul, label, val) {
    var li = el('li');
    li.appendChild(el('span', { class: 'muted' }, label));
    li.appendChild(el('span', { class: 'mono' }, val));
    ul.appendChild(li);
  }

  function showCleanResult(j) {
    var r = j.result;
    setMode('clean', false);
    show('clean-result');
    $('cr-meta').textContent = [r.slides + NBSP + 'сл.', fmtMb(r.size_before_mb) + ' → ' + fmtMb(r.size_after_mb)].join(' · ');
    $('cr-file').textContent = j.filename;
    $('cr-download').href = '/api/jobs/' + j.id + '/download';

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
  }

  function showResult(j) {
    setMode('convert', false);
    var r = j.result;
    setRatio(r.ratio);
    show('result');
    $('r-meta').textContent = [r.template_name, r.subject, r.exam, r.lesson && 'урок ' + r.lesson,
      String(r.size_mb).replace('.', ',') + NBSP + 'МБ'].filter(Boolean).join(' · ');
    $('r-file').textContent = j.filename;
    $('r-download').href = '/api/jobs/' + j.id + '/download';

    notesBySlide = {};
    r.stickers.forEach(function (s) { (notesBySlide[s.slide] = notesBySlide[s.slide] || []).push('Стикер: ' + s.text); });
    r.checks.forEach(function (c) { (notesBySlide[c.slide] = notesBySlide[c.slide] || []).push(c.text); });
    if (r.ai) r.ai.slides.forEach(function (s) { (notesBySlide[s.slide] = notesBySlide[s.slide] || []).unshift('ИИ: ' + s.comment); });

    // ИИ-доработка: кнопка, если конвертер пометил слайды; после неё — что поправлено и версия без ИИ
    var todo = j.ai_slides || [];
    $('r-ai').hidden = !(r.ai || j.ai_error || todo.length);
    $('r-ai-start').hidden = !todo.length; $('r-ai-start').disabled = false;
    $('r-ai-start').textContent = 'Доработать с ИИ · ' + todo.length + NBSP + 'сл.';
    $('r-rules').hidden = !r.ai; $('r-rules').href = '/api/jobs/' + j.id + '/download?version=rules';
    $('r-ai-text').textContent = j.ai_error ? j.ai_error : r.ai
      ? 'ИИ поправил слайдов: ' + r.ai.slides.length + '. Что именно — под превью. Стоимость около ' + r.ai.cost_rub + NBSP + '₽.'
      : 'ИИ поправит раскладку слайдов, которые пометил конвертер: ' + todo.join(', ') + '. Текст не меняется. Около 1–3' + NBSP + 'минут.';

    // замечания к конкретным слайдам — под их превью; здесь — только общие
    var general = r.checks.filter(function (c) { return !c.slide; }), box = $('r-checks');
    box.replaceChildren(general.length ? noteList(general) : '');
    if (general.length < r.checks.length) box.appendChild(el('p', { class: 'empty' }, 'Замечания к слайдам — под их превью ниже.'));
    else if (!general.length) box.appendChild(el('p', { class: 'empty' }, 'Конвертер ничего не отметил.'));

    var words = Object.keys(r.missing), box = $('r-words');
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

    var ul = $('r-manual'); ul.innerHTML = '';
    meta.manual_checks.forEach(function (t) {
      var li = el('li'), lab = el('label');
      lab.appendChild(el('input', { type: 'checkbox' })); lab.appendChild(el('span', null, t));
      li.appendChild(lab); ul.appendChild(li);
    });

    slides = r.previews;
    var pv = j.finished ? '?v=' + Math.round(j.finished * 1000) : '';
    $('r-count').textContent = slides.length + NBSP + 'шт.';
    var grid = $('r-grid'); grid.innerHTML = '';
    slides.forEach(function (name, i) {
      var cell = el('div');
      var b = el('button', { type: 'button', class: 'thumb', 'aria-label': 'Слайд ' + (i + 1) });
      var frame = el('span', { class: 'thumb__frame' });
      frame.appendChild(el('img', { src: '/api/jobs/' + j.id + '/thumbs/' + name + pv, alt: '', loading: 'lazy' }));
      b.appendChild(frame);
      var cap = el('span', { class: 'thumb__cap mono' });
      cap.appendChild(el('span', null, ('0' + (i + 1)).slice(-2)));
      var n = notesBySlide[i + 1];
      if (n) cap.appendChild(el('span', { class: 'flag', title: n.join('\n') },
        n.some(function (t) { return /^Стикер/.test(t); }) ? 'стикер' : n.every(function (t) { return /^ИИ:/.test(t); }) ? 'ИИ' : 'проверить'));
      b.appendChild(cap);
      b.addEventListener('click', function () { openViewer(i); });
      cell.appendChild(b);
      if (n) {
        var ul = el('ul', { class: 'thumb__notes' });
        n.forEach(function (t) { ul.appendChild(el('li', null, t.charAt(0).toUpperCase() + t.slice(1))); });
        cell.appendChild(ul);
      }
      grid.appendChild(cell);
    });
  }

  // ---------------------------------------------------------------- просмотр слайда
  function openViewer(i) {
    var viewer = $('viewer');
    var opening = !viewer.classList.contains('is-open');
    if (opening) viewerTrigger = document.activeElement;
    viewerIndex = Math.max(0, Math.min(slides.length - 1, i));
    var pv = job && job.finished ? '?v=' + Math.round(job.finished * 1000) : '';
    $('v-img').src = '/api/jobs/' + job.id + '/slides/' + slides[viewerIndex] + pv;
    $('v-img').alt = 'Слайд ' + (viewerIndex + 1);
    $('v-title').textContent = 'Слайд ' + (viewerIndex + 1) + ' / ' + slides.length;
    $('v-notes').textContent = (notesBySlide[viewerIndex + 1] || []).join(' · ');
    $('v-prev').disabled = viewerIndex === 0;
    $('v-next').disabled = viewerIndex === slides.length - 1;
    if (opening) {
      viewer.inert = false;
      viewer.classList.add('is-open');
      document.body.style.overflow = 'hidden';
      $('v-close').focus();
    } else if (document.activeElement && document.activeElement.disabled) {
      $('v-close').focus();
    }
  }

  function closeViewer() {
    var viewer = $('viewer');
    viewer.classList.remove('is-open');
    viewer.inert = true;
    document.body.style.overflow = '';
    if (viewerTrigger && viewerTrigger.isConnected && typeof viewerTrigger.focus === 'function') viewerTrigger.focus();
    viewerTrigger = null;
  }

  function bindViewer() {
    $('v-close').addEventListener('click', closeViewer);
    $('v-prev').addEventListener('click', function () { openViewer(viewerIndex - 1); });
    $('v-next').addEventListener('click', function () { openViewer(viewerIndex + 1); });
    document.addEventListener('keydown', function (e) {
      if (!$('viewer').classList.contains('is-open')) return;
      if (e.key === 'Escape') { e.preventDefault(); closeViewer(); return; }
      if (e.key === 'ArrowLeft') { e.preventDefault(); openViewer(viewerIndex - 1); return; }
      if (e.key === 'ArrowRight') { e.preventDefault(); openViewer(viewerIndex + 1); return; }
      if (e.key === 'Tab') {
        var focusable = [$('v-close'), $('v-prev'), $('v-next')].filter(function (el) { return el && !el.disabled; });
        if (!focusable.length) return;
        var idx = focusable.indexOf(document.activeElement);
        e.preventDefault();
        if (e.shiftKey) focusable[idx <= 0 ? focusable.length - 1 : idx - 1].focus();
        else focusable[idx < 0 || idx >= focusable.length - 1 ? 0 : idx + 1].focus();
      }
    });
  }

  // ---------------------------------------------------------------- запуск
  function reset() {
    clearTimeout(pollTimer); job = null; state.file = null; state.cleanFile = null;
    history.replaceState(null, '', state.mode === 'clean' ? location.pathname + '#clean' : location.pathname);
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
    var m = /job=([0-9a-f]{32})/.exec(location.hash);
    if (m) return poll(m[1]);
    if (location.hash === '#clean') { setMode('clean', false); show('clean-form'); }
    else { setMode('convert', false); show('form'); }
  }

  api('GET', '/api/meta').then(function (d) {
    meta = d;
    $('drop-sub').textContent = dropHint();
    $('c-drop-sub').textContent = cleanDropHint();
    meta.subjects.forEach(function (s) { $('subjects').appendChild(el('option', { value: s })); });
    renderTemplates(); bindForm(); bindViewer();
    document.querySelectorAll('[data-mode]').forEach(function (b) {
      b.addEventListener('click', function () { setMode(b.getAttribute('data-mode'), true); });
    });
    document.querySelectorAll('[data-new]').forEach(function (b) { b.addEventListener('click', reset); });
    $('copy-link').addEventListener('click', function () {
      var b = this;
      navigator.clipboard.writeText(location.href).then(function () {
        b.textContent = 'Ссылка скопирована';
        setTimeout(function () { b.textContent = 'Скопировать ссылку на результат'; }, 2000);
      });
    });
    $('r-ai-start').addEventListener('click', function () {
      var b = this; b.disabled = true;
      api('POST', '/api/jobs/' + job.id + '/ai').then(function () { poll(job.id); })
        .catch(function (e) { b.disabled = false; $('r-ai-text').textContent = e.message; });
    });
    window.addEventListener('hashchange', route);
    route();
  }).catch(function (e) { if (e.message !== 'auth') document.body.textContent = 'Сайт временно недоступен.'; });
})();

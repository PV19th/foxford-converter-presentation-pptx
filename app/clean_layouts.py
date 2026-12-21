# -*- coding: utf-8 -*-
"""Безопасная очистка лишних макетов, пустых шаблонов и дублей медиа в .pptx.

Работает напрямую с OOXML (ZIP + lxml), не меняя сами слайды:
1. Находит все макеты (slideLayout) и шаблоны (slideMaster), реально используемые слайдами.
2. Удаляет неиспользуемые макеты и целиком пустые шаблоны (на макетах которых нет ни одного слайда).
3. По графу связей (.rels) удаляет «осиротевшие» файлы — лишние картинки (ppt/media/*), темы и т. п.
4. Объединяет побайтно одинаковые медиафайлы (SHA-256) с тем же расширением — без потерь качества.
5. По желанию сжимает оставшиеся тяжёлые картинки (converter/shrink.py), если файл всё ещё больше лимита.
6. Проверяет целостность полученного .pptx (число слайдов, цепочки слайд → макет → шаблон, ссылки).

Потоковое чтение/запись медиафайлов позволяет обрабатывать файлы до 200 МБ даже в браузере (Pyodide).

Запуск из командной строки:
    python3 -m app.clean_layouts исходник.pptx результат.pptx [--compress]
"""
import argparse, hashlib, json, logging, os, posixpath, shutil, sys, tempfile, zipfile
from pathlib import Path
from urllib.parse import quote, unquote
from lxml import etree

log = logging.getLogger('clean_layouts')

P_ = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
R_ = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'

TYPE_OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument'
TYPE_SLIDE_LAYOUT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout'
TYPE_SLIDE_MASTER = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster'

# уже сжатые форматы: запись без повторного пересжатия ускоряет работу в разы и экономит память в браузере
STORED_EXTS = frozenset({
    '.png', '.jpg', '.jpeg', '.gif', '.webp', '.jp2', '.wdp', '.hdp',
    '.mp4', '.m4a', '.m4v', '.mp3', '.mov', '.avi', '.wmv', '.webm',
    '.zip', '.gz', '.woff2',
})
CHUNK = 1024 * 1024
SIZE_LIMIT_MB = 50


class CleanupError(Exception):
    """Ошибка очистки, которую можно показать пользователю как есть."""


def _rels_path(part):
    if not part:
        return '_rels/.rels'
    d, f = posixpath.split(part)
    return posixpath.join(d, '_rels', f + '.rels') if d else '_rels/' + f + '.rels'


def _split_fragment(target):
    if '#' in target:
        base, frag = target.split('#', 1)
        return base, '#' + frag
    return target, ''


def _resolve_target(owner_part, target, names_exact, names_lower):
    """Относительная или корневая ссылка из .rels → реальное имя записи в ZIP (или None, если не найдено)."""
    base, _ = _split_fragment(target or '')
    if not base:
        return None
    base = unquote(base).replace('\\', '/')
    if base.startswith('/'):
        cand = posixpath.normpath(base.lstrip('/'))
    else:
        owner_dir = posixpath.dirname(owner_part)
        cand = posixpath.normpath(posixpath.join(owner_dir, base)) if owner_dir else posixpath.normpath(base)
    if cand in names_exact:
        return cand
    return names_lower.get(cand.lower())


def _rel_type_name(typ):
    return (typ or '').rsplit('/', 1)[-1]


def _make_rel_target(owner_part, target_part):
    owner_dir = posixpath.dirname(owner_part)
    rel = posixpath.relpath(target_part, owner_dir) if owner_dir else target_part
    # кодируем только небезопасные символы (пробелы и т. п.), сохраняя «/» и «..»
    return quote(rel, safe='/.-_~')


def _serialize_xml(root):
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def _sha256_entry(z, name):
    h = hashlib.sha256()
    with z.open(name, 'r') as f:
        while chunk := f.read(CHUNK):
            h.update(chunk)
    return h.hexdigest()


def _copy_entry(zin, zout, name):
    ext = posixpath.splitext(name)[1].lower()
    ctype = zipfile.ZIP_STORED if ext in STORED_EXTS else zipfile.ZIP_DEFLATED
    zi = zipfile.ZipInfo(name, date_time=zin.getinfo(name).date_time)
    zi.compress_type = ctype
    with zin.open(name, 'r') as src_f, zout.open(zi, 'w') as dst_f:
        while chunk := src_f.read(CHUNK):
            dst_f.write(chunk)


def _check_header(src):
    try:
        with open(src, 'rb') as f:
            head = f.read(8)
    except OSError:
        raise CleanupError('Не удалось прочитать файл презентации.')
    if head.startswith(b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'):
        raise CleanupError('Файл защищён паролем или сохранён в старом формате .ppt. '
                           'Снимите пароль или пересохраните презентацию в .pptx.')


def _parse_rels_bytes(data):
    try:
        return etree.fromstring(data)
    except etree.XMLSyntaxError:
        raise CleanupError('Повреждена внутренняя структура связей (.rels) в презентации.')


def _default_shrink(src, dst, limit_mb):
    from . import pipeline
    pipeline.run([sys.executable, 'shrink.py', str(src), str(dst), str(limit_mb)],
                 'сжатие', cwd=pipeline.CONVERTER)


def _verify_output(dst, expected_slides, pre_existing_broken):
    """Проверяет, что очищенный .pptx корректен: все слайды, макеты, шаблоны и ссылки на месте."""
    try:
        with zipfile.ZipFile(dst, 'r') as z:
            names = set(z.namelist())
            lower = {n.lower(): n for n in names}

            if '[Content_Types].xml' not in names or '_rels/.rels' not in names:
                raise CleanupError('Проверка не прошла: отсутствует структура пакета.')

            root_rels = etree.fromstring(z.read('_rels/.rels'))
            pres_part = None
            for r in root_rels:
                if _rel_type_name(r.get('Type')) == 'officeDocument':
                    pres_part = _resolve_target('', r.get('Target'), names, lower)
                    break
            if not pres_part or pres_part not in names:
                raise CleanupError('Проверка не прошла: не найден файл presentation.xml.')

            pres_xml = etree.fromstring(z.read(pres_part))
            pres_rels_part = _rels_path(pres_part)
            pres_rels = {}
            if pres_rels_part in names:
                for r in etree.fromstring(z.read(pres_rels_part)):
                    if r.get('TargetMode') == 'External':
                        continue
                    pres_rels[r.get('Id')] = (_rel_type_name(r.get('Type')),
                                              _resolve_target(pres_part, r.get('Target'), names, lower))

            sld_ids = [el.get(R_ + 'id') for el in pres_xml.findall('.//' + P_ + 'sldId')]
            if len(sld_ids) != expected_slides:
                raise CleanupError('Проверка не прошла: изменилось количество слайдов (%d → %d).'
                                   % (expected_slides, len(sld_ids)))

            mst_ids = [el.get(R_ + 'id') for el in pres_xml.findall('.//' + P_ + 'sldMasterId')]
            if not mst_ids:
                raise CleanupError('Проверка не прошла: в презентации не осталось ни одного шаблона.')
            valid_masters = set()
            for rid in mst_ids:
                item = pres_rels.get(rid)
                if not item or item[0] != 'slideMaster' or not item[1] or item[1] not in names:
                    raise CleanupError('Проверка не прошла: битая ссылка на шаблон в presentation.xml.')
                valid_masters.add(item[1])

            for idx, rid in enumerate(sld_ids, 1):
                item = pres_rels.get(rid)
                if not item or not item[1] or item[1] not in names:
                    raise CleanupError('Проверка не прошла: отсутствует слайд №%d.' % idx)
                sld_part = item[1]
                s_rels_part = _rels_path(sld_part)
                if s_rels_part not in names:
                    raise CleanupError('Проверка не прошла: отсутствуют связи слайда №%d.' % idx)
                lays = [_resolve_target(sld_part, r.get('Target'), names, lower)
                        for r in etree.fromstring(z.read(s_rels_part))
                        if r.get('TargetMode') != 'External' and _rel_type_name(r.get('Type')) == 'slideLayout']
                if len(lays) != 1 or not lays[0] or lays[0] not in names:
                    raise CleanupError('Проверка не прошла: потеряна связь слайда №%d с макетом.' % idx)
                l_rels_part = _rels_path(lays[0])
                if l_rels_part not in names:
                    raise CleanupError('Проверка не прошла: отсутствуют связи макета слайда №%d.' % idx)
                msts = [_resolve_target(lays[0], r.get('Target'), names, lower)
                        for r in etree.fromstring(z.read(l_rels_part))
                        if r.get('TargetMode') != 'External' and _rel_type_name(r.get('Type')) == 'slideMaster']
                if len(msts) != 1 or not msts[0] or msts[0] not in valid_masters:
                    raise CleanupError('Проверка не прошла: потеряна связь макета слайда №%d с шаблоном.' % idx)

            # проверяем, что мы не сломали ни одной внутренней ссылки в оставшихся .rels
            for n in names:
                if not n.endswith('.rels'):
                    continue
                if n == '_rels/.rels':
                    owner = ''
                else:
                    d, f = posixpath.split(n)
                    # d оканчивается на /_rels или равно _rels
                    parent_dir = '' if d == '_rels' else posixpath.dirname(d)
                    owner_name = f[:-5]  # без .rels
                    owner = posixpath.join(parent_dir, owner_name) if parent_dir else owner_name
                for r in etree.fromstring(z.read(n)):
                    if r.get('TargetMode') == 'External':
                        continue
                    raw_t = r.get('Target') or ''
                    if not raw_t or raw_t.startswith('#'):
                        continue
                    resolved = _resolve_target(owner, raw_t, names, lower)
                    if resolved is None and (n, raw_t) not in pre_existing_broken:
                        raise CleanupError('Проверка не прошла: появилась битая ссылка %s → %s.' % (n, raw_t))

            # проверяем [Content_Types].xml
            ct_xml = etree.fromstring(z.read('[Content_Types].xml'))
            for ov in ct_xml.findall('{%s}Override' % CT_NS):
                pn = unquote((ov.get('PartName') or '').lstrip('/'))
                if pn and pn not in names and pn.lower() not in lower:
                    raise CleanupError('Проверка не прошла: лишняя запись %s в [Content_Types].xml.' % pn)
    except CleanupError:
        raise
    except Exception as e:
        raise CleanupError('Проверка результата не удалась: %s' % e)


def clean_pptx(src, dst, *, deduplicate_media=True, compress=False, size_limit_mb=SIZE_LIMIT_MB,
               progress=None, run_shrink=None):
    """Очищает презентацию src → dst и возвращает словарь статистики."""
    src, dst = Path(src), Path(dst)
    progress = progress or (lambda _step: None)
    _check_header(src)
    size_before = src.stat().st_size

    progress('analyze')
    try:
        zin = zipfile.ZipFile(src, 'r')
    except zipfile.BadZipFile:
        raise CleanupError('Файл повреждён или не является презентацией .pptx.')

    with zin:
        orig_order = zin.namelist()
        names = set(orig_order)
        lower = {n.lower(): n for n in orig_order}

        if '[Content_Types].xml' not in names or '_rels/.rels' not in names:
            raise CleanupError('Это не корректный файл PowerPoint (.pptx).')

        # 1. Находим presentation.xml
        root_rels_xml = _parse_rels_bytes(zin.read('_rels/.rels'))
        pres_part = None
        for r in root_rels_xml:
            if r.get('TargetMode') != 'External' and _rel_type_name(r.get('Type')) == 'officeDocument':
                pres_part = _resolve_target('', r.get('Target'), names, lower)
                break
        if not pres_part or pres_part not in names:
            raise CleanupError('В файле не найдена структура презентации (presentation.xml).')

        pres_rels_part = _rels_path(pres_part)
        if pres_rels_part not in names:
            raise CleanupError('В файле отсутствуют связи презентации (presentation.xml.rels).')

        try:
            pres_xml = etree.fromstring(zin.read(pres_part))
        except etree.XMLSyntaxError:
            raise CleanupError('Повреждён файл presentation.xml внутри презентации.')
        pres_rels_xml = _parse_rels_bytes(zin.read(pres_rels_part))

        pres_rels_by_id = {}
        for r in pres_rels_xml:
            if r.get('TargetMode') == 'External':
                continue
            pres_rels_by_id[r.get('Id')] = (
                _rel_type_name(r.get('Type')),
                _resolve_target(pres_part, r.get('Target'), names, lower),
            )

        sld_ids = [el.get(R_ + 'id') for el in pres_xml.findall('.//' + P_ + 'sldId')]
        if not sld_ids:
            raise CleanupError('В презентации нет слайдов.')

        # считаем исходные шаблоны, макеты, темы и медиа
        master_els = pres_xml.findall('.//' + P_ + 'sldMasterId')
        all_masters = set()
        for el in master_els:
            item = pres_rels_by_id.get(el.get(R_ + 'id'))
            if item and item[0] == 'slideMaster' and item[1]:
                all_masters.add(item[1])
        all_masters |= {n for n in names if n.startswith('ppt/slideMasters/') and n.endswith('.xml')}
        all_layouts = {n for n in names if n.startswith('ppt/slideLayouts/') and n.endswith('.xml')}
        all_themes = {n for n in names if n.startswith('ppt/theme/') and n.endswith('.xml')}
        all_media = {n for n in names if n.lower().startswith('ppt/media/') and not n.endswith('/')}

        # 2. Строго определяем используемые слайдами макеты и шаблоны
        used_layouts = set()
        used_masters = set()
        slides_per_master = {}

        for idx, rid in enumerate(sld_ids, 1):
            item = pres_rels_by_id.get(rid)
            if not item or item[0] != 'slide' or not item[1] or item[1] not in names:
                raise CleanupError('Не удалось найти слайд №%d — файл оставлен без изменений.' % idx)
            sld_part = item[1]
            s_rels_part = _rels_path(sld_part)
            if s_rels_part not in names:
                raise CleanupError('У слайда №%d отсутствуют связи с макетом — файл оставлен без изменений.' % idx)
            s_rels_xml = _parse_rels_bytes(zin.read(s_rels_part))
            lay_targets = [
                _resolve_target(sld_part, r.get('Target'), names, lower)
                for r in s_rels_xml
                if r.get('TargetMode') != 'External' and _rel_type_name(r.get('Type')) == 'slideLayout'
            ]
            if len(lay_targets) != 1 or not lay_targets[0] or lay_targets[0] not in names:
                raise CleanupError('Не удалось безопасно определить макет слайда №%d — файл оставлен без изменений.' % idx)
            lay_part = lay_targets[0]

            l_rels_part = _rels_path(lay_part)
            if l_rels_part not in names:
                raise CleanupError('У макета слайда №%d отсутствуют связи с шаблоном — файл оставлен без изменений.' % idx)
            l_rels_xml = _parse_rels_bytes(zin.read(l_rels_part))
            mst_targets = [
                _resolve_target(lay_part, r.get('Target'), names, lower)
                for r in l_rels_xml
                if r.get('TargetMode') != 'External' and _rel_type_name(r.get('Type')) == 'slideMaster'
            ]
            if len(mst_targets) != 1 or not mst_targets[0] or mst_targets[0] not in names:
                raise CleanupError('Не удалось безопасно определить шаблон для макета слайда №%d — '
                                   'файл оставлен без изменений.' % idx)
            mst_part = mst_targets[0]

            used_layouts.add(lay_part)
            used_masters.add(mst_part)
            slides_per_master[mst_part] = slides_per_master.get(mst_part, 0) + 1

        if not used_layouts or not used_masters:
            raise CleanupError('Не удалось проверить используемые макеты — файл оставлен без изменений.')

        progress('clean')

        # 3. Чистим XML: presentation.xml (пустые шаблоны) и оставшиеся slideMaster*.xml (неиспользуемые макеты)
        modified_xml = {}   # zip_name → etree Element (сериализуем в конце)
        rels_cache = {}     # rels_part → etree Element (если уже распарсен/изменён)

        # 3a. Удаляем неиспользуемые slideMaster из presentation.xml и presentation.xml.rels
        removed_master_rids = set()
        for el in list(master_els):
            rid = el.get(R_ + 'id')
            item = pres_rels_by_id.get(rid)
            tgt = item[1] if item else None
            if tgt not in used_masters:
                el.getparent().remove(el)
                removed_master_rids.add(rid)

        for r in list(pres_rels_xml):
            if r.get('TargetMode') == 'External':
                continue
            rid = r.get('Id')
            if rid in removed_master_rids:
                pres_rels_xml.remove(r)
            elif _rel_type_name(r.get('Type')) == 'slideMaster':
                tgt = _resolve_target(pres_part, r.get('Target'), names, lower)
                if tgt not in used_masters:
                    pres_rels_xml.remove(r)

        modified_xml[pres_part] = pres_xml
        rels_cache[pres_rels_part] = pres_rels_xml

        # 3b. В каждом оставшемся slideMaster удаляем неиспользуемые slideLayout
        for mst_part in sorted(used_masters):
            try:
                mst_xml = etree.fromstring(zin.read(mst_part))
            except etree.XMLSyntaxError:
                raise CleanupError('Повреждён файл шаблона %s.' % mst_part)
            m_rels_part = _rels_path(mst_part)
            if m_rels_part not in names:
                raise CleanupError('Отсутствуют связи шаблона %s.' % mst_part)
            m_rels_xml = _parse_rels_bytes(zin.read(m_rels_part))

            m_rels_by_id = {}
            for r in m_rels_xml:
                if r.get('TargetMode') == 'External':
                    continue
                m_rels_by_id[r.get('Id')] = (
                    _rel_type_name(r.get('Type')),
                    _resolve_target(mst_part, r.get('Target'), names, lower),
                )

            removed_lay_rids = set()
            kept_lay_count = 0
            for el in list(mst_xml.findall('.//' + P_ + 'sldLayoutId')):
                rid = el.get(R_ + 'id')
                item = m_rels_by_id.get(rid)
                tgt = item[1] if item else None
                if tgt not in used_layouts:
                    el.getparent().remove(el)
                    removed_lay_rids.add(rid)
                else:
                    kept_lay_count += 1

            if kept_lay_count == 0:
                raise CleanupError('Нарушена согласованность шаблона %s — файл оставлен без изменений.' % mst_part)

            for r in list(m_rels_xml):
                if r.get('TargetMode') == 'External':
                    continue
                rid = r.get('Id')
                if rid in removed_lay_rids:
                    m_rels_xml.remove(r)
                elif _rel_type_name(r.get('Type')) == 'slideLayout':
                    tgt = _resolve_target(mst_part, r.get('Target'), names, lower)
                    if tgt not in used_layouts:
                        m_rels_xml.remove(r)

            modified_xml[mst_part] = mst_xml
            rels_cache[m_rels_part] = m_rels_xml

        # 4. Обход графа достижимости от _rels/.rels — всё недостижимое отбрасывается
        kept_parts = set()
        kept_rels = {}          # rels_part → owner_part
        pre_existing_broken = set()
        queue = ['']

        while queue:
            part = queue.pop()
            if part in kept_parts:
                continue
            kept_parts.add(part)
            rp = _rels_path(part)
            if rp not in names and rp not in rels_cache:
                continue
            kept_rels[rp] = part
            r_xml = rels_cache.get(rp)
            if r_xml is None:
                r_xml = _parse_rels_bytes(zin.read(rp))
                rels_cache[rp] = r_xml
            for r in r_xml:
                if r.get('TargetMode') == 'External':
                    continue
                raw_t = r.get('Target') or ''
                if not raw_t or raw_t.startswith('#'):
                    continue
                tgt = _resolve_target(part, raw_t, names, lower)
                if tgt is None:
                    pre_existing_broken.add((rp, raw_t))
                    continue
                if tgt not in kept_parts:
                    queue.append(tgt)

        kept_parts.discard('')
        final_entries = set(kept_parts) | set(kept_rels.keys()) | {'[Content_Types].xml'}

        reachable_media = sorted(n for n in kept_parts if n.lower().startswith('ppt/media/'))
        media_removed_unused = len(all_media) - len(reachable_media)

        # 5. Дедупликация одинаковых медиафайлов (SHA-256 + расширение)
        dup_map = {}  # duplicate_media_path → canonical_media_path
        if deduplicate_media and len(reachable_media) > 1:
            by_hash = {}
            for m in reachable_media:
                ext = posixpath.splitext(m)[1].lower()
                key = (ext, _sha256_entry(zin, m))
                if key in by_hash:
                    dup_map[m] = by_hash[key]
                else:
                    by_hash[key] = m

            if dup_map:
                # защищаемся от редкого случая ссылки с #фрагментом на дубль
                pinned_dups = set()
                for rp, owner in kept_rels.items():
                    for r in rels_cache[rp]:
                        if r.get('TargetMode') == 'External':
                            continue
                        raw_t = r.get('Target') or ''
                        _, frag = _split_fragment(raw_t)
                        if frag:
                            tgt = _resolve_target(owner, raw_t, names, lower)
                            if tgt in dup_map:
                                pinned_dups.add(tgt)
                for p in pinned_dups:
                    dup_map.pop(p, None)

                for rp, owner in kept_rels.items():
                    r_xml = rels_cache[rp]
                    changed = False
                    for r in r_xml:
                        if r.get('TargetMode') == 'External':
                            continue
                        raw_t = r.get('Target') or ''
                        tgt = _resolve_target(owner, raw_t, names, lower)
                        if tgt in dup_map:
                            r.set('Target', _make_rel_target(owner, dup_map[tgt]))
                            changed = True
                    if changed:
                        modified_xml[rp] = r_xml

                final_entries -= set(dup_map.keys())

        # фиксируем изменённые .rels (presentation.xml.rels, slideMaster*.rels)
        for rp in (pres_rels_part,) + tuple(_rels_path(m) for m in used_masters):
            if rp in rels_cache:
                modified_xml[rp] = rels_cache[rp]

        # 6. Чистим [Content_Types].xml от записей удалённых частей
        ct_xml = etree.fromstring(zin.read('[Content_Types].xml'))
        final_lower = {n.lower() for n in final_entries}
        for ov in list(ct_xml.findall('{%s}Override' % CT_NS)):
            pn = unquote((ov.get('PartName') or '').lstrip('/'))
            if pn and pn not in final_entries and pn.lower() not in final_lower:
                ov.getparent().remove(ov)
        modified_xml['[Content_Types].xml'] = ct_xml

        # 7. Потоковая запись очищенного архива
        dst.parent.mkdir(parents=True, exist_ok=True)
        tmp_out = dst.with_suffix('.cleaning.tmp')
        try:
            with zipfile.ZipFile(tmp_out, 'w', zipfile.ZIP_DEFLATED) as zout:
                # [Content_Types].xml всегда первым
                zout.writestr('[Content_Types].xml', _serialize_xml(modified_xml['[Content_Types].xml']),
                              compress_type=zipfile.ZIP_DEFLATED)
                for n in orig_order:
                    if n == '[Content_Types].xml' or n not in final_entries:
                        continue
                    if n in modified_xml:
                        zout.writestr(n, _serialize_xml(modified_xml[n]), compress_type=zipfile.ZIP_DEFLATED)
                    else:
                        _copy_entry(zin, zout, n)
            tmp_out.replace(dst)
        except Exception:
            tmp_out.unlink(missing_ok=True)
            raise

    # 8. Опциональное сжатие тяжёлых картинок (если файл всё ещё тяжелее лимита)
    size_after_clean = dst.stat().st_size
    compressed = False
    if compress and size_after_clean > size_limit_mb * 1_000_000:
        progress('shrink')
        shrink_fn = run_shrink or _default_shrink
        tmp_shrunk = dst.with_suffix('.shrunk.tmp')
        try:
            shrink_fn(dst, tmp_shrunk, size_limit_mb)
            if tmp_shrunk.exists() and tmp_shrunk.stat().st_size < size_after_clean:
                tmp_shrunk.replace(dst)
                compressed = True
            else:
                tmp_shrunk.unlink(missing_ok=True)
        except Exception:
            tmp_shrunk.unlink(missing_ok=True)
            raise

    # 9. Пост-проверка целостности
    progress('verify')
    try:
        _verify_output(dst, len(sld_ids), pre_existing_broken)
    except CleanupError:
        dst.unlink(missing_ok=True)
        raise

    size_after = dst.stat().st_size
    kept_themes = [n for n in final_entries if n.startswith('ppt/theme/') and n.endswith('.xml')]
    kept_media_after = [n for n in final_entries if n.lower().startswith('ppt/media/') and not n.endswith('/')]

    return {
        'slides': len(sld_ids),
        'size_before_mb': round(size_before / 1e6, 1),
        'size_after_mb': round(size_after / 1e6, 1),
        'size_after_clean_mb': round(size_after_clean / 1e6, 1),
        'saved_pct': max(0, round((1 - size_after / size_before) * 100)) if size_before else 0,
        'masters_before': len(all_masters),
        'masters_after': len(used_masters),
        'masters_removed': len(all_masters) - len(used_masters),
        'layouts_before': len(all_layouts),
        'layouts_after': len(used_layouts),
        'layouts_removed': len(all_layouts) - len(used_layouts),
        'media_before': len(all_media),
        'media_after': len(kept_media_after),
        'media_removed': media_removed_unused,
        'media_deduplicated': len(dup_map),
        'themes_before': len(all_themes),
        'themes_after': len(kept_themes),
        'compress_requested': bool(compress),
        'compressed': compressed,
    }


def main():
    ap = argparse.ArgumentParser(description='Удаление лишних макетов, пустых шаблонов и дублей медиа из .pptx')
    ap.add_argument('src', help='исходный файл .pptx')
    ap.add_argument('dst', help='куда сохранить очищенный .pptx')
    ap.add_argument('--compress', action='store_true', help='сжать тяжёлые картинки, если файл останется больше 50 МБ')
    ap.add_argument('--no-dedup', action='store_true', help='не объединять дубли одинаковых медиафайлов')
    a = ap.parse_args()
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s')
    try:
        res = clean_pptx(a.src, a.dst, deduplicate_media=not a.no_dedup, compress=a.compress,
                         progress=lambda s: log.info('шаг: %s', s))
    except CleanupError as e:
        print('ОШИБКА:', e, file=sys.stderr)
        sys.exit(1)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()

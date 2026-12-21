# -*- coding: utf-8 -*-
"""Тесты модуля app/clean_layouts.py: удаление макетов, пустых шаблонов, дублей медиа, сжатие и защита от ошибок."""
import io, tempfile, unittest, zipfile
from pathlib import Path
from lxml import etree
from PIL import Image

from app.clean_layouts import CleanupError, clean_pptx

P_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'


def _png_bytes(color, size=(64, 64)):
    buf = io.BytesIO()
    Image.new('RGB', size, color).save(buf, 'PNG')
    return buf.getvalue()


def _make_synthetic_pptx(path, *, broken_slide_layout=False):
    """Собирает синтетический .pptx:
    - 2 шаблона: master1 (используется 2 слайдами на layout1 и layout2, плюс лишний layout3 с тяжёлой картинкой)
                 master2 (полностью пустой — 0 слайдов, 2 макета, своя тема theme2 и картинка image_unused.png)
    - 2 побайтно одинаковые картинки (image_dup1.png на slide1, image_dup2.png на slide2)
    """
    dup_img = _png_bytes((249, 99, 0))
    unused_img = _png_bytes((10, 20, 30), size=(200, 200))
    master_img = _png_bytes((240, 240, 240))

    parts = {
        '[Content_Types].xml': f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="{CT_NS}">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout4.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/theme/theme2.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
</Types>''',
        '_rels/.rels': f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>''',
        'ppt/presentation.xml': f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="{P_NS}" xmlns:r="{R_NS}">
  <p:sldMasterIdLst>
    <p:sldMasterId id="2147483648" r:id="rId1"/>
    <p:sldMasterId id="2147483649" r:id="rId2"/>
  </p:sldMasterIdLst>
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId3"/>
    <p:sldId id="257" r:id="rId4"/>
  </p:sldIdLst>
</p:presentation>''',
        'ppt/_rels/presentation.xml.rels': f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
</Relationships>''',
        'ppt/slideMasters/slideMaster1.xml': f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:p="{P_NS}" xmlns:r="{R_NS}">
  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483650" r:id="rId1"/>
    <p:sldLayoutId id="2147483651" r:id="rId2"/>
    <p:sldLayoutId id="2147483652" r:id="rId3"/>
  </p:sldLayoutIdLst>
</p:sldMaster>''',
        'ppt/slideMasters/_rels/slideMaster1.xml.rels': f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/master_bg.png"/>
</Relationships>''',
        'ppt/slideMasters/slideMaster2.xml': f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:p="{P_NS}" xmlns:r="{R_NS}">
  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483660" r:id="rId1"/>
  </p:sldLayoutIdLst>
</p:sldMaster>''',
        'ppt/slideMasters/_rels/slideMaster2.xml.rels': f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout4.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/unused_master2.png"/>
</Relationships>''',
        'ppt/slideLayouts/slideLayout1.xml': f'<p:sldLayout xmlns:p="{P_NS}"/>',
        'ppt/slideLayouts/_rels/slideLayout1.xml.rels': f'''<Relationships xmlns="{REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>''',
        'ppt/slideLayouts/slideLayout2.xml': f'<p:sldLayout xmlns:p="{P_NS}"/>',
        'ppt/slideLayouts/_rels/slideLayout2.xml.rels': f'''<Relationships xmlns="{REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>''',
        'ppt/slideLayouts/slideLayout3.xml': f'<p:sldLayout xmlns:p="{P_NS}"/>',
        'ppt/slideLayouts/_rels/slideLayout3.xml.rels': f'''<Relationships xmlns="{REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/unused_layout3.png"/>
</Relationships>''',
        'ppt/slideLayouts/slideLayout4.xml': f'<p:sldLayout xmlns:p="{P_NS}"/>',
        'ppt/slideLayouts/_rels/slideLayout4.xml.rels': f'''<Relationships xmlns="{REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster2.xml"/>
</Relationships>''',
        'ppt/slides/slide1.xml': f'<p:sld xmlns:p="{P_NS}"/>',
        'ppt/slides/_rels/slide1.xml.rels': f'''<Relationships xmlns="{REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/{'missing.xml' if broken_slide_layout else 'slideLayout1.xml'}"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/dup1.png"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://foxford.ru" TargetMode="External"/>
</Relationships>''',
        'ppt/slides/slide2.xml': f'<p:sld xmlns:p="{P_NS}"/>',
        'ppt/slides/_rels/slide2.xml.rels': f'''<Relationships xmlns="{REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/dup2.png"/>
</Relationships>''',
        'ppt/theme/theme1.xml': '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>',
        'ppt/theme/theme2.xml': '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>',
        'ppt/media/dup1.png': dup_img,
        'ppt/media/dup2.png': dup_img,
        'ppt/media/master_bg.png': master_img,
        'ppt/media/unused_layout3.png': unused_img,
        'ppt/media/unused_master2.png': unused_img,
    }
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for k, v in parts.items():
            z.writestr(k, v.encode('utf8') if isinstance(v, str) else v)


class CleanLayoutsTest(unittest.TestCase):
    def test_removes_unused_master_layouts_media_and_dedups(self):
        with tempfile.TemporaryDirectory() as d:
            src, dst = Path(d) / 'in.pptx', Path(d) / 'out.pptx'
            _make_synthetic_pptx(src)
            steps = []
            res = clean_pptx(src, dst, progress=steps.append)

            self.assertEqual(steps, ['analyze', 'clean', 'verify'])
            self.assertEqual(res['slides'], 2)
            self.assertEqual(res['masters_before'], 2)
            self.assertEqual(res['masters_after'], 1)
            self.assertEqual(res['masters_removed'], 1)
            self.assertEqual(res['layouts_before'], 4)
            self.assertEqual(res['layouts_after'], 2)
            self.assertEqual(res['layouts_removed'], 2)
            self.assertEqual(res['media_before'], 5)
            self.assertEqual(res['media_removed'], 2)
            self.assertEqual(res['media_deduplicated'], 1)
            self.assertEqual(res['media_after'], 2)
            self.assertEqual(res['themes_before'], 2)
            self.assertEqual(res['themes_after'], 1)

            with zipfile.ZipFile(dst) as z:
                names = set(z.namelist())
                self.assertIn('ppt/slideMasters/slideMaster1.xml', names)
                self.assertNotIn('ppt/slideMasters/slideMaster2.xml', names)
                self.assertIn('ppt/slideLayouts/slideLayout1.xml', names)
                self.assertIn('ppt/slideLayouts/slideLayout2.xml', names)
                self.assertNotIn('ppt/slideLayouts/slideLayout3.xml', names)
                self.assertNotIn('ppt/slideLayouts/slideLayout4.xml', names)
                self.assertNotIn('ppt/theme/theme2.xml', names)
                self.assertNotIn('ppt/media/unused_layout3.png', names)
                self.assertNotIn('ppt/media/unused_master2.png', names)
                self.assertIn('ppt/media/dup1.png', names)
                self.assertNotIn('ppt/media/dup2.png', names)
                # slide2 теперь ссылается на dup1.png
                s2_rels = etree.fromstring(z.read('ppt/slides/_rels/slide2.xml.rels'))
                targets = [r.get('Target') for r in s2_rels]
                self.assertIn('../media/dup1.png', targets)
                # внешняя ссылка на slide1 сохранена
                s1_rels = etree.fromstring(z.read('ppt/slides/_rels/slide1.xml.rels'))
                self.assertTrue(any(r.get('Target') == 'https://foxford.ru' for r in s1_rels))

    def test_aborts_safely_on_broken_slide_layout(self):
        with tempfile.TemporaryDirectory() as d:
            src, dst = Path(d) / 'broken.pptx', Path(d) / 'out.pptx'
            _make_synthetic_pptx(src, broken_slide_layout=True)
            with self.assertRaises(CleanupError):
                clean_pptx(src, dst)
            self.assertFalse(dst.exists())

    def test_rejects_ole_or_bad_zip(self):
        with tempfile.TemporaryDirectory() as d:
            p1, p2, dst = Path(d) / 'old.ppt', Path(d) / 'bad.pptx', Path(d) / 'out.pptx'
            p1.write_bytes(b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1' + b'\x00' * 100)
            p2.write_bytes(b'not a zip')
            with self.assertRaises(CleanupError) as cm:
                clean_pptx(p1, dst)
            self.assertIn('паролем', str(cm.exception))
            with self.assertRaises(CleanupError):
                clean_pptx(p2, dst)

    def test_compress_flag_invokes_shrink_only_above_limit(self):
        with tempfile.TemporaryDirectory() as d:
            src, dst = Path(d) / 'in.pptx', Path(d) / 'out.pptx'
            _make_synthetic_pptx(src)
            called = []

            def fake_shrink(s, t, lim):
                called.append(lim)
                t.write_bytes(s.read_bytes())

            # файл маленький → shrink не вызывается
            res = clean_pptx(src, dst, compress=True, size_limit_mb=50, run_shrink=fake_shrink)
            self.assertEqual(called, [])
            self.assertFalse(res['compressed'])

            # лимит 0 МБ → shrink вызывается
            res2 = clean_pptx(src, dst, compress=True, size_limit_mb=0, run_shrink=fake_shrink)
            self.assertEqual(called, [0])


if __name__ == '__main__':
    unittest.main()

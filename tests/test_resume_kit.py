import contextlib
import hashlib
import io
import json
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import unittest
import zipfile
import zlib
from pathlib import Path
from unittest import mock
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parent.parent
SKILL_DIR = ROOT / 'skills' / 'resume-kit'
FORMAT_DIR = SKILL_DIR / 'modules' / 'resume-format'
sys.path.insert(0, str(FORMAT_DIR / 'scripts'))

import build_resume  # noqa: E402
from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402


def _make_png(path: Path, width: int, height: int, rgb=(40, 100, 140)):
    rows = b''.join(b'\x00' + (bytes(rgb) * width) for _ in range(height))

    def chunk(tag, data):
        return (
            struct.pack('>I', len(data))
            + tag
            + data
            + struct.pack('>I', zlib.crc32(tag + data) & 0xFFFFFFFF)
        )

    png = (
        b'\x89PNG\r\n\x1a\n'
        + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0))
        + chunk(b'IDAT', zlib.compress(rows))
        + chunk(b'IEND', b'')
    )
    path.write_bytes(png)


def _word_registered():
    if sys.platform != 'win32':
        return False
    import winreg
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r'Word.Application\CLSID'))
        return True
    except OSError:
        return False


def _has_pdf_exporter():
    if _word_registered():   # Windows라도 Word가 없으면(CI 등) 건너뛴다
        return 'word'
    if shutil.which('soffice') or shutil.which('libreoffice'):
        return 'libreoffice'
    for cand in (
        r'C:\Program Files\LibreOffice\program\soffice.exe',
        '/Applications/LibreOffice.app/Contents/MacOS/soffice',
    ):
        if Path(cand).exists():
            return 'libreoffice'
    return None


def _plain_env(**extra):
    """UTF-8 강제 설정을 뺀 환경. 켜 두면 한국어 Windows(cp949)에서만 나는 인코딩 오류가 가려진다."""
    env = {k: v for k, v in os.environ.items() if k not in ('PYTHONUTF8', 'PYTHONIOENCODING')}
    return {**env, **extra}


HEAD = '---\nname: 홍길동\nheadline: 백엔드 개발자\nphoto: 없음\n---\n'


def _build_doc(md, tmp, font='맑은 고딕'):
    meta, blocks = build_resume.parse(md)
    out = Path(tmp) / 'r.docx'
    order = build_resume.build(meta, blocks, out, build_resume.STYLE, Path(tmp), font=font)
    return Document(out), blocks, order


def _lint(md):
    return build_resume.lint(*build_resume.parse(md))


class BuildResumeTests(unittest.TestCase):
    def test_parse_quotes_and_entry(self):
        md = """---
name: "김테스트"
headline: '백엔드 개발자'
---

## 요약

- 핵심 `LOCAL FAST_FORWARD` 및 [블로그](https://example.com) 정리

## 학력

한국대학교 | 컴퓨터공학과 | 2018.03 ~ 2022.02
"""
        meta, blocks = build_resume.parse(md)
        self.assertEqual(meta['name'], '김테스트')
        self.assertEqual(meta['headline'], '백엔드 개발자')
        self.assertIn(('entry', ['한국대학교', '컴퓨터공학과', '2018.03 ~ 2022.02']), blocks)
        self.assertEqual(
            build_resume.plain('`LOCAL FAST_FORWARD` 및 [블로그](https://example.com) **3건**'),
            'LOCAL FAST_FORWARD 및 블로그 (https://example.com) 3건',
        )

    def test_docx_typography_photo_footer_bullets_rows_entries(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            square_png = tmp_path / 'square.png'
            tall_png = tmp_path / 'tall.png'
            _make_png(square_png, 200, 200)
            _make_png(tall_png, 200, 400)

            md = """---
name: "김테스트"
headline: 백엔드 개발자 | Java · Spring Boot
subline: 한빛소프트웨어  ·  대리  ·  2023.03 ~ 현재
contact: **전화** 010-1234-5678     **이메일** test@example.com     **GitHub** github.com/test-user
links: **블로그** https://blog.example.com
photo: square.png
---

## 요약

- Java 기반 백엔드 **3년차**, 핵심 기술 스택 정비
- 레거시 프로시저를 `LOCAL FAST_FORWARD` 커서로 개선

## 경력

### 한빛소프트웨어 | 백엔드 개발자 | 2023.03 ~ 현재

#### 자금 시스템 고도화

#### 프로젝트 A | 2024.01 ~ 2025.01
기술: Java, Spring Boot
링크: github.com/test-user/cli
- 첫 번째 불릿
- 두 번째 불릿

### 이전 회사 | 백엔드 개발자 | 2022.01 ~ 2023.02
- 이전 경력 불릿

## 기술 스택

백엔드 / 데이터베이스 :: Java, Spring Boot, SQL Server
환경 :: Git, Docker

## 학력

한국대학교 | 컴퓨터공학과 학사 | 2018.03 ~ 2022.02

## 자격

정보처리기사 | 2021.08
"""
            meta, blocks = build_resume.parse(md)
            docx_path = tmp_path / 'out.docx'
            build_resume.build(meta, blocks, docx_path, build_resume.STYLE, tmp_path)

            doc = Document(docx_path)
            # Normal autoSpaceDE/DN disabled & charcoal text color 1A1D21
            nppr = doc.styles['Normal'].element.pPr
            self.assertIsNotNone(nppr.find(qn('w:autoSpaceDE')))
            self.assertEqual(nppr.find(qn('w:autoSpaceDE')).get(qn('w:val')), '0')
            self.assertEqual(nppr.find(qn('w:autoSpaceDN')).get(qn('w:val')), '0')
            self.assertEqual(str(doc.styles['Normal'].font.color.rgb), '1A1D21')
            self.assertEqual(doc.styles['Heading 2'].font.size.pt, 12)
            self.assertEqual(str(doc.styles['Heading 2'].font.color.rgb), '111827')

            # Name quote stripped & Title has no quotes
            self.assertEqual(doc.paragraphs[0].text, '김테스트')

            # Contact paragraph uses 9pt, #2B3A45, NBSP after bold label, and clickable hyperlinks without underline
            contact_p = next(p for p in doc.paragraphs if '010-1234-5678' in ''.join(p._p.itertext()))
            self.assertIn('GitHub\u00a0github.com/test-user', ''.join(contact_p._p.itertext()))
            self.assertEqual(contact_p.runs[0].font.size.pt, 9)
            self.assertEqual(str(contact_p.runs[0].font.color.rgb), '2B3A45')
            hl_uris = [
                doc.part.rels[el.get(qn('r:id'))].target_ref
                for p in doc.paragraphs
                for el in p._p.findall(qn('w:hyperlink'))
            ]
            self.assertIn('mailto:test@example.com', hl_uris)
            self.assertIn('https://github.com/test-user', hl_uris)
            self.assertIn('https://blog.example.com', hl_uris)
            self.assertIn('https://github.com/test-user/cli', hl_uris)
            for u_el in doc.paragraphs[0]._p.getparent().xpath('.//w:hyperlink//w:u'):
                self.assertEqual(u_el.get(qn('w:val')), 'none')

            # 1st company has no top border; 2nd company has hairline #E2E8EE top border
            org1 = next(p for p in doc.paragraphs if p.text.startswith('한빛소프트웨어'))
            org2 = next(p for p in doc.paragraphs if p.text.startswith('이전 회사'))
            self.assertFalse(org1._p.xpath('./w:pPr/w:pBdr/w:top'))
            top_b = org2._p.xpath('./w:pPr/w:pBdr/w:top')
            self.assertTrue(top_b)
            self.assertEqual(top_b[0].get(qn('w:color')).upper(), 'E2E8EE')

            # Backticks stripped in body
            all_text = '\n'.join(p.text for p in doc.paragraphs)
            self.assertNotIn('`', all_text)
            self.assertIn('LOCAL FAST_FORWARD', all_text)

            # Group color is #2B3A45 (distinct from section accent #183C52)
            group_p = next(p for p in doc.paragraphs if p.text == '자금 시스템 고도화')
            self.assertEqual(str(group_p.runs[0].font.color.rgb), '2B3A45')

            # Bullets do NOT chain keep_with_next, while keep_together is True
            b1 = next(p for p in doc.paragraphs if p.text == '첫 번째 불릿')
            self.assertFalse(bool(b1.paragraph_format.keep_with_next))
            self.assertTrue(bool(b1.paragraph_format.keep_together))

            # Dynamic row tab stops expand for long label (> 2.4cm) and match within group
            r1 = next(p for p in doc.paragraphs if p.text.startswith('백엔드 / 데이터베이스'))
            r2 = next(p for p in doc.paragraphs if p.text.startswith('환경'))
            tab1 = r1.paragraph_format.tab_stops[0].position.cm
            tab2 = r2.paragraph_format.tab_stops[0].position.cm
            self.assertGreater(tab1, 2.4)
            self.assertAlmostEqual(tab1, tab2, places=2)

            # Entry has right-aligned tab stop
            edu_p = next(p for p in doc.paragraphs if p.text.startswith('한국대학교'))
            self.assertGreater(len(edu_p.paragraph_format.tab_stops), 0)

            # Photo 1:1 preserves square aspect ratio (extent cx == cy)
            with zipfile.ZipFile(docx_path) as z:
                xml_root = ET.fromstring(z.read('word/document.xml'))
                extents = xml_root.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent')
                self.assertEqual(len(extents), 1)
                self.assertEqual(extents[0].attrib['cx'], extents[0].attrib['cy'])

                # Muted grey bullet dot in numbering.xml
                num_xml = ET.fromstring(z.read('word/numbering.xml'))
                lvl70 = next(
                    ab for ab in num_xml.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}abstractNum')
                    if ab.get(qn('w:abstractNumId')) == '70'
                )
                b_col = lvl70.find('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}color')
                self.assertIsNotNone(b_col)
                self.assertEqual(b_col.get(qn('w:val')).upper(), '505760')

                # Footer: titlePg enabled, no fldSimple, uniform 8pt (sz=16) and grey 505760
                self.assertTrue(doc.sections[0].different_first_page_header_footer)
                footer_xml = ET.fromstring(z.read('word/footer1.xml'))
                fld_simples = footer_xml.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fldSimple')
                self.assertEqual(len(fld_simples), 0)
                rprs = footer_xml.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr')
                self.assertGreater(len(rprs), 4)
                for rpr in rprs:
                    sz = rpr.find(qn('w:sz'))
                    col = rpr.find(qn('w:color'))
                    self.assertIsNotNone(sz)
                    self.assertEqual(sz.get(qn('w:val')), '16')
                    self.assertIsNotNone(col)
                    self.assertEqual(col.get(qn('w:val')).upper(), '505760')

            # Tall 1:2 photo preserves 1:2 ratio within max height 3.6cm
            meta_tall, blocks_tall = build_resume.parse(md.replace('square.png', 'tall.png'))
            tall_docx = tmp_path / 'tall.docx'
            build_resume.build(meta_tall, blocks_tall, tall_docx, build_resume.STYLE, tmp_path)
            with zipfile.ZipFile(tall_docx) as z:
                xml_root = ET.fromstring(z.read('word/document.xml'))
                ext = xml_root.find('.//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent')
                cx, cy = int(ext.attrib['cx']), int(ext.attrib['cy'])
                self.assertAlmostEqual(cy / cx, 2.0, places=2)
                self.assertLessEqual(cy, int(3.6 * 360000) + 100)

    def test_resolve_font_priority_and_override(self):
        self.assertEqual(
            build_resume.resolve_font(None, {'notosanskr', 'malgungothic'}),
            ('Noto Sans KR', True, False),
        )
        self.assertEqual(
            build_resume.resolve_font('', {'pretendard', 'notosanskr'}),
            ('Pretendard', True, False),
        )
        self.assertEqual(
            build_resume.resolve_font(None, set()),
            ('맑은 고딕', True, False),
        )
        self.assertEqual(
            build_resume.resolve_font('맑은 고딕', {'pretendard', 'malgungothic'}),
            ('맑은 고딕', False, False),
        )
        self.assertEqual(
            build_resume.resolve_font(' 없는폰트 ', {'malgungothic'}),
            ('없는폰트', False, True),
        )

    def test_lint_ignores_blank_and_handles_hyphen_dates(self):
        md = """---
name: 홍길동
headline: 백엔드 개발자
---

## 경력

### 회사 A | 개발자 | 2024-03 ~ 현재
#### 일 1 | 2024-03 ~ 2025-01
- 작업

### 회사 B | 개발자 | {빈칸}
#### 일 2 | 2023-01 ~ 2024-02
- 작업
"""
        meta, blocks = build_resume.parse(md)
        notes = build_resume.lint(meta, blocks)
        self.assertEqual(notes, [])

    def test_pdf_template_and_section_order_no_false_positive(self):
        exporter = _has_pdf_exporter()
        if not exporter:
            self.skipTest('No PDF exporter (Word or LibreOffice) available')

        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            tpl_copy = tmp_path / 'resume.template.md'
            tpl_copy.write_text((FORMAT_DIR / 'templates' / 'resume.template.md').read_text(encoding='utf-8'), encoding='utf-8')
            meta, blocks = build_resume.parse(tpl_copy.read_text(encoding='utf-8'))
            docx_path = tmp_path / 'tpl.docx'
            pdf_path = tmp_path / 'tpl.pdf'
            order = build_resume.build(meta, blocks, docx_path, build_resume.STYLE, tmp_path)
            how = build_resume.export_pdf(docx_path, pdf_path, exporter)
            self.assertIn(how, ('Word', 'LibreOffice'))
            notes, bad = build_resume.check(pdf_path, blocks, order, tmp_path / '_render', meta)
            self.assertFalse(bad, f'Missing bullets: {notes}')
            self.assertIn('섹션 읽기 순서 정상', notes)
            page_count = int(notes[0].split()[1])
            if how == 'Word':
                self.assertEqual(page_count, 1, f'Template should fit 1 page in Word: {notes}')
                # Explicit Malgun Gothic fallback must also fit cleanly on 1 page
                mg_meta = {**meta, 'font': '맑은 고딕'}
                mg_docx = tmp_path / 'tpl_mg.docx'
                mg_pdf = tmp_path / 'tpl_mg.pdf'
                build_resume.build(mg_meta, blocks, mg_docx, build_resume.STYLE, tmp_path)
                build_resume.export_pdf(mg_docx, mg_pdf, exporter)
                mg_notes, mg_bad = build_resume.check(mg_pdf, blocks, order, None, mg_meta)
                self.assertFalse(mg_bad, mg_notes)
                self.assertEqual(int(mg_notes[0].split()[1]), 1, mg_notes)
            else:
                self.assertLessEqual(page_count, 2)

            # Summary mentioning "기술 스택" & "경력" must NOT trigger false positive order failure,
            # and PDF must contain real clickable link annotations + heading bookmarks (Word)
            edge_md = """---
name: 김테스트
headline: 백엔드 개발자
contact: **이메일** test@example.com
links: **GitHub** github.com/test-user
photo: 없음
---

## 요약

- Java 기반 백엔드, 핵심 기술 스택 정비 및 경력 요약

## 경력

### 한빛소프트웨어 | 백엔드 개발자 | 2023.03 ~ 현재
#### 프로젝트 A | 2024.01 ~ 2025.01
링크: https://github.com/test-user/cli
- 서비스 개발

## 기술 스택

주력 :: Java, Spring Boot

## 학력

한국대학교 | 컴퓨터공학과 | 2018.03 ~ 2022.02
"""
            em, eb = build_resume.parse(edge_md)
            ed_docx = tmp_path / 'edge.docx'
            ed_pdf = tmp_path / 'edge.pdf'
            ed_order = build_resume.build(em, eb, ed_docx, build_resume.STYLE, tmp_path)
            ed_how = build_resume.export_pdf(ed_docx, ed_pdf, exporter)
            ed_notes, ed_bad = build_resume.check(ed_pdf, eb, ed_order, None, em)
            self.assertFalse(ed_bad)
            self.assertIn('섹션 읽기 순서 정상', ed_notes)
            import pymupdf
            with pymupdf.open(ed_pdf) as pdf_doc:
                uris = [lk.get('uri', '') for pg in pdf_doc for lk in pg.get_links()]
                self.assertIn('mailto:test@example.com', uris)
                self.assertTrue(any('github.com/test-user' in u for u in uris), uris)
                if ed_how == 'Word':
                    self.assertGreaterEqual(len(pdf_doc.get_toc()), 4)


class RegressionTests(unittest.TestCase):
    """두 번째 검토(PR #1 이후)에서 찾은 문제와 그 전 검토에서 고친 것이 다시 깨지지 않게 한다."""

    def _pdf_with_lines(self, path, lines):
        import pymupdf
        doc = pymupdf.open()
        page = doc.new_page()
        for i, line in enumerate(lines):
            page.insert_text((72, 72 + 20 * i), line)
        doc.save(path)

    def test_section_order_check_detects_reversed_headings(self):
        with tempfile.TemporaryDirectory() as tmp:
            good, bad = Path(tmp) / 'good.pdf', Path(tmp) / 'bad.pdf'
            self._pdf_with_lines(good, ['Summary', 'text about Experience', 'Experience', 'body'])
            self._pdf_with_lines(bad, ['Experience', 'body', 'Summary', 'text'])
            notes, failed = build_resume.check(good, [], ['Summary', 'Experience'], None)
            self.assertFalse(failed, notes)
            self.assertIn('섹션 읽기 순서 정상', notes)
            notes, failed = build_resume.check(bad, [], ['Summary', 'Experience'], None)
            self.assertTrue(failed, notes)
            self.assertTrue(any(n.startswith('섹션 읽기 순서 이상') for n in notes), notes)

    def test_pipe_is_entry_only_in_list_sections(self):
        md = """---
name: 홍길동
headline: 백엔드
---
## 요약
Java | Python 개발자로 일함
## 학력
한국대학교 |
"""
        _, blocks = build_resume.parse(md)
        self.assertIn(('para', 'Java | Python 개발자로 일함'), blocks)
        self.assertIn(('entry', ['한국대학교']), blocks)

    def test_yaml_quotes_only_strip_outer_pair(self):
        meta, _ = build_resume.parse('---\nname: "홍길동"\nheadline: "고객" 만족 개선 "NPS"\n---\n')
        self.assertEqual(meta['name'], '홍길동')
        self.assertEqual(meta['headline'], '"고객" 만족 개선 "NPS"')

    def test_code_span_stars_are_not_bold_markers(self):
        self.assertEqual(build_resume.plain('`a**b` 와 **굵게**'), 'a**b 와 굵게')
        meta, blocks = build_resume.parse('---\nname: 홍\nheadline: h\n---\n## 요약\n- `x**y` 사용\n')
        self.assertFalse(any('짝이 맞지 않는' in n for n in build_resume.lint(meta, blocks)))

    def test_lint_warnings_fire_and_stay_quiet(self):
        md = """---
name: 홍길동
headline: 백엔드
---
## 경력
### A사 | 사원 | 2023.01 ~ 2023.05
#### 일1 | 2024.01 - 2024.03
- 매출 신장 20% 달성 **굵게
#### 일2 | | 2024.04 ~ 2024.06
- b
## 기타
신장: 175cm
"""
        meta, blocks = build_resume.parse(md)
        notes = ' '.join(build_resume.lint(meta, blocks))
        self.assertIn('기간 구분 기호가 섞임', notes)
        self.assertIn("'신장: 175cm'", notes)
        self.assertNotIn('매출 신장', notes.split('금지 항목')[1].split(']')[0] if '금지 항목' in notes else '')
        self.assertIn('짝이 맞지 않는', notes)
        self.assertIn('빈 칸이 있는 줄', notes)

    def test_long_row_label_moves_value_to_next_line(self):
        md = '---\nname: 홍\nheadline: h\nphoto: 없음\n---\n## 기술 스택\n아주아주아주긴분류이름입니다 :: Java\n짧음 :: SQL\n## 기타\n데이터·영상 :: SQLite\n웹·연동 :: MQTT\n'
        meta, blocks = build_resume.parse(md)
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / 'r.docx'
            build_resume.build(meta, blocks, out, build_resume.STYLE, Path(tmp))
            paras = [p for p in Document(out).paragraphs if 'Java' in p.text or 'SQL' in p.text]
            self.assertTrue(paras[0]._p.xpath('.//w:br'), '긴 라벨 줄은 값 앞에서 줄을 바꾼다')
            self.assertFalse(paras[1]._p.xpath('.//w:br'))
            # 칸 폭이 가장 긴 라벨에 맞춰진 경우(반올림 오차)에는 줄을 바꾸지 않는다
            p3 = [p for p in Document(out).paragraphs if 'SQLite' in p.text][0]
            self.assertFalse(p3._p.xpath('.//w:br'), '데이터·영상 라벨은 같은 줄에 값이 와야 함')

    def test_cli_bom_relative_path_and_file_escape(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / 'in.md'
            src.write_bytes('---\nname: 홍길동\nheadline: h\nfile: ../밖/x(최종)\nphoto: 없음\n---\n## 요약\n- a {빈칸}\n'
                            .encode('utf-8-sig'))
            r = subprocess.run([sys.executable, str(FORMAT_DIR / 'scripts' / 'build_resume.py'), 'in.md', '--pdf', 'none'],
                               cwd=tmp, capture_output=True, text=True, encoding='utf-8', errors='replace',
                               env=_plain_env())
            self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
            self.assertTrue((Path(tmp) / '밖x최종.docx').exists(), r.stdout)
            self.assertIn('빈칸 1곳', r.stdout)

    def test_locked_output_pdf_keeps_old_file_and_reports(self):
        with tempfile.TemporaryDirectory() as tmp:
            final = Path(tmp) / 'r.pdf'
            final.write_bytes(b'old')

            def fake_export(docx_path, pdf_path, how):
                pdf_path.write_bytes(b'new')
                return 'Word'
            with mock.patch.object(build_resume, '_export', fake_export), \
                    mock.patch.object(Path, 'replace', side_effect=PermissionError):
                how = build_resume.export_pdf(Path(tmp) / 'r.docx', final, 'word')
            self.assertNotIn(how, ('Word', 'LibreOffice'))
            self.assertIn('열려 있어', how)
            self.assertEqual(final.read_bytes(), b'old')
            self.assertFalse((Path(tmp) / 'r.building.pdf').exists())


class LinkTests(unittest.TestCase):
    """연락처·링크 줄의 URL·이메일이 맞는 대상으로 연결되는지(PR #3 이후 검토)."""

    def _uris(self, line):
        md = f'---\nname: 홍\nheadline: h\nphoto: 없음\ncontact: {line}\n---\n## 요약\n- a\n'
        meta, blocks = build_resume.parse(md)
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / 'r.docx'
            build_resume.build(meta, blocks, out, build_resume.STYLE, Path(tmp), font='맑은 고딕')
            doc = Document(out)
            rels = {r.rId: r.target_ref for r in doc.part.rels.values() if r.reltype.endswith('/hyperlink')}
            p = [p for p in doc.paragraphs if '홍' not in p.text and p._p.xpath('.//w:hyperlink')][0]
            return [(''.join(h.xpath('.//w:t/text()')), rels[h.get(qn('r:id'))]) for h in p._p.xpath('.//w:hyperlink')]

    def test_velog_at_path_is_web_link_not_mailto(self):
        self.assertEqual(self._uris('**블로그** velog.io/@example'), [('velog.io/@example', 'https://velog.io/@example')])

    def test_subdomain_site_keeps_full_host(self):
        self.assertEqual(self._uris('**블로그** myblog.tistory.com/12'),
                         [('myblog.tistory.com/12', 'https://myblog.tistory.com/12')])

    def test_email_without_korean_prefix_and_https_unchanged(self):
        self.assertEqual(
            self._uris('메일test.user@example.co.kr, https://github.com/example.'),
            [('test.user@example.co.kr', 'mailto:test.user@example.co.kr'),
             ('https://github.com/example', 'https://github.com/example')])


class FormatFixTests(unittest.TestCase):
    """빌더 점검(2026-12)에서 재현한 결함이 다시 나오지 않게 한다."""

    def _cli(self, tmp, md, *args, env=None, name='in.md'):
        (Path(tmp) / name).write_text(md, encoding='utf-8')
        return subprocess.run([sys.executable, str(FORMAT_DIR / 'scripts' / 'build_resume.py'), name, '--pdf', 'none', *args],
                              cwd=tmp, capture_output=True, text=True, encoding='utf-8', errors='replace',
                              env=env or _plain_env())

    # F1
    def test_long_title_moves_period_to_next_line(self):
        long_title = '고객사 통합 자금관리시스템 고도화 및 레거시 정산 프로시저 성능 개선과 배치 재설계 프로젝트'
        md = (HEAD + f'## 경력\n### {long_title} | 대리 | 2023.03 ~ 현재\n#### {long_title} | 2024.01 ~ 2025.01\n- a\n'
              '### 짧은 회사 | 대리 | 2021.01 ~ 2023.02\n#### 짧은 일 | 2022.01 ~ 2022.06\n- b\n'
              f'## 학력\n{long_title} | 2015.03 ~ 2021.02\n한국대학교 | 컴퓨터공학과 | 2015.03 ~ 2021.02\n')
        with tempfile.TemporaryDirectory() as tmp:
            doc, _, _ = _build_doc(md, tmp)
            rows = [p for p in doc.paragraphs if '\t' in p.text]
            self.assertEqual(len(rows), 6)
            for p in rows:
                self.assertEqual('\n\t' in p.text, p.text.startswith('고객사'), p.text)

    def test_period_stays_on_line_when_it_fits(self):
        # 설명이 보통 굵기라 실제로는 20pt 넘게 남는 학력 줄. 굵은 글자로 어림하면 일찍 내려간다
        fits = '가상대학교 스마트소프트웨어학과 | 학사학위 전공심화과정 재학 중(재직 병행·야간 수업) | 2026.03 ~ 2027.02(졸업 예정)'
        with tempfile.TemporaryDirectory() as tmp:
            doc, _, _ = _build_doc(HEAD + f'## 학력 및 교육\n{fits}\n', tmp, font='Noto Sans KR')
            self.assertNotIn('\n', doc.paragraphs[-1].text)
            # 경계: 본문 폭 493.2pt - 기간 77.0pt - 최소 간격 6pt = 제목 410pt. 한글 폭은 Noto 0.92em, 맑은 고딕 1em
            for font, last_fit in (('Noto Sans KR', 44), ('맑은 고딕', 41)):
                for n, broken in ((last_fit, False), (last_fit + 1, True)):
                    doc, _, _ = _build_doc(HEAD + f'## 프로젝트\n#### {"가" * n} | 2024.01 ~ 2025.01\n- a\n', tmp, font=font)
                    row = next(p.text for p in doc.paragraphs if '\t' in p.text)
                    self.assertEqual('\n' in row, broken, (font, n))

    def test_check_flags_text_past_right_margin(self):
        import pymupdf
        with tempfile.TemporaryDirectory() as tmp:
            for x, expected in ((100, False), (530, True)):   # A4 폭 595pt, 오른쪽 여백 시작 약 544pt
                path = Path(tmp) / f'{x}.pdf'
                doc = pymupdf.open()
                page = doc.new_page()
                page.insert_text((72, 72), 'Summary')
                page.insert_text((x, 100), '2024.01', fontsize=9)
                doc.save(path)
                notes, bad = build_resume.check(path, [], ['Summary'], None)
                self.assertEqual(bad, expected, notes)
                self.assertEqual(any('오른쪽 여백을 넘' in n for n in notes), expected, notes)

    # 점검 보강
    def test_check_reports_missing_heading_cells(self):
        import pymupdf
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / 'a.pdf'
            doc = pymupdf.open()
            page = doc.new_page()
            for i, line in enumerate(['Career', 'ACME 2023.01', 'Office 2024.01']):
                page.insert_text((72, 72 + 20 * i), line)
            doc.save(path)
            ok = [('org', ['ACME', '2023.01']), ('track', ['Office', '2024.01'])]
            notes, bad = build_resume.check(path, ok, ['Career'], None)
            self.assertFalse(bad, notes)
            notes, bad = build_resume.check(path, ok + [('entry', ['School', '2015.03'])], ['Career'], None)
            self.assertTrue(bad, notes)
            self.assertTrue(any('누락' in n and 'School' in n for n in notes), notes)

    # F2
    def test_cli_survives_cp949_console(self):
        with tempfile.TemporaryDirectory() as tmp:
            md = HEAD + '## 경력\n### A사 🚀 | 대리 | 2023.03 – 현재\n#### 일 | 2023.03 ~ 2024.01\n- 작업\n'
            r = self._cli(tmp, md, env=_plain_env(PYTHONIOENCODING='cp949'))
            self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
            self.assertIn("기간 구분 기호가 섞임 ['~', '–']", r.stdout)

    # F3
    def test_middle_cells_are_kept(self):
        md = HEAD + ('## 경력\n### A사 | 플랫폼본부 | 책임 | 2021.01 ~ 2023.02\n#### 정산 개선 | 정산팀 파견 | 2022.01 ~ 2022.06\n'
                     '기술: Java\n- a\n')
        with tempfile.TemporaryDirectory() as tmp:
            texts = [p.text for p in _build_doc(md, tmp)[0].paragraphs]
            self.assertIn('플랫폼본부 · 책임', texts)
            self.assertIn('정산팀 파견', texts)
            self.assertIn('정산 개선\t2022.01 ~ 2022.06', texts)

    # F4
    def test_markdown_link_never_drops_address(self):
        self.assertEqual(build_resume.plain('[깃허브](github.com/a/b)'), '깃허브 (github.com/a/b)')
        self.assertEqual(build_resume.plain('[메일](mailto:a@b.com)'), '메일 (a@b.com)')
        self.assertEqual(build_resume.plain('[a@b.com](mailto:a@b.com)'), 'a@b.com')
        self.assertEqual(build_resume.plain('[위키](https://e.org/A_(b)) 끝'), '위키 (https://e.org/A_(b)) 끝')

    # F5
    def test_placeholders_are_found_in_input_without_pdf(self):
        for text in ('[확인 필요: 월마감 대상 건수]', '[추정: 약 30건]', '**[추정]**', '[수치 확인 필요]'):
            self.assertTrue(any('자리표시가 남음' in n for n in _lint(HEAD + f'## 요약\n- 값 {text} 처리\n')), text)
        self.assertTrue(any('자리표시가 남음' in n for n in _lint(HEAD + '## 요약\n- 값 [확인 필요: 대상\n건수] 처리\n')))
        self.assertEqual(_lint(HEAD + '## 요약\n- [블로그](https://example.com) 추정치 계산\n'), [])
        with tempfile.TemporaryDirectory() as tmp:
            self.assertIn('자리표시가 남음', self._cli(tmp, HEAD + '## 요약\n- [확인 필요: 값]\n').stdout)

    # F6, R8
    def _links(self, text):
        return [(text[a:b], uri) for a, b, uri in build_resume.find_links(text)]

    def test_link_boundaries(self):
        def web(*names):
            return [(n, n if n.startswith('http') else f'https://{n}') for n in names]
        for text, expected in [
            ('https://velog.io/@example에서 확인', web('https://velog.io/@example')),
            ('github.com/a/b입니다.', web('github.com/a/b')),
            ('velog.io/@me/개발자-이력서', web('velog.io/@me/개발자-이력서')),
            ('velog.io/@me/모놀리식에서-msa로', web('velog.io/@me/모놀리식에서-msa로')),
            ('github.com/a·velog.io/@b|https://c.dev/d', web('github.com/a', 'velog.io/@b', 'https://c.dev/d')),
            ('<https://a.com/x>', web('https://a.com/x')),
            ('https://ko.wikipedia.org/wiki/자바_(언어) 참고', web('https://ko.wikipedia.org/wiki/자바_(언어)')),
            ('블로그 (https://a.com/x)', web('https://a.com/x')),
            ('github.com/a/b(개인)', web('github.com/a/b')),
            ('blog.naver.com/abc', web('blog.naver.com/abc')),
            ('www.example.com', web('www.example.com')),
            ('abc.github.io, my.vercel.app / my.web.app', web('abc.github.io', 'my.vercel.app', 'my.web.app')),
            ('GitHub.com/Abc GITHUB.COM/abc', web('GitHub.com/Abc', 'GITHUB.COM/abc')),
            ('portfolio.example.co.kr/ko', web('portfolio.example.co.kr/ko')),
            ('https://example.com/1만', web('https://example.com/1만')),
            ("'https://a.com/x' https://b.com/y→ https://c.com/z;https://d.com/w", web('https://a.com/x', 'https://b.com/y', 'https://c.com/z', 'https://d.com/w')),
        ]:
            self.assertEqual(self._links(text), expected, text)
        self.assertEqual(self._links('a.b@example.com'), [('a.b@example.com', 'mailto:a.b@example.com')])

    def test_tech_names_versions_and_files_are_not_links(self):
        for text in ('Node.js', 'Node.js/Express', 'ASP.NET', 'ASP.NET/Blazor', 'Vue.js, Next.js', 'Python 3.12', '3.12/3.13',
                     'resume.pdf', 'docs/resume.pdf', 'index.html/js', 'Microsoft.AspNetCore.App', 'CI/CD', 'v1.2.3', 'Socket.io', 'Draw.io/Figma'):
            self.assertEqual(self._links(text), [], text)

    def test_meta_line_links_only_labelled_or_known_sites(self):
        for text in ('기술: build.gradle/pom.xml, com.example.app, application.properties/yml', '기술: java.net/java.nio, draw.io/figma'):
            self.assertEqual(build_resume.meta_links(text), set(), text)
        self.assertEqual(build_resume.meta_links('기술: build.gradle/pom.xml · 링크: my.example.dev/a'), {'https://my.example.dev/a'})
        self.assertEqual(build_resume.meta_links('3인 팀 · github.com/a/b · https://c.dev/d'), {'https://github.com/a/b', 'https://c.dev/d'})

    def test_lint_link_end_date_format_and_glued_marker(self):
        head = '---\nname: 홍길동\nheadline: 개발자\nlinks: %s\n---\n## 경력\n### 가상회사 | 2024.01 ~ 현재\n%s\n'
        def notes(links, line):
            return ' '.join(build_resume.lint(*build_resume.parse(head % (links, line))))
        self.assertIn('한글이 붙은 주소', notes('velog.io/@me/java로', '- 작업'))
        self.assertNotIn('한글이 붙은 주소', notes('velog.io/@me/java', '- 작업'))
        self.assertNotIn('템플릿', notes('a.com/b', '- 날짜 형식을 YYYY-MM-DD로 통일'))
        self.assertIn('템플릿', notes('a.com/b', '#### 과제 | YYYY.MM ~ YYYY.MM'))
        self.assertIn('빈칸이 없어', notes('a.com/b', '-붙여 쓴 항목'))
        kinds = [k for k, _ in build_resume.parse(head % ('a.com/b', '- 상위\n  이어 쓴 줄\n  - 하위'))[1]]
        self.assertEqual(kinds[-1], 'subbullet')

    # F7
    def _exif_jpeg(self, path, orientation):
        import pymupdf
        pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 400, 300), False)
        pix.set_rect(pix.irect, (40, 100, 140))
        jpg = pix.tobytes('jpg')
        exif = (b'Exif\x00\x00' + b'MM\x00*\x00\x00\x00\x08' + struct.pack('>H', 1)
                + struct.pack('>HHIHH', 0x0112, 3, 1, orientation, 0) + b'\x00\x00\x00\x00')
        path.write_bytes(jpg[:2] + b'\xff\xe1' + struct.pack('>H', len(exif) + 2) + exif + jpg[2:])

    def test_phone_photo_exif_rotation_is_applied(self):
        ns_a = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
        with tempfile.TemporaryDirectory() as tmp:
            for orientation, rot, portrait in ((1, None, False), (3, '10800000', False), (6, '5400000', True), (8, '16200000', True)):
                self._exif_jpeg(Path(tmp) / 'p.jpg', orientation)
                doc, _, _ = _build_doc(HEAD.replace('없음', 'p.jpg') + '## 요약\n- a\n', tmp)
                xfrm = doc.element.body.find(f'.//{ns_a}xfrm')
                self.assertEqual(xfrm.get('rot'), rot)
                ext = xfrm.find(f'{ns_a}ext')
                w, h = int(ext.get('cx')), int(ext.get('cy'))
                self.assertAlmostEqual(w / h, 4 / 3, places=2)   # 돌리기 전 그림 비율은 그대로
                seen_w, seen_h = (h, w) if portrait else (w, h)
                self.assertLessEqual(seen_w, int(2.7 * 360000) + 2)
                self.assertLessEqual(seen_h, int(3.6 * 360000) + 2)

    # R1
    def test_star_plus_and_nested_bullets(self):
        md = HEAD + '## 요약\n* 별표 항목\n+ 더하기 항목\n- 상위\n  - 하위\n\t- 탭 하위\n- 다시 상위\n**굵은** 문장\n'
        _, blocks = build_resume.parse(md)
        self.assertEqual(blocks[1:], [('bullet', '별표 항목'), ('bullet', '더하기 항목'), ('bullet', '상위'),
                                      ('subbullet', '하위'), ('subbullet', '탭 하위'), ('bullet', '다시 상위'),
                                      ('para', '**굵은** 문장')])
        # 전체를 똑같이 들여쓴 목록은 하위가 아니다
        self.assertEqual(build_resume.parse(HEAD + '## 요약\n  - 가\n  - 나\n')[1][1:], [('bullet', '가'), ('bullet', '나')])
        with tempfile.TemporaryDirectory() as tmp:
            doc, _, _ = _build_doc(md, tmp)
            level = {p.text: p._p.pPr.numPr.ilvl.val for p in doc.paragraphs if p._p.pPr is not None and p._p.pPr.numPr is not None}
            self.assertEqual(level['상위'], 0)
            self.assertEqual(level['하위'], 1)

    def test_unknown_markdown_is_warned(self):
        for text in ('| 표 | 머리 |', '```java', '# 큰 제목', '##### 다섯 단계', '![그림](a.png)', '---'):
            self.assertTrue(any('지원하지 않는 마크다운' in n for n in _lint(HEAD + f'## 요약\n- a\n{text}\n')), text)
        self.assertTrue(any('지원하지 않는 마크다운' in n for n in _lint(HEAD + '## 자격\n| 기사 | 2021.08 |\n')))
        self.assertEqual(_lint(HEAD + '## 요약\n- a\n#백엔드 개발자\nJava | Python\n'), [])

    # R2
    def test_headline_and_section_title_inline_marks(self):
        md = '---\nname: 홍\nheadline: 백엔드 **개발자** `Java` {빈칸}\nphoto: 없음\n---\n## 핵심 **성과** `A`\n- a\n'
        with tempfile.TemporaryDirectory() as tmp:
            doc, _, order = _build_doc(md, tmp)
            head = doc.paragraphs[1]
            self.assertEqual(head.text.replace('\u00a0', ''), '백엔드 개발자 Java ')
            self.assertTrue(any(r.underline for r in head.runs))
            self.assertEqual(doc.paragraphs[2].text, '핵심 성과 A')
            self.assertEqual(order, ['핵심 성과 A'])
            self.assertEqual(doc.core_properties.subject, '백엔드 개발자 Java ')

    # R3
    def test_banned_items_no_false_positive(self):
        for text in ('기본적인 모니터링', '근본적 원인', '쿠키 256바이트', '쿠키 175', 'Redis 키 300개', 'Redis 키 150개', '매출 신장 150%', '써 본적이 있음'):
            self.assertFalse(any('금지 항목' in n for n in _lint(HEAD + f'## 요약\n- {text}\n')), text)
        for text in ('키: 175', '키 175cm', '신장 : 180 cm', '본적: 서울', '체중: 70', '혼인 여부'):
            self.assertTrue(any('금지 항목' in n for n in _lint(HEAD + f'## 요약\n- {text}\n')), text)

    # R4
    def test_blank_period_is_allowed(self):
        md = HEAD + '## 경력\n### A사 | 대리 | 2023.03 ~ 현재\n#### 기간 없는 일 |\n- a\n#### 기간 있는 일 | 2024.01 ~ 2024.06\n- b\n'
        self.assertEqual(_lint(md), [])
        with tempfile.TemporaryDirectory() as tmp:
            self.assertIn('기간 없는 일', [p.text for p in _build_doc(md, tmp)[0].paragraphs])

    # R5
    def test_empty_section_and_template_text_are_warned(self):
        notes = _lint(HEAD + '## 수상\n## 요약\n- a\n## 자격\n')
        self.assertTrue(any('빈 섹션' in n and '수상' in n and '자격' in n and '요약' not in n for n in notes), notes)
        for text in ('- ...', '기술: ...', '#### 일 | YYYY.MM ~ 현재\n- a', '- 경력 N년차'):
            self.assertTrue(any('템플릿 문구' in n for n in _lint(HEAD + f'## 경력\n{text}\n')), text)
        self.assertEqual(_lint(HEAD + '## 요약\n- 로딩 중... 표시를 개선\n'), [])

    # R6
    def test_locked_docx_and_webp_exit_2_with_one_line(self):
        with tempfile.TemporaryDirectory() as tmp:
            (Path(tmp) / 'p.webp').write_bytes(b'RIFF\x1a\x00\x00\x00WEBPVP8 ' + b'\x00' * 20)
            r = self._cli(tmp, HEAD.replace('없음', 'p.webp') + '## 요약\n- a\n')
            self.assertEqual(r.returncode, 2, r.stdout + r.stderr)
            self.assertNotIn('Traceback', r.stderr)
            self.assertIn('JPG', r.stderr)
            (Path(tmp) / 'cp949.md').write_bytes(HEAD.encode('cp949'))
            r = subprocess.run([sys.executable, str(FORMAT_DIR / 'scripts' / 'build_resume.py'), 'cp949.md', '--pdf', 'none'],
                               cwd=tmp, capture_output=True, text=True, encoding='utf-8', errors='replace', env=_plain_env())
            self.assertEqual(r.returncode, 2, r.stderr)
            self.assertIn('UTF-8로 저장', r.stderr)
            (Path(tmp) / '홍길동_이력서.docx').mkdir()   # 열린 파일처럼 쓰기를 막는다
            if sys.platform == 'win32':   # 폴더에 쓰면 PermissionError(다른 OS는 IsADirectoryError)
                r = self._cli(tmp, HEAD + '## 요약\n- a\n')
                self.assertEqual(r.returncode, 2, r.stdout + r.stderr)
                self.assertNotIn('Traceback', r.stderr)
                self.assertIn('열려 있', r.stderr)

    # R7
    def test_file_name_extension_is_not_doubled(self):
        with tempfile.TemporaryDirectory() as tmp:
            for value in ('홍길동_이력서.pdf', '홍길동_이력서.DOCX'):
                r = self._cli(tmp, HEAD.replace('photo:', f'file: {value}\nphoto:') + '## 요약\n- a\n')
                self.assertEqual(r.returncode, 0, r.stderr)
                self.assertEqual([p.name for p in Path(tmp).glob('*.docx')], ['홍길동_이력서.docx'])

    # R9
    def test_font_match_is_exact(self):
        self.assertEqual(build_resume.resolve_font(None, {'nanumgothiccoding'}), ('맑은 고딕', True, False))
        self.assertEqual(build_resume.resolve_font('NanumGothic', {'nanumgothiccoding'}), ('NanumGothic', False, True))
        self.assertEqual(build_resume.resolve_font(None, {'pretendardvariable', 'malgungothic'}), ('Pretendard Variable', True, False))
        self.assertEqual(build_resume.font_names('Pretendard Regular'), {'pretendardregular', 'pretendard'})
        self.assertEqual(build_resume.font_names('Gulim & GulimChe'), {'gulim', 'gulimche'})
        self.assertEqual(build_resume.font_names('NotoSansKR-VF'), {'notosanskrvf', 'notosanskr'})

    # D
    def test_paragraph_properties_follow_schema_order(self):
        order = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers',
                 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE',
                 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents',
                 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle',
                 'rPr', 'sectPr', 'pPrChange']
        md = (FORMAT_DIR / 'templates' / 'resume.template.md').read_text(encoding='utf-8')
        with tempfile.TemporaryDirectory() as tmp:
            doc, _, _ = _build_doc(md, tmp)
            for root in (doc.element, doc.styles.element):
                for ppr in root.iter(qn('w:pPr')):
                    names = [el.tag.split('}')[1] for el in ppr]
                    self.assertEqual(names, sorted(names, key=order.index))

    def test_rendered_long_titles_sub_bullets_and_photo(self):
        exporter = _has_pdf_exporter()
        if not exporter:
            self.skipTest('No PDF exporter (Word or LibreOffice) available')
        title = '가나다라마바사아자차카타파하' * 4
        rows = ''.join(f'#### {title[:n]} | 2024.01 ~ 2025.01\n- 작업\n  - 하위\n' for n in range(34, 56, 2))
        orgs = ''.join(f'### {title[:n]} | 본부 | 대리 | 2024.01 ~ 2025.01\n- 작업\n' for n in range(30, 46, 3))
        edu = ''.join(f'{title[:n]} | 2024.01 ~ 2025.01\n' for n in range(36, 56, 3))
        with tempfile.TemporaryDirectory() as tmp:
            self._exif_jpeg(Path(tmp) / 'p.jpg', 6)
            _, blocks, order = _build_doc(HEAD.replace('없음', 'p.jpg') + f'## 경력\n### A사 | 대리 | 2023.03 ~ 현재\n{rows}{orgs}## 학력\n{edu}', tmp)
            pdf = Path(tmp) / 'r.pdf'
            how = build_resume.export_pdf(Path(tmp) / 'r.docx', pdf, exporter)
            self.assertIn(how, ('Word', 'LibreOffice'))
            notes, bad = build_resume.check(pdf, blocks, order, None)
            self.assertFalse(bad, notes)
            import pymupdf
            with pymupdf.open(pdf) as doc:
                x0, y0, x1, y1 = doc[0].get_image_info()[0]['bbox']
                self.assertGreater(y1 - y0, x1 - x0)   # 세로로 섰다
                if how == 'Word':
                    self.assertLess(abs(x1 - (doc[0].rect.width - 1.8 / 2.54 * 72)), 3)


@unittest.skipUnless(sys.platform == 'win32' and shutil.which('powershell'), 'Windows PowerShell 필요')
class WordExportScriptTests(unittest.TestCase):
    """실제 Word를 띄우지 않고, 가짜 Word·프로세스 목록으로 남의 Word를 건드리지 않는지 확인한다."""

    HARNESS = r"""
param([string]$Script,[string]$Before,[string]$After,[int]$UserDocs=0,[string]$Visible='0',[int]$HiddenDocs=0,[string]$Fail='',[int]$Protected=0,[int]$UserProtected=0)
[Console]::OutputEncoding=[Text.Encoding]::UTF8
$global:calls=New-Object System.Collections.ArrayList
$global:started=$false
$global:docs=[pscustomobject]@{Count=[int]($Visible -eq '1')+$HiddenDocs}
$global:docs | Add-Member ScriptMethod Open { [void]$global:calls.Add("open:$($args.Count):$($args[3])"); $global:docs.Count=1
  $d=[pscustomobject]@{}
  $d | Add-Member ScriptMethod Repaginate {}
  $d | Add-Member ScriptMethod ComputeStatistics { 1 }
  $d | Add-Member ScriptMethod ExportAsFixedFormat {}
  $d | Add-Member ScriptMethod Close { $global:docs.Count=$UserDocs; $global:fake.ProtectedViewWindows.Count=$UserProtected; if ($Fail -eq 'count') { $global:fake.Documents | Add-Member ScriptProperty Count { throw 'no answer' } -Force } [void]$global:calls.Add('close') }
  $d }
$global:fake=[pscustomobject]@{Visible=($Visible -eq '1');DisplayAlerts=-1;Documents=$global:docs;ProtectedViewWindows=[pscustomobject]@{Count=$Protected}}
$global:fake | Add-Member ScriptMethod Quit { [void]$global:calls.Add('quit'); if ($Fail -eq 'quit') { throw 'busy' } }
function New-Object { param($TypeName,$ArgumentList,[string]$ComObject)
  if ($ComObject) { $global:started=$true; return $global:fake }
  Microsoft.PowerShell.Utility\New-Object -TypeName $TypeName -ArgumentList $ArgumentList }
function Get-Process { param($Name,$Id,$ErrorAction)
  $src=$(if ($global:started) { $After } else { $Before })
  $all=@($src -split ',' | Where-Object { $_ } | ForEach-Object { [pscustomobject]@{Id=[int]$_} })
  if ($Id) { $all | Where-Object { $_.Id -eq $Id } } else { $all } }
function Stop-Process { param($Id,[switch]$Force) [void]$global:calls.Add("kill:$Id") }
function Start-Sleep { }
& $Script -InputDocx 'x.docx' -OutputPdf 'x.pdf'
Write-Output "EXIT=$LASTEXITCODE"
Write-Output "CALLS=$($global:calls -join ';')"
Write-Output "VISIBLE=$($global:fake.Visible)"
"""

    def _run(self, before, after, *extra):
        with tempfile.TemporaryDirectory() as tmp:
            harness = Path(tmp) / 'h.ps1'
            harness.write_text(self.HARNESS, encoding='utf-8-sig')
            r = subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(harness),
                                '-Script', str(FORMAT_DIR / 'scripts' / 'export_pdf_word.ps1'),
                                '-Before', before, '-After', after, *extra],
                               capture_output=True, text=True, encoding='utf-8', errors='replace', timeout=60)
            return r.stdout + r.stderr

    def test_own_word_is_closed_and_only_leftover_own_pid_is_stopped(self):
        out = self._run('11', '11,22')
        self.assertIn('Word export succeeded', out)
        self.assertIn('CALLS=open:4:False;close;quit;kill:22', out)   # 넷째 인자 False = 최근 문서에 남기지 않음

    def test_attached_to_existing_word_is_left_alone(self):
        for before, after in (('11', '11'), ('', '22,33'), ('11', '11,22,33')):
            out = self._run(before, after)
            self.assertIn('EXIT=3', out, (before, after))
            self.assertIn('CALLS=\n', out.replace('\r', ''))
            self.assertNotIn('succeeded', out)

    def test_word_window_already_in_use_is_left_alone(self):
        out = self._run('', '22', '-Visible', '1')
        self.assertIn('EXIT=3', out)
        self.assertIn('CALLS=\n', out.replace('\r', ''))
        self.assertIn('VISIBLE=True', out)

    def test_hidden_word_with_document_is_left_alone(self):
        out = self._run('', '22', '-HiddenDocs', '1')
        self.assertIn('EXIT=3', out)
        self.assertIn('CALLS=\n', out.replace('\r', ''))

    def test_word_with_protected_view_window_is_left_alone(self):
        # 메일 첨부처럼 '제한된 보기'로 연 문서는 Documents에 잡히지 않는다
        out = self._run('', '22', '-Protected', '1').replace('\r', '')
        self.assertIn('EXIT=3', out)
        self.assertIn('CALLS=\n', out)

    def test_protected_view_window_opened_during_export_is_not_closed(self):
        out = self._run('', '22', '-UserProtected', '1').replace('\r', '')
        self.assertIn('CALLS=open:4:False;close\n', out)
        self.assertIn('VISIBLE=True', out)

    def test_unresponsive_word_is_never_killed(self):
        out = self._run('', '22', '-Fail', 'count').replace('\r', '')
        self.assertIn('CALLS=open:4:False;close\n', out)
        out = self._run('', '22', '-Fail', 'quit').replace('\r', '')
        self.assertIn('CALLS=open:4:False;close;quit\n', out)

    def test_user_document_opened_in_our_word_is_not_closed(self):
        out = self._run('', '22', '-UserDocs', '1')
        self.assertIn('CALLS=open:4:False;close\n', out.replace('\r', ''))
        self.assertIn('VISIBLE=True', out)

    def test_script_parses_and_keeps_user_options(self):
        path = FORMAT_DIR / 'scripts' / 'export_pdf_word.ps1'
        self.assertNotIn('SaveNormalPrompt', path.read_text(encoding='utf-8-sig'))
        cmd = ("$e=$null; [void][Management.Automation.Language.Parser]::ParseFile('%s',[ref]$null,[ref]$e); $e.Count" % path)
        r = subprocess.run(['powershell', '-NoProfile', '-Command', cmd], capture_output=True, text=True, timeout=60)
        self.assertEqual(r.stdout.strip(), '0', r.stdout + r.stderr)

    def test_refusal_is_not_retried(self):
        done = subprocess.CompletedProcess([], 3, 'Word가 이미 열려 있어 건너뜀', '')
        with mock.patch.object(build_resume.subprocess, 'run', return_value=done) as run, tempfile.TemporaryDirectory() as tmp:
            how = build_resume.export_pdf(Path(tmp) / 'r.docx', Path(tmp) / 'r.pdf', 'word')
        self.assertEqual(run.call_count, 1)
        self.assertIn('이미 열려', how)


class AuditGapTests(unittest.TestCase):
    """두 번째 점검(2026-12-22)에서 찾은 공백. 내용이 조용히 사라지거나 실패가 성공으로 보이는 경우를 막는다."""

    def _doc(self, md, font='맑은 고딕'):
        with tempfile.TemporaryDirectory() as tmp:
            return _build_doc(md, tmp, font)[0]

    def _links(self, doc):
        """줄마다 (줄 글, [(글자, 연결 대상)])."""
        rels = {r.rId: r.target_ref for r in doc.part.rels.values() if r.reltype.endswith('/hyperlink')}
        return {p.text: [(''.join(h.xpath('.//w:t/text()')), rels[h.get(qn('r:id'))]) for h in p._p.xpath('.//w:hyperlink')]
                for p in doc.paragraphs}

    def _main(self, md, export=None, args=(), fonts=None, old_pdf=False, photo=None):
        """main()을 같은 프로세스에서 돌려 (종료 코드, 화면 출력, 오류 출력)을 돌려준다. export는 export_pdf를 대신한다."""
        out, err = io.StringIO(), io.StringIO()
        with tempfile.TemporaryDirectory() as tmp:
            (Path(tmp) / 'in.md').write_text(md, encoding='utf-8')
            if old_pdf:
                (Path(tmp) / '홍길동_이력서.pdf').write_bytes(b'OLD')
            if photo:
                (Path(tmp) / photo[0]).write_bytes(photo[1])
            patches = [mock.patch.object(sys, 'argv', ['build_resume.py', str(Path(tmp) / 'in.md'), *args])]
            if export:
                patches.append(mock.patch.object(build_resume, 'export_pdf', export))
            if fonts is not None:
                patches += [mock.patch.object(build_resume, 'installed_fonts', lambda: fonts[0]),
                            mock.patch.object(build_resume, 'variable_only_fonts', lambda *a: fonts[1])]
            with contextlib.ExitStack() as stack, contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
                for p in patches:
                    stack.enter_context(p)
                try:
                    build_resume.main()
                    code = 0
                except SystemExit as e:
                    code = e.code or 0
        return code, out.getvalue(), err.getvalue()

    def _pdf(self, path, *pages):
        import pymupdf
        with pymupdf.open() as doc:
            for lines in pages:
                page = doc.new_page()
                for i, line in enumerate(lines):
                    page.insert_text((60, 72 + 20 * i), line, fontname='korea', fontsize=9)
            doc.save(path)

    # 1. 머리말
    def test_head_unknown_keys_are_warned_not_dropped_silently(self):
        md = '---\nname: 홍길동\nheadline: 개발자\nphone: 010-0000-0000\nemail: a@example.com\ngithub: https://github.com/example\n---\n## 요약\n- a\n'
        note = next(n for n in _lint(md) if '모르는 항목' in n)
        for key in ('phone', 'email', 'github'):
            self.assertIn(f"'{key}'", note)
        self.assertNotIn('010-0000-0000', note)

    def test_head_continuation_and_list_are_joined(self):
        for block, expected in (
            ('contact: **전화** 010-0000-0000\n  **이메일** a@example.com', ('contact', '**전화** 010-0000-0000     **이메일** a@example.com')),
            ('links:\n  - https://github.com/example\n  - "https://velog.io/@example"', ('links', 'https://github.com/example     https://velog.io/@example')),
            ('links: |\n  https://a.com/x\n  **블로그** https://b.com/y', ('links', 'https://a.com/x     **블로그** https://b.com/y')),
            ('links:\n- https://a.com/x\n- https://b.com/y', ('links', 'https://a.com/x     https://b.com/y')),
            ('subline: 경력 3년차\n  가상회사', ('subline', '경력 3년차 가상회사')),
            ('subline: "경력 3년차\n  가상회사"', ('subline', '경력 3년차 가상회사')),
            ('photo:\n  p.png', ('photo', 'p.png')),
        ):
            meta, blocks = build_resume.parse(f'---\nname: 홍길동\nheadline: 개발자\n{block}\n---\n## 요약\n- a\n')
            self.assertEqual(meta[expected[0]], expected[1], block)
            self.assertEqual(build_resume.lint(meta, blocks), [], block)

    def test_head_repeated_and_unreadable_lines_are_reported(self):
        head = '---\nname: 홍길동\nheadline: 개발자\n%s\n---\n## 요약\n- a\n'
        meta, blocks = build_resume.parse(head % 'links: https://a.com/x\nlinks: https://b.com/y')
        self.assertEqual(meta['links'], 'https://a.com/x     https://b.com/y')
        self.assertTrue(any('여러 번' in n and 'links' in n for n in build_resume.lint(meta, blocks)))
        meta, blocks = build_resume.parse(head % 'font: 가글꼴\nfont: 나글꼴')
        self.assertEqual(meta['font'], '나글꼴')
        self.assertTrue(any('마지막 값' in n and 'font' in n for n in build_resume.lint(meta, blocks)))
        # 콜론 없는 줄, 주소만 적은 줄, 값이 하나뿐인 항목에 이어 쓴 줄
        for extra, lost in (('contact: 010-0000-0000\n이메일 a@example.com', '이메일 a@example.com'),
                            ('https://github.com/example', 'https://github.com/example'), ('photo: 없음\n  메모', '메모')):
            meta, blocks = build_resume.parse(head % extra)
            self.assertTrue(any('빠진 줄' in n and lost in n for n in build_resume.lint(meta, blocks)), extra)
        self.assertEqual(build_resume.parse(head % 'photo: 없음\n  메모')[0]['photo'], '없음')
        # 주석과 빈 줄, 대문자 항목은 문제가 아니다
        meta, blocks = build_resume.parse(head % '# 메모: 가\n\n<!-- 메모\n  둘째 줄 -->\nLinks: https://a.com/x')
        self.assertEqual((meta['links'], build_resume.lint(meta, blocks)), ('https://a.com/x', []))

    # 2. 라벨과 첫 칸의 굵게 표시
    def test_bold_marks_in_label_and_first_cell_do_not_print_stars(self):
        rows = '## 기술 스택\n%s :: Java\n주력 %s :: SQL\n## 자격\n%s | 가상기관 | 2021.08\n'
        with tempfile.TemporaryDirectory() as tmp:
            marked, _, _ = _build_doc(HEAD + rows % ('**언어**', '**도구**', '**가상기사**'), tmp)
            bare, _, _ = _build_doc(HEAD + rows % ('언어', '도구', '가상기사'), tmp)
        self.assertEqual([p.text for p in marked.paragraphs], [p.text for p in bare.paragraphs])
        self.assertFalse([p.text for p in marked.paragraphs if '*' in p.text])
        for a, b in zip(marked.paragraphs, bare.paragraphs):
            self.assertEqual([t.position for t in a.paragraph_format.tab_stops], [t.position for t in b.paragraph_format.tab_stops])
            bold = ''.join(r.text for r in a.runs if r.bold)
            self.assertEqual(bold, ''.join(r.text for r in b.runs if r.bold))
        self.assertEqual(build_resume.parse('---\nname: **홍길동**\nheadline: h\n---\n')[0]['name'], '홍길동')

    def test_bold_first_cell_breaks_period_at_same_width(self):
        def broken(cell):
            return any('\n' in p.text for p in self._doc(HEAD + f'## 학력\n{cell} | 2024.01 ~ 2025.01\n').paragraphs)
        edge = next(n for n in range(30, 60) if broken('가' * n))   # 처음으로 기간이 다음 줄로 내려가는 길이
        self.assertFalse(broken('**' + '가' * (edge - 1) + '**'))
        self.assertTrue(broken('**' + '가' * edge + '**'))

    # 3. 주소에 붙여 쓴 괄호
    def test_attached_parenthesis_is_not_part_of_link(self):
        for text, expected in (
            ('github.com/hong/shop(backend)', 'github.com/hong/shop'),
            ('https://github.com/hong/shop(React)입니다.', 'https://github.com/hong/shop'),
            ('https://github.com/hong/shop（서버）', 'https://github.com/hong/shop'),
            ('https://en.wikipedia.org/wiki/Java_(programming_language)', 'https://en.wikipedia.org/wiki/Java_(programming_language)'),
            ('https://en.wikipedia.org/wiki/Java_(programming_language) 참고', 'https://en.wikipedia.org/wiki/Java_(programming_language)'),
            ('https://a.com/lib/aa365247(v=vs.85).aspx', 'https://a.com/lib/aa365247(v=vs.85).aspx'),
            ('https://a.com/s?q=f(x)', 'https://a.com/s?q=f(x)'),
        ):
            self.assertEqual([text[a:b] for a, b, _ in build_resume.find_links(text)], [expected], text)

    # 4, 8. PDF 변환 실패와 Word 알림
    def _export(self, *results, how='word'):
        """결과마다 Word가 임시 PDF를 쓴 뒤 그 결과로 끝난 것처럼 꾸민다. (결과, 최종 PDF, 남은 파일, 화면 출력)"""
        steps, out = list(results), io.StringIO()

        def run(cmd, **k):
            step = steps.pop(0)
            if step[0] is not None:
                Path(cmd[-1]).write_bytes(step[0])
            if isinstance(step[1], Exception):
                raise step[1]
            return subprocess.CompletedProcess(cmd, step[1], step[2], '')
        with tempfile.TemporaryDirectory() as tmp:
            final = Path(tmp) / 'r.pdf'
            final.write_bytes(b'OLD PDF')
            with mock.patch.object(build_resume.sys, 'platform', 'win32'), mock.patch('time.sleep'), \
                    mock.patch.object(build_resume.subprocess, 'run', side_effect=run), contextlib.redirect_stdout(out):
                got = build_resume.export_pdf(Path(tmp) / 'r.docx', final, how)
            return got, final.read_bytes(), sorted(p.name for p in Path(tmp).iterdir()), out.getvalue()

    def test_failed_or_hung_word_export_keeps_old_pdf(self):
        hung = build_resume.subprocess.TimeoutExpired('powershell', 300)
        for results in ([(b'PARTIAL', 1, 'boom')] * 2, [(b'PARTIAL', hung, '')], [(b'PARTIAL', 1, 'boom'), (None, 0, 'Word export succeeded')]):
            got, data, names, _ = self._export(*results)
            self.assertIn('Word 실패', got)
            self.assertEqual(data, b'OLD PDF')
            self.assertEqual(names, ['r.pdf'])
        got, data, names, _ = self._export((b'NEW PDF', 0, 'Word export succeeded. Pages: 1'))
        self.assertEqual((got, data, names), ('Word', b'NEW PDF', ['r.pdf']))

    def test_word_messages_after_success_are_shown(self):
        ok = 'Word export succeeded. Pages: 1'
        left = 'Word가 응답하지 않아 끄지 못함. 남아 있으면 작업 관리자에서 확인'
        got, _, _, out = self._export((b'NEW', 0, f'{ok}\r\n{left}\r\n'))
        self.assertEqual(got, 'Word')
        self.assertIn(left, out)
        self.assertNotIn('succeeded', out)
        self.assertIn(left, self._export((None, 1, left), (b'NEW', 0, ok))[3])   # 다시 해서 성공해도 첫 시도의 알림을 버리지 않는다
        self.assertEqual(self._export((b'NEW', 0, ok + '\r\n'))[3], '')

    # 5. 사진 옆 머리글
    def _photo_gap(self, head, font):
        md = f'---\nname: 홍길동\n{head}\n---\n## 요약\n- a\n'
        last = next(p for p, q in zip(*(lambda ps: (ps, ps[1:]))(self._doc(md, font).paragraphs)) if q.style.name == 'Heading 1')
        return last.paragraph_format.space_after.pt

    def test_first_section_starts_below_photo(self):
        photo_pt = 3.6 / 2.54 * 72
        # 이름 29pt, 직무 18.5pt, 연락처 14.5pt. 연락처는 실제로 한 줄인데, 글자 수로 어림하면 두 줄로 잡혀 간격이 모자랐다
        latin = ('headline: 백엔드 개발자 | Java\ncontact: **전화** 010-0000-0000     **이메일** gildong@example.com     '
                 '**GitHub** github.com/example-gildong')
        for font in ('맑은 고딕', 'Noto Sans KR', '재보지않은글꼴'):
            self.assertGreaterEqual(29 + 18.5 + 14.5 + self._photo_gap(latin, font) + 13, photo_pt, font)
        self.assertGreater(self._photo_gap('headline: 개발자', '맑은 고딕'), 40)
        self.assertLess(self._photo_gap('headline: 개발자\nphoto: 없음', '맑은 고딕'), 10)

    # 6, 13. 글꼴
    def _font_file(self, path, *tags):
        path.write_bytes(b'\x00\x01\x00\x00' + struct.pack('>HHHH', len(tags), 0, 0, 0) + b''.join(t + b'\x00' * 12 for t in tags))
        return path

    def test_variable_only_fonts_are_skipped_on_windows(self):
        with tempfile.TemporaryDirectory() as tmp:
            var = self._font_file(Path(tmp) / 'NotoSansKR-Main.ttf', b'cmap', b'fvar')
            fixed = self._font_file(Path(tmp) / 'NotoSansKR-Regular.otf', b'CFF ', b'cmap')
            pre = self._font_file(Path(tmp) / 'PretendardVariable.ttf', b'fvar')
            self.assertTrue(build_resume.is_variable_font(var))
            self.assertFalse(build_resume.is_variable_font(fixed))
            self.assertTrue(build_resume.is_variable_font(Path(tmp) / 'NotoSansKR-VF.ttf'))   # 읽지 못하면 이름으로
            noto_var, malgun = ({'notosanskr'}, var), ({'malgungothic'}, fixed)

            def pick(platform, *entries):
                with mock.patch.object(build_resume.sys, 'platform', platform), \
                        mock.patch.object(build_resume, '_windows_fonts', lambda: list(entries)):
                    skip = build_resume.variable_only_fonts()
                return build_resume.resolve_font(None, set().union(*(n for n, _ in entries)), skip)[0]
            self.assertEqual(pick('win32', noto_var, malgun), '맑은 고딕')
            self.assertEqual(pick('win32', ({'pretendardvariable'}, pre), noto_var, malgun), '맑은 고딕')
            self.assertEqual(pick('win32', noto_var, ({'notosanskr'}, fixed), malgun), 'Noto Sans KR')   # 고정 굵기 파일도 있으면 쓴다
            self.assertEqual(pick('linux', noto_var, malgun), 'Noto Sans KR')   # 확인하지 않은 환경은 그대로

    def test_font_messages(self):
        none = lambda *a: None   # noqa: E731
        md = HEAD + '## 요약\n- a\n'
        out = self._main(md, none, fonts=({'notosanskr', 'malgungothic'}, {'notosanskr'}))[1]
        self.assertIn('글꼴: 맑은 고딕 (자동 선택)', out)
        self.assertIn('Noto Sans KR은 가변 글꼴로만', out)
        out = self._main(md.replace('photo:', 'font: Noto Sans KR\nphoto:'), none, fonts=({'notosanskr'}, {'notosanskr'}))[1]
        self.assertIn('글꼴: Noto Sans KR\n', out)
        self.assertIn("주의: 지정한 글꼴 'Noto Sans KR'는 가변 글꼴로만", out)
        for fonts, why in ((set(), '설치된 글꼴을 확인하지 못해'), ({'dejavusans'}, '한글 글꼴을 찾지 못해')):
            out = self._main(md, none, fonts=(fonts, set()))[1]
            self.assertIn('주의: ', out)
            self.assertIn(why, out)
            self.assertNotIn('(자동 선택)', out)
        self.assertNotIn('주의: ', self._main(md, none, fonts=({'malgungothic'}, set()))[1])
        with mock.patch.object(build_resume.sys, 'platform', 'linux'), mock.patch.object(build_resume.shutil, 'which', return_value=None):
            self.assertEqual(build_resume.installed_fonts(), set())

    # 7. '링크:' 줄
    def test_link_line_is_linked_in_any_position(self):
        url, site = 'https://github.com/example/shop', 'my.example.dev/a'
        md = HEAD + (f'## 프로젝트\n#### 앱 | 2024.01 ~ 2024.02\n링크: **{url}**\n**링크:** {site}\n- 작업\n링크: {site}/1\n- 링크: {site}/2\n'
                     f'  - 링크(배포): {site}/3\n- 이어진 작업\n  링크: {site}/4\n#### 기간 없는 앱\n링크: {site}/5\n기술: 소개는 {site}/6 참고\n')
        links = self._links(self._doc(md))
        self.assertEqual(links[f'링크: {url}'], [(url, url)])
        for text in (f'링크: {site}', *(f'링크: {site}/{n}' for n in (1, 2, 4, 5)), f'링크(배포): {site}/3'):
            addr = text.split(': ')[1]
            self.assertEqual(links[text], [(addr, f'https://{addr}')], text)
        self.assertEqual(links[f'기술: 소개는 {site}/6 참고'], [])

    # 9. 제목·글머리표 읽기
    def test_glued_marks_are_warned(self):
        for text in ('##요약', '###가상회사 | 2024.01 ~ 현재', '-**응답** 개선', '-3년차', '>소개'):
            self.assertTrue(any('빈칸이 없어' in n for n in _lint(HEAD + f'## 요약\n- a\n\n{text}\n')), text)
        self.assertTrue(any('읽지 않는 기호' in n for n in _lint(HEAD + '## 요약\n· 가운뎃점 항목\n')))
        for text in ('#백엔드 #자바', '+82 10-0000-0000', '**굵은** 문장', '-> 결과'):
            self.assertEqual(_lint(HEAD + f'## 요약\n- a\n\n{text}\n'), [], text)

    def test_more_list_sections_read_entry_rows(self):
        for title in ('병역', '군 복무', '봉사', 'Education', 'Certifications', 'Languages'):
            _, blocks = build_resume.parse(HEAD + f'## {title}\n가상 항목 | 2020.03 ~ 2021.09\n')
            self.assertEqual(blocks[1], ('entry', ['가상 항목', '2020.03 ~ 2021.09']), title)
        self.assertEqual(build_resume.parse(HEAD + '## Programming Languages\nJava | Python\n')[1][1], ('para', 'Java | Python'))

    def test_wrapped_bullet_is_joined(self):
        def body(text):
            return build_resume.parse(HEAD + f'## 요약\n{text}\n')[1][1:]
        self.assertEqual(body('- 첫 줄이\n  둘째 줄로\n  셋째 줄로\n- 다음'), [('bullet', '첫 줄이 둘째 줄로 셋째 줄로'), ('bullet', '다음')])
        self.assertEqual(body('- 상위\n  - 하위가\n    이어짐'), [('bullet', '상위'), ('subbullet', '하위가 이어짐')])
        # 들여쓰지 않은 줄, 빈 줄 뒤, 두 칸 행, 글머리표를 잘못 쓴 줄은 붙이지 않는다
        self.assertEqual(body('- 가\n문단'), [('bullet', '가'), ('para', '문단')])
        self.assertEqual(body('- 가\n\n  문단'), [('bullet', '가'), ('para', '문단')])
        self.assertEqual(body('- 가\n  주력 :: Java'), [('bullet', '가'), ('row', ('주력', 'Java'))])
        self.assertEqual(body('- 가\n  -나'), [('bullet', '가'), ('para', '-나')])

    # 10. PDF 대조
    def test_squash_ignores_invisible_characters(self):
        self.assertEqual(build_resume._squash('노션\u200b 문장 infra\u00adstructure ⭐\ufe0f \u2060끝'), '노션문장infrastructure⭐끝')
        self.assertEqual(build_resume._squash('가족 \U0001f468\u200d\U0001f469\u200d\U0001f467 끝'), '가족끝')
        self.assertNotEqual(build_resume._squash('가-나'), build_resume._squash('가나'))

    def test_check_compares_every_kind_of_line(self):
        head = {'name': '홍길동', 'headline': '백엔드 개발자', 'subline': '가상회사 재직', 'contact': '**전화** 010-0000-0000', 'links': 'velog.io/@example'}
        blocks = [('section', '요약'), ('para', '앞 문단이 **두** 쪽에 걸친다'), ('note', '회사 소개'), ('meta', '기술: Java'), ('group', ['묶음']),
                  ('row', ('주력', 'Kotlin'))]
        first = ['홍길동', '백엔드 개발자', '가상회사 재직', '전화\u00a0010-0000-0000', 'velog.io/@example', '요약', '회사 소개', '기술: Java', '묶음', '주력   Kotlin', '앞 문단이 두']
        second = ['홍길동  ·  2 / 2', '쪽에 걸친다']
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / 'a.pdf'
            self._pdf(path, first, second)
            notes, bad = build_resume.check(path, blocks, ['요약'], None, head)
            self.assertFalse(bad, notes)
            for i, line in enumerate(first):
                if line != '요약':
                    path = Path(tmp) / f'{i}.pdf'
                    self._pdf(path, first[:i] + first[i + 1:], [second[1]] if i == 0 else second)
                    notes, bad = build_resume.check(path, blocks, ['요약'], None, head)
                    self.assertTrue(bad, line)
                    self.assertTrue(any('누락' in n for n in notes), line)

    # 11. 제어 문자와 JPG
    def test_control_characters_are_removed_and_reported(self):
        md = HEAD.replace('백엔드 개발자', '백엔드\x02 개발자') + '## 요약\n- PDF에서 복사\x02한 글\x1f\uffff\n'
        meta, blocks = build_resume.parse(md)
        self.assertEqual((meta['headline'], blocks[1]), ('백엔드 개발자', ('bullet', 'PDF에서 복사한 글')))
        self.assertTrue(any('제어 문자 4개' in n for n in build_resume.lint(meta, blocks)))
        self.assertIn('PDF에서 복사한 글', [p.text for p in self._doc(md).paragraphs])

    def test_unusual_but_valid_jpg_is_accepted(self):
        import pymupdf
        pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 300, 400), False)
        pix.set_rect(pix.irect, (40, 100, 140))
        jpg = pix.tobytes('jpg')
        self.assertEqual(jpg[2:4], b'\xff\xe0')
        rest = jpg[4 + int.from_bytes(jpg[4:6], 'big'):]
        adobe = b'\xff\xee\x00\x0eAdobe\x00d\x00\x00\x00\x00\x01'
        md = HEAD.replace('없음', 'p.jpg') + '## 요약\n- a\n'
        for name, data in (('APP0 없음', jpg[:2] + rest), ('Adobe 표식', jpg[:2] + adobe + rest), ('해상도 0', jpg[:13] + b'\x01\x00\x00\x00\x00' + jpg[18:])):
            with tempfile.TemporaryDirectory() as tmp:
                (Path(tmp) / 'p.jpg').write_bytes(data)
                doc, _, _ = _build_doc(md, tmp)
                ext = doc.element.body.find('.//' + qn('wp:extent'))
                self.assertAlmostEqual(int(ext.get('cx')) / int(ext.get('cy')), 3 / 4, places=2, msg=name)
        code, _, err = self._main(md, args=('--pdf', 'none'), photo=('p.jpg', jpg[:40]))
        self.assertEqual(code, 2)
        self.assertIn('깨져', err)
        self.assertNotIn('webp', err)

    # 12. 문서에 들어가는 줄과 종료 코드
    def test_every_block_kind_reaches_document(self):
        md = ('---\nname: 홍길동\nheadline: 백엔드 개발자\nsubline: 경력 3년차 · 가상회사\nphoto: 없음\n---\n## 경력\n### 가상회사 | 2024.01 ~ 현재\n'
              '> 회사 한 줄 소개\n- a\n\n일반 문단\n')
        doc = self._doc(md)
        texts = [p.text for p in doc.paragraphs]
        for text in ('경력 3년차 · 가상회사', '회사 한 줄 소개', '일반 문단'):
            self.assertIn(text, texts)
        self.assertTrue(doc.sections[0].footer.paragraphs[0].text.startswith('홍길동  ·  '))

    def test_link_in_bold_text_and_unlabelled_meta_line(self):
        md = HEAD.replace('photo:', 'contact: **https://github.com/example** **a@example.com**\nphoto:') + (
            '## 경력\n### 가상회사 | 2024.01 ~ 현재\n기술: com.example.app, build.gradle/pom.xml\n- a\n')
        links = self._links(self._doc(md))
        self.assertEqual([u for _, u in next(v for k, v in links.items() if 'github' in k)], ['https://github.com/example', 'mailto:a@example.com'])
        self.assertEqual(links['기술: com.example.app, build.gradle/pom.xml'], [])

    def test_doubtful_link_in_meta_line_is_warned(self):
        for line in ('링크: velog.io/@example/java로', '- 링크: velog.io/@example/java로'):
            notes = _lint(HEAD + f'## 경력\n### 가상회사 | 2024.01 ~ 현재\n{line}\n- a\n')
            self.assertTrue(any('한글이 붙은 주소' in n for n in notes), line)
        self.assertEqual(_lint(HEAD + '## 경력\n### 가상회사 | 2024.01 ~ 현재\n링크: velog.io/@example/java\n- a\n'), [])

    def test_exit_codes(self):
        md = HEAD + '## Summary\n- first item\n- second item\n'

        def made(*lines):
            def export(docx, pdf, how):
                self._pdf(pdf, ['홍길동', '백엔드 개발자', 'Summary', *lines])
                return 'Word'
            return export
        code, out, _ = self._main(md, made('first item', 'second item'))
        self.assertEqual(code, 0, out)
        code, out, _ = self._main(md, made('first item'))
        self.assertEqual(code, 1, out)
        self.assertIn('누락: second item', out)
        code, out, _ = self._main(md, lambda *a: 'Word 실패: x', old_pdf=True)
        self.assertEqual(code, 2, out)
        self.assertIn('PDF 만들지 못함', out)
        self.assertIn('예전 판', out)
        self.assertNotIn('예전 판', self._main(md, lambda *a: 'Word 실패: x')[1])

    # 14. 입력 오류
    def test_input_errors_exit_2_with_one_line(self):
        for md, word in (('---\nheadline: 개발자\n---\n## 요약\n- a\n', 'name'), ('---\nname: 홍길동\n---\n## 요약\n- a\n', 'headline'),
                         ('## 요약\n- a\n', 'name'), (HEAD.replace('없음', '없는사진.png') + '## 요약\n- a\n', '없는사진.png')):
            code, _, err = self._main(md, args=('--pdf', 'none'))
            self.assertEqual(code, 2, md)
            self.assertIn(word, err)
            self.assertEqual(len(err.strip().splitlines()), 1, err)

    def test_rendered_latin_header_and_every_line_is_found(self):
        exporter = _has_pdf_exporter()
        if not exporter:
            self.skipTest('No PDF exporter (Word or LibreOffice) available')
        md = ('---\nname: Hong Gil-dong\nheadline: Backend Developer | Java, Spring Boot, Kafka, AWS\n'
              'contact:\n  - **Phone** 010-0000-0000\n  - **Email** gildong@example.com\n  - **GitHub** github.com/example/shop(backend)\n---\n'
              '## 요약\n- 폭 없는\u200b 문자와 이모지 ⭐\ufe0f \U0001f468\u200d\U0001f469\u200d\U0001f467, front-end\u00ad 단어\n- 두 줄로 나눠 쓴\n  글머리표\n'
              '## 경력\n### 가상회사 | 플랫폼팀 | 2024.01 ~ 현재\n> 회사 소개\n#### 앱 | 2024.01 ~ 2024.06\n링크: **https://github.com/example/shop**\n- 작업\n'
              '## 기술 스택\n**언어** :: Java, Kotlin\n## 병역\n**가상 부대** | 만기전역 | 2016.01 ~ 2017.10\n## 기타\n'
              + ''.join(f'{i}번째 문단. ' + '쪽을 넘어가는 일반 문단도 바닥글에 끊기지 않고 찾아야 한다. ' * 9 + '\n' for i in range(12)))
        with tempfile.TemporaryDirectory() as tmp:
            meta, blocks = build_resume.parse(md)
            pdf = Path(tmp) / 'r.pdf'
            order = build_resume.build(meta, blocks, Path(tmp) / 'r.docx', build_resume.STYLE, Path(tmp), font='맑은 고딕')
            how = build_resume.export_pdf(Path(tmp) / 'r.docx', pdf, exporter)
            self.assertIn(how, ('Word', 'LibreOffice'))
            notes, bad = build_resume.check(pdf, blocks, order, None, meta)
            self.assertFalse(bad, notes)
            import pymupdf
            with pymupdf.open(pdf) as doc:
                self.assertGreater(len(doc), 1)
                if how == 'Word':
                    rule = next(d['rect'] for d in doc[0].get_drawings() if d['rect'].width > 200)
                    self.assertGreater(rule.x1, doc[0].rect.width - 1.8 / 2.54 * 72 - 3)   # 구분선이 사진에 막히지 않고 끝까지 간다


class TemplateTests(unittest.TestCase):
    """양식(template:)과 모양(design:) 고르기."""
    BODY = '## 경력\n\n### 예시회사 | 개발자 · 플랫폼팀 | 2023.03 ~ 현재\n\n#### 주문 조회 | 2024.01 ~ 2024.06\n기술: Java\n- 조회 화면을 만들었습니다\n'

    def _run(self, head='', body=None, pdf=False):
        """main()을 돌려 (종료 코드, 출력, 만든 파일 이름, 첫 DOCX의 줄, 그림 수)를 돌려준다."""
        md = f'---\nname: 홍길동\nheadline: 개발자\n{head}---\n\n{self.BODY if body is None else body}'
        out = io.StringIO()
        with tempfile.TemporaryDirectory() as tmp:
            (Path(tmp) / 'in.md').write_text(md, encoding='utf-8')
            argv = ['build_resume.py', str(Path(tmp) / 'in.md')] + ([] if pdf else ['--pdf', 'none'])
            with mock.patch.object(sys, 'argv', argv), contextlib.redirect_stdout(out), contextlib.redirect_stderr(out):
                try:
                    build_resume.main()
                    code = 0
                except SystemExit as e:
                    code = e.code or 0
            made = sorted(p.name for p in Path(tmp).glob('*.docx'))
            doc = Document(Path(tmp) / made[0]) if made else None
        lines = [p.text for p in doc.paragraphs] if doc else []
        return code, out.getvalue(), made, lines, len(doc.element.xpath('.//wp:anchor')) if doc else 0

    def test_default_is_unchanged(self):
        code, out, made, lines, photos = self._run()
        self.assertEqual((made, photos), (['홍길동_이력서.docx'], 1))
        self.assertIn('양식: 경력 · 모양: 기본', out)
        self.assertIn('예시회사\t2023.03 ~ 현재', lines)
        self.assertEqual(build_resume.choose_style(build_resume.Meta())['accent'], build_resume.STYLE['accent'])
        self.assertNotIn('template', build_resume.STYLE)   # 고른 양식이 기본값을 바꾸지 않는다

    def test_each_template_sets_photo_and_file_name(self):
        want = {'경력': ('이력서', 1), '신입': ('이력서', 1), '역량중심': ('이력서', 1), '블라인드': ('이력서', 0), '경력기술서': ('경력기술서', 0)}
        self.assertEqual(set(want), set(build_resume.TEMPLATES))
        for name, (doc, photos) in want.items():
            with self.subTest(name):
                _, _, made, _, got = self._run(f'template: {name}\n')
                self.assertEqual((made, got), ([f'홍길동_{doc}.docx'], photos))
        self.assertEqual(self._run('template: 경력기술서\nphoto: 빈칸\n')[4], 1)   # 직접 적은 값이 먼저다
        self.assertEqual(self._run('template: 역량 중심\n')[2], ['홍길동_이력서.docx'])

    def test_unknown_name_stops_and_lists_choices(self):
        for key in ('template', 'design'):
            code, out, made, _, _ = self._run(f'{key}: 멋진양식\n')
            self.assertEqual((code, made), (2, []))
            self.assertIn('멋진양식', out)
            self.assertIn('쓸 수 있는 값', out)

    def test_period_below_keeps_every_cell(self):
        body = self.BODY + '\n## 학력\n\n예시대학교 | 컴퓨터공학 | 2017.03 ~ 2021.02\n\n## 자격\n\n정보처리기사 | 2021.06\n'
        lines = self._run('design: 기간아래\n', body)[3]
        for want in ('예시회사', '2023.03 ~ 현재 · 개발자 · 플랫폼팀', '주문 조회', '2024.01 ~ 2024.06',
                     '예시대학교  컴퓨터공학  ·  2017.03 ~ 2021.02', '정보처리기사  2021.06'):
            self.assertIn(want, lines)
        self.assertFalse([ln for ln in lines if '\t' in ln])

    def test_blind_template_warns_about_school_age_and_photo(self):
        def warned(text, head=''):
            return '블라인드 양식' in self._run(f'template: 블라인드\n{head}', f'## 요약\n\n- {text}\n')[1]
        for text in ('예시대학교에서 배움', '한국대 동아리 활동', '연세대 졸업', '1999년생', '생년월일: 비공개', '성별: 여', 'hong@example.ac.kr',
                     'Example University 졸업', 'EXAMPLE UNIVERSITY', '서울대에서 연구', '서울대(컴퓨터공학)', '서울대.', '경기대 졸업', '한국폴리텍대학 졸업',
                     '홍대 졸업', 'KAIST 졸업', '96년생', '1996년 3월 2일', '만 30세', '주소: 서울시 은평구'):
            self.assertTrue(warned(text), text)
        for text in ('초당 최대 300건을 처리', '절대 경로로 바꿈', '트래픽 확대에 대비', '현대 웹 표준', '20대 서버에 배포', '세대 교체 작업', '무선 임대 관리',
                     '차세대 시스템 구축', '시간대 변환 처리', '공공임대 시스템', '서버 수십대 운영', '거치대 관리', '배포 주소: https://a.com',
                     'IP 주소: 수집', '성별 통계 화면 개발', '생년월일 입력값 검증', '서울대회 수상', '3세대 이동통신', '2024.01.05 배포'):
            self.assertFalse(warned(text), text)
        self.assertTrue(warned('조회 화면', 'photo: 빈칸\n'))
        self.assertNotIn('블라인드 양식', self._run('', '## 학력\n\n예시대학교 | 2021\n')[1])   # 다른 양식에서는 알리지 않는다

    def test_monochrome_has_no_hue(self):
        meta = build_resume.Meta()
        meta['design'] = '흑백'
        st = build_resume.choose_style(meta)
        for key in ('accent', 'org_color', 'sub', 'grey', 'rule', 'hairline'):
            rgb = [int(st[key][i:i + 2], 16) for i in (0, 2, 4)]
            self.assertLessEqual(max(rgb) - min(rgb), 8, key)
        self.assertNotEqual(st['accent'], build_resume.STYLE['accent'])

    def test_wrapped_row_value_is_joined(self):
        parse = lambda body: build_resume.parse(f'---\nname: 홍길동\nheadline: 개발자\n---\n\n{body}')[1]
        got = parse('#### 조회 | 2024.01\n기술: Java\n\n해결 :: 쿼리를 바꿨고\n  인덱스도 추가했다\n결과 :: 줄었다\n\n일반 줄\n')
        self.assertIn(('row', ('해결', '쿼리를 바꿨고 인덱스도 추가했다')), got)
        self.assertIn(('row', ('결과', '줄었다')), got)
        self.assertEqual(len(got), 5)

    def test_sample_check_survives_other_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            (Path(tmp) / 'scripts').mkdir()
            (Path(tmp) / 'templates').mkdir()
            (Path(tmp) / 'templates' / 'my.template.md').write_text('메모', encoding='utf-8')
            (Path(tmp) / 'templates' / 'resume.template.md').write_bytes('이름'.encode('cp949'))
            with mock.patch.object(build_resume, 'HERE', Path(tmp) / 'scripts'):
                self.assertEqual(build_resume.sample_lines(), set())
        self.assertIn('채우지 않은', self._run('subline: 경력 N년차  ·  현재 회사  ·  직함\n')[1])
        self.assertIn('채우지 않은', self._run('', self.BODY.replace('주문 조회', '프로젝트 이름'))[1])
        self.assertNotIn('채우지 않은', self._run('', self.BODY + '\n## 기술 스택\n\n주력 :: Java\n')[1])

    def test_sample_files_match_names_and_guide_text_is_reported(self):
        files = sorted((FORMAT_DIR / 'templates').glob('*.template.md'))
        self.assertEqual({p.name.split('.')[0] for p in files}, set(build_resume.SAMPLE_FILES))
        found = {}
        for path in files:
            meta, blocks = build_resume.parse(path.read_text(encoding='utf-8'))
            found[meta['template']] = path.name
            self.assertEqual(meta.notes, [], path.name)
            self.assertIn('채우지 않은 템플릿 문구', '\n'.join(build_resume.lint(meta, blocks)), path.name)
            self.assertNotIn('para', [k for k, _ in blocks], path.name)   # 읽지 못하고 일반 문단이 된 줄이 없다
        self.assertEqual(set(found), set(build_resume.TEMPLATES))
        self.assertEqual(len(files), len(found))
        body = '## 요약\n\n- 2~4줄. 맡아 온 도메인과 역할, 대표 프로젝트를 쓴다\n'
        self.assertIn('채우지 않은 템플릿 문구', self._run('', body)[1])
        self.assertNotIn('채우지 않은 템플릿 문구', self._run()[1])

    def test_page_limit_depends_on_template(self):
        import pymupdf
        def notes(name, pages):
            meta = build_resume.Meta()
            meta['template'] = name
            st = build_resume.choose_style(meta)
            with tempfile.TemporaryDirectory() as tmp:
                with pymupdf.open() as doc:
                    for _ in range(pages):
                        doc.new_page()
                    doc.save(Path(tmp) / 'a.pdf')
                return '\n'.join(build_resume.check(Path(tmp) / 'a.pdf', [], [], None, meta, st)[0])
        self.assertIn('2쪽 초과', notes('경력', 3))
        self.assertNotIn('초과', notes('경력기술서', 5))
        self.assertIn('5쪽 초과', notes('경력기술서', 6))


class SkillPackagingTests(unittest.TestCase):
    def test_manifests_and_notices_sync(self):
        plugin = json.loads((ROOT / '.claude-plugin' / 'plugin.json').read_text(encoding='utf-8'))
        market = json.loads((ROOT / '.claude-plugin' / 'marketplace.json').read_text(encoding='utf-8'))
        self.assertEqual(plugin['name'], 'resume-kit')
        self.assertIn('기본 양식', plugin['description'])
        self.assertEqual(market['plugins'][0]['name'], 'resume-kit')

        for name in ('LICENSE', 'THIRD_PARTY_NOTICES.md'):
            h_root = hashlib.sha256((ROOT / name).read_bytes()).hexdigest()
            h_skill = hashlib.sha256((SKILL_DIR / name).read_bytes()).hexdigest()
            self.assertEqual(h_root, h_skill, f'{name} mismatch between root and skills/resume-kit/')

    def test_no_broken_relative_refs_or_stale_conflicts(self):
        ref_pat = re.compile(
            r'(?:\$\{CLAUDE_SKILL_DIR\}/)?(?:modules/[^/\s`"]+/)?'
            r'(references/[a-zA-Z0-9_./-]+\.md|common/[a-zA-Z0-9_./-]+\.md|'
            r'scripts/[a-zA-Z0-9_./-]+\.(?:sh|py|ps1)|templates/[a-zA-Z0-9_./-]+\.md|'
            r'agents/[a-zA-Z0-9_./-]+\.md)'
        )
        # Intentional notes in SKILL.md / local rules referencing absent upstream filenames are excluded by file/context check
        banned_phrases = [
            'DOCX는 직접 읽을 수 없습니다',
            'DOCX, Notion URL 등은 직접 파싱이 불가능',
            'Estimated new match score: Z%',
            '면접 기회가 2.5배 높다',
            'templates/completion-status.md',
            'templates/voice.md',
            '/tmp/rt-',
            '"$_JS_BIN/jobstack-view" <리포트.md>',
            # AI 티 지우기는 탐지기 결과를 보장하지 않는다(common/ai-tone-patterns.md)
            '탐지 안전',
            'AI 탐지기를 통과',
        ]
        for md_file in SKILL_DIR.rglob('*.md'):
            text = md_file.read_text(encoding='utf-8')
            if md_file.name != 'borrowed-practices.md':
                for phrase in banned_phrases:
                    self.assertNotIn(phrase, text, f'Stale conflict {phrase!r} found in {md_file}')

            if 'modules' in md_file.parts:
                mod_idx = md_file.parts.index('modules')
                mod_dir = Path(*md_file.parts[: mod_idx + 2])
            else:
                mod_dir = SKILL_DIR
            for m in ref_pat.finditer(text):
                full, rel = m.group(0), m.group(1)
                if md_file.parts[-2:] == ('company-research', 'workflow.md') and full == 'agents/researcher.md':
                    # company-research/workflow.md explicitly states agents/researcher.md was NOT included
                    continue
                if '${CLAUDE_SKILL_DIR}/' in full:
                    target = SKILL_DIR / full.split('${CLAUDE_SKILL_DIR}/', 1)[1]
                elif rel.startswith(('common/', 'scripts/')):
                    target = SKILL_DIR / rel
                    if not target.exists() and (mod_dir / rel).exists():
                        target = mod_dir / rel
                else:
                    target = mod_dir / rel
                self.assertTrue(target.exists(), f'Missing ref {full} -> {target} in {md_file}')


class ExportFailureTests(unittest.TestCase):
    """변환기가 실패하거나 멈출 때 예전 PDF를 새 PDF로 착각하지 않는지 (변환기 없이 모의로 확인)."""

    def _run(self, fake_run):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            docx_path = tmp_path / '홍길동_이력서.docx'
            docx_path.write_bytes(b'not used')
            final_pdf = tmp_path / '홍길동_이력서.pdf'
            final_pdf.write_bytes(b'OLD PDF')   # 지난번 빌드가 남긴 PDF
            with mock.patch.object(build_resume.shutil, 'which', return_value='soffice'), \
                    mock.patch.object(build_resume.subprocess, 'run', side_effect=fake_run):
                how = build_resume.export_pdf(docx_path, final_pdf, 'libreoffice')
            return how, final_pdf.read_bytes(), sorted(p.name for p in tmp_path.iterdir())

    def test_libreoffice_produces_nothing_keeps_old_pdf_and_reports_failure(self):
        how, data, names = self._run(lambda *a, **k: None)
        self.assertNotEqual(how, 'LibreOffice')
        self.assertIn('LibreOffice 변환 실패', how)
        self.assertEqual(data, b'OLD PDF')
        self.assertNotIn('홍길동_이력서.building.pdf', names)

    def test_libreoffice_timeout_is_reported_not_raised(self):
        def fake_run(*a, **k):
            raise build_resume.subprocess.TimeoutExpired(cmd='soffice', timeout=240)
        how, data, _ = self._run(fake_run)
        self.assertIn('240초', how)
        self.assertEqual(data, b'OLD PDF')

    def test_libreoffice_success_replaces_pdf(self):
        def fake_run(args, **k):
            outdir = Path(args[args.index('--outdir') + 1])
            (outdir / (Path(args[-1]).stem + '.pdf')).write_bytes(b'NEW PDF')
        how, data, names = self._run(fake_run)
        self.assertEqual(how, 'LibreOffice')
        self.assertEqual(data, b'NEW PDF')
        self.assertNotIn('홍길동_이력서.building.pdf', names)

    def test_placeholder_patterns_from_all_modules_are_caught(self):
        pat = re.compile(r'\[[^\]\n]*(?:확인 필요|입력 필요)[^\]\n]*\]|\[추정\]|\[X\]|\[TODO[^\]]*\]')
        src = (FORMAT_DIR / 'scripts' / 'build_resume.py').read_text(encoding='utf-8')
        self.assertIn(pat.pattern, src)
        for s in ('[확인 필요: 재직 기간?]', '[수치 확인 필요]', '[이메일 입력 필요]', '[추정]'):
            self.assertTrue(pat.search(s), s)
        self.assertFalse(pat.search('[블로그](https://example.com)'))


if __name__ == '__main__':
    unittest.main()

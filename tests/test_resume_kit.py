import hashlib
import json
import re
import shutil
import struct
import sys
import tempfile
import unittest
import zipfile
import zlib
from pathlib import Path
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


def _has_pdf_exporter():
    if sys.platform == 'win32':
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
            notes, bad = build_resume.check(pdf_path, blocks, order, tmp_path / '_render')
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
                mg_notes, mg_bad = build_resume.check(mg_pdf, blocks, order, None)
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
            ed_notes, ed_bad = build_resume.check(ed_pdf, eb, ed_order, None)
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
        import os
        import subprocess
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / 'in.md'
            src.write_bytes('---\nname: 홍길동\nheadline: h\nfile: ../밖/x(최종)\nphoto: 없음\n---\n## 요약\n- a {빈칸}\n'
                            .encode('utf-8-sig'))
            r = subprocess.run([sys.executable, str(FORMAT_DIR / 'scripts' / 'build_resume.py'), 'in.md', '--pdf', 'none'],
                               cwd=tmp, capture_output=True, text=True, encoding='utf-8', errors='replace',
                               env={**os.environ, 'PYTHONUTF8': '1'})
            self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
            self.assertTrue((Path(tmp) / '밖x최종.docx').exists(), r.stdout)
            self.assertIn('빈칸 1곳', r.stdout)

    def test_locked_output_pdf_keeps_old_file_and_reports(self):
        from unittest import mock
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
        from unittest import mock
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

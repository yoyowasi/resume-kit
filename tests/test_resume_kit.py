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
- 첫 번째 불릿
- 두 번째 불릿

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
            # Normal autoSpaceDE/DN disabled
            nppr = doc.styles['Normal'].element.pPr
            self.assertIsNotNone(nppr.find(qn('w:autoSpaceDE')))
            self.assertEqual(nppr.find(qn('w:autoSpaceDE')).get(qn('w:val')), '0')
            self.assertEqual(nppr.find(qn('w:autoSpaceDN')).get(qn('w:val')), '0')

            # Name quote stripped & Title has no quotes
            self.assertEqual(doc.paragraphs[0].text, '김테스트')

            # Contact paragraph uses 9pt, #2B3A45, and NBSP after bold label
            contact_p = next(p for p in doc.paragraphs if '010-1234-5678' in p.text)
            self.assertIn('GitHub\u00a0github.com/test-user', contact_p.text)
            self.assertEqual(contact_p.runs[0].font.size.pt, 9)
            self.assertEqual(str(contact_p.runs[0].font.color.rgb), '2B3A45')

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
            else:
                self.assertLessEqual(page_count, 2)

            # Summary mentioning "기술 스택" & "경력" must NOT trigger false positive order failure
            edge_md = """---
name: 김테스트
headline: 백엔드 개발자
photo: 없음
---

## 요약

- Java 기반 백엔드, 핵심 기술 스택 정비 및 경력 요약

## 경력

### 한빛소프트웨어 | 백엔드 개발자 | 2023.03 ~ 현재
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
            build_resume.export_pdf(ed_docx, ed_pdf, exporter)
            ed_notes, ed_bad = build_resume.check(ed_pdf, eb, ed_order, None)
            self.assertFalse(ed_bad)
            self.assertIn('섹션 읽기 순서 정상', ed_notes)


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


if __name__ == '__main__':
    unittest.main()

"""resume-kit 기본 양식: 이력서 Markdown → DOCX(+PDF, 렌더링 PNG, 자동 점검).

쓰는 법
    python build_resume.py <이력서.md> [--out-dir 폴더] [--pdf auto|word|libreoffice|none] [--render]

입력 형식은 ../templates/resume.template.md 를 본다. 요약하면:
    ---                         # 머리말(frontmatter)
    name: 이름
    headline: 직무 한 줄
    subline: 현재 회사 · 직함 · 기간       (선택)
    contact: **전화** {빈칸}   **이메일** {빈칸}   (선택, 한 줄 그대로)
    links: 블로그·포트폴리오 주소 (선택, 연락처 다음 줄)
    photo: 빈칸 | 사진.jpg | 없음   (선택, 기본 '빈칸' = 오른쪽 위 빈 사진 틀)
    font: 맑은 고딕            (선택, 글꼴)
    file: 이름_직무_이력서       (선택, 파일 이름. 기본 '이름_이력서')
    ---
    ## 섹션                    # 요약, 경력, 프로젝트, 기술 스택, 학력, 자격 등
    ### 회사 | 직함 | 기간      # 회사(조직) 줄. 기간은 오른쪽 정렬. '회사 | 기간' 2칸도 됨. 가운데 칸이 여럿이면 ' · '로 잇는다
    > 한 줄 소개               # 회사 아래 회색 한 줄(선택)
    #### 그룹                  # '|' 없는 4단계 제목 = 프로젝트 묶음(선택)
    #### 제목 | 기간            # '|' 있는 4단계 제목 = 프로젝트·트랙. '제목 | 소속 | 기간'이면 소속은 아랫줄, '제목 |'이면 기간 없음
    프로젝트: ...              # 제목 바로 아래, 첫 글머리표 전의 일반 줄 = 회색 메타 줄
    - 글머리표                  # **굵게** 가능. '*', '+'도 됨. 두 칸 이상 들여쓰면 하위 글머리표(한 단계)
    라벨 :: 값                  # 두 칸 행(기술 스택 등)
    항목 | 설명 | 기간          # 일반 줄의 '|' = 기간 오른쪽 정렬(학력·자격 등)
    {빈칸}                      # 밑줄 빈칸(사용자가 채울 자리)

필요: python-docx. 선택: pymupdf(점검·렌더링). PDF는 Windows+Word 또는 LibreOffice.
"""
import argparse
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from datetime import datetime, timezone
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.image.exceptions import InvalidImageStreamError, UnexpectedEndOfFileError, UnrecognizedImageError
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

HERE = Path(__file__).resolve().parent


class UserError(Exception):
    """사용자가 고칠 수 있는 문제. main이 한 줄로 알리고 종료 코드 2로 끝낸다."""

# ---- 기본 양식 값 (근거: ../references/format-guide.md)
FONT_PRIORITY = ('Pretendard', 'Pretendard Variable', 'Noto Sans KR', '맑은 고딕', 'NanumGothic')
FONT_ALIASES = {
    '맑은고딕': ('malgungothic', '맑은고딕'),
    'malgungothic': ('malgungothic', '맑은고딕'),
    'notosanskr': ('notosanskr',),
    'pretendard': ('pretendard',),
    'nanumgothic': ('nanumgothic', '나눔고딕'),
    '나눔고딕': ('nanumgothic', '나눔고딕'),
}
STYLE = {
    'font': '맑은 고딕',          # 기본 폴백 글꼴. 시스템에 Pretendard·Noto Sans KR이 있으면 우선 사용
    'page': (21.0, 29.7),          # A4
    'margin': (1.6, 1.5, 1.8, 1.8),  # 위, 아래, 왼쪽, 오른쪽(cm)
    'body': 10,                    # 본문 pt (10pt 미만으로 줄이지 않는다)
    'leading': 14.5,               # 본문 줄 간격 pt
    'name': 24, 'headline': 11.5, 'section': 12.5, 'org': 12, 'group': 10.5, 'meta': 9,
    'accent': '183C52',            # 짙은 청색: 이름·섹션 제목에만
    'text': '1A1D21', 'org_color': '111827', 'sub': '2B3A45', 'grey': '505760',
    'rule': 'B7C3CC', 'hairline': 'E2E8EE',
    # 간격(pt): 묶음 안은 촘촘히, 묶음 사이는 넉넉히. 제목 위 > 제목 아래
    'gap_section': 13, 'gap_group': 11, 'gap_track': 8, 'gap_bullet': 2,
}
BLANK_TOKEN = '{빈칸}'
BLANK = '\u00a0' * 26   # 줄 끝에서도 밑줄이 남도록 NBSP. 연락처 3칸이 한 줄에 들어가는 길이
# 이메일은 영문·숫자 주소만(앞에 붙은 한글은 빼고)
EMAIL_RE = re.compile(r'[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}')
# 주소를 끊는 글자: 공백·쉼표·따옴표와 '·', '|', '<>'. 괄호는 짝을 보고 따로 자른다
_URL_CHAR = r'[^\s,;·→|<>\[\]"“”‘’「」]'
LINK_RE = re.compile(
    r'(?P<url>(?i:https?)://' + _URL_CHAR + r'+)'
    r'|(?<![A-Za-z0-9._%+-])(?P<mail>' + EMAIL_RE.pattern + r')'
    r'|(?<![\w.@/-])(?P<host>(?:[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?\.)+[A-Za-z]{2,}(?![A-Za-z0-9-]))'
    r'(?::\d+)?(?P<path>/' + _URL_CHAR + r'*)?'
)
SITE_HOST = re.compile(   # 경로가 없어도 주소로 보는 곳
    r'^www\.|(?:^|\.)(?:github\.com|gitlab\.com|velog\.io|tistory\.com|linkedin\.com|notion\.site|medium\.com|github\.io'
    r'|gitlab\.io|vercel\.app|netlify\.app|web\.app|firebaseapp\.com|pages\.dev|herokuapp\.com|blog\.naver\.com)$', re.I)
COMMON_TLD = {'com', 'net', 'org', 'io', 'dev', 'app', 'me', 'kr', 'co', 'ai', 'site', 'page', 'tech', 'blog', 'xyz', 'info', 'edu'}
# 기술 이름·파일 이름을 주소로 착각하지 않게 한다(Node.js/Express, ASP.NET/Blazor, docs.md/…)
TECH_NAME = {'asp.net', 'vb.net', 'ado.net', 'ml.net', 'socket.io'}
FILE_EXT = set('js jsx ts tsx mjs cjs vue py java kt go rs rb php cs vb cpp html htm css scss json yml yaml xml toml ini md txt csv sql '
               'sh ps1 bat exe dll jar war zip gz tar pdf doc docx xls xlsx ppt pptx hwp hwpx png jpg jpeg gif svg webp'.split())
JOSA = re.compile(r'(?<=[!-~])(?:에서는|에서도|에서|에는|에도|에게|에|으로는|으로|로는|로|까지|부터|보다|처럼|입니다|이며|이고|이나'
                  r'|은|는|이|가|을|를|의|와|과|도|(?<!\d)만)$')   # '1만'의 '만'은 숫자의 일부다


def _is_site(host, path):
    if SITE_HOST.search(host):
        return True
    labels = host.split('.')
    tld = labels[-1]
    if host.lower() in TECH_NAME or tld.lower() in FILE_EXT or not (tld.islower() or tld.isupper()):
        return False
    if path and re.match('[A-Z][a-z]', host) and path[1:2].isupper():   # 'Draw.io/Figma'처럼 도구 이름을 나열한 것
        return False
    return bool(path) or (len(labels) > 2 and tld.lower() in COMMON_TLD)


def _trim_url(url):
    """주소 끝에 붙은 문장부호·조사·짝 없는 괄호를 떼어 낸다."""
    depth, opened = 0, 0
    for i, ch in enumerate(url):
        if ch == '(':
            if depth == 0:
                opened = i
            depth += 1
        elif ch == ')':
            depth -= 1
            if depth < 0:
                url = url[:i]
                break
            # 'github.com/a/b(개인)'처럼 주소에 붙여 쓴 한글 설명. 위키의 '자바_(언어)'는 주소의 일부다
            if depth == 0 and re.search('[가-힣]', url[opened:i]) and url[opened - 1] not in '_-/':
                url = url[:opened]
                break
    else:
        if depth > 0:
            url = url[:opened]
    url = url.rstrip(".;:!?'")
    # 마지막 칸에 다른 한글이 있으면 한글 주소(…/모놀리식에서-msa로)이므로 조사로 보지 않는다
    m = JOSA.search(url)
    if m and not re.search('[가-힣]', url[url.rfind('/') + 1:m.start()]):
        url = url[:m.start()].rstrip(".;:!?'")
    return url


def find_links(text):
    """글에서 주소·이메일을 찾아 (시작, 끝, 연결 대상) 목록으로 돌려준다."""
    found = []
    for m in LINK_RE.finditer(text):
        if m['mail']:
            found.append((m.start(), m.end(), 'mailto:' + m['mail']))
            continue
        if m['host'] and not _is_site(m['host'], m['path']):
            continue
        url = _trim_url(m.group(0))
        found.append((m.start(), m.start() + len(url), url if m['url'] else 'https://' + url))
    return found


def meta_links(text):
    """제목 아래 회색 줄에서 연결할 주소만 고른다. '기술: build.gradle/pom.xml'이 링크가 되지 않게,
    http(s) 주소와 잘 알려진 사이트가 아니면 '링크:' 뒤에 적은 것만 인정한다."""
    label = re.search(r'링크\s*(?:\*\*)?\s*:', text)
    allowed = {uri for _, _, uri in find_links(text[label.end():])} if label else set()
    for start, end, uri in find_links(text):
        if text[start:end].lower().startswith('http') or SITE_HOST.search(re.split('[/:]', text[start:end])[0]):
            allowed.add(uri)
    return allowed


def doubtful_links(text):
    """한글이 끝에 붙은 주소. 조사인지 주소의 일부인지 글자만으로는 알 수 없어 사람이 확인해야 한다."""
    return [text[start:end] for start, end, _ in find_links(text)
            if re.match('[가-힣]', text[end:]) or re.search('[가-힣]$', text[start:end])]


def _norm_font(name):
    return re.sub(r'[\s_-]+', '', name).lower()


FONT_STYLE_WORD = re.compile(
    r'[\s_-]+(?:thin|extra ?light|ultra ?light|light|demi ?light|semi ?light|regular|medium|semi ?bold|demi ?bold|bold'
    r'|extra ?bold|ultra ?bold|black|heavy|italic|vf|variablefont(?:_\w+)?)$', re.I)


def font_names(name):
    """글꼴 이름 하나에서 비교용 이름 집합을 만든다. 'A & B' 묶음은 나누고, 굵기 이름을 뗀 가족 이름도 넣는다."""
    names = set()
    for part in name.split('&'):
        part = part.strip()
        names.add(_norm_font(part))
        while FONT_STYLE_WORD.search(part):
            part = FONT_STYLE_WORD.sub('', part)
        names.add(_norm_font(part))
    names.discard('')
    return names


def installed_fonts():
    """시스템에 설치된 글꼴 이름(정규화 문자열 집합)을 표준 라이브러리만으로 수집한다."""
    names = set()
    if sys.platform == 'win32':
        import winreg
        for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                with winreg.OpenKey(hive, r'SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts') as key:
                    count = winreg.QueryInfoKey(key)[1]
                    for i in range(count):
                        val_name, file_name, _ = winreg.EnumValue(key, i)
                        clean_reg = re.sub(r'\s*\([^)]*\)\s*$', '', val_name)
                        names |= font_names(clean_reg) | font_names(Path(str(file_name)).stem)
            except OSError:
                pass
        for fdir in (Path(r'C:\Windows\Fonts'), Path(os.environ.get('LOCALAPPDATA', '')) / 'Microsoft' / 'Windows' / 'Fonts'):
            if fdir.is_dir():
                try:
                    for p in fdir.iterdir():
                        if p.suffix.lower() in ('.ttf', '.otf', '.ttc'):
                            names |= font_names(p.stem)
                except OSError:
                    pass
    else:
        fc = shutil.which('fc-list')
        if fc:
            try:
                r = subprocess.run([fc, ':', 'family'], capture_output=True, text=True,
                                   encoding='utf-8', errors='replace', timeout=10)
                if r.returncode == 0:
                    for line in r.stdout.splitlines():
                        for part in line.split(','):
                            names |= font_names(part)
            except (OSError, subprocess.SubprocessError):
                pass
    names.discard('')
    return names


def resolve_font(requested, available=None):
    """요청 글꼴 또는 PDF 우선순위에 따라 실제 사용할 글꼴을 고른다.
    반환값: (선택된 글꼴 이름, 자동 선택 여부, 명시 글꼴 미설치 경고 여부)."""
    avail = installed_fonts() if available is None else available

    def _matches(candidate):
        keys = FONT_ALIASES.get(_norm_font(candidate), (_norm_font(candidate),))
        return any(k in avail for k in keys)   # 부분 일치로 보면 NanumGothicCoding을 NanumGothic으로 착각한다

    if requested:
        req = requested.strip()
        if req:
            return req, False, bool(avail) and not _matches(req)
    for cand in FONT_PRIORITY:
        if _matches(cand):
            return cand, True, False
    return STYLE['font'], True, False


# ---------------------------------------------------------------- 입력 읽기
def parse(md):
    meta, body = {}, md
    m = re.match(r'^---\s*\n(.*?)\n---\s*\n', md, re.S)
    if m:
        for line in m.group(1).splitlines():
            if ':' in line and not line.lstrip().startswith('#'):
                k, v = line.split(':', 1)
                v = v.strip()
                # 값 전체가 따옴표 한 쌍으로 감싸였을 때만 벗긴다('"고객" 만족 "NPS"' 같은 값은 그대로)
                if len(v) >= 2 and v[0] == v[-1] and v[0] in ('"', "'") and v[0] not in v[1:-1]:
                    v = v[1:-1]
                meta[k.strip()] = v
        body = md[m.end():]
    body = re.sub(r'<!--.*?-->', '', body, flags=re.S)   # 여러 줄 주석은 결과물에 넣지 않는다
    for key in ('name', 'headline'):
        if not meta.get(key):
            raise SystemExit(f'머리말에 {key}가 없습니다.')

    blocks = []   # (kind, payload)
    since_heading = False   # 제목 다음, 첫 글머리표 전인지(메타 줄 판정)
    section = ''
    list_indent = None   # 이어지는 글머리표 묶음의 첫 들여쓰기(하위 글머리표 판정)
    for raw in body.splitlines():
        s = raw.strip()
        if not s:
            continue
        bullet = re.match(r'[-*+•]\s+(.+)', s)
        if bullet and not re.fullmatch(r'(?:[-*]\s*){3,}', s):
            line = raw.expandtabs(4)
            indent = len(line) - len(line.lstrip())
            if list_indent is None:
                list_indent = indent
            blocks.append(('subbullet' if indent >= list_indent + 2 else 'bullet', bullet.group(1).strip()))
            since_heading = False
            continue
        if not raw[0].isspace():   # 들여쓴 줄은 글머리표 묶음이 이어지는 것으로 본다
            list_indent = None
        if s.startswith('## '):
            section = s[3:].strip()
            blocks.append(('section', section))
            since_heading = False
        elif s.startswith('### '):
            parts = [p.strip() for p in s[4:].split('|')]
            blocks.append(('org', parts))
            since_heading = True
        elif s.startswith('#### '):
            parts = [p.strip() for p in s[5:].split('|')]
            blocks.append(('track' if len(parts) > 1 else 'group', parts))
            since_heading = len(parts) > 1
        elif s.startswith('> '):
            blocks.append(('note', s[2:].strip()))
        elif UNKNOWN_MD.match(s):   # 표 등을 항목 줄로 잘못 나누지 않고 그대로 둔 뒤 lint가 알린다
            blocks.append(('para', s))
        elif ' :: ' in s:
            label, value = s.split(' :: ', 1)
            blocks.append(('row', (label.strip(), value.strip())))
        elif since_heading:
            blocks.append(('meta', s))
        elif ENTRY_SECTION.search(section) and re.search(r'\s\|(\s|$)', s):
            # 학력·자격 등 목록 섹션의 '항목 | 설명 | 기간'. 끝에 남은 빈 칸('항목 |')은 버린다
            parts = [p.strip() for p in s.split('|')]
            while len(parts) > 1 and not parts[-1]:
                parts.pop()
            blocks.append(('entry', parts))
        else:
            blocks.append(('para', s))
    return meta, blocks


# '|'로 나눈 줄을 항목 줄(기간 오른쪽 정렬)로 읽는 섹션. 그 밖의 섹션에서는 '|'를 글자 그대로 둔다
ENTRY_SECTION = re.compile(r'학력|교육|자격|수상|어학|활동|대외')
UNKNOWN_MD = re.compile(r'\||```|~~~|#{1,6}\s|!\[|(?:-{3,}|\*{3,}|_{3,})$')   # 표·코드 블록·다른 단계 제목·그림·가로줄
CODE_STAR = '\ue000'   # 인라인 코드 안의 '*'를 굵게 표시와 구분하려는 임시 글자


def _clean_inline(text):
    """인라인 코드(`...`)와 마크다운 링크([라벨](URL))를 평문·URL 표기로 정리한다."""
    def _link(m):
        label, url = m.group(1).strip(), re.sub(r'^mailto:', '', m.group(2), flags=re.I)
        if not label or label == url:
            return url
        return f'{label} ({url})'
    text = re.sub(r'\[([^\]]*)\]\(((?:[^()\s]|\([^()\s]*\))+)\)', _link, text)
    return re.sub(r'`([^`]+)`', lambda m: m.group(1).replace('*', CODE_STAR), text)


def plain(text):
    return re.sub(r'\*\*(.+?)\*\*', r'\1', _clean_inline(text)).replace(BLANK_TOKEN, '').replace(CODE_STAR, '*')


def flat_values(meta, blocks):
    vals = list(meta.values())
    for _, v in blocks:
        vals += [v] if isinstance(v, str) else list(v)
    return vals


# ---------------------------------------------------------------- DOCX 만들기
# ---------------------------------------------------------------- 사진 자리
PHOTO_W, PHOTO_H = 2.7, 3.6   # cm, 증명사진 3:4 비율
NO_PHOTO = {'없음', 'none', 'no', 'false', '끔'}


def blank_photo_png(w=270, h=360):
    """빈 사진 틀(연회색 바탕 + 회색 테두리) PNG. 외부 라이브러리 없이 만든다.
    Word에서 이 그림을 오른쪽 클릭 → '그림 바꾸기'로 실제 사진을 넣는다."""
    import struct
    import zlib
    fill, line, bw = (244, 246, 248), (183, 195, 204), 3
    rows = b''
    for y in range(h):
        row = bytearray(b'\x00')
        for x in range(w):
            row += bytes(line if (x < bw or y < bw or x >= w - bw or y >= h - bw) else fill)
        rows += bytes(row)

    def chunk(tag, data):
        return struct.pack('>I', len(data)) + tag + data + struct.pack('>I', zlib.crc32(tag + data) & 0xffffffff)
    png = b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0)) \
        + chunk(b'IDAT', zlib.compress(rows, 9)) + chunk(b'IEND', b'')
    return png


# EXIF 회전 값 → (시계 방향 각도, 좌우 뒤집기). 휴대폰 사진은 눕힌 채 저장하고 이 값으로 세우라고 적어 둔다
EXIF_TURN = {2: (0, True), 3: (180, False), 4: (180, True), 5: (270, True), 6: (90, False), 7: (90, True), 8: (270, False)}


def exif_turn(path):
    """JPEG의 EXIF 회전 값을 읽는다. Word는 DOCX에 든 그림의 EXIF를 보지 않아 직접 돌려야 한다."""
    import struct
    data = Path(path).read_bytes()
    pos = 2
    try:
        while data[:2] == b'\xff\xd8' and data[pos] == 0xff and data[pos + 1] not in (0xda, 0xd9):
            size = struct.unpack('>H', data[pos + 2:pos + 4])[0]
            seg = data[pos + 4:pos + 2 + size]
            if data[pos + 1] == 0xe1 and seg[:6] == b'Exif\x00\x00':
                tiff = seg[6:]
                e = '<' if tiff[:2] == b'II' else '>'
                ifd = struct.unpack(e + 'I', tiff[4:8])[0]
                for i in range(struct.unpack(e + 'H', tiff[ifd:ifd + 2])[0]):
                    at = ifd + 2 + 12 * i
                    if struct.unpack(e + 'H', tiff[at:at + 2])[0] == 0x0112:
                        return EXIF_TURN.get(struct.unpack(e + 'H', tiff[at + 8:at + 10])[0], (0, False))
                break
            pos += 2 + size
    except (IndexError, struct.error):   # 깨진 EXIF는 회전 정보가 없는 것으로 본다
        pass
    return 0, False


def add_photo(title_par, meta, text_width, base_dir):
    """머리말 photo: (없으면 기본) 빈 틀 | 사진 파일 경로 | 없음.
    오른쪽 위에 떠 있는 그림(텍스트 흐름 밖)으로 넣어 본문 읽기 순서에 끼지 않게 한다.
    반환값: (사진 포함 여부, 실제 사진 높이 cm)."""
    value = (meta.get('photo') or '빈칸').strip()
    if value.lower() in NO_PHOTO:
        return False, 0.0
    from copy import deepcopy
    turn, mirror = 0, False
    if value == '빈칸':   # 임시 파일 없이 메모리에서 만든다
        src, descr = io.BytesIO(blank_photo_png()), '사진 자리(그림 바꾸기로 사진 넣기)'
    else:
        src = Path(value)
        if not src.is_absolute():
            src = base_dir / src
        if not src.exists():
            raise SystemExit(f'사진 파일이 없습니다: {src}')
        turn, mirror = exif_turn(src)
        src, descr = str(src), f"{meta['name']} 사진"
    title_par.paragraph_format.right_indent = Cm(PHOTO_W + 0.5)
    max_w, max_h = Cm(PHOTO_W), Cm(PHOTO_H)
    sideways = turn in (90, 270)   # 그림 크기는 돌리기 전 값으로 적으므로, 옆으로 돌릴 때는 가로·세로 한도를 바꿔 잡는다
    try:
        shape = title_par.add_run().add_picture(src, **{'height' if sideways else 'width': max_w})
    except (UnrecognizedImageError, UnexpectedEndOfFileError, InvalidImageStreamError):
        raise UserError(f'사진을 읽지 못했습니다: {src} (webp·heic 등은 넣을 수 없습니다. JPG나 PNG로 바꿔 저장한 뒤 다시 실행)') from None
    tall = shape.width if sideways else shape.height
    if tall > max_h:
        scale = max_h / tall
        shape.width, shape.height = int(shape.width * scale), int(shape.height * scale)
    seen_w, seen_h = (shape.height, shape.width) if sideways else (shape.width, shape.height)
    inline = shape._inline
    if turn or mirror:
        xfrm = inline.find('.//' + qn('a:xfrm'))
        if turn:
            xfrm.set('rot', str(turn * 60000))
        if mirror:
            xfrm.set('flipH', '1')
    anchor = OxmlElement('wp:anchor')
    for k, v in {'distT': '0', 'distB': '0', 'distL': '114300', 'distR': '0', 'simplePos': '0',
                 'relativeHeight': '0', 'behindDoc': '0', 'locked': '0', 'layoutInCell': '1',
                 'allowOverlap': '1'}.items():
        anchor.set(k, v)
    simple = OxmlElement('wp:simplePos')
    simple.set('x', '0')
    simple.set('y', '0')
    anchor.append(simple)
    # 위치는 돌리기 전 틀의 왼쪽 위 기준이고 회전은 가운데를 축으로 하므로, 돌린 뒤 모습이 오른쪽 위에 오게 맞춘다
    for tag, rel, off in (('wp:positionH', 'margin', int(text_width - (seen_w + shape.width) / 2)),
                          ('wp:positionV', 'paragraph', int((seen_h - shape.height) / 2))):
        pos = OxmlElement(tag)
        pos.set('relativeFrom', rel)
        o = OxmlElement('wp:posOffset')
        o.text = str(off)
        pos.append(o)
        anchor.append(pos)
    anchor.append(deepcopy(inline.find(qn('wp:extent'))))
    wrap = OxmlElement('wp:wrapSquare')
    wrap.set('wrapText', 'bothSides')
    anchor.append(wrap)
    for tag in ('wp:docPr', 'wp:cNvGraphicFramePr', 'a:graphic'):
        n = inline.find(qn(tag))
        if n is not None:
            anchor.append(deepcopy(n))
    anchor.find(qn('wp:docPr')).set('descr', descr)
    inline.getparent().replace(inline, anchor)
    return True, seen_h / 360000


# w:pPr 자식은 순서가 정해져 있다(어기면 엄격한 검사기·일부 프로그램이 문서를 거부한다)
_AFTER_PBDR = ('w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap', 'w:overflowPunct', 'w:topLinePunct',
               'w:autoSpaceDE', 'w:autoSpaceDN')
_AFTER_AUTOSPACE = ('w:bidi', 'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind', 'w:contextualSpacing',
                    'w:mirrorIndents', 'w:suppressOverlap', 'w:jc', 'w:textDirection', 'w:textAlignment',
                    'w:textboxTightWrap', 'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange')


def _add_border(par, side, size, space, color):
    bdr = OxmlElement('w:pBdr')
    line = OxmlElement('w:' + side)
    for k, v in [('val', 'single'), ('sz', size), ('space', space), ('color', color)]:
        line.set(qn('w:' + k), v)
    bdr.append(line)
    par._p.get_or_add_pPr().insert_element_before(bdr, *_AFTER_PBDR, *_AFTER_AUTOSPACE)


# 글자 폭(1/1000em). Word가 실제로 놓는 간격을 2026-12-22에 재서 옮겼다. 순서는 공백(32)부터 '~'(126)까지, 보통·굵게.
# 글꼴 파일을 열지 않고도 '기간이 한 줄에 들어가는지'를 정하려고 둔다
FONT_EM = {
    'notosanskr': (920, (
        '224 324 474 555 555 921 680 278 338 338 468 555 278 348 278 393 555 555 555 555 555 555 555 555 555 555 '
        '278 278 555 555 555 474 947 609 657 638 688 589 552 689 728 293 535 646 543 812 723 743 633 743 635 596 '
        '599 721 575 878 573 531 603 338 393 338 555 559 606 563 618 510 620 554 325 564 607 276 276 552 285 926 '
        '611 606 620 620 388 468 377 607 521 803 498 521 475 338 270 338 555',
        {'·': 561, '–': 536, '—': 894, '“': 474, '”': 474, '’': 278, '…': 1000, '→': 1000}), (
        '228 371 575 590 590 963 740 325 378 378 540 590 325 371 325 387 590 590 590 590 590 590 590 590 590 590 '
        '325 325 590 590 590 515 1008 641 682 656 714 615 585 718 757 330 568 686 578 853 749 770 667 770 683 624 '
        '625 748 619 915 627 580 613 378 387 378 590 567 620 591 644 527 644 581 372 597 640 304 306 604 315 964 '
        '641 626 644 644 437 495 421 637 576 864 562 575 511 378 300 378 590',
        {'·': 592, '–': 544, '—': 908, '“': 575, '”': 575, '’': 325, '…': 1000, '→': 1000})),
    'malgungothic': (1000, (
        '351 288 396 606 551 836 817 232 305 305 425 701 218 410 218 396 551 551 551 551 551 551 551 551 551 551 '
        '218 218 701 701 701 459 979 659 583 635 718 517 498 701 724 270 360 590 480 917 766 773 571 773 610 543 '
        '534 703 635 954 601 564 583 305 763 305 701 425 272 520 601 473 602 535 316 602 579 246 246 506 246 880 '
        '578 599 601 602 353 433 346 578 487 736 466 492 462 305 239 305 701',
        {'·': 218, '–': 514, '—': 1025, '“': 378, '”': 378, '’': 231, '…': 740, '→': 950}), (
        '351 324 477 608 579 876 857 281 359 359 456 719 263 413 263 438 579 579 579 579 579 579 579 579 579 579 '
        '263 263 719 719 719 453 979 704 637 638 745 539 524 722 769 311 431 646 513 964 797 776 615 776 654 566 '
        '583 731 671 1010 653 606 611 358 763 358 719 425 309 543 626 487 626 550 372 626 607 275 279 556 275 924 '
        '609 620 626 626 394 462 384 609 537 795 539 536 483 358 309 358 719',
        {'·': 263, '–': 514, '—': 1025, '“': 472, '”': 472, '’': 279, '…': 883, '→': 1000})),
}
PERIOD_GAP = 6   # 제목과 기간 사이 최소 간격(pt)


def _char_em(c, font, bold):
    if unicodedata.category(c) in ('Mn', 'Me', 'Cf'):   # 결합 문자·이모지 연결자는 자리를 차지하지 않는다
        return 0
    hangul, *weights = FONT_EM[font]
    ascii_em, symbols = weights[bold]
    if '가' <= c <= '힣':
        return hangul
    c = {'\u00a0': ' ', '‘': '’'}.get(c, c)
    if ' ' <= c <= '~':
        return int(ascii_em.split()[ord(c) - 32])
    return symbols.get(c, 1400 if ord(c) > 0xffff else 1000)   # 이모지는 넓다


def est_width(text, size, font='', bold=False, blank_len=len(BLANK)):
    """한 줄로 놓았을 때의 폭(pt). '**굵게**' 부분은 굵은 글자 폭으로 잰다."""
    key = {'맑은고딕': 'malgungothic'}.get(_norm_font(font), _norm_font(font))
    fonts, slack = ([key], 1.0) if key in FONT_EM else (list(FONT_EM), 1.02)   # 재 보지 않은 글꼴은 넓은 쪽으로 잡는다
    total = 0
    for part in re.split(r'(\*\*.+?\*\*)', _clean_inline(text)):
        heavy = bold or (len(part) > 4 and part.startswith('**') and part.endswith('**'))
        shown = re.sub(r'^\*\*(.+)\*\*$', r'\1', part).replace(BLANK_TOKEN, '\u00a0' * blank_len).replace(CODE_STAR, '*')
        total += sum(max(_char_em(c, f, heavy) for f in fonts) for c in shown)
    return total / 1000 * size * slack


def build(meta, blocks, out_path, st, base_dir=Path('.'), font=None):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(st['page'][0]), Cm(st['page'][1])
    sec.top_margin, sec.bottom_margin, sec.left_margin, sec.right_margin = (Cm(v) for v in st['margin'])
    sec.header_distance = sec.footer_distance = Cm(.7)   # 머리말·바닥글 위치(종이 끝에서). 위아래 여백(1.5~1.6cm)보다 작아야 본문과 겹치지 않는다
    text_width = sec.page_width - sec.left_margin - sec.right_margin
    if font is None:
        font, _, _ = resolve_font(meta.get('font'))

    for style in doc.styles:   # 모든 문자 스타일 글꼴 고정(테마 글꼴 제거)
        if style.type == 1:
            style.font.name = font
            style.font.color.rgb = RGBColor.from_string(st['text'])
            pr = style.element.get_or_add_rPr()
            rf = pr.find(qn('w:rFonts'))
            if rf is None:
                rf = OxmlElement('w:rFonts')
                pr.insert(0, rf)
            for k in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
                rf.set(qn('w:' + k), font)
            for k in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme'):
                rf.attrib.pop(qn('w:' + k), None)
    normal = doc.styles['Normal']
    normal.font.size = Pt(st['body'])
    normal.paragraph_format.line_spacing = Pt(st['leading'])
    normal.paragraph_format.space_after = Pt(3)   # 문단 뒤 3pt: 개조식 줄을 구분할 만큼만 띄워 한 쪽에 더 담는다
    normal.paragraph_format.widow_control = True
    nppr = normal.element.get_or_add_pPr()
    for tag in ('w:autoSpaceDE', 'w:autoSpaceDN'):   # 한글-영문/숫자 자동 벌어짐 해제
        for existing in nppr.findall(qn(tag)):
            nppr.remove(existing)
        el = OxmlElement(tag)
        el.set(qn('w:val'), '0')
        nppr.insert_element_before(el, *_AFTER_AUTOSPACE)
    for name, size in [('Title', st['name']), ('Subtitle', st['headline']),
                       ('Heading 1', st['section']), ('Heading 2', st['org'])]:
        s = doc.styles[name]
        s.font.size = Pt(size)
        s.font.bold = name != 'Subtitle'
        s.font.italic = False
        for el in s.element.xpath('./w:rPr/w:spacing | ./w:rPr/w:kern | .//w:pBdr'):
            el.getparent().remove(el)   # Word 기본 자간·커닝·테두리 제거(한글이 벌어져 보임)
        s.paragraph_format.space_before = Pt(st['gap_section'] if name == 'Heading 1' else 0)
        s.paragraph_format.space_after = Pt(4 if name == 'Heading 1' else 2)
        s.paragraph_format.keep_with_next = True
        s.paragraph_format.line_spacing = Pt(size + (4 if name == 'Heading 2' else 5))
    for name in ('Title', 'Heading 1'):
        doc.styles[name].font.color.rgb = RGBColor.from_string(st['accent'])
    doc.styles['Subtitle'].font.color.rgb = RGBColor.from_string(st['sub'])
    doc.styles['Heading 2'].font.color.rgb = RGBColor.from_string(st['org_color'])

    # 글머리표(편집 가능한 번호 매기기, 점은 차분한 회색)
    numroot = doc.part.numbering_part.element
    ab = OxmlElement('w:abstractNum')
    ab.set(qn('w:abstractNumId'), '70')
    for level, mark, left in (('0', '•', '190'), ('1', '–', '420')):   # 하위는 한 단계 안쪽에 짧은 줄표
        lvl = OxmlElement('w:lvl')
        lvl.set(qn('w:ilvl'), level)
        for tag, val in [('start', '1'), ('numFmt', 'bullet'), ('lvlText', mark), ('lvlJc', 'left')]:
            el = OxmlElement('w:' + tag)
            el.set(qn('w:val'), val)
            lvl.append(el)
        ppr = OxmlElement('w:pPr')
        tabs = OxmlElement('w:tabs')
        tab = OxmlElement('w:tab')
        tab.set(qn('w:val'), 'num')
        tab.set(qn('w:pos'), left)
        tabs.append(tab)
        ppr.append(tabs)
        ind = OxmlElement('w:ind')
        ind.set(qn('w:left'), left)
        ind.set(qn('w:hanging'), '190')
        ppr.append(ind)
        lvl.append(ppr)
        bullet_rpr = OxmlElement('w:rPr')
        bullet_col = OxmlElement('w:color')
        bullet_col.set(qn('w:val'), st['grey'])
        bullet_rpr.append(bullet_col)
        lvl.append(bullet_rpr)
        ab.append(lvl)
    first = numroot.find(qn('w:num'))
    (first.addprevious if first is not None else numroot.append)(ab)
    num = OxmlElement('w:num')
    num.set(qn('w:numId'), '70')
    aid = OxmlElement('w:abstractNumId')
    aid.set(qn('w:val'), '70')
    num.append(aid)
    numroot.append(num)

    def _add_hyperlink(p, display_text, uri, size=None, color=None, bold=None):
        """밑줄·파란색 없이 PDF에서 클릭 가능한 외부 링크(w:hyperlink)를 넣는다."""
        r_id = p.part.relate_to(uri, RT.HYPERLINK, is_external=True)
        hl = OxmlElement('w:hyperlink')
        hl.set(qn('r:id'), r_id)
        r = OxmlElement('w:r')
        rpr = OxmlElement('w:rPr')
        rf = OxmlElement('w:rFonts')
        for k in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
            rf.set(qn('w:' + k), font)
        rpr.append(rf)
        if bold is True:
            rpr.append(OxmlElement('w:b'))
        elif bold is False:
            b_el = OxmlElement('w:b')
            b_el.set(qn('w:val'), '0')
            rpr.append(b_el)
        col_el = OxmlElement('w:color')
        col_el.set(qn('w:val'), color or st['text'])
        rpr.append(col_el)
        if size:
            hp = str(int(round(size * 2)))
            for stag in ('w:sz', 'w:szCs'):
                sz_el = OxmlElement(stag)
                sz_el.set(qn('w:val'), hp)
                rpr.append(sz_el)
        u_el = OxmlElement('w:u')
        u_el.set(qn('w:val'), 'none')
        rpr.append(u_el)
        r.append(rpr)
        t_el = OxmlElement('w:t')
        t_el.set(qn('xml:space'), 'preserve')
        t_el.text = display_text
        r.append(t_el)
        hl.append(r)
        p._p.append(hl)

    def _emit_plain_or_link(p, text_seg, size=None, color=None, bold=None, linkify=False):
        if not linkify:
            r = p.add_run(text_seg)
            if bold is not None:
                r.bold = bold
            if size:
                r.font.size = Pt(size)
            if color:
                r.font.color.rgb = RGBColor.from_string(color)
            return
        pos = 0
        for start, end, uri in find_links(text_seg):
            if linkify is not True and uri not in linkify:
                continue
            if start > pos:
                _emit_plain_or_link(p, text_seg[pos:start], size, color, bold, False)
            _add_hyperlink(p, text_seg[start:end], uri, size=size, color=color, bold=bold)
            pos = end
        if pos < len(text_seg):
            _emit_plain_or_link(p, text_seg[pos:], size, color, bold, False)

    def runs(p, text, size=None, color=None, bold=None, blank=BLANK, linkify=False):
        """**굵게**, `코드`, [링크](URL), {빈칸}을 해석해 run으로 넣는다. linkify는 True(모든 주소) 또는 연결할 주소 집합."""
        for part in re.split(r'(\*\*.+?\*\*|\{빈칸\})', _clean_inline(text)):
            if not part:
                continue
            if part == BLANK_TOKEN:
                r = p.add_run(blank)
                r.underline = True
                if bold is not None:
                    r.bold = bold
                if size:
                    r.font.size = Pt(size)
                if color:
                    r.font.color.rgb = RGBColor.from_string(color)
            elif part.startswith('**') and part.endswith('**'):
                for sub in re.split(r'(\{빈칸\})', part[2:-2]):
                    if not sub:
                        continue
                    if sub != BLANK_TOKEN:
                        _emit_plain_or_link(p, sub.replace(CODE_STAR, '*'), size, color, True, linkify)
                        continue
                    r = p.add_run(blank)
                    r.underline = True
                    r.bold = True
                    if size:
                        r.font.size = Pt(size)
                    if color:
                        r.font.color.rgb = RGBColor.from_string(color)
            else:
                _emit_plain_or_link(p, part.replace(CODE_STAR, '*'), size, color, bold, linkify)
        return p

    def para(text='', size=None, color=None, bold=None, before=None, after=None, keep=False, style=None,
             blank=BLANK, right_indent=None, linkify=False):
        p = doc.add_paragraph(style=style)
        if text:
            runs(p, text, size, color, bold, blank, linkify=linkify)
        if before is not None:
            p.paragraph_format.space_before = Pt(before)
        if after is not None:
            p.paragraph_format.space_after = Pt(after)
        if right_indent is not None:
            p.paragraph_format.right_indent = right_indent
        p.paragraph_format.keep_with_next = keep
        return p

    def right_period(p, period, size, title_pt):
        if not period:   # '제목 |'처럼 기간을 일부러 비운 줄
            return
        p.paragraph_format.tab_stops.add_tab_stop(text_width, WD_TAB_ALIGNMENT.RIGHT)
        if title_pt + est_width(period, size, font, blank_len=14) + PERIOD_GAP > text_width / 12700:
            p.add_run().add_break()   # 한 줄에 다 못 들어가면 기간이 여백 밖으로 밀려 잘리므로 다음 줄 오른쪽에 둔다
        r = p.add_run('\t')
        r.bold = False
        r.font.size = Pt(size)
        r.font.color.rgb = RGBColor.from_string(st['grey'])
        runs(p, period, size=size, color=st['grey'], bold=False, blank='\u00a0' * 14)

    def section_title(text):
        _add_border(runs(doc.add_paragraph(style='Heading 1'), text), 'bottom', '6', '2', st['rule'])   # 제목 아래 얇은 선

    def est_lines(text, font_pt, avail_pt, blank_len=26):
        s = plain(text).replace('**', '')
        w = sum(1.0 if ord(c) > 0x7f else 0.54 for c in s) * font_pt
        w += text.count(BLANK_TOKEN) * blank_len * 0.30 * font_pt
        return max(1, int((w + avail_pt - 1) // avail_pt))

    # ---- 머리글: 이름 → 직무 한 줄 → 현재 소속(선택) → 연락처(선택) → 링크(선택)
    title = doc.add_paragraph(meta['name'], 'Title')
    has_photo, photo_h_cm = add_photo(title, meta, text_width, base_dir)
    hdr_indent = Cm(PHOTO_W + 0.5) if has_photo else None
    avail_pt = (text_width - (hdr_indent if has_photo else 0)) / 12700
    p = runs(doc.add_paragraph(style='Subtitle'), meta['headline'])
    p.paragraph_format.space_after = Pt(2)
    if hdr_indent is not None:
        p.paragraph_format.right_indent = hdr_indent
    hd_lines = est_lines(meta['headline'], st['headline'], avail_pt)
    last = p
    height = (st['name'] + 5) + hd_lines * (st['headline'] + 5) + 2   # 머리글 높이(pt) 추정
    if meta.get('subline'):
        last = para(meta['subline'], size=9.5, color=st['grey'], after=4, right_indent=hdr_indent)
        height += est_lines(meta['subline'], 9.5, avail_pt) * st['leading'] + 4
    contact_blank = '\u00a0' * 16 if has_photo else BLANK
    contact_blank_len = 16 if has_photo else 26
    if meta.get('contact'):
        ctext = re.sub(r'(\*\*[^*]+\*\*) +', '\\1\u00a0', meta['contact'])
        last = para(ctext, size=9, color=st['sub'], after=2 if meta.get('links') else 6,
                    blank=contact_blank, right_indent=hdr_indent, linkify=True)
        height += est_lines(ctext, 9, avail_pt, contact_blank_len) * st['leading'] + (2 if meta.get('links') else 6)
    if meta.get('links'):
        ltext = re.sub(r'(\*\*[^*]+\*\*) +', '\\1\u00a0', meta['links'])
        last = para(ltext, size=9, color=st['sub'], after=6, blank=contact_blank, right_indent=hdr_indent, linkify=True)
        height += est_lines(ltext, 9, avail_pt, contact_blank_len) * st['leading'] + 6
    if has_photo:   # 사진이 머리글보다 길면 첫 섹션 제목과 구분선이 사진 옆에 끼지 않게 띄운다
        need = photo_h_cm / 2.54 * 72 + 12 - height - st['gap_section']
        if need > 0:
            last.paragraph_format.space_after = Pt(last.paragraph_format.space_after.pt + need)

    # ---- 본문
    def label_cm(lbl):   # 굵은 라벨 폭 어림(cm): 한글 0.36, 영문·숫자 0.20, 여유 0.6
        return sum(0.36 if ord(c) > 0x7f else 0.20 for c in lbl) + 0.6

    row_widths = {}
    i = 0
    while i < len(blocks):
        if blocks[i][0] == 'row':
            j = i
            max_w = 0.0
            while j < len(blocks) and blocks[j][0] == 'row':
                lw = label_cm(blocks[j][1][0])
                if lw > max_w:
                    max_w = lw
                j += 1
            tab_cm = round(min(5.4, max(2.4, max_w)), 2)
            for idx_r in range(i, j):
                row_widths[idx_r] = tab_cm
            i = j
        else:
            i += 1

    order = []
    first_in_section = True
    nxt = [b[0] for b in blocks[1:]] + [None]
    for idx_b, ((kind, val), following) in enumerate(zip(blocks, nxt)):
        if kind == 'section':
            section_title(val)
            order.append(plain(val).strip())
            first_in_section = True
            continue
        if kind == 'org':
            p = doc.add_paragraph(style='Heading 2')
            if not first_in_section:   # 두 번째 회사부터 위 간격 + 옅은 구분선
                p.paragraph_format.space_before = Pt(st['gap_section'])
                _add_border(p, 'top', '4', '4', st['hairline'])
            runs(p, val[0])
            if len(val) > 1:   # 회사 | 직함(칸이 더 있으면 이어 붙임) | 기간
                right_period(p, val[-1], 9.5, est_width(val[0], st['org'], font, bold=True))
                mids = ' · '.join(m for m in val[1:-1] if m)
                if mids:
                    para(mids, size=9.5, color=st['sub'], after=2, keep=True)
        elif kind == 'note':
            para(val, size=9, color=st['grey'], after=4, keep=True)
        elif kind == 'group':
            para(val[0], bold=True, size=st['group'], color=st['sub'],
                 before=st['gap_group'] if not first_in_section else 5, after=3, keep=True)
        elif kind == 'track':
            p = para(val[0], bold=True, before=st['gap_track'] if not first_in_section else 0, after=1, keep=True)
            right_period(p, val[-1], 9, est_width(val[0], st['body'], font, bold=True))
            mids = ' · '.join(m for m in val[1:-1] if m)
            if mids:
                para(mids, size=st['meta'], color=st['sub'], after=3 if following != 'meta' else 1, keep=True)
        elif kind == 'meta':
            para(val, size=st['meta'], color=st['grey'], after=3 if following != 'meta' else 1, keep=True, linkify=meta_links(_clean_inline(val)))
        elif kind in ('bullet', 'subbullet'):
            p = para(val, after=st['gap_bullet'], keep=False)
            numpr = p._p.get_or_add_pPr().get_or_add_numPr()
            numpr.get_or_add_ilvl().val = int(kind == 'subbullet')
            numpr.get_or_add_numId().val = 70
            p.paragraph_format.keep_together = True
        elif kind == 'row':
            tab_cm = row_widths[idx_b]
            p = para(after=2, keep=following == 'row')
            p.paragraph_format.tab_stops.add_tab_stop(Cm(tab_cm))
            p.paragraph_format.left_indent = Cm(tab_cm)
            p.paragraph_format.first_line_indent = Cm(-tab_cm)
            # 라벨이 칸(상한 5.4cm)을 넘을 때만 값을 다음 줄 같은 위치에서 시작. 반올림 오차는 무시
            if label_cm(val[0]) > tab_cm + 0.05:
                runs(p, f'**{val[0]}**')
                p.add_run().add_break()
                runs(p, val[1])
            else:
                runs(p, f'**{val[0]}**\t{val[1]}')
        elif kind == 'entry':
            p = para(after=2, keep=False)
            runs(p, f'**{val[0]}**', blank='\u00a0' * 14)
            mids = [m for m in val[1:-1] if m]
            mid_text = '  ' + '  ·  '.join(mids) if mids else ''
            if mids:
                runs(p, mid_text, blank='\u00a0' * 14)
            if len(val) > 1:
                right_period(p, val[-1], 9, est_width(f'**{val[0]}**{mid_text}', st['body'], font, blank_len=14))
        elif kind == 'para':
            para(val, after=2)
        first_in_section = False

    # ---- 바닥글: 2쪽부터 이름 · 쪽 / 전체 (1쪽은 생략)
    sec.different_first_page_header_footer = True
    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    grey_rgb = RGBColor.from_string(st['grey'])

    def _footer_run(text=''):
        r = footer.add_run(text)
        r.font.size = Pt(8)   # 바닥글은 본문(10pt)보다 작게 해 본문과 구분한다
        r.font.color.rgb = grey_rgb
        return r

    def _footer_field(instr):
        for kind_fc in ('begin', None, 'separate', 'end'):
            r = _footer_run()
            if kind_fc is None:
                it = OxmlElement('w:instrText')
                it.set(qn('xml:space'), 'preserve')
                it.text = f' {instr} '
                r._r.append(it)
            else:
                fc = OxmlElement('w:fldChar')
                fc.set(qn('w:fldCharType'), kind_fc)
                r._r.append(fc)

    _footer_run(f"{meta['name']}  ·  ")
    _footer_field('PAGE')
    _footer_run(' / ')
    _footer_field('NUMPAGES')

    cp = doc.core_properties
    cp.title = f"{meta['name']} 이력서"
    cp.subject = plain(meta['headline'])
    cp.author = cp.last_modified_by = meta['name']
    cp.comments = ''
    cp.created = cp.modified = datetime.now(timezone.utc).replace(tzinfo=None, microsecond=0)
    try:
        doc.save(out_path)
    except PermissionError:
        raise UserError(f'{out_path.name}에 쓸 수 없습니다. Word 등 다른 프로그램에서 열려 있으면 닫고 다시 실행하세요') from None
    return order


# ---------------------------------------------------------------- PDF
def export_pdf(docx_path, final_pdf, how):
    # 임시 이름으로 만든 뒤 성공했을 때만 바꿔 끼운다(실패해도 기존 PDF가 남게)
    pdf_path = final_pdf.with_name(final_pdf.stem + '.building.pdf')
    if pdf_path.exists():
        pdf_path.unlink()
    result = _export(docx_path, pdf_path, how)
    if pdf_path.exists():
        try:
            pdf_path.replace(final_pdf)
        except PermissionError:
            pdf_path.unlink(missing_ok=True)
            return (f'{final_pdf.name}가 다른 프로그램(PDF 보기 등)에서 열려 있어 바꾸지 못함. '
                    '파일을 닫고 다시 실행')
    return result


def _export(docx_path, pdf_path, how):
    tried = []
    if how in ('auto', 'word') and sys.platform == 'win32':
        cmd = ['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
               str(HERE / 'export_pdf_word.ps1'), '-InputDocx', str(docx_path), '-OutputPdf', str(pdf_path)]
        word_err = ''
        for attempt in range(2):   # Word를 연달아 띄우면 COM이 한 번 실패할 때가 있어(0x80080005) 한 번 더
            try:
                r = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace',
                                   timeout=300)
            except subprocess.TimeoutExpired:
                # Word가 대화상자에서 멈춘 경우. 재시도해도 같아서 LibreOffice로 넘어간다
                word_err = '300초 안에 끝나지 않음(Word 대화상자가 떠 있는지 확인)'
                break
            if r.returncode == 0 and pdf_path.exists():
                return 'Word'
            word_err = f'{r.stdout.strip()} {r.stderr.strip()}'
            if r.returncode == 3:   # 사용자가 쓰는 Word와 겹쳐 물러난 경우. 다시 시도하면 또 끼어들게 된다
                break
            if attempt == 0:
                import time
                time.sleep(3)
        tried.append(f'Word 실패: {word_err}'[:300])
    if how in ('auto', 'libreoffice'):
        exe = shutil.which('soffice') or shutil.which('libreoffice')
        for cand in (r'C:\Program Files\LibreOffice\program\soffice.exe',
                     '/Applications/LibreOffice.app/Contents/MacOS/soffice'):
            if not exe and Path(cand).exists():
                exe = cand
        if exe:
            # LibreOffice는 출력 이름을 고를 수 없어(<DOCX 이름>.pdf) 빈 임시 폴더에 만든다.
            # 같은 폴더에 만들면 변환이 실패해도 예전 PDF를 방금 만든 것으로 착각한다.
            with tempfile.TemporaryDirectory() as tmp:
                made = Path(tmp) / (docx_path.stem + '.pdf')
                try:
                    subprocess.run([exe, '--headless', '--convert-to', 'pdf', '--outdir', tmp,
                                    str(docx_path)], capture_output=True, timeout=240)
                except subprocess.TimeoutExpired:
                    tried.append('LibreOffice 240초 안에 끝나지 않음(LibreOffice 창이 열려 있으면 닫고 다시 실행)')
                    made = None
                if made is not None:
                    if made.exists():
                        shutil.move(str(made), str(pdf_path))
                        return 'LibreOffice'
                    tried.append('LibreOffice 변환 실패(LibreOffice 창이 열려 있으면 닫고 다시 실행)')
        else:
            tried.append('LibreOffice 없음')
    return None if how == 'none' else ('; '.join(tried) or '변환기 없음')


# ---------------------------------------------------------------- 점검
# 모듈마다 자리표시 모양이 달랐다([확인 필요: …], [수치 확인 필요], [… 입력 필요], [추정], [추정: …]). 모두 잡는다
PLACEHOLDER_RE = re.compile(r'\[[^\]\n]*(?:확인 필요|입력 필요)[^\]\n]*\]|\[추정\]|\[X\]|\[TODO[^\]]*\]'
                            r'|\[추정\s*[:：][^\]]*\]')
# 항목 칸으로 쓰인 경우만 잡는다(예: '신장: 175', '혼인 여부'). '쿠키 256바이트', 'Redis 키 300개', '기본적인', '매출 신장 20%'는 넘긴다
BANNED_RE = re.compile(
    r'(?<![가-힣])(?:신장|키)\s*[:：]?\s*(?:1[3-9]\d|20\d)(?!\d)(?:\.\d)?\s*(?:cm|㎝|센티|(?!\s*[가-힣A-Za-z%\d-]))'
    r'|체중\s*[:：]?\s*\d|혼인|결혼 ?여부|(?<![가-힣])본적(?![가-힣])|본적지|출신 ?지역|가족 ?관계|재산\s*[:：]')
TEMPLATE_RE = re.compile(r'YYYY(?![-/A-Za-z])|경력 N년차|^(?:[^:]*:\s*)?(?:\.{3}|…)$')   # 템플릿을 채우지 않고 남긴 문구


def lint(meta, blocks):
    """format-guide.md 5절(날짜)·2절(채용절차법 항목)과 남은 자리표시·모르는 마크다운 점검. 경고만 낸다.
    PDF에서 찾으면 줄바꿈에 끊겨 놓치고 PDF를 못 만들 때는 아예 못 보므로, 입력에서 찾는다."""
    notes = []
    periods = {'회사 줄': [v[-1] for k, v in blocks if k == 'org' and len(v) > 1 and v[-1]],
               '프로젝트 줄': [v[-1] for k, v in blocks if k == 'track' and v[-1]]}
    all_periods = periods['회사 줄'] + periods['프로젝트 줄'] + [v[-1] for k, v in blocks if k == 'entry' and len(v) > 1]
    seps, nows, ym_seps = set(), set(), set()
    for level, items in periods.items():
        dated = [p for p in items if BLANK_TOKEN not in p]
        grains = {('월' if re.search(r'\d{4}[./-]\d{1,2}(?!\d)', p) else '연도') for p in dated}
        if len(grains) > 1:
            notes.append(f'주의: {level} 날짜에 연도만/연월이 섞임 {dated}')
    for p in all_periods:
        # 기간 구분: '~'·'–'·'—'는 어디서나, '-'는 앞뒤 공백이 있을 때만(2023-01 같은 연월 표기와 구분)
        seps.update(s.strip() for s in re.findall(r'\s-\s|[~–—]', p))
        ym_seps.update(re.findall(r'\d{4}([./-])\d{1,2}(?!\d)', p))
        nows.update(re.findall(r'현재|재직 ?중|Present', p))
    if len(seps) > 1:
        notes.append(f'주의: 기간 구분 기호가 섞임 {sorted(seps)} (하나로 통일)')
    if len(ym_seps) > 1:
        notes.append(f'주의: 연월 구분 기호가 섞임 {sorted(ym_seps)} (예: 2023.04 하나로 통일)')
    if len(nows) > 1:
        notes.append(f'주의: 재직 중 표기가 섞임 {sorted(nows)} (하나로 통일)')
    text = ' '.join(flat_values(meta, blocks))
    banned = BANNED_RE.findall(text)
    if banned:
        notes.append(f'주의: 채용절차법상 요구 금지 항목으로 보이는 말 {sorted(set(banned))} (format-guide 2절)')
    empty = [' | '.join(v) for k, v in blocks if k in ('org', 'track', 'entry') and any(not x for x in v[:-1])]
    if empty:
        notes.append(f'주의: 빈 칸이 있는 줄(|와 | 사이가 비었음) {empty[:3]}')
    odd = [v for v in flat_values(meta, blocks) if _clean_inline(v).count('**') % 2]
    if odd:
        notes.append(f'주의: 짝이 맞지 않는 ** 가 있어 그대로 찍힘 {odd[:3]}')
    left = PLACEHOLDER_RE.findall(text)
    if left:
        notes.append(f'주의: 제출본에 자리표시가 남음 {left}')
    stale = [v for v in flat_values(meta, blocks) if TEMPLATE_RE.search(v.strip())]
    if stale:
        notes.append(f'주의: 채우지 않은 템플릿 문구가 남음 {stale[:3]}')
    doubtful = [u for t in [meta.get('contact', ''), meta.get('links', '')] + [v for k, v in blocks if k == 'meta' and meta_links(v)]
                for u in doubtful_links(t)]
    if doubtful:
        notes.append(f'확인: 한글이 붙은 주소가 맞게 연결됐는지 눌러 본다 {doubtful[:3]} (주소 뒤는 한 칸 띄운다)')
    kinds = [k for k, _ in blocks] + ['section']
    hollow = [v for i, (k, v) in enumerate(blocks) if k == 'section' and kinds[i + 1] == 'section']
    if hollow:
        notes.append(f'주의: 내용이 없는 빈 섹션 {hollow} (제목째 지운다)')
    glued = [v for k, v in blocks if k in ('para', 'meta') and re.match(r'(?:[-+•]|>|\*(?!\*))[가-힣A-Za-z]', v)]
    if glued:
        notes.append(f'주의: 기호 뒤에 빈칸이 없어 글머리표로 읽지 못함 {glued[:3]}')
    unknown = [v for k, v in blocks if k == 'para' and UNKNOWN_MD.match(v)]
    if unknown:
        notes.append(f'주의: 지원하지 않는 마크다운이 글자 그대로 찍힘(표·코드 블록·# 제목·그림·가로줄) {unknown[:3]}')
    return notes


def _squash(text):
    """공백과 합자(ﬁ) 차이를 없애 입력과 PDF 글자를 비교할 수 있게 한다."""
    return re.sub(r'\s', '', unicodedata.normalize('NFKC', text))


def _past_margin(page):
    """오른쪽 여백을 넘은 줄. 가변 글꼴 PDF는 글자 상자 폭이 실제보다 넓게 읽혀, 그려 본 그림에서 여백의 잉크를 찾는다."""
    zoom = 2
    left = page.rect.width - STYLE['margin'][3] / 2.54 * 72 + 2
    pix = page.get_pixmap(dpi=72 * zoom, colorspace='gray',
                          clip=(left, 0, page.rect.width, page.rect.height))
    inked = {}   # 세로 위치(pt) → 여백에서 가장 멀리 찍힌 거리(pt)
    for y in range(pix.height):
        row = pix.samples[y * pix.stride:y * pix.stride + pix.width]
        far = max((x for x, v in enumerate(row) if v < 200), default=None)
        if far is not None:
            inked[y / zoom] = far / zoom
    found = []
    for b in page.get_text('dict')['blocks'] if inked else []:
        for ln in b.get('lines', []):
            text = ''.join(s['text'] for s in ln['spans']).strip()
            # 줄 끝 문장부호는 Word가 일부러 여백에 걸치므로 한 글자만큼 봐준다
            slack = ln['spans'][-1]['size'] if text and not text[-1].isalnum() else 0
            if any(ln['bbox'][1] <= y <= ln['bbox'][3] and far > slack for y, far in inked.items()):
                if ln['bbox'][2] > left - 2:
                    found.append(text or '(빈칸 밑줄)')
    return found


def check(pdf_path, blocks, order, render_dir):
    try:
        import pymupdf
    except ImportError:
        return ['pymupdf 없음: PDF 점검·렌더링 건너뜀']
    doc = pymupdf.open(pdf_path)
    text = ''.join(page.get_text() for page in doc)
    flat = _squash(text)
    notes = [f'쪽수 {len(doc)}']
    if len(doc) > 2:
        notes.append('주의: 2쪽 초과(경력 5년 미만이면 1~2쪽 권장, 자세한 내용은 경력기술서로)')
    bullets = [plain(v) for k, v in blocks if k in ('bullet', 'subbullet')]
    missing = [b for b in bullets if _squash(b) not in flat]
    notes.append(f'글머리표 {len(bullets)}개 중 PDF에 없는 것 {len(missing)}개')
    notes += [f'  누락: {m}' for m in missing]
    heads = [[plain(c) for c in v] for k, v in blocks if k in ('org', 'track', 'entry')]
    lost = [c for cells in heads for c in cells if _squash(c) not in flat]
    if heads:
        notes.append(f'회사·프로젝트·학력 줄 {len(heads)}개 중 PDF에 없는 글자 {len(lost)}곳')
        notes += [f'  누락: {c}' for c in lost]
    past = [ln for page in doc for ln in _past_margin(page)]
    if past:
        notes.append(f'주의: 오른쪽 여백을 넘은 글자가 있음(제목을 줄이거나 나눈다) {past[:3]}')
    pdf_lines = [_squash(ln) for page in doc for ln in page.get_text().splitlines() if ln.strip()]
    idx = []
    line_cursor = 0
    char_cursor = 0
    for h in order:
        h_flat = _squash(h)
        pos = None
        for i in range(line_cursor, len(pdf_lines)):
            if pdf_lines[i] == h_flat:
                pos = i
                line_cursor = i + 1
                break
        if pos is not None:
            idx.append(('L', pos))
            # 글자 위치 커서도 이 제목 뒤로 옮겨 둔다(다음 제목을 본문 앞쪽 같은 낱말에서 잘못 찾지 않게)
            char_cursor = max(char_cursor, sum(len(x) for x in pdf_lines[:pos]) + len(h_flat))
        elif h_flat in pdf_lines:
            idx.append(('L', -1))   # 제목 줄은 있는데 앞 제목보다 먼저 나옴 = 순서 어긋남
        else:   # 제목이 줄로 따로 안 잡힌 경우(줄바꿈 등)만 글자 위치로 찾는다
            cpos = flat.find(h_flat, char_cursor)
            if cpos < 0:
                idx.append(('C', -1))
            else:
                idx.append(('C', cpos))
                char_cursor = cpos + len(h_flat)
    # 각 섹션 제목을 '앞 제목 다음부터' 찾으므로, 못 찾은 것이 있으면 순서가 어긋났거나 빠진 것이다.
    # 줄 단위로 찾은 것과 글자 위치로 찾은 것을 섞지 않도록 모두 글자 위치로 다시 맞춰 비교한다
    starts = [sum(len(x) for x in pdf_lines[:p]) if k == 'L' and p >= 0 else p for k, p in idx]
    ordered_ok = all(p >= 0 for p in starts) and starts == sorted(starts)
    notes.append('섹션 읽기 순서 ' + ('정상' if ordered_ok else f'이상 {order} {idx}'))
    if render_dir:
        render_dir.mkdir(parents=True, exist_ok=True)
        for old in render_dir.glob('page-*.png'):
            old.unlink()
        for i, page in enumerate(doc):
            page.get_pixmap(dpi=110).save(render_dir / f'page-{i + 1}.png')
        notes.append(f'렌더링: {render_dir}')
    return notes, bool(missing or lost or past) or not ordered_ok   # 누락·여백 넘침·순서 어긋남은 종료 코드 1


def main():
    for stream in (sys.stdout, sys.stderr):   # 한국어 Windows 콘솔(cp949)에 없는 글자를 찍다가 멈추지 않게
        if hasattr(stream, 'reconfigure'):
            stream.reconfigure(encoding='utf-8', errors='replace')
    try:
        _run()
    except UserError as e:
        print(e, file=sys.stderr)
        sys.exit(2)


def _run():
    ap = argparse.ArgumentParser(description='resume-kit 기본 양식 빌드')
    ap.add_argument('source', type=Path)
    ap.add_argument('--out-dir', type=Path)
    ap.add_argument('--pdf', choices=['auto', 'word', 'libreoffice', 'none'], default='auto')
    ap.add_argument('--render', action='store_true', help='PDF 쪽마다 PNG를 <out-dir>/_render 에 저장')
    a = ap.parse_args()

    source = a.source.resolve()   # Word는 상대 경로를 자기 작업 폴더 기준으로 찾으므로 절대 경로로
    try:
        md = source.read_text(encoding='utf-8-sig')   # BOM 있는 UTF-8도 받는다
    except UnicodeDecodeError:
        raise UserError(f'{source.name}이 UTF-8이 아닙니다. 편집기에서 UTF-8로 저장한 뒤 다시 실행하세요') from None
    except OSError as e:
        raise UserError(f'입력 파일을 읽지 못했습니다: {source} ({e.strerror})') from None
    meta, blocks = parse(md)
    out = (a.out_dir or source.parent).resolve()
    out.mkdir(parents=True, exist_ok=True)
    # 파일명: 공백·괄호·경로 구분자 없이(format-guide 7절). 출력 폴더 밖에 쓰지 않는다
    wanted = re.sub(r'(?:\.(?:pdf|docx?))+$', '', (meta.get('file') or '').strip(), flags=re.I)   # 확장자는 빌더가 붙인다
    stem = re.sub(r'[\s()\[\]{}/\\:*?"<>|]+|\.\.', '', wanted or f"{meta['name']}_이력서") or '이력서'
    docx_path, pdf_path = out / f'{stem}.docx', out / f'{stem}.pdf'
    font, auto_font, missing_font = resolve_font(meta.get('font'))
    order = build(meta, blocks, docx_path, STYLE, source.parent, font=font)
    print(f'DOCX: {docx_path}')
    print(f'글꼴: {font}' + (' (자동 선택)' if auto_font else ''))
    if missing_font:
        print(f"주의: 지정한 글꼴 '{font}'가 시스템에 없어 PDF 변환 시 대체 글꼴이 쓰일 수 있습니다")
    blanks = sum(v.count(BLANK_TOKEN) for v in flat_values(meta, blocks))
    if blanks:
        print(f'빈칸 {blanks}곳: 제출 전에 채운다')
    if (meta.get('photo') or '빈칸').strip() == '빈칸':
        print('사진 자리: 빈 틀. 제출 전에 Word에서 그림 바꾸기로 사진을 넣거나, 사진을 받지 않는 곳이면 photo: 없음')
    for n in lint(meta, blocks):
        print(n)
    how = export_pdf(docx_path, pdf_path, a.pdf)
    if how in ('Word', 'LibreOffice'):   # 이번에 새로 만든 PDF만 점검(실패 시 남은 예전 PDF는 점검하지 않음)
        print(f'PDF: {pdf_path} ({how})')
        result = check(pdf_path, blocks, order, out / '_render' if a.render else None)
        notes, bad = result if isinstance(result, tuple) else (result, False)
        print('\n'.join(notes))
        sys.exit(1 if bad else 0)
    elif how:
        print(f'PDF 만들지 못함: {how}')
        if pdf_path.exists():
            print(f'주의: {pdf_path.name}는 예전 판이다(이번 DOCX와 다를 수 있음)')
        sys.exit(2)


if __name__ == '__main__':
    main()

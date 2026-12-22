"""resume-kit 이력서 양식: 이력서 Markdown → DOCX(+PDF, 렌더링 PNG, 자동 점검).

쓰는 법
    python build_resume.py <이력서.md> [--out-dir 폴더] [--pdf auto|word|libreoffice|none] [--render]

입력 형식은 ../templates/ 의 양식별 예시 파일을 본다. 요약하면:
    ---                         # 머리말(frontmatter)
    name: 이름
    headline: 직무 한 줄
    subline: 현재 회사 · 직함 · 기간       (선택)
    contact: **전화** {빈칸}   **이메일** {빈칸}   (선택, 한 줄 그대로)
    links: 블로그·포트폴리오 주소 (선택, 연락처 다음 줄)
    photo: 빈칸 | 사진.jpg | 없음   (선택, 기본 '빈칸' = 오른쪽 위 빈 사진 틀)
    font: 맑은 고딕            (선택, 글꼴)
    file: 이름_직무_이력서       (선택, 파일 이름. 기본 '이름_이력서', 경력기술서는 '이름_경력기술서')
    template: 경력             (선택, 양식: 경력 | 신입 | 경력기술서 | 블라인드 | 역량중심)
    design: 기본               (선택, 모양: 기본 | 흑백 | 기간아래)
    ---                         # 들여쓴 줄과 '- ' 목록은 앞 항목에 이어 붙인다. 위에 없는 항목은 넣지 않고 알린다
    ## 섹션                    # 요약, 경력, 프로젝트, 기술 스택, 학력, 자격 등
    ### 회사 | 직함 | 기간      # 회사(조직) 줄. 기간은 오른쪽 정렬. '회사 | 기간' 2칸도 됨. 가운데 칸이 여럿이면 ' · '로 잇는다
    > 한 줄 소개               # 회사 아래 회색 한 줄(선택)
    #### 그룹                  # '|' 없는 4단계 제목 = 프로젝트 묶음(선택)
    #### 제목 | 기간            # '|' 있는 4단계 제목 = 프로젝트·트랙. '제목 | 소속 | 기간'이면 소속은 아랫줄, '제목 |'이면 기간 없음
    프로젝트: ...              # 제목 바로 아래, 첫 글머리표 전의 일반 줄 = 회색 메타 줄
    - 글머리표                  # **굵게** 가능. '*', '+'도 됨. 두 칸 이상 들여쓰면 하위 글머리표(한 단계)
      들여쓴 다음 줄            # 앞 글머리표나 '라벨 :: 값' 줄에 이어 붙인다
    링크: 주소                  # 회색 줄·글머리표·일반 줄 어디서나 '링크:'로 시작하면 주소를 연결한다
    라벨 :: 값                  # 두 칸 행(기술 스택 등)
    항목 | 설명 | 기간          # 일반 줄의 '|' = 기간 오른쪽 정렬(학력·자격 등)
    {빈칸}                      # 밑줄 빈칸(사용자가 채울 자리)

필요: python-docx. 선택: pymupdf(점검·렌더링). PDF는 Windows+Word 또는 LibreOffice.
"""
import argparse
import io
import math
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import unicodedata
from datetime import datetime, timezone
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.image.image import Image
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
# ---- 양식 종류(template:)와 모양(design:). 섹션 순서는 입력 파일이 정하고, 여기서는 순서 말고 달라지는 값만 둔다
TEMPLATES = {
    '경력': {},
    '신입': {},
    '경력기술서': {'photo': '없음', 'doc': '경력기술서', 'max_pages': 5},   # 대표 프로젝트 3~5건, 건당 1쪽 이내
    '블라인드': {'photo': '없음'},
    '역량중심': {},
}
DESIGNS = {
    '기본': {},
    '흑백': {'accent': '1A1D21', 'org_color': '1A1D21', 'sub': '333333', 'grey': '555555', 'rule': '1A1D21', 'hairline': 'D0D0D0'},
    '기간아래': {'period': 'below'},   # 기간을 오른쪽 끝 대신 제목 아랫줄에 둔다
}
BLANK_TOKEN = '{빈칸}'
BLANK = '\u00a0' * 26   # 줄 끝에서도 밑줄이 남도록 NBSP. 연락처 3칸이 한 줄에 들어가는 길이
# 이메일은 영문·숫자 주소만(앞에 붙은 한글은 빼고)
EMAIL_RE = re.compile(r'[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}')
# 주소를 끊는 글자: 공백·쉼표·따옴표와 '·', '|', '<>', 전각 괄호. 반각 괄호는 짝을 보고 따로 자른다
_URL_CHAR = r'[^\s,;·→|<>\[\]"“”‘’「」『』（）［］【】《》〈〉]'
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
            # 'github.com/a/b(개인)', 'github.com/a/b(backend)'처럼 주소에 붙여 쓴 설명. 위키의 '자바_(언어)'는 주소의 일부다.
            # 영문은 괄호 뒤에 주소가 이어지면(…/aa365(v=vs.85).aspx) 주소의 일부로 본다
            if depth == 0 and url[opened - 1] not in '_-/' and (
                    re.search('[가-힣]', url[opened:i])
                    or (url[opened - 1].isalnum() and not re.search('[?#]', url[:opened])
                        and not re.search('[A-Za-z0-9/?#=&%]', url[i + 1:]))):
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


LINK_LABEL = re.compile(r'링크\s*(?:\([^()]*\))?\s*[:：]')   # '링크:', '링크(배포):'


def _unmarked(text):
    """굵게 표시를 빈칸으로 바꾼 글. 문서에는 굵은 부분이 따로 들어가므로, 주소도 그 경계에서 끊어 찾아야 같은 결과가 나온다."""
    return BOLD_RE.sub(r' \1 ', _clean_inline(text)).replace(CODE_STAR, '*')


def meta_links(text):
    """제목 아래 회색 줄에서 연결할 주소만 고른다. '기술: build.gradle/pom.xml'이 링크가 되지 않게,
    http(s) 주소와 잘 알려진 사이트가 아니면 '링크:' 뒤에 적은 것만 인정한다."""
    text = _unmarked(text)
    label = LINK_LABEL.search(text)
    allowed = {uri for _, _, uri in find_links(text[label.end():])} if label else set()
    for start, end, uri in find_links(text):
        if text[start:end].lower().startswith('http') or SITE_HOST.search(re.split('[/:]', text[start:end])[0]):
            allowed.add(uri)
    return allowed


def line_links(kind, text):
    """본문 한 줄에서 연결할 주소. 회색 줄과, 종류와 상관없이 '링크:'로 시작하는 줄만 연결한다."""
    return meta_links(text) if kind == 'meta' or LINK_LABEL.match(_unmarked(text).lstrip()) else set()


def doubtful_links(text):
    """한글이 끝에 붙은 주소. 조사인지 주소의 일부인지 글자만으로는 알 수 없어 사람이 확인해야 한다."""
    text = _unmarked(text)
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


def _windows_fonts():
    """Windows에 설치된 글꼴의 (비교용 이름 집합, 파일 경로) 목록. 레지스트리와 글꼴 폴더를 함께 본다."""
    import winreg
    found = []
    system = Path(r'C:\Windows\Fonts')
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(hive, r'SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts') as key:
                count = winreg.QueryInfoKey(key)[1]
                for i in range(count):
                    val_name, file_name, _ = winreg.EnumValue(key, i)
                    clean_reg = re.sub(r'\s*\([^)]*\)\s*$', '', val_name)
                    path = Path(str(file_name))
                    found.append((font_names(clean_reg) | font_names(path.stem), system / path))   # 절대 경로면 그대로 쓰인다
        except OSError:
            pass
    for fdir in (system, Path(os.environ.get('LOCALAPPDATA', '')) / 'Microsoft' / 'Windows' / 'Fonts'):
        if fdir.is_dir():
            try:
                found += [(font_names(p.stem), p) for p in fdir.iterdir() if p.suffix.lower() in ('.ttf', '.otf', '.ttc')]
            except OSError:
                pass
    return found


def installed_fonts():
    """시스템에 설치된 글꼴 이름(정규화 문자열 집합)을 표준 라이브러리만으로 수집한다."""
    names = set()
    if sys.platform == 'win32':
        for found, _ in _windows_fonts():
            names |= found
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


def is_variable_font(path):
    """글꼴 파일에 굵기 축(fvar 표)이 있으면 가변 글꼴이다. 읽지 못하면 파일 이름으로 짐작한다."""
    try:
        with open(path, 'rb') as f:
            head = f.read(16)
            start = struct.unpack('>I', head[12:16])[0] if head[:4] == b'ttcf' else 0   # 묶음 글꼴(.ttc)은 첫 글꼴을 본다
            f.seek(start + 4)
            count = struct.unpack('>H', f.read(2))[0]
            f.seek(start + 12)
            table = f.read(16 * count)
        return any(table[i:i + 4] == b'fvar' for i in range(0, len(table), 16))
    except (OSError, struct.error):
        return bool(re.search(r'(?:[-_]VF|Variable\w*|\[[\w,]+\])$', Path(path).stem, re.I))


def _font_keys(name):
    return FONT_ALIASES.get(_norm_font(name), (_norm_font(name),))


def variable_only_fonts(*wanted):
    """자동 선택 후보와 wanted 가운데 가변 글꼴 파일로만 설치된 이름. Windows의 Word는 가변 글꼴 글자를 PDF에 그림 조각으로
    넣는다(2026-12-22 확인, 맑은 고딕의 3배가 넘는 크기). 다른 환경에서는 확인하지 않았으므로 빈 집합을 돌려준다."""
    if sys.platform != 'win32':
        return set()
    names = {k for name in (*FONT_PRIORITY, *wanted) if name and name.strip() for k in _font_keys(name)}
    variable, fixed = set(), set()
    for found, path in _windows_fonts():
        if found & names:
            (variable if is_variable_font(path) else fixed).update(found & names)
    return variable - fixed


def resolve_font(requested, available=None, variable=None):
    """요청 글꼴 또는 PDF 우선순위에 따라 실제 사용할 글꼴을 고른다. 자동 선택은 variable(가변 글꼴로만 있는 이름)을 건너뛴다.
    반환값: (선택된 글꼴 이름, 자동 선택 여부, 명시 글꼴 미설치 경고 여부)."""
    if variable is None:
        variable = variable_only_fonts() if available is None else set()
    avail = installed_fonts() if available is None else available

    def _matches(names, candidate):
        return any(k in names for k in _font_keys(candidate))   # 부분 일치로 보면 NanumGothicCoding을 NanumGothic으로 착각한다

    if requested:
        req = requested.strip()
        if req:
            return req, False, bool(avail) and not _matches(avail, req)
    for cand in FONT_PRIORITY:
        if _matches(avail - variable, cand):
            return cand, True, False
    return STYLE['font'], True, False


def font_notes(font, auto, missing, available, variable):
    """고른 글꼴에 대해 알릴 것. 확인하지 못했거나 없는 글꼴을 정상 선택처럼 보이지 않게 한다."""
    keys = set(_font_keys(font))
    notes = []
    if auto:
        skipped = [c for c in FONT_PRIORITY if set(_font_keys(c)) & variable]
        if skipped:
            notes.append(f'알림: {", ".join(skipped)}은 가변 글꼴로만 설치돼 있어 건너뜀(Word가 PDF 글자를 그림 조각으로 넣음). '
                         '고정 굵기 글꼴(Regular·Bold 파일)을 설치하면 쓴다')
        if not keys & available:
            why = '자동으로 고를 한글 글꼴을 찾지 못해' if available else '설치된 글꼴을 확인하지 못해(fc-list가 없거나 실패)'
            notes.append(f"주의: {why} '{font}'으로 적었습니다. PDF 변환 시 대체 글꼴이 쓰이거나 한글이 깨질 수 있으니 "
                         '한글 글꼴을 설치하거나 머리말 font:에 설치된 글꼴을 적습니다')
    elif missing:
        notes.append(f"주의: 지정한 글꼴 '{font}'가 시스템에 없어 PDF 변환 시 대체 글꼴이 쓰일 수 있습니다")
    elif not available:
        notes.append(f"주의: 설치된 글꼴을 확인하지 못해 '{font}'가 있는지 알 수 없습니다(fc-list가 없거나 실패)")
    elif keys & variable:
        notes.append(f"주의: 지정한 글꼴 '{font}'는 가변 글꼴로만 설치돼 있습니다. Word가 PDF 글자를 그림 조각으로 넣어 파일이 커지고 "
                     '글자가 흐려질 수 있으니 고정 굵기 글꼴이나 맑은 고딕을 권합니다')
    return notes


# ---------------------------------------------------------------- 입력 읽기
HEAD_KEYS = ('name', 'headline', 'subline', 'contact', 'links', 'photo', 'font', 'file', 'template', 'design')
LIST_KEYS = ('contact', 'links')          # 여러 줄이나 여러 번으로 나눠 쓰면 모두 이어 붙이는 항목
SINGLE_KEYS = ('photo', 'font', 'file', 'template', 'design')   # 값이 하나뿐이라 뒤에 이어 붙이면 망가지는 항목
# XML에 넣을 수 없거나 보이지 않는 제어 문자(PDF·메신저에서 복사할 때 섞인다). 줄을 나누는 문자(탭·줄바꿈·\x0b·\x0c·\x85)는 남긴다
CONTROL_RE = re.compile(r'[\x00-\x08\x0e-\x1f\x7f-\x84\x86-\x9f\ufffe\uffff]')


class Meta(dict):
    """머리말 값. 읽다가 빼거나 바꾼 것을 notes에 담아 lint가 알리게 한다."""

    def __init__(self, *args):
        super().__init__(*args)
        self.notes = []


def choose_style(meta):
    """머리말 template·design에 맞는 양식 값. 모르는 이름이면 조용히 기본으로 바꾸지 않고 멈춘다."""
    st = dict(STYLE, doc='이력서', max_pages=2, period='right')
    for key, table, default in (('template', TEMPLATES, '경력'), ('design', DESIGNS, '기본')):
        name = re.sub(r'\s', '', meta.get(key) or '') or default
        if key == 'template' and name == '기본':
            name = default
        if name not in table:
            raise UserError(f"머리말 {key}에 모르는 값 '{meta[key]}' (쓸 수 있는 값: {', '.join(table)})")
        st.update(table[name])
        st[key] = name
    if not meta.get('photo') and st.get('photo'):   # 사진을 직접 적었으면 그대로 따른다
        meta['photo'] = st['photo']
    return st


def _unquote(v):
    # 값 전체가 따옴표 한 쌍으로 감싸였을 때만 벗긴다('"고객" 만족 "NPS"' 같은 값은 그대로)
    if len(v) >= 2 and v[0] == v[-1] and v[0] in ('"', "'") and v[0] not in v[1:-1]:
        return v[1:-1]
    return v


def parse_head(text):
    """머리말을 읽는다. 내용이 조용히 사라지지 않게, 이어 쓴 줄은 앞 항목에 붙이고 넣지 못한 것은 notes로 알린다."""
    meta = Meta()
    unknown, unread, repeated = [], [], []
    current = base = None   # 이어 쓴 줄을 받을 항목, 항목 줄의 들여쓰기

    def append(key, value):
        gap = '     ' if key in LIST_KEYS else ' '
        if value and value != meta[key]:
            meta[key] = _unquote(f'{meta[key]}{gap}{value}') if meta[key] else value

    for raw in re.sub(r'<!--.*?-->', '', text, flags=re.S).splitlines():
        s = raw.strip()
        if not s or s.startswith('#'):
            continue
        indent = len(raw) - len(raw.lstrip())
        base = indent if base is None else base
        pair = re.match(r'([^:]+?)\s*:\s*(.*)', s)
        key = pair.group(1).lower() if pair else ''
        item = re.match(r'[-*+•]\s+(.+)', s)
        if key in HEAD_KEYS:
            value = _unquote(pair.group(2))
            value = '' if re.fullmatch(r'[|>][-+]?', value) else value   # YAML의 여러 줄 표시(links: |)
            if key not in meta:
                meta[key] = value
            else:
                repeated.append(key)
                if key in LIST_KEYS:
                    append(key, value)
                elif value:
                    meta[key] = value
            current = key
        elif item or indent > base:   # 앞 항목에 이어 쓴 줄. 모르는 항목에 딸린 줄은 그 항목과 함께 알린다
            if current is None or (current in SINGLE_KEYS and meta[current]):
                unread.append(s)
            elif current:
                append(current, _unquote(item.group(1) if item else s))
        elif pair and re.fullmatch(r'\w[\w .-]{0,29}', pair.group(1)) and not pair.group(2).startswith('//'):
            unknown.append(pair.group(1))
            current = ''
        else:
            unread.append(s)
    if unknown:
        meta.notes.append(f'주의: 머리말에 모르는 항목이 있어 결과물에 넣지 않음 {unknown} (쓸 수 있는 항목: {", ".join(HEAD_KEYS)}. '
                          '전화·이메일은 contact, 주소는 links에 적는다)')
    if unread:
        meta.notes.append(f"주의: 머리말에서 읽지 못해 빠진 줄 {unread} ('항목: 값'으로 적거나, 앞 항목에 이으려면 두 칸 들여쓴다)")
    joined = [k for k in LIST_KEYS if k in repeated]
    if joined:
        meta.notes.append(f'주의: 머리말에 같은 항목이 여러 번 있어 한 줄로 이어 붙임 {joined}')
    replaced = [k for k in HEAD_KEYS if k in repeated and k not in LIST_KEYS]
    if replaced:
        meta.notes.append(f'주의: 머리말에 같은 항목이 여러 번 있어 마지막 값만 씀 {replaced}')
    return meta


def parse(md):
    removed = [md[max(0, m.start() - 6):m.start()] + '□' + md[m.end():m.end() + 6] for m in CONTROL_RE.finditer(md)]
    md = CONTROL_RE.sub('', md)
    meta, body = Meta(), md
    m = re.match(r'^---\s*\n(.*?)\n---\s*(?:\n|\Z)', md, re.S)
    if m:
        meta = parse_head(m.group(1))
        body = md[m.end():]
    if removed:
        meta.notes.append(f'주의: 보이지 않는 제어 문자 {len(removed)}개를 지움(□ 자리). 글자가 빠지지 않았는지 확인한다 '
                          f'{[" ".join(CONTROL_RE.sub("", r).split()) for r in removed[:3]]}')
    body = re.sub(r'<!--.*?-->', '', body, flags=re.S)   # 여러 줄 주석은 결과물에 넣지 않는다
    for key in ('name', 'headline'):
        if not meta.get(key):
            raise UserError(f"머리말에 {key}이 없습니다. 파일 맨 위 '---' 두 줄 사이에 '{key}: 값'을 적습니다")
    meta['name'] = BOLD_RE.sub(r'\1', meta['name'])   # 이름은 원래 굵게 나온다

    blocks = []   # (kind, payload)
    since_heading = False   # 제목 다음, 첫 글머리표 전인지(메타 줄 판정)
    section = ''
    list_indent = None   # 이어지는 글머리표 묶음의 첫 들여쓰기(하위 글머리표 판정)
    open_bullet = None   # 바로 윗줄까지 이어진 글머리표나 '라벨 :: 값' 줄의 들여쓰기. 빈 줄이나 다른 줄이 끼면 끝난다
    for raw in body.splitlines():
        s = raw.strip()
        if not s:
            open_bullet = None
            continue
        bullet = re.match(r'[-*+•]\s+(.+)', s)
        line = raw.expandtabs(4)
        indent = len(line) - len(line.lstrip())
        if bullet and not re.fullmatch(r'(?:[-*]\s*){3,}', s):
            open_bullet = indent
            if list_indent is None:
                list_indent = indent
            blocks.append(('subbullet' if indent >= list_indent + 2 else 'bullet', bullet.group(1).strip()))
            since_heading = False
            continue
        if not raw[0].isspace():   # 들여쓴 줄은 글머리표 묶음이 이어지는 것으로 본다
            list_indent = None
        above, open_bullet = open_bullet, None
        entry_like = ENTRY_SECTION.search(section) and re.search(r'\s\|(\s|$)', s)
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
            open_bullet = indent   # 들여쓴 다음 줄은 값에 이어 붙인다
        elif above is not None and indent > above and not (
                entry_like or GLUED_MD.match(s) or OTHER_MARK.match(s) or LINK_LABEL.match(_unmarked(s).lstrip())):
            # 두 줄로 나눠 쓴 글머리표나 '라벨 :: 값' 줄. 글머리표나 '링크:' 줄을 잘못 쓴 것으로 보이면 붙이지 않는다
            kind, val = blocks[-1]
            blocks[-1] = (kind, (val[0], f'{val[1]} {s}') if kind == 'row' else f'{val} {s}')
            open_bullet = above
        elif since_heading:
            blocks.append(('meta', s))
        elif entry_like:
            # 학력·자격 등 목록 섹션의 '항목 | 설명 | 기간'. 끝에 남은 빈 칸('항목 |')은 버린다
            parts = [p.strip() for p in s.split('|')]
            while len(parts) > 1 and not parts[-1]:
                parts.pop()
            blocks.append(('entry', parts))
        else:
            blocks.append(('para', s))
    return meta, blocks


# '|'로 나눈 줄을 항목 줄(기간 오른쪽 정렬)로 읽는 섹션. 그 밖의 섹션에서는 '|'를 글자 그대로 둔다
ENTRY_SECTION = re.compile(r'학력|교육|자격|수상|어학|활동|대외|병역|군 ?복무|군 ?경력|봉사|동아리|연수|논문|특허'
                           r'|\b(?:education|certificat\w*|licen[sc]es?|awards?|honou?rs?|activit(?:y|ies)|military|volunteer\w*'
                           r'|publications?|patents?)\b|^languages?$', re.I)
# 기호 뒤에 빈칸이 없어 제목·글머리표·소개 줄로 읽지 못한 줄. '#백엔드' 같은 해시태그와 '+82' 전화번호는 뺀다
GLUED_MD = re.compile(r'#{2,6}[^#\s]|[->](?:[가-힣A-Za-z0-9"\'“‘(\[`]|\*\*)|\+(?:[가-힣A-Za-z]|\*\*)|•\S|\*(?!\*)[가-힣A-Za-z]')
OTHER_MARK = re.compile(r'[·‣▪◦●]\s*\S')   # 글머리표처럼 보이지만 읽지 않는 기호
UNKNOWN_MD = re.compile(r'\||```|~~~|#{1,6}\s|!\[|(?:-{3,}|\*{3,}|_{3,})$')   # 표·코드 블록·다른 단계 제목·그림·가로줄
CODE_STAR = '\ue000'   # 인라인 코드 안의 '*'를 굵게 표시와 구분하려는 임시 글자
BOLD_RE = re.compile(r'\*\*(.+?)\*\*')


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
    return BOLD_RE.sub(r'\1', _clean_inline(text)).replace(BLANK_TOKEN, '').replace(CODE_STAR, '*')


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


JFIF_72DPI = b'\xff\xe0\x00\x10JFIF\x00\x01\x01\x01\x00\x48\x00\x48\x00\x00'


def photo_source(path):
    """python-docx에 넘길 사진. 그대로 읽히면 경로를, 앞머리(JFIF)가 없거나 해상도가 0인 정상 JPG면 앞머리만 고친 데이터를 준다."""
    def readable(data):
        try:
            image = Image.from_blob(data)
            return image.horz_dpi > 0 and image.vert_dpi > 0 and image.px_width > 0 and image.px_height > 0
        except Exception:   # 깨진 그림에서 python-docx는 KeyError·ZeroDivisionError부터 맨 Exception까지 던진다
            return False
    try:
        data = path.read_bytes()
    except OSError as e:
        raise UserError(f'사진 파일을 읽지 못했습니다: {path} ({e.strerror})') from None
    if readable(data):
        return str(path)
    if data[:2] != b'\xff\xd8':
        raise UserError(f'사진을 읽지 못했습니다: {path} (webp·heic 등은 넣을 수 없습니다. JPG나 PNG로 바꿔 저장한 뒤 다시 실행)')
    rest = data[2:]
    if rest[:2] == b'\xff\xe0':
        rest = rest[2 + int.from_bytes(rest[2:4], 'big'):]
    data = data[:2] + JFIF_72DPI + rest
    if not readable(data):
        raise UserError(f'JPG 사진이 깨져 있어 읽지 못했습니다: {path} (그림판 등에서 열어 다시 저장한 뒤 실행)')
    return io.BytesIO(data)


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
        if not src.is_file():
            raise UserError(f'사진 파일이 없습니다: {src}')
        picture = photo_source(src)
        turn, mirror = exif_turn(src)
        src, descr = picture, f"{meta['name']} 사진"
    title_par.paragraph_format.right_indent = Cm(PHOTO_W + 0.5)
    max_w, max_h = Cm(PHOTO_W), Cm(PHOTO_H)
    sideways = turn in (90, 270)   # 그림 크기는 돌리기 전 값으로 적으므로, 옆으로 돌릴 때는 가로·세로 한도를 바꿔 잡는다
    shape = title_par.add_run().add_picture(src, **{'height' if sideways else 'width': max_w})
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


def est_width(text, size, font='', bold=False, blank_len=len(BLANK), low=False):
    """한 줄로 놓았을 때의 폭(pt). '**굵게**' 부분은 굵은 글자 폭으로 잰다. low는 재 보지 않은 글꼴을 좁은 쪽으로 잡는다."""
    key = {'맑은고딕': 'malgungothic'}.get(_norm_font(font), _norm_font(font))
    fonts, slack = ([key], 1.0) if key in FONT_EM else (list(FONT_EM), 1.0 if low else 1.02)   # 재 보지 않은 글꼴은 넓은 쪽으로 잡는다
    pick = min if low else max
    total = 0
    for part in re.split(r'(\*\*.+?\*\*)', _clean_inline(text)):
        heavy = bold or (len(part) > 4 and part.startswith('**') and part.endswith('**'))
        shown = re.sub(r'^\*\*(.+)\*\*$', r'\1', part).replace(BLANK_TOKEN, '\u00a0' * blank_len).replace(CODE_STAR, '*')
        total += sum(pick(_char_em(c, f, heavy) for f in fonts) for c in shown)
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

    below = st.get('period') == 'below'

    def right_period(p, period, size, title_pt):
        if below or not period:   # '제목 |'처럼 기간을 일부러 비운 줄
            return
        p.paragraph_format.tab_stops.add_tab_stop(text_width, WD_TAB_ALIGNMENT.RIGHT)
        if title_pt + est_width(period, size, font, blank_len=14) + PERIOD_GAP > text_width / 12700:
            p.add_run().add_break()   # 한 줄에 다 못 들어가면 기간이 여백 밖으로 밀려 잘리므로 다음 줄 오른쪽에 둔다
        r = p.add_run('\t')
        r.bold = False
        r.font.size = Pt(size)
        r.font.color.rgb = RGBColor.from_string(st['grey'])
        runs(p, period, size=size, color=st['grey'], bold=False, blank='\u00a0' * 14)

    def under_title(cells):
        """제목 아랫줄에 쓸 글: 가운데 칸들. 기간을 아래에 두는 모양이면 기간을 맨 앞에 붙인다."""
        return ' · '.join(c for c in (cells[-1:] if below and len(cells) > 1 else []) + cells[1:-1] if c)

    def section_title(text):
        _add_border(runs(doc.add_paragraph(style='Heading 1'), text), 'bottom', '6', '2', st['rule'])   # 제목 아래 얇은 선

    def est_lines(text, font_pt, avail_pt, blank_len=26):
        # 줄 수를 많게 잡으면 사진 옆 간격이 모자라 첫 섹션 구분선이 짧아지므로, 모르는 글꼴은 좁은 쪽으로 잰다
        return max(1, math.ceil(est_width(text, font_pt, font, blank_len=blank_len, low=True) / avail_pt))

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
        return sum(0.36 if ord(c) > 0x7f else 0.20 for c in BOLD_RE.sub(r'\1', lbl)) + 0.6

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
                mids = under_title(val)
                if mids:
                    para(mids, size=9.5, color=st['sub'], after=2, keep=True)
        elif kind == 'note':
            para(val, size=9, color=st['grey'], after=4, keep=True, linkify=line_links(kind, val))
        elif kind == 'group':
            para(val[0], bold=True, size=st['group'], color=st['sub'],
                 before=st['gap_group'] if not first_in_section else 5, after=3, keep=True)
        elif kind == 'track':
            p = para(val[0], bold=True, before=st['gap_track'] if not first_in_section else 0, after=1, keep=True)
            right_period(p, val[-1], 9, est_width(val[0], st['body'], font, bold=True))
            mids = under_title(val)
            if mids:
                para(mids, size=st['meta'], color=st['sub'], after=3 if following != 'meta' else 1, keep=True)
        elif kind == 'meta':
            para(val, size=st['meta'], color=st['grey'], after=3 if following != 'meta' else 1, keep=True, linkify=line_links(kind, val))
        elif kind in ('bullet', 'subbullet'):
            p = para(val, after=st['gap_bullet'], keep=False, linkify=line_links(kind, val))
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
            runs(p, val[0], bold=True)
            if label_cm(val[0]) > tab_cm + 0.05:
                p.add_run().add_break()
                runs(p, val[1])
            else:
                runs(p, f'\t{val[1]}')
        elif kind == 'entry':
            p = para(after=2, keep=False)
            runs(p, val[0], bold=True, blank='\u00a0' * 14)
            mids = [m for m in val[1:None if below else -1] if m]
            mid_text = '  ' + '  ·  '.join(mids) if mids else ''
            if mids:
                runs(p, mid_text, blank='\u00a0' * 14)
            if len(val) > 1:
                right_period(p, val[-1], 9, est_width(val[0], st['body'], font, bold=True, blank_len=14)
                             + est_width(mid_text, st['body'], font, blank_len=14))
        elif kind == 'para':
            para(val, after=2, linkify=line_links(kind, val))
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
    cp.title = f"{meta['name']} {st.get('doc', '이력서')}"
    cp.subject = plain(meta['headline'])
    cp.author = cp.last_modified_by = meta['name']
    cp.comments = ''
    cp.created = cp.modified = datetime.now(timezone.utc).replace(tzinfo=None, microsecond=0)
    try:
        doc.save(out_path)
    except PermissionError:
        raise UserError(f'{out_path.name}에 쓸 수 없습니다. Word 등 다른 프로그램에서 열려 있으면 닫고 다시 실행하세요') from None
    except OSError as e:
        raise UserError(f'{out_path}에 쓰지 못했습니다 ({e.strerror})') from None
    return order


# ---------------------------------------------------------------- PDF
def _discard(path):
    """만들다 만 임시 파일을 지운다. 멈춘 변환기가 아직 잡고 있으면 False."""
    try:
        path.unlink(missing_ok=True)
        return True
    except OSError:
        return False


def export_pdf(docx_path, final_pdf, how):
    # 임시 이름으로 만든 뒤 변환이 성공했을 때만 바꿔 끼운다(실패하거나 멈추면 쓰다 만 파일을 버리고 기존 PDF를 남긴다)
    pdf_path = final_pdf.with_name(final_pdf.stem + '.building.pdf')
    if not _discard(pdf_path):
        return f'지난번에 만들다 만 {pdf_path.name}를 다른 프로그램이 쓰고 있음. Word 등을 닫고 다시 실행'
    try:
        result = _export(docx_path, pdf_path, how)
        if result in ('Word', 'LibreOffice'):
            try:
                pdf_path.replace(final_pdf)
            except PermissionError:
                return (f'{final_pdf.name}가 다른 프로그램(PDF 보기 등)에서 열려 있어 바꾸지 못함. '
                        '파일을 닫고 다시 실행')
        return result
    finally:
        _discard(pdf_path)


def _word_notes(output):
    """변환 스크립트가 성공 말고 알린 것(끄지 못한 Word가 남음 등)을 화면에 옮긴다."""
    for line in output.splitlines():
        if line.strip() and not line.startswith('Word export succeeded'):
            print(f'Word 알림: {line.strip()}')


def _export(docx_path, pdf_path, how):
    tried = []
    if how in ('auto', 'word') and sys.platform == 'win32':
        cmd = ['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
               str(HERE / 'export_pdf_word.ps1'), '-InputDocx', str(docx_path), '-OutputPdf', str(pdf_path)]
        word_err = word_out = ''
        for attempt in range(2):   # Word를 연달아 띄우면 COM이 한 번 실패할 때가 있어(0x80080005) 한 번 더
            _discard(pdf_path)   # 앞선 시도가 쓰다 만 파일을 이번 결과로 착각하지 않게
            try:
                r = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace',
                                   timeout=300)
            except subprocess.TimeoutExpired:
                # Word가 대화상자에서 멈춘 경우. 재시도해도 같아서 LibreOffice로 넘어간다
                word_err = '300초 안에 끝나지 않음(Word 대화상자가 떠 있는지 확인)'
                break
            word_out += r.stdout + '\n'
            if r.returncode == 0 and pdf_path.exists():
                _word_notes(word_out)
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
                        try:
                            shutil.move(str(made), str(pdf_path))
                        except OSError:   # 멈춘 Word가 임시 파일을 아직 쓰고 있는 경우
                            return '; '.join([*tried, f'{pdf_path.name}를 다른 프로그램이 쓰고 있어 LibreOffice 결과를 옮기지 못함'])
                        if tried:
                            print(f'알림: {"; ".join(tried)} → LibreOffice로 만듦')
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
# 블라인드 채용에서 가리는 것으로 보이는 말. '차세대'·'시간대'·'수십대'가 걸리지 않게, 줄인 학교 이름은 아는 이름이거나 졸업 같은 말이 뒤따를 때만 찾는다
SCHOOLS = ('서울시립|서울|연세|고려|한양|성균관|서강|중앙|경희|한국외|이화여|홍익|건국|동국|숙명여|국민|숭실|세종|단국|인하|아주|부산|경북|전남|전북'
           '|충남|충북|강원|제주|경상|인천|가천|명지|상명|광운|한밭|영남|계명|동아|부경|조선|울산|경기|포항공|홍')
BLIND_RE = re.compile(
    r'[가-힣A-Za-z]*(?:대학교|대학원|고등학교)|[가-힣]{2,}대학(?![가-힣])'
    r'|(?<![가-힣])(?:' + SCHOOLS + r')대(?=$|[^가-힣]|에서|에(?![가-힣])|[을를의와과은는이가](?![가-힣]))'
    r'|[가-힣]+(?:대|여고|공고|상고|과고|외고)(?=\s*(?:졸업|재학|휴학|중퇴|입학|출신|학사|석사|박사|동아리))'
    r'|\b(?:KAIST|POSTECH|UNIST|DGIST|GIST)\b|카이스트|포스텍|(?i:\b\w+ (?:university|college)\b)|[\w.+-]+@[\w.-]+\.ac\.kr'
    r'|생년월일\s*(?:[:：]|\d)|(?<!\d)(?:(?:19|20)\d\d|\d\d)년 ?생(?![가-힣])|(?<!\d)[1-6]\d세(?![가-힣])'
    r'|(?<!\d)(?:19[5-9]\d|200\d) ?[년./-] ?\d{1,2} ?[월./-] ?\d{1,2}(?!\d)'
    r'|(?:성별|출생(?:지|일|연도)?|거주지)\s*[:：]|(?:집|자택) ?주소'
    r'|(?<![가-힣A-Za-z] )주소\s*[:：]?\s*[가-힣]+(?:시|도|구|군)(?![가-힣])')
TEMPLATE_RE = re.compile(r'YYYY(?![-/A-Za-z])|경력 N년차|^(?:[^:]*:\s*)?(?:\.{3}|…)$')   # 템플릿을 채우지 않고 남긴 문구


SAMPLE_FILES = ('resume', 'resume-junior', 'career-description', 'resume-blind', 'resume-competency')
SHORT_SAMPLE = re.compile(r'이름$|회사명$|주제$|^직함(?: ·|$)|^맡은 일$')   # 짧아도 예시인 것이 분명한 말


def sample_lines():
    """양식 예시 파일의 안내 문장과 예시 이름. 제출본에 그대로 남았는지 찾는 데 쓴다. 킷이 주는 파일만 읽는다."""
    found = set()
    for name in SAMPLE_FILES:
        try:
            meta, blocks = parse((HERE.parent / 'templates' / f'{name}.template.md').read_text(encoding='utf-8'))
        except (OSError, UnicodeDecodeError, UserError):
            continue   # 예시 파일이 없거나 바뀌었어도 이력서는 만든다
        cells = [meta.get(k, '') for k in ('name', 'headline', 'subline')]
        for kind, val in blocks:
            if kind != 'section':
                cells += [val] if isinstance(val, str) else val[1:] if kind == 'row' else val
        found.update(c for c in cells if BLANK_TOKEN not in c and (len(c) > 12 or SHORT_SAMPLE.search(c)))
    return found


def lint(meta, blocks):
    """format-guide.md 5절(날짜)·2절(채용절차법 항목)과 남은 자리표시·모르는 마크다운 점검. 경고만 낸다.
    PDF에서 찾으면 줄바꿈에 끊겨 놓치고 PDF를 못 만들 때는 아예 못 보므로, 입력에서 찾는다."""
    notes = list(getattr(meta, 'notes', []))   # 머리말·제어 문자 등 읽으면서 알게 된 것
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
    if re.sub(r'\s', '', meta.get('template') or '') == '블라인드':
        hidden = sorted({m.group(0) for v in flat_values(meta, blocks) for m in BLIND_RE.finditer(plain(v))})
        if hidden:
            notes.append(f'주의: 블라인드 양식에 학교·나이·성별·주소로 보이는 말이 있음 {hidden[:5]} (공고 안내를 보고 지운다)')
        if (meta.get('photo') or '없음').strip().lower() not in NO_PHOTO:
            notes.append('주의: 블라인드 양식인데 사진이 들어감 (공고가 사진을 요구할 때만 넣는다)')
    empty = [' | '.join(v) for k, v in blocks if k in ('org', 'track', 'entry') and any(not x for x in v[:-1])]
    if empty:
        notes.append(f'주의: 빈 칸이 있는 줄(|와 | 사이가 비었음) {empty[:3]}')
    odd = [v for v in flat_values(meta, blocks) if _clean_inline(v).count('**') % 2]
    if odd:
        notes.append(f'주의: 짝이 맞지 않는 ** 가 있어 그대로 찍힘 {odd[:3]}')
    left = PLACEHOLDER_RE.findall(text)
    if left:
        notes.append(f'주의: 제출본에 자리표시가 남음 {left}')
    samples = sample_lines()
    stale = [v for v in flat_values(meta, blocks) if TEMPLATE_RE.search(v.strip()) or v in samples]
    if stale:
        notes.append(f'주의: 채우지 않은 템플릿 문구가 남음 {stale[:3]}')
    doubtful = [u for t in [meta.get('contact', ''), meta.get('links', '')] + [v for k, v in blocks if isinstance(v, str) and line_links(k, v)]
                for u in doubtful_links(t)]
    if doubtful:
        notes.append(f'확인: 한글이 붙은 주소가 맞게 연결됐는지 눌러 본다 {doubtful[:3]} (주소 뒤는 한 칸 띄운다)')
    kinds = [k for k, _ in blocks] + ['section']
    hollow = [v for i, (k, v) in enumerate(blocks) if k == 'section' and kinds[i + 1] == 'section']
    if hollow:
        notes.append(f'주의: 내용이 없는 빈 섹션 {hollow} (제목째 지운다)')
    lines = [v for k, v in blocks if k in ('para', 'meta')]
    glued = [v for v in lines if GLUED_MD.match(v)]
    if glued:
        notes.append(f"주의: 기호 뒤에 빈칸이 없어 제목·글머리표로 읽지 못함 {len(glued)}줄 {glued[:3]} ('## 제목', '- 항목'처럼 띄운다)")
    marks = [v for v in lines if OTHER_MARK.match(v)]
    if marks:
        notes.append(f"주의: 글머리표로 읽지 않는 기호로 시작함 {len(marks)}줄 {marks[:3]} ('- 항목'으로 쓴다)")
    unknown = [v for k, v in blocks if k == 'para' and UNKNOWN_MD.match(v)]
    if unknown:
        notes.append(f'주의: 지원하지 않는 마크다운이 글자 그대로 찍힘(표·코드 블록·# 제목·그림·가로줄) {unknown[:3]}')
    return notes


def _squash(text):
    """공백과 합자(ﬁ) 차이를 없애 입력과 PDF 글자를 비교할 수 있게 한다. 폭 없는 문자와 이모지는 PDF에서 다르게 읽히므로 뺀다."""
    return ''.join(c for c in unicodedata.normalize('NFKC', text)
                   if not (c.isspace() or c in '\ufe0e\ufe0f\ufffd' or unicodedata.category(c) in ('Cf', 'Cs')
                           or (ord(c) > 0xffff and unicodedata.category(c) in ('So', 'Sk'))))


def _other_texts(meta, blocks):
    """글머리표와 회사·프로젝트·학력 줄 말고 PDF에 있어야 하는 글(머리글, 소개, 회색 줄, 기술 스택, 일반 문단, 묶음 제목)."""
    texts = [meta['name']] if meta.get('name') else []
    texts += [plain(meta[k]) for k in ('headline', 'subline', 'contact', 'links') if meta.get(k)]
    for kind, val in blocks:
        if kind in ('para', 'meta', 'note'):
            texts.append(plain(val))
        elif kind in ('row', 'group'):
            texts += [plain(c) for c in val]
    return [t for t in texts if _squash(t)]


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


def check(pdf_path, blocks, order, render_dir, meta=None, st=STYLE):
    try:
        import pymupdf
    except ImportError:
        return ['pymupdf 없음: PDF 점검·렌더링 건너뜀']
    doc = pymupdf.open(pdf_path)
    pages = [_squash(page.get_text()) for page in doc]
    flat = ''.join(pages)
    # 두 쪽에 걸친 문단 사이에 바닥글(이름 · 쪽 / 전체)이 끼어 끊겨 보이지 않게 뺀다
    name = (meta or {}).get('name', '')
    body = ''.join(p.replace(_squash(f'{name}·{i}/{len(doc)}'), '', 1) if name and i > 1 else p for i, p in enumerate(pages, 1))
    notes = [f'쪽수 {len(doc)}']
    limit = st.get('max_pages', 2)
    if len(doc) > limit:
        notes.append('주의: 2쪽 초과(경력 5년 미만이면 1~2쪽 권장, 자세한 내용은 경력기술서로)' if limit == 2
                     else f'주의: {limit}쪽 초과(대표 프로젝트 3~5건만 남기고 건당 1쪽 이내로 줄인다)')
    bullets = [plain(v) for k, v in blocks if k in ('bullet', 'subbullet')]
    missing = [b for b in bullets if _squash(b) not in body]
    notes.append(f'글머리표 {len(bullets)}개 중 PDF에 없는 것 {len(missing)}개')
    notes += [f'  누락: {m}' for m in missing]
    heads = [[plain(c) for c in v] for k, v in blocks if k in ('org', 'track', 'entry')]
    lost = [c for cells in heads for c in cells if _squash(c) not in body]
    if heads:
        notes.append(f'회사·프로젝트·학력 줄 {len(heads)}개 중 PDF에 없는 글자 {len(lost)}곳')
        notes += [f'  누락: {c}' for c in lost]
    others = _other_texts(meta or {}, blocks)
    gone = [s for s in others if _squash(s) not in body]
    if others:
        notes.append(f'머리글·소개·회색 줄·기술 스택·일반 문단 {len(others)}곳 중 PDF에 없는 것 {len(gone)}곳')
        notes += [f'  누락: {s}' for s in gone]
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
    return notes, bool(missing or lost or gone or past) or not ordered_ok   # 누락·여백 넘침·순서 어긋남은 종료 코드 1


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
    ap = argparse.ArgumentParser(description='resume-kit 이력서 양식 빌드')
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
    st = choose_style(meta)
    out = (a.out_dir or source.parent).resolve()
    try:
        out.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        raise UserError(f'출력 폴더를 만들지 못했습니다: {out} ({e.strerror})') from None
    # 파일명: 공백·괄호·경로 구분자 없이(format-guide 7절). 출력 폴더 밖에 쓰지 않는다
    wanted = re.sub(r'(?:\.(?:pdf|docx?))+$', '', (meta.get('file') or '').strip(), flags=re.I)   # 확장자는 빌더가 붙인다
    stem = re.sub(r'[\s()\[\]{}/\\:*?"<>|]+|\.\.', '', wanted or f"{meta['name']}_{st['doc']}") or st['doc']
    docx_path, pdf_path = out / f'{stem}.docx', out / f'{stem}.pdf'
    fonts = installed_fonts()
    # LibreOffice로 만들라고 지정했으면 Word에서 확인한 가변 글꼴 문제와 상관없으므로 거르지 않는다
    variable = set() if a.pdf == 'libreoffice' else variable_only_fonts(meta.get('font'))
    font, auto_font, missing_font = resolve_font(meta.get('font'), fonts, variable)
    order = build(meta, blocks, docx_path, st, source.parent, font=font)
    print(f'DOCX: {docx_path}')
    print(f"양식: {st['template']} · 모양: {st['design']}")
    found = bool(set(_font_keys(font)) & fonts)
    print(f'글꼴: {font}' + ((' (자동 선택)' if found else ' (기본값)') if auto_font else ''))
    for n in font_notes(font, auto_font, missing_font, fonts, variable):
        print(n)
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
        result = check(pdf_path, blocks, order, out / '_render' if a.render else None, meta, st)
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

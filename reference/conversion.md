# MD → HWPX 변환 및 스타일 후처리

## 목차

- [핵심 워크플로우: MD → HWPX 변환 (Pandoc 방식)](#핵심-워크플로우-md--hwpx-변환-pandoc-방식)
- [hwpx_convert.py 기본 변환](#hwpx_convertpy-기본-변환)
- [스타일 후처리: header.xml 수정](#스타일-후처리-headerxml-수정)
- [스타일 후처리: section0.xml 수정](#스타일-후처리-section0xml-수정)
- [전체 변환 워크플로우 예시](#전체-변환-워크플로우-예시)
- [필수 후처리: 빈 셀 수정](#필수-후처리-빈-셀-수정)
- [변환 결과 구조와 함정](#변환-결과-구조와-함정)
- [인쇄용 배포 문서 디자인](#인쇄용-배포-문서-디자인)
- [주의사항](#주의사항)

## 핵심 워크플로우: MD → HWPX 변환 (Pandoc 방식)

> 간단한 문서에 적합. 복잡한 보고서는 `reference/build-from-scratch.md` 참조.

1. **사전 요구사항 확인**: `pip install pypandoc-hwpx` (미설치 시 ModuleNotFoundError)
2. **전처리**: (a) 따옴표(`"…"`, `'…'`, `"…"`, `'…'`)는 **`hwpx_convert.py`가 자동 보호한다**(아래 "따옴표 보호 (자동)"). Pandoc HWPX writer가 따옴표 쌍 안 텍스트를 통째 누락시키는 버그를 변환 전 PUA(U+E000~) 치환 → 변환 후 Contents/*.xml에서 원복으로 우회한다(아포스트로피도 안전 왕복). 끄려면 `--no-quote-fix`. **수동 PUA 전처리 더는 불필요.** (b) `> ` blockquote → `【인용】` 마커 치환 또는 일반 문단으로 변환은 **여전히 수동 필수**.
3. **기본 변환**: `python convert/hwpx_convert.py <입력.md> -o <출력.hwpx>` (따옴표 보호 자동 적용. header·section 뿌리에 `standalone="yes"` 선언과 한컴 이름공간 선언도 넣는다. Pandoc 원본에는 없어 `hwpx-validate-package`가 ERROR를 냈다. 후처리에서 뿌리 요소를 새로 만들지 말고 문자열 치환이나 lxml로 고치면 그대로 남는다)
4. **빈 셀 수정** (필수!): `python hwpx_edit.py <출력.hwpx> --fix-empty-cells`: MD 표의 빈 셀(` | | `)이 HWPX에서 `<hp:subList>`만 있고 `<hp:p>`가 없는 상태로 변환됨. 한글 엔진이 이를 만나면 약 15초 로딩 후 안전 종료함(XSD 스키마는 통과하므로 `hwpx-validate`로는 탐지 불가). `hwpx_convert.py`는 이 보정을 자동 적용하지 않으므로 **변환 직후 반드시 실행**.
5. **스타일 후처리** (raw XML 편집):
   - header.xml: borderFill 추가 (표 배경색), charPr 추가 (굵은/이탤릭), 본문 글꼴 크기 변경
   - section0.xml: 표 헤더 행 배경색, 합계 행 배경색, 인용문 좌측 여백+이탤릭, `【인용】` 마커 제거
   - lineseg 전체 제거 (`re.sub(r'<hp:linesegarray>.*?</hp:linesegarray>', '', xml, flags=re.DOTALL)`)
   - 제목 글자색 검정 보정(아래 "제목 글자색이 파란색으로 나온다")
   - 한글에서 제목 앞 개요 번호 확인, 새 스타일 id는 기존 번호에 잇기(아래 같은 이름 절)
   - 재패키징은 `reference/warnings-editing.md` 15번 규칙(mimetype 첫 항목·STORED, `standalone="yes"`)
6. **머리글/바닥글**: python-hwpx API (`doc.set_header_text()`, `doc.set_footer_text()`)
7. **검증**: `hwpx-validate <출력.hwpx>`, 제출본이면 `hwpx-validate-package <출력.hwpx>`도(ERROR 0이어야 한다)
8. **인쇄용 문서면 디자인 보정** (안내문·가정통신문·고사지·**학생 작성용 양식** 등): 기본 변환물은 균일 180% 줄간격 + 큰 섹션 제목으로 페이지 수가 부풀고 표가 경계에서 잘린다. 줄간격 용도별 차등화(읽는 곳은 조이고 쓰는 곳은 200~215%로 넓힘), 섹션 제목 위계 압축, 용지 위·헤더 여백 축소, 논리 구획 앞 `pageBreak="1"` 삽입, 핵심 평가어 굵게+밑줄 강조를 적용. 학생이 손으로 쓸 작성칸·내용 구획은 표가 아니라 **`hp:rect` 작성칸/구획 박스**로 만든다(재사용 함수 `make_rect_box` 제공) → 아래 "인쇄용 배포 문서 디자인" 참조.

**주의**: 스타일 후처리에서 한국어 텍스트 검색 시, `python -c "..."` 터미널 명령은 cp949 인코딩 문제 발생. 반드시 `.py` 파일(UTF-8)로 작성하거나 유니코드 이스케이프(`"\uc778\uc6a9"` = "인용") 사용.

> 상세 코드 패턴 (borderFill/charPr 추가, 표 행 스타일링, 인용문 스타일링 등)은 아래 절들에 있다.

## hwpx_convert.py 기본 변환

### 사전 요구사항

```bash
pip install pypandoc-hwpx   # pypandoc + HWPX 변환 지원
```

- 미설치 시 `ModuleNotFoundError: No module named 'pypandoc_hwpx'` 발생
- 내부적으로 Pandoc 사용 (시스템에 Pandoc 설치 필요)

### 기본 사용법

```bash
python <스킬디렉토리>/convert/hwpx_convert.py <입력.md> -o <출력.hwpx>
```

따옴표 보호는 텍스트 입력(MD·HTML·RST·TEX·TXT)에만 걸린다. DOCX는 그대로 Pandoc에 넘긴다.

### 알려진 제한사항

| 요소 | 변환 결과 | 해결 방법 |
|------|----------|----------|
| 제목 (`#`, `##`, `###`, `####`) | 정상 변환 (스타일 ID 자동 매핑) | - |
| 표 (마크다운 테이블) | 정상 변환 (borderFill=3, 테두리 있음) | - |
| 볼드/이탤릭 | 정상 변환 | - |
| 목록 (`-`, `1.`) | 정상 변환 (paraPrIDRef에 들여쓰기 적용) | - |
| **빈 표 셀 (`\| \|`)** | **`<hp:p>` 누락 → 한글 크래시** | `fix_empty_cells()` 필수 (아래 참조) |
| **blockquote (`>`)** | **내용 전체 누락** | 전처리 필요 (아래 참조) |
| 따옴표 안 텍스트 (`"…"`, `'…'`, `"…"`, `'…'`) | 보존 (`hwpx_convert.py` 자동 보호. `--no-quote-fix`로 끄면 누락) | - |
| 각주 (`[^N]`) | 정상 변환 (페이지 하단 각주) | 일부 각주가 문서 끝 미주로 남을 수 있음 |
| 수평선 (`---`) | 변환되지 않음 | - |
| 인라인 코드, 코드 블록 | 일반 텍스트로 변환 | - |

### Blockquote 전처리 패턴

hwpx_convert.py가 `>` blockquote 내용을 완전히 누락시키므로, 변환 전 마커로 치환해야 한다.

```python
# -*- coding: utf-8 -*-
"""MD 전처리: blockquote를 마커 텍스트로 변환"""

QUOTE_MARKER = "\u3010\uc778\uc6a9\u3011"  # 【인용】

def preprocess_md(input_path, output_path):
    with open(input_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    modified = []
    for line in lines:
        if line.startswith('> '):
            modified.append(QUOTE_MARKER + line[2:])
        else:
            modified.append(line)

    with open(output_path, 'w', encoding='utf-8') as f:
        f.writelines(modified)
```

변환 후 후처리 스크립트에서 `【인용】` 마커를 찾아 스타일을 적용하고 마커를 제거한다.

### 따옴표 보호 (자동)

Pandoc의 HWPX writer는 따옴표(`"…"`, `'…'`, `"…"`, `'…'`) 안의 텍스트를 통째로 누락시킨다. `hwpx_convert.py`가 기본으로 이를 막는다: 변환 전에 따옴표를 사설 영역(U+E000~) 문자로 바꾸고, 변환 후 `Contents/*.xml`에서 원래 문자로 되돌린다(아포스트로피도 원형 그대로 왕복). 수동 전처리·후처리를 하지 않는다. 끄려면 `--no-quote-fix`(끄면 따옴표 안 텍스트가 누락된다). → 사례

**주의: `re.sub` replacement string의 역참조 함정**:

```python
# ❌ 잘못된 예시 (\1이 그룹 역참조가 아닌 SOH 제어문자(U+0001)로 해석됨)
re.sub(r'"([^"]+)"', '\u300e\\1\u300f', text)

# ✅ 올바른 예시 (lambda로 그룹 참조)
re.sub(r'"([^"]+)"', lambda m: '\u300e' + m.group(1) + '\u300f', text)
```

비-raw 문자열에서 `\uXXXX`가 유니코드 문자로 먼저 해석된 후 `\\1`이 `\1`이 되는데, `re.sub`이 이를 octal escape(U+0001)로 처리한다. **반드시 lambda 사용.**

### HWPX 변환 결과 텍스트 검증 시 주의사항

`hwpx_edit.py --to-md`는 따옴표 안 글자까지 옮기고 recall을 스스로 검사한다. XML 원문과 직접 대조하려면 **`<hp:t>` join 방식으로 검증**한다: Pandoc은 특수 문자 경계에서 텍스트를 별도 `<hp:run>`으로 분리하므로, 단순 substring 검색이 실패할 수 있다. 정확한 검증은 모든 `<hp:t>` 텍스트를 join:

```python
import zipfile, re

def extract_all_text(hwpx_path):
    """section0.xml의 모든 <hp:t> 텍스트를 join하여 반환 (검증용)"""
    with zipfile.ZipFile(hwpx_path, 'r') as z:
        section = z.read('Contents/section0.xml').decode('utf-8')
    return ''.join(re.findall(r'<hp:t>(.*?)</hp:t>', section))

# 사용 예
full_text = extract_all_text('output.hwpx')
assert '본' in full_text       # 1글자 따옴표 내 텍스트 확인
assert '어떻게' in full_text
```

## 스타일 후처리: header.xml 수정

변환된 HWPX의 `Contents/header.xml`에는 기본 스타일만 포함되어 있다.
표 배경색, 굵은 글씨, 이탤릭 등을 추가하려면 `borderFill`과 `charPr` 항목을 추가해야 한다.

### borderFill 추가 (표 배경색)

```python
import zipfile, re

def add_border_fills(header_xml):
    """header.xml에 배경색 borderFill 항목 추가"""
    m = re.search(r'<hh:borderFills itemCnt="(\d+)">', header_xml)
    old_cnt = int(m.group(1))
    header_xml = header_xml.replace(
        f'<hh:borderFills itemCnt="{old_cnt}">',
        f'<hh:borderFills itemCnt="{old_cnt + 2}">'
    )

    # 테두리 + 배경색 borderFill 템플릿
    def make_border_fill(bf_id, face_color):
        return f'''<hh:borderFill id="{bf_id}" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">
        <hh:slash type="NONE" Crooked="0" isCounter="0" />
        <hh:backSlash type="NONE" Crooked="0" isCounter="0" />
        <hh:leftBorder type="SOLID" width="0.12 mm" color="#000000" />
        <hh:rightBorder type="SOLID" width="0.12 mm" color="#000000" />
        <hh:topBorder type="SOLID" width="0.12 mm" color="#000000" />
        <hh:bottomBorder type="SOLID" width="0.12 mm" color="#000000" />
        <hh:diagonal type="SOLID" width="0.1 mm" color="#000000" />
        <hc:fillBrush>
          <hc:winBrush faceColor="{face_color}" hatchColor="#000000" alpha="0" />
        </hc:fillBrush>
    </hh:borderFill>'''

    header_bf = make_border_fill(old_cnt + 1, "#E6E6E6")  # 표 헤더 행
    summary_bf = make_border_fill(old_cnt + 2, "#F2F2F2")  # 합계/요약 행

    header_xml = header_xml.replace(
        '</hh:borderFills>',
        header_bf + '\n' + summary_bf + '\n</hh:borderFills>'
    )
    return header_xml, old_cnt + 1, old_cnt + 2  # header_bf_id, summary_bf_id
```

### charPr 추가 (굵은/이탤릭 글자)

```python
def add_char_property(header_xml, height=1100, bold=False, italic=False,
                      text_color="#000000"):
    """header.xml에 새 charPr 추가. 반환: (수정된 xml, 새 charPr ID)"""
    m = re.search(r'<hh:charProperties itemCnt="(\d+)">', header_xml)
    old_cnt = int(m.group(1))
    header_xml = header_xml.replace(
        f'<hh:charProperties itemCnt="{old_cnt}">',
        f'<hh:charProperties itemCnt="{old_cnt + 1}">'
    )

    attrs = f'id="{old_cnt}" height="{height}" textColor="{text_color}"'
    attrs += ' shadeColor="none" useFontSpace="0" useKerning="0" symMark="NONE"'
    attrs += ' borderFillIDRef="2"'
    if bold:
        attrs += ' bold="1"'
    if italic:
        attrs += ' italic="1"'

    new_char = f'''<hh:charPr {attrs}>
        <hh:fontRef hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0" />
        <hh:ratio hangul="100" latin="100" hanja="100" japanese="100" other="100" symbol="100" user="100" />
        <hh:spacing hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0" />
        <hh:relSz hangul="100" latin="100" hanja="100" japanese="100" other="100" symbol="100" user="100" />
        <hh:offset hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0" />
        <hh:underline type="NONE" shape="SOLID" color="#000000" />
        <hh:strikeout shape="NONE" color="#000000" />
        <hh:outline type="NONE" />
        <hh:shadow type="NONE" color="#C0C0C0" offsetX="5" offsetY="5" />
      </hh:charPr>'''

    header_xml = header_xml.replace(
        '</hh:charProperties>',
        new_char + '\n</hh:charProperties>'
    )
    return header_xml, old_cnt
```

### 본문 글꼴 크기 변경

```python
def adjust_font_size(header_xml, char_pr_id=0, new_height=1100):
    """charPr의 height 변경 (1100 = 11pt, 1000 = 10pt)"""
    header_xml = header_xml.replace(
        f'<hh:charPr id="{char_pr_id}" height="1000"',
        f'<hh:charPr id="{char_pr_id}" height="{new_height}"'
    )
    return header_xml
```

## 스타일 후처리: section0.xml 수정

### 장 제목 박스 (표 박스 래퍼) 삽입

장 제목 등 단락을 1행 1열 배경색 표로 감싸는 패턴.

**⚠️ 핵심 주의사항**

1. **`<hp:ctrl>` 래퍼 금지**: 표를 단락 내부에 삽입할 때 `<hp:run><hp:ctrl><hp:tbl>…</hp:tbl></hp:ctrl></hp:run>` 구조는 XSD 스키마는 통과하지만 한컴 COM의 `Open()`에서 RPC 크래시(`-2147023170`: 원격 프로시저 호출 실패) 발생. Pandoc 원본 표 구조와 동일하게 **`<hp:run>` 직계**에 `<hp:tbl>`을 두어야 함.

   ```xml
   <!-- ❌ 크래시 발생 -->
   <hp:p><hp:run><hp:ctrl><hp:tbl …>…</hp:tbl></hp:ctrl></hp:run></hp:p>

   <!-- ✅ 올바른 구조 (Pandoc 원본과 동일) -->
   <hp:p><hp:run><hp:tbl …>…</hp:tbl></hp:run></hp:p>
   ```

2. **`<hp:subList id="">` 빈 id 금지**: 셀 내부 subList의 `id` 속성은 고유한 숫자(정수 문자열)를 반드시 부여해야 함. 빈 문자열은 COM Open 크래시의 원인.

3. **Pandoc 출력의 heading styleIDRef 매핑** (기본값):
   - `#` (h1) → styleIDRef="2"
   - `##` (h2) → styleIDRef="3"
   - `###` (h3) → styleIDRef="4"
   - `####` (h4) → styleIDRef="5"

   **주의**: 다른 템플릿에서는 `##`→4로 매핑되기도 함. 새 문서 작업 시 실제 분포를 먼저 확인할 것:

   ```bash
   python -c "import zipfile, re; s = zipfile.ZipFile('doc.hwpx').read('Contents/section0.xml').decode(); from collections import Counter; print(Counter(re.findall(r'styleIDRef=\"(\d+)\"', s)))"
   ```

**장 제목 박스 템플릿 (검증 완료)**:

```python
CHAPTER_BOX_TEMPLATE = (
    '<hp:p paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
    '<hp:run charPrIDRef="0">'
    '<hp:tbl id="{tbl_id}" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" '
    'textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="1" '
    'rowCnt="1" colCnt="1" cellSpacing="0" borderFillIDRef="{bf_id}" noAdjust="0">'
    '<hp:sz width="45000" widthRelTo="ABSOLUTE" height="1200" heightRelTo="ABSOLUTE" protect="0"/>'
    '<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="1" allowOverlap="0" '
    'holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" '
    'horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
    '<hp:outMargin left="0" right="0" top="200" bottom="600"/>'
    '<hp:inMargin left="510" right="510" top="200" bottom="200"/>'
    '<hp:tr>'
    '<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" '
    'borderFillIDRef="{bf_id}">'
    '<hp:subList id="{sub_id}" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" '
    'linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">'
    '<hp:p paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
    '<hp:run charPrIDRef="{char_id}"><hp:t>{title}</hp:t></hp:run>'
    '</hp:p>'
    '</hp:subList>'
    '<hp:cellAddr colAddr="0" rowAddr="0"/>'
    '<hp:cellSpan colSpan="1" rowSpan="1"/>'
    '<hp:cellSz width="45000" height="1200"/>'
    '<hp:cellMargin left="510" right="510" top="200" bottom="200"/>'
    '</hp:tc></hp:tr></hp:tbl></hp:run></hp:p>'
)


def wrap_chapter_headings(section_xml, chapter_bf_id, chapter_char_id,
                          target_style_id="3"):
    """대상 heading 문단을 배경색 표 박스로 치환. target_style_id는 문서에 맞춰 지정 (## 은 보통 3)."""
    pattern = re.compile(
        rf'<hp:p([^>]*styleIDRef="{target_style_id}"[^>]*)>(.*?)</hp:p>',
        re.DOTALL,
    )
    counter = {'n': 0}

    def esc(s):
        return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')

    def repl(m):
        texts = re.findall(r'<hp:t[^>]*>([^<]*)</hp:t>', m.group(2))
        title = ''.join(texts).strip()
        if not title:
            return m.group(0)
        counter['n'] += 1
        return CHAPTER_BOX_TEMPLATE.format(
            tbl_id=f"99000{counter['n']:03d}",
            sub_id=f"98000{counter['n']:03d}",
            bf_id=chapter_bf_id,
            char_id=chapter_char_id,
            title=esc(title),
        )

    return pattern.sub(repl, section_xml)
```

검증: `hwpx-validate` 통과 + rhwp PDF(`hwpx_edit.py --to-pdf`) 또는 한글에서 직접 열어 확인(Pandoc 생성물이라 COM으로 처리하지 않는다). → 사례

### 표 헤더/합계 행 스타일링

```python
def style_table_rows(section_xml, header_bf_id, summary_bf_id, bold_char_id,
                     summary_table_indices=None):
    """표의 첫 행(헤더)에 배경색+굵은 글씨, 특정 표의 마지막 행(합계)에 배경색+굵은 글씨 적용.

    Args:
        summary_table_indices: 합계 행이 있는 표의 인덱스 집합 (예: {0, 1, 3})
    """
    if summary_table_indices is None:
        summary_table_indices = set()

    tables = list(re.finditer(r'<hp:tbl\b[^>]*>', section_xml))
    tbl_idx = 0

    while tbl_idx < len(tables):  # for 금지: 치환으로 길이가 바뀌면 뒤 표 위치가 어긋난다
        tbl_start = tables[tbl_idx].start()
        tbl_end = section_xml.find('</hp:tbl>', tbl_start) + len('</hp:tbl>')
        tbl_xml = section_xml[tbl_start:tbl_end]

        rows = list(re.finditer(r'<hp:tr\b', tbl_xml))
        if not rows:
            tbl_idx += 1
            continue

        # 헤더 행 (첫 번째 행)
        r0_start = rows[0].start()
        r0_end = rows[1].start() if len(rows) > 1 else tbl_xml.find('</hp:tr>', r0_start) + 7
        header_row = tbl_xml[r0_start:r0_end]
        styled = re.sub(r'borderFillIDRef="3"', f'borderFillIDRef="{header_bf_id}"', header_row)
        styled = re.sub(r'charPrIDRef="0"', f'charPrIDRef="{bold_char_id}"', styled)
        tbl_xml = tbl_xml[:r0_start] + styled + tbl_xml[r0_end:]

        # 합계 행 (마지막 행)
        if tbl_idx in summary_table_indices:
            rows = list(re.finditer(r'<hp:tr\b', tbl_xml))  # 재계산
            rn_start = rows[-1].start()
            rn_end = tbl_xml.find('</hp:tr>', rn_start) + 7
            last_row = tbl_xml[rn_start:rn_end]
            styled = re.sub(r'borderFillIDRef="3"', f'borderFillIDRef="{summary_bf_id}"', last_row)
            styled = re.sub(r'charPrIDRef="0"', f'charPrIDRef="{bold_char_id}"', styled)
            tbl_xml = tbl_xml[:rn_start] + styled + tbl_xml[rn_end:]

        section_xml = section_xml[:tbl_start] + tbl_xml + section_xml[tbl_end:]
        # 이후 표 위치 재계산
        tables = list(re.finditer(r'<hp:tbl\b[^>]*>', section_xml))
        tbl_idx += 1

    return section_xml
```

표를 치환하는 루프는 `for`로 돌리지 않는다(길이가 바뀌면 뒤 표 위치가 어긋난다). → 사례

### 표 열 너비 조정 (가독성)

> **열 너비뿐 아니라 행 높이·셀 다문단도 같은 raw 후처리로 조정한다.** 예: 서답형 답안지 답란 확장: `colAddr`별 `cellSz width` 재배분(답란 열 넓게)·`rowAddr`별 `cellSz height` 확대(작성 공간)·답란 셀의 `<hp:p>`를 deepcopy로 복제해 "(1)"·빈·"(2)"·빈 다문단으로 분리(텍스트 바꾼 문단은 `<hp:linesegarray>` 제거, 재패키징 시 mimetype 첫 항목·ZIP_STORED). 표 식별은 헤더 셀 텍스트로 한다.

**문제**: Pandoc HWPX 기본 변환은 모든 표의 열을 **균등 너비**로 생성한다. 내용 길이와 무관하게 일률 너비가 적용되어, 짧은 헤더(예: `순위`, `응답률`)와 긴 헤더(예: `개선 과제`)가 같은 폭을 차지하며 여백만 남고 내용이 눈에 들어오지 않는다.

**해결**: 표별로 열 너비 비율을 배정하는 후처리 함수를 적용한다. 총 너비(기본 45000 HWPUNIT)는 유지하고, `colAddr` 기준으로 각 셀의 `<hp:cellSz width="..."/>`를 덮어쓴다.

```python
import re

TABLE_TOTAL_W = 45000  # hp:sz width 기본값 (A4 본문폭)

def apply_column_widths(section_xml: str, widths_by_table: dict,
                        skip_single_col: bool = True) -> str:
    """표 열 너비를 내용 기반 비율로 조정.

    Args:
        widths_by_table: {content_table_index: [col0_width, col1_width, ...]}
                         content_table_index는 1열짜리 장 제목 박스를 제외한
                         실제 내용 표(colCnt > 1)의 0-based 순번.
                         각 너비 리스트의 합은 TABLE_TOTAL_W(45000)가 되어야 함.
        skip_single_col: 1열 박스 표(장 제목 등)는 건드리지 않음 (기본 True).

    예시:
        apply_column_widths(section, {
            0: [13500, 31500],          # 항목/내용 30:70
            1: [31500, 13500],          # 지표/수치 70:30
            2: [6000, 30000, 9000],     # 순위/과제/응답률 13:67:20
        })
    """
    content_idx = 0
    out, cursor = [], 0
    for m in re.finditer(r'<hp:tbl\b[^>]*colCnt="(\d+)"[^>]*>', section_xml):
        col_cnt = int(m.group(1))
        tbl_start = m.start()
        tbl_end = section_xml.find('</hp:tbl>', tbl_start) + len('</hp:tbl>')
        out.append(section_xml[cursor:tbl_start])
        tbl = section_xml[tbl_start:tbl_end]

        if skip_single_col and col_cnt == 1:
            out.append(tbl)
        elif col_cnt > 1:
            widths = widths_by_table.get(content_idx)
            content_idx += 1
            if widths and len(widths) == col_cnt:
                assert sum(widths) == TABLE_TOTAL_W, (
                    f"표 {content_idx - 1} 너비 합계 {sum(widths)} != {TABLE_TOTAL_W}")
                def _repl(cell_m):
                    cell = cell_m.group(0)
                    ca = re.search(r'<hp:cellAddr colAddr="(\d+)"', cell)
                    if not ca:
                        return cell
                    col = int(ca.group(1))
                    return re.sub(
                        r'(<hp:cellSz width=")\d+(")',
                        rf'\g<1>{widths[col]}\g<2>',
                        cell, count=1,
                    )
                tbl = re.sub(r'<hp:tc\b.*?</hp:tc>', _repl, tbl, flags=re.DOTALL)
            out.append(tbl)
        else:
            out.append(tbl)
        cursor = tbl_end
    out.append(section_xml[cursor:])
    return ''.join(out)
```

**너비 배정 가이드라인** (내용 비례):

| 열 유형 | 권장 비율 | 예 (총 45000 기준) |
|:---|:---:|:---|
| 순위·번호 (1~2자리) | 12~15% | 6000 |
| 짧은 라벨 (지표·항목·주제 등) | 25~35% | 13500 |
| 수치·퍼센트 | 18~25% | 9000 ~ 11000 |
| 긴 설명·과제명 | 60~70% | 30000 ~ 31500 |
| 2열 표 (라벨/값) | 30:70 또는 70:30 | 13500/31500 |
| 3열 표 (순위/과제/수치) | 13:67:20 내외 | 6000/30000/9000 |

**원칙**:
1. **열의 합은 `TABLE_TOTAL_W`(45000)**. 분모 유지 안 하면 `<hp:sz>` 와 불일치해 한글이 재계산.
2. **모든 행의 cellSz를 같은 colAddr끼리 일치시킬 것**. 일부 행만 바꾸면 한글이 첫 행 기준으로 표시해 나머지 행이 찌그러짐.
3. **1열 박스 표(장 제목)는 건드리지 않음**. `skip_single_col=True` 기본값 유지.
4. **검증**: 적용 후 `hwpx-validate` 통과 + rhwp PDF(`hwpx_edit.py --to-pdf`) 또는 한글에서 직접 열어 확인. Pandoc 생성물이라 COM 왕복은 쓰지 않는다(COM은 본문을 0자로 읽는다, `reference/warnings-com.md` 4번). COM 왕복은 COM으로 만든 문서에만 쓴다.

**적용 사례**: 설문조사 요약 HWPX (표 4개, 2·3열 혼재). 조사 개요 30:70, 8대 지표 70:30, TOP 5 13:67:20, 주제별 언급 70:30 적용 후 가독성 확인.

### 인용문 (blockquote) 스타일링

```python
QUOTE_MARKER = "\u3010\uc778\uc6a9\u3011"  # 【인용】

def style_blockquotes(section_xml, quote_para_id, italic_char_id):
    """【인용】 마커가 있는 문단에 좌측 여백 + 이탤릭 적용 후 마커 제거"""
    styled_count = 0
    start_search = 0
    while True:
        idx = section_xml.find(QUOTE_MARKER, start_search)
        if idx < 0:
            break

        p_start = section_xml.rfind('<hp:p ', 0, idx)
        p_end = section_xml.find('</hp:p>', idx) + len('</hp:p>')
        if p_start < 0 or p_end < len('</hp:p>'):
            start_search = idx + 1
            continue

        para = section_xml[p_start:p_end]
        new_para = para.replace(QUOTE_MARKER, '')
        new_para = re.sub(r'paraPrIDRef="\d+"', f'paraPrIDRef="{quote_para_id}"', new_para, count=1)
        new_para = re.sub(r'charPrIDRef="\d+"', f'charPrIDRef="{italic_char_id}"', new_para)

        section_xml = section_xml[:p_start] + new_para + section_xml[p_end:]
        styled_count += 1
        start_search = p_start + len(new_para)

    return section_xml, styled_count
```

인용문용 paraPr (좌측 여백) 추가:

```python
def add_quote_para_property(header_xml):
    """좌측 여백이 있는 paraPr 추가 (인용문용)"""
    m = re.search(r'<hh:paraProperties itemCnt="(\d+)">', header_xml)
    old_cnt = int(m.group(1))
    header_xml = header_xml.replace(
        f'<hh:paraProperties itemCnt="{old_cnt}">',
        f'<hh:paraProperties itemCnt="{old_cnt + 1}">'
    )

    # paraPr 0을 복제하여 좌측 여백 추가
    m0 = re.search(r'<hh:paraPr id="0".*?</hh:paraPr>', header_xml, re.DOTALL)
    quote_para = m0.group(0)
    quote_para = re.sub(r'id="0"', f'id="{old_cnt}"', quote_para, count=1)
    quote_para = quote_para.replace(
        '<hc:intent value="0" unit="HWPUNIT" />',
        '<hc:intent value="0" unit="HWPUNIT" />\n'
        '              <hc:left value="2000" unit="HWPUNIT" />'
    )
    header_xml = header_xml.replace(
        '</hh:paraProperties>',
        quote_para + '\n</hh:paraProperties>'
    )
    return header_xml, old_cnt
```

## 전체 변환 워크플로우 예시

```python
# -*- coding: utf-8 -*-
"""MD → 스타일 적용 HWPX 변환 전체 흐름"""
import zipfile, re, os, subprocess, sys

INPUT_MD = "report.md"
OUTPUT_HWPX = "report.hwpx"
TEMP_MD = "_temp_for_hwpx.md"
CONVERTER = "convert/hwpx_convert.py"  # 환경에 맞게 조정 (스킬 디렉토리 기준 경로)

# 1. 전처리: blockquote 마커 삽입 (따옴표는 hwpx_convert.py가 자동 보호)
preprocess_md(INPUT_MD, TEMP_MD)

# 2. 기본 변환
subprocess.run([sys.executable, CONVERTER, TEMP_MD, "-o", OUTPUT_HWPX], check=True)
os.remove(TEMP_MD)

# 3. 표 스타일 후처리 (header.xml + section0.xml)
with zipfile.ZipFile(OUTPUT_HWPX, 'r') as z:
    files = {n: z.read(n) for n in z.namelist() if not n.endswith('/')}
    file_list = [n for n in z.namelist()]

header_xml = files['Contents/header.xml'].decode('utf-8')
section_xml = files['Contents/section0.xml'].decode('utf-8')

header_xml, hdr_bf, sum_bf = add_border_fills(header_xml)
header_xml, bold_id = add_char_property(header_xml, height=1000, bold=True)
header_xml, italic_id = add_char_property(header_xml, height=1100, italic=True, text_color="#555555")
header_xml, quote_para_id = add_quote_para_property(header_xml)
header_xml = adjust_font_size(header_xml, char_pr_id=0, new_height=1100)

section_xml = style_table_rows(section_xml, hdr_bf, sum_bf, bold_id, {0, 1, 3})
section_xml, cnt = style_blockquotes(section_xml, quote_para_id, italic_id)

section_xml = re.sub(r'<hp:linesegarray>.*?</hp:linesegarray>', '', section_xml, flags=re.DOTALL)

# 빈 셀 수정 (필수! 빈 셀이 있으면 한글 크래시)
from lxml import etree
section_root = etree.fromstring(section_xml.encode('utf-8'))
fix_empty_cells(section_root)
section_xml = etree.tostring(section_root, encoding='unicode')

files['Contents/header.xml'] = header_xml.encode('utf-8')
files['Contents/section0.xml'] = section_xml.encode('utf-8')

# 재패키징: mimetype 첫 항목·ZIP_STORED, 나머지는 원본 항목의 압축 방식,
# XML은 standalone="yes" 선언 포함 (reference/warnings-editing.md 15번)
with zipfile.ZipFile(OUTPUT_HWPX, 'r') as z:
    ctype = {i.filename: i.compress_type for i in z.infolist()}
order = ['mimetype'] + [n for n in file_list if n != 'mimetype' and not n.endswith('/')]
with zipfile.ZipFile(OUTPUT_HWPX, 'w') as z:
    for name in order:
        data = files[name]
        if name in ('Contents/header.xml', 'Contents/section0.xml'):
            data = re.sub(rb'^\s*<\?xml[^>]*\?>\s*', b'', data)  # 기존 선언을 standalone 선언으로 교체
            data = b'<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>' + data
        z.writestr(name, data, compress_type=zipfile.ZIP_STORED if name == 'mimetype' else ctype[name])

# 4. python-hwpx API로 머리글/바닥글 추가
from hwpx.document import HwpxDocument
doc = HwpxDocument.open(OUTPUT_HWPX)
doc.set_header_text("보고서 제목", page_type="BOTH")
doc.set_footer_text("- \u0002 -", page_type="BOTH")  # \u0002 = 자동 페이지 번호
doc.save_to_path(OUTPUT_HWPX)

# 5. 검증
subprocess.run(["hwpx-validate", OUTPUT_HWPX], check=True)
```

## 필수 후처리: 빈 셀 수정

hwpx_convert.py는 마크다운 표의 빈 셀(`| |`)을 `<hp:subList>` 안에 `<hp:p>` 없이 생성한다.
한글은 모든 셀에 최소 하나의 `<hp:p>`가 있어야 하므로, 빈 셀이 하나라도 있으면 **파일이 열리다가 바로 닫히는 크래시**가 발생한다.

**변환 후 반드시 이 수정을 적용해야 한다.**

```python
from lxml import etree

HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'

def fix_empty_cells(section_root):
    """빈 셀의 <hp:subList>에 빈 <hp:p> 추가. 한글 크래시 방지."""
    fixed = 0
    for sublist in section_root.iter(f'{{{HP}}}subList'):
        paras = sublist.findall(f'{{{HP}}}p')
        if len(paras) == 0:
            p = etree.SubElement(sublist, f'{{{HP}}}p')
            p.set('paraPrIDRef', '0')
            p.set('styleIDRef', '0')
            p.set('pageBreak', '0')
            p.set('columnBreak', '0')
            p.set('merged', '0')
            run = etree.SubElement(p, f'{{{HP}}}run')
            run.set('charPrIDRef', '0')
            t = etree.SubElement(run, f'{{{HP}}}t')
            t.text = ''
            fixed += 1
    return fixed
```

**증상**: 파일이 열리다가 즉시 닫힘 (오류 메시지 없음)
**원인**: `<hp:subList>` 내부에 `<hp:p>` 자식 요소가 0개
**해결**: 빈 `<hp:p><hp:run><hp:t></hp:t></hp:run></hp:p>` 삽입

## 변환 결과 구조와 함정

### 한국어 텍스트 검색 시 인코딩 함정

Windows 터미널(cp949)에서 `python -c "..."` 로 한국어 문자열을 전달하면 cp949로 인코딩된다.
HWPX 내부 XML은 UTF-8이므로 바이트 불일치로 검색 실패.

**해결 방법**:
1. Python 스크립트를 `.py` 파일로 작성 (UTF-8 저장) + `# -*- coding: utf-8 -*-`
2. 또는 `python -X utf8 -c "..."` 플래그 사용
3. 또는 유니코드 이스케이프 사용: `"\uc778\uc6a9"` (= "인용")

### header.xml 스타일 구조

```
header.xml
├── fontfaces     : 글꼴 정의 (맑은 고딕 등)
├── borderFills   : 테두리 + 배경색 정의 (id로 참조)
├── charProperties : 글자 속성 (크기, 색상, 굵기, 기울임)
├── paraProperties : 문단 속성 (여백, 들여쓰기, 줄간격)
└── styles         : 스타일 정의 (paraPr + charPr 조합)
```

- `borderFillIDRef`: `<hp:tc>` 셀의 테두리/배경 참조
- `charPrIDRef`: `<hp:run>` 텍스트의 글자 속성 참조
- `paraPrIDRef`: `<hp:p>` 문단의 문단 속성 참조

### hwpx_convert.py 생성 기본값

| 요소 | 기본값 |
|------|--------|
| 본문 글꼴 | 맑은 고딕 10pt (charPr id=0, height=1000) |
| 표 셀 borderFill | id=3 (실선 테두리, 배경 없음) |
| 제목 스타일 | 제목 1~9 자동 매핑 (`#` → 제목 2, `##` → 제목 3 등). **글자색은 Word Office 테마 파란색** (아래 참조) |
| 용지 | A4, 좌우 7200(25.4mm), 위 4255(15mm), 아래 4960(17.5mm), 머리말 4250 HWPUNIT |
| 각주 | HWPX 각주 요소(`hp:footNote`)로 변환 |
| **줄간격** | **180%** (`lineSpacing type="PERCENT" value="180"`), 160% 등으로 변경 시 후처리 필수 |

### Pandoc HWPX lineSpacing 주의사항

Pandoc HWPX writer가 생성하는 `lineSpacing` 태그는 **네임스페이스 접두사가 없다**:
- Pandoc 출력: `lineSpacing type="PERCENT" value="180" unit="HWPUNIT"`
- 한컴 COM 출력: `<hc:lineSpacing type="percent" value="160"/>`

줄간격을 후처리로 변경할 때 `hc:lineSpacing` 패턴이 아닌 `lineSpacing` 패턴으로 검색해야 한다:

```python
# ✅ 올바른 패턴 (네임스페이스 무관)
header_xml = re.sub(r'(lineSpacing[^/]*?)value="180"', r'\1value="160"', header_xml)

# ❌ 잘못된 패턴 (Pandoc HWPX에서 매칭 안 됨)
header_xml = re.sub(r'(<hc:lineSpacing[^/]*?)value="\d+"', r'\1value="160"', header_xml)
```

### 제목 글자색이 파란색으로 나온다

Pandoc HWPX writer는 제목 스타일 charPr에 **Word의 Office 테마 색상**을 그대로 박는다. 국내 제출·배포 문서는 본문·제목 모두 검정이 관행이므로, 제목이 있는 문서를 변환했으면 **거의 항상 검정 보정이 필요하다**. 텍스트 검증(`--to-md` recall)·`hwpx-validate`로는 절대 드러나지 않고 렌더링에서만 보이므로, 변환 후 PDF 육안 확인 단계에서 잡는다. → 사례

기본 charPr 색상표(빈 템플릿 기준, id는 문서마다 동일):

| charPr id | 스타일 | 기본 색 |
|---|---|---|
| 2 | 제목(Title) | `#323E4F` |
| 3 | 부제목(Subtitle) | `#4472C4` |
| 4 | 제목 1 | `#2F5496` |
| 5~7 | 제목 2~4 | `#4472C4` |
| 8 | 제목 5~6 | `#8EAADB` |
| 9 | 제목 7~9 | `#B4C6E7` |

`#` → `제목 2`(charPr 5)로 매핑되므로 **id 4만 고치면 안 되고 2~9를 한 번에** 검정으로 바꾼다:

```python
TARGET_IDS = {"2", "3", "4", "5", "6", "7", "8", "9"}

def blacken(m):
    tag = m.group(0)
    cid = re.search(r'id="(\d+)"', tag).group(1)
    if cid not in TARGET_IDS:
        return tag
    color = re.search(r'textColor="([^"]*)"', tag).group(1)
    return tag.replace(f'textColor="{color}"', 'textColor="#000000"')

header_xml = re.sub(r'<hh:charPr id="\d+"[^>]*textColor="[^"]*"[^>]*>', blacken, header_xml)
```

글자 크기(`height`)는 건드리지 않는다. 제목 위계는 크기·굵기로 이미 구분되므로 색만 빼도 구조가 유지된다.

### 한글에서 제목 앞에 개요 번호가 붙는다

Pandoc은 제목 문단 모양을 개요 문단(`<hh:heading type="OUTLINE" .../>`)으로 만든다. 후처리한 문서를 한글에서 열면 제목 앞에 「1.1.」, 「1.1.1.」 같은 개요 번호가 붙을 수 있다. MD 제목에 이미 「1. 들어가며」처럼 번호가 있으면 「1.1.1. 1. 들어가며」로 겹친다. rhwp PDF와 `--to-md`에는 이 번호가 나오지 않으므로 `hwpx_com.py --get-text`나 한글에서 열어 확인한다. 번호가 필요 없으면 제목이 쓰는 문단 모양의 heading을 `type="NONE" idRef="0" level="0"`으로 바꾼다.

### 새 문단·글자 모양 id는 기존 번호에 바로 잇는다

header.xml에 `paraPr`·`charPr`를 추가할 때 id는 기존 항목 수(추가 전 `itemCnt`)부터 빈 번호 없이 붙인다. Pandoc 산출물의 항목 수는 문서마다 다르다(목록이 있으면 문단 모양이 수십 개). 번호를 건너뛰면 한글은 그 모양을 적용하지 않고(정렬·들여쓰기·다음 문단과 함께가 빠짐) rhwp는 적용하므로, rhwp PDF로는 드러나지 않는다. id를 고정값으로 쓰지 말고 `len(re.findall(r'<hh:paraPr id=', header_xml))`로 계산한다.

## 인쇄용 배포 문서 디자인

`hwpx_convert.py`(Pandoc 경로)·build-from-scratch가 찍어내는 기본 스타일은 **화면 가독성 기준**이라, 안내문·가정통신문·고사지·**학생 작성용 양식**처럼 **인쇄·배포**가 목적인 문서에서는 페이지 수를 부풀리고 표를 페이지 경계에서 자른다. 자동 생성 초안과 교사가 한글에서 인쇄용으로 수동 완성한 최종본을 XML 단위로 비교해 도출한 교훈이다. → 사례

| 축 | 자동 생성 기본값 | 인쇄 최종본 | 교훈 |
|----|-----------------|------------|------|
| 줄간격 | 전 문단 균일 **180%** | 읽는 본문·불릿 **100~140%**, 제목 **160~170%**, 학생이 손으로 쓰는 **작성·기입 영역 200~215%** | 용도별 차등화: 읽는 곳은 조이고 **쓰는 곳은 넓힌다** |
| 섹션 제목 크기 | 본문(10~11pt) 대비 **+4pt 이상**(14pt 등) | 본문과 근접(10pt) + 굵게·색으로만 구분 | 1~2장 목표 문서는 제목 과대 금지 |
| 페이지 나눔 | 없음(자연 흐름 → 표가 경계에서 잘림) | 주요 논리 구획 앞 `pageBreak="1"` 수동 삽입 | 표·루브릭이 페이지 머리에서 시작하도록 강제 |
| 기입란 글자 | 본문과 동일 | 본문보다 **+2pt**(손글씨 공간 확보) | `Student No.( ) Name( )` 등은 키움 |
| **용지 여백** | 변환 기본(위·헤더 약 4250 HWPUNIT) | **위·헤더 여백 축소**(top 4255 → 2834, header 4250 → 2834 등) | 1~2장 양식은 여백을 줄여 작성 공간을 확보 |
| **핵심 평가어 강조** | 평문 | 평가 포인트를 **굵게+밑줄**(charPr `underline type="BOTTOM"`) | `성취경험 2가지`·`1가지 이상`·`과거시제 동사` 등 채점 기준어를 시선에 박는다 |
| **점검 목록** | `☐` 평문 나열 | **번호 목록(1~5)** + 항목별 핵심어 강조 | 학생이 빠짐없이 자가 점검하도록 유도 |

### 적용 패턴 (변환 후처리)

```python
# 1) 줄간격 용도별 차등화: 균일 180%를 "읽는 곳은 조이고, 쓰는 곳은 넓힌다"
#    paraPr별로 다른 값을 주려면 header.xml의 paraProperties에 항목을 복제·추가한 뒤
#    section0.xml의 paraPrIDRef를 교체한다 (단일 sub로 전부 바꾸면 표까지 조여짐 주의)
header_xml = re.sub(r'(lineSpacing[^/]*?)value="180"', r'\1value="130"', header_xml)  # 본문 기준
#    손글씨 작성칸용 paraPr만 215%로: rect 박스 안 빈 줄 문단이 참조하는 paraPr의 value를 215로

# 2) 논리 구획 앞 수동 페이지 나눔: 해당 <hp:p>의 pageBreak="0" → "1"
#    예: "4. 평가 일정" 문단을 2페이지 머리로 보내 일정표가 잘리지 않게
section_xml = section_xml.replace(
    '<hp:p id="ID..." paraPrIDRef="N" styleIDRef="M" pageBreak="0"',
    '<hp:p id="ID..." paraPrIDRef="N" styleIDRef="M" pageBreak="1"', 1)

# 3) 용지 위·헤더 여백 축소: section0.xml의 hp:margin 속성 (HWPUNIT, 283≈1mm)
section_xml = re.sub(r'(<hp:margin[^>]*?)header="\d+"', r'\1header="2834"', section_xml)
section_xml = re.sub(r'(<hp:margin[^>]*?)top="\d+"',    r'\1top="2834"',    section_xml)

# 4) 핵심 평가어 굵게+밑줄: header.xml에 underline charPr를 추가한 뒤 해당 run의 charPrIDRef 교체
#    underline charPr 본문: <hh:bold/> + <hh:underline type="BOTTOM" shape="SOLID" color="#000000"/>
```

### 학생 작성용 양식: `hp:rect` 작성칸/구획 박스

학생이 **손으로 쓸 빈 영역**(편지 작성칸)이나 **내용 구획**(예시문 영어/해석 분리)은 표(`tbl`)가 아니라 **`hp:rect` 사각형 도형**으로 만든다. 표 셀은 페이지 경계에서 잘리고 행 추가가 까다롭지만, rect는 `pos`를 **PAPER 절대좌표**로 고정해 원하는 위치·크기에 테두리 박스를 띄우고 그 안에 안내 텍스트(`Dear ___,` ... `Best,`)와 빈 줄을 담는다. → 사례

**구조 요약** (HWPUNIT: 1inch=7200, 1mm≈283):
- floating object: `textWrap="IN_FRONT_OF_TEXT"`, `pos vertRelTo/horzRelTo="PAPER"`
- 테두리: `hp:lineShape`(color, width는 1/100mm 단위. 33이면 약 0.33mm 얇은 선)
- 배경: `hc:winBrush`(faceColor, `alpha="0"`은 불투명 채움이라 뒤 텍스트를 가림)
- 박스 안 텍스트: `hp:drawText > hp:subList(vertAlign) > hp:p...`
- 내부 여백: `hp:textMargin`(283≈1mm)
- 크기/좌표: `hp:sz`·`hp:pos`·`hc:pt0~3` (모두 HWPUNIT)

**재사용 함수** (lineseg는 생략. 한글이 열 때 자동 재계산):

```python
def make_rect_box(lines, *, x_mm, y_mm, w_mm, h_mm,
                  border_color="#000000", border_w=33,
                  fill="#FFFFFF", fill_alpha=0,
                  char_id=0, para_id=0, vert_align="TOP",
                  rect_id=1106931494, inst_id=33189671):
    """테두리 사각형 박스 XML 반환. lines의 각 항목이 박스 안 한 줄(''이면 빈 작성 줄).
    반환 문자열을 본문 임의의 <hp:run charPrIDRef="N">{여기}</hp:run> 안에 삽입한다.
    floating이라 anchor 문단 위치와 무관하게 pos 좌표대로 배치된다."""
    MM = 283
    W, H = int(w_mm * MM), int(h_mm * MM)
    X, Y = int(x_mm * MM), int(y_mm * MM)
    ps = ''.join(
        f'<hp:p id="0" paraPrIDRef="{para_id}" styleIDRef="0" pageBreak="0" '
        f'columnBreak="0" merged="0"><hp:run charPrIDRef="{char_id}">'
        f'<hp:t>{t or " "}</hp:t></hp:run></hp:p>' for t in lines)
    return (
      f'<hp:rect id="{rect_id}" zOrder="0" numberingType="PICTURE" '
      f'textWrap="IN_FRONT_OF_TEXT" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" '
      f'href="" groupLevel="0" instid="{inst_id}" ratio="0">'
      f'<hp:offset x="0" y="0"/><hp:orgSz width="{W}" height="{H}"/>'
      f'<hp:curSz width="0" height="{H}"/><hp:flip horizontal="0" vertical="0"/>'
      f'<hp:rotationInfo angle="0" centerX="{W//2}" centerY="{H//2}" rotateimage="1"/>'
      f'<hp:renderingInfo><hc:transMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/>'
      f'<hc:scaMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/>'
      f'<hc:rotMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/></hp:renderingInfo>'
      f'<hp:lineShape color="{border_color}" width="{border_w}" style="SOLID" endCap="FLAT" '
      f'headStyle="NORMAL" tailStyle="NORMAL" headfill="1" tailfill="1" '
      f'headSz="MEDIUM_MEDIUM" tailSz="MEDIUM_MEDIUM" outlineStyle="NORMAL" alpha="0"/>'
      f'<hc:fillBrush><hc:winBrush faceColor="{fill}" hatchColor="#000000" '
      f'alpha="{fill_alpha}"/></hc:fillBrush>'
      f'<hp:shadow type="NONE" color="#B2B2B2" offsetX="0" offsetY="0" alpha="0"/>'
      f'<hp:drawText lastWidth="{W}" name="" editable="0">'
      f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="{vert_align}" '
      f'linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" '
      f'hasTextRef="0" hasNumRef="0">{ps}</hp:subList>'
      f'<hp:textMargin left="283" right="283" top="283" bottom="283"/></hp:drawText>'
      f'<hc:pt0 x="0" y="0"/><hc:pt1 x="{W}" y="0"/>'
      f'<hc:pt2 x="{W}" y="{H}"/><hc:pt3 x="0" y="{H}"/>'
      f'<hp:sz width="{W}" widthRelTo="ABSOLUTE" height="{H}" heightRelTo="ABSOLUTE" protect="0"/>'
      f'<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="0" allowOverlap="1" '
      f'holdAnchorAndSO="0" vertRelTo="PAPER" horzRelTo="PAPER" vertAlign="TOP" '
      f'horzAlign="LEFT" vertOffset="{Y}" horzOffset="{X}"/>'
      f'<hp:outMargin left="0" right="0" top="0" bottom="0"/>'
      f'<hp:shapeComment>사각형입니다.</hp:shapeComment></hp:rect>')

# 예: A4 본문폭 163mm 편지 작성칸을 위에서 60mm, 왼쪽 26mm에 띄우기
box = make_rect_box(
    [" Dear                 ,"] + [""] * 13 + [" Best ,"],
    x_mm=26, y_mm=60, w_mm=163, h_mm=166, char_id=16, para_id=12)
```

**주의**:
- `rect_id`·`inst_id`는 문서 내 **고유**해야 한다(다른 도형과 충돌하면 무한 로딩).
- `char_id`·`para_id`는 **대상 문서 header.xml에 존재하는 ID**를 써야 한다. 빈 작성 줄의 높이 = 그 char 글자 크기 × para 줄간격이므로, **손글씨 공간을 키우려면 줄간격 큰 paraPr**(위 215%)를 가리키게 한다.
- `fill_alpha="0"`은 **불투명**(흰 배경으로 뒤를 가림), `"255"`는 투명. 본문 위에 겹칠 땐 0으로 가린다.
- lineseg를 생략했으므로 저장 후 한글이 자동 재계산한다. raw로 직접 넣었다면 rect를 담은 anchor 문단의 lineseg도 함께 제거(`reference/structural.md`).

### 점검

- 변환 직후 `hwpx-page-guard`로 드리프트뿐 아니라 **의도한 페이지 수**(보통 1~2장)에 맞는지 확인
- 표가 시작되는 문단 직전이 페이지 끝 부근이면 그 표 머리 문단에 `pageBreak="1"` 부여
- rect 박스 삽입 후 `hwpx-validate`(XSD)는 통과해도 **한글에서 실제로 열어** 테두리·위치·작성 공간을 눈으로 확인
- 자동 생성물을 그대로 배포하지 말고, 인쇄·작성 목적이면 위 축들을 반드시 손볼 것

## 주의사항

1. **hwpx_convert.py blockquote 누락**: `>` blockquote 내용이 변환 시 완전히 누락됨. 반드시 전처리로 마커 치환 필요
2. **따옴표 안 텍스트**: `hwpx_convert.py`가 자동 보호한다. `--no-quote-fix`로 끄면 누락된다 (위 "따옴표 보호 (자동)")
3. **빈 표 셀**: 변환 직후 `--fix-empty-cells` 필수 (위 "필수 후처리: 빈 셀 수정")
4. **한국어 검색 인코딩**: Windows 터미널(cp949)에서 `python -c` 한국어 → HWPX UTF-8 불일치. `.py` 파일 또는 유니코드 이스케이프 사용
5. **`re.sub` 역참조 함정**: 비-raw 문자열에서 `'\uXXXX\\1\uYYYY'` 형태의 replacement를 사용하면 `\1`이 그룹 역참조가 아닌 SOH 제어문자(U+0001)로 해석됨. 반드시 `lambda m: ... + m.group(1) + ...` 사용
6. **변환 결과 검증**: `hwpx_edit.py --to-md`의 recall, 또는 `<hp:t>` 텍스트 join (위 "HWPX 변환 결과 텍스트 검증 시 주의사항")
7. **변환 스크립트 보존**: MD→HWPX 변환 시 생성한 Python 스크립트는 삭제하지 않고 프로젝트 폴더에 보관한다 (향후 재변환·수정 용도). 사용자가 명시적으로 삭제를 요청한 경우에만 삭제
8. **`pypandoc.convert_file()` 입력 경로 대괄호 함정**: pypandoc은 내부에서 `glob.glob(str(source))`를 `glob.escape` 없이 호출하므로, 파일명/경로의 `[`, `]`, `*`, `?`가 glob 문자 클래스로 오인되어 매칭 실패 → `WindowsPath` fallback → `TypeError: 'WindowsPath' object is not iterable`. 한글과 무관한 라이브러리 자체 버그. 대표 재현 파일명 패턴: `[붙임]`, `[공고]`, `[수정]`, `2. [안건]` 등.
   **해결**: MD→HWPX 변환 시 입력 MD를 항상 `tempfile.TemporaryDirectory()` 안에 ASCII-safe 이름(`input.md`)으로 쓴 뒤 `hwpx_convert.py`에 넘긴다. 출력 경로는 대괄호가 있어도 안전 (`--output=`은 glob 대상이 아님). → 사례

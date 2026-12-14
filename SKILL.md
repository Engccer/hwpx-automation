---
name: hwpx-automation
description: "HWP/HWPX 문서 읽기, 변환, 편집을 위한 통합 워크플로우. HWP 또는 HWPX 파일을 다룰 때 사용. HWP 파일은 모두 HWPX로 변환 후 처리한다. 트리거: (1) HWP/HWPX 파일 읽기/파싱 요청 (2) HWP→HWPX 변환 요청 (3) HWPX 문서 편집(텍스트 치환, 표 셀 채우기, 양식 작성) (4) 한글 문서 템플릿 기반 자동화 작업 (5) HWPX 구조적 편집(행/표/단락 추가) (6) HWPX에 이미지 삽입 (7) HWPX→PDF 변환 (8) 한컴 COM 자동화 (9) HWPX 서명란에 서명·도장 이미지 삽입(signature/seal/도장 삽입, 동의서·계약서·서약서 서명)"
metadata:
    version: "1.8.1"
---

# HWP/HWPX 작업 자동화 스킬

**정본 형식은 HWPX다.** `.hwp`는 어느 명령에서든 입구에서 HWPX로 변환해 작업하고 결과물도 HWPX로 저장한다. 상대가 `.hwp`를 요구할 때만 마지막 단계에서 `--to-hwp`로 배포용 사본을 만든다.

## 도구 위치

이 SKILL.md와 같은 디렉토리에 모든 도구가 포함되어 있다:
- **hwpx_edit.py**: 이 디렉토리의 `hwpx_edit.py` (편집 명령 + `--to-md` CLI 래퍼)
- **hwpx-tomd**: `--to-md` 변환 엔진을 단일 소스로 보유한 독립 패키지. `pip install hwpx-tomd` (PyPI·GitHub `Engccer/hwpx-tomd` 공개. 엔진 자체를 수정할 때만 로컬 editable: `pip install -e path/to/hwpx-tomd`). 라이브러리로도 직접 사용 가능(`from hwpx_tomd import to_markdown, convert`). 변환 로직은 이 패키지에만 있고 `hwpx_edit.py`는 호출만 한다(코드 분기 방지).
- **hwpx_convert.py**: 이 디렉토리의 `convert/hwpx_convert.py` (MD/DOCX/HTML/RST/TEX/TXT → HWPX 변환, `pip install pypandoc-hwpx` 필요)
- **hwpx_com.py**: 이 디렉토리의 `hwpx_com.py` (한컴 COM 네이티브 파이프라인, pyhwpx 기반, Windows + 한컴오피스 전용, `pip install pyhwpx` 필요). MD→HWPX 생성·HWP→HWPX 변환·이미지 삽입·본문 추출·한컴 재저장 정규화(--normalize)·여러 문서 합치기(--append)·종이 인쇄(--print)·PDF 변환 (아래 "한컴 COM 자동화" 참조)
- **PDF 변경 추적 경고 자동 처리**: 한컴 COM PDF(`hwpx_edit.py --to-pdf --pdf-backend com`·`hwpx_com.py --to-pdf`)는 `pdf_export.py`를 공유한다. PDF 저장 구간에서만 변경 추적 형식 경고에 저장으로 응답하고 원래 메시지 모드를 복원한다. 원본 이력은 수정하지 않는다. 상세와 적용 범위는 `reference/warnings-com.md` 15번 참조.
- **rhwp_pdf.py**: `hwpx_edit.py --to-pdf`의 기본 PDF 백엔드(모든 OS. Windows 한컴은 `--pdf-backend com`). 오픈소스 조판 엔진 rhwp CLI를 호출하고, 글꼴에 없어 빈 네모로 찍힌 문자를 PDF에서 찾아 보고한다(아래 "PDF 변환 (rhwp)" 참조)
- **hwpx_sign.py**: 이 디렉토리의 `hwpx_sign.py` (서명란(기준 텍스트 "(서명)" 등)에 서명/도장 이미지를 삽입하는 전용 도구. 기본 rhwp(모든 OS), `--backend com`은 Windows + 한컴오피스 폴백. 아래 "서명/도장 이미지 삽입" 참조)
- **rhwp**: 별도 설치 CLI(v0.8.7 이상). HWP→HWPX 변환·PDF·서명·누름틀·격자 좌표 셀·배포용 HWP 내보내기의 기본 엔진이다. 설치·호출 계약·손실 게이트·폴백 조건은 `reference/rhwp.md`. k-skill `rhwp-edit`·`rhwp-advanced`·`hwp`는 같은 엔진의 WASM·안내형 래퍼이고 HWP5 출력만 내므로, HWPX 결과물이 필요한 작업은 이 스킬로 한다
- **hwp2hwpx**: 이 디렉토리의 `convert/hwp2hwpx.bat`(Windows) 또는 `convert/hwp2hwpx.sh`(macOS/Linux)
- **python-hwpx CLI**: `pip install python-hwpx`에 포함: `hwpx-validate`, `hwpx-page-guard` 등. 머신마다 설치본 버전이 다르다(3.x·6.x). `hwpx_edit.py`는 양쪽을 지원하고, API를 직접 부를 때만 이름 차이를 확인한다(`reference/api.md`)

실행 시 이 스킬 디렉토리의 절대경로를 사용한다. 예: `python <스킬디렉토리>/hwpx_edit.py`

## Step 0: 환경 점검 (첫 실행 또는 의존성 의심 시)

```bash
python <스킬디렉토리>/hwpx_edit.py --check-env
```

기능 계층(tier)별로 무엇이 바로 되는지 한 번에 출력한다(읽기 전용, 아무것도 설치하지 않음). 이 스킬은 API 키를 쓰지 않으므로(전부 로컬 도구) 점검 대상은 pip 패키지와 시스템 런타임이다:

| Tier | 용도 | 필요한 것 |
|---|---|---|
| 1 (필수) | 읽기·편집: `--to-md`·텍스트 치환·`--set-cell`·행 삭제 | `python-hwpx`·`lxml`·`hwpx-tomd`. `pip install -r requirements.txt` 한 줄 |
| 2 (기본 엔진) | HWP→HWPX 변환·PDF·이미지(서명)·누름틀·격자 좌표 셀·`--to-hwp` | `rhwp` CLI v0.8.7 이상(모든 OS). PATH에 두거나 `HWPX_RHWP_BIN`으로 경로를 준다. 버전도 표시한다 |
| 3 | MD/DOCX/HTML→HWPX | `pypandoc-hwpx`(+ Pandoc. 번들 제공될 수 있어 경고만 떠도 동작할 수 있다) |
| 4 (폴백, JDK는 있으면 대조에 자동 사용) | `--engine jar`, HWP 변환 교차 대조·`--to-hwp` 왕복 대조(JDK), `--pdf-backend com`·`--backend com`·`hwpx_com.py`(COM) | JDK 21 + 번들 JAR, Windows + 한컴오피스 COM(`pywin32`, 선택적 `pyhwpx`) |

java는 `JAVA_HOME` → (Windows는 Adoptium 표준 설치 →) PATH 순으로 래퍼와 같게 찾는다. JDK가 없으면 HWP 변환은 되지만 교차 대조를 못 해 `unverified`다. COM 상세 진단(보안모듈 DLL·레지스트리·한컴 기동)은 `--diagnose-com`으로 위임한다.

처음 클론한 환경이거나 특정 워크플로우가 의존성·런타임 누락으로 실패하면 먼저 실행해 무엇을 설치할지 확인한다. 환경이 준비된 뒤에는 매 작업마다 실행할 필요가 없다.

## 의사결정 트리

```
HWP/HWPX 작업 요청
├── HWP 입력 → rhwp로 HWPX 변환 (hwpx_edit.py --from-hwp. 다른 명령에 .hwp를 바로 줘도
│   입구에서 같은 변환을 거친다) → 이후 HWPX 분기로. 결과물도 HWPX
│   ※ 실패하면 stderr의 JAR 폴백(--engine jar). HWP 직접 파싱 도구(예: kordoc)는 쓰지 않는다
│     (아래 "HWP → HWPX 변환")
├── 읽기 (HWPX)
│   ├── 암호화 감지(META-INF/manifest.xml에 encryption-data 존재)
│   │   → 한컴 COM으로 먼저 암호 제거 (reference/encrypted-hwpx.md 참조)
│   ├── 표 셀 안에 긴 지문이 있는 문서(고사지·보고서)
│   │   → hwpx_edit.py --to-md --cell-br (셀 내부 문단을 <br>로 구분)
│   └── 그 외 → hwpx_edit.py --to-md (hwpx-tomd, XML 직접 파싱)
├── 편집 (HWPX)
│   ├── 미세 편집 (lxml 1순위, 원본 바이트 보존)
│   │   ├── 단순 텍스트 치환 → hwpx_edit.py --find/--replace
│   │   ├── 표 셀 채우기 → hwpx_edit.py --set-cell (물리 셀 인덱스) 또는 python-hwpx Table API
│   │   ├── 섹션/서식 삭제 → hwpx_edit.py --delete-after
│   │   ├── 빈 행 삭제 → hwpx_edit.py --delete-empty-rows
│   │   ├── 셀 텍스트 정리 → hwpx_edit.py --trim-cell
│   │   ├── 행 삭제 → hwpx_edit.py --delete-rows
│   │   ├── 텍스트 요소 제거 → hwpx_edit.py --remove-text
│   │   ├── 검은 배경 수정 → hwpx_edit.py --sanitize (save_hwpx 시 자동 적용)
│   │   ├── 긴 제목이 한 줄로 겹쳐 뭉개짐(양식의 "한 줄로 입력" 문단) → hwpx_edit.py --fix-squeeze
│   │   └── 빈 셀 hp:p 보정 → hwpx_edit.py --fix-empty-cells (save_hwpx 시 자동; Pandoc/hwpx_convert.py 변환물에 반드시 실행)
│   ├── 누름틀 채우기 → --fields로 이름 확인 → --fill-fields (rhwp, 손실 게이트)
│   ├── 병합을 반영한 격자 좌표로 셀 채우기(사용자가 원할 때만) → --tables로 좌표 확인 → --grid-set-cell (rhwp, 손실 게이트)
│   │   ※ 중첩 표·python-hwpx로 만든 문서·원본 보존이 우선인 공문은 --set-cell
│   ├── 서명란에 서명/도장 이미지 삽입 → hwpx_sign.py (rhwp, 모든 OS. 아래 "서명/도장 이미지 삽입")
│   ├── 여러 HWP/HWPX를 한 파일로 합치기(회신 양식 수합 등) → hwpx_com.py 첫문서 --append 나머지...
│   │   (Windows + 한컴오피스. 쪽 나눔을 따로 넣지 않는다. 합본 쪽수·표·그림 수를 원본 합과 대조해
│   │    어긋나면 .rejected.hwpx로 남기고 exit 1. 맥·리눅스 대안은 없다)
│   ├── 표/문단/머리글 추가·수정 → python-hwpx API (lineseg 자동 처리)
│   ├── 구조적 편집 (행 추가/복제) → Python + regex (아래 구조적 편집 규칙 필수)
│   └── 복잡한 편집 → python-hwpx + lxml 직접 사용 (reference/api.md + reference/structural.md 참조)
│   ※ 편집 후 검증: hwpx-validate + hwpx-page-guard
│     (PrvText 누락 실패는 JAR 래퍼를 직접 부른 변환물에만 해당한다. 아래 "JAR 폴백")
├── PDF 만들기 → hwpx_edit.py --to-pdf
│   (rhwp, 모든 OS. 한컴과 같은 조판은 Windows --pdf-backend com. 아래 "PDF 변환 (rhwp)")
│   ※ Pandoc(hwpx_convert.py) 변환물의 PDF는 rhwp가 기본이다. 한글 조판(쪽수)이 필요하면
│     hwpx_com.py --get-text로 본문 전체가 읽히는지 먼저 보고, 읽힐 때만 hwpx_com.py --to-pdf -o로
│     별도 파일에 낸다(reference/warnings-com.md 4번). 0자면 hwpx_com.py --from-md로 COM에서 생성한다
├── 상대가 .hwp 파일을 요구 → 마지막 단계에서 hwpx_edit.py --to-hwp (배포용 사본, 정본은 HWPX)
├── 종이로 인쇄(여러 부·양면) → hwpx_com.py --print (Windows + 한컴오피스. 아래 "종이 인쇄")
└── 새로 생성 (마크다운 등에서)
    ├── 간단한 문서 (스타일 최소, 빠른 변환)
    │   → hwpx_convert.py + 스타일 후처리 (아래 "MD → HWPX 변환 (Pandoc)" 참조)
    ├── 보고서급 문서 (표 스타일/인용문/커스텀 스타일 필요)
    │   → python-hwpx build-from-scratch (아래 "MD → HWPX 생성 (Build-from-scratch)" 참조)
    ├── 한컴 충실도 최우선 + 이후 COM 후속 작업(이미지 삽입·정규화·PDF) 예정
    │   → hwpx_com.py --from-md (COM 네이티브 생성, Windows + 한컴오피스 필요)
    │   ⚠ 한컴 13.0.0.3903 PC에서는 HAction.Run이 전부 무시돼 본문이 한 덩어리가 된다
    │     (reference/warnings-com.md 16번). 쓰기 전에 PDF 페이지 이미지로 확인한다
    │   ※ COM은 Pandoc 생성물의 본문을 0자로 읽을 수 있다. Pandoc 생성물은 COM으로 처리하지
    │     않는다(--normalize·--insert-image·--pdf-backend com·hwpx_sign.py --backend com 모두. --get-text
    │     점검과, 본문 전체가 읽힐 때의 hwpx_com.py --to-pdf -o만 예외, reference/warnings-com.md 4번). COM 생성물은 XML 파이프라인에서
    │     읽고 편집해도 안전하다
    └── 제출 서식(용지·여백·글꼴·줄 간격)이 지정된 원고
        → python-docx로 서식째 DOCX 조립 → COM으로 열어 HWPX 저장
          (여백 대응 규칙: reference/warnings-com.md 16번)
```

## 도구별 용도 선택

| 작업 | 도구 | 엔진 | lineseg 처리 |
|------|------|------|-------------|
| HWP → HWPX 변환 | `hwpx_edit.py --from-hwp` | rhwp + JAR 교차 대조 (폴백 `--engine jar`) | N/A |
| MD/HTML → HWPX 기본 변환 | `hwpx_convert.py` (`pip install pypandoc-hwpx`) | Pandoc | N/A |
| 변환 후 스타일 후처리 | raw XML (header.xml + section0.xml) | lxml | **수동 제거 필수** |
| 빠른 셀 채우기, 텍스트 치환, 행 삭제 | `hwpx_edit.py` CLI | lxml | 자동 |
| 누름틀 채우기, 격자 좌표 셀 입력 | `hwpx_edit.py --fill-fields`·`--grid-set-cell` | rhwp + 손실 게이트 | 자동 (rhwp가 다시 씀) |
| 표 생성, 셀 병합/분할, 머리글/바닥글 | python-hwpx API | python-hwpx | 자동 |
| 표에 행 추가/복제, 표 복제 | raw lxml + regex | lxml | **수동 제거 필수** |
| MD → HWPX 직접 빌드 (보고서급) | python-hwpx API + raw XML | python-hwpx | **수동 제거 필수** |
| 서명란에 서명/도장 이미지 삽입 | `hwpx_sign.py` | rhwp + 손실 게이트 (폴백 `--backend com`) | 자동 |
| HWPX/HWP → PDF | `hwpx_edit.py --to-pdf` | rhwp (폴백 Windows `--pdf-backend com`) | N/A |
| 배포용 HWP 사본 | `hwpx_edit.py --to-hwp` | rhwp + JAR 왕복 대조 | N/A |
| 여러 문서를 한 파일로 합치기 | `hwpx_com.py --append` | 한컴 COM + 쪽수·개체 대조 | N/A |
| 종이 인쇄(여러 부·양면) | `hwpx_com.py --print` | 한컴 COM + 대기열 쪽수 대조 | N/A |
| 무결성 검증, 쪽수 드리프트 감지 | python-hwpx CLI | python-hwpx | N/A |

**완료 보고**:
- `hwpx_edit.py`의 변환·편집·PDF 명령과 `hwpx_sign.py`는 출력 끝줄에 `engine=<rhwp|jar|com|lxml>`을 찍는다. `--to-md`는 `engine=hwpx-tomd`다. rhwp 산출물(변환·rhwp 편집·`--to-hwp`·서명)은 `status=<passed|unverified>`까지 찍고, 사용자가 고른 폴백(`--engine jar`·`--pdf-backend com`·`--backend com`)은 `reason=사용자 지정`을 붙인다. 이 줄들을 완료 보고에 그대로 옮긴다. `.hwp`를 바로 준 명령은 앞쪽 변환 줄(`engine=rhwp status=...`)도 함께 옮긴다. `unverified`는 "검증됨"이라고 보고하지 않는다.
- 폴백으로 전환했으면 완료 보고에 엔진과 사유를 쓴다.
- 산출물 보고에 "허용된 손실(rhwp 재직렬화)" 줄이 찍히면 완료 보고에 그 줄을 그대로 옮겨 적는다(실패가 아니다. 뜻은 `reference/rhwp.md` "독립 손실 게이트").

`--delete-rows`·`--delete-empty-rows`는 행을 지운 뒤 표의 `rowCnt`와 `rowAddr`를 다시 맞춘다(아래 "구조적 편집"의 필수 규칙 2·3). 지울 행이 세로 병합에 걸려 있으면 지우지 않고 멈추므로, 먼저 `--split-cell`로 병합을 푼다.

## 출력·정리 규칙 (결과물 vs 부산물)

**원칙**: 도구는 "원본을 덮어쓰지 않는다"만 책임진다. 무엇이 최종 결과물이고 무엇이 부산물인지는 도구가 알 수 없으므로(같은 `--to-md`도 워크플로우에 따라 결과물이거나 부산물이다), **호출하는 워크플로우가 판단**한다.

- **도구 기본 출력**: `hwpx_edit.py`와 hwp2hwpx 래퍼(`.bat`·`.sh`)는 `-o`(래퍼는 두 번째 인자) 미지정 시 입력 폴더의 `_work-hwpx-automation/`에 저장한다(원본 비파괴). 입력이 이미 `_work-hwpx-automation/` 안에 있으면 같은 폴더의 같은 이름, 즉 그 파일 자리에 쓴다. rhwp 편집(`--grid-set-cell`·`--fill-fields`)은 그 자리 대신 `<이름>_편집.hwpx`에 쓴다. rhwp가 쓰는 기본 출력(`.hwp` 입구 변환물, rhwp 편집, `--to-hwp`, 서명본)은 그 자리에 파일이 이미 있으면 덮지 않고 exit 1로 멈춘다. 단 다른 명령의 `.hwp` 입구 변환은 변환물이 그 원본에서 만든 그대로면(`<변환물>.source.json`의 원본·변환물 해시가 같으면) 다시 변환하지 않고 그 파일을 쓴다("변환물 재사용", 처음 변환의 `engine=… status=…` 줄을 다시 찍는다). `-o`로 준 경로는 덮는다.
- **입력 옆에 쓰는 도구**: `hwpx_com.py`는 `<입력>.pdf`·`<입력>_img.hwpx`·`<입력>_norm.hwpx`, `hwpx_com.py --from-hwp`는 `<입력>.hwpx`, `hwpx_sign.py`는 `<입력>_서명.hwpx`를 입력 파일 옆에 만든다. 부산물로 둘 것이면 `-o`로 `_work-hwpx-automation/`을 지정한다. 예외로 `hwpx_com.py --append`는 `_work-hwpx-automation/<첫 문서>_합본.hwpx`에 쓰고, 그 자리에 파일이 있으면 덮지 않고 멈춘다.
- **여러 편집을 이어 할 때**: 편집 명령은 매번 입력 파일을 새로 읽는다. 원본에 `--set-cell` 등을 여러 번 부르면 마지막 호출만 남으므로, 두 번째 호출부터는 앞 호출의 결과(`_work-hwpx-automation/<이름>.hwpx`)를 입력으로 준다. 셀이 많으면 스크립트 한 번으로 처리한다.
- **작업 마무리**: 작업 종료 시 **최종 결과물은 작업 폴더로** 옮기고(또는 처음부터 `-o`로 작업 폴더를 지정), 그 전까지의 **중간 부산물은 `_work-hwpx-automation/`에 잔류**시킨다. 작업 폴더에는 원본과 최종 결과물만 남아 깔끔하게 유지된다. 최종본 이름이 원본과 같으면 옮길 때 원본을 덮으므로 새 이름을 준다.
- **비교 기준 남기기**: `_work-hwpx-automation/` 안 파일을 입력으로 주면 그 자리를 덮으므로, 편집 전 파일을 `hwpx-page-guard --reference`의 기준으로 쓰려면 첫 편집에 `-o`로 새 이름을 준다.

### 시나리오별 결과물/부산물

| 시작점 | 작업 | 최종 결과물(작업 폴더) | 부산물(`_work-hwpx-automation/`) |
|--------|------|----------------------|----------------------------------|
| HWP | 읽기 →md | `<이름>.md` | `<이름>.hwpx`(변환 중간물) |
| HWP | 편집 →HWPX | `<이름>.hwpx`(편집본) | 변환·단계별 중간 HWPX |
| HWP | 편집 →HWP로 돌려주기 | `--to-hwp` 배포용 `<이름>.hwp`(정본 HWPX도 함께 둔다) | 변환·단계별 중간 HWPX |
| HWPX | 읽기 →md | `<이름>.md` | (없음) |
| HWPX | 편집 | 편집본 HWPX | 단계별 중간본 |
| HWPX/HWP | →PDF | `<이름>.pdf` | (PDF가 최종이면 없음) |
| HWPX/HWP 여러 개 | 한 파일로 합치기 | `<이름>.hwpx`(합본, `-o`로 지정) | (`-o` 없으면 `<첫 문서>_합본.hwpx`) |
| MD | →HWPX | `<이름>.hwpx` | 빈셀보정 전 중간본 |
| 없음 | build-from-scratch | `<이름>.hwpx` | 템플릿 중간물 |

> 도구를 SKILL 워크플로우 없이 순수 CLI로 단독 사용하면 결과물이 `_work-hwpx-automation/`에 생긴다. 이때는 `-o`로 작업 폴더를 직접 지정하면 된다.

## hwpx_edit.py 사용법

```bash
# HWPX → Markdown 변환 (hwpx-tomd 엔진, 외부 API 불필요, 오프라인 사용 가능)
#  - reading-order 재귀 순회: 글상자(drawText)·그리기 개체 내부 본문까지 수집
#  - <hp:t> 내부 tail 보존: <tab>/<lineBreak>로 구분된 선택지 ②③⑤ 등 누락 없음
#  - 자가검증 3종(엔진이 수행): 단어 recall + 글자 멀티셋 recall(char_recall) +
#    객관식 마커 보존 가드(①②③ 등이 줄면 임계값 무관 경고). 깨끗하면 recall을
#    stdout에 "단어 X% · 글자 Y%"로, 누락 의심 시 경고를 stderr에 출력
#  - 본문 이미지가 있으면 이미지 내 텍스트 누락 가능성을 stderr 경고로 고지
python hwpx_edit.py <파일.hwpx> --to-md [-o output.md]

# 표 셀 안에 긴 지문(일기·본문)이 있는 문서는 --cell-br 권장
#  - 기본(--to-md만): 셀 내 문단을 공백으로 합침
#  - --cell-br:      셀 내 <hp:p> 문단을 <br>로 구분 (고사지·보고서 권장)
python hwpx_edit.py <파일.hwpx> --to-md --cell-br [-o output.md]

# 병합으로 덮인 칸을 시작 칸 값으로 채우기 (행 단위 파싱·LLM 입력용)
#  - 기본은 GFM 정렬 보존(병합 칸은 빈 칸). --merge-fill은 시작 칸 값 복제
python hwpx_edit.py <파일.hwpx> --to-md --merge-fill [-o output.md]

# 밑줄 보존 (빈칸 채우기 시험지·양식: 밑줄 친 글은 <u>글</u>, 밑줄 빈칸은 \_)
#  - 기본은 밑줄 정보를 버린다. hwpx-tomd 0.5.0 이상
python hwpx_edit.py <파일.hwpx> --to-md --underline [-o output.md]

# 암호화된 HWPX (AES-256-CBC)는 hwpx_edit.py가 자동 감지하고 오류 메시지로
# 해제 절차 안내한다. 해제는 한컴 COM으로 FilePasswordChange 액션 사용.
# 상세: reference/encrypted-hwpx.md

# 표 구조 확인 (표 개수, 행/열 수, 셀 내용 미리보기)
python hwpx_edit.py <파일.hwpx> --info

# 텍스트 치환 (본문 + 표 셀 모두 처리. run 하나 안의 글만 찾는다)
python hwpx_edit.py <파일.hwpx> --find "이전" --replace "이후"
# 0건이면 경고·위치 진단 후 출력 없이 exit 1(--allow-zero면 저장). 진단이 "run k~m에 걸쳐 있음"이면
# --cross-run을 붙인다(글자 모양이 다른 run에 걸친 말도 바꾼다. 서식은 첫 run을 따른다. reference/warnings-editing.md 1번)

# 표 셀에 텍스트 입력 (표번호,행번호,셀번호, 0부터 시작)
python hwpx_edit.py <파일.hwpx> --set-cell 0,1,0 "텍스트"
# 두 번째 셀부터는 앞 결과를 입력으로 (위 "여러 편집을 이어 할 때")
python hwpx_edit.py <폴더>/_work-hwpx-automation/<파일.hwpx> --set-cell 0,1,1 "텍스트"

# 병합 셀 분할
python hwpx_edit.py <파일.hwpx> --split-cell 0,1,0

# 특정 텍스트 이후 모든 요소 삭제 (서식 분리 등)
python hwpx_edit.py <파일.hwpx> --delete-after "<서식 2>"

# 테이블 끝의 빈 행 삭제
python hwpx_edit.py <파일.hwpx> --delete-empty-rows 1

# 셀 텍스트의 첫 줄만 유지 (줄바꿈 이후 삭제)
python hwpx_edit.py <파일.hwpx> --trim-cell 1,1,1

# 특정 행 삭제 (쉼표로 행 인덱스 구분)
python hwpx_edit.py <파일.hwpx> --delete-rows 1 11,12

# 특정 텍스트를 포함하는 <hp:t> 요소 완전히 제거
python hwpx_edit.py <파일.hwpx> --remove-text "2027. 2. 28."

# HWP→HWPX 변환 후 검은 배경 문제 수정
python hwpx_edit.py <파일.hwpx> --sanitize

# 빈 표 셀에 기본 hp:p 삽입 (Pandoc/hwpx_convert.py 변환물은 한글이 15초 로딩 후
# 닫힌다. hwpx-validate로는 탐지 불가. hwpx_edit.py의 저장 경로에서는 자동 적용되지만,
# 외부 도구로 만든 HWPX는 이 명령을 단독 실행해야 함. 원인: reference/conversion.md
# "필수 후처리: 빈 셀 수정")
python hwpx_edit.py <파일.hwpx> --fix-empty-cells

# "한 줄로 입력" 과압축 감지·보정 (양식 채우기 후 긴 제목이 한 줄로 겹쳐 뭉개질 때.
# 사람이 만든 양식의 제목 문단에 문단 모양 "한 줄로 입력"(paraPr breakSetting
# lineWrap="SQUEEZE")이 걸려 있으면 긴 텍스트를 채웠을 때 한글이 줄바꿈 대신
# 장평을 무제한 압축해 글자가 겹친다. hwpx-validate·--to-md로는 탐지 불가,
# 렌더링(PDF)에서만 드러남. --fix-squeeze는 lineWrap="BREAK" 복제 paraPr을 새 id로
# 추가해 과압축 문단만 재지정한다(같은 paraPr을 쓰는 짧은 라벨 디자인은 보존).
# --find/--replace·--set-cell도 채운 텍스트가 과압축되면 stderr로 자동 경고한다)
python hwpx_edit.py <파일.hwpx> --list-squeeze                # 감지만 (변경 없음)
python hwpx_edit.py <파일.hwpx> --fix-squeeze [-o output.hwpx]  # 자연 줄바꿈 전환

# 누락된 Preview/PrvText.txt 생성·주입 (hwp2hwpx 변환물의 hwpx-validate 실패 보정.
# hwpxlib 변환물은 container.xml이 Preview/PrvText.txt를 rootfile로 선언하면서도
# ZIP에 Preview/ 항목을 안 만들어 hwpx-validate가 'Root content ... missing'으로
# 실패한다. 한글은 정상 열림·--to-md recall 100%라 읽기·편집엔 무해하므로, 변환물을
# 정본·배포·검증 대상으로 쓸 때만 실행. section XML은 재직렬화하지 않고 원본 바이트를
# 보존하며 PrvText만 추가한다. -o 미지정 시 _work-hwpx-automation/에 출력)
python hwpx_edit.py <파일.hwpx> --add-preview [-o output.hwpx]

# HWP → HWPX 변환 (rhwp 기본, JAR 교차 대조. 상세: 아래 "HWP → HWPX 변환")
python hwpx_edit.py <파일.hwp> --from-hwp [--engine jar] [-o output.hwpx]

# rhwp 격자 좌표·누름틀 (산출물은 독립 손실 게이트 통과 뒤에만 놓인다. 마지막 줄 engine=rhwp status=...)
#  - 격자 좌표(병합 반영)는 기존 --set-cell의 물리 셀 인덱스와 다르다. --tables로 먼저 본다
#  - 원본 보존이 중요한 공문은 기존 --set-cell(lxml)이 1순위. 중첩 표는 rhwp가 거부하므로 --set-cell
python hwpx_edit.py <파일.hwpx> --tables
python hwpx_edit.py <파일.hwpx> --grid-set-cell 0,4,3 "홍길동"
python hwpx_edit.py <파일.hwpx> --fields
python hwpx_edit.py <파일.hwpx> --fill-fields '{"성명":"홍길동"}'   # 또는 @data.json. 없는·모호한 이름이 있으면 쓰지 않고 exit 1. 같은 이름은 "성명[1]"(0부터)

# 상대가 .hwp를 요구할 때만: 배포용 HWP 사본 (JAR 왕복 대조, JDK 없으면 unverified)
# 정본은 HWPX이고 이후 편집은 HWPX에서 한다. 왕복 대조가 실패하면(그림·표·글자 감소)
# 결과를 쓰지 않고 Windows 한컴 다른 이름 저장을 안내한다
python hwpx_edit.py <파일.hwpx> --to-hwp [-o 배포본.hwp]

# 별도 파일로 저장
python hwpx_edit.py <파일.hwpx> --set-cell 0,1,0 "텍스트" -o output.hwpx
```

> **`--to-md` 보장과 한계** (엔진=hwpx-tomd 패키지): **텍스트 완전성은 보장**한다.
> 표 밖 본문 문단·글상자·각주·따옴표 안 글자까지 원본 `<hp:t>`의 글자와 객관식
> 마커를 빠짐없이 옮긴다. 표는 cellAddr/cellSpan 기반 그리드 배치로 세로·가로 병합
> 시에도 열 정렬을 유지한다. 변환 후 자가검증 3종(단어 recall + 글자 멀티셋 recall +
> 마커 보존 가드)이 조용한 누락을 막는다. → 사례
> **단 레이아웃은 근사**다: 글상자는 XML anchor 위치(문서 순서)에 삽입되어 시각적
> 배치와 다를 수 있고(예: 빈칸이 지시문보다 먼저), 중첩표(셀 안의 표)는 텍스트로
> 평탄화된다. **이미지 내 텍스트(제목·도표·캡션)는 추출 범위 밖**이며, 본문에
> 이미지가 있으면 stderr 경고로 고지한다(필요 시 OCR 파서 병용). 암호화(AES)
> 배포본은 파싱 불가하며 자동 감지해 안내한다. 시각적 배치 재현이 중요하거나
> 이미지 경고·recall 경고가 나면 OCR·레이아웃 인식 파서(Upstage 등 상용 문서
> 파서)로 교차검증할 것. 변환 결과가 틀리면 이 스킬이 아니라 엔진 `hwpx-tomd`를
> 고친다(아래 "개선 반영").

> **PDF 읽기**: 이 스킬의 범위가 아니다. 단순 PDF는 일반 텍스트 추출 도구로 읽고, 표·복합 레이아웃은 별도의 PDF/문서 파서(다중 파서 퓨전 도구 등)를 사용한다.

## python-hwpx CLI 도구

```bash
# XSD 스키마 검증: 편집 후 무결성 확인
hwpx-validate <파일.hwpx>

# ZIP/OPC 패키지 구조 검증 (mimetype, container.xml, manifest)
hwpx-validate-package <파일.hwpx>

# 레퍼런스 대비 페이지 드리프트 감지: 양식 편집 시 필수
hwpx-page-guard --reference <원본.hwpx> --output <결과.hwpx>

# 문서 구조 심층 분석 (폰트, 스타일 ID, 표 구조 등)
hwpx-analyze-template <파일.hwpx> [--extract-dir <경로>] [--json]

# HWPX 내용 추출 (텍스트/마크다운)
hwpx-text-extract <파일.hwpx> [--format markdown] [--output <파일>]

# HWPX 언팩/리팩
hwpx-unpack <파일.hwpx> <디렉토리> [--pretty-xml]
hwpx-pack <디렉토리> <출력.hwpx>
```

## HWP → HWPX 변환

정본 형식은 HWPX다. HWP는 먼저 HWPX로 변환한 뒤 그 HWPX로 읽고 편집하며, 결과물도 HWPX로 저장한다. HWP 바이너리 직접 파싱(예: kordoc)은 사용하지 않는다: 중첩 표·텍스트 박스가 있는 문서(출판사 워크시트·고사지)에서 바이너리 잔여 문자가 새고(수십~수백 자), 매칭 표·다열 표의 행이 통째 누락되며, 변경 추적이 원본·수정본 텍스트를 이어 붙인다. → 사례. **rhwp는 예외로 허용한다**: 실측 표본 3건에서 hwpx-tomd 본문 단어 집합이 JAR 변환물과 완전히 일치했고, 산출물에 `Preview/PrvText.txt`가 들어 있어 `hwpx-validate`를 통과했다.

```bash
python hwpx_edit.py <입력.hwp> --from-hwp [-o 출력.hwpx]      # 기본: rhwp + JAR 교차 대조
python hwpx_edit.py <입력.hwp> --from-hwp --engine jar         # JAR 폴백 (PrvText 보정 포함)
python hwpx_edit.py <입력.hwp> --to-md                         # 다른 명령에 .hwp를 주면 같은 변환을 먼저 거친다
```

- `.hwp`를 `--to-md`·`--info`·`--find/--replace`·`--set-cell` 등에 바로 주면 `_work-hwpx-automation/<이름>.hwpx`로 변환한 뒤 그 HWPX 위에서 동작한다. 편집 결과는 `-o`가 없으면 `<이름>_편집.hwpx`이고, 편집을 이어 할 때는 이 파일을 입력으로 준다(같은 `.hwp`를 다시 주면 앞서 만든 변환물을 다시 쓴다. 원본이 바뀌었거나 변환물을 고쳤으면 변환물을 옮기라며 멈춘다). `--to-pdf`만 원본을 그대로 렌더링한다. `-o`에 `.hwp`는 줄 수 없다.
- 변환물은 `hwpx-validate`와 **다른 엔진 변환물과의 교차 대조**(글자, 표·셀·그림·차트·OLE·수식 수, BinData·`Chart/` 파트 수·내용 해시)를 통과해야 결과 자리에 놓인다. JDK가 없어 JAR 대조를 못 하면 `status=unverified`다.
- rhwp가 실패하거나(자가 검증 exit 3 등) 교차 대조가 어긋나면 exit 1이다. 거부된 산출물은 `<이름>.rejected-<시각>.hwpx`로 남고, stderr에 출력된 JAR 폴백 명령을 따른다.

### JAR 폴백 (`--engine jar` 또는 래퍼 직접 호출)

`--engine jar`는 아래 래퍼를 부르고 `--add-preview` 보정까지 한 번에 한다. 래퍼를 직접 부를 때는 아래 규칙을 지킨다.

```bash
convert/hwp2hwpx.bat <입력.hwp> [출력.hwpx|폴더]   # Windows (PowerShell에서 호출)
bash convert/hwp2hwpx.sh <입력.hwp> [출력.hwpx|폴더]  # macOS/Linux
```

- 출력 파일 미지정 시 입력 폴더의 `_work-hwpx-automation/` 하위에 `.hwpx`로 생성(원본 비파괴). HWPX가 이후 단계의 입력일 뿐이면 부산물이므로 거기 두고, HWP→HWPX 변환 자체가 목적이면 작업 폴더로 옮긴다(위 "작업 마무리" 참조). 출력 경로를 직접 지정하려면 두 번째 인자로 명시한다. 두 번째 인자는 파일 경로(`출력.hwpx`)나 기존 폴더이고, 폴더면 그 안에 `<입력 이름>.hwpx`로 저장한다
- Java 기반(hwplib + hwpxlib). rhwp 변환물의 교차 대조 기준이기도 하다
- 요구사항: JDK 21. 두 래퍼 모두 `JAVA_HOME` → (Windows는 Adoptium 표준 설치 →) PATH 순으로 java를 자동 탐색
- **JDK 없는 Windows 폴백**: 한컴오피스가 있으면 `python hwpx_com.py <입력.hwp> --from-hwp [-o 출력.hwpx]`로 COM 변환(변환 후 본문 글자 수 재검증 내장). JDK 설치 전까지의 우회이며, 연속·배치 호출 전에는 잔류 `Hwp.exe`를 정리할 것(`reference/warnings-com.md` 9번)
- Windows(.bat): 입력 경로에 cp949 외 문자(en-dash, em-dash 등)가 있어도 내부에서 `%TEMP%`로 staging해 처리. macOS/Linux(.sh)는 JVM이 UTF-8 argv를 그대로 받으므로 staging 불필요
- ⚠ **Git Bash에서 호출 금지**: Windows에서 에이전트의 셸 도구가 Git Bash면(Claude Code의 Bash 도구가 그렇다) 이 셸에서는 래퍼 대신 아래 절차(ASCII 경로로 복사한 뒤 `java -cp`)를 쓴다. `cmd.exe /c`를 거치는 Git Bash에서 한글·공백 경로 인자를 넘기면 cp949 이중 셸 해석으로 깨져(`Exit code 2` + 깨진 바이트) Usage 분기로 빠진다. bat 내부 `%TEMP%` staging은 JVM argv 문제만 막을 뿐 그 앞단 cmd.exe 인자 전달 깨짐은 못 막는다. **PowerShell에서 직접 호출**하거나, 정 Bash가 필요하면 입력을 ASCII 경로 임시 폴더에 복사한 뒤 `java -cp "<convert>/*;<convert>/lib/*;<convert>" Hwp2HwpxCLI in.hwp out.hwpx`를 직접 실행한다(`<convert>`는 이 스킬의 `convert` 폴더. Java 클래스패스는 `폴더/*`만 JAR 와일드카드로 받는다) <!-- sanitize: allow 검증 환경 예시 -->
- ⚠ **변환물은 `hwpx-validate`가 `Preview/PrvText.txt` 누락으로 실패한다**(container.xml은 선언, ZIP엔 Preview/ 없음). 한글은 정상 열림·`--to-md` recall 100%라 읽기·편집엔 무해. 변환물을 **정본·배포·검증 대상**으로 쓸 때만 `python hwpx_edit.py <파일.hwpx> --add-preview`로 보정한다(section 무변형). `--find/--replace`는 이 누락으로 여는 것을 거부하며, 그때 출력하는 두 단계(`--add-preview` 후 보정본으로 재실행)를 따른다.

### 번들 JAR 출처·폴백 (hwp2hwpx가 예외로 죽을 때)

hwp2hwpx가 `EmptyStackException`·`IndexOutOfBoundsException` 등 예외로 죽거나 번들 JAR을 재빌드할 때 `reference/hwp-conversion.md`를 읽는다.

## 핵심 워크플로우: MD → HWPX 변환 (Pandoc 방식)

MD 등을 `hwpx_convert.py`로 변환할 때 `reference/conversion.md`의 같은 제목 절을 읽는다.

## 핵심 워크플로우: MD → HWPX 생성 (Build-from-scratch 방식)

보고서급 문서를 python-hwpx로 처음부터 만들 때 `reference/build-from-scratch.md`의 같은 제목 절을 읽는다.

## 핵심 워크플로우: 양식 채우기

1. **원본이 HWP이면 변환**: `hwpx_edit.py <입력.hwp> --from-hwp`(위 "HWP → HWPX 변환". 이후 단계의 `output.hwpx`는 이 변환물)
2. **내용 파악**: `hwpx_edit.py output.hwpx --to-md`
3. **표 구조 확인**: `--info`로 각 행에 실제로 들어 있는 셀을 확인한다. `--set-cell`은 이 순서를 쓴다. 병합을 반영한 행·열로 지정하려면 `--tables`로 좌표를 확인한 뒤 `--grid-set-cell`을 쓴다. [좌표와 단위](reference/rhwp.md#좌표단위)
4. **(선택) 심층 분석**: `hwpx-analyze-template output.hwpx --json` (스타일 ID 맵 필요 시)
5. **데이터 채우기**: `--set-cell`로 개별 셀(두 번째부터 앞 결과를 입력으로, 위 "여러 편집을 이어 할 때") 또는 Python 스크립트로 일괄 처리
6. **"한 줄로 입력" 과압축 확인**: 제목·긴 문장을 채웠다면 `--list-squeeze`로 확인, 걸리면 `--fix-squeeze`로 자연 줄바꿈 전환 (양식 제목 문단의 lineWrap="SQUEEZE"가 긴 텍스트를 한 줄로 욱여넣어 글자가 겹침. `--find/--replace`·`--set-cell`이 자동 경고하지만, Python 스크립트로 일괄 채운 경우엔 수동 확인 필요. 상세: reference/warnings-editing.md 13번)
7. **무결성 검증**: `hwpx-validate result.hwpx` (JAR 래퍼 변환물이면 PrvText 누락 실패는 무해, 위 "JAR 폴백")
8. **쪽수 드리프트 감지**: `hwpx-page-guard --reference output.hwpx --output result.hwpx`
9. **내용 확인**: `--to-md`로 최종 텍스트 검증. 서식이 중요한 문서는 `--to-pdf`로 렌더링 육안 확인(과압축·겹침은 텍스트 검증으로는 안 잡힌다)
10. **원본이 HWP면 HWP로 돌려준다**: `hwpx_edit.py result.hwpx --to-hwp [-o 양식.hwp]`(배포용 사본, 정본은 HWPX. 왕복 대조에 실패하면 한컴 "다른 이름으로 저장" 안내를 따른다)

## python-hwpx API: 주요 패턴

CLI로 안 되는 편집을 python-hwpx 스크립트로 직접 짤 때 `reference/api.md`를 읽는다.

## 구조적 편집 (행/표/단락 추가): raw lxml 필요

표에 행을 추가·복제하거나 raw XML로 문단을 고칠 때 `reference/structural.md`를 읽는다. 텍스트를 바꾼 문단의 `<hp:linesegarray>` 제거, `rowAddr` 순차, `rowCnt` 일치, 표 `id` 고유가 필수 규칙이다.

## HWPX 파일 구조

ZIP 내부 구조·네임스페이스가 필요할 때 `reference/format.md`를 읽는다.

## 서명/도장 이미지 삽입 (hwpx_sign.py)

서명란에 서명·도장 이미지를 넣을 때 `reference/signing.md`를 읽는다. 기본은 rhwp(모든 OS, "(서명)" 위에 겹쳐 찍기)이고, 표 안 앵커·앵커 위치 미확정·게이트 실패·앵커 표시를 지우고 넣는 양식일 때만 Windows에서 `--backend com`을 쓴다(`reference/rhwp.md` "폴백 조건").

## PDF 변환 (rhwp)

`--to-pdf`는 모든 OS에서 rhwp가 기본이다. 한컴과 똑같은 조판이 필요할 때만 Windows에서 `--pdf-backend com`을 명시한다. Pandoc(`hwpx_convert.py`) 산출물의 PDF는 rhwp로 낸다. 한글 쪽수가 필요하면 `hwpx_com.py --get-text`로 본문 전체가 읽히는지 확인한 뒤에만 `hwpx_com.py --to-pdf -o`를 쓴다(`reference/warnings-com.md` 4번). rhwp는 한글보다 줄을 촘촘히 잡아 쪽수가 적게 나올 수 있으므로, 인쇄 쪽 나눔은 한글 기준으로 확인한다. rhwp 설치·출력 해석(`글꼴에 없는 문자가 빈 네모로 찍혔습니다`, exit 2)이 필요할 때 `reference/rhwp.md` "PDF"를 읽는다. exit 2가 난 PDF는 배포하지 않는다.

## 종이 인쇄 (hwpx_com.py --print)

종이 출력은 되돌릴 수 없고 사용자는 인쇄 미리보기를 볼 수 없다. 다음 순서를 지킨다.

1. 먼저 `--dry`로 돌린다: `python hwpx_com.py 문서.hwpx --print --copies 30 --duplex long --dry`. 인쇄도 프린터 설정 변경도 하지 않고 `인쇄 계획: 프린터=…, 부수=…, 양면=…, 쪽수=…, 용지=…장` 한 줄만 찍는다.
2. 그 한 줄(프린터·부수·양면·쪽수·용지 장수)을 사용자에게 그대로 보고하고 확인을 받은 뒤 `--dry`를 빼고 실행한다. 프린터 이름은 추측하지 않는다. `--printer`를 빼면 Windows 기본 프린터이고, 같은 드라이버의 `(1 복사)` 같은 중복 인스턴스가 있을 수 있으니 계획 줄의 이름을 확인한다.
3. 양면은 한글 인쇄 설정이 아니라 프린터 드라이버 설정(`DuplexingMode`)을 따른다. `--duplex long|short|none`이 지금 설정과 다르면 인쇄 직전에 바꾸고 끝나면 되돌린다(사용자 PC 설정 변경이므로 1번 보고에 포함된다). 생략하면 프린터 설정 그대로다.
4. 결과 줄을 완료 보고에 옮긴다. `대기열 대조:`는 이 사용자가 보낸 인쇄 대기열 작업의 쪽수(TotalPages)를 쪽수 × 부수와 대조한 것이다. 끝줄 `engine=com status=passed|unverified|mismatch`에서 `unverified`(작업이 너무 빨리 지나가 최종 쪽수를 못 봄, 또는 여러 부인데 TotalPages가 한 부 쪽수라 드라이버가 부수를 맡은 것인지 한 부만 나간 것인지 모름)는 "확인됨"이라고 보고하지 않고 출력물로 확인해 달라고 한다. `mismatch`는 exit 1이다.
5. Windows가 "기본 프린터 자동 관리"로 인쇄 뒤 기본 프린터를 바꾸면 되돌리고 `기본 프린터 복원:` 줄을 찍는다.

저장 위치를 묻는 프린터(`Microsoft Print to PDF` 등)는 창 때문에 멈추므로 `--print-to-file 경로`가 있어야 한다. 종이 없이 흐름을 확인할 때 이 조합을 쓴다. 상세와 실측은 `reference/com.md` "종이 인쇄"와 `reference/warnings-com.md` 18번.

## 한컴 COM 자동화 (Windows 전용, 한컴오피스 필수)

Windows + 한컴오피스에서 COM(`hwpx_com.py`·보안모듈·암호 해제·이미지 삽입)을 쓸 때 `reference/com.md`를 읽는다. SSH 세션에서는 COM 서버가 뜨지 않는다(같은 문서 "원격 실행").

## 상세 레퍼런스

규칙 끝의 "→ 사례"는 `reference/cases.md`의 같은 제목 절(근거가 된 실측·경위)을 가리킨다. 작업에는 필요 없다.

| 주제 | 파일 | 내용 |
|------|------|------|
| python-hwpx API 전체 | `reference/api.md` | 텍스트 치환, 표 API, 부분 서식, 머리글/바닥글, 서식 검색, 검증, 이미지·도형 등 |
| MD → HWPX 변환 (Pandoc) | `reference/conversion.md` | 변환 워크플로우, hwpx_convert.py 사용법, blockquote 전처리, 스타일 후처리 코드 (borderFill/charPr/표 스타일링/인용문), 인쇄용 디자인 |
| MD → HWPX 생성 (Build) | `reference/build-from-scratch.md` | 5단계 워크플로우, 디자인 토큰, precompute_styles 패턴, 주요 함정 (lineSpacing/fontRef/set_cell_text) |
| 구조적 편집 코드 | `reference/structural.md` | lineseg 원리, 필수 규칙, 행 추가/단락 복제 코드, ZIP 패키징, XML 직렬화 |
| HWPX 파일 구조 | `reference/format.md` | ZIP 내부 구조, section0.xml 요소, 네임스페이스 딕셔너리 |
| HWP 변환 폴백 | `reference/hwp-conversion.md` | 번들 JAR 출처·패치, hwp2hwpx 예외별 폴백(한컴 COM·pyhwp) |
| 서명/도장 삽입 | `reference/signing.md` | hwpx_sign.py 옵션, 앵커 대체 vs 겹쳐 찍기, 검증, 함정 |
| rhwp 엔진 | `reference/rhwp.md` | 설치·버전, 호출 계약(봉투·exit code), 손실 게이트·허용 목록, 좌표 단위, 명령별 실측 계약, 폴백 조건, PDF 충실도·출력 해석 |
| 한컴 COM 자동화 | `reference/com.md` | 파이프라인 분리, hwpx_com.py, 보안모듈, 원격 실행, 기본 패턴, 이미지 삽입 |
| 스킬 업데이트·개선 반영 | `reference/update-checklist.md` | python-hwpx 업데이트, GitHub 인사이트 수집, 함정 환류 경로 |
| 암호화 HWPX 해제 | `reference/encrypted-hwpx.md` | 암호화 감지, 한컴 COM 암호 해제 전체 스크립트, 주의사항 |
| 한컴 COM 액션 테이블 | `reference/action-table.md` | 모든 HAction ID와 대응 ParameterSet ID (공식, 2025.04). Gemini 파싱, "한글"→"호글" 오인식 있으나 API명 검색에 무영향 |
| 한컴 COM API 가이드 | `reference/hwp-automation.md` | IHwpObject 전체 API: 프로퍼티, 메서드, 이벤트, ParameterSet 상세 (공식, 2025.04). Gemini 파싱, 다이어그램은 텍스트 설명으로 대체됨 |
| 한컴 COM 파라미터셋 | `reference/parameterset-table.md` | 149개 ParameterSet 필드/타입/기본값 (공식, 2025.04). Mistral 파싱, 워터마크 환각 잔여 가능, heading이 평문 처리된 경우 있음 |

> 위 표의 마지막 3개 파일(`action-table.md`, `hwp-automation.md`, `parameterset-table.md`)은 한컴 공식 문서의 파싱본이라 저작권 고려로 저장소에 포함하지 않는다. 필요 시 README "문서" 절의 안내에 따라 한컴 개발자 센터 아카이브의 원본 PDF를 내려받아 직접 파싱해 재생성한다.

## 주의사항

워크플로우별 주의사항은 각 reference 파일에 포함:
- **XML 편집 전반**: `reference/warnings-editing.md`: find/replace 동작, set-cell 이어 부르기, 서식 보존, PrvText.txt 누락, manifest self-closing, ZIP·직렬화 규칙 등
- **MD → HWPX 변환**: `reference/conversion.md` 하단 "주의사항": blockquote 누락, 빈 표 셀, 인코딩, 스크립트 보존
- **Build-from-scratch**: `reference/build-from-scratch.md` "주요 함정 (Gotchas)": lineSpacing 단위, fontRef, set_cell_text, style_tables_xml 루프
- **한컴 COM 자동화**: `reference/warnings-com.md`: 이미지 XML 삽입 불가, 양식+이미지 워크플로우, PDF 변환

## 개선 반영 (함정·패턴 환류)

도구로 안 돼서 우회했거나 예상과 다른 동작·새 함정을 만났을 때 `reference/update-checklist.md`의 같은 제목 절을 읽는다.

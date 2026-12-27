# 변경 이력

## 2026-12-28

시험과 문서만 바꿨다. 명령의 동작과 버전(1.8.2)은 그대로다.

- 시험 표본: python-hwpx 7.4.0에서 시험 99건이 실패하던 것을 고쳤다. 표본을 만드는 코드가 7.0에서 없어진 `save_to_path`를 직접 불렀고, 7.x의 `new()`가 첫 `add_paragraph`를 빈 첫 문단에 넣어 표본 구조도 6.x와 달랐다. 6.6.0·6.9.0·7.4.0에서 같은 구조가 나오게 했다.
- `--find/--replace`와 `--cross-run`은 코드를 고치지 않고도 7.4.0에서 동작함을 확인했다. 저장 이름이 `save_to_path`와 `save` 중 어느 쪽이든 되는지 보는 시험 `test_saves_with_either_python_hwpx_save_name`을 더했다.
- `reference/api.md`·`reference/warnings-editing.md` 16번·`requirements.txt`: 7.0에서 없어진 이름과 새 이름, 확인한 판을 적었다.

## 1.8.2 (2026-12-25)

- `reference/hwp-conversion.md`: 취소선을 pyhwp의 `line_through`로 되살리라던 안내를 고쳤다. 이 값은 취소선이 없는 글자에도 나온다. HWPX로 변환해 docparse의 `hwpx_enrich.py`를 쓰게 했고, 554쪽 보고서로 그 길이 되는 것을 확인했다. 실측은 `reference/cases.md`에 적었다.
- `requirements.txt`: `hwpx-tomd` 하한을 0.5.5로 올렸다. 0.5.3과 0.5.4는 한컴이 저장한 파일의 각주 번호를 틀리게 낸다.

## 1.8.1 (2026-12-14)

- `convert/hwpx_convert.py`: 변환물의 header·section 뿌리에 `standalone="yes"` 선언과 한컴 이름공간 선언(ha·hp10·hh·hwpunitchar·config 등)을 넣는다. pypandoc-hwpx 0.1.1 변환물은 둘 다 없어 한글은 열어도 `hwpx-validate-package`가 ERROR 4건을 냈다. 따옴표가 없는 원고에도 적용한다. 시험 `test_finalize_adds_hancom_declaration_and_namespaces`. 실제 토론문 변환물로 ERROR 0, 한글 본문 읽기와 PDF 6쪽이 고치기 전과 같음을 확인했다.
- `reference/conversion.md`: 위 보정과 제출본의 `hwpx-validate-package` 검사를 워크플로 3·7단계에 적었다.

## 1.8.0 (2026-12-14)

MD 원고를 Pandoc으로 HWPX·PDF 인쇄본으로 만들며 드러난 함정을 반영했다.

- `convert/hwpx_convert.py`: 따옴표 원복 재패키징이 폴더 항목(`Contents/` 등)까지 압축해 2바이트를 넣던 것을 고쳤다. 따옴표가 있는 원고의 변환물을 python-hwpx가 `HwpxSecurityError`(ZIP directory entry carries data)로 거부해 `hwpx-validate`부터 실패했다. 시험 `test_restore_keeps_directory_entries_empty`.
- Pandoc 생성물과 COM: pypandoc-hwpx 0.1.1 변환물은 COM이 본문 전체를 읽었다. `--get-text`로 본문 전체가 읽힐 때만 `hwpx_com.py --to-pdf -o`로 한글 조판 PDF를 내도록 예외를 열었다(SKILL.md·`reference/com.md`·`rhwp.md`·`warnings-com.md` 4번·CLAUDE.md). 나머지 COM 명령과 같은 파일 저장 금지는 그대로다.
- `reference/rhwp.md`: 같은 문서가 rhwp 5쪽, 한글 6쪽으로 나온 실측을 적고 인쇄 쪽 나눔은 한글 기준으로 확인하게 했다.
- `reference/conversion.md`: 한글에서 Pandoc 제목에 개요 번호가 붙는 문제와 해제 방법, 새 `paraPr`·`charPr` id를 기존 번호에 바로 이어야 한글이 적용한다는 함정을 더했다. 둘 다 rhwp PDF로는 드러나지 않는다.

## 1.7.1 (2026-11-21)

- 양식 채우기 안내에 병합 셀 좌표를 확인하는 방법을 보태고 README에서 편집·검증 문서로 연결했다.

## 2026-11-15

Windows 한컴 이슈(#12·#14·#15·#16)와 hwpx-tomd 0.5.0 밑줄 연결. 버전 1.6.0 → 1.7.0.

- #15 Windows 실측: `convert/hwp2hwpx.bat`의 두 번째 인자가 기존 폴더(끝 `\` 있음·없음, 한글·공백 경로)면 그 안에 `<입력 이름>.hwpx`, 파일이면 그 이름, 생략이면 `_work-hwpx-automation/`에 생기고 `Done!`·exit 0을 PowerShell·cmd.exe에서 확인해 이슈를 닫았다.
- #12: 익명 표본 2건을 채워 `--to-hwp`로 만든 HWP를 한컴 2024 COM으로 열어 쪽수·표 수·본문이 원본 HWPX와 같음을 확인했다(실제 회신 양식 확인은 PROGRESS 실기 확인 대기).
- #14 `hwpx_com.py --append`: 첫 문서 끝에 나머지를 `InsertFile`(`KeepSection=1`)로 붙여 HWPX 한 파일로 저장한다. `BreakPage`를 넣지 않고 커서는 `MovePos(3)`로 옮긴다. 합본을 다시 열어 쪽수·표·그림/그리기 개체 수와 본문 순서를 원본과 대조하고 어긋나면 `.rejected.hwpx`, exit 1. 같은 그림은 한컴이 BinData 하나로 합쳐 저장한다(실측, `reference/warnings-com.md` 17번). 시험 `test_hwpx_com.py`.
- #16 `hwpx_com.py --print`: `--printer`·`--copies`·`--duplex long|short|none`·`--dry`·`--print-to-file`. 실행 전 계획 한 줄, 드라이버 양면 설정 변경·복원, ASCII 임시 경로로 열기, 대기열 TotalPages 대조(자기 작업만, 스풀 중 관측 제외, 한 부 쪽수만 보이면 unverified, 감시 시간 초과도 결과 줄), 인쇄 직전 프린터 이름 재확인, `PrintToFile=0` 명시, Windows가 바꾼 기본 프린터 복원(실측). SKILL.md "종이 인쇄" 절에 `--dry` 보고 뒤 실행 규칙. 종이 프린터 실출력은 위원장이 학교 프린터로 확인한 것으로 판정해 이슈를 닫았다.
- `--to-md --underline`: hwpx-tomd 0.5.0의 밑줄 표시(`<u>글</u>`, 밑줄 빈칸 `\_`)를 넘긴다. 기본 출력은 그대로. hwpx-tomd 하한 `>=0.5.0`. 시험 `test_to_md_underline.py`.
- `test_rhwp_integration.py`: CLI 출력을 UTF-8로 읽게 고쳐 Windows에서 cp949 디코딩 오류로 5건이 실패하던 것을 없앴다.

같은 날 앞선 이슈 정리(#11·#12·#13·#15). 버전 1.5.1 → 1.6.0.

- #11 `--find/--replace`: 0건이면 stderr에 경고와 위치 진단(문단마다 run 글을 이어 붙여 다시 찾아 구역·문단 번호·run 범위·charPrIDRef)을 내고 출력 파일 없이 exit 1로 끝난다. `--allow-zero`면 저장하고 0으로 끝난다. `--cross-run`을 추가했다: python-hwpx `doc.text.replace(everywhere=True)`로 글자 모양이 다른 run에 걸친 말도 바꾸고(첫 run 서식, 일치 구간 밖 글 보존, 바뀐 문단 lineseg 제거, 6.9.0 실측) lxml 표 패스는 건너뛴다. 기본 치환은 run 하나 안의 글만 본다는 실제 범위로 주석·SKILL.md·`reference/warnings-editing.md` 1번·`reference/api.md`를 고쳤다. 시험 `test_find_replace.py`.
- #13 `reference/conversion.md`: Pandoc 생성물 후처리(표 열 너비·장 제목 박스)의 검증을 COM 왕복 대신 `hwpx-validate` + rhwp PDF 또는 한글 직접 열기로 고쳤다. COM 왕복은 COM으로 만든 문서에만 쓴다.
- #15 `convert/hwp2hwpx.sh`·`.bat`: 두 번째 인자가 기존 폴더면 그 안에 `<입력 이름>.hwpx`로 저장한다. `.sh`는 가짜 java 시험 `test_hwp2hwpx_wrapper.py`와 실제 JAR로 확인했고 `.bat`은 Windows 실측 대기(BACKLOG).
- #12: `--to-hwp`(rhwp 경로, M5)로 대체 구현된 것을 문서에 잇는다. SKILL.md 양식 채우기 10단계("원본이 HWP면 `--to-hwp`로 돌려준다"), 결과물 표 행, `reference/com.md` `SaveAs(..., 'HWP', '')` 예시, PROGRESS 실기 확인 대기에 `--to-hwp` 산출물 한글 열림 확인을 넣었다.
- BACKLOG에 열린 이슈 #14·#16·#15 Windows 실측과 착수 순서 표를 등재했다.

## 2026-10-28

rhwp 중심 재설계. 플랜 `docs/plans/2026-10-28-rhwp-redesign.md`, 병렬 계획 `docs/plans/2026-10-28-rhwp-parallel-plan.md`.

- 위원장 결정: 축별 옵트인 단계 없이 rhwp를 기본값으로 두고 JAR·COM은 명시 폴백으로 남긴다. 실기 검증은 위원장 실사용으로 한다. rhwp 재직렬화의 알려진 손실은 게이트 허용 목록으로 통과시키고 보고에 표기한다.

- M1 어댑터·게이트: `rhwp_cli.py`(유일한 rhwp 입구: 봉투·exit code 계약 검사, 0.8.7 하한, 임시 폴더→검증→교체)와 `hwpx_gate.py`(요소 census·BinData 해시·글자·`hwpx-validate` 독립 손실 게이트)를 추가하고 `rhwp_pdf.py`를 어댑터 위로 옮겼다. codex 적대적 리뷰 반영. 버전 1.4.0 → 1.5.0.
  - 실측: rhwp HWPX 왕복은 자가 검증 PASS지만 게이트가 header.xml `hp:switch`·paraPr 손실을 잡는다. HWP 3건의 rhwp·JAR 변환물은 글자·표·셀·그림·BinData 수가 같다.
- M2 HWP→HWPX rhwp 기본: `hwpx_edit.py --from-hwp`(`--engine jar` 폴백)와 `hwp_to_hwpx()`. 변환물은 `hwpx-validate`와 JAR 변환물 교차 대조를 통과해야 놓이고(JDK 없으면 unverified), 실패하면 `.rejected.hwpx`와 JAR 폴백 명령을 남긴다. `.hwp` 입력은 `--to-pdf`를 뺀 모든 명령의 입구에서 변환한다. `--check-env` Tier를 rhwp 기본·JAR·COM 폴백 구조로 재정의. 익명 표본 `tests/fixtures/sample-form.hwp`, 통합 시험 `test_rhwp_integration.py`.
- M3 서명 삽입 rhwp 백엔드: `hwpx_sign.py --backend rhwp|com`(기본 rhwp, 모든 OS). search→render-tree 글자 상자(run 중간은 measure-width)→앵커 중심 겹쳐 찍기→insert-image→그림을 앵커 문단 맨 앞·글 앞으로→게이트·앵커 재측정. 결과는 늘 `<입력>_서명.hwpx`, `.hwp`는 `hwp_to_hwpx`로 입구 변환, 출력 끝줄 `engine=`. 표 안 앵커·게이트 실패는 `--backend com` 안내.
  - `hwpx_gate.gate(allow_rhwp=True)`: 본문이 쓰지 않는 paraPr 안 손실(OUTLINE 8~10단계 switch), 문단 id 재부여, `shadow type="NONE"` 소실을 `GateReport.allowed`로 보내고 "허용된 손실(rhwp 재직렬화)" 줄로 보고한다. `cross_check`는 BinData 내용 해시도 대조한다.
  - 실측: rhwp insert-image는 그림을 쪽 첫 문단에 어울림으로 붙여, 첫 문단이 빈 문서는 rhwp 조판이 한 줄 올라간다(앵커 문단으로 옮겨 해결). 한컴 저장 공문 2건은 게이트 통과, 표·글상자 많은 학교 양식 3건은 표 셀 속성·대각선 테두리 손실로 막힌다. HWP 3건의 rhwp·JAR 변환물 BinData 170개는 바이트가 같다.
- M4 PDF 백엔드: `--to-pdf`를 모든 OS rhwp 기본으로, `--pdf-backend rhwp|com` 추가(`com`은 Windows 밖에서 exit 1). stdout 마지막 줄 `engine=rhwp|com`. Pandoc 산출물 PDF는 rhwp. 표본 HWPX와 Pandoc 산출물 rhwp PDF 빈 네모 0을 통합 시험으로 고정.
- M5 누름틀·격자 좌표·역변환: `--tables`·`--grid-set-cell`·`--fields`·`--fill-fields`(없는·모호한·닮은 이름은 dry-run에서 거부)·`--to-hwp`(배포용 HWP, JAR 왕복 `cross_check`와 차트·OLE·수식 수 대조, 실패 시 한컴 다른 이름 저장 안내). 편집 산출물은 `gate(allow=is_text_run_key, allow_rhwp=True, expect_text_change=True)`를 통과해야 놓이고(실패하면 `.rejected.hwpx`) 허용된 손실 줄은 stdout에 보인다. `.hwp` 입력은 변환을 먼저 거친다. 단위 시험 `test_grid.py`.
- M6: Windows에 rhwp v0.8.7(`%USERPROFILE%\.local\bin\rhwp.exe`, SHA256 릴리스 대조) 설치. 한컴 2024 호환은 위원장 실사용에서 확인한다.
- M7 문서 분배: `reference/rhwp-pdf.md`를 `reference/rhwp.md`로 확장(설치·호출 계약·게이트·좌표 단위·명령별 실측 계약·폴백 조건·PDF). SKILL.md 정본 형식 원칙·의사결정 트리·도구 표 엔진 열·Tier 표·완료 보고 문장, CLAUDE.md rhwp 함정 절, README 축약, evals 기대 답 갱신.
- fix 웨이브(codex 횡단 리뷰 block 9건): 판정 계층을 바꿨다. rhwp 편집 산출물은 census+허용 콜백(`is_text_run_key`, 제거) 대신 `gate(allow_rhwp=True, edits=[...])`로 `section*.xml`을 순서 보존 토큰열로 위치별 대조한다. 대상(`CellEdit`·`FieldEdit`·`ImageInsert`)은 원본 XML과 요청값으로 정하고 칸 안쪽·누름틀 값 자리·삽입 그림만 가린다(codex 적대적 설계 리뷰 반영: 문단 census는 서식 맞바꿈을, 문단 단위 허용은 누름틀 앞뒤 글자 이동을 못 막는다). 허용 목록에 `fieldBegin zorder="-1"` 소실(실측) 추가, paraPr 사용 판정은 XML 속성 파싱.
  - `rhwp_cli.run`: `verify(staged, envelope)`로 봉투 사후조건을 게시 전에 검사, 어떤 verify 예외·봉투 계약 오류든 산출물을 `<stem>.rejected-<시각>`으로 보존. rhwp 기본 출력(입구 변환물·`_편집`·`--to-hwp`·`_서명`)은 있으면 덮지 않는다. `--to-md`는 `engine=hwpx-tomd`, 명시 폴백은 `reason=사용자 지정`, 서명은 `engine=rhwp status=`.
  - `cross_check`가 chart·ole·equation 수와 `Chart/` 파트 내용 해시를 대조하고 HWP 입구와 `--to-hwp`가 함께 쓴다(`_embedded_counts` 제거). `--check-env` Tier 2·4 머리줄, `rhwp_pdf.py`·`hwpx_sign.py` docstring을 문서와 맞췄다.
  - 서명: run 중간 앵커는 함초롬바탕·자간 0·보통 굵기일 때만 measured(`measure-width --font`는 모르는 글꼴도 대체 폭을 낸다, 실측). 새 게이트가 `float_over_anchor`의 빈 run `<hp:t/>` 무조건 복원을 잡아 원본 모양대로 고쳤다.
  - 최종 검토(fable)가 section 밖 구멍을 찾아 막았다: `Chart/`·`DocHistory/`·`Scripts/` 등 그 밖 파트는 이름·바이트 대조, `content.hpf`는 메타데이터·매니페스트·구역 순서 대조, 바탕쪽은 토큰 대조, header census는 소속 조상·글자를 키에 넣고 미사용 paraPr 허용을 개요 갈래 접힘으로 좁혔다. 칸 안 중첩 표는 글자까지 비교.
  - 한컴 저장 실문서 12건 rhwp 왕복으로 재측정: 위치별 대조가 run·t 경계 재분할·빈 run·빈 t·`\r\n`·그림 안 자식 순서·필드 zorder 때문에 12건 모두 거부하던 것을 정규화해 10건 통과, 남은 2건은 진짜 변화(그림 thumbnailBinIDRef 소실, 필드 끝 위치 이동). paraPr `textDir` LTR·AUTO 소실 허용으로 python-hwpx 산출물도 rhwp 편집이 된다(함정 항목 삭제).
  - 시험: 가짜 rhwp가 실제로 바꾼 산출물을 내고 대상 밖 공백화·문단 삭제·secPr 소실·다른 칸·다른 글꼴을 거부. 누름틀 익명 표본 `tests/fixtures/sample-fields.hwpx`로 실호출 통합 시험(`이름[k]`는 0부터, 실측). 리뷰(opus) 반영: 같은 `.hwp` 재실행은 원본보다 새 변환물을 재사용(다시 변환하지 않음), JAR 입구의 검증 예외도 거부 산출물 보존, 누름틀 값은 한 줄 글자·숫자만(쓰기 전 거부). 정규화로 같게 본 차이도 종류별 건수로 허용 줄에 보고하고 항목마다 거부 반례 시험을 둔다. 2차 리뷰(opus) 반영: 변환물 재사용은 `<변환물>.source.json`의 원본·변환물 해시가 같을 때만, header의 기존 항목 아래 새 요소는 실패("없음" 기본값 채움만 허용), 칸 안 모양 변화 보고, 매니페스트 항목 속성 전부 대조, 미사용 paraPr의 heading 감소는 OUTLINE·NONE만. 재사용 때 처음 변환의 engine·status를 다시 보고, 미사용 paraPr의 OUTLINE heading 감소는 level 7~9만. 단위·통합 189건.

- 변환 엔진 하한을 `hwpx-tomd>=0.4.1`로 올렸다. 새로 설치하면 PyPI 0.4.1이 깔려 구역이 10개 이상인 문서의 구역 순서 오류가 고쳐진 엔진을 쓴다. 버전 1.5.0 → 1.5.1.

## 2026-10-26

- HWP 변환 번들을 상류 edc0527과 hwplib 1.1.11로 갱신했다. 컨트롤 범위 검사 패치는 유지한다.
- Windows에서 HWP 40건의 변환·XML 본문·표 수를 이전 번들과 대조하고 기존 문제 문서의 한컴 COM 변환 결과와 Markdown 일치를 확인했다.
- Windows·Unix 래퍼의 JAR 참조와 번들 라이선스 버전 표기를 맞췄다.

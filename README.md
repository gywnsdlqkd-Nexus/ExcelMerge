# ExcelMerge

Excel(`xlsx/xls/xlsm/xlsb`)·JSON·Unreal `uasset` 파일을 **A/B로 비교하고 셀 단위로 병합**하는
PyQt5 Windows 데스크톱 툴. Beyond Compare 스타일의 파일/폴더 비교, 키 열 기반 행 매칭, 서식 보존
병합, 자동 업데이트를 제공한다.

기능 사양 전문은 [`ExcelMerge.md`](ExcelMerge.md) 참고.

## 설치 · 실행 (개발)

```bat
pip install -r requirements.txt      REM 또는 재현 빌드: pip install -r requirements.lock
run.bat                              REM = python excel_diff_merge.py
```

P4V 등 외부 diff 툴 연동:

```bat
python excel_diff_merge.py -s <A경로> -d <B경로>
```

파일이면 셀 비교, 폴더면 폴더 비교로 진입한다.

3파일 병합(P4V `Merge` 도구 — 인자 `-b %b -s %1 -d %2 -r %r`):

```bat
python excel_diff_merge.py -b <기준> -s <theirs> -d <yours> -r <결과>
python excel_diff_merge.py <왼쪽> <가운데(기준)> <오른쪽>
```

왼쪽 · 가운데(기준) · 오른쪽 세 패널로 열고, 병합 결과를 결과 파일(없으면 가운데 파일)에 쓴다.

## 여러 열을 키로 쓰기 (2파일 비교)

날짜 + 매장처럼 한 열만으로는 행을 구분할 수 없는 표는 여러 열을 묶어 키로 설정할 수 있다. 키 열의 값이 모두 같은
행끼리 비교한다.

- **한 번에 설정** — 열 머리글을 여러 개 선택하고(떨어진 열은 Ctrl+클릭) 우클릭 → `키 열로 설정  [A, B열]`. 하나씩 더하면 그때마다 다시
  비교하므로 함께 선택하는 편이 빠르다.
- **더하거나 빼기** — 열 머리글 우클릭 → `키 열에 추가` · `키 열에서 제거`.
- **머리글이 없는 파일** — `키 열 해제 (행 순서로 비교)` 를 먼저 선택한 후 키로 쓸 열을 선택해 `키 열로 설정` 을 선택한다.
- 키 열의 값을 하나라도 고친 행은 다른 행으로 보아 삭제된 행과 새 행으로 표시된다.
- 설정한 키는 파일과 시트별로 기억한다. 양쪽 파일에 모두 있는 열만 키로 설정할 수 있다.
- 기억한 열을 확실히 찾을 수 없으면(머리글이 바뀌었거나 같은 이름의 열이 늘어난 경우 등) 다른 열로 대신하지 않고 상태바에
  `⚠ 키 열을 찾을 수 없음` 으로 알린다. 그 열이 있는 파일을 열면 다시 적용된다.

## 테스트

```bat
pip install pytest
pytest
```

Qt 위젯 테스트는 헤드리스에서 돌도록 `QT_QPA_PLATFORM=offscreen` 로 실행된다(설정은
`tests/conftest.py`). CI(`.github/workflows/ci.yml`)가 push/PR마다 Windows 러너에서 동일하게 돈다.

## 빌드 (exe)

버전은 `excelmerge/__init__.py` 의 `__version__` 단일 출처에서 온다. 빌드 스크립트는 버전과 무관한
단일 파일이다:

```bat
build.bat            REM PyInstaller ExcelMerge.spec → dist/ExcelMerge/ → (설정 시) 코드 서명
```

`build.bat` 은 빌드 후 `sign.py`(코드 서명)를 호출한다 — 인증서 환경변수가 설정돼 있으면 서명하고,
없으면 조용히 건너뛴다.

배포물은 **설치 파일**이다(`ExcelMerge_Setup.exe` — 이름은 버전과 무관하게 고정). `release.py` 가 빌드 결과 폴더를
Inno Setup 으로 묶는다 — 받는 사람은 그 파일 하나만 실행하면 되고, 설치 위치는
`%LOCALAPPDATA%\Programs\ExcelMerge` 로 고정이라 P4V 에 등록한 경로가 버전마다 바뀌지 않는다.
관리자 권한은 필요 없다.

재현성·서명·상세 절차는 [`RELEASE.md`](RELEASE.md) 참고.

> **빌드 전제(중요)**
> - **Windows SDK(UCRT 재배포)** 필요 — UCRT DLL을 번들에 포함해 UCRT 미설치 PC의 "Failed to load
>   Python DLL" 오류를 막는다(SDK 없으면 `ExcelMerge.spec` 이 빌드 중단 + 안내).
> - **빌드 Python 버전이 사용자 최소 Windows 버전을 결정한다.** Python 3.14 빌드는 **Windows 10+ 전용**
>   (구형 Windows에서 DLL 로드 실패). 구형 OS 지원이 필요하면 낮은 Python으로 빌드할 것.
> - 재현 빌드: 클린 venv + `pip install -r requirements.lock`.

## 릴리스 · 자동 업데이트

- 배포/게시 절차는 [`RELEASE.md`](RELEASE.md), 버전별 변경점은 [`CHANGELOG.md`](CHANGELOG.md).
- 앱은 실행 시 백그라운드로 GitHub `releases/latest`(`gywnsdlqkd-Nexus/ExcelMerge`)를 조회해 새 버전을
  감지·자기 교체한다(frozen exe에서만). 상세는 `ExcelMerge.md` "자동 업데이트" 절.

## 구조

```
excel_diff_merge.py        진입점(인자 파싱 · 크래시로깅 설치 · MainWindow 기동)
excelmerge/
  diff_engine.py           순수 diff 계산(키/행 매칭)
  header_row.py            제목 줄 아래의 머리글 행 찾기(2파일 · 3파일 공용)
  change_nav.py            변경 · 충돌 · 변경 시트 이동(2파일 · 3파일 공용)
  diff_model.py            Qt 뷰-모델
  cell_scan.py             시트 XML 에서 오류 칸 · 결과가 없는 수식 찾기
  loaders.py               값 로딩(calamine → openpyxl 폴백) · 시트명 · 수식 플래그
  xlsx_writer.py           sheet XML 직접 패치 저장(수식/서식 보존)
  file_replace.py          파일을 안전하게 바꾸기(저장 · 폴더 병합 공용, 외부 변경 확인)
  file_errors.py           읽기 · 저장 · 복사 실패의 원인과 안내 문구
  formula_move.py          수식의 참조를 받는 파일의 행 · 열로 옮기는 규칙(Qt 없음)
  formula_merge.py         '수식 포함' 저장 — 옮길 수식의 계획과 쓰기(Qt 없음)
  value_notes.py           값은 같은데 수식 · 값 종류 · 순서 · 매크로가 다른 곳 찾기(Qt 없음)
  vba.py                   매크로 코드 비교
  value_types.py           .xls · .xlsb · CSV 등에서 가져온 값의 종류(날짜 · 참거짓 …) 결정
  folder_compare.py        폴더 비교 백엔드(바이트→내용 비교, 스레드풀)
  uasset_parser.py         UE5 DataTable .uasset 파서
  workers.py               QThread 워커(로드/비교/병합/스캔)
  main_window.py · diff_view.py · folder_view.py · panels.py · widgets.py   UI
  theme.py · prefs.py · updater.py · crashlog.py                            지원
tests/                     pytest 스위트
```

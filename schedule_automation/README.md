# schedule_automation — 메일 첨부 감시 → 워크북 자동 반영  
<sub>2026-12-09  Jonghyun Park w/ Claude</sub>  

메일함에 새 일정 파일이 오는지 지켜보다가, 오면 받아서 리포트 워크북에 반영하고
지난번과 달라진 칸에 음영을 칠하는 데까지가 한 묶음이다.
매일 사람이 메일함을 열어보고 손으로 붙여넣던 일을 대신한다.

[`mail_search`](https://github.com/jjonghyunn/mail_search) repo 의 `mail_search_to_msg.py` 가 "찾아서 한 번 받아오는" 도구라면,
이쪽은 **작업 스케줄러에 걸어두고 계속 도는** 쪽이다.

## 흐름

```
메일 도착
   ↓  check_mail_attachment_*.py      (조건 맞는 첨부만 저장, 이미 받은 건 건너뜀)
소스 폴더에 xlsx 쌓임
   ↓  update_schedule_summary.py      (최신본 선별 → 요약 시트 정제 → 워크북 반영 → 변경 셀 음영)
리포트 워크북 갱신
```

## 파일

| 파일 | 역할 |
|---|---|
| `check_mail_attachment_byname.py` | 첨부 감시 — **첨부파일명** 키워드, 수신일 이후만 |
| `check_mail_attachment_status.py` | 위와 같되 처리 이력 마커를 **저장 폴더 안**에 둠 |
| `check_mail_attachment_url.py` | **메일 제목 + 첨부파일명 2중 조건** + 수신 기간(From~To) |
| `check_mail_attachment.md` | 위 3종 가이드 |
| `update_schedule_summary.py` | 최신 소스 선별 → 요약 시트 정제 → 워크북 반영 → 변경 셀 음영 → 강제 재계산 |
| `update_schedule_summary.md` | 위 스크립트 가이드 |
| `26_Schedule(Auto)_example.xlsx` | 반영 대상 워크북이 어떻게 생겼는지 보여주는 예시 |
| `export_master_schedule.py` | 고객 일정 파일 → site_code 별 기간 CSV 스냅샷 (메일 수신 회차 단위) |
| `sync_urls_to_raw_url_sheet.py` | URL 목록 csv 에만 있는 TY URL 을 워크북 `RAW_URL,PageName` 시트에 추가 (사용 중이면 목록만 pending xlsx 로) |
| `create_schtasks_v2.txt` | 작업 스케줄러 등록 명령어 + 실행 시각 배치 |
| `check_mail_attachment.py` | (앞 세대) 첨부 감시 — **메일 제목** 키워드 |
| `update_schedule.py` | (앞 세대) 요약 정제 단계 없이 일정 시트를 그대로 워크북에 반영 |
| `restore_dynamic_arrays.py` | openpyxl 저장으로 CSE 배열로 바뀐 동적 배열 수식(`FILTER`/`LET` 등)을 다시 동적 배열로 되돌리는 1회용 복구 도구 |
| `update_schedule.md` | 위 3개 가이드 — 최신 파일 판정, 재실행 판정, 동적 배열 수식 보존, 스케줄러 등록 |
| `26_Schedule_separate(Auto).md` / `-kr.md` | 반영 대상 워크북의 시트 구조 설명 (영/한) |
| `enable_long_path.md` | 긴 경로(MAX_PATH) 설정 안내 |

## 감시 스크립트 3종

조건만 다른 **자립 스크립트**다. 공통 모듈로 묶지 않았다 — 한 곳의 조건을 바꿀 때 다른 감시까지
흔들리지 않게 하려는 것이고, 새 용도가 생기면 파일 하나 복사해 상단 상수만 고치면 된다.

`_byname` 은 그중 **RULES 리스트** 구조라, 종류가 다른 첨부 여러 개를 한 스크립트가 받는다.
받은편지함을 한 번만 훑고 룰마다 다른 폴더·마커로 나눠 담는다.
자세한 설정은 [`check_mail_attachment.md`](check_mail_attachment.md).

## 반영 스크립트

`update_schedule_summary.py` 는 받은 파일 중 **진짜 최신본**을 골라 워크북에 넣는다.
판별 기준은 **도착 시각 하나** — 제목이 어떻든, `_v2` 든 `_shared` 든, 확장자가 무엇이든
나중에 온 파일이 이긴다. 감시 스크립트가 파일명 맨 앞에 박아둔 수신일시를 읽고,
그게 없는 옛 파일은 파일명 속 문서날짜를 그 날 00:00 도착으로 환산해 같은 축에 올린다.
버전 숫자는 **도착 시각이 완전히 같을 때**(한 메일에 v1·v2 가 동봉된 경우)만 쓰인다.

앞에 **요약 시트 정제** 단계가 붙어 있는 것이 특징이다. 메일로 오는 파일이 사람이 읽으라고 만든
자유 서식이라, `6/24~9/13` 같은 기간 문자열을 시작일·종료일 두 칸으로 쪼개고 `TBU`·빈칸을
정리해야 기계가 쓸 수 있다. 그 손작업을 대신한다. 자세한 규칙은
[`update_schedule_summary.md`](update_schedule_summary.md).

소스 폴더에 일정 파일이 아닌 첨부가 섞일 수 있으므로, 이름에 `SOURCE_NAME_KEYS`
중 하나가 있는 파일만 후보로 삼는다. 제외 목록이 아니라 허용 목록인 이유는, 제외했을 법한
키워드가 이름에 들어간 **진짜 일정 파일**이 실제로 있기 때문이다. 후보 안에서는 확장자도
제목 형태도 보지 않고 **가장 늦게 도착한 것**을 고른다.

`.xlsb` 도 소스가 될 수 있다. openpyxl 이 그 형식을 못 읽으므로 Excel COM 으로 같은 폴더에
같은 이름의 `.xlsx` 변환본을 떠서 읽고, 그 변환본은 지우지 않고 남긴다 — 고객이 `.xlsb` 만
보내는 회차엔 폴더에 사람이 열어볼 파일도 요약 시트도 없기 때문이다. 그래서 요약 시트 생성만은
반영이 스킵되는 회차에도 항상 돈다. 같은 이름의 `.xlsb` 가 있는 `.xlsx` 는 변환본으로 간주해
후보에서 뺀다 (안 그러면 다음 실행이 자기가 만든 변환본을 소스로 집는다).

정제 결과는 소스 파일에 요약 시트로도 남기는데, **그 시트가 이미 있으면 손대지 않는다.**
사람이 고쳐둔 내용이나 고객이 보낸 원본 시트가 매 실행마다 덮이지 않게 하려는 것이다.

매 실행 끝에는 소스 폴더의 `_schedule_update_status.txt` **한 개**를 갱신한다. 작업 스케줄러로 돌면
콘솔 출력이 아무데도 안 남아서, 반영이 됐는지 스킵인지 실패인지 확인할 방법이 결과 워크북을
직접 열어보는 것뿐이었다. 그 확인을 파일 하나로 대신한다.
상단은 마지막 실행 블록, 하단은 **실행 이력이 한 줄씩 누적**된다 — 창 하나 없이 조용히 물러난
회차가 쌓이므로 '언제부터 실패했는지' 를 여기서 본다.

Excel 은 무인 실행에서 대화상자를 띄우면 사람이 닫을 때까지 멈춰 선다. `DisplayAlerts` 만으로는
링크 갱신·읽기전용 권장·'파일 사용 중' 이 안 막혀서, 전용 인스턴스 설정 + `Workbooks.Open(Notify=False)`
+ 사전 잠김 확인 + 예외 후크까지 4겹으로 막아 **창 대신 기록만** 남게 했다.

## site별 기간 CSV 스냅샷

`export_master_schedule.py` 는 고객 일정 파일을 **직접 읽어** site_code 별 기간을 계산하고, 메일 수신 회차마다
CSV 를 하나씩 남긴다. 워크북 수식 결과를 읽는 게 아니라 같은 계산을 Python 으로 옮긴 것이라 워크북이 없어도
기간은 나온다. 어느 메일 회차에 어떤 기간이었는지 나중에 맞춰보려는 용도.

| 항목 | 내용 |
|---|---|
| 입력 | `1.고객 법인 일정 파일/yymmdd_hhmm_*.xlsx` — CSV 가 없는 회차 + **최신 회차는 매번 재계산** (바뀌었을 때만 덮어씀) |
| 출력 | `3.main_raw_schedule/schedule_<yymmdd>_<hhmm>.csv` — 파일명 = 고객 파일의 수신일시 prefix |
| 칼럼 | `campaign, site_code, phase, start_date, end_date, source_subs, note, team_note` — `campaign` 은 상단 `CAMPAIGN_ID`, `source_subs` 는 그 site 일정을 가져온 고객 파일 Subs 원본값(검수용), `note` 는 고객 파일 Note 원문, `team_note` 는 정제·GRO 비교 메모 |
| phase | `0` Handraiser · `1` Early(Pre-sale) · `2` Main. 0·1 행은 참여 site 중 그 기간이 있는 site 만, 2 행은 모든 site. 고객 파일 헤더에서 `Main`·`Early`/`Pre-sale`·`Handraiser` 그룹 아래 Starts/Ends 를 찾는다 (그룹이 없으면 그 phase 행은 안 나옴) |
| Early 정제 | Early Ends 가 Main Starts 와 같거나 뒤면 Main 전날로 자르고 `team_note` 에 기록 (`EARLY_OVERLAP_TRIM_ENABLED`). 공백 연장(`EARLY_GAP_EXTEND_ENABLED`)은 기본 꺼짐 |
| GRO 비교 | 그 회차 이후 도착한 GRO Status 최신 1개와 Main·Early 날짜가 다르면 `team_note` 에 한 줄 (`GRO_NOTE_ENABLED`, `GRO_PRE_ENABLED`). GRO 열은 헤더 이름으로 찾는다 |
| 팀원 발신 제외 | 고객 파일을 보낸 메일 발신 주소가 `TEAM_SENDER_DOMAINS` 면 처리하지 않는다. 발신자는 수신일시 prefix + 첨부명으로 받은편지함에서 찾아 `_source_sender_cache.csv` 에 남긴다. 받은편지함에 메일이 없는 파일(폴더에 직접 넣은 수기본)은 수기 파일로 처리 (`NO_MAIL_AS_MANUAL`). Outlook 조회 자체가 실패한 회차의 새 파일만 보류 |
| backup | 같은 CSV 를 `OUTPUT_COPY_DIR`(스크립트 폴더 하위 `3.main_raw_schedule`)에도 저장. `None` 이면 끔 |
| site 매핑 | 같은 폴더 `site_subs_map.csv` — `--build-map` 으로 워크북 `태깅기획site_code` 시트에서 만든다 |
| 값 | 미참여 = start `X`, 일정 없음 = 빈칸 (워크북 `MASTER` 와 같은 표기) |
| 제외 site | 상단 `EXCLUDE_SITES`(한 줄에 site_code 하나) ∪ `EXCLUDE_SOURCE_XLSX` 의 `MASTER` `api수기제외` = `O` 인 site (**매 회차** 다시 읽음). 제외 소스는 공유모드로 읽고, 그래도 못 읽으면 마지막으로 읽은 목록(`_exclude_source_cache.txt`)을 쓴다. 캐시도 없으면 그 회차는 SKIP — 제외가 빠진 CSV 를 쓰지 않는다 |

조회 규칙(워크북 수식 이식): `법인-SITE` → `법인 (Base_LANG)` → `법인` → 정제 법인명 → 법인 코드의 `-` 앞부분 순으로 찾고,
Participation 에 `O` 가 있으면 시작·종료일, `X` 면 start 에 `X`.

- **정제 법인명은 하이픈 행을 쓰지 않는다** (2026-10-20). `SUBS-XX` 는 특정 site 를 지정한 행이라, 정제값으로 남기면
  `SUBS-YY` 행도 `SUBS` 단독 행도 없는 같은 법인의 다른 site 가 XX 의 일정을 받는다. 이제 그런 site 는 빈칸이다.
  괄호 행(`SUBS (Base_LANG)`)은 지금처럼 공백 앞부분만 남긴다. **워크북 `고객법인일정파일` O열 수식도 같은 규칙**이어야
  CSV 와 워크북 결과가 같다 — C열에 `-` 가 있으면 `""` 를 돌려주도록 고칠 것.

- **열 위치 상수는 워크북 배치에 맞출 것.** 기본값은 `MASTER` 가 H/I Handraiser · J/K Early · L/M Main · N `api수기제외` 인 배치다. `26_Schedule(Auto)_example.xlsx` 처럼 H/I Main · J `api수기제외` 만 있는 워크북이면 `EXCLUDE_SOURCE_FLAG_COL` 과 `MASTER_COLS` 를 그 열로 바꾼다.

```bash
python export_master_schedule.py --build-map   # 처음 한 번: site 매핑 CSV 생성
python export_master_schedule.py               # 새 회차 + 최신 회차
python export_master_schedule.py --all         # 지난 회차도 다시 계산
python export_master_schedule.py --check       # 최신 회차를 워크북 MASTER 와 대조
```

## URL 목록 csv → `RAW_URL,PageName` TY 행 추가

`sync_urls_to_raw_url_sheet.py` 는 `3.main_raw_schedule/urls.csv`(사람이 추가하는 이번 캠페인 URL 목록 —
`campaign_id, sitecode, url, added_at`)에는 있는데 워크북 `RAW_URL,PageName` 시트 D열(B열이 `LY` 가 아닌 행 — TY + 빈칸)에 없는 URL 을
마지막 행 아래에 **B=TY / C=sitecode / D=url** 로 추가한다. `MASTER` 의 This Year URL·Page Name 칸이 이 시트의 TY 행을
FILTER 로 끌어가므로, csv 에만 있는 URL 은 그대로 두면 `MASTER` 에 안 잡힌다.

| 항목 | 내용 |
|---|---|
| 비교 | 공백·`http(s)://`·`www.`·끝 `/`·대소문자 무시 (`https://www.x.com/a/` = `x.com/a`). **추가만** 한다 (기존 행·LY 행 무변경, E pagename 은 비워 둠) |
| B열 빈칸 행 | TY 를 지운 행 = 사람이 예외 처리한 행 → '이미 있음' 으로 보고 다시 넣지 않는다 |
| 예외 | ① 코드 상단 `EXCLUDE_URLS` — 따옴표·쉼표 없이 **한 줄에 URL 하나** (`#` 줄은 주석), 정규화 후 완전일치 ② pending xlsx 의 `exclude` 시트 — A=규칙(부분일치, `re:` 로 시작하면 정규식) · B=메모. 둘 다 csv 는 안 고친다 |
| 쓰기 | **Excel COM 으로 셀에 직접** 쓰고 전체 재계산 → 저장 → 다시 읽어 검증. openpyxl 재저장을 하지 않아 동적 배열 수식(UNIQUE/FILTER)이 남는다. Excel 이 호출을 거부하면(`RPC_E_CALL_REJECTED`) 5초 간격 5번까지 재시도 |
| 추가할 게 없으면 | 워크북을 열지 않는다 |
| 사용 중일 때 | 잠금 파일 `~$…` 있음 / 읽기 전용으로 열림 / 저장·검증 실패 → 추가하려던 목록만 csv 옆 `urls_pending_raw_url.xlsx`(시트 `pending`, A=This/Last Year · **B=site_code · C=url** · D=added_at · E=reason · F=created_at)로 저장. 항상 같은 이름·최신 1개만 덮어쓰고(`pending` 시트만 교체 — `exclude` 시트는 보존), 반영할 게 없으면 헤더만 남긴 빈 파일로 둔다 |
| 로그 / 종료코드 | 같은 폴더 `sync_urls_to_raw_url_sheet_last.log` (매번 덮어쓰기). 0 = 반영·추가 없음·읽기 실패 SKIP, 2 = 미반영(pending 저장), 1 = 예외 |

- pending xlsx 를 워크북에서 외부 참조로 읽게 해 두면(예: `MASTER` URL 칸이 RAW 시트에 없을 때 `pending!B:C` 로 대체) 반영 전에도 URL 이 보인다. 그렇게 연결했다면 **파일 삭제·시트명·B/C 열 위치 변경 금지**.
- 웹 Excel / 공동 편집으로 열려 있으면 잠금 파일이 안 생겨 사용 중을 감지 못 할 수 있다 (저장 후 검증에서 누락되면 pending 으로 남는다).
- 같은 워크북을 쓰는 `campaign_schedule_update`(:04) · 읽는 `campaign_export_master_schedule`(:10) 과 안 겹치게 :14 에 건다 ([`create_schtasks_v2.txt`](create_schtasks_v2.txt)).

```bash
python sync_urls_to_raw_url_sheet.py --dry-run   # 추가 대상만 출력
python sync_urls_to_raw_url_sheet.py             # 반영
```

## 예시 워크북

`26_Schedule(Auto)_example.xlsx` 는 반영 대상 워크북의 구조를 보여주는 예시다.

- 11개 시트, 컬럼 배치와 서식이 실제와 같고 **변경 셀 노란 음영도 그대로** 들어있다.
- **수식이 제거된 값 스냅샷**이다. 원본은 1만 개가 넘는 수식으로 시트끼리 얽혀 있는데,
  예시는 계산 결과만 남겨 열어보기만 해도 구조가 보이도록 했다.
- 회사·법인·국가·사이트코드·날짜·비고는 마스킹돼 있다. 토큰 단위 **일관 치환**이라
  시트 간 사이트코드 매칭은 예시에서도 그대로 성립하고, 날짜는 전체를 같은 폭으로 옮겨
  **기간 길이와 선후관계가 보존**된다.
- `update_schedule_summary.py` 의 `TARGET_SHEET` 가 가리키는 `고객법인일정파일` 시트가
  붙여넣기 대상이다.

## 실행

```bash
python check_mail_attachment_byname.py
python update_schedule_summary.py
```

무인 실행은 `pythonw.exe` 로 작업 스케줄러에 등록한다 (창이 뜨지 않는다).
등록 명령어와 분 단위 시각 배치는 [`create_schtasks_v2.txt`](create_schtasks_v2.txt).

## 의존성

```bash
pip install pywin32 openpyxl
```

`win32com` 을 쓰므로 **Outlook 데스크톱 앱과 Excel 이 설치된 Windows** 에서만 돈다.
클래식 Outlook 이 설치돼 있으면 화면에서 새 Outlook 을 써도 된다 (새 Outlook 은 COM 미지원이라 스크립트는 창 없는 클래식 `OUTLOOK.EXE` 를 띄워 쓴다). 연결 전 응답을 확인하고(`OUTLOOK_PROBE_TIMEOUT_SEC`), 멈춰 있으면 창 없는 `OUTLOOK.EXE` 만 재시작해 다시 시도한다 (2026-12-09).

## 앞 세대 도구

`check_mail_attachment.py`(제목 기준 첨부 감지)와 `update_schedule.py`(요약 정제 단계 없음)는
일정 파일이 처음부터 `일정` 시트 형태로 오는 캠페인에서 쓴다. 가이드는 [`update_schedule.md`](update_schedule.md).

- `update_schedule.py` 도 재실행 판정은 정제판과 같다 — 마커가 아니라 **워크북에 실제로 저장된 내용**을 대조한다.
- 소스 일정표에서 법인 여러 곳이 한 칸(`O`)을 세로 병합으로 공유하면 병합된 모든 행에 값을 채워 읽는다 (`FILL_MERGED_COLS`).

## 관련

메일을 찾아서 한 번 받아오는 도구(`mail_search_to_msg.py`)와 받은 `.msg` 요약(`summarize_msgs.py`)은
[`mail_search`](https://github.com/jjonghyunn/mail_search) repo 에 있다.

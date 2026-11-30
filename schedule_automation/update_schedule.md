# update_schedule.py · check_mail_attachment.py  
<sub>2026-11-12  Jonghyun Park w/ Claude</sub>  

## 개요
캠페인 법인별 일정 파일을 자동으로 Auto 정제 파일에 붙여넣는 스크립트.

메일함 감시 → 첨부 자동 저장 → 일정 시트 정제 → Auto 워크북 반영 → 변경 셀 음영까지가 한 묶음이다.

## 파일 구성

| 파일 | 역할 |
|---|---|
| `check_mail_attachment.py` | **메일 제목** 키워드로 첨부 감지 (제목이 안 맞으면 첨부파일명 키워드로 보조 감지) |
| `update_schedule.py` | 최신 소스 선택 → Auto 워크북 반영 → 변경 셀 음영 → 강제 재계산 (쓰기는 전부 Excel COM) |
| `restore_dynamic_arrays.py` | openpyxl 저장으로 CSE 배열로 바뀐 동적 배열 수식을 다시 동적 배열로 되돌리는 1회용 복구 도구 (아래 "동적 배열 수식 보존") |
| `create_schtasks_v2.txt` | 작업 스케줄러 등록 명령어 모음 (감시 변형·정제판 기준 — 이 문서의 두 스크립트는 아래 "작업 스케줄러 등록" 명령을 쓴다) |

> 이 문서는 일정 자동화의 **앞 세대** 도구 2개를 다룬다 — 제목 기준 첨부 감지와, 요약 정제 단계가 없는
> 워크북 반영 스크립트. 첨부파일명·수신기간 등 조건이 다른 감시 변형과 요약 시트 자동 정제판,
> 반영 대상 워크북 예시는 같은 폴더에 있다 — [`README.md`](README.md) 참고.


> 📄 정제 대상 Auto 파일의 시트 구조 상세: [`26_Schedule_separate(Auto).md`](<26_Schedule_separate(Auto).md>) (한글판: [`26_Schedule_separate(Auto)-kr.md`](<26_Schedule_separate(Auto)-kr.md>))

## 동작 순서
1. `1.고객 법인 일정 파일/` 폴더에서 최신 파일 자동 선택 (아래 "최신 파일 선택 기준"). 폴더가 비어 있으면 에러 대신 `[SKIP]` 으로 끝난다 — 캠페인 초반 메일 도착 전 상태
2. 소스 파일 첫 번째 시트 **B3:K** 값 읽기 (범위는 스크립트 상단 `SRC_MIN_ROW` / `SRC_MIN_COL` / `SRC_MAX_COL`)
   - 헤더가 `Note` 인 칼럼은 위치와 무관하게 타겟 **J열**로 옮기고, 밀려난 칼럼(Days 등)은 오른쪽으로 민다 (`NOTE_HEADER` / `NOTE_TARGET_COL`) — 고객이 Days 칼럼을 끼워 넣어 Note 가 J → K 로 밀려도 Auto 쪽 위치가 유지된다
   - `FILL_MERGED_COLS`(기본 E열 Participation) 열에서 **세로로 병합된 셀**은 병합된 모든 행에 같은 값을 채워 읽는다 —
     법인 여러 곳이 `O` 한 칸을 공유하는 일정표에서 아래쪽 법인이 빈칸으로 들어가던 문제 방지
3. **Auto 파일에 그 결과가 실제로 저장돼 있는지 확인** → 이미 반영돼 있으면 `[SKIP]` 으로 종료 (아래 "재실행 판정")
4. Excel COM(`DispatchEx`)으로 Auto 파일을 열어 `고객법인일정파일` 시트 **B2:K999** 값·음영 클리어 후 **B2**부터 값 붙여넣기 (범위는 `TGT_*` 상수)
   - 파일이 다른 곳에서 열려 있어 **읽기 전용으로 열리면 `[SKIP]`** — 다음 정기 실행에서 다시 시도한다
   - 대상 영역과 겹치는 **병합셀은 클리어 전에 자동 해제**
   - 값은 2차원 배열로 한 번에 쓴다. **문자열은 앞에 `'` 를 붙여 텍스트로 유지** — 안 붙이면 `2026-11-16`, `11/16 (sign posting)` 같은 텍스트를 Excel 이 날짜·숫자로 바꿔 버린다.
     날짜 값은 Excel 일련번호로 넣고 그 셀만 `YYYY-MM-DD` 서식 (pywin32 는 `datetime` 을 넣으면 시간대 보정으로 9시간 밀린다)
     1900-03-01 이전 날짜는 Excel 1900년 윤년 버그만큼 1 을 빼서 넣는다 — 날짜 서식이 걸린 주차 숫자(45)가 1900-02-14 로 읽혀 46 으로 쓰이고 저장 직후 검증이 매번 실패하던 문제
   - 쓰는 동안은 계산을 수동으로 두고(`xlCalculationManual`) 저장 전에 자동으로 되돌린다 — 수식이 많은 Auto 에서 매 셀 재계산으로 COM 호출이 거부되는 것을 막는다
   - 소스가 B2B/B2C 2세트(B~N)로 확장된 일정표라면 `SRC_MAX_COL=14` / `TGT_MAX_COL=14` 로 바꾸고 `COMPARE` 에 `{8: 10, 10: 12}` 를 추가 (스크립트 상단 주석 참고)
5. 같은 시트 **D1** 에 소스 파일명 기록 (어느 원본에서 왔는지 추적용)
6. 이전 소스 파일과 비교해 변경된 셀에 노란 음영 표시
7. 같은 Excel 에서 `CalculateFull()` → 재계산된 상태로 저장 (4~7 이 한 번의 COM 세션)
   - `wb_com.Close()` 는 `try/except TypeError` 로 감싸져 있다 — `%TEMP%\gen_py\<파이썬버전>\` 타입라이브러리 캐시가 없으면(파이썬을 새로 깔면 비어 있음) win32com 이 **지연 바인딩**으로 동작해 `wb_com.Close` **속성 접근만으로 COM 메서드가 실행**되고 `True` 가 반환된다 → 이어지는 `()` 가 `TypeError: 'bool' object is not callable`. 그 시점엔 저장·닫기가 이미 끝났지만 **다음 줄인 마커 기록이 안 돼서** 다음 실행이 같은 소스를 재처리한다. `%TEMP%` 캐시는 디스크 정리로 언제든 사라지므로 gen_py 재생성이 아니라 코드로 막는다.
   - `wb_com.Save()` 도 같은 지연 바인딩에서 `TypeError: 'bool' object is not callable` 로 죽는다 (2026-10-20) — 저장은 이미 끝난 뒤라 함께 무시한다.
   - `excel.CalculateFull()` 은 방금 연 Excel 이 바쁘면 `RPC_E_CALL_REJECTED`(피호출자가 호출을 거부) 로 튕긴다 → `COM_RETRIES` 회, `COM_RETRY_WAIT_SEC` 초 간격으로 재시도한다.
   - 파일을 연 직후엔 `Worksheets.Count` 같은 재시도 없는 호출도 같은 이유로 거부된다 → 열고 나서 `excel.Ready` 가 될 때까지 기다리고(`_wait_excel_ready`), 시트 수 조회도 재시도로 감쌌다.
   - 같은 이유로 `excel.Quit()` 도 `try/except (TypeError, AttributeError)` 로 감싼다 — 지연 바인딩에서 `AttributeError: Excel.Application.Quit` 로 죽어 저장 후 재검증·마커 기록이 건너뛰어진 사례가 있다.
   - Excel 은 `DispatchEx` 로 **전용 인스턴스**를 띄운다. `Dispatch` 는 사용자가 열어 둔 Excel 에 붙을 수 있어, 그 창을 숨기거나 `Quit` 로 닫아 버릴 위험이 있다.
8. 저장 직후 Auto 파일을 다시 읽어 검증 → **통과했을 때만** 마커 파일에 소스 파일명·mtime 기록

### 재실행 판정

마커 파일이 아니라 **Auto 파일에 실제로 저장된 내용**으로 판정한다 (`target_is_saved()`).

| 확인 | 내용 |
|---|---|
| D1 스탬프 | `고객법인일정파일` 시트 D1 의 소스 파일명이 지금 소스와 같은지 |
| 붙여넣기 값 | B2 부터 소스에서 읽은 값과 셀 단위로 같은지 (날짜는 date 로, 문자열은 앞뒤 공백·줄바꿈을 맞춰 비교) |
| 잔재 행 | 붙여넣은 마지막 행 아래 ~ `TGT_MAX_ROW` 에 옛 데이터가 남아 있지 않은지 |

- 하나라도 어긋나면 `[갱신 필요] <사유>` 를 찍고 다시 붙여넣는다. 마커가 '처리 완료'였다면 `[경고]` 도 같이 찍힌다.
- 종전(마커만 비교)에는 저장 뒤 Auto 파일이 Excel·OneDrive 에 의해 되돌려지거나 붙여넣기가 어긋난 채 남으면 계속 SKIP 됐다.
- 내용이 같아도 다시 붙여넣으려면 `python update_schedule.py --force`.
- 마커 파일은 기록·경고용으로만 남는다. 지워도 판정에 영향이 없다.

### 동적 배열 수식 보존 (2026-11-02)

예전에는 4~6단계를 openpyxl 로 쓰고 저장했다. openpyxl 은 **동적 배열 메타데이터(셀의 `cm="1"` + `xl/metadata.xml`)를 버린다** —
그래서 저장할 때마다 Auto 의 `FILTER` / `SORT` / `LET` / `HSTACK` 수식이 **고정 범위 CSE 배열**(`{=...}`)로 바뀌고,
펼침 범위가 달라지면 `#VALUE!` · `#N/A` 가 났다 (수식을 지웠다 다시 넣으면 고쳐지지만 다음 회차에 또 깨짐).

- 지금은 **쓰기 전체를 Excel COM 으로** 하므로 Excel 이 직접 저장해 동적 배열이 그대로 남는다. openpyxl 은 읽기(소스·재검증)에만 쓴다.
- 이미 깨진 Auto 는 `restore_dynamic_arrays.py` 로 1회 복구한다 — 앵커 셀마다 `Formula2` 를 읽어 `CurrentArray` 를 지우고 다시 넣는다.
  ```bash
  python restore_dynamic_arrays.py                                  # dry-run: 앵커 상태만 출력
  python restore_dynamic_arrays.py --apply                          # 복구 후 저장 (전/후 오류 셀 수 출력)
  python restore_dynamic_arrays.py --reference <정상 xlsx> --apply  # 정상 파일의 cm="1" 셀을 앵커로 사용
  python restore_dynamic_arrays.py --anchors "api용!B5,Appendix_URL!B10" --target <xlsx> --apply
  python restore_dynamic_arrays.py --all                            # 파일 안 배열 수식 전부 대상 (dry-run)
  python restore_dynamic_arrays.py --all --apply                    # 값이 그대로인 앵커만 동적 배열로 바꾼다
  ```
  앵커는 워크북마다 다르다. 수기로 고친 정상본이 있으면 `--reference` 가 가장 확실하다. 실행 전 Auto 사본을 백업해 둘 것.
  정상본이 없거나 시트명에 콤마가 있으면 `--all` 을 쓴다. 변환 전후 값이 달라지거나 새 오류가 생긴 앵커는 원래 배열로 되돌리고 목록을 출력한다. 앵커가 많으면 10분 넘게 걸릴 수 있다.

## 최신 파일 선택 기준
파일명에서 아래 정렬 키를 추출하고, 가장 큰 튜플을 가진 파일을 최신으로 판단:

```python
(doc_date, hhmm, ver_float, ver_int, mail_date)
```

### 수신일시 prefix — `yymmdd_hhmm_` 로 시작 (최우선)

감시 스크립트 변형 중에는 첨부를 **항상** `yymmdd_hhmm_<원본명>` 으로 저장하는 것이 있다. 이 prefix 가 있으면
**그것만으로** 최신을 판정한다 (원본명 안의 날짜·버전은 보지 않음). 8자리로 맞춰 두어 prefix 없는 A형 파일과도 같은 축에서 비교된다.

| 패턴 | 예시 | 정렬 키 |
|---|---|---|
| `yymmdd_hhmm_<원본명>` | `260930_1953_···일정_0930` | `(20260930, 1953, 0, 0, 0)` |

아래 A형·B형은 prefix 없는 파일(같은 이름 재수신 시에만 suffix 를 붙이는 감시 스크립트, 수동 저장 등)에 적용된다.

### A형 — 8자리 날짜(YYYYMMDD) 포함

| 패턴 | 예시 | 정렬 키 |
|---|---|---|
| `YYYYMMDD_HHMM[_YYMMDD[_HHMM]]` | `20260415_1543_260417` | `(20260415, 1543, 0, 0, 2604170000)` |
| `YYYYMMDD_vN[_YYMMDD[_HHMM]]`   | `20260421_v2`          | `(20260421, 0, 0, 2, 0)`             |
| `YYYYMMDD_YYMMDD[_HHMM]`        | `20260401_260406`      | `(20260401, 0, 0, 0, 2604060000)`    |
| `YYYYMMDD`                      | `20260421`             | `(20260421, 0, 0, 0, 0)`             |

**메일 수신일시(마지막 성분)**: `check_mail_attachment.py` 가 같은 파일명 재수신 시 붙이는 suffix.
`_YYMMDD` → `_YYMMDD_HHMM` 로 확장됐고, 키에서는 `YYMMDD × 10000 + HHMM` 정수로 합쳐 비교.

```
···20260421_v1_260722       → (20260421, 0, 0, 1, 2607220000)   시각 없는 옛 파일
···20260421_v1_260722_1432  → (20260421, 0, 0, 1, 2607221432)
···20260421_v1_260722_1840  → (20260421, 0, 0, 1, 2607221840)  ← 최신
```

확장 전에는 뒤 `_HHMM` 을 무시해 같은 날 두 번 온 파일이 **동점**이 됐고, 최신 판정이 파일 나열 순서에 좌우됐음.
옛 `_YYMMDD` 형식은 그대로 파싱되므로 이미 저장된 파일의 재정렬 문제 없음.

전체 예시 (오름차순 정렬):
```
···20260401_260406.xlsx       → (20260401, 0, 0, 0, 2604060000)
···20260407_v2_260408.xlsx    → (20260407, 0, 0, 2, 2604080000)
···20260409_260409.xlsx       → (20260409, 0, 0, 0, 2604090000)
···20260409_v1_260409.xlsx    → (20260409, 0, 0, 1, 2604090000)
···20260409_v2_260409.xlsx    → (20260409, 0, 0, 2, 2604090000)
···20260409_v2_260414.xlsx    → (20260409, 0, 0, 2, 2604140000)
···20260415_1543.xlsx         → (20260415, 1543, 0, 0, 0)
···20260415_1543_260417.xlsx  → (20260415, 1543, 0, 0, 2604170000)
···20260420_0906.xlsx         → (20260420, 906, 0, 0, 0)
···20260421.xlsx              → (20260421, 0, 0, 0, 0)
···20260421_v2.xlsx           → (20260421, 0, 0, 2, 0)  ← 최신
```

### B형 — 6자리 날짜(YYMMDD) + 소수점 버전

| 키 | 정규식 | 예시 | 파싱 결과 |
|---|---|---|---|
| `date6`   | `(?<!\d)\d{6}(?!\d)` | `_260325`  | `260325` |
| `version` | `_v(\d+\.\d+)`        | `_v0.441`  | `0.441`  |
| `suffix`  | `_(\d{1,5})$`         | `_2` (끝)  | `2`      |

> **주의**: 끝번호 정규식 `_(\d{1,5})$` 이 메일 suffix 의 시각(`_1432`)을 버전 끝번호로 오인하므로,
> 끝의 `_YYMMDD_HHMM`(날짜+시각이 **둘 다** 있는 형태 = 스크립트가 붙인 것)을 먼저 떼어낸 뒤 판정한다.
> 날짜만 있는 `_YYMMDD` 는 문서날짜일 수 있어 떼지 않음.

```
_v0.44_260319   → (260319, 0, 0.44, 0, 0)
_v0.48_260420   → (260420, 0, 0.48, 0, 0)
_v0.49_260420   → (260420, 0, 0.49, 0, 0)  ← 최신
```

## 값 변환 규칙
| 소스 셀 타입 | 변환 결과 |
|---|---|
| `datetime` | `date` 객체 (number_format: `YYYY-MM-DD`) |
| WEEKNUM 수식 결과 (정수) | `W01` 형식 문자열 |
| 나머지 | 그대로 |

## 전후 비교 음영 표시
- 매칭 기준: **C열 (Subs)**
- 비교 대상: **E열** (Participation), **F열** (Start at), **H열** (End at)
- 이전 파일 없으면 스킵
- 매 실행마다 기존 음영 초기화 후 재적용

## 파일 경로
| 구분 | 경로 |
|---|---|
| 소스 폴더 | `02. SCHEDULE/1.고객 법인 일정 파일/` |
| 업데이트 대상 | `02. SCHEDULE/*Auto*.xlsx` (자동 탐색). 폴더에 Auto 파일이 여러 개면 `AUTO_FILE_NAME` 에 파일명을 박아 고정 |
| 마커 파일 | `BASE/schedule_last_source.txt` — `파일명\|mtime` 형식으로 저장 (Auto 파일과 같은 폴더에 두어 프로젝트별 독립 관리. 다른 캠페인으로 fork 시 BASE만 교체하면 마커도 따라감). **기록·경고용** — SKIP 판정은 Auto 파일 내용으로 한다 |

## 실행 방법
```bash
python update_schedule.py
python update_schedule.py --force   # 판정과 무관하게 다시 붙여넣기

# 테스트: 운영 Auto 대신 사본에 쓴다 (마커는 기록하지 않음)
python update_schedule.py --target "C:\path\to\copy(Auto).xlsx" --force
# 최신 대신 특정 회차 소스로 (파일명 앞부분) — --target 과 같이 쓴다
python update_schedule.py --target "C:\path\to\copy(Auto).xlsx" --source 261102_1431 --force
```

## 스케줄 작업
- 작업 이름: `cmp_schedule_update`
- 실행 주기: 20분마다
- 시작: 10:00
- 기간: ~ 2026-05-15 (예시 — `/ed` 는 캠페인 종료일이므로 실제 값으로 교체)
- 조건: 로그온 중일 때만 실행 (`/it`)
- 배터리: 배터리 전원에서도 실행 (schtasks 등록 후 PowerShell 추가 설정 필요 → 아래 참고)

## 작업 스케줄러 등록

Python 스크립트를 작업 스케줄러에 직접 등록. bat/vbs 래퍼 불필요.

> 💡 **창 없이 실행하려면 `pythonw.exe` 사용**  
> `python.exe`는 콘솔 앱이라 실행 시 cmd 창이 팝업됨.  
> `pythonw.exe`(같은 경로에 있음)를 대신 쓰면 창이 전혀 뜨지 않음.  
> 단, stdout/stderr 출력이 버려지므로 로그가 필요하면 스크립트 내에서 파일로 기록해야 함.

> ⚠️ `/tr` 경로에 공백이 있으면 schtasks가 경로를 잘라 오류 발생 (0x80070005).  
> python.exe 경로와 py 파일 경로를 각각 `\"...\"` 로 감싸야 공백이 포함된 경로도 처리 가능.

### CLI 등록 명령어

```bat
schtasks /create /tn cmp_mail_check ^
  /tr "\"C:\Python3xx\pythonw.exe\" \"C:\Users\user_name\OneDrive - company_name\user_id\...\check_mail_attachment.py\"" ^
  /sc minute /mo 20 /st 09:55 /ed 2026/05/15 /it /f

schtasks /create /tn cmp_schedule_update ^
  /tr "\"C:\Python3xx\pythonw.exe\" \"C:\Users\user_name\OneDrive - company_name\user_id\...\update_schedule.py\"" ^
  /sc minute /mo 20 /st 10:00 /ed 2026/05/15 /it /f
```

같은 폴더의 `create_schtasks_v2.txt` 는 감시 변형·정제판 기준 명령어 모음이다 (형식은 동일).

| 옵션 | 설명 |
|---|---|
| `/sc minute /mo 20` | 20분마다 실행 |
| `/st 09:55 / 10:00` | 각 스크립트 시작 시각 |
| `/it` | 로그온 중일 때만 실행 |
| `/f` | 동일 이름 작업 덮어쓰기 |

### 배터리 모드 허용 (등록 후 추가 실행)

`schtasks`는 배터리 조건을 직접 지정할 수 없으므로, 등록 후 아래 명령어를 별도로 실행.

**[권장] PowerShell 창에서 직접 실행** — 래퍼 없이 한 줄, 빠름:

```powershell
$names = 'cmp_mail_check','cmp_schedule_update'; foreach ($n in $names) { $t = Get-ScheduledTask -TaskName $n; $t.Settings.DisallowStartIfOnBatteries = $false; $t.Settings.StopIfGoingOnBatteries = $false; Set-ScheduledTask -InputObject $t }
```

또는 가독성 버전:

```powershell
$names = 'cmp_mail_check', 'cmp_schedule_update'
foreach ($n in $names) {
    $t = Get-ScheduledTask -TaskName $n
    $t.Settings.DisallowStartIfOnBatteries = $false
    $t.Settings.StopIfGoingOnBatteries = $false
    Set-ScheduledTask -InputObject $t
}
```

**[cmd/bat에서 실행할 때만] `powershell -Command` 래퍼 사용**:

```bat
powershell -Command "$names = 'cmp_mail_check','cmp_schedule_update'; foreach ($n in $names) { $t = Get-ScheduledTask -TaskName $n; $t.Settings.DisallowStartIfOnBatteries = $false; $t.Settings.StopIfGoingOnBatteries = $false; Set-ScheduledTask -InputObject $t }"
```

⚠ **PowerShell 창에서 래퍼 형태를 쓰지 말 것** — 바깥 PS가 `$names`, `$n`, `$t`를 자기 변수로 먼저 치환(빈 값)해버려 `foreach 뒤에 변수 이름이 없습니다` 오류가 발생합니다.

### Python 경로 확인

```bat
where pythonw
:: 예) C:\Python314\pythonw.exe
```

### GUI 등록

1. `taskschd.msc` 실행
2. **작업 만들기** → 일반 탭: 이름 입력, "사용자가 로그온할 때만 실행" 선택
3. **트리거** 탭 → 새로 만들기 → 반복 주기 설정
4. **동작** 탭 → 새로 만들기:
   - 프로그램/스크립트: `C:\Python3xx\pythonw.exe` (창 없이 실행; 일반 python.exe 쓰면 cmd 창 팝업됨)
   - 인수 추가: `"C:\Users\user_name\OneDrive - company_name\...\update_schedule.py"`
5. **조건** 탭 → 전원 섹션 → **"AC 전원이 연결된 경우에만 작업 시작" 체크 해제**

## check_mail_attachment.py

Outlook 수신함을 폴링해 일정 파일 첨부를 자동으로 로컬에 저장하는 스크립트.  
`update_schedule.py`와 쌍으로 작업 스케줄러에 등록해 주기적으로 실행합니다.  
새 소스 파일이 도착하면 다음 `update_schedule.py` 실행 시 자동 반영됩니다.

### 동작 순서

1. `win32com.client`로 Outlook 접근 — 기본 프로필이 아니라 **`STORE_NAME` 과 이름이 일치하는 메일함(store)** 을 찾아 그 받은편지함을 연다. 공유 메일함을 쓰므로 실행 전 스크립트 상단 `STORE_NAME` 을 본인 환경의 메일함 이름으로 반드시 교체할 것 (못 찾으면 그대로 종료)
2. 제목 필터 조건에 맞는 메일만 선별 (스크립트 상단 `SUBJECT_KEYS` 참고)
   - 제목이 안 맞아도 **첨부파일명**에 `ATTACHMENT_NAME_KEYS` 가 모두 들어 있으면 그 첨부만 저장한다 — 일정 파일이 다른 현황 메일 FW 에 붙어 오는 경우 대비. `[]` 면 끈다
3. 처리 이력(`campaign_mail_processed_ids.txt`)에 없는 메일만 처리
4. `.xlsx` 첨부파일을 지정 폴더에 저장 (첨부파일명으로 걸린 메일은 키가 든 첨부만)
5. 처리한 메일의 EntryID를 이력 파일에 추가

### 실행 방법

```bash
python check_mail_attachment.py
```

작업 스케줄러 등록 방법은 위의 **작업 스케줄러 등록** 섹션 참고 (`cmp_mail_check` 작업).

### 재처리 방지 (EntryID 마커)

처리 완료한 메일의 `EntryID`를 마커 파일에 기록해, 다음 실행 시 동일 메일을 건너뜀.

```
C:\Users\user_name\Documents\campaign_mail_processed_ids.txt
```

- 파일이 없으면 자동 생성
- 새 첨부파일이 저장되거나 이미 처리된 것으로 간주된 경우에만 EntryID 기록

### 저장 파일명 — 수신일시 prefix (2026-10-12 변경)

첨부파일은 항상 **수신일시(`yymmdd_hhmm_`)를 앞에 붙여** 저장한다. 같은 이름의 첨부가 다시 와도 수신 시각으로 구분된다.

```
첨부 원본명: [앞부분]···20260409_v2.xlsx
저장 파일명: 260414_1432_[앞부분]···20260409_v2.xlsx  (4월 14일 14:32 수신)
```

- `update_schedule.py` 는 이 prefix 가 있으면 **그것만으로** 최신 파일을 판정한다 (원본명 안의 날짜·버전은 보지 않음) — 위 "최신 파일 선택 기준 › 수신일시 prefix".
- 같은 수신일시 + 같은 이름의 파일이 이미 있으면 같은 메일 재처리로 보고 저장 없이 스킵 (EntryID 는 기록).
- 열 수 없는 첨부(xlsx 인데 zip 구조가 아님 - DRM 암호화, 손상)는 저장 폴더 아래 `BLOCKED_SUBFOLDER`(기본 `_열수없음_DRM`)로 따로 저장한다 (EntryID 는 기록). 소스 폴더에 두면 `update_schedule.py` 가 최신 소스로 집어 `BadZipFile` 로 멈추기 때문이다. 직전 정상 파일이 계속 최신 소스로 남는다.
- 종전(~2026-10-01)에는 첨부명 그대로 저장하고 **같은 이름이 이미 있을 때만** 뒤에 `_yymmdd_HHMM` 을 붙였다. 그 방식으로 이미 저장된 파일은 `update_schedule.py` 가 suffix 로 계속 파싱하므로 재정렬 문제 없음.

### 수신일 하한 (`RECEIVED_FROM`)

받은 날짜가 `RECEIVED_FROM`(당일 포함) 이전인 메일은 건너뛴다. 지난 캠페인 폴더를 복사해 새 캠페인을 시작할 때
같은 제목 키워드의 옛 메일을 다시 집어오지 않도록 캠페인 시작일을 넣는다. `None` 이면 전체 메일 대상.

### MAX_PATH 우회

저장 경로가 Windows 260자 제한을 초과하면 `att.SaveAsFile()` 오류 발생.  
임시 파일에 먼저 저장 후 `shutil.move()`로 이동하는 방식으로 우회.

> 레지스트리 설정(`LongPathsEnabled = 1`)도 병행 적용 필요 → [`enable_long_path.md`](enable_long_path.md) 참고


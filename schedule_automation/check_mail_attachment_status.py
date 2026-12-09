"""
check_mail_attachment_status.py
2026-12-09  Jonghyun Park w/ Claude  - Outlook 연결 전 응답 확인 (_outlook_app). 창 없는 OUTLOOK.EXE 가 멈췄으면 그것만 재시작 후 재시도 (클래식, 새 Outlook 공통)
2026-11-30  Jonghyun Park w/ Claude  - 열 수 없는 엑셀 첨부(zip 이 아님, 예: DRM 암호화)는 저장 폴더 아래 BLOCKED_SUBFOLDER 로 따로 저장
                                       (일정 반영 스크립트가 최신 소스로 집어 BadZipFile 로 멈추지 않게, EntryID 는 처리됨으로 기록)
(이전 이력은 git history 참조 — 헤더에는 최근 2개만 남긴다)

team_name mailbox 받은편함에서 ATTACHMENT_KEYS 조건에 맞는 xlsx/xlsm 첨부파일을 감지해 저장.
- 이미 처리한 메일은 EntryID로 기록해 재처리 방지
- 저장명 앞에 수신일시(yymmdd_hhmm_) 를 붙여 저장 (같은 이름이 다시 와도 수신 시각으로 구분)
- SaveAsFile은 MAX_PATH 제한으로 임시폴더에 저장 후 shutil.move로 이동
"""

import win32com.client
import shutil
import tempfile
import zipfile
from pathlib import Path
from datetime import datetime, date

SAVE_FOLDER  = Path(
    r"C:\Users\user_name\OneDrive - company_name"
    r"\Project_team_name - 1 company_name - 02 part_name"
    r"\part_name\2026\# CAMPAIGN_PROJECTS\03. CAMPAIGN NAME"
    r"\02. SCHEDULE\2.Status"
)
STORE_NAME   = "team_name mailbox"
ATTACHMENT_KEYS = ["Status", "campaign name"]  # 첨부파일명에 모두 포함되어야 통과 (소문자 매칭)
ALLOWED_EXTS    = (".xlsx", ".xlsm")        # 저장할 첨부 확장자 (소문자 튜플) — 매크로 포함 xlsm 으로 오는 경우도 받는다
MARKER_FILE     = SAVE_FOLDER / "_processed_ids.txt"
# 열 수 없는 첨부(xlsx/xlsm/xlsb 인데 zip 구조가 아님 - DRM 암호화, 손상)를 옮겨 둘 저장 폴더 하위 폴더.
# 하위 폴더라 일정 반영 스크립트의 소스 검색(저장 폴더 바로 아래)에 잡히지 않는다.
BLOCKED_SUBFOLDER = "_열수없음_DRM"
# 받은 날짜가 이 날짜 이상인 메일만 처리 — **이 날짜 당일 포함** (예: 9/29 → 9/29 받은 메일부터). None = 전체
# 지난 캠페인 폴더를 복사해 새 캠페인을 시작할 때, 같은 키워드의 옛 메일을 다시 집어오지 않게 캠페인 시작일을 넣는다.
RECEIVED_FROM = date(2026, 1, 1)

# ── 열 수 없는 첨부 차단 ──────────────────────────────────────
# ── Outlook 연결 (2026-12-09) ─────────────────────────────────
# 화면에서 쓰는 새 Outlook(olk.exe)은 COM 을 지원하지 않아, 이 스크립트는 창 없는 클래식
# OUTLOOK.EXE(-Embedding)를 백그라운드로 띄워 쓴다. 이게 멈추면 Dispatch 가 끝없이 기다리므로
# 별도 프로세스로 먼저 응답을 확인하고, 시간 안에 답이 없으면 창 없는 OUTLOOK.EXE 만 종료 후 재시도한다.
# 클래식 Outlook 만 쓰는 PC 에서도 그대로 동작한다 (응답 확인이 바로 통과).
OUTLOOK_PROBE_TIMEOUT_SEC = 180     # 응답 확인 대기 (다른 스크립트의 긴 검색과 겹쳐도 오판하지 않게 넉넉히)
OUTLOOK_RESTART_WAIT_SEC = 15       # 종료 후 다시 띄우기 전 대기


def _outlook_app():
    import subprocess, sys as _sys, time as _time, win32com.client as _w
    exe = _sys.executable
    if exe.lower().endswith("pythonw.exe"):
        exe = exe[:-len("pythonw.exe")] + "python.exe"
    probe = ('import win32com.client as w; '
             'print(w.Dispatch("Outlook.Application").GetNamespace("MAPI").GetDefaultFolder(6).Name)')
    for attempt in (1, 2):
        try:
            r = subprocess.run([exe, "-c", probe], timeout=OUTLOOK_PROBE_TIMEOUT_SEC,
                               capture_output=True, creationflags=0x08000000)
            if r.returncode == 0 and r.stdout.strip():
                return _w.Dispatch("Outlook.Application")
            reason = "오류: " + r.stderr.decode("utf-8", "replace").strip()[-200:]
        except subprocess.TimeoutExpired:
            reason = f"{OUTLOOK_PROBE_TIMEOUT_SEC}초 응답 없음"
        print(f"⚠ Outlook 확인 실패 ({attempt}회차, {reason}) → 창 없는 OUTLOOK.EXE 재시작")
        ps = ("Get-CimInstance Win32_Process -Filter \"Name='OUTLOOK.EXE'\" | "
              "Where-Object { $_.CommandLine -match '-Embedding' } | "
              "ForEach-Object { Stop-Process -Id $_.ProcessId -Force }")
        subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                       capture_output=True, timeout=60, creationflags=0x08000000)
        _time.sleep(OUTLOOK_RESTART_WAIT_SEC)
    raise RuntimeError("Outlook 연결 실패: 창 없는 OUTLOOK.EXE 를 재시작해도 응답 없음")


def block_if_unreadable(tmp_path: Path, dest: Path, name: str, dry_run: bool = False) -> bool:
    """엑셀 첨부(xlsx/xlsm/xlsb)는 zip 이어야 한다. 아니면(DRM 암호화, 손상) dest 폴더 아래
    BLOCKED_SUBFOLDER 로 옮기고 True. 소스 폴더에 두면 읽는 쪽이 최신 소스로 집어 BadZipFile 로 멈춘다."""
    if zipfile.is_zipfile(tmp_path):
        return False
    with tmp_path.open("rb") as f:
        head = f.read(40).decode("ascii", "replace").strip()
    blocked_dest = dest.parent / BLOCKED_SUBFOLDER / dest.name
    if dry_run:
        tmp_path.unlink(missing_ok=True)
        print(f"[차단 예정] 열 수 없는 파일 {name} → {BLOCKED_SUBFOLDER}\\{dest.name} / 머리: {head!r}")
    else:
        blocked_dest.parent.mkdir(exist_ok=True)
        shutil.move(str(tmp_path), str(blocked_dest))
        print(f"[차단] 열 수 없는 파일 {name} → {BLOCKED_SUBFOLDER}\\{dest.name} / 머리: {head!r}")
    return True


# ── 긴 경로 존재 확인 (\\?\ 접두사 사용) ──────────────────────
def long_path_exists(p: Path) -> bool:
    lp = Path("\\\\?\\" + str(p.resolve()))
    return lp.exists()

# ── 처리된 EntryID 로드 ───────────────────────────────────────
if MARKER_FILE.exists():
    processed_ids = set(MARKER_FILE.read_text(encoding="utf-8").splitlines())
else:
    processed_ids = set()

# ── Outlook 연결 ──────────────────────────────────────────────
outlook = _outlook_app()
ns      = outlook.GetNamespace("MAPI")

target_store = None
for store in ns.Stores:
    if STORE_NAME.lower() in store.DisplayName.lower():
        target_store = store
        break

if target_store is None:
    raise RuntimeError(f"메일함을 찾을 수 없습니다: {STORE_NAME}")

inbox = target_store.GetDefaultFolder(6)  # 6 = 받은편함
print(f"[메일함] {target_store.DisplayName} / 받은편함 ({inbox.Items.Count}개)")

# ── 메일 순회 ────────────────────────────────────────────────
saved = 0
blocked = 0
skipped = 0
new_ids = []

for mail in inbox.Items:
    try:
        entry_id = mail.EntryID
    except Exception:
        continue

    if RECEIVED_FROM:
        try:
            rt = mail.ReceivedTime
        except Exception:
            continue                # 받은 날짜가 없는 항목(초안 등)은 건너뜀
        if date(rt.year, rt.month, rt.day) < RECEIVED_FROM:
            continue

    if entry_id in processed_ids:
        skipped += 1
        continue

    mail_saved = False
    received = datetime.strftime(mail.ReceivedTime, "%y%m%d_%H%M")

    for att in mail.Attachments:
        name = att.FileName
        if not name.lower().endswith(ALLOWED_EXTS):
            continue
        if ATTACHMENT_KEYS and not all(k.lower() in name.lower() for k in ATTACHMENT_KEYS):
            continue

        # 저장명 = 수신일시(yymmdd_hhmm_) + 원본 첨부명 — 같은 이름이 다시 와도 수신 시각으로 구분된다
        suffix = Path(name).suffix
        dest   = SAVE_FOLDER / f"{received}_{Path(name).stem}{suffix}"

        # 같은 수신일시 + 같은 이름이 이미 있음 = 같은 메일 재처리 → 스킵
        if long_path_exists(dest):
            print(f"[스킵] 이미 처리됨: {dest.name}")
            skipped += 1
            mail_saved = True   # 이미 저장된 것으로 간주 → EntryID 기록
            continue

        # 임시폴더 저장 후 이동
        with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as tmp:
            tmp_path = Path(tmp.name)
        att.SaveAsFile(str(tmp_path))
        if block_if_unreadable(tmp_path, dest, name):
            blocked += 1
            mail_saved = True   # 같은 메일을 매번 다시 받지 않게 EntryID 기록
            continue
        shutil.move(str(tmp_path), str(dest))
        print(f"[저장] {name} → {dest.name}")

        saved += 1
        mail_saved = True

    if mail_saved:
        new_ids.append(entry_id)

# ── 처리된 EntryID 저장 ───────────────────────────────────────
if new_ids:
    with MARKER_FILE.open("a", encoding="utf-8") as f:
        f.write("\n".join(new_ids) + "\n")

print(f"\n완료 - 저장 {saved}개 / 차단 {blocked}개 / 스킵 {skipped}개")

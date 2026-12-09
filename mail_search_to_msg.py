"""
mail_search_to_msg.py
2026-07-28  Jonghyun Park w/ Claude
updated: 2026-12-09  - Outlook 연결 전 응답 확인 (_outlook_app). 창 없는 OUTLOOK.EXE 가 멈췄으면 그것만 재시작 후 재시도 (클래식, 새 Outlook 공통)
updated: 2026-11-19  - .msg 본문 맨 위에 보낸/받은 시각 안내 줄 추가 옵션 (ADD_TIME_NOTE) - 웹 미리보기가 시각을 UTC 로만 보여 주는 것 보완
(이전 버전 이력은 git history / GitHub Releases 참조 - 헤더에는 최근 2개 항목만 남긴다)

STORE_NAMES 에 지정한 메일함(들)에서 키워드 매칭되는 메일을 .msg + 첨부파일로 다운로드.

검색 대상:
  - 제목(Subject) 또는 본문(Body) 부분일치 (대소문자 무관)
  - KEYWORDS 리스트 — 어느 하나라도 포함되면 매칭 (OR)

저장 위치 (.msg 와 첨부 모두 같은 폴더):
  C:\\Users\\<user>\\Downloads\\mail_search_<YYMMDD>\\

저장 파일명:
  - 메일:   <YYMMDD_HHMM>_<safe subject>.msg
  - 첨부:   <YYMMDD_HHMM>_<원본 첨부 파일명>
  → 같은 메일에서 나온 .msg + 첨부가 날짜 prefix로 묶여 정렬됨.

같은 날짜 폴더에서 키워드 바꿔가며 재실행 가능:
  - 메일 dedup: InternetMessageID(msgid:) 우선 / EntryID(entry:) fallback 을
                _processed_entry_ids.txt 에 기록 → 재실행 시 같은 메일 skip.
                msgid 는 store 교차 공통이라 여러 메일함·아카이브를 함께 봐도 중복 저장 안 됨
  - 첨부 dedup: SAVE_DIR 안의 기존 첨부파일명에서 원본명 추출하여 set 구성
                → 다른 메일이 매칭됐어도 같은 원본명 첨부는 skip
  - 강제 재저장: _processed_entry_ids.txt 삭제 + 기존 첨부파일들도 삭제 후 실행

사용:
  스크립트 상단 ── 설정 ── 섹션에서 KEYWORDS 등을 바꾼 뒤 실행.
    python mail_search_to_msg.py
"""

import re
import shutil
import tempfile
import win32com.client
from pathlib import Path
from datetime import datetime, date

# ── 설정 ────────────────────────────────────────────────────────
# 검색할 키워드 (제목/본문 대상) — 리스트 안 어느 하나라도 포함되면 매칭 (그룹 내부는 OR, 대소문자 무관)
KEYWORDS = [
    "campaign_name",
    # "ai",
    # "추가 키워드 ...",
]

# 발신자(보낸사람) 키워드 (이름/이메일 대상) — 그룹 내부는 OR. 여기 넣으면 "그 사람이 보낸 메일" 을 찾는다.
SENDER_KEYWORDS = [
    # "hong",              # 발신자 이름/이메일에 'hong' 포함
    # "@example.com",
]

# 위 두 그룹(KEYWORDS=제목/본문, SENDER_KEYWORDS=발신자)을 어떻게 결합할지.
#   "OR"  → 제목/본문 매칭  또는  발신자 매칭 (둘 중 하나만 맞아도 저장)
#   "AND" → 제목/본문 매칭  그리고  발신자 매칭 (둘 다 맞아야 저장)
# ※ 한쪽 그룹을 비워두면(예: SENDER_KEYWORDS=[]) MATCH_LOGIC 과 무관하게 나머지 한쪽으로만 검색.
# ※ 값의 대소문자는 상관없음 — "or"/"OR"/"Or", "and"/"AND" 다 동일하게 인식.
MATCH_LOGIC = "OR"

# 받은 날짜가 이 날짜 이상인 메일만 처리 (그 전 옛 메일 제외).
#   None            → 기간 제한 없음(전체)  ← 기본
#   date(2026,1,1)  → 2026년 이후만
RECEIVED_FROM = None

# Outlook 메일함 이름들 (DisplayName 부분 일치). 여러 개 박으면 다 검색.
# 같은 메일이 여러 메일함에 동시 수신된 경우 — InternetMessageID 로 dedup 되어 한 번만 저장 (아래 참고).
STORE_NAMES = [
    "team_name",
    # "your.email@example.com",
]

# 온라인 보관(아카이브) store 도 함께 검색? (디폴트 True — 개인 mailbox + 그 아카이브 둘 다)
#   개인 mailbox 의 오래된 메일은 '온라인 보관 - <이메일>' 아카이브로 이동돼 있어,
#   기본으로 아카이브까지 봐야 옛 메일이 누락되지 않는다. False 면 개인 mailbox 만.
INCLUDE_ARCHIVE = True
# 공용 폴더(Public Folders) store 는 검색에서 제외 (개인 mailbox 와 이름이 substring 으로 겹쳐 오매칭 방지)
SKIP_PUBLIC_FOLDERS = True

# ── 검색 범위 (폴더) ───────────────────────────────────────────
# 메일함 전체(모든 폴더)를 검색?
#   True  → store 루트부터 모든 폴더(받은편지함·보낸편지함·모든 하위폴더 등)를 뒤진다.
#           아래 FOLDER_NAME / RECURSE_SUBFOLDERS 는 무시됨. (일정·연락처 등 비메일 항목은 자동 제외)
#   False → 아래 FOLDER_NAME + RECURSE_SUBFOLDERS 조합으로 범위를 좁힌다. (기본)
SEARCH_WHOLE_STORE = False

# (SEARCH_WHOLE_STORE=False 일 때만 적용) 검색을 "시작"할 폴더.
#   None       → 받은편지함(Inbox)부터
#   "폴더이름"  → store 루트 바로 아래에서 그 이름의 폴더부터
FOLDER_NAME = None

# (SEARCH_WHOLE_STORE=False 일 때만 적용) 시작 폴더의 하위 폴더까지 내려갈지?
#   False → 시작 폴더 "최상위만" (하위폴더는 안 봄)
#   True  → 시작 폴더 + 그 아래 모든 하위폴더
RECURSE_SUBFOLDERS = False

# ── 매칭 대상·방식 ─────────────────────────────────────────────
# 본문(Body)도 검색? False면 제목(Subject)만 — 빠름 / True면 제목+본문
SEARCH_BODY = True

# 단어 단위(whole-word) 매칭?
#   True  → 단어 경계(\b) 사용. 'ai'가 'email' 안에서는 매칭 안 됨. 단 다른 글자에 붙은
#           (예: 'abcXY') 키워드는 매칭 안 되니 주의.
#   False → 단순 포함(substring). 붙어있는 키워드도 잡힘 (짧은 키워드 과매칭 주의).
WHOLE_WORD = True

# 매칭 메일의 첨부파일도 같은 폴더에 저장? (.msg 파일과 같은 위치)
SAVE_ATTACHMENTS = True

# 서명·인라인 이미지(image001.png 등) 자동 skip? — Outlook 자동 생성 이름 패턴 매칭
SKIP_INLINE_IMAGES = True

# .msg 본문 맨 위에 "보낸/받은 시각" 안내 줄을 추가? (이 PC 시간대 기준)
#   OneDrive/Teams 웹 미리보기는 .msg 의 보낸 시각을 UTC 로만 보여 줘서, 현지 시각을 글자로 같이 적어 둔다.
#   원본 메일에 없는 줄이라 문구에 "자동 추가" 임을 밝힌다. 메일함의 메일은 바꾸지 않고 저장되는 .msg 만 바뀐다.
#   False 면 원본 그대로 저장. (HTML/일반 텍스트 메일만 적용, RTF 메일은 원본 그대로)
ADD_TIME_NOTE = False
TIME_NOTE_TZ = "KST"   # 안내 줄에 적을 시간대 이름 (PC 시간대와 맞출 것)
# 안내 줄 문구. 앞부분(TIME_NOTE_MARK)은 중복 추가 방지에 쓰이고, summarize_msgs.py 의 AUTO_NOTE_MARK 와 같아야 요약에서 빠진다.
TIME_NOTE_MARK = "[자동 추가] 보낸 시각"
TIME_NOTE_FMT = (TIME_NOTE_MARK + " ({tz}): {sent:%Y-%m-%d %H:%M} / 받은 시각 ({tz}): {recv:%Y-%m-%d %H:%M}"
                 " (원본 메일에 없는 줄, 저장 스크립트가 .msg 저장 시 추가)")

# 저장 파일 전체 경로 최대 길이 — 넘으면 제목 부분을 잘라 맞춘다.
# Windows MAX_PATH(260) 를 넘으면 SaveAs 가 실패하고, 탐색기·OneDrive 에서도 다루기 어렵다.
MAX_FULL_PATH = 250

# ── 자동 결정 ───────────────────────────────────────────────────
TODAY = datetime.now().strftime("%y%m%d")
SAVE_DIR = Path.home() / "Downloads" / f"mail_search_{TODAY}"

# 같은 날짜 폴더에서 키워드 바꿔가며 재실행해도 같은 메일 중복 저장 방지용
# 처리한 메일의 EntryID를 한 줄씩 기록. 강제 재저장 원하면 이 파일 삭제 후 실행.
PROCESSED_MARKER = SAVE_DIR / "_processed_entry_ids.txt"

# Outlook 상수
OL_FOLDER_INBOX = 6   # GetDefaultFolder
OL_CLASS_MAIL   = 43  # MailItem
OL_SAVE_AS_MSG  = 3   # SaveAs Type
OL_FORMAT_PLAIN = 1   # BodyFormat
OL_FORMAT_HTML  = 2   # BodyFormat
OL_DISCARD      = 1   # Close SaveMode
TIME_NOTE_STYLE = "font-size:10pt;color:#555;margin:0 0 8px 0"   # 안내 줄(HTML) 모양

# Outlook이 자동 생성하는 인라인 이미지 이름 패턴 (서명 등)
_INLINE_IMG_PAT = re.compile(r'^image\d+\.(png|jpg|jpeg|gif|bmp)$', re.IGNORECASE)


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


def add_time_note(item) -> bool:
    """열린 .msg 항목의 본문 맨 위에 시각 안내 줄을 넣는다. 넣었으면 True (이미 있거나 RTF 등이면 False)."""
    sent, recv = item.SentOn, item.ReceivedTime   # pywin32 가 이 PC 시간대 벽시계 값으로 돌려준다
    if sent.year > 4000 or recv.year > 4000:      # 보낸/받은 시각이 없는 항목 (Outlook 의 '없음' 값)
        return False
    note = TIME_NOTE_FMT.format(tz=TIME_NOTE_TZ, sent=sent, recv=recv)
    fmt = item.BodyFormat
    if fmt == OL_FORMAT_HTML:
        html = item.HTMLBody or ""
        if TIME_NOTE_MARK in html:
            return False
        tag = f'<p style="{TIME_NOTE_STYLE}">{note}</p>'
        m = re.search(r"<body[^>]*>", html, re.IGNORECASE)
        item.HTMLBody = html[:m.end()] + tag + html[m.end():] if m else tag + html
        return True
    if fmt == OL_FORMAT_PLAIN:
        body = item.Body or ""
        if TIME_NOTE_MARK in body:
            return False
        item.Body = note + "\r\n\r\n" + body
        return True
    return False


def save_msg(mail, path: str) -> None:
    """메일을 .msg 로 저장. ADD_TIME_NOTE 면 본문 맨 위에 시각 안내 줄을 넣은 .msg 로 저장한다.
    메일함의 메일은 건드리지 않는다 (임시 .msg 로 저장 → 그 파일을 열어 고친 뒤 다시 저장).
    안내 줄 추가가 실패하면 원본 그대로 저장."""
    if ADD_TIME_NOTE:
        tmp_dir = Path(tempfile.mkdtemp())
        item = None
        try:
            raw = str(tmp_dir / "o.msg")
            mail.SaveAs(raw, OL_SAVE_AS_MSG)
            item = mail.Session.OpenSharedItem(raw)
            if add_time_note(item):
                item.SaveAs(path, OL_SAVE_AS_MSG)
                return
        except Exception as e:
            print(f"      [시각 안내 줄 추가 실패 - 원본 그대로 저장] {e}")
        finally:
            if item is not None:
                try:
                    item.Close(OL_DISCARD)
                except Exception:
                    pass
            shutil.rmtree(tmp_dir, ignore_errors=True)
    mail.SaveAs(path, OL_SAVE_AS_MSG)


def safe_filename(name: str) -> str:
    """Windows 파일명 허용 문자만 남기고 길이 제한."""
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name or "")
    cleaned = cleaned.strip(". ")
    return cleaned[:150] or "no_subject"


def fit_name(save_dir: Path, prefix: str, title: str, ext: str) -> str:
    """'<prefix>_<title><ext>' 의 전체 경로가 MAX_FULL_PATH 를 넘지 않게 title 을 자른다.
    unique_path 의 ' (N)' suffix 여유 5자를 남긴다."""
    budget = MAX_FULL_PATH - len(str(save_dir)) - 1 - len(prefix) - 1 - len(ext) - 5
    title = title[:max(budget, 10)].rstrip(". ")
    return f"{prefix}_{title}{ext}"


def save_via_temp(save_fn, dest: Path) -> None:
    """MAX_PATH 우회 — 임시폴더에 짧은 이름으로 저장한 뒤 최종 경로로 이동."""
    tmp_dir = Path(tempfile.mkdtemp())
    tmp_path = tmp_dir / ("t" + dest.suffix)
    try:
        save_fn(str(tmp_path))
        shutil.move(str(tmp_path), "\\\\?\\" + str(dest.resolve()))
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def unique_path(save_dir: Path, base_name: str, seen: set) -> Path:
    """저장 폴더 내 중복 회피. 같은 이름이면 ' (2)', ' (3)' ... 부여 (확장자 보존)."""
    name = base_name
    counter = 1
    while name.lower() in seen or (save_dir / name).exists():
        counter += 1
        stem, dot, ext = base_name.rpartition('.')
        if dot:
            name = f"{stem} ({counter}).{ext}"
        else:
            name = f"{base_name} ({counter})"
    seen.add(name.lower())
    return save_dir / name


def load_processed_ids(marker_path: Path) -> set:
    """마커 파일에서 처리한 EntryID 집합 로드. 파일 없으면 빈 집합."""
    if not marker_path.exists():
        return set()
    with open(marker_path, encoding="utf-8") as f:
        return {line.strip() for line in f if line.strip()}


def append_processed_id(marker_path: Path, entry_id: str) -> None:
    """EntryID를 마커 파일에 1줄 append (즉시 flush — 중간 종료에도 안전)."""
    with open(marker_path, "a", encoding="utf-8") as f:
        f.write(entry_id + "\n")


# 저장된 첨부파일에서 <YYMMDD_HHMM>_ prefix와 (N) counter suffix 제거하여 원본명 추출
_DATE_PREFIX_PAT = re.compile(r"^\d{6}_\d{4}_(.+)$")
_COUNTER_SUFFIX_PAT = re.compile(r" \(\d+\)$")


def extract_attachment_original(filename: str) -> str | None:
    """저장된 첨부 파일명에서 원본 첨부 파일명 복원.
       '260415_0903_report (2).xlsx' → 'report.xlsx'
       prefix 매칭 안 되면 None.
    """
    p = Path(filename)
    m = _DATE_PREFIX_PAT.match(p.stem)
    if not m:
        return None
    original_stem = _COUNTER_SUFFIX_PAT.sub("", m.group(1))
    return original_stem + p.suffix


def scan_saved_attachments(save_dir: Path) -> set:
    """저장 폴더 내 기존 첨부파일들의 원본명 집합 (소문자) 반환.
       .msg 파일과 marker(_*) 파일은 제외.
    """
    if not save_dir.exists():
        return set()
    found = set()
    for f in save_dir.iterdir():
        if not f.is_file():
            continue
        if f.name.startswith("_"):
            continue
        if f.suffix.lower() == ".msg":
            continue
        original = extract_attachment_original(f.name)
        if original:
            found.add(original.lower())
    return found


def _compile_keyword_patterns(keywords):
    """keywords 리스트를 매칭용 검사 함수 리스트로 변환.
       WHOLE_WORD=True 이면 \\b 경계 regex 사용 — 'ai'가 'email' 안에서 매칭 안 됨.
       WHOLE_WORD=False 이면 단순 substring (lowercase) 매칭.
    """
    checkers = []
    for kw in keywords:
        if WHOLE_WORD:
            pat = re.compile(rf"\b{re.escape(kw)}\b", re.IGNORECASE)
            checkers.append(pat.search)
        else:
            kw_lower = kw.lower()
            checkers.append(lambda text, k=kw_lower: k in text)
    return checkers


_KEYWORD_CHECKERS = _compile_keyword_patterns(KEYWORDS)          # 제목/본문 검사
_SENDER_CHECKERS  = _compile_keyword_patterns(SENDER_KEYWORDS)   # 발신자 검사


def _hit(checkers, text: str) -> bool:
    t = text if WHOLE_WORD else text.lower()
    return any(check(t) for check in checkers)


def matches_keywords(subject: str, body: str, sender: str = "") -> bool:
    """KEYWORDS(제목/본문) 와 SENDER_KEYWORDS(발신자) 를 MATCH_LOGIC 으로 결합해 판정.
    - 한쪽 그룹이 비어있으면 나머지 한쪽으로만 판정 (MATCH_LOGIC 무시).
    - MATCH_LOGIC 대소문자 무관 ('and'/'AND', 'or'/'OR')."""
    content = subject + ("\n" + body if SEARCH_BODY else "")
    kw_hit = _hit(_KEYWORD_CHECKERS, content) if KEYWORDS else None
    sd_hit = _hit(_SENDER_CHECKERS, sender) if SENDER_KEYWORDS else None
    if not SENDER_KEYWORDS:          # 발신자 조건 없음 → 제목/본문만
        return bool(kw_hit)
    if not KEYWORDS:                 # 제목/본문 조건 없음 → 발신자만
        return bool(sd_hit)
    return (kw_hit and sd_hit) if MATCH_LOGIC.strip().upper() == "AND" else (kw_hit or sd_hit)


def iter_folders(root, recurse: bool):
    """폴더 + (옵션) 하위 폴더 재귀 yield."""
    yield root
    if recurse:
        for sub in root.Folders:
            yield from iter_folders(sub, True)


def _resolve_stores(ns, name: str) -> list:
    """name(부분일치)에 매칭되는 Outlook store 들을 반환 (개인 mailbox 우선, 아카이브는 맨 뒤).
    - SKIP_PUBLIC_FOLDERS 면 공용 폴더 store 제외
    - INCLUDE_ARCHIVE=False 면 온라인 보관(아카이브) store 제외 → 개인 mailbox 만
    - INCLUDE_ARCHIVE=True 면 개인 mailbox + 그 아카이브 둘 다 (온라인 보관 DisplayName 이
      개인 mailbox 이메일을 통째로 포함하므로 같은 name 으로 둘 다 잡힌다)
    DisplayName 정확일치 store 를 맨 앞에 둔다."""
    key = (name or "").lower()
    exact, mains, archives = [], [], []
    for store in ns.Stores:
        try:
            dn = store.DisplayName or ""
        except Exception:
            continue
        low = dn.lower()
        is_archive = ("온라인 보관" in low or "archive" in low)
        is_public = ("공용 폴더" in low or "public folders" in low)
        if is_public and SKIP_PUBLIC_FOLDERS:
            continue
        if is_archive and not INCLUDE_ARCHIVE:
            continue
        if key and key not in low:
            continue
        if low == key:
            exact.append(store)
        elif is_archive:
            archives.append(store)
        else:
            mains.append(store)
    return exact + mains + archives


def find_stores(ns, store_names: list[str]):
    """STORE_NAMES 각 이름을 _resolve_stores 로 확장(개인 mailbox + 아카이브 포함)해
    (DisplayName, store) 튜플 list 반환. StoreID 로 dedup — 같은 store 중복 방지."""
    results: list[tuple[str, object]] = []
    seen_ids: set[str] = set()
    for nm in store_names:
        matched = _resolve_stores(ns, nm)
        if not matched:
            print(f"  ⚠️ 메일함 못 찾음 — {nm!r}  (skip)")
            continue
        for s in matched:
            sid = getattr(s, "StoreID", None) or s.DisplayName
            if sid in seen_ids:
                continue
            seen_ids.add(sid)
            results.append((s.DisplayName, s))
    return results


# Outlook 의 PR_INTERNET_MESSAGE_ID — RFC 5322 Message-ID (globally unique 메일 식별자)
PR_INTERNET_MESSAGE_ID = "http://schemas.microsoft.com/mapi/proptag/0x1035001F"


def get_message_id(mail) -> str | None:
    """메일의 InternetMessageID 반환. 없거나 빈 값이면 None.
    같은 메일이 여러 store/folder 에 있어도 동일 → store 교차 dedup 의 핵심 키."""
    try:
        v = mail.PropertyAccessor.GetProperty(PR_INTERNET_MESSAGE_ID)
    except Exception:
        return None
    if not v:
        return None
    v = str(v).strip()
    return v or None


def find_folder(store, folder_name: str | None):
    """folder_name이 None이면 받은편함, 아니면 루트 하위에서 이름 일치 폴더."""
    if not folder_name:
        return store.GetDefaultFolder(OL_FOLDER_INBOX)
    root = store.GetRootFolder()
    for f in root.Folders:
        if f.Name == folder_name:
            return f
    raise RuntimeError(f"폴더를 찾을 수 없습니다: {folder_name}")


def _store_search_folders(store):
    """이 store 에서 검색할 폴더들을 yield.
    - SEARCH_WHOLE_STORE=True → 루트부터 모든 폴더(하위 포함). 비메일 폴더(일정·연락처 등)의
      항목은 검색 루프에서 mail.Class 로 걸러지므로 그냥 다 돌아도 안전.
    - False → FOLDER_NAME(None=받은편지함)에서 시작 + RECURSE_SUBFOLDERS 조합."""
    if SEARCH_WHOLE_STORE:
        try:
            root = store.GetRootFolder()
        except Exception as e:
            print(f"  ⚠ 메일함 '{getattr(store, 'DisplayName', '?')}' 루트 열기 실패 → skip ({e})")
            return
        for f in root.Folders:
            yield from iter_folders(f, True)   # 전체 = 항상 재귀
    else:
        try:
            base = find_folder(store, FOLDER_NAME)
        except Exception as e:
            print(f"  ⚠ 폴더 열기 실패 → skip ({e})")
            return
        yield from iter_folders(base, RECURSE_SUBFOLDERS)


def main():
    print(f"[키워드] 제목/본문 {KEYWORDS}  발신자 {SENDER_KEYWORDS}  결합={MATCH_LOGIC.upper()}")
    match_unit = "단어 경계(\\b)" if WHOLE_WORD else "substring(포함)"
    print(f"[매칭 단위] {match_unit}")
    print(f"[검색 범위] 제목{' + 본문' if SEARCH_BODY else ' (본문 미검색)'}"
          f"{' + 발신자' if SENDER_KEYWORDS else ''}"
          f"  |  폴더: {'메일함 전체' if SEARCH_WHOLE_STORE else ('받은편지함' if FOLDER_NAME is None else FOLDER_NAME) + ('+하위' if RECURSE_SUBFOLDERS else '만')}")
    print(f"[기간] {('받은날짜 ' + str(RECEIVED_FROM) + ' 이상') if RECEIVED_FROM else '전체'}")
    print(f"[메일함] {STORE_NAMES}")
    print(f"[저장]   {SAVE_DIR}")
    print()

    outlook = _outlook_app()
    ns = outlook.GetNamespace("MAPI")

    stores = find_stores(ns, STORE_NAMES)
    if not stores:
        raise RuntimeError(f"메일함 하나도 못 찾음: {STORE_NAMES}")
    print(f"[발견] {len(stores)} 메일함:")
    for nm, _ in stores:
        print(f"   - {nm}")
    print()

    SAVE_DIR.mkdir(parents=True, exist_ok=True)

    # dedup 마커 — InternetMessageID (msgid:...) 우선, EntryID (entry:...) fallback, legacy prefix-less entry 도 호환
    processed_ids = load_processed_ids(PROCESSED_MARKER)
    saved_att_originals = scan_saved_attachments(SAVE_DIR)
    print(f"[중복방지] 이미 처리한 메일 마커 {len(processed_ids):,}개 / 첨부 원본명 {len(saved_att_originals):,}개")
    print()

    saved = 0
    saved_atts = 0
    failed = 0
    failed_atts = 0
    skipped_inline = 0
    skipped_dup = 0
    skipped_att_dup = 0
    seen_names = set()

    for store_name, target_store in stores:
        print(f"\n=== 메일함: {store_name} ===")
        for folder in _store_search_folders(target_store):
            items = folder.Items
            try:
                items.Sort("[ReceivedTime]", True)  # 최신 순
            except Exception:
                pass

            total = items.Count
            print(f"▶ 폴더 '{folder.Name}' — {total}개 검색 중...")

            for idx, mail in enumerate(items, 1):
                if idx % 500 == 0:
                    print(f"    진행 {idx}/{total} (저장 {saved}, 실패 {failed})")
                try:
                    if mail.Class != OL_CLASS_MAIL:
                        continue
                    subject = mail.Subject or ""
                    body = mail.Body if SEARCH_BODY else ""
                    # 발신자 이름 + 이메일 (SENDER_KEYWORDS 검사용)
                    sender = ""
                    if SENDER_KEYWORDS:
                        sender = ((mail.SenderName or "") + " "
                                  + (getattr(mail, "SenderEmailAddress", "") or ""))
                    rt = mail.ReceivedTime if RECEIVED_FROM else None
                except Exception:
                    continue

                # 받은날짜 필터 — RECEIVED_FROM 이전 메일은 건너뜀 (None 이면 전체)
                if RECEIVED_FROM and rt is not None:
                    if date(rt.year, rt.month, rt.day) < RECEIVED_FROM:
                        continue

                if not matches_keywords(subject, body, sender):
                    continue

                # dedup 키 추출 — Message-ID (전 store 공통) 우선, EntryID (store local) fallback
                msg_id = get_message_id(mail)
                try:
                    entry_id = mail.EntryID
                except Exception:
                    entry_id = None

                # 이미 처리한 메일? msgid / entry / legacy entry (prefix 없음) 어느 하나라도 매칭이면 skip
                already = False
                if msg_id and f"msgid:{msg_id}" in processed_ids:
                    already = True
                elif entry_id and f"entry:{entry_id}" in processed_ids:
                    already = True
                elif entry_id and entry_id in processed_ids:
                    already = True   # legacy 마커 (prefix 없는 EntryID)
                if already:
                    skipped_dup += 1
                    continue

                # 파일명: <YYMMDD_HHMM>_<safe subject>.msg
                try:
                    received = mail.ReceivedTime
                    date_prefix = received.strftime("%y%m%d_%H%M")
                except Exception:
                    date_prefix = "unknown"

                msg_base = fit_name(SAVE_DIR, date_prefix, safe_filename(subject), ".msg")
                dest = unique_path(SAVE_DIR, msg_base, seen_names)
                try:
                    save_via_temp(lambda p: save_msg(mail, p), dest)
                    print(f"    [저장] {dest.name}")
                    saved += 1
                except Exception as e:
                    print(f"    [실패] {subject[:50]} → {e}")
                    failed += 1
                    continue  # .msg 저장 실패 시 첨부도 skip + 마커 미기록 (다음 실행에 재시도)

                # 첨부파일도 같은 폴더에 <YYMMDD_HHMM>_<원본명> 으로 저장
                if SAVE_ATTACHMENTS:
                    try:
                        atts = mail.Attachments
                    except Exception:
                        atts = None
                    if atts:
                        for att in atts:
                            try:
                                att_name = att.FileName or ""
                            except Exception:
                                continue
                            if not att_name:
                                continue
                            if SKIP_INLINE_IMAGES and _INLINE_IMG_PAT.match(att_name):
                                skipped_inline += 1
                                continue
                            # 첨부 원본명 dedup — 다른 메일에 같은 이름 첨부 있으면 skip
                            safe_att = safe_filename(att_name)
                            att_key = safe_att.lower()
                            if att_key in saved_att_originals:
                                skipped_att_dup += 1
                                continue
                            att_stem, att_dot, att_ext = safe_att.rpartition(".")
                            att_base = (fit_name(SAVE_DIR, date_prefix, att_stem, "." + att_ext) if att_dot
                                        else fit_name(SAVE_DIR, date_prefix, safe_att, ""))
                            att_dest = unique_path(SAVE_DIR, att_base, seen_names)
                            try:
                                save_via_temp(att.SaveAsFile, att_dest)
                                print(f"      [첨부] {att_dest.name}")
                                saved_atts += 1
                                saved_att_originals.add(att_key)
                            except Exception as e:
                                print(f"      [첨부실패] {att_name} → {e}")
                                failed_atts += 1

                # .msg 저장 성공 시 마커에 기록 — msgid (전 store 공통) + entry (store local fallback) 둘 다
                for key in (
                    f"msgid:{msg_id}" if msg_id else None,
                    f"entry:{entry_id}" if entry_id else None,
                ):
                    if key and key not in processed_ids:
                        processed_ids.add(key)
                        append_processed_id(PROCESSED_MARKER, key)

    print()
    print(f"완료 — .msg {saved}개 / 첨부 {saved_atts}개")
    print(f"  skip: 메일 중복 (msgid/entry) {skipped_dup} / 첨부 원본명 중복 {skipped_att_dup} / 인라인 이미지 {skipped_inline}")
    print(f"  실패: {failed + failed_atts}개")
    print(f"위치: {SAVE_DIR}")


if __name__ == "__main__":
    main()

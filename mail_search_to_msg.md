# mail_search_to_msg.py 가이드  
<sub>2026-12-09  Jonghyun Park w/ Claude</sub>  

`team_name` 메일함에서 키워드 매칭되는 메일을 `.msg` 파일 **+ 첨부파일**로 다운로드하는 스크립트.

검색 결과는 `~/Downloads/mail_search_<YYMMDD>/` 폴더에 일괄 저장. 메일과 첨부가 모두 같은 날짜 prefix(`YYMMDD_HHMM_`)로 시작해서 어느 첨부가 어느 메일에 속하는지 한눈에 보임.

---

## 동작 흐름

```
Outlook.Application (win32com)
    ↓
GetNamespace("MAPI")
    ↓
Stores 중 STORE_NAMES(부분 일치) 전부 선택  → team_name, (+아카이브)
    ↓
SAVE_DIR / _processed_entry_ids.txt 로드 (있으면) → processed_ids set
    ↓
SEARCH_WHOLE_STORE=True → store 루트부터 전 폴더
SEARCH_WHOLE_STORE=False → Inbox(받은편함) 또는 FOLDER_NAME 지정 폴더
    ↓
(옵션) 하위 폴더 재귀 순회
    ↓
각 메일에 대해 — RECEIVED_FROM 이 있으면 받은 날짜가 그 이상인지 먼저 확인
    ↓ 통과
[그룹 A] Subject + (옵션) Body lowercase 결합 → KEYWORDS 중 하나라도 매칭?
[그룹 B] 발신자 이름 + 이메일          → SENDER_KEYWORDS 중 하나라도 매칭?
  (각 그룹 내부는 OR, 대소문자 무관, WHOLE_WORD 시 단어경계)
    ↓
두 그룹을 MATCH_LOGIC 으로 결합 — "OR" = 둘 중 하나, "AND" = 둘 다
  ※ 한쪽 그룹이 비어 있으면 MATCH_LOGIC 무관하게 나머지 한쪽으로만 판정
    ↓ 매칭 시
msgid:<InternetMessageID> 또는 entry:<EntryID> 가 processed_ids 에 있으면
  → skip (이미 저장된 메일)
    ↓ 신규
MailItem.SaveAs(<임시폴더>, 3)  # 3 = olMSG → 최종 경로로 move (MAX_PATH 우회)
    ↓ (옵션) 첨부 저장
Attachment.SaveAsFile(<임시폴더>) → move — 인라인 이미지는 SKIP_INLINE_IMAGES 시 제외
    ↓
msgid:/entry: 키를 _processed_entry_ids.txt 에 append
    ↓
~/Downloads/mail_search_<YYMMDD>/
    ├─ <YYMMDD_HHMM>_<safe subject>.msg
    ├─ <YYMMDD_HHMM>_<원본 첨부 파일명>
    └─ _processed_entry_ids.txt    ← 재실행 시 중복 skip 마커
```

---

## 설정 (스크립트 상단)

| 변수 | 기본값 | 의미 |
|---|---|---|
| `KEYWORDS` | `["campaign_name"]` | **제목/본문** 검색 키워드 리스트. 어느 하나라도 포함되면 매칭 (OR). 대소문자 무관 |
| `SENDER_KEYWORDS` | `[]` | **발신자**(이름/이메일) 검색 키워드 리스트 (OR). 예: `["hong", "@example.com"]` → 그 사람이 보낸 메일. 비워두면 발신자 조건 미적용 |
| `MATCH_LOGIC` | `"OR"` | 위 두 그룹의 결합 방식. `"OR"` = 제목/본문 **또는** 발신자, `"AND"` = 둘 다. 값의 대소문자 무관. 한쪽 그룹이 비어 있으면 무시됨 |
| `RECEIVED_FROM` | `None` | 받은 날짜 하한. `None` = 기간 제한 없음. `date(2026,1,1)` 처럼 주면 그 이후 메일만 처리 |
| `STORE_NAMES` | `["team_name"]` | Outlook 메일함 DisplayName **리스트** (부분 일치). 여러 개 박으면 전부 검색 — 같은 메일이 여러 메일함에 동시 수신돼도 Message-ID 로 dedup 되어 1회만 저장 |
| `INCLUDE_ARCHIVE` | `True` | 온라인 보관(아카이브) store 도 함께 검색. 개인 mailbox 의 오래된 메일은 `온라인 보관 - <이메일>` 로 이동돼 있어 기본 True 여야 누락되지 않음 |
| `SKIP_PUBLIC_FOLDERS` | `True` | 공용 폴더(Public Folders) store 제외 — 개인 mailbox 와 이름이 substring 으로 겹쳐 오매칭되는 것 방지 |
| `SEARCH_WHOLE_STORE` | `False` | True면 store 루트부터 **모든 폴더**(받은편지함·보낸편지함·전 하위폴더)를 검색하고 **아래 `FOLDER_NAME`/`RECURSE_SUBFOLDERS` 는 무시됨**. 일정·연락처 등 비메일 항목은 자동 제외 |
| `FOLDER_NAME` | `None` | (`SEARCH_WHOLE_STORE=False` 일 때만) `None`이면 받은편함(Inbox). 다른 폴더 이름(예: `"매칭 메일"`) 지정 가능 |
| `RECURSE_SUBFOLDERS` | `False` | (`SEARCH_WHOLE_STORE=False` 일 때만) True면 시작 폴더의 하위 폴더까지 재귀 검색 |
| `SEARCH_BODY` | `True` | False면 제목만 검색 (수천 개 메일 처리 시 훨씬 빠름) |
| `WHOLE_WORD` | `True` | True면 단어 경계(`\b`) 매칭 — `"ai"`가 `email`/`available` 안에서 매칭 안 됨. False면 단순 substring (예전 동작) |
| `SAVE_ATTACHMENTS` | `True` | 매칭 메일의 첨부파일도 같은 폴더에 저장 |
| `SKIP_INLINE_IMAGES` | `True` | 서명·인라인 이미지(`image001.png` 등 Outlook 자동 생성 이름) 제외 |
| `MAX_FULL_PATH` | `250` | 저장 파일 **전체 경로** 최대 길이. 넘으면 제목 부분을 잘라 맞춤 (아래 "출력 파일명 규칙" 참고) |
| `ADD_TIME_NOTE` | `False` | `.msg` 본문 맨 위에 보낸/받은 시각(이 PC 시간대) 안내 줄을 추가. 웹 미리보기가 시각을 UTC 로만 보여 주는 것을 보완 (아래 "시각 안내 줄" 참고) |
| `TIME_NOTE_TZ` | `"KST"` | 안내 줄에 적을 시간대 이름. PC 시간대와 맞출 것 |
| `TIME_NOTE_MARK` / `TIME_NOTE_FMT` | `"[자동 추가] 보낸 시각"` … | 안내 줄 문구. 앞부분(MARK)은 중복 추가 방지에 쓰이고 `summarize_msgs.py` 의 `AUTO_NOTE_MARK` 와 같아야 함 |

> ⚠️ **짧은 키워드 주의**: 2~3글자 영문 키워드(`ai`, `kv` 등)는 `WHOLE_WORD=True` 권장. False로 두면 `email`, `available`, `again`, `details`, `main` 등 흔한 단어 안에 substring으로 잡혀 과매칭 발생.

---

## 실행

```bash
python mail_search_to_msg.py
```

매번 키워드 바뀌면 스크립트 상단 `KEYWORDS` 리스트 수정 후 실행.

---

## 같은 날짜 폴더에서 키워드 바꿔가며 재실행

두 단계 dedup 으로 중복 저장 방지:

### 1. 메일 dedup — `_processed_entry_ids.txt` 마커

처리한 메일의 식별 키를 한 줄씩 append 기록. 재실행 시 같은 키가 매칭되면 → 메일·첨부 모두 skip.

키는 **3단 구조**로 기록·조회된다:

| 우선순위 | 키 형식 | 성격 |
|---|---|---|
| 1 | `msgid:<InternetMessageID>` | **store 교차 공통** — 같은 메일이 여러 메일함(개인 + 공유 + 아카이브)에 동시 수신돼도 값이 동일 |
| 2 | `entry:<EntryID>` | store local fallback — Message-ID 가 없는 메일(내부 발신 등)용 |
| 3 | prefix 없는 EntryID | legacy 호환 — 이 기능 이전에 만들어진 옛 마커 파일도 그대로 인식 |

`STORE_NAMES` 에 여러 메일함을 넣거나 `INCLUDE_ARCHIVE=True` 로 아카이브까지 볼 때, **같은 메일이 중복 저장되지 않게 하는 핵심**이 1번 키다. (EntryID 는 store 마다 달라서 이 경우 dedup 이 안 됨)

### 2. 첨부 dedup — 폴더 내 기존 첨부파일 스캔

SAVE_DIR 의 기존 파일들에서 `<YYMMDD_HHMM>_` prefix와 `(N)` counter 제거하여 원본명 set 구성.  
**다른 메일**이 매칭됐어도 첨부 원본명이 set에 있으면 skip.

→ "여러 메일에 같은 첨부파일이 들어있는" 경우에도 첨부는 한 번만 저장됨.

### 동작 예시

```
1차 실행 (KEYWORDS=["A"]):
  메일 X (첨부: report.xlsx) 저장 → 260415_0903_<X 제목>.msg + 260415_0903_report.xlsx
  msgid:<X의 Message-ID> + entry:<X의 EntryID> → _processed_entry_ids.txt
  saved_att_originals: {"report.xlsx"}

2차 실행 (KEYWORDS=["B"], 같은 날):
  메일 X (다시 매칭됨) → msgid 매칭 → skip
  메일 Y (첨부: report.xlsx, 같은 파일명) → EntryID 신규지만 첨부 원본명 매칭 → 첨부만 skip
                                          → .msg는 저장됨
  메일 Z (첨부: notes.pdf) → 둘 다 신규 → 정상 저장
```

### 강제 재저장

`_processed_entry_ids.txt` 삭제 + 기존 첨부파일들 삭제 후 실행.

---

## 출력 파일명 규칙

```
메일:   <YYMMDD_HHMM>_<safe subject>.msg
첨부:   <YYMMDD_HHMM>_<원본 첨부 파일명>
```

- `YYMMDD_HHMM` — 메일 수신 시각 (`ReceivedTime`)
- `safe subject` — Windows 금지문자(`<>:"/\\|?*` + 제어문자) 모두 `_` 로 치환, 길이 150자 제한
- 첨부 원본명도 동일하게 sanitize (확장자 보존)
- **전체 경로가 `MAX_FULL_PATH`(250자)를 넘으면 제목 부분을 잘라 맞춤** — 회신이 쌓여 `RE_ RE_ FW_ …` 제목이 길어지면 Windows `MAX_PATH`(260자)를 넘어 `SaveAs` 가 실패하고, 실패한 메일은 마커가 안 남아 매번 재시도·재실패하며 **조용히 수집이 멎는다**. 저장 자체도 임시폴더에 짧은 이름으로 받은 뒤 `\\?\` 긴 경로로 move 하므로 깊은 OneDrive 폴더에서도 안전
- 동일 파일명 중복 시 `(2)`, `(3)` ... 자동 부여 (.msg + 첨부 모두 같은 seen_names 셋 공유)
- 메일 + 그 메일의 첨부가 모두 같은 prefix로 시작 → 폴더에서 이름순 정렬 시 자연스럽게 묶임

---

## 성능 팁

- 받은편함 수천 개 메일에서 본문(Body)까지 검색하면 **수십 초~수 분** 소요
- 빠른 검색이 필요하면 `SEARCH_BODY = False` 로 제목만 검색
- 폴더 정렬: `Items.Sort("[ReceivedTime]", True)` 최신 순
- 진행 표시: 500개마다 `진행 N/Total (저장 X, 실패 Y)` 출력

---

## 시각 안내 줄 (`ADD_TIME_NOTE`)

OneDrive/Teams 웹 미리보기는 `.msg` 의 보낸 시각을 UTC 로만 보여 준다. `.msg` 는 시각을 UTC 숫자로 저장하고, 미리보기가 그 숫자에 "UTC" 표기를 붙여 그리기 때문이다. 파일을 고쳐서 이 표기를 바꿀 수는 없어서, 현지 시각을 본문 맨 위에 글자로 적어 두는 옵션이다.

```
[자동 추가] 보낸 시각 (KST): 2026-11-13 15:19 / 받은 시각 (KST): 2026-11-13 21:58 (원본 메일에 없는 줄, 저장 스크립트가 .msg 저장 시 추가)
```

- 메일함의 메일은 바꾸지 않는다. 임시 `.msg` 로 저장한 뒤 그 파일을 Outlook 으로 열어 안내 줄을 넣고 다시 저장한다.
- 원본 메일에 없는 줄이므로 문구에 "자동 추가" 와 "저장 스크립트가 추가" 를 밝혀 둔다.
- 보낸/받은 시각 속성, 제목, 수발신, 첨부는 그대로다. Outlook 이 다시 저장하면서 텍스트판 본문의 링크 주소 표기(`<https://…>`)와 일부 숨은 헤더 속성은 빠진다 (HTML 본문의 링크는 유지).
- HTML, 일반 텍스트 메일에만 넣는다. RTF 메일이거나 추가에 실패하면 원본 그대로 저장한다.
- 시각은 이 PC 시간대 기준이고 `TIME_NOTE_TZ` 는 표기용 이름이다. PC 시간대와 맞게 둘 것.
- `summarize_msgs.py` 는 이 줄을 본문 미리보기와 액션 추출에서 뺀다 (`AUTO_NOTE_MARK` 가 `TIME_NOTE_MARK` 와 같아야 함).

---

## 주의사항

| 항목 | 내용 |
|---|---|
| Outlook 실행 필요 | `_outlook_app()` (win32com) — 클래식 Outlook 데스크톱 앱 설치/로그인 상태여야 함 |
| 새 Outlook | 클래식 Outlook 이 설치돼 있으면 화면에서 새 Outlook 을 써도 된다 (새 Outlook 은 COM 미지원이라 스크립트는 창 없는 클래식 `OUTLOOK.EXE` 를 띄워 쓴다). 연결 전 응답을 확인하고(`OUTLOOK_PROBE_TIMEOUT_SEC`), 멈춰 있으면 창 없는 `OUTLOOK.EXE` 만 재시작해 다시 시도한다 (2026-12-09) |
| 메일함 권한 | `STORE_NAMES` 의 각 이름이 본인 Outlook 프로필에 등록돼 있어야 `Stores`에서 찾힘 |
| 본문 인코딩 | `mail.Body`는 plain text. HTMLBody가 필요하면 별도 처리 |
| `.msg` 포맷 | Outlook 기본 메일 저장 포맷. 다른 OS / 클라이언트에선 열기 제한적 |
| 매칭 0개 | 폴더만 만들고 종료 (저장 0개) — 키워드 / 폴더 / 메일함 명 재확인 |
| `.msg` 안의 첨부 | `.msg` 자체에 첨부가 임베드되어 있음. 추가로 별도 첨부파일도 폴더에 저장됨 (`SAVE_ATTACHMENTS=True` 기본) |
| 인라인 이미지 | `image001.png` 형식의 자동 생성 이름은 `SKIP_INLINE_IMAGES=True` 일 때 자동 skip — 일반 첨부만 저장 |
| MailItem 외 항목 | `Class != 43` (회의·작업·연락처 등)은 자동 skip |

---

## 변경 이력

- **2026-04-30** (Jonghyun Park) — 초기 작성
- **2026-04-30** (Jonghyun Park) — 매칭 메일의 첨부파일도 같은 폴더에 저장하도록 추가 (`SAVE_ATTACHMENTS`, `SKIP_INLINE_IMAGES` 옵션). 첨부 파일명도 `<YYMMDD_HHMM>_<원본명>` prefix로 통일.
- **2026-04-30** (Jonghyun Park) — EntryID 기반 중복 방지 마커 (`_processed_entry_ids.txt`) 추가. 같은 날짜 폴더에서 키워드 바꿔가며 재실행 시 같은 메일 두 번 저장되지 않음.
- **2026-04-30** (Jonghyun Park) — 첨부 원본명 기반 dedup 추가. 서로 다른 메일에 같은 이름의 첨부가 들어있어도 첨부는 한 번만 저장. SAVE_DIR 의 기존 첨부 파일들에서 prefix·counter 제거하여 원본명 set 구성.
- **2026-04-30** (Jonghyun Park) — `WHOLE_WORD` 옵션 추가 (기본 True). 짧은 키워드(`ai`, `kv` 등)가 다른 단어 안에 substring으로 잡혀 과매칭되던 문제 해결. `\b` 정규식 경계로 단어 단위 매칭.
- **2026-07-28** (Jonghyun Park) — `STORE_NAME`(문자열) → **`STORE_NAMES`(리스트)** 로 변경. 여러 메일함을 한 번에 검색. `INCLUDE_ARCHIVE`(기본 True, 온라인 보관 store 포함) · `SKIP_PUBLIC_FOLDERS`(기본 True) 옵션 추가.
- **2026-07-28** (Jonghyun Park) — dedup 키를 **InternetMessageID(`msgid:`) 우선 / EntryID(`entry:`) fallback / prefix 없는 legacy EntryID 호환** 3단 구조로 확장. EntryID 는 store 마다 달라서, 같은 메일이 여러 메일함에 동시 수신되면 중복 저장되던 문제 해결.
- **2026-07-28** (Jonghyun Park) — `SEARCH_WHOLE_STORE` 옵션 추가 (기본 False). True 면 store 루트부터 전 폴더를 검색하고 `FOLDER_NAME`/`RECURSE_SUBFOLDERS` 는 무시됨.
- **2026-07-29** (Jonghyun Park) — **발신자 매칭 추가** — `SENDER_KEYWORDS`(발신자 이름/이메일 대상) + `MATCH_LOGIC`(제목·본문 그룹과 `"OR"`/`"AND"` 결합). "그 사람이 보낸 메일" 검색이 가능해짐. 함께 `RECEIVED_FROM`(받은 날짜 하한, 기본 `None`) 추가. 문서의 설정 표·동작 흐름을 이 3개 상수 기준으로 갱신.
- **2026-10-23** (Jonghyun Park) — **MAX_PATH 우회** — 임시폴더 `SaveAs` → move, 전체 경로를 `MAX_FULL_PATH`(250) 이내로 제목 자르기. 회신 체인 제목이 길어져 경로가 260자를 넘자 저장이 조용히 실패하던 문제 해결 (`mail_search_to_msg_onlymsg.py` 도 동일 적용).
- **2026-11-19** (Jonghyun Park) - **시각 안내 줄 추가 옵션** `ADD_TIME_NOTE` (기본 `False`). 웹 미리보기가 `.msg` 보낸 시각을 UTC 로만 보여 줘서, 본문 맨 위에 보낸/받은 시각(현지)을 글자로 적는다. 원본에 없는 줄임을 문구에 밝힘. 메일함 메일은 그대로 (`mail_search_to_msg_onlymsg.py` 도 동일 적용).

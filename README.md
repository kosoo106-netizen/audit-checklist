# 운항품질 오딧 체크리스트 (GitHub Pages 배포용)

기내에서 인터넷 없이 iPad·태블릿으로 오딧 체크리스트를 작성하고 Word 보고서로 저장하는 웹앱입니다.
한 번 열어 두면 이후에는 비행기 모드에서도 동작합니다.

## 1. GitHub에 올리기 (최초 1회, 약 5분)

1. github.com 로그인 → 오른쪽 위 **＋ → New repository**
   - Repository name: 예) `audit-checklist`
   - **Public** 선택 (무료 계정의 GitHub Pages는 Public 저장소에서만 됩니다)
   - **Create repository**
2. 저장소 화면에서 **uploading an existing file** (또는 Add file → Upload files) 클릭
3. 이 폴더의 파일을 **전부** 끌어다 놓기
   `index.html, sw.js, manifest.webmanifest, icon-192.png, icon-512.png, apple-touch-icon.png, .nojekyll, README.md`
   → **Commit changes**
   (`.nojekyll`이 숨김 파일이라 안 보이면 빼도 동작에는 문제없습니다)
4. **Settings → Pages**
   - Source: **Deploy from a branch**
   - Branch: **main**, 폴더 **/(root)** → **Save**
5. 1~2분 뒤 같은 화면 위쪽에 주소가 나타납니다.
   예) `https://<GitHub아이디>.github.io/audit-checklist/`

## 2. iPad에 설치 (오디터마다 1회)

1. **인터넷이 될 때** Safari로 위 주소 열기
2. 공유 버튼(□↑) → **홈 화면에 추가**
3. 홈 화면 아이콘으로 **한 번 실행** (이때 오프라인용으로 저장됩니다)
4. 확인: 비행기 모드를 켜고 아이콘으로 다시 열어 보기

## 3. 오디터·AUDIT NO. 목록 전달

GitHub에 올린 앱에는 **이름·심사 계획이 들어 있지 않습니다** (공개 주소이기 때문).
목록은 관리자가 내부 채널로 따로 보냅니다.

- 관리자: 심사 목록 → 관리자 설정 → **설정 텍스트 복사** (또는 설정 파일 내보내기) → 메일·메신저로 전송
- 오디터: 앱에서 심사 목록 → **붙여넣어 불러오기**(텍스트) 또는 **백업·설정 불러오기**(파일)
- 목록이 바뀌면 같은 방법으로 다시 보내면 됩니다. 작성 중인 심사 내용은 지워지지 않습니다.

## 4. 앱 업데이트

새 버전을 받으면 저장소에서 **Add file → Upload files**로 같은 이름 파일을 덮어써서 Commit 합니다.
iPad에서는 인터넷이 될 때 앱을 한 번 열었다가 닫고 다시 열면 새 버전이 적용됩니다.

## 주의

- GitHub Pages 주소는 **주소를 아는 누구나 열 수 있습니다.** 앱 안에는 보고서·체크리스트 양식(운항품질 통합 심사 보고서 / TEM 점검표, LCP·LIP·SIM Checker·SIM Instructor·Ground School·Simulator Service 체크리스트)이 들어 있으므로, 회사 양식이 외부에 공개되어도 되는지 확인 후 올리세요.
- 오디터가 작성한 심사 내용은 **각 iPad 안에만** 저장되며 GitHub로 전송되지 않습니다.
- Safari 데이터를 지우면 작성 내용도 지워질 수 있으니, 중요한 심사는 Word 저장 또는 **백업 파일 저장/데이터 복사**를 해 두세요.

## 체크리스트 양식 연결

오딧 종류와 양식의 기본 연결: LCP→LCP, LIP→LIP, SCP→SIM Checker, SIP→SIM Instructor, Ground School→Ground School, External Service Provider→Simulator Service (관리자 설정에서 변경 가능).

## 심사계획 엑셀 불러오기

**심사 목록**(또는 기본정보 화면)의 **심사계획 엑셀 불러오기**에서 계획관리 엑셀(.xlsx)을 선택하면 `심사대장` 시트의 심사번호 목록이 등록됩니다. 심사번호를 선택하면 심사일·노선·오디터·Auditee·기종이 채워지고, 편명은 `스케줄` 시트에서 후보가 1개일 때만 채워집니다.
파일은 기기 안에서만 읽으며 GitHub로 전송되지 않습니다. 계획이 바뀌면(심사번호는 실시일 순으로 다시 매겨질 수 있음) 새 파일을 다시 불러오세요. iPadOS 16.4 이상이 필요합니다.

## 심사 목록

앱을 열면 나오는 **심사 목록**(상단 버튼으로도 이동)에서 심사원 성명·상태·종류로 거르고, AUDIT NO.별 상태(미작성 / 작성 중 / Word 저장 완료)를 보고, 눌러서 그 번호의 기록을 열거나 새로 시작합니다. 백업·불러오기·관리자 설정은 리스트 화면의 **백업·설정**에 있습니다.

## Excel 저장

작성 화면 상단의 **Excel 저장**은 Word 보고서와 같은 기록을 .xlsx 파일(기본정보 / Checklist / 안전성과지표 / 요약·Finding)로 만듭니다.

**데이터 취합:** 심사 목록의 **전체 Excel 내보내기**는 화면 필터와 관계없이 모든 작성 기록을 모읍니다. TEM은 기록한 항목 1개 = 1행이며 열은 No. · 사번 · 이름 · 월 · 날짜 · Audit No. · 종류 · 대상 · 기종 · Flight Phase · Phase · Sec. · Subsec. · DA~IC · Comment 입니다. 그 밖의 체크리스트는 심사 1건 = 1행입니다.

## 구글 시트 연결

1. 계획 엑셀을 구글 드라이브에서 열고 **파일 → Google Sheets로 저장**합니다.
2. 그 시트에서 **확장 프로그램 → Apps Script**를 열고 `google-apps-script/Code.gs` 내용을 붙여넣어 저장합니다.
3. 함수 `setup`을 실행해 로그의 **연결 키**를 복사합니다.
4. **배포 → 새 배포 → 웹 앱** (실행 계정: 나, 액세스: 모든 사용자)으로 배포하고 **웹 앱 URL**을 복사합니다.
5. 앱의 **백업·설정 → 구글 시트 연결**에 URL과 키를 입력합니다.

심사 목록의 **시트에서 계획 받기**는 `심사대장`·`스케줄`을 읽고, **구글 시트로 보내기**는 작성 기록을 `TEM 취합` 등 취합 탭에 씁니다(같은 Audit No.는 교체). 연결한 뒤에는 **자동으로 갱신**됩니다(입력 후 몇 초 뒤 결과 전송, 계획 변경은 앱이 화면에 있을 때 1분마다 확인). 인터넷이 없으면 기기에 보관했다가 연결되면 보냅니다.
URL과 키를 아는 사람은 계획을 읽고 결과를 쓸 수 있으니 심사원에게만 전달하고, 유출되면 `resetKey`를 실행하세요.

**사번 자동 입력:** 계획 시트에 `심사원명부` 탭을 만들고 첫 줄에 `이름`, `사번`을 적으면, 계획을 불러올 때 심사원 사번이 채워집니다. 앞자리 0이 있으면 사번 열을 **일반 텍스트** 서식으로 두세요.

**사번:** 계획을 불러오면 `오디터별현황` 시트(또는 `심사원명부` 탭)의 사번 열을 읽어 심사원 이름에 맞는 사번을 채웁니다. 사번은 기기에만 저장되며 저장소에는 넣지 않습니다. 구글 시트 연결을 쓰는 경우 `Code.gs`를 새 내용으로 바꾸고 **배포 → 배포 관리 → 새 버전**으로 다시 배포하세요.

## Word 보고서 양식

TEM·LCP·LIP·SIM Instructor·Ground School·Simulator Service 의 **Word 저장**은 `AUDIT Report & Checklist` 원본 양식에 입력값을 채웁니다(보고서 칸은 앱의 **결과보고서** 탭). 양식이 개정되면 `python3 excel/tools/build_templates.py TEM=… LCP=… LIP=… SIP=… GS=… SVC=…` 로 다시 넣습니다. SIM Checker 는 양식이 없어 기존 형식입니다. iPadOS 16.4 이상이 필요합니다.

**디자인:** 화면 색과 로고는 TRINITY AIRWAYS 브랜드 가이드(Color System, Logo Usage)를 따릅니다. Word 저장 양식의 색은 원본 양식 그대로입니다.

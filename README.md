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

- GitHub Pages 주소는 **주소를 아는 누구나 열 수 있습니다.** 앱 안에는 보고서 양식(운항품질 통합 심사 보고서 / TEM 점검표)이 들어 있으므로, 회사 양식이 외부에 공개되어도 되는지 확인 후 올리세요.
- 오디터가 작성한 심사 내용은 **각 iPad 안에만** 저장되며 GitHub로 전송되지 않습니다.
- Safari 데이터를 지우면 작성 내용도 지워질 수 있으니, 중요한 심사는 Word 저장 또는 **백업 파일 저장/데이터 복사**를 해 두세요.

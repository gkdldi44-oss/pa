# 법무법인 재유 · 틱톡 상담 신청 페이지

틱톡 광고의 웹사이트 도착 주소로 쓰는 정적 페이지입니다. [참고 페이지](https://jungwan1.github.io/jw2/hoesaeng/)와 같은 구성이고, 30초 확인 계산기는 없습니다. 빌드 과정은 없습니다. 배포 위치는 `/jw2/pa/` 입니다.

## 파일

- `index.html` — 페이지, 스타일, 전송 스크립트
- `hero-office.jpg`, `sit-lawyer.jpg`, `story-*.jpg`, `yt-*.jpg` — `index.html`과 같은 폴더의 이미지. 원본과 같이 상대 경로입니다.

## 소유자가 넣을 값

1. `index.html`의 `SUBMIT_URL`에 구글 앱스 스크립트 웹 앱 주소를 넣습니다.
2. 틱톡 픽셀을 쓸 경우 `<head>` 주석의 `PIXEL_ID`를 바꾸고 주석을 해제합니다.
3. 네이버 톡톡 버튼을 쓰려면 `TALKTALK_URL`에 톡톡 주소를 넣습니다. 비어 있으면 버튼은 숨겨집니다.

`SUBMIT_URL`이 비어 있으면 데모 모드입니다. 시트에 저장하지 않고 접수 완료 화면만 보여 주며, 브라우저 개발자 도구 콘솔에 입력 내용을 출력합니다.

## 폼이 검사하는 것

접수는 아래만 확인합니다.

- 이름, 휴대폰 번호, 지역, 부채가 비어 있지 않은지
- 개인정보 수집·이용 동의에 체크했는지
- 버튼을 연달아 두 번 누르지 않았는지

번호 형식, 이름 글자, 같은 숫자 반복, 페이지에 머문 시간은 보지 않습니다. 문자 인증도 없습니다. 앞뒤 공백만 빼고, 입력한 내용 그대로 시트에 보냅니다. 유입은 항상 `tiktok`이고, 브라우저 사용자 에이전트도 함께 보냅니다.

## 구글 시트에 붙이기

스크립트는 스프레드시트 안의 앱스 스크립트(확장 프로그램으로 연 스크립트)로 배포해야 합니다. `리드` 시트가 없으면 새로 만들고, 첫 줄이 비어 있으면 머리글을 넣습니다.

머리글 순서: 타임스탬프, 이름, 휴대폰 번호, 지역, 부채, 유입, 사용자 에이전트

페이지는 `application/x-www-form-urlencoded`로 POST합니다. 앱스 스크립트는 CORS 헤더를 주지 않으므로 브라우저에서는 `mode: "no-cors"`로 보냅니다. 그래서 페이지는 응답 본문을 읽지 못하고, 요청을 보낸 뒤 접수 완료 화면을 보여 줍니다. 실제로 행이 생겼는지는 시트로 확인하세요.

### 1. 시트와 스크립트

1. 구글 계정으로 스프레드시트를 새로 만듭니다.
2. 상단 메뉴에서 **확장 프로그램 → Apps Script**를 엽니다.
3. 기본 `Code.gs` 내용을 모두 지우고, 아래 코드를 붙여 넣습니다.
4. 저장합니다.
5. 왼쪽 톱니바퀴 **프로젝트 설정**에서 시간대를 **(GMT+09:00) 서울**로 바꿉니다. 타임스탬프 문자열은 코드에서 서울 시간으로 이미 맞춥니다.

```javascript
function doPost(e) {
  var data = readBody_(e);
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (err) {
    // 잠금을 못 얻어도 접수는 남깁니다.
  }
  try {
    // 스프레드시트 > 확장 프로그램 > Apps Script 로 만든 스크립트용입니다.
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    // 단독 스크립트라면 위 줄을 아래로 바꾸세요.
    // var ss = SpreadsheetApp.openById("스프레드시트_ID");
    var sheet = ss.getSheetByName("리드");
    if (!sheet) sheet = ss.insertSheet("리드");
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["타임스탬프", "이름", "휴대폰 번호", "지역", "부채", "유입", "사용자 에이전트"]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 7).setFontWeight("bold");
    }
    sheet.appendRow([
      Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd HH:mm:ss"),
      data.name || "",
      data.phone || "",
      data.region || "",
      data.debt || "",
      data.source || "",
      data.userAgent || ""
    ]);
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput("ok");
}

function readBody_(e) {
  if (!e) return {};
  var raw = e.postData && e.postData.contents ? String(e.postData.contents) : "";
  if (raw) {
    try {
      var parsed = JSON.parse(raw);
      if (parsed && typeof parsed === "object") return parsed;
    } catch (err) {}
  }
  if (e.parameter && (e.parameter.name || e.parameter.phone || e.parameter.region || e.parameter.debt)) {
    return e.parameter;
  }
  if (raw.indexOf("=") !== -1) return parseForm_(raw);
  return e.parameter || {};
}

function parseForm_(raw) {
  var out = {};
  raw.split("&").forEach(function (pair) {
    if (!pair) return;
    var i = pair.indexOf("=");
    var key = decodeURIComponent((i < 0 ? pair : pair.slice(0, i)).replace(/\+/g, " "));
    var value = i < 0 ? "" : decodeURIComponent(pair.slice(i + 1).replace(/\+/g, " "));
    out[key] = value;
  });
  return out;
}
```

### 2. 웹 앱으로 배포

1. 오른쪽 위 **배포 → 새 배포**를 누릅니다.
2. 톱니바퀴에서 유형을 **웹 앱**으로 고릅니다.
3. 설명은 `틱톡 상담 신청`처럼 적습니다.
4. 실행 사용자는 **나**로 둡니다.
5. 액세스 권한은 **모든 사용자**로 고릅니다. 로그인하지 않은 방문자도 신청할 수 있어야 합니다.
6. **배포**를 누릅니다. 권한 창이 뜨면 본인 계정으로 허용합니다. "Google에서 확인하지 않은 앱"이라고 나오면 **고급**을 눌러 계속 진행합니다. 본인 시트로 보내는 스크립트입니다.
7. 나온 웹 앱 URL을 복사합니다. 주소는 `/exec`로 끝납니다.
8. 브라우저에서 그 주소를 열어 `ok`가 보이면 배포된 것입니다. 이 확인은 행을 추가하지 않습니다.

코드를 고친 뒤에는 **배포 → 배포 관리 → 연필 아이콘 → 버전: 새 버전 → 배포**로 같은 배포를 갱신합니다. 배포를 새로 추가하면 주소가 바뀔 수 있습니다. 주소를 유지하려면 기존 배포를 수정하세요.

### 3. 페이지에 주소 넣기

`index.html`에서 아래 줄을 찾습니다.

```javascript
var SUBMIT_URL = "";
```

따옴표 안에 웹 앱 주소를 넣습니다.

```javascript
var SUBMIT_URL = "https://script.google.com/macros/s/배포ID/exec";
```

페이지를 새로고침한 뒤 테스트 신청을 하고, 스프레드시트의 **리드** 탭에 한 줄이 생겼는지 확인합니다. 행이 없으면 배포 권한(모든 사용자)과 스크립트를 시트에서 열었는지를 다시 확인하세요.

## 배포 경로 `/jw2/pa/`

`index.html`과 같은 폴더의 이미지를 사이트 저장소의 `jw2/pa/`에 함께 둡니다. 예: `jw2/pa/index.html`, `jw2/pa/hero-office.jpg`.

경로는 `hero-office.jpg`처럼 상대 경로입니다. `/jw2/pa/` 안에 파일을 같이 두면 `https://도메인/jw2/pa/`에서 그대로 열립니다. 이미지 주소를 `/hero-office.jpg`처럼 슬래시로 시작하게 바꾸지 마세요.

틱톡 광고의 웹사이트 URL은 그 `/jw2/pa/` 주소입니다. `SUBMIT_URL`을 바꾼 뒤에는 그 변경이 배포에 반영된 다음 광고 주소를 확인하세요.

## 틱톡 픽셀

`<head>`에 픽셀 기본 코드가 주석으로 들어 있습니다. 픽셀 ID를 넣은 뒤 주석을 해제하면 `page` 이벤트가 나갑니다. 상담 신청이 접수되면 `ttq.track('SubmitForm')`를 호출합니다. `ttq`가 없으면 그 줄은 실행하지 않습니다.

## 전화

상담 전화는 `010-9592-1038` (`tel:01095921038`)입니다.

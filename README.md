# STATUS BOARD

화성직영어학원 로비 송출판 (공지사항 · 출석사항 · 보강일정 · 차량변동 · 화면설정).

- `index.html`: 깃허브 페이지 주소로 여는 화면입니다. 데이터는 구글 시트에 저장됩니다(`window.SB_API` = Apps Script 웹앱 주소).
- `apps-script/Code.gs`, `apps-script/index.html`: 구글 시트에 붙이는 서버입니다. Apps Script 주소로 직접 열어도 같은 화면이 나옵니다.
- `offline/STATUS_BOARD.html`: 인터넷 없이 PC 한 대에서 쓰는 한 파일판입니다(브라우저에 저장).

로그인은 구글 시트 `명단` 탭에 있는 사람만 할 수 있습니다. 이 저장소에는 학생 정보나 비밀번호가 들어 있지 않습니다.
로비 TV는 주소 끝에 `?view=screen`을 붙여 엽니다.

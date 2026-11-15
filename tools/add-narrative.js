// add-narrative.js — 덱에 서사 구조 삽입 (idempotent)
// ① 로드맵(n:2) 뒤 "오늘의 이야기"(storyArc) 1장
// ② 주요 블록 전환마다 섹션 디바이더(section) — 지난 이야기/이번 장의 질문
// ③ 전체 n 재번호릿 + T(총장수) 갱신
// 사용: NODE_PATH=$(npm root -g) node tools/add-narrative.js [주..] (기본 1..15)
const fs = require("fs");
const DIR = __dirname + "/../tools";

const WEEKS = {
  1: {
    logline: "왜 남의 코드를 읽는가 — 읽는 법을 먼저 배우고, 무대(빌드)를 직접 세운다",
    beats: [["왜 읽는가", "수정·디버깅·적응 — 개발자의 첫 업무는 읽기다"], ["4단계 방법론", "지도 → 진입점 → 계층 → 변경"], ["재료의 자격", "단일 C · 문서 3종 · 테스트 · 공개 도메인"], ["무대를 세운다", "생성물 구분 + 디버그 빌드 + 첫 실행"], ["다음 주", "지도 그리기 — API와 8계층"]],
    sections: [
      ["방법론", "방법론 — 어떻게 읽을까", "강의 소개와 15주 로드맵을 봤다", "백만 줄을 어떻게 '읽는다'고 말할 수 있나?"],
      ["왜 SQLite", "재료의 자격 — 왜 SQLite인가", "읽는 법(4단계)은 정했다", "이 코드베이스가 교재로 자격이 있는가?"],
      ["저장소", "지도 ① — 저장소 구조", "SQLite의 자격을 확인했다", "디렉터리 하나하나는 왜 존재하는가?"],
      ["빌드", "지도 ② — 빌드 파이프라인", "저장소의 생김새는 봤다", "이 트리에서 바이너리는 어떻게 태어나나?"],
      ["디버그", "관찰 도구 — 디버그 빌드", "빌드의 전 과정을 알았다", "코드를 '볼 수 있게' 만드는 빌드는 무엇인가?"],
      ["도구", "탐색 도구와 첫 실행", "관찰 가능한 바이너리가 준비됐다", "코드를 찾아다니는 발은 무엇인가?"],
    ],
  },
  2: {
    logline: "계약서 두 장이 코드베이스 전체를 지배한다 — 바깥(sqlite3.h)과 안(sqliteInt.h), 그리고 8층의 지도",
    beats: [["지도는 어디 있나", "API · 내부 구조체 · 계층 — 3요소가 없다"], ["두 계약서", "공개 API 8개 · 구조체 6종 · 포인터 지도"], ["open을 끝까지", "openDatabase 5단계 — 4개 계층 관통"], ["도구로 확인", "clangd · cflow가 같은 그래프를 그린다"], ["다음 주", "길을 하나 걷는다 — 쿼리 하나의 일生"]],
    sections: [
      ["바깥", "바깥 계약 — sqlite3.h", "강의를 시작하는 지도가 없는 상태다", "사용자와의 약속은 어디에 적혀 있나?"],
      ["안쪽 계약", "안쪽 계약 — sqliteInt.h", "바깥 계약(API 8개)을 봤다", "그 약속의 이행은 누가 어떻게 보증하나?"],
      ["구조체", "구조체 지도 — 필드 5개씩", "내부 헤더의 존재를 알았다", "연결·문장·트리는 어떤 구조체로 사나?"],
      ["8계층", "8계층 아키텍처 확정", "구조체들이 어떤 층에 사는지 궁금해졌다", "이 코드는 몇 층이며 화살표는 어느 방향인가?"],
      ["open 추적", "첫 추적 — open 하나를 끝까지", "지도(색·계층·함수 8개)가 완성됐다", "지도 위에서 실제 호출은 어떻게 흐르나?"],
      ["규모", "규모와 스타일", "open 경로 4계층을 직접 밟았다", "나머지 20만 줄은 무엇으로 읽는가?"],
      ["amalgamation", "amalgamation 두 세계", "원본(분리 트리)의 세계에 익숙해졌다", "배포 세계(한 파일 27만 줄)는 왜 존재하나?"],
      ["시연", "실증과 마무리", "두 세계의 경계까지 그렸다", "오늘의 지도가 실제 그래프와 일치하는가?"],
    ],
  },
  3: {
    logline: "SELECT 한 줄이 파일 바이트가 되기까지 — 오늘 하루로 남은 12주치 지도를 얻는다",
    beats: [["한 줄의 일生", "shell → prepare → step → column → finalize"], ["prepare 뚫기", "4단 사다리와 Parse 객체"], ["step과 EXPLAIN", "거대한 switch와 10줄의 교재"], ["gdb로 증명", "브레이크포인트 5개 — 스택=계층"], ["다음 주", "위에서 아래로 한 칸 — 토크나이저"]],
    sections: [
      ["셸", "① 셸 — SQL이 들어오는 문", "예시 쿼리 한 줄을 정했다", "이 한 줄은 어디로 어떻게 들어가나?"],
      ["prepare", "② prepare — SQL이 코드가 되는 곳", "쉘이 API를 호출하는 걸 봤다", "문자열이 바이트코드로 변하는 순간은?"],
      ["step", "③ step — 바이트코드가 달린다", "prepare가 Vdbe를 남겼다", "그 명령어들은 누가 어떻게 실행하나?"],
      ["EXPLAIN", "④ EXPLAIN — 교재를 뽑는 스위치", "실행 흐름을 머리로 그렸다", "그 흐름을 눈으로 볼 수는 없을까?"],
      ["아래쪽", "⑤ 아래쪽 미리보기 — 파일까지", "EXPLAIN 표를 손에 넣었다", "그 아래 파일까지 이어지는 줄은 무엇인가?"],
      ["시연", "실증 — 스택이 계층이다", "아래쪽 이름 4개까지 확보했다", "가설(스택 깊이=계층 깊이)을 증명해보자"],
    ],
  },
  4: {
    logline: "문자열이 번호가 되는 첫 관문 — 분류표 하나와 switch 하나, 나머지는 생성된 해시가 한다",
    beats: [["토큰이란", "복사 없이 원문을 가리키는 {z,n}"], ["5갈래 switch", "공백·연산자·문자열·숫자·식별자"], ["완전 해시", "키워드 147개 — 빌드 타임 탐색의 산물"], ["시연 1호", "키워드 1줄 추가 → 에러 메시지 변화"], ["다음 주", "토큰을 받은 파서 — Lemon"]],
    sections: [
      ["임무", "토크나이저의 임무", "3주 EXPLAIN 표를 다시 봤다", "SQL 텍스트는 어디서부터 기계의 것이 되나?"],
      ["갈래", "sqlite3GetToken — switch의 5갈래", "토큰의 정의({z,n})를 알았다", "한 글자를 만나면 어느 갈래로 가나?"],
      ["해시", "완전 해시 — 키워드 147개", "식별자 갈래가 키워드를 가렸다", "키워드 판별은 왜 이렇게 빠른가?"],
      ["루프", "RunParser — 파서에게 토큰을", "토큰 제조법을 전부 봤다", "누가 이 토큰을 소비하나?"],
      ["변형", "변형 — 폴백과 따옴표 4종", "주 루프까지 읽었다", "예약어를 식별자로 쓰는 비결은?"],
      ["시연", "실증 — 변경 1호", "토크나이저 전체를 읽었다", "토큰만 되고 파싱은 안 되는 걸 보여주자"],
    ],
  },
  5: {
    logline: "문법이 C 코드를 낳는 순간 — 파서는 트리만 만들 뿐, 의미는 아직 모른다",
    beats: [["왜 생성기", "LALR(1)과 Lemon 선택의 이유"], ["parse.y", "문법+액션 코드의 이중성"], ["Select 트리", "예시 쿼리가 노드 7개짜리 나무로"], ["시연 2호", "규칙 1줄 → 지난주 키워드가 문법이 된다"], ["다음 주", "트리의 이름을 번호로 — 코드 생성"]],
    sections: [
      ["Lemon", "왜 파서 생성기인가", "토큰 배열만 손에 넣은 상태다", "토큰의 나열을 어떻게 구조로 만드나?"],
      ["parse.y", "parse.y 읽기 — 문법+액션", "생성기를 쓰기로 했다", "입력 파일 parse.y에는 무엇이 적히나?"],
      ["자료구조", "트리의 자료구조 — Expr·Select", "규칙이 액션을 낳는 걸 봤다", "액션의 산물인 트리는 무엇으로 되어 있나?"],
      ["parse.c", "생성물 parse.c와 lemon.c", "트리(Select)의 모습을 알았다", "parse.c 안에서 실제로 무슨 일이 나는가?"],
      ["변형", "에러와 공유 객체 Parse", "생성물까지 열어봤다", "문법이 틀리면 무슨 일이 나나?"],
      ["시연", "실증 — 변경 2호", "파서의 해부가 끝났다", "지난주 키워드에 문법을 입혀보자"],
    ],
  },
  6: {
    logline: "이름이 번호가 되고 트리가 명령어가 되는 곳 — 의미가 태어나는 계층",
    beats: [["스키마의 실체", "CREATE 문의 재파싱이라는 설계"], ["lookupName", "TK_ID → TK_COLUMN — 좌표가 새겨진다"], ["ExprCode", "트리 재귀 → 레지스터와 opcode"], ["EXPLAIN 비교", "a=2 vs a+1=3 — 명령어가 늘어난다"], ["다음 주", "이 명령어를 누가 실행하나 — VDBE"]],
    sections: [
      ["스키마", "스키마의 실체", "Select 트리를 넘겨받았다", "테이블·컬럼의 정보는 어디 저장되나?"],
      ["해석", "이름 해석 — resolve.c", "스키마 저장소를 봤다", "트리 속 문자 'b'는 언제 컬럼 번호가 되나?"],
      ["select", "SELECT의 준비 — select.c", "이름에 좌표가 붙었다", "SELECT 전체는 어떤 순서로 다듬어지나?"],
      ["ExprCode", "표현식 → 명령어", "트리가 선언에서 실행 가능으로 넘어온다", "Expr 노드 하나는 몇 개의 opcode가 되나?"],
      ["마무리", "레지스터·라벨·FinishCoding", "명령어 뿌리기의 원리를 봤다", "앞으로 점프하는 명령은 누가 마무리하나?"],
      ["시연", "실증 — EXPLAIN 나란히", "코드 생성 전 과정을 그렸다", "식 하나 바꾸면 명령어가 얼마나 늘어나나?"],
    ],
  },
  7: {
    logline: "prepare가 남긴 10개의 명령 — 거대한 switch가 한 줄씩 실행하는 곳",
    beats: [["왜 VM", "prepare 1번, step N번의 구조적 이득"], ["Vdbe 해부", "aOp·aMem·apCsr·pc — 레지스터 머신"], ["opcode 9종", "Init에서 Goto까지, case=한 줄"], ["재진입", "ResultRow → SQLITE_ROW → 다시 step"], ["전환점", "'위→아래' 끝 — 다음 주 첫 변경"]],
    sections: [
      ["왜", "왜 바이트코드인가", "EXPLAIN 10줄의 출처를 다 안다", "굳이 VM을 두어야 하는 이유는?"],
      ["자료구조", "Vdbe 해부 — 명령어·메모리·커서", "VM의 존재 이유를 인정했다", "실행기의 상태는 무엇으로 보관되나?"],
      ["실행", "실행 — opcode 9종 정독", "구조체가 준비됐다", "예시 쿼리의 명령 한 줄은 무슨 일을 하남?"],
      ["변형", "재진입과 재실행", "10줄의 실행을 끝냈다", "한 행 반환 후 어떻게 이어서 달리나?"],
      ["시연", "실증 — gdb 한 걸음씩", "재진입 구조를 이해했다", "pc와 레지스터를 눈으로 보이게 하자"],
    ],
  },
  8: {
    logline: "배운 파이프라인에 함수 하나를 끼워 넣는다 — 가장 쉬운 변경이 확장점을 증명한다",
    beats: [["한 그림으로", "4~7주 = 토큰→트리→명령어→실행"], ["등록부", "aBuiltinFunc[]와 FUNCTION() 매크로"], ["호출 경로", "TK_FUNCTION이 xSFunc까지 오는 4계층"], ["시연 3호", "hello() 9줄 — 계층은 그대로"], ["반전", "다음 주부터 아래에서 위로"]],
    sections: [
      ["통합", "4~7주, 한 그림으로", "VDBE까지 위 계층이 끝났다", "지금까지의 여정을 한 장으로 되짚으면?"],
      ["함수", "함수 등록부 — func.c", "확장점이 궁금해졌다", "abs()는 언제 어디에 등록되나?"],
      ["호출", "호출 경로 — 4계층 재훑기", "등록 테이블을 봤다", "SELECT abs(-3)은 어떤 길로 xSFunc에 닿나?"],
      ["변형", "사용자 함수 API", "내장 함수의 길을 알았다", "우리 함수도 같은 해시에 들어갈 수 있나?"],
      ["시연", "실증 — 변경 3호", "확장의 원리를 전부 봤다", "hello('world')를 9줄로 세상에 내보내자"],
    ],
  },
  9: {
    logline: "같은 쿼리, 다른 운명 — 명령어 배열의 모양을 결정하는 것은 비용 계산이다",
    beats: [["문제", "순서·인덱스·제약 — 플래너의 3결정"], ["LogEst", "곱셈이 덧셈이 되는 16비트"], ["두 갈래", "whereShortCut과 일반 경로 탐색"], ["통계", "sqlite_stat1 — 플래너의 식량"], ["다음 주", "커서가 여닫는 것의 정체 — B-Tree"]],
    sections: [
      ["문제", "플래너가 푸는 문제", "위 계층이 끝나고 방향을 돌았다", "같은 SQL이 왜 다른 속도를 내나?"],
      ["구조체", "자료구조 — Loop·Path·Term", "문제의 정의를 봤다", "후보와 비용은 무엇에 담기나?"],
      ["비용", "비용 모델 — LogEst", "후보의 그릇을 봤다", "행 수를 어떻게 정수 하나로 다루나?"],
      ["추적", "추적 — WhereBegin 안에서", "비용의 언어를 익혔다", "후보들은 누가 모으고 누가 고르나?"],
      ["통계", "통계 — ANALYZE와 stat1", "탐색의 원리를 봤다", "추정의 재료는 어디서 오나?"],
      ["EQP", "EQP로 읽는 결정", "재료까지 확보했다", "플래너의 결정을 밖에서 어떻게 보나?"],
    ],
  },
  10: {
    logline: "파일은 페이지의 배열, 페이지는 셀의 배열 — 271,131줄의 정체를 바이트에서 확인한다",
    beats: [["포맷", "100B 헤더와 페이지 4종"], ["자료구조", "BtShared·Btree·MemPage·BtCursor"], ["읽기", "moveToRoot에서 리프까지 — 이진 탐색"], ["쓰기", "insertCell과 balance — 형제 재분배"], ["다음 주", "페이지를 누가 읽어주나 — Pager"]],
    sections: [
      ["포맷", "파일 포맷 — 문서와 코드가 짝", "플래너까지 위쪽이 끝났다", "디스크의 실체는 무슨 모양인가?"],
      ["자료구조", "자료구조 — 커서의 스택", "바이트의 규칙을 봤다", "그 바이트를 다루는 손은 무엇인가?"],
      ["읽기", "읽기 경로 — 탐색", "커서가 페이지를 디코딩했다", "rowid=2는 어떻게 한 페이지에 닿나?"],
      ["쓰기", "쓰기 경로 — 삽입과 균형", "읽기의 비밀을 봤다", "页面이 꽉 차면 무슨 일이 나나?"],
      ["시연", "실증 — hexdump로 끝까지", "읽기·쓰기 원리를 봤다", "우리가 만든 test.db를 바이트로 짚어보자"],
    ],
  },
  11: {
    logline: "ACID의 A와 D가 사는 층 — 쓰기 전에 과거를 적어두거나, 미래를 옆에 적는다",
    beats: [["두 약속", "버퍼 제공과 커밋/롤백 보장"], ["락 5단계", "NONE에서 EXCLUSIVE까지"], ["커밋 파이프라인", "선저널 → sync → 쓰기 → sync → 삭제"], ["WAL", "옆에 쓰고 나중에 옮긴다"], ["다음 주", "sqlite3OsRead의 끝 — VFS"]],
    sections: [
      ["약속", "Pager의 두 약속과 락", "B-Tree가 페이지를 달라던 걸 봤다", "그 요청을 누가 어떻게 보증하나?"],
      ["자료구조", "자료구조 — Pager·PgHdr·캐시", "약속의 주인을 만났다", "페이지 버퍼의 생애는 어떤가?"],
      ["읽기", "읽기 — 캐시 적중과 미스", "구조를 알았다", "3주 스택 한가운데의 그 함수의 실체는?"],
      ["커밋", "쓰기와 커밋 — 저널", "읽기의 저변을 봤다", "크래시가 나도 과거로 돌아가는 법은?"],
      ["WAL", "WAL — 미래를 옆에 적기", "저널의 논리를 봤다", "읽는 사람을 막지 않고 쓰는 법은?"],
      ["시연", "실증 — 크래시와 롤백", "두 방어법을 다 익혔다", "kill -9 후에도 DB가 사는 걸 보자"],
    ],
  },
  12: {
    logline: "어디서나 돌아가는 비밀은 함수 포인터 테이블 두 장 — 갈아끼우면 관찰 도구가 된다",
    beats: [["두 테이블", "sqlite3_vfs와 sqlite3_io_methods"], ["os_unix", "pread·fsync·POSIX 락의 현실"], ["shim", "VFS가 VFS를 감싼다 — vfstrace"], ["시연 4호", "빌드 플래그만으로 I/O 로그"], ["다음 주", "계층을 뚫지 않고 옆으로 — vtab"]],
    sections: [
      ["테이블", "두 장의 테이블", "Pager가 xRead을 부르던 걸 봤다", "OS 의존은 어디까지 숨겨져 있나?"],
      ["래퍼", "os.c — 한 줄 래퍼와 등록", "테이블의 생김새를 봤다", "호출은 어떻게 테이블로 흘러가나?"],
      ["os_unix", "os_unix.c — 실제 시스템콜", "디스패치의 원리를 봤다", "리눅스에서 실제로 무슨 일이 나나?"],
      ["shim", "shim — 감싸는 VFS", "진짜 구현을 봤다", "구현을 안 바꾸고 관찰할 수는 없나?"],
      ["시연", "실증 — I/O 로그", "감싸기의 원리를 봤다", "쿼리 한 줄의 파일 I/O를 세어보자"],
    ],
  },
  13: {
    logline: "B-Tree 자리에 커서를 끼우면 무엇이든 테이블이 된다 — 계층을 뚫지 않고 옆으로 확장한다",
    beats: [["계약", "sqlite3_module — 커서처럼 생긴 함수 포인터"], ["호출 경로", "xBestIndex 협상과 OP_V*"], ["series.c", "955줄 완독 — 가장 작은 전체"], ["생태계", "FTS5도 vtab, json_each도 vtab"], ["다음 주", "코드 바깥 — 테스트와 커밋"]],
    sections: [
      ["계약", "module 계약", "아래 플러그인(VFS)을 봤다", "중간에 끼어드는 플러그인은 어떻게 생겼나?"],
      ["호출", "호출 경로 — 플래너와 VDBE로", "계약서를 읽었다", "누가 언제 이 메서드들을 부르나?"],
      ["series", "series.c 완독", "경로를 확인했다", "가장 작은 완전한 구현은 어떻게 생겼나?"],
      ["협상", "xBestIndex 협상의 세부", "완성품을 읽었다", "제약을 받을지 비용을 어떻게 주고받나?"],
      ["생태", "생태계 — FTS5·JSON", "협상까지 마스터했다", "이 패턴이 실무에서 어디 쓰이나?"],
      ["시연", "실증 — 협상 현장", "생태계까지 봤다", "generate_series의 협상을 gdb로 훔쳐보자"],
    ],
  },
  14: {
    logline: "코드는 왜 이 생김새인가 — 답은 코드가 아니라 테스트와 커밋이 갖고 있다",
    beats: [["전략", "Tcl·TH3·SLT — 코드보다 많은 테스트"], ["계기판", "assert·ALWAYS·testcase의 문화"], ["사양서", "select1.test 앞 30줄 읽기"], ["역추적", "노트→티켓→커밋→diff→테스트"], ["다음 주", "종합 — 세 변경과 일반화"]],
    sections: [
      ["전략", "테스트 전략", "확장까지 다 익혔다", "이 코드는 어떻게 믿음을 얻었나?"],
      ["매크로", "코드 안의 계기판", "테스트의 규모를 봤다", "소스 속 검증 매크로들은 정체가 뭔가?"],
      ["읽기", "테스트 파일 읽기", "계기판을 회수했다", "테스트 하나는 어떻게 읽히나?"],
      ["역추적", "버그 역추적", "테스트가 사양임을 봤다", "한 줄 수정의 탄생은 어떻게 증명되나?"],
      ["역사", "역사 읽기와 실증", "역추적 절차를 익혔다", "git이 말해주는 '언제 왜'를 듣고 증명하자"],
    ],
  },
  15: {
    logline: "SQLite로 배운 게 아니라 SQLite로 코드 읽는 법을 배웠다 — 같은 4단계가 어디에나 있다",
    beats: [["일生 재방문", "같은 그림, 이제 모든 단어를 안다"], ["세 변경", "키워드·문법·함수·VFS — 확장점 4종"], ["일반화", "Lua·Redis·커널도 같은 문제"], ["교훈", "계약·생성기·바이트코드·테스트"], ["끝", "다음에 읽을 코드는 각자의 몫"]],
    sections: [
      ["재방문", "쿼리 하나의 일生, 다시", "15주의 여정이 닿았다", "첫날의 그 그림은 이제 어떻게 보이나?"],
      ["변경", "세 번의 변경, 한 흐름으로", "그림의 모든 단어를 안다", "확장점 4종의 공통점은 무엇인가?"],
      ["일반화", "다른 코드베이스로", "확장의 문법을 정리했다", "이 방법론은 다른 프로젝트에서도 되나?"],
      ["교훈", "설계 교훈과 마무리", "방법론이 일반화됐다", "SQLite가 남긴 설계의 유산은 무엇인가?"],
    ],
  },
};

// ---------- 템플릿 ----------
function dividerChunk(w, secIdx, of, sec, isW1) {
  const wk = isW1 ? '"1주/15"' : `WK`;
  const tot = isW1 ? "TOTAL" : "T";
  return `// ---------- D${secIdx} 섹션: ${sec[1]} (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: ${secIdx}, of: ${of}, title: ${JSON.stringify(sec[1])}, bridge: ${JSON.stringify(sec[2])}, q: ${JSON.stringify(sec[3])}, n: __N__, total: ${tot}, weekLabel: ${wk} });
}

`;
}
function storyChunk(w, cw, isW1) {
  const wk = isW1 ? '"1주/15"' : `WK`;
  const tot = isW1 ? "TOTAL" : "T";
  return `// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: ${JSON.stringify(cw.logline)}, beats: ${JSON.stringify(cw.beats)}, n: __N__, total: ${tot}, weekLabel: ${wk} });
}

`;
}

function processWeek(w) {
  const file = `${DIR}/week${String(w).padStart(2, "0")}.js`;
  if (!fs.existsSync(file)) { console.log(`week${w}: SKIP(없음)`); return; }
  let text = fs.readFileSync(file, "utf8");
  if (text.includes("서사 자동 삽입")) { console.log(`week${w}: SKIP(이미 적용)`); return; }
  const isW1 = w === 1;
  const cw = WEEKS[w];
  const secs = cw.sections;
  // 청크 분할: "// ---------- S12 ..." 또는 "// S1 ..."
  const parts = text.split(/(?=^\/\/ (?:-+ )?S\d+)/m);
  const header = parts.shift();
  // header 준비: deck-lib destructure에 section/storyArc 추가 (W2+)
  let header2 = header;
  if (!isW1) {
    header2 = header.replace(/\}\s*=\s*require\("\.\/deck-lib"\);/, ", section, storyArc } = require(\"./deck-lib\");");
  } else {
    if (!header2.includes('require("./deck-lib")')) {
      header2 = header2.replace(/(const pptxgen = require\("pptxgenjs"\);)/, `$1\nconst { section, storyArc } = require("./deck-lib");`);
    }
  }
  // 청크 파싱
  const chunks = parts.map((c) => {
    const bm = c.match(/block:\s*"([^"]+)"/);
    const fi = c.indexOf("frame(");
    const slice = fi >= 0 ? c.slice(fi, fi + 500) : c.slice(0, 500);
    const nm = slice.match(/\bn:\s*(\d+)/);
    return { c, block: bm ? bm[1] : null, n: nm ? parseInt(nm[1]) : null };
  });
  // 삽입 위치 결정 + 재구성
  const out = [];
  let lastBlock = null, lastSec = 0, storyDone = false, inserted = 0;
  for (const ch of chunks) {
    if (ch.block && ch.block !== lastBlock) {
      // 매칭되는 섹션 중 가장 큰 인덱스(>lastSec) 선택
      let best = 0;
      secs.forEach((sec, i) => { if (ch.block.includes(sec[0]) && i + 1 > best) best = i + 1; });
      if (best > lastSec) { out.push({ c: dividerChunk(w, best, secs.length, secs[best - 1], isW1), ins: true }); inserted++; lastSec = best; }
      lastBlock = ch.block;
    }
    out.push({ c: ch.c, ins: false, n: ch.n });
    if (!storyDone && ch.n === 2) { out.push({ c: storyChunk(w, cw, isW1), ins: true }); inserted++; storyDone = true; }
  }
  // 재번호릿
  let num = 0;
  const final = out.map((o) => { num++; if (o.ins) return o.c.replace("__N__", String(num)); return o.c.replace(/(\bn:\s*)\d+/, `$1${num}`); });
  const totalNew = num;
  // T 갱신
  header2 = isW1 ? header2.replace(/const TOTAL = \d+/, `const TOTAL = ${totalNew}`) : header2.replace(/const T = \d+/, `const T = ${totalNew}`);
  fs.writeFileSync(file, header2 + final.join(""), "utf8");
  console.log(`week${w}: ${totalNew - inserted}장 → ${totalNew}장 (스토리 1 + 섹션 ${inserted - 1})`);
}

const args = process.argv.slice(2).map(Number).filter(Boolean);
(args.length ? args : Array.from({ length: 15 }, (_, i) => i + 1)).forEach(processWeek);

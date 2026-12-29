# 12주차 실습 · OS 인터페이스와 VFS

실습 2시간 · [이론 교안](session1_theory.md)

## 따라 하기 · 30분

`src/os_unix.c`에서 `unixLock`의 머리 주석을 읽고 SHARED, RESERVED, EXCLUSIVE를 얻을 때 어느 영역에 어떤 잠금을 거는지 표로 적는다. 위의 실행 버튼으로 `lab.py`를 돌려 요청 11건의 결과와 상태 변화를 확인한다. `lab.py`는 `xLock` 메서드의 모형이다. 영역 세 곳에 대한 읽기·쓰기 잠금만 흉내 내고, 연결은 서로 다른 프로세스라고 가정한다. 같은 프로세스 안의 연결들을 `unixInodeInfo`로 조정하는 부분과 잠금을 한 단계만 낮추는 `xUnlock`은 생략했다. `unlock`은 항상 UNLOCKED로 간다.

```sh
python3 lab.py
```

## 개인 과제 · 70분

1. 빈 상태에서 `A SHARED`, `B SHARED`, `A EXCLUSIVE`(RESERVED를 거치지 않음)를 차례로 요청한다. 결과와 A의 상태를 기록하고, RESERVED에서 요청했을 때와 무엇이 다른지 적는다.
2. `A SHARED`, `B SHARED`, `A RESERVED`, `A EXCLUSIVE`, `B RESERVED`, `B EXCLUSIVE`를 요청한다. BUSY가 몇 번 나오는지, 이 상황이 풀리려면 누가 무엇을 해야 하는지 적는다.
3. `sqlite3.h`의 `sqlite3_io_methods`에서 메서드 이름을 모두 옮겨 적고, 11주의 읽기·쓰기·커밋 경로에서 불리는 메서드에 표시한다.

## 풀이와 정리 · 20분

과제 1: `SQLITE_BUSY`이고 A는 SHARED에 머문다. `unixLock`은 RESERVED에서 올 때만 pending 바이트를 잠그므로 PENDING이 되지 않고, 새 읽는 쪽도 막히지 않는다. 과제 2: BUSY가 세 번이다. A는 PENDING에서 B가 나가기를 기다리고, B는 reserved 바이트와 shared 범위 어느 쪽도 얻지 못한다. B가 잠금을 풀어야 A가 EXCLUSIVE를 얻는다. 둘 다 무작정 기다리면 교착이므로 SQLite는 기다리는 대신 BUSY를 돌려주고, B 쪽은 읽기 트랜잭션을 끝내고 다시 시작해야 한다. 과제 3: 읽기는 `xRead`, 쓰기는 `xWrite`, 커밋은 `xSync`가 중심이고, 그 앞뒤로 `xLock`·`xUnlock`·`xFileSize`가 불린다.

## 제출물

영역별 잠금 표, 과제 1·2의 실행 기록, 과제 3의 메서드 목록을 제출한다.

[강의계획서](../README.md)

<!-- concept: 요청 = A: RESERVED → EXCLUSIVE | 실제 잠금 = pending 바이트 쓰기 잠금 | 결과 = PENDING, SQLITE_BUSY :: 다섯 잠금 상태는 파일의 정해진 바이트 영역에 거는 읽기·쓰기 잠금의 조합으로 구현됩니다. -->
# 12주차 · OS 인터페이스와 VFS

이론 2시간 · [실습 교안](session2_lab.md)

**범위** — `sqlite3.h`의 `sqlite3_vfs`·`sqlite3_io_methods`, `src/os.c`의 `sqlite3OsRead` 등 래퍼, `src/os_unix.c`의 `unixOpen`·`unixRead`·`unixWrite`·`unixSync`·`unixLock`·`unixUnlock`, `src/os.h`의 잠금 상수, `ext/misc/vfstrace.c`

## 학습 목표

- `sqlite3_vfs`와 `sqlite3_io_methods` 두 함수 포인터 표가 OS 의존 코드를 숨기는 방식을 설명한다.
- 다섯 잠금 상태와 그 전이 규칙을 바이트 영역 잠금으로 추적한다.
- shim VFS가 기존 VFS를 감싸 동작을 바꾸는 구조를 설명한다.

## 이론 1교시 · 함수 포인터 표 두 개

파일을 열고 읽고 잠그는 방법은 OS마다 다르다. SQLite는 이 차이를 함수 포인터 표 두 개 뒤에 숨긴다. 첫째 표 `sqlite3_vfs`는 파일 시스템 수준의 일이다. `xOpen`, `xDelete`, `xAccess`, `xFullPathname`, 그리고 난수·시간·잠자기 같은 OS 서비스가 들어 있다. 둘째 표 `sqlite3_io_methods`는 열린 파일 하나에 대한 일이다. `xClose`, `xRead`, `xWrite`, `xTruncate`, `xSync`, `xFileSize`, `xLock`, `xUnlock`, `xCheckReservedLock`, `xFileControl` 등이다. `xOpen`이 파일을 열면서 그 파일의 `pMethods`에 둘째 표를 걸어 준다. 표 앞의 `iVersion`은 뒤에 메서드가 추가돼도 옛 구현이 계속 동작하게 한다. WAL의 공유 메모리 메서드 `xShmMap`, `xShmLock`은 버전 2에서 추가됐다.

Pager는 OS 함수를 직접 부르지 않고 `os.c`의 얇은 래퍼를 부른다. `sqlite3OsRead`의 본체는 `id->pMethods->xRead(...)`를 부르는 한 줄이다. 유닉스에서 그 포인터가 가리키는 곳이 `os_unix.c`의 `unixRead`이고, 거기서 비로소 `pread` 같은 시스템 호출이 나온다. 3주에 시작한 호출 스택이 여기서 바닥에 닿는다. VFS는 `sqlite3_vfs_register`로 등록하고 `sqlite3_vfs_find`로 찾는다.

표를 갈아 끼울 수 있으므로 **shim**이 가능하다. `ext/misc/vfstrace.c`는 자기 표의 메서드마다 기록을 남긴 뒤 원래 VFS의 같은 메서드를 부른다. `vfstrace_register`로 등록하면 SQLite 본체를 고치지 않고 모든 파일 입출력을 로그로 볼 수 있다. 변경 4호가 이 빌드다. 테스트용 VFS가 입출력 오류나 전원 끊김을 흉내 낼 수 있는 것도 같은 구조 덕분이다.

## 이론 2교시 · 다섯 잠금 상태와 `unixLock`

롤백 저널 모드에서 여러 연결의 동시 접근은 파일 잠금 다섯 상태로 조정한다. `os.h`의 번호로 `NO_LOCK`(0), `SHARED_LOCK`(1), `RESERVED_LOCK`(2), `PENDING_LOCK`(3), `EXCLUSIVE_LOCK`(4)이다.

| 상태 | 뜻 | 함께 있을 수 있는 다른 연결 |
|---|---|---|
| UNLOCKED | 읽지도 쓰지도 않는다 | 모두 |
| SHARED | 읽는 중 | SHARED 여럿, RESERVED 하나, PENDING 하나 |
| RESERVED | 쓰려고 준비 중. 변경은 아직 캐시에만 있다 | SHARED 여럿 |
| PENDING | 파일에 쓰려고 읽는 쪽이 나가기를 기다린다 | 이미 있던 SHARED |
| EXCLUSIVE | 파일에 쓰는 중 | 없음 |

`unixLock`의 머리 주석이 구현을 설명한다. 실제로 잠그는 것은 파일의 정해진 세 곳이다. pending 바이트(`PENDING_BYTE`, 오프셋 `0x40000000`), 그다음의 reserved 바이트, 그리고 이어지는 510바이트의 shared 범위다. SHARED는 pending 바이트를 잠깐 읽기 잠금한 뒤 shared 범위를 읽기 잠금하고 pending을 푼다. RESERVED는 SHARED를 가진 연결이 reserved 바이트에 쓰기 잠금을 건다. 하나만 성공하므로 쓰려는 연결은 한 번에 하나다. RESERVED에서 EXCLUSIVE를 요청하면 먼저 pending 바이트에 쓰기 잠금을 걸어 PENDING이 된다. 이제 새 SHARED는 첫 단계에서 막힌다. 그다음 shared 범위 전체에 쓰기 잠금을 시도한다. 읽는 쪽이 남아 있으면 실패하고 `SQLITE_BUSY`를 돌려주되 PENDING에 머문다. 기다리지 않고 BUSY를 돌려주므로 교착에 빠지지 않고, 다시 시도할지는 호출자가 정한다. PENDING은 읽는 쪽이 끊임없이 들어와 쓰는 쪽이 굶는 일을 막는 장치다.

POSIX 잠금에는 함정이 있다. 잠금이 파일 디스크립터가 아니라 프로세스와 파일(inode) 쌍에 붙어 있어서, 같은 파일을 가리키는 디스크립터 하나를 닫으면 그 프로세스가 가진 그 파일의 잠금이 모두 풀린다. `os_unix.c`는 `unixInodeInfo` 구조체로 inode마다 잠금 상태를 따로 세어 이 문제를 피한다.

## 판서 예제

1. A와 B가 SHARED를 얻고 A가 RESERVED를 얻는다. B의 RESERVED 요청은 reserved 바이트의 쓰기 잠금이 이미 있어 `SQLITE_BUSY`다. C의 SHARED는 성공한다.
2. A가 EXCLUSIVE를 요청하면 pending 바이트 쓰기 잠금은 성공해 PENDING이 되지만, B와 C의 읽기 잠금 때문에 shared 범위 쓰기 잠금이 실패해 `SQLITE_BUSY`다. 이때 D의 SHARED 요청도 `SQLITE_BUSY`다.
3. B와 C가 잠금을 풀고 A가 다시 EXCLUSIVE를 요청하면 성공한다. 그 뒤 B의 SHARED는 `SQLITE_BUSY`다. 요청 11건 중 BUSY는 4건이다.
4. reserved 바이트는 `0x40000001`, shared 범위는 `0x40000002`부터 `0x400001ff`까지 510바이트다.

[← 11주차](../week11/session1_theory.md) · [강의계획서](../README.md) · [13주차 →](../week13/session1_theory.md)

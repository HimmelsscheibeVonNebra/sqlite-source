# 7주차 실습 · VDBE: 바이트코드 가상머신

실습 2시간 · [이론 교안](session1_theory.md)

## 따라 하기 · 30분

`SEEK` 프로그램 9줄을 종이에서 실행한다. 단계마다 pc와 레지스터를 적는다. 위의 실행 버튼으로 `lab.py`를 돌려 추적 로그와 대조한다. `lab.py`는 `sqlite3VdbeExec`의 switch를 줄인 모형이다. 테이블은 파이썬 리스트이고 `SeekRowid`는 B-Tree 탐색 대신 목록에서 찾는다. `ResultRow`는 호출자에게 돌아가지 않고 결과 목록에 행을 더한 뒤 계속 실행한다. 프로그램 두 개는 SQLite 3.54.1의 `EXPLAIN` 출력 그대로다.

```sh
python3 lab.py
```

## 개인 과제 · 70분

1. `SEEK[2]`를 `("Integer", 3, 1, 0)`으로 바꿔 결과와 단계 수를 기록한다. 그에 맞게 `assert`를 고친다.
2. `SCAN[10]`을 `("Integer", 9, 2, 0)`으로 바꾸면 실행되는 명령어 수가 몇 개가 되는지 먼저 계산하고 실행해 확인한다.
3. `run`에 `Eq`와 `String8`을 추가한다. `String8`은 P4의 문자열을 r[P2]에 싣는다. 프로그램 튜플에 P4를 다섯째 원소로 넣는 방식으로 고쳐도 된다. 6주 실습의 16줄 프로그램(`SELECT id, name FROM u WHERE tid = 2 AND name <> 'x'`)을 실행해 결과와 단계 수를 기록한다.

## 풀이와 정리 · 20분

과제 1의 결과는 `('dbeaver',)`이고 단계 수는 그대로 9다. 과제 2에서는 준비 6개(`Init`, `Transaction`, `Integer`, `Goto`, `OpenRead`, `Rewind`), 행마다 `Column`·`Ne`·`Next` 3개씩 9개, `Halt` 1개로 16개다. 조건에 맞는 행이 없어도 전체 스캔은 모든 행을 방문한다. 과제 3의 결과는 `(101, 'beta')` 한 행이고 22개 명령어가 실행된다. 첫째와 셋째 행은 `Ne`에서 바로 `Next`로 뛰고, 둘째 행만 `Eq`를 통과해 `Rowid`, `Column`, `ResultRow`까지 간다.

## 제출물

손으로 만든 추적표, 과제 1~3의 실행 로그, 과제 3에서 추가한 case 두 개를 제출한다.

[강의계획서](../README.md)

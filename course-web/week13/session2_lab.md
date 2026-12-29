# 13주차 실습 · 확장: 가상 테이블, FTS5, JSON

실습 2시간 · [이론 교안](session1_theory.md)

## 따라 하기 · 30분

`ext/misc/series.c`에서 `seriesFilter`, `seriesNext`, `seriesEof`, `seriesColumn`을 찾아 읽는다. `PROGRAM` 14줄을 종이에서 실행하며 어느 명령어가 어느 메서드를 부르는지 적는다. 위의 실행 버튼으로 `lab.py`를 돌려 호출 수와 대조한다. `lab.py`는 `series.c`를 줄인 모형이다. 양의 step으로 올라가는 정수 수열만 다루고, `value`에 대한 제약, `ORDER BY`, `LIMIT` 처리는 없다. 끝이 없는 계획의 비용은 `None`으로 두었는데, 실제 코드는 그 경우 비용 칸을 채우지 않아 기본값이 쓰인다.

```sh
python3 lab.py
```

## 개인 과제 · 70분

1. `PROGRAM`의 인수를 (1, 10, 1)로 바꿔 행 수와 메서드별 호출 수를 예상하고 실행한다. 끝의 `assert`는 고친다.
2. 인수를 (10, 1, 3)으로 바꾸면 어떤 메서드가 몇 번 불리고 프로그램이 어느 명령어에서 어디로 뛰는지 기록한다.
3. `PROGRAM`에 `start` 컬럼(1번)을 읽는 `VColumn`을 하나 더 넣어 `(value, start)` 두 컬럼을 내보내게 고친다. `run`의 `ResultRow`도 여러 레지스터를 한 행으로 묶게 고친다. `ResultRow`의 P1·P2와 점프 주소를 어떻게 바꿨는지 적는다.

## 풀이와 정리 · 20분

과제 1: 10행이 나오고 `xOpen` 1, `xFilter` 1, `xEof` 11, `xNext` 10, `xColumn` 10으로 33번이다. 과제 2: 첫 값 10이 이미 stop 1보다 크므로 `xFilter` 직후의 `xEof`가 참이고 `VFilter`가 P2인 11번 `Halt`로 뛴다. 호출은 `xOpen`, `xFilter`, `xEof` 한 번씩 세 번, 행은 없다. 7주에서 `Rewind`가 빈 테이블을 만났을 때와 같은 모양이다. 과제 3: `VColumn 0 1 7`을 `VColumn 0 0 6` 뒤에 넣고 `ResultRow 6 2`로 바꾼다. 명령어가 하나 늘었으므로 루프 뒤를 가리키는 점프 주소(`Init`과 `VFilter`의 P2)도 하나씩 밀어야 한다. `VNext`의 P2는 루프의 첫 명령어인 8번 그대로다. 6주의 레이블이 왜 필요한지 다시 확인된다.

## 제출물

명령어와 메서드의 대응표, 과제 1·2의 호출 수, 과제 3에서 고친 프로그램을 제출한다.

[강의계획서](../README.md)

import pytest

from binary_search import binary_search


# 기본 테스트: 함수 이름이 test_로 시작하면 pytest가 자동으로 찾아 실행한다.
def test_finds_value_in_middle():
    assert binary_search([1, 3, 5, 7, 9], 5) == 2


def test_empty_list_returns_minus_one():
    assert binary_search([], 1) == -1


# parametrize: 같은 테스트를 여러 입력값으로 반복 실행한다.
@pytest.mark.parametrize(
    "numbers, target, expected",
    [
        ([1, 3, 5, 7, 9], 1, 0),    # 첫 번째 값
        ([1, 3, 5, 7, 9], 9, 4),    # 마지막 값
        ([1, 3, 5, 7], 7, 3),       # 길이가 짝수인 리스트
        ([4], 4, 0),                # 값이 하나뿐인 리스트
        ([-5, -2, 0, 3], -2, 1),    # 음수 포함
    ],
)
def test_returns_index_when_found(numbers, target, expected):
    assert binary_search(numbers, target) == expected


@pytest.mark.parametrize("target", [0, 4, 10])  # 최솟값보다 작음, 중간에 없음, 최댓값보다 큼
def test_returns_minus_one_when_missing(target):
    assert binary_search([1, 3, 5, 7, 9], target) == -1

"""이진 탐색: 정렬된 리스트에서 값의 위치를 찾는다."""


def binary_search(numbers, target):
    """target의 인덱스를 반환한다. 없으면 -1을 반환한다.

    numbers는 오름차순으로 정렬되어 있어야 한다.
    """
    left = 0
    right = len(numbers) - 1

    while left <= right:
        middle = (left + right) // 2

        if numbers[middle] == target:
            return middle
        if numbers[middle] < target:
            left = middle + 1   # 오른쪽 절반에서 계속 찾기
        else:
            right = middle - 1  # 왼쪽 절반에서 계속 찾기

    return -1

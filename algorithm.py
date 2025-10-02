from __future__ import annotations

from typing import List


ROMAN_SYMBOLS: tuple[tuple[int, str]] = (
    (1000, "M"),
    (900, "CM"),
    (500, "D"),
    (400, "CD"),
    (100, "C"),
    (90, "XC"),
    (50, "L"),
    (40, "XL"),
    (10, "X"),
    (9, "IX"),
    (5, "V"),
    (4, "IV"),
    (1, "I"),
)


def int_to_roman(value: int) -> str:
    """Преобразует целое число в римскую запись (1 ≤ value ≤ 3999)."""

    if not 1 <= value <= 3999:
        raise ValueError("Поддерживаются только числа в диапазоне 1..3999")

    result: list[str] = []
    for arabic, roman in ROMAN_SYMBOLS:
        if value < arabic:
            continue
        repeat, value = divmod(value, arabic)
        result.append(roman * repeat)
        if not value:
            break
    return "".join(result)


def three_sum(nums: List[int]) -> List[List[int]]:
    """Возвращает уникальные тройки чисел, сумма которых равна нулю."""

    ordered = sorted(nums)
    triplets: list[list[int]] = []
    size = len(ordered)

    for index in range(size):
        if index and ordered[index] == ordered[index - 1]:
            continue

        left, right = index + 1, size - 1
        goal = -ordered[index]
        while left < right:
            current = ordered[left] + ordered[right]
            if current == goal:
                triplets.append([ordered[index], ordered[left], ordered[right]])
                left += 1
                right -= 1
                while left < right and ordered[left] == ordered[left - 1]:
                    left += 1
                while left < right and ordered[right] == ordered[right + 1]:
                    right -= 1
            elif current < goal:
                left += 1
            else:
                right -= 1

    return triplets


if __name__ == '__main__':
    print(three_sum([-1, 0, 1]))
    print(three_sum([0, 0, 0, 0]))
    print(three_sum([-2, 0, 1, 1, 2]))

    print(int_to_roman(3749))
    print(int_to_roman(58))
    print(int_to_roman(1994))



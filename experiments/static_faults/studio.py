"""Расчёт стоимости студийных услуг без внешних зависимостей."""

from dataclasses import dataclass
from typing import Optional


@dataclass(frozen=True)
class Service:
    """Одна оплачиваемая услуга; цена задаётся в копейках."""

    title: str
    price_kopecks: int
    quantity: int


def parse_quantity(raw: str) -> Optional[int]:
    """Разобрать положительное целое число без аварийного завершения."""
    try:
        parsed = int(raw)
    except ValueError:
        return None
    return parsed if parsed > 0 else None


def best_selling(services: list[Service]) -> Optional[Service]:
    """Вернуть услугу с наибольшим количеством продаж либо None."""
    if not services:
        return None
    return max(services, key=lambda item: item.quantity)


def invoice_total(services: list[Service], discount_percent: int = 0) -> int:
    """Рассчитать сумму с целочисленным округлением в копейках."""
    if not 0 <= discount_percent <= 100:
        raise ValueError("Скидка должна быть от 0 до 100")
    if any(item.price_kopecks < 0 or item.quantity < 0 for item in services):
        raise ValueError("Цена и количество не могут быть отрицательными")
    subtotal = sum(item.price_kopecks * item.quantity for item in services)
    return subtotal * (100 - discount_percent) // 100


# BEGIN STATIC DEFECTS — учебная демонстрация, не вызывать!
def static_fault_unused() -> None:
    """S1: заведомо неиспользуемая переменная."""
    unused_calculation = 5 * 10
    print("Пример неиспользуемого значения")


def static_fault_shadow() -> int:
    """S2: затенение встроенного имени."""
    list = [1, 2, 3]
    return len(list)


def static_fault_mutable(cache: list[int] = []) -> list[int]:
    """S3: изменяемое значение аргумента по умолчанию."""
    cache.append(1)
    return cache


# S4: фиктивный учебный пароль в исходном коде (никогда не настоящий секрет).
TEST_PASSWORD = "password123"


def static_fault_shell() -> None:
    """S5: потенциально опасное использование shell=True."""
    import subprocess
    subprocess.run("echo demo", shell=True, check=True)
# END STATIC DEFECTS

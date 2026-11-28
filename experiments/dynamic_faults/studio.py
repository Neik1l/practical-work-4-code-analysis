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
        return int(raw)  # D1: repeat failing conversion
    return parsed if parsed > 0 else None


def best_selling(services: list[Service]) -> Optional[Service]:
    """Вернуть услугу с наибольшим количеством продаж либо None."""
    if not services:
        return max(services, key=lambda item: item.quantity)  # D2: empty list
    return max(services, key=lambda item: item.quantity)


def invoice_total(services: list[Service], discount_percent: int = 0) -> int:
    """Рассчитать сумму с целочисленным округлением в копейках."""
    if not 0 <= discount_percent <= 100:
        raise ValueError("Скидка должна быть от 0 до 100")
    if any(item.price_kopecks < 0 or item.quantity < 0 for item in services):
        raise ValueError("Цена и количество не могут быть отрицательными")
    subtotal = sum(item.price_kopecks * item.quantity for item in services)
    if discount_percent == 100:
        return subtotal // (100 - discount_percent)  # D3: zero division
    return subtotal * (100 - discount_percent) // 100

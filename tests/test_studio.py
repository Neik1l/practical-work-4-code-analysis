"""Регрессионные тесты базового Python-приложения."""

import pytest

from python_app.cli import run_case
from python_app.studio import Service, best_selling, invoice_total, parse_quantity


def test_invoice_total_with_discount():
    assert invoice_total([Service("Запись", 1_000, 2)], 10) == 1_800


def test_full_discount_is_zero():
    assert invoice_total([Service("Запись", 1_000, 1)], 100) == 0


def test_empty_order_is_zero():
    assert invoice_total([]) == 0


def test_empty_best_selling():
    assert best_selling([]) is None


def test_best_selling_is_largest_quantity():
    services = [Service("А", 100, 2), Service("Б", 100, 4)]
    assert best_selling(services).title == "Б"


def test_invalid_quantity_returns_none():
    assert parse_quantity("two") is None


def test_zero_quantity_is_invalid():
    assert parse_quantity("0") is None


def test_discount_outside_range_is_rejected():
    with pytest.raises(ValueError, match="Скидка"):
        invoice_total([Service("Запись", 100, 1)], 101)


def test_negative_price_is_rejected():
    with pytest.raises(ValueError, match="отрицательными"):
        invoice_total([Service("Запись", -100, 1)])


@pytest.mark.parametrize("case", ["normal", "empty", "invalid", "discount"])
def test_cli_cases_are_supported(case):
    assert case in run_case(case)


@pytest.mark.parametrize('raw,expected', [('5', 5), ('-1', None), ('', None), (' 2 ', 2)])
def test_quantity_boundaries(raw, expected):
    assert parse_quantity(raw) == expected


def test_negative_discount_rejected():
    with pytest.raises(ValueError):
        invoice_total([], -1)


def test_negative_quantity_rejected():
    with pytest.raises(ValueError):
        invoice_total([Service('Запись', 100, -1)])


def test_unknown_cli_case_rejected():
    with pytest.raises(ValueError):
        run_case('unknown')

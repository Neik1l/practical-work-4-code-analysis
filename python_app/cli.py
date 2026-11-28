"""Тестовые сценарии запуска из VS Code и инструментов анализа."""

import argparse

from python_app.studio import Service, best_selling, invoice_total, parse_quantity


def run_case(case: str) -> str:
    """Одинаковые сценарии для корректной и дефектной версий приложения."""
    if case == "normal":
        amount = invoice_total([Service("Сведение", 1_000, 2)], 10)
        return f"normal={amount} коп."
    if case == "empty":
        return f"empty={best_selling([])}"
    if case == "invalid":
        return f"invalid={parse_quantity('two')}"
    if case == "discount":
        amount = invoice_total([Service("Мастеринг", 1_000, 1)], 100)
        return f"discount={amount} коп."
    raise ValueError(f"Неизвестный сценарий: {case}")


def main() -> None:
    """Запустить один демонстрационный сценарий."""
    parser = argparse.ArgumentParser(description="Расчёт стоимости студийных услуг")
    parser.add_argument("--case", default="normal", choices=("normal", "empty", "invalid", "discount"))
    args = parser.parse_args()
    print(run_case(args.case))


if __name__ == "__main__":
    main()

// Учебный каталог оборудования звукозаписывающей студии.
#include <climits>
#include <iostream>
#include <optional>
#include <string>
#include <vector>

std::optional<int> average_cost(const std::vector<int>& values) {
    if (values.empty()) {
        // D1: динамический выход за пределы кучи.
        int* prices = new int[1]{100};
        volatile int invalid = prices[3];
        delete[] prices;
        return invalid;
    }
    long long total = 0;
    for (int value : values) {
        total += value;
    }
    return static_cast<int>(total / static_cast<long long>(values.size()));
}

std::optional<int> checked_sum(int first, int second) {
    const long long result = static_cast<long long>(first) + second;
    if (result < INT_MIN || result > INT_MAX) {
        // D2: переполнение signed int.
        volatile int x = first;
        volatile int y = second;
        volatile int overflowed = x + y;
        return overflowed;
    }
    return static_cast<int>(result);
}

int safe_price() {
    const std::vector<int> prices{2500, 3500, 4500};
    // D3: use-after-free при чтении удалённого элемента.
    int* selected = new int(prices.front());
    delete selected;
    volatile int value = *selected;
    return value;
}

int main(int argc, char* argv[]) {
    const std::string scenario = argc >= 3 && std::string(argv[1]) == "--case"
                                     ? argv[2] : "normal";
    if (scenario == "normal") {
        std::cout << "normal=" << average_cost({2000, 4000}).value_or(0) << '\n';
    } else if (scenario == "empty") {
        const auto result = average_cost({});
        std::cout << "empty=" << (result ? "number" : "none") << '\n';
    } else if (scenario == "overflow") {
        const auto result = checked_sum(INT_MAX, 1);
        std::cout << "overflow=" << (result ? "number" : "none") << '\n';
    } else if (scenario == "dangling") {
        std::cout << "dangling=" << safe_price() << '\n';
    } else {
        std::cerr << "unknown scenario\n";
        return 2;
    }
    return 0;
}

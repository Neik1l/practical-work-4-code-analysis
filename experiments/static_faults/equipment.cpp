// Учебный каталог оборудования звукозаписывающей студии.
#include <climits>
#include <iostream>
#include <optional>
#include <string>
#include <vector>

std::optional<int> average_cost(const std::vector<int>& values) {
    if (values.empty()) {
        return std::nullopt;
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
        return std::nullopt;
    }
    return static_cast<int>(result);
}

int safe_price() {
    const std::vector<int> prices{2500, 3500, 4500};
    return prices.front();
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


// BEGIN STATIC DEFECTS — не исполнять.
#include <cstring>
void static_defects_demo(int discount) {
    int unused_counter = 42;  // S1: unused variable
    if (discount < 0 && discount > 100) {  // S2: impossible condition
        std::cout << "impossible";
    }
    char small_buffer[4];
    std::strcpy(small_buffer, "too_long_literal");  // S3: buffer overflow
    int* leak = new int[16];  // S4: memory leak
    leak[0] = 42;
    int* null_pointer = nullptr;
    std::cout << *null_pointer << small_buffer[0];  // S5: null dereference
}
// END STATIC DEFECTS

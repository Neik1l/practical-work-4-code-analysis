Команда сборки (Ubuntu/WSL):

```bash
mkdir -p build
g++ -std=c++17 -Wall -Wextra -Wpedantic cpp_app/equipment.cpp -o build/equipment
./build/equipment --case normal
```

Для запуска автоматизированной проверки выполните `python tools/analyze_dynamic.py` из корня репозитория.

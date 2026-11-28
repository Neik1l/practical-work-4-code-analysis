#!/usr/bin/env bash
# Optional local extraction when the system package manager is busy.
set -euo pipefail
cd "$(dirname "$0")/.."
mkdir -p .tools/debs .tools/root .tools/bin
cd .tools/debs
apt-get download cppcheck libtinyxml2-10
for package in *.deb; do dpkg-deb -x "$package" ../root; done
cd ../..
mkdir -p .tools/root/usr/bin/cfg
cp .tools/root/usr/lib/x86_64-linux-gnu/cppcheck/cfg/* .tools/root/usr/bin/cfg/
cat > .tools/bin/flawfinder <<'EOF'
#!/usr/bin/env bash
root="$(cd "$(dirname "$0")/../.." && pwd)"
exec "$root/.venv/bin/python" -m flawfinder "$@"
EOF
cat > .tools/bin/cppcheck <<'EOF'
#!/usr/bin/env bash
root="$(cd "$(dirname "$0")/../root" && pwd)"
export LD_LIBRARY_PATH="$root/usr/lib/x86_64-linux-gnu:${LD_LIBRARY_PATH:-}"
exec "$root/usr/bin/cppcheck" --library="$root/usr/lib/x86_64-linux-gnu/cppcheck/cfg/std.cfg" "$@"
EOF
chmod +x .tools/bin/*
echo 'Local C++ tools are ready in .tools/bin'

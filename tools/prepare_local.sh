#!/usr/bin/env bash
# Recover the verified local cache used for this notebook's experiment.
set -euo pipefail
cd "$(dirname "$0")/.."
mkdir -p .tools/root .tools/bin
for package in /tmp/lab4-complete-debs/*.deb; do
    dpkg-deb -x "$package" .tools/root
done
cat > .tools/bin/clang++ <<'EOF'
#!/usr/bin/env bash
root="$(cd "$(dirname "$0")/../root" && pwd)"
export LD_LIBRARY_PATH="$root/usr/lib/x86_64-linux-gnu:${LD_LIBRARY_PATH:-}"
exec "$root/usr/bin/clang++-17" "$@"
EOF
cat > .tools/bin/cppcheck <<'EOF'
#!/usr/bin/env bash
root="$(cd "$(dirname "$0")/../root" && pwd)"
export LD_LIBRARY_PATH="$root/usr/lib/x86_64-linux-gnu:${LD_LIBRARY_PATH:-}"
exec "$root/usr/bin/cppcheck" --library="$root/usr/lib/x86_64-linux-gnu/cppcheck/cfg/std.cfg" "$@"
EOF
chmod +x .tools/bin/*
.tools/bin/cppcheck --version
.tools/bin/clang++ --version

#!/bin/bash
cd "$(dirname "$0")/System" || exit 1
for pg_python in python3 /opt/homebrew/bin/python3 /usr/local/bin/python3 python3.12 python3.11 python3.10; do
    if "$pg_python" -c "import sys; assert sys.version_info >= (3,10)" 2>/dev/null; then
        "$pg_python" bootstrap.py generator "$@"
        result=$?
        if [ -t 0 ] && [ "$#" = 0 ]; then read -r -p "Press Return to close. "; fi
        exit "$result"
    fi
done
echo "Install Python 3.10 or newer and run this launcher again."
if [ -t 0 ]; then read -r -p "Press Return to close. "; fi
exit 1

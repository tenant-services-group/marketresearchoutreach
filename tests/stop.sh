#!/usr/bin/env bash
cd "$(dirname "$0")"
for f in logs/server-*.pid; do [ -f "$f" ] && kill "$(cat "$f")" 2>/dev/null; rm -f "$f"; done
exit 0

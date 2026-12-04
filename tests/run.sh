#!/usr/bin/env bash
# Runs every check against local copies of the tool:  bash tests/run.sh
# Nothing outside this machine is called: Microsoft sign-in, the report reader, the AI model and
# Table Storage are all stood in for by tests/dev-server.js.
cd "$(dirname "$0")" || exit 1
[ -d node_modules ] || npm install --no-audit --no-fund >/dev/null || exit 1
[ -d ../api/node_modules ] || (cd ../api && npm install --no-audit --no-fund >/dev/null) || exit 1
[ -f fx/layout.pdf ] || python3 fx/make-fixtures.py || exit 1
bash start.sh || exit 1
status=0
echo "== API =="
node api-test.js || status=1
echo "== Page (browser) =="
node e2e-test.js || status=1
bash stop.sh
exit $status

#!/usr/bin/env bash
# Starts the local copies of the tool the checks run against (stand-ins for every outside service).
#   4380  everything set up        4381  the report reader, Pipedrive, the error emails and the Market Survey tool's templates not set up (NO_AI, NO_PD, NO_MAIL, NO_SURVEY)
cd "$(dirname "$0")" && mkdir -p logs
bash stop.sh >/dev/null 2>&1
PORT=4380 node dev-server.js > logs/server-4380.log 2>&1 &
echo $! > logs/server-4380.pid
PORT=4381 NO_AI=1 NO_PD=1 NO_MAIL=1 NO_SURVEY=1 node dev-server.js > logs/server-4381.log 2>&1 &
echo $! > logs/server-4381.pid
for i in $(seq 1 40); do
  curl -sf localhost:4380/api/config >/dev/null && curl -sf localhost:4381/api/config >/dev/null && { echo "servers up on 4380 and 4381"; exit 0; }
  sleep 0.25
done
echo "servers did not start; see tests/logs/"; exit 1

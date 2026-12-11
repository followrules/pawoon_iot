#!/bin/sh
# Build binary all_sim_sn_finder di folder ini.
set -e
cd "$(dirname "$0")"
go build -trimpath -ldflags="-s -w" -o all_sim_sn_finder .
echo "ok -> $(pwd)/all_sim_sn_finder"

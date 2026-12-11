#!/bin/sh
# Build binary all_sim_sn_finder di folder ini (platform mesin saat ini).
set -e
cd "$(dirname "$0")"
go build -o all_sim_sn_finder .
echo "built: $(pwd)/all_sim_sn_finder"
echo "run  : ./all_sim_sn_finder"

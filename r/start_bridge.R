# start_bridge.R
# Convenience entry point. Run this from the repository root:
#   source("r\\start_bridge.R")

source("r\\trex_bridge.R")
start_trex_bridge(host = "127.0.0.1", port = 8765)

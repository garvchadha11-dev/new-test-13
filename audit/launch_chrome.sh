#!/bin/bash
# Launches Chrome with CDP on port 9222, persistent profile, opens FTA portal.
# Log in once — profile persists across runs.
PROFILE_DIR="/tmp/fta-chrome-profile"
mkdir -p "$PROFILE_DIR"
/Applications/Google\ Chrome.app/Contents/MacOS/Google\ Chrome \
  --remote-debugging-port=9222 \
  --user-data-dir="$PROFILE_DIR" \
  "https://eservices.tax.gov.ae/#/Logon" &
echo "Chrome launched. CDP on :9222. Profile: $PROFILE_DIR"
echo "Log in, navigate to a declaration panel, then run probe.py."

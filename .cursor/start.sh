#!/usr/bin/env bash
#
# Per-boot startup: ensure a virtual X display (:99) is available so the
# OpenGL demo can render headlessly via Mesa software rendering.
#
# Idempotent: does nothing if an Xvfb server already owns display :99.
# Returns after the display is ready (does not stay attached).

set -euo pipefail

DISPLAY_NUM=":99"
LOCK_FILE="/tmp/.X99-lock"

# Cloud Agent VMs often already have a virtual display (VNC) on :99.
# Reuse it instead of fighting Xvfb for the same display.
if DISPLAY="${DISPLAY_NUM}" xdpyinfo >/dev/null 2>&1; then
  echo "Display ${DISPLAY_NUM} is already available."
  exit 0
fi

if [ -e "${LOCK_FILE}" ] && pgrep -x Xvfb >/dev/null 2>&1; then
  echo "Xvfb already running on ${DISPLAY_NUM}."
  exit 0
fi

rm -f "${LOCK_FILE}"

echo "Starting Xvfb on ${DISPLAY_NUM} (1200x900x24)."
Xvfb "${DISPLAY_NUM}" -screen 0 1200x900x24 -ac +extension GLX +render -noreset \
  >/tmp/xvfb.log 2>&1 &

for _ in $(seq 1 30); do
  if DISPLAY="${DISPLAY_NUM}" xdpyinfo >/dev/null 2>&1; then
    echo "Xvfb is ready on ${DISPLAY_NUM}."
    exit 0
  fi
  sleep 0.5
done

echo "Xvfb failed to become ready on ${DISPLAY_NUM}." >&2
cat /tmp/xvfb.log >&2 || true
exit 1

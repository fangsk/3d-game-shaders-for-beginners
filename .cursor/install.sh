#!/usr/bin/env bash
#
# Idempotent environment bootstrap for "3D Game Shaders For Beginners".
#
# Installs the Panda3D 1.10 SDK (C++ headers + libraries), the toolchain
# needed to compile the C++ demo, and a headless OpenGL stack (Xvfb + Mesa
# software rendering) so the demo can run without a physical GPU/display.
# Finally it builds the demo executable.
#
# Safe to run repeatedly: every step checks for existing state first.

set -euo pipefail

PANDA_VERSION="1.10.16"
PANDA_CODENAME="noble"
PANDA_DEB_URL="https://www.panda3d.org/download/panda3d-${PANDA_VERSION}/panda3d1.10_${PANDA_VERSION}~${PANDA_CODENAME}_amd64.deb"

REPO_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd -P)"
DEMO_DIR="${REPO_ROOT}/demonstration"

SUDO=""
if [ "$(id -u)" -ne 0 ]; then
  SUDO="sudo"
fi

echo "==> Installing system packages (build tools + headless OpenGL stack)"
export DEBIAN_FRONTEND=noninteractive
$SUDO apt-get update -qq
$SUDO apt-get install -y --no-install-recommends \
  build-essential \
  ca-certificates \
  curl \
  python3-dev \
  libeigen3-dev \
  xvfb \
  x11-apps \
  x11-utils \
  xdotool \
  libgl1-mesa-dri \
  libglx-mesa0 \
  libegl1

echo "==> Installing Panda3D ${PANDA_VERSION} SDK"
if dpkg -s panda3d1.10 >/dev/null 2>&1; then
  echo "    Panda3D already installed; skipping download."
else
  tmp_deb="$(mktemp --suffix=.deb)"
  curl -fsSL "${PANDA_DEB_URL}" -o "${tmp_deb}"
  # apt resolves the many runtime dependencies (libgl1, nvidia-cg-toolkit, ...).
  $SUDO apt-get install -y "${tmp_deb}"
  rm -f "${tmp_deb}"
fi

# Resolve Panda3D + Python include/library locations from the installed SDK.
P3D_INCLUDE_PATH="/usr/include/panda3d"
P3D_LIB_PATH="$(dirname "$(dpkg -L panda3d1.10 | grep -m1 '/libpanda\.so$')")"
PYTHON_INCLUDE_PATH="$(python3 -c 'import sysconfig; print(sysconfig.get_path("include"))')"
EIGEN_INCLUDE_PATH="/usr/include/eigen3"

echo "    P3D_INCLUDE_PATH   = ${P3D_INCLUDE_PATH}"
echo "    P3D_LIB_PATH       = ${P3D_LIB_PATH}"
echo "    PYTHON_INCLUDE_PATH= ${PYTHON_INCLUDE_PATH}"

echo "==> Building the demo"
cd "${DEMO_DIR}"
g++ \
  -Wfatal-errors \
  -c src/main.cxx \
  -o 3d-game-shaders-for-beginners.o \
  -std=gnu++11 \
  -O3 \
  -I"${PYTHON_INCLUDE_PATH}" \
  -I"${EIGEN_INCLUDE_PATH}" \
  -I"${P3D_INCLUDE_PATH}"

g++ \
  3d-game-shaders-for-beginners.o \
  -o 3d-game-shaders-for-beginners \
  -L"${P3D_LIB_PATH}" \
  -lp3framework \
  -lpanda \
  -lpandafx \
  -lpandaexpress \
  -lpandaphysics \
  -lp3dtoolconfig \
  -lp3dtool \
  -lpthread

echo "==> Build complete: ${DEMO_DIR}/3d-game-shaders-for-beginners"

# Make the headless display + software-GL settings the default for interactive
# shells so `./3d-game-shaders-for-beginners` just works. Idempotent.
BASHRC="${HOME}/.bashrc"
MARKER="# >>> 3d-game-shaders headless display >>>"
if [ -f "${BASHRC}" ] && ! grep -qF "${MARKER}" "${BASHRC}"; then
  {
    echo ""
    echo "${MARKER}"
    echo "export DISPLAY=:99"
    echo "export LIBGL_ALWAYS_SOFTWARE=1"
    echo "export GALLIUM_DRIVER=llvmpipe"
    echo "# <<< 3d-game-shaders headless display <<<"
  } >> "${BASHRC}"
  echo "==> Added headless display env exports to ${BASHRC}"
fi

echo "==> Environment setup finished."

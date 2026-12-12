#!/usr/bin/env bash
# Tabula installer: installs build/runtime dependencies, builds a release binary,
# and installs it with a desktop entry, icons and file associations.
#
# Usage:
#   ./install.sh              # install for the current user (~/.local)
#   ./install.sh --system     # install system-wide (/usr/local, needs sudo)
#   ./install.sh --no-deps    # skip installing system packages
#   ./install.sh --uninstall  # remove Tabula (add --system for a system install)

set -euo pipefail

APP=tabula
NAME="Tabula"
SRC_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SYSTEM=0
DEPS=1
UNINSTALL=0

for arg in "$@"; do
    case "$arg" in
        --system) SYSTEM=1 ;;
        --no-deps) DEPS=0 ;;
        --uninstall) UNINSTALL=1 ;;
        -h|--help)
            sed -n '2,11p' "$0" | sed 's/^# \{0,1\}//'
            exit 0 ;;
        *) echo "Unknown option: $arg" >&2; exit 1 ;;
    esac
done

info()  { printf '\033[1;35m==>\033[0m %s\n' "$*"; }
warn()  { printf '\033[1;33mWarning:\033[0m %s\n' "$*" >&2; }
fail()  { printf '\033[1;31mError:\033[0m %s\n' "$*" >&2; exit 1; }

SUDO=""
if [ "$(id -u)" -ne 0 ]; then
    if command -v sudo >/dev/null 2>&1; then SUDO="sudo"; fi
fi

if [ "$SYSTEM" -eq 1 ]; then
    PREFIX=/usr/local
    BIN_DIR="$PREFIX/bin"
    SHARE_DIR="$PREFIX/share"
    INSTALL_SUDO="$SUDO"
else
    PREFIX="$HOME/.local"
    BIN_DIR="$PREFIX/bin"
    SHARE_DIR="${XDG_DATA_HOME:-$HOME/.local/share}"
    INSTALL_SUDO=""
fi
APPS_DIR="$SHARE_DIR/applications"
ICON_ROOT="$SHARE_DIR/icons/hicolor"

# ---------------------------------------------------------------------------
# Uninstall
# ---------------------------------------------------------------------------
if [ "$UNINSTALL" -eq 1 ]; then
    info "Removing $NAME from $PREFIX"
    $INSTALL_SUDO rm -f "$BIN_DIR/$APP" "$APPS_DIR/$APP.desktop"
    for s in 16 32 48 64 128 256 512; do
        $INSTALL_SUDO rm -f "$ICON_ROOT/${s}x${s}/apps/$APP.png"
    done
    command -v update-desktop-database >/dev/null 2>&1 && $INSTALL_SUDO update-desktop-database "$APPS_DIR" >/dev/null 2>&1 || true
    command -v gtk-update-icon-cache >/dev/null 2>&1 && $INSTALL_SUDO gtk-update-icon-cache -q -t "$ICON_ROOT" >/dev/null 2>&1 || true
    info "Done. (Your recent-files list in ~/.config/tabula was left in place.)"
    exit 0
fi

# ---------------------------------------------------------------------------
# System dependencies
# ---------------------------------------------------------------------------
install_deps() {
    if command -v apt-get >/dev/null 2>&1; then
        info "Installing dependencies with apt"
        $SUDO apt-get update
        $SUDO apt-get install -y \
            build-essential pkg-config curl ca-certificates \
            libfontconfig1-dev libfreetype6-dev \
            libxkbcommon-dev libxkbcommon-x11-0 libwayland-dev \
            libx11-dev libxcursor-dev libxrandr-dev libxi-dev libx11-xcb-dev \
            libgl1-mesa-dev libegl1-mesa-dev \
            xdg-desktop-portal zenity desktop-file-utils imagemagick \
            fonts-crosextra-carlito fonts-crosextra-caladea fonts-liberation2 fonts-dejavu-core \
            || warn "Some packages could not be installed; continuing."
        # Prefer a GTK portal backend for native file dialogs where available
        $SUDO apt-get install -y xdg-desktop-portal-gtk >/dev/null 2>&1 || true
    elif command -v dnf >/dev/null 2>&1; then
        info "Installing dependencies with dnf"
        $SUDO dnf install -y \
            gcc gcc-c++ make pkgconf-pkg-config curl \
            fontconfig-devel freetype-devel \
            libxkbcommon-devel libxkbcommon-x11 wayland-devel \
            libX11-devel libXcursor-devel libXrandr-devel libXi-devel \
            mesa-libGL-devel mesa-libEGL-devel \
            xdg-desktop-portal xdg-desktop-portal-gtk zenity desktop-file-utils ImageMagick \
            google-carlito-fonts google-crosextra-caladea-fonts liberation-fonts dejavu-sans-fonts \
            || warn "Some packages could not be installed; continuing."
    elif command -v pacman >/dev/null 2>&1; then
        info "Installing dependencies with pacman"
        $SUDO pacman -Sy --needed --noconfirm \
            base-devel pkgconf curl \
            fontconfig freetype2 libxkbcommon libxkbcommon-x11 wayland \
            libx11 libxcursor libxrandr libxi mesa \
            xdg-desktop-portal xdg-desktop-portal-gtk zenity desktop-file-utils imagemagick \
            ttf-carlito ttf-caladea ttf-liberation ttf-dejavu \
            || warn "Some packages could not be installed; continuing."
    elif command -v zypper >/dev/null 2>&1; then
        info "Installing dependencies with zypper"
        $SUDO zypper --non-interactive install \
            gcc gcc-c++ make pkg-config curl \
            fontconfig-devel freetype2-devel \
            libxkbcommon-devel libxkbcommon-x11-0 wayland-devel \
            libX11-devel libXcursor-devel libXrandr-devel libXi-devel \
            Mesa-libGL-devel Mesa-libEGL-devel \
            xdg-desktop-portal xdg-desktop-portal-gtk zenity desktop-file-utils ImageMagick \
            google-carlito-fonts liberation-fonts dejavu-fonts \
            || warn "Some packages could not be installed; continuing."
    else
        warn "Unknown package manager. Please install a C toolchain, pkg-config, fontconfig/freetype dev files, libxkbcommon, Wayland/X11 dev files, Mesa GL/EGL, xdg-desktop-portal (or zenity) and the Carlito/Liberation fonts manually."
    fi
}

ensure_rust() {
    if [ -f "$HOME/.cargo/env" ]; then
        # shellcheck disable=SC1091
        . "$HOME/.cargo/env"
    fi
    local need=1
    if command -v cargo >/dev/null 2>&1; then
        local ver
        ver="$(rustc --version | awk '{print $2}')"
        local major minor
        major="${ver%%.*}"; minor="$(echo "$ver" | cut -d. -f2)"
        if [ "$major" -gt 1 ] || { [ "$major" -eq 1 ] && [ "$minor" -ge 95 ]; }; then
            need=0
        else
            info "Rust $ver is too old (Tabula needs 1.95 or newer)."
            if command -v rustup >/dev/null 2>&1; then
                rustup update stable && need=0
            fi
        fi
    fi
    if [ "$need" -eq 1 ]; then
        info "Installing the Rust toolchain via rustup"
        curl --proto '=https' --tlsv1.2 -sSf https://sh.rustup.rs | sh -s -- -y --profile minimal
        # shellcheck disable=SC1091
        . "$HOME/.cargo/env"
    fi
    info "Using $(rustc --version)"
}

if [ "$DEPS" -eq 1 ]; then
    install_deps
fi
ensure_rust

# ---------------------------------------------------------------------------
# Build
# ---------------------------------------------------------------------------
info "Building $NAME (release). The first build downloads crates and can take several minutes."
cd "$SRC_DIR"
cargo build --release --locked 2>/dev/null || cargo build --release
BIN="$SRC_DIR/target/release/$APP"
[ -x "$BIN" ] || fail "Build failed: $BIN not found"

# ---------------------------------------------------------------------------
# Install
# ---------------------------------------------------------------------------
info "Installing to $PREFIX"
$INSTALL_SUDO mkdir -p "$BIN_DIR" "$APPS_DIR"
$INSTALL_SUDO install -m 0755 "$BIN" "$BIN_DIR/$APP"

for s in 16 32 48 64 128 256 512; do
    $INSTALL_SUDO mkdir -p "$ICON_ROOT/${s}x${s}/apps"
    if [ -f "$SRC_DIR/assets/$APP-$s.png" ]; then
        $INSTALL_SUDO install -m 0644 "$SRC_DIR/assets/$APP-$s.png" "$ICON_ROOT/${s}x${s}/apps/$APP.png"
    elif command -v convert >/dev/null 2>&1; then
        convert "$SRC_DIR/assets/$APP.png" -resize "${s}x${s}" "/tmp/$APP-$s.png"
        $INSTALL_SUDO install -m 0644 "/tmp/$APP-$s.png" "$ICON_ROOT/${s}x${s}/apps/$APP.png"
    fi
done

DESKTOP_TMP="$(mktemp)"
cat > "$DESKTOP_TMP" <<EOF
[Desktop Entry]
Type=Application
Name=$NAME
GenericName=Spreadsheet
Comment=Fast spreadsheet for accountants (opens XLSX, XLS, ODS and CSV)
Exec=$BIN_DIR/$APP %f
Icon=$APP
Terminal=false
Categories=Office;Spreadsheet;Finance;
Keywords=excel;spreadsheet;xlsx;ods;csv;accounts;
MimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;application/vnd.ms-excel;application/vnd.ms-excel.sheet.macroEnabled.12;application/vnd.oasis.opendocument.spreadsheet;text/csv;text/tab-separated-values;
StartupWMClass=$APP
StartupNotify=true
EOF
$INSTALL_SUDO install -m 0644 "$DESKTOP_TMP" "$APPS_DIR/$APP.desktop"
rm -f "$DESKTOP_TMP"

command -v update-desktop-database >/dev/null 2>&1 && $INSTALL_SUDO update-desktop-database "$APPS_DIR" >/dev/null 2>&1 || true
command -v gtk-update-icon-cache >/dev/null 2>&1 && $INSTALL_SUDO gtk-update-icon-cache -q -t "$ICON_ROOT" >/dev/null 2>&1 || true

if [ "$SYSTEM" -eq 0 ] && ! echo ":$PATH:" | grep -q ":$BIN_DIR:"; then
    warn "$BIN_DIR is not on your PATH. Add this to your shell profile:  export PATH=\"$BIN_DIR:\$PATH\""
fi

info "$NAME installed. Launch it from your applications menu or run: $APP [file.xlsx]"

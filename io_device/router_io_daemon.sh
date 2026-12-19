#!/bin/sh
# Lightweight External I/O Device Simulator for OpenWrt / Minimal Linux (BusyBox ash + socat).
# Usage:
#   sh router_io_daemon.sh [KERNEL_HOST] [KERNEL_PORT] [LISTEN_PORT] [DELAY_SEC]
# Example:
#   sh router_io_daemon.sh 192.168.1.232 9001 9000 1

KERNEL_HOST="${1:-${OS_SIM_KERNEL_HOST:-127.0.0.1}}"
KERNEL_PORT="${2:-${OS_SIM_KERNEL_PORT:-9001}}"
LISTEN_PORT="${3:-${OS_SIM_LISTEN_PORT:-9000}}"
DELAY_SEC="${4:-${OS_SIM_DELAY:-1}}"

if [ "$1" = "--handle" ]; then
    # Child handler invoked by socat for each incoming connection
    K_HOST="$2"
    K_PORT="$3"
    D_SEC="$4"
    while IFS= read -r line; do
        [ -z "$line" ] && continue
        echo "$line" | grep -q '"IO_REQ"' || continue

        pid=$(echo "$line" | sed -n 's/.*"pid"[[:space:]]*:[[:space:]]*\([0-9][0-9]*\).*/\1/p')
        device=$(echo "$line" | sed -n 's/.*"device"[[:space:]]*:[[:space:]]*"\([^"]*\)".*/\1/p')
        op=$(echo "$line" | sed -n 's/.*"op"[[:space:]]*:[[:space:]]*"\([^"]*\)".*/\1/p')
        [ -z "$pid" ] && continue
        [ -z "$device" ] && device="router_dev"

        echo "[IO_REQ] pid=$pid device=$device op=$op" >&2

        # Flash first available LED on OpenWrt if present
        LED_PATH=$(ls -d /sys/class/leds/* 2>/dev/null | head -n 1)
        if [ -n "$LED_PATH" ] && [ -w "$LED_PATH/brightness" ]; then
            echo 1 > "$LED_PATH/brightness" 2>/dev/null
        fi

        sleep "$D_SEC"

        if [ -n "$LED_PATH" ] && [ -w "$LED_PATH/brightness" ]; then
            echo 0 > "$LED_PATH/brightness" 2>/dev/null
        fi

        LOAD=$(cat /proc/loadavg 2>/dev/null | awk '{print $1" "$2" "$3}')
        [ -z "$LOAD" ] && LOAD="openwrt-device"

        RESP="{\"type\":\"IRQ_DONE\",\"pid\":$pid,\"device\":\"$device\",\"status\":\"OK\",\"payload\":\"$LOAD\"}"
        printf '%s\n' "$RESP" | socat - "TCP:${K_HOST}:${K_PORT},connect-timeout=5" 2>/dev/null
        echo "[IRQ_DONE -> ${K_HOST}:${K_PORT}] pid=$pid device=$device" >&2
    done
    exit 0
fi

if ! command -v socat >/dev/null 2>&1; then
    echo "Error: socat is required. Install on OpenWrt with: opkg update && opkg install socat" >&2
    exit 1
fi

SELF_PATH=$(cd "$(dirname "$0")" && pwd)/$(basename "$0")
echo "OS-Sim Lightweight Router I/O Daemon listening on 0.0.0.0:${LISTEN_PORT} -> Kernel ${KERNEL_HOST}:${KERNEL_PORT} (delay=${DELAY_SEC}s)"
exec socat "TCP-LISTEN:${LISTEN_PORT},reuseaddr,fork" "EXEC:\"$SELF_PATH --handle $KERNEL_HOST $KERNEL_PORT $DELAY_SEC\""

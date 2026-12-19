#!/bin/sh
# Lightweight External I/O Device Simulator for OpenWrt / Minimal Linux (BusyBox ash + socat).
# Usage:
#   sh router_io_daemon.sh [KERNEL_HOST] [KERNEL_PORT] [LISTEN_PORT] [DELAY_SEC] [MODE: auto|button]
# Example (auto 1s delay + real sensor + LED flash):
#   sh router_io_daemon.sh 192.168.1.124 9001 9000 1 auto
# Example (wait for physical router button or Enter key):
#   sh router_io_daemon.sh 192.168.1.124 9001 9000 1 button

KERNEL_HOST="${1:-${OS_SIM_KERNEL_HOST:-127.0.0.1}}"
KERNEL_PORT="${2:-${OS_SIM_KERNEL_PORT:-9001}}"
LISTEN_PORT="${3:-${OS_SIM_LISTEN_PORT:-9000}}"
DELAY_SEC="${4:-${OS_SIM_DELAY:-1}}"
IO_MODE="${5:-${OS_SIM_IO_MODE:-auto}}"

read_real_telemetry() {
    LOAD=$(cat /proc/loadavg 2>/dev/null | awk '{print $1}')
    [ -z "$LOAD" ] && LOAD="0.00"
    RX=$(cat /sys/class/net/br-lan/statistics/rx_bytes 2>/dev/null || cat /sys/class/net/eth0/statistics/rx_bytes 2>/dev/null || echo 0)
    CLIENTS=$(grep -c '0x2' /proc/net/arp 2>/dev/null || echo 1)
    echo "load=${LOAD} rx=${RX}B clients=${CLIENTS}"
}

wait_button_or_delay() {
    D_SEC="$1"
    MODE="$2"
    if [ "$MODE" = "button" ]; then
        echo "  >>> [WAITING] Press router physical button (or Enter) to fire IRQ_DONE..." >&2
        if [ -r /sys/kernel/debug/gpio ]; then
            SNAP1=$(grep -E 'in\s+(hi|lo)' /sys/kernel/debug/gpio 2>/dev/null)
            while true; do
                sleep 0.15 2>/dev/null || sleep 1
                SNAP2=$(grep -E 'in\s+(hi|lo)' /sys/kernel/debug/gpio 2>/dev/null)
                [ "$SNAP1" != "$SNAP2" ] && break
                if read -r -t 0 _ 2>/dev/null; then
                    break
                fi
            done
        else
            read -r _ </dev/tty 2>/dev/null || sleep "$D_SEC"
        fi
    else
        sleep "$D_SEC"
    fi
}

if [ "$1" = "--handle" ]; then
    K_HOST="$2"
    K_PORT="$3"
    D_SEC="$4"
    MODE="$5"
    while IFS= read -r line; do
        [ -z "$line" ] && continue
        echo "$line" | grep -q '"IO_REQ"' || continue

        pid=$(echo "$line" | sed -n 's/.*"pid"[[:space:]]*:[[:space:]]*\([0-9][0-9]*\).*/\1/p')
        device=$(echo "$line" | sed -n 's/.*"device"[[:space:]]*:[[:space:]]*"\([^"]*\)".*/\1/p')
        op=$(echo "$line" | sed -n 's/.*"op"[[:space:]]*:[[:space:]]*"\([^"]*\)".*/\1/p')
        [ -z "$pid" ] && continue
        [ -z "$device" ] && device="router_dev"

        echo "[IO_REQ] pid=$pid device=$device op=$op" >&2

        LED_PATH=$(ls -d /sys/class/leds/* 2>/dev/null | head -n 1)
        if [ -n "$LED_PATH" ] && [ -w "$LED_PATH/brightness" ]; then
            echo 1 > "$LED_PATH/brightness" 2>/dev/null
        fi

        wait_button_or_delay "$D_SEC" "$MODE"

        if [ -n "$LED_PATH" ] && [ -w "$LED_PATH/brightness" ]; then
            echo 0 > "$LED_PATH/brightness" 2>/dev/null
        fi

        TELEMETRY=$(read_real_telemetry)
        RESP="{\"type\":\"IRQ_DONE\",\"pid\":$pid,\"device\":\"$device\",\"status\":\"OK\",\"payload\":\"$TELEMETRY\"}"
        printf '%s\n' "$RESP" | socat - "TCP:${K_HOST}:${K_PORT},connect-timeout=5" 2>/dev/null
        echo "[IRQ_DONE -> ${K_HOST}:${K_PORT}] pid=$pid device=$device ($TELEMETRY)" >&2
    done
    exit 0
fi

if ! command -v socat >/dev/null 2>&1; then
    echo "Error: socat is required. Install on OpenWrt with: opkg update && opkg install socat" >&2
    exit 1
fi

SELF_PATH=$(cd "$(dirname "$0")" && pwd)/$(basename "$0")
echo "OS-Sim Router I/O Daemon on 0.0.0.0:${LISTEN_PORT} -> Kernel ${KERNEL_HOST}:${KERNEL_PORT} (delay=${DELAY_SEC}s, mode=${IO_MODE})"
exec socat "TCP-LISTEN:${LISTEN_PORT},reuseaddr,fork" "SYSTEM:${SELF_PATH} --handle ${KERNEL_HOST} ${KERNEL_PORT} ${DELAY_SEC} ${IO_MODE}"

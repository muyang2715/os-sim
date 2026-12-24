#!/bin/sh
# Cudy TR1200 (OpenWrt Linux 6.6 MIPS) 嵌入式 OS 内核实时 ANSI 动画演示
# 零外部依赖（纯 BusyBox ash），实时采样 /proc/meminfo /proc/stat /proc/interrupts

STEPS=${1:-10}
ESC=$(printf '\033')
RST="${ESC}[0m"
BOLD="${ESC}[1m"
DIM="${ESC}[2m"
CYN="${ESC}[36m"
GRN="${ESC}[32m"
YLW="${ESC}[33m"
RED="${ESC}[31m"
WHT="${ESC}[97m"

draw_bar() {
  pct=$1
  w=28
  fill=$(( pct * w / 100 ))
  [ "$fill" -gt "$w" ] && fill=$w
  [ "$fill" -lt 0 ] && fill=0
  empty=$(( w - fill ))
  b=""
  i=0
  while [ "$i" -lt "$fill" ]; do b="${b}#"; i=$((i+1)); done
  e=""
  i=0
  while [ "$i" -lt "$empty" ]; do e="${e}-"; i=$((i+1)); done
  printf "[%s%s%s%s]" "$2" "$b" "$DIM" "$e$RST"
}

prev_ctxt=$(awk '/^ctxt/{print $2}' /proc/stat)
prev_intr=$(awk '/^intr/{print $2}' /proc/stat)

printf "${ESC}[?25l${ESC}[2J"
trap 'printf "${ESC}[?25h${RST}\n"; exit 0' INT TERM

n=1
while [ "$n" -le "$STEPS" ]; do
  mem_tot=$(awk '/^MemTotal:/{print $2}' /proc/meminfo)
  mem_avl=$(awk '/^MemAvailable:/{print $2}' /proc/meminfo)
  [ -z "$mem_avl" ] && mem_avl=$(awk '/^MemFree:/{print $2}' /proc/meminfo)
  slab=$(awk '/^Slab:/{print $2}' /proc/meminfo)
  cached=$(awk '/^Cached:/{print $2}' /proc/meminfo)
  mem_used=$(( mem_tot - mem_avl ))
  mem_pct=$(( mem_used * 100 / mem_tot ))

  cur_ctxt=$(awk '/^ctxt/{print $2}' /proc/stat)
  cur_intr=$(awk '/^intr/{print $2}' /proc/stat)
  d_ctxt=$(( cur_ctxt - prev_ctxt ))
  d_intr=$(( cur_intr - prev_intr ))
  prev_ctxt=$cur_ctxt
  prev_intr=$cur_intr

  load=$(awk '{print $1" "$2" "$3}' /proc/loadavg)
  procs=$(awk '/^procs_running/{print $2}' /proc/stat)
  arp_cnt=$(awk 'NR>1 && $4!="00:00:00:00:00:00"{c++} END{print c+0}' /proc/net/arp)

  intr_pct=$(( d_intr / 8 ))
  [ "$intr_pct" -gt 100 ] && intr_pct=100
  ctxt_pct=$(( d_ctxt / 12 ))
  [ "$ctxt_pct" -gt 100 ] && ctxt_pct=100

  printf "${ESC}[H"
  printf "${BOLD}${CYN}+------------------------------------------------------------------+\033[K\n"
  printf "|${WHT}  TR1200 OpenWrt MIPS · 嵌入式 Linux 6.6 内核实时脉搏 [%2d/%2d]     ${CYN}|\033[K\n" "$n" "$STEPS"
  printf "+------------------------------------------------------------------+${RST}\033[K\n\033[K\n"

  printf "  ${BOLD}物理内存页框${RST}  "
  draw_bar "$mem_pct" "$GRN"
  printf " ${BOLD}%d/%d KB${RST} (%d%%)\033[K\n" "$mem_used" "$mem_tot" "$mem_pct"

  printf "  ${BOLD}硬件中断/秒 ${RST}  "
  draw_bar "$intr_pct" "$YLW"
  printf " ${YLW}+%d IRQ/s${RST}  (总计 %s)\033[K\n" "$d_intr" "$cur_intr"

  printf "  ${BOLD}上下文切换/s${RST}  "
  draw_bar "$ctxt_pct" "$CYN"
  printf " ${CYN}+%d ctxt/s${RST} (运行态 %s)\033[K\n\033[K\n" "$d_ctxt" "$procs"

  printf "  ${DIM}页缓存 Cached:${RST} %s KB   ${DIM}内核 Slab:${RST} %s KB   ${DIM}ARP 在线:${RST} %s 台\033[K\n" "$cached" "$slab" "$arp_cnt"
  printf "  ${DIM}系统负载 Load:${RST} %s   ${DIM}内核版本:${RST} $(uname -r) ($(uname -m))\033[K\n\033[K\n" "$load"

  printf "  ${BOLD}实时硬件中断源 (/proc/interrupts Top 6):${RST}\033[K\n"
  awk 'NR>=2 && NR<=7 {printf "  \033[36m%-4s\033[0m %-10s %s %s %s\033[K\n", $1, $2, $3, $4, $5}' /proc/interrupts
  printf "\033[J"

  n=$((n + 1))
  [ "$n" -le "$STEPS" ] && sleep 1
done

printf "${ESC}[?25h${RST}\n${GRN}[完成] TR1200 嵌入式内核采样结束。${RST}\n"

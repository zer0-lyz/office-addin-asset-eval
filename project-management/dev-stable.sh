#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "$0")/.." && pwd)"
RUNTIME_DIR="${ROOT_DIR}/.dev-runtime"
DEV_PID_FILE="${RUNTIME_DIR}/dev.pid"
SERVICE_PID_FILE="${RUNTIME_DIR}/service.pid"
DEV_LOG="${RUNTIME_DIR}/dev.log"
SERVICE_LOG="${RUNTIME_DIR}/service.log"

mkdir -p "$RUNTIME_DIR"

log() {
  echo "[$(date '+%H:%M:%S')] $*"
}

listener_pid() {
  local port="$1"
  lsof -tiTCP:"$port" -sTCP:LISTEN 2>/dev/null | head -n 1 || true
}

is_pid_running() {
  local pid="$1"
  kill -0 "$pid" 2>/dev/null
}

wait_url_ok() {
  local url="$1"
  local retry="${2:-20}"
  local i=1
  while [ "$i" -le "$retry" ]; do
    if curl -skf "$url" >/dev/null 2>&1; then
      return 0
    fi
    sleep 1
    i=$((i + 1))
  done
  return 1
}

start_dev() {
  if wait_url_ok "https://localhost:3000/index.html" 1; then
    log "dev server 已就绪: https://localhost:3000"
    return 0
  fi

  local existing
  existing="$(listener_pid 3000)"
  if [ -n "$existing" ]; then
    log "发现 3000 端口已有进程 (PID=${existing})，沿用该进程。"
    if wait_url_ok "https://localhost:3000/index.html" 8; then
      return 0
    fi
    log "端口进程不可用，终止后重启 dev server。"
    kill "$existing" 2>/dev/null || true
    sleep 1
  fi

  log "启动 dev server..."
  (
    cd "$ROOT_DIR"
    nohup npm run dev >>"$DEV_LOG" 2>&1 &
    echo $! >"$DEV_PID_FILE"
  )

  if wait_url_ok "https://localhost:3000/index.html" 25; then
    log "dev server 启动成功。"
    return 0
  fi

  log "dev server 启动失败，最近日志："
  tail -n 40 "$DEV_LOG" || true
  return 1
}

start_service() {
  if curl -sf "http://127.0.0.1:8789/api/health" >/dev/null 2>&1; then
    log "local-service 已就绪: http://127.0.0.1:8789"
    return 0
  fi

  local existing
  existing="$(listener_pid 8789)"
  if [ -n "$existing" ]; then
    log "发现 8789 端口已有进程 (PID=${existing})，沿用该进程。"
    if curl -sf "http://127.0.0.1:8789/api/health" >/dev/null 2>&1; then
      return 0
    fi
    log "端口进程不可用，终止后重启 local-service。"
    kill "$existing" 2>/dev/null || true
    sleep 1
  fi

  log "启动 local-service..."
  (
    cd "$ROOT_DIR"
    nohup npm run service >>"$SERVICE_LOG" 2>&1 &
    echo $! >"$SERVICE_PID_FILE"
  )

  local i=1
  while [ "$i" -le 20 ]; do
    if curl -sf "http://127.0.0.1:8789/api/health" >/dev/null 2>&1; then
      log "local-service 启动成功。"
      return 0
    fi
    sleep 1
    i=$((i + 1))
  done

  log "local-service 启动失败，最近日志："
  tail -n 40 "$SERVICE_LOG" || true
  return 1
}

print_status() {
  local dev_pid svc_pid
  dev_pid="$(listener_pid 3000)"
  svc_pid="$(listener_pid 8789)"

  echo "=== dev stack status ==="
  if [ -n "$dev_pid" ] && wait_url_ok "https://localhost:3000/index.html" 1; then
    echo "dev:     RUNNING (pid=${dev_pid}) https://localhost:3000"
  else
    echo "dev:     STOPPED"
  fi

  if [ -n "$svc_pid" ] && curl -sf "http://127.0.0.1:8789/api/health" >/dev/null 2>&1; then
    echo "service: RUNNING (pid=${svc_pid}) http://127.0.0.1:8789"
  else
    echo "service: STOPPED"
  fi

  echo "logs:"
  echo "  ${DEV_LOG}"
  echo "  ${SERVICE_LOG}"
  echo
  echo "建议：Excel 侧载使用 ${ROOT_DIR}/manifest.local.xml"
}

stop_stack() {
  local pid
  if [ -f "$DEV_PID_FILE" ]; then
    pid="$(cat "$DEV_PID_FILE" 2>/dev/null || true)"
    if [ -n "${pid}" ] && is_pid_running "$pid"; then
      log "停止 dev server (PID=${pid})"
      kill "$pid" 2>/dev/null || true
    fi
    rm -f "$DEV_PID_FILE"
  fi

  if [ -f "$SERVICE_PID_FILE" ]; then
    pid="$(cat "$SERVICE_PID_FILE" 2>/dev/null || true)"
    if [ -n "${pid}" ] && is_pid_running "$pid"; then
      log "停止 local-service (PID=${pid})"
      kill "$pid" 2>/dev/null || true
    fi
    rm -f "$SERVICE_PID_FILE"
  fi

  # Fallback cleanup for orphan listeners.
  pid="$(listener_pid 3000)"
  if [ -n "$pid" ]; then
    log "清理遗留 3000 进程 (PID=${pid})"
    kill "$pid" 2>/dev/null || true
  fi
  pid="$(listener_pid 8789)"
  if [ -n "$pid" ]; then
    log "清理遗留 8789 进程 (PID=${pid})"
    kill "$pid" 2>/dev/null || true
  fi
}

start_stack() {
  start_dev
  start_service
  print_status
}

cmd="${1:-start}"
case "$cmd" in
  start)
    start_stack
    ;;
  status)
    print_status
    ;;
  stop)
    stop_stack
    print_status
    ;;
  restart)
    stop_stack
    start_stack
    ;;
  *)
    echo "Usage: $0 {start|status|stop|restart}"
    exit 1
    ;;
esac

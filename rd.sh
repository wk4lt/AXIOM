#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"
umask 077
unset PYTHONHOME
export PYTHONPATH="$PWD/vendor" PYTHONNOUSERSITE=1 PYTHONDONTWRITEBYTECODE=1
export RD_DATA="$PWD/data"
PY="$PWD/runtime/bin/python3"
mkdir -p data logs backup
if [[ -f config.env ]]; then source ./config.env; fi
port=${PORT:-8080}
host=${HOST:-0.0.0.0}
pidfile=logs/server.pid
running(){
 [[ -f "$pidfile" ]] && read -r pid <"$pidfile" && [[ "$pid" =~ ^[0-9]+$ ]] && kill -0 "$pid" 2>/dev/null && [[ "$(readlink /proc/"$pid"/cwd)" == "$PWD" ]] && grep -aq 'uvicorn' "/proc/$pid/cmdline"
}
stop(){
 if running; then
   kill -TERM "$pid"
   for i in {1..60}; do if ! running; then break; fi; sleep .25; done
   if running; then echo "仍在关闭，请稍后检查"; exit 1; fi
 fi
 rm -f "$pidfile"; echo "已停止"
}
start(){
 if running; then echo "正在运行 PID=$pid"; return; fi
 [[ -f data/.initialized && -s data/rd_platform.db ]] || { echo "请先执行 bash install.sh"; exit 1; }
 args=()
 proto=http
 if [[ -n "${CERT:-}${KEY:-}" ]]; then args=(--ssl-certfile "$CERT" --ssl-keyfile "$KEY"); proto=https; fi
 nohup "$PY" -m uvicorn app:app --host "$host" --port "$port" --no-proxy-headers --no-access-log "${args[@]}" >>logs/server.log 2>&1 </dev/null &
 echo $! >"$pidfile"
 for i in {1..80}; do
   sleep .25
   if ! running; then tail -20 logs/server.log; exit 1; fi
   if "$PY" -c "import socket,sys; socket.create_connection((sys.argv[1],int(sys.argv[2])),1).close()" "${host/0.0.0.0/127.0.0.1}" "$port" 2>/dev/null; then
     sleep .5
     if running; then echo "已启动 PID=$pid  $proto://$host:$port （0.0.0.0 请换成服务器 IP）"; return; fi
   fi
 done
 echo "请查看 logs/server.log"; exit 1
}
case "${1:-}" in
 install)
   [[ $(uname -m) == x86_64 ]] || exit 1
   "$PY" -c "import ssl,sqlite3,fastapi,uvicorn,sqlalchemy,openpyxl,defusedxml;print('SQLite',sqlite3.sqlite_version)"
   "$PY" app.py init
   touch data/.initialized
   echo "初始化完成，请执行 bash start.sh";;
 start) start;;
 stop) stop;;
 restart) stop; start;;
 status) if running; then echo "运行中 PID=$pid"; else echo "未运行"; fi;;
 backup) [[ -s data/rd_platform.db ]]; "$PY" app.py backup;;
 reset-password) stop; "$PY" app.py reset; echo "请重新启动服务";;
 *) echo "bash rd.sh install|start|stop|restart|status|backup|reset-password";;
esac

#!/bin/sh
set -eu

root=$(CDPATH='' cd -- "$(dirname -- "$0")" && pwd)
mode=install
if [ "${1-}" = '--uninstall' ]; then
  mode=uninstall
  shift
fi

runtime=''
case "$(uname -s)" in
  Darwin) embedded="${ANTIGRAVITY_USER_DATA_DIR:-$HOME/Library/Application Support/Antigravity}/bin/agy-node" ;;
  *) embedded="${ANTIGRAVITY_USER_DATA_DIR:-${XDG_CONFIG_HOME:-$HOME/.config}/Antigravity}/bin/agy-node" ;;
esac

if command -v node >/dev/null 2>&1; then
  if [ "$(node -p "Number(process.versions.node.split('.')[0])>=22" 2>/dev/null)" = true ]; then
    runtime=$(command -v node)
  fi
fi

if [ -z "$runtime" ] && [ -x "$embedded" ]; then
  if [ "$("$embedded" -p "Number(process.versions.node.split('.')[0])>=22" 2>/dev/null)" = true ]; then
    runtime=$embedded
  fi
fi

if [ -z "$runtime" ]; then
  printf '%s\n' 'Node.js >= 22 is required. Install Node.js 22+ or launch Antigravity once first.' >&2
  exit 1
fi

exec "$runtime" "$root/scripts/$mode.mjs" "$@"

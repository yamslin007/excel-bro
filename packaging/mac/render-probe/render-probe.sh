#!/bin/bash
# Explicit, reversible CSS-only probe. Does not call WPS, the API or a workbook.
set -euo pipefail
umask 077

MODE="${1:-status}"
FRONTEND="${2:-/Applications/Excel Bro/wps-frontend}"
SCRIPT_DIR="$(cd -P -- "$(dirname -- "$0")" && pwd)"
case "$MODE" in apply|restore|status) ;; *) echo 'Usage: bash render-probe.sh apply|restore|status [wps-frontend-directory]' >&2; exit 2 ;; esac
fail() { echo "$*" >&2; exit 1; }
if command -v shasum >/dev/null 2>&1; then SHA_TOOL=shasum
elif command -v sha256sum >/dev/null 2>&1; then SHA_TOOL=sha256sum
else fail '没有 SHA-256 工具，未修改。'; fi
sha() {
  if [[ "$SHA_TOOL" == shasum ]]; then shasum -a 256 "$1"
  else sha256sum "$1"; fi | awk '{print $1}'
}

[[ -d "$FRONTEND" && ! -L "$FRONTEND" ]] || fail 'WPS 前端目录不存在或是符号链接，未修改。'
FRONTEND="$(cd -P -- "$FRONTEND" && pwd)"
[[ "$(basename -- "$FRONTEND")" == 'wps-frontend' ]] || fail '只允许指定 wps-frontend 目录，未修改。'
INDEX="$FRONTEND/index.html"
BACKUP="$FRONTEND/.render-probe-20261106"
CSS="$FRONTEND/excel-bro-render-probe-20261106.css"
[[ -f "$INDEX" && ! -L "$INDEX" && ! -L "$BACKUP" && ! -L "$CSS" ]] || fail '入口或诊断路径异常，未修改。'
grep -q '<title>Excel Bro for WPS</title>' "$INDEX" || fail '不是已知 WPS 入口，未修改。'

if [[ "$MODE" == status ]]; then
  if grep -q 'data-excel-bro-render-probe="20261106"' "$INDEX"; then
    echo '诊断 CSS 已接入；是否在活窗格生效仍需核对黄色标识。'
  else
    echo '入口未接入绘制诊断。'
  fi
  echo "index.sha256=$(sha "$INDEX")"
  exit 0
fi

[[ -w "$FRONTEND" ]] || fail '没有前端目录写入权限，未修改。需要由管理这份测试安装的用户执行；脚本不会自动提权。'
if [[ "$MODE" == restore ]]; then
  for name in index.html before.sha256 patched.sha256; do
    [[ -f "$BACKUP/$name" && ! -L "$BACKUP/$name" ]] || fail '缺少可信备份，未覆盖当前入口。'
  done
  [[ "$(sha "$BACKUP/index.html")" == "$(cat "$BACKUP/before.sha256")" ]] || fail '备份摘要不符，未覆盖当前入口。'
  CURRENT="$(sha "$INDEX")"
  if [[ "$CURRENT" == "$(cat "$BACKUP/before.sha256")" ]]; then
    echo '入口已是原版，无需重复还原。'; exit 0
  fi
  [[ "$CURRENT" == "$(cat "$BACKUP/patched.sha256")" ]] || fail '入口在诊断后又被修改或升级，拒绝用旧备份覆盖。'
  cp -p "$BACKUP/index.html" "$BACKUP/restore.tmp"
  mv "$BACKUP/restore.tmp" "$INDEX"
  echo '已还原原始入口。诊断备份与未引用的 CSS 保留；未改工作簿、账本或其他材料。'
  exit 0
fi

[[ -f "$SCRIPT_DIR/basic.css" && ! -L "$SCRIPT_DIR/basic.css" ]] || fail '缺少诊断 CSS，未修改。'
[[ ! -e "$BACKUP" && ! -e "$CSS" ]] || fail '已有诊断文件或备份，拒绝覆盖；请先查看 status/restore。'
[[ "$(grep -o '</head>' "$INDEX" | wc -l | tr -d '[:space:]')" == 1 ]] || fail '入口结构不符合预期，未修改。'
mkdir "$BACKUP"
cp -p "$INDEX" "$BACKUP/index.html"
sha "$INDEX" > "$BACKUP/before.sha256"
cp "$SCRIPT_DIR/basic.css" "$BACKUP/probe.css"
sha "$BACKUP/probe.css" > "$BACKUP/css.sha256"
# Inject after the application's styles; all JavaScript and asset paths stay unchanged.
awk '{sub(/<\/head>/, "<link rel=\"stylesheet\" href=\"/excel-bro-render-probe-20261106.css\" data-excel-bro-render-probe=\"20261106\">\n</head>"); print}' "$INDEX" > "$BACKUP/patched.html"
sha "$BACKUP/patched.html" > "$BACKUP/patched.sha256"
cp "$BACKUP/probe.css" "$CSS"
cp "$BACKUP/patched.html" "$BACKUP/install.tmp"
# A pkg installation may require an administrator to apply this probe. The
# desktop user's existing static server must still be able to read both files.
chmod 644 "$CSS" "$BACKUP/install.tmp"
mv "$BACKUP/install.tmp" "$INDEX"
echo '已接入 CSS 诊断：重开 WPS 窗格后应有黄色「纯色绘制诊断」标识。'
echo '这不是已确认的修复。请记录消息区、输入框、黑块和标识右边界的位置，再运行 restore。'
echo "before.sha256=$(cat "$BACKUP/before.sha256")"
echo "patched.sha256=$(cat "$BACKUP/patched.sha256")"

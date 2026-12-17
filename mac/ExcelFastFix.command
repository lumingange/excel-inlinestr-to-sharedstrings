#!/bin/bash
# ExcelFastFix macOS double-click launcher
# Uses macOS native Finder dialogs (osascript) + Python 3 stdlib CLI (no third-party deps).

set -u

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
CLI_PY="$SCRIPT_DIR/../cli/excel_fast_fix.py"

if ! command -v python3 >/dev/null 2>&1; then
  osascript -e 'display dialog "未检测到 python3。请先安装 Xcode Command Line Tools 或 Python 3。" buttons {"确定"} default button 1 with icon stop with title "ExcelFastFix"'
  exit 1
fi

if [ ! -f "$CLI_PY" ]; then
  osascript -e 'display dialog "未找到 cli/excel_fast_fix.py，请保留完整的仓库目录结构。" buttons {"确定"} default button 1 with icon stop with title "ExcelFastFix"'
  exit 1
fi

# 1. Choose input mode (files or folder)
MODE=$(osascript -e 'button returned of (display dialog "请选择要处理的 Excel 来源：" buttons {"取消", "选择文件夹", "选择文件"} default button "选择文件" with title "ExcelFastFix")' 2>/dev/null)
if [ -z "$MODE" ] || [ "$MODE" = "取消" ]; then
  exit 0
fi

INPUT_ARGS=()
INPUT_FILES=()
IS_SINGLE_FILE=0

if [ "$MODE" = "选择文件" ]; then
  # Do NOT pass `of type {"xlsx", "xlsm"}`: macOS treats 4-char strings as legacy OSType codes
  # and greys out all .xlsx/.xlsm files. Python CLI validates file extensions directly.
  SELECTED=$(osascript -e 'set fs to choose file with prompt "选择要处理的 Excel 文件（.xlsx / .xlsm，可按 Command 多选）" with multiple selections allowed
set out to ""
repeat with f in fs
  set out to out & POSIX path of f & linefeed
end repeat
return out' 2>/dev/null)
  if [ -z "$SELECTED" ]; then
    exit 0
  fi
  while IFS= read -r line; do
    if [ -n "$line" ]; then
      INPUT_ARGS+=("--in" "$line")
      INPUT_FILES+=("$line")
    fi
  done <<< "$SELECTED"

  if [ "${#INPUT_FILES[@]}" -eq 0 ]; then
    exit 0
  fi
  if [ "${#INPUT_FILES[@]}" -eq 1 ]; then
    IS_SINGLE_FILE=1
  fi
else
  FOLDER=$(osascript -e 'POSIX path of (choose folder with prompt "选择源文件夹（含子文件夹）")' 2>/dev/null)
  if [ -z "$FOLDER" ]; then
    exit 0
  fi
  INPUT_ARGS+=("--in" "$FOLDER")
fi

# 2. Choose output target: Save As dialog for single file, output folder for multi-file / folder
OUT_TARGET=""
AUTO_OVERWRITE=0

if [ "$IS_SINGLE_FILE" -eq 1 ]; then
  SRC_FILE="${INPUT_FILES[0]}"
  SRC_DIR="$(dirname "$SRC_FILE")"
  SRC_BASE="$(basename "$SRC_FILE")"
  SRC_EXT="${SRC_BASE##*.}"
  SRC_STEM="${SRC_BASE%.*}"
  if [ "$SRC_EXT" = "$SRC_BASE" ] || [ -z "$SRC_EXT" ]; then
    SRC_EXT="xlsx"
  fi
  DEFAULT_NAME="${SRC_STEM}_fixed.${SRC_EXT}"

  OUT_TARGET=$(osascript - "$SRC_DIR" "$DEFAULT_NAME" <<'APPLESCRIPT' 2>/dev/null
on run argv
  set defLoc to POSIX file (item 1 of argv) as alias
  set defName to item 2 of argv
  set outFile to choose file name with prompt "另存为输出文件（默认加 _fixed 后缀，不覆盖原文件）" default location defLoc default name defName
  return POSIX path of outFile
end run
APPLESCRIPT
  )
  if [ -z "$OUT_TARGET" ]; then
    exit 0
  fi

  # Ensure .xlsx/.xlsm extension when user omits it in Save As dialog
  case "$(echo "$OUT_TARGET" | tr '[:upper:]' '[:lower:]')" in
    *.xlsx|*.xlsm) ;;
    *) OUT_TARGET="${OUT_TARGET}.${SRC_EXT}" ;;
  esac

  if [ "$OUT_TARGET" = "$SRC_FILE" ]; then
    osascript -e 'display dialog "输出文件不能与原文件同名同路径，请重新选择另存为文件名。" buttons {"确定"} default button 1 with icon stop with title "ExcelFastFix"'
    exit 1
  fi
  # macOS Save As dialog already confirms replacement if the target file exists
  AUTO_OVERWRITE=1
else
  OUT_TARGET=$(osascript -e 'POSIX path of (choose folder with prompt "选择输出文件夹（建议与源文件夹分开，避免同名文件被跳过）")' 2>/dev/null)
  if [ -z "$OUT_TARGET" ]; then
    exit 0
  fi
fi

# 3. Choose optional cleaning rules (default: standard inlineStr conversion only)
if [ "$IS_SINGLE_FILE" -eq 1 ]; then
  LIST_ITEMS='{"取消合并单元格并填充值", "删除顶部空白行（使标题行置顶）"}'
else
  LIST_ITEMS='{"取消合并单元格并填充值", "删除顶部空白行（使标题行置顶）", "覆盖已存在的输出文件"}'
fi

CLEAN_CHOICES=$(osascript -e "choose from list ${LIST_ITEMS} with title \"ExcelFastFix\" with prompt \"可选预处理（点击选中，按 Command 可多选；不选则仅做 inlineStr → sharedStrings 转换）：\" with multiple selections allowed and empty selection allowed" 2>/dev/null)
if [ "$CLEAN_CHOICES" = "false" ]; then
  exit 0
fi

EXTRA_ARGS=()
ENABLED_LABELS=()
if echo "$CLEAN_CHOICES" | grep -q "取消合并单元格并填充值"; then
  EXTRA_ARGS+=("--unmerge")
  ENABLED_LABELS+=("取消合并单元格并填充值 (--unmerge)")
fi
if echo "$CLEAN_CHOICES" | grep -q "删除顶部空白行"; then
  EXTRA_ARGS+=("--trim-top-empty")
  ENABLED_LABELS+=("删除顶部空白行 (--trim-top-empty)")
fi
if [ "$AUTO_OVERWRITE" -eq 1 ] || echo "$CLEAN_CHOICES" | grep -q "覆盖已存在的输出文件"; then
  EXTRA_ARGS+=("--overwrite")
fi

# 4. Optional skip top N rows
SKIP_ROWS=$(osascript -e 'text returned of (display dialog "如需强制跳过顶部前 N 行（例如顶部有表名/说明行），请输入数字；不需要请保持 0：" default answer "0" buttons {"取消", "开始处理"} default button "开始处理" with title "ExcelFastFix")' 2>/dev/null)
if [ -z "$SKIP_ROWS" ]; then
  exit 0
fi
if ! [[ "$SKIP_ROWS" =~ ^[0-9]+$ ]]; then
  osascript -e 'display dialog "跳过行数必须是非负整数（如 0、1、2）。" buttons {"确定"} default button 1 with icon stop with title "ExcelFastFix"'
  exit 1
fi
if [ "$SKIP_ROWS" -gt 0 ]; then
  EXTRA_ARGS+=("--skip-top-rows" "$SKIP_ROWS")
  ENABLED_LABELS+=("跳过顶部前 ${SKIP_ROWS} 行 (--skip-top-rows ${SKIP_ROWS})")
fi

echo "========================================"
echo "ExcelFastFix 开始处理"
echo "输出位置：$OUT_TARGET"
if [ "${#ENABLED_LABELS[@]}" -gt 0 ]; then
  echo "预处理项：${ENABLED_LABELS[*]}"
else
  echo "预处理项：无（仅转换 inlineStr → sharedStrings）"
fi
echo "========================================"

if [ "${#EXTRA_ARGS[@]}" -gt 0 ]; then
  python3 "$CLI_PY" "${INPUT_ARGS[@]}" --out "$OUT_TARGET" "${EXTRA_ARGS[@]}"
else
  python3 "$CLI_PY" "${INPUT_ARGS[@]}" --out "$OUT_TARGET"
fi
EXIT_CODE=$?

echo "========================================"
if [ "$EXIT_CODE" -eq 0 ]; then
  echo "处理完成！"
else
  echo "处理结束（存在失败项，退出码：$EXIT_CODE）"
fi
echo ""
read -n 1 -s -r -p "按任意键关闭窗口..."
echo ""
exit "$EXIT_CODE"

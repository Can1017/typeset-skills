#!/usr/bin/env bash
set -euo pipefail

REPO_DIR="$(cd "$(dirname "$0")" && pwd -P)"
SKILLS_ROOT="${REPO_DIR}/skills"
AVAILABLE_SKILLS=("doc-typeset" "ppt-typeset")

FORCE=0
SELECTED=()

usage() {
  cat <<EOF
Usage: bash install.sh [--force] [all | doc-typeset | ppt-typeset ...]

Install one or more skills from typeset-skills into detected AI agent harnesses
(Antigravity, Codex, Claude Code, Cursor, Generic .agents).

Options:
  --force    Replace existing symlinks pointing elsewhere (never overwrites real directories).
  -h, --help Show this help message.
EOF
}

for arg in "$@"; do
  case "$arg" in
    --force) FORCE=1 ;;
    -h|--help) usage; exit 0 ;;
    all) SELECTED=("${AVAILABLE_SKILLS[@]}") ;;
    doc-typeset|ppt-typeset) SELECTED+=("$arg") ;;
    *)
      echo "Unknown argument: $arg" >&2
      usage >&2
      exit 1
      ;;
  esac
done

if [ "${#SELECTED[@]}" -eq 0 ]; then
  SELECTED=("${AVAILABLE_SKILLS[@]}")
fi

skipped=0

link_skill_into() {
  local skill_name="$1"
  local src_dir="$2"
  local target_parent="$3"
  local label="$4"
  local target="${target_parent}/${skill_name}"

  if [[ -d "$target" && "$target" -ef "$src_dir" ]]; then
    echo "  [OK]     ${label}: ${target} -> ${src_dir}"
    return
  fi
  mkdir -p "${target_parent}"
  if [ -L "${target}" ]; then
    if [ "$FORCE" -eq 1 ]; then
      rm "${target}"
      ln -s "${src_dir}" "${target}"
      echo "  [RELINK] ${label}: ${target} -> ${src_dir}"
      return
    fi
    echo "  [SKIP]   ${label}: existing symlink (${target}); pass --force to replace" >&2
    skipped=1
    return
  fi
  if [ -e "${target}" ]; then
    echo "  [SKIP]   ${label}: preserving existing non-symlink path (${target})" >&2
    skipped=1
    return
  fi
  ln -s "${src_dir}" "${target}"
  echo "  [LINKED] ${label}: ${target} -> ${src_dir}"
}

need_doc=0
need_ppt=0

for skill in "${SELECTED[@]}"; do
  src="${SKILLS_ROOT}/${skill}"
  if [ ! -f "${src}/SKILL.md" ]; then
    echo "Error: skill '${skill}' not found at ${src}" >&2
    exit 1
  fi
  [ "$skill" = "doc-typeset" ] && need_doc=1
  [ "$skill" = "ppt-typeset" ] && need_ppt=1

  echo "Installing skill '${skill}' from: ${src}"
  link_skill_into "${skill}" "${src}" "${HOME}/.gemini/config/skills" "Antigravity"

  for pair in \
    "${HOME}/.codex:Codex" \
    "${HOME}/.claude:Claude Code" \
    "${HOME}/.cursor:Cursor" \
    "${HOME}/.agents:Generic .agents"; do
    root="${pair%%:*}"
    label="${pair##*:}"
    if [ -d "${root}" ]; then
      link_skill_into "${skill}" "${src}" "${root}/skills" "${label}"
    fi
  done
  echo ""
done

echo "Dependency check:"
if command -v uv >/dev/null 2>&1 || [ -x "${HOME}/.local/bin/uv" ]; then
  echo "  [OK]   uv found"
else
  echo "  [WARN] uv not found — install from https://docs.astral.sh/uv/"
fi

if [ "$need_doc" -eq 1 ]; then
  if command -v pandoc >/dev/null 2>&1 || [ -x "${HOME}/.local/bin/pandoc" ]; then
    echo "  [OK]   pandoc found (for doc-typeset)"
  else
    echo "  [WARN] pandoc not found (needed by doc-typeset) — install via 'brew install pandoc'"
  fi
fi

if [ "$need_ppt" -eq 1 ]; then
  if [ -d "/Applications/Microsoft PowerPoint.app" ]; then
    echo "  [OK]   Microsoft PowerPoint.app found (for ppt-typeset visual inspection)"
  elif command -v soffice >/dev/null 2>&1 || command -v libreoffice >/dev/null 2>&1; then
    echo "  [OK]   LibreOffice found (for ppt-typeset visual inspection)"
  else
    echo "  [WARN] Neither Microsoft PowerPoint nor LibreOffice found (optional, needed for inspect_pptx.py)"
  fi
fi

if [ "$skipped" -ne 0 ]; then
  echo ""
  echo "Some existing installations were skipped. Review above or re-run with --force." >&2
  exit 1
fi

echo ""
echo "Done! Start a new session in your harness to use: ${SELECTED[*]}"

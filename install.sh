#!/usr/bin/env bash
set -euo pipefail

REPO_DIR="$(cd "$(dirname "$0")" && pwd -P)"
SKILLS_ROOT="${REPO_DIR}/skills"
AVAILABLE_SKILLS=("doc-typeset" "ppt-typeset")

FORCE=0
ACTION="install"
SELECTED=()

usage() {
  cat <<EOF
Usage: bash install.sh [OPTIONS] [all | doc-typeset | ppt-typeset ...]

Install, update, uninstall, or diagnose skills from typeset-skills across detected
AI agent harnesses (Antigravity, Codex, Claude Code, Cursor, Generic .agents).

Options:
  --force      Replace existing symlinks pointing elsewhere (never overwrites real directories).
  --update     Pull latest changes via git (fast-forward only) and re-verify symlinks.
  --uninstall  Remove symlinks pointing into this repository for the selected skills.
  --doctor     Run environment diagnostics (uv, pandoc, CJK fonts, Office/LibreOffice).
  -h, --help   Show this help message.
EOF
}

for arg in "$@"; do
  case "$arg" in
    --force) FORCE=1 ;;
    --update|--uninstall|--doctor)
      if [ "$ACTION" != "install" ]; then
        echo "Select only one of --update, --uninstall or --doctor." >&2
        exit 2
      fi
      ACTION="${arg#--}"
      ;;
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

doctor_file="$REPO_DIR/shared/doctor.py"
if [ ! -f "$doctor_file" ]; then
  for skill in "${SELECTED[@]}"; do
    if [ -f "$SKILLS_ROOT/$skill/scripts/doctor.py" ]; then
      doctor_file="$SKILLS_ROOT/$skill/scripts/doctor.py"
      break
    fi
  done
fi
if [ "$ACTION" = "doctor" ]; then
  skill_arg="all"
  if [ "${#SELECTED[@]}" -eq 1 ]; then
    skill_arg="${SELECTED[0]}"
  fi
  python3 "$doctor_file" --skill "${skill_arg}"
  exit $?
fi

if [ "$ACTION" = "update" ]; then
  echo "Updating typeset-skills repository at ${REPO_DIR}..."
  git -C "${REPO_DIR}" pull --ff-only
  echo ""
fi

skipped=0

link_skill_into() {
  local skill_name="$1"
  local src_dir="$2"
  local target_parent="$3"
  local label="$4"
  local target="${target_parent}/${skill_name}"

  if [ "$ACTION" = "uninstall" ]; then
    if [ -L "${target}" ] && [[ -d "$target" && "$target" -ef "$src_dir" ]]; then
      rm "${target}"
      echo "  [REMOVED] ${label}: ${target}"
    elif [ -L "${target}" ]; then
      echo "  [KEEP]    ${label}: symlink points elsewhere (${target})"
    fi
    return
  fi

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

for skill in "${SELECTED[@]}"; do
  src="${SKILLS_ROOT}/${skill}"
  if [ ! -f "${src}/SKILL.md" ]; then
    echo "Error: skill '${skill}' not found at ${src}" >&2
    exit 1
  fi

  if [ "$ACTION" = "uninstall" ]; then
    echo "Uninstalling skill '${skill}'..."
  else
    echo "Installing skill '${skill}' from: ${src}"
  fi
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

if [ "$ACTION" != "uninstall" ] && [ -f "$doctor_file" ]; then
  skill_arg="all"
  if [ "${#SELECTED[@]}" -eq 1 ]; then
    skill_arg="${SELECTED[0]}"
  fi
  python3 "$doctor_file" --skill "${skill_arg}" || true
fi

if [ "$skipped" -ne 0 ]; then
  echo ""
  echo "Some existing installations were skipped. Review above or re-run with --force." >&2
  exit 1
fi

echo ""
echo "Done (${ACTION}): ${SELECTED[*]}. Start a new session in your harness to reload."

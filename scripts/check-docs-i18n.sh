#!/usr/bin/env bash
# ==============================================================================
# check-docs-i18n.sh — Automated Bilingual Documentation Validator (EN + PT-BR)
# ==============================================================================
# Verifies that:
#   1. README.md <-> README.pt-BR.md exist as a pair with language selectors.
#   2. Every .md file in Docs/ (and util/ READMEs) has a matching .pt-BR.md
#      counterpart, and every .pt-BR.md has a matching English .md counterpart.
#   3. Every bilingual Markdown file has the required language selector at the
#      top and a valid '# H1' heading outside fenced code blocks.
# ==============================================================================
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
ERRORS=0

err() {
    echo "[ERROR] $*" >&2
    ERRORS=$((ERRORS + 1))
}

has_h1() {
    local file="$1"
    awk '
        BEGIN { in_fence = 0; found = 0 }
        /^[[:space:]]*(```|~~~)/ { in_fence = !in_fence; next }
        !in_fence && /^#[[:space:]]+[^[:space:]]/ { found = 1; exit }
        END { exit(found ? 0 : 1) }
    ' "$file"
}

check_pair() {
    local en_file="$1"
    local pt_file="$2"
    local rel_en="${en_file#"$ROOT_DIR"/}"
    local rel_pt="${pt_file#"$ROOT_DIR"/}"
    local en_base pt_base
    en_base="$(basename "$en_file")"
    pt_base="$(basename "$pt_file")"

    if [[ ! -f "$en_file" ]]; then
        err "Missing English counterpart for $rel_pt -> expected $rel_en"
        return
    fi
    if [[ ! -f "$pt_file" ]]; then
        err "Missing Portuguese counterpart for $rel_en -> expected $rel_pt"
        return
    fi

    # Validate top language selectors
    if ! head -n 5 "$en_file" | grep -qF "($pt_base)"; then
        err "Missing or invalid PT-BR language selector link ($pt_base) at top of $rel_en"
    fi
    if ! head -n 5 "$pt_file" | grep -qF "($en_base)"; then
        err "Missing or invalid English language selector link ($en_base) at top of $rel_pt"
    fi

    # Validate '# H1' heading
    if ! has_h1 "$en_file"; then
        err "Missing '# H1' heading in $rel_en"
    fi
    if ! has_h1 "$pt_file"; then
        err "Missing '# H1' heading in $rel_pt"
    fi
}

# 1. Root README pair
check_pair "$ROOT_DIR/README.md" "$ROOT_DIR/README.pt-BR.md"

# 2. All Docs/**/*.md <-> Docs/**/*.pt-BR.md
if [[ ! -d "$ROOT_DIR/Docs" ]]; then
    err "Docs/ directory not found at $ROOT_DIR/Docs"
else
    while IFS= read -r -d '' file; do
        if [[ "$file" == *.pt-BR.md ]]; then
            en_counterpart="${file%.pt-BR.md}.md"
            if [[ ! -f "$en_counterpart" ]]; then
                err "Orphan Portuguese file without English counterpart: ${file#"$ROOT_DIR"/}"
            fi
        else
            pt_counterpart="${file%.md}.pt-BR.md"
            check_pair "$file" "$pt_counterpart"
        fi
    done < <(find "$ROOT_DIR/Docs" -type f -name '*.md' -print0 | sort -z)
fi

# 3. Utility README pairs (util/**/README.md)
if [[ -d "$ROOT_DIR/util" ]]; then
    while IFS= read -r -d '' file; do
        if [[ "$file" == *.pt-BR.md ]]; then
            en_counterpart="${file%.pt-BR.md}.md"
            if [[ ! -f "$en_counterpart" ]]; then
                err "Orphan Portuguese file without English counterpart: ${file#"$ROOT_DIR"/}"
            fi
        else
            pt_counterpart="${file%.md}.pt-BR.md"
            check_pair "$file" "$pt_counterpart"
        fi
    done < <(find "$ROOT_DIR/util" -type f -name '*.md' -print0 | sort -z)
fi

if [[ "$ERRORS" -gt 0 ]]; then
    echo "Bilingual documentation check FAILED with $ERRORS error(s)." >&2
    exit 1
fi

echo "OK: All bilingual documentation pairs (EN + PT-BR) are synchronized and valid."

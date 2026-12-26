#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Baixa bibliotecas frontend 100% offline para `web/vendor/` (Zero CDN em runtime).
Padrão alinhado ao repositório `paulo-investimentos-pessoais`.

Uso:
    python3 scripts/download_libs.py
    python3 scripts/download_libs.py --force
"""

from __future__ import annotations

import argparse
import sys
import urllib.request
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
VENDOR_DIR = PROJECT_ROOT / "web" / "vendor"

# Bibliotecas com versões fixas para reprodutibilidade
LIBS: list[tuple[str, str]] = [
    (
        "fullcalendar/index.global.min.js",
        "https://cdn.jsdelivr.net/npm/fullcalendar@6.1.15/index.global.min.js",
    ),
    (
        "fullcalendar/pt-br.global.min.js",
        "https://cdn.jsdelivr.net/npm/@fullcalendar/core@6.1.15/locales/pt-br.global.min.js",
    ),
    (
        "marked/marked.min.js",
        "https://cdn.jsdelivr.net/npm/marked@15.0.7/marked.min.js",
    ),
    (
        "dompurify/purify.min.js",
        "https://cdn.jsdelivr.net/npm/dompurify@3.2.4/dist/purify.min.js",
    ),
    (
        "leaflet/leaflet.css",
        "https://cdn.jsdelivr.net/npm/leaflet@1.9.4/dist/leaflet.css",
    ),
    (
        "leaflet/leaflet.js",
        "https://cdn.jsdelivr.net/npm/leaflet@1.9.4/dist/leaflet.js",
    ),
    (
        "gojs/go.js",
        "https://cdn.jsdelivr.net/npm/gojs@2.3.17/release/go.js",
    ),
]


def download_file(url: str, dest: Path, force: bool = False) -> str:
    if dest.exists() and dest.stat().st_size > 0 and not force:
        return "SKIP"
    dest.parent.mkdir(parents=True, exist_ok=True)
    req = urllib.request.Request(url, headers={"User-Agent": "BancadaSTI-VendorDownloader/1.0"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = resp.read()
    if not data:
        raise RuntimeError(f"Resposta vazia ao baixar {url}")
    dest.write_bytes(data)
    return f"OK ({len(data):,} bytes)"


def main() -> int:
    parser = argparse.ArgumentParser(description="Baixa libs JS offline para web/vendor/.")
    parser.add_argument("--force", action="store_true", help="Sobrescreve arquivos já baixados.")
    args = parser.parse_args()

    errors = 0
    print(f"Destino: {VENDOR_DIR}")
    for rel_path, url in LIBS:
        dest = VENDOR_DIR / rel_path
        try:
            status = download_file(url, dest, force=args.force)
            print(f"  [{status}] {rel_path}")
        except Exception as exc:
            errors += 1
            print(f"  [ERRO] {rel_path}: {exc}", file=sys.stderr)

    if errors:
        print(f"\nConcluído com {errors} erro(s).", file=sys.stderr)
        return 1
    print("\nBibliotecas offline em web/vendor/ prontas!")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

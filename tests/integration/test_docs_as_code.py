# -*- coding: utf-8 -*-
"""
Barreira Automática de Governança de Documentação ("Docs as Code") — Sistema Bancada STI.

Falha imediatamente caso haja divergência entre código-fonte e documentação:
1. Arquivos órfãos em Docs/ (sem indexação em Docs/README.md e README.md).
2. Módulos de código, daemons, utilitários ou arquivos de teste não listados na documentação.
3. Links Markdown relativos quebrados em README.md, AGENTS.md ou Docs/**/*.md.
4. Arquivos Markdown em Docs/ sem título '# H1' válido.
5. Variáveis de ambiente de configuração lidas no código ausentes no .env.example.
6. Referências '<!-- doc-ref: caminho/arquivo::simbolo -->' apontando para arquivo/símbolo inexistente
   (validadas via AST em Python e regex em Bash/PowerShell/Rust/JS/outras linguagens).
7. Flags CLI ('--flag') dos entrypoints principais ausentes no README.md.
"""

import ast
import re
import subprocess
import sys
import unittest
from pathlib import Path
from typing import Dict, List, Set, Tuple

ROOT_DIR = Path(__file__).resolve().parent.parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

DOCS_DIR = ROOT_DIR / "Docs"
README_PATH = ROOT_DIR / "README.md"
README_PT_PATH = ROOT_DIR / "README.pt-BR.md"
DOCS_README_PATH = DOCS_DIR / "README.md"
DOCS_README_PT_PATH = DOCS_DIR / "README.pt-BR.md"
AGENTS_PATH = ROOT_DIR / "AGENTS.md"
ENV_EXAMPLE_PATH = ROOT_DIR / ".env.example"
TESTS_GUIDE_PATH = DOCS_DIR / "testes" / "suite_de_testes_automatizados.md"
TESTS_GUIDE_PT_PATH = DOCS_DIR / "testes" / "suite_de_testes_automatizados.pt-BR.md"
I18N_SCRIPT_PATH = ROOT_DIR / "scripts" / "check-docs-i18n.sh"

# Pastas e arquivos gerados em runtime / gitignored (ignorados na checagem de links relativos)
RUNTIME_OR_IGNORED_PREFIXES = (
    "data/",
    "uploads/",
    "models/",
    "debug_logs/",
    "temp/",
    ".env",
    ".secret.key",
)

# Variáveis nativas do SO/runtime (não pertencem ao .env.example de configuração da aplicação)
SYSTEM_RUNTIME_ENV_VARS: Set[str] = {
    "PATH",
    "HOME",
    "USER",
    "USERNAME",
    "APPDATA",
    "LOCALAPPDATA",
    "USERPROFILE",
    "WSL_DISTRO_NAME",
    "TZ",
    "PYTHONUNBUFFERED",
    "PYTHONDONTWRITEBYTECODE",
    "OMP_NUM_THREADS",
    "OPENBLAS_NUM_THREADS",
    "MKL_NUM_THREADS",
    "VECLIB_MAXIMUM_THREADS",
    "NUMEXPR_NUM_THREADS",
    "CI",
    "TERM",
    "LANG",
    "LC_ALL",
}

# Padrões de leitura de variáveis de ambiente no código
ENV_READ_PATTERNS = (
    re.compile(r"""os\.getenv\(\s*['"]([A-Z][A-Z0-9_]+)['"]"""),
    re.compile(r"""os\.environ\.get\(\s*['"]([A-Z][A-Z0-9_]+)['"]"""),
    re.compile(r"""os\.environ\[\s*['"]([A-Z][A-Z0-9_]+)['"]\s*\]"""),
    re.compile(r"""_cfg\(\s*['"]([A-Z][A-Z0-9_]+)['"]"""),
    re.compile(r"""get_spreadsheet_setting\(\s*['"]([A-Z][A-Z0-9_]+)['"]"""),
    re.compile(r"""resolve_spreadsheet_path\(\s*['"]([A-Z][A-Z0-9_]+)['"]"""),
    re.compile(r"""_get_env_setting\s+['"]([A-Z][A-Z0-9_]+)['"]"""),
)

# Regex para comentários <!-- doc-ref: caminho/arquivo[::simbolo] -->
DOC_REF_RE = re.compile(r"<!--\s*doc-ref:\s*([^\s>]+?)\s*-->")

# Regex para links Markdown [label](target) e imagens ![alt](target)
MD_LINK_RE = re.compile(r"!?\[[^\]]*\]\(([^)]+)\)")


def _strip_fenced_and_inline_code(text: str) -> str:
    """Remove conteúdo de blocos cercados (``` ou ~~~) e spans inline (`...`) preservando quebras de linha."""
    out_lines: List[str] = []
    in_fence = False
    fence_char = ""
    for line in text.splitlines():
        stripped = line.lstrip()
        m_fence = re.match(r"^(`{3,}|~{3,})", stripped)
        if m_fence:
            marker = m_fence.group(1)[0]
            if not in_fence:
                in_fence = True
                fence_char = marker
            elif marker == fence_char:
                in_fence = False
                fence_char = ""
            out_lines.append("")
            continue
        if in_fence:
            out_lines.append("")
        else:
            out_lines.append(re.sub(r"`[^`]*`", "", line))
    return "\n".join(out_lines)


def _strip_fenced_only(text: str) -> str:
    """Remove apenas blocos de código cercados preservando quebras de linha."""
    out_lines: List[str] = []
    in_fence = False
    fence_char = ""
    for line in text.splitlines():
        stripped = line.lstrip()
        m_fence = re.match(r"^(`{3,}|~{3,})", stripped)
        if m_fence:
            marker = m_fence.group(1)[0]
            if not in_fence:
                in_fence = True
                fence_char = marker
            elif marker == fence_char:
                in_fence = False
                fence_char = ""
            out_lines.append("")
            continue
        out_lines.append("" if in_fence else line)
    return "\n".join(out_lines)


def _collect_python_symbols(file_path: Path) -> Set[str]:
    """Coleta funções, classes, métodos (Classe.metodo) e constantes/variáveis de módulo via AST."""
    tree = ast.parse(file_path.read_text(encoding="utf-8"), filename=str(file_path))
    symbols: Set[str] = set()
    for node in tree.body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            symbols.add(node.name)
        elif isinstance(node, ast.ClassDef):
            symbols.add(node.name)
            for item in node.body:
                if isinstance(item, (ast.FunctionDef, ast.AsyncFunctionDef)):
                    symbols.add(f"{node.name}.{item.name}")
        elif isinstance(node, ast.Assign):
            for tgt in node.targets:
                if isinstance(tgt, ast.Name):
                    symbols.add(tgt.id)
        elif isinstance(node, ast.AnnAssign) and isinstance(node.target, ast.Name):
            symbols.add(node.target.id)
    return symbols


def _symbol_exists_non_python(file_path: Path, symbol: str) -> bool:
    """Valida existência de símbolo via regex em Bash, PowerShell, Rust, JS/TS e outras linguagens."""
    content = file_path.read_text(encoding="utf-8", errors="ignore")
    esc = re.escape(symbol)
    suffix = file_path.suffix.lower()

    if suffix in (".sh", ".bash"):
        patterns = [
            rf"(?m)^\s*(?:function\s+)?{esc}\s*\(\s*\)\s*\{{?",
            rf"(?m)^\s*function\s+{esc}\b",
            rf"(?m)^\s*(?:export\s+|readonly\s+|local\s+)?{esc}=",
        ]
    elif suffix in (".ps1", ".psm1"):
        patterns = [
            rf"(?mi)^\s*(?:function|filter)\s+{esc}\b",
            rf"(?mi)^\s*class\s+{esc}\b",
            rf"(?mi)^\s*\${esc}\s*=",
        ]
    elif suffix == ".rs":
        patterns = [
            rf"(?m)\b(?:pub(?:\([^)]*\))?\s+)?(?:async\s+)?(?:unsafe\s+)?(?:fn|struct|enum|trait|type|const|static|mod)\s+{esc}\b",
        ]
    elif suffix in (".js", ".mjs", ".cjs", ".ts", ".tsx"):
        patterns = [
            rf"(?m)\b(?:export\s+)?(?:async\s+)?(?:function|class|const|let|var|interface|type)\s+{esc}\b",
        ]
    else:
        patterns = [rf"\b{esc}\b"]

    return any(re.search(pat, content) for pat in patterns)


def _extract_cli_flags_from_bash_case(script_path: Path) -> Set[str]:
    """Extrai flags longas (--flag) definidas no bloco `case \"$1\" in` do script CLI principal."""
    text = script_path.read_text(encoding="utf-8", errors="ignore")
    m = re.search(r'case\s+"\$1"\s+in(.*?)esac', text, flags=re.DOTALL)
    if not m:
        return set()
    block = m.group(1)
    flags: Set[str] = set()
    for line in block.splitlines():
        m_case = re.match(r"^\s*([^#\n]+?)\)\s*$", line)
        if not m_case:
            continue
        for token in m_case.group(1).split("|"):
            tok = token.strip()
            if tok.startswith("--"):
                flags.add(tok)
    return flags


def _extract_cli_flags_from_python(script_path: Path) -> Set[str]:
    """Extrai flags CLI (--flag) declaradas via argparse ou checadas diretamente em sys.argv."""
    text = script_path.read_text(encoding="utf-8", errors="ignore")
    flags: Set[str] = set()
    for m in re.finditer(r"""add_argument\(\s*['"](--[a-zA-Z0-9][a-zA-Z0-9_-]*)['"]""", text):
        flags.add(m.group(1))
    for m in re.finditer(r"""['"](--[a-zA-Z0-9][a-zA-Z0-9_-]*)['"]\s+in\s+sys\.argv""", text):
        flags.add(m.group(1))
    return flags


class TestDocsAsCodeGovernance(unittest.TestCase):
    """Barreira automática garantindo sincronia contínua entre código, configuração, CLI e documentação."""

    @classmethod
    def setUpClass(cls):
        if not DOCS_DIR.exists() or not README_PATH.exists():
            raise unittest.SkipTest("Diretório Docs/ ou README.md indisponível neste ambiente de execução")
        cls.docs_md_files: List[Path] = sorted(DOCS_DIR.rglob("*.md"))
        cls.docs_en_files: List[Path] = [p for p in cls.docs_md_files if not p.name.endswith(".pt-BR.md")]
        cls.docs_pt_files: List[Path] = [p for p in cls.docs_md_files if p.name.endswith(".pt-BR.md")]
        cls.util_md_files: List[Path] = sorted((ROOT_DIR / "util").rglob("*.md")) if (ROOT_DIR / "util").exists() else []
        cls.all_governed_md_files: List[Path] = (
            [p for p in (README_PATH, README_PT_PATH, AGENTS_PATH) if p.exists()]
            + cls.docs_md_files
            + cls.util_md_files
        )
        cls.readme_text = README_PATH.read_text(encoding="utf-8")
        cls.readme_pt_text = README_PT_PATH.read_text(encoding="utf-8") if README_PT_PATH.exists() else ""
        cls.docs_readme_text = DOCS_README_PATH.read_text(encoding="utf-8")
        cls.docs_readme_pt_text = DOCS_README_PT_PATH.read_text(encoding="utf-8") if DOCS_README_PT_PATH.exists() else ""
        cls.agents_text = AGENTS_PATH.read_text(encoding="utf-8")
        cls.tests_guide_text = TESTS_GUIDE_PATH.read_text(encoding="utf-8")
        cls.tests_guide_pt_text = TESTS_GUIDE_PT_PATH.read_text(encoding="utf-8") if TESTS_GUIDE_PT_PATH.exists() else ""
        cls.all_docs_corpus = "\n".join(
            p.read_text(encoding="utf-8") for p in cls.all_governed_md_files
        )

    def test_bilingual_docs_i18n_script_and_pairing(self):
        """Valida pareamento bilíngue (EN + PT-BR), seletores de idioma e executa scripts/check-docs-i18n.sh."""
        self.assertTrue(I18N_SCRIPT_PATH.exists(), "Script scripts/check-docs-i18n.sh não encontrado")
        self.assertTrue(README_PT_PATH.exists(), "README.pt-BR.md não encontrado na raiz")
        self.assertTrue(DOCS_README_PT_PATH.exists(), "Docs/README.pt-BR.md não encontrado")

        # Verifica pareamento bidirecional em Docs/
        en_stems = {p.relative_to(DOCS_DIR).as_posix()[:-3] for p in self.docs_en_files}
        pt_stems = {p.relative_to(DOCS_DIR).as_posix()[:-9] for p in self.docs_pt_files}
        missing_pt = sorted(f"Docs/{s}.pt-BR.md" for s in (en_stems - pt_stems))
        missing_en = sorted(f"Docs/{s}.md" for s in (pt_stems - en_stems))
        self.assertEqual(missing_pt, [], f"Arquivos em Docs/ sem tradução PT-BR: {missing_pt}")
        self.assertEqual(missing_en, [], f"Arquivos .pt-BR.md em Docs/ sem versão padrão em inglês: {missing_en}")

        # Executa o validador shell scripts/check-docs-i18n.sh
        proc = subprocess.run(
            ["bash", str(I18N_SCRIPT_PATH)],
            cwd=str(ROOT_DIR),
            capture_output=True,
            text=True,
        )
        self.assertEqual(
            proc.returncode,
            0,
            f"scripts/check-docs-i18n.sh falhou (rc={proc.returncode}):\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}",
        )

    def test_no_orphan_markdown_files_in_docs(self):
        """Falha se qualquer arquivo .md (EN) ou .pt-BR.md (PT-BR) em Docs/ não estiver indexado no respectivo índice."""
        orphans_docs_readme = []
        orphans_root_readme = []
        for md in self.docs_en_files:
            if md == DOCS_README_PATH:
                continue
            rel_from_docs = md.relative_to(DOCS_DIR).as_posix()
            rel_from_root = md.relative_to(ROOT_DIR).as_posix()

            if f"({rel_from_docs})" not in self.docs_readme_text:
                orphans_docs_readme.append(rel_from_root)
            if f"({rel_from_root})" not in self.readme_text:
                orphans_root_readme.append(rel_from_root)

        orphans_docs_readme_pt = []
        orphans_root_readme_pt = []
        for md in self.docs_pt_files:
            if md == DOCS_README_PT_PATH:
                continue
            rel_from_docs = md.relative_to(DOCS_DIR).as_posix()
            rel_from_root = md.relative_to(ROOT_DIR).as_posix()

            if f"({rel_from_docs})" not in self.docs_readme_pt_text:
                orphans_docs_readme_pt.append(rel_from_root)
            if f"({rel_from_root})" not in self.readme_pt_text:
                orphans_root_readme_pt.append(rel_from_root)

        self.assertEqual(
            orphans_docs_readme,
            [],
            f"Arquivos EN em Docs/ sem link em Docs/README.md: {orphans_docs_readme}",
        )
        self.assertEqual(
            orphans_root_readme,
            [],
            f"Arquivos EN em Docs/ sem link em README.md: {orphans_root_readme}",
        )
        self.assertEqual(
            orphans_docs_readme_pt,
            [],
            f"Arquivos PT-BR em Docs/ sem link em Docs/README.pt-BR.md: {orphans_docs_readme_pt}",
        )
        self.assertEqual(
            orphans_root_readme_pt,
            [],
            f"Arquivos PT-BR em Docs/ sem link em README.pt-BR.md: {orphans_root_readme_pt}",
        )

    def test_all_docs_have_valid_h1_heading(self):
        """Falha se algum .md em Docs/ não possuir título '# H1' válido fora de blocos de código."""
        missing_h1 = []
        for md in self.docs_md_files:
            cleaned = _strip_fenced_only(md.read_text(encoding="utf-8"))
            has_h1 = any(re.match(r"^#\s+\S", line) for line in cleaned.splitlines())
            if not has_h1:
                missing_h1.append(md.relative_to(ROOT_DIR).as_posix())
        self.assertEqual(missing_h1, [], f"Arquivos Markdown em Docs/ sem título '# H1': {missing_h1}")

    def test_no_broken_relative_markdown_links(self):
        """Falha se existir qualquer link Markdown relativo quebrado em README.md, AGENTS.md ou Docs/**/*.md."""
        broken: List[str] = []
        for md in self.all_governed_md_files:
            cleaned = _strip_fenced_and_inline_code(md.read_text(encoding="utf-8"))
            for lineno, line in enumerate(cleaned.splitlines(), 1):
                for m in MD_LINK_RE.finditer(line):
                    raw_target = m.group(1).strip()
                    if not raw_target:
                        continue
                    # Suporta links com título opcional: (caminho "titulo") ou (<caminho>)
                    target = raw_target.strip("<>").split()[0]
                    if target.startswith(("http://", "https://", "mailto:", "#", "bancada://", "data:")):
                        continue
                    path_part = target.split("#")[0].split("?")[0]
                    if not path_part:
                        continue
                    norm_part = path_part.lstrip("./")
                    if any(norm_part == p.rstrip("/") or norm_part.startswith(p) for p in RUNTIME_OR_IGNORED_PREFIXES):
                        continue
                    resolved = (md.parent / path_part).resolve()
                    if not resolved.exists():
                        broken.append(f"{md.relative_to(ROOT_DIR).as_posix()}:{lineno} -> {target}")

        self.assertEqual(
            broken,
            [],
            "Links Markdown relativos quebrados encontrados:\n  - " + "\n  - ".join(broken),
        )

    def test_modules_daemons_utils_and_tests_are_documented(self):
        """Falha se algum módulo, daemon, utilitário ou arquivo de teste não estiver listado na documentação."""
        # 1. Todos os arquivos de teste devem constar no guia de testes
        missing_tests = []
        for test_file in sorted((ROOT_DIR / "tests").rglob("test_*.py")):
            if test_file.name not in self.tests_guide_text:
                missing_tests.append(test_file.relative_to(ROOT_DIR).as_posix())
        self.assertEqual(
            missing_tests,
            [],
            f"Arquivos de teste não listados em Docs/testes/suite_de_testes_automatizados.md: {missing_tests}",
        )

        # 2. Entrypoints, daemons e serviços principais devem estar em README.md ou AGENTS.md
        main_docs = self.readme_text + "\n" + self.agents_text
        core_targets: List[Path] = [
            ROOT_DIR / "00-iniciar.sh",
            ROOT_DIR / "00-iniciar.cmd",
            ROOT_DIR / "dashboard.py",
            ROOT_DIR / "init.py",
            ROOT_DIR / "orquestrador.py",
        ]
        for folder in ("src/api", "src/services", "src/scrapers", "src/components"):
            core_targets.extend(
                sorted(p for p in (ROOT_DIR / folder).glob("*.py") if p.name != "__init__.py")
            )
        missing_core = [
            p.relative_to(ROOT_DIR).as_posix()
            for p in core_targets
            if p.exists() and p.name not in main_docs
        ]
        self.assertEqual(
            missing_core,
            [],
            f"Entrypoints/serviços/scrapers/API/componentes ausentes em README.md/AGENTS.md: {missing_core}",
        )

        # 3. Todos os demais módulos (src/database, src/syncs, src/tabs, src/*.py, util/**) devem constar na documentação
        extra_targets: List[Path] = []
        for folder in ("src", "src/database", "src/syncs", "src/tabs"):
            extra_targets.extend(
                sorted(
                    p for p in (ROOT_DIR / folder).glob("*.py")
                    if p.name not in ("__init__.py", "manual_entries_TEMPLATE.py")
                )
            )
        extra_targets.extend(
            sorted(
                p for p in (ROOT_DIR / "util").rglob("*")
                if p.is_file() and p.suffix in (".py", ".sh", ".ps1", ".sql")
            )
        )
        missing_extra = [
            p.relative_to(ROOT_DIR).as_posix()
            for p in extra_targets
            if p.name not in self.all_docs_corpus
        ]
        self.assertEqual(
            missing_extra,
            [],
            f"Módulos ou utilitários não documentados em README.md/AGENTS.md/Docs/: {missing_extra}",
        )

    def test_all_config_env_vars_documented_in_env_example(self):
        """Falha se alguma variável de ambiente de configuração lida no código não estiver no .env.example."""
        self.assertTrue(ENV_EXAMPLE_PATH.exists(), ".env.example não encontrado na raiz do projeto")
        env_example_text = ENV_EXAMPLE_PATH.read_text(encoding="utf-8")
        documented_vars = set(
            re.findall(r"^\s*#?\s*([A-Z][A-Z0-9_]+)\s*=", env_example_text, flags=re.MULTILINE)
        )

        scan_files: List[Path] = (
            list(ROOT_DIR.glob("*.py"))
            + list(ROOT_DIR.glob("*.sh"))
            + list((ROOT_DIR / "src").rglob("*.py"))
            + list((ROOT_DIR / "util").rglob("*.py"))
            + list((ROOT_DIR / "util").rglob("*.sh"))
        )

        discovered: Dict[str, List[str]] = {}
        for f in sorted(scan_files):
            content = f.read_text(encoding="utf-8", errors="ignore")
            for lineno, line in enumerate(content.splitlines(), 1):
                for pat in ENV_READ_PATTERNS:
                    for m in pat.finditer(line):
                        var_name = m.group(1)
                        if var_name in SYSTEM_RUNTIME_ENV_VARS:
                            continue
                        discovered.setdefault(var_name, []).append(
                            f"{f.relative_to(ROOT_DIR).as_posix()}:{lineno}"
                        )

        missing_vars = sorted(set(discovered.keys()) - documented_vars)
        details = [f"{v} ({', '.join(discovered[v][:3])})" for v in missing_vars]
        self.assertEqual(
            missing_vars,
            [],
            "Variáveis de ambiente lidas no código mas ausentes no .env.example:\n  - " + "\n  - ".join(details),
        )

    def test_doc_ref_annotations_point_to_existing_files_and_symbols(self):
        """Valida via AST (Python) e regex (outras linguagens) todas as anotações <!-- doc-ref: ... -->."""
        refs_found: List[Tuple[str, int, str]] = []
        errors: List[str] = []
        ast_cache: Dict[Path, Set[str]] = {}

        for md in self.all_governed_md_files:
            cleaned = _strip_fenced_and_inline_code(md.read_text(encoding="utf-8"))
            for lineno, line in enumerate(cleaned.splitlines(), 1):
                for m in DOC_REF_RE.finditer(line):
                    ref = m.group(1).strip()
                    md_rel = md.relative_to(ROOT_DIR).as_posix()
                    refs_found.append((md_rel, lineno, ref))

                    if "::" in ref:
                        file_rel, symbol = ref.split("::", 1)
                    else:
                        file_rel, symbol = ref, ""

                    target_path = (ROOT_DIR / file_rel).resolve()
                    if not target_path.exists() or not target_path.is_file():
                        errors.append(f"{md_rel}:{lineno} -> arquivo inexistente: {file_rel}")
                        continue

                    if symbol:
                        if target_path.suffix.lower() == ".py":
                            if target_path not in ast_cache:
                                try:
                                    ast_cache[target_path] = _collect_python_symbols(target_path)
                                except SyntaxError as exc:
                                    errors.append(f"{md_rel}:{lineno} -> erro de sintaxe AST em {file_rel}: {exc}")
                                    continue
                            if symbol not in ast_cache[target_path]:
                                errors.append(
                                    f"{md_rel}:{lineno} -> símbolo Python '{symbol}' não encontrado via AST em {file_rel}"
                                )
                        else:
                            if not _symbol_exists_non_python(target_path, symbol):
                                errors.append(
                                    f"{md_rel}:{lineno} -> símbolo '{symbol}' não encontrado via regex em {file_rel}"
                                )

        self.assertGreaterEqual(
            len(refs_found),
            20,
            "Esperado ao menos 20 referências '<!-- doc-ref: ... -->' ativas nos guias de Docs/",
        )
        self.assertEqual(
            errors,
            [],
            "Referências '<!-- doc-ref: ... -->' inválidas:\n  - " + "\n  - ".join(errors),
        )

    def test_cli_flags_are_documented_in_readme(self):
        """Falha se alguma flag CLI (--flag) dos scripts principais não estiver documentada no README.md."""
        cli_flags: Dict[str, Set[str]] = {}

        iniciar_sh = ROOT_DIR / "00-iniciar.sh"
        if iniciar_sh.exists():
            cli_flags["00-iniciar.sh"] = _extract_cli_flags_from_bash_case(iniciar_sh)

        for py_entry in (
            ROOT_DIR / "orquestrador.py",
            ROOT_DIR / "init.py",
            ROOT_DIR / "src" / "tag_classifier.py",
        ):
            if py_entry.exists():
                found = _extract_cli_flags_from_python(py_entry)
                if found:
                    cli_flags[py_entry.relative_to(ROOT_DIR).as_posix()] = found

        missing: List[str] = []
        for src_name, flags in sorted(cli_flags.items()):
            for flag in sorted(flags):
                if flag not in self.readme_text:
                    missing.append(f"README.md ({src_name}): {flag}")
                if self.readme_pt_text and flag not in self.readme_pt_text:
                    missing.append(f"README.pt-BR.md ({src_name}): {flag}")

        self.assertEqual(
            missing,
            [],
            "Flags CLI não documentadas no README.md / README.pt-BR.md:\n  - " + "\n  - ".join(missing),
        )


if __name__ == "__main__":
    unittest.main()

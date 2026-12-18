# -*- coding: utf-8 -*-
"""
Testes de integridade da migração e empacotamento com uv (pyproject.toml, uv.lock, Dockerfile e CLI).
"""

import shutil
import subprocess
import tomllib
import unittest
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent


class TestUvPackaging(unittest.TestCase):
    """Valida manifestos uv, lockfile determinístico, Dockerfile corporativo e scripts CLI."""

    def test_pyproject_toml_valid_and_contains_core_dependencies(self):
        pyproject_path = PROJECT_ROOT / "pyproject.toml"
        self.assertTrue(pyproject_path.is_file(), "Arquivo pyproject.toml não encontrado na raiz do projeto.")

        data = tomllib.loads(pyproject_path.read_text(encoding="utf-8"))
        project = data.get("project", {})
        self.assertEqual(project.get("name"), "automacao-chamados-sti")
        self.assertIn("requires-python", project)
        self.assertIn("3.11", project["requires-python"])

        deps_raw = project.get("dependencies", [])
        self.assertIsInstance(deps_raw, list)
        dep_names = {
            d.split(";")[0].split(">=")[0].split("<=")[0].split("==")[0].split("<")[0].split(">")[0].split("~=")[0].strip().lower()
            for d in deps_raw
        }

        required_direct_deps = {
            "beautifulsoup4",
            "cryptography",
            "fuzzywuzzy",
            "itsdangerous",
            "joblib",
            "keyring",
            "keyrings-alt",
            "ldap3",
            "markdown-it-py",
            "numpy",
            "openpyxl",
            "pandas",
            "pdfplumber",
            "pillow",
            "playwright",
            "psycopg2-binary",
            "pt-core-news-sm",
            "pyarrow",
            "pydantic",
            "python-dotenv",
            "python-levenshtein",
            "qrcode",
            "requests",
            "scikit-learn",
            "scipy",
            "spacy",
            "starlette",
            "streamlit",
            "unidecode",
            "urllib3",
            "uvicorn",
            "xlsxwriter",
        }
        missing = sorted(required_direct_deps - dep_names)
        self.assertEqual(missing, [], f"Dependências diretas ausentes em pyproject.toml: {missing}")

        uv_cfg = data.get("tool", {}).get("uv", {})
        self.assertFalse(uv_cfg.get("package", True), "[tool.uv] deve definir package = false para aplicação.")
        sources = uv_cfg.get("sources", {})
        self.assertIn("pt-core-news-sm", sources, "Fonte do modelo spaCy pt-core-news-sm ausente em [tool.uv.sources].")
        self.assertIn("pt_core_news_sm-3.8.0", sources["pt-core-news-sm"].get("url", ""))

    def test_python_version_and_uv_lock_exist(self):
        py_ver = PROJECT_ROOT / ".python-version"
        self.assertTrue(py_ver.is_file(), "Arquivo .python-version não encontrado.")
        self.assertEqual(py_ver.read_text(encoding="utf-8").strip(), "3.11")

        lock_file = PROJECT_ROOT / "uv.lock"
        self.assertTrue(lock_file.is_file(), "Arquivo uv.lock não encontrado na raiz do projeto.")
        lock_content = lock_file.read_text(encoding="utf-8")
        self.assertIn('name = "pt-core-news-sm"', lock_content)
        self.assertIn('name = "streamlit"', lock_content)
        self.assertIn('name = "spacy"', lock_content)
        self.assertFalse(
            (PROJECT_ROOT / "requirements.txt").exists(),
            "Arquivo legado requirements.txt deve ser removido após migração completa para uv.",
        )

    def test_dockerfile_uses_uv_and_preserves_corporate_tls(self):
        dockerfile = PROJECT_ROOT / "Dockerfile"
        self.assertTrue(dockerfile.is_file(), "Dockerfile não encontrado.")
        content = dockerfile.read_text(encoding="utf-8")

        self.assertIn("ghcr.io/astral-sh/uv:", content)
        self.assertIn("COPY pyproject.toml uv.lock ./", content)
        self.assertIn("uv sync --frozen --no-dev --no-install-project", content)
        self.assertIn("UV_SYSTEM_CERTS=true", content)
        self.assertIn("UV_INSECURE_HOST=", content)
        self.assertIn("/etc/uv/uv.toml", content)
        self.assertIn("UV_PROJECT_ENVIRONMENT=/opt/venv", content)
        self.assertIn('PATH="/opt/venv/bin:$PATH"', content)
        self.assertNotIn("pip install", content, "Dockerfile não deve mais invocar 'pip install'.")

    def test_cli_scripts_recognize_uv_manifests(self):
        iniciar_sh = PROJECT_ROOT / "00-iniciar.sh"
        content = iniciar_sh.read_text(encoding="utf-8")
        self.assertIn("pyproject\\.toml", content)
        self.assertIn("uv\\.lock", content)
        self.assertIn("uv run --frozen python tests/run_all.py", content)

    def test_uv_lock_is_in_sync_with_pyproject(self):
        if not shutil.which("uv"):
            self.skipTest("Binário 'uv' não disponível no PATH deste ambiente.")
        res = subprocess.run(
            ["uv", "lock", "--check"],
            cwd=str(PROJECT_ROOT),
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(
            res.returncode,
            0,
            f"uv.lock está dessincronizado com pyproject.toml:\n{res.stdout}\n{res.stderr}",
        )


if __name__ == "__main__":
    unittest.main()

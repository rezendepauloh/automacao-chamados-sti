"""
Testes de governança de versionamento (SemVer), manifestos e labels OCI Docker.
"""

import json
import re
import shutil
import subprocess
import unittest
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
SEMVER_RE = re.compile(r"^\d+\.\d+\.\d+$")


class TestVersioningGovernance(unittest.TestCase):
    """Valida VERSION (SemVer), sincronia de manifestos, Docker OCI e bump no working tree."""

    def test_version_file_exists_and_is_valid_semver(self):
        version_file = PROJECT_ROOT / "VERSION"
        self.assertTrue(version_file.is_file(), "Arquivo VERSION não encontrado na raiz do projeto.")
        version = version_file.read_text(encoding="utf-8").strip()
        self.assertRegex(
            version,
            SEMVER_RE,
            f"VERSION ('{version}') deve seguir estritamente o formato SemVer X.Y.Z.",
        )

    def test_language_manifests_synced_with_version(self):
        version = (PROJECT_ROOT / "VERSION").read_text(encoding="utf-8").strip()

        package_json = PROJECT_ROOT / "package.json"
        if package_json.is_file():
            data = json.loads(package_json.read_text(encoding="utf-8"))
            self.assertEqual(data.get("version"), version, "package.json dessincronizado com VERSION.")

        pyproject = PROJECT_ROOT / "pyproject.toml"
        if pyproject.is_file():
            content = pyproject.read_text(encoding="utf-8")
            match = re.search(r'^version\s*=\s*["\']([^"\']+)["\']', content, re.MULTILINE)
            if match:
                self.assertEqual(match.group(1), version, "pyproject.toml dessincronizado com VERSION.")

        cargo_toml = PROJECT_ROOT / "Cargo.toml"
        if cargo_toml.is_file():
            content = cargo_toml.read_text(encoding="utf-8")
            match = re.search(r'^version\s*=\s*["\']([^"\']+)["\']', content, re.MULTILINE)
            if match:
                self.assertEqual(match.group(1), version, "Cargo.toml dessincronizado com VERSION.")

    def test_docker_oci_label_and_compose_args(self):
        dockerfile = PROJECT_ROOT / "Dockerfile"
        if dockerfile.is_file():
            df_content = dockerfile.read_text(encoding="utf-8")
            self.assertIn("ARG APP_VERSION=dev", df_content)
            self.assertIn('LABEL org.opencontainers.image.version="${APP_VERSION}"', df_content)

        compose = PROJECT_ROOT / "docker-compose.yml"
        if compose.is_file():
            dc_content = compose.read_text(encoding="utf-8")
            self.assertIn("APP_VERSION:", dc_content)

    def test_working_tree_functional_changes_require_version_bump(self):
        if not (PROJECT_ROOT / ".git").exists() or not shutil.which("git"):
            self.skipTest("Repositório Git não disponível neste ambiente.")

        res = subprocess.run(
            ["git", "status", "--porcelain"],
            cwd=PROJECT_ROOT,
            capture_output=True,
            text=True,
            check=False,
        )
        if res.returncode != 0:
            self.skipTest("Falha ao consultar git status.")

        changed_files = []
        for line in res.stdout.splitlines():
            if not line.strip():
                continue
            path = line[3:].strip().split(" -> ")[-1]
            changed_files.append(path)

        functional_prefixes = ("src/", "dashboard.py", "init.py", "orquestrador.py", "Dockerfile", "docker-compose.yml", "pyproject.toml", "uv.lock", "requirements.txt")
        has_functional_change = any(p.startswith(functional_prefixes) or p in functional_prefixes for p in changed_files)

        if has_functional_change:
            self.assertIn(
                "VERSION",
                changed_files,
                "Alterações funcionais no working tree exigem atualização correspondente no arquivo VERSION.",
            )


if __name__ == "__main__":
    unittest.main()

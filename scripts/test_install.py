"""Run the Bash installer against disposable skills and a temporary HOME."""

from itertools import combinations
import os
from pathlib import Path
import shutil
import subprocess
import tempfile


def test_bash_installer(tmp_path):
    if os.name == "nt":
        return  # Native Windows lifecycle checks live in test_install.ps1.
    copy = tmp_path / "copy"
    home = tmp_path / "home"
    skill = copy / "skills/ppt-typeset"
    skill.mkdir(parents=True)
    (skill / "SKILL.md").touch()
    shutil.copyfile(Path(__file__).resolve().parents[1] / "install.sh", copy / "install.sh")
    link = home / ".codex/skills/ppt-typeset"
    link.parent.mkdir(parents=True)
    env = dict(os.environ, HOME=str(home), GIT_CEILING_DIRECTORIES=str(tmp_path))

    def invoke(*args, code=0):
        result = subprocess.run(
            ["bash", "install.sh", "ppt-typeset", *args], env=env, cwd=copy, check=False, capture_output=True, text=True
        )
        assert result.returncode == code, result.stderr
        return result.stderr

    for pair in combinations(("--update", "--uninstall", "--doctor"), 2):
        assert "Select only one" in invoke(*pair, code=2)
        assert not link.exists()
    invoke()
    invoke()
    assert link.is_symlink() and link.samefile(skill)
    invoke("--uninstall")
    assert not link.is_symlink()
    other = home / "foreign"
    other.mkdir()
    link.symlink_to(other)
    invoke("--uninstall")
    assert link.samefile(other)
    invoke("--force")
    assert link.samefile(skill) and other.is_dir()
    invoke("--uninstall")
    link.mkdir()
    invoke("--force", code=1)
    assert link.is_dir() and not link.is_symlink()


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as temp:
        test_bash_installer(Path(temp))

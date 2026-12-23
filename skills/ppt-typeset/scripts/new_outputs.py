"""Publish staged files without replacing pre-existing paths, including racing writers."""

from contextlib import ExitStack, contextmanager
import os
from pathlib import Path
from tempfile import TemporaryDirectory


def check_new(paths):
    targets = [Path(p) for p in paths]
    if len({p.resolve() for p in targets}) != len(targets):
        raise ValueError("Output paths must be distinct")
    for path in targets:
        if path.is_symlink() or path.exists():
            raise FileExistsError(f"Choose a new output path: {path}")
    return targets


@contextmanager
def new_outputs(*paths):
    """One private staging directory per filesystem. Link only fully prepared files."""
    targets = check_new(paths)
    with ExitStack() as stack:
        staged = []
        for path in targets:
            path.parent.mkdir(parents=True, exist_ok=True)
            folder = stack.enter_context(TemporaryDirectory(dir=path.parent))
            staged.append(Path(folder) / path.name)
        yield staged
        made = []
        try:
            for src, dst in zip(staged, targets):
                if src.is_symlink() or not src.is_file():
                    raise ValueError(f"Missing staged output: {dst.name}")
                os.link(src, dst)
                made.append((src, dst))
        except BaseException:
            for src, dst in reversed(made):
                if not dst.is_symlink() and dst.exists() and src.samefile(dst):
                    dst.unlink()
            raise

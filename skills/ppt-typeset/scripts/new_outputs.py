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
def new_outputs(*paths, directories=()):
    """Stage next to each destination. Publish complete files and roll back on failure."""
    targets = check_new([*paths, *directories])
    with ExitStack() as stack:
        staged = []
        for path in targets:
            path.parent.mkdir(parents=True, exist_ok=True)
            folder = stack.enter_context(TemporaryDirectory(dir=path.parent))
            staged.append(Path(folder) / path.name)
        yield staged
        made = []
        folders = []
        try:
            files = list(zip(staged[: len(paths)], targets[: len(paths)]))
            for tree, root in zip(staged[len(paths) :], targets[len(paths) :]):
                if tree.is_symlink() or not tree.is_dir():
                    raise ValueError(f"Missing staged directory: {root.name}")
                root.mkdir(mode=0o700)
                folders.append((root, root.stat()))
                for child in sorted(tree.rglob("*")):
                    dest = root / child.relative_to(tree)
                    if child.is_symlink():
                        raise ValueError("Unexpected symlink in staged directory")
                    if child.is_dir():
                        dest.mkdir(mode=0o700)
                        folders.append((dest, dest.stat()))
                    else:
                        files.append((child, dest))
            for src, dst in files:
                if src.is_symlink() or not src.is_file():
                    raise ValueError(f"Missing staged output: {dst.name}")
                os.link(src, dst)
                made.append((src, dst))
        except BaseException:
            for src, dst in reversed(made):
                if not dst.is_symlink() and dst.exists() and src.samefile(dst):
                    dst.unlink()
            for folder, prior in reversed(folders):
                # Never recursively delete another writer's content.
                try:
                    if os.path.samestat(prior, folder.lstat()):
                        folder.rmdir()
                except OSError:
                    pass
            raise

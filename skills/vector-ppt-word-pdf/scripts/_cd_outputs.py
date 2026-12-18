"""Stage validation outputs on their destination volumes; publish new names only."""
import os
from contextlib import contextmanager, ExitStack
from pathlib import Path
from tempfile import TemporaryDirectory


@contextmanager
def outputs(*names):
    dest = [Path(n).resolve() for n in names]
    if len(set(dest)) != len(dest) or any(os.path.lexists(n) for n in names):
        raise FileExistsError(f'output names must be distinct, new files: {names}')
    with ExitStack() as stack:
        tmp = [Path(stack.enter_context(TemporaryDirectory(dir=p.parent))) / p.name for p in dest]
        yield tmp
        made = []
        try:
            for src, dst in zip(tmp, dest):
                # Windows rename is exclusive; POSIX rename would overwrite.
                (os.rename if os.name == 'nt' else os.link)(src, dst)
                made.append(dst)
        except BaseException:
            for dst in made:
                dst.unlink()
            raise

"""Fault injection used by the harness self-tests: every layer must catch the faults it claims to."""
import re
import zipfile


def rewrite(src, dst, edit):
    """edit(parts: dict[name, bytes]) mutates the dict in place (add/remove/replace parts)."""
    with zipfile.ZipFile(src) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    edit(parts)
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, d in parts.items():
            z.writestr(n, d)
    return dst


def sub(part, pattern, repl, count=1):
    def edit(parts):
        new, n = re.subn(pattern.encode(), repl.encode(), parts[part], count=count)
        if n == 0:
            raise AssertionError(f'injection pattern {pattern!r} not found in {part}')
        parts[part] = new
    return edit


def remove(part):
    def edit(parts):
        del parts[part]
    return edit


def add(part, data):
    def edit(parts):
        parts[part] = data
    return edit

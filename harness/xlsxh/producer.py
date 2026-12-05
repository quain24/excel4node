"""Build excel4node files with the Node producers (scenarios and demos)."""
import os
import subprocess

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _node():
    return os.environ.get('NODE', 'node')


def build_scenario(name, out_dir):
    path = os.path.join(out_dir, f'{name}.xlsx')
    if not os.path.exists(path):
        proc = subprocess.run([_node(), os.path.join(ROOT, 'producers', 'build.js'), name, path],
                              capture_output=True, text=True, timeout=300)
        if proc.returncode != 0:
            raise RuntimeError(f'producer {name} failed: {proc.stderr}')
    return path


def build_demos(out_dir):
    """Returns {'legacy': path, 'office365': path}."""
    proc = subprocess.run([_node(), os.path.join(ROOT, 'producers', 'demo.js'), out_dir],
                          capture_output=True, text=True, timeout=300)
    if proc.returncode != 0:
        raise RuntimeError(f'demo producer failed: {proc.stderr}')
    return {m: os.path.join(out_dir, f'demo-{m}.xlsx') for m in ('legacy', 'office365')}

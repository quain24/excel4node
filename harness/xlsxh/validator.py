"""Layer 1 - schema + semantic validation with Microsoft's Open XML SDK.

Uses the self-contained OOXML-Validator binary shipped by the npm package @xarsh/ooxml-validator
(installed by `npm ci` in the harness folder). The CLI prints JSON; its exit code is NOT reliable
(0 is returned for invalid files), so only the JSON `ok`/`errors` fields are used.
"""
import json
import os
import platform
import subprocess

from .opc import Finding
from .profiles import PROFILES

HERE = os.path.dirname(os.path.abspath(__file__))


def validator_binary():
    env = os.environ.get('OOXML_VALIDATOR_CLI')
    if env:
        return env
    arch = {'x86_64': 'x64', 'aarch64': 'arm64', 'arm64': 'arm64'}[platform.machine()]
    system = {'Linux': 'linux', 'Darwin': 'darwin'}[platform.system()]
    path = os.path.join(HERE, '..', 'node_modules', '@xarsh', f'ooxml-validator-{system}-{arch}', 'ooxml-validator')
    if not os.path.exists(path):
        raise RuntimeError(f'OOXML validator not found at {path}; run `npm ci` in the harness folder')
    return os.path.abspath(path)


def validate(path, office_version):
    proc = subprocess.run([validator_binary(), path, office_version], capture_output=True, text=True, timeout=300)
    try:
        result = json.loads(proc.stdout)
    except json.JSONDecodeError:
        raise RuntimeError(f'validator produced no JSON (exit {proc.returncode}): {proc.stderr[:500]}')
    findings = []
    for e in result.get('errors', []):
        findings.append(Finding('schema', f"{office_version}:{e.get('errorType')}:{e.get('id')}",
                                e.get('path') or path, f"{e.get('description')} @ {e.get('xPath')}"))
    if not result.get('ok') and not findings:
        findings.append(Finding('schema', f'{office_version}:unknown', path, 'validator reported not ok without errors'))
    return findings


def validate_profile(path, profile):
    findings = []
    for v in PROFILES[profile]['validator_versions']:
        findings.extend(validate(path, v))
    return findings

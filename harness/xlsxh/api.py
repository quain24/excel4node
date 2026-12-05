"""Single entry point: run the static layers (package, schema, rules) for a profile."""
from .opc import check_package
from .rules import check_rules
from .validator import validate_profile


def inspect(path, profile='legacy', layers=('package', 'schema', 'rules')):
    findings, pkg = check_package(path)
    fatal = any(f.code in ('bad-zip', 'malformed-xml', 'no-content-types', 'no-root-rels') for f in findings)
    if 'package' not in layers:
        findings = []
    if 'schema' in layers:
        findings += validate_profile(path, profile)
    if 'rules' in layers and not fatal:
        findings += check_rules(pkg, profile)
    return findings


def summary(findings):
    return '\n'.join(str(f) for f in findings) or 'no findings'

#!/usr/bin/env python3
"""Run the xlsx harness and print a report meant for people.

    python3 run.py                 prepare excel4node, run everything
    python3 run.py --no-prepare    reuse the excel4node already installed in node_modules
    python3 run.py --only selftest | excel4node
    UPDATE_GOLDEN=1 python3 run.py  re-baseline golden snapshots after an approved output change

Exit code: 0 when every check passes, 1 otherwise.
"""
import argparse
import json
import os
import subprocess
import sys
import time
import importlib
import unittest
import warnings

HERE = os.path.dirname(os.path.abspath(__file__))
SUITES = {'selftest': 'tests.test_selftest', 'excel4node': 'tests.test_excel4node', 'office365': 'tests.test_office365'}
WIDTH = 78


def line(char='─'):
    print(char * WIDTH)


def fit(title, width=63):
    return title if len(title) <= width else title[:width - 3] + '...'


def first_line(text):
    return (text or '').strip().split('\n')[0].strip()


def short_reason(err_text, limit=12):
    """The useful part of a traceback: the final exception lines, trimmed."""
    lines = err_text.rstrip().split('\n')
    start = 0
    # keep from the exception line onwards
    for i in range(len(lines) - 1, -1, -1):
        if lines[i].startswith(('AssertionError', 'RuntimeError', 'TypeError', 'ValueError', 'KeyError', 'AttributeError', 'Exception')):
            start = i
            break
    body = [l for l in lines[start:] if l.strip()]
    if len(body) > limit:
        body = body[:limit] + [f'... ({len(body) - limit} more lines)']
    return body


class ReadableResult(unittest.TestResult):
    def __init__(self):
        super().__init__()
        self.section = None
        self.current_problems = []
        self.counts = {'pass': 0, 'fail': 0, 'skip': 0}
        self.failed_titles = []
        self.started = 0

    def startTest(self, test):
        super().startTest(test)
        cls = type(test)
        title = first_line(cls.__doc__) or cls.__name__
        if title != self.section:
            self.section = title
            print(f'\n{title}')
        self.current_problems = []
        self.started = time.time()

    def _problem(self, test, err, label=''):
        self.current_problems.append((label, self._exc_info_to_string(err, test)))

    def addFailure(self, test, err):
        super().addFailure(test, err)
        self._problem(test, err)

    def addError(self, test, err):
        super().addError(test, err)
        self._problem(test, err)

    def addSubTest(self, test, subtest, err):
        super().addSubTest(test, subtest, err)
        if err is not None:
            params = ', '.join(f'{k}={v}' for k, v in subtest.params.items())
            self._problem(test, err, params)

    def addSkip(self, test, reason):
        super().addSkip(test, reason)
        self.current_problems.append(('SKIP', reason))

    def stopTest(self, test):
        super().stopTest(test)
        title = first_line(test._testMethodDoc) or test._testMethodName
        secs = f'{time.time() - self.started:5.1f}s'
        if not self.current_problems:
            self.counts['pass'] += 1
            print(f'  PASS  {fit(title):<63} {secs}')
        elif self.current_problems[0][0] == 'SKIP':
            self.counts['skip'] += 1
            print(f'  SKIP  {title}  ({self.current_problems[0][1]})')
        else:
            self.counts['fail'] += 1
            self.failed_titles.append(f'{self.section} > {title}')
            print(f'  FAIL  {fit(title):<63} {secs}')
            for label, text in self.current_problems:
                if label:
                    print(f'        - {label}')
                for l in short_reason(text):
                    print(f'          {l}')


def load_in_file_order(module_names):
    """Test classes and methods in the order they are written (unittest sorts them alphabetically)."""
    suite = unittest.TestSuite()
    for name in module_names:
        module = importlib.import_module(name)
        module_suite = unittest.TestSuite()
        for obj in vars(module).values():
            if isinstance(obj, type) and issubclass(obj, unittest.TestCase) and obj.__module__ == module.__name__:
                for attr in vars(obj):
                    if attr.startswith('test'):
                        module_suite.addTest(obj(attr))
        # keep setUpModule/tearDownModule working: wrap in a suite per module
        suite.addTest(module_suite)
    return suite


def tool_version(cmd):
    try:
        return subprocess.run(cmd, capture_output=True, text=True, timeout=60).stdout.strip().split('\n')[0]
    except Exception as e:
        return f'not available ({e.__class__.__name__})'


def header():
    line('═')
    print('xlsx harness - excel4node output checked by simulated spreadsheet consumers')
    line('═')
    node = os.environ.get('NODE', 'node')
    pkg = os.path.join(HERE, 'node_modules', 'excel4node', 'package.json')
    e4n = json.load(open(pkg))['version'] if os.path.exists(pkg) else 'not installed'
    import lxml, openpyxl
    rows = [
        ('excel4node', e4n),
        ('Node.js', tool_version([node, '--version'])),
        ('Python', sys.version.split()[0]),
        ('LibreOffice', tool_version(['soffice', '--version'])),
        ('OOXML validator', 'Open XML SDK via @xarsh/ooxml-validator ' + json.load(open(os.path.join(HERE, 'package.json')))['devDependencies']['@xarsh/ooxml-validator']),
        ('openpyxl / lxml', f'{openpyxl.__version__} / {lxml.__version__}'),
        ('Profiles', 'legacy = Office2007 + Office2013, o365 = Microsoft365'),
    ]
    for k, v in rows:
        print(f'  {k:<17}{v}')


def prepare():
    print('\nPreparing: installing excel4node from its npm tarball ...', end=' ', flush=True)
    proc = subprocess.run([os.path.join(HERE, 'tools', 'prepare.sh')], capture_output=True, text=True)
    if proc.returncode != 0:
        print('FAILED')
        print(proc.stdout[-2000:], proc.stderr[-2000:])
        sys.exit(1)
    print('done')


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--no-prepare', action='store_true', help='do not reinstall excel4node')
    ap.add_argument('--only', choices=sorted(SUITES), help='run one suite')
    args = ap.parse_args()
    os.chdir(HERE)
    sys.path.insert(0, HERE)

    if not args.no_prepare:
        prepare()
    header()

    # openpyxl warns when it cannot split a header/footer into sections; not a test result
    warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')
    names = [SUITES[args.only]] if args.only else list(SUITES.values())
    suite = load_in_file_order(names)
    result = ReadableResult()
    started = time.time()
    suite.run(result)

    print()
    line('═')
    c = result.counts
    verdict = 'PASS' if c['fail'] == 0 and result.wasSuccessful() else 'FAIL'
    print(f'RESULT: {verdict}   {c["pass"]} passed, {c["fail"]} failed, {c["skip"]} skipped   ({time.time() - started:.0f}s)')
    for t in result.failed_titles:
        print(f'  failed: {t}')
    demos = [os.path.join('out', 'demo', f'demo-{m}.xlsx') for m in ('legacy', 'office365')]
    if all(os.path.exists(os.path.join(HERE, d)) for d in demos):
        print('  demo files: ' + ', '.join(os.path.join(HERE, d) for d in demos))
    if os.environ.get('UPDATE_GOLDEN') == '1':
        print('  note: UPDATE_GOLDEN=1 - golden snapshots were rewritten from this run')
    line('═')
    return 0 if verdict == 'PASS' else 1


if __name__ == '__main__':
    sys.exit(main())

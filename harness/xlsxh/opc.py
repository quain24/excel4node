"""Layer 0 - OPC package integrity (ECMA-376 Part 2).

Checks that do not depend on SpreadsheetML semantics:
  * the file is a readable zip without duplicate entries
  * [Content_Types].xml exists and assigns a content type to every part
  * every .rels file belongs to an existing source part, has unique Ids and
    every internal target exists
  * every r:id / r:embed / r:link attribute used in a part resolves in that part's .rels
  * every part is reachable from the package root (no orphans)
  * every XML part is well-formed
"""
import posixpath
import zipfile
from dataclasses import dataclass, field

from lxml import etree

CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
XML_EXTENSIONS = ('.xml', '.rels', '.vml')


@dataclass
class Finding:
    layer: str
    code: str
    part: str
    message: str

    def __str__(self):
        return f'[{self.layer}:{self.code}] {self.part}: {self.message}'


@dataclass
class Package:
    path: str
    parts: dict = field(default_factory=dict)  # name (no leading slash) -> bytes

    @classmethod
    def open(cls, path):
        pkg = cls(path)
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            pkg.duplicates = sorted({n for n in names if names.count(n) > 1})
            for n in names:
                if not n.endswith('/'):
                    pkg.parts[n] = z.read(n)
        return pkg

    def xml(self, name):
        return etree.fromstring(self.parts[name])

    def rels_name_for(self, part):
        d, b = posixpath.split(part)
        return posixpath.join(d, '_rels', b + '.rels')

    def relationships(self, part):
        """Relationships whose source is `part` ('' = package root).
        Returns list of dicts with Id, Type, Target, TargetMode, resolved (part name or None for external)."""
        rels_name = '_rels/.rels' if part == '' else self.rels_name_for(part)
        if rels_name not in self.parts:
            return []
        out = []
        base = posixpath.dirname(part)
        for rel in self.xml(rels_name).findall(f'{{{REL_NS}}}Relationship'):
            mode = rel.get('TargetMode', 'Internal')
            target = rel.get('Target')
            resolved = None
            if mode != 'External':
                if target.startswith('/'):
                    resolved = target[1:]
                else:
                    resolved = posixpath.normpath(posixpath.join(base, target))
            out.append({'Id': rel.get('Id'), 'Type': rel.get('Type'), 'Target': target,
                        'TargetMode': mode, 'resolved': resolved})
        return out

    def rel_target(self, part, type_suffix):
        for r in self.relationships(part):
            if r['Type'].endswith(type_suffix):
                return r['resolved']
        return None

    def workbook_part(self):
        return self.rel_target('', '/officeDocument')

    def sheet_parts(self):
        """Ordered list of (sheet name, part name) as listed in workbook.xml."""
        wb = self.workbook_part()
        ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        rels = {r['Id']: r['resolved'] for r in self.relationships(wb)}
        out = []
        for s in self.xml(wb).findall('m:sheets/m:sheet', ns):
            out.append((s.get('name'), rels.get(s.get(f'{{{R_NS}}}id'))))
        return out


def check_package(path):
    findings = []

    def f(code, part, msg):
        findings.append(Finding('package', code, part, msg))

    try:
        pkg = Package.open(path)
    except zipfile.BadZipFile as e:
        f('bad-zip', path, str(e))
        return findings, None

    for d in pkg.duplicates:
        f('duplicate-entry', d, 'zip contains this entry more than once')

    # well-formedness
    for name, data in pkg.parts.items():
        if name.endswith(XML_EXTENSIONS) or name == '[Content_Types].xml':
            try:
                etree.fromstring(data)
            except etree.XMLSyntaxError as e:
                f('malformed-xml', name, str(e))
    if any(x.code == 'malformed-xml' for x in findings):
        return findings, pkg

    # content types
    if '[Content_Types].xml' not in pkg.parts:
        f('no-content-types', '[Content_Types].xml', 'missing')
        return findings, pkg
    ct = pkg.xml('[Content_Types].xml')
    defaults = {d.get('Extension').lower(): d.get('ContentType') for d in ct.findall(f'{{{CT_NS}}}Default')}
    overrides = {o.get('PartName').lower(): o.get('ContentType') for o in ct.findall(f'{{{CT_NS}}}Override')}
    for name in pkg.parts:
        if name == '[Content_Types].xml':
            continue
        base = posixpath.basename(name)
        ext = base.rsplit('.', 1)[1].lower() if '.' in base else ''
        if ('/' + name).lower() not in overrides and ext not in defaults:
            f('no-content-type', name, 'part has neither an Override nor a Default content type')
    for pn in overrides:
        if pn[1:] not in {n.lower() for n in pkg.parts}:
            f('override-without-part', pn, 'content type Override for a part that does not exist')

    # relationships
    if '_rels/.rels' not in pkg.parts:
        f('no-root-rels', '_rels/.rels', 'missing')
        return findings, pkg
    reachable = {'[Content_Types].xml', '_rels/.rels'}
    queue = ['']
    seen_sources = set()
    while queue:
        src = queue.pop()
        if src in seen_sources:
            continue
        seen_sources.add(src)
        rels_name = '_rels/.rels' if src == '' else pkg.rels_name_for(src)
        if rels_name in pkg.parts:
            reachable.add(rels_name)
        rels = pkg.relationships(src)
        ids = [r['Id'] for r in rels]
        for dup in sorted({i for i in ids if ids.count(i) > 1}):
            f('duplicate-rel-id', rels_name, f'relationship Id {dup} used more than once')
        for r in rels:
            if r['resolved'] is None:
                continue
            if r['resolved'] not in pkg.parts:
                f('dangling-rel', rels_name, f"{r['Id']} -> {r['Target']} does not exist")
                continue
            reachable.add(r['resolved'])
            queue.append(r['resolved'])

    for name in pkg.parts:
        if name.endswith('.rels'):
            src = name.replace('_rels/', '')[:-len('.rels')]
            if name != '_rels/.rels' and src not in pkg.parts:
                f('rels-without-source', name, f'source part {src} does not exist')
        elif name not in reachable:
            f('orphan-part', name, 'part is not reachable through relationships')

    # r:id references resolve
    for name, data in pkg.parts.items():
        if not name.endswith(('.xml', '.vml')) or name == '[Content_Types].xml':
            continue
        ids = {r['Id'] for r in pkg.relationships(name)}
        for el in etree.fromstring(data).iter():
            if not isinstance(el.tag, str):
                continue
            for attr in ('id', 'embed', 'link', 'pict'):
                v = el.get(f'{{{R_NS}}}{attr}')
                if v is not None and v not in ids:
                    f('unresolved-rid', name, f'r:{attr}="{v}" on <{etree.QName(el).localname}> has no relationship')
    return findings, pkg

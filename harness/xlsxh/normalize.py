"""Golden-master normalisation.

Turns an .xlsx into a stable text snapshot: every part in name order, XML parts canonicalised
(C14N 2.0, attributes sorted) and pretty printed, binary parts replaced by their sha256.
Volatile values are masked: docProps/core.xml timestamps and comment GUIDs.
The snapshot detects *changes*; it makes no claim of correctness (bugs are re-baselined after fixes).
"""
import difflib
import hashlib
import re
import zipfile

from lxml import etree

VOLATILE = [
    (re.compile(rb'(<dcterms:(?:created|modified)[^>]*>)[^<]*(</dcterms:)'), rb'\1TIMESTAMP\2'),
    (re.compile(rb'guid="\{[0-9A-F-]{36}\}"'), rb'guid="{GUID}"'),
    # extended conditional formatting links rules by a random id
    (re.compile(rb'(<x14:id>)\{[0-9A-Fa-f-]{36}\}'), rb'\1{ID}'),
    (re.compile(rb'(<x14:cfRule[^>]* id=")\{[0-9A-Fa-f-]{36}\}'), rb'\1{ID}'),
    # threaded comments: random ids (thread, reply, person, legacy note author) and creation time
    (re.compile(rb'((?:personId|parentId| id)="\{)[0-9A-Fa-f-]{36}(\})'), rb'\1GUID\2'),
    (re.compile(rb'tc=\{[0-9A-Fa-f-]{36}\}'), rb'tc={GUID}'),
    (re.compile(rb' dT="[^"]*"'), rb' dT="TIMESTAMP"'),
    # SHA-512 protection uses a random salt, so salt and hash change on every write
    (re.compile(rb'((?:workbook)?(?:S|s)altValue|(?:workbook)?(?:H|h)ashValue)="[^"]*"'), rb'\1="RANDOM"'),
]


def snapshot(path):
    out = []
    with zipfile.ZipFile(path) as z:
        for name in sorted(z.namelist()):
            data = z.read(name)
            out.append(f'===== {name}')
            if name.endswith(('.xml', '.rels', '.vml')):
                for rx, repl in VOLATILE:
                    data = rx.sub(repl, data)
                canon = etree.canonicalize(xml_data=data.decode('utf-8'))
                tree = etree.fromstring(canon.encode('utf-8'), etree.XMLParser(remove_blank_text=True))
                out.append(etree.tostring(tree, pretty_print=True, encoding='unicode').rstrip('\n'))
            else:
                out.append(f'sha256 {hashlib.sha256(data).hexdigest()} ({len(data)} bytes)')
    return '\n'.join(out) + '\n'


def split_parts(snapshot_text):
    parts, name = {}, None
    for row in snapshot_text.split('\n'):
        if row.startswith('===== '):
            name = row[6:]
            parts[name] = []
        elif name is not None:
            parts[name].append(row)
    return parts


def golden_difference(name, golden, snap):
    """Readable summary: which parts changed and the first changed lines."""
    old, new = split_parts(golden), split_parts(snap)
    lines = [f'scenario {name!r} output differs from golden/{name}.txt']
    for part in sorted(set(old) | set(new)):
        if part not in new:
            lines.append(f'  part removed: {part}')
        elif part not in old:
            lines.append(f'  part added:   {part}')
        elif old[part] != new[part]:
            diff = [d for d in difflib.unified_diff(old[part], new[part], lineterm='', n=0) if d[:1] in '+-' and d[:3] not in ('+++', '---')]
            lines.append(f'  part changed: {part}  ({len(diff)} lines)')
            # namespace declarations are noise in a human diff
            lines.extend('      ' + re.sub(r' xmlns(:\w+)?="[^"]*"', '', d).strip()[:120] for d in diff[:4])
    lines.append('  If the change is intended: UPDATE_GOLDEN=1 python3 run.py')
    return '\n'.join(lines)

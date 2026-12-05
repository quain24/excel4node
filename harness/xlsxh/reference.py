"""H1 - reference comparison: compare one feature's XML in an excel4node file with the same feature
written by XlsxWriter (an independent writer that follows Excel's output)."""
import zipfile

from lxml import etree

from .opc import Package

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}


def canonical_part(path, part):
    """Part as canonical XML text (attribute order and whitespace normalised), or None if missing."""
    with zipfile.ZipFile(path) as z:
        if part not in z.namelist():
            return None
        return etree.canonicalize(xml_data=z.read(part).decode('utf-8'), strip_text=True)


def content_type(path, part):
    pkg = Package.open(path)
    ct = pkg.xml('[Content_Types].xml')
    for o in ct.findall('{http://schemas.openxmlformats.org/package/2006/content-types}Override'):
        if o.get('PartName') == '/' + part:
            return o.get('ContentType')
    return None


def relationship_types(path, source, target):
    """Relationship types from source part to target part."""
    pkg = Package.open(path)
    return sorted(r['Type'] for r in pkg.relationships(source) if r['resolved'] == target)


def cell(path, sheet_name, ref):
    """A cell as {'attrs': {...}, 'f': {...attrs, 'text'}} with the style index left out."""
    pkg = Package.open(path)
    part = dict(pkg.sheet_parts())[sheet_name]
    c = pkg.xml(part).find(f'.//m:c[@r="{ref}"]', NS)
    if c is None:
        return None
    attrs = {k: v for k, v in c.attrib.items() if k not in ('s', 'r')}
    f = c.find('m:f', NS)
    formula = None if f is None else dict(f.attrib, text=f.text)
    return {'attrs': attrs, 'f': formula}

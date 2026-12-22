"""Builds the Word add-in (one .dotm file) from the text files in src/. Standard library only.

Usage: python build.py <output.dotm> [--tests]
  --tests   also adds the test macros from tests/, for tests/run.ps1

src/*.bas are modules, src/*.cls are classes, src/*.frm is the code of a window.
The macro file format is described in Microsoft's open specifications MS-OVBA, MS-CFB and MS-OFORMS.
"""
import math
import re
import struct
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).parent
PROJECT_NAME = 'CheckBeforeSending'  # a test build adds 'Tests'
PROJECT_ID = '{7C1D2E54-3B0A-4F0B-9B6E-5A1F2C8D9E01}'
FORM_BASE = '0{7C1D2E54-3B0A-4F0B-9B6E-5A1F2C8D9E02}{7C1D2E54-3B0A-4F0B-9B6E-5A1F2C8D9E03}'
CLASS_BASE = '0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}'
DOCUMENT_BASE = '0{00020906-0000-0000-C000-000000000046}'
FORM_WIDTH, FORM_HEIGHT = 324, 436  # points
PROCEDURAL, OBJECT = 0x21, 0x22  # module types

# Windows finds these libraries by their id, so only the file name is given.
REFERENCES = [
    ('stdole', '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#stdole2.tlb#OLE Automation'),
    ('MSForms', '*\\G{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0#FM20.DLL#Microsoft Forms 2.0 Object Library'),
]

# VBA source is not Unicode, so Hebrew would break on computers without a Hebrew system language.
# Each Hebrew string is replaced by U("...") with the character codes.
DECODER = '''Option Explicit

Public Function U(codes As String) As String
    Dim i As Long
    For i = 1 To Len(codes) Step 4
        U = U & ChrW$(CLng("&H" & Mid$(codes, i, 4)))
    Next i
End Function
'''


def encode_hebrew(source: str) -> str:
    def encode(match):
        text = match.group(1).replace('""', '"')
        return match.group(0) if text.isascii() else 'U("%s")' % ''.join(f'{ord(c):04X}' for c in text)
    return re.sub(r'"((?:[^"\n]|"")*)"', encode, source)


def module(name: str, body: str, base: str = '', predeclared: bool = False, exposed: bool = False) -> bytes:
    lines = [f'Attribute VB_Name = "{name}"']
    if base:
        lines += [f'Attribute VB_Base = "{base}"', 'Attribute VB_GlobalNameSpace = False',
                  'Attribute VB_Creatable = False', f'Attribute VB_PredeclaredId = {predeclared}',
                  f'Attribute VB_Exposed = {exposed}', 'Attribute VB_TemplateDerived = False',
                  f'Attribute VB_Customizable = {exposed}']
    lines += body.splitlines()
    too_long = [line for line in lines if len(line) > 1000]
    assert not too_long, f'{name}: VBA allows 1023 characters in a line: {too_long[0][:80]}'
    return ('\r\n'.join(lines) + '\r\n').encode('ascii')


def read_sources(with_tests: bool) -> dict:
    """{module name: (type, kind, source)}. The kind is its word in the PROJECT stream."""
    sources = {
        'ThisDocument': (OBJECT, 'Document', module('ThisDocument', '', DOCUMENT_BASE, True, True)),
        'Hebrew': (PROCEDURAL, 'Module', module('Hebrew', DECODER)),
    }
    files = sorted((HERE / 'src').iterdir()) + (sorted((HERE / 'tests').glob('*.bas')) if with_tests else [])
    for path in files:
        name = path.stem
        if path.suffix not in ('.bas', '.cls', '.frm'):
            continue
        body = encode_hebrew(path.read_text(encoding='utf-8'))
        if path.suffix == '.bas':
            sources[name] = (PROCEDURAL, 'Module', module(name, body))
        elif path.suffix == '.cls':
            sources[name] = (OBJECT, 'Class', module(name, body, CLASS_BASE))
        else:
            sources[name] = (OBJECT, 'BaseClass', module(name, body, FORM_BASE, predeclared=True))
    if with_tests:
        sources['TestList'] = (PROCEDURAL, 'Module', module('TestList', test_list()))
    return sources


def test_names() -> list:
    return [f'{path.stem}.{name}' for path in sorted((HERE / 'tests').glob('*Tests.bas'))
            for name in re.findall(r'^Public Sub (\w+)\(\)', path.read_text(encoding='utf-8'), re.M)]


def test_list() -> str:
    """Each test gets a direct call, so that an error in it can be caught."""
    cases = ''.join(f'        Case "{name}": {name}\n' for name in test_names())
    return f'''Option Explicit

Public Function RunTest(ByVal name As String, ByVal folder As String) As String
    Testing.Fixtures = folder
    On Error GoTo Failed
    Select Case name
{cases}        Case Else: Err.Raise 5, , "unknown test"
    End Select
    RunTest = "ok"
    Testing.CleanUp
    Exit Function
Failed:
    RunTest = "FAIL " & Err.Description
    Testing.CleanUp
End Function
'''


# --- MS-OVBA: the macro project ---

def compress(data: bytes) -> bytes:
    out = bytearray(b'\x01')
    for start in range(0, len(data), 4096):
        chunk = data[start:start + 4096]
        body = compress_chunk(chunk)
        if len(body) > 4096:
            assert len(chunk) == 4096
            out += struct.pack('<H', 4095 | 0x3000) + chunk
        else:
            out += struct.pack('<H', (len(body) - 1) | 0xB000) + body
    return bytes(out)


def compress_chunk(chunk: bytes) -> bytes:
    out, at = bytearray(), 0
    while at < len(chunk):
        flags, tokens = 0, bytearray()
        for bit in range(8):
            if at >= len(chunk):
                break
            bits = max(math.ceil(math.log2(at)), 4) if at else 4
            longest = min((0xFFFF >> bits) + 3, len(chunk) - at)
            size, offset, length = 0, 0, 3
            while length <= longest:
                found = chunk.rfind(chunk[at:at + length], 0, at + length - 1)
                if found < 0:
                    break
                size, offset = length, at - found
                length += 1
            if size:
                flags |= 1 << bit
                tokens += struct.pack('<H', ((offset - 1) << (16 - bits)) | (size - 3))
                at += size
            else:
                tokens.append(chunk[at])
                at += 1
        out.append(flags)
        out += tokens
    return bytes(out)


def u16(value: int) -> bytes:
    return struct.pack('<H', value)


def u32(value: int) -> bytes:
    return struct.pack('<I', value)


def record(kind: int, data: bytes = b'') -> bytes:
    return u16(kind) + u32(len(data)) + data


def both(kind: int, unicode_kind: int, text: str) -> bytes:
    return record(kind, text.encode('ascii')) + record(unicode_kind, text.encode('utf-16-le'))


def dir_stream(project: str, sources: dict) -> bytes:
    out = (record(0x01, u32(1)) + record(0x02, u32(0x409)) + record(0x14, u32(0x409)) + record(0x03, u16(1252))
           + record(0x04, project.encode('ascii')) + both(0x05, 0x40, '') + both(0x06, 0x3D, '')
           + record(0x07, u32(0)) + record(0x08, u32(0)) + u16(0x09) + u32(4) + u32(1) + u16(0)
           + both(0x0C, 0x3C, ''))
    for name, libid in REFERENCES:
        out += both(0x16, 0x3E, name) + record(0x0D, u32(len(libid)) + libid.encode('ascii') + bytes(6))
    out += record(0x0F, u16(len(sources))) + record(0x13, u16(0xFFFF))
    for name, (kind, _, _) in sources.items():
        out += (both(0x19, 0x47, name) + both(0x1A, 0x32, name) + both(0x1C, 0x48, '') + record(0x31, u32(0))
                + record(0x1E, u32(0)) + record(0x2C, u16(0xFFFF)) + record(kind) + record(0x2B))
    return out + record(0x10)


def scramble(data: bytes, seed: int) -> str:
    """The format requires these fields even when the project has no password (MS-OVBA 2.4.3)."""
    key = sum(PROJECT_ID.encode()) & 0xFF
    out = [seed, seed ^ 2, seed ^ key]
    previous, before, plain = out[2], out[1], key
    for value in bytes((seed & 6) // 2) + u32(len(data)) + data:
        encoded = value ^ ((before + plain) & 0xFF)
        out.append(encoded)
        previous, before, plain = encoded, previous, value
    return ''.join(f'{b:02X}' for b in out)


def project_stream(project: str, sources: dict) -> bytes:
    lines = [f'ID="{PROJECT_ID}"']
    for name, (_, kind, _) in sources.items():
        if kind == 'BaseClass':
            lines.append('Package={AC9F2F90-E877-11CE-9F68-00AA00574A4F}')
        lines.append(f'{kind}={name}' + ('/&H00000000' if kind == 'Document' else ''))
    lines += [
        f'Name="{project}"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
        f'CMG="{scramble(bytes(4), 0x10)}"', f'DPB="{scramble(bytes(1), 0x20)}"',
        f'GC="{scramble(bytes([0xFF]), 0x30)}"', '',
        '[Host Extender Info]', '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000', '',
        '[Workspace]',
    ]
    lines += [f'{name}=0, 0, 0, 0, C' + (', 0, 0, 0, 0, C' if kind == 'BaseClass' else '')
              for name, (_, kind, _) in sources.items()]
    return ('\r\n'.join(lines) + '\r\n').encode('ascii')


# --- MS-OFORMS: an empty window. The macro adds the controls when the window opens. ---

def form_storage(name: str) -> dict:
    def himetric(points):
        return round(points * 2540 / 72)

    form = (struct.pack('<BBHI', 0, 4, 28, 0x08000C40) + u32(0x8004) + u32(32000)
            + u32(himetric(FORM_WIDTH)) + u32(himetric(FORM_HEIGHT)) + bytes(8) + bytes(8))
    title, kind = b'Microsoft Forms 2.0 Form\0', b'Embedded Object\0'
    comp = (bytes.fromhex('0100FEFF030A0000FFFFFFFF') + bytes(16) + u32(len(title)) + title
            + u32(len(kind)) + kind + bytes(4) + bytes.fromhex('F439B271') + bytes(12))
    frame = '\r\n'.join([
        'VERSION 5.00', 'Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ' + name + ' ',
        '   Caption         =   " "',
        f'   ClientHeight    =   {FORM_HEIGHT * 20}',
        '   ClientLeft      =   120',
        '   ClientTop       =   465',
        f'   ClientWidth     =   {FORM_WIDTH * 20}',
        "   RightToLeft     =   -1  'True",
        "   StartUpPosition =   0  'Manual",
        'End', '',
    ]).encode('ascii')
    return {'f': form, 'o': b'', '\x01CompObj': comp, '\x03VBFrame': frame}


# --- MS-CFB: the container file ---

FREE, END, FAT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD


def compound_file(tree: dict) -> bytes:
    entries = [{'name': 'Root Entry', 'type': 5, 'child': FREE, 'left': FREE, 'right': FREE, 'data': b''}]

    def add(children: dict) -> int:
        ids = []
        for name in sorted(children, key=lambda n: (len(n), n.upper())):
            value = children[name]
            is_folder = isinstance(value, dict)
            index = len(entries)
            entries.append({'name': name, 'type': 1 if is_folder else 2, 'child': FREE,
                            'left': FREE, 'right': FREE, 'data': b'' if is_folder else value})
            ids.append(index)
            if is_folder:
                entries[index]['child'] = add(value)

        def balance(part):
            if not part:
                return FREE
            middle = len(part) // 2
            entries[part[middle]]['left'] = balance(part[:middle])
            entries[part[middle]]['right'] = balance(part[middle + 1:])
            return part[middle]
        return balance(ids)

    entries[0]['child'] = add(tree)
    sectors, fat, mini, mini_fat = [], [], bytearray(), []

    def store(data: bytes) -> int:
        if not data:
            return END
        first, count = len(sectors), math.ceil(len(data) / 512)
        for i in range(count):
            sectors.append(data[i * 512:(i + 1) * 512].ljust(512, b'\0'))
            fat.append(first + i + 1 if i < count - 1 else END)
        return first

    for entry in entries[1:]:
        data = entry['data']
        entry['size'] = len(data)
        if not data or len(data) >= 4096:
            entry['start'] = store(data) if entry['type'] == 2 else 0
            continue
        entry['start'], count = len(mini_fat), math.ceil(len(data) / 64)
        mini_fat += [entry['start'] + i + 1 for i in range(count - 1)] + [END]
        mini += data.ljust(count * 64, b'\0')
    entries[0]['start'], entries[0]['size'] = store(bytes(mini)), len(mini)

    raw_mini_fat = b''.join(u32(v) for v in mini_fat)
    raw_mini_fat += b'\xFF' * (-len(raw_mini_fat) % 512)
    mini_fat_start = store(raw_mini_fat)
    raw = b''
    for e in entries:
        name = e['name'].encode('utf-16-le')
        raw += (name.ljust(64, b'\0')
                + struct.pack('<HBBIII', len(name) + 2, e['type'], 1, e['left'], e['right'], e['child'])
                + bytes(36) + struct.pack('<IQ', e['start'], e['size']))
    while len(raw) % 512:
        raw += bytes(64) + struct.pack('<HBBIII', 0, 0, 0, FREE, FREE, FREE) + bytes(48)
    dir_start = store(raw)

    fat_count = 1
    while len(sectors) + fat_count > fat_count * 128:
        fat_count += 1
    fat_ids = list(range(len(sectors), len(sectors) + fat_count))
    fat += [FAT] * fat_count
    fat += [FREE] * (fat_count * 128 - len(fat))
    header = (bytes.fromhex('D0CF11E0A1B11AE1') + bytes(16) + struct.pack('<HHHHH', 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
              + struct.pack('<IIIIIIIII', 0, fat_count, dir_start, 0, 4096, mini_fat_start,
                            len(raw_mini_fat) // 512, END, 0)
              + struct.pack('<109I', *(fat_ids + [FREE] * (109 - fat_count))))
    return header + b''.join(sectors) + struct.pack(f'<{len(fat)}I', *fat)


def vba_project(with_tests: bool) -> bytes:
    project = PROJECT_NAME + ('Tests' if with_tests else '')
    sources = read_sources(with_tests)
    names = b''.join(n.encode('ascii') + b'\0' + n.encode('utf-16-le') + b'\0\0' for n in sources) + b'\0\0'
    vba = {name: compress(text) for name, (_, _, text) in sources.items()}
    vba['dir'] = compress(dir_stream(project, sources))
    vba['_VBA_PROJECT'] = bytes.fromhex('CC61FFFF000000')
    forms = {name: form_storage(name) for name, (_, kind, _) in sources.items() if kind == 'BaseClass'}
    return compound_file({'VBA': vba, 'PROJECT': project_stream(project, sources), 'PROJECTwm': names, **forms})


# --- The Word file around it ---

XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PACKAGE = 'http://schemas.openxmlformats.org/package/2006'
WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
MICROSOFT = 'http://schemas.microsoft.com/office'


def parts(project: bytes) -> dict:
    return {
        '[Content_Types].xml': XML + f'<Types xmlns="{PACKAGE}/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
            '<Override PartName="/word/document.xml"'
            ' ContentType="application/vnd.ms-word.template.macroEnabledTemplate.main+xml"/>'
            '</Types>',
        '_rels/.rels': XML + f'<Relationships xmlns="{PACKAGE}/relationships">'
            f'<Relationship Id="rId1" Type="{OFFICE}/officeDocument" Target="word/document.xml"/>'
            f'<Relationship Id="rId2" Type="{MICROSOFT}/2007/relationships/ui/extensibility"'
            ' Target="customUI/customUI14.xml"/>'
            '</Relationships>',
        'word/document.xml': XML + f'<w:document xmlns:w="{WORD}"><w:body><w:p/></w:body></w:document>',
        'word/_rels/document.xml.rels': XML + f'<Relationships xmlns="{PACKAGE}/relationships">'
            f'<Relationship Id="rId1" Type="{MICROSOFT}/2006/relationships/vbaProject" Target="vbaProject.bin"/>'
            '</Relationships>',
        'word/vbaProject.bin': project,
        'customUI/customUI14.xml': (HERE / 'src' / 'ribbon.xml').read_text(encoding='utf-8'),
    }


def build(target: Path, with_tests: bool = False, project: bytes = None) -> None:
    """project is the macro project to use, for release.py. Without it, the project is made from src/."""
    target.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(target, 'w', zipfile.ZIP_DEFLATED) as package:
        for name, data in parts(project or vba_project(with_tests)).items():
            package.writestr(name, data)


if __name__ == '__main__':
    target = Path(sys.argv[1])
    build(target, '--tests' in sys.argv[2:])
    print(f'{target.name}: {target.stat().st_size} bytes')

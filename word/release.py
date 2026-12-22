"""Makes the file to give to people: dist/CheckBeforeSending.dotm. Needs Windows with Word.

Usage: python release.py
Then:  dotnet build -c Release setup -o dist    makes dist/CheckBeforeSending-Setup.exe, which carries that file

Word opens the built file and saves it once, so that it also holds compiled code. A macro file with source but
without compiled code looks like a known way to hide harmful code, and security products can block it.
Only the macro project is taken from the file that Word saved, because Word writes the user's name in other parts.
"""
import os
import struct
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

import build

HERE = Path(__file__).parent
TARGET = HERE / 'dist' / 'CheckBeforeSending.dotm'
PROJECT = 'word/vbaProject.bin'


def read_compound_file(data: bytes) -> dict:
    """{stream name: content} of an MS-CFB file."""
    def sector(number):
        return data[512 * (number + 1):512 * (number + 2)]

    def chain(at):
        out = b''
        while at < 0xFFFFFFFA:
            out += sector(at)
            at = fat[at]
        return out

    fat = [v for n in struct.unpack('<109I', data[76:512]) if n < 0xFFFFFFFA for v in struct.unpack('<128I', sector(n))]
    entries = chain(struct.unpack('<I', data[48:52])[0])
    mini_fat = [v for v, in struct.iter_unpack('<I', chain(struct.unpack('<I', data[60:64])[0]))]
    mini = chain(struct.unpack('<I', entries[116:120])[0])
    streams = {}
    for at in range(0, len(entries), 128):
        entry = entries[at:at + 128]
        name_size, kind = struct.unpack('<HB', entry[64:67])
        if kind != 2:
            continue
        start, size = struct.unpack('<IQ', entry[116:128])
        content = b''
        if size >= 4096:
            content = chain(start)
        else:
            while len(content) < size:
                content += mini[start * 64:start * 64 + 64]
                start = mini_fat[start]
        streams[entry[:name_size - 2].decode('utf-16-le')] = content[:size]
    return streams


def decompress(data: bytes) -> bytes:
    """MS-OVBA 2.4.1, the opposite of build.compress."""
    out, at = bytearray(), 1
    while at < len(data):
        header, = struct.unpack('<H', data[at:at + 2])
        end, at, start = at + (header & 0xFFF) + 3, at + 2, len(out)
        if not header & 0x8000:
            out += data[at:at + 4096]
            at = end
            continue
        while at < end:
            flags = data[at]
            at += 1
            for bit in range(8):
                if at >= end:
                    break
                if not flags >> bit & 1:
                    out.append(data[at])
                    at += 1
                    continue
                token, = struct.unpack('<H', data[at:at + 2])
                at += 2
                bits = max((len(out) - start - 1).bit_length(), 4)
                for _ in range((token & (0xFFFF >> bits)) + 3):
                    out.append(out[-(token >> (16 - bits)) - 1])
    return bytes(out)


def read_modules(streams: dict) -> dict:
    """{module name: source}. The 'dir' stream says where the source starts in each module."""
    directory, modules, name = decompress(streams['dir']), {}, None
    at = 0
    while at < len(directory):
        kind, size = struct.unpack('<HI', directory[at:at + 6])
        if kind == 0x09:
            size = 6  # the version record has a fixed size
        content = directory[at + 6:at + 6 + size]
        if kind == 0x19:
            name = content.decode('ascii')
        elif kind == 0x31:
            modules[name] = decompress(streams[name][struct.unpack('<I', content)[0]:])
        at += 6 + size
    return modules


def code_lines(source: bytes) -> list:
    """Word rewrites the Attribute lines and can change the capitals of names. VBA ignores capitals."""
    return [line for line in source.lower().splitlines() if not line.startswith(b'attribute ')]


def problems(project: bytes, sources: dict, personal: list) -> list:
    streams = read_compound_file(project)
    modules = read_modules(streams)
    found = []
    if set(modules) != set(sources):
        found.append('modules are different')
    found += [f'source is different: {name}' for name in modules
              if name in sources and code_lines(modules[name]) != code_lines(sources[name][2])]
    if len(streams['_VBA_PROJECT']) <= 7:
        found.append('no compiled code')
    everything = b''.join([project, decompress(streams['dir']), *streams.values()]).lower()
    for detail in personal:
        if detail and any(detail.lower().encode(encoding, 'ignore') in everything for encoding in ('utf-8', 'cp1255', 'utf-16-le')):
            found.append(f'personal detail: {detail}')
    return found


def main() -> None:
    with tempfile.TemporaryDirectory() as folder:
        built, saved = Path(folder) / 'built.dotm', Path(folder) / 'saved.dotm'
        build.build(built)
        word = subprocess.run(['pwsh', '-NoProfile', '-File', HERE / 'save-in-word.ps1', built, saved],
                              capture_output=True, encoding='utf-8', timeout=60)
        if word.returncode:
            sys.exit(f'Word did not save the file: {word.stderr or word.stdout}')
        project = zipfile.ZipFile(saved).read(PROJECT)
    found = problems(project, build.read_sources(with_tests=False), [os.environ['USERNAME'], word.stdout.strip()])
    if found:
        sys.exit('Not released: ' + ', '.join(found))
    build.build(TARGET, project=project)
    print(f'{TARGET}: {TARGET.stat().st_size} bytes, source matches src/, no personal details')


if __name__ == '__main__':
    main()

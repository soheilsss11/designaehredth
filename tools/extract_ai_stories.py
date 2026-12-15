"""Recover readable UTF-16 text stories from the supplied AI file.

This supports AI files with a Zstandard-compressed Illustrator private stream
and an ASCII85-encoded AI11 text document. Illustrator's private format is
undocumented; this extracts strings, not a complete editable document model.
"""
import base64
import io
import re

import fitz
import zstandard


def extract_stories(path):
    with fitz.open(path) as doc:
        page_object = doc.xref_object(doc[0].xref)
        piece = re.search(r'/Illustrator\s+(\d+)\s+0\s+R', page_object)
        if not piece:
            raise ValueError('Illustrator private data not found')
        private = re.search(r'/Private\s+(\d+)\s+0\s+R', doc.xref_object(int(piece.group(1))))
        if not private:
            raise ValueError('Illustrator private data dictionary not found')
        dictionary = doc.xref_object(int(private.group(1)))
        chunks = sorted((int(a), int(b)) for a, b in re.findall(r'/AIPrivateData(\d+)\s+(\d+)\s+0\s+R', dictionary))
        if not chunks:
            raise ValueError('Illustrator private data chunks not found')
        encoded = b''.join(doc.xref_stream(ref) for _, ref in chunks)
    offset = encoded.find(b'\x28\xb5\x2f\xfd')
    if offset < 0:
        raise ValueError('Zstandard Illustrator stream not found')
    with zstandard.ZstdDecompressor().stream_reader(io.BytesIO(encoded[offset:]), read_across_frames=False) as reader:
        data = reader.read(160 * 1024 * 1024 + 1)
    if len(data) > 160 * 1024 * 1024:
        raise ValueError('Illustrator private data exceeds safety limit')
    start = data.find(b'%AI11_BeginTextDocument')
    end = data.find(b'%AI11_EndTextDocument', start)
    if start < 0 or end < 0:
        raise ValueError('Illustrator text document not found')
    begin = data.find(b'/ASCII85Decode ,', start, end)
    terminal = data.find(b'~>', begin, end)
    if begin < 0 or terminal < 0:
        raise ValueError('Encoded Illustrator text document not found')
    begin += len(b'/ASCII85Decode ,')
    lines = data[begin:terminal].splitlines()
    encoded_text = b''.join(line[1:] if line.startswith(b'%') else line.strip() for line in lines if line.strip())
    data = base64.a85decode(encoded_text, adobe=False)

    def decode_string(start):
        i, level = start + 1, 1
        out = bytearray()
        while i < len(data):
            char = data[i]; i += 1
            if char == 92:
                if i >= len(data): break
                char = data[i]; i += 1
                if char in b'nrtbf': out.append({110:10, 114:13, 116:9, 98:8, 102:12}[char])
                elif 48 <= char <= 55:
                    octal = bytes([char])
                    while len(octal) < 3 and i < len(data) and 48 <= data[i] <= 55:
                        octal += bytes([data[i]]); i += 1
                    out.append(int(octal, 8) & 255)
                elif char == 13:
                    if i < len(data) and data[i] == 10: i += 1
                elif char != 10: out.append(char)
            elif char == 40: level += 1; out.append(char)
            elif char == 41:
                level -= 1
                if level == 0: break
                out.append(char)
            else: out.append(char)
        try: return bytes(out).decode('utf-16')
        except UnicodeDecodeError: return ''

    stories = []
    for match in re.finditer(rb'\(\xfe\xff', data):
        text = decode_string(match.start())
        if len(text) > 4 and sum('\u0600' <= char <= '\u06ff' for char in text) > 3:
            stories.append(text)
    return stories

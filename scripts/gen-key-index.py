#!/usr/bin/env python3
"""Build the offline product-key index shipped with OfficeInstaller.

Input: one or more `pkeyconfig*.xrm-ms` files (they contain a base64
`pkeyConfigData` blob with the group ids, key ranges and SKU descriptions).

Output: a tab separated file:

    # group <tab> start <tab> end <tab> edition <tab> keytype <tab> description <tab> partnumber <tab> eula

Lookup rule: decode the key, take its 20-bit group id and 30-bit serial,
then pick the range whose [start, end] contains the serial.  The group id
is all that is needed to know the product; the range only refines the
part number (OEM blobs, MSDN batches, ...).

Usage:
    python3 scripts/gen-key-index.py out.tsv pkeyconfig-a.xrm-ms [...]
"""
import base64
import os
import re
import sys

MAX_SERIAL = (1 << 30) - 1


def read_inner(path):
    raw = open(path, 'rb').read().decode('utf-8-sig', errors='replace')
    match = re.search(r'name="pkeyConfigData">(.*?)<', raw, re.S)
    if not match:
        raise SystemExit('pkeyConfigData not found in ' + path)
    return base64.b64decode(re.sub(r'\s', '', match.group(1))).decode('utf-8-sig', errors='replace')


def blocks(doc, name):
    return re.findall(r'<(?:[\w]+:)?' + name + r'>(.*?)</(?:[\w]+:)?' + name + r'>', doc, re.S)


def text(block, name):
    match = re.search(r'<(?:[\w]+:)?' + name + r'>([^<]*)', block)
    return match.group(1).strip() if match else ''


def parse(path):
    doc = read_inner(path)
    ranges = {}
    for block in blocks(doc, 'KeyRange'):
        key = text(block, 'RefActConfigId').lower()
        ranges.setdefault(key, []).append((
            text(block, 'PartNumber'),
            text(block, 'EulaType'),
            text(block, 'IsValid').lower() != 'false',
            int(text(block, 'Start') or 0),
            int(text(block, 'End') or MAX_SERIAL),
        ))

    rows = []
    for block in blocks(doc, 'Configuration'):
        guid = text(block, 'ActConfigId').lower()
        edition = text(block, 'EditionId')
        key_type = text(block, 'ProductKeyType')
        description = text(block, 'ProductDescription')
        group = int(text(block, 'RefGroupId') or 0)
        entries = ranges.get(guid) or [('', '', True, 0, MAX_SERIAL)]
        for part, eula, valid, start, end in entries:
            if not valid or group == 0:
                continue
            rows.append((group, start, end, edition, key_type, description, part, eula))
    return rows


def main(argv):
    if len(argv) < 3:
        raise SystemExit('usage: gen-key-index.py out.tsv pkeyconfig...')
    out_path, sources = argv[1], argv[2:]

    seen = {}
    for path in sources:
        rows = parse(path)
        print('%-70s %4d ranges' % (os.path.basename(os.path.dirname(path)) + '/' + os.path.basename(path), len(rows)),
              file=sys.stderr)
        for row in rows:
            # First file wins: pass the newest pkeyconfig first.
            key = (row[0], row[1], row[2])
            seen.setdefault(key, row)

    rows = sorted(seen.values(), key=lambda r: (r[0], r[1]))
    with open(out_path, 'w', encoding='utf-8', newline='\n') as stream:
        stream.write('# group\tstart\tend\tedition\tkeytype\tdescription\tpartnumber\teula\n')
        for row in rows:
            stream.write('\t'.join(str(value) for value in row) + '\n')
    print('wrote %s: %d entries, %d groups' % (
        out_path, len(rows), len(set(r[0] for r in rows))), file=sys.stderr)


if __name__ == '__main__':
    main(sys.argv)

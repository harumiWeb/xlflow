"""Package exact Darwin evidence, including empty logs, for release transport."""
import argparse
import gzip
import hashlib
import io
from pathlib import Path
import tarfile

ARCHES = ('arm64', 'x86_64')
BUNDLE = 'darwin-evidence.tar.gz'
CORE = ['xlflow_windows_x86_64.zip', 'xlflow_linux_x86_64.tar.gz',
        'checksums.txt', 'checksums-linux.txt', 'checksums-darwin.txt',
        'xlflow_windows_x86_64.zip.sbom.json', 'xlflow_linux_x86_64.tar.gz.sbom.json']
for _arch in ARCHES:
    CORE += [f'xlflow_darwin_{_arch}.tar.gz', f'checksums-darwin-{_arch}.txt']
EVIDENCE = [f'{prefix}-darwin-{arch}.{suffix}' for arch in ARCHES for prefix, suffix in
            [('evidence', 'json'), ('acceptance', 'json'), ('workflows', 'json'),
             ('workflows', 'log'), ('tests', 'jsonl'), ('vet', 'log'),
             ('installer', 'log'), ('dependencies', 'txt')]]


def digest(data):
    return hashlib.sha256(data).hexdigest()


def prepare(directory):
    contents = {}
    for name in CORE + EVIDENCE:
        path = directory / name
        if not path.is_file() or path.is_symlink():
            raise ValueError(f'missing or linked accepted asset: {name}')
        data = path.read_bytes()
        if not data and (name not in EVIDENCE or not name.endswith('.log')):
            raise ValueError(f'empty required asset: {name}')
        contents[name] = data
    # The original evidence bytes and acceptance hashes remain untouched.
    # An archive transports zero-byte files that GitHub asset upload rejects.
    buffer = io.BytesIO()
    with gzip.GzipFile(fileobj=buffer, mode='wb', filename='', mtime=0) as compressed:
        with tarfile.open(fileobj=compressed, mode='w', format=tarfile.USTAR_FORMAT) as archive:
            for name in sorted(EVIDENCE):
                member = tarfile.TarInfo(name)
                member.size = len(contents[name])
                member.mode = 0o644
                archive.addfile(member, io.BytesIO(contents[name]))
    bundle = buffer.getvalue()
    (directory / BUNDLE).write_bytes(bundle)
    assets = {name: {'size': len(data), 'sha256': digest(data)}
              for name, data in contents.items() if data}
    assets[BUNDLE] = {'size': len(bundle), 'sha256': digest(bundle)}
    return dict(sorted(assets.items()))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('directory', type=Path)
    args = parser.parse_args()
    for name in prepare(args.directory):
        print(name)


if __name__ == '__main__':
    main()

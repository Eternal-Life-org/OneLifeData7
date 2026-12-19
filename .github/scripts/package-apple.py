"""Repackage the verified pre-export archive on Linux, preserving Unix file modes."""

from copy import copy
import hashlib
import os
from pathlib import Path, PurePosixPath
import plistlib
import re
import shutil
from zipfile import ZipFile


def copy_entry(source, entry, target, name):
    renamed = copy(entry)
    renamed.filename = name
    # ditto extras can contain the old path. Unix permissions live in external_attr.
    renamed.extra = b''
    with source.open(entry) as reader, target.open(renamed, 'w') as writer:
        shutil.copyfileobj(reader, writer)


def package(source, output, platform, code, build):
    ios = platform == 'iOS'
    stem = f'Eternal-Life-{platform}-{code}'
    root = stem + '.xcarchive/'
    props = plistlib.loads(source.read(root + 'Info.plist'))['ApplicationProperties']
    app = PurePosixPath(props['ApplicationPath'])
    if app.parent != PurePosixPath('Applications') or app.suffix != '.app':
        raise ValueError('Unexpected application path')
    prefix = root + 'Products/' + str(app) + '/'
    bundle = prefix if ios else prefix + 'Contents/'
    resources = bundle if ios else bundle + 'Resources/'
    info = plistlib.loads(source.read(bundle + 'Info.plist'))
    if (info['CFBundleIdentifier'] != 'com.lhrs.app' or info['CFBundleVersion'] != build
            or source.read(resources + 'dataVersionNumber.txt').strip() != code.encode()):
        raise ValueError('Archive does not match the requested client, build or data version')

    launcher = info['CFBundleExecutable']
    if PurePosixPath(launcher).name != launcher or not launcher:
        raise ValueError('Invalid executable name')
    executables = bundle if ios else bundle + 'MacOS/'
    binaries = {'Launcher': launcher, 'Game': 'Game', 'Editor': 'Editor', 'Townplanner': 'Townplanner'}
    for name in [launcher] if ios else binaries.values():
        if not (source.getinfo(executables + name).external_attr >> 16) & 0o111:
            raise ValueError(f'Missing executable permission for {name}')

    if ios:
        if props.get('SigningIdentity') or bundle + '_CodeSignature/CodeResources' in source.namelist():
            raise ValueError('Expected unsigned iOS application')
        dest = 'Payload/' + app.name + '/'
        package_name = stem + '-unsigned.ipa'
    else:
        source.getinfo(bundle + '_CodeSignature/CodeResources')
        dest = app.name + '/'
        package_name = stem + '-DIY.zip'

    with ZipFile(output / package_name, 'w') as target:
        for entry in source.infolist():
            if not entry.filename.startswith(prefix):
                continue
            relative = entry.filename[len(prefix):]
            path = PurePosixPath(relative)
            if (path.is_absolute() or '..' in path.parts or '\\' in relative
                    or path.name.lower() == 'onelifeserver.exe'
                    or path.suffix.lower() in {'.mobileprovision', '.provisionprofile', '.p8', '.p12'}):
                raise ValueError('Unexpected application content')
            copy_entry(source, entry, target, dest + relative)
    if not ios:
        for label, name in binaries.items():
            with ZipFile(output / f'{stem}-{label}.zip', 'w') as target:
                copy_entry(source, source.getinfo(executables + name), target, name)


def main():
    platform, code = os.environ['CLIENT_PLATFORM'], os.environ['CODE']
    if platform not in ('iOS', 'macOS') or not re.fullmatch('[0-9]+', code):
        raise ValueError('Invalid Apple platform or data version')
    archive, = Path('archive').iterdir()
    output = Path('packages')
    output.mkdir()
    # ditto can store UTF-8 names without setting the ZIP UTF-8 flag.
    with ZipFile(archive, metadata_encoding='utf-8') as source:
        package(source, output, platform, code, os.environ['BUILD'])
    checksums = []
    for file in sorted(output.iterdir()):
        with ZipFile(file) as result:
            if result.testzip() is not None:
                raise ValueError(f'Invalid archive: {file}')
        with file.open('rb') as stream:
            checksums.append(f'{hashlib.file_digest(stream, "sha256").hexdigest()}  {file.name}\n')
    (output / f'SHA256SUMS-{platform}.txt').write_text(''.join(checksums))


if __name__ == '__main__':
    main()

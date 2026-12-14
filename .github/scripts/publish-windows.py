"""Publish client artifacts; keep this path for older Windows workflows using master."""

import hashlib
import json
import os
from pathlib import Path
import re
import subprocess
from datetime import datetime, timezone
from urllib.error import HTTPError
from urllib.request import Request, urlopen


REPO = os.environ['GITHUB_REPOSITORY']
API = f'https://api.github.com/repos/{REPO}'
UPLOAD = f'https://uploads.github.com/repos/{REPO}'


def request(method, path, *, file=None, **fields):
    headers = {'Authorization': 'Bearer ' + os.environ['GH_TOKEN'],
               'Accept': 'application/vnd.github+json'}
    if file is not None:
        headers['Content-Type'] = 'application/octet-stream'
        headers['Content-Length'] = str(os.fstat(file.fileno()).st_size)
        req = Request(UPLOAD + path, file, headers, method=method)
    else:
        data = json.dumps(fields).encode() if fields else None
        headers['Content-Type'] = 'application/json'
        req = Request(API + path, data, headers, method=method)
    try:
        with urlopen(req, timeout=180) as response:
            return json.loads(response.read() or b'null')
    except HTTPError as error:
        try:
            message = json.load(error).get('message', error.reason)
        except ValueError:
            message = error.reason
        print(f'::error::GitHub {method} {path}: HTTP {error.code} {message}')
        raise


def find_release(tag):
    # List also includes drafts left by an interrupted initial publish.
    page = 1
    while True:
        releases = request('GET', f'/releases?per_page=100&page={page}')
        for release in releases:
            if release['tag_name'] == tag:
                return release
        if len(releases) < 100:
            return None
        page += 1


def validate_tag(tag, sha):
    ref = 'refs/tags/' + tag
    lines = subprocess.check_output(['git', 'ls-remote', '--exit-code',
                                     f'https://github.com/{REPO}.git', ref, ref + '^{}'], text=True)
    refs = {name: commit for commit, name in (line.split() for line in lines.splitlines())}
    if refs.get(ref + '^{}', refs.get(ref)) != sha:
        raise RuntimeError(f'{tag} no longer points at the checked-out commit')


def checksum(path):
    with path.open('rb') as stream:
        return hashlib.file_digest(stream, 'sha256').hexdigest()


def remove(asset_id):
    try:
        request('DELETE', f'/releases/assets/{asset_id}')
    except OSError as error:
        print(f'::warning::Could not clean up temporary asset {asset_id}: {error}')


def replace_assets(release, files, body, suffix):
    path = f"/releases/{release['id']}"
    old = {a['name']: a['id'] for a in release['assets'] if a['name'] in files}
    staged = {}
    backups = {}
    try:
        for name, file in files.items():
            temp = f'{name}.new-{suffix}'
            with file.open('rb') as stream:
                asset = request('POST', f'{path}/assets?name={temp}', file=stream)
            staged[name] = asset['id']
            if (asset['state'] != 'uploaded' or asset['size'] != file.stat().st_size
                    or asset['digest'] != 'sha256:' + checksum(file)):
                raise RuntimeError(f'Upload verification failed: {name}')

        # GitHub has no atomic asset swap. Keep each previous asset until all renames succeed.
        for name, asset_id in staged.items():
            if name in old:
                request('PATCH', f'/releases/assets/{old[name]}', name=f'{name}.old-{suffix}')
                backups[name] = old[name]
            request('PATCH', f'/releases/assets/{asset_id}', name=name)
        options = {'draft': False, 'make_latest': 'false'} if release['draft'] else {}
        request('PATCH', path, body=body, **options)
    except Exception:
        for asset_id in staged.values():
            remove(asset_id)
        for name, asset_id in backups.items():
            try:
                request('PATCH', f'/releases/assets/{asset_id}', name=name)
            except OSError as error:
                print(f'::error::Restore {name} from asset {asset_id}: {error}')
        raise
    for asset_id in backups.values():
        remove(asset_id)


def main():
    env = os.environ
    code, tag = env['CODE'], env['DATA7_TAG']
    data, native = env['DATA_SHA'], env['NATIVE_SHA']
    platform = env.get('CLIENT_PLATFORM', 'windows')
    run, attempt = int(env['GITHUB_RUN_NUMBER']), int(env['GITHUB_RUN_ATTEMPT'])
    if not re.fullmatch(r'[0-9]+', code) or not re.fullmatch(rf'v{code}(?:\.[0-9]+)*', tag):
        raise ValueError('Invalid data version')
    sources = {'物品库': data, '客户端': native}
    if platform == 'windows':
        title, label = 'Windows x64', 'Windows'
        names = [f'Eternal-Life-Windows-{code}.rar', f'EternalLife-Win-{code}.7z']
    elif platform == 'android':
        title, label = 'Android · arm64-v8a / x86_64', 'Android'
        names = [f'Eternal-Life-Android-{code}.apk']
        sources['Android 工程'] = env['APP_SHA']
    else:
        raise ValueError('Unsupported platform')
    if not all(re.fullmatch('[0-9a-f]{40}', sha) for sha in sources.values()):
        raise ValueError('Missing source commit')
    validate_tag(tag, data)
    packages = Path('packages')
    files = {name: packages / name for name in names}
    sums = packages / f'SHA256SUMS-{label}.txt'
    if sums.read_text() != ''.join(f'{checksum(file)}  {name}\n' for name, file in files.items()):
        raise ValueError('Package checksums do not match the build')
    files[sums.name] = sums

    release_tag = f'client-{code}'
    release = find_release(release_tag)
    if not release:
        # client-* is a download channel shared by builds of the same data version.
        # Let GitHub tag the default branch: GITHUB_TOKEN cannot always tag older
        # commits with different workflows. The exact data tag and SHA are in the notes.
        release = request('POST', '/releases', tag_name=release_tag,
                          name=f'轮回人生客户端 {code}', draft=True)
    if release.get('immutable'):
        raise RuntimeError(f'{release_tag} is immutable; GitHub does not allow replacing its files')

    # Older builds can finish later. Serialize publishing in Actions and compare inside the lock.
    body = release.get('body') or ''
    previous = re.search(rf'<!-- {platform}:(\d+)\.(\d+) -->.*?<!-- /{platform} -->', body, re.S)
    if previous and tuple(map(int, previous.groups())) >= (run, attempt):
        print(f'::notice::{release_tag} already has this or a newer {label} build; skipped')
        return
    timestamp = datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')
    url = f"https://github.com/{REPO}/actions/runs/{env['GITHUB_RUN_ID']}"
    notes = f'<!-- {platform}:{run}.{attempt} -->\n### {title}\n'
    for source, sha in sources.items():
        version = f'`{tag}` · ' if source == '物品库' else ''
        notes += f'- {source}：{version}`{sha}`\n'
    notes += f'- [构建 #{run}.{attempt}]({url}) · {timestamp}\n<!-- /{platform} -->'
    if previous:
        body = body[:previous.start()] + notes + body[previous.end():]
    else:
        body = (body + '\n\n' + notes).lstrip()
    replace_assets(release, files, body, f'{run}-{attempt}')
    with open(env['GITHUB_STEP_SUMMARY'], 'a') as summary:
        print(f'[{release_tag}](https://github.com/{REPO}/releases/tag/{release_tag})\n\n{notes}', file=summary)


if __name__ == '__main__':
    main()

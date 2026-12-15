"""Resume an archive-only Actions run on a signed-in Mac. No local API key required."""
import hashlib
import json
from pathlib import Path
import re
import subprocess
import sys
import tempfile

REPO = 'Eternal-Life-org/OneLifeData7'
WORKFLOW = 'build-apple.yml'
EXPORT = Path(__file__).resolve().with_name('testflight-export.sh')


def api(path):
    return json.loads(subprocess.check_output(['gh', 'api', f'repos/{REPO}/actions/{path}']))


def sign(artifact, platform, receipt_file):
    with tempfile.TemporaryDirectory() as temp:
        folder = Path(temp)
        package = folder / 'archive.zip'
        with package.open('wb') as stream:
            subprocess.run(['gh', 'api', f"repos/{REPO}/actions/artifacts/{artifact['id']}/zip"],
                           stdout=stream, check=True)
        if 'sha256:' + hashlib.sha256(package.read_bytes()).hexdigest() != artifact['digest']:
            sys.exit('GitHub artifact checksum mismatch')
        subprocess.run(['ditto', '-x', '-k', package, folder], check=True)
        archive = folder / artifact['name'][:-4]
        build = subprocess.check_output(['plutil', '-extract', 'ApplicationProperties.CFBundleVersion',
                                         'raw', archive / 'Info.plist'], text=True).strip()
        if not build.isdecimal():
            sys.exit('Not an archive from the TestFlight workflow')
        receipt_file.write_text('pending')
        command = ['bash', EXPORT, archive, build, 'upload']
        with subprocess.Popen(command, text=True, stdout=subprocess.PIPE, stderr=subprocess.STDOUT) as proc:
            for line in proc.stdout:
                print(line, end='', flush=True)
                if re.fullmatch(f'Review input: review:{platform}:[0-9a-f]{{64}}', line.strip()):
                    receipt_file.write_text(line.split()[-1])
            if proc.wait():
                sys.exit(f'Check the upload in App Store Connect before retrying. Local marker: {receipt_file}')


def main(run):
    info = api(f'runs/{run}')
    trusted = (info['event'] == 'push' and re.fullmatch(r'v\d+(?:\.\d+)*', info['head_branch']) or
               info['event'] == 'workflow_dispatch' and info['head_branch'] == 'master')
    if not trusted or info['path'] != f'.github/workflows/{WORKFLOW}' or info['status'] != 'completed':
        sys.exit('Expected a completed Apple workflow from master or a release tag')
    jobs = api(f'runs/{run}/jobs')['jobs']
    files = api(f'runs/{run}/artifacts')['artifacts']
    state = Path.home() / 'Library' / 'Application Support' / 'Eternal-Life' / 'TestFlight' / run
    for platform in ('iOS', 'macOS'):
        if not any(job['name'] == f'archive ({platform})' and any(
                step['name'] == 'Local signing required' and step['conclusion'] == 'success'
                for step in job['steps']) for job in jobs):
            print(f'{platform}: no local signing requested.')
            continue
        candidates = [a for a in files if not a['expired'] and re.fullmatch(
            rf'Eternal-Life-{platform}-\d+\.xcarchive\.zip', a['name'])]
        if len(candidates) != 1:
            sys.exit(f'{platform}: missing or ambiguous artifact')
        state.mkdir(parents=True, exist_ok=True)
        receipt = state / f'{platform}.txt'
        if not receipt.exists():
            sign(candidates[0], platform, receipt)
        value = receipt.read_text().strip()
        if not re.fullmatch(f'review:{platform}:[0-9a-f]{{64}}', value):
            sys.exit(f'Verify previous delivery before retrying. Local marker: {receipt}')
        subprocess.run(['gh', 'workflow', 'run', WORKFLOW, '-R', REPO, '--ref', 'master',
                        '-f', f'tag={value}'], check=True)


if __name__ == '__main__':
    if len(sys.argv) != 2 or not sys.argv[1].isdecimal():
        sys.exit('Usage: python3 .github/scripts/testflight-local.py RUN_ID')
    main(sys.argv[1])

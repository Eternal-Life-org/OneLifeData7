"""Upload the verified Windows updater to the versioned Apollo object key."""

import base64
import hashlib
import os
from pathlib import Path
import re

import alibabacloud_oss_v2 as oss


def main():
    code = os.environ['CODE']
    if not re.fullmatch(r'[1-9][0-9]*', code):
        raise SystemExit('::error::Invalid data version')
    for name in ('OSS_ACCESS_KEY_ID', 'OSS_ACCESS_KEY_SECRET', 'OSS_BUCKET', 'OSS_ENDPOINT'):
        if not os.environ.get(name, '').strip():
            raise SystemExit(f'::error::Missing {name}')

    endpoint = os.environ['OSS_ENDPOINT'].strip().lower()
    match = re.fullmatch(r'(?:https?://)?(oss-([a-z0-9-]+)\.aliyuncs\.com)/?', endpoint)
    if not match:
        raise SystemExit('::error::Expected a regional OSS_ENDPOINT, e.g. oss-cn-shanghai.aliyuncs.com')
    config = oss.Config(region=match[2], endpoint='https://' + match[1],
                        credentials_provider=oss.credentials.EnvironmentVariableCredentialsProvider(),
                        retry_max_attempts=3, connect_timeout=10, readwrite_timeout=180)
    package = Path(f'EternalLife-Win-{code}.7z')
    key = f'win/{code}/{package.name}'
    size = package.stat().st_size
    # One PutObject replaces the previous version only after OSS verifies Content-MD5.
    # The SDK also checks the server's CRC64. No list, read or delete grant is needed.
    with package.open('rb') as stream:
        md5 = base64.b64encode(hashlib.file_digest(stream, 'md5').digest()).decode('ascii')
        stream.seek(0)
        try:
            result = oss.Client(config).put_object(oss.PutObjectRequest(
                bucket=os.environ['OSS_BUCKET'].strip(), key=key, body=stream,
                content_length=size, content_md5=md5, content_type='application/x-7z-compressed'))
        except Exception as error:
            # The repository's Actions logs are public. Never dump request details.
            if isinstance(error, oss.exceptions.OperationError):
                error = error.unwrap()
            if isinstance(error, oss.exceptions.ServiceError):
                raise SystemExit(f'::error::OSS HTTP {error.status_code} {error.code} '
                                 f'(request {error.request_id})') from None
            raise SystemExit(f'::error::OSS upload failed: {type(error).__name__}') from None
    if not result.hash_crc64 or (result.content_md5 and result.content_md5 != md5):
        raise SystemExit('::error::Unable to verify OSS upload checksum')

    report = (f'Windows {code} · OSS `{key}` · {size} bytes\n\n'
              f'SHA-256: `{os.environ["SHA256"]}` · CRC64: `{result.hash_crc64}`')
    print(report)
    with open(os.environ['GITHUB_STEP_SUMMARY'], 'a') as summary:
        print(report, file=summary)


if __name__ == '__main__':
    main()

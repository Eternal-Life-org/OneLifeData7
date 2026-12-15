// Keep Apple credentials and API responses out of public Actions logs.
import { createPrivateKey, sign } from 'node:crypto';
import { appendFileSync } from 'node:fs';

const APP = '6823895666';
const BUNDLE = 'com.lhrs.app';
const VERSION = '0.1';
const GROUP = '外部空气群组';
const platforms = { iOS: 'IOS', macOS: 'MAC_OS' };
const { ASC_PRIVATE_KEY, ASC_KEY_ID, ASC_ISSUER_ID, APPLE_TEAM_ID } = process.env;
const encode = value => Buffer.from(JSON.stringify(value)).toString('base64url');

function check(ok, message) {
  if (!ok) throw new Error(message);
}

function token() {
  const now = Math.floor(Date.now() / 1000);
  const header = encode({ alg: 'ES256', kid: ASC_KEY_ID, typ: 'JWT' });
  const payload = encode({ iss: ASC_ISSUER_ID, iat: now, exp: now + 600, aud: 'appstoreconnect-v1' });
  const content = `${header}.${payload}`;
  const signature = sign('sha256', Buffer.from(content), {
    key: createPrivateKey(ASC_PRIVATE_KEY.trim()), dsaEncoding: 'ieee-p1363',
  });
  return `${content}.${signature.toString('base64url')}`;
}

async function get(path, params = {}) {
  const url = new URL(`https://api.appstoreconnect.apple.com/v1/${path}`);
  url.search = new URLSearchParams(params);
  const response = await fetch(url, {
    headers: { Authorization: `Bearer ${token()}` }, redirect: 'error', signal: AbortSignal.timeout(30000),
  });
  const result = await response.json().catch(() => null);
  const code = result?.errors?.[0]?.code ?? '';
  check(response.ok && result?.data, `${path.split('/')[0]}: HTTP ${response.status} ${code}`);
  return result;
}

async function checkGroup() {
  const groups = await get('betaGroups', {
    'filter[app]': APP, 'fields[betaGroups]': 'name,isInternalGroup,publicLinkEnabled,publicLinkId,publicLink', limit: 200,
  });
  check(!groups.links?.next, 'Incomplete beta group list');
  const matches = groups.data.filter(g => g.attributes.name === GROUP);
  check(matches.length === 1, 'Expected exactly one staging group');
  const group = matches[0];
  check(group.attributes.isInternalGroup === false, 'Staging group is not external');
  const { publicLinkEnabled, publicLinkId, publicLink } = group.attributes;
  // Apple may return null when this group has never had an invitation link.
  const neverCreated = publicLinkEnabled == null && !publicLink && !publicLinkId;
  if (neverCreated) {
    const enabled = await get('betaGroups', {
      'filter[app]': APP, 'filter[id]': group.id, 'filter[publicLinkEnabled]': 'true', limit: 1,
    });
    check(enabled.data.length === 0, 'Public invitations enabled for staging group');
  }
  check(publicLinkEnabled === false || neverCreated, 'Staging group has a public invitation link');
  const testers = await get(`betaGroups/${group.id}/relationships/betaTesters`, { limit: 1 });
  check(testers.data.length === 0 && !testers.links?.next, 'Staging group is not empty');
  console.log('Verified external review group: empty, public link disabled.');
  return group.id;
}

async function builds(platform, extra = {}) {
  return get('builds', {
    'filter[app]': APP, 'filter[preReleaseVersion.version]': VERSION,
    'filter[preReleaseVersion.platform]': platforms[platform], sort: '-uploadedDate', ...extra,
  });
}

async function preflight() {
  const app = await get(`apps/${APP}`, { 'fields[apps]': 'bundleId' });
  check(app.data.attributes.bundleId === BUNDLE, 'Unexpected bundle identifier');
  console.log('Verified App Store Connect app and bundle ID.');
  for (const platform of Object.keys(platforms)) {
    const result = await builds(platform, { limit: 1 });
    check(result.data.length === 1, `${platform}: no existing ${VERSION} builds`);
    const { version, processingState } = result.data[0].attributes;
    check(/^\d+(\.\d+){0,2}$/.test(version), 'Invalid Apple build number');
    console.log(`${platform} ${VERSION} latest build: ${version} (${processingState})`);
    if (process.env.GITHUB_OUTPUT) appendFileSync(process.env.GITHUB_OUTPUT, `${platform}=${version}\n`);
  }
  await checkGroup();
}

try {
  check(ASC_KEY_ID && ASC_ISSUER_ID && ASC_PRIVATE_KEY && APPLE_TEAM_ID, 'Incomplete testflight environment');
  await preflight();
} catch (error) {
  console.error(error.message);
  process.exitCode = 1;
}

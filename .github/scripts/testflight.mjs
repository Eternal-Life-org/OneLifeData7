// Keep Apple credentials and API responses out of public Actions logs.
import { createHash, createPrivateKey, sign } from 'node:crypto';
import { appendFileSync } from 'node:fs';
import { setTimeout as delay } from 'node:timers/promises';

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

function report(message) {
  console.log(message);
  if (process.env.GITHUB_STEP_SUMMARY) appendFileSync(process.env.GITHUB_STEP_SUMMARY, `- ${message}\n`);
}

async function api(path, params = {}, method = 'GET', data) {
  const url = new URL(`https://api.appstoreconnect.apple.com/v1/${path}`);
  url.search = new URLSearchParams(params);
  for (let attempt = 0; ; attempt++) {
    const response = await fetch(url, {
      method, headers: { Authorization: `Bearer ${token()}`, 'Content-Type': 'application/json' },
      body: data && JSON.stringify({ data }), redirect: 'error', signal: AbortSignal.timeout(30000),
    });
    if (response.status === 204) return;
    const result = await response.json().catch(() => null);
    if (method === 'GET' && attempt < 2 && (response.status === 429 || response.status >= 500)) {
      await delay(5000 * (attempt + 1));
      continue;
    }
    const code = result?.errors?.[0]?.code ?? '';
    check(response.ok && result?.data, `${path.split('/')[0]}: HTTP ${response.status} ${code}`);
    return result;
  }
}

async function stagingGroup() {
  const groups = await api('betaGroups', {
    'filter[app]': APP, 'filter[name]': GROUP, 'fields[betaGroups]': 'name,isInternalGroup,publicLinkEnabled', limit: 2,
  });
  const [group] = groups.data;
  check(groups.data.length === 1 && !groups.links?.next && group.attributes.name === GROUP &&
    group.attributes.isInternalGroup === false, 'Expected exactly one external staging group');
  const testers = await api(`betaGroups/${group.id}/relationships/betaTesters`, { limit: 1 });
  check(testers.data.length === 0 && !testers.links?.next, 'Staging group is not empty');
  if (group.attributes.publicLinkEnabled !== false) {
    report('Staging group has a public invitation. Review only, no group assignment.');
    return null;
  }
  report('Verified empty external group with invitations disabled.');
  return group.id;
}

function uploads(platform, extra = {}) {
  return api(`apps/${APP}/buildUploads`, {
    'filter[cfBundleShortVersionString]': VERSION, 'filter[platform]': platforms[platform],
    sort: '-uploadedDate', limit: 10, ...extra,
  });
}

async function preflight() {
  for (const platform of Object.keys(platforms)) {
    const result = await api('builds', {
      'filter[app]': APP, 'filter[preReleaseVersion.version]': VERSION,
      'filter[preReleaseVersion.platform]': platforms[platform], sort: '-uploadedDate', limit: 1,
    });
    check(result.data.length === 1, `${platform}: no existing ${VERSION} builds`);
    const { version, processingState } = result.data[0].attributes;
    report(`${platform} ${VERSION} latest build: ${version} (${processingState})`);
    const recent = await uploads(platform);
    const delivered = recent.data.filter(row => ['COMPLETE', 'PROCESSING'].includes(row.attributes.state.state));
    // Xcode creates AWAITING_UPLOAD reservations even during an export without upload.
    for (const row of recent.data.slice(0, 5)) {
      const { cfBundleVersion, state } = row.attributes;
      console.log(`${platform} upload ${cfBundleVersion}: ${state.state} ${(state.errors ?? []).map(e => e.code).join(',')}`);
    }
    const numbers = [version, ...delivered.map(row => row.attributes.cfBundleVersion)];
    check(numbers.every(n => /^\d+(\.\d+){0,2}$/.test(n)), 'Invalid Apple build number');
    const next = Math.max(...numbers.map(n => parseInt(n, 10))) + 1;
    report(`${platform} next build: ${next}`);
    if (process.env.GITHUB_OUTPUT) appendFileSync(process.env.GITHUB_OUTPUT, `${platform}=${next}\n`);
  }
  await stagingGroup();
}

try {
  check(ASC_KEY_ID && ASC_ISSUER_ID && ASC_PRIVATE_KEY && APPLE_TEAM_ID, 'Incomplete testflight environment');
  const app = await api(`apps/${APP}`, { 'fields[apps]': 'bundleId,primaryLocale' });
  check(app.data.attributes.bundleId === BUNDLE, 'Unexpected bundle identifier');
  await preflight();
} catch (error) {
  console.error(error.message);
  process.exitCode = 1;
}

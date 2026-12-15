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
    check(response.ok && result?.data, `${path.split('/')[0]}: HTTP ${response.status} ${code} ${result?.errors?.[0]?.source?.parameter ?? ''}`);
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
    const recent = await uploads(platform, { include: 'build' });
    const delivered = recent.data.filter(row => ['COMPLETE', 'PROCESSING'].includes(row.attributes.state.state));
    // Xcode creates AWAITING_UPLOAD reservations even during an export without upload.
    for (const row of recent.data.slice(0, 3)) {
      const { cfBundleVersion, state } = row.attributes;
      if (state.state !== 'AWAITING_UPLOAD') {
        const ref = createHash('sha256').update(row.id.toLowerCase()).digest('hex').slice(0, 10);
        console.log(`${platform} upload ${cfBundleVersion}: ${state.state} (${ref}) ${(state.errors ?? []).map(e => e.code).join(',')}`);
      }
    }
    if (processingState === 'VALID') {
      const { data: detail } = await api(`builds/${result.data[0].id}/buildBetaDetail`);
      report(`${platform} ${version}: ${detail.attributes.externalBuildState}, auto-notify=${detail.attributes.autoNotifyEnabled}`);
    }
    const numbers = [version, ...delivered.map(row => row.attributes.cfBundleVersion)];
    check(numbers.every(n => /^\d+(\.\d+){0,2}$/.test(n)), 'Invalid Apple build number');
    const next = Math.max(...numbers.map(n => parseInt(n, 10))) + 1;
    report(`${platform} next build: ${next}`);
    if (process.env.GITHUB_OUTPUT) appendFileSync(process.env.GITHUB_OUTPUT, `${platform}=${next}\n`);
  }
  try {
    await stagingGroup();
  } catch (error) {
    report(`Staging unavailable: ${error.message}. Review will stop before distribution.`);
  }
}

// Xcode may increment the requested version during delivery. Match the actual
// delivery, never the most recent build (which may be another developer's).
async function waitForBuild(platform, receipt) {
  let last;
  for (let poll = 0; poll < 60; poll++) {
    const result = await uploads(platform, { include: 'build' });
    const upload = result.data.find(item =>
      createHash('sha256').update(item.id.toLowerCase()).digest('hex') === receipt);
    const build = result.included?.find(item => item.type === 'builds' &&
      item.id === upload?.relationships.build?.data?.id);
    const state = upload?.attributes.state.state;
    const status = `${state ?? 'waiting for receipt'} / ${build?.attributes.processingState ?? 'waiting for build'}`;
    if (last !== status) report(`${platform} processing: ${status}`);
    last = status;
    check(state !== 'FAILED' && !['FAILED', 'INVALID'].includes(build?.attributes.processingState), 'Apple rejected the upload');
    if (state === 'COMPLETE' && build?.attributes.processingState === 'VALID') {
      const a = upload.attributes;
      check(a.platform === platforms[platform] && a.cfBundleShortVersionString === VERSION &&
        a.cfBundleVersion === build.attributes.version && Date.now() - Date.parse(a.uploadedDate) < 86400000 &&
        build.attributes.expired === false &&
        build.attributes.buildAudienceType !== 'INTERNAL_ONLY', 'Unexpected build metadata');
      report(`${platform} ${VERSION} (${build.attributes.version}) matched Xcode upload receipt.`);
      return build.id;
    }
    await delay(30000);
  }
  throw new Error('Timed out waiting for Apple processing. Retry review only, not the upload.');
}

async function checkAudience(id, group) {
  const result = await api(`builds/${id}`, {
    include: 'betaGroups', 'fields[betaGroups]': 'isInternalGroup', 'limit[betaGroups]': 50,
  });
  const linked = result.data.relationships.betaGroups;
  const groups = (result.included ?? []).filter(item => item.type === 'betaGroups');
  check(linked.data.length < 50 && !linked.links?.next && linked.data.length === groups.length &&
    groups.every(item => item.attributes.isInternalGroup === true || item.id === group),
    'An external group already has this build. Stopping.');
  const testers = await api(`builds/${id}/relationships/individualTesters`, { limit: 1 });
  check(!testers.links?.next && testers.data.length === 0, 'This build already has individual testers');
  return groups.some(item => item.id === group);
}

async function review(platform, receipt, locale) {
  check(Object.hasOwn(platforms, platform) && /^[0-9a-f]{64}$/.test(receipt), 'Invalid upload receipt');
  const id = await waitForBuild(platform, receipt);
  const group = await stagingGroup();
  const assigned = await checkAudience(id, group);
  const { data: detail } = await api(`builds/${id}/buildBetaDetail`);
  const state = detail.attributes.externalBuildState;
  report(`${platform} external state: ${state}`);
  if (['WAITING_FOR_BETA_REVIEW', 'IN_BETA_REVIEW', 'BETA_APPROVED', 'READY_FOR_BETA_TESTING'].includes(state)) return;
  check(state === 'READY_FOR_BETA_SUBMISSION', 'Not ready for beta submission');
  if (detail.attributes.autoNotifyEnabled !== false) {
    const saved = await api(`buildBetaDetails/${detail.id}`, {}, 'PATCH', {
      type: 'buildBetaDetails', id: detail.id, attributes: { autoNotifyEnabled: false },
    });
    check(saved.data.attributes.autoNotifyEnabled === false, 'Could not disable tester notifications');
  }
  const relationships = { build: { data: { type: 'builds', id } } };
  const notes = await api(`builds/${id}/betaBuildLocalizations`);
  if (!notes.data.some(n => n.attributes.whatsNew?.trim())) {
    const whatsNew = locale.startsWith('zh') ? '请测试游戏启动、进入服务器、触控或键鼠操作及界面显示。' :
      'Please test starting the game, joining a server, controls and screen layout.';
    const existing = notes.data.find(n => n.attributes.locale === locale);
    if (existing) await api(`betaBuildLocalizations/${existing.id}`, {}, 'PATCH', {
      type: 'betaBuildLocalizations', id: existing.id, attributes: { whatsNew },
    });
    else await api('betaBuildLocalizations', {}, 'POST', {
      type: 'betaBuildLocalizations', attributes: { locale, whatsNew }, relationships,
    });
  }
  if (group && !assigned) {
    check(await stagingGroup() === group, 'Staging invitations changed');
    await api(`betaGroups/${group}/relationships/builds`, {}, 'POST', [relationships.build.data]);
  }
  await checkAudience(id, group);
  const { data: fresh } = await api(`builds/${id}/buildBetaDetail`);
  check(fresh.attributes.autoNotifyEnabled === false, 'Automatic notifications enabled');
  if (fresh.attributes.externalBuildState === 'READY_FOR_BETA_SUBMISSION') {
    await api('betaAppReviewSubmissions', {}, 'POST', { type: 'betaAppReviewSubmissions', relationships });
  }
  const { data } = await api('betaAppReviewSubmissions', { 'filter[build]': id });
  const status = data[0]?.attributes.betaReviewState;
  report(`${platform} Beta App Review: ${status ?? 'unconfirmed'}; auto-notify off.`);
  check(['WAITING_FOR_REVIEW', 'IN_REVIEW', 'APPROVED'].includes(status), 'Verify review status in App Store Connect');
}

try {
  check(ASC_KEY_ID && ASC_ISSUER_ID && ASC_PRIVATE_KEY && APPLE_TEAM_ID, 'Incomplete testflight environment');
  const app = await api(`apps/${APP}`, { 'fields[apps]': 'bundleId,primaryLocale' });
  check(app.data.attributes.bundleId === BUNDLE, 'Unexpected bundle identifier');
  if (process.env.REVIEW) {
    const [, platform, receipt] = process.env.REVIEW.split(':');
    await review(platform, receipt, app.data.attributes.primaryLocale);
  } else await preflight();
} catch (error) {
  console.error(error.message);
  process.exitCode = 1;
}

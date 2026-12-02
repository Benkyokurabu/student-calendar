
import { createHash } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { setTimeout as delay } from 'node:timers/promises';

const pagesOrigin = 'https://benkyokurabu.github.io/student-calendar/';
const scheduleOrigin = 'https://bentang10ops20261119.shares.zrok.io';
const notAccepted = 'この月はまだ取り込みが完了していません。';
const filename = /^calendar-archive\/(?:teacher_)?schedule_20\d{2}-(?:0[1-9]|1[0-2])\.json$/;
const rowFields = new Set([
  'date', 'time', 'grade', 'class', 'subject', 'campus', 'room', 'groupKey',
  'label', 'displayTitle', 'teacher', 'faceToFace', 'special', 'campusLabel',
  'teacherLabel', 'title', 'isSpecialLesson',
]);
const monthsInTokyo = new Intl.DateTimeFormat('sv-SE', {
  timeZone: 'Asia/Tokyo', year: 'numeric', month: '2-digit',
});
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');

export function monthsToPublish(now = new Date()) {
  const current = monthsInTokyo.format(now);
  const [year, month] = current.split('-').map(Number);
  const next = new Date(Date.UTC(year, month, 1)).toISOString().slice(0, 7);
  return [current, next];
}

function verifyRows(rows, month) {
  return Array.isArray(rows) && rows.length > 0 && rows.every(row =>
    row && typeof row.date === 'string' && row.date.startsWith(month + '-') &&
    /^\d{4}-\d{2}-\d{2}$/.test(row.date) &&
    typeof row.time === 'string' && row.time && typeof row.groupKey === 'string' && row.groupKey &&
    ['hon', 'minami'].includes(row.campus) &&
    Object.entries(row).every(([key, value]) =>
      rowFields.has(key) && (value === null || ['boolean', 'number', 'string'].includes(typeof value))),
  );
}

function lessonKeys(rows) {
  return rows.map(({date, campus, groupKey, time}) => JSON.stringify([date, campus, groupKey, time])).sort().join('\n');
}

function makeArchives(data, month) {
  const teacher = data?.teacherSchedule;
  if (data?.month !== month || !verifyRows(data.schedule, month) ||
      data.count !== data.schedule.length || !verifyRows(teacher?.items, month) ||
      teacher.items.length !== data.count || lessonKeys(teacher.items) !== lessonKeys(data.schedule) ||
      !Array.isArray(teacher.teachers) || !teacher.teachers.every(name => typeof name === 'string') ||
      !Object.keys(teacher).every(key => ['year', 'month', 'teachers', 'items'].includes(key))) {
    throw new Error('Invalid accepted calendar for ' + month);
  }
  return {
    ['calendar-archive/schedule_' + month + '.json']: data.schedule,
    ['calendar-archive/teacher_schedule_' + month + '.json']: teacher,
  };
}

export async function prepareArchives(api, now = new Date(), request = fetch) {
  if (new URL(api).href !== scheduleOrigin + '/') throw new Error('Unexpected accepted-calendar origin');
  const months = monthsToPublish(now);
  const results = await Promise.all(months.map(async (month, index) => {
    const url = new URL('/api/schedule/calendar', api);
    url.searchParams.set('month', month);
    const response = await request(url, {
      headers: {skip_zrok_interstitial: 'true', 'cache-control': 'no-cache'},
      redirect: 'error',
      signal: AbortSignal.timeout(15_000),
    });
    if (index === 1 && response.status === 404 && (await response.json()).error === notAccepted) {
      return {month, pending: true};
    }
    if (!response.ok) throw new Error('Accepted calendar request failed for ' + month + ': HTTP ' + response.status);
    const data = await response.json();
    return {month, count: data.count, files: makeArchives(data, month)};
  }));
  return {months: results.map(({month, count, pending = false}) => ({month, count, pending})),
    files: Object.assign({}, ...results.map(result => result.files ?? {}))};
}

export async function publishedArchivesMatch(files, request = fetch, run = Date.now()) {
  const entries = Object.entries(files);
  if (entries.length < 2 || entries.some(([file, hash]) => !filename.test(file) || !/^[a-f0-9]{64}$/.test(hash))) {
    throw new Error('Invalid public archive receipt');
  }
  const checks = await Promise.allSettled(entries.map(async ([file, hash]) => {
    const url = new URL(file, pagesOrigin);
    url.searchParams.set('verify', String(run));
    const response = await request(url, {
      headers: {'cache-control': 'no-cache'}, redirect: 'error', signal: AbortSignal.timeout(10_000),
    });
    return response.ok && sha256(Buffer.from(await response.arrayBuffer())) === hash;
  }));
  return checks.every(check => check.status === 'fulfilled' && check.value);
}

async function stage(directory, receipt) {
  const manifest = JSON.parse(await readFile(join(directory, 'bentan-endpoints.json'), 'utf8'));
  const plan = await prepareArchives(manifest.apiBaseUrl);
  const files = {};
  await mkdir(join(directory, 'calendar-archive'), {recursive: true});
  for (const [file, data] of Object.entries(plan.files)) {
    const content = JSON.stringify(data, null, 2) + '\n';
    const path = join(directory, file);
    const previous = await readFile(path, 'utf8').catch(error => {
      if (error.code === 'ENOENT') return null;
      throw error;
    });
    if (content !== previous) await writeFile(path, content, 'utf8');
    files[file] = sha256(content);
  }
  await writeFile(receipt, JSON.stringify({months: plan.months, files}, null, 2) + '\n');
  console.log(JSON.stringify(plan.months));
}

async function main() {
  const [mode, first, second] = process.argv.slice(2);
  if (mode === 'stage' && first && second) return stage(first, second);
  if ((mode !== 'check' && mode !== 'wait') || !first || second) throw new Error('Specify stage, check, or wait and its paths');
  const {files} = JSON.parse(await readFile(first, 'utf8'));
  const retries = mode === 'check' ? 1 : 20;
  for (let attempt = 0; attempt < retries; attempt++) {
    if (await publishedArchivesMatch(files)) {
      console.log('Verified public calendar archives: ' + Object.keys(files).join(', '));
      return;
    }
    if (attempt + 1 < retries) await delay(12_000);
  }
  throw new Error('GitHub Pages has not returned the expected calendar archives');
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  main().catch(error => { console.error(error.message); process.exitCode = 1; });
}

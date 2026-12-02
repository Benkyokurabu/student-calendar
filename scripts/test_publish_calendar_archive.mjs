
import assert from 'node:assert/strict';
import test from 'node:test';
import {createHash} from 'node:crypto';
import {monthsToPublish, prepareArchives, publishedArchivesMatch} from './publish_calendar_archive.mjs';

const origin = 'https://bentang10ops20261119.shares.zrok.io';
const now = new Date('2026-12-02T12:00:00Z');
const pending = {error: 'この月はまだ取り込みが完了していません。'};
const response = (body, status=200) => new Response(JSON.stringify(body), {status});
const event = month => ({date: month + '-01', time: '5:00–6:00', campus: 'hon', groupKey: 'hon_j1', grade: 'j1'});
function data(month) {
  const row = event(month);
  return {month, count: 1, schedule: [row], teacherSchedule: {year: Number(month.slice(0, 4)),
    month: Number(month.slice(5)), teachers: [], items: [row]}};
}
const both = async url => response(data(url.searchParams.get('month')));

test('JST determines the month, including end of year', () => {
  assert.deepEqual(monthsToPublish(new Date('2026-12-31T14:59:59Z')), ['2026-12', '2027-01']);
  assert.deepEqual(monthsToPublish(new Date('2026-12-31T15:00:00Z')), ['2027-01', '2027-02']);
});
test('publish the accepted month before the month starts', async () => {
  const plan = await prepareArchives(origin, now, both);
  assert.equal(Object.keys(plan.files).length, 4);
  assert.deepEqual(plan.months.map(row => row.month), ['2026-12', '2027-01']);
});
test('a future month not yet accepted is skipped without changing valid current data', async () => {
  const plan = await prepareArchives(origin, now, async url =>
    url.searchParams.get('month') === '2027-01' ? response(pending, 404) : response(data('2026-12')));
  assert.equal(Object.keys(plan.files).length, 2);
  assert.deepEqual(plan.months[1], {month: '2027-01', count: undefined, pending: true});
});
test('transient failure or an unknown 404 is not treated as an empty accepted month', async () => {
  for (const status of [404, 503]) {
    await assert.rejects(prepareArchives(origin, now, async url =>
      url.searchParams.get('month') === '2027-01' ? response({}, status) : response(data('2026-12'))), /HTTP/);
  }
  await assert.rejects(prepareArchives(origin, now, async () => response(pending, 404)), /2026-12/);
});
test('mismatched campuses, months and unexpected fields reject the archive', async () => {
  const modify = [
    payload => { payload.teacherSchedule.items = [{...payload.schedule[0], campus: 'minami'}]; },
    payload => { payload.schedule[0].date = '2026-11-01'; },
    payload => { payload.schedule[0].unreviewed = 'new'; },
  ];
  for (const change of modify) {
    await assert.rejects(prepareArchives(origin, now, async url => {
      const value = data(url.searchParams.get('month')); change(value); return response(value);
    }), /Invalid accepted calendar/);
  }
});
test('public verification requires both files with matching content', async () => {
  const digest = createHash('sha256').update('accepted').digest('hex');
  const files = {'calendar-archive/schedule_2026-12.json': digest, 'calendar-archive/teacher_schedule_2026-12.json': digest};
  assert(await publishedArchivesMatch(files, async () => new Response('accepted')));
  assert.equal(await publishedArchivesMatch(files, async url => new Response(url.pathname.includes('teacher') ? 'outdated' : 'accepted')),false);
});

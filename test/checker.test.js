'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { readTabs } = require('../reader.js');
const { checkTabs } = require('../checker.js');

const read = (name) => readTabs(fs.readFileSync(path.join(__dirname, '..', 'samples', name)));
const cell = (row, col, text) => ({ row, col, text });
const tab = (name, cells, state = 'visible') => ({ name, state, cells });

test('.xlsx: finds hidden and very hidden tabs', async () => {
  const r = checkTabs(await read('hidden-tab.xlsx'));
  assert.deepEqual(r.tabs, [
    { name: 'PIPING', state: 'visible', rows: 8, job: 'J-1001' },
    { name: 'PIPING (OLD JOB)', state: 'hidden', rows: 9, job: 'J-0987' },
    { name: 'LISTS', state: 'very hidden', rows: 6, job: '' },
  ]);
  assert.equal(r.differentJobs.length, 0, 'the job number of a hidden tab is not compared');
  assert.equal(r.ok, false);
});

test('.xls: finds a hidden tab in the old format', async () => {
  const r = checkTabs(await read('old-format-hidden-tab.xls'));
  assert.deepEqual(r.tabs, [
    { name: 'PIPING', state: 'visible', rows: 8, job: 'J-3001' },
    { name: 'COPY OF OLD MTO', state: 'hidden', rows: 9, job: 'J-2950' },
  ]);
});

test('finds different job numbers in visible tabs', async () => {
  const r = checkTabs(await read('different-job-numbers.xlsx'));
  assert.deepEqual(r.differentJobs, [
    { job: 'J-2001', tabs: ['PIPING'] },
    { job: 'J-2002', tabs: ['SUPPORTS'] },
  ]);
  assert.equal(r.hidden.length, 0);
});

test('a good file has no problems, also when the number is typed in another way', async () => {
  assert.equal(checkTabs(await read('no-problems.xlsx')).ok, true);
});

test('job number: same cell, next cell, merged cells and cell below', () => {
  const job = (...cells) => checkTabs([tab('A', cells)]).tabs[0].job;
  assert.equal(job(cell(0, 0, 'JOB NO.: N100')), 'N100');
  assert.equal(job(cell(0, 0, 'Job Number'), cell(0, 1, '12345')), '12345');
  assert.equal(job(cell(0, 0, 'Job #:'), cell(0, 9, 'A-7')), 'A-7');
  assert.equal(job(cell(0, 0, 'Job No'), cell(1, 0, 'B-8')), 'B-8');
  assert.equal(job(cell(0, 0, 'Job No.:'), cell(0, 1, 'P.O. No. 4:'), cell(1, 0, 'Date: 2026')), '');
  assert.equal(job(cell(0, 0, 'Job notes 5')), '');
  assert.equal(job(cell(0, 0, 'Date'), cell(0, 1, '2026')), '');
});

test('the label can be changed', () => {
  const tabs = [tab('A', [cell(0, 0, 'Project No: 1')]), tab('B', [cell(0, 0, 'Project No: 2')])];
  assert.equal(checkTabs(tabs).ok, true);
  assert.equal(checkTabs(tabs, 'Project No').differentJobs.length, 2);
  assert.equal(checkTabs(tabs, '').ok, true);
});

test('gives a clear message for files it cannot read', async () => {
  const text = (s) => new TextEncoder().encode(s);
  await assert.rejects(readTabs(text('<html>table</html>')), /not a real Excel file/);
  await assert.rejects(readTabs(new Uint8Array(0)), /not a real Excel file/);
  await assert.rejects(readTabs(text('PK\x03\x04 cut off')), /damaged/);
  const old = fs.readFileSync(path.join(__dirname, '..', 'samples', 'old-format-hidden-tab.xls'));
  await assert.rejects(readTabs(old.subarray(0, 600)), /damaged|not an Excel file|No tabs/);
});

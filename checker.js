/*
 * Excel Tab Checker - the two checks.
 *
 *   1. Tabs that are hidden (their content is still in the file)
 *   2. Visible tabs in one file with different job numbers
 */
(function (root) {
  'use strict';

  const DEFAULT_LABELS = 'Job No, Job Number, Job #';
  const LOOK_RIGHT = 15; // merged cells can put the number many columns away

  const plain = (s) => s.toUpperCase().replace(/[^\p{L}\p{N}#]/gu, '');
  const hasDigit = (s) => /\d/.test(s);

  /** "J-1001 " and "j1001" are the same job number. */
  const sameKey = (s) => s.toUpperCase().replace(/[^\p{L}\p{N}]/gu, '');

  function parseLabels(text) {
    const list = String(text || '').split(',').map(plain).filter(Boolean);
    return [...new Set(list)].sort((a, b) => b.length - a.length);
  }

  /** Text after the label in the same cell: "Job No.: J-100" gives "J-100". Returns null when the cell is not a label. */
  function afterLabel(text, labels) {
    const whole = plain(text);
    const label = labels.find((l) => whole.startsWith(l));
    if (!label) return null;
    let seen = 0;
    let at = 0;
    for (const ch of text) {
      if (seen === label.length) break;
      if (plain(ch)) seen += plain(ch).length;
      at += ch.length;
    }
    const rest = text.slice(at);
    // "Job Notes" starts with "Job No", but it is another word
    if (/^\p{L}/u.test(rest)) return null;
    return rest.replace(/^[\s.:=#-]+/, '').trim();
  }

  /** The job number of one tab, or ''. */
  function findJobNumber(cells, labels) {
    const rows = new Map();
    for (const c of cells) {
      if (!rows.has(c.row)) rows.set(c.row, []);
      rows.get(c.row).push(c);
    }
    for (const c of cells) {
      const rest = afterLabel(c.text, labels);
      if (rest === null) continue;
      if (hasDigit(rest)) return rest;
      if (rest) continue; // a sentence, not a label
      const right = rows.get(c.row).filter((x) => x.col > c.col && x.col <= c.col + LOOK_RIGHT).sort((a, b) => a.col - b.col)[0];
      if (right && hasDigit(right.text) && !/:\s*$/.test(right.text)) return right.text;
      const below = (rows.get(c.row + 1) || []).find((x) => x.col === c.col);
      if (below && hasDigit(below.text) && !below.text.includes(':')) return below.text;
    }
    return '';
  }

  /** tabs: the answer of readTabs() */
  function checkTabs(tabs, labelText = DEFAULT_LABELS) {
    const labels = parseLabels(labelText);
    const list = tabs.map((t) => ({
      name: t.name,
      state: t.state,
      rows: new Set(t.cells.map((c) => c.row)).size,
      job: findJobNumber(t.cells, labels),
    }));

    const jobs = new Map();
    for (const t of list) {
      if (t.state !== 'visible' || !t.job) continue;
      const key = sameKey(t.job);
      if (!jobs.has(key)) jobs.set(key, { job: t.job, tabs: [] });
      jobs.get(key).tabs.push(t.name);
    }
    const hidden = list.filter((t) => t.state !== 'visible');
    const differentJobs = jobs.size > 1 ? [...jobs.values()] : [];
    return { tabs: list, hidden, differentJobs, ok: !hidden.length && !differentJobs.length };
  }

  const api = { checkTabs, DEFAULT_LABELS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ExcelChecker = api;
})(typeof self !== 'undefined' ? self : globalThis);

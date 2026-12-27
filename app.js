/* Excel Tab Checker - the page. All file texts go in with textContent, never as HTML. */
(function () {
  'use strict';

  const { readTabs, ReadError } = ExcelReader;
  const { checkTabs, DEFAULT_LABELS } = ExcelChecker;
  const $ = (id) => document.getElementById(id);
  const SAMPLES = ['hidden-tab.xlsx', 'different-job-numbers.xlsx', 'old-format-hidden-tab.xls', 'no-problems.xlsx'];

  let files = []; // [{ name, file }]
  let results = [];
  let turn = 0; // a new choice stops the check that is still running

  function el(tag, text, className) {
    const e = document.createElement(tag);
    if (text) e.textContent = text;
    if (className) e.className = className;
    return e;
  }
  const count = (n, one, many = `${one}s`) => `${n} ${n === 1 ? one : many}`;
  const isExcel = (name) => /\.(xlsx|xlsm|xls|xlsb)$/i.test(name) && !/(^|\/)~\$/.test(name);
  const quote = (names) => names.map((n) => `"${n}"`).join(', ');

  // ------------------------------------------------------------ checking

  async function checkOne({ name, file }) {
    try {
      return { name, ...checkTabs(await readTabs(await file.arrayBuffer()), $('labels').value) };
    } catch (e) {
      return { name, error: e instanceof ReadError ? e.message : 'The browser could not open this file. Is it still in the same place?' };
    }
  }

  async function run() {
    const mine = ++turn;
    $('results').hidden = false;
    $('copy').hidden = true;
    $('cards').replaceChildren();
    $('good').replaceChildren();
    const found = [];
    for (const [i, f] of files.entries()) {
      $('summary').textContent = `Checking file ${i + 1} of ${files.length}`;
      const r = await checkOne(f);
      if (mine !== turn) return;
      found.push(r);
    }
    results = found;
    show();
  }

  function start(list) {
    files = list.filter((f) => isExcel(f.name)).sort((a, b) => a.name.localeCompare(b.name));
    if (files.length) return run();
    turn++;
    results = [];
    $('results').hidden = false;
    $('copy').hidden = true;
    $('cards').replaceChildren();
    $('good').replaceChildren();
    $('summary').textContent = 'No Excel files found. Choose .xlsx, .xlsm or .xls files.';
  }

  // ------------------------------------------------------------ results

  /** The notes of one file, as plain sentences. */
  function notes(r) {
    if (r.error) return [r.error];
    const out = [];
    const hidden = r.hidden.filter((t) => t.state === 'hidden').map((t) => t.name);
    const very = r.hidden.filter((t) => t.state === 'very hidden').map((t) => t.name);
    if (hidden.length) out.push(`Hidden: ${quote(hidden)}. To see ${hidden.length === 1 ? 'it' : 'them'} in Excel, right-click any tab and choose Unhide.`);
    if (very.length) out.push(`Very hidden: ${quote(very)}. Excel does not show ${very.length === 1 ? 'it' : 'them'} in the Unhide list. Press Alt+F11, select the sheet, press F4 and set Visible to xlSheetVisible.`);
    if (r.differentJobs.length) out.push(`Different job numbers: ${r.differentJobs.map((j) => `${j.job} on ${quote(j.tabs)}`).join('; ')}. Check that all tabs belong to the same job.`);
    return out;
  }

  function tabStrip(r) {
    const list = el('ul', '', 'tabs');
    for (const t of r.tabs) {
      const item = el('li', '', t.state === 'visible' ? '' : 'is-hidden');
      item.append(el('b', t.name));
      if (t.state !== 'visible') item.append(el('div', t.state === 'hidden' ? 'Hidden tab' : 'Very hidden tab'));
      const other = r.differentJobs.length && t.state === 'visible' && t.job;
      item.append(el('div', t.job ? `Job ${t.job}` : 'No job number found', other ? 'other-job' : ''));
      item.append(el('div', t.rows ? `${count(t.rows, 'row')} with data` : 'Empty'));
      list.append(item);
    }
    return list;
  }

  function show() {
    const bad = results.filter((r) => r.error || !r.ok);
    const good = results.filter((r) => !r.error && r.ok);
    $('summary').textContent = bad.length
      ? `${count(bad.length, 'file needs', 'files need')} a look (${count(results.length, 'file')} checked)`
      : `No hidden tabs and no different job numbers (${count(results.length, 'file')} checked)`;

    for (const r of bad) {
      const card = el('article', '', 'file');
      const text = el('div', '', 'text');
      const list = el('ul');
      for (const n of notes(r)) list.append(el('li', n));
      text.append(el('h3', r.name), list);
      card.append(text);
      if (r.tabs) card.append(tabStrip(r));
      $('cards').append(card);
    }
    if (good.length) {
      const list = el('ul');
      for (const r of good) {
        const jobs = [...new Set(r.tabs.map((t) => t.job).filter(Boolean))];
        list.append(el('li', `${r.name} (${count(r.tabs.length, 'tab')}, ${jobs.length ? `job ${jobs[0]}` : 'no job number found'})`));
      }
      $('good').append(el('h3', count(good.length, 'file with no problem', 'files with no problem')), list);
    }
    $('copy').textContent = 'Copy results';
    $('copy').hidden = false;
  }

  function asText() {
    const lines = [$('summary').textContent, ''];
    for (const r of results) {
      const n = r.error || !r.ok ? notes(r) : ['No problem found.'];
      lines.push(r.name, ...n.map((x) => `- ${x}`), '');
    }
    return lines.join('\n');
  }

  // ------------------------------------------------------------ choosing files

  /** Reads everything inside a dropped folder. */
  async function fromEntry(entry, folder = '') {
    if (entry.isFile) {
      const file = await new Promise((ok, no) => entry.file(ok, no));
      return [{ name: folder + file.name, file }];
    }
    const reader = entry.createReader();
    const out = [];
    for (;;) {
      const some = await new Promise((ok, no) => reader.readEntries(ok, no)); // gives 100 at a time
      if (!some.length) return out;
      for (const e of some) out.push(...(await fromEntry(e, `${folder}${entry.name}/`)));
    }
  }

  const drop = $('drop');
  addEventListener('dragover', (e) => {
    e.preventDefault();
    drop.classList.add('over');
  });
  addEventListener('dragleave', (e) => {
    if (!e.relatedTarget) drop.classList.remove('over');
  });
  addEventListener('drop', async (e) => {
    e.preventDefault();
    drop.classList.remove('over');
    const entries = [...e.dataTransfer.items].map((i) => i.webkitGetAsEntry?.()).filter(Boolean);
    const plain = [...e.dataTransfer.files].map((file) => ({ name: file.name, file }));
    try {
      start(entries.length ? (await Promise.all(entries.map((x) => fromEntry(x)))).flat() : plain);
    } catch {
      start(plain);
    }
  });

  for (const [button, input] of [['pick-files', 'files'], ['pick-folder', 'folder']]) {
    $(button).addEventListener('click', () => $(input).click());
    $(input).addEventListener('change', () => {
      const list = [...$(input).files].map((file) => ({ name: file.webkitRelativePath || file.name, file }));
      $(input).value = ''; // so the same file can be chosen again
      if (list.length) start(list);
    });
  }

  if (location.protocol.startsWith('http')) {
    $('samples').hidden = false;
    $('samples').addEventListener('click', async () => {
      const list = await Promise.all(SAMPLES.map(async (name) => ({ name, file: await (await fetch(`samples/${name}`)).blob() })));
      start(list);
    });
  }

  $('labels').value = DEFAULT_LABELS;
  $('labels').addEventListener('change', () => files.length && run());

  $('copy').addEventListener('click', async () => {
    try {
      await navigator.clipboard.writeText(asText());
      $('copy').textContent = 'Copied';
    } catch {
      $('copy').textContent = 'Copy did not work';
    }
  });
})();

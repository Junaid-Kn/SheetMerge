'use strict';
/* global sheetmerge */
// Text from the workbooks is only ever inserted with textContent, never as HTML.
const $ = (selector) => document.querySelector(selector);
const PAGE = 200;

const files = { mine: null, theirs: null, base: null };
let comparison = null;
let choices = {};
let current = 0;
let limit = PAGE;
let selectedId = null; // the difference that keyboard shortcuts act on
let history = []; // undo steps: lists of [id, previous choice]
let future = []; // redo steps

function el(tag, className, text) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = text;
  return node;
}

function showError(message) {
  $('#error span').textContent = message;
  $('#error').hidden = false;
}

function show(screen) {
  for (const id of ['choose', 'review', 'done']) $(`#${id}`).hidden = id !== screen;
  $('#restart').hidden = screen === 'choose';
}

async function busy(message, work) {
  $('#error').hidden = true;
  $('#busy p').textContent = message;
  $('#busy').hidden = false;
  document.activeElement?.blur();
  try {
    return await work();
  } catch (err) {
    showError(err.message);
    return undefined;
  } finally {
    $('#busy').hidden = true;
  }
}

function setFile(slot, path) {
  files[slot] = path;
  const box = $(`.drop[data-slot="${slot}"]`);
  box.classList.toggle('filled', Boolean(path));
  box.querySelector('em').textContent = path ? path.split(/[\\/]/).pop() : '';
  box.title = path ?? '';
  $('#compare').disabled = !(files.mine && files.theirs);
  $('#swap').disabled = !(files.mine || files.theirs);
}

$('#swap').addEventListener('click', () => {
  const { mine, theirs } = files;
  setFile('mine', theirs);
  setFile('theirs', mine);
});

/** Applies decisions { id: 'mine' | 'theirs' } as one undoable step. */
function decide(changes) {
  const step = [];
  for (const [id, value] of Object.entries(changes)) {
    if (choices[id] === value) continue;
    step.push([id, choices[id]]);
    choices[id] = value;
  }
  if (step.length) { history.push(step); future = []; }
  render();
}

function replay(from, to) {
  const step = from.pop();
  if (!step) return;
  to.push(step.map(([id]) => [id, choices[id]]));
  for (const [id, value] of step) {
    if (value === undefined) delete choices[id];
    else choices[id] = value;
  }
  render();
}
const undo = () => replay(history, future);
const redo = () => replay(future, history);
$('#undo').addEventListener('click', undo);
$('#redo').addEventListener('click', redo);

for (const box of document.querySelectorAll('.drop')) {
  const { slot } = box.dataset;
  box.addEventListener('click', async () => {
    const path = await sheetmerge.pick();
    if (path) setFile(slot, path);
  });
  box.addEventListener('dragover', (e) => { e.preventDefault(); box.classList.add('over'); });
  box.addEventListener('dragleave', () => box.classList.remove('over'));
  box.addEventListener('drop', (e) => {
    e.preventDefault();
    box.classList.remove('over');
    const file = e.dataTransfer.files[0];
    if (file) setFile(slot, sheetmerge.pathOf(file));
  });
}
// Files opened from Explorer or the command line fill the empty boxes in order.
sheetmerge.onOpenFiles((paths) => {
  if ($('#choose').hidden) {
    showError('Finish this merge, or click Start over, before opening other files.');
    return;
  }
  for (const path of paths) {
    const slot = ['mine', 'theirs', 'base'].find((s) => !files[s]);
    if (!slot) { showError('All three boxes are full. Click a box to change a file.'); return; }
    if (!Object.values(files).includes(path)) setFile(slot, path);
  }
});

// Dropping a file outside a box must not navigate away.
for (const type of ['dragover', 'drop']) window.addEventListener(type, (e) => e.preventDefault());

$('#compare').addEventListener('click', () => busy('Comparing…', async () => {
  comparison = await sheetmerge.compare(files);
  choices = {};
  history = [];
  future = [];
  selectedId = null;
  for (const s of comparison.sheets) for (const i of s.items) if (i.def) choices[i.id] = i.def;
  current = Math.max(0, comparison.sheets.findIndex((s) => s.items.length));
  limit = PAGE;
  $('#only-open').checked = false;
  render();
  show('review');
}));

function describe(item) {
  if (item.type === 'rowAdd') {
    if (item.deletedByMe) return 'You deleted this row, but they changed it';
    return item.kind === 'choose' ? 'Row only in their copy' : 'They added this row';
  }
  if (item.type === 'rowDelete') {
    if (item.kind === 'choose') return 'Row only in your copy';
    return item.kind === 'conflict' ? 'They deleted this row, but you changed it' : 'They deleted this row';
  }
  return {
    theirs: 'Changed by them', conflict: 'Needs a decision: check both versions', choose: 'The copies differ', combined: 'You both added rows: the formula can cover both',
  }[item.kind];
}

function labels(item) {
  if (item.type === 'rowAdd') return item.deletedByMe ? ['Keep deleted', 'Restore row'] : ['Leave out', 'Add row'];
  if (item.type === 'rowDelete') return ['Keep row', 'Delete row'];
  return ['Keep mine', item.combined ? 'Combine both' : 'Use theirs'];
}

function valueBox(label, text) {
  const box = el('div', 'value');
  box.append(el('label', '', label), el('div', text === '' ? 'empty' : '', text === '' ? 'empty' : text));
  return box;
}

function itemCard(item) {
  const card = el('article', `item ${choices[item.id] ? 'decided' : 'open'}${item.id === selectedId ? ' current' : ''}`);
  card.dataset.id = String(item.id);
  card.tabIndex = -1;
  // Only move the highlight here: re-rendering would replace the button being clicked.
  card.addEventListener('mousedown', () => {
    selectedId = item.id;
    for (const c of document.querySelectorAll('#items .item.current')) c.classList.remove('current');
    card.classList.add('current');
  });
  const head = el('div', 'head');
  const pick = el('div', 'pick');
  labels(item).forEach((label, i) => {
    const value = i === 0 ? 'mine' : 'theirs';
    const button = el('button', '', label);
    button.setAttribute('aria-pressed', String(choices[item.id] === value));
    button.disabled = value === 'theirs' && Boolean(item.problem);
    button.addEventListener('click', () => {
      selectedId = item.id;
      decide({ [item.id]: value });
    });
    pick.append(button);
  });
  head.append(el('span', 'where', item.address), el('span', 'what', describe(item)), pick);
  card.append(head);

  if (item.type === 'cell') {
    const values = el('div', 'values');
    if (comparison.threeWay && item.base !== null) values.append(valueBox('Original', item.base));
    values.append(valueBox('Yours', item.mine), valueBox('Theirs', item.theirs));
    card.append(values);
  } else {
    const chips = el('div', 'chips');
    if (!item.cells.length) chips.append(el('span', '', 'blank row'));
    for (const cell of item.cells) {
      const chip = el('span');
      chip.append(el('b', '', cell.col), document.createTextNode(cell.text));
      chips.append(chip);
    }
    card.append(chips);
  }
  if (item.problem) card.append(el('div', 'problem', item.problem));
  return card;
}

const openCount = (items) => items.filter((i) => !choices[i.id]).length;

function render() {
  const sheet = comparison.sheets[current];
  const scroll = $('#review section').scrollTop;
  // A re-render replaces the cards, so put keyboard focus back afterwards.
  const focusedCard = document.activeElement?.closest?.('#items [data-id]');
  const focusedButton = focusedCard ? [...focusedCard.querySelectorAll('button')].indexOf(document.activeElement) : -1;
  const focusedMore = document.activeElement?.classList?.contains('more');

  $('#sheets').replaceChildren(...comparison.sheets.map((s, i) => {
    const button = el('button');
    button.setAttribute('aria-current', String(i === current));
    const open = openCount(s.items);
    const note = s.blocked ? 'skipped' : open ? `${open} to decide` : s.items.length ? `${s.items.length} ready` : 'same';
    button.append(el('span', '', s.name), el('span', 'count', note));
    button.addEventListener('click', () => { current = i; limit = PAGE; selectedId = null; render(); $('#review section').scrollTop = 0; });
    return button;
  }));

  $('#warnings').replaceChildren(...comparison.warnings.map((w) => el('div', 'note', w)));

  const items = $('#only-open').checked ? sheet.items.filter((i) => !choices[i.id]) : sheet.items;
  const nodes = items.slice(0, limit).map(itemCard);
  if (items.length > limit) {
    const more = el('button', 'more', `Show more (${items.length - limit} left)`);
    more.addEventListener('click', () => { limit += PAGE; render(); });
    nodes.push(more);
  }
  if (!nodes.length) {
    let text = 'No differences to bring over on this sheet.';
    if (sheet.blocked) text = 'This sheet is skipped. It stays exactly as in your copy.';
    else if (sheet.items.length) text = 'Everything on this sheet is decided.';
    else if (sheet.keptMine) text = 'Only you changed this sheet. Your changes are kept.';
    nodes.push(el('p', 'empty-state', text));
  }
  $('#items').replaceChildren(...nodes);
  $('#review section').scrollTop = scroll;
  if (focusedCard) {
    const card = $(`#items [data-id="${focusedCard.dataset.id}"]`);
    (focusedButton >= 0 ? card?.querySelectorAll('button')[focusedButton] : card)?.focus({ preventScroll: true });
  } else if (focusedMore) $('#items .more')?.focus({ preventScroll: true });
  $('#undo').disabled = !history.length;
  $('#redo').disabled = !future.length;

  const all = comparison.sheets.flatMap((s) => s.items);
  const open = openCount(all);
  const taking = all.filter((i) => choices[i.id] === 'theirs').length;
  $('#status').textContent = open
    ? `${open} ${open === 1 ? 'difference still needs' : 'differences still need'} a decision`
    : `Ready: ${taking} ${taking === 1 ? 'change' : 'changes'} will be brought over`;
  $('#save').disabled = open > 0;
  $('#all-mine').disabled = !sheet.items.length;
  $('#all-theirs').disabled = !sheet.items.length;
}

$('#only-open').addEventListener('change', () => { limit = PAGE; render(); });
$('#all-mine').addEventListener('click', () => {
  decide(Object.fromEntries(comparison.sheets[current].items.map((i) => [i.id, 'mine'])));
});
$('#all-theirs').addEventListener('click', () => {
  decide(Object.fromEntries(comparison.sheets[current].items.filter((i) => !i.problem).map((i) => [i.id, 'theirs'])));
});

/** Shows difference `id`: switches sheet and pages as needed, highlights and focuses it. */
function select(id) {
  const sheet = comparison.sheets.findIndex((s) => s.items.some((i) => i.id === id));
  if (sheet < 0) return;
  if (sheet !== current) { current = sheet; limit = PAGE; }
  const visible = $('#only-open').checked ? comparison.sheets[sheet].items.filter((i) => !choices[i.id] || i.id === id) : comparison.sheets[sheet].items;
  const at = visible.findIndex((i) => i.id === id);
  if (at >= limit) limit = (Math.floor(at / PAGE) + 1) * PAGE;
  selectedId = id;
  render();
  const card = $(`#items [data-id="${id}"]`);
  card?.scrollIntoView({ block: 'nearest' });
  if (card && !card.contains(document.activeElement)) card.focus({ preventScroll: true });
}

/** Moves to the next (step 1) or previous (step -1) undecided difference, across sheets. */
function goToUndecided(step) {
  const all = comparison.sheets.flatMap((s) => s.items);
  const from = all.findIndex((i) => i.id === selectedId);
  for (let k = 1; k <= all.length; k++) {
    const start = from < 0 ? (step > 0 ? -1 : 0) : from;
    const i = all[(((start + step * k) % all.length) + all.length) % all.length];
    if (!choices[i.id]) { select(i.id); return true; }
  }
  return false;
}

function chooseSelected(value) {
  const item = comparison.sheets.flatMap((s) => s.items).find((i) => i.id === selectedId);
  if (!item || (value === 'theirs' && item.problem)) return;
  decide({ [item.id]: value });
  goToUndecided(1);
}

document.addEventListener('keydown', (e) => {
  if ($('#review').hidden || !$('#busy').hidden || !comparison) return;
  const key = e.key.toLowerCase();
  const ctrl = e.ctrlKey || e.metaKey;
  let handled = true;
  if (ctrl && !e.altKey) {
    if (key === 'z' && !e.shiftKey) undo();
    else if (key === 'y' || (key === 'z' && e.shiftKey)) redo();
    else if (key === 's') { if (!$('#save').disabled) $('#save').click(); } else handled = false;
  } else if (e.altKey) handled = false;
  else if (key === 'n' || (e.key === 'F8' && !e.shiftKey)) goToUndecided(1);
  else if (key === 'p' || (e.key === 'F8' && e.shiftKey)) goToUndecided(-1);
  else if (key === 'm') chooseSelected('mine');
  else if (key === 't') chooseSelected('theirs');
  else handled = false;
  if (handled) e.preventDefault();
});

$('#save').addEventListener('click', () => busy('Saving the merged workbook…', async () => {
  const path = await sheetmerge.save(choices);
  if (!path) return;
  $('#saved-path').textContent = path;
  show('done');
}));
$('#open').addEventListener('click', () => sheetmerge.openSaved().catch((e) => showError(e.message)));
$('#show').addEventListener('click', () => sheetmerge.showSaved().catch((e) => showError(e.message)));
$('#back').addEventListener('click', () => show('review'));
$('#restart').addEventListener('click', () => {
  for (const slot of Object.keys(files)) setFile(slot, null);
  history = [];
  future = [];
  selectedId = null;
  $('#error').hidden = true;
  show('choose');
});
$('#error button').addEventListener('click', () => { $('#error').hidden = true; });

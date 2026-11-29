const vm = require('node:vm');
const fs = require('node:fs');
const path = require('node:path');
const assert = require('node:assert/strict');

const source = fs.readFileSync(path.join(__dirname, '../../grid.js'), 'utf8');

function makeElement(tag) {
  const listeners = {};
  const el = {
    nodeType: 1,
    tagName: tag.toUpperCase(),
    children: [],
    dataset: {},
    style: {},
    className: '',
    textContent: '',
    value: '',
    checked: false,
    disabled: false,
    classList: {
      set: new Set(),
      add(c) { this.set.add(c); },
      has(c) { return this.set.has(c); },
    },
    setAttribute() {},
    append(...items) { this.children.push(...items); },
    replaceChildren(...items) { this.children = [...items]; },
    addEventListener(type, fn) { (listeners[type] ||= []).push(fn); },
    dispatch(type, ev) { (listeners[type] || []).forEach(fn => fn(ev)); },
  };
  return el;
}

const sandbox = {
  window: {},
  document: { createElement: makeElement },
};
vm.runInNewContext(source, sandbox);

const host = makeElement('div');
let deletedTargets = null;
const grid = sandbox.window.NmdcGrid.create(host, {
  label: 'Test Grid',
  rowId: r => r.id,
  rows: [
    { id: 'r1', name: 'Beta', count: 20 },
    { id: 'r2', name: 'Alpha', count: 10 },
    { id: 'r3', name: 'Gamma', count: 30 },
  ],
  columns: [
    { key: 'name', label: 'Name' },
    { key: 'count', label: 'Count' },
  ],
  initialChecked: ['r1', 'r2', 'r3'],
  reorderable: true,
  onDeleteKey: targets => { deletedTargets = [...targets]; },
});

// Sort, filter, column reorder, invert, undo.
grid.sortBy('name', false);
assert.deepEqual(Array.from(grid.visibleRows(), r => r.id), ['r2', 'r1', 'r3']);
grid.setFilter('gam');
assert.deepEqual(Array.from(grid.visibleRows(), r => r.id), ['r3']);
grid.setFilter('');

grid.reorderColumn(0, 1);
assert.deepEqual(Array.from(grid.getColumns()), ['count', 'name']);

grid.setChecked(['r1']);
assert.deepEqual(Array.from(grid.getChecked()), ['r1']);
grid.invertChecked();
assert.deepEqual(Array.from(grid.getChecked()).sort(), ['r2', 'r3']);
assert.equal(grid.undo(), true);
assert.deepEqual(Array.from(grid.getChecked()), ['r1']);

// Ctrl+A selects all visible rows, Delete invokes onDeleteKey with highlighted scope.
grid.root.dispatch('keydown', { ctrlKey: true, key: 'a', preventDefault() {} });
assert.equal(grid.getHighlighted().size, 3);
grid.root.dispatch('keydown', { key: 'Delete', preventDefault() {} });
assert.deepEqual(Array.from(deletedTargets).sort(), ['r1', 'r2', 'r3']);

console.log('Shared compact grid sort/filter/reorder/invert/undo/Ctrl+A/Delete PASS');

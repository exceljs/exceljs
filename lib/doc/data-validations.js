const colCache = require('../utils/col-cache');
const Range = require('./range');

// Keep short ranges in the usual address map for constant-time lookups.
const MIN_RANGE_SIZE = 1024;

// Remove just the intersection with a later rule, leaving at most four
// rectangles with the original validation.
function exclude(ranges, cut) {
  for (let i = ranges.length - 1; i >= 0; i--) {
    const {range, validation} = ranges[i];
    if (!range.intersects(cut)) continue;
    ranges.splice(i, 1);
    const keep = (top, left, bottom, right) => {
      ranges.push({range: new Range(top, left, bottom, right), validation});
    };
    const left = Math.max(range.left, cut.left);
    const right = Math.min(range.right, cut.right);
    if (range.left < left) keep(range.top, range.left, range.bottom, left - 1);
    if (range.right > right) keep(range.top, right + 1, range.bottom, range.right);
    if (range.top < cut.top) keep(range.top, left, cut.top - 1, right);
    if (range.bottom > cut.bottom) keep(cut.bottom + 1, left, range.bottom, right);
    // The remaining rectangles are disjoint.
    if (cut.count === 1) return;
  }
}

class DataValidations {
  constructor(model) {
    this.model = model || {};
  }

  set model(value) {
    this._model = value;
    this._ranges = [];
    this._index = null;
  }

  get model() {
    if (this._ranges.length) {
      // Replay in document order. Once exposed, the mutable cell map is the
      // only source of truth, including for subsequent writes.
      const model = {};
      this._ranges.forEach(({before, range, validation}) => {
        Object.assign(model, before);
        range.forEachAddress(address => {
          model[address] = validation;
        });
      });
      this.model = Object.assign(model, this._model);
    }
    return this._model;
  }

  get xlsxModel() {
    if (!this._ranges.length) return this._model;
    const cells = {};
    const ranges = [];
    this._ranges.forEach(({before, range, validation}) => {
      Object.assign(cells, before);
      exclude(ranges, range);
      ranges.push({range, validation});
    });
    Object.assign(cells, this._model);
    // A later rectangle can supersede an explicit cell, or a later cell can
    // override a rectangle. Only the latter requires cutting a hole.
    const cuts = [];
    Object.keys(cells).forEach(address => {
      if (address.includes(':')) {
        if (cells[address] !== undefined) exclude(ranges, new Range(address));
        return;
      }
      const cell = colCache.decodeAddress(address);
      const covering = this._rangesForColumn(cell.col).find(item => item.range.containsEx(cell));
      if (covering) {
        if (this.find(address, cell) === covering.validation) delete cells[address];
        else cuts.push(new Range(address));
      }
    });
    // Cutting in column order keeps adjacent columns intact and leaves the
    // next fragment to process at the end of the list.
    cuts.sort((a, b) => a.left - b.left || a.top - b.top).forEach(cell => exclude(ranges, cell));
    ranges.forEach(({range, validation}) => {
      cells[range.range] = validation;
    });
    return cells;
  }

  addRange(range, validation) {
    if (range.count < MIN_RANGE_SIZE) {
      range.forEachAddress(address => this.add(address, validation));
    } else {
      // Keep the cells preceding each rectangle together. Later assignments
      // take precedence even when a single sqref mixes cells and rectangles.
      const addresses = Object.keys(this._model);
      const before = addresses.length ? this._model : undefined;
      const columns = before && new Set(addresses.map(address => colCache.decodeAddress(address).col));
      this._ranges.push({before, columns, range, validation});
      this._index = null;
      this._model = {};
    }
  }

  add(address, validation) {
    return (this._model[address] = validation);
  }

  _rangesForColumn(col) {
    // Keep the index proportional to the number of rules even when a range
    // spans every column. Unindexed columns use the same newest-first list.
    if (!this._index) {
      this._index = {all: this._ranges.slice().reverse(), byColumn: {}, remaining: this._ranges.length * 2};
    }
    const {all, byColumn} = this._index;
    if (!byColumn[col] && this._index.remaining > 0) {
      byColumn[col] = all.filter(
        ({range, columns}) => (col >= range.left && col <= range.right) || (columns && columns.has(col))
      );
      this._index.remaining -= byColumn[col].length;
    }
    return byColumn[col] || all;
  }

  find(address, location) {
    if (!this._ranges.length || Object.prototype.hasOwnProperty.call(this._model, address)) {
      return this._model[address];
    }
    const cell = location || colCache.decodeAddress(address);
    for (const {range, validation, before} of this._rangesForColumn(cell.col)) {
      if (cell.address === address && range.containsEx(cell)) return validation;
      if (before && Object.prototype.hasOwnProperty.call(before, address)) return before[address];
    }
    return undefined;
  }

  remove(address) {
    this.add(address, undefined);
  }
}

module.exports = DataValidations;

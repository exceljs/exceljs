'use strict';

const _ = require('../utils/under-dash');
const colCache = require('../utils/col-cache');
const CellMatrix = require('../utils/cell-matrix');
const Range = require('./range');

const rangeRegexp = /[$](\w+)[$](\d+)(:[$](\w+)[$](\d+))?/;

class DefinedNames {
  constructor() {
    this.matrixMap = Object.create(null);
    this.localMatrixMaps = new Map();
  }

  _eachMatrix(callback) {
    _.each(this.matrixMap, callback);
    this.localMatrixMaps.forEach((map, localSheetId) => {
      _.each(map, (matrix, name) => callback(matrix, name, localSheetId));
    });
  }

  removeWorksheet(index) {
    // localSheetId is the zero-based position in workbook order, not the worksheet id.
    if (index < 0 || !this.localMatrixMaps.size) {
      return;
    }
    const remaining = new Map();
    this.localMatrixMaps.forEach((map, id) => {
      if (id !== index) {
        remaining.set(id > index ? id - 1 : id, map);
      }
    });
    this.localMatrixMaps = remaining;
  }

  getMatrix(name) {
    const matrix = this.matrixMap[name] || (this.matrixMap[name] = new CellMatrix());
    return matrix;
  }

  // add a name to a cell. locStr in the form SheetName!$col$row or SheetName!$c1$r1:$c2:$r2
  add(locStr, name) {
    const location = colCache.decodeEx(locStr);
    this.addEx(location, name);
  }

  addEx(location, name) {
    const matrix = this.getMatrix(name);
    if (location.top) {
      for (let col = location.left; col <= location.right; col++) {
        for (let row = location.top; row <= location.bottom; row++) {
          const address = {
            sheetName: location.sheetName,
            address: colCache.n2l(col) + row,
            row,
            col,
          };

          matrix.addCellEx(address);
        }
      }
    } else {
      matrix.addCellEx(location);
    }
  }

  remove(locStr, name) {
    const location = colCache.decodeEx(locStr);
    this.removeEx(location, name);
  }

  removeEx(location, name) {
    const remove = map => {
      if (map[name]) {
        map[name].removeCellEx(location);
      }
    };
    remove(this.matrixMap);
    this.localMatrixMaps.forEach(remove);
  }

  removeAllNames(location) {
    this._eachMatrix(matrix => {
      matrix.removeCellEx(location);
    });
  }

  forEach(callback) {
    this._eachMatrix((matrix, name) => {
      matrix.forEach(cell => {
        callback(name, cell);
      });
    });
  }

  // get all the names of a cell
  getNames(addressStr) {
    return this.getNamesEx(colCache.decodeEx(addressStr));
  }

  getNamesEx(address) {
    const names = new Set();
    this._eachMatrix((matrix, name) => {
      if (matrix.findCellEx(address)) {
        names.add(name);
      }
    });
    return Array.from(names);
  }

  _explore(matrix, cell) {
    cell.mark = false;
    const {sheetName} = cell;

    const range = new Range(cell.row, cell.col, cell.row, cell.col, sheetName);
    let x;
    let y;

    // grow vertical - only one col to worry about
    function vGrow(yy, edge) {
      const c = matrix.findCellAt(sheetName, yy, cell.col);
      if (!c || !c.mark) {
        return false;
      }
      range[edge] = yy;
      c.mark = false;
      return true;
    }
    for (y = cell.row - 1; vGrow(y, 'top'); y--);
    for (y = cell.row + 1; vGrow(y, 'bottom'); y++);

    // grow horizontal - ensure all rows can grow
    function hGrow(xx, edge) {
      const cells = [];
      for (y = range.top; y <= range.bottom; y++) {
        const c = matrix.findCellAt(sheetName, y, xx);
        if (c && c.mark) {
          cells.push(c);
        } else {
          return false;
        }
      }
      range[edge] = xx;
      for (let i = 0; i < cells.length; i++) {
        cells[i].mark = false;
      }
      return true;
    }
    for (x = cell.col - 1; hGrow(x, 'left'); x--);
    for (x = cell.col + 1; hGrow(x, 'right'); x++);

    return range;
  }

  getRanges(name, matrix) {
    matrix = matrix || this.matrixMap[name];

    if (!matrix) {
      return {name, ranges: []};
    }

    // mark and sweep!
    matrix.forEach(cell => {
      cell.mark = true;
    });
    const ranges = matrix
      .map(cell => cell.mark && this._explore(matrix, cell))
      .filter(Boolean)
      .map(range => range.$shortRange);

    return {
      name,
      ranges,
    };
  }

  normaliseMatrix(matrix, sheetName) {
    // some of the cells might have shifted on specified sheet
    // need to reassign rows, cols
    matrix.forEachInSheet(sheetName, (cell, row, col) => {
      if (cell) {
        if (cell.row !== row || cell.col !== col) {
          cell.row = row;
          cell.col = col;
          cell.address = colCache.n2l(col) + row;
        }
      }
    });
  }

  spliceRows(sheetName, start, numDelete, numInsert) {
    this._eachMatrix(matrix => {
      matrix.spliceRows(sheetName, start, numDelete, numInsert);
      this.normaliseMatrix(matrix, sheetName);
    });
  }

  spliceColumns(sheetName, start, numDelete, numInsert) {
    this._eachMatrix(matrix => {
      matrix.spliceColumns(sheetName, start, numDelete, numInsert);
      this.normaliseMatrix(matrix, sheetName);
    });
  }

  get model() {
    const names = [];
    this._eachMatrix((matrix, name, localSheetId) => {
      const entry = this.getRanges(name, matrix);
      if (entry.ranges.length) {
        if (localSheetId !== undefined) {
          entry.localSheetId = localSheetId;
        }
        names.push(entry);
      }
    });
    return names;
  }

  set model(value) {
    this.matrixMap = Object.create(null);
    this.localMatrixMaps.clear();
    value.forEach(({name, ranges, localSheetId}) => {
      // Scope belongs to the name, even when it refers to a different sheet.
      let map = this.matrixMap;
      if (localSheetId !== undefined) {
        if (!this.localMatrixMaps.has(localSheetId)) {
          this.localMatrixMaps.set(localSheetId, Object.create(null));
        }
        map = this.localMatrixMaps.get(localSheetId);
      }
      const matrix = (map[name] = new CellMatrix());
      ranges.forEach(rangeStr => {
        if (rangeRegexp.test(rangeStr.split('!').pop() || '')) {
          matrix.addCell(rangeStr);
        }
      });
    });
  }
}

module.exports = DefinedNames;

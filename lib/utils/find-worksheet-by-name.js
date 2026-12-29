'use strict';

module.exports = function findWorksheetByName(worksheets, name, options) {
  const match = worksheets.find(sheet => sheet && sheet.name === name);
  if (match || !options || !options.caseInsensitive) {
    return match;
  }

  const lowerName = name.toLowerCase();
  return worksheets.find(sheet => sheet && sheet.name.toLowerCase() === lowerName);
};

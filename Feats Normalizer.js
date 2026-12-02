// ============================================================
// PF1e Character Database — Feat Normalizer
// ============================================================
// Reads comma-separated feats and skills from the main sheet,
// parses them into normalized tables on separate sheets.
//
// CONVENTIONS EXPECTED:
//   Feats field:  "Power Attack, Cleave, Weapon Focus (longsword) [bonus], Toughness"
//                  [bonus] tag is optional, marks class bonus feats
// ============================================================


// ============================================================
// FEATS PARSER
// ============================================================

function parseFeats() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var main = ss.getSheetByName(CONFIG.mainSheet);
  if (!main) throw new Error('Sheet "' + CONFIG.mainSheet + '" not found');

  var data = main.getDataRange().getValues();
  var headers = data[CONFIG.headerRow - 1];

  var col = findColumns(headers, {
    char:   CONFIG.charNameKey,
    feats:  CONFIG.featsKey,
    level:  CONFIG.levelKey,
    class1: CONFIG.classKeys[0],
    class2: CONFIG.classKeys[1],
    class3: CONFIG.classKeys[2],
    classFeatures:     CONFIG.classFeatures,
    specialAbilities:  CONFIG.specialAbilities,
  });

  var history = readFeatLevelHistory(ss);
  var saved = new Map();
  var featSheet = ss.getSheetByName(CONFIG.featsSheet);
  if (featSheet && featSheet.getLastRow() > 1) {
    var existingData = featSheet.getDataRange().getValues();
    var existingHeaders = existingData[0];
    var existing = findColumns(existingHeaders, {
      character: 'character', type: 'type', name: 'name', source: 'source',
      level: 'level', note: 'gm_notes',
    });
    var generatedCol = existingHeaders.indexOf('generated_level');
    var overrideCol = existingHeaders.indexOf('level_override');
    for (var r = 1; r < existingData.length; r++) {
      var previous = existingData[r];
      var generated = previous[generatedCol];
      var override = previous[overrideCol] || '';
      if (generated !== undefined && generated !== '' &&
          previous[existing.level] !== (override || generated)) {
        override = previous[existing.level];
      }
      var key = featEntryKey(previous[existing.character], previous[existing.type],
                            previous[existing.name], previous[existing.source]);
      saved.set(key, { note: previous[existing.note], override: override });
    }
  }

  var rows = [];
  rows.push([
    'character', 'level', 'classes',
    'type', 'name', 'source', 'gm_notes', 'generated_level', 'level_override'
  ]);

  for (var i = CONFIG.dataStartRow - 1; i < data.length; i++) {
    var charName = data[i][col.char];
    var level = history.startLevels.get(charName) || data[i][col.level];
    if (!charName || charName === '') continue;

    var classes = [data[i][col.class1], data[i][col.class2], data[i][col.class3]]
      .filter(function(c) { return c && c !== ''; })
      .join(' / ');

    // --- Parse feats ---
    var featsRaw = String(data[i][col.feats] || '');
    if (featsRaw.trim() !== '') {
      parseEntries(rows, saved, history, charName, level, classes, featsRaw, 'feat');
    }

    // --- Parse class features ---
    var cfRaw = String(data[i][col.classFeatures] || '');
    if (cfRaw.trim() !== '') {
      parseEntries(rows, saved, history, charName, level, classes, cfRaw, 'class feature');
    }

    // --- Parse special abilities ---
    var saRaw = String(data[i][col.specialAbilities] || '');
    if (saRaw.trim() !== '') {
      parseEntries(rows, saved, history, charName, level, classes, saRaw, 'special ability');
    }
  }

  writeFeatSheet(ss, CONFIG.featsSheet, rows, '4A0E4E');
}


function featItems(rawStr) {
  return String(rawStr || '').split(',').map(function(entry) {
    var text = entry.trim();
    var tag = text.match(/\[([^\]]+)\]/);
    return {
      name: text.replace(/\s*\[[^\]]+\]/, '').trim(),
      source: tag ? tag[1].toLowerCase().trim() : '',
    };
  }).filter(function(item) { return item.name !== ''; });
}

function featEntryKey(character, type, name, source) {
  return JSON.stringify([character, type, name, source].map(function(value) {
    return String(value).trim().toLowerCase();
  }));
}

function readFeatLevelHistory(ss) {
  var history = { startLevels: new Map(), acquiredLevels: new Map() };
  var sheet = ss.getSheetByName('LevelUp Log');
  if (!sheet) return history;
  var fieldTypes = new Map([
    ['feats', 'feat'], ['classFeatures', 'class feature'], ['specialAbil', 'special ability'],
  ]);
  var rows = sheet.getDataRange().getValues().slice(1);
  rows.sort(function(a, b) { return a[LOG.newLevel - 1] - b[LOG.newLevel - 1]; });
  rows.forEach(function(row) {
    var character = row[LOG.character - 1];
    var field = row[LOG.field - 1];
    var previous = row[LOG.oldValue - 1];
    var level = Number(row[LOG.newLevel - 1]);
    if (!character || !Number.isInteger(level) || level < 1) return;

    if (field === 'input_lvl' && !history.startLevels.has(character)) {
      history.startLevels.set(character, Number(previous) || Math.max(1, level - 1));
    }
    var type = fieldTypes.get(field);
    if (!type) return;
    var keys = function(value) {
      return featItems(value).map(function(item) {
        return featEntryKey(character, type, item.name, item.source);
      });
    };
    var before = new Set(keys(previous));
    var after = new Set(keys(row[LOG.newValue - 1]));
    before.forEach(function(key) {
      if (!after.has(key)) history.acquiredLevels.delete(key);
    });
    after.forEach(function(key) {
      if (!before.has(key)) history.acquiredLevels.set(key, level);
    });
  });
  return history;
}

function parseEntries(rows, saved, history, charName, startLevel, classes, rawStr, type) {
  var initialLevel = Number(startLevel) === 1 ? 1 : '≤' + startLevel;
  var items = featItems(rawStr);
  for (var j = 0; j < items.length; j++) {
    var item = items[j];
    var key = featEntryKey(charName, type, item.name, item.source);
    var previous = saved.get(key) || { note: '', override: '' };
    var generated = history.acquiredLevels.get(key) || initialLevel;
    rows.push([charName, previous.override || generated, classes, type, item.name,
               item.source, previous.note, generated, previous.override]);
  }
}

// ============================================================
// HELPERS
// ============================================================

function findColumns(headers, keyMap) {
  var result = {};
  for (var k in keyMap) {
    var idx = headers.indexOf(keyMap[k]);
    if (idx === -1) throw new Error('Column "' + keyMap[k] + '" not found in header row');
    result[k] = idx;
  }
  return result;
}

function writeFeatSheet(ss, sheetName, rows, tabColor) {
  var sheet = ss.getSheetByName(sheetName);
  if (sheet) {
    var existingFilter = sheet.getFilter();
    if (existingFilter) existingFilter.remove();
    sheet.clear();
  } else {
    sheet = ss.insertSheet(sheetName);
  }

  if (rows.length === 0) return;

  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);

  // Format header
  var headerRange = sheet.getRange(1, 1, 1, rows[0].length);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#1B1B2F');
  headerRange.setFontColor('#FFFFFF');
  headerRange.setHorizontalAlignment('center');

  // Alternate row colors, then highlight editable columns.
  for (var r = 2; r <= rows.length; r++) {
    var bg = (r % 2 === 0) ? '#F3E5F5' : '#FFFFFF';
    sheet.getRange(r, 1, 1, 6).setBackground(bg);
  }
  if (rows.length > 1) {
    sheet.getRangeList(['B2:B' + rows.length, 'G2:G' + rows.length]).setBackground('#FFF9E6');
  }

  // Column widths
  for (var c = 1; c <= rows[0].length; c++) {
    sheet.autoResizeColumn(c);
    var width = sheet.getColumnWidth(c);
    sheet.setColumnWidth(c, width + 30);
  }
  sheet.setColumnWidth(7, 250);
  headerRange.getCell(1, 2).setNote('Enter the acquisition level, for example 3 or ≤8. Clear the cell and refresh Feats to restore the automatic value.');
  sheet.hideColumns(8, 2);

  if (rows.length > 1) {
    sheet.getRange(1, 1, rows.length, rows[0].length).createFilter();
  }

  sheet.setTabColor('#' + tabColor);
  sheet.setFrozenRows(1);
}

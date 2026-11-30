/** Read-only, conservative dependency audit for the manual removal of Payments B.
 * Input is Google Sheets API metadata, including formula-only grid data.
 * Reports locations/names only; formulas and cell contents never leave this helper.
 */
function paymentsRepairDependencies_(book,targetSheetId) {
  if (!book || !Array.isArray(book.sheets)) throw new Error('Missing spreadsheet dependency metadata.');
  var sheets = Object.create(null), target = null, result = [], seen = Object.create(null);
  book.sheets.forEach(function(sheet) {
    var properties = sheet.properties || {};
    if (properties.sheetId !== undefined) sheets[String(properties.sheetId)] = String(properties.title || '');
    if (properties.sheetId === targetSheetId) target = properties;
  });
  if (!target) throw new Error('Payments source is missing from dependency metadata.');
  var title = String(target.title || 'Payments');
  function escaped(value) { return value.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'); }
  var reference = new RegExp("(?:'"+escaped(title.replace(/'/g,"''"))+"'|(?:^|[^A-Za-z0-9_'])"+escaped(title)+")\\s*!",'i');
  var dynamic = /\b(?:INDIRECT|OFFSET|QUERY|IMPORTRANGE|ADDRESS|INDEX|COLUMN|COLUMNS)\s*\(/i;
  function add(kind,sheet,cell,name) {
    var item = {kind:kind,sheet:String(sheet || '')};
    if (cell) item.cell = cell;
    if (name) item.name = String(name);
    var key = JSON.stringify(item);
    if (!seen[key]) { seen[key] = true; result.push(item); }
  }
  function address(row,column) {
    var letters = '';
    for (var n=column+1;n>0;n=Math.floor((n-1)/26)) letters = String.fromCharCode(65+(n-1)%26)+letters;
    return letters+(row+1);
  }
  function formula(value,localId,kind,cell,name) {
    if (typeof value === 'string' && (localId === targetSheetId || reference.test(value) || dynamic.test(value))) {
      add(kind,sheets[String(localId)],cell,name);
    }
  }
  var bounds = ['startRowIndex','endRowIndex','startColumnIndex','endColumnIndex'];
  var rangeKeys = {range:1,ranges:1,source:1,sources:1,gridRange:1,dataRange:1,filterRange:1,destination:1};
  function walk(value,localId,kind,cell,name,key,customFormula) {
    if (Array.isArray(value)) {
      value.forEach(function(child) { walk(child,localId,kind,cell,name,key,customFormula); });
      return;
    }
    if (!value || typeof value !== 'object') return;
    customFormula = customFormula || value.type === 'CUSTOM_FORMULA';
    var keys = Object.keys(value), hasBounds = bounds.some(function(field) {
      return Object.prototype.hasOwnProperty.call(value,field);
    });
    var plainRange = rangeKeys[key] && keys.every(function(field) { return field === 'sheetId' || bounds.indexOf(field) >= 0; });
    if (hasBounds || plainRange) {
      var rangeId = value.sheetId === undefined ? localId : value.sheetId;
      var start = value.startColumnIndex === undefined ? 0 : value.startColumnIndex;
      var end = value.endColumnIndex === undefined ? Infinity : value.endColumnIndex;
      if (rangeId === targetSheetId && start <= 1 && end > 1) add(kind,sheets[String(localId)] || title,cell,name);
    }
    // Developer metadata uses DimensionRange, not GridRange column indexes.
    if (value.dimension === 'COLUMNS') {
      var dimensionId = value.sheetId === undefined ? localId : value.sheetId;
      var dimensionStart = value.startIndex === undefined ? 0 : value.startIndex;
      var dimensionEnd = value.endIndex === undefined ? Infinity : value.endIndex;
      if (dimensionId === targetSheetId && dimensionStart <= 1 && dimensionEnd > 1) {
        add(kind,sheets[String(localId)] || title,cell,name);
      }
    }
    keys.forEach(function(field) {
      var child = value[field];
      if (typeof child === 'string' && (field === 'formulaValue' || field === 'formula' || field === 'customFormula' ||
          (field === 'userEnteredValue' && (customFormula || child.charAt(0) === '=')))) formula(child,localId,kind,cell,name);
      else if (child && typeof child === 'object') walk(child,localId,kind,cell,name,field,customFormula);
    });
  }
  (book.namedRanges || []).forEach(function(named) {
    var local = named.range && named.range.sheetId;
    walk(named.range,local,'namedRange',null,named.name,'range');
  });
  (book.developerMetadata || []).forEach(function(metadata) {
    walk(metadata,null,'developerMetadata',null,null,null);
  });
  var groups = {basicFilter:'filter',filterViews:'filterView',protectedRanges:'protection',merges:'merge',
    conditionalFormats:'conditionalFormat',charts:'chart',slicers:'slicer',bandedRanges:'bandedRange',tables:'table',
    developerMetadata:'developerMetadata'};
  book.sheets.forEach(function(sheet) {
    var local = (sheet.properties || {}).sheetId;
    Object.keys(groups).forEach(function(field) {
      var entries = sheet[field];
      if (!entries) return;
      (Array.isArray(entries) ? entries : [entries]).forEach(function(entry) {
        walk(entry,local,groups[field],null,entry.name,null);
      });
    });
    (sheet.data || []).forEach(function(grid) {
      (grid.rowData || []).forEach(function(row,rowOffset) {
        (row.values || []).forEach(function(cell,columnOffset) {
          var at = address((grid.startRow || 0)+rowOffset,(grid.startColumn || 0)+columnOffset);
          if (cell.userEnteredValue && typeof cell.userEnteredValue.formulaValue === 'string') {
            formula(cell.userEnteredValue.formulaValue,local,'formula',at);
          }
          if (cell.pivotTable) walk(cell.pivotTable,local,'pivot',at,null,null);
          if (cell.dataValidation) walk(cell.dataValidation,local,'validation',at,null,null);
          // Computed connected-source cells may depend on objects outside this workbook.
          if (cell.dataSourceFormula) add('dataSourceFormula',sheets[String(local)],at);
        });
      });
    });
  });
  return result;
}

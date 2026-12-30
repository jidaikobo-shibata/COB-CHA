/** Render a single settings snapshot with the sidebar. */
function getControlPanelSettings() {
  return {
    lang: getProp('lang'),
    type: getProp('type'),
    level: getProp('level'),
    mark: getProp('mark')[0] === 'NT' ? 'tf' : 'ox',
    criteriaNameSet: getProp('criteriaNameSet'),
    icl: getLangSet('iclList') || {},
    version: getVersion()
  };
}

/**
 * Config sheet for COB-CHA
 */

/**
 * generate Config Sheet
 * @param String lang
 * @param String testType
 * @param String level
 * @param String mark
 * @param String criteriaNameSet
 * @param Bool force
 * @return String
 */
function generateConfigSheet(lang, testType, level, mark, criteriaNameSet, force) {
  criteriaNameSet = criteriaNameSet === 'jis2016-ja' ? 'jis2016-ja' : 'wcag-ja';
  var defaults = [
    [getUiLang('lang-using', "Lang"), lang],
    [getUiLang('standard-using', "Type"), testType],
    [getUiLang('level', "Level"), level],
    [getUiLang('symbol-using', "Mark Type"), mark],
    [getUiLang('additional-criteria', "Additional Criteria"), ""],
    [getUiLang('criteria-name-set', "Success Criterion Names"), criteriaNameSet]
  ];
  var placeholder = capturePlaceholder_(getSpreadSheet());
  var msgOrSheetObj = generateSheetIfNotExists(gConfigSheetName, defaults);

  var sheet = getSheetIfExists(gConfigSheetName);
  sheet.setColumnWidth(1, 100);

  if (force !== true && typeof msgOrSheetObj == "string") {
    var msg = getUiLang('force-update-config', 'Config Sheet is alreadt exists. Update config?');
    if(showConfirm(msg) != "OK") return getUiLang('canceled', 'canceled');
    sheet.getRange(1, 2, 4, 1).setValues([[lang], [testType], [level], [mark]]);
    sheet.getRange(6, 2).setValue(criteriaNameSet);
    return getUiLang('target-sheet-updated', "Update Target Sheet (%s).").replace('%s', gConfigSheetName);
  }

  if (typeof msgOrSheetObj !== 'string') removePlaceholder_(placeholder);
  return getUiLang('target-sheet-generated', "Generate Target Sheet (%s).").replace('%s', gConfigSheetName);
}

/**
 * open dialog Additional Criteria
 * @param String lang
 * @param String testType
 * @param String level
 * @param String mark
 * @param String criteriaNameSet
 * @return Void
 */
function openDialogAdditionalCriteria(lang, testType, level, mark, criteriaNameSet) {
  generateConfigSheet(lang, testType, level, mark, criteriaNameSet, true);
  showDialog('ui-additional-criteria', 500, 400, getUiLang('set-additional-criteria', 'Set additional criteria'));
}

/**
 * get Dialog Value Additional Criteria
 * @return Object
 */
function dialogValueAdditionalCriteria() {
  var ret = {};
  ret['lang'] = getProp('lang');
  ret['type'] = getProp('type');
  ret['level'] = getProp('level');
  ret['checked'] = getProp('additional');
  ret['criteria'] = getAllCriteria();
  ret['criteria21'] = gCriteria21;
  ret['criteria22'] = gCriteria22;
  return ret;
}

/**
 * set Additional Criteria
 * @param Array checked
 * @return Void
 */
function setAdditionalCriteria(checked) {
  var sheet = getSheetIfExists(gConfigSheetName);
  if (sheet === false) return getUiLang('no-target-sheet-exists', "Target sheet (%s) is not exists.").replace('%s', gConfigSheetName);
  sheet.getRange(5, 2).setValue(checked);
  showAlert(getUiLang('update-value', 'Update %s').replace('%s', getUiLang('additional-criteria', 'additional criteria')))
}

/**
 * force update Language
 * @param String lang
 * @return Void
 */
function forceUpdateLang(lang) {
  var msg = getUiLang('confirm-control-panel-update', 'Change of language cause reload control panel.');
  if(showConfirm(msg) != "OK") return getProp('lang');
  
  var sheet = getSheetIfExists(gConfigSheetName);
  
  // if sheet exists then update language
  if (sheet !== false) {
    sheet.getRange(1, 2).setValue(lang);
  } else {
    generateConfigSheet(lang, '', '', '', 'wcag-ja', true);
  }
    
  // Discard the previous language cached while building the confirmation.
  delete getProp.vals;
  showControlPanel();
}

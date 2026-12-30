/**
 * URL List sheet for COB-CHA
 */

/**
 * Generate URL List
 * @return String
 */
function generateUrlListSheet() {
  var defaults = [
    [
      "No.",
      "URL",
      "title",
      getUiLang('memo', "Memo"),
      getUiLang('target-lump-edit', "Target for lump edit (o)"),
      getUiLang('video', "Video"),
      getUiLang('time-based', "Time-based"),
      getUiLang('form', "Form"),
      getUiLang('table', "Table"),
      getUiLang('help', "Help"),
      getUiLang('ads', "Ads")
    ]
  ];
  for (var i = 1; i <= 40; i++) {
    defaults.push([i, "",  "",  "",  "",  "",  "",  "",  "",  "",  ""]);
  }
  var placeholder = capturePlaceholder_(getSpreadSheet());
  var msgOrSheetObj = generateSheetIfNotExists(gUrlListSheetName, defaults, "row");
  if (typeof msgOrSheetObj == "string") return msgOrSheetObj;

  msgOrSheetObj.getRange('D:K').setHorizontalAlignment('center');
  setChecklistBorders(
    msgOrSheetObj.getRange(1, 1, defaults.length, defaults[0].length)
  );

  removePlaceholder_(placeholder);
  return getUiLang('target-sheet-generated', "Generate Target Sheet (%s).").replace('%s', gUrlListSheetName);
}

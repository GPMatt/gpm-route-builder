// ─── Code.gs ──────────────────────────────────────────────────────────────
// Web app entry point.

function doGet() {
  const t = HtmlService.createTemplateFromFile('Index');
  // Boot data ships inside the page, so the name picker needs no second round trip.
  // If the Sheet can't be read right now the page still opens and asks again itself.
  let boot = null;
  try { boot = getBootData(); } catch (e) { console.error('doGet boot data: ' + e.message); }
  t.bootJson = JSON.stringify(boot).replace(/</g, '\\u003c');
  return t.evaluate()
    .setTitle('GPM Route Builder')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getBootData() {
  return { techs: getTechList(), today: todayStr_(), mapsApiKey: getConfig_('MapsApiKey') || '', url: ScriptApp.getService().getUrl() };
}

function todayDateStr() {
  return todayStr_();
}

function getMapsApiKey() {
  return getConfig_('MapsApiKey');
}

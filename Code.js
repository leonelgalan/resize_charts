/**
 * @OnlyCurrentDoc  Limits the script to only accessing the current spreadsheet.
 */

const SIDEBAR_TITLE = 'Resize Charts';
const MAX_PIXELS = 10000;

/**
 * Adds a custom menu with items to show the sidebar and dialog.
 *
 * @param {Object} e The event parameter for a simple onOpen trigger.
 */
function onOpen(e) {
  SpreadsheetApp.getUi()
      .createAddonMenu()
      .addItem('Show Sidebar', 'showSidebar')
      .addToUi();
}

/**
 * Runs when the add-on is installed; calls onOpen() to ensure menu creation and
 * any other initializion work is done immediately.
 *
 * @param {Object} e The event parameter for a simple onInstall trigger.
 */
function onInstall(e) {
  onOpen(e);
}

/**
 * Opens a sidebar. The sidebar structure is described in the Sidebar.html
 * project file.
 */
function showSidebar() {
  const ui = HtmlService.createTemplateFromFile('Sidebar')
      .evaluate()
      .setTitle(SIDEBAR_TITLE);
  SpreadsheetApp.getUi().showSidebar(ui);
}

/**
 * Converts a client-supplied size into a whole number of pixels.
 *
 * @param {*} value
 * @param {String} label
 * @return {Number}
 */
function toPixels_(value, label) {
  const pixels = Math.round(Number(value));
  if (!isFinite(pixels) || pixels < 1 || pixels > MAX_PIXELS) {
    throw new Error(label + ' must be between 1 and ' + MAX_PIXELS + ' pixels (got ' + value + ').');
  }
  return pixels;
}

/**
 * Resizes all charts in current sheet
 *
 * @param {Number} width in pixels
 * @param {Number} height in pixels
 * @return {Object} {resized, width, height}
 */
function resizeAllCharts(width, height) {
  const widthPixels = toPixels_(width, 'Width');
  const heightPixels = toPixels_(height, 'Height');
  const sheet = SpreadsheetApp.getActiveSheet();
  const charts = sheet.getCharts();

  if (charts.length === 0) {
    throw new Error('There are no charts in the active sheet "' + sheet.getName() + '".');
  }

  let resized = 0;
  const failures = [];
  for (let i = 0; i < charts.length; i++) {
    try {
      const newChart = charts[i].modify()
          .setOption('width', widthPixels)
          .setOption('height', heightPixels)
          .build();
      sheet.updateChart(newChart);
      resized++;
    } catch (err) {
      console.error('resizeAllCharts: chart ' + (i + 1) + ' failed', err);
      failures.push('chart ' + (i + 1) + ': ' + (err && err.message ? err.message : err));
    }
  }

  if (failures.length > 0) {
    throw new Error('Resized ' + resized + ' of ' + charts.length + ' charts. Failed ' + failures.join('; '));
  }

  return { resized: resized, width: widthPixels, height: heightPixels };
}

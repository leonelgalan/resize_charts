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
  SpreadsheetApp.getUi().createAddonMenu().addItem('Show Sidebar', 'showSidebar').addToUi();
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
  const ui = HtmlService.createTemplateFromFile('Sidebar').evaluate().setTitle(SIDEBAR_TITLE);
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
    throw new Error(
      label + ' must be between 1 and ' + MAX_PIXELS + ' pixels (got ' + value + ').',
    );
  }
  return pixels;
}

/**
 * Lists the charts in the active sheet with a human-readable label.
 *
 * @return {Object[]} Array of {id, label} objects.
 */
function getCharts() {
  const sheet = SpreadsheetApp.getActiveSheet();
  return sheet.getCharts().map(function (chart) {
    return { id: String(chart.getChartId()), label: getChartLabel_(sheet, chart) };
  });
}

/**
 * Builds a label for a chart from its title and anchor cell.
 *
 * @param {Sheet} sheet
 * @param {EmbeddedChart} chart
 * @return {String}
 */
function getChartLabel_(sheet, chart) {
  const info = chart.getContainerInfo();
  const cell = sheet.getRange(info.getAnchorRow(), info.getAnchorColumn()).getA1Notation();
  let title;
  try {
    title = chart.getOptions().get('title');
  } catch (err) {
    title = null;
  }
  return title ? title + ' (' + cell + ')' : 'Chart at ' + cell;
}

/**
 * Resizes the selected charts in the current sheet.
 *
 * @param {Number} width in pixels
 * @param {Number} height in pixels
 * @param {String[]} chartIds Ids of the charts to resize.
 * @return {Object} {resized, width, height}
 */
function resizeCharts(width, height, chartIds) {
  const widthPixels = toPixels_(width, 'Width');
  const heightPixels = toPixels_(height, 'Height');
  const sheet = SpreadsheetApp.getActiveSheet();
  const charts = sheet.getCharts();

  if (charts.length === 0) {
    throw new Error('There are no charts in the active sheet "' + sheet.getName() + '".');
  }
  if (!Array.isArray(chartIds) || chartIds.length === 0) {
    throw new Error('Select at least one chart to resize.');
  }

  const selectedIds = chartIds.map(String);
  const selected = charts.filter(function (chart) {
    return selectedIds.indexOf(String(chart.getChartId())) !== -1;
  });

  if (selected.length === 0) {
    throw new Error(
      'None of the selected charts are in the active sheet "' +
        sheet.getName() +
        '". Refresh the chart list.',
    );
  }

  let resized = 0;
  const failures = [];
  for (let i = 0; i < selected.length; i++) {
    try {
      const newChart = selected[i]
        .modify()
        .setOption('width', widthPixels)
        .setOption('height', heightPixels)
        .build();
      sheet.updateChart(newChart);
      resized++;
    } catch (err) {
      const label = getChartLabel_(sheet, selected[i]);
      console.error('resizeCharts: ' + label + ' failed', err);
      failures.push(label + ': ' + (err && err.message ? err.message : err));
    }
  }

  if (failures.length > 0) {
    throw new Error(
      'Resized ' + resized + ' of ' + selected.length + ' charts. Failed ' + failures.join('; '),
    );
  }

  return { resized: resized, width: widthPixels, height: heightPixels };
}

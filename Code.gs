/***************
 * CREATE DASHBOARD SHEET
 ***************/
function setupDashboard() {
  const ss = SpreadsheetApp.create("Buttery KPI Dashboard");

  const live = ss.insertSheet("Live KPIs");
  const history = ss.insertSheet("History");
  const breakdown = ss.insertSheet("Breakdown");

  ss.deleteSheet(ss.getSheets()[0]);

  PropertiesService.getScriptProperties()
    .setProperty("SHEET_ID", ss.getId());

  Logger.log("Dashboard created: " + ss.getUrl());
}


/***************
 * UPDATE LIVE KPIs
 ***************/
function updateDashboard() {

  const sheetId = PropertiesService.getScriptProperties()
    .getProperty("SHEET_ID");

  const ss = SpreadsheetApp.openById(sheetId);

  const live = ss.getSheetByName("Live KPIs");
  const history = ss.getSheetByName("History");

  live.clear();

  // SAMPLE KPI DATA
  // Replace these with Stripe, GCP, and Firebase API data later
  const mrr = 1250;
  const arr = mrr * 12;
  const subscribers = 62;
  const waitlist = 410;
  const cloudSpend = 87;
  const now = new Date();


  live.getRange(1, 1, 7, 2).setValues([
    ["Metric", "Value"],
    ["MRR", mrr],
    ["ARR", arr],
    ["Active Subscribers", subscribers],
    ["Waitlist Count", waitlist],
    ["Cloud Spend (MTD)", cloudSpend],
    ["Last Updated", now]
  ]);


  if (history.getLastRow() === 0) {
    history.appendRow([
      "Date",
      "MRR",
      "ARR",
      "Subscribers",
      "Waitlist",
      "Cloud Spend"
    ]);
  }


  history.appendRow([
    now,
    mrr,
    arr,
    subscribers,
    waitlist,
    cloudSpend
  ]);
}


/***************
 * SUBSCRIPTION BREAKDOWN
 ***************/
function updateBreakdown() {

  const sheetId = PropertiesService.getScriptProperties()
    .getProperty("SHEET_ID");

  const ss = SpreadsheetApp.openById(sheetId);

  const sheet = ss.getSheetByName("Breakdown");

  sheet.clear();


  sheet.getRange(1, 1, 4, 2).setValues([
    ["Tier", "Subscribers"],
    ["Starter", 35],
    ["Pro", 22],
    ["Team", 5]
  ]);
}


/***************
 * AUTO REFRESH EVERY 6 HOURS
 ***************/
function createTrigger() {

  ScriptApp.newTrigger("updateDashboard")
    .timeBased()
    .everyHours(6)
    .create();

}


/***************
 * RUN EVERYTHING
 ***************/
function runAll() {

  setupDashboard();

  Utilities.sleep(2000);

  updateDashboard();

  updateBreakdown();

  createTrigger();

}

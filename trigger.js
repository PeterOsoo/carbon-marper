function setupTaskTrackerTriggers() {
  // Remove any existing triggers for these functions
  const existingTriggers = ScriptApp.getProjectTriggers();
  for (let t of existingTriggers) {
    const func = t.getHandlerFunction();
    if (func === "addAcknowledgementDropdowns" || func === "applyAcknowledgementColorRules") {
      ScriptApp.deleteTrigger(t);
    }
  }

  // 🔁 Trigger 1: Run every 1 hour to add dropdowns
  ScriptApp.newTrigger("addAcknowledgementDropdowns")
    .timeBased()
    .everyHours(1)
    .create();

  // 🎨 Trigger 2: Run every 1 hour to reapply color formatting
  ScriptApp.newTrigger("applyAcknowledgementColorRules")
    .timeBased()
    .everyHours(1)
    .create();

  SpreadsheetApp.getActive().toast(
    "✅ Task Tracker triggers set:\n• Dropdown updater: every hour\n• Color refresher: every hour",
    "Triggers Created",
    6
  );
}

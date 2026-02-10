/*
 * Expense Tracker — Ribbon command handlers.
 */

/* global Office */

Office.onReady(() => {
  // Office.js is ready
});

/**
 * Shows a notification when the add-in command is executed.
 * @param event {Office.AddinCommands.Event}
 */
function action(event) {
  // Be sure to indicate when the add-in command function is complete.
  event.completed();
}

// Register the function with Office.
Office.actions.associate("action", action);

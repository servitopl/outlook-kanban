// Outlook Kanban – settings
// Paste the "Application (client) ID" from your app registration below (see README.md, step 2).
// While it still says PASTE-YOUR-CLIENT-ID, the board runs in demo mode with sample tasks.
window.KANBAN_CONFIG = {
  clientId: "PASTE-YOUR-CLIENT-ID",
  authority: "https://login.microsoftonline.com/common",

  // Completed tasks older than this many days are hidden from the Done column.
  doneDays: 14,

  // Prefix used for the category that stores a task's custom column (visible in To Do / Outlook).
  categoryPrefix: "Board: "
};

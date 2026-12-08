// Personal Dashboard (web) settings.
// The two IDs come from the "Personal Dashboard" app registration in Microsoft Entra (Kolec Office).
// Both are public identifiers, not passwords: they only tell Microsoft which app is asking to sign you in.
window.CC_CONFIG = {
  clientId: "e6a3b910-cb82-4ea6-8563-ce59c269aacb",
  tenantId: "eb1f7a44-3612-45f9-a0c2-1cd4a0921ed7",
  // The OneDrive folder that holds command-center.js and command-center.css (from the top of your OneDrive).
  appFolder: "/00 - Inbox & System/00.06 - Personal Dashboard/app"
};

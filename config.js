/**
 * Shared Configuration for Easy Contact (Web Admin & Mobile App)
 * -------------------------------------------------------------
 * Update API_URL with your deployed Google Apps Script Web App URL.
 * Both /mobile-app and /web-admin load this single file.
 */
window.APP_CONFIG = {
  // Paste your Google Apps Script Web App URL here (ends with /exec)
  API_URL: "https://script.google.com/macros/s/AKfycbyl8CW8GqQkuyhQgdSfFZFJa-aRygO8YJKxJzUYVIw2Gcsvrz8pelPHfb--krpbplcXxQ/exec",

  // Application title shown in headers
  APP_NAME: "Easy Contact",

  // Default country dialing prefix for 10-digit numbers
  COUNTRY_CODE: "+91",

  // Date marked by Admin (shown as "DB Last Updated on <date>" in Web Admin & Mobile App)
  DB_LAST_UPDATED: "13 Dec 2026",

  // Simple login credentials for the Web Admin portal (/web-admin)
  // Change these before publishing to a public repository if needed
  ADMIN_CREDENTIALS: {
    username: "admin",
    password: "password123"
  }
};

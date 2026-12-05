// Address of the Google Apps Script that talks to the stock take sheet (see README.md).
// While SCRIPT_URL is empty the site runs in demo mode and saves nothing.
// ACCESS_CODE must match "Shop PIN" in the sheet's Settings tab. It is not a secret:
// the site no longer asks staff for a PIN.
window.STOCK_CONFIG = {
  SCRIPT_URL: "https://script.google.com/macros/s/AKfycbx3NfDIJniZ4p1lqT-Z0g2iw3CY9mY63Qdslfllgmf6i7Y51wqZ509r2rjei_7Qf0Y/exec",
  ACCESS_CODE: "open"
};

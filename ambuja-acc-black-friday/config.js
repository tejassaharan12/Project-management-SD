/**
 * Campaign configuration. Edit this file only; no need to touch app.js.
 */
window.CAMPAIGN_CONFIG = {
  // POST endpoint that receives the entry as multipart/form-data.
  // Leave empty to run in demo mode (submission is simulated).
  // Fields sent: name, phone, product, quantity, billNo, bill (file), submittedAt, source
  apiUrl: "",

  // Optional extra headers for the API (e.g. an API key issued for this form).
  apiHeaders: {},

  // Offer end in ISO format with IST offset. Set to "" to hide the countdown.
  offerEndsAt: "2026-11-30T23:59:59+05:30",

  // Upload limits
  maxFileMB: 10,

  // Images larger than this (px, longest side) are resized in the browser before upload.
  // Keeps uploads fast on mobile data. Set 0 to disable.
  resizeMaxPx: 2000,
};

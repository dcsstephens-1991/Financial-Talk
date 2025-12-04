/**
 * Utils.js
 * Shared helper functions for all backend modules.
 */

function norm_(str) {
  return String(str || "")
    .replace(/\u00A0/g, " ")
    .trim()
    .toUpperCase();
}

function a1ToCol_(a) {
  let n = 0;
  a = String(a).toUpperCase();
  for (let i = 0; i < a.length; i++) {
    n = n * 26 + (a.charCodeAt(i) - 64);
  }
  return n;
}

function normalizeKey_(str) {
  if (!str) return "";
  return String(str)
    .replace(/[^a-zA-Z0-9]/g, "")
    .toUpperCase();
}

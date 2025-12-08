/**
 * Utils.js
 * Shared helper functions for all backend modules.
 */

const Utils = {

  norm(str) {
    return String(str || '')
      .replace(/\u00A0/g, ' ')
      .trim()
      .toUpperCase();
  },

  num(v) {
    const n = Number(v);
    return isNaN(n) ? 0 : n;
  },

  parseDate(v) {
    if (!v) return null;
    if (v instanceof Date && !isNaN(v)) return v;

    try {
      const d = new Date(v);
      return isNaN(d.getTime()) ? null : d;
    } catch (e) {
      return null;
    }
  },

  a1ToCol(a) {
    let n = 0;
    a = String(a).toUpperCase();
    for (let i = 0; i < a.length; i++) {
      n = n * 26 + (a.charCodeAt(i) - 64);
    }
    return n;
  },

  colToA1(n) {
    let s = '';
    while (n > 0) {
      let r = (n - 1) % 26;
      s = String.fromCharCode(65 + r) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  },

  normalizeKey(str) {
    if (!str) return '';
    return String(str)
      .trim()
      .replace(/\s+/g, ' ')
      .replace(/[^a-zA-Z0-9]/g, '')
      .toUpperCase();
  }
};

/* =====================================================================
   util.js — допоміжні функції: дата/час, числа, доступ до даних кроків.
   ===================================================================== */
(function (root) {
  'use strict';
  const pad = (n) => String(n).padStart(2, '0');

  // Формат: "ГГ:ХХ ДД.ММ.РРРР" або "ГГ:ХХ ДД.ММ"
  function fmtDT(d, withYear) {
    if (!d) return '';
    const s = `${pad(d.getHours())}:${pad(d.getMinutes())} ${pad(d.getDate())}.${pad(d.getMonth() + 1)}`;
    return withYear ? `${s}.${d.getFullYear()}` : s;
  }

  // Розбір часу. ВИПРАВЛЕНО: якщо рік не вказано — береться рік опорної дати (ОЧ),
  // а якщо дата виходить "в минуле" більш ніж на півроку — це наступний рік
  // (напр. ОЧ 31.12, строк 01.01 → 1 січня наступного року).
  function parseDT(text, ref) {
    if (!text) return null;
    const m = String(text).trim().match(/^(\d{1,2}):(\d{2})\s+(\d{1,2})\.(\d{1,2})(?:\.(\d{4}))?$/);
    if (!m) return null;
    const [, hh, mi, dd, mm, yy] = m.map((x) => (x === undefined ? x : x));
    const H = +hh, M = +mi, D = +dd, Mo = +mm;
    if (H > 23 || M > 59 || D < 1 || D > 31 || Mo < 1 || Mo > 12) return null;
    let year = yy ? +yy : (ref ? ref.getFullYear() : new Date().getFullYear());
    let d = new Date(year, Mo - 1, D, H, M, 0, 0);
    if (d.getDate() !== D) return null; // напр. 31.02
    if (!yy && ref && (ref - d) > 182 * 24 * 3600 * 1000) d = new Date(year + 1, Mo - 1, D, H, M);
    return d;
  }

  const addMin = (d, min) => new Date(d.getTime() + min * 60000);

  function num(v) {
    if (v === null || v === undefined) return NaN;
    const s = String(v).trim().replace(',', '.');
    if (!/^-?\d+(\.\d+)?$/.test(s)) return NaN;
    return parseFloat(s);
  }

  const fmtNum = (x, digits) => {
    const r = Number(x.toFixed(digits == null ? 2 : digits));
    return String(r).replace('.', ',');
  };

  const api = { pad, fmtDT, parseDT, addMin, num, fmtNum };
  root.TLPUtil = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : globalThis);

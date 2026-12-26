/* The logo: a clock with a plaster on it. One drawing for the page, the browser tab and the app icon. */
'use strict';
exports.logo = function (back, round) {
  return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64"' + (round === undefined ? ' aria-hidden="true"' : '') + '>' +
    (back ? '<rect width="64" height="64" rx="' + (round || 0) + '" fill="' + back + '"/>' : '') +
    '<g' + (back ? ' transform="translate(7 7) scale(.78)"' : '') + '><circle cx="32" cy="32" r="27" fill="#fff"/><circle cx="32" cy="32" r="27" fill="none" stroke="#7fd0dc" stroke-width="5"/>' +
    '<path d="M32 16v17l-11 7" fill="none" stroke="#14343b" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/>' +
    '<g transform="rotate(-38 45 46)"><rect x="25" y="37.5" width="40" height="17" rx="8.5" fill="#ff8f66" stroke="#14343b" stroke-width="2.5"/><rect x="37" y="38.8" width="16" height="14.4" fill="#ffd3bf"/>' +
    '<g fill="#14343b"><circle cx="41.5" cy="43.5" r="1.5"/><circle cx="48.5" cy="43.5" r="1.5"/><circle cx="41.5" cy="49" r="1.5"/><circle cx="48.5" cy="49" r="1.5"/></g></g></g></svg>';
};

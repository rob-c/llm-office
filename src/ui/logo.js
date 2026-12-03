// The mark in the pane's header: the small drawing (assets/logo-small.svg) as inline SVG, so
// the header draws itself out of this file and the pane fetches nothing to show its logo.
// There is no xmlns on the <svg> and there must not be one: the HTML parser supplies the
// namespace, and the attribute would put an address into the page that the network contract
// does not account for.
//
// Written by `npm run logo` from the geometry in scripts/icons.mjs: change the numbers there, not this file.

export const LOGO_MARK_SVG = "<svg viewBox=\"0 0 16 16\" width=\"20\" height=\"20\" aria-hidden=\"true\" focusable=\"false\"><defs><linearGradient id=\"pane-mark-tile\" x1=\"0\" y1=\"0\" x2=\"1\" y2=\"1\"><stop offset=\"0\" stop-color=\"#4F46E5\"/><stop offset=\"0.5\" stop-color=\"#7C3AED\"/><stop offset=\"1\" stop-color=\"#C026D3\"/></linearGradient><filter id=\"pane-mark-shadow\" x=\"-30%\" y=\"-30%\" width=\"160%\" height=\"170%\"><feDropShadow dx=\"0\" dy=\"0.4\" stdDeviation=\"0.4\" flood-color=\"#1E1B4B\" flood-opacity=\"0.26\"/></filter></defs><rect width=\"16\" height=\"16\" rx=\"3.5\" fill=\"url(#pane-mark-tile)\"/><path d=\"M4.5 2 H10 L13 5 V9.5 A1.5 1.5 0 0 1 11.5 11 H7.5 L5 13.5 V11 H4.5 A1.5 1.5 0 0 1 3 9.5 V3.5 A1.5 1.5 0 0 1 4.5 2 Z\" fill=\"#FFFFFF\" filter=\"url(#pane-mark-shadow)\"/><path d=\"M10 2 L13 5 H10.5 A0.5 0.5 0 0 1 10 4.5 Z\" fill=\"#C4B5FD\"/><circle cx=\"5\" cy=\"7\" r=\"1.1\" fill=\"#10B981\"/><circle cx=\"8\" cy=\"7\" r=\"1.1\" fill=\"#3B82F6\"/><circle cx=\"11\" cy=\"7\" r=\"1.1\" fill=\"#F59E0B\"/></svg>";

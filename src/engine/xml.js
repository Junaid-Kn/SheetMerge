'use strict';
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');

// xmldom 0.9 compiles a new Unicode regular expression for every closing tag it
// parses (sax.js calls grammar.reg each time), which was about 30% of all compare
// and merge time on large sheets. The expressions only depend on their parts, so
// build each one once. The parser reaches reg through the module object, so
// replacing it there is enough.
(function cacheGrammarRegexes() {
  const grammar = require('@xmldom/xmldom/lib/grammar');
  if (typeof grammar.reg !== 'function' || grammar.reg.sheetmergeCached) return;
  const original = grammar.reg;
  // A tree of maps keyed by each part itself: the grammar's RegExp parts are fixed
  // module constants, so identity is a valid key and no large source string is built.
  const root = new Map();
  const RESULT = Symbol('result');
  const cached = function reg(...parts) {
    let node = root;
    for (const part of parts) {
      let next = node.get(part);
      if (!next) { next = new Map(); node.set(part, next); }
      node = next;
    }
    let expr = node.get(RESULT);
    if (!expr) {
      expr = original.apply(this, parts);
      if (expr.global || expr.sticky) return expr; // stateful: never share
      node.set(RESULT, expr);
    }
    return expr;
  };
  cached.sheetmergeCached = true;
  grammar.reg = cached;
}());

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function parseXml(text) {
  if (/<!DOCTYPE/i.test(text)) throw new Error('This file contains XML that Excel would never write, so it was not opened.');
  return new DOMParser({
    onError: (level, message) => { if (level === 'fatalError') throw new Error(message); },
  }).parseFromString(text.replace(/^﻿/, ''), 'application/xml');
}

/** XML text of a document (with a declaration) or of a single node (`declaration` false). */
function serializeXml(node, declaration = true) {
  const body = new XMLSerializer().serializeToString(node);
  if (!declaration || body.startsWith('<?xml')) return body;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${body}`;
}

/** Direct child elements, optionally filtered by local name. */
function kids(node, name) {
  const out = [];
  for (let c = node.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1 && (!name || c.localName === name)) out.push(c);
  }
  return out;
}

const kid = (node, name) => kids(node, name)[0] || null;
const all = (node, name) => Array.from(node.getElementsByTagNameNS('*', name));

/** Creates an element in the same namespace and prefix style as `parent`. */
function create(parent, name) {
  const doc = parent.ownerDocument;
  const prefix = parent.prefix ? `${parent.prefix}:` : '';
  return doc.createElementNS(parent.namespaceURI, prefix + name);
}

module.exports = {
  NS_MAIN, NS_REL, parseXml, serializeXml, kids, kid, all, create,
};

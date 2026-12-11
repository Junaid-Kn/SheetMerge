'use strict';
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function parseXml(text) {
  if (/<!DOCTYPE/i.test(text)) throw new Error('This file contains XML that Excel would never write, so it was not opened.');
  return new DOMParser({
    onError: (level, message) => { if (level === 'fatalError') throw new Error(message); },
  }).parseFromString(text.replace(/^﻿/, ''), 'application/xml');
}

function serializeXml(doc) {
  const body = new XMLSerializer().serializeToString(doc);
  return body.startsWith('<?xml') ? body : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${body}`;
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

// standard-doc.js - Mazda Document Engine Core
// v1.0.0 | hugedeal-lab/standard-doc-v1
// Depends on: window.AH, window.AL, window.AD
// Exports: window.docInit, window.DocCore

(function(w) {
'use strict';

var VERSION = '1.0.0';

// Paper sizes (px at 96dpi, DXA for DOCX: 1440 = 1 inch)
var PAPER = {
  letter: { w:816, h:1056, mX:96, mY:96, cW:624 },
  a4: { w:794, h:1123, mX:96, mY:96, cW:602 }
};

var PAPER_DXA = {
  letter: { w:12240, h:15840, mX:1440, mY:1440 },
  a4: { w:11906, h:16838, mX:1440, mY:1440 }
};

var _cfg = {}, _tok = {}, _blk = [];

// Token resolution from AH/AL/AD
function _resolve() {
  var AH = w.AH||'#8A2B2B';
  var AL = w.AL||'#DE754C';
  var AD = w.AD||'#101820';
  
  function rgba(h,a){
    var n=parseInt(h.replace('#',''),16);
    return 'rgba('+((n>>16)&255)+','+((n>>8)&255)+','+(n&255)+','+a+')';
  }
  
  _tok = {
    // Text
    title: AD,              // #101820 Midnight Black
    body: '#333333',        // Dark gray body
    muted: '#999999',       // Light gray muted
    // Brand
    accent: AH,             // #8A2B2B Deep Red
    accentLt: AL,           // #DE754C Sunrise Orange
    accentDk: AD,           // #101820 Midnight Black
    // Page
    border: '#CCCCCC',      // Light gray borders
    pageBg: '#FFFFFF',      // White background
    coverBg: '#FFFFFF',     // White cover (not dark)
    // Cover text
    coverTitle: '#101820',  // Black title
    coverSub: '#666666',    // Dark gray subtitle
    coverMuted: '#999999',  // Light gray date/author
    // Callouts
    infoBg: '#EBF4FF',
    infoBdr: '#2B7FD4',
    warnBg: '#FFF3E0',
    warnBdr: AL,            // Sunrise Orange
    successBg: '#E8F5E9',
    successBdr: '#28A745',
    hlBg: rgba(AH,0.1),
    hlBdr: AH,              // Deep Red
    // Table
    tblHdrBg: AH,           // Deep Red
    tblHdrTxt: '#FFFFFF',
    tblAlt: '#F9F9F9',      // Light gray alt row
    // Status
    ok: '#28A745',
    warn: '#E67E00',
    bad: '#C12638'
  };
}

// ToC pre-pass - build table of contents from h1/h2
function _preprocess(raw) {
  var toc = [], pg = 1;
  
  raw.forEach(function(b) {
    if (b.type==='cover') return;
    if (b.type==='toc') { pg++; return; }
    if (b.pageBreakBefore || b.type==='break') pg++;
    if (b.type==='h1') toc.push({level:1, text:b.text, page:pg});
    if (b.type==='h2') toc.push({level:2, text:b.text, page:pg});
  });
  
  return raw.map(function(b,i){
    var o = Object.assign({}, b, {_i:i});
    if (b.type==='toc') o._entries = toc;
    return o;
  });
}

// Entry point
function docInit(opts) {
  _resolve();
  
  _cfg = {
    title: opts.title || 'Document',
    template: opts.template || 'report',
    footer: opts.footer !== undefined ? opts.footer : false,
    paper: opts.paper || 'letter',
    toc: opts.toc !== undefined ? opts.toc : (opts.template==='report'||opts.template==='proposal'),
    noLogo: !!opts.noLogo,
    filename: (opts.filename || ((opts.title||'Document')+'_'+(opts.template||'doc')+'.docx'))
      .replace(/\s+/g,'_').replace(/[^\w\-_.]/g,'')
  };
  
  _blk = _preprocess(w.S || []);
  
  if (w.DocShell && w.DocShell.init) {
    w.DocShell.init(_cfg, _blk, _tok, PAPER[_cfg.paper], PAPER_DXA[_cfg.paper]);
  }
}

// Public API
w.docInit = docInit;
w.DocCore = {
  version: VERSION,
  config: function(){ return _cfg; },
  tokens: function(){ return _tok; },
  blocks: function(){ return _blk; },
  paper: function(){ return PAPER[(_cfg.paper||'letter')]; },
  paperDXA: function(){ return PAPER_DXA[(_cfg.paper||'letter')]; }
};

})(window);
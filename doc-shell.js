// doc-shell.js - Mazda Document Engine Shell
// v1.0.0 | hugedeal-lab/standard-doc-v1
// Depends on: DocCore, DocBlocks, window.docx (IIFE build)
// Exports: window.DocShell

(function(w) {
'use strict';

function init(cfg, blocks, tok, paper, paperDXA) {
  var run = function(){
    _build(cfg, blocks, tok, paper, paperDXA);
  };
  
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', run);
  } else {
    run();
  }
}

// Build DOM
function _build(cfg, blocks, tok, paper, paperDXA) {
  _injectStyles(tok);
  
  document.body.style.cssText = 'margin:0;background:#E0E0E0;font-family:\'Mazda Type\',Arial,sans-serif;';

  // Toolbar
  var toolbar = document.createElement('div');
  toolbar.id = 'doc-toolbar';
  toolbar.style.cssText = [
    'position:sticky;top:0;z-index:100;',
    'background:'+tok.coverBg+';color:'+tok.title+';',
    'display:flex;align-items:center;gap:16px;',
    'padding:12px 24px;box-shadow:0 2px 8px rgba(0,0,0,.15);',
    'border-bottom:1px solid '+tok.border+';'
  ].join('');
  
  toolbar.innerHTML = [
    '<span style="flex:1;font-size:12px;font-weight:700;letter-spacing:.02em;">'+_e(cfg.title)+'</span>',
    '<span style="font-size:10px;color:'+tok.muted+';text-transform:uppercase;letter-spacing:.04em;">'+
    cfg.template+' &middot; '+cfg.paper+'</span>',
    '<button id="doc-dl-btn" style="background:'+tok.accent+';color:#fff;border:none;'+
    'padding:8px 20px;border-radius:3px;font-size:10.5px;font-weight:700;'+
    'cursor:pointer;letter-spacing:.02em;text-transform:uppercase;">',
    '&#8595; Download DOCX</button>'
  ].join('');
  
  document.body.appendChild(toolbar);

  // Viewer
  var viewer = document.createElement('div');
  viewer.id = 'doc-viewer';
  viewer.style.cssText = 'padding:32px 0 80px;display:flex;flex-direction:column;align-items:center;gap:24px;';
  document.body.appendChild(viewer);

  _renderPages(blocks, cfg, tok, paper, viewer);

  var btn = document.getElementById('doc-dl-btn');
  if (btn) {
    btn.addEventListener('click', function(){
      _export(cfg, blocks, tok, paperDXA);
    });
  }
}

// Page rendering
function _renderPages(blocks, cfg, tok, paper, viewer) {
  var pages = [], cur;

  function newPage(isCover) {
    var p = document.createElement('div');
    p.className = 'doc-page'+(isCover?' is-cover':'');
    p.style.cssText = [
      'width:'+paper.w+'px;min-height:'+paper.h+'px;',
      'background:'+tok.pageBg+';',
      'box-shadow:0 3px 16px rgba(0,0,0,.12);',
      'position:relative;flex-shrink:0;box-sizing:border-box;',
      'padding:'+paper.mY+'px '+paper.mX+'px '+(paper.mY+48)+'px;'
    ].join('');
    
    // Footer container
    var ft = document.createElement('div');
    ft.className = 'page-footer';
    ft.style.cssText = [
      'position:absolute;bottom:48px;left:'+paper.mX+'px;right:'+paper.mX+'px;',
      'display:flex;flex-direction:column;align-items:center;'
    ].join('');
    p.appendChild(ft);
    
    viewer.appendChild(p);
    pages.push(p);
    return p;
  }

  blocks.forEach(function(block) {
    if (!w.DocBlocks) return;

    if (block.type==='cover') {
      var cp = newPage(true);
      var wrap = document.createElement('div');
      wrap.innerHTML = w.DocBlocks.renderHTML(block, tok, paper, cfg);
      cp.insertBefore(wrap, cp.querySelector('.page-footer'));
      cur = null;
      return;
    }

    if (!cur || block.pageBreakBefore || block.type==='break') {
      cur = newPage(false);
      if (block.type==='break') return;
    }

    var wrap = document.createElement('div');
    wrap.innerHTML = w.DocBlocks.renderHTML(block, tok, paper, cfg);
    cur.insertBefore(wrap, cur.querySelector('.page-footer'));
  });

  // Stamp footers (Mazda centered format with horizontal rule)
  if (cfg.footer !== false) {
    var total = pages.length;
    pages.forEach(function(pg, i) {
      var ft = pg.querySelector('.page-footer');
      if (!ft) return;
      
      var footerLines = String(cfg.footer||'').split('\n');
      var line1 = footerLines[0] || 'MAZDA MOTOR CORPORATION';
      var line2 = footerLines[1] || 'Confidential';
      
      ft.innerHTML = [
        '<div style="width:100%;height:1px;background:'+tok.border+';margin-bottom:8px;"></div>',
        '<div style="font-size:9px;text-transform:uppercase;letter-spacing:.05em;color:'+tok.body+';text-align:center;line-height:1.4;">'+
        _e(line1)+'</div>',
        '<div style="font-size:9px;color:'+tok.muted+';text-align:center;line-height:1.4;">'+
        _e(line2)+'</div>'
      ].join('');
    });
  }
}

// DOCX Export
function _export(cfg, blocks, tok, paperDXA) {
  if (!w.docx) {
    alert('DOCX library not loaded.');
    return;
  }
  
  var btn = document.getElementById('doc-dl-btn');
  if (btn) {
    btn.textContent = '⏳ Generating…';
    btn.disabled = true;
  }

  try {
    var children = [];
    
    blocks.forEach(function(b){
      if (!w.DocBlocks || !w.DocBlocks.renderDOCX) return;
      var els = w.DocBlocks.renderDOCX(b, tok, paperDXA, cfg);
      if (els) children = children.concat(els);
    });

    var doc = new w.docx.Document({
      creator: 'Mazda Document Engine',
      title: cfg.title,
      styles: _styles(tok),
      sections:[{
        properties:{
          page:{
            size:{
              width: paperDXA.w,
              height: paperDXA.h
            },
            margin:{
              top: paperDXA.mY,
              right: paperDXA.mX,
              bottom: paperDXA.mY,
              left: paperDXA.mX
            }
          }
        },
        footers: cfg.footer !== false ? { default: _mkFooter(cfg, tok) } : {},
        children: children
      }]
    });

    w.docx.Packer.toBlob(doc).then(function(blob){
      var a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = cfg.filename;
      a.click();
      URL.revokeObjectURL(a.href);
      
      if (btn) {
        btn.textContent = '↓ Download DOCX';
        btn.disabled = false;
      }
    }).catch(function(err){
      console.error('Export error:', err);
      if (btn) {
        btn.textContent = '⚠ Export Failed';
        btn.disabled = false;
      }
    });
    
  } catch(err) {
    console.error('Export failed:', err);
    if (btn) {
      btn.textContent = '⚠ Export Failed';
      btn.disabled = false;
    }
  }
}

// Create Mazda-style footer with horizontal rule
function _mkFooter(cfg, tok) {
  var D = w.docx;
  if (!D) return null;
  
  var footerLines = String(cfg.footer||'').split('\n');
  var line1 = footerLines[0] || 'MAZDA MOTOR CORPORATION';
  var line2 = footerLines[1] || 'Confidential';
  
  return new D.Footer({
    children:[
      // Horizontal rule
      new D.Paragraph({
        children:[],
        border:{
          top:{ style:D.BorderStyle.SINGLE, size:4, color:_hex(tok.border), space:1 }
        },
        spacing:{ after:120 }
      }),
      // Line 1: Organization (ALL CAPS)
      new D.Paragraph({
        children:[
          new D.TextRun({
            text: line1,
            size: 18, // 9pt
            font: 'Mazda Type',
            color: _hex(tok.body),
            allCaps: true
          })
        ],
        alignment: D.AlignmentType.CENTER,
        spacing:{ after:40 }
      }),
      // Line 2: Confidentiality (normal case)
      new D.Paragraph({
        children:[
          new D.TextRun({
            text: line2,
            size: 18, // 9pt
            font: 'Mazda Type',
            color: _hex(tok.muted)
          })
        ],
        alignment: D.AlignmentType.CENTER
      })
    ]
  });
}

function _hex(h){ return (h||'').replace('#',''); }
function _e(s){ return String(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }

// Word style definitions (Mazda template)
function _styles(tok) {
  var D = w.docx;
  if (!D) return {};
  
  return {
    default:{
      document:{
        run:{
          font: 'Mazda Type',
          size: 21 // 10.5pt body default
        }
      }
    },
    paragraphStyles:[
      {
        id: 'Heading1',
        name: 'Heading 1',
        basedOn: 'Normal',
        next: 'Normal',
        quickFormat: true,
        run:{
          size: 28, // 14pt
          bold: true,
          font: 'Mazda Type',
          color: _hex(tok.title)
        },
        paragraph:{
          spacing:{ before:320, after:160 },
          outlineLevel: 0
        }
      },
      {
        id: 'Heading2',
        name: 'Heading 2',
        basedOn: 'Normal',
        next: 'Normal',
        quickFormat: true,
        run:{
          size: 21, // 10.5pt
          bold: true,
          font: 'Mazda Type',
          color: _hex(tok.title)
        },
        paragraph:{
          spacing:{ before:240, after:120 },
          outlineLevel: 1
        }
      },
      {
        id: 'Heading3',
        name: 'Heading 3',
        basedOn: 'Normal',
        next: 'Normal',
        quickFormat: true,
        run:{
          size: 21, // 10.5pt
          bold: true,
          italics: true,
          font: 'Mazda Type',
          color: _hex(tok.body)
        },
        paragraph:{
          spacing:{ before:180, after:100 },
          outlineLevel: 2
        }
      }
    ]
  };
}

// Inject CSS for HTML preview
function _injectStyles(tok) {
  var s = document.createElement('style');
  s.textContent = [
    '.doc-page { box-sizing:border-box; }',
    '.doc-page p { margin:0 0 10px; line-height:1.6; }',
    '.doc-page ul, .doc-page ol { margin:4px 0 10px; padding-left:20px; }',
    '.doc-page li { margin-bottom:4px; line-height:1.5; }',
    '.doc-callout { border-radius:0 4px 4px 0; margin:12px 0; padding:12px 16px; }',
    '.doc-table { border-collapse:collapse; width:100%; margin:12px 0; }',
    '.doc-table th { padding:8px 10px; text-align:left; }',
    '.doc-table td { padding:7px 10px; }',
    '.doc-quote { border-left:3px solid '+tok.accent+'; padding:8px 16px; margin:12px 0; }',
    '@media print { #doc-toolbar { display:none; } .doc-page { box-shadow:none; } }'
  ].join('\n');
  document.head.appendChild(s);
}

w.DocShell = { init: init };

})(window);
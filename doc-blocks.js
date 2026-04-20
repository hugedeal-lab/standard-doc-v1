// doc-blocks.js - Mazda Document Engine Block Renderers
// v1.0.0 | hugedeal-lab/standard-doc-v1
// Depends on: window.docx (IIFE), DocCore
// Exports: window.DocBlocks

(function(w) {
'use strict';

function _e(s){ return String(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
function _hex(h){ return (h||'').replace('#',''); }
function _pt(px){ return Math.round(px/96*72*2); } // px → half-points for docx

// ══════════════════════════════════════════════════════
// HTML RENDERERS (Browser Preview)
// ══════════════════════════════════════════════════════

var HTML = {

  cover: function(b, tok, paper) {
    return [
      '<div style="display:flex;flex-direction:column;min-height:'+(paper.h - paper.mY*2 - 40)+'px;">',
      // Logo placeholder upper left
      '<div style="width:120px;height:40px;border:2px dashed '+tok.border+';',
      'display:flex;align-items:center;justify-content:center;font-size:9px;color:'+tok.muted+';margin-bottom:32px;">',
      'Mazda Logo</div>',
      // Content lower third
      '<div style="margin-top:auto;padding-bottom:80px;">',
      '<div style="font-size:14px;font-weight:700;color:'+tok.coverTitle+';line-height:1.3;margin-bottom:12px;">'+_e(b.title)+'</div>',
      b.subtitle ? '<div style="font-size:10.5px;font-weight:700;color:'+tok.coverSub+';margin-bottom:16px;">'+_e(b.subtitle)+'</div>' : '',
      b.author ? '<div style="font-size:9px;color:'+tok.coverMuted+';margin-bottom:4px;">'+_e(b.author)+'</div>' : '',
      b.date ? '<div style="font-size:9px;color:'+tok.coverMuted+';">'+_e(b.date)+'</div>' : '',
      '</div></div>'
    ].join('');
  },

  toc: function(b, tok) {
    if (!b._entries || !b._entries.length) return '';
    
    var rows = b._entries.map(function(e){
      var indent = e.level===2 ? 'padding-left:24px;font-size:10px;' : 'font-size:10.5px;font-weight:700;';
      return '<div style="display:flex;justify-content:space-between;padding:6px 0;'+indent+
        'border-bottom:1px dotted '+tok.border+';color:'+tok.body+';">'+
        '<span>'+_e(e.text)+'</span><span style="color:'+tok.muted+';">'+e.page+'</span></div>';
    }).join('');
    
    return '<div style="margin-bottom:24px;">'+
      '<div style="font-size:14px;font-weight:700;color:'+tok.title+';margin-bottom:16px;'+
      'padding-bottom:8px;border-bottom:2px solid '+tok.accent+';">CONTENTS</div>'+
      rows+'</div>';
  },

  h1: function(b, tok) {
    return '<h1 style="font-size:14px;font-weight:700;font-family:\'Mazda Type\',Arial,sans-serif;'+
      'color:'+tok.title+';margin:24px 0 8px;padding-bottom:6px;border-bottom:2px solid '+tok.accent+';">'+
      _e(b.text)+'</h1>';
  },

  h2: function(b, tok) {
    return '<h2 style="font-size:10.5px;font-weight:700;font-family:\'Mazda Type\',Arial,sans-serif;'+
      'color:'+tok.title+';margin:18px 0 6px;">'+_e(b.text)+'</h2>';
  },

  h3: function(b, tok) {
    return '<h3 style="font-size:10.5px;font-weight:700;font-style:italic;font-family:\'Mazda Type\',Arial,sans-serif;'+
      'color:'+tok.body+';margin:14px 0 5px;">'+_e(b.text)+'</h3>';
  },

  body: function(b, tok) {
    return '<p style="font-size:10.5px;font-family:\'Mazda Type\',Arial,sans-serif;color:'+tok.body+';'+
      'line-height:1.6;margin:0 0 10px;">'+_e(b.text)+'</p>';
  },

  bullets: function(b, tok) {
    var marker = b.style==='dash' ? '–' : b.style==='check' ? '✓' : '•';
    var items = (b.items||[]).map(function(item){
      return '<li style="font-size:10.5px;color:'+tok.body+';line-height:1.5;margin-bottom:4px;">'+
        '<span style="color:'+tok.accent+';margin-right:8px;font-weight:700;">'+marker+'</span>'+_e(item)+'</li>';
    }).join('');
    
    return (b.title ? '<div style="font-size:10.5px;font-weight:700;color:'+tok.title+';margin-bottom:6px;">'+_e(b.title)+'</div>' : '')+
      '<ul style="list-style:none;padding:0;margin:0 0 12px;">'+items+'</ul>';
  },

  numbered: function(b, tok) {
    var items = (b.items||[]).map(function(item, i){
      return '<li style="font-size:10.5px;color:'+tok.body+';line-height:1.5;margin-bottom:4px;display:flex;gap:8px;">'+
        '<span style="color:'+tok.accent+';font-weight:700;min-width:20px;">'+(i+1)+'.</span>'+
        '<span>'+_e(item)+'</span></li>';
    }).join('');
    
    return (b.title ? '<div style="font-size:10.5px;font-weight:700;color:'+tok.title+';margin-bottom:6px;">'+_e(b.title)+'</div>' : '')+
      '<ol style="list-style:none;padding:0;margin:0 0 12px;">'+items+'</ol>';
  },

  callout: function(b, tok) {
    var styles = {
      info: { bg:tok.infoBg, bdr:tok.infoBdr },
      warn: { bg:tok.warnBg, bdr:tok.warnBdr },
      success: { bg:tok.successBg, bdr:tok.successBdr },
      highlight: { bg:tok.hlBg, bdr:tok.hlBdr }
    };
    var s = styles[b.style||'info'] || styles.info;
    
    return '<div class="doc-callout" style="background:'+s.bg+';border-left:4px solid '+s.bdr+';'+
      'border-radius:0 4px 4px 0;margin:12px 0;padding:12px 16px;">'+
      (b.title ? '<div style="font-size:10.5px;font-weight:700;color:'+s.bdr+';margin-bottom:4px;text-transform:uppercase;letter-spacing:.04em;">'+_e(b.title)+'</div>' : '')+
      '<div style="font-size:10.5px;color:'+tok.body+';line-height:1.5;">'+_e(b.text)+'</div>'+
      '</div>';
  },

  table: function(b, tok) {
    var colW = b.colW || [];
    var totalW = colW.reduce(function(a,v){return a+v;}, 0);
    
    var headers = (b.headers||[]).map(function(h, i){
      var w_pct = totalW && colW[i] ? ((colW[i]/totalW)*100).toFixed(1)+'%' : '';
      return '<th style="background:'+tok.tblHdrBg+';color:'+tok.tblHdrTxt+';'+
        'padding:8px 10px;text-align:left;font-size:10.5px;font-weight:700;text-transform:uppercase;letter-spacing:.04em;'+
        (w_pct?'width:'+w_pct+';':'')+
        '">'+_e(h)+'</th>';
    }).join('');
    
    var rows = (b.rows||[]).map(function(row, ri){
      var bg = ri%2===1 ? 'background:'+tok.tblAlt+';' : '';
      var cells = (row||[]).map(function(cell){
        return '<td style="'+bg+'padding:7px 10px;font-size:10.5px;border-bottom:1px solid '+tok.border+';">'+_e(cell)+'</td>';
      }).join('');
      return '<tr>'+cells+'</tr>';
    }).join('');
    
    return (b.title ? '<div style="font-size:10.5px;font-weight:700;color:'+tok.title+';margin:16px 0 8px;">'+_e(b.title)+'</div>' : '')+
      '<table class="doc-table" style="border-collapse:collapse;width:100%;margin:0 0 8px;">'+
      '<thead><tr>'+headers+'</tr></thead><tbody>'+rows+'</tbody></table>'+
      (b.caption ? '<div style="font-size:9px;font-style:italic;color:'+tok.muted+';margin-bottom:12px;">'+_e(b.caption)+'</div>' : '');
  },

  quote: function(b, tok) {
    return '<div class="doc-quote" style="border-left:3px solid '+tok.accent+';padding:8px 16px;margin:12px 0;">'+
      '<div style="font-size:10.5px;font-weight:700;font-style:italic;color:'+tok.title+';line-height:1.5;margin-bottom:6px;">'+
      '&ldquo;'+_e(b.text)+'&rdquo;</div>'+
      (b.attribution ? '<div style="font-size:10.5px;color:'+tok.muted+';">&mdash; '+_e(b.attribution)+'</div>' : '')+
      '</div>';
  },

  figure: function(b, tok) {
    var w_style = b.width==='half' ? 'width:50%;' : 'width:100%;';
    return '<div style="'+w_style+'margin:12px 0;">'+
      '<div style="background:'+tok.border+';display:flex;align-items:center;justify-content:center;'+
      'height:180px;border-radius:3px;color:'+tok.muted+';font-size:10.5px;font-style:italic;">'+
      '[ Image: '+_e(b.alt||b.caption||'Figure')+' ]</div>'+
      (b.caption ? '<div style="font-size:9px;font-style:italic;color:'+tok.muted+';margin-top:6px;text-align:center;">'+_e(b.caption)+'</div>' : '')+
      '</div>';
  },

  twocol: function(b, tok, paper, cfg) {
    var half = Math.floor((paper.cW - 16) / 2);
    
    function renderSide(blocks) {
      return (blocks||[]).map(function(bl){
        return renderHTML(bl, tok, paper, cfg);
      }).join('');
    }
    
    return '<div style="display:flex;gap:16px;margin:12px 0;">'+
      '<div style="width:'+half+'px;">'+renderSide(b.left)+'</div>'+
      '<div style="width:'+half+'px;">'+renderSide(b.right)+'</div>'+
      '</div>';
  },

  signature: function(b, tok) {
    var items = (b.items||[]).map(function(item){
      return '<div style="flex:1;min-width:180px;border-top:1px solid '+tok.border+';padding-top:10px;margin-top:32px;">'+
        '<div style="font-size:10.5px;font-weight:700;color:'+tok.title+';">'+_e(item.name||'')+'</div>'+
        (item.title ? '<div style="font-size:10.5px;color:'+tok.body+';margin-top:2px;">'+_e(item.title)+'</div>' : '')+
        (item.company ? '<div style="font-size:10.5px;color:'+tok.muted+';margin-top:2px;">'+_e(item.company)+'</div>' : '')+
        (item.date ? '<div style="font-size:9px;color:'+tok.muted+';margin-top:2px;">'+_e(item.date)+'</div>' : '')+
        '</div>';
    }).join('');
    
    return '<div style="display:flex;flex-wrap:wrap;gap:24px;">'+items+'</div>';
  },

  appendix: function(b, tok) {
    return '<div style="margin:12px 0;padding:10px 14px;background:'+tok.tblAlt+';border-left:3px solid '+tok.accent+';'+
      'border-radius:0 4px 4px 0;">'+
      '<span style="font-size:10.5px;font-weight:700;color:'+tok.accent+';text-transform:uppercase;letter-spacing:.04em;">'+
      'Appendix '+_e(b.label||'')+': </span>'+
      '<span style="font-size:10.5px;font-weight:700;color:'+tok.title+';">'+_e(b.title||'')+'</span>'+
      '</div>';
  },

  spacer: function(b) {
    var h = b.size==='lg'?32:b.size==='sm'?8:16;
    return '<div style="height:'+h+'px;"></div>';
  },

  'break': function() {
    return '<div style="border-top:1px dashed #ccc;margin:20px 0;padding-top:20px;"></div>';
  },

  chart: function(b, tok) {
    return '<div style="margin:12px 0;">'+
      (b.title ? '<div style="font-size:10.5px;font-weight:700;color:'+tok.title+';margin-bottom:8px;">'+_e(b.title)+'</div>' : '')+
      '<div style="background:'+tok.tblAlt+';height:200px;display:flex;align-items:center;justify-content:center;'+
      'border:1px solid '+tok.border+';border-radius:4px;color:'+tok.muted+';font-size:10.5px;font-style:italic;">'+
      '[ Chart: '+_e(b.chartType||'chart')+' ]</div>'+
      (b.caption ? '<div style="font-size:9px;font-style:italic;color:'+tok.muted+';margin-top:6px;">'+_e(b.caption)+'</div>' : '')+
      '</div>';
  }
};

// ══════════════════════════════════════════════════════
// DOCX RENDERERS (Word Document Export)
// ══════════════════════════════════════════════════════

var DOCX = {

  cover: function(b, tok, pdxa) {
    var D = w.docx;
    if (!D) return [];
    
    return [
      // Logo placeholder (converted to image in production)
      new D.Paragraph({
        children:[
          new D.TextRun({ text:'[Mazda Logo]', size:18, color:'CCCCCC' })
        ],
        spacing:{ after:480 }
      }),
      // Title
      new D.Paragraph({
        children:[
          new D.TextRun({
            text: b.title||'',
            size: 28, // 14pt
            bold: true,
            font: 'Mazda Type',
            color: _hex(tok.coverTitle)
          })
        ],
        spacing:{ after:200 }
      }),
      // Subtitle
      b.subtitle ? new D.Paragraph({
        children:[
          new D.TextRun({
            text: b.subtitle,
            size: 21, // 10.5pt
            bold: true,
            font: 'Mazda Type',
            color: _hex(tok.coverSub)
          })
        ],
        spacing:{ after:200 }
      }) : null,
      // Author
      b.author ? new D.Paragraph({
        children:[
          new D.TextRun({
            text: b.author,
            size: 18, // 9pt
            font: 'Mazda Type',
            color: _hex(tok.coverMuted)
          })
        ],
        spacing:{ after:80 }
      }) : null,
      // Date
      b.date ? new D.Paragraph({
        children:[
          new D.TextRun({
            text: b.date,
            size: 18, // 9pt
            font: 'Mazda Type',
            color: _hex(tok.coverMuted)
          })
        ]
      }) : null,
      // Page break after cover
      new D.Paragraph({
        children:[],
        pageBreakBefore: true
      })
    ].filter(Boolean);
  },

  toc: function(b, tok) {
    var D = w.docx;
    if (!D) return [];
    
    var out = [
      new D.Paragraph({
        children:[
          new D.TextRun({
            text: 'CONTENTS',
            size: 28, // 14pt
            bold: true,
            font: 'Mazda Type',
            color: _hex(tok.title)
          })
        ],
        border:{
          bottom:{ style:D.BorderStyle.SINGLE, size:6, color:_hex(tok.accent), space:4 }
        },
        spacing:{ after:240 }
      })
    ];
    
    (b._entries||[]).forEach(function(e){
      out.push(new D.Paragraph({
        children:[
          new D.TextRun({
            text: e.text,
            size: e.level===1 ? 21 : 20, // 10.5pt / 10pt
            bold: e.level===1,
            font: 'Mazda Type',
            color: _hex(tok.body)
          }),
          new D.TextRun({
            text: '\t'+e.page,
            size: 20,
            font: 'Mazda Type',
            color: _hex(tok.muted)
          })
        ],
        indent: e.level===2 ? { left:360 } : {},
        tabStops:[{ type:D.TabStopType.RIGHT, position:D.TabStopPosition.MAX }],
        spacing:{ after:100 }
      }));
    });
    
    out.push(new D.Paragraph({
      children:[],
      pageBreakBefore: true
    }));
    
    return out;
  },

  h1: function(b, tok) {
    var D = w.docx;
    if (!D) return [];
    
    return [
      new D.Paragraph({
        heading: D.HeadingLevel.HEADING_1,
        children:[
          new D.TextRun({
            text: b.text||'',
            size: 28, // 14pt
            bold: true,
            font: 'Mazda Type',
            color: _hex(tok.title)
          })
        ],
        pageBreakBefore: b.pageBreakBefore || false,
        border:{
          bottom:{ style:D.BorderStyle.SINGLE, size:6, color:_hex(tok.accent), space:4 }
        },
        spacing:{ before:320, after:160 }
      })
    ];
  },

  h2: function(b, tok) {
    var D = w.docx;
    if (!D) return [];
    
    return [
      new D.Paragraph({
        heading: D.HeadingLevel.HEADING_2,
        children:[
          new D.TextRun({
            text: b.text||'',
            size: 21, // 10.5pt
            bold: true,
            font: 'Mazda Type',
            color: _hex(tok.title)
          })
        ],
        spacing:{ before:240, after:120 }
      })
    ];
  },

  h3: function(b, tok) {
    var D = w.docx;
    if (!D) return [];
    
    return [
      new D.Paragraph({
        heading: D.HeadingLevel.HEADING_3,
        children:[
          new D.TextRun({
            text: b.text||'',
            size: 21, // 10.5pt
            bold: true,
            italics: true,
            font: 'Mazda Type',
            color: _hex(tok.body)
          })
        ],
        spacing:{ before:180, after:100 }
      })
    ];
  },

  body: function(b, tok) {
    var D = w.docx;
    if (!D) return [];
    
    return [
      new D.Paragraph({
        children:[
          new D.TextRun({
            text: b.text||'',
            size: 21, // 10.5pt
            font: 'Mazda Type',
            color: _hex(tok.body)
          })
        ],
        spacing:{ after:160 },
        style: 'Normal'
      })
    ];
  },

  bullets: function(b, tok) {
    var D = w.docx;
    if (!D) return [];
    
    var out = [];
    
    if (b.title) {
      out.push(new D.Paragraph({
        children:[
          new D.TextRun({
            text: b.title,
            size: 21, // 10.5pt
            bold: true,
            font: 'Mazda Type',
            color: _hex(tok.title)
          })
        ],
        spacing:{ after:100 }
      }));
    }
    
    (b.items||[]).forEach(function(item){
      out.push(new D.Paragraph({
        children:[
          new D.TextRun({
            text: item,
            size: 21, // 10.5pt
            font: 'Mazda Type',
            color: _hex(tok.body)
          })
        ],
        bullet: { level:0 },
        spacing:{ after:80 }
      }));
    });
    
    return out;
  },

  numbered: function(b, tok) {
    var D = w.docx;
    if (!D) return [];
    
    var out = [];
    
    if (b.title) {
      out.push(new D.Paragraph({
        children:[
          new D.TextRun({
            text: b.title,
            size: 21, // 10.5pt
            bold: true,
            font: 'Mazda Type',
            color: _hex(tok.title)
          })
        ],
        spacing:{ after:100 }
      }));
    }
    
    (b.items||[]).forEach(function(item, i){
      out.push(new D.Paragraph({
        children:[
          new D.TextRun({
            text: (i+1)+'. '+item,
            size: 21, // 10.5pt
            font: 'Mazda Type',
            color: _hex(tok.body)
          })
        ],
        spacing:{ after:80 }
      }));
    });
    
    return out;
  },

  callout: function(b, tok) {
    var D = w.docx;
    if (!D) return [];
    
    var bdrColors = {
      info: '2B7FD4',
      warn: _hex(tok.warnBdr),
      success: '28A745',
      highlight: _hex(tok.accent)
    };
    var clr = bdrColors[b.style||'info'] || bdrColors.info;
    
    var out = [];
    
    if (b.title) {
      out.push(new D.Paragraph({
        children:[
          new D.TextRun({
            text: b.title,
            size: 21, // 10.5pt
            bold: true,
            font: 'Mazda Type',
            color: clr,
            allCaps: true
          })
        ],
        spacing:{ after:80 },
        border:{
          left:{ style:D.BorderStyle.SINGLE, size:24, color:clr, space:8 }
        }
      }));
    }
    
    out.push(new D.Paragraph({
      children:[
        new D.TextRun({
          text: b.text||'',
          size: 21, // 10.5pt
          font: 'Mazda Type',
          color: _hex(tok.body)
        })
      ],
      spacing:{ after:200 },
      border:{
        left:{ style:D.BorderStyle.SINGLE, size:24, color:clr, space:8 }
      }
    }));
    
    return out;
  },

  table: function(b, tok, pdxa) {
    var D = w.docx;
    if (!D) return [];
    
    var colW = b.colW || [];
    var totalInch = colW.reduce(function(a,v){return a+v;},0) || 6.5;
    var colDXA = colW.map(function(c){ return Math.round(c/totalInch*9360); });
    
    // Header row
    var headerRow = new D.TableRow({
      children: (b.headers||[]).map(function(h,i){
        return new D.TableCell({
          width:{ size:colDXA[i]||1440, type:D.WidthType.DXA },
          shading:{ fill:_hex(tok.tblHdrBg), type:D.ShadingType.CLEAR },
          margins:{ top:100, bottom:100, left:140, right:140 },
          children:[
            new D.Paragraph({
              children:[
                new D.TextRun({
                  text: h||'',
                  size: 21, // 10.5pt
                  bold: true,
                  font: 'Mazda Type',
                  color: _hex(tok.tblHdrTxt),
                  allCaps: true
                })
              ]
            })
          ]
        });
      })
    });
    
    // Data rows
    var dataRows = (b.rows||[]).map(function(row, ri){
      var altFill = ri%2===1 ? 'F9F9F9' : 'FFFFFF';
      return new D.TableRow({
        children:(row||[]).map(function(cell,ci){
          return new D.TableCell({
            width:{ size:colDXA[ci]||1440, type:D.WidthType.DXA },
            shading:{ fill:altFill, type:D.ShadingType.CLEAR },
            margins:{ top:100, bottom:100, left:140, right:140 },
            children:[
              new D.Paragraph({
                children:[
                  new D.TextRun({
                    text: String(cell||''),
                    size: 21, // 10.5pt
                    font: 'Mazda Type',
                    color: _hex(tok.body)
                  })
                ]
              })
            ]
          });
        })
      });
    });
    
    var border = { style:D.BorderStyle.SINGLE, size:1, color:'CCCCCC' };
    var out = [];
    
    if (b.title) {
      out.push(new D.Paragraph({
        children:[
          new D.TextRun({
            text: b.title,
            size: 21, // 10.5pt
            bold: true,
            font: 'Mazda Type',
            color: _hex(tok.title)
          })
        ],
        spacing:{ after:120 }
      }));
    }
    
    out.push(new D.Table({
      width:{ size:9360, type:D.WidthType.DXA },
      columnWidths: colDXA.length ? colDXA : [9360],
      rows: [headerRow].concat(dataRows),
      borders:{
        top:border, bottom:border, left:border, right:border,
        insideHorizontal:border, insideVertical:border
      }
    }));
    
    if (b.caption) {
      out.push(new D.Paragraph({
        children:[
          new D.TextRun({
            text: b.caption,
            size: 18, // 9pt
            italics: true,
            font: 'Mazda Type',
            color: _hex(tok.muted)
          })
        ],
        spacing:{ before:80, after:200 }
      }));
    }
    
    return out;
  },

  quote: function(b, tok) {
    var D = w.docx;
    if (!D) return [];
    
    return [
      new D.Paragraph({
        children:[
          new D.TextRun({
            text: '\u201c'+b.text+'\u201d',
            size: 21, // 10.5pt
            bold: true,
            italics: true,
            font: 'Mazda Type',
            color: _hex(tok.title)
          })
        ],
        border:{
          left:{ style:D.BorderStyle.SINGLE, size:12, color:_hex(tok.accent), space:8 }
        },
        indent:{ left:360 },
        spacing:{ after:100 }
      }),
      b.attribution ? new D.Paragraph({
        children:[
          new D.TextRun({
            text: '\u2014 '+b.attribution,
            size: 21, // 10.5pt
            font: 'Mazda Type',
            color: _hex(tok.muted)
          })
        ],
        indent:{ left:360 },
        spacing:{ after:200 }
      }) : null
    ].filter(Boolean);
  },

  figure: function(b, tok) {
    var D = w.docx;
    if (!D) return [];
    
    return [
      new D.Paragraph({
        children:[
          new D.TextRun({
            text: '[ Figure: '+(b.caption||b.alt||'Image placeholder')+' ]',
            size: 21, // 10.5pt
            italics: true,
            font: 'Mazda Type',
            color: _hex(tok.muted)
          })
        ],
        spacing:{ after:200 }
      })
    ];
  },

  chart: function(b, tok) {
    var D = w.docx;
    if (!D) return [];
    
    var out = [];
    
    if (b.title) {
      out.push(new D.Paragraph({
        children:[
          new D.TextRun({
            text: b.title,
            size: 21, // 10.5pt
            bold: true,
            font: 'Mazda Type',
            color: _hex(tok.title)
          })
        ],
        spacing:{ after:120 }
      }));
    }
    
    out.push(new D.Paragraph({
      children:[
        new D.TextRun({
          text: '[ Chart: '+_e(b.chartType||'chart')+' - '+((b.data||[]).length)+' series ]',
          size: 21, // 10.5pt
          italics: true,
          font: 'Mazda Type',
          color: _hex(tok.muted)
        })
      ],
      spacing:{ after:160 }
    }));
    
    if (b.caption) {
      out.push(new D.Paragraph({
        children:[
          new D.TextRun({
            text: b.caption,
            size: 18, // 9pt
            italics: true,
            font: 'Mazda Type',
            color: _hex(tok.muted)
          })
        ],
        spacing:{ after:200 }
      }));
    }
    
    return out;
  },

  twocol: function(b, tok, pdxa, cfg) {
    var D = w.docx;
    if (!D) return [];
    
    function side(blocks){
      return (blocks||[]).flatMap(function(bl){
        return renderDOCX(bl, tok, pdxa, cfg)||[];
      });
    }
    
    var leftContent = side(b.left);
    var rightContent = side(b.right);
    
    if (!leftContent.length && !rightContent.length) return [];
    
    return [
      new D.Table({
        width:{ size:9360, type:D.WidthType.DXA },
        columnWidths:[4620, 4620],
        borders:{
          top:{style:D.BorderStyle.NONE},
          bottom:{style:D.BorderStyle.NONE},
          left:{style:D.BorderStyle.NONE},
          right:{style:D.BorderStyle.NONE},
          insideHorizontal:{style:D.BorderStyle.NONE},
          insideVertical:{style:D.BorderStyle.NONE}
        },
        rows:[
          new D.TableRow({
            children:[
              new D.TableCell({
                width:{size:4620, type:D.WidthType.DXA},
                margins:{top:0, bottom:0, left:0, right:180},
                borders:{
                  top:{style:D.BorderStyle.NONE},
                  bottom:{style:D.BorderStyle.NONE},
                  left:{style:D.BorderStyle.NONE},
                  right:{style:D.BorderStyle.NONE}
                },
                children: leftContent.length ? leftContent : [new D.Paragraph({children:[new D.TextRun({text:''})]})]
              }),
              new D.TableCell({
                width:{size:4620, type:D.WidthType.DXA},
                margins:{top:0, bottom:0, left:180, right:0},
                borders:{
                  top:{style:D.BorderStyle.NONE},
                  bottom:{style:D.BorderStyle.NONE},
                  left:{style:D.BorderStyle.NONE},
                  right:{style:D.BorderStyle.NONE}
                },
                children: rightContent.length ? rightContent : [new D.Paragraph({children:[new D.TextRun({text:''})]})]
              })
            ]
          })
        ]
      })
    ];
  },

  signature: function(b, tok) {
    var D = w.docx;
    if (!D) return [];
    
    var out = [];
    
    out.push(new D.Paragraph({
      children:[],
      spacing:{ before:480 }
    }));
    
    (b.items||[]).forEach(function(item){
      out.push(new D.Paragraph({
        children:[
          new D.TextRun({
            text: item.name||'',
            size: 21, // 10.5pt
            bold: true,
            font: 'Mazda Type',
            color: _hex(tok.title)
          })
        ],
        border:{
          top:{ style:D.BorderStyle.SINGLE, size:6, color:_hex(tok.border), space:4 }
        },
        spacing:{ before:200, after:80 }
      }));
      
      if (item.title) {
        out.push(new D.Paragraph({
          children:[
            new D.TextRun({
              text: item.title,
              size: 21, // 10.5pt
              font: 'Mazda Type',
              color: _hex(tok.body)
            })
          ],
          spacing:{ after:60 }
        }));
      }
      
      if (item.company) {
        out.push(new D.Paragraph({
          children:[
            new D.TextRun({
              text: item.company,
              size: 21, // 10.5pt
              font: 'Mazda Type',
              color: _hex(tok.muted)
            })
          ],
          spacing:{ after:60 }
        }));
      }
      
      if (item.date) {
        out.push(new D.Paragraph({
          children:[
            new D.TextRun({
              text: item.date,
              size: 18, // 9pt
              font: 'Mazda Type',
              color: _hex(tok.muted)
            })
          ],
          spacing:{ after:160 }
        }));
      }
    });
    
    return out;
  },

  appendix: function(b, tok) {
    var D = w.docx;
    if (!D) return [];
    
    return [
      new D.Paragraph({
        children:[
          new D.TextRun({
            text: 'Appendix '+(b.label||'')+': ',
            size: 21, // 10.5pt
            bold: true,
            font: 'Mazda Type',
            color: _hex(tok.accent),
            allCaps: true
          }),
          new D.TextRun({
            text: b.title||'',
            size: 21, // 10.5pt
            bold: true,
            font: 'Mazda Type',
            color: _hex(tok.title)
          })
        ],
        spacing:{ before:320, after:160 }
      })
    ];
  },

  spacer: function() {
    var D = w.docx;
    if (!D) return [];
    
    return [
      new D.Paragraph({
        children:[],
        spacing:{ after:320 }
      })
    ];
  },

  'break': function() {
    var D = w.docx;
    if (!D) return [];
    
    return [
      new D.Paragraph({
        children:[],
        pageBreakBefore: true
      })
    ];
  }
};

// ══════════════════════════════════════════════════════
// DISPATCH
// ══════════════════════════════════════════════════════

function renderHTML(block, tok, paper, cfg) {
  var fn = HTML[block.type];
  if (!fn) return '<!-- unknown block: '+_e(block.type)+' -->';
  return fn(block, tok, paper, cfg) || '';
}

function renderDOCX(block, tok, paperDXA, cfg) {
  var fn = DOCX[block.type];
  if (!fn) return [];
  return fn(block, tok, paperDXA, cfg) || [];
}

w.DocBlocks = {
  renderHTML: renderHTML,
  renderDOCX: renderDOCX
};

})(window);
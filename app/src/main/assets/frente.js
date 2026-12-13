/* Preenche o modelo CHECK LIST AMBIENTAL (modelo_frente.docx) com uma folha de até 7 inspeções.
   F = {frente, enc, obs, insp:[{data:'2026-12-09', entries:{id:{st,obs,val,photos:[{f,t}]}}}]}
   ITEMS = 12 itens na ordem do formulário; MON = [{id,label,unit}] fumaça e ruído.
   getPhoto(f) -> Promise<{buf:ArrayBuffer,w,h}> */
window.buildFrente = async function (F, ITEMS, MON, getPhoto, onProg, EXTRA) {
  EXTRA = EXTRA || [];
  const NS = {
    w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
    pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture'
  };
  const W = NS.w;
  const xe = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const MARK = { ok: 'CF', nc: 'NC', na: 'NA', sim: 'Sim', nao: 'Não' };
  const fmtD = d => d ? d.split('-').reverse().map((x, i) => i === 2 ? x.slice(2) : x).join('/') : '';
  const fmtDL = d => d ? d.split('-').reverse().join('/') : '';
  const fmtT = t => { if (!t) return ''; const d = new Date(t); return d.toLocaleDateString('pt-BR') + ' ' + d.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' }); };
  const ORD = ['1ª', '2ª', '3ª', '4ª', '5ª', '6ª', '7ª'];

  const resp = await fetch('modelo_frente.docx');
  const zip = await JSZip.loadAsync(await resp.arrayBuffer());
  const xml = await zip.file('word/document.xml').async('string');
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const kids = (el, name) => Array.from(el.childNodes).filter(n => n.namespaceURI === W && n.localName === name);
  const el = (name, attrs) => { const e = doc.createElementNS(W, 'w:' + name); for (const k in (attrs || {})) e.setAttributeNS(W, 'w:' + k, attrs[k]); return e; };

  function run(text, o) {
    o = o || {};
    const r = el('r'), pr = el('rPr');
    const f = el('rFonts', { ascii: 'Calibri', hAnsi: 'Calibri', cs: 'Calibri' }); pr.appendChild(f);
    if (o.b) pr.appendChild(el('b'));
    if (o.color) pr.appendChild(el('color', { val: o.color }));
    pr.appendChild(el('sz', { val: String(o.sz || 16) })); pr.appendChild(el('szCs', { val: String(o.sz || 16) }));
    r.appendChild(pr);
    const t = el('t'); t.setAttribute('xml:space', 'preserve'); t.textContent = text; r.appendChild(t);
    return r;
  }
  function para(cell, idx) { const ps = kids(cell, 'p'); return ps[Math.min(idx, ps.length - 1)]; }
  function center(p) {
    let pPr = kids(p, 'pPr')[0]; if (!pPr) { pPr = el('pPr'); p.insertBefore(pPr, p.firstChild); }
    for (const j of kids(pPr, 'jc')) pPr.removeChild(j);
    const jc = el('jc', { val: 'center' });
    const rPr = kids(pPr, 'rPr')[0]; rPr ? pPr.insertBefore(jc, rPr) : pPr.appendChild(jc);
  }
  function put(cell, text, o, pIdx) { if (!text) return; const p = para(cell, pIdx || 0); if (o && o.center) center(p); p.appendChild(run(text, o)); }

  const tbl = doc.getElementsByTagNameNS(W, 'tbl')[0];
  const rows = kids(tbl, 'tr');
  const cells = i => kids(rows[i], 'tc');
  const insp = (F.insp || []).slice(0, 7);

  // cabeçalho
  put(cells(1)[0], F.enc || '', { sz: 18 }, 1);
  put(cells(1)[1], F.frente || '', { sz: 18 }, 1);
  // datas (linha abaixo de DATA:)
  insp.forEach((ins, k) => put(cells(5)[2 + k], fmtD(ins.data), { sz: 16, b: true, center: true }));
  // marcações CF / NC / NA
  ITEMS.forEach((it, n) => {
    const row = cells(6 + n);
    insp.forEach((ins, k) => {
      const e = ins.entries[it.id];
      if (e && MARK[e.st]) put(row[2 + k], MARK[e.st], { sz: 18, b: true, center: true, color: e.st === 'nc' ? 'C00000' : undefined });
    });
  });
  // monitoramentos: SIM quando houve medição/registro em alguma inspeção
  MON.forEach((m, n) => {
    const c = cells(20 + n); const last = c[c.length - 1];
    const done = insp.some(ins => { const e = ins.entries[m.id]; return e && (e.st === 'sim' || (!!e.val && e.st !== 'nao')); });
    const ts = last.getElementsByTagNameNS(W, 't');
    if (ts.length) { ts[0].textContent = done ? 'SIM' : 'NÃO'; for (let i = 1; i < ts.length; i++) ts[i].textContent = ''; }
  });
  // observações
  const lines = [];
  if (F.obs) lines.push(...String(F.obs).split(/\n+/).filter(Boolean));
  insp.forEach((ins, k) => {
    const tag = ORD[k] + ' insp. (' + fmtD(ins.data) + ')';
    const mon = MON.map(m => { const e = ins.entries[m.id]; return e && e.val ? m.label + ': ' + e.val + ' ' + (m.unit || '') : ''; }).filter(Boolean);
    if (mon.length) lines.push(tag + ' – ' + mon.join('; '));
    ITEMS.concat(EXTRA).forEach((it, n) => { const e = ins.entries[it.id]; if (e && e.obs) lines.push(tag + ' – item ' + (it.num || (n + 1)) + (e.st ? ' (' + MARK[e.st] + ')' : '') + ': ' + e.obs); });
    MON.forEach(m => { const e = ins.entries[m.id]; if (e && e.obs) lines.push(tag + ' – ' + m.label + ': ' + e.obs); });
  });
  const obsCell = cells(22)[0];
  for (const l of lines) { const p = el('p'); const pp = el('pPr'); pp.appendChild(el('spacing', { before: '0', after: '0', line: '240', lineRule: 'auto' })); p.appendChild(pp); p.appendChild(run(l, { sz: 16 })); obsCell.appendChild(p); }

  const body0 = doc.getElementsByTagNameNS(W, 'body')[0];
  const sect0 = kids(body0, 'sectPr')[0];
  const addXml = s => { const f = new DOMParser().parseFromString('<root xmlns:w="' + NS.w + '" xmlns:r="' + NS.r + '" xmlns:wp="' + NS.wp + '" xmlns:a="' + NS.a + '" xmlns:pic="' + NS.pic + '">' + s + '</root>', 'application/xml'); for (const n of Array.from(f.documentElement.childNodes)) body0.insertBefore(doc.importNode(n, true), sect0); };
  // página 2: perguntas complementares (não fazem parte do formulário oficial)
  if (EXTRA.length) {
    const R = (t, o) => { o = o || {}; return '<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>' + (o.b ? '<w:b/>' : '') + (o.color ? '<w:color w:val="' + o.color + '"/>' : '') + '<w:sz w:val="' + (o.sz || 18) + '"/><w:szCs w:val="' + (o.sz || 18) + '"/></w:rPr><w:t xml:space="preserve">' + xe(t) + '</w:t></w:r>'; };
    const Pp = (inner, o) => { o = o || {}; return '<w:p><w:pPr>' + (o.brk ? '<w:pageBreakBefore/>' : '') + '<w:spacing w:before="' + (o.before || 0) + '" w:after="' + (o.after || 0) + '" w:line="240" w:lineRule="auto"/>' + (o.center ? '<w:jc w:val="center"/>' : '') + '</w:pPr>' + inner + '</w:p>'; };
    const B = '<w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders>';
    const C = (w, inner, o) => { o = o || {}; return '<w:tc><w:tcPr><w:tcW w:w="' + w + '" w:type="dxa"/>' + (o.span ? '<w:gridSpan w:val="' + o.span + '"/>' : '') + B + (o.fill ? '<w:shd w:val="clear" w:color="auto" w:fill="' + o.fill + '"/>' : '') + '<w:vAlign w:val="center"/></w:tcPr>' + Pp(inner, { center: o.center, before: 40, after: 40 }) + '</w:tc>'; };
    const WC = [567, 3402, 951, 951, 951, 951, 951, 951, 951], TW = WC.reduce((a, b) => a + b, 0);
    let t = '<w:tbl><w:tblPr><w:tblW w:w="' + TW + '" w:type="dxa"/><w:jc w:val="center"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>' + WC.map(w => '<w:gridCol w:w="' + w + '"/>').join('') + '</w:tblGrid>';
    t += '<w:tr>' + C(TW, R('CHECK LIST AMBIENTAL – ITENS COMPLEMENTARES', { b: true, sz: 24 }), { span: 9, center: true, fill: 'D9D9D9' }) + '</w:tr>';
    t += '<w:tr>' + C(WC[0] + WC[1], R('FRENTE: ', { b: true }) + R(F.frente || ''), { span: 2 }) + C(TW - WC[0] - WC[1], R('ENCARREGADO: ', { b: true }) + R(F.enc || ''), { span: 7 }) + '</w:tr>';
    t += '<w:tr>' + C(WC[0], R('Nº', { b: true }), { center: true, fill: 'F2F2F2' }) + C(WC[1], R('PERGUNTA', { b: true }), { center: true, fill: 'F2F2F2' }) + ORD.map((o, k) => C(WC[2], R(o + (insp[k] ? ' ' + fmtD(insp[k].data) : ''), { b: true, sz: 15 }), { center: true, fill: 'F2F2F2' })).join('') + '</w:tr>';
    for (const it of EXTRA) {
      t += '<w:tr>' + C(WC[0], R(it.num, { b: true }), { center: true }) + C(WC[1], R(it.label, { sz: 17 })) + ORD.map((o, k) => { const e = insp[k] && insp[k].entries[it.id]; const m = e && MARK[e.st]; return C(WC[2], m ? R(m, { b: true, color: e.st === 'nc' ? 'C00000' : undefined }) : '', { center: true }); }).join('') + '</w:tr>';
    }
    t += '<w:tr>' + C(TW, R('CF – Conforme   ·   NC – Não Conforme   ·   NA – Não se aplica', { sz: 16, color: '595959' }), { span: 9 }) + '</w:tr></w:tbl>';
    addXml(Pp(R('ITENS COMPLEMENTARES DO CHECKLIST FRENTE', { b: true, sz: 28 }), { brk: true, after: 160 }) + t);
  }

  // anexo fotográfico
  const allItems = ITEMS.concat(EXTRA).map((it, n) => ({ it, label: (it.num || (n + 1)) + '. ' + it.label })).concat(MON.map(m => ({ it: m, label: m.label })));
  const groups = [];
  insp.forEach((ins, k) => allItems.forEach(({ it, label }) => { const e = ins.entries[it.id]; if (e && e.photos && e.photos.length) groups.push({ k, ins, it, label, e }); }));
  const total = groups.reduce((a, g) => a + g.e.photos.length, 0);
  if (groups.length) {
    const body = doc.getElementsByTagNameNS(W, 'body')[0];
    const sect = kids(body, 'sectPr')[0];
    const relsXml = await zip.file('word/_rels/document.xml.rels').async('string');
    const rdoc = new DOMParser().parseFromString(relsXml, 'application/xml');
    const RNS = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const wrap = s => '<root xmlns:w="' + NS.w + '" xmlns:r="' + NS.r + '" xmlns:wp="' + NS.wp + '" xmlns:a="' + NS.a + '" xmlns:pic="' + NS.pic + '">' + s + '</root>';
    const add = s => { const f = new DOMParser().parseFromString(wrap(s), 'application/xml'); for (const n of Array.from(f.documentElement.childNodes)) body.insertBefore(doc.importNode(n, true), sect); };
    const P = (t, o) => { o = o || {}; return '<w:p><w:pPr>' + (o.keep ? '<w:keepNext/>' : '') + (o.brk ? '<w:pageBreakBefore/>' : '') + '<w:spacing w:before="' + (o.before || 0) + '" w:after="' + (o.after || 60) + '"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>' + (o.b ? '<w:b/>' : '') + (o.color ? '<w:color w:val="' + o.color + '"/>' : '') + '<w:sz w:val="' + (o.sz || 20) + '"/></w:rPr><w:t xml:space="preserve">' + xe(t) + '</w:t></w:r></w:p>'; };
    add(P('ANEXO FOTOGRÁFICO', { b: true, sz: 28, after: 40, brk: true }));
    add(P('Frente: ' + (F.frente || '—') + (F.enc ? '   ·   Encarregado: ' + F.enc : ''), { sz: 20, after: 200 }));
    let n = 0, rid = 9000, lastK = -1;
    for (const g of groups) {
      if (g.k !== lastK) { add(P(ORD[g.k] + ' inspeção — ' + (fmtDL(g.ins.data) || 'sem data'), { b: true, sz: 24, before: 200, after: 80, keep: true })); lastK = g.k; }
      add(P(g.label + (g.e.st ? ' — ' + MARK[g.e.st] : '') + (g.e.val ? ' — ' + g.e.val + ' ' + (g.it.unit || '') : ''), { b: true, sz: 20, before: 120, after: 40, keep: true, color: g.e.st === 'nc' ? 'C00000' : undefined }));
      if (g.e.obs) add(P(g.e.obs, { sz: 18, after: 60, keep: true }));
      for (let i = 0; i < g.e.photos.length; i += 2) {
        let runs = '', caps = [];
        for (const p of g.e.photos.slice(i, i + 2)) {
          n++; if (onProg) onProg(n, total);
          try {
            const d = await getPhoto(p.f);
            const name = 'foto' + n + '.jpeg', id = 'rIdFoto' + (rid++);
            zip.file('word/media/' + name, d.buf);
            const r = rdoc.createElementNS(RNS, 'Relationship');
            r.setAttribute('Id', id); r.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'); r.setAttribute('Target', 'media/' + name);
            rdoc.documentElement.appendChild(r);
            const cx = 2592000; let cy = Math.round(cx * d.h / d.w); if (cy > 3456000) cy = 3456000;
            const cxx = Math.round(cy * d.w / d.h) < cx ? Math.round(cy * d.w / d.h) : cx;
            runs += (runs ? '<w:r><w:t xml:space="preserve">   </w:t></w:r>' : '') +
              '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="' + cxx + '" cy="' + cy + '"/><wp:docPr id="' + (5000 + n) + '" name="Foto ' + n + '"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="' + (5000 + n) + '" name="' + name + '"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="' + id + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cxx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
            caps.push('Foto ' + n + (p.t ? ' — ' + fmtT(p.t) : ''));
          } catch (x) { caps.push('[foto ' + n + ' indisponível]'); }
        }
        if (runs) add('<w:p><w:pPr><w:keepNext/><w:spacing w:before="60" w:after="0"/></w:pPr>' + runs + '</w:p>');
        add(P(caps.join('          '), { sz: 16, after: 120, color: '595959' }));
      }
    }
    zip.file('word/_rels/document.xml.rels', new XMLSerializer().serializeToString(rdoc));
  }
  zip.file('word/document.xml', new XMLSerializer().serializeToString(doc));
  const dirs = []; zip.forEach((path, f) => { if (f.dir) dirs.push(path); }); for (const d of dirs) delete zip.files[d];
  return await zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE' });
};

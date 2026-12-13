/* Preenchimento dos modelos Word (Prévio, Desmobilização, Relatório de NC) e relatório do Canteiro.
   Precisa de JSZip (e docx.umd.js para o Canteiro). */
(function () {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const NSDECL = 'xmlns:w="' + W + '" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
  const RNS = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const xe = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const fmtDL = d => d ? d.split('-').reverse().join('/') : '';
  const fmtT = t => { if (!t) return ''; const d = new Date(t); return d.toLocaleDateString('pt-BR') + ' ' + d.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' }); };

  class Doc {
    static async open(url) {
      const d = new Doc();
      d.zip = await JSZip.loadAsync(await (await fetch(url)).arrayBuffer());
      d.doc = new DOMParser().parseFromString(await d.zip.file('word/document.xml').async('string'), 'application/xml');
      d.rels = new DOMParser().parseFromString(await d.zip.file('word/_rels/document.xml.rels').async('string'), 'application/xml');
      d.ct = await d.zip.file('[Content_Types].xml').async('string');
      d.n = 0;
      return d;
    }
    kids(el, name) { return Array.from(el.childNodes).filter(n => n.namespaceURI === W && n.localName === name); }
    el(name, attrs) { const e = this.doc.createElementNS(W, 'w:' + name); for (const k in (attrs || {})) e.setAttributeNS(W, 'w:' + k, attrs[k]); return e; }
    frag(xml) { const f = new DOMParser().parseFromString('<root ' + NSDECL + '>' + xml + '</root>', 'application/xml'); return Array.from(f.documentElement.childNodes).map(n => this.doc.importNode(n, true)); }
    tables() { return Array.from(this.doc.getElementsByTagNameNS(W, 'tbl')); }
    rows(tbl) { return this.kids(tbl, 'tr'); }
    cells(tr) { return this.kids(tr, 'tc'); }
    pPr(p) { let x = this.kids(p, 'pPr')[0]; if (!x) { x = this.el('pPr'); p.insertBefore(x, p.firstChild); } return x; }
    rPrOf(p) {
      const pr = this.kids(this.pPr(p), 'rPr')[0];
      const r = pr ? pr.cloneNode(true) : this.el('rPr');
      for (const k of Array.from(r.childNodes)) if (k.namespaceURI === W && /^(ins|del|moveFrom|moveTo|rPrChange)$/.test(k.localName)) r.removeChild(k);
      return r;
    }
    setProp(rPr, name, attrs) {
      for (const k of this.kids(rPr, name)) rPr.removeChild(k);
      const e = this.el(name, attrs);
      // ordem do esquema: b antes de color antes de sz
      const order = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'];
      const i = order.indexOf(name);
      const after = Array.from(rPr.childNodes).find(k => k.namespaceURI === W && order.indexOf(k.localName) > i);
      after ? rPr.insertBefore(e, after) : rPr.appendChild(e);
    }
    /* escreve linhas num parágrafo, herdando a formatação da marca de parágrafo */
    write(p, lines, o) {
      o = o || {};
      for (const k of Array.from(p.childNodes)) if (!(k.namespaceURI === W && k.localName === 'pPr')) p.removeChild(k);
      if (o.center) { const pp = this.pPr(p); for (const j of this.kids(pp, 'jc')) pp.removeChild(j); const jc = this.el('jc', { val: 'center' }); const rp = this.kids(pp, 'rPr')[0]; rp ? pp.insertBefore(jc, rp) : pp.appendChild(jc); }
      (Array.isArray(lines) ? lines : [lines]).forEach((line, i) => {
        const r = this.el('r'), rPr = this.rPrOf(p);
        if (o.b) this.setProp(rPr, 'b');
        if (o.color) this.setProp(rPr, 'color', { val: o.color });
        if (o.sz) { this.setProp(rPr, 'sz', { val: String(o.sz) }); this.setProp(rPr, 'szCs', { val: String(o.sz) }); }
        r.appendChild(rPr);
        if (i > 0) r.appendChild(this.el('br'));
        const t = this.el('t'); t.setAttribute('xml:space', 'preserve'); t.textContent = line; r.appendChild(t);
        p.appendChild(r);
      });
    }
    cell(tc, lines, o) {
      const ps = this.kids(tc, 'p');
      const idx = Math.min((o && o.p) || 0, ps.length - 1);
      if (!(o && o.keep)) for (let i = 1; i < ps.length; i++) if (i !== idx) tc.removeChild(ps[i]);
      this.write(ps[idx], lines, o);
    }
    async image(f, getPhoto, maxW, maxH) {
      const d = await getPhoto(f);
      this.n++;
      const name = 'foto' + this.n + '.jpeg', id = 'rIdFoto' + this.n;
      this.zip.file('word/media/' + name, d.buf);
      const r = this.rels.createElementNS(RNS, 'Relationship');
      r.setAttribute('Id', id); r.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'); r.setAttribute('Target', 'media/' + name);
      this.rels.documentElement.appendChild(r);
      let cx = maxW, cy = Math.round(cx * d.h / d.w);
      if (cy > maxH) { cy = maxH; cx = Math.round(cy * d.w / d.h); }
      const pid = 7000 + this.n;
      return '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:docPr id="' + pid + '" name="Foto ' + this.n + '"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="' + pid + '" name="' + name + '"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="' + id + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    }
    async blob() {
      if (!/Extension="jpeg"/i.test(this.ct)) this.ct = this.ct.replace('<Default ', '<Default Extension="jpeg" ContentType="image/jpeg"/><Default ');
      this.zip.file('[Content_Types].xml', this.ct);
      this.zip.file('word/document.xml', new XMLSerializer().serializeToString(this.doc));
      this.zip.file('word/_rels/document.xml.rels', new XMLSerializer().serializeToString(this.rels));
      const dirs = []; this.zip.forEach((p, f) => { if (f.dir) dirs.push(p); }); for (const d of dirs) delete this.zip.files[d];
      return this.zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE' });
    }
    /* linhas de fotos (2 por linha) dentro de uma tabela-formulário */
    async photoRows(tbl, list, getPhoto, onProg) {
      const grid = this.kids(this.kids(tbl, 'tblGrid')[0], 'gridCol').map(g => +g.getAttributeNS(W, 'w'));
      const total = grid.reduce((a, b) => a + b, 0), half = Math.floor(total / 2) - 120;
      const imgW = (half - 260) * 635, imgH = 2286000;
      const B = '<w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tcBorders>';
      const NB = '<w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders>';
      const P = (inner, o) => '<w:p><w:pPr><w:spacing w:before="' + ((o && o.before) || 0) + '" w:after="' + ((o && o.after) || 0) + '" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>' + inner + '</w:p>';
      const T = (t, o) => '<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>' + (o && o.b ? '<w:b/>' : '') + '<w:color w:val="' + ((o && o.color) || '404040') + '"/><w:sz w:val="' + ((o && o.sz) || 16) + '"/><w:szCs w:val="' + ((o && o.sz) || 16) + '"/></w:rPr><w:t xml:space="preserve">' + xe(t) + '</w:t></w:r>';
      let n = 0;
      for (let i = 0; i < list.length; i += 2) {
        const pair = list.slice(i, i + 2);
        let inner = '';
        for (const ph of pair) {
          n++; if (onProg) onProg(n, list.length);
          let img;
          try { img = await this.image(ph.f, getPhoto, imgW, imgH); } catch (x) { img = T('[foto indisponível]'); }
          inner += '<w:tc><w:tcPr><w:tcW w:w="' + half + '" w:type="dxa"/></w:tcPr>' + P(img, { before: 80 }) + P(T(ph.cap, { b: true, color: ph.nc ? 'C00000' : '000000', sz: 17 }), { before: 40 }) + P(T(ph.time), { after: 80 }) + '</w:tc>';
        }
        if (pair.length < 2) inner += '<w:tc><w:tcPr><w:tcW w:w="' + half + '" w:type="dxa"/></w:tcPr><w:p/></w:tc>';
        const xml = '<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="pct"/><w:gridSpan w:val="' + grid.length + '"/>' + B + '</w:tcPr>' +
          '<w:tbl><w:tblPr><w:tblW w:w="' + (half * 2) + '" w:type="dxa"/><w:jc w:val="center"/>' + NB + '<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="' + half + '"/><w:gridCol w:w="' + half + '"/></w:tblGrid><w:tr>' + inner + '</w:tr></w:tbl><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p></w:tc></w:tr>';
        for (const node of this.frag(xml)) tbl.appendChild(node);
      }
    }
  }

  function photoList(rec, items, isNC) {
    const out = [];
    for (const it of items) {
      const e = rec.entries[it.id];
      if (!e || !e.photos) continue;
      for (const p of e.photos) out.push({ f: p.f, cap: it.num + '. ' + it.label + (e.st ? ' — ' + ({ sim: 'Sim', nao: 'Não', ok: 'OK', nc: 'NC', na: 'N/A' }[e.st] || '') : ''), time: fmtT(p.t), nc: isNC && isNC(it, e) });
    }
    return out;
  }

  /* ---------- Checklist Prévio (MDL_L_PREVIO) ---------- */
  async function previo(rec, items, getPhoto, onProg) {
    const d = await Doc.open('modelo_previo.docx');
    const tbl = d.tables()[0], rows = d.rows(tbl);
    const val = i => d.cells(rows[i])[1];
    d.cell(val(0), rec.projeto || '');
    d.cell(val(1), fmtDL(rec.data));
    d.cell(val(2), rec.resp || '');
    items.forEach((it, n) => {
      const c = d.cells(rows[5 + n]), e = rec.entries[it.id] || {};
      if (e.st === 'sim') d.cell(c[1], 'X', { center: true, b: true });
      if (e.st === 'nao') d.cell(c[2], 'X', { center: true, b: true });
      if (e.obs) d.cell(c[3], e.obs.split(/\n+/));
    });
    const obsC = d.cells(rows[16])[0];
    if (rec.obs && rec.obs.trim()) d.cell(obsC, rec.obs.trim().split(/\n+/), { p: 1, keep: true });
    await d.photoRows(tbl, photoList(rec, items), getPhoto, onProg);
    return d.blob();
  }

  /* ---------- Checklist Encerramento (MDL_F._DESMOBILIZAÇÃO) ---------- */
  async function desmob(rec, items, getPhoto, onProg) {
    const d = await Doc.open('modelo_desmob.docx');
    const tbl = d.tables()[0], rows = d.rows(tbl);
    const val = i => d.cells(rows[i])[1];
    d.cell(val(0), rec.projeto || '');
    d.cell(val(1), fmtDL(rec.data));
    d.cell(val(2), rec.localTxt || '');
    d.cell(val(3), rec.resp || '');
    items.forEach((it, n) => {
      const c = d.cells(rows[6 + n]), e = rec.entries[it.id] || {};
      if (e.st === 'sim') d.cell(c[1], 'X', { center: true, b: true });
      if (e.st === 'nao') d.cell(c[2], 'X', { center: true, b: true });
      if (e.obs) d.cell(c[3], e.obs.split(/\n+/));
    });
    await d.photoRows(tbl, photoList(rec, items), getPhoto, onProg);
    return d.blob();
  }

  /* ---------- Relatório mensal de NC ---------- */
  async function ncReport(groups, emissao, getPhoto, onProg) {
    const d = await Doc.open('modelo_nc.docx');
    for (const h of Object.keys(d.zip.files).filter(p => /^word\/header\d+\.xml$/.test(p))) {
      const s = await d.zip.file(h).async('string');
      if (s.includes('{{EMISSAO}}')) d.zip.file(h, s.replace('{{EMISSAO}}', xe(emissao)));
    }
    const proto = d.tables().find(t => (t.textContent || '').includes('{{LOCAL}}'));
    const body = proto.parentNode;
    const gap = proto.nextSibling;
    const protoRow = d.rows(proto)[2];
    const grid = d.kids(d.kids(proto, 'tblGrid')[0], 'gridCol').map(g => +g.getAttributeNS(W, 'w'));
    const fotoW = grid[0] * 635;
    const total = groups.reduce((a, g) => a + g.ncs.reduce((b, n) => b + n.photos.length, 0), 0);
    let done = 0;
    for (const g of groups) {
      const tbl = proto.cloneNode(true);
      for (const t of Array.from(tbl.getElementsByTagNameNS(W, 't'))) if (t.textContent.includes('{{LOCAL}}')) t.textContent = g.nome;
      const pr = d.rows(tbl)[2]; tbl.removeChild(pr);
      for (const n of g.ncs) {
        const tr = protoRow.cloneNode(true), c = d.cells(tr);
        if (n.desvio.length) d.cell(c[1], n.desvio);
        if (n.orient.length) d.cell(c[2], n.orient);
        if (n.obs.length) d.cell(c[3], n.obs, { sz: 18 });
        if (n.photos.length) {
          const p = d.kids(c[0], 'p')[0];
          const per = Math.min(3, n.photos.length);
          const w = Math.floor((fotoW - 200 * 635) / per) - 90 * 635, h = 2000000;
          let xml = '', k = 0;
          const paras = [];
          for (const ph of n.photos) {
            done++; if (onProg) onProg(done, total);
            try { xml += (k % per ? '<w:r><w:t xml:space="preserve"> </w:t></w:r>' : '') + await d.image(ph.f, getPhoto, w, h); } catch (x) { }
            k++;
            if (k % per === 0) { paras.push(xml); xml = ''; }
          }
          if (xml) paras.push(xml);
          paras.forEach((runs, i) => {
            const pp = i === 0 ? p : p.cloneNode(false);
            if (i > 0) { pp.appendChild(d.pPr(p).cloneNode(true)); c[0].appendChild(pp); }
            for (const node of d.frag(runs)) pp.appendChild(node);
          });
        }
        tbl.appendChild(tr);
      }
      body.insertBefore(tbl, proto);
      body.insertBefore(gap.cloneNode(true), proto);
    }
    body.removeChild(proto);
    return d.blob();
  }

  /* ---------- Checklist Canteiro (sem modelo oficial) ---------- */
  async function canteiro(rec, localNome, items, getPhoto, onProg) {
    const D = window.docx, F = 'Calibri', AZ = '2F5496';
    const TW = 10466, Wc = [700, 4600, 1300, 3866];
    const bd = { style: D.BorderStyle.SINGLE, size: 4, color: '000000' }, all = { top: bd, bottom: bd, left: bd, right: bd };
    const R = (t, o = {}) => new D.TextRun({ text: t, bold: o.b, size: o.s || 20, font: F, color: o.c });
    const cell = (t, o = {}) => new D.TableCell({ width: { size: o.w, type: D.WidthType.DXA }, columnSpan: o.span, verticalAlign: D.VerticalAlign.CENTER, borders: all,
      shading: o.fill ? { fill: o.fill, type: D.ShadingType.CLEAR, color: 'auto' } : undefined, margins: { top: 30, bottom: 30, left: 100, right: 100 },
      children: (Array.isArray(t) ? t : [t]).map(x => new D.Paragraph({ alignment: o.al || D.AlignmentType.LEFT, children: [R(x, o)] })) });
    let logo = null; try { const r = await fetch('logo_consorcio.jpg'); const b = await r.blob(); const bm = await createImageBitmap(b); logo = { buf: await b.arrayBuffer(), w: bm.width, h: bm.height }; } catch (x) { }
    const ST = { ok: 'OK', nc: 'NC', na: 'N/A' }, FILL = { ok: 'D6F0DF', nc: 'F8D5D1', na: 'E6E6E3' };
    const rows = [];
    rows.push(new D.TableRow({ children: [
      new D.TableCell({ width: { size: Wc[0] + Wc[1] + Wc[2], type: D.WidthType.DXA }, columnSpan: 3, verticalAlign: D.VerticalAlign.CENTER, borders: all, margins: { top: 160, bottom: 160, left: 160, right: 100 }, children: [new D.Paragraph({ children: [R('Checklist - Canteiro de Obras', { b: true, s: 30 })] })] }),
      new D.TableCell({ width: { size: Wc[3], type: D.WidthType.DXA }, verticalAlign: D.VerticalAlign.CENTER, borders: all, margins: { top: 80, bottom: 80, left: 80, right: 100 }, children: [new D.Paragraph({ alignment: D.AlignmentType.RIGHT, children: logo ? [new D.ImageRun({ type: 'jpg', data: logo.buf, transformation: { width: 140, height: Math.round(140 * logo.h / logo.w) } })] : [R('')] })] })] }));
    for (const [l, v] of [['Canteiro:', localNome], ['Data da vistoria:', fmtDL(rec.data)], ['Responsável pela vistoria:', rec.resp || '']])
      rows.push(new D.TableRow({ children: [cell(l, { w: Wc[0] + Wc[1], span: 2, b: true }), cell(v, { w: Wc[2] + Wc[3], span: 2 })] }));
    rows.push(new D.TableRow({ tableHeader: true, children: [cell('Nº', { w: Wc[0], b: true, c: 'FFFFFF', fill: AZ, al: D.AlignmentType.CENTER }), cell('Item', { w: Wc[1], b: true, c: 'FFFFFF', fill: AZ }), cell('Situação', { w: Wc[2], b: true, c: 'FFFFFF', fill: AZ, al: D.AlignmentType.CENTER }), cell('Observações', { w: Wc[3], b: true, c: 'FFFFFF', fill: AZ })] }));
    let g = null;
    for (const it of items) {
      if (it.g !== g) { g = it.g; rows.push(new D.TableRow({ children: [cell(g, { w: TW, span: 4, b: true, fill: 'D9E2F3', s: 19 })] })); }
      const e = rec.entries[it.id] || {};
      const obs = [it.kind === 'medicao' && e.val ? 'Valor medido: ' + e.val + ' ' + (it.unit || '') : '', e.obs || ''].filter(Boolean).join(' — ');
      rows.push(new D.TableRow({ children: [cell(it.num, { w: Wc[0], al: D.AlignmentType.CENTER, s: 18 }), cell(it.label, { w: Wc[1], s: 18 }), cell(ST[e.st] || '', { w: Wc[2], b: true, al: D.AlignmentType.CENTER, s: 18, fill: FILL[e.st], c: e.st === 'nc' ? 'C00000' : undefined }), cell(obs, { w: Wc[3], s: 17 })] }));
    }
    const kids = [new D.Table({ width: { size: TW, type: D.WidthType.DXA }, columnWidths: Wc, rows })];
    const list = photoList(rec, items, (it, e) => e.st === 'nc');
    if (list.length) {
      kids.push(new D.Paragraph({ pageBreakBefore: true, spacing: { after: 160 }, children: [R('Registro Fotográfico', { b: true, s: 28 })] }));
      for (let i = 0; i < list.length; i += 2) {
        const pair = list.slice(i, i + 2), cs = [];
        for (const ph of pair) {
          if (onProg) onProg(i + cs.length + 1, list.length);
          let im = null; try { const dd = await getPhoto(ph.f); const w = 300, h = Math.min(Math.round(w * dd.h / dd.w), 300); im = new D.ImageRun({ type: 'jpg', data: dd.buf, transformation: { width: Math.round(h * dd.w / dd.h), height: h } }); } catch (x) { }
          cs.push(new D.TableCell({ width: { size: TW / 2, type: D.WidthType.DXA }, borders: all, margins: { top: 80, bottom: 80, left: 80, right: 80 }, children: [
            new D.Paragraph({ alignment: D.AlignmentType.CENTER, children: im ? [im] : [R('[foto indisponível]')] }),
            new D.Paragraph({ alignment: D.AlignmentType.CENTER, spacing: { before: 60 }, children: [R(ph.cap, { b: true, s: 17, c: ph.nc ? 'C00000' : undefined })] }),
            new D.Paragraph({ alignment: D.AlignmentType.CENTER, children: [R(ph.time, { s: 16, c: '595959' })] })] }));
        }
        if (cs.length < 2) cs.push(new D.TableCell({ width: { size: TW / 2, type: D.WidthType.DXA }, borders: all, children: [new D.Paragraph('')] }));
        kids.push(new D.Table({ width: { size: TW, type: D.WidthType.DXA }, columnWidths: [TW / 2, TW / 2], rows: [new D.TableRow({ cantSplit: true, children: cs })] }));
      }
    }
    const doc = new D.Document({ creator: 'Checklist Ambiental', title: 'Checklist Canteiro ' + localNome, styles: { default: { document: { run: { font: F, size: 20 } } } },
      sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 720, bottom: 720, left: 720, right: 720 } } }, children: kids }] });
    return D.Packer.toBlob(doc);
  }

  window.DocFill = { previo, desmob, ncReport, canteiro };
})();

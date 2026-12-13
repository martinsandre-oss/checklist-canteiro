/* Importação das FVAs (Checklist Fácil) — lê o PDF e devolve os planos de ação.
   window.fvaText(arrayBuffer) -> Promise<string>  (precisa do pdfjsLib carregado)
   window.parseFVA(texto) -> {numero, data, autor, frente, planos:[{id, item, itemNome, area, prazo, status, desc}]} */
(function (G) {
  G.fvaText = async function (buf) {
    const pdf = await G.pdfjsLib.getDocument({ data: new Uint8Array(buf), isEvalSupported: false }).promise;
    const out = [];
    for (let p = 1; p <= pdf.numPages; p++) {
      const page = await pdf.getPage(p);
      const tc = await page.getTextContent();
      let line = '';
      for (const it of tc.items) {
        if (it.str === undefined) continue;
        line += it.str;
        if (it.hasEOL) { out.push(line); line = ''; }
      }
      if (line) out.push(line);
    }
    return out.join('\n');
  };

  const DATE = /(\d{2})\/(\d{2})\/(\d{4})/;
  const iso = s => { const m = DATE.exec(s || ''); return m ? m[3] + '-' + m[2] + '-' + m[1] : ''; };
  const junk = l => /^\d+\s*\/\s*\d+(\s*\d+)?$/.test(l) || /^\d+\s+\d+\s*\/\s*\d+\s+\d+$/.test(l);
  const HEAD = /^\d+\.\s.+?\s-\s(\d+\.\d+)\.?\s*(.*)$/;

  G.parseFVA = function (txt) {
    const L = String(txt || '').split(/\r?\n/).map(s => s.replace(/\s+/g, ' ').trim()).filter(s => s && !junk(s));
    const r = { numero: '', data: '', autor: '', frente: '', planos: [] };
    const idx = (re, from) => { for (let i = from || 0; i < L.length; i++) if (re.test(L[i])) return i; return -1; };
    // número da ficha (#9 dígitos) e data
    for (const l of L.slice(0, 15)) { const m = /^#(\d{6,})$/.exec(l); if (m) { r.numero = m[1]; break; } }
    let i = idx(/^Iniciado em/); if (i >= 0) r.data = iso(L[i].length > 12 ? L[i] : L[i + 1]);
    i = idx(/^Autor$/); if (i >= 0) r.autor = L[i + 1] || '';
    i = idx(/^Frente \(Peso/);
    if (i >= 0) { for (let k = i + 1; k < Math.min(L.length, i + 6); k++) { if (/^Respondido em/.test(L[k]) || /^\d+\/\d+$/.test(L[k])) continue; r.frente = L[k]; break; } }
    // seção final "Planos de Ação"
    let s = -1; for (let k = L.length - 1; k >= 0; k--) if (L[k] === 'Planos de Ação') { s = k; break; }
    if (s < 0) return r;
    let head = '', cur = null, mode = '';
    const flush = () => { if (cur) { cur.desc = cur.desc.replace(/\s+/g, ' ').trim(); r.planos.push(cur); cur = null; } };
    for (let k = s + 1; k < L.length; k++) {
      const l = L[k];
      if (/^\*Status no momento/.test(l)) break;
      const id = /^#(\d{6,})$/.exec(l);
      if (id) { flush(); cur = { id: id[1], head: head, prazo: '', status: '', desc: '' }; mode = ''; continue; }
      if (HEAD.test(l) && (!cur || mode === 'desc' || mode === '')) { flush(); head = l; mode = 'head'; continue; }
      if (!cur) { if (mode === 'head') head += ' ' + l; continue; }
      if (/^Status\b/.test(l)) { cur.status = l.replace(/^Status\s*/, '').replace(/\*$/, ''); mode = 'meta'; continue; }
      if (/^Quando será feito\?/.test(l)) { cur.prazo = iso(l) || iso(L[k + 1]); mode = 'meta'; continue; }
      if (/^Notificar e-mail/.test(l) || /^Responsável\b/.test(l) || /^Onde\b/.test(l) || /^Como\b/.test(l) || /^Por que\b/.test(l) || /^Quanto\b/.test(l)) { mode = 'meta'; continue; }
      if (/^Descrição da Não/.test(l)) { mode = 'desc0'; continue; }
      if (mode === 'desc0') { if (/^Conformidade$/.test(l)) { mode = 'desc'; continue; } mode = 'desc'; }
      if (mode === 'desc') cur.desc += ' ' + l;
    }
    flush();
    for (const p of r.planos) {
      const m = HEAD.exec(p.head) || [];
      p.item = m[1] || '';
      p.itemNome = (m[2] || '').trim();
      p.area = (p.head.split(' - ')[0] || '').trim();
      delete p.head;
    }
    return r;
  };
})(typeof window !== 'undefined' ? window : globalThis);

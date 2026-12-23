// Monta o arquivo do Excel aqui mesmo, no aparelho. Nada é enviado para fora.
'use strict';
const Planilha = (() => {
  const x = s => String(s ?? '').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '').replace(/[&<>"]/g, c => '&#' + c.charCodeAt(0) + ';');
  const T = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
  const crc = b => { let c = ~0; for (const v of b) c = T[(c ^ v) & 255] ^ (c >>> 8); return ~c >>> 0; };
  function zip(F) {
    const e = new TextEncoder(), P = [], D = []; let o = 0, dn = 0;
    for (const [nome, txt] of F) {
      const n = e.encode(nome), b = e.encode(txt), h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x800, true); h.setUint16(12, 33, true);
      h.setUint32(14, crc(b), true); h.setUint32(18, b.length, true); h.setUint32(22, b.length, true); h.setUint16(26, n.length, true);
      const d = new DataView(new ArrayBuffer(46)); d.setUint32(0, 0x02014b50, true); d.setUint16(4, 20, true);
      new Uint8Array(d.buffer).set(new Uint8Array(h.buffer, 4, 26), 6); d.setUint32(42, o, true);
      P.push(h.buffer, n, b); D.push(d.buffer, n); o += 30 + n.length + b.length; dn += 46 + n.length;
    }
    const f = new DataView(new ArrayBuffer(22)); f.setUint32(0, 0x06054b50, true); f.setUint16(8, F.length, true); f.setUint16(10, F.length, true); f.setUint32(12, dn, true); f.setUint32(16, o, true);
    return new Blob([...P, ...D, f.buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  const L = 'ABCDEFGHIJKLMNOP', cab = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  // célula: texto, número, ou {f: fórmula, v: valor}; s = estilo
  const cel = (c, l, v, s) => { const r = `r="${L[c]}${l}" s="${s}"`; return v && typeof v === 'object' ? `<c ${r}><f>${x(v.f)}</f><v>${v.v}</v></c>` : typeof v === 'number' ? `<c ${r}><v>${v}</v></c>` : v ? `<c ${r} t="inlineStr"><is><t xml:space="preserve">${x(v)}</t></is></c>` : `<c ${r}/>`; };
  const lin = (l, V, S, h) => `<row r="${l}"${h ? ` ht="${h}" customHeight="1"` : ''}>${V.map((v, c) => cel(c, l, v, Array.isArray(S) ? S[c] : S)).join('')}</row>`;
  const larg = W => `<cols>${W.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols>`;
  const FASES = ['Já comprado', 'Comprar agora', 'Item futuro'];
  const c2 = n => Math.round(n * 100) / 100;
  function monta(itens, CATS, comOpcoes) {
    const fase = i => i.comprado ? FASES[0] : i.estado === 'opcao' ? 'Outra opção' : i.prioridade === 'Necessário agora' ? FASES[1] : FASES[2];
    const R = itens.map(i => ({ ...i, fase: fase(i), q: Math.max(1, +i.qtd || 1), p: +i.preco || 0 })).filter(i => comOpcoes || i.fase !== 'Outra opção');
    const n = R.length + 1, fim = Math.max(n, 2), links = [], rel = [];
    let a = lin(1, ['Situação', 'Categoria', 'Item', 'Marca', 'Modelo', 'Loja', 'Quantidade', 'Preço', 'Total', 'Anúncio', 'Observação'], [1, 1, 1, 1, 1, 1, 10, 11, 11, 1, 1], 24);
    R.forEach((i, k) => { const l = k + 2, u = endereco(i.link);
      a += lin(l, [i.fase, i.categoria, i.item, i.marca, i.modelo, i.loja, i.q, i.p, { f: `G${l}*H${l}`, v: c2(i.q * i.p) }, u ? 'Ver anúncio' : '', i.obs], [2, 2, 3, 2, 2, 2, 6, 4, 4, 5, 2]);
      if (u) { rel.push(`<Relationship Id="rId${rel.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${x(u)}" TargetMode="External"/>`); links.push(`<hyperlink ref="J${l}" r:id="rId${rel.length}"/>`); } });
    const lista = `${cab}<worksheet ${ns}><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0" showGridLines="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>${larg([16, 22, 32, 15, 44, 16, 12, 14, 14, 14, 70])}<sheetData>${a}</sheetData><autoFilter ref="A1:K${n}"/>${links.length ? `<hyperlinks>${links.join('')}</hyperlinks>` : ''}<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/></worksheet>`;
    const soma = (c, f) => c2(R.filter(i => (!c || i.categoria === c) && f.includes(i.fase)).reduce((t, i) => t + i.q * i.p, 0));
    const cats = [...CATS, ...new Set(R.map(i => i.categoria).filter(c => c && !CATS.includes(c)))], ini = 5, ult = ini + cats.length - 1;
    let b = lin(1, ['Casa Nova: resumo da lista'], 7, 30) + lin(2, [`Gerado em ${new Date().toLocaleDateString('pt-BR')}. Preços sem frete, montagem nem instalação.`], 0) + lin(4, ['Categoria', ...FASES, 'Total'], [1, 11, 11, 11, 11], 24);
    cats.forEach((c, k) => { const l = ini + k; b += lin(l, [c, ...FASES.map((f, j) => ({ f: `SUMIFS(Lista!$I$2:$I$${fim},Lista!$B$2:$B$${fim},$A${l},Lista!$A$2:$A$${fim},${L[j + 1]}$4)`, v: soma(c, [f]) })), { f: `SUM(B${l}:D${l})`, v: soma(c, FASES) }], [2, 4, 4, 4, 4]); });
    b += lin(ult + 1, ['Total', ...[0, 1, 2, 3].map(j => ({ f: `SUM(${L[j + 1]}${ini}:${L[j + 1]}${ult})`, v: soma('', j < 3 ? [FASES[j]] : FASES) }))], [8, 9, 9, 9, 9], 22);
    if (comOpcoes) b += lin(ult + 3, ['As linhas com "Outra opção", na aba Lista, não entram nestes totais.'], 0);
    const resumo = `${cab}<worksheet ${ns}><sheetViews><sheetView tabSelected="1" workbookViewId="0" showGridLines="0"/></sheetViews>${larg([30, 18, 18, 18, 18])}<sheetData>${b}</sheetData><pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape"/></worksheet>`;
    const fo = (z, o = '') => `<font>${o}<sz val="${z}"/>`, br = '<border><left/><right/><top/><bottom/><diagonal/></border>';
    const est = `${cab}<styleSheet ${ns.split(' xmlns:r')[0]}><numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;R$&quot;\\ #,##0.00"/></numFmts><fonts count="5">${fo(11)}<name val="Arial"/></font>${fo(11, '<b/>')}<color rgb="FFFFFFFF"/><name val="Arial"/></font>${fo(11, '<b/>')}<name val="Arial"/></font>${fo(11, '<u/>')}<color rgb="FF1D3FB5"/><name val="Arial"/></font>${fo(18, '<b/>')}<color rgb="FF1D3FB5"/><name val="Arial"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1D3FB5"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEDF1FD"/></patternFill></fill></fills><borders count="2">${br}<border><left/><right/><top/><bottom style="thin"><color rgb="FFD5DCF2"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="12">${[[0, 0, 0, 0], [0, 1, 2, 0], [0, 0, 0, 1], [0, 2, 0, 1], [164, 0, 0, 1], [0, 3, 0, 1], [0, 0, 0, 1], [0, 4, 0, 0], [0, 2, 3, 1], [164, 2, 3, 1], [0, 1, 2, 0], [0, 1, 2, 0]].map(([f, t, p, d], k) => `<xf numFmtId="${f}" fontId="${t}" fillId="${p}" borderId="${d}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"${k === 6 || k === 10 ? ' horizontal="center"' : k === 11 ? ' horizontal="right"' : ''}${k === 2 || k === 3 ? ' wrapText="1"' : ''}/></xf>`).join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
    const R0 = 'http://schemas.openxmlformats.org/package/2006/relationships', O = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', M = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
    return zip([
      ['[Content_Types].xml', `${cab}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${M}sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${M}worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="${M}worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${M}styles+xml"/></Types>`],
      ['_rels/.rels', `${cab}<Relationships xmlns="${R0}"><Relationship Id="rId1" Type="${O}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
      ['xl/workbook.xml', `${cab}<workbook ${ns}><sheets><sheet name="Resumo" sheetId="1" r:id="rId1"/><sheet name="Lista" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">Lista!$A$1:$K$${n}</definedName><definedName name="_xlnm.Print_Titles" localSheetId="1">Lista!$1:$1</definedName></definedNames><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`],
      ['xl/_rels/workbook.xml.rels', `${cab}<Relationships xmlns="${R0}"><Relationship Id="rId1" Type="${O}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${O}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="${O}/styles" Target="styles.xml"/></Relationships>`],
      ['xl/styles.xml', est], ['xl/worksheets/sheet1.xml', resumo], ['xl/worksheets/sheet2.xml', lista],
      ...(rel.length ? [['xl/worksheets/_rels/sheet2.xml.rels', `${cab}<Relationships xmlns="${R0}">${rel.join('')}</Relationships>`]] : [])]);
  }
  const endereco = l => { try { const u = new URL(l); return u.protocol === 'https:' && u.href.length < 2000 ? u.href : ''; } catch { return ''; } };
  function baixa(blob, nome) { const a = document.createElement('a'), u = URL.createObjectURL(blob); a.href = u; a.download = nome; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 60000); }
  return { monta, baixa };
})();

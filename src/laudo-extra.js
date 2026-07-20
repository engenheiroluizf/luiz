/* ============================================================================
   LAUDO DE AVALIAÇÃO EXTRAJUDICIAL — padrão Santos Engenharia (modelo real)
   Reproduz o layout do laudo de referência do Luiz (ex.: GALPÃO-VOT-105-R00):
   RESUMO em tabelas → seções 1 a 11 (título negrito sublinhado) → Anexos I a V.
   Times New Roman 12pt, visual sóbrio, sem sumário (abre no Word sem avisos).
   ============================================================================ */

import {
  Document, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, BorderStyle, AlignmentType, Header, Footer,
  PageNumber, ImageRun, ShadingType, VerticalAlign, TabStopType,
} from 'docx';
import {
  fmtBRL, fmtNum, extensoReais, FUND_REGRESSAO, grauFundamentacao, grauPrecisao, PERITO,
} from './laudo.js';

const FONT = 'Times New Roman';
const CINZA = 'D9D9D9';

export function buildLaudoExtra(C) {
  const R = (text, o = {}) => new TextRun(Object.assign({ text, font: FONT, size: 24 }, o));
  const P = (text, o = {}) => new Paragraph(Object.assign({
    children: [R(text, o.run || {})],
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 120, line: 300 },
  }, o.par || {}));
  const bullet = t => new Paragraph({
    children: [R(t)], bullet: { level: 0 },
    alignment: AlignmentType.JUSTIFIED, spacing: { after: 80, line: 280 },
  });
  const spacer = (after = 160) => new Paragraph({ children: [], spacing: { after } });
  const center = (t, run = {}, before = 0, after = 120) =>
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before, after }, children: [R(t, run)] });

  // Título de seção no estilo do modelo: "1. <TAB> IDENTIFICAÇÃO..." negrito sublinhado
  const TITULO = (numero, texto) => new Paragraph({
    spacing: { before: 320, after: 200 },
    tabStops: [{ type: TabStopType.LEFT, position: 567 }],
    children: [
      R(numero + '.', { bold: true }),
      new TextRun({ text: '\t', font: FONT, size: 24, bold: true }),
      R(texto, { bold: true, underline: {} }),
    ],
  });
  const SUBTITULO = (numero, texto) => new Paragraph({
    spacing: { before: 240, after: 160 },
    children: [R(numero + ' — ' + texto, { bold: true, underline: {} })],
  });
  const ROTULO = t => P(t + ':', { run: { bold: true }, par: { spacing: { before: 160, after: 80 } } });

  const borda = { style: BorderStyle.SINGLE, size: 4, color: '000000' };
  const bordas = { top: borda, bottom: borda, left: borda, right: borda };
  function cell(content, o = {}) {
    const paras = Array.isArray(content) ? content : [new Paragraph({
      children: [R(String(content), Object.assign({ size: o.size || 20 }, o.run || {}))],
      alignment: o.align || AlignmentType.CENTER, spacing: { after: 30, before: 30 },
    })];
    return new TableCell({
      children: paras, borders: bordas, verticalAlign: VerticalAlign.CENTER,
      shading: o.fill ? { type: ShadingType.CLEAR, fill: o.fill } : undefined,
      width: o.width ? { size: o.width, type: WidthType.PERCENTAGE } : undefined,
      columnSpan: o.span, margins: { left: 80, right: 80, top: 30, bottom: 30 },
    });
  }
  const rotCell = (t, w, span) => cell(t, { fill: CINZA, run: { bold: true }, width: w, span, size: 18 });
  const tabela = rows => new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows });
  const linha = cells => new TableRow({ children: cells });

  // Tabela "formulário" do RESUMO: linha de rótulos (cinza) + linha de valores
  function formTabela(pares) { // [[ [rot, w], ... ], [ [val, w], ... ], ...] alternando
    return tabela(pares.map((cols, i) => linha(cols.map(([t, w, span]) =>
      i % 2 === 0 ? rotCell(t, w, span) : cell(t, { width: w, span, size: 20 })))));
  }
  function dataTable(headers, rows, widths, alignFirstLeft = false) {
    return tabela([
      linha(headers.map((h, i) => rotCell(h, widths && widths[i]))),
      ...rows.map(r => linha(r.map((c, i) => cell(c, {
        width: widths && widths[i], size: 18,
        align: alignFirstLeft && i === 0 ? AlignmentType.LEFT : AlignmentType.CENTER,
      })))),
    ]);
  }

  /* ------------------------------- RESUMO -------------------------------- */
  function resumo() {
    const im = C.imovel;
    const areas = [
      im.areaConstruida ? 'Área construída de ' + fmtNum(im.areaConstruida) + ' m²' : null,
      im.areaTerreno ? 'Área Terreno de ' + fmtNum(im.areaTerreno) + ' m²' : null,
      im.areaPrivativa ? 'Área privativa de ' + fmtNum(im.areaPrivativa) + ' m²' : null,
      im.areaTotal ? 'Área total de ' + fmtNum(im.areaTotal) + ' m²' : null,
    ].filter(Boolean).join(' e ') || '—';
    const c = [];
    c.push(center('RESUMO', { bold: true, size: 28, underline: {} }, 0, 200));
    c.push(formTabela([
      [['Endereço do Imóvel', 100]], [[im.endereco || '—', 100]],
      [['Cidade', 70], ['UF', 30]], [[C.cidade || '—', 70], [C.uf || '—', 30]],
      [['Objetivo da Avaliação', 100]], [[C.objetivo || 'Determinação do Valor de Mercado de Compra e Venda', 100]],
      [['Finalidade da Avaliação', 100]], [[(C.solicitante && C.solicitante.finalidade || '—').toUpperCase(), 100]],
      [['Solicitante e/ou Interessado', 100]], [[C.solicitante && C.solicitante.nome || '—', 100]],
      [['Proprietário', 100]], [[C.proprietario || '—', 100]],
    ]));
    c.push(spacer(120));
    c.push(formTabela([
      [['Tipo de Imóvel', 40], ['Área do Imóvel', 60]],
      [[im.tipo || '—', 40], [areas, 60]],
    ]));
    c.push(spacer(120));
    const gf = grauFundamentacao(C.fundamentacao.itens);
    c.push(formTabela([
      [['Metodologia', 50], ['Especificação (fundamentação)', 50]],
      [[C.metodoRotulo, 50], ['Grau de Fundamentação ' + gf.grau.replace('Grau ', ''), 50]],
    ]));
    c.push(spacer(120));
    c.push(tabela([
      linha([rotCell('Valor de Avaliação do Imóvel', 55), rotCell('Classificação Quanto a Liquidez do Imóvel', 45)]),
      linha([
        cell([
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 40, after: 20 }, children: [R(fmtBRL(C.conclusao.valorAdotado), { bold: true, size: 24 })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 }, children: [R('(' + extensoReais(C.conclusao.valorAdotado) + ')', { italics: true, size: 20 })] }),
        ], { width: 55 }),
        cell(C.liquidez || '—', { width: 45, size: 24, run: { bold: true } }),
      ]),
    ]));
    c.push(spacer(120));
    c.push(formTabela([
      [['Nome do Responsável Técnico', 34], ['CPF do RT', 22], ['Formação do RT', 22], ['CREA do RT', 22]],
      [[PERITO.nome, 34], [PERITO.cpf, 22], ['ENG. CIVIL', 22], [PERITO.creaNumero, 22]],
    ]));
    c.push(spacer(400));
    c.push(center('_________________________________________', {}, 200, 40));
    c.push(center('Assinatura do Responsável Técnico', { size: 20 }, 0, 160));
    c.push(center(C.assinatura.cidade + ', ' + C.assinatura.data + '.', { size: 22 }, 80, 40));
    c.push(center('Local/Data', { size: 18, italics: true }, 0, 0));
    return c;
  }

  /* --------------------------- SEÇÕES 1 a 11 ----------------------------- */
  function corpo() {
    const im = C.imovel; const c = [];

    c.push(TITULO(1, 'IDENTIFICAÇÃO DO SOLICITANTE'));
    c.push(P(C.solicitante && C.solicitante.nome || '—'));

    c.push(TITULO(2, 'FINALIDADE'));
    c.push(P(C.solicitante && C.solicitante.finalidade || '—'));

    c.push(TITULO(3, 'OBJETIVO'));
    c.push(P(C.objetivo || 'Determinação do valor de mercado de compra e venda.'));

    c.push(TITULO(4, 'PRESSUPOSTOS, RESSALVAS E CONDIÇÕES LIMITANTES'));
    c.push(P('Este Laudo fundamenta-se no que estabelecem as normas técnicas da ABNT, Avaliação de Bens, registradas no INMETRO como NBR 14653 – Parte 1 (Procedimentos Gerais) e Parte 2 (Imóveis Urbanos), e baseia-se:'));
    c.push(bullet('Na documentação fornecida: ' + (im.matricula || '—') + '.'));
    c.push(bullet('Em informações constatadas "in loco" quando da vistoria ao imóvel, realizada em ' + (C.vistoria.data || '—') + '.'));
    c.push(bullet('Em informações obtidas junto a agentes do mercado imobiliário local (vendedores, compradores, intermediários, etc.).'));
    c.push(P('Na presente avaliação considerou-se que toda a documentação pertinente se encontrava correta e devidamente regularizada.'));
    c.push(P('Não foram efetuadas investigações quanto à correção dos documentos fornecidos; as observações "in loco" foram feitas sem instrumentos de medição; as informações obtidas foram tomadas como de boa-fé.'));

    c.push(TITULO(5, 'IDENTIFICAÇÃO E CARACTERIZAÇÃO DO IMÓVEL AVALIANDO'));
    const idl = [
      ['Tipo do bem', im.tipo], ['Matrícula n.º', im.matricula],
      ['Ocupante do imóvel', C.ocupante], ['Endereço', im.endereco],
      ['Cidade', [C.cidade, C.uf].filter(Boolean).join(' ') + (C.bairro ? ' – Bairro ' + C.bairro : '')],
      ['Área total terreno (m²)', im.areaTerreno ? fmtNum(im.areaTerreno) + ' m²' : null],
      ['Área construída (m²)', im.areaConstruida ? fmtNum(im.areaConstruida) + ' m²' : null],
      ['Área privativa (m²)', im.areaPrivativa ? fmtNum(im.areaPrivativa) + ' m²' : null],
      ['Área total (m²)', im.areaTotal ? fmtNum(im.areaTotal) + ' m²' : null],
    ];
    idl.filter(x => x[1]).forEach(([k, v]) => c.push(new Paragraph({
      spacing: { after: 60 }, alignment: AlignmentType.JUSTIFIED,
      children: [R(k + ': ', { bold: true }), R(String(v))],
    })));
    if (C.regiao && C.regiao.contextualizacao) {
      c.push(ROTULO('Caracterização da região'));
      C.regiao.contextualizacao.split(/\n{2,}/).forEach(t => c.push(P(t.trim())));
    }
    if (C.caracterizacaoImovel) {
      c.push(ROTULO('Caracterização do Imóvel'));
      C.caracterizacaoImovel.split(/\n{2,}/).forEach(t => c.push(P(t.trim())));
    }
    if (C.caracterizacaoTerreno) {
      c.push(ROTULO('Caracterização do Terreno'));
      C.caracterizacaoTerreno.split(/\n{2,}/).forEach(t => c.push(P(t.trim())));
    }
    if (C.coordenadas) c.push(P('Fonte: Google Maps — Localização: ' + C.coordenadas, { run: { size: 20, italics: true } }));

    c.push(TITULO(6, 'DIAGNÓSTICO DE MERCADO'));
    (C.diagnosticoMercado || '—').split(/\n{2,}/).forEach(t => c.push(P(t.trim())));
    if (C.liquidez) c.push(P('Diante do cenário econômico, das condições de oferta e demanda local e dos atributos específicos do imóvel, a liquidez é classificada como ' + C.liquidez.toUpperCase() + '.', { run: { bold: true } }));

    c.push(TITULO(7, 'INDICAÇÃO DO MÉTODO E PROCEDIMENTOS'));
    (C.metodoTexto || '—').split(/\n{2,}/).forEach(t => c.push(P(t.trim())));

    c.push(TITULO(8, C.tituloAvaliacao || 'AVALIAÇÃO DO TERRENO'));
    (C.avaliacaoTexto || '').split(/\n{2,}/).filter(Boolean).forEach(t => c.push(P(t.trim())));
    if (C.variaveis && C.variaveis.length) {
      c.push(P('Após os tratamentos, homogeneizações e testes através de estatística inferencial, foi desenvolvido um modelo de regressão, onde as seguintes variáveis mostraram-se consistentes e significativas:'));
      C.variaveis.forEach(v => c.push(P(v, { par: { spacing: { after: 100, line: 280 } }, run: { size: 22 } })));
    }
    c.push(P('O modelo inferencial que mostrou melhor ajuste aos pontos da amostra encontra-se detalhadamente apresentado no Anexo II.'));

    c.push(SUBTITULO('8.1', 'ESPECIFICAÇÃO E FUNDAMENTAÇÃO DO MÉTODO'));
    const gf = grauFundamentacao(C.fundamentacao.itens);
    c.push(P('Grau de Fundamentação do Método Comparativo: ' + gf.grau + ' (' + gf.pontos + ' pontos).', { run: { bold: true } }));
    c.push(center('TABELA DE FUNDAMENTAÇÃO - NBR 14653-2', { bold: true, size: 20 }, 120, 80));
    c.push(tabela([
      linha([rotCell('Item', 4), rotCell('Descrição', 24), rotCell('Grau III (3 pts)', 24), rotCell('Grau II (2 pts)', 24), rotCell('Grau I (1 pt)', 24)]),
      ...FUND_REGRESSAO.map((f, i) => {
        const att = C.fundamentacao.itens[i];
        const mk = (txt, g) => cell(txt, { width: 24, size: 14, fill: att === g ? CINZA : undefined, run: att === g ? { bold: true } : {}, align: AlignmentType.LEFT });
        return linha([
          cell(String(i + 1), { width: 4, size: 14 }),
          cell(f.item, { width: 24, size: 14, run: { bold: true }, align: AlignmentType.LEFT }),
          mk(f.g3, 3), mk(f.g2, 2), mk(f.g1, 1),
        ]);
      }),
    ]));
    if (C.fundamentacaoObs) c.push(P(C.fundamentacaoObs, { par: { spacing: { before: 120 } }, run: { size: 20 } }));

    c.push(SUBTITULO('8.2', C.tituloResultadoParcial || 'RESULTADO DA AVALIAÇÃO DO LOTE PADRÃO'));
    const sd = C.sisdea || {};
    if (C.dadosAvaliando && C.dadosAvaliando.length) {
      c.push(P('Dados do imóvel avaliando e resultados para o intervalo de confiança ao nível de ' + (sd.nivelConfianca || 80) + '%:'));
      c.push(ROTULO('Dados do imóvel avaliando'));
      c.push(dataTable(['Variável', 'Conteúdo', 'Extrapolação'],
        C.dadosAvaliando.map(a => [a.variavel, a.conteudo, a.extrapolacao || 'Não']), [40, 35, 25]));
      c.push(spacer(120));
    }
    if (sd.valorUnitCentral != null) {
      const ampInf = (sd.valorUnitCentral - sd.valorUnitMin) / sd.valorUnitCentral * 100;
      const ampSup = (sd.valorUnitMax - sd.valorUnitCentral) / sd.valorUnitCentral * 100;
      const gp = grauPrecisao(sd.valorUnitMin, sd.valorUnitCentral, sd.valorUnitMax);
      c.push(dataTable(['Estimativa', 'Valor unitário (R$/m²)', 'Amplitude', 'Grau de Precisão'], [
        ['Valor Mínimo', fmtNum(sd.valorUnitMin), fmtNum(ampInf) + '%', ''],
        ['Valor Médio', fmtNum(sd.valorUnitCentral), '-', gp.grau.replace('Grau ', '')],
        ['Valor Máximo', fmtNum(sd.valorUnitMax), fmtNum(ampSup) + '%', ''],
      ], [25, 30, 22, 23]));
      c.push(spacer(120));
    }
    const ca = C.campoArbitrio;
    if (ca && ca.valorUnitBase != null) {
      const pct = ca.pct != null ? ca.pct : 15;
      const areaRef = ca.areaReferencia || im.areaTerreno || 1;
      const vMin = ca.valorUnitBase * (1 - pct / 100), vMax = ca.valorUnitBase * (1 + pct / 100);
      c.push(P('Resultados para o Campo de Arbítrio (+/- ' + fmtNum(pct, 0) + '%):'));
      c.push(dataTable(['', 'Valor unitário (R$/m²)', 'Valor Total (R$)', 'Amplitude %'], [
        ['Valor Mínimo', fmtBRL(vMin), fmtBRL(vMin * areaRef), '-' + fmtNum(pct, 0) + '%'],
        ['Valor Médio', fmtBRL(ca.valorUnitBase), fmtBRL(ca.valorUnitBase * areaRef), ''],
        ['Valor Máximo', fmtBRL(vMax), fmtBRL(vMax * areaRef), fmtNum(pct, 0) + '%'],
      ], [22, 28, 30, 20]));
      c.push(spacer(120));
      if (ca.justificativa) ca.justificativa.split(/\n{2,}/).forEach(t => c.push(P(t.trim())));
      if (ca.valorUnitAdotado != null) {
        c.push(P('Portanto, o preço unitário adotado foi de ' + fmtBRL(ca.valorUnitAdotado) + '/m². O valor total adotado (' +
          fmtNum(areaRef) + ' m² × ' + fmtBRL(ca.valorUnitAdotado) + '/m²) é de ' + fmtBRL(ca.valorTotalAdotado) +
          ' (' + extensoReais(ca.valorTotalAdotado) + ').', { run: { bold: true } }));
      }
    }

    if (C.custoReedicao) {
      const cr = C.custoReedicao;
      c.push(TITULO(9, 'CUSTO DE REEDIÇÃO'));
      (cr.texto || '').split(/\n{2,}/).filter(Boolean).forEach(t => c.push(P(t.trim())));
      const linhas = [
        ['CUB adotado', cr.cubValor != null ? fmtBRL(cr.cubValor) + '/m²' + (cr.cubReferencia ? '  (' + cr.cubReferencia + ')' : '') : null],
        ['Área construída considerada', cr.area != null ? fmtNum(cr.area) + ' m²' : null],
        ['Custos não contemplados no CUB', cr.custosNaoContempladosPct != null ? fmtNum(cr.custosNaoContempladosPct) + '%' : null],
        ['BDI', cr.bdi != null ? fmtNum(cr.bdi) + '%' : null],
        ['Idade aparente / vida útil', cr.idade != null ? cr.idade + ' anos / ' + (cr.vidaUtil || '—') + ' anos' : null],
        ['Estado de conservação', cr.estadoConservacao],
        ['Depreciação (Ross-Heidecke)', cr.depreciacaoPct != null ? fmtNum(cr.depreciacaoPct) + '%' : null],
        ['Valor da benfeitoria (depreciado)', cr.valorBenfeitoria != null ? fmtBRL(cr.valorBenfeitoria) : null],
      ].filter(x => x[1]);
      if (linhas.length) {
        c.push(tabela(linhas.map(([k, v]) => linha([
          rotCell(k, 55), cell(v, { width: 45, size: 20, align: AlignmentType.LEFT }),
        ]))));
        c.push(spacer(120));
      }
      if (C.fatorComercializacao && C.fatorComercializacao.justificativa) {
        c.push(ROTULO('Cálculo Fundamentado do Fator de Comercialização'));
        c.push(P(C.fatorComercializacao.justificativa));
      }
    }

    const co = C.conclusao;
    c.push(TITULO(C.custoReedicao ? 10 : 9, 'CONCLUSÃO'));
    c.push(P('Fundamentados nos elementos e condições consignados no presente Laudo de Avaliação, atribuímos ao imóvel em questão, na presente data, tendo como data de referência do modelo ' + (co.dataReferencia || '—') + ', o valor de ' + (C.objetivoCurto || 'compra e venda') + ':'));
    const linhasConc = [
      ['Avaliação do Terreno', co.valorTerreno != null ? fmtBRL(co.valorTerreno) : null],
      ['Avaliação da Benfeitoria', co.valorBenfeitoria != null ? fmtBRL(co.valorBenfeitoria) : null],
      ['Fator de Comercialização', co.fc != null ? fmtNum(co.fc) : null],
      ['Valor final', co.valorFinal != null ? fmtBRL(co.valorFinal) : null],
    ].filter(x => x[1]);
    if (linhasConc.length) {
      c.push(tabela(linhasConc.map(([k, v]) => linha([
        rotCell(k, 55), cell(v, { width: 45, size: 22, run: k === 'Valor final' ? { bold: true } : {} }),
      ]))));
      if (co.valorTerreno != null && co.valorBenfeitoria != null) c.push(P('Valor final = (AT + AB) × FC', { par: { spacing: { before: 80 } }, run: { size: 20, italics: true } }));
      c.push(spacer(120));
    }
    c.push(P((co.observacao || 'Arredondando em até 1%, conforme admite a NBR 14653-1,') + ' atribuímos ao imóvel em questão, na presente data, o valor de:'));
    c.push(center(fmtBRL(co.valorAdotado), { bold: true, size: 32 }, 120, 40));
    c.push(center('(' + extensoReais(co.valorAdotado) + ')', { italics: true, size: 24 }, 0, 200));

    c.push(TITULO(C.custoReedicao ? 11 : 10, 'ANEXOS'));
    (C.anexosLista || []).forEach((a, i) => c.push(new Paragraph({
      spacing: { after: 60 }, tabStops: [{ type: TabStopType.LEFT, position: 1701 }],
      children: [R('Anexo ' + ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII'][i] + ':', { bold: true }), new TextRun({ text: '\t', font: FONT, size: 24 }), R(a)],
    })));

    c.push(spacer(400));
    c.push(center(C.assinatura.cidade + ', ' + C.assinatura.data + '.', {}, 200, 300));
    c.push(center('_________________________________________', {}, 200, 40));
    c.push(center('Responsável Técnico', { size: 20 }, 0, 40));
    c.push(center(PERITO.nome, { bold: true }, 0, 30));
    c.push(center('CPF: ' + PERITO.cpf, { size: 22 }, 0, 30));
    c.push(center('Engenheiro civil ' + PERITO.creaNumero, { size: 22 }, 0, 0));
    return c;
  }

  /* ------------------------------- ANEXOS -------------------------------- */
  const quebra = t => new Paragraph({
    pageBreakBefore: true, alignment: AlignmentType.CENTER, spacing: { after: 60 },
    children: [R(t, { bold: true, size: 28, underline: {} })],
  });

  function anexos() {
    const c = [];
    // ANEXO I — dados amostrais
    c.push(quebra('ANEXO I'));
    c.push(center('Tabela de Dados Amostrais', { bold: true, size: 24 }, 0, 200));
    const els = (C.amostra && C.amostra.elementos) || [];
    if (els.length) {
      c.push(dataTable(
        ['ID', 'Endereço / Bairro', 'Área (m²)', 'Valor (R$)', 'VU (R$/m²)', 'Informante / Fonte'],
        els.map((e, i) => [String(e.id || i + 1), e.endereco, fmtNum(e.area), fmtNum(e.valor), fmtNum(e.valor / e.area), [e.informante, e.fonte].filter(Boolean).join(' — ')]),
        [6, 32, 11, 14, 12, 25], true));
      if (C.amostra.observacao) c.push(P(C.amostra.observacao, { par: { spacing: { before: 120 } }, run: { size: 20, italics: true } }));
    } else c.push(P('[Inserir aqui a tabela de dados amostrais.]', { run: { italics: true } }));

    // ANEXO II — cálculos / SisDEA
    c.push(quebra('ANEXO II'));
    c.push(center('Cálculos — modelos de regressão, tratamentos estatísticos e projeções de valor', { bold: true, size: 24 }, 0, 200));
    const sd = C.sisdea;
    if (sd && (sd.funcaoEstimativa || sd.coefDeterminacao)) {
      if (sd.funcaoEstimativa) {
        c.push(ROTULO('Equação de regressão / função estimativa'));
        c.push(P(sd.funcaoEstimativa, { run: { size: 20 } }));
      }
      const stats = [
        ['Coeficiente de correlação', sd.coefCorrelacao],
        ['Coeficiente de determinação', sd.coefDeterminacao],
        ['Nível de confiança', sd.nivelConfianca ? sd.nivelConfianca + '%' : null],
        ['Total de dados pesquisados', C.totalPesquisado],
        ['Dados utilizados no modelo', C.totalUtilizado],
      ].filter(x => x[1]);
      if (stats.length) {
        c.push(spacer(120));
        c.push(tabela(stats.map(([k, v]) => linha([rotCell(k, 55), cell(String(v), { width: 45, size: 20 })]))));
      }
      c.push(P('O relatório completo do SisDEA (estatísticas descritivas, testes de hipóteses, análise da variância, resíduos, distância de Cook e gráficos de aderência e elasticidade) segue juntado na sequência deste anexo.', { par: { spacing: { before: 160 } } }));
    } else c.push(P('[Juntar aqui o relatório completo do SisDEA.]', { run: { italics: true } }));

    // ANEXO III — fotos
    c.push(quebra('ANEXO III'));
    c.push(center('Documentação Fotográfica', { bold: true, size: 24 }, 0, 200));
    const fotos = C.fotos || [];
    if (fotos.length) {
      fotos.forEach((f, i) => {
        const MAXW = 520, MAXH = 340;
        const dw = f.width || 1200, dh = f.height || 900;
        let w = MAXW, h = Math.round(dh * (MAXW / dw));
        if (h > MAXH) { h = MAXH; w = Math.round(dw * (MAXH / dh)); }
        c.push(new Paragraph({
          alignment: AlignmentType.CENTER, spacing: { before: 160, after: 60 },
          children: [new ImageRun({ data: f.data, transformation: { width: w, height: h }, type: f.tipo === 'png' ? 'png' : 'jpg' })],
        }));
        c.push(center('Foto ' + (i + 1) + ': ' + (f.legenda || 'Registro da vistoria'), { bold: true, size: 20 }, 0, 200));
      });
    } else c.push(P('[Inserir aqui a documentação fotográfica.]', { run: { italics: true } }));

    // ANEXO IV — documentação
    c.push(quebra('ANEXO IV'));
    c.push(center('Documentação do Imóvel', { bold: true, size: 24 }, 0, 200));
    const docs = C.documentos || [];
    if (docs.length) docs.forEach(d => c.push(bullet(d.titulo + (d.ref ? ' (' + d.ref + ')' : ''))));
    else c.push(P('[Juntar aqui a documentação do imóvel — matrícula, IPTU etc.]', { run: { italics: true } }));

    // ANEXO V — ART
    c.push(quebra('ANEXO V'));
    c.push(center('ART — Anotação de Responsabilidade Técnica', { bold: true, size: 24 }, 0, 200));
    c.push(P(C.artNumero ? 'ART nº ' + C.artNumero + ' — CREA-SP, juntada na sequência.' : '[Juntar aqui a ART recolhida junto ao CREA-SP.]', { run: C.artNumero ? {} : { italics: true } }));
    return c;
  }

  /* ------------------------------ documento ------------------------------ */
  const cab = new Header({ children: [
    new Paragraph({
      alignment: AlignmentType.CENTER, spacing: { after: 60 },
      border: { bottom: { color: '000000', style: BorderStyle.SINGLE, size: 6, space: 2 } },
      children: [
        R('LAUDO DE AVALIAÇÃO' + (C.codigo ? ' -   ' + C.codigo : ''), { bold: true, size: 20 }),
      ],
    }),
  ] });
  const rod = new Footer({ children: [
    new Paragraph({
      alignment: AlignmentType.CENTER, spacing: { before: 40 },
      children: [
        R(PERITO.empresa + ' — ' + PERITO.nome + ' — Engenheiro Civil — ' + PERITO.crea + '   |   ' + PERITO.fone + '   |   ', { size: 16 }),
        new TextRun({ children: ['Página ', PageNumber.CURRENT], font: FONT, size: 16, bold: true }),
      ],
    }),
  ] });

  const A4 = { page: { size: { width: 11907, height: 16840 }, margin: { top: 567, right: 1559, bottom: 856, left: 1304, header: 284, footer: 400 } } };

  return new Document({
    creator: PERITO.empresa,
    title: 'Laudo de Avaliação' + (C.codigo ? ' — ' + C.codigo : ''),
    styles: { default: { document: { run: { font: FONT, size: 24 } } } },
    sections: [{
      properties: A4,
      headers: { default: cab },
      footers: { default: rod },
      children: [...resumo(), ...corpo(), ...anexos()],
    }],
  });
}

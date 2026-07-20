/* ============================================================================
   LAUDO DE AVALIAÇÃO — SANTOS ENGENHARIA
   Gerador DOCX padrão pericial (judicial/extrajudicial) — NBR 14653 / CPC 473
   Módulo isomórfico: usado pelo aplicativo (navegador) e pelos testes (Node).
   ============================================================================ */

import {
  Document, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, BorderStyle, AlignmentType, HeadingLevel, Header, Footer,
  PageNumber, TableOfContents, ImageRun, ShadingType, VerticalAlign,
} from 'docx';

/* ========================== IDENTIDADE VISUAL ============================= */
export const NAVY = '1d3a5f', ORANGE = 'e8a32c', LBLUE = '2aa7d6', LINE = 'e3e9f0', GREY = '5a6b7d';
const FONT = 'Arial';
export const PERITO = {
  nome: 'LUIZ FERNANDO DOS SANTOS',
  titulo: 'Engenheiro Civil', crea: 'CREA-SP 5069709549',
  creaNumero: '5069709549-SP', cpf: '374.618.018-05',
  empresa: 'SANTOS ENGENHARIA', fone: '(19) 97138-1501', email: 'luizsantosengenharia@gmail.com',
};

/* ============================== HELPERS =================================== */
export const fmtBRL = n => 'R$ ' + Number(n).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
export const fmtNum = (n, d = 2) => Number(n).toLocaleString('pt-BR', { minimumFractionDigits: d, maximumFractionDigits: d });
const ROMANOS = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'];

export function extensoInteiro(n) {
  const u = ['', 'um', 'dois', 'três', 'quatro', 'cinco', 'seis', 'sete', 'oito', 'nove', 'dez', 'onze', 'doze', 'treze', 'quatorze', 'quinze', 'dezesseis', 'dezessete', 'dezoito', 'dezenove'];
  const d = ['', '', 'vinte', 'trinta', 'quarenta', 'cinquenta', 'sessenta', 'setenta', 'oitenta', 'noventa'];
  const c = ['', 'cento', 'duzentos', 'trezentos', 'quatrocentos', 'quinhentos', 'seiscentos', 'setecentos', 'oitocentos', 'novecentos'];
  function ate999(x) {
    if (x === 0) return '';
    if (x === 100) return 'cem';
    const s = [];
    if (x >= 100) { s.push(c[Math.floor(x / 100)]); x %= 100; }
    if (x >= 20) { s.push(d[Math.floor(x / 10)]); x %= 10; }
    if (x > 0) s.push(u[x]);
    return s.join(' e ');
  }
  if (n === 0) return 'zero';
  const bil = Math.floor(n / 1e9), mil2 = Math.floor((n % 1e9) / 1e6), mil = Math.floor((n % 1e6) / 1e3), rest = n % 1e3;
  const parts = [];
  if (bil) parts.push({ txt: ate999(bil) + (bil === 1 ? ' bilhão' : ' bilhões'), val: bil });
  if (mil2) parts.push({ txt: ate999(mil2) + (mil2 === 1 ? ' milhão' : ' milhões'), val: mil2 });
  if (mil) parts.push({ txt: mil === 1 ? 'mil' : ate999(mil) + ' mil', val: mil });
  if (rest) parts.push({ txt: ate999(rest), val: rest });
  let out = '';
  for (let i = 0; i < parts.length; i++) {
    if (i === 0) out = parts[i].txt;
    // "e" antes do último grupo só quando ele é < 100 ou centena redonda (norma culta)
    else if (i === parts.length - 1 && (parts[i].val < 100 || parts[i].val % 100 === 0)) out += ' e ' + parts[i].txt;
    else out += ', ' + parts[i].txt;
  }
  return out;
}
export function extensoReais(v) {
  const int = Math.floor(v), cent = Math.round((v - int) * 100);
  let s = '';
  if (int > 0) {
    s = extensoInteiro(int);
    if (int % 1e6 === 0 && int >= 1e6) s += ' de reais';
    else s += int === 1 ? ' real' : ' reais';
  }
  if (cent > 0) s += (int > 0 ? ' e ' : '') + extensoInteiro(cent) + (cent === 1 ? ' centavo' : ' centavos');
  return s || 'zero reais';
}

/* ===================== TABELAS NBR 14653-2 ================================ */
export const FUND_REGRESSAO = [
  { item: 'Caracterização do imóvel avaliando', g3: 'Completa quanto a todas as variáveis analisadas', g2: 'Completa quanto às variáveis utilizadas no modelo', g1: 'Adoção de situação paradigma' },
  { item: 'Quantidade mínima de dados de mercado efetivamente utilizados', g3: '6 (k+1), onde k é o número de variáveis independentes', g2: '4 (k+1)', g1: '3 (k+1)' },
  { item: 'Identificação dos dados de mercado', g3: 'Informações de todos os dados e variáveis, com foto e características conferidas pelo autor do laudo', g2: 'Informações de todos os dados e variáveis analisados', g1: 'Informações dos dados e variáveis efetivamente utilizados no modelo' },
  { item: 'Extrapolação', g3: 'Não admitida', g2: 'Admitida para apenas uma variável, nos limites do item 9.2.1 da Norma', g1: 'Admitida, nos limites do item 9.2.1 da Norma' },
  { item: 'Nível de significância máximo para a rejeição da hipótese nula de cada regressor (teste bicaudal)', g3: '10%', g2: '20%', g1: '30%' },
  { item: 'Nível de significância máximo admitido para a rejeição da hipótese nula do modelo (teste F de Snedecor)', g3: '1%', g2: '2%', g1: '5%' },
];
export function grauFundamentacao(itens) {
  const pontos = itens.reduce((a, b) => a + b, 0);
  const ob = [itens[1], itens[3], itens[4], itens[5]]; // itens 2, 4, 5 e 6
  let grau = 'Fora de especificação quanto à fundamentação';
  if (pontos >= 16 && ob.every(x => x === 3)) grau = 'Grau III';
  else if (pontos >= 10 && ob.every(x => x >= 2)) grau = 'Grau II';
  else if (pontos >= 6 && itens.every(x => x >= 1)) grau = 'Grau I';
  return { pontos, grau };
}
export function grauPrecisao(min, central, max) {
  const amp = ((max - min) / central) * 100;
  let grau = 'Fora de especificação quanto à precisão';
  if (amp <= 30) grau = 'Grau III'; else if (amp <= 40) grau = 'Grau II'; else if (amp <= 50) grau = 'Grau I';
  return { amp, grau };
}

/* ============================ GERADOR ===================================== */
export function buildLaudo(CONFIG) {
  const JUD = CONFIG.modo === 'judicial';

  const R = (text, opts = {}) => new TextRun(Object.assign({ text, font: FONT, size: 22 }, opts));
  const P = (text, opts = {}) => new Paragraph(Object.assign({
    children: [R(text, opts.run || {})],
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 160, line: 340 },
  }, opts.par || {}));
  const bullet = (text) => new Paragraph({
    children: [R(text)], bullet: { level: 0 },
    alignment: AlignmentType.JUSTIFIED, spacing: { after: 120, line: 320 },
  });
  const spacer = (after = 200) => new Paragraph({ children: [], spacing: { after } });

  function H1(text, pageBreak = true) {
    return new Paragraph({
      heading: HeadingLevel.HEADING_1, pageBreakBefore: pageBreak,
      spacing: { before: 240, after: 260 },
      border: { bottom: { color: ORANGE, style: BorderStyle.SINGLE, size: 12, space: 4 } },
      children: [R(text, { bold: true, size: 30, color: NAVY })],
    });
  }
  function H2(text) {
    return new Paragraph({
      heading: HeadingLevel.HEADING_2, spacing: { before: 280, after: 180 },
      children: [R(text, { bold: true, size: 24, color: NAVY })],
    });
  }

  const cellBorders = {
    top: { style: BorderStyle.SINGLE, size: 4, color: LINE },
    bottom: { style: BorderStyle.SINGLE, size: 4, color: LINE },
    left: { style: BorderStyle.SINGLE, size: 4, color: LINE },
    right: { style: BorderStyle.SINGLE, size: 4, color: LINE },
  };
  function cell(content, opts = {}) {
    const paras = Array.isArray(content) ? content : [new Paragraph({
      children: [R(String(content), Object.assign({ size: opts.size || 20 }, opts.run || {}))],
      alignment: opts.align || AlignmentType.LEFT, spacing: { after: 40, before: 40 },
    })];
    return new TableCell({
      children: paras, borders: cellBorders, verticalAlign: VerticalAlign.CENTER,
      shading: opts.fill ? { type: ShadingType.CLEAR, fill: opts.fill } : undefined,
      width: opts.width ? { size: opts.width, type: WidthType.PERCENTAGE } : undefined,
      columnSpan: opts.span, margins: { left: 100, right: 100, top: 40, bottom: 40 },
    });
  }
  const headCell = (t, w) => cell(t, { fill: NAVY, run: { bold: true, color: 'ffffff' }, align: AlignmentType.CENTER, width: w, size: 20 });

  function kvTable(rows, labelW = 30) {
    return new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: rows.filter(r => r[1] !== null && r[1] !== undefined && r[1] !== '').map(([k, v]) => new TableRow({
        children: [
          cell(k, { fill: 'f2f6fa', run: { bold: true, color: NAVY }, width: labelW }),
          cell(String(v), { width: 100 - labelW }),
        ],
      })),
    });
  }
  function dataTable(headers, rows, widths) {
    return new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({ tableHeader: true, children: headers.map((h, i) => headCell(h, widths ? widths[i] : undefined)) }),
        ...rows.map((r, ri) => new TableRow({
          children: r.map((c, i) => cell(c, {
            width: widths ? widths[i] : undefined,
            fill: ri % 2 === 1 ? 'f7fafc' : undefined,
            align: i === 0 ? AlignmentType.CENTER : AlignmentType.LEFT, size: 18,
          })),
        })),
      ],
    });
  }
  function valueBox(titulo, valorFmt, extenso, extra) {
    const paras = [
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 60, after: 40 }, children: [R(titulo, { bold: true, size: 22, color: 'ffffff' })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 }, children: [R(valorFmt, { bold: true, size: 40, color: 'ffffff' })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [R('(' + extenso + ')', { italics: true, size: 21, color: 'ffffff' })] }),
    ];
    if (extra) paras.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [R(extra, { size: 20, color: ORANGE, bold: true })] }));
    return new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [new TableRow({ children: [new TableCell({
        children: paras, shading: { type: ShadingType.CLEAR, fill: NAVY },
        borders: {
          top: { style: BorderStyle.SINGLE, size: 18, color: ORANGE }, bottom: { style: BorderStyle.SINGLE, size: 18, color: ORANGE },
          left: { style: BorderStyle.SINGLE, size: 18, color: ORANGE }, right: { style: BorderStyle.SINGLE, size: 18, color: ORANGE },
        }, margins: { top: 120, bottom: 120, left: 200, right: 200 },
      })] })],
    });
  }

  /* -------- fotos: CONFIG.fotos = [{ data:Uint8Array, width, height, tipo:'jpg'|'png', legenda }] */
  function fotoBlocks() {
    const out = [];
    const fotos = CONFIG.fotos || [];
    if (!fotos.length) {
      out.push(P('[Inserir aqui o registro fotográfico da vistoria.]', { run: { italics: true, color: GREY } }));
      return out;
    }
    fotos.forEach((f, i) => {
      const MAXW = 520, MAXH = 340;
      const dw = f.width || 1200, dh = f.height || 900;
      let w = MAXW, h = Math.round(dh * (MAXW / dw));
      if (h > MAXH) { h = MAXH; w = Math.round(dw * (MAXH / dh)); }
      out.push(new Paragraph({
        alignment: AlignmentType.CENTER, spacing: { before: 160, after: 60 },
        children: [new ImageRun({ data: f.data, transformation: { width: w, height: h }, type: f.tipo === 'png' ? 'png' : 'jpg' })],
      }));
      out.push(new Paragraph({
        alignment: AlignmentType.CENTER, spacing: { after: 200 },
        children: [R('FOTO ' + (i + 1) + ' — ' + (f.legenda || 'Registro da vistoria'), { bold: true, size: 19, color: NAVY })],
      }));
    });
    return out;
  }

  function tabelaFundamentacao(itens) {
    const rows = FUND_REGRESSAO.map((f, i) => {
      const att = itens[i];
      const mk = (txt, g) => cell(txt, { width: 24, size: 16, fill: att === g ? ORANGE : undefined, run: att === g ? { bold: true } : {} });
      return [
        cell(String(i + 1), { width: 4, align: AlignmentType.CENTER, size: 16 }),
        cell(f.item, { width: 24, size: 16, run: { bold: true } }),
        mk(f.g3, 3), mk(f.g2, 2), mk(f.g1, 1),
      ];
    });
    return new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({ tableHeader: true, children: [headCell('Item', 4), headCell('Descrição', 24), headCell('Grau III (3 pts)', 24), headCell('Grau II (2 pts)', 24), headCell('Grau I (1 pt)', 24)] }),
        ...rows.map(r => new TableRow({ children: r })),
      ],
    });
  }

  /* -------- numeração de seções -------- */
  let SEC = 0;
  const secTitle = t => { SEC++; return (JUD ? ROMANOS[SEC - 1] : String(SEC)) + '. ' + t; };
  const sub = (i, t) => SEC + '.' + i + ' — ' + t;

  /* ---------------------------- conteúdo -------------------------------- */
  function capa() {
    const c = [];
    const center = (text, run, before = 0, after = 120) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before, after }, children: [R(text, run)] });
    if (JUD) {
      c.push(center((CONFIG.processo.juizo || '').toUpperCase(), { bold: true, size: 26, color: NAVY }, 600, 60));
      c.push(center('', {}, 0, 1600));
      c.push(center('LAUDO PERICIAL', { bold: true, size: 56, color: NAVY }, 0, 60));
      c.push(center('DE AVALIAÇÃO DE IMÓVEL', { bold: true, size: 32, color: LBLUE }, 0, 200));
      c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 800 }, border: { bottom: { color: ORANGE, style: BorderStyle.SINGLE, size: 24, space: 1 } }, children: [] }));
      const ref = [
        ['AÇÃO', CONFIG.processo.acao],
        ['PROCESSO Nº', CONFIG.processo.numero],
        [CONFIG.processo.rotuloAutor || 'AUTOR', CONFIG.processo.autor],
        [CONFIG.processo.rotuloReu || 'RÉU', CONFIG.processo.reu],
        ['PERITO', PERITO.nome + ' — ' + PERITO.titulo + ' — ' + PERITO.crea],
      ];
      c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [R('R E F E R Ê N C I A', { bold: true, size: 24, color: ORANGE })] }));
      c.push(kvTable(ref, 28));
    } else {
      c.push(center('LAUDO DE AVALIAÇÃO IMOBILIÁRIA', { bold: true, size: 48, color: NAVY }, 1400, 200));
      c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 600 }, border: { bottom: { color: ORANGE, style: BorderStyle.SINGLE, size: 24, space: 1 } }, children: [] }));
      c.push(center(CONFIG.imovel.tipo, { bold: true, size: 30, color: NAVY }, 0, 80));
      c.push(center(CONFIG.imovel.endereco, { size: 24, color: GREY }, 0, 80));
      c.push(center(CONFIG.imovel.matricula, { size: 22, color: GREY }, 0, 600));
      const ref = [
        ['SOLICITANTE', CONFIG.solicitante && CONFIG.solicitante.nome],
        ['CNPJ/CPF', CONFIG.solicitante && CONFIG.solicitante.cnpj],
        ['FINALIDADE', CONFIG.solicitante && CONFIG.solicitante.finalidade],
        ['RESPONSÁVEL TÉCNICO', PERITO.nome + ' — ' + PERITO.titulo + ' — ' + PERITO.crea],
      ];
      c.push(kvTable(ref, 32));
    }
    c.push(center(CONFIG.assinatura.cidade + ', ' + CONFIG.assinatura.data, { size: 22, color: GREY }, 900, 0));
    return c;
  }

  function sumarioEQuadro() {
    const r = CONFIG.resultado;
    const linhas = [];
    const im = CONFIG.imovel;
    linhas.push(['Imóvel', im.tipo + ' — ' + im.endereco]);
    linhas.push(['Matrícula', im.matricula]);
    if (im.areaPrivativa) linhas.push(['Área privativa', fmtNum(im.areaPrivativa) + ' m²']);
    if (im.areaTotal) linhas.push(['Área total', fmtNum(im.areaTotal) + ' m²']);
    if (im.areaTerreno) linhas.push(['Área do terreno', fmtNum(im.areaTerreno) + ' m²']);
    if (im.areaConstruida) linhas.push(['Área construída', fmtNum(im.areaConstruida) + ' m²']);
    linhas.push(['Método', ({ MCDDM: 'Comparativo Direto de Dados de Mercado', evolutivo: 'Evolutivo (terreno + benfeitorias)', involutivo: 'Involutivo' })[CONFIG.metodologia.metodo] || CONFIG.metodologia.metodo]);
    linhas.push(['Data da vistoria', CONFIG.vistoria.data]);
    linhas.push(['Data-base da avaliação', r.dataBase]);
    if (r.valorMin && r.valorMax) linhas.push(['Intervalo (IC ' + (CONFIG.sisdea ? CONFIG.sisdea.nivelConfianca : 80) + '%)', fmtBRL(r.valorMin) + '  a  ' + fmtBRL(r.valorMax)]);
    if (r.valorUnitario) linhas.push(['Valor unitário', fmtBRL(r.valorUnitario) + ' / ' + (r.unidadeReferencia || 'm²')]);
    return [
      new Paragraph({ children: [R('SUMÁRIO', { bold: true, size: 30, color: NAVY })], spacing: { after: 200 }, border: { bottom: { color: ORANGE, style: BorderStyle.SINGLE, size: 12, space: 4 } } }),
      new TableOfContents('Sumário', { hyperlink: true, headingStyleRange: '1-2' }),
      new Paragraph({ children: [R('(No Word: clique no sumário e pressione F9 para atualizar)', { italics: true, size: 18, color: GREY })], spacing: { before: 120 } }),
      H1('QUADRO-RESUMO DA AVALIAÇÃO'),
      kvTable(linhas, 32),
      spacer(240),
      valueBox('VALOR DE MERCADO ADOTADO', fmtBRL(r.valorAdotado), extensoReais(r.valorAdotado), 'Data-base: ' + r.dataBase),
    ];
  }

  function secPreliminares() {
    const c = [H1(secTitle('CONSIDERAÇÕES PRELIMINARES'))];
    let i = 1;
    c.push(H2(sub(i++, 'Apresentação')));
    if (JUD) {
      c.push(P(PERITO.nome + ', ' + PERITO.titulo.toLowerCase() + ', inscrito no ' + PERITO.crea + ', responsável técnico pela ' + PERITO.empresa + ', no exercício do encargo de Perito nomeado por este MM. Juízo' + (CONFIG.processo.nomeacaoRef ? ' (' + CONFIG.processo.nomeacaoRef + ')' : '') + ', vem, respeitosamente, apresentar o presente LAUDO PERICIAL DE AVALIAÇÃO, elaborado em conformidade com as normas técnicas da ABNT e com o art. 473 do Código de Processo Civil.'));
    } else {
      c.push(P(PERITO.nome + ', ' + PERITO.titulo.toLowerCase() + ', inscrito no ' + PERITO.crea + ', responsável técnico pela ' + PERITO.empresa + ', apresenta o presente LAUDO DE AVALIAÇÃO, elaborado em conformidade com as normas técnicas da ABNT.'));
      if (CONFIG.solicitante && CONFIG.solicitante.nome) c.push(P('Solicitante: ' + CONFIG.solicitante.nome + (CONFIG.solicitante.cnpj ? ' (' + CONFIG.solicitante.cnpj + ')' : '') + '. Finalidade: ' + (CONFIG.solicitante.finalidade || 'determinação do valor de mercado') + '.'));
    }
    if (JUD && CONFIG.antecedentes) {
      c.push(H2(sub(i++, 'Antecedentes')));
      CONFIG.antecedentes.split(/\n{2,}/).forEach(par => c.push(P(par.trim())));
    }
    c.push(H2(sub(i++, 'Objetivos')));
    c.push(P(CONFIG.objetivos || ('Constitui objetivo do presente trabalho a determinação do valor de mercado do imóvel adiante caracterizado, na data-base indicada, mediante vistoria, coleta e tratamento de dados de mercado, fornecendo ' + (JUD ? 'ao MM. Juízo' : 'ao solicitante') + ' os elementos técnicos necessários' + (JUD ? ', bem como a resposta conclusiva a todos os quesitos formulados (CPC, art. 473, IV)' : '') + '.')));
    c.push(H2(sub(i++, 'Atividades desenvolvidas')));
    const atividades = (CONFIG.atividades && CONFIG.atividades.length) ? CONFIG.atividades : [
      (JUD ? 'Leitura e análise dos autos e dos documentos apresentados pelas partes;' : 'Análise da documentação fornecida;'),
      'Vistoria ao imóvel avaliando em ' + CONFIG.vistoria.data + ', com levantamento fotográfico;',
      'Pesquisa de dados de mercado na região (elementos comparáveis), com registro de fontes e informantes;',
      'Tratamento científico dos dados por inferência estatística — software SisDEA;',
      'Enquadramento do trabalho nos graus de fundamentação e precisão da NBR 14653-2;',
      'Elaboração do presente laudo.'];
    atividades.forEach(t => c.push(bullet(t)));
    return c;
  }

  function secNormas() {
    const c = [H1(secTitle('NORMAS E LEGISLAÇÃO PERTINENTES'))];
    c.push(P('O presente trabalho foi elaborado em conformidade com as seguintes normas e diplomas legais:'));
    ['ABNT NBR 14653-1:2019 — Avaliação de bens — Parte 1: Procedimentos gerais;',
     'ABNT NBR 14653-2:2011 — Avaliação de bens — Parte 2: Imóveis urbanos;',
     'ABNT NBR 13752:2024 — Perícias de engenharia na construção civil;',
     (JUD ? 'Código de Processo Civil (Lei nº 13.105/2015), em especial os arts. 464 a 480, que regem a prova pericial, e o art. 473, que define o conteúdo do laudo;' : 'Código de Processo Civil (Lei nº 13.105/2015), no que aplicável;'),
     'Normas e recomendações do IBAPE aplicáveis à engenharia de avaliações;',
     'Resoluções do Sistema CONFEA/CREA relativas ao exercício profissional e à ART.'].forEach(t => c.push(bullet(t)));
    if (JUD && /desapropria/i.test(CONFIG.processo.acao || '')) c.push(bullet('Decreto-Lei nº 3.365/1941 — Desapropriações por utilidade pública.'));
    return c;
  }

  function secVistoria() {
    const c = [H1(secTitle('DA VISTORIA (DOS EXAMES)'))];
    c.push(P('Este Perito compareceu ao imóvel em apreço no dia ' + CONFIG.vistoria.data + (CONFIG.vistoria.hora ? ', às ' + CONFIG.vistoria.hora : '') + ', com o objetivo de levantar as características físicas do bem e de seu entorno, colher o registro fotográfico e reunir os elementos necessários à presente análise.'));
    if (CONFIG.vistoria.acompanhantes) c.push(P('Acompanhou a diligência ' + CONFIG.vistoria.acompanhantes + '.'));
    if (JUD && CONFIG.processo.intimacaoVistoriaRef) c.push(P('As partes foram devidamente cientificadas da data, hora e local da vistoria, conforme ' + CONFIG.processo.intimacaoVistoriaRef + ' dos autos.'));
    if (CONFIG.vistoria.observacao) c.push(P(CONFIG.vistoria.observacao));
    c.push(P('Para maior clareza das descrições, considera-se sempre o observador posicionado no interior do imóvel, voltado para a via de acesso.'));
    return c;
  }

  function secDocumentos() {
    const c = [H1(secTitle('DOS DOCUMENTOS ANALISADOS'))];
    c.push(P('Foram analisados os documentos a seguir relacionados, considerados pertinentes ao objeto deste trabalho:'));
    c.push(dataTable(['Nº', 'Documento', 'Origem', 'Referência'],
      (CONFIG.documentos || []).map((d, i) => ['DOC ' + String(i + 1).padStart(2, '0'), d.titulo, d.origem, d.ref || '—']),
      [10, 50, 22, 18]));
    c.push(P('Os documentos foram admitidos como corretos e de boa-fé, não constituindo objeto desta perícia a verificação de sua autenticidade.', { par: { spacing: { before: 200, after: 160 } } }));
    return c;
  }

  function secCaracterizacao() {
    const c = [H1(secTitle('CARACTERIZAÇÃO DA REGIÃO E DO IMÓVEL'))];
    const rg = CONFIG.regiao || {}; const im = CONFIG.imovel;
    c.push(H2(sub(1, 'A região')));
    if (rg.contextualizacao) c.push(P(rg.contextualizacao));
    if (rg.infraestrutura) c.push(P(rg.infraestrutura));
    if (rg.zoneamento) c.push(P('Zoneamento: ' + rg.zoneamento));
    if (rg.poloValorizante || rg.poloDesvalorizante) {
      c.push(P('Para fins do modelo estatístico, foram considerados os seguintes polos de influência:'));
      if (rg.poloValorizante) c.push(bullet('Polo valorizante: ' + rg.poloValorizante + ';'));
      if (rg.poloDesvalorizante) c.push(bullet('Polo desvalorizante: ' + rg.poloDesvalorizante + '.'));
    }
    c.push(H2(sub(2, 'O imóvel avaliando')));
    c.push(kvTable([
      ['Tipo', im.tipo], ['Endereço', im.endereco], ['Matrícula', im.matricula],
      ['Área privativa', im.areaPrivativa ? fmtNum(im.areaPrivativa) + ' m²' : null],
      ['Área comum', im.areaComum ? fmtNum(im.areaComum) + ' m²' : null],
      ['Área total', im.areaTotal ? fmtNum(im.areaTotal) + ' m²' : null],
      ['Área do terreno', im.areaTerreno ? fmtNum(im.areaTerreno) + ' m²' : null],
      ['Área construída', im.areaConstruida ? fmtNum(im.areaConstruida) + ' m²' : null],
      ['Fração ideal', im.fracaoIdeal], ['Vagas', im.vagas],
      ['Idade aparente', im.idadeAparente], ['Estado de conservação', im.estadoConservacao],
      ['Padrão construtivo', im.padraoConstrutivo],
    ]));
    if (im.descricao) c.push(P(im.descricao, { par: { spacing: { before: 200, after: 160 } } }));
    if (im.onus && im.onus.length) {
      c.push(P('Ônus e gravames constatados na matrícula:'));
      im.onus.forEach(o => c.push(bullet(o)));
    }
    c.push(H2(sub(3, 'Registro fotográfico da vistoria')));
    c.push(...fotoBlocks());
    return c;
  }

  function secAnalise() {
    const c = [H1(secTitle('ANÁLISE TÉCNICA'))];
    let i = 1; const m = CONFIG.metodologia; const sd = CONFIG.sisdea; const r = CONFIG.resultado;
    c.push(H2(sub(i++, 'Metodologia adotada')));
    const textos = {
      MCDDM: 'Adotou-se o Método Comparativo Direto de Dados de Mercado (MCDDM), que identifica o valor de mercado do bem por meio do tratamento técnico dos atributos dos elementos comparáveis constituintes da amostra, conforme a NBR 14653-2. Trata-se do método preferencial da Norma sempre que existam dados de mercado em quantidade e qualidade suficientes, condição verificada no presente caso.',
      evolutivo: 'Adotou-se o Método Evolutivo, pelo qual o valor do imóvel é obtido pela soma do valor do terreno (apurado pelo Método Comparativo Direto de Dados de Mercado) com o custo de reedição das benfeitorias (Método da Quantificação de Custo, com base no CUB e depreciação pelo critério de Ross-Heidecke), ajustada pelo fator de comercialização, conforme a NBR 14653-2. O método é indicado quando não há, no mercado, elementos comparáveis do imóvel em sua composição integral.',
      involutivo: 'Adotou-se o Método Involutivo, que identifica o valor de mercado do bem com base no seu aproveitamento eficiente, mediante modelo de estudo de viabilidade técnico-econômica de hipotético empreendimento compatível com as características do imóvel e com as condições do mercado, conforme a NBR 14653-2.',
    };
    c.push(P(textos[m.metodo] || m.metodo));
    if (m.tratamento) c.push(P(m.tratamento));

    c.push(H2(sub(i++, 'Pressupostos e ressalvas')));
    c.push(P('Este laudo fundamenta-se nas normas da ABNT (NBR 14653) e baseia-se:'));
    [(JUD ? 'Na documentação fornecida e constante dos autos;' : 'Na documentação fornecida pelo solicitante;'),
     'Nas constatações efetuadas "in loco" por ocasião da vistoria;',
     'Em informações obtidas junto a agentes do mercado imobiliário local, tomadas como verdadeiras e de boa-fé;',
     'No banco de dados de mercado coletado para este trabalho.'].forEach(t => c.push(bullet(t)));
    c.push(P('Não constituem objeto deste trabalho investigações quanto a vícios ocultos, passivo ambiental ou regularidade documental além do informado nos documentos analisados.'));

    c.push(H2(sub(i++, 'Pesquisa de mercado e amostra')));
    const am = CONFIG.amostra || {};
    if (am.criterios) c.push(P('Critérios da pesquisa: ' + am.criterios));
    if (am.periodoColeta) c.push(P('Período da coleta: ' + am.periodoColeta + '. Todos os elementos possuem fonte, informante e contato registrados, permitindo verificação.'));
    if (am.elementos && am.elementos.length) {
      c.push(dataTable(
        ['Nº', 'Endereço / Bairro', 'Área (m²)', 'Valor (R$)', 'R$/m²', 'Informante / Fonte'],
        am.elementos.map((e, idx) => [String(e.id || idx + 1), e.endereco, fmtNum(e.area), fmtNum(e.valor), fmtNum(e.valor / e.area), (e.informante || '') + (e.fonte ? ' — ' + e.fonte : '')]),
        [5, 33, 10, 13, 11, 28]));
      c.push(P('Amostra com ' + am.elementos.length + ' elementos efetivamente utilizados no modelo. A pesquisa integral (anúncios e fontes) acompanha este laudo como anexo.', { par: { spacing: { before: 160 } } }));
    }

    if (sd && (sd.funcaoEstimativa || sd.valorUnitCentral)) {
      c.push(H2(sub(i++, 'Tratamento estatístico — SisDEA')));
      c.push(P('Os dados foram processados no software SisDEA, por inferência estatística (regressão linear), obtendo-se o modelo de melhor ajuste a seguir:'));
      if (sd.funcaoEstimativa) {
        c.push(new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: [new TableRow({ children: [new TableCell({
          children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 80, after: 80 }, children: [R(sd.funcaoEstimativa, { size: 21, bold: true, color: NAVY })] })],
          shading: { type: ShadingType.CLEAR, fill: 'f2f6fa' },
          borders: { top: { style: BorderStyle.SINGLE, size: 8, color: LBLUE }, bottom: { style: BorderStyle.SINGLE, size: 8, color: LBLUE }, left: { style: BorderStyle.SINGLE, size: 8, color: LBLUE }, right: { style: BorderStyle.SINGLE, size: 8, color: LBLUE } },
          margins: { top: 80, bottom: 80, left: 160, right: 160 },
        })] })] }));
        c.push(spacer(160));
      }
      if (sd.variaveis && sd.variaveis.length) c.push(P('Variáveis do modelo: ' + sd.variaveis.map(v => v.nome || v).join('; ') + '.'));
      const stats = [];
      if (sd.coefDeterminacao) stats.push(['Coeficiente de determinação (R²)', sd.coefDeterminacao]);
      if (sd.coefCorrelacao) stats.push(['Coeficiente de correlação (r)', sd.coefCorrelacao]);
      if (sd.nivelConfianca) stats.push(['Nível de confiança adotado', sd.nivelConfianca + '%']);
      (sd.atributos || []).forEach(a => stats.push(['Atributo do avaliando — ' + a.nome, a.valor]));
      if (stats.length) c.push(kvTable(stats, 46));
      if (sd.valorUnitCentral) {
        c.push(spacer(160));
        c.push(P('Resultados para o valor unitário, com intervalo de confiança de ' + sd.nivelConfianca + '%:'));
        c.push(dataTable(['Mínimo (R$/m²)', 'Valor central (R$/m²)', 'Máximo (R$/m²)'],
          [[fmtNum(sd.valorUnitMin), fmtNum(sd.valorUnitCentral), fmtNum(sd.valorUnitMax)]], [33, 34, 33]));
        c.push(P('O relatório completo do SisDEA (testes de hipóteses, resíduos e gráficos) acompanha este laudo como anexo.', { par: { spacing: { before: 160 } } }));
      }
    }

    const bf = CONFIG.benfeitorias;
    if (bf) {
      c.push(H2(sub(i++, 'Benfeitorias — custo de reedição e depreciação')));
      const vNovo = bf.valorNovo || (bf.cubValor * bf.areaEquivalente * (1 + (bf.bdi || 0) / 100));
      const vDep = bf.valorDepreciado || (vNovo * (1 - (bf.percentualRossHeidecke || 0) / 100));
      c.push(P('O custo de reedição das benfeitorias foi apurado pelo Método da Quantificação de Custo, com base no ' + bf.cubReferencia + ', acrescido de BDI, e depreciado pelo critério de Ross-Heidecke em função da idade e do estado de conservação.'));
      c.push(kvTable([
        ['CUB adotado', fmtBRL(bf.cubValor) + '/m²  (' + bf.cubReferencia + ')'],
        ['Área equivalente de construção', fmtNum(bf.areaEquivalente) + ' m²'],
        ['BDI', fmtNum(bf.bdi) + '%'],
        ['Idade / vida útil', bf.idade + ' anos / ' + bf.vidaUtil + ' anos'],
        ['Estado de conservação', bf.estadoConservacao],
        ['Depreciação Ross-Heidecke', fmtNum(bf.percentualRossHeidecke) + '%'],
        ['Valor de reedição (como novo)', fmtBRL(vNovo)],
        ['Valor depreciado das benfeitorias', fmtBRL(vDep)],
        ['Valor do terreno (MCDDM)', bf.valorTerreno ? fmtBRL(bf.valorTerreno) : null],
        ['Fator de comercialização', bf.fatorComercializacao != null && bf.fatorComercializacao !== '' ? fmtNum(bf.fatorComercializacao) : null],
      ], 46));
    }

    c.push(H2(sub(i++, 'Resultado da avaliação')));
    c.push(P('Fundamentado nos elementos e condições consignados neste laudo, atribui-se ao imóvel avaliando o seguinte valor de mercado, na data-base de ' + r.dataBase + ':'));
    if (r.valorMin && r.valorMax) c.push(dataTable(['Valor mínimo', 'VALOR ADOTADO', 'Valor máximo'],
      [[fmtBRL(r.valorMin), fmtBRL(r.valorAdotado), fmtBRL(r.valorMax)]], [33, 34, 33]));
    c.push(spacer(200));
    c.push(valueBox('VALOR DE MERCADO ADOTADO', fmtBRL(r.valorAdotado), extensoReais(r.valorAdotado),
      'Data-base: ' + r.dataBase + (r.valorUnitario ? '   |   ' + fmtBRL(r.valorUnitario) + ' / ' + (r.unidadeReferencia || 'm²') : '')));
    if (r.observacao) c.push(P(r.observacao, { par: { spacing: { before: 160 } }, run: { italics: true, size: 20 } }));

    c.push(H2(sub(i++, 'Especificação da avaliação — NBR 14653-2')));
    const gf = grauFundamentacao(CONFIG.fundamentacao.itens);
    c.push(P('Tabela de enquadramento quanto à fundamentação (modelos de regressão linear) — célula destacada = grau atingido em cada item:'));
    c.push(tabelaFundamentacao(CONFIG.fundamentacao.itens));
    c.push(P('Pontuação atingida: ' + gf.pontos + ' pontos. Enquadramento quanto à fundamentação: ' + gf.grau + '. (Grau III: mínimo de 16 pontos, com os itens 2, 4, 5 e 6 no Grau III; Grau II: mínimo de 10 pontos, com os itens 2, 4, 5 e 6 no mínimo no Grau II; Grau I: mínimo de 6 pontos.)', { par: { spacing: { before: 160 } } }));
    if (sd && sd.valorUnitCentral) {
      const gp = grauPrecisao(sd.valorUnitMin, sd.valorUnitCentral, sd.valorUnitMax);
      c.push(P('Amplitude do intervalo de confiança de 80% em torno do valor central: ' + fmtNum(gp.amp) + '%. Enquadramento quanto à precisão: ' + gp.grau + '. (Grau III: amplitude ≤ 30%; Grau II: ≤ 40%; Grau I: ≤ 50%.)'));
    }
    return c;
  }

  function secQuesitos() {
    if (!JUD || !CONFIG.quesitos || !CONFIG.quesitos.length) return [];
    const c = [H1(secTitle('RESPOSTAS AOS QUESITOS'))];
    c.push(P('Em atenção ao art. 473, IV, do CPC, este Perito responde, de forma conclusiva, a todos os quesitos formulados.'));
    CONFIG.quesitos.forEach(g => {
      c.push(H2('QUESITOS ' + g.parte));
      g.itens.forEach(q => {
        c.push(new Paragraph({ spacing: { before: 200, after: 80 }, alignment: AlignmentType.JUSTIFIED,
          children: [R('Quesito ' + q.n + ' — ', { bold: true, color: NAVY }), R(q.pergunta, { italics: true })] }));
        c.push(new Paragraph({ spacing: { after: 160 }, alignment: AlignmentType.JUSTIFIED,
          children: [R('RESPOSTA: ', { bold: true, color: ORANGE }), R(q.resposta)] }));
      });
    });
    return c;
  }

  function secConclusoes() {
    const c = [H1(secTitle('CONCLUSÕES'))];
    c.push(P('Diante dos elementos apresentados no corpo do presente laudo, admitem-se as seguintes conclusões, de ordem estritamente técnica:'));
    (CONFIG.conclusoes || []).forEach(t => c.push(bullet(t)));
    c.push(spacer(200));
    const r = CONFIG.resultado;
    c.push(valueBox('VALOR DE MERCADO ADOTADO', fmtBRL(r.valorAdotado), extensoReais(r.valorAdotado), 'Data-base: ' + r.dataBase));
    return c;
  }

  function secEncerramento() {
    const c = [H1(secTitle('ENCERRAMENTO'))];
    ['O presente laudo ampara-se nas normas técnicas e éticas das entidades que congregam os profissionais de engenharia. Foram computados como corretos os elementos documentais consultados e as informações prestadas por terceiros, tomadas de boa-fé.',
     'A responsabilidade do signatário restringe-se à matéria técnica relacionada ao seu exercício profissional, na forma da legislação, dos códigos e dos regulamentos aplicáveis.',
     'O signatário declara não possuir, no presente nem no futuro, interesse nos resultados decorrentes deste trabalho, tampouco vínculo ou inclinação em relação ' + (JUD ? 'às partes envolvidas na lide' : 'ao solicitante ou a terceiros interessados') + ', tendo atuado com independência e imparcialidade.',
     'Durante as etapas de investigação, análise e elaboração deste trabalho foi mantida a necessária confidencialidade.']
      .forEach(t => c.push(P(t)));
    c.push(new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 160, line: 340 }, children: [
      R('Este laudo é composto por '),
      new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: 22, bold: true }),
      R(' páginas, numeradas e rubricadas, além dos anexos que o integram.'),
    ] }));
    c.push(P('O ' + (JUD ? 'Perito' : 'signatário') + ' permanece à disposição ' + (JUD ? 'deste MM. Juízo e das partes para os esclarecimentos que se fizerem necessários (CPC, art. 477).' : 'do solicitante para os esclarecimentos que se fizerem necessários.')));
    c.push(spacer(500));
    const center = (t, run) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 }, children: [R(t, run)] });
    c.push(center(CONFIG.assinatura.cidade + ', ' + CONFIG.assinatura.data + '.', {}));
    c.push(spacer(500));
    c.push(center('_________________________________________', { color: GREY }));
    c.push(center(PERITO.nome, { bold: true, size: 24, color: NAVY }));
    c.push(center(PERITO.titulo + ' — ' + PERITO.crea, { size: 21 }));
    c.push(center(PERITO.empresa, { bold: true, size: 21, color: ORANGE }));
    return c;
  }

  function secAnexos() {
    const c = [H1(secTitle('ANEXOS'))];
    c.push(P('Integram o presente laudo os seguintes anexos, juntados na sequência:'));
    (CONFIG.anexos || []).forEach((a, i) => c.push(bullet('ANEXO ' + String.fromCharCode(65 + i) + ' — ' + a)));
    return c;
  }

  /* ---------------------------- documento -------------------------------- */
  const header = new Header({ children: [
    new Paragraph({
      alignment: AlignmentType.LEFT, spacing: { after: 60 },
      border: { bottom: { color: LBLUE, style: BorderStyle.SINGLE, size: 10, space: 2 } },
      children: [
        R('SANTOS ENGENHARIA', { bold: true, size: 21, color: NAVY }),
        R('   |   Eng. Civil Luiz Fernando dos Santos — ' + PERITO.crea, { size: 17, color: GREY }),
      ],
    }),
  ] });
  const footer = new Footer({ children: [
    new Paragraph({
      alignment: AlignmentType.CENTER, spacing: { before: 60 },
      border: { top: { color: LINE, style: BorderStyle.SINGLE, size: 6, space: 2 } },
      children: [
        R(PERITO.empresa + ' | ' + PERITO.fone + ' | ' + PERITO.email + '      ', { size: 16, color: GREY }),
        new TextRun({ children: ['Página ', PageNumber.CURRENT, ' de ', PageNumber.TOTAL_PAGES], font: FONT, size: 16, color: NAVY, bold: true }),
      ],
    }),
  ] });

  const A4 = { page: { size: { width: 11906, height: 16838 }, margin: { top: 1418, right: 1134, bottom: 1418, left: 1701 } } };

  const corpo = [
    ...sumarioEQuadro(),
    ...secPreliminares(),
    ...secNormas(),
    ...secVistoria(),
    ...secDocumentos(),
    ...secCaracterizacao(),
    ...secAnalise(),
    ...secQuesitos(),
    ...secConclusoes(),
    ...secEncerramento(),
    ...secAnexos(),
  ];

  return new Document({
    creator: PERITO.empresa,
    title: (JUD ? 'Laudo Pericial de Avaliação — Processo ' + (CONFIG.processo.numero || '') : 'Laudo de Avaliação Imobiliária'),
    features: { updateFields: true },
    styles: { default: { document: { run: { font: FONT, size: 22 } } } },
    sections: [
      { properties: Object.assign({}, A4, { titlePage: true }), headers: { default: new Header({ children: [] }) }, footers: { default: new Footer({ children: [] }) }, children: capa() },
      { properties: A4, headers: { default: header }, footers: { default: footer }, children: corpo },
    ],
  });
}

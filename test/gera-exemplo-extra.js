/* Teste: gera o laudo extrajudicial no padrão real do Luiz, reproduzindo os
   dados do laudo de referência GALPÃO-VOT-105-R00 (Botucatu/SP).
   Uso: node test/gera-exemplo-extra.js */
import { Packer } from 'docx';
import { buildLaudoExtra } from '../src/laudo-extra.js';
import { pngValido } from './png-valido.js';
import { writeFileSync } from 'fs';
import assert from 'assert';

const foto = pngValido(40, 30, [0x1d, 0x3a, 0x5f]);

const CONFIG = {
  codigo: 'GALPÃO-VOT-105-R00',
  solicitante: { nome: 'Angélica Rosa Sepúlvida', finalidade: 'Aquisição' },
  proprietario: 'Daniel Raimundo Miquilin dos Santos',
  ocupante: 'O imóvel encontra-se desocupado',
  objetivo: 'Determinação do valor de mercado de compra e venda.',
  objetivoCurto: 'compra e venda para fins de aquisição',
  cidade: 'Botucatu', uf: 'SP', bairro: 'Jardim Santa Eliza',
  liquidez: 'Baixa',
  imovel: {
    tipo: 'Galpão Industrial',
    endereco: 'Av. Waldemar Vizotto, 172 - Jardim Santa Eliza',
    matricula: 'Matrícula n.º 2592 – 1º COMARCA de Botucatu',
    areaTerreno: 1000, areaConstruida: 940,
  },
  vistoria: { data: '25/05/2026' },
  regiao: { contextualizacao: 'O imóvel está localizado na zona urbana de Botucatu (SP), município que apresenta ocupação consolidada, infraestrutura completa e boa qualidade urbana.' },
  caracterizacaoImovel: 'Trata-se de uma edificação galpão de médio padrão, com estrutura em alvenaria e concreto armado, composta por pilares, vigas e cobertura em telha metálica.',
  caracterizacaoTerreno: 'Terreno urbano com infraestrutura completa, área de 1.000,00 m², regular com 20 metros de frente, plano.',
  coordenadas: '-22.915834127151783, -48.47466546082276',
  diagnosticoMercado: 'A cidade de Botucatu possuía em dezembro de 2025 população estimada em 151 mil habitantes.\n\nEm Botucatu, o mercado imobiliário do segmento industrial mostrava-se estável, com perspectiva de crescimento sustentado.',
  metodoRotulo: 'Método Evolutivo',
  metodoTexto: 'Para elaboração deste trabalho foi utilizado o "Método Evolutivo", com tratamento técnico dos dados com a utilização da regressão linear / inferência estatística, conforme recomenda a NBR 14.653, partes 1 e 2, e cálculo do custo de reedição conforme método da quantificação do custo.\n\nPara o cálculo inferencial estatístico foi utilizado o programa SisDEA Home, com cálculos em anexo.',
  tituloAvaliacao: 'AVALIAÇÃO DO TERRENO',
  avaliacaoTexto: 'Os dados coletados foram todos de oferta através de imobiliárias e sites especializados. No total foram pesquisados 40 dados de terreno na mesma região do imóvel avaliando, dos quais utilizou-se um total de 34 dados após tratamento estatístico.',
  variaveis: [
    'Área (m²): variável independente quantitativa. Amplitude da amostra: 800,00 m² a 1.500,00 m².',
    'Testada (m): variável independente quantitativa. Amplitude da amostra: 14,00 m a 30,00 m.',
    'VU (R$/m²): variável dependente. Amplitude da amostra: 355,00 a 530,00 R$/m².',
  ],
  fundamentacao: { itens: [2, 2, 2, 3, 2, 3] },
  dadosAvaliando: [
    { variavel: 'Área (m²)', conteudo: '1.000,00', extrapolacao: 'Não' },
    { variavel: 'Testada (m)', conteudo: '20,00', extrapolacao: 'Não' },
    { variavel: 'Dist. Polo (km)', conteudo: '3,20', extrapolacao: 'Não' },
  ],
  sisdea: {
    funcaoEstimativa: 'VALOR UNITARIO=1/(-0.00698799461+0.001331699305 * ln (Área(m²))+0.006084129417/ Testada(m)+0.0001526223595 * ln (Dist.Polo(km))-0.0001105432787 * Topo0=Irr 1=Plan-0.0004981626575 * Infra0=P 1=C)',
    coefCorrelacao: '0,8879444', coefDeterminacao: '0,7884452', nivelConfianca: 80,
    valorUnitMin: 471.06, valorUnitCentral: 479.83, valorUnitMax: 488.93,
  },
  totalPesquisado: 40, totalUtilizado: 34,
  campoArbitrio: {
    pct: 15, valorUnitBase: 479.83, areaReferencia: 1000,
    justificativa: 'Utilizou-se o Campo de Arbítrio de acordo com as Normas NBR 14653-1 e NBR 14653-2, ajustando o valor calculado em menos 9% usando como referência o relatório DataZap do 1° trimestre de 2026, pois todos os dados coletados no mercado se tratavam de valores em oferta.',
    valorUnitAdotado: 436.64, valorTotalAdotado: 436640,
  },
  custoReedicao: {
    texto: 'Para o enquadramento do CUB considerou-se o galpão pesquisando o preço para o CUB SP na data-base abril/2026, valor utilizado R$ 1.216,09.\n\nComo custos não contemplados no CUB (10%) incluem-se fundações profundas e projetos. Para o BDI considerou-se como referência o acórdão 2622/2013 do TCU. Para a vida útil e custo residual foi considerada a cartilha VEIU do IBAPE/SP.',
    cubReferencia: 'CUB/SP, galpão industrial GI, abr/2026', cubValor: 1216.09,
    area: 940, custosNaoContempladosPct: 10, bdi: 22.12,
    idade: 15, vidaUtil: 60, estadoConservacao: 'Regular',
    valorBenfeitoria: 1317622.46,
  },
  fatorComercializacao: { valor: 0.95, justificativa: 'Para o fator de comercialização arbitramos e consideramos 0,95 por falta de estudos atuais na região do avaliando.' },
  conclusao: {
    dataReferencia: '28/05/2026',
    valorTerreno: 436640, valorBenfeitoria: 1317622.46, fc: 0.95,
    valorFinal: 1666549.34, valorAdotado: 1650000,
  },
  anexosLista: [
    'Tabela de dados amostrais',
    'Cálculos – modelos de regressão, tratamentos estatísticos e projeções de valor',
    'Documentação Fotográfica',
    'Documentação do imóvel',
    'ART – Anotação de Responsabilidade Técnica',
  ],
  amostra: {
    elementos: [
      { id: 1, endereco: 'Terreno industrial — Botucatu', area: 1000, valor: 520000, informante: 'Imobiliária local', fonte: 'OLX, 05/2026' },
      { id: 2, endereco: 'Terreno industrial — Botucatu', area: 1500, valor: 620000, informante: 'Imobiliária local', fonte: 'VivaReal, 05/2026' },
    ],
    observacao: '* Dados desabilitados após tratamento estatístico',
  },
  fotos: [
    { data: foto, width: 40, height: 30, tipo: 'png', legenda: 'Vista Fachada do galpão' },
    { data: foto, width: 40, height: 30, tipo: 'png', legenda: 'Vista interna do galpão' },
  ],
  documentos: [{ titulo: 'Matrícula do Imóvel', ref: 'Matrícula n.º 2592' }],
  artNumero: null,
  assinatura: { cidade: 'Hortolândia/SP', data: '28 de Maio de 2026' },
};

const buf = await Packer.toBuffer(buildLaudoExtra(CONFIG));
assert.ok(buf.length > 5000, 'DOCX muito pequeno');
assert.equal(buf[0], 0x50); assert.equal(buf[1], 0x4b);
writeFileSync(new URL('./laudo-exemplo-extra.docx', import.meta.url), buf);
console.log('OK — laudo-exemplo-extra.docx gerado (' + (buf.length / 1024).toFixed(0) + ' KB)');

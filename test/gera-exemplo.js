/* Teste: gera um laudo judicial completo de exemplo e confere o pacote DOCX.
   Uso: node test/gera-exemplo.js */
import { Packer } from 'docx';
import { buildLaudo, extensoReais, grauFundamentacao, grauPrecisao } from '../src/laudo.js';
import { writeFileSync } from 'fs';
import assert from 'assert';

// PNG válido (CRCs corretos) para simular foto da vistoria — um PNG corrompido
// dentro do DOCX faz o Word pedir reparo na abertura.
import { pngValido } from './png-valido.js';
const png = pngValido(40, 30, [0x1d, 0x3a, 0x5f]);

assert.equal(extensoReais(400000), 'quatrocentos mil reais');
assert.equal(extensoReais(1250.5), 'mil, duzentos e cinquenta reais e cinquenta centavos');
assert.equal(extensoReais(1650000), 'um milhão, seiscentos e cinquenta mil reais');
assert.equal(extensoReais(1100), 'mil e cem reais');
assert.equal(extensoReais(2050), 'dois mil e cinquenta reais');
assert.equal(extensoReais(2000000), 'dois milhões de reais');
assert.deepEqual(grauFundamentacao([3, 2, 2, 3, 3, 3]), { pontos: 16, grau: 'Grau II' });
assert.deepEqual(grauFundamentacao([3, 3, 3, 3, 3, 3]), { pontos: 18, grau: 'Grau III' });
assert.equal(grauPrecisao(3805, 4102, 4398).grau, 'Grau III');

const CONFIG = {
  modo: 'judicial',
  processo: {
    juizo: '2ª VARA CÍVEL DA COMARCA DO GUARUJÁ/SP',
    acao: 'Cumprimento de Sentença — Despesas Condominiais',
    numero: '0001234-56.2024.8.26.0223',
    rotuloAutor: 'EXEQUENTE', autor: 'Condomínio Edifício Costa Azul',
    rotuloReu: 'EXECUTADO', reu: 'Fulano de Tal da Silva',
    nomeacaoRef: 'fls. 118', intimacaoVistoriaRef: 'fls. 131',
  },
  solicitante: null,
  imovel: {
    tipo: 'Apartamento residencial',
    endereco: 'Rua das Gaivotas, nº 250, ap. 74, Bairro Enseada, Guarujá/SP — CEP 11443-000',
    matricula: 'Matrícula nº 98.765 do CRI do Guarujá/SP',
    areaPrivativa: 98, areaComum: 42.5, areaTotal: 140.5,
    areaTerreno: null, areaConstruida: null,
    fracaoIdeal: '0,8934%', vagas: '1 vaga indeterminada',
    idadeAparente: '18 anos', estadoConservacao: 'C - Regular',
    padraoConstrutivo: 'Normal',
    descricao: 'Unidade nº 74 do Edifício Costa Azul, 7º pavimento, três dormitórios (uma suíte), sala para dois ambientes com sacada, cozinha, área de serviço e banheiro social.',
    onus: ['Penhora nos autos em referência (Av.6 da matrícula)'],
  },
  antecedentes: 'Trata-se de cumprimento de sentença promovido pelo Exequente em face do Executado.\n\nSobreveio a penhora do imóvel objeto deste laudo, sendo este Perito nomeado para a avaliação do bem.',
  vistoria: { data: '02/07/2026', hora: '10h00', acompanhantes: 'o Executado', observacao: 'Imóvel ocupado; apenas desgaste natural de pintura.' },
  documentos: [
    { titulo: 'Matrícula nº 98.765 do CRI do Guarujá/SP', origem: 'autos', ref: 'fls. 45-49' },
    { titulo: 'Decisão de nomeação do Perito', origem: 'autos', ref: 'fls. 118' },
  ],
  regiao: {
    contextualizacao: 'Bairro Enseada, Guarujá/SP, ocupação consolidada.',
    infraestrutura: 'Infraestrutura urbana completa.',
    zoneamento: 'Zona predominantemente residencial.',
    poloValorizante: 'Orla da Praia da Enseada (1,5 km)',
    poloDesvalorizante: 'Núcleo habitacional precário (2,3 km)',
  },
  fotos: [
    { data: png, width: 4, height: 3, tipo: 'png', legenda: 'Fachada frontal — acesso pela Rua das Gaivotas' },
    { data: png, width: 4, height: 3, tipo: 'png', legenda: 'Sala para dois ambientes' },
  ],
  metodologia: { metodo: 'MCDDM', tratamento: 'Tratamento científico por inferência estatística (SisDEA).' },
  amostra: {
    periodoColeta: 'junho/2026',
    criterios: 'Apartamentos no bairro Enseada, 80–120 m².',
    elementos: [
      { id: 1, endereco: 'Rua das Gaivotas, 180', area: 95, valor: 380000, informante: 'Imob. Mar Azul', fonte: 'ZAP, 06/2026' },
      { id: 2, endereco: 'Av. Dom Pedro I, 1.020', area: 105, valor: 445000, informante: 'Imob. Litoral', fonte: 'VivaReal, 06/2026' },
      { id: 3, endereco: 'Rua Chile, 77', area: 88, valor: 335000, informante: 'Corretor J. Souza', fonte: 'OLX, 06/2026' },
    ],
  },
  sisdea: {
    funcaoEstimativa: 'Valor unitário = 1/(+0,000253114 −0,0000001278 × Área privativa)',
    variaveis: [{ nome: 'Área privativa (m²)' }],
    coefDeterminacao: '0,8412', coefCorrelacao: '0,9172', nivelConfianca: 80,
    atributos: [{ nome: 'Área privativa', valor: '98,00 m²' }],
    valorUnitMin: 3805, valorUnitCentral: 4102, valorUnitMax: 4398,
  },
  benfeitorias: null,
  resultado: {
    dataBase: 'julho/2026', valorMin: 372890, valorMax: 431004,
    valorAdotado: 400000, valorUnitario: 4081.63, unidadeReferencia: 'm² de área privativa',
    observacao: 'Valor arredondado dentro do limite de 1% da NBR 14653-1.',
  },
  fundamentacao: { itens: [3, 2, 2, 3, 3, 3] },
  quesitos: [
    { parte: 'DO JUÍZO', itens: [{ n: 1, pergunta: 'Qual o valor de mercado atual do imóvel penhorado?', resposta: 'R$ 400.000,00 (quatrocentos mil reais), data-base julho/2026. Vide Análise Técnica.' }] },
  ],
  conclusoes: ['Imóvel com 98,00 m² privativos, estado "C - Regular";', 'MCDDM com SisDEA, amostra de 3 elementos;', 'Grau II de fundamentação e Grau III de precisão.'],
  anexos: ['ART nº 28027230261234567 — CREA-SP', 'Matrícula nº 98.765', 'Relatório SisDEA'],
  assinatura: { cidade: 'Campinas/SP', data: '16 de julho de 2026' },
};

const buf = await Packer.toBuffer(buildLaudo(CONFIG));
assert.ok(buf.length > 5000, 'DOCX muito pequeno');
assert.equal(buf[0], 0x50); assert.equal(buf[1], 0x4b); // assinatura ZIP "PK"
writeFileSync(new URL('./laudo-exemplo.docx', import.meta.url), buf);

// modo extrajudicial também precisa gerar sem erro
const buf2 = await Packer.toBuffer(buildLaudo({
  ...CONFIG, modo: 'extrajudicial', quesitos: [], antecedentes: null,
  solicitante: { nome: 'Banco XYZ S.A.', cnpj: '00.000.000/0001-00', finalidade: 'Garantia bancária' },
}));
assert.ok(buf2.length > 5000);

console.log('OK — laudo-exemplo.docx gerado (' + (buf.length / 1024).toFixed(0) + ' KB); extrajudicial OK (' + (buf2.length / 1024).toFixed(0) + ' KB)');

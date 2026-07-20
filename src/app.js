/* ============================================================================
   APLICATIVO LAUDO DE AVALIAÇÃO — SANTOS ENGENHARIA
   Interface por seções + geração do DOCX no navegador.
   ============================================================================ */
import { Packer } from 'docx';
import {
  buildLaudo, fmtBRL, extensoReais, grauFundamentacao, grauPrecisao,
  FUND_REGRESSAO, PERITO,
} from './laudo.js';
import { buildLaudoExtra } from './laudo-extra.js';

/* ============================ ESTADO ====================================== */
const VAZIO = () => ({
  nomeTrabalho: '',
  modo: 'judicial',
  processo: { juizo: '', acao: '', numero: '', rotuloAutor: 'EXEQUENTE', autor: '', rotuloReu: 'EXECUTADO', reu: '', nomeacaoRef: '', intimacaoVistoriaRef: '' },
  solicitante: { nome: '', cnpj: '', finalidade: '' },
  imovel: { tipo: '', endereco: '', matricula: '', areaPrivativa: '', areaComum: '', areaTotal: '', areaTerreno: '', areaConstruida: '', fracaoIdeal: '', vagas: '', idadeAparente: '', estadoConservacao: '', padraoConstrutivo: '', descricao: '', onus: [] },
  antecedentes: '',
  vistoria: { data: '', hora: '', acompanhantes: '', observacao: '' },
  documentos: [],
  regiao: { contextualizacao: '', infraestrutura: '', zoneamento: '', poloValorizante: '', poloDesvalorizante: '' },
  fotos: [], // {id, nome, legenda, width, height, tipo} — binário no IndexedDB
  metodologia: { metodo: 'MCDDM', tratamento: 'Tratamento científico dos dados por inferência estatística (regressão linear), com emprego do software SisDEA.' },
  amostra: { periodoColeta: '', criterios: '', elementos: [] },
  sisdea: { funcaoEstimativa: '', variaveis: '', coefDeterminacao: '', coefCorrelacao: '', nivelConfianca: '80', atributos: [], valorUnitMin: '', valorUnitCentral: '', valorUnitMax: '' },
  usarBenfeitorias: false,
  benfeitorias: { cubReferencia: '', cubValor: '', areaEquivalente: '', bdi: '', idade: '', vidaUtil: '', estadoConservacao: '', percentualRossHeidecke: '', fatorComercializacao: '', valorTerreno: '' },
  resultado: { dataBase: '', valorMin: '', valorMax: '', valorAdotado: '', valorUnitario: '', unidadeReferencia: 'm²', observacao: '' },
  fundamentacao: { itens: [2, 2, 2, 2, 2, 2] },
  quesitos: [],
  conclusoes: [],
  anexos: ['ART nº _______ — CREA-SP', 'Matrícula atualizada do imóvel', 'Relatório completo do SisDEA (modelo, testes e gráficos)', 'Pesquisa de mercado — anúncios e fontes'],
  assinatura: { cidade: 'Campinas/SP', data: '' },
  saida: '',
  // Campos do padrão extrajudicial (modelo RESUMO → 11 seções → Anexos I–V)
  extra: {
    codigo: '', proprietario: '', ocupante: 'O imóvel encontra-se desocupado',
    objetivo: 'Determinação do valor de mercado de compra e venda.',
    objetivoCurto: 'compra e venda',
    cidade: '', uf: 'SP', bairro: '', liquidez: '',
    caracterizacaoTerreno: '', coordenadas: '',
    diagnosticoMercado: '',
    metodoTexto: '', tituloAvaliacao: 'AVALIAÇÃO DO TERRENO', avaliacaoTexto: '',
    totalPesquisado: '', totalUtilizado: '',
    dadosAvaliando: [],
    campoArbitrioPct: '15', caValorUnitBase: '', caAreaReferencia: '', caJustificativa: '',
    caValorUnitAdotado: '', caValorTotalAdotado: '',
    crTexto: '', crCustosNaoContemplados: '', crValorBenfeitoria: '',
    fcJustificativa: '',
    concValorTerreno: '', concValorBenfeitoria: '', concFC: '', concValorFinal: '',
    concObservacao: '',
    artNumero: '', amostraObservacao: '',
  },
});

let dados = VAZIO();
const LS_KEY = 'laudoapp:trabalho';

function salvar() {
  try { localStorage.setItem(LS_KEY, JSON.stringify(dados)); marcaSalvo(); } catch (e) { console.error(e); }
  atualizarNav();
}
let salvarT = null;
const salvarDebounced = () => { clearTimeout(salvarT); salvarT = setTimeout(salvar, 400); };
function marcaSalvo() {
  const el = document.getElementById('status-salvo');
  if (!el) return;
  el.textContent = 'Salvo às ' + new Date().toLocaleTimeString('pt-BR');
}

/* ------------------------- IndexedDB p/ fotos ---------------------------- */
function idb() {
  return new Promise((res, rej) => {
    const rq = indexedDB.open('laudoapp', 1);
    rq.onupgradeneeded = () => rq.result.createObjectStore('fotos');
    rq.onsuccess = () => res(rq.result);
    rq.onerror = () => rej(rq.error);
  });
}
async function fotoPut(id, blob) {
  const db = await idb();
  return new Promise((res, rej) => {
    const tx = db.transaction('fotos', 'readwrite');
    tx.objectStore('fotos').put(blob, id);
    tx.oncomplete = res; tx.onerror = () => rej(tx.error);
  });
}
async function fotoGet(id) {
  const db = await idb();
  return new Promise((res, rej) => {
    const rq = db.transaction('fotos').objectStore('fotos').get(id);
    rq.onsuccess = () => res(rq.result); rq.onerror = () => rej(rq.error);
  });
}
async function fotoDel(id) {
  const db = await idb();
  return new Promise((res, rej) => {
    const tx = db.transaction('fotos', 'readwrite');
    tx.objectStore('fotos').delete(id);
    tx.oncomplete = res; tx.onerror = () => rej(tx.error);
  });
}

/* ============================ UTIL ======================================== */
const $ = s => document.querySelector(s);
function get(obj, path) { return path.split('.').reduce((o, k) => (o == null ? o : o[k]), obj); }
function set(obj, path, val) {
  const ks = path.split('.'); const last = ks.pop();
  const o = ks.reduce((a, k) => a[k], obj); o[last] = val;
}
function esc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function num(v) { // aceita "1.234,56" e "1234.56"
  if (v === '' || v == null) return null;
  let s = String(v).trim().replace(/\s|R\$/g, '');
  if (/,/.test(s)) s = s.replace(/\./g, '').replace(',', '.');
  const n = Number(s);
  return isNaN(n) ? null : n;
}

/* ============================ SEÇÕES ====================================== */
const SECOES = [
  { id: 'capa', titulo: 'Capa e Identificação', num: '0' },
  { id: 'preliminares', titulo: 'Considerações Preliminares', num: 'I' },
  { id: 'vistoria', titulo: 'Da Vistoria', num: 'III' },
  { id: 'documentos', titulo: 'Documentos Analisados', num: 'IV' },
  { id: 'regiao', titulo: 'Região e Imóvel', num: 'V' },
  { id: 'fotos', titulo: 'Registro Fotográfico', num: 'V.3' },
  { id: 'amostra', titulo: 'Pesquisa e Amostra', num: 'VI.3' },
  { id: 'sisdea', titulo: 'SisDEA e Resultado', num: 'VI.4' },
  { id: 'benfeitorias', titulo: 'Benfeitorias (Evolutivo)', num: 'VI.5' },
  { id: 'nbr', titulo: 'Especificação NBR', num: 'VI.7' },
  { id: 'quesitos', titulo: 'Quesitos', num: 'VII' },
  { id: 'conclusoes', titulo: 'Conclusões e Anexos', num: 'VIII' },
  { id: 'gerar', titulo: 'Gerar o Laudo (.docx)', num: '⚙' },
];

/* aviso de completude por seção (para o ✓ do menu) */
const COMPLETA = {
  capa: d => d.modo === 'judicial'
    ? !!(d.processo.juizo && d.processo.numero && d.imovel.tipo && d.imovel.endereco && d.imovel.matricula)
    : !!(d.solicitante.nome && d.solicitante.finalidade && d.extra.cidade && d.imovel.tipo && d.imovel.endereco && d.imovel.matricula),
  preliminares: d => d.modo !== 'judicial' || !!d.antecedentes,
  vistoria: d => !!d.vistoria.data,
  documentos: d => d.documentos.length > 0,
  regiao: d => !!(d.regiao.contextualizacao && d.imovel.descricao),
  fotos: d => d.fotos.length > 0 && d.fotos.every(f => f.legenda),
  amostra: d => d.amostra.elementos.length > 0,
  sisdea: d => !!(d.resultado.valorAdotado && d.resultado.dataBase),
  benfeitorias: d => !d.usarBenfeitorias || !!(d.benfeitorias.cubValor && d.benfeitorias.areaEquivalente),
  nbr: d => d.fundamentacao.itens.every(x => x >= 1),
  quesitos: d => d.modo !== 'judicial' || d.quesitos.every(g => g.itens.every(q => q.pergunta && q.resposta)),
  conclusoes: d => d.modo === 'judicial' ? d.conclusoes.length > 0 : num(d.extra.concValorFinal) != null,
  gerar: () => false,
};

/* ======================== FORMULÁRIOS (HTML) ============================== */
const campo = (bind, rotulo, opts = {}) => `
  <label class="campo ${opts.classe || ''}">
    <span>${rotulo}${opts.obr ? ' <b class="obr">*</b>' : ''}</span>
    ${opts.tipo === 'textarea'
      ? `<textarea data-bind="${bind}" rows="${opts.rows || 4}" placeholder="${esc(opts.dica || '')}"></textarea>`
      : `<input type="text" data-bind="${bind}" placeholder="${esc(opts.dica || '')}">`}
    ${opts.ajuda ? `<small>${opts.ajuda}</small>` : ''}
  </label>`;

const FORMS = {
  capa: () => `
    <h2>Capa e Identificação</h2>
    <p class="intro">Tudo que aparece na capa do laudo. Primeiro escolha o tipo de trabalho — isso muda a capa, a numeração das seções e habilita (ou não) antecedentes e quesitos.</p>
    <div class="linha">
      <label class="campo">
        <span>Tipo de trabalho <b class="obr">*</b></span>
        <select data-bind="modo">
          <option value="judicial">Judicial — perito nomeado pelo juízo</option>
          <option value="extrajudicial">Extrajudicial — banco, leilão, particular</option>
        </select>
      </label>
      ${campo('nomeTrabalho', 'Nome do trabalho (uso interno)', { dica: 'ex.: Proc. 0001234-56 — Apto Guarujá' })}
    </div>
    <fieldset class="so-judicial">
      <legend>Processo (judicial)</legend>
      <div class="linha">
        ${campo('processo.juizo', 'Juízo / Vara / Comarca', { obr: true, dica: '2ª VARA CÍVEL DA COMARCA DO GUARUJÁ/SP' })}
        ${campo('processo.numero', 'Nº do processo', { obr: true, dica: '0001234-56.2024.8.26.0223' })}
      </div>
      <div class="linha">
        ${campo('processo.acao', 'Ação', { dica: 'Cumprimento de Sentença — Despesas Condominiais' })}
        ${campo('processo.nomeacaoRef', 'Ref. da nomeação (fls./ID)', { dica: 'fls. 118' })}
      </div>
      <div class="linha">
        <label class="campo"><span>Rótulo da parte ativa</span>
          <select data-bind="processo.rotuloAutor">
            <option>EXEQUENTE</option><option>AUTOR</option><option>REQUERENTE</option><option>EMBARGANTE</option>
          </select></label>
        ${campo('processo.autor', 'Parte ativa', { dica: 'Condomínio Edifício...' })}
      </div>
      <div class="linha">
        <label class="campo"><span>Rótulo da parte passiva</span>
          <select data-bind="processo.rotuloReu">
            <option>EXECUTADO</option><option>RÉU</option><option>REQUERIDO</option><option>EMBARGADO</option>
          </select></label>
        ${campo('processo.reu', 'Parte passiva', { dica: 'Fulano de Tal' })}
      </div>
      ${campo('processo.intimacaoVistoriaRef', 'Ref. da intimação das partes p/ vistoria (fls./ID)', { obr: true, dica: 'fls. 131', ajuda: 'O juiz confere isso — vistoria sem ciência das partes anula o laudo.' })}
    </fieldset>
    <fieldset class="so-extrajudicial">
      <legend>Solicitante e identificação (extrajudicial)</legend>
      <div class="linha">
        ${campo('solicitante.nome', 'Solicitante e/ou interessado', { obr: true })}
        ${campo('solicitante.cnpj', 'CNPJ / CPF do solicitante')}
      </div>
      <div class="linha">
        ${campo('solicitante.finalidade', 'Finalidade', { obr: true, dica: 'Aquisição, garantia bancária, leilão...' })}
        ${campo('extra.proprietario', 'Proprietário do imóvel', { dica: 'Nome de quem consta na matrícula' })}
      </div>
      <div class="linha">
        ${campo('extra.codigo', 'Código do laudo (cabeçalho)', { dica: 'GALPÃO-VOT-105-R00' })}
        ${campo('extra.objetivo', 'Objetivo da avaliação', { dica: 'Determinação do valor de mercado de compra e venda.' })}
      </div>
      <div class="linha3">
        ${campo('extra.cidade', 'Cidade', { obr: true, dica: 'Botucatu' })}
        ${campo('extra.uf', 'UF', { dica: 'SP' })}
        ${campo('extra.bairro', 'Bairro', { dica: 'Jardim Santa Eliza' })}
      </div>
      <div class="linha">
        ${campo('extra.ocupante', 'Ocupante do imóvel', { dica: 'O imóvel encontra-se desocupado' })}
        <label class="campo"><span>Liquidez do imóvel <b class="obr">*</b></span>
          <select data-bind="extra.liquidez">
            <option value=""></option><option>Alta</option><option>Média</option><option>Baixa</option>
          </select></label>
      </div>
    </fieldset>
    <fieldset>
      <legend>Imóvel avaliando</legend>
      <div class="linha">
        ${campo('imovel.tipo', 'Tipo', { obr: true, dica: 'Apartamento residencial' })}
        ${campo('imovel.matricula', 'Matrícula + CRI', { obr: true, dica: 'Matrícula nº 98.765 do CRI do Guarujá/SP' })}
      </div>
      ${campo('imovel.endereco', 'Endereço completo', { obr: true, dica: 'Rua..., nº, ap., bairro, cidade/UF — CEP' })}
    </fieldset>
    <fieldset>
      <legend>Local e data da assinatura</legend>
      <div class="linha">
        ${campo('assinatura.cidade', 'Cidade/UF', { dica: 'Campinas/SP' })}
        ${campo('assinatura.data', 'Data por extenso', { obr: true, dica: '16 de julho de 2026' })}
      </div>
    </fieldset>`,

  preliminares: () => `
    <h2>Considerações Preliminares</h2>
    <p class="intro">A apresentação do perito, os objetivos e as atividades já saem no texto-padrão. Aqui você escreve os <b>antecedentes da lide</b> (só no judicial) — resumo neutro do processo, sem tomar partido. É aqui que o juiz vê que o perito entendeu o caso.</p>
    <div class="so-judicial">
      ${campo('antecedentes', 'Antecedentes da lide (2 a 4 parágrafos, neutros)', { tipo: 'textarea', rows: 8, obr: true, dica: 'Trata-se de cumprimento de sentença promovido por... Sobreveio a penhora do imóvel... sendo este Perito nomeado para...' })}
    </div>
    <p class="so-extrajudicial nota">No modo extrajudicial não há seção de antecedentes — nada a preencher aqui.</p>`,

  vistoria: () => `
    <h2>Da Vistoria (Dos Exames)</h2>
    <p class="intro">Data, hora, quem acompanhou e o que se constatou. A convenção do observador ("posicionado no interior do imóvel, voltado para a via de acesso") já sai automaticamente.</p>
    <div class="linha">
      ${campo('vistoria.data', 'Data da vistoria', { obr: true, dica: '02/07/2026' })}
      ${campo('vistoria.hora', 'Hora', { dica: '10h00' })}
    </div>
    ${campo('vistoria.acompanhantes', 'Quem acompanhou', { dica: 'o Executado, Sr. Fulano de Tal', ajuda: 'Se uma parte cientificada não compareceu, registre isso no campo de observações.' })}
    ${campo('vistoria.observacao', 'Observações / constatações da vistoria', { tipo: 'textarea', rows: 5, dica: 'O imóvel encontrava-se ocupado por... Não foram constatadas patologias relevantes, apenas...' })}`,

  documentos: () => `
    <h2>Dos Documentos Analisados</h2>
    <p class="intro">Lista numerada automaticamente como DOC 01, DOC 02... Informe a origem (autos, parte autora, parte ré, diligências do perito, órgão público) e a referência (fls./ID).</p>
    <div id="lista-documentos"></div>`,

  regiao: () => `
    <h2>Caracterização da Região e do Imóvel</h2>
    <fieldset>
      <legend>5.1 — A região</legend>
      ${campo('regiao.contextualizacao', 'Contextualização (bairro, acessos, vocação)', { tipo: 'textarea', rows: 4, obr: true, dica: 'O imóvel situa-se no bairro..., região de ocupação consolidada...' })}
      ${campo('regiao.infraestrutura', 'Infraestrutura urbana', { tipo: 'textarea', rows: 3, dica: 'Redes de água, esgoto, energia, pavimentação, transporte, comércio...' })}
      ${campo('regiao.zoneamento', 'Zoneamento', { dica: 'Zona de uso predominantemente residencial, conforme lei municipal...' })}
      <div class="linha">
        ${campo('regiao.poloValorizante', 'Polo valorizante', { dica: 'Orla da Praia da Enseada (aprox. 1,5 km)' })}
        ${campo('regiao.poloDesvalorizante', 'Polo desvalorizante', { dica: 'Núcleo habitacional precário... (aprox. 2,3 km)' })}
      </div>
    </fieldset>
    <fieldset>
      <legend>5.2 — O imóvel avaliando</legend>
      <div class="linha3">
        ${campo('imovel.areaPrivativa', 'Área privativa (m²)', { dica: '98,00' })}
        ${campo('imovel.areaComum', 'Área comum (m²)')}
        ${campo('imovel.areaTotal', 'Área total (m²)')}
      </div>
      <div class="linha3">
        ${campo('imovel.areaTerreno', 'Área do terreno (m²)')}
        ${campo('imovel.areaConstruida', 'Área construída (m²)')}
        ${campo('imovel.fracaoIdeal', 'Fração ideal', { dica: '0,8934%' })}
      </div>
      <div class="linha3">
        ${campo('imovel.vagas', 'Vagas', { dica: '1 vaga indeterminada' })}
        ${campo('imovel.idadeAparente', 'Idade aparente', { dica: '18 anos' })}
        <label class="campo"><span>Estado de conservação (Heidecke)</span>
          <select data-bind="imovel.estadoConservacao">
            <option value=""></option>
            <option>A - Novo</option><option>B - Entre novo e regular</option><option>C - Regular</option>
            <option>D - Entre regular e reparos simples</option><option>E - Reparos simples</option>
            <option>F - Entre reparos simples e importantes</option><option>G - Reparos importantes</option>
            <option>H - Sem valor</option>
          </select></label>
      </div>
      <label class="campo"><span>Padrão construtivo</span>
        <select data-bind="imovel.padraoConstrutivo">
          <option value=""></option><option>Rústico</option><option>Proletário</option><option>Econômico</option>
          <option>Simples</option><option>Normal</option><option>Superior</option><option>Fino</option><option>Luxo</option>
        </select></label>
      ${campo('imovel.descricao', 'Descrição técnica do imóvel', { tipo: 'textarea', rows: 6, obr: true, dica: 'Unidade nº..., composta por..., acabamentos..., o condomínio dispõe de...', ajuda: 'Se a área da matrícula divergir da medição, registre as duas e diga qual foi adotada e por quê.' })}
      <div class="so-extrajudicial">
        ${campo('extra.caracterizacaoTerreno', 'Caracterização do terreno', { tipo: 'textarea', rows: 3, dica: 'Terreno urbano com infraestrutura completa, área de 1.000,00 m², regular com 20 m de frente, plano...' })}
        ${campo('extra.coordenadas', 'Coordenadas (Google Maps)', { dica: '-22.915834, -48.474665' })}
      </div>
    </fieldset>
    <fieldset class="so-extrajudicial">
      <legend>Diagnóstico de mercado (seção 6 do laudo)</legend>
      ${campo('extra.diagnosticoMercado', 'Diagnóstico de mercado', { tipo: 'textarea', rows: 7, obr: true, dica: 'Contexto do município, cenário econômico, oferta e demanda do segmento, absorção de mercado... (separe os parágrafos com linha em branco)', ajuda: 'Fecha com a classificação de liquidez marcada na seção Capa.' })}
    </fieldset>
    <fieldset>
      <legend>Ônus e gravames da matrícula</legend>
      <div id="lista-onus"></div>
    </fieldset>`,

  fotos: () => `
    <h2>Registro Fotográfico</h2>
    <p class="intro">Adicione as fotos da vistoria na ordem do laudo (fachada → acessos → ambientes internos → detalhes/patologias → entorno). Cada foto precisa de legenda <b>descritiva</b> — "Fachada frontal — acesso pela Rua X", não "foto da frente". As fotos ficam guardadas no navegador junto com o restante do trabalho.</p>
    <label class="btn btn-sec" style="display:inline-block">
      ➕ Adicionar fotos <input id="input-fotos" type="file" accept="image/jpeg,image/png" multiple style="display:none">
    </label>
    <div id="lista-fotos" class="grade-fotos"></div>`,

  amostra: () => `
    <h2>Pesquisa de Mercado e Amostra</h2>
    <p class="intro">Os elementos comparáveis efetivamente usados no modelo (planilha Banco de Dados). Juiz e assistentes técnicos checam se os dados são verificáveis — informante, contato e fonte com data são obrigatórios na prática.</p>
    <div class="linha">
      ${campo('amostra.periodoColeta', 'Período da coleta', { dica: 'junho/2026' })}
    </div>
    ${campo('amostra.criterios', 'Critérios da pesquisa', { tipo: 'textarea', rows: 3, dica: 'Apartamentos em oferta no bairro... com área privativa entre 80 e 120 m², idade e padrão compatíveis...' })}
    <fieldset class="so-extrajudicial">
      <legend>Método, procedimentos e pesquisa (seções 7 e 8 do laudo)</legend>
      ${campo('extra.metodoTexto', 'Indicação do método e procedimentos', { tipo: 'textarea', rows: 5, dica: 'Para elaboração deste trabalho foi utilizado o "Método Evolutivo", com tratamento por regressão linear... A escolha do método se deu devido... A pesquisa foi realizada in loco e nos sites... Foi utilizado o programa SisDEA Home...' })}
      <div class="linha3">
        ${campo('extra.tituloAvaliacao', 'Título da seção 8', { dica: 'AVALIAÇÃO DO TERRENO' })}
        ${campo('extra.totalPesquisado', 'Dados pesquisados (total)', { dica: '40' })}
        ${campo('extra.totalUtilizado', 'Dados utilizados no modelo', { dica: '34' })}
      </div>
      ${campo('extra.avaliacaoTexto', 'Texto de abertura da avaliação', { tipo: 'textarea', rows: 3, dica: 'Os dados coletados foram todos de oferta através de imobiliárias e sites especializados. No total foram pesquisados X dados..., dos quais utilizou-se um total de Y após tratamento estatístico.' })}
      ${campo('extra.amostraObservacao', 'Observação do Anexo I', { dica: '* Dados desabilitados após tratamento estatístico' })}
    </fieldset>
    <div id="lista-amostra"></div>`,

  sisdea: () => `
    <h2>Tratamento Estatístico (SisDEA) e Resultado</h2>
    <p class="intro">Transcreva o resultado do SisDEA <b>literalmente</b> — um erro de transcrição derruba o laudo em impugnação. Se não usar SisDEA neste trabalho, preencha só o bloco "Resultado da avaliação".</p>
    <fieldset>
      <legend>Modelo estatístico</legend>
      <label class="campo"><span>Método</span>
        <select data-bind="metodologia.metodo">
          <option value="MCDDM">MCDDM — Comparativo Direto de Dados de Mercado</option>
          <option value="evolutivo">Evolutivo (terreno + benfeitorias)</option>
          <option value="involutivo">Involutivo</option>
        </select></label>
      ${campo('sisdea.funcaoEstimativa', 'Função estimativa (literal do SisDEA)', { tipo: 'textarea', rows: 3, dica: 'Valor unitário = 1/(+0,000253114 −0,0000001278 × Área privativa + ...)' })}
      ${campo('sisdea.variaveis', 'Variáveis do modelo (uma por linha)', { tipo: 'textarea', rows: 3, dica: 'Área privativa (m²)\nDistância ao polo valorizante (m)', ajuda: 'No modo extrajudicial, escreva a descrição completa de cada variável na linha (tipo, amplitude da amostra, expectativa) — cada linha vira um parágrafo da seção 8.' })}
      <div class="linha3">
        ${campo('sisdea.coefDeterminacao', 'R² (determinação)', { dica: '0,8412' })}
        ${campo('sisdea.coefCorrelacao', 'r (correlação)', { dica: '0,9172' })}
        ${campo('sisdea.nivelConfianca', 'Nível de confiança (%)', { dica: '80' })}
      </div>
      <div class="linha3">
        ${campo('sisdea.valorUnitMin', 'Unitário mínimo (R$/m²)', { dica: '3.805,00' })}
        ${campo('sisdea.valorUnitCentral', 'Unitário central (R$/m²)', { dica: '4.102,00' })}
        ${campo('sisdea.valorUnitMax', 'Unitário máximo (R$/m²)', { dica: '4.398,00' })}
      </div>
      <fieldset><legend>Atributos do avaliando inseridos no modelo</legend><div id="lista-atributos"></div></fieldset>
      <fieldset class="so-extrajudicial"><legend>Dados do imóvel avaliando (tabela da seção 8.2)</legend><div id="lista-dados-avaliando"></div></fieldset>
    </fieldset>
    <fieldset class="so-extrajudicial">
      <legend>Campo de Arbítrio e valor do terreno (seção 8.2)</legend>
      <div class="linha3">
        ${campo('extra.campoArbitrioPct', 'Campo de arbítrio (±%)', { dica: '15' })}
        ${campo('extra.caValorUnitBase', 'Valor unitário médio (R$/m²)', { dica: '479,83' })}
        ${campo('extra.caAreaReferencia', 'Área de referência (m²)', { dica: '1.000,00' })}
      </div>
      ${campo('extra.caJustificativa', 'Justificativa do ajuste dentro do campo de arbítrio', { tipo: 'textarea', rows: 3, dica: 'Utilizou-se o Campo de Arbítrio de acordo com as Normas NBR 14653-1 e 14653-2, ajustando o valor calculado em menos X% usando como referência..., pois todos os dados coletados eram valores em oferta.' })}
      <div class="linha">
        ${campo('extra.caValorUnitAdotado', 'Valor unitário ADOTADO (R$/m²)', { dica: '436,64' })}
        ${campo('extra.caValorTotalAdotado', 'Valor total adotado do terreno (R$)', { dica: '436.640,00' })}
      </div>
    </fieldset>
    <fieldset>
      <legend>Resultado da avaliação</legend>
      <div class="linha">
        ${campo('resultado.dataBase', 'Data-base da avaliação', { obr: true, dica: 'julho/2026' })}
        ${campo('resultado.valorAdotado', 'VALOR ADOTADO (R$)', { obr: true, dica: '400.000,00' })}
      </div>
      <p class="extenso" id="preview-extenso"></p>
      <div class="linha">
        ${campo('resultado.valorMin', 'Valor mínimo (R$)', { dica: '372.890,00' })}
        ${campo('resultado.valorMax', 'Valor máximo (R$)', { dica: '431.004,00' })}
      </div>
      <div class="linha">
        ${campo('resultado.valorUnitario', 'Valor unitário adotado (R$)', { dica: '4.081,63' })}
        ${campo('resultado.unidadeReferencia', 'Unidade de referência', { dica: 'm² de área privativa' })}
      </div>
      ${campo('resultado.observacao', 'Observação do resultado', { dica: 'Valor arredondado dentro do limite de 1% admitido pela NBR 14653-1.' })}
    </fieldset>`,

  benfeitorias: () => `
    <h2>Benfeitorias / Custo de Reedição — Método Evolutivo</h2>
    <p class="intro">Preencha somente quando o método for <b>evolutivo</b> (terreno pelo comparativo + custo de reedição das benfeitorias pelo CUB, com depreciação). No modo extrajudicial esta é a seção "9. CUSTO DE REEDIÇÃO" do laudo.</p>
    <label class="campo campo-check">
      <input type="checkbox" data-bind="usarBenfeitorias"> <span>Este laudo usa o método evolutivo (incluir custo de reedição das benfeitorias)</span>
    </label>
    <fieldset id="bloco-benfeitorias">
      <legend>Custo de reedição e depreciação</legend>
      ${campo('extra.crTexto', 'Texto de fundamentação do custo (extrajudicial)', { tipo: 'textarea', rows: 5, classe: 'so-extrajudicial', dica: 'Para o enquadramento do CUB considerou-se... Como custos não contemplados no CUB (10%) incluem-se fundações profundas e projetos. Para o BDI considerou-se o acórdão 2622/2013 do TCU... Para a vida útil foi considerada a cartilha VEIU do IBAPE/SP...' })}
      ${campo('benfeitorias.cubReferencia', 'Referência do CUB', { dica: 'CUB/SP, galpão industrial GI, abr/2026' })}
      <div class="linha3">
        ${campo('benfeitorias.cubValor', 'CUB (R$/m²)', { dica: '1.216,09' })}
        ${campo('benfeitorias.areaEquivalente', 'Área construída/equivalente (m²)', { dica: '940,00' })}
        ${campo('benfeitorias.bdi', 'BDI (%)', { dica: '22,12' })}
      </div>
      <div class="linha3">
        ${campo('benfeitorias.idade', 'Idade (anos)', { dica: '15' })}
        ${campo('benfeitorias.vidaUtil', 'Vida útil (anos)', { dica: '60' })}
        ${campo('benfeitorias.percentualRossHeidecke', 'Depreciação Ross-Heidecke (%)', { dica: '18,35' })}
      </div>
      <div class="linha3">
        ${campo('benfeitorias.estadoConservacao', 'Estado de conservação', { dica: 'Regular' })}
        ${campo('benfeitorias.fatorComercializacao', 'Fator de comercialização', { dica: '0,95' })}
        ${campo('benfeitorias.valorTerreno', 'Valor do terreno (R$)', { dica: '436.640,00' })}
      </div>
      <div class="so-extrajudicial">
        <div class="linha">
          ${campo('extra.crCustosNaoContemplados', 'Custos não contemplados no CUB (%)', { dica: '10' })}
          ${campo('extra.crValorBenfeitoria', 'Valor da benfeitoria depreciado (R$)', { dica: '1.317.622,46' })}
        </div>
        ${campo('extra.fcJustificativa', 'Justificativa do fator de comercialização', { tipo: 'textarea', rows: 2, dica: 'Para o fator de comercialização arbitramos 0,95 por falta de estudos atuais na região do avaliando...' })}
      </div>
    </fieldset>`,

  nbr: () => `
    <h2>Especificação da Avaliação — NBR 14653-2</h2>
    <p class="intro">Marque o grau <b>real</b> atingido em cada item da Tabela de Fundamentação (regressão linear). O aplicativo pontua e enquadra sozinho. Grau II é honesto e comum em perícia — grau III forçado é alvo fácil de impugnação.</p>
    <div id="tabela-fund"></div>
    <div class="painel-grau" id="painel-grau"></div>`,

  quesitos: () => `
    <h2>Respostas aos Quesitos</h2>
    <p class="intro so-judicial">Transcreva cada quesito <b>literalmente</b> (com a numeração original) e escreva a resposta objetiva. Todos precisam de resposta — quesito sem resposta é causa clássica de laudo complementar. Fora do objeto? "O quesito extrapola o objeto da perícia definido na nomeação." Matéria jurídica? "Trata-se de matéria jurídica, que refoge à atribuição deste Perito."</p>
    <p class="so-extrajudicial nota">No modo extrajudicial não há quesitos — nada a preencher aqui.</p>
    <div class="so-judicial" id="lista-quesitos"></div>`,

  conclusoes: () => `
    <h2>Conclusões e Anexos</h2>
    <p class="intro so-judicial">Conclusões: bullets técnicos recapitulando vistoria, áreas, método e valores — síntese, sem argumento novo. Anexos: o que segue juntado ao laudo (a ART é obrigatória — lembre de recolhê-la antes de protocolar).</p>
    <p class="intro so-extrajudicial">No padrão extrajudicial a conclusão sai como a tabela "Valor final = (AT + AB) × FC" seguida do valor arredondado com extenso. Os Anexos I a V saem automáticos (amostra, SisDEA, fotos, documentação, ART).</p>
    <fieldset class="so-extrajudicial">
      <legend>Tabela de conclusão (seção 10 do laudo)</legend>
      <div class="linha">
        ${campo('extra.concValorTerreno', 'Avaliação do Terreno (R$)', { dica: '436.640,00' })}
        ${campo('extra.concValorBenfeitoria', 'Avaliação da Benfeitoria (R$)', { dica: '1.317.622,46' })}
      </div>
      <div class="linha">
        ${campo('extra.concFC', 'Fator de Comercialização', { dica: '0,95' })}
        ${campo('extra.concValorFinal', 'Valor final calculado (R$)', { dica: '1.666.549,34' })}
      </div>
      ${campo('extra.concObservacao', 'Observação do arredondamento', { dica: 'Arredondando em 1%,' })}
      ${campo('extra.artNumero', 'Nº da ART (Anexo V)', { dica: '28027230261234567', ajuda: 'Em branco = sai o marcador "[Juntar aqui a ART]". A ART é obrigatória antes de entregar.' })}
    </fieldset>
    <fieldset class="so-judicial"><legend>Conclusões (uma por linha)</legend><div id="lista-conclusoes"></div></fieldset>
    <fieldset class="so-judicial"><legend>Anexos (viram ANEXO A, B, C... na ordem)</legend><div id="lista-anexos"></div></fieldset>`,

  gerar: () => `
    <h2>Gerar o Laudo (.docx)</h2>
    <div id="checklist"></div>
    ${campo('saida', 'Nome do arquivo', { dica: 'Laudo de Avaliacao - Proc 0001234.docx (em branco = automático)' })}
    <div class="acoes-gerar">
      <button class="btn btn-pri" id="btn-gerar">📄 Gerar arquivo Word (.docx)</button>
      <span id="status-gerar"></span>
    </div>
    <hr>
    <h3>Backup do trabalho</h3>
    <p class="intro">O trabalho fica salvo automaticamente neste navegador. Para arquivar, trocar de computador ou me enviar para ajustes, exporte o arquivo de dados (.json) — as fotos vão junto.</p>
    <div class="acoes-gerar">
      <button class="btn btn-sec" id="btn-exportar">⬇ Exportar dados (.json)</button>
      <label class="btn btn-sec">⬆ Importar dados (.json) <input id="input-importar" type="file" accept=".json" style="display:none"></label>
      <button class="btn btn-perigo" id="btn-novo">🗑 Começar laudo novo (apaga o atual)</button>
    </div>`,
};

/* ===================== EDITORES DE LISTA ================================== */
function listaEditor(container, itens, colunas, opcoes = {}) {
  // colunas: [{campo, rotulo, tipo:'text'|'textarea', dica, largura}]
  function render() {
    let html = '';
    if (itens.length) {
      html += '<div class="tab-lista">';
      itens.forEach((item, idx) => {
        html += `<div class="tab-linha" data-idx="${idx}"><span class="tab-num">${opcoes.prefixo ? opcoes.prefixo(idx) : idx + 1}</span>`;
        colunas.forEach(col => {
          const v = esc(item[col.campo]);
          html += col.tipo === 'textarea'
            ? `<textarea data-campo="${col.campo}" rows="2" placeholder="${esc(col.dica || col.rotulo)}" style="flex:${col.largura || 1}">${v}</textarea>`
            : `<input type="text" data-campo="${col.campo}" value="${v}" placeholder="${esc(col.dica || col.rotulo)}" style="flex:${col.largura || 1}">`;
        });
        html += `<button class="btn-mini" data-acao="subir" title="Subir">▲</button><button class="btn-mini" data-acao="remover" title="Remover">✕</button></div>`;
      });
      html += '</div>';
    } else {
      html += `<p class="nota">${opcoes.vazio || 'Nenhum item ainda.'}</p>`;
    }
    html += `<button class="btn btn-sec btn-add">➕ ${opcoes.rotuloAdd || 'Adicionar'}</button>`;
    container.innerHTML = html;

    container.querySelector('.btn-add').onclick = () => {
      const novo = {}; colunas.forEach(c => novo[c.campo] = '');
      itens.push(novo); salvar(); render();
      const ult = container.querySelector('.tab-linha:last-child input, .tab-linha:last-child textarea');
      if (ult) ult.focus();
    };
    container.querySelectorAll('.tab-linha').forEach(linha => {
      const idx = Number(linha.dataset.idx);
      linha.querySelectorAll('[data-campo]').forEach(inp => {
        inp.oninput = () => { itens[idx][inp.dataset.campo] = inp.value; salvarDebounced(); };
      });
      linha.querySelectorAll('.btn-mini').forEach(b => {
        b.onclick = () => {
          if (b.dataset.acao === 'remover') itens.splice(idx, 1);
          else if (idx > 0) { [itens[idx - 1], itens[idx]] = [itens[idx], itens[idx - 1]]; }
          salvar(); render();
        };
      });
    });
  }
  render();
}

function listaSimples(container, arr, opcoes = {}) {
  // lista de strings (ônus, conclusões, anexos)
  function render() {
    let html = '';
    if (arr.length) {
      html += '<div class="tab-lista">';
      arr.forEach((v, idx) => {
        html += `<div class="tab-linha" data-idx="${idx}"><span class="tab-num">${opcoes.prefixo ? opcoes.prefixo(idx) : idx + 1}</span>
          <textarea rows="2" style="flex:1" placeholder="${esc(opcoes.dica || '')}">${esc(v)}</textarea>
          <button class="btn-mini" data-acao="subir" title="Subir">▲</button><button class="btn-mini" data-acao="remover" title="Remover">✕</button></div>`;
      });
      html += '</div>';
    } else html += `<p class="nota">${opcoes.vazio || 'Nenhum item ainda.'}</p>`;
    html += `<button class="btn btn-sec btn-add">➕ ${opcoes.rotuloAdd || 'Adicionar'}</button>`;
    container.innerHTML = html;
    container.querySelector('.btn-add').onclick = () => { arr.push(''); salvar(); render(); };
    container.querySelectorAll('.tab-linha').forEach(linha => {
      const idx = Number(linha.dataset.idx);
      linha.querySelector('textarea').oninput = e => { arr[idx] = e.target.value; salvarDebounced(); };
      linha.querySelectorAll('.btn-mini').forEach(b => {
        b.onclick = () => {
          if (b.dataset.acao === 'remover') arr.splice(idx, 1);
          else if (idx > 0) { [arr[idx - 1], arr[idx]] = [arr[idx], arr[idx - 1]]; }
          salvar(); render();
        };
      });
    });
  }
  render();
}

/* --------------------------- fotos --------------------------------------- */
async function renderFotos() {
  const cont = $('#lista-fotos');
  if (!cont) return;
  cont.innerHTML = '';
  for (let i = 0; i < dados.fotos.length; i++) {
    const f = dados.fotos[i];
    const card = document.createElement('div');
    card.className = 'foto-card';
    card.innerHTML = `
      <div class="foto-num">FOTO ${i + 1}</div>
      <img alt="${esc(f.nome)}">
      <input type="text" value="${esc(f.legenda)}" placeholder="Legenda descritiva — ex.: Fachada frontal — acesso pela Rua X">
      <div class="foto-acoes">
        <button class="btn-mini" data-acao="subir" title="Mover para cima na ordem">▲</button>
        <button class="btn-mini" data-acao="descer" title="Mover para baixo">▼</button>
        <button class="btn-mini" data-acao="remover" title="Remover">✕</button>
      </div>`;
    const blob = await fotoGet(f.id).catch(() => null);
    if (blob) card.querySelector('img').src = URL.createObjectURL(blob);
    card.querySelector('input').oninput = e => { f.legenda = e.target.value; salvarDebounced(); };
    card.querySelectorAll('.btn-mini').forEach(b => {
      b.onclick = async () => {
        const idx = dados.fotos.indexOf(f);
        if (b.dataset.acao === 'remover') { dados.fotos.splice(idx, 1); await fotoDel(f.id).catch(() => {}); }
        else if (b.dataset.acao === 'subir' && idx > 0) [dados.fotos[idx - 1], dados.fotos[idx]] = [dados.fotos[idx], dados.fotos[idx - 1]];
        else if (b.dataset.acao === 'descer' && idx < dados.fotos.length - 1) [dados.fotos[idx + 1], dados.fotos[idx]] = [dados.fotos[idx], dados.fotos[idx + 1]];
        salvar(); renderFotos();
      };
    });
    cont.appendChild(card);
  }
}
function dimsImagem(blob) {
  return new Promise(res => {
    const img = new Image();
    img.onload = () => { res({ width: img.naturalWidth, height: img.naturalHeight }); URL.revokeObjectURL(img.src); };
    img.onerror = () => res({ width: 1200, height: 900 });
    img.src = URL.createObjectURL(blob);
  });
}
async function adicionarFotos(files) {
  for (const file of files) {
    const id = 'f' + Date.now() + Math.random().toString(36).slice(2, 7);
    const { width, height } = await dimsImagem(file);
    await fotoPut(id, file);
    dados.fotos.push({
      id, nome: file.name, width, height,
      tipo: /png$/i.test(file.type) || /\.png$/i.test(file.name) ? 'png' : 'jpg',
      legenda: '',
    });
  }
  salvar(); renderFotos();
}

/* --------------------------- quesitos ------------------------------------ */
function renderQuesitos() {
  const cont = $('#lista-quesitos');
  if (!cont) return;
  let html = '';
  dados.quesitos.forEach((g, gi) => {
    html += `<fieldset class="grupo-quesito" data-gi="${gi}"><legend>
      <input type="text" class="inp-parte" value="${esc(g.parte)}" placeholder="Origem — ex.: DO JUÍZO / DO EXEQUENTE / DO EXECUTADO">
      <button class="btn-mini" data-acao="rm-grupo" title="Remover grupo">✕</button></legend>
      <div class="tab-lista">`;
    g.itens.forEach((q, qi) => {
      html += `<div class="quesito" data-qi="${qi}">
        <div class="quesito-topo"><input type="text" class="inp-n" value="${esc(q.n)}" placeholder="nº" title="Numeração original do quesito">
        <textarea class="inp-pergunta" rows="2" placeholder="Pergunta transcrita literalmente">${esc(q.pergunta)}</textarea>
        <button class="btn-mini" data-acao="rm-quesito" title="Remover quesito">✕</button></div>
        <textarea class="inp-resposta" rows="3" placeholder="RESPOSTA: objetiva; detalhe no corpo do laudo → 'vide seção Análise Técnica'">${esc(q.resposta)}</textarea>
      </div>`;
    });
    html += `</div><button class="btn btn-sec btn-add-quesito">➕ Adicionar quesito neste grupo</button></fieldset>`;
  });
  html += `<button class="btn btn-sec" id="btn-add-grupo">➕ Adicionar grupo de quesitos (Juízo / parte)</button>`;
  cont.innerHTML = html;

  $('#btn-add-grupo').onclick = () => { dados.quesitos.push({ parte: '', itens: [] }); salvar(); renderQuesitos(); };
  cont.querySelectorAll('.grupo-quesito').forEach(fs => {
    const gi = Number(fs.dataset.gi); const g = dados.quesitos[gi];
    fs.querySelector('.inp-parte').oninput = e => { g.parte = e.target.value; salvarDebounced(); };
    fs.querySelector('[data-acao=rm-grupo]').onclick = () => { dados.quesitos.splice(gi, 1); salvar(); renderQuesitos(); };
    fs.querySelector('.btn-add-quesito').onclick = () => { g.itens.push({ n: String(g.itens.length + 1), pergunta: '', resposta: '' }); salvar(); renderQuesitos(); };
    fs.querySelectorAll('.quesito').forEach(qEl => {
      const qi = Number(qEl.dataset.qi); const q = g.itens[qi];
      qEl.querySelector('.inp-n').oninput = e => { q.n = e.target.value; salvarDebounced(); };
      qEl.querySelector('.inp-pergunta').oninput = e => { q.pergunta = e.target.value; salvarDebounced(); };
      qEl.querySelector('.inp-resposta').oninput = e => { q.resposta = e.target.value; salvarDebounced(); };
      qEl.querySelector('[data-acao=rm-quesito]').onclick = () => { g.itens.splice(qi, 1); salvar(); renderQuesitos(); };
    });
  });
}

/* --------------------------- tabela NBR ----------------------------------- */
function renderNBR() {
  const cont = $('#tabela-fund');
  if (!cont) return;
  let html = '<div class="fund-tab">';
  FUND_REGRESSAO.forEach((f, i) => {
    const at = dados.fundamentacao.itens[i];
    html += `<div class="fund-item" data-i="${i}">
      <div class="fund-desc"><b>Item ${i + 1}</b> — ${esc(f.item)}</div>
      <div class="fund-ops">
        ${[3, 2, 1].map(g => `<label class="fund-op ${at === g ? 'ativo' : ''}">
          <input type="radio" name="fund${i}" value="${g}" ${at === g ? 'checked' : ''}>
          <b>Grau ${g === 3 ? 'III' : g === 2 ? 'II' : 'I'}</b> (${g} pt${g > 1 ? 's' : ''})<br><small>${esc(f['g' + g])}</small>
        </label>`).join('')}
      </div>
    </div>`;
  });
  html += '</div>';
  cont.innerHTML = html;
  cont.querySelectorAll('input[type=radio]').forEach(r => {
    r.onchange = () => {
      const i = Number(r.closest('.fund-item').dataset.i);
      dados.fundamentacao.itens[i] = Number(r.value);
      salvar(); renderNBR();
    };
  });
  const gf = grauFundamentacao(dados.fundamentacao.itens);
  let precisaoTxt = '';
  const mn = num(dados.sisdea.valorUnitMin), ct = num(dados.sisdea.valorUnitCentral), mx = num(dados.sisdea.valorUnitMax);
  if (mn && ct && mx) {
    const gp = grauPrecisao(mn, ct, mx);
    precisaoTxt = `<div>Precisão: amplitude do IC = <b>${gp.amp.toLocaleString('pt-BR', { maximumFractionDigits: 2 })}%</b> → <b>${gp.grau}</b></div>`;
  } else precisaoTxt = '<div class="nota">Precisão: preencha os valores unitários mín/central/máx na seção SisDEA para calcular.</div>';
  $('#painel-grau').innerHTML = `<div>Fundamentação: <b>${gf.pontos} pontos</b> → <b>${gf.grau}</b></div>${precisaoTxt}`;
}

/* ===================== VALIDAÇÃO E GERAÇÃO ================================ */
function validar() {
  const d = dados; const pend = []; const avisos = [];
  const jud = d.modo === 'judicial';
  if (jud) {
    if (!d.processo.juizo) pend.push('Juízo/Vara/Comarca (seção Capa)');
    if (!d.processo.numero) pend.push('Número do processo (seção Capa)');
    if (!d.processo.intimacaoVistoriaRef) avisos.push('Sem referência da intimação das partes para a vistoria — o juiz confere isso.');
    if (!d.antecedentes) avisos.push('Antecedentes da lide vazios (seção Considerações Preliminares).');
  } else {
    if (!d.solicitante.nome) pend.push('Nome do solicitante (seção Capa)');
    if (!d.solicitante.finalidade) pend.push('Finalidade da avaliação (seção Capa)');
    if (!d.extra.cidade) pend.push('Cidade do imóvel (seção Capa)');
    if (!d.extra.liquidez) avisos.push('Classificação de liquidez não marcada (seção Capa) — sai no RESUMO.');
    if (!d.extra.diagnosticoMercado) avisos.push('Diagnóstico de mercado vazio (seção Região e Imóvel).');
    if (!d.extra.metodoTexto) avisos.push('Texto de indicação do método vazio (seção Pesquisa e Amostra).');
    if (!d.extra.codigo) avisos.push('Sem código do laudo para o cabeçalho (ex.: GALPÃO-VOT-105-R00).');
    if (!d.extra.artNumero) avisos.push('Nº da ART não informado — o Anexo V sairá com marcador de pendência.');
  }
  if (!d.imovel.tipo) pend.push('Tipo do imóvel (seção Capa)');
  if (!d.imovel.endereco) pend.push('Endereço do imóvel (seção Capa)');
  if (!d.imovel.matricula) pend.push('Matrícula do imóvel (seção Capa)');
  if (!d.assinatura.data) pend.push('Data da assinatura (seção Capa)');
  if (!d.vistoria.data) pend.push('Data da vistoria');
  if (!d.resultado.dataBase) pend.push('Data-base da avaliação (seção SisDEA e Resultado)');
  if (num(d.resultado.valorAdotado) == null) pend.push('Valor adotado (seção SisDEA e Resultado)');
  if (!d.documentos.length) avisos.push('Nenhum documento listado na seção Documentos Analisados.');
  if (!d.fotos.length) avisos.push('Nenhuma foto adicionada — o registro fotográfico sairá com marcador de pendência.');
  else if (d.fotos.some(f => !f.legenda)) avisos.push('Há fotos sem legenda descritiva.');
  if (!d.amostra.elementos.length) avisos.push('Amostra vazia — a tabela de comparáveis não sairá no laudo.');
  d.amostra.elementos.forEach((e, i) => {
    if (num(e.area) == null || num(e.valor) == null) pend.push(`Elemento ${i + 1} da amostra sem área ou valor numérico.`);
  });
  if (jud) {
    if (!d.quesitos.length) avisos.push('Nenhum quesito cadastrado — confirme que não há quesitos nos autos.');
    d.quesitos.forEach(g => g.itens.forEach(q => {
      if (q.pergunta && !q.resposta) pend.push(`Quesito ${q.n} (${g.parte || 'sem grupo'}) sem resposta — todos precisam de resposta.`);
    }));
  }
  if (jud) {
    if (!d.conclusoes.length) avisos.push('Nenhuma conclusão cadastrada (seção Conclusões).');
    if (!d.anexos.some(a => /ART/i.test(a))) avisos.push('Nenhum anexo menciona a ART — ela é obrigatória; lembre de recolhê-la.');
  }
  const mn = num(d.resultado.valorMin), mx = num(d.resultado.valorMax), va = num(d.resultado.valorAdotado);
  if (mn != null && mx != null && va != null && (va < mn || va > mx)) avisos.push('O valor adotado está fora do intervalo mínimo–máximo informado.');
  return { pend, avisos };
}

function renderChecklist() {
  const cont = $('#checklist');
  if (!cont) return;
  const { pend, avisos } = validar();
  let html = '';
  if (!pend.length && !avisos.length) html = '<div class="ok-box">✔ Nenhuma pendência encontrada. Pronto para gerar.</div>';
  if (pend.length) html += '<div class="pend-box"><b>Pendências (impedem a geração):</b><ul>' + pend.map(p => `<li>${esc(p)}</li>`).join('') + '</ul></div>';
  if (avisos.length) html += '<div class="aviso-box"><b>Avisos (confira antes de entregar):</b><ul>' + avisos.map(p => `<li>${esc(p)}</li>`).join('') + '</ul></div>';
  const va = num(dados.resultado.valorAdotado);
  if (va != null) html += `<div class="resumo-valor">Valor adotado: <b>${fmtBRL(va)}</b> — <i>${esc(extensoReais(va))}</i> — data-base ${esc(dados.resultado.dataBase || '—')}</div>`;
  cont.innerHTML = html;
}

async function montarConfig() {
  const d = dados;
  const fotos = [];
  for (const f of d.fotos) {
    const blob = await fotoGet(f.id).catch(() => null);
    if (!blob) continue;
    fotos.push({ data: new Uint8Array(await blob.arrayBuffer()), width: f.width, height: f.height, tipo: f.tipo, legenda: f.legenda });
  }
  const temSisdea = d.sisdea.funcaoEstimativa || num(d.sisdea.valorUnitCentral) != null;
  return {
    modo: d.modo,
    processo: d.processo,
    solicitante: d.modo === 'extrajudicial' ? d.solicitante : null,
    imovel: {
      ...d.imovel,
      areaPrivativa: num(d.imovel.areaPrivativa), areaComum: num(d.imovel.areaComum),
      areaTotal: num(d.imovel.areaTotal), areaTerreno: num(d.imovel.areaTerreno),
      areaConstruida: num(d.imovel.areaConstruida),
      onus: d.imovel.onus.filter(Boolean),
    },
    antecedentes: d.antecedentes || null,
    vistoria: d.vistoria,
    documentos: d.documentos.filter(x => x.titulo),
    regiao: d.regiao,
    fotos,
    metodologia: d.metodologia,
    amostra: {
      periodoColeta: d.amostra.periodoColeta, criterios: d.amostra.criterios,
      elementos: d.amostra.elementos.filter(e => e.endereco).map((e, i) => ({
        id: i + 1, endereco: e.endereco, area: num(e.area) || 0, valor: num(e.valor) || 0,
        informante: e.informante, fonte: e.fonte,
      })),
    },
    sisdea: temSisdea ? {
      funcaoEstimativa: d.sisdea.funcaoEstimativa,
      variaveis: d.sisdea.variaveis.split('\n').map(s => s.trim()).filter(Boolean).map(nome => ({ nome })),
      coefDeterminacao: d.sisdea.coefDeterminacao, coefCorrelacao: d.sisdea.coefCorrelacao,
      nivelConfianca: num(d.sisdea.nivelConfianca) || 80,
      atributos: d.sisdea.atributos.filter(a => a.nome),
      valorUnitMin: num(d.sisdea.valorUnitMin), valorUnitCentral: num(d.sisdea.valorUnitCentral), valorUnitMax: num(d.sisdea.valorUnitMax),
    } : null,
    benfeitorias: d.usarBenfeitorias ? {
      cubReferencia: d.benfeitorias.cubReferencia, cubValor: num(d.benfeitorias.cubValor),
      areaEquivalente: num(d.benfeitorias.areaEquivalente), bdi: num(d.benfeitorias.bdi),
      idade: num(d.benfeitorias.idade), vidaUtil: num(d.benfeitorias.vidaUtil),
      estadoConservacao: d.benfeitorias.estadoConservacao,
      percentualRossHeidecke: num(d.benfeitorias.percentualRossHeidecke),
      fatorComercializacao: num(d.benfeitorias.fatorComercializacao),
      valorTerreno: num(d.benfeitorias.valorTerreno),
    } : null,
    resultado: {
      dataBase: d.resultado.dataBase,
      valorMin: num(d.resultado.valorMin), valorMax: num(d.resultado.valorMax),
      valorAdotado: num(d.resultado.valorAdotado),
      valorUnitario: num(d.resultado.valorUnitario), unidadeReferencia: d.resultado.unidadeReferencia,
      observacao: d.resultado.observacao,
    },
    fundamentacao: { itens: d.fundamentacao.itens },
    quesitos: d.quesitos.filter(g => g.itens.length).map(g => ({ parte: g.parte, itens: g.itens })),
    conclusoes: d.conclusoes.filter(Boolean),
    anexos: d.anexos.filter(Boolean),
    assinatura: d.assinatura,
  };
}

/* Config do gerador extrajudicial (padrão RESUMO → 11 seções → Anexos I–V) */
async function montarConfigExtra() {
  const d = dados; const x = d.extra;
  const fotos = [];
  for (const f of d.fotos) {
    const blob = await fotoGet(f.id).catch(() => null);
    if (!blob) continue;
    fotos.push({ data: new Uint8Array(await blob.arrayBuffer()), width: f.width, height: f.height, tipo: f.tipo, legenda: f.legenda });
  }
  const metodoRotulos = { MCDDM: 'Método Comparativo Direto de Dados de Mercado', evolutivo: 'Método Evolutivo', involutivo: 'Método Involutivo' };
  const caBase = num(x.caValorUnitBase) != null ? num(x.caValorUnitBase) : num(d.sisdea.valorUnitCentral);
  return {
    codigo: x.codigo,
    solicitante: d.solicitante,
    proprietario: x.proprietario, ocupante: x.ocupante,
    objetivo: x.objetivo, objetivoCurto: x.objetivoCurto,
    cidade: x.cidade, uf: x.uf, bairro: x.bairro, liquidez: x.liquidez,
    imovel: {
      ...d.imovel,
      areaPrivativa: num(d.imovel.areaPrivativa), areaComum: num(d.imovel.areaComum),
      areaTotal: num(d.imovel.areaTotal), areaTerreno: num(d.imovel.areaTerreno),
      areaConstruida: num(d.imovel.areaConstruida),
    },
    vistoria: d.vistoria,
    regiao: d.regiao,
    caracterizacaoImovel: d.imovel.descricao,
    caracterizacaoTerreno: x.caracterizacaoTerreno,
    coordenadas: x.coordenadas,
    diagnosticoMercado: x.diagnosticoMercado,
    metodoRotulo: metodoRotulos[d.metodologia.metodo] || d.metodologia.metodo,
    metodoTexto: x.metodoTexto,
    tituloAvaliacao: x.tituloAvaliacao,
    avaliacaoTexto: x.avaliacaoTexto,
    variaveis: d.sisdea.variaveis.split('\n').map(s => s.trim()).filter(Boolean),
    fundamentacao: { itens: d.fundamentacao.itens },
    dadosAvaliando: x.dadosAvaliando.filter(a => a.variavel),
    sisdea: {
      funcaoEstimativa: d.sisdea.funcaoEstimativa,
      coefCorrelacao: d.sisdea.coefCorrelacao, coefDeterminacao: d.sisdea.coefDeterminacao,
      nivelConfianca: num(d.sisdea.nivelConfianca) || 80,
      valorUnitMin: num(d.sisdea.valorUnitMin), valorUnitCentral: num(d.sisdea.valorUnitCentral), valorUnitMax: num(d.sisdea.valorUnitMax),
    },
    totalPesquisado: x.totalPesquisado, totalUtilizado: x.totalUtilizado,
    campoArbitrio: caBase != null ? {
      pct: num(x.campoArbitrioPct) != null ? num(x.campoArbitrioPct) : 15,
      valorUnitBase: caBase,
      areaReferencia: num(x.caAreaReferencia) || num(d.imovel.areaTerreno),
      justificativa: x.caJustificativa,
      valorUnitAdotado: num(x.caValorUnitAdotado),
      valorTotalAdotado: num(x.caValorTotalAdotado),
    } : null,
    custoReedicao: d.usarBenfeitorias ? {
      texto: x.crTexto,
      cubReferencia: d.benfeitorias.cubReferencia, cubValor: num(d.benfeitorias.cubValor),
      area: num(d.benfeitorias.areaEquivalente),
      custosNaoContempladosPct: num(x.crCustosNaoContemplados),
      bdi: num(d.benfeitorias.bdi),
      idade: num(d.benfeitorias.idade), vidaUtil: num(d.benfeitorias.vidaUtil),
      estadoConservacao: d.benfeitorias.estadoConservacao,
      depreciacaoPct: num(d.benfeitorias.percentualRossHeidecke),
      valorBenfeitoria: num(x.crValorBenfeitoria),
    } : null,
    fatorComercializacao: { valor: num(d.benfeitorias.fatorComercializacao), justificativa: x.fcJustificativa },
    conclusao: {
      dataReferencia: d.resultado.dataBase,
      valorTerreno: num(x.concValorTerreno) != null ? num(x.concValorTerreno) : num(x.caValorTotalAdotado),
      valorBenfeitoria: num(x.concValorBenfeitoria) != null ? num(x.concValorBenfeitoria) : num(x.crValorBenfeitoria),
      fc: num(x.concFC) != null ? num(x.concFC) : num(d.benfeitorias.fatorComercializacao),
      valorFinal: num(x.concValorFinal),
      valorAdotado: num(d.resultado.valorAdotado),
      observacao: x.concObservacao,
    },
    anexosLista: [
      'Tabela de dados amostrais',
      'Cálculos – modelos de regressão, tratamentos estatísticos e projeções de valor',
      'Documentação Fotográfica',
      'Documentação do imóvel',
      'ART – Anotação de Responsabilidade Técnica',
    ],
    amostra: {
      elementos: d.amostra.elementos.filter(e => e.endereco).map((e, i) => ({
        id: i + 1, endereco: e.endereco, area: num(e.area) || 0, valor: num(e.valor) || 0,
        informante: e.informante, fonte: e.fonte,
      })),
      observacao: x.amostraObservacao,
    },
    fotos,
    documentos: d.documentos.filter(dd => dd.titulo),
    artNumero: x.artNumero || null,
    assinatura: d.assinatura,
  };
}

async function gerar() {
  const st = $('#status-gerar');
  const { pend } = validar();
  if (pend.length) { st.textContent = 'Resolva as pendências acima antes de gerar.'; st.className = 'erro'; return; }
  st.textContent = 'Gerando…'; st.className = '';
  try {
    const doc = dados.modo === 'extrajudicial'
      ? buildLaudoExtra(await montarConfigExtra())
      : buildLaudo(await montarConfig());
    const blob = await Packer.toBlob(doc);
    let nome = dados.saida.trim();
    if (!nome) {
      nome = dados.modo === 'judicial'
        ? 'Laudo Pericial de Avaliacao - Proc ' + (dados.processo.numero || 'sem numero') + '.docx'
        : 'Laudo de Avaliacao - ' + (dados.extra.codigo || dados.nomeTrabalho || dados.imovel.tipo || 'imovel') + '.docx';
      nome = nome.replace(/[\\/:*?"<>|]/g, '-');
    }
    if (!/\.docx$/i.test(nome)) nome += '.docx';
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = nome;
    document.body.appendChild(a); a.click(); a.remove();
    st.textContent = '✔ Arquivo gerado: ' + nome + ' — abra no Word e pressione F9 no sumário para atualizar os campos.';
    st.className = 'ok';
  } catch (e) {
    console.error(e);
    st.textContent = 'Erro ao gerar: ' + e.message; st.className = 'erro';
  }
}

/* ===================== EXPORTAR / IMPORTAR ================================ */
function blobParaB64(blob) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result.split(',')[1]); r.onerror = rej;
    r.readAsDataURL(blob);
  });
}
async function exportar() {
  const fotosB64 = {};
  for (const f of dados.fotos) {
    const blob = await fotoGet(f.id).catch(() => null);
    if (blob) fotosB64[f.id] = { b64: await blobParaB64(blob), mime: blob.type || (f.tipo === 'png' ? 'image/png' : 'image/jpeg') };
  }
  const pacote = { app: 'laudo-santos-engenharia', versao: 1, dados, fotosB64 };
  const blob = new Blob([JSON.stringify(pacote)], { type: 'application/json' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'laudo-dados-' + (dados.nomeTrabalho || 'trabalho').replace(/[\\/:*?"<>| ]+/g, '-') + '.json';
  document.body.appendChild(a); a.click(); a.remove();
}
async function importar(file) {
  const pacote = JSON.parse(await file.text());
  if (!pacote.dados) { alert('Arquivo inválido — não é um backup deste aplicativo.'); return; }
  dados = Object.assign(VAZIO(), pacote.dados);
  dados.extra = Object.assign(VAZIO().extra, pacote.dados.extra || {});
  for (const [id, f] of Object.entries(pacote.fotosB64 || {})) {
    const bin = Uint8Array.from(atob(f.b64), c => c.charCodeAt(0));
    await fotoPut(id, new Blob([bin], { type: f.mime }));
  }
  salvar(); abrirSecao(secaoAtual);
}

/* ===================== NAVEGAÇÃO E RENDER ================================= */
let secaoAtual = 'capa';

function atualizarNav() {
  document.querySelectorAll('#nav .nav-item').forEach(li => {
    const s = li.dataset.sec;
    li.classList.toggle('ativo', s === secaoAtual);
    const done = COMPLETA[s] && COMPLETA[s](dados);
    li.querySelector('.check').textContent = done ? '✓' : '';
    const soJud = (s === 'quesitos');
    li.classList.toggle('apagado', soJud && dados.modo !== 'judicial');
  });
}

function aplicarModoVisual() {
  const jud = dados.modo === 'judicial';
  document.querySelectorAll('.so-judicial').forEach(e => e.style.display = jud ? '' : 'none');
  document.querySelectorAll('.so-extrajudicial').forEach(e => e.style.display = jud ? 'none' : '');
  const bb = $('#bloco-benfeitorias');
  if (bb) bb.style.display = dados.usarBenfeitorias ? '' : 'none';
}

function previewExtenso() {
  const el = $('#preview-extenso');
  if (!el) return;
  const v = num(dados.resultado.valorAdotado);
  el.textContent = v != null ? fmtBRL(v) + '  —  (' + extensoReais(v) + ')' : 'O valor por extenso aparece aqui automaticamente.';
}

function bindCampos(raiz) {
  raiz.querySelectorAll('[data-bind]').forEach(inp => {
    const path = inp.dataset.bind;
    const v = get(dados, path);
    if (inp.type === 'checkbox') inp.checked = !!v;
    else inp.value = v == null ? '' : v;
    inp.addEventListener('input', () => {
      set(dados, path, inp.type === 'checkbox' ? inp.checked : inp.value);
      salvarDebounced();
      if (path === 'modo' || path === 'usarBenfeitorias') { aplicarModoVisual(); atualizarNav(); }
      if (path.startsWith('resultado.')) previewExtenso();
    });
  });
}

function abrirSecao(id) {
  secaoAtual = id;
  const main = $('#conteudo');
  main.innerHTML = FORMS[id]();
  bindCampos(main);

  if (id === 'documentos') listaEditor($('#lista-documentos'), dados.documentos, [
    { campo: 'titulo', rotulo: 'Documento', dica: 'Matrícula nº 98.765 do CRI do Guarujá/SP', largura: 3 },
    { campo: 'origem', rotulo: 'Origem', dica: 'autos / parte autora / diligências do perito', largura: 1.4 },
    { campo: 'ref', rotulo: 'Referência', dica: 'fls. 45-49 / ID 12345', largura: 1 },
  ], { rotuloAdd: 'Adicionar documento', prefixo: i => 'DOC ' + String(i + 1).padStart(2, '0'), vazio: 'Nenhum documento listado ainda.' });

  if (id === 'regiao') listaSimples($('#lista-onus'), dados.imovel.onus, { rotuloAdd: 'Adicionar ônus/gravame', dica: 'Penhora nos autos em referência (Av.6 da matrícula)', vazio: 'Nenhum ônus registrado — deixe vazio se a matrícula estiver livre.' });

  if (id === 'fotos') {
    $('#input-fotos').addEventListener('change', e => { adicionarFotos([...e.target.files]); e.target.value = ''; });
    renderFotos();
  }

  if (id === 'amostra') listaEditor($('#lista-amostra'), dados.amostra.elementos, [
    { campo: 'endereco', rotulo: 'Endereço / bairro', dica: 'Rua das Gaivotas, 180 — Enseada', largura: 2.4 },
    { campo: 'area', rotulo: 'Área m²', dica: '95', largura: 0.6 },
    { campo: 'valor', rotulo: 'Valor R$', dica: '380.000', largura: 0.9 },
    { campo: 'informante', rotulo: 'Informante/contato', dica: 'Imob. Mar Azul — (13) 3355-0001', largura: 1.6 },
    { campo: 'fonte', rotulo: 'Fonte', dica: 'ZAP Imóveis, 06/2026', largura: 1.1 },
  ], { rotuloAdd: 'Adicionar elemento comparável', vazio: 'Nenhum elemento na amostra ainda.' });

  if (id === 'sisdea') {
    listaEditor($('#lista-atributos'), dados.sisdea.atributos, [
      { campo: 'nome', rotulo: 'Atributo', dica: 'Área privativa', largura: 1.4 },
      { campo: 'valor', rotulo: 'Valor', dica: '98,00 m²', largura: 1 },
    ], { rotuloAdd: 'Adicionar atributo', vazio: 'Nenhum atributo informado.' });
    listaEditor($('#lista-dados-avaliando'), dados.extra.dadosAvaliando, [
      { campo: 'variavel', rotulo: 'Variável', dica: 'Área (m²)', largura: 1.4 },
      { campo: 'conteudo', rotulo: 'Conteúdo', dica: '1.000,00', largura: 1 },
      { campo: 'extrapolacao', rotulo: 'Extrapolação', dica: 'Não / Sim / desabilitada', largura: 1 },
    ], { rotuloAdd: 'Adicionar variável do avaliando', vazio: 'Nenhuma variável informada.' });
    previewExtenso();
  }

  if (id === 'nbr') renderNBR();
  if (id === 'quesitos') renderQuesitos();
  if (id === 'conclusoes') {
    listaSimples($('#lista-conclusoes'), dados.conclusoes, { rotuloAdd: 'Adicionar conclusão', dica: 'O imóvel avaliando é..., com área de..., em estado de conservação...', vazio: 'Nenhuma conclusão ainda.' });
    listaSimples($('#lista-anexos'), dados.anexos, { rotuloAdd: 'Adicionar anexo', prefixo: i => 'ANEXO ' + String.fromCharCode(65 + i), dica: 'ART nº ... — CREA-SP', vazio: 'Nenhum anexo listado.' });
  }
  if (id === 'gerar') {
    renderChecklist();
    $('#btn-gerar').onclick = gerar;
    $('#btn-exportar').onclick = exportar;
    $('#input-importar').addEventListener('change', e => { if (e.target.files[0]) importar(e.target.files[0]); });
    $('#btn-novo').onclick = async () => {
      if (!confirm('Apagar o trabalho atual e começar um laudo novo? Exporte o backup antes, se quiser guardar.')) return;
      for (const f of dados.fotos) await fotoDel(f.id).catch(() => {});
      dados = VAZIO(); salvar(); abrirSecao('capa');
    };
  }

  aplicarModoVisual();
  atualizarNav();
  main.scrollTop = 0;
}

function montarNav() {
  const ul = $('#nav');
  ul.innerHTML = SECOES.map(s =>
    `<li class="nav-item" data-sec="${s.id}"><span class="num">${s.num}</span> ${s.titulo} <span class="check"></span></li>`).join('');
  ul.querySelectorAll('.nav-item').forEach(li => li.onclick = () => abrirSecao(li.dataset.sec));
}

/* ============================ BOOT ======================================== */
window.addEventListener('beforeunload', () => { clearTimeout(salvarT); salvar(); });

window.addEventListener('DOMContentLoaded', () => {
  try {
    const salvo = localStorage.getItem(LS_KEY);
    if (salvo) {
      const lido = JSON.parse(salvo);
      dados = Object.assign(VAZIO(), lido);
      // trabalhos salvos por versões antigas podem não ter todos os campos de "extra"
      dados.extra = Object.assign(VAZIO().extra, lido.extra || {});
    }
  } catch (e) { console.error(e); }
  $('#perito-nome').textContent = PERITO.nome;
  $('#perito-crea').textContent = PERITO.titulo + ' — ' + PERITO.crea;
  montarNav();
  abrirSecao('capa');
});

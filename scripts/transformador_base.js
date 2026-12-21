/*
 * Transforma uma exportação BASE do Siprov (associados/benefícios, .xlsx) no
 * conjunto de dados do painel (mesma estrutura do modelo _14) e devolve o objeto.
 *
 * Uso: const build = require('./transformador_base'); const data = build(caminhoXlsx, ateISO);
 *   caminhoXlsx: caminho do BASE_*.xlsx
 *   ateISO: data limite de adesão (ex '2026-07-20'); adesões depois disso são ignoradas nas vendas/série diária
 *
 * Regras de limpeza embutidas: remove testes (loja "Teste Rodar", nomes de teste,
 * situação Recusado/vazia) e garante que todo representante tenha unidade
 * (unidade vem do mapa consultor->franquia; sem mapa => descartado e logado).
 */
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const MAPA = JSON.parse(fs.readFileSync(path.join(__dirname, 'mapa_unidades.json'), 'utf8'));

// De-para de cadastros duplicados no Siprov (mesma pessoa gravada duas vezes). Confirmado contra o
// cadastro oficial REPRESENTANTES.xlsx, que traz UMA entrada só para a pessoa. Chave e valor em MAIÚSCULAS.
const ALIAS_CONSULTOR = {
  'CARLOS EDUARDO CORDEIRO N': 'CARLOS EDUARDO CORDEIRO', // cadastro oficial: 1 entrada, CPF 040.609.489-69
};

// Consultor por PLACA, para quando o Siprov exporta a placa SEM consultor e sem agência e a cotação do PPM aponta
// outra pessoa. Só vale com o consultor vazio na BASE (se o Siprov corrigir, a BASE manda).
// 22/10/2026 (Talita): BCO0166/JCD8E82 (Ivaldo Boetto Cotrim) — proposta 32114 assinada via Fontana & Cortez
// (Leandro), mas a cotação 32275 do PPM estava em "Luiz Andre / Rodar Gestão".
const CONSULTOR_POR_PLACA = {
  BCO0166: 'LEANDRO SANTOS CORTEZ',
  JCD8E82: 'LEANDRO SANTOS CORTEZ',
};

// Troca de unidade COM DATA: a partir de `desde` (data de adesão, inclusive) o consultor conta para a nova
// unidade; adesões anteriores seguem na unidade do mapa_unidades.json. Na tabela de representantes ele
// aparece na unidade vigente (a mais recente). Chave em MAIÚSCULAS, lista em ordem crescente de `desde`.
const MAPA_VIGENCIA = {
  // 30/09/2026 (Talita): Izidoro passou de Ponta Grossa para Alto Boqueirão a partir de 28/08/2026.
  'IZIDORO SVARCZ': [{ desde: '2026-08-28', unidade: 'Kcor Unidade Curitiba - Alto Boqueirão' }],
};
function unidadeDoMapa(nomeUpper, adesaoISO) {
  const trocas = MAPA_VIGENCIA[nomeUpper];
  if (trocas) {
    // sem data de adesão: vale a unidade vigente (última troca)
    const vale = trocas.filter(t => !adesaoISO || adesaoISO >= t.desde).pop();
    if (vale) return vale.unidade;
  }
  return MAPA[nomeUpper];
}
function unidadeVigente(nomeUpper) {
  const trocas = MAPA_VIGENCIA[nomeUpper];
  return trocas ? trocas[trocas.length - 1].unidade : null;
}

// nomes das colunas no cabeçalho do BASE (linha 2 da planilha) — resolvidos para índice
// em tempo de execução, porque o Siprov já mudou a ordem/qtde de colunas entre exportações
// (ex.: layout de 04/08 tinha índices diferentes do layout de 10/08). Buscar por nome evita
// que uma mudança de leiaute quebre o pipeline silenciosamente (tudo cairia a zero).
const NOMES_COLUNA = {
  cpfAssociado: 'ASSOCIADO - CPF/CNPJ',
  situacao: 'BENEFÍCIO - SITUAÇÃO ATUAL',
  valorAjust: 'BENEFÍCIO - VALOR DA MENSALIDADE AJUSTADA',
  placa: 'VEÍCULO - PLACA DO VEÍCULO',
  cpfConsultor: 'BENEFÍCIO - CPF/CNPJ DO CONSULTOR',
  adesao: 'BENEFÍCIO - DATA DE ADESÃO',
  loja: 'BENEFÍCIO - LOJA - NOME FANTASIA',
  consultor: 'BENEFÍCIO - NOME DO CONSULTOR',
  representante: 'BENEFÍCIO - REPRESENTANTE',
};
function resolverColunas(headerRow) {
  const norm = s => (s || '').toString().trim().toUpperCase();
  const idx = {};
  for (const [chave, nomeCol] of Object.entries(NOMES_COLUNA)) {
    const i = headerRow.findIndex(h => norm(h) === norm(nomeCol));
    if (i === -1) throw new Error('coluna não encontrada no BASE: "' + nomeCol + '" (leiaute do Siprov mudou?)');
    idx[chave] = i;
  }
  return idx;
}
// Janela MÓVEL de 4 meses (mês mais antigo cai, mês novo entra), terminando sempre no mês de "ate" —
// pedido da Eduarda em 01/09/2026 pra não quebrar na virada mai-jun-jul-ago -> jun-jul-ago-set. Nada
// mais no pipeline pode hardcodar nome de mês: os 4 nomes da janela vêm em kpis.janela (ver build()).
const NOMES_MES_PT = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
function nomeMes(mesIso) { return NOMES_MES_PT[+mesIso.split('-')[1] - 1]; }
function janelaMeses(ateISO, n) {
  const [anoAte, mesAteNum] = ateISO.split('-').slice(0, 2).map(Number);
  const out = [];
  for (let i = n - 1; i >= 0; i--) {
    let m = mesAteNum - i, a = anoAte;
    while (m <= 0) { m += 12; a -= 1; }
    out.push(a + '-' + String(m).padStart(2, '0'));
  }
  return out; // [mais antigo, ..., mês de "ate"]
}

function titleCase(s) {
  return (s || '').toString().trim().toLowerCase().replace(/\s+/g, ' ')
    .split(' ').map(w => ['de','da','do','e','dos','das'].includes(w) ? w : (w.charAt(0).toUpperCase() + w.slice(1))).join(' ');
}
// Unidades que devem ser SOMADAS em outra (chave sem código, sem acento, maiúscula). Vale para qualquer
// origem do nome (mapa, franquia do PPM, Relatório de Subscrição).
// 15/10/2026 (Talita): tudo que for Kcor Light Maringá - Jardim Paraíso conta em Kcor Maringá.
const UNIDADE_ALIAS = {
  'KCOR LIGHT MARINGA - JARDIM PARAISO': '237 - Kcor Maringá',
  // 06/11/2026: Siprov e PPM (franquia 150) chamam de "Água Verde" a mesma unidade que o painel chama de Alto
  // Boqueirão (agência A.F. Orth — Luccas, Luiz Fernando Orth, Izidoro, Jap Assessoria). Sem isso a unidade
  // aparece dividida em duas.
  'KCOR UNIDADE CURITIBA - AGUA VERDE': 'Kcor Unidade Curitiba - Alto Boqueirão',
  // 17/11/2026: "Maria I. Carneiro Ltda" (franqueado no Relatório de Subscrição / agência no Siprov) é a Kcor São
  // Paulo — Elisangela Luna da Silva e outras placas caíam numa unidade separada.
  'MARIA I. CARNEIRO LTDA': '946 - Kcor São Paulo',
  'KCOR SAO PAULO MARIA I. CARNEIRO LTDA': '946 - Kcor São Paulo',
};
const semAcentoUpper = s => (s || '').toString().normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
function canonicalizeUnidade(s) {
  // remove o código numérico na frente ("689 - Kcor Londrina" -> "Kcor Londrina") e padroniza capitalização
  let semCodigo = (s || '').toString().trim().replace(/^\d+\s*-\s*/, '');
  const alias = UNIDADE_ALIAS[semAcentoUpper(semCodigo)];
  if (alias) semCodigo = alias.replace(/^\d+\s*-\s*/, '');
  return titleCase(semCodigo);
}
function ehTeste(consultor, loja, associado) {
  const n = (consultor || '').trim().toLowerCase();
  if ((loja || '').trim().toLowerCase() === 'teste rodar') return true;
  // 23/10/2026: cadastros de teste com consultor vazio/real ("Mari Teste 2310", "teste todos os produtos",
  // consultor "Marcia Teste") estavam contando como venda — AAA1010/BBB2020 em out, AAA1234 em set.
  if (/\btestes?\b/i.test(associado || '')) return true;
  return n === 'eduarda' || n === 'yara' || n === 'teste' || /\bteste?\b/.test(n) || n.includes('(teste)');
}
// O formato da coluna de data NÃO pode ser decidido linha a linha: "8/5/26" é ambíguo (5/ago em M/D,
// 8/mai em D/M). Chutar D/M jogava toda adesão de agosto com dia <= 12 para outros meses — foi o que
// criou 581 "adesões" em set/out/nov/dez no export de 20/08 e fez agosto fechar em 248 em vez de 354.
// Então varremos a COLUNA INTEIRA: se alguma linha tem 2º componente > 12 o arquivo é M/D; se alguma
// tem 1º > 12 é D/M. Mesma estratégia já usada em leitor_subscricao.js.
function partesData(v) {
  const m = String(v == null ? '' : v).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
  return m ? [+m[1], +m[2], +m[3]] : null;
}
function detectarFormatoData(valores) {
  let temDia2 = false, temDia1 = false;
  for (const v of valores) {
    const p = partesData(v); if (!p) continue;
    if (p[1] > 12) temDia2 = true;
    if (p[0] > 12) temDia1 = true;
  }
  if (temDia2 && !temDia1) return 'MDY';
  if (temDia1 && !temDia2) return 'DMY';
  if (temDia1 && temDia2) throw new Error('coluna DATA DE ADESÃO do BASE tem linhas em D/M E em M/D — export inconsistente');
  return 'DMY';
}
function parseISO(d, formato) {
  const p = partesData(d); if (!p) return null;
  let [a, b, ano] = p;
  if (ano < 100) ano += 2000;
  const dia = formato === 'MDY' ? b : a;
  const mes = formato === 'MDY' ? a : b;
  if (mes < 1 || mes > 12 || dia < 1 || dia > 31) return null;
  return ano + '-' + String(mes).padStart(2, '0') + '-' + String(dia).padStart(2, '0');
}
function normPlaca(v) {
  const p = (v == null ? '' : v).toString().toUpperCase().replace(/[^A-Z0-9]/g, '');
  return p.length >= 6 ? p : '';
}
function toNum(v) {
  if (v == null || v === '') return 0;
  const n = parseFloat(v.toString().replace(/[^\d,.-]/g, '').replace(/\.(?=\d{3}(\D|$))/g, '').replace(',', '.'));
  return isNaN(n) ? 0 : n;
}

// sinais (opcional): mapas auxiliares para preencher o que o Siprov deixou em branco, todos chaveados por
// PLACA — a única chave que existe nas três fontes (o Nº da cotação não serve: quando uma cotação vira
// subscrição ela SAI do Controle de Cotações, os dois arquivos são conjuntos disjuntos).
//   placa2rep / placa2unidade         - Controle de Subscrição V2 (quem transmitiu a proposta)
//   placa2repCot / placa2unidadeCot   - Controle de Cotações V2 (quem cotou) — pega o que a subscrição não tem
//   cpfAssoc2unidade                  - CPF do associado -> franqueado ("Relatório de Subscrição"), mais fraco
// Precedência: o que a BASE informa SEMPRE vence; estes sinais só preenchem lacunas. Ver scripts/ledger_placas.js,
// que monta o livro-razão por placa usado para validar esta cascata.
module.exports = function build(xlsxPath, ateISO, sinais) {
  const { placa2rep = {}, placa2unidade = {}, placa2repCot = {}, placa2unidadeCot = {},
    cpfAssoc2unidade = null, reativacoes = {} } = sinais || {};
  const wb = XLSX.readFile(xlsxPath);
  const todasLinhas = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: false });

  // Detecta se há linha de título antes do cabeçalho: alguns arquivos têm "BASE" na linha 0,
  // outros começam direto com cabeçalho. Verifica se linha 0 contém palavras-chave de coluna.
  const ehCabecalho = (linha) => linha.some(h => h && /ASSOCIADO|BENEFÍCIO|VEÍCULO|ENDEREÇO/.test(h));
  const temTitulo = !ehCabecalho(todasLinhas[0]);
  const linhaHeader = temTitulo ? 1 : 0;
  const dataInicio = temTitulo ? 2 : 1;

  const C = resolverColunas(todasLinhas[linhaHeader]);
  // ID do benefício: opcional (só usado para casar as reativações do livro-razão local; leiaute antigo pode não ter)
  const idxIdBeneficio = todasLinhas[linhaHeader].findIndex(h => (h || '').toString().trim().toUpperCase() === 'BENEFÍCIO - ID DO BENEFÍCIO');
  const idxAssociado = todasLinhas[linhaHeader].findIndex(h => (h || '').toString().trim().toUpperCase() === 'ASSOCIADO - NOME/RAZÃO SOCIAL');
  const rows = todasLinhas.slice(dataInicio);
  const fmtAdesao = detectarFormatoData(rows.map(r => r[C.adesao]));
  const SITU_VALIDAS = ['Ativo', 'Inadimplente', 'Cancelado', 'Inativo', 'Pendente'];
  const dropConsultores = new Set();

  // "Endosso Ativo" / "Endosso Inadimplente" contam como Ativo/Inadimplente na carteira (sem rótulo separado)
  const NORMALIZA_SITUACAO = { 'Endosso Ativo': 'Ativo', 'Endosso Inadimplente': 'Inadimplente' };

  // A partir de 13/08/2026 a exportação do Siprov passou a vir com "NOME DO CONSULTOR" vazio na maioria
  // das linhas (62%), deixando só a razão social da agência em "REPRESENTANTE" (96% preenchido). Por isso
  // a chave passou a ser consultor || representante, e a unidade dessas PJs é derivada por votação: nas
  // linhas em que a MESMA PJ aparece junto de um consultor que ESTÁ no mapa, herda-se a unidade dele.
  // (Sem isso, 2.5k placas — 65% da carteira — caíam em "(Sem Representante)"/"(Sem Unidade)".)
  const votosUnidadePorRepresentante = {};
  for (const r of rows) {
    const rep = (r[C.representante] || '').toString().trim();
    const uni = MAPA[(r[C.consultor] || '').toString().trim().toUpperCase()];
    if (!rep || !uni) continue;
    const v = votosUnidadePorRepresentante[rep] || (votosUnidadePorRepresentante[rep] = {});
    v[uni] = (v[uni] || 0) + 1;
  }
  function unidadeDerivada(rep) {
    const v = votosUnidadePorRepresentante[rep];
    if (!v) return null;
    return Object.entries(v).sort((a, b) => b[1] - a[1])[0][0];
  }

  // O PPM trunca o nome do representante em 30 caracteres ("Queila de Camargo Reis dos San") e às vezes
  // perde acento ("Mendonca" x "Mendonça"). Sem canonicalizar contra os nomes COMPLETOS da BASE, cada
  // pessoa vira dois representantes na tabela. Só aceita o casamento quando há UM candidato — na dúvida
  // mantém o nome como veio, para nunca fundir duas pessoas diferentes.
  const nrmNome = s => (s || '').toString().toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^A-Z ]/g, ' ').replace(/\s+/g, ' ').trim();
  const canonPorNorm = new Map();
  for (const r of rows) {
    const n = titleCase(r[C.consultor]);
    if (n) canonPorNorm.set(nrmNome(n), n);
  }
  function canonicalizarNome(raw) {
    if (!raw) return '';
    const k = nrmNome(raw);
    if (canonPorNorm.has(k)) return canonPorNorm.get(k);
    const cands = [...canonPorNorm.keys()].filter(c => c !== k && c.length >= 12 && k.length >= 12
      && (c.startsWith(k) || k.startsWith(c)));
    if (cands.length === 1) return canonPorNorm.get(cands[0]);
    // 21/12/2026: PPM/plataforma grava "LEONARDO VIEIRA" e a BASE "Leonardo Vinicius Vieira" — sem isso a placa
    // achada pela cotação abria uma linha duplicada no painel. Casa por 1º + último nome, só se for único.
    const tk = k.split(' ');
    if (tk.length >= 2) {
      const fl = [...canonPorNorm.keys()].filter(c => { const t = c.split(' ');
        return t.length > tk.length && t[0] === tk[0] && t[t.length - 1] === tk[tk.length - 1]; });
      if (fl.length === 1) return canonPorNorm.get(fl[0]);
    }
    return titleCase(raw);
  }

  const regs = [];
  for (const r of rows) {
    let situacao = (r[C.situacao] || '').toString().trim();
    situacao = NORMALIZA_SITUACAO[situacao] || situacao;
    if (!SITU_VALIDAS.includes(situacao)) continue;              // fora Recusado/vazio
    const loja = r[C.loja];
    if (ehTeste(r[C.consultor], loja, r[idxAssociado])) continue; // fora testes
    let consultorRaw = (r[C.consultor] || '').toString().trim();
    consultorRaw = ALIAS_CONSULTOR[consultorRaw.toUpperCase()] || consultorRaw;
    const repRaw = (r[C.representante] || '').toString().trim();
    const placa = normPlaca(r[C.placa]);
    if (!consultorRaw && placa && CONSULTOR_POR_PLACA[placa]) consultorRaw = CONSULTOR_POR_PLACA[placa];
    // Quem vendeu, em camadas: o consultor da BASE manda; sem ele, busca a PESSOA pela placa na Subscrição;
    // só então cai na agência. Sem a camada da placa, 2.2k placas ficavam na PJ (com zero vendas) enquanto
    // as vendas iam para a pessoa — estoque e venda do mesmo negócio em linhas diferentes.
    const quemVendeu = titleCase(consultorRaw)
      || (placa && placa2rep[placa] ? canonicalizarNome(placa2rep[placa]) : '')
      || (placa && placa2repCot[placa] ? canonicalizarNome(placa2repCot[placa]) : '')
      || titleCase(repRaw);
    // unidade em camadas, da mais confiável para a mais ampla; sem nenhuma => "(Sem Unidade)", mas o
    // registro NÃO é descartado (descartar fazia o total da carteira ficar abaixo do real — bug de 10/08).
    const adesao = parseISO(r[C.adesao], fmtAdesao);
    const unidadeRaw = unidadeDoMapa(consultorRaw.toUpperCase(), adesao)                  // 1. consultor no mapa (com vigência)
      || MAPA[repRaw.toUpperCase()]                                                       // 2. agência no mapa
      // 2b. PESSOA achada pela placa (Subscrição/Cotação) que está no mapa — 30/09/2026: placa QWT9B73 sem
      // consultor/agência na BASE ia pra franquia do PPM ("Água Verde") em vez da unidade do Luiz Fernando Orth
      // (Alto Boqueirão), e por ser a 1ª linha dele puxava o representante inteiro pra unidade errada.
      || (quemVendeu && unidadeDoMapa(quemVendeu.toUpperCase(), adesao))
      || (placa && placa2unidade[placa])                                                  // 3. franquia da placa (subscrição)
      || (placa && placa2unidadeCot[placa])                                               // 4. franquia da placa (cotação)
      || (cpfAssoc2unidade && cpfAssoc2unidade[(r[C.cpfAssociado] || '').toString().replace(/\D/g, '')]) // 5. franqueado do associado
      || unidadeDerivada(repRaw);                                                         // 6. voto da agência
    if (!unidadeRaw && quemVendeu) dropConsultores.add(quemVendeu); // loga pra atualizar o mapa depois
    const unidade = unidadeRaw ? canonicalizeUnidade(unidadeRaw) : '(Sem Unidade)';
    regs.push({
      situacao, consultor: quemVendeu || '(Sem Representante)', unidade, placa,
      cpfAssociado: (r[C.cpfAssociado] || '').toString().trim(),
      adesao,
      valor: toNum(r[C.valorAjust]),
      idBeneficio: idxIdBeneficio >= 0 ? (r[idxIdBeneficio] || '').toString().trim() : '',
    });
  }

  // PLACA -> representante já canonicalizado. As vendas (transformador_vendas) usam este mapa para
  // atribuir cada subscrição à MESMA pessoa que detém a placa aqui — sem isso, estoque e venda do mesmo
  // negócio caem em linhas diferentes (e variações de nome tipo "Hugo Sigaki"/"Hugo Eity Felix Sigaki"
  // viram dois representantes distintos).
  const placaParaRepresentante = {};
  regs.forEach(x => { if (x.placa) placaParaRepresentante[x.placa] = x.consultor; });

  // PLACA -> BENEFÍCIO - DATA DE ADESÃO (BASE) — pedido em 17/08: contar "vendas" pela data de adesão
  // oficial do contrato, não pela "Data Transmissão/Cálculo" do Controle de Subscrição (que é quando a
  // proposta foi calculada no PPM, podendo ser antes ou depois da adesão real). Usada em transformador_vendas.js
  // como a data preferencial; cai para a data da Subscrição só quando a placa ainda não está na BASE.
  const placaParaAdesao = {};
  regs.forEach(x => { if (x.placa && x.adesao) placaParaAdesao[x.placa] = x.adesao; });

  // REATIVAÇÃO = VENDA NOVA no mês em que aconteceu (Talita, 15/10/2026). A BASE não tem data de reativação:
  // o benefício reativado volta com a data de adesão ORIGINAL (ex.: Cilene/IQI2B12, adesão 09/03, reativada
  // 08/10). As datas vêm do livro-razão local (atualizar.js compara a situação de cada ID de benefício entre
  // exports: Cancelado/Inativo -> Ativo/Inadimplente). Cada reativação entra como um registro EXTRA de venda
  // (adesao = data da reativação), com situação própria — conta em vendas (cards, consultor, unidade, gráfico
  // diário, conversão), mas NÃO duplica carteira/ativos/inadimplentes. Feito depois dos mapas por placa acima
  // para não sobrescrever a data de adesão real da placa.
  let reativacoesContadas = 0;
  for (const x of regs.slice()) {
    const datas = (x.idBeneficio && reativacoes[x.idBeneficio]) || [];
    for (const d of datas) {
      // adesão e reativação no MESMO mês = uma venda só (já contada pela adesão). 27/10/2026: BVX1C09 aderiu em
      // 26/10, foi cancelada e voltou em 27/10 — contava 2x em outubro.
      if (!d || d === x.adesao || (x.adesao && d.slice(0, 7) === x.adesao.slice(0, 7))) continue;
      // volta até 30 dias depois da adesão = mesma venda, mesmo virando o mês (Talita, 03/11/2026: MMI1F56 aderiu
      // em 30/10, cancelou e voltou em 03/11 — contava em out e em nov). Mesmo prazo da ativação de venda nova.
      if (x.adesao && (new Date(d + 'T12:00:00') - new Date(x.adesao + 'T12:00:00')) / 86400000 <= 30) continue;
      regs.push({ ...x, situacao: 'Reativação', adesao: d, reativacao: true });
      reativacoesContadas++;
    }
  }

  const ate = ateISO || '2026-12-31';
  // meses fechados mostram total do mês inteiro; só o mês atual (o de "ate") é parcial por natureza.
  const mesAtual = ate.slice(0, 7);
  const janela = janelaMeses(ate, 4); // [mais antigo .. mesAtual], sempre 4 meses
  const diaCorte = new Date(ate + 'T12:00:00').getDate();
  const ehAtivo = reg => reg.situacao === 'Ativo' || reg.situacao === 'Inadimplente';
  // VENDA = ADESÃO, qualquer situação (Eduarda, 25/08). A adesão aconteceu no mês; se o contrato depois
  // cancelou, virou inativo ou ainda está pendente, isso é assunto da taxa de perda, não da venda.
  // (Regra anterior, de 20/08, era só Ativo/Inadimplente — subcontava agosto em 8 placas.)
  // "Todas as situações" = as de SITU_VALIDAS; Recusado e situação em branco continuam fora, não são adesão.
  // ehAtivo segue existindo e vale só para o ESTOQUE (carteira) e para a coluna Total do detalhamento.
  const ehVendaMes = (reg, mes) => reg.adesao && reg.adesao.slice(0, 7) === mes && reg.adesao <= ate;

  // ---- KPIs ----
  function vendasMes(mes) {
    const v = regs.filter(x => ehVendaMes(x, mes));
    const valor = v.reduce((s, x) => s + x.valor, 0);
    const comValor = v.filter(x => x.valor > 0).length;
    const clientes = new Set(v.map(x => x.cpfAssociado)).size;
    return { qtde: v.length, qtde_cliente: clientes, valor: +valor.toFixed(2), ticket_medio: v.length ? +(valor / v.length).toFixed(2) : 0,
      cobertura_valor_n: comValor, cobertura_valor_pct: v.length ? +(comValor / v.length).toFixed(3) : 0 };
  }
  // comparação justa: TUDO na mesma data de corte (dia do mês atual) — pedido da Eduarda em 17/08. Sem
  // isso, Maio/Junho/Julho (mês fechado, 30 dias) não são comparáveis com Agosto (parcial, só até o dia
  // do corte). "diasNoMes"/"limiteMes" travam no último dia de meses mais curtos (ex: corte dia 31 em mês
  // de 30 dias).
  function diasNoMes(mesIso) { const [ano, m] = mesIso.split('-').map(Number); return new Date(ano, m, 0).getDate(); }
  function limiteMes(mesIso) { return mesIso + '-' + String(Math.min(diaCorte, diasNoMes(mesIso))).padStart(2, '0'); }
  function qtdeMesAteDia(mes, dia) {
    return regs.filter(x => x.adesao && x.adesao.slice(0, 7) === mes && x.adesao <= mes + '-' + String(dia).padStart(2, '0')).length;
  }
  function variacaoJusta(mesAnterior, qtdeAnteriorCheio, mesAtualCard, qtdeAtualCard) {
    if (mesAtualCard !== mesAtual) return qtdeAnteriorCheio ? +((qtdeAtualCard - qtdeAnteriorCheio) / qtdeAnteriorCheio).toFixed(4) : 0;
    const baseComparavel = qtdeMesAteDia(mesAnterior, diaCorte);
    return baseComparavel ? +((qtdeAtualCard - baseComparavel) / baseComparavel).toFixed(4) : 0;
  }
  // taxa de perda POR MÊS, sempre na mesma data de corte (para os 4 meses, inclusive o atual — no mês
  // atual o "limite" já é a própria data de corte, então dá o mesmo resultado de sempre): das placas
  // vendidas naquele mês até o dia do corte, quantas já viraram Cancelado/Inativo até hoje.
  function perdaAteCorte(mesIso) {
    const limite = limiteMes(mesIso);
    const v = regs.filter(x => x.adesao && x.adesao.slice(0, 7) === mesIso && x.adesao <= limite);
    const perdidos = v.filter(x => x.situacao === 'Cancelado' || x.situacao === 'Inativo').length;
    return { qtde: v.length, perda_qtde: perdidos, perda_pct: v.length ? +(perdidos / v.length).toFixed(4) : 0 };
  }
  // vendasPorMes[0..3] alinhado com janela[0..3] (mais antigo -> mês atual)
  const vendasPorMes = janela.map(m => vendasMes(m));
  const [vm, vj, vjl, vag] = vendasPorMes;
  // "até dia X" de cada mês FECHADO, na mesma data de corte do mês atual — pedido da Eduarda em 17/08:
  // dá pra comparar os meses fechados com o atual na mesma régua (todos "até dia 16"), não só o total cheio.
  const ateCortePorMes = {};
  janela.filter(m => m !== mesAtual).forEach(m => { ateCortePorMes[m] = qtdeMesAteDia(m, diaCorte); });
  const perdaPorMes = {};
  janela.forEach(m => { perdaPorMes[m] = perdaAteCorte(m); });
  const cont = s => regs.filter(x => x.situacao === s);
  const ativos = cont('Ativo'), inad = cont('Inadimplente'), canc = cont('Cancelado'), inat = cont('Inativo'), pend = cont('Pendente');
  const carteira = regs.filter(ehAtivo);
  const somaVal = arr => +arr.reduce((s, x) => s + x.valor, 0).toFixed(2);
  const universo = ativos.length + inad.length + canc.length + inat.length + pend.length;
  // dias úteis do período de julho até "ate" para o ritmo
  // "janela" para o template montar os 4 cards/colunas SEM hardcodar nome de mês — campo é sempre
  // "vendas_<nomedomês>" (ex.: vendas_junho, vendas_setembro), igual já era, só que o NOME muda com o tempo.
  const janelaMeta = janela.map(iso => ({ iso, nome: nomeMes(iso), campo: 'vendas_' + nomeMes(iso) }));
  const variacoes = []; // variacoes[i] = variação do mês janela[i+1] vs janela[i], já pela régua justa
  for (let i = 1; i < janela.length; i++) variacoes.push(variacaoJusta(janela[i - 1], vendasPorMes[i - 1].qtde, janela[i], vendasPorMes[i].qtde));

  const kpis = {
    data_ultima_venda: regs.filter(x => x.adesao && x.adesao <= ate).map(x => x.adesao).sort().pop() || ate,
    data_referencia: ate, mes_atual: mesAtual, dia_corte: diaCorte,
    janela: janelaMeta, // [{iso,nome,campo}] mais antigo -> atual; o template itera isso pros 4 cards/colunas
    variacoes_janela: variacoes, // variacoes[0] = janela[1] vs janela[0], variacoes[1] = janela[2] vs janela[1], etc (3 valores)
    ate_corte_por_mes: ateCortePorMes,
    perda_por_mes: perdaPorMes,
    // variação do MÊS ATUAL = a última da janela — usada pra colorir o card do mês corrente
    // (verde/amarelo/vermelho) sem o template precisar saber qual mês é.
    variacao_mes_atual: variacoes[variacoes.length - 1] ?? null,
    carteira_qtde: carteira.length, carteira_valor: somaVal(carteira),
    carteira_ticket_medio: carteira.length ? +(somaVal(carteira) / carteira.length).toFixed(2) : 0,
    carteira_cobertura_valor_n: carteira.filter(x => x.valor > 0).length,
    carteira_cobertura_valor_pct: carteira.length ? +(carteira.filter(x => x.valor > 0).length / carteira.length).toFixed(3) : 0,
    ativos_qtde: ativos.length, ativos_valor: somaVal(ativos),
    inadimplentes_qtde: inad.length, inadimplentes_valor: somaVal(inad),
    cancelados_qtde: canc.length, inativos_qtde: inat.length, pendentes_qtde: pend.length,
    total_universo_qtde: universo,
    pct_inadimplencia: universo ? +(inad.length / universo).toFixed(4) : 0,
    pct_perda: universo ? +((canc.length + inat.length) / universo).toFixed(4) : 0,
  };
  // campos "vendas_<nomedomês>" continuam existindo (compatibilidade com o resto do código/template),
  // só que agora com o NOME certo pra cada posição da janela — não mais fixos em maio/junho/julho/agosto.
  janelaMeta.forEach((jm, i) => { kpis[jm.campo] = vendasPorMes[i]; });

  // ---- agregação por unidade / representante ----
  function agrupar(keyFn, extraUnidade) {
    const o = {};
    for (const x of regs) {
      const k = keyFn(x);
      if (!o[k]) {
        const g = { nome: k, ativos: 0, valor_ativos: 0, inadimplentes: 0, valor_inadimplentes: 0,
          cancelados: 0, inativos: 0, pendentes: 0, total: 0, valor_total: 0, _unidade: x.unidade, _cli: {} };
        janelaMeta.forEach(jm => { g[jm.campo] = 0; g._cli[jm.campo] = new Set(); });
        o[k] = g;
      }
      const g = o[k];
      janelaMeta.forEach(jm => { if (ehVendaMes(x, jm.iso)) { g[jm.campo]++; g._cli[jm.campo].add(x.cpfAssociado); } });
      if (x.situacao === 'Ativo') { g.ativos++; g.valor_ativos += x.valor; }
      if (x.situacao === 'Inadimplente') { g.inadimplentes++; g.valor_inadimplentes += x.valor; }
      if (x.situacao === 'Cancelado') g.cancelados++;
      if (x.situacao === 'Inativo') g.inativos++;
      if (x.situacao === 'Pendente') g.pendentes++;
    }
    return Object.values(o).map(g => {
      janelaMeta.forEach(jm => { g[jm.campo + '_cliente'] = g._cli[jm.campo].size; });
      delete g._cli;
      g.total = g.ativos + g.inadimplentes;
      g.valor_total = +(g.valor_ativos + g.valor_inadimplentes).toFixed(2);
      g.valor_ativos = +g.valor_ativos.toFixed(2);
      g.valor_inadimplentes = +g.valor_inadimplentes.toFixed(2);
      const uni = g.total + g.cancelados + g.inativos + g.pendentes;
      g.pct_inadimplencia = uni ? +(g.inadimplentes / uni).toFixed(4) : 0;
      g.pct_perda = uni ? +((g.cancelados + g.inativos) / uni).toFixed(4) : 0;
      if (extraUnidade) {
        const vig = unidadeVigente(g.nome.toUpperCase());
        g.unidade = vig ? canonicalizeUnidade(vig) : g._unidade;
      }
      delete g._unidade;
      return g;
    });
  }
  const unidade = agrupar(x => x.unidade, false).sort((a, b) => b.ativos - a.ativos);
  const representante = agrupar(x => x.consultor, true).sort((a, b) => b.ativos - a.ativos);

  // ---- série diária + médias móveis (dias úteis) ----
  const vendasPeriodo = regs.filter(x => x.adesao && x.adesao >= '2026-02-01' && x.adesao <= ate);
  const porDia = {};
  vendasPeriodo.forEach(x => { porDia[x.adesao] = (porDia[x.adesao] || 0) + 1; });
  const dmin = vendasPeriodo.map(x => x.adesao).sort()[0] || '2026-02-13';
  const dates = [], qtde = [], is_weekday = [];
  let d = new Date(dmin + 'T12:00:00'); const end = new Date(ate + 'T12:00:00');
  while (d <= end) {
    const iso = d.toISOString().slice(0, 10);
    dates.push(iso); qtde.push(porDia[iso] || 0);
    const dow = d.getUTCDay(); is_weekday.push(dow !== 0 && dow !== 6);
    d.setUTCDate(d.getUTCDate() + 1);
  }
  const daily = { dates, qtde, is_weekday };

  return {
    data: { kpis, unidade, representante, daily, meta: { gerado_em: '__HOJE__',
      periodo: titleCase(janelaMeta[0].nome) + ' a ' + titleCase(janelaMeta[janelaMeta.length - 1].nome)
        + ' de ' + janelaMeta[janelaMeta.length - 1].iso.slice(0, 4) + ' (até ' + ate.split('-').reverse().join('/') + ')' } },
    placaParaRepresentante,
    placaParaAdesao,
    diagnostico: { registros: regs.length, consultoresSemUnidade: [...dropConsultores], reativacoesContadas }
  };
};

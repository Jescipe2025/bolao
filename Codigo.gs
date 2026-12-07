/**
 * Bolão — backend (Google Apps Script ligado à planilha)
 *
 * Fluxo: o participante abre o link, digita o VALOR e a SENHA (o próprio celular, sem DDD) e envia.
 * O envio cai na aba "Lançamentos" como Pendente. O admin troca o status para
 * "Validado" na planilha e o valor é copiado para a coluna APOSTA da aba do bolão.
 *
 * Instalação: veja o README.md.
 */

const CONFIG = {
  // Textos da tela (troque a cada rodada e publique uma nova versão)
  BOLAO: 'Bolão O Mundo É Uma Bola',
  JOGO: 'Mega-Sena da Virada',
  ENCERRAMENTO: '30/12/2026 18:00',   // até quando aceita apostas (horário de Fortaleza)
  SORTEIO: '31/12/2026 20:00',        // data do sorteio
  PREMIO: 'R$ 1 bilhão',    // texto do topo (vazio = não mostra)
  PREMIO_VALOR: 1000000000,     // prêmio em número, para calcular a partilha (0 = não mostra o box)
  PIX_CHAVE: 'josue.izidio@gmail.com',
  PIX_BANCO: 'Banco Inter',

  // Botão "Ver a planilha": link de Arquivo > Compartilhar > Publicar na Web (só a aba do bolão)
  LINK_PLANILHA: 'https://docs.google.com/spreadsheets/d/e/2PACX-1vTl64LnLAJ1YwPGSQSLMTEZr81vVLmOfn6nVr52oe0xyVKny7h6AlhuZRp57isIV7IO5uQBHx3jLUJO/pubhtml?gid=1747498952&single=true',

  // Cores na aba do bolão
  COR_PENDENTE: '#fff200',     // amarelo: chegou valor, aguardando aprovação
  COLUNA_AGUARDANDO: 'AGUARDANDO APROVAÇÃO',

  // Números que NÃO podem enviar (celular sem DDD) e a mensagem que aparece para cada um
  BLOQUEADOS: {
    '994122497': 'Mas é teimosa, vai morrer tentando enviar - Eu já disse para não enviar. Runnnn',  // TESTE: troque por 988674550
  },

  VALOR_COTA: 6,
  MAX_VALOR: 600,

  // Aviso por e-mail a cada envio novo (vazio = e-mail do dono do script)
  AVISO_EMAIL: true,
  EMAIL: '',

  // Aba preferida do bolão (se não existir, o script procura a aba com o cabeçalho APOSTA)
  ABA_BOLAO: 'Mega-Sena',

  ABA_PARTICIPANTES: 'Participantes',  // oculta: nome e celular (o celular é a senha)
  ABA_LANCAMENTOS: 'Lançamentos',
};

const NOMES_INICIAIS = [
  'Alex Costa', 'Alexandre Quaresma (Tacaimbó City)', 'Anderson (Totvs)',
  'Arthur Santos (Pamesa)', 'Arthur Steiner (Faculdade)', 'Auri (Totvs)',
  'Bill (Faculdade)', 'Crisitiano (Marinha)', 'Dante (Totvs)', 'Débora (Prima)',
  'Diogenes Marinho (Totvs)', 'Edson Barroso (Totvs)', 'Eduardo Bezerra (Totvs)',
  'Fabiane (Lafepe)', 'Fabio França (Totvs)', 'Felipe (Colégio Cristão)',
  'Fontenele (Marinha)', 'Freitas (Pamesa)', 'Gabriel (Pamesa)', 'Guarantã (Totvs)',
  'Hugo Marinho (Totvs)', 'Ingrid Santos (Padrão)', 'Euzébio (Preserver)',
  'Josué (Administrador do Grupo)', 'Ju (Litoraneus)', 'Kleber (Totvs)',
  'Letycia Thaisa (Lafepe)', 'Lindaci (Litoraneus)', 'Luiz (Tecop)',
  'Genilson (Preserver)', 'Rodrigo Lopes (Preserver)', 'Odalio (Marinha)',
  'Oscar (Totvs)', 'Paulo Henrique (Pamesa)', 'Pedro Querioz (Fricon)',
  'Ricardo (TM)', 'Rico (Primo)', 'Salvador (Totvs)', 'Sandro (Pamesa)',
  'Simonsen (Totvs)', 'Teilson (TM)', 'Wallace (Veneza)', 'Washington (Totvs)',
];

const STATUS = ['Pendente', 'Validado', 'Recusado'];

/* ------------------------------------------------------------------ */
/* Administração (rode pelo editor do Apps Script)                     */
/* ------------------------------------------------------------------ */

/** Rode uma vez: cria as abas. Depois preencha os celulares na aba Participantes. */
function configurar() {
  const ss = SpreadsheetApp.getActive();

  let p = ss.getSheetByName(CONFIG.ABA_PARTICIPANTES);
  if (!p) {
    p = ss.insertSheet(CONFIG.ABA_PARTICIPANTES);
    p.appendRow(['Nome', 'Celular (é a senha; pode ter DDD ou não)']);
    NOMES_INICIAIS.forEach(n => p.appendRow([n]));
    p.setFrozenRows(1);
    p.getRange('1:1').setFontWeight('bold');
    p.getRange('B:B').setNumberFormat('@');
  }

  let l = ss.getSheetByName(CONFIG.ABA_LANCAMENTOS);
  if (!l) {
    l = ss.insertSheet(CONFIG.ABA_LANCAMENTOS);
    l.appendRow(['Data do envio', 'Nome', 'Celular', 'Valor (R$)', 'Cotas', 'Status']);
    l.setFrozenRows(1);
    l.getRange('1:1').setFontWeight('bold');
    l.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm');
    l.getRange('D:D').setNumberFormat('"R$" #,##0.00');
  }
  l.getRange('F2:F').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).build());

  p.hideSheet();
}

/** Rodada nova: zera a coluna APOSTA e recomeça o total mostrado na tela. */
function zerarApostas() {
  PropertiesService.getScriptProperties().setProperty('INICIO_RODADA', String(Date.now()));
  const p = SpreadsheetApp.getActive().getSheetByName(CONFIG.ABA_PARTICIPANTES);
  p.getDataRange().getValues().slice(1).forEach(r => {
    const l = r[0] && localiza_(r[0], false);
    if (!l) return;
    l.aba.getRange(l.linha, l.colAposta).setValue(0);
    if (l.colAguardando) l.aba.getRange(l.linha, l.colAguardando).clearContent();
    l.faixa().setBackground(null);
  });
}

/** Rode uma vez para criar a coluna AGUARDANDO APROVAÇÃO ao lado da APOSTA (opcional: ela também é criada no 1º envio). */
function criarColunaAguardando() {
  const p = SpreadsheetApp.getActive().getSheetByName(CONFIG.ABA_PARTICIPANTES);
  const nome = p.getDataRange().getValues().slice(1).map(r => r[0]).find(Boolean);
  const l = localiza_(nome, true);
  Logger.log(l ? `Coluna pronta na aba "${l.aba.getName()}", coluna ${l.colAguardando}.` : 'Não achei a aba com o cabeçalho APOSTA.');
}

/** Gatilho simples: ao marcar "Validado", copia o valor para a coluna APOSTA. */
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== CONFIG.ABA_LANCAMENTOS || e.range.getColumn() !== 6 || e.range.getRow() < 2) return;
  const status = String(e.value);
  if (status !== 'Validado' && status !== 'Recusado') return;
  const [, nome, , valor] = sh.getRange(e.range.getRow(), 1, 1, 4).getValues()[0];
  const l = localiza_(nome, false);
  if (!l) {
    e.range.setNote(`Não achei "${nome}" em nenhuma aba com o cabeçalho APOSTA. Rode a função "diagnostico" no Apps Script.`);
    return;
  }
  const quando = Utilities.formatDate(new Date(), 'America/Recife', 'dd/MM HH:mm');
  if (l.colAguardando) l.aba.getRange(l.linha, l.colAguardando).clearContent();
  if (status === 'Validado') {
    l.aba.getRange(l.linha, l.colAposta).setValue(Number(valor) || 0);
    e.range.setNote(`Gravado R$ ${valor} na aba "${l.aba.getName()}" em ${quando}.`);
  } else {
    // Recusado: tira o amarelo se a pessoa não tem aposta valendo
    if (!(Number(l.aba.getRange(l.linha, l.colAposta).getValue()) > 0)) l.faixa().setBackground(null);
    e.range.setNote(`Recusado em ${quando}.`);
  }
}

/* ------------------------------------------------------------------ */
/* API                                                                  */
/* ------------------------------------------------------------------ */

function doGet() {
  return json_({
    ok: true, bolao: CONFIG.BOLAO, jogo: CONFIG.JOGO, sorteio: CONFIG.SORTEIO, premio: CONFIG.PREMIO,
    encerramento: CONFIG.ENCERRAMENTO, encerramentoMs: encerramentoMs_(), agoraMs: Date.now(),
    pixChave: CONFIG.PIX_CHAVE, pixBanco: CONFIG.PIX_BANCO, valorCota: CONFIG.VALOR_COTA,
    premioValor: CONFIG.PREMIO_VALOR, linkPlanilha: CONFIG.LINK_PLANILHA,
    totais: totais_(),
  });
}

/** Total validado na rodada: vale o último envio validado de cada pessoa. */
function totais_() {
  const inicio = Number(PropertiesService.getScriptProperties().getProperty('INICIO_RODADA') || 0);
  const dados = SpreadsheetApp.getActive().getSheetByName(CONFIG.ABA_LANCAMENTOS).getDataRange().getValues().slice(1);
  const porNome = {};
  let pendentes = 0;
  dados.forEach(r => {
    const quando = r[0] instanceof Date ? r[0].getTime() : 0;
    if (!r[1] || quando < inicio) return;
    if (r[5] === 'Validado') porNome[r[1]] = Number(r[3]) || 0;
    else if (r[5] === 'Pendente' || !r[5]) pendentes++;
  });
  const valores = Object.values(porNome).filter(v => v > 0);
  const valor = valores.reduce((a, b) => a + b, 0);
  return { valor, cotas: Math.round(valor / CONFIG.VALOR_COTA), apostadores: valores.length, pendentes };
}

function aviso_(nome, valor, cotas) {
  if (!CONFIG.AVISO_EMAIL) return;
  try {
    const para = CONFIG.EMAIL || Session.getEffectiveUser().getEmail();
    const ss = SpreadsheetApp.getActive();
    const aba = ss.getSheetByName(CONFIG.ABA_LANCAMENTOS);
    const link = ss.getUrl() + '#gid=' + aba.getSheetId();
    const brl = 'R$ ' + valor.toFixed(2).replace('.', ',');
    MailApp.sendEmail({
      to: para,
      subject: `Bolão: ${nome.split(' (')[0]} enviou ${brl}`,
      htmlBody: `<p><b>${nome}</b> registrou <b>${brl}</b> (${cotas} ${cotas === 1 ? 'cota' : 'cotas'}).</p>` +
                `<p>Confira o PIX e valide na aba Lançamentos:<br><a href="${link}">${link}</a></p>`,
    });
  } catch (err) {
    console.error('Falha no aviso por e-mail: ' + err);
  }
}

/** Rode uma vez pelo editor para autorizar o envio de e-mail e receber um teste. */
function testarAviso() {
  ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Bolão: teste de aviso', 'Se chegou, o aviso por e-mail está funcionando.');
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    const bloqueio = bloqueado_(req.senha);
    if (bloqueio) return json_({ ok: false, bloqueado: true, erro: bloqueio });
    const achado = autentica_(req.senha);
    if (!achado) {
      Utilities.sleep(800);
      return json_({ ok: false, erro: 'Senha não encontrada. Digite seu celular sem DDD, só números.' });
    }
    const { nome, tel } = achado;

    const fim = encerramentoMs_();
    if (fim && Date.now() > fim) {
      return json_({ ok: false, encerrado: true, erro: `As apostas foram encerradas em ${CONFIG.ENCERRAMENTO}.` });
    }

    const valor = Math.round(Number(req.valor) * 100) / 100;
    const cotas = valor / CONFIG.VALOR_COTA;
    if (!Number.isInteger(cotas) || cotas < 1) {
      return json_({ ok: false, erro: `O valor precisa ser múltiplo de R$ ${CONFIG.VALOR_COTA},00.` });
    }
    if (valor > CONFIG.MAX_VALOR) return json_({ ok: false, erro: `Valor máximo: R$ ${CONFIG.MAX_VALOR},00.` });

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      SpreadsheetApp.getActive().getSheetByName(CONFIG.ABA_LANCAMENTOS)
        .appendRow([new Date(), nome, tel, valor, cotas, 'Pendente']);
    } finally {
      lock.releaseLock();
    }
    try { marcaPendente_(nome, valor); } catch (err) { console.error('Falha ao marcar pendente: ' + err); }
    aviso_(nome, valor, cotas);
    return json_({ ok: true, nome, valor, cotas });
  } catch (err) {
    return json_({ ok: false, erro: String(err.message || err) });
  }
}

/** Devolve a mensagem se o número estiver em CONFIG.BLOQUEADOS (compara os 8 últimos dígitos). */
function bloqueado_(senha) {
  const d = String(senha || '').replace(/\D/g, '').slice(-8);
  if (d.length < 8) return null;
  for (const [num, msg] of Object.entries(CONFIG.BLOQUEADOS || {})) {
    if (String(num).replace(/\D/g, '').slice(-8) === d) return msg;
  }
  return null;
}

/** A senha é o celular sem DDD. Compara os 8 últimos dígitos (funciona com ou sem o 9 na frente). */
function autentica_(senha) {
  const d = String(senha || '').replace(/\D/g, '');
  if (d.length < 8 || d.length > 11) return null;
  const alvo = d.slice(-8);
  const dados = SpreadsheetApp.getActive().getSheetByName(CONFIG.ABA_PARTICIPANTES).getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    const tel = String(dados[i][1] || '').replace(/\D/g, '');
    if (dados[i][0] && tel.length >= 8 && tel.slice(-8) === alvo) {
      return { nome: String(dados[i][0]).trim(), tel };
    }
  }
  return null;
}

/**
 * Acha a linha da pessoa na aba do bolão: a aba que tem um cabeçalho "APOSTA" e uma linha com o nome.
 * Prefere CONFIG.ABA_BOLAO e abas com "mega" no nome. Com criar=true, cria a coluna AGUARDANDO se faltar.
 * Retorna { aba, linha, colAposta, colAguardando, faixa() } (números de coluna começando em 1) ou null.
 */
function localiza_(nome, criar) {
  const alvo = normNome_(nome);
  if (!alvo) return null;
  const ignorar = [CONFIG.ABA_PARTICIPANTES, CONFIG.ABA_LANCAMENTOS];
  const abas = SpreadsheetApp.getActive().getSheets()
    .filter(s => !ignorar.includes(s.getName()))
    .sort((a, b) => peso_(b) - peso_(a));

  for (const aba of abas) {
    let v = aba.getDataRange().getValues();
    let colAposta = -1, linhaCab = -1;
    for (let r = 0; r < v.length && colAposta < 0; r++) {
      const c = v[r].findIndex(x => normNome_(x) === 'aposta');
      if (c >= 0) { colAposta = c; linhaCab = r; }
    }
    if (colAposta < 0) continue;
    let linha = -1, colNome = -1;
    for (let r = linhaCab + 1; r < v.length && linha < 0; r++) {
      const c = v[r].findIndex(x => typeof x === 'string' && normNome_(x) === alvo);
      if (c >= 0) { linha = r; colNome = c; }
    }
    if (linha < 0) continue;

    const cab = v[linhaCab];
    let colAguardando = cab.findIndex(x => normNome_(x).startsWith('aguardando'));
    if (colAguardando < 0 && criar) {
      aba.insertColumnAfter(colAposta + 1);
      colAguardando = colAposta + 1;
      const c = aba.getRange(linhaCab + 1, colAguardando + 1);
      aba.getRange(linhaCab + 1, colAposta + 1).copyTo(c);              // mesmo estilo do cabeçalho APOSTA
      c.setValue(CONFIG.COLUNA_AGUARDANDO).setWrap(true);
      aba.getRange(linhaCab + 2, colAguardando + 1, Math.max(1, aba.getMaxRows() - linhaCab - 1), 1)
        .setNumberFormat('"R$" #,##0.00').setFontWeight('bold').setFontColor('#b45309');
      aba.setColumnWidth(colAguardando + 1, 120);
      v = aba.getDataRange().getValues();
    }

    // Faixa a pintar: da coluna do nome até o cabeçalho "Valor Troco" (ou última coluna do cabeçalho em sequência)
    const cab2 = v[linhaCab];
    let colFim = cab2.findIndex(x => normNome_(x).includes('troco'));
    if (colFim < 0) { colFim = colAposta; while (colFim + 1 < cab2.length && cab2[colFim + 1] !== '') colFim++; }
    const ini = Math.min(colNome, colAposta), larg = colFim - ini + 1;
    const linhaPlan = linha + 1;

    return {
      aba, linha: linhaPlan, colAposta: colAposta + 1,
      colAguardando: colAguardando >= 0 ? colAguardando + 1 : 0,
      faixa: () => aba.getRange(linhaPlan, ini + 1, 1, larg),
      linhaCab: linhaCab + 1, ini: ini + 1, fim: colFim + 1, colNome: colNome + 1,
    };
  }
  return null;
}

/** Chegou valor pelo painel: preenche AGUARDANDO APROVAÇÃO e pinta a linha de amarelo. */
function marcaPendente_(nome, valor) {
  const l = localiza_(nome, true);
  if (!l) return;
  if (l.colAguardando) l.aba.getRange(l.linha, l.colAguardando).setValue(valor);
  l.faixa().setBackground(CONFIG.COR_PENDENTE);
}

function peso_(aba) {
  const n = normNome_(aba.getName());
  if (n === normNome_(CONFIG.ABA_BOLAO)) return 3;
  if (n.includes('mega')) return 2;
  return 1;
}

/** Rode pelo editor se algo não for encontrado: lista as abas e onde está o cabeçalho APOSTA. */
function diagnostico() {
  SpreadsheetApp.getActive().getSheets().forEach(s => {
    const v = s.getDataRange().getValues();
    let onde = 'sem APOSTA';
    v.some((row, r) => row.some((x, c) => {
      if (normNome_(x) === 'aposta') { onde = 'APOSTA em ' + s.getRange(r + 1, c + 1).getA1Notation(); return true; }
      return false;
    }));
    Logger.log(`"${s.getName()}": ${onde}`);
  });
}

/* ------------------------------------------------------------------ */
/* Utilitários                                                         */
/* ------------------------------------------------------------------ */

/** Só dígitos, sem 55 e sem zero inicial: "(81) 99999-1234" -> "81999991234". */
function celular_(v) {
  let d = String(v || '').replace(/\D/g, '');
  if (d.length > 11 && d.startsWith('55')) d = d.slice(2);
  if (d.startsWith('0')) d = d.slice(1);
  return d.length >= 10 && d.length <= 11 ? d : '';
}

/** "30/12/2026 18:00" (horário de Brasília/Recife, UTC-3) -> milissegundos. Vazio ou inválido -> 0. */
function encerramentoMs_() {
  const m = String(CONFIG.ENCERRAMENTO || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\D+(\d{1,2}):(\d{2}))?/);
  if (!m) return 0;
  const [, d, mes, a, h = '23', min = '59'] = m;
  return Date.UTC(+a, +mes - 1, +d, +h + 3, +min);
}

/** Compara nomes ignorando acentos, maiúsculas e espaços: "Dante(Totvs)" = "Dante (Totvs)". */
function normNome_(v) {
  return String(v || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

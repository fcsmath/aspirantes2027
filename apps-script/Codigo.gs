/**
 * ════════════════════════════════════════════════════════════════
 *  PORTAL ASPIRANTES 2027 — API (Google Apps Script)  ·  v1.0
 * ════════════════════════════════════════════════════════════════
 *  O MESMO arquivo serve para a planilha de dev e a de produção:
 *  o script descobre sozinho em qual planilha está rodando.
 *
 *  O que ele faz:
 *   • Lê as pastas de disciplinas no Drive → cada subpasta vira uma aba
 *     (subpastas dentro de uma disciplina viram subgrupos)
 *   • Deixa cada arquivo novo como "qualquer pessoa com o link"
 *   • Pasta "quadro" → mostra a imagem mais recente como Quadro de Trabalho
 *   • Avisos: publicados pelo próprio site, expiram sozinhos
 *   • Aniversariantes: lidos da aba "aniversariantes"
 *   • Materiais antigos da aba "materiais" continuam aparecendo
 *     (menos os marcados com ativo = nao)
 *   • A senha da turma é conferida aqui no servidor
 *
 *  Para esconder um arquivo do site: apague-o ou mova para uma pasta
 *  cujo nome começa com "_" (ex.: "_arquivados").
 * ════════════════════════════════════════════════════════════════
 */

// ── AMBIENTES (identificados pelo ID da planilha) ───────────────
const AMBIENTES = {
  // DEV
  '1HevQE_BQXM6jUFXMlJcdu73LK8sDQ8VCD7aOCS9Gkr8': {
    nome: 'dev',
    pasta: '1wG9uDFFROa2ziGjiU3ZEyFmNH9NV8YN_',
    senhaTurma: 'dev',
    senhaAviso: 'novidadenova',
  },
  // PRODUÇÃO
  '1C4BekWGg4Gd01eAIIUexQ2QUxJRMIRtpYYJXcfADH_4': {
    nome: 'prod',
    pasta: '1aXj39m_1eyd3kmlQTYdfSUPXZx2gZt2E',
    senhaTurma: 'fenamissao',
    senhaAviso: 'novidadenova',
  },
};

// Nome bonito das abas (pastas que não estão aqui usam o próprio nome)
const NOMES_DISCIPLINAS = {
  fluidos:     'Mecânica dos Fluidos',
  direito:     'Direito Penal Militar',
  estatistica: 'Estatística',
  fisica:      'Física 3',
  ensino:      'Téc. Prática de Ensino',
  estruturais: 'Sistemas Estruturais',
  incendio2:   'Incêndio II',
  comunicacao: 'Comunicação e Oratória',
};

const PASTA_QUADRO     = 'quadro';   // nome da pasta do Quadro de Trabalho
const DIAS_AVISO       = 7;          // validade padrão de um aviso
const CACHE_SEGUNDOS   = 300;        // 5 minutos
const FUSO             = 'America/Recife';
const HORA_LEMBRETE    = 19;         // lembrete diário das provas de amanhã
const SITE_URL         = { dev: 'https://fcsmath.github.io/aspirantes2027-dev/', prod: 'https://fcsmath.github.io/aspirantes2027/' };
const TIPOS_EVENTO     = ['prova', 'entrega', 'evento', 'servico'];


// ════════════════════════════════════════════════════════════════
//  ENTRADAS DO WEB APP
// ════════════════════════════════════════════════════════════════

function doGet(e) {
  const p   = (e && e.parameter) || {};
  const amb = ambiente_();
  if (!amb) return json_({ ok: false, erro: 'ambiente' });
  if (p.senha !== amb.senhaTurma) return json_({ ok: false, erro: 'senha' });

  // usado pelo service worker quando chega uma notificação
  if (p.notificacoes) return json_({ ok: true, notificacoes: lerNotificacoes_() });

  const cache = CacheService.getScriptCache();
  const chave = 'dados_' + amb.nome;
  if (!p.fresco) {
    const salvo = cache.get(chave);
    if (salvo) return ContentService.createTextOutput(salvo).setMimeType(ContentService.MimeType.JSON);
  }

  const dados = montarDados_(amb);
  const texto = JSON.stringify(dados);
  try { cache.put(chave, texto, CACHE_SEGUNDOS); } catch (err) { /* grande demais p/ cache */ }
  return ContentService.createTextOutput(texto).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const amb = ambiente_();
  let corpo = {};
  try { corpo = JSON.parse(e.postData.contents); } catch (err) {}
  if (!amb) return json_({ ok: false, erro: 'ambiente' });

  // inscrição de notificações: basta a senha da turma
  if (corpo.acao === 'inscrever' || corpo.acao === 'desinscrever') {
    if (corpo.senha !== amb.senhaTurma) return json_({ ok: false, erro: 'senha' });
    const lockI = LockService.getScriptLock();
    lockI.waitLock(10000);
    try { return json_(corpo.acao === 'inscrever' ? inscrever_(corpo) : desinscrever_(corpo)); }
    finally { lockI.releaseLock(); }
  }

  if (corpo.senha !== amb.senhaAviso) return json_({ ok: false, erro: 'senha' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (corpo.acao === 'verificar') return json_({ ok: true });
    if (corpo.acao === 'novoAviso')   return json_(novoAviso_(corpo, amb));
    if (corpo.acao === 'removerAviso') return json_(removerAviso_(corpo));
    if (corpo.acao === 'novoEvento')   return json_(novoEvento_(corpo, amb));
    if (corpo.acao === 'removerEvento') return json_(removerEvento_(corpo));
    if (corpo.acao === 'instalar')     return json_(instalar_(amb));
    if (corpo.acao === 'testarPush')   return json_(enviarPush_(amb, {
      titulo: 'Notificações ativas', corpo: 'Teste do Portal Aspirantes 2027. Está funcionando!',
    }));
    return json_({ ok: false, erro: 'acao' });
  } finally {
    lock.releaseLock();
    CacheService.getScriptCache().remove('dados_' + amb.nome);
  }
}


// ════════════════════════════════════════════════════════════════
//  MONTAGEM DOS DADOS
// ════════════════════════════════════════════════════════════════

function montarDados_(amb) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const resultado = {
    ok: true,
    ambiente: amb.nome,
    geradoEm: Date.now(),
    disciplinas: [],
    quadro: null,
    avisos: [],
    aniversariantes: [],
    agenda: [],
    pushKey: '',
  };
  try { resultado.pushKey = chavesPush_().publica; } catch (err) { resultado.avisoPush = String(err); }
  resultado.agenda = lerAgenda_(ss);

  // ── Drive ────────────────────────────────────────────────────
  const porDisciplina = {};
  const idsVistos = {};
  // Arquivo marcado "não" na aba materiais fica escondido, mesmo estando no Drive
  const linhasMateriais = linhas_(ss, 'materiais');
  linhasMateriais.forEach(function (r) {
    if (r.id && /^n[aã]o$/i.test(r.ativo || '')) idsVistos[r.id.trim()] = true;
  });
  try {
    const raiz = DriveApp.getFolderById(amb.pasta);
    const pastas = raiz.getFolders();
    while (pastas.hasNext()) {
      const pasta = pastas.next();
      const nome  = pasta.getName().trim();
      if (ignorar_(nome)) continue;

      if (slug_(nome) === PASTA_QUADRO) {
        resultado.quadro = quadroDaPasta_(pasta);
        continue;
      }

      const id = slug_(nome);
      const disc = porDisciplina[id] || (porDisciplina[id] = {
        id: id,
        nome: NOMES_DISCIPLINAS[id] || nome,
        itens: [],
      });
      lerArquivos_(pasta, '', disc.itens, idsVistos);

      // subpastas viram subgrupos
      const subs = pasta.getFolders();
      while (subs.hasNext()) {
        const sub = subs.next();
        if (ignorar_(sub.getName())) continue;
        lerArquivos_(sub, sub.getName().trim(), disc.itens, idsVistos);
      }
    }
  } catch (err) {
    resultado.avisoDrive = String(err);
  }

  // ── Materiais antigos da planilha ────────────────────────────
  linhasMateriais.forEach(function (r) {
    if (!r.materia || !r.nome || !r.id) return;
    if ((r.ativo || '').toLowerCase() === 'nao' || (r.ativo || '').toLowerCase() === 'não') return;
    const id = slug_(r.materia);
    const disc = porDisciplina[id] || (porDisciplina[id] = {
      id: id, nome: NOMES_DISCIPLINAS[id] || r.materia, itens: [],
    });
    const ehLink = /^https?:\/\//.test(r.id);
    const arquivoId = ehLink ? r.id : r.id.trim();
    if (idsVistos[arquivoId]) return;
    idsVistos[arquivoId] = true;
    disc.itens.push({
      nome: r.nome,
      tipo: r.tipo || 'Arquivo',
      grupo: '',
      ver: ehLink ? r.id : 'https://drive.google.com/file/d/' + arquivoId + '/view',
      baixar: ehLink ? '' : 'https://drive.google.com/uc?export=download&id=' + arquivoId,
      data: dataDe_(r.data),
    });
  });

  // ordem: disciplinas conhecidas primeiro (na ordem do mapa), depois as novas
  const ordem = Object.keys(NOMES_DISCIPLINAS);
  resultado.disciplinas = Object.keys(porDisciplina)
    .map(function (k) { return porDisciplina[k]; })
    .sort(function (a, b) {
      const ia = ordem.indexOf(a.id), ib = ordem.indexOf(b.id);
      if (ia !== -1 || ib !== -1) return (ia === -1 ? 999 : ia) - (ib === -1 ? 999 : ib);
      return a.nome.localeCompare(b.nome, 'pt-BR');
    });
  resultado.disciplinas.forEach(function (d) {
    d.itens.sort(function (a, b) { return (b.data || 0) - (a.data || 0); });
  });

  // ── Quadro antigo (planilha) se não houver pasta "quadro" ────
  if (!resultado.quadro) {
    const q = linhas_(ss, 'quadro').filter(function (r) { return r.nome && r.link; });
    if (q.length) {
      const u = q[q.length - 1];
      const m = u.link.match(/\/d\/([\w-]+)/);
      resultado.quadro = {
        nome: u.nome,
        imagem: m ? 'https://drive.google.com/thumbnail?id=' + m[1] + '&sz=w2400' : '',
        ver: u.link.replace('/preview', '/view'),
        data: null,
      };
    }
  }

  // ── Avisos ───────────────────────────────────────────────────
  const agora = Date.now();
  resultado.avisos = linhas_(ss, 'avisos')
    .filter(function (r) { return r.aviso && (r.ativo || '').toLowerCase() === 'sim'; })
    .map(function (r) {
      const data = dataDe_(r.data);
      let expira = dataDe_(r.expira);
      if (!expira && data) expira = data + DIAS_AVISO * 86400000;
      return { linha: r._linha, texto: r.aviso, data: data, expira: expira };
    })
    .filter(function (a) { return !a.expira || a.expira > agora; })
    .sort(function (a, b) { return (b.data || 0) - (a.data || 0); });

  // ── Aniversariantes ──────────────────────────────────────────
  resultado.aniversariantes = linhas_(ss, 'aniversariantes')
    .filter(function (r) { return r.nome && r.data; })
    .map(function (r) {
      const p = String(r.data).split(/[\/\-.]/);
      return { nome: r.nome, dia: parseInt(p[0], 10), mes: parseInt(p[1], 10) };
    })
    .filter(function (a) { return a.dia && a.mes; });

  return resultado;
}

function lerArquivos_(pasta, grupo, destino, idsVistos) {
  const arquivos = pasta.getFiles();
  while (arquivos.hasNext()) {
    const f = arquivos.next();
    if (ignorar_(f.getName())) continue;
    const id = f.getId();
    if (idsVistos[id]) continue;
    idsVistos[id] = true;
    garantirPublico_(f);
    const info = tipo_(f);
    destino.push({
      nome: f.getName().replace(/\.[^/.]+$/, ''),
      tipo: info.tipo,
      grupo: grupo,
      ver: info.nativo ? f.getUrl() : 'https://drive.google.com/file/d/' + id + '/view',
      baixar: info.nativo ? '' : 'https://drive.google.com/uc?export=download&id=' + id,
      data: f.getDateCreated().getTime(),
    });
  }
}

function quadroDaPasta_(pasta) {
  let melhor = null;
  const arquivos = pasta.getFiles();
  while (arquivos.hasNext()) {
    const f = arquivos.next();
    if (ignorar_(f.getName())) continue;
    const mime = f.getMimeType();
    if (mime.indexOf('image/') !== 0 && mime !== MimeType.PDF) continue;
    if (!melhor || f.getDateCreated() > melhor.getDateCreated()) melhor = f;
  }
  if (!melhor) return null;
  garantirPublico_(melhor);
  const id = melhor.getId();
  return {
    nome: melhor.getName().replace(/\.[^/.]+$/, ''),
    imagem: 'https://drive.google.com/thumbnail?id=' + id + '&sz=w2400',
    ver: 'https://drive.google.com/file/d/' + id + '/view',
    data: melhor.getDateCreated().getTime(),
  };
}


// ════════════════════════════════════════════════════════════════
//  AVISOS (escrita)
// ════════════════════════════════════════════════════════════════

function novoAviso_(corpo, amb) {
  const texto = String(corpo.texto || '').trim();
  if (!texto) return { ok: false, erro: 'vazio' };
  if (texto.length > 1000) return { ok: false, erro: 'longo' };

  const aba = abaAvisos_();
  const cab = cabecalho_(aba);
  const agora = new Date();
  const linha = new Array(cab.length).fill('');
  linha[cab.indexOf('aviso')] = texto;
  linha[cab.indexOf('ativo')] = 'sim';
  linha[cab.indexOf('data')]  = Utilities.formatDate(agora, FUSO, 'dd/MM/yyyy HH:mm');
  const dias = parseInt(corpo.dias, 10);
  if (dias > 0) {
    linha[cab.indexOf('expira')] = Utilities.formatDate(
      new Date(agora.getTime() + dias * 86400000), FUSO, 'dd/MM/yyyy HH:mm');
  } else if (corpo.dias === 0 || corpo.dias === '0') {
    linha[cab.indexOf('expira')] = 'nunca';
  }
  aba.appendRow(linha);
  if (amb && corpo.notificar !== false) {
    try { enviarPush_(amb, { titulo: '📣 Novo aviso', corpo: texto.slice(0, 140) }); } catch (err) {}
  }
  return { ok: true };
}

function removerAviso_(corpo) {
  const aba = abaAvisos_();
  const cab = cabecalho_(aba);
  const n = parseInt(corpo.linha, 10);
  if (!n || n < 2 || n > aba.getLastRow()) return { ok: false, erro: 'linha' };
  aba.getRange(n, cab.indexOf('ativo') + 1).setValue('nao');
  return { ok: true };
}

function abaAvisos_() {
  const aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('avisos');
  const cab = cabecalho_(aba);
  if (cab.indexOf('expira') === -1) aba.getRange(1, cab.length + 1).setValue('expira');
  return aba;
}


// ════════════════════════════════════════════════════════════════
//  AGENDA (provas, entregas, eventos)
//  Aba "agenda": data | hora | titulo | tipo | disciplina | local | ativo | criado
//  Pode ser preenchida pelo site (+ Evento) ou direto na planilha.
// ════════════════════════════════════════════════════════════════

const CAB_AGENDA = ['data', 'hora', 'titulo', 'tipo', 'disciplina', 'local', 'ativo', 'criado'];

function abaAgenda_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let aba = ss.getSheetByName('agenda');
  if (!aba) {
    aba = ss.insertSheet('agenda');
    aba.getRange(1, 1, 1, CAB_AGENDA.length).setValues([CAB_AGENDA]).setFontWeight('bold');
    aba.getRange('A:B').setNumberFormat('@');
    aba.setFrozenRows(1);
  }
  return aba;
}

function lerAgenda_(ss) {
  const hoje = inicioDoDia_(new Date());
  return linhas_(ss, 'agenda')
    .filter(function (r) { return r.data && r.titulo && !/^n[aã]o$/i.test(r.ativo || ''); })
    .map(function (r) {
      const temHora = /^\d{1,2}:\d{2}/.test(r.hora || '');
      const inicio = dataDe_(r.data + (temHora ? ' ' + r.hora : ''));
      const tipo = slug_(r.tipo || 'evento');
      return {
        linha: r._linha,
        titulo: r.titulo,
        tipo: TIPOS_EVENTO.indexOf(tipo) !== -1 ? tipo : 'evento',
        disciplina: r.disciplina || '',
        local: r.local || '',
        inicio: inicio,
        temHora: temHora,
      };
    })
    .filter(function (ev) { return ev.inicio && ev.inicio >= hoje - 86400000 && ev.inicio <= hoje + 200 * 86400000; })
    .sort(function (a, b) { return a.inicio - b.inicio; })
    .slice(0, 80);
}

function novoEvento_(corpo, amb) {
  const titulo = String(corpo.titulo || '').trim();
  const data = String(corpo.data || '').trim();          // aaaa-mm-dd (do <input type=date>)
  const hora = String(corpo.hora || '').trim();          // hh:mm ou vazio
  const m = data.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!titulo || !m) return { ok: false, erro: 'dados' };
  if (titulo.length > 140) return { ok: false, erro: 'longo' };
  if (hora && !/^\d{2}:\d{2}$/.test(hora)) return { ok: false, erro: 'hora' };
  const tipo = TIPOS_EVENTO.indexOf(corpo.tipo) !== -1 ? corpo.tipo : 'evento';
  const dataBR = m[3] + '/' + m[2] + '/' + m[1];

  abaAgenda_().appendRow([dataBR, hora, titulo, tipo,
    String(corpo.disciplina || '').slice(0, 60), String(corpo.local || '').slice(0, 80), 'sim',
    Utilities.formatDate(new Date(), FUSO, 'dd/MM/yyyy HH:mm')]);

  const quando = dataCurta_(dataDe_(dataBR + (hora ? ' ' + hora : ''))) + (hora ? ', ' + hora : '');
  const rotulo = { prova: '📝 Prova marcada', entrega: '📎 Nova entrega', servico: '🛡️ Novo serviço', evento: '📅 Novo evento' }[tipo];
  try { enviarPush_(amb, { titulo: rotulo, corpo: titulo + ' — ' + quando }); } catch (err) {}
  return { ok: true };
}

function removerEvento_(corpo) {
  const aba = abaAgenda_();
  const n = parseInt(corpo.linha, 10);
  if (!n || n < 2 || n > aba.getLastRow()) return { ok: false, erro: 'linha' };
  aba.getRange(n, CAB_AGENDA.indexOf('ativo') + 1).setValue('nao');
  return { ok: true };
}


// ════════════════════════════════════════════════════════════════
//  NOTIFICAÇÕES (Web Push, sem serviço externo)
//  As chaves são geradas aqui mesmo na primeira vez e ficam nas
//  Propriedades do script. As inscrições ficam na aba "inscritos".
// ════════════════════════════════════════════════════════════════

function chavesPush_() {
  const props = PropertiesService.getScriptProperties();
  const salvas = props.getProperty('vapid');
  if (salvas) return JSON.parse(salvas);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const de_novo = props.getProperty('vapid');
    if (de_novo) return JSON.parse(de_novo);
    // semente: UUIDs aleatórios (SecureRandom) + hora
    const fonte = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid() + Date.now() + Math.random();
    const semente = Uint8Array.from(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_512, fonte), function (b) { return b & 255; });
    const k = Cripto.gerarChaves(semente);
    props.setProperty('vapid', JSON.stringify(k));
    return k;
  } finally { lock.releaseLock(); }
}

const CAB_INSCRITOS = ['endpoint', 'criado', 'ultimoEnvio', 'agente'];

function abaInscritos_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let aba = ss.getSheetByName('inscritos');
  if (!aba) {
    aba = ss.insertSheet('inscritos');
    aba.getRange(1, 1, 1, CAB_INSCRITOS.length).setValues([CAB_INSCRITOS]).setFontWeight('bold');
    aba.setFrozenRows(1);
  }
  return aba;
}

function inscrever_(corpo) {
  const ep = String(corpo.endpoint || '');
  if (!/^https:\/\/[^\s]+$/.test(ep) || ep.length > 1000) return { ok: false, erro: 'endpoint' };
  const aba = abaInscritos_();
  const existentes = aba.getLastRow() > 1 ? aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues() : [];
  for (let i = 0; i < existentes.length; i++) if (existentes[i][0] === ep) return { ok: true, ja: true };
  aba.appendRow([ep, Utilities.formatDate(new Date(), FUSO, 'dd/MM/yyyy HH:mm'), '', String(corpo.agente || '').slice(0, 120)]);
  return { ok: true };
}

function desinscrever_(corpo) {
  const ep = String(corpo.endpoint || '');
  const aba = abaInscritos_();
  if (aba.getLastRow() < 2) return { ok: true };
  const vals = aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (vals[i][0] === ep) aba.deleteRow(i + 2);
  return { ok: true };
}

function lerNotificacoes_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('notificacoes') || '[]'); }
  catch (err) { return []; }
}

/**
 * Guarda a notificação (o service worker busca o texto aqui) e manda um
 * "toque" sem conteúdo para cada celular inscrito.
 */
function enviarPush_(amb, n) {
  const lista = lerNotificacoes_();
  const item = { id: Date.now(), titulo: n.titulo, corpo: n.corpo || '', url: n.url || SITE_URL[amb.nome] };
  lista.unshift(item);
  PropertiesService.getScriptProperties().setProperty('notificacoes', JSON.stringify(lista.slice(0, 15)));

  const aba = abaInscritos_();
  if (aba.getLastRow() < 2) return { ok: true, enviados: 0, inscritos: 0 };
  const eps = aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); });

  const chaves = chavesPush_();
  const exp = Math.floor(Date.now() / 1000) + 12 * 3600;
  const jwts = {};
  const pedidos = eps.map(function (ep) {
    const aud = (ep.match(/^https:\/\/[^\/]+/) || [''])[0];
    if (!jwts[aud]) jwts[aud] = Cripto.jwtVapid(chaves.privadaHex, aud, SITE_URL[amb.nome].replace(/\/$/, ''), exp);
    return {
      url: ep, method: 'post', muteHttpExceptions: true, payload: '',
      headers: { Authorization: 'vapid t=' + jwts[aud] + ', k=' + chaves.publica, TTL: '86400', Urgency: 'high' },
    };
  });

  const respostas = UrlFetchApp.fetchAll(pedidos);
  const agora = Utilities.formatDate(new Date(), FUSO, 'dd/MM/yyyy HH:mm');
  let enviados = 0;
  const remover = [];
  respostas.forEach(function (r, i) {
    const c = r.getResponseCode();
    if (c >= 200 && c < 300) { enviados++; aba.getRange(i + 2, 3).setValue(agora); }
    else if (c === 404 || c === 410) remover.push(i + 2);   // celular desinscreveu
  });
  remover.reverse().forEach(function (linha) { aba.deleteRow(linha); });
  return { ok: true, enviados: enviados, inscritos: eps.length, removidos: remover.length,
           erros: respostas.map(function (r) { return r.getResponseCode(); }).filter(function (c) { return c >= 300 && c !== 404 && c !== 410; }) };
}


// ════════════════════════════════════════════════════════════════
//  GATILHOS AUTOMÁTICOS
// ════════════════════════════════════════════════════════════════

// Rode esta UMA vez pelo editor (Executar): autoriza e liga as notificações automáticas.
function instalarGatilhos() {
  Logger.log(JSON.stringify(instalar_(ambiente_())));
}

// Cria os gatilhos. Também pode ser chamado pelo site com a senha de moderação.
function instalar_(amb) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['verificarNovidades', 'lembreteDiario'].indexOf(t.getHandlerFunction()) !== -1) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('verificarNovidades').timeBased().everyMinutes(30).create();
  ScriptApp.newTrigger('lembreteDiario').timeBased().everyDays(1).atHour(HORA_LEMBRETE).inTimezone(FUSO).create();
  verificarNovidades();   // fotografa o estado atual sem notificar
  return { ok: true, gatilhos: ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); }), pushKey: chavesPush_().publica };
}

// A cada 30 min: detecta material novo no Drive e avisa a turma.
function verificarNovidades() {
  const amb = ambiente_();
  if (!amb) return;
  const dados = montarDados_(amb);
  try { CacheService.getScriptCache().put('dados_' + amb.nome, JSON.stringify(dados), CACHE_SEGUNDOS); } catch (err) {}

  const props = PropertiesService.getScriptProperties();
  const vistos = JSON.parse(props.getProperty('materiaisVistos') || 'null');
  const atuais = {};
  const novos = [];
  dados.disciplinas.forEach(function (d) {
    d.itens.forEach(function (i) {
      const chave = i.ver;
      atuais[chave] = 1;
      if (vistos && !vistos[chave]) novos.push({ disc: d.nome, nome: i.nome });
    });
  });
  props.setProperty('materiaisVistos', JSON.stringify(atuais));
  if (!vistos || !novos.length) return;

  const porDisc = {};
  novos.forEach(function (n) { (porDisc[n.disc] = porDisc[n.disc] || []).push(n.nome); });
  const discs = Object.keys(porDisc);
  const titulo = novos.length === 1 ? '📚 Material novo em ' + discs[0]
               : '📚 ' + novos.length + ' materiais novos';
  const corpo = novos.length === 1 ? novos[0].nome
              : discs.map(function (d) { return d + ' (' + porDisc[d].length + ')'; }).join(' · ');
  enviarPush_(amb, { titulo: titulo, corpo: corpo });
}

// Todo dia às 19h: lembra o que acontece amanhã e as provas daqui a 7 dias.
function lembreteDiario() {
  const amb = ambiente_();
  if (!amb) return;
  const agenda = lerAgenda_(SpreadsheetApp.getActiveSpreadsheet());
  const hoje = inicioDoDia_(new Date());
  const amanha = agenda.filter(function (e) { return inicioDoDia_(new Date(e.inicio)) === hoje + 86400000; });
  const semana = agenda.filter(function (e) { return e.tipo === 'prova' && inicioDoDia_(new Date(e.inicio)) === hoje + 7 * 86400000; });

  if (amanha.length) {
    enviarPush_(amb, {
      titulo: amanha.some(function (e) { return e.tipo === 'prova'; }) ? '⏰ Amanhã tem prova' : '⏰ Amanhã',
      corpo: amanha.map(function (e) { return e.titulo + (e.temHora ? ' às ' + Utilities.formatDate(new Date(e.inicio), FUSO, 'HH:mm') : ''); }).join(' · '),
    });
  }
  if (semana.length) {
    enviarPush_(amb, { titulo: '📝 Prova daqui a 1 semana', corpo: semana.map(function (e) { return e.titulo; }).join(' · ') });
  }
}

function inicioDoDia_(d) {
  return dataDe_(Utilities.formatDate(d, FUSO, 'dd/MM/yyyy'));
}

function dataCurta_(ms) {
  const dias = ['dom', 'seg', 'ter', 'qua', 'qui', 'sex', 'sáb'];
  const d = new Date(ms);
  const dow = parseInt(Utilities.formatDate(d, FUSO, 'u'), 10) % 7;   // 1=seg … 7=dom
  return dias[dow] + ', ' + Utilities.formatDate(d, FUSO, 'dd/MM');
}


// ════════════════════════════════════════════════════════════════
//  UTILITÁRIOS
// ════════════════════════════════════════════════════════════════

function ambiente_() {
  try {
    return AMBIENTES[SpreadsheetApp.getActiveSpreadsheet().getId()] || null;
  } catch (err) { return null; }
}

function linhas_(ss, nomeAba) {
  const aba = ss.getSheetByName(nomeAba);
  if (!aba || aba.getLastRow() < 2) return [];
  const valores = aba.getDataRange().getDisplayValues();
  const cab = valores[0].map(function (h) { return String(h).trim().toLowerCase(); });
  return valores.slice(1).map(function (v, i) {
    const o = { _linha: i + 2 };
    cab.forEach(function (h, j) { if (h) o[h] = String(v[j] || '').trim(); });
    return o;
  });
}

function cabecalho_(aba) {
  return aba.getRange(1, 1, 1, aba.getLastColumn()).getDisplayValues()[0]
    .map(function (h) { return String(h).trim().toLowerCase(); });
}

// "dd/MM/yyyy HH:mm" → timestamp (ms). "nunca" ou vazio → null
function dataDe_(s) {
  if (!s || /nunca/i.test(s)) return null;
  const m = String(s).match(/(\d{1,2})\/(\d{1,2})\/(\d{2,4})(?:\s+(\d{1,2}):(\d{2}))?/);
  if (!m) return null;
  let ano = parseInt(m[3], 10); if (ano < 100) ano += 2000;
  const iso = ano + '-' + pad_(m[2]) + '-' + pad_(m[1]) + 'T' + pad_(m[4] || 0) + ':' + pad_(m[5] || 0) + ':00-03:00';
  const t = new Date(iso).getTime();
  return isNaN(t) ? null : t;
}

function pad_(n) { return ('0' + n).slice(-2); }

function slug_(s) {
  return String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^a-z0-9]+/g, '').trim();
}

function ignorar_(nome) { return /^[_.]/.test(String(nome).trim()); }

function garantirPublico_(f) {
  try {
    if (f.getSharingAccess() !== DriveApp.Access.ANYONE_WITH_LINK &&
        f.getSharingAccess() !== DriveApp.Access.ANYONE) {
      f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    }
  } catch (err) { /* sem permissão para alterar: segue */ }
}

function tipo_(f) {
  const mime = f.getMimeType();
  const nome = f.getName().toLowerCase();
  const nativos = {};
  nativos[MimeType.GOOGLE_DOCS]   = 'Documento Google';
  nativos[MimeType.GOOGLE_SHEETS] = 'Planilha';
  nativos[MimeType.GOOGLE_SLIDES] = 'Apresentação';
  nativos[MimeType.GOOGLE_FORMS]  = 'Formulário';
  if (nativos[mime]) return { tipo: nativos[mime], nativo: true };
  if (mime === MimeType.PDF) return { tipo: 'PDF', nativo: false };
  if (/word/.test(mime) || /\.docx?$/.test(nome)) return { tipo: 'Word', nativo: false };
  if (/presentation|powerpoint/.test(mime) || /\.pptx?$/.test(nome)) return { tipo: 'PowerPoint', nativo: false };
  if (/sheet|excel/.test(mime) || /\.xlsx?$/.test(nome)) return { tipo: 'Excel', nativo: false };
  if (mime === MimeType.PLAIN_TEXT || /\.txt$/.test(nome)) return { tipo: 'Texto', nativo: false };
  if (mime.indexOf('image/') === 0) return { tipo: 'Imagem', nativo: false };
  if (mime.indexOf('video/') === 0) return { tipo: 'Vídeo', nativo: false };
  if (mime.indexOf('audio/') === 0) return { tipo: 'Áudio', nativo: false };
  if (/zip|rar|7z/.test(mime)) return { tipo: 'Compactado', nativo: false };
  return { tipo: 'Arquivo', nativo: false };
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}


// ════════════════════════════════════════════════════════════════
//  GATILHO ANTIGO: data automática ao editar a planilha à mão
// ════════════════════════════════════════════════════════════════

function onEdit(e) {
  const aba = e.source.getActiveSheet();
  const linha = e.range.getRow();
  const coluna = e.range.getColumn();
  if (coluna !== 1 || linha === 1) return;
  const formato = Utilities.formatDate(new Date(), FUSO, 'dd/MM/yyyy HH:mm');
  if (aba.getName() === 'avisos')    aba.getRange(linha, 3).setValue(formato);
  if (aba.getName() === 'materiais') aba.getRange(linha, 5).setValue(formato);
}


// ════════════════════════════════════════════════════════════════
//  TESTE MANUAL (rode no editor para conferir no log)
// ════════════════════════════════════════════════════════════════

function testar() {
  const amb = ambiente_();
  Logger.log('Ambiente: ' + (amb ? amb.nome : 'NÃO RECONHECIDO'));
  if (!amb) return;
  const d = montarDados_(amb);
  Logger.log('Disciplinas: ' + d.disciplinas.map(function (x) { return x.nome + ' (' + x.itens.length + ')'; }).join(', '));
  Logger.log('Quadro: ' + (d.quadro ? d.quadro.nome : '—'));
  Logger.log('Avisos ativos: ' + d.avisos.length);
  Logger.log('Aniversariantes: ' + d.aniversariantes.length);
  if (d.avisoDrive) Logger.log('Erro no Drive: ' + d.avisoDrive);
}

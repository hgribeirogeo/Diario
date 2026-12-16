/**
 * DiárioProf — Avaliações da pós-graduação (EPALIC)
 *
 * O que este serviço faz
 *   • Guarda o gabarito e as justificativas: eles nunca vão para o celular do aluno antes do envio.
 *   • Confere matrícula + código (o servidor recebe só um verificador; nunca o código).
 *   • Grava cada envio DUAS vezes antes de responder ao aluno: um arquivo JSON na pasta do Drive e uma linha na planilha.
 *     Só depois corrige, devolve o resultado com o recibo e manda o recibo por e-mail.
 *   • Um envio por aluno e avaliação. Reenvio da mesma tentativa (queda de rede) devolve o mesmo recibo, sem duplicar.
 *
 * Instalação (uma vez)
 *   1. script.google.com → Novo projeto. Apague o conteúdo e cole este código.
 *      Se você copiou pelo DiárioProf, a CHAVE já vem preenchida. Salve.
 *   2. No menu ao lado de "Executar", escolha a função  configurar  e clique em Executar. Autorize
 *      (planilha, Drive e e-mail). Ela cria a pasta "DiárioProf — Avaliações (pós)" no seu Drive.
 *   3. Implantar → Nova implantação → Tipo: App da Web · Executar como: Eu · Quem pode acessar: Qualquer pessoa → Implantar.
 *   4. Copie a URL do App da Web e cole no DiárioProf (capa → Pós · EPALIC → Servidor das avaliações) e clique em Testar.
 *   Ao trocar este código depois: Implantar → Gerenciar implantações → ✏ → Versão: Nova versão → Implantar (a URL não muda).
 *
 * Nada é apagado ou sobrescrito: cada envio é um arquivo novo e uma linha nova.
 */
const CHAVE = 'COLE_AQUI_A_CHAVE';
const FUSO = 'America/Sao_Paulo';
const TOLERANCIA_MIN = 15;          // envio aceito até 15 min depois do fechamento (para quem já estava respondendo)
const REMETENTE = 'Prof. Hugo José Ribeiro';
const LETRAS = 'ABCDEFGH';
const ALFA = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
const CAB = ['recebido_em', 'disciplina', 'semestre', 'prova', 'matricula', 'nome', 'id_envio', 'recibo', 'nota',
             'acertos', 'total', 'respostas_json', 'arquivo_json'];

function doGet(e)  { return tratar(e); }
function doPost(e) { return tratar(e); }

function tratar(e) {
  let req = {};
  try { if (e && e.postData && e.postData.contents) req = JSON.parse(e.postData.contents); } catch (err) {}
  try {
    switch (req.acao) {
      case 'entrar':    return resp(entrar(req));
      case 'prova':     return resp(abrirProva(req));
      case 'enviar':    return resp(enviar(req));
      case 'teste':     return resp(prof(req) || { ok: true, agora: agora(), cota: MailApp.getRemainingDailyQuota(), pasta: pasta().getUrl() });
      case 'publicar':  return resp(prof(req) || publicar(req));
      case 'entregas':  return resp(prof(req) || listarEntregas(req));
      case 'verificar': return resp(prof(req) || verificarRecibo(req));
      case 'emails':    return resp(prof(req) || enviarEmails(req));
    }
    return resp({ ok: true, servico: 'DiárioProf — avaliações da pós', agora: agora() });
  } catch (err) {
    return resp({ ok: false, erro: String((err && err.message) || err) });
  }
}
function resp(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function prof(req) { return req.chave === CHAVE ? null : { ok: false, erro: 'chave inválida' }; }

// ── Base: pasta, planilha e segredo dos recibos (criados uma única vez) ──
function configurar() {
  base();
  Logger.log('Pasta: ' + pasta().getUrl());
  Logger.log('Planilha: ' + planilha().getUrl());
}
function props() { return PropertiesService.getScriptProperties(); }
function base() {
  const p = props();
  if (!p.getProperty('SEGREDO')) p.setProperty('SEGREDO', Utilities.getUuid() + Utilities.getUuid());
  if (!p.getProperty('PASTA_ID')) p.setProperty('PASTA_ID', DriveApp.createFolder('DiárioProf — Avaliações (pós)').getId());
  if (!p.getProperty('ENVIOS_ID')) p.setProperty('ENVIOS_ID', pasta().createFolder('envios (um arquivo por envio)').getId());
  if (!p.getProperty('PLANILHA_ID')) {
    const ss = SpreadsheetApp.create('DiárioProf — Avaliações (pós) — envios');
    const a = ss.getSheets()[0];
    a.setName('envios'); a.appendRow(CAB); a.setFrozenRows(1);
    DriveApp.getFileById(ss.getId()).moveTo(pasta());
    p.setProperty('PLANILHA_ID', ss.getId());
  }
  return p;
}
function pasta()    { return DriveApp.getFolderById(base0('PASTA_ID')); }
function envios()   { return DriveApp.getFolderById(base0('ENVIOS_ID')); }
function planilha() { return SpreadsheetApp.openById(base0('PLANILHA_ID')); }
function aba()      { return planilha().getSheetByName('envios'); }
function segredo()  { return base0('SEGREDO'); }
function base0(k)   { let v = props().getProperty(k); if (!v) { base(); v = props().getProperty(k); } return v; }

// ── Tempo e hashes ──
function agora() { return Utilities.formatDate(new Date(), FUSO, 'yyyy-MM-dd HH:mm'); }
function agoraSeg() { return Utilities.formatDate(new Date(), FUSO, 'yyyy-MM-dd HH:mm:ss'); }
function somaMin(txt, m) {   // 'yyyy-MM-dd HH:mm' + m minutos, no fuso de Brasília (sem horário de verão desde 2019)
  const d = new Date(txt.replace(' ', 'T') + ':00-03:00');
  return Utilities.formatDate(new Date(d.getTime() + m * 60000), FUSO, 'yyyy-MM-dd HH:mm');
}
function hex(bytes) { return bytes.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function sha(txt) { return hex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, txt, Utilities.Charset.UTF_8)); }
function hmac(txt) { return Utilities.computeHmacSha256Signature(txt, segredo(), Utilities.Charset.UTF_8); }
function verificador(salt, mat, cod) { return sha(salt + ':' + mat + ':' + String(cod).trim().toUpperCase()); }
function txt(v) { return Object.prototype.toString.call(v) === '[object Date]' ? Utilities.formatDate(v, FUSO, 'yyyy-MM-dd HH:mm:ss') : String(v === null || v === undefined ? '' : v); }

// ── Configuração por disciplina/semestre (arquivo JSON na pasta) ──
function contextos() { return JSON.parse(props().getProperty('CONTEXTOS') || '{}'); }
function lerCfg(k) {
  const cache = CacheService.getScriptCache(), c = cache.get('cfg:' + k);
  if (c) return JSON.parse(c);
  const id = contextos()[k]; if (!id) return null;
  const s = DriveApp.getFileById(id).getBlob().getDataAsString();
  if (s.length < 90000) cache.put('cfg:' + k, s, 600);
  return JSON.parse(s);
}
function estadoProva(p) {
  if (!p) return 'sem_prova';
  const t = agora();
  if (t < p.abre) return 'futura';
  if (t > p.fecha) return 'encerrada';
  return 'aberta';
}
function assinaturaProva(p) { return sha(JSON.stringify((p.questoes || []).map(q => [q.id, q.certa, q.alts.map(a => a.id)]))); }

// ── Professor: publica alunos (verificadores) e a avaliação de uma disciplina ──
function publicar(req) {
  const k = req.disc + '|' + req.sem, cfg = { disc: req.disc, sem: req.sem, nome: req.nome, salt: req.salt,
    alunos: req.alunos || {}, prova: req.prova || null, publicadoEm: agoraSeg() };
  if (!cfg.disc || !cfg.sem || !cfg.salt) return { ok: false, erro: 'dados incompletos' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    base();
    const atual = lerCfg(k);
    // Avaliação com envios: o gabarito não pode mudar sem confirmação explícita
    if (atual && atual.prova && cfg.prova && atual.prova.id === cfg.prova.id && !req.forcar &&
        assinaturaProva(atual.prova) !== assinaturaProva(cfg.prova) && contarEntregas(k, cfg.prova.id) > 0) {
      return { ok: false, status: 'ja_tem_entregas', erro: 'Esta avaliação já recebeu envios e o gabarito mudou.' };
    }
    const ctxs = contextos(), nomeArq = 'config_' + req.disc + '_' + req.sem + '.json', conteudo = JSON.stringify(cfg);
    if (ctxs[k]) DriveApp.getFileById(ctxs[k]).setContent(conteudo);
    else { ctxs[k] = pasta().createFile(nomeArq, conteudo, 'application/json').getId(); props().setProperty('CONTEXTOS', JSON.stringify(ctxs)); }
    CacheService.getScriptCache().remove('cfg:' + k);
    return { ok: true, agora: agora(), entregas: cfg.prova ? contarEntregas(k, cfg.prova.id) : 0 };
  } finally { lock.releaseLock(); }
}

// ── Aluno: identificação em todas as disciplinas em que está cadastrado ──
function identificar(req) {
  const mat = String(req.mat || '').replace(/\D/g, ''), cod = String(req.cod || '').trim().toUpperCase(), achados = [];
  Object.keys(contextos()).forEach(k => {
    const c = lerCfg(k), a = c && c.alunos && c.alunos[mat];
    if (a && verificador(c.salt, mat, cod) === a.v) achados.push({ k: k, c: c, a: a });
  });
  return { mat: mat, achados: achados };
}
function entrar(req) {
  const id = identificar(req);
  if (!id.achados.length) return { ok: false, status: 'nao_autorizado', erro: 'Matrícula ou código incorretos.' };
  const discs = id.achados.map(x => {
    const p = x.c.prova, e = p ? buscarEntrega(x.k, p.id, id.mat) : null;
    return { k: x.k, disc: x.c.disc, sem: x.c.sem, nome: x.c.nome,
      prova: p ? { id: p.id, titulo: p.titulo, abre: p.abre, fecha: p.fecha, n: p.questoes.length, estado: estadoProva(p) } : null,
      entrega: e ? { recibo: e.recibo, em: e.em, nota: e.nota, acertos: e.acertos, total: e.total } : null };
  }).sort((a, b) => a.disc < b.disc ? -1 : 1);
  return { ok: true, nome: id.achados[0].a.n, agora: agora(), disciplinas: discs };
}
function _ctxAluno(req) {
  const id = identificar(req), x = id.achados.filter(y => y.k === req.k)[0];
  return x ? { mat: id.mat, k: x.k, c: x.c, a: x.a, p: x.c.prova } : null;
}
// Ordem das alternativas: embaralhada por aluno, sempre a mesma para o mesmo aluno
function ordemAlts(q, mat, k, p) {
  const ids = q.alts.map(a => a.id);
  if (p.embaralhar === false) return ids;
  const h = hmac(k + '|' + p.id + '|' + q.id + '|' + mat);
  for (let i = ids.length - 1; i > 0; i--) { const j = (h[i] & 255) % (i + 1), t = ids[i]; ids[i] = ids[j]; ids[j] = t; }
  return ids;
}
function abrirProva(req) {
  const x = _ctxAluno(req);
  if (!x) return { ok: false, status: 'nao_autorizado', erro: 'Matrícula ou código incorretos.' };
  if (!x.p) return { ok: false, status: 'sem_prova', erro: 'Esta disciplina ainda não tem avaliação.' };
  const e = buscarEntrega(x.k, x.p.id, x.mat);
  if (e) return { ok: true, status: 'entregue', resultado: lerResultado(e.arquivo) };
  const st = estadoProva(x.p);
  if (st === 'futura') return { ok: false, status: st, erro: 'A avaliação abre em ' + x.p.abre + '.' };
  if (st === 'encerrada') return { ok: false, status: st, erro: 'A avaliação foi encerrada em ' + x.p.fecha + '.' };
  const questoes = x.p.questoes.map(q => {
    const porId = {}; q.alts.forEach(a => { porId[a.id] = a.t; });
    return { id: q.id, enunciado: q.enunciado, alts: ordemAlts(q, x.mat, x.k, x.p).map(id => ({ id: id, t: porId[id] })) };
  });   // sem gabarito e sem justificativas
  return { ok: true, status: 'aberta', prova: { id: x.p.id, titulo: x.p.titulo, fecha: x.p.fecha, questoes: questoes }, nome: x.a.n };
}

// ── Aluno: envio. Grava (arquivo + planilha), corrige, emite recibo e manda e-mail ──
function enviar(req) {
  const x = _ctxAluno(req);
  if (!x) return { ok: false, status: 'nao_autorizado', erro: 'Matrícula ou código incorretos.' };
  if (!x.p || x.p.id !== req.prova) return { ok: false, status: 'prova_mudou', erro: 'Esta avaliação foi alterada pelo professor. Atualize a página.' };
  if (!req.idEnvio) return { ok: false, status: 'invalido', erro: 'Envio sem identificação.' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, status: 'ocupado', erro: 'Servidor ocupado. Tentando de novo…' };
  let res, novo = false;
  try {
    const ja = buscarEntrega(x.k, x.p.id, x.mat);
    if (ja) {
      res = lerResultado(ja.arquivo);
      return { ok: true, status: ja.idEnvio === req.idEnvio ? 'registrado' : 'ja_enviado', resultado: res };
    }
    const t = agora();
    if (t < x.p.abre) return { ok: false, status: 'futura', erro: 'A avaliação ainda não abriu.' };
    if (t > somaMin(x.p.fecha, TOLERANCIA_MIN)) return { ok: false, status: 'encerrada', erro: 'O prazo desta avaliação terminou em ' + x.p.fecha + '.' };
    res = corrigir(x, req.respostas || {});
    res.idEnvio = String(req.idEnvio); res.recebidoEm = agoraSeg(); res.iniciadoEm = req.iniciadoEm || '';
    res.recibo = codRecibo(res);
    // 1º o arquivo JSON (cópia completa), 2º a linha da planilha. Se algo falhar, nada é confirmado ao aluno
    // e o aparelho reenvia a mesma tentativa (mesmo idEnvio) até receber o recibo.
    const nomeArq = x.c.disc + '_' + x.c.sem + '_' + x.p.id + '_' + x.mat + '_' + res.idEnvio + '.json';
    const it = envios().getFilesByName(nomeArq);
    const arq = it.hasNext() ? it.next() : envios().createFile(nomeArq, JSON.stringify(res, null, 1), 'application/json');
    aba().appendRow([res.recebidoEm, x.c.disc, x.c.sem, x.p.id, x.mat, x.a.n, res.idEnvio, res.recibo, res.nota, res.acertos, res.total,
                     JSON.stringify(res.itens.map(i => [i.id, i.marcada, i.ok ? 1 : 0])), arq.getId()]);
    SpreadsheetApp.flush();
    novo = true;
  } finally { lock.releaseLock(); }
  if (novo) res.emailEnviado = emailRecibo(x, res);
  return { ok: true, status: 'registrado', resultado: res };
}
function corrigir(x, respostas) {
  const itens = x.p.questoes.map((q, i) => {
    const porId = {}; q.alts.forEach(a => { porId[a.id] = a.t; });
    const ordem = ordemAlts(q, x.mat, x.k, x.p);
    const m = respostas[q.id], marcada = porId.hasOwnProperty(m) ? m : null;
    return { n: i + 1, id: q.id, enunciado: q.enunciado, alts: ordem.map((id, j) => ({ id: id, letra: LETRAS[j], t: porId[id] })),
             marcada: marcada, certa: q.certa, ok: marcada === q.certa, just: q.just || '' };
  });
  const acertos = itens.filter(i => i.ok).length, total = itens.length;
  return { k: x.k, disc: x.c.disc, sem: x.c.sem, nomeDisc: x.c.nome, prova: x.p.id, titulo: x.p.titulo, mat: x.mat, nome: x.a.n,
           acertos: acertos, total: total, nota: Math.round(1000 * acertos / total) / 100,
           hashRespostas: sha(JSON.stringify(itens.map(i => [i.id, i.marcada]))), itens: itens };
}
function codRecibo(r) {
  const h = hmac([r.k, r.prova, r.mat, r.recebidoEm, r.hashRespostas].join('|'));
  let s = ''; for (let i = 0; i < 10; i++) s += ALFA[(h[i] & 255) % 32];
  return s.slice(0, 4) + '-' + s.slice(4, 8) + '-' + s.slice(8);
}
function emailRecibo(x, r) {
  const para = x.a.e; if (!para) return false;
  try {
    const marc = r.itens.map(i => {
      const a = i.alts.filter(y => y.id === i.marcada)[0];
      return 'Questão ' + i.n + ': ' + (a ? a.letra : 'em branco');
    }).join('\n');
    const quando = r.recebidoEm.replace(/^(\d{4})-(\d{2})-(\d{2}) /, '$3/$2/$1 às ');
    const corpo = 'Olá, ' + primeiroNome(r.nome) + '!\n\nSua avaliação foi recebida e gravada.\n\n' +
      'Disciplina: ' + r.nomeDisc + '\nAvaliação: ' + r.titulo + '\nAluno: ' + r.nome + ' (matrícula ' + r.mat + ')\n' +
      'Recebida em: ' + quando + ' (horário de Brasília)\nNota: ' + String(r.nota).replace('.', ',') + ' (' + r.acertos + ' de ' + r.total + ' acertos)\n\n' +
      'CÓDIGO DO RECIBO: ' + r.recibo + '\n\nRespostas marcadas:\n' + marc + '\n\n' +
      'Guarde este e-mail: ele comprova o envio. O professor confere a autenticidade do código no sistema.\n\n' + REMETENTE + '\nEECA/UFG';
    MailApp.sendEmail({ to: para, subject: 'Recibo — ' + r.titulo + ' (' + r.disc + ')', body: corpo, name: REMETENTE });
    return para.replace(/^(.)[^@]*(@.*)$/, '$1•••$2');
  } catch (err) { return false; }
}
function primeiroNome(n) { const p = String(n || '').trim().split(/\s+/)[0] || ''; return p.charAt(0) + p.slice(1).toLowerCase(); }

// ── Leitura dos envios ──
function linhas() {
  const a = aba(), n = a.getLastRow();
  return n < 2 ? [] : a.getRange(2, 1, n - 1, CAB.length).getValues();
}
function _ent(r) {
  return { em: txt(r[0]), disc: txt(r[1]), sem: txt(r[2]), prova: txt(r[3]), mat: txt(r[4]), nome: txt(r[5]), idEnvio: txt(r[6]),
           recibo: txt(r[7]), nota: Number(r[8]), acertos: Number(r[9]), total: Number(r[10]), respostas: txt(r[11]), arquivo: txt(r[12]) };
}
function buscarEntrega(k, provaId, mat) {
  const [disc, sem] = k.split('|'), v = linhas();
  for (let i = 0; i < v.length; i++) {
    if (txt(v[i][1]) === disc && txt(v[i][2]) === sem && txt(v[i][3]) === provaId && txt(v[i][4]) === mat) return _ent(v[i]);
  }
  return null;
}
function contarEntregas(k, provaId) {
  const [disc, sem] = k.split('|');
  return linhas().filter(r => txt(r[1]) === disc && txt(r[2]) === sem && txt(r[3]) === provaId).length;
}
function lerResultado(id) { return JSON.parse(DriveApp.getFileById(id).getBlob().getDataAsString()); }

// ── Professor: entregas, conferência de recibo e e-mails ──
function listarEntregas(req) {
  const out = linhas().map(_ent).filter(e => !req.disc || (e.disc === req.disc && (!req.sem || e.sem === req.sem)));
  out.forEach(e => { try { e.respostas = JSON.parse(e.respostas); } catch (err) { e.respostas = []; } });
  return { ok: true, agora: agora(), entregas: out };
}
function verificarRecibo(req) {
  const cod = String(req.recibo || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  const e = linhas().map(_ent).filter(x => x.recibo.replace(/-/g, '') === cod)[0];
  if (!e) return { ok: true, valido: false, motivo: 'Nenhum envio com este código.' };
  const r = lerResultado(e.arquivo);
  const confere = codRecibo(r) === e.recibo && sha(JSON.stringify(r.itens.map(i => [i.id, i.marcada]))) === r.hashRespostas;
  return { ok: true, valido: confere, motivo: confere ? '' : 'O código existe, mas o conteúdo não confere com a assinatura.',
           envio: { em: e.em, disc: e.disc, sem: e.sem, prova: e.prova, mat: e.mat, nome: e.nome, nota: e.nota, acertos: e.acertos, total: e.total } };
}
function enviarEmails(req) {
  const permitidos = {};
  Object.keys(contextos()).forEach(k => { const c = lerCfg(k); Object.keys((c && c.alunos) || {}).forEach(m => { const e = c.alunos[m].e; if (e) permitidos[String(e).toLowerCase()] = 1; }); });
  const resultados = (req.mensagens || []).map(m => {
    try {
      const para = String(m.para || '').trim().toLowerCase();
      if (!permitidos[para]) throw new Error('e-mail fora da lista publicada');
      MailApp.sendEmail({ to: para, subject: String(m.assunto || ''), body: String(m.texto || ''), htmlBody: String(m.html || m.texto || ''), name: REMETENTE });
      return { mat: m.mat, ok: true };
    } catch (err) { return { mat: m.mat, ok: false, erro: String((err && err.message) || err) }; }
  });
  return { ok: true, resultados: resultados, cota: MailApp.getRemainingDailyQuota() };
}

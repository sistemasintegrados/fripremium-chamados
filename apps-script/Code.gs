/**
 * FriPremium — Sistema de Chamados
 * Backend em Google Apps Script, vinculado à planilha "FriPremium — Chamados".
 *
 * Implantação:
 *   1. Colar este arquivo no editor (Extensões > Apps Script) da planilha.
 *   2. Executar a função setup() uma vez (cria abas, listas e usuários).
 *   3. Implantar > Nova implantação > App da Web
 *        Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 *   4. Copiar a URL /exec para a constante API do index.html.
 *
 * Leituras públicas: GET  ?acao=opcoes | ?acao=consultar&protocolo=...
 * Demais ações:      POST (Content-Type text/plain) com JSON {acao, ...}
 */

var ABA = {
  CHAMADOS: 'Chamados',
  HIST: 'Historico',
  USU: 'Usuarios',
  LOCAIS: 'Setores',
  DEST: 'AreasDestino',
  CAT: 'Categorias',
  CFG: 'Config',
  MAT: 'Materiais'
};

var COLS = ['Protocolo', 'DataAbertura', 'Solicitante', 'SetorSolicitante', 'Local', 'DetalheLocal',
  'AreaDestino', 'Categoria', 'Urgencia', 'Descricao', 'FotoId', 'Status', 'DataInicio',
  'DataResolucao', 'Resolucao', 'UltimaAtualizacao', 'AtualizadoPor', 'Origem', 'PrazoDefinido', 'Lote'];
var MAX_ITENS = 10;

var ORIGEM_PUBLICA = 'Solicitado';
var ORIGEM_INTERNA = 'Identificado pela manutenção';

var COLS_HIST = ['Protocolo', 'DataHora', 'Usuario', 'StatusAnterior', 'StatusNovo', 'Comentario'];
var COLS_MAT = ['Id', 'Protocolo', 'Item', 'Quantidade', 'Unidade', 'Status', 'DataRegistro', 'RegistradoPor', 'DataCompra', 'CompradoPor', 'Motivo'];
var AVULSO = 'AVULSO';
var MAT_PENDENTE = 'A comprar', MAT_COMPRADO = 'Comprado', MAT_REMOVIDO = 'Removido';
var MAX_MATERIAIS = 30;
var COLS_USU = ['CPF', 'Nome', 'Perfil', 'AreaDestino', 'SenhaHash', 'Salt', 'Ativo'];

var STATUS = ['Aberto', 'Em andamento', 'Aguardando material/terceiro', 'Resolvido', 'Cancelado'];
var STATUS_ABERTOS = ['Aberto', 'Em andamento', 'Aguardando material/terceiro'];
var URGENCIAS = ['Crítica', 'Alta', 'Normal'];

var PASTA_FOTOS = 'FriPremium Chamados - Fotos';
var SESSAO_SEG = 6 * 3600;          // sessão de 6 horas
var MAX_TENTATIVAS = 5;             // erros de senha antes do bloqueio
var BLOQUEIO_SEG = 15 * 60;         // bloqueio de 15 minutos
var MAX_FOTO_BYTES = 3 * 1024 * 1024;
var MAX_FOTOS = 3;                  // fotos por chamado

/* ===================== SETUP ===================== */

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone('America/Sao_Paulo');

  criarAba_(ss, ABA.CHAMADOS, COLS, []);
  criarAba_(ss, ABA.HIST, COLS_HIST, []);

  criarAba_(ss, ABA.USU, COLS_USU, [
    ['14917223717', 'Jefferson', 'gestor', 'Manutenção', '', '', 'Sim'],
    ['06612663111', 'Lucas', 'diretor', '*', '', '', 'Sim']
  ]);
  // CPF como texto, para preservar o zero à esquerda
  ss.getSheetByName(ABA.USU).getRange('A:A').setNumberFormat('@');

  criarAba_(ss, ABA.DEST, ['Area', 'Prefixo', 'Ativo'], [
    ['Manutenção', 'MAN', 'Sim']
  ]);

  criarAba_(ss, ABA.CAT, ['AreaDestino', 'Categoria', 'Ativo'], [
    ['Manutenção', 'Elétrica', 'Sim'],
    ['Manutenção', 'Hidráulica', 'Sim'],
    ['Manutenção', 'Civil / Predial', 'Sim'],
    ['Manutenção', 'Refrigeração', 'Sim'],
    ['Manutenção', 'Equipamentos de produção', 'Sim'],
    ['Manutenção', 'Outros', 'Sim']
  ]);

  criarAba_(ss, ABA.LOCAIS, ['Setor', 'Ativo'], [
    ['Administrativo', 'Sim'], ['Recepção / Portaria', 'Sim'], ['Recebimento', 'Sim'],
    ['Desossa', 'Sim'], ['Câmaras frias', 'Sim'], ['Embalagem', 'Sim'],
    ['Expedição / Carregamento', 'Sim'], ['Almoxarifado', 'Sim'], ['Refeitório', 'Sim'],
    ['Vestiários / Banheiros', 'Sim'], ['Área externa / Pátio', 'Sim'], ['Lava jato', 'Sim'],
    ['Oficina', 'Sim'], ['Fábrica de linguiça', 'Sim'], ['Outro', 'Sim']
  ]);

  criarAba_(ss, ABA.CFG, ['Chave', 'Valor', 'Descricao'], [
    ['SLA_Critica_h', 24, 'Prazo-alvo em horas para urgência Crítica'],
    ['SLA_Alta_h', 72, 'Prazo-alvo em horas para urgência Alta'],
    ['SLA_Normal_h', 168, 'Prazo-alvo em horas para urgência Normal (7 dias)']
  ]);

  var padrao = ss.getSheetByName('Página1') || ss.getSheetByName('Sheet1');
  if (padrao && ss.getSheets().length > 1 && padrao.getLastRow() === 0) ss.deleteSheet(padrao);

  pastaFotos_();
  return 'Setup concluído.';
}

function criarAba_(ss, nome, cabecalho, linhas) {
  var sh = ss.getSheetByName(nome);
  if (!sh) sh = ss.insertSheet(nome);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, cabecalho.length).setValues([cabecalho])
      .setFontWeight('bold').setBackground('#c8102e').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    if (linhas.length) sh.getRange(2, 1, linhas.length, cabecalho.length).setValues(linhas);
  }
  return sh;
}

function pastaFotos_() {
  var it = DriveApp.getFoldersByName(PASTA_FOTOS);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PASTA_FOTOS);
}

/**
 * Apaga a senha de um usuário para que ele defina outra no próximo acesso.
 * Uso: editar o CPF abaixo e executar no editor.
 */
function resetarSenha() {
  var cpf = 'INFORME_O_CPF';
  var sh = sh_(ABA.USU);
  var dados = sh.getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    if (soDigitos_(dados[i][0]) === soDigitos_(cpf)) {
      sh.getRange(i + 1, 5, 1, 2).setValues([['', '']]);
      return 'Senha apagada para ' + dados[i][1];
    }
  }
  return 'CPF não encontrado.';
}

/* ===================== ROTEAMENTO ===================== */

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    if (p.acao === 'opcoes') return json_(opcoes_());
    if (p.acao === 'consultar') return json_(consultar_(p.protocolo));
    return json_({ ok: true, sistema: 'FriPremium Chamados' });
  } catch (err) {
    return json_({ ok: false, erro: 'Erro interno: ' + err.message });
  }
}

function doPost(e) {
  var req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, erro: 'Requisição inválida.' });
  }
  try {
    switch (req.acao) {
      case 'abrir': return json_(abrir_(req));
      case 'abrirInterno': return json_(abrirInterno_(sessao_(req.token), req));
      case 'verificarCpf': return json_(verificarCpf_(req.cpf));
      case 'definirSenha': return json_(definirSenha_(req.cpf, req.senha));
      case 'login': return json_(login_(req.cpf, req.senha));
      case 'listar': return json_(listar_(sessao_(req.token)));
      case 'historico': return json_(historico_(sessao_(req.token), req.protocolo));
      case 'atualizar': return json_(atualizar_(sessao_(req.token), req));
      case 'foto': return json_(foto_(sessao_(req.token), req.protocolo, req.indice));
      case 'marcarComprado': return json_(marcarComprado_(sessao_(req.token), req.ids));
      case 'removerMaterial': return json_(removerMaterial_(sessao_(req.token), req.id));
      case 'addAvulso': return json_(addAvulso_(sessao_(req.token), req));
      case 'sair': CacheService.getScriptCache().remove('s_' + req.token); return json_({ ok: true });
      default: return json_({ ok: false, erro: 'Ação desconhecida.' });
    }
  } catch (err) {
    if (err.sessao) return json_({ ok: false, sessaoExpirada: true, erro: 'Sessão expirada. Entre novamente.' });
    return json_({ ok: false, erro: err.message });
  }
}

/* ===================== PÚBLICO ===================== */

function opcoes_() {
  var destinos = linhasAtivas_(ABA.DEST).map(function (r) { return r[0]; });
  var cats = {};
  linhasAtivas_(ABA.CAT).forEach(function (r) {
    (cats[r[0]] = cats[r[0]] || []).push(r[1]);
  });
  return {
    ok: true,
    setores: linhasAtivas_(ABA.LOCAIS).map(function (r) { return r[0]; }),
    destinos: destinos,
    categorias: cats,
    urgencias: URGENCIAS,
    sla: sla_()
  };
}

function abrir_(r) {
  var nome = limpa_(r.nome, 80);
  if (!r.itens) return criarChamado_(r, nome, ORIGEM_PUBLICA, ' (solicitante)');
  if (!(r.itens instanceof Array) || !r.itens.length) throw new Error('Informe ao menos um problema.');
  if (r.itens.length > MAX_ITENS) throw new Error('Máximo de ' + MAX_ITENS + ' problemas por envio.');
  // valida tudo antes de gravar, para não registrar só parte do envio
  r.itens.forEach(function (it, i) {
    try { validarChamado_(dadosItem_(r, it), nome); }
    catch (e) { throw new Error('Problema ' + (i + 1) + ': ' + e.message); }
  });
  var prots = [], lote = '';
  r.itens.forEach(function (it) {
    var res = criarChamado_(dadosItem_(r, it), nome, ORIGEM_PUBLICA, ' (solicitante)', lote, r.itens.length > 1);
    if (!lote && r.itens.length > 1) lote = res.protocolo;
    prots.push(res.protocolo);
  });
  return { ok: true, protocolo: prots[0], protocolos: prots };
}

function dadosItem_(r, it) {
  return { local: r.local, detalheLocal: r.detalheLocal, destino: r.destino, setor: r.setor,
    categoria: it && it.categoria, urgencia: it && it.urgencia, descricao: it && it.descricao,
    fotos: it && it.fotos, foto: it && it.foto };
}

function validarChamado_(r, nome) {
  var local = limpa_(r.local, 60), destino = limpa_(r.destino, 60);
  var categoria = limpa_(r.categoria, 60), urgencia = limpa_(r.urgencia, 20), descricao = limpa_(r.descricao, 2000);
  if (!nome || nome.length < 3) throw new Error('Informe seu nome.');
  if (!local) throw new Error('Informe o local do problema.');
  if (!descricao || descricao.length < 10) throw new Error('Descreva o problema (mínimo 10 caracteres).');
  var op = opcoes_();
  if (op.setores.indexOf(local) < 0) throw new Error('Local inválido.');
  if (op.destinos.indexOf(destino) < 0) throw new Error('Área responsável inválida.');
  if ((op.categorias[destino] || []).indexOf(categoria) < 0) throw new Error('Categoria inválida.');
  if (URGENCIAS.indexOf(urgencia) < 0) throw new Error('Urgência inválida.');
}

/** Chamado aberto pelo próprio responsável, dentro da área restrita. */
function abrirInterno_(s, r) {
  if (!s.podeEditar || !s.area || s.area === '*') return { ok: false, erro: 'Seu perfil não pode abrir chamados por aqui.' };
  r.destino = s.area;
  return criarChamado_(r, s.nome, ORIGEM_INTERNA, ' (responsável)');
}

function criarChamado_(r, nome, origem, sufixoHist, lote, emLote) {
  var setor = limpa_(r.setor, 60);
  var local = limpa_(r.local, 60);
  var detalhe = limpa_(r.detalheLocal, 120);
  var destino = limpa_(r.destino, 60);
  var categoria = limpa_(r.categoria, 60);
  var urgencia = limpa_(r.urgencia, 20);
  var descricao = limpa_(r.descricao, 2000);

  if (!nome || nome.length < 3) throw new Error('Informe seu nome.');
  if (!local) throw new Error('Informe o local do problema.');
  if (!descricao || descricao.length < 10) throw new Error('Descreva o problema (mínimo 10 caracteres).');

  var op = opcoes_();
  if (op.setores.indexOf(local) < 0) throw new Error('Local inválido.');
  if (setor && op.setores.indexOf(setor) < 0) setor = '';
  if (op.destinos.indexOf(destino) < 0) throw new Error('Área responsável inválida.');
  if ((op.categorias[destino] || []).indexOf(categoria) < 0) throw new Error('Categoria inválida.');
  if (URGENCIAS.indexOf(urgencia) < 0) throw new Error('Urgência inválida.');

  var fotos = listaFotos_(r);
  if (fotos.length > MAX_FOTOS) throw new Error('Máximo de ' + MAX_FOTOS + ' fotos por chamado.');
  var fotoIds = fotos.map(salvarFoto_);
  var fotoId = fotoIds.join(',');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var protocolo = proximoProtocolo_(destino);
    var agora = new Date();
    var linha = {
      Protocolo: protocolo, DataAbertura: agora, Solicitante: nome, SetorSolicitante: setor,
      Local: local, DetalheLocal: detalhe, AreaDestino: destino, Categoria: categoria,
      Urgencia: urgencia, Descricao: descricao, FotoId: fotoId, Status: 'Aberto',
      DataInicio: '', DataResolucao: '', Resolucao: '', UltimaAtualizacao: agora, AtualizadoPor: nome,
      Origem: origem, PrazoDefinido: '', Lote: emLote ? (lote || protocolo) : ''
    };
    var shc = sh_(ABA.CHAMADOS);
    garantirCabecalho_(shc);
    shc.appendRow(COLS.map(function (c) { return linha[c]; }));
    registrarHist_(protocolo, nome + sufixoHist, '', 'Aberto', origem === ORIGEM_INTERNA ? 'Chamado aberto pelo responsável' : 'Chamado aberto');
    if (fotoIds.length) {
      fotoIds.forEach(function (id, i) {
        try { DriveApp.getFileById(id).setName(protocolo + (fotoIds.length > 1 ? '-' + (i + 1) : '') + '.jpg'); } catch (e) {}
      });
    }
    return { ok: true, protocolo: protocolo };
  } finally {
    lock.releaseLock();
  }
}

function garantirCabecalho_(sh) {
  var atual = sh.getRange(1, 1, 1, COLS.length).getValues()[0];
  for (var i = 0; i < COLS.length; i++) {
    if (atual[i] !== COLS[i]) {
      sh.getRange(1, i + 1).setValue(COLS[i]).setFontWeight('bold').setBackground('#c8102e').setFontColor('#ffffff');
    }
  }
}

function consultar_(protocolo) {
  var p = String(protocolo || '').trim().toUpperCase();
  if (!p) return { ok: false, erro: 'Informe o protocolo.' };
  var achado = buscar_(p);
  if (!achado) return { ok: false, erro: 'Protocolo não encontrado. Confira o número informado.' };
  var c = achado.obj;
  var hist = historicoBruto_(p).map(function (h) {
    return { dataHora: iso_(h.DataHora), status: h.StatusNovo };
  });
  return {
    ok: true,
    chamado: {
      protocolo: c.Protocolo, dataAbertura: iso_(c.DataAbertura), local: c.Local,
      detalheLocal: c.DetalheLocal, areaDestino: c.AreaDestino, categoria: c.Categoria,
      urgencia: c.Urgencia, descricao: c.Descricao, status: c.Status,
      dataResolucao: iso_(c.DataResolucao), resolucao: c.Resolucao,
      prazoDefinido: iso_(c.PrazoDefinido)
    },
    historico: hist
  };
}

function listaFotos_(r) {
  var l = (r.fotos instanceof Array) ? r.fotos : (r.foto ? [r.foto] : []);
  return l.filter(function (f) { return f && f.b64; });
}

function idsFotos_(c) { return String(c.FotoId || '').split(',').filter(function (x) { return x; }); }

function salvarFoto_(f) {
  var mime = String(f.mime || 'image/jpeg');
  if (!/^image\/(jpeg|png|webp)$/.test(mime)) throw new Error('Formato de foto não suportado.');
  var bytes = Utilities.base64Decode(String(f.b64));
  if (bytes.length > MAX_FOTO_BYTES) throw new Error('Foto muito grande.');
  var blob = Utilities.newBlob(bytes, mime, 'foto.jpg');
  return pastaFotos_().createFile(blob).getId(); // arquivo privado, herda permissões da pasta
}

/* ===================== AUTENTICAÇÃO ===================== */

function verificarCpf_(cpf) {
  var u = usuario_(cpf);
  if (!u) return { ok: false, erro: 'CPF sem acesso ao sistema.' };
  if (bloqueado_(u.cpf)) return { ok: false, erro: 'Acesso bloqueado por tentativas incorretas. Aguarde 15 minutos.' };
  return { ok: true, nome: u.nome, temSenha: !!u.hash };
}

function definirSenha_(cpf, senha) {
  var u = usuario_(cpf);
  if (!u) return { ok: false, erro: 'CPF sem acesso ao sistema.' };
  if (u.hash) return { ok: false, erro: 'Senha já definida. Use a tela de login.' };
  if (!/^\d{4}$/.test(String(senha || ''))) return { ok: false, erro: 'A senha deve ter 4 dígitos numéricos.' };
  var salt = Utilities.getUuid();
  sh_(ABA.USU).getRange(u.linha, 5, 1, 2).setValues([[hash_(senha, salt), salt]]);
  return { ok: true, token: criarSessao_(u), usuario: publico_(u) };
}

function login_(cpf, senha) {
  var u = usuario_(cpf);
  if (!u) return { ok: false, erro: 'CPF sem acesso ao sistema.' };
  if (bloqueado_(u.cpf)) return { ok: false, erro: 'Acesso bloqueado por tentativas incorretas. Aguarde 15 minutos.' };
  if (!u.hash) return { ok: false, primeiroAcesso: true, erro: 'Defina sua senha no primeiro acesso.' };
  if (hash_(String(senha || ''), u.salt) !== u.hash) {
    var rest = registrarFalha_(u.cpf);
    return { ok: false, erro: rest > 0 ? 'Senha incorreta. Restam ' + rest + ' tentativa(s).' : 'Acesso bloqueado por 15 minutos.' };
  }
  CacheService.getScriptCache().remove('f_' + u.cpf);
  return { ok: true, token: criarSessao_(u), usuario: publico_(u) };
}

function usuario_(cpf) {
  var alvo = soDigitos_(cpf);
  if (alvo.length !== 11) return null;
  var dados = sh_(ABA.USU).getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    var r = dados[i];
    if (soDigitos_(r[0]).padStart(11, '0') === alvo && String(r[6]).toLowerCase() !== 'não' && String(r[6]).toLowerCase() !== 'nao') {
      return { linha: i + 1, cpf: alvo, nome: r[1], perfil: String(r[2]).toLowerCase(), area: r[3], hash: r[4], salt: r[5] };
    }
  }
  return null;
}

function publico_(u) {
  return { nome: u.nome, perfil: u.perfil, area: u.area, podeEditar: u.perfil === 'gestor' };
}

function criarSessao_(u) {
  var token = Utilities.getUuid();
  CacheService.getScriptCache().put('s_' + token, JSON.stringify(publico_(u)), SESSAO_SEG);
  return token;
}

function sessao_(token) {
  var raw = token ? CacheService.getScriptCache().get('s_' + token) : null;
  if (!raw) { var e = new Error('Sessão expirada.'); e.sessao = true; throw e; }
  return JSON.parse(raw);
}

function hash_(senha, salt) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + senha, Utilities.Charset.UTF_8);
  return d.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function bloqueado_(cpf) {
  return Number(CacheService.getScriptCache().get('f_' + cpf) || 0) >= MAX_TENTATIVAS;
}

function registrarFalha_(cpf) {
  var c = CacheService.getScriptCache();
  var n = Number(c.get('f_' + cpf) || 0) + 1;
  c.put('f_' + cpf, String(n), BLOQUEIO_SEG);
  return MAX_TENTATIVAS - n;
}

/* ===================== ÁREA RESTRITA ===================== */

function listar_(s) {
  var dados = sh_(ABA.CHAMADOS).getDataRange().getValues();
  var lista = [];
  for (var i = 1; i < dados.length; i++) {
    var c = obj_(dados[i]);
    if (!c.Protocolo) continue;
    if (s.area !== '*' && c.AreaDestino !== s.area) continue;
    lista.push(saida_(c));
  }
  var visiveis = {};
  lista.forEach(function (c) { visiveis[c.protocolo] = true; });
  var mats = materiaisBrutos_().filter(function (m) { return (visiveis[m.Protocolo] || m.Protocolo === AVULSO) && m.Status !== MAT_REMOVIDO; }).map(saidaMat_);
  return { ok: true, usuario: s, chamados: lista, materiais: mats, sla: sla_(), status: STATUS, urgencias: URGENCIAS };
}

function historico_(s, protocolo) {
  var achado = buscar_(String(protocolo || '').toUpperCase());
  if (!achado || (s.area !== '*' && achado.obj.AreaDestino !== s.area)) return { ok: false, erro: 'Chamado não encontrado.' };
  return {
    ok: true,
    historico: historicoBruto_(achado.obj.Protocolo).map(function (h) {
      return { dataHora: iso_(h.DataHora), usuario: h.Usuario, de: h.StatusAnterior, para: h.StatusNovo, comentario: h.Comentario };
    })
  };
}

function atualizar_(s, r) {
  if (!s.podeEditar) return { ok: false, erro: 'Seu perfil permite apenas visualização.' };
  var novo = String(r.status || '');
  var coment = limpa_(r.comentario, 2000);
  if (STATUS.indexOf(novo) < 0) return { ok: false, erro: 'Status inválido.' };
  var novaUrg = r.urgencia ? String(r.urgencia) : '';
  if (novaUrg && URGENCIAS.indexOf(novaUrg) < 0) return { ok: false, erro: 'Urgência inválida.' };
  var novoPrazo = null;
  if (r.prazo) {
    var m = String(r.prazo).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return { ok: false, erro: 'Data de prazo inválida.' };
    novoPrazo = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 23, 59, 59);
  }
  if (novo === 'Resolvido' && coment.length < 5) return { ok: false, erro: 'Descreva o que foi feito para resolver.' };
  if (novo === 'Cancelado' && coment.length < 5) return { ok: false, erro: 'Informe o motivo do cancelamento.' };
  var novosMat = [];
  if (r.materiais && r.materiais.length) {
    if (r.materiais.length > MAX_MATERIAIS) return { ok: false, erro: 'Máximo de ' + MAX_MATERIAIS + ' itens por atualização.' };
    for (var mi = 0; mi < r.materiais.length; mi++) {
      var it = r.materiais[mi] || {};
      var nomeIt = limpa_(it.item, 80), un = limpa_(it.unidade, 12) || 'un';
      var qtd = Number(String(it.quantidade).replace(',', '.'));
      if (nomeIt.length < 2) return { ok: false, erro: 'Item ' + (mi + 1) + ': informe a descrição do material.' };
      if (!(qtd > 0) || qtd > 99999) return { ok: false, erro: 'Item ' + (mi + 1) + ': quantidade inválida.' };
      novosMat.push({ item: nomeIt, qtd: qtd, un: un });
    }
  }
  if (novo === 'Aguardando material/terceiro' && coment.length < 5 && !novosMat.length) return { ok: false, erro: 'Liste os materiais a comprar ou informe o que está sendo aguardado.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var achado = buscar_(String(r.protocolo || '').toUpperCase());
    if (!achado || (s.area !== '*' && achado.obj.AreaDestino !== s.area)) return { ok: false, erro: 'Chamado não encontrado.' };
    var c = achado.obj;
    var anterior = c.Status;
    var notas = [];
    if (novaUrg && novaUrg !== c.Urgencia) {
      notas.push('Urgência: ' + c.Urgencia + ' → ' + novaUrg);
      c.Urgencia = novaUrg;
    }
    if (novoPrazo) {
      var abertura = new Date(c.DataAbertura); abertura.setHours(0, 0, 0, 0);
      if (novoPrazo < abertura) return { ok: false, erro: 'O prazo não pode ser anterior à abertura do chamado.' };
      var antigo = c.PrazoDefinido instanceof Date ? c.PrazoDefinido : (c.PrazoDefinido ? new Date(c.PrazoDefinido) : null);
      if (!antigo || antigo.getTime() !== novoPrazo.getTime()) {
        if (antigo && coment.length < 5) return { ok: false, erro: 'Informe no comentário o motivo da alteração da previsão.' };
        notas.push(antigo ? 'Previsão alterada: ' + dataBr_(antigo) + ' → ' + dataBr_(novoPrazo) : 'Previsão definida: ' + dataBr_(novoPrazo));
        c.PrazoDefinido = novoPrazo;
      }
    }
    if (novosMat.length) {
      var shm = matSheet_(), agoraM = new Date();
      novosMat.forEach(function (m) {
        shm.appendRow(['M' + Utilities.getUuid().replace(/-/g, '').slice(0, 10), c.Protocolo, m.item, m.qtd, m.un, MAT_PENDENTE, agoraM, s.nome, '', '', '']);
      });
      notas.push('Materiais a comprar: ' + novosMat.map(function (m) { return m.item + ' (' + fmtQtd_(m.qtd) + ' ' + m.un + ')'; }).join(', '));
    }
    if (anterior === novo && !coment && !notas.length) return { ok: false, erro: 'Nada a atualizar.' };

    var agora = new Date();
    if (novo !== 'Aberto' && novo !== 'Cancelado' && !c.DataInicio) c.DataInicio = agora;
    if (novo === 'Resolvido' || novo === 'Cancelado') {
      c.DataResolucao = agora;
      c.Resolucao = coment;
    } else if (anterior === 'Resolvido' || anterior === 'Cancelado') {
      c.DataResolucao = '';   // reabertura
      c.Resolucao = '';
    }
    c.Status = novo;
    c.UltimaAtualizacao = agora;
    c.AtualizadoPor = s.nome;

    var shc = sh_(ABA.CHAMADOS);
    garantirCabecalho_(shc);
    shc.getRange(achado.linha, 1, 1, COLS.length).setValues([COLS.map(function (k) { return c[k] === undefined ? '' : c[k]; })]);
    registrarHist_(c.Protocolo, s.nome, anterior === novo ? '' : anterior, novo, notas.concat(coment ? [coment] : []).join(' · '));
    return { ok: true, chamado: saida_(c) };
  } finally {
    lock.releaseLock();
  }
}

/* ===================== MATERIAIS ===================== */

function matSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(ABA.MAT);
  if (!sh) sh = criarAba_(ss, ABA.MAT, COLS_MAT, []);
  if (sh.getRange(1, COLS_MAT.length).getValue() !== COLS_MAT[COLS_MAT.length - 1]) {
    sh.getRange(1, COLS_MAT.length).setValue(COLS_MAT[COLS_MAT.length - 1]).setFontWeight('bold').setBackground('#c8102e').setFontColor('#ffffff');
  }
  return sh;
}

function materiaisBrutos_() {
  var dados = matSheet_().getDataRange().getValues();
  var out = [];
  for (var i = 1; i < dados.length; i++) {
    if (!dados[i][0]) continue;
    var m = { _linha: i + 1 };
    COLS_MAT.forEach(function (k, j) { m[k] = dados[i][j]; });
    out.push(m);
  }
  return out;
}

function saidaMat_(m) {
  return { id: String(m.Id), protocolo: m.Protocolo, item: m.Item, quantidade: Number(m.Quantidade) || 0,
    unidade: m.Unidade, status: m.Status, dataRegistro: iso_(m.DataRegistro), dataCompra: iso_(m.DataCompra),
    motivo: m.Motivo || '', registradoPor: m.RegistradoPor || '' };
}

function fmtQtd_(q) { return String(Math.round(q * 100) / 100).replace('.', ','); }

function podeVerProtocolo_(s, protocolo) {
  if (s.area === '*' || protocolo === AVULSO) return true;
  var a = buscar_(String(protocolo || '').toUpperCase());
  return !!(a && a.obj.AreaDestino === s.area);
}

function marcarComprado_(s, ids) {
  if (!s.podeEditar) return { ok: false, erro: 'Seu perfil permite apenas visualização.' };
  if (!(ids instanceof Array) || !ids.length) return { ok: false, erro: 'Selecione ao menos um item.' };
  var alvo = {};
  ids.forEach(function (id) { alvo[String(id)] = true; });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = matSheet_(), agora = new Date(), porProt = {}, n = 0;
    materiaisBrutos_().forEach(function (m) {
      if (!alvo[String(m.Id)] || m.Status !== MAT_PENDENTE) return;
      if (!podeVerProtocolo_(s, m.Protocolo)) return;
      sh.getRange(m._linha, 6).setValue(MAT_COMPRADO);
      sh.getRange(m._linha, 9, 1, 2).setValues([[agora, s.nome]]);
      (porProt[m.Protocolo] = porProt[m.Protocolo] || []).push(m.Item + ' (' + fmtQtd_(Number(m.Quantidade)) + ' ' + m.Unidade + ')');
      n++;
    });
    Object.keys(porProt).forEach(function (p) {
      if (p === AVULSO) return;
      var c = buscar_(p);
      registrarHist_(p, s.nome, '', c ? c.obj.Status : '', 'Materiais comprados: ' + porProt[p].join(', '));
    });
    return { ok: true, marcados: n };
  } finally {
    lock.releaseLock();
  }
}

/** Item de compra sem chamado (ex.: reposição de estoque). Motivo obrigatório. */
function addAvulso_(s, r) {
  if (!s.podeEditar) return { ok: false, erro: 'Seu perfil permite apenas visualização.' };
  var item = limpa_(r.item, 80), un = limpa_(r.unidade, 12) || 'un', motivo = limpa_(r.motivo, 200);
  var qtd = Number(String(r.quantidade).replace(',', '.'));
  if (item.length < 2) return { ok: false, erro: 'Informe a descrição do material.' };
  if (!(qtd > 0) || qtd > 99999) return { ok: false, erro: 'Quantidade inválida.' };
  if (motivo.length < 5) return { ok: false, erro: 'Informe o motivo da compra (ex.: reposição de estoque).' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var id = 'M' + Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    matSheet_().appendRow([id, AVULSO, item, qtd, un, MAT_PENDENTE, new Date(), s.nome, '', '', motivo]);
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

function removerMaterial_(s, id) {
  if (!s.podeEditar) return { ok: false, erro: 'Seu perfil permite apenas visualização.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var m = materiaisBrutos_().filter(function (x) { return String(x.Id) === String(id); })[0];
    if (!m || !podeVerProtocolo_(s, m.Protocolo)) return { ok: false, erro: 'Item não encontrado.' };
    if (m.Status !== MAT_PENDENTE) return { ok: false, erro: 'Só é possível remover itens ainda não comprados.' };
    matSheet_().getRange(m._linha, 6).setValue(MAT_REMOVIDO);
    if (m.Protocolo === AVULSO) return { ok: true };
    var c = buscar_(m.Protocolo);
    registrarHist_(m.Protocolo, s.nome, '', c ? c.obj.Status : '', 'Material removido da lista: ' + m.Item);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function foto_(s, protocolo, indice) {
  var achado = buscar_(String(protocolo || '').toUpperCase());
  var ids = achado ? idsFotos_(achado.obj) : [];
  var idx = Number(indice) || 0;
  if (!ids[idx]) return { ok: false, erro: 'Sem foto.' };
  if (s.area !== '*' && achado.obj.AreaDestino !== s.area) return { ok: false, erro: 'Sem acesso.' };
  var blob = DriveApp.getFileById(ids[idx]).getBlob();
  return { ok: true, mime: blob.getContentType(), b64: Utilities.base64Encode(blob.getBytes()) };
}

/* ===================== AUXILIARES ===================== */

function proximoProtocolo_(destino) {
  var prefixo = 'CH';
  linhasAtivas_(ABA.DEST).forEach(function (r) { if (r[0] === destino) prefixo = String(r[1] || 'CH').toUpperCase(); });
  var ano = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy');
  var base = prefixo + '-' + ano + '-';
  var sh = sh_(ABA.CHAMADOS);
  var max = 0;
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
      var p = String(r[0]);
      if (p.indexOf(base) === 0) max = Math.max(max, Number(p.slice(base.length)) || 0);
    });
  }
  return base + ('000' + (max + 1)).slice(-4);
}

function buscar_(protocolo) {
  var dados = sh_(ABA.CHAMADOS).getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][0]).toUpperCase() === protocolo) return { linha: i + 1, obj: obj_(dados[i]) };
  }
  return null;
}

function historicoBruto_(protocolo) {
  var dados = sh_(ABA.HIST).getDataRange().getValues();
  var out = [];
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][0]).toUpperCase() !== protocolo) continue;
    var h = {};
    COLS_HIST.forEach(function (k, j) { h[k] = dados[i][j]; });
    out.push(h);
  }
  return out;
}

function registrarHist_(protocolo, usuario, de, para, coment) {
  sh_(ABA.HIST).appendRow([protocolo, new Date(), usuario, de, para, coment || '']);
}

function saida_(c) {
  return {
    protocolo: c.Protocolo, dataAbertura: iso_(c.DataAbertura), solicitante: c.Solicitante,
    setorSolicitante: c.SetorSolicitante, local: c.Local, detalheLocal: c.DetalheLocal,
    areaDestino: c.AreaDestino, categoria: c.Categoria, urgencia: c.Urgencia,
    descricao: c.Descricao, temFoto: !!c.FotoId, nFotos: idsFotos_(c).length, status: c.Status, dataInicio: iso_(c.DataInicio),
    dataResolucao: iso_(c.DataResolucao), resolucao: c.Resolucao,
    ultimaAtualizacao: iso_(c.UltimaAtualizacao), atualizadoPor: c.AtualizadoPor,
    origem: c.Origem || ORIGEM_PUBLICA,
    prazoDefinido: iso_(c.PrazoDefinido), lote: c.Lote || ''
  };
}

function obj_(linha) {
  var o = {};
  COLS.forEach(function (k, j) { o[k] = linha[j]; });
  return o;
}

function sla_() {
  var out = { 'Crítica': 24, 'Alta': 72, 'Normal': 168 };
  var dados = sh_(ABA.CFG).getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    var v = Number(dados[i][1]);
    if (!v) continue;
    if (dados[i][0] === 'SLA_Critica_h') out['Crítica'] = v;
    if (dados[i][0] === 'SLA_Alta_h') out['Alta'] = v;
    if (dados[i][0] === 'SLA_Normal_h') out['Normal'] = v;
  }
  return out;
}

function linhasAtivas_(aba) {
  var dados = sh_(aba).getDataRange().getValues().slice(1);
  return dados.filter(function (r) {
    var ativo = String(r[r.length - 1]).toLowerCase();
    return r[0] !== '' && ativo !== 'não' && ativo !== 'nao';
  });
}

function sh_(nome) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nome);
  if (!sh) throw new Error('Aba "' + nome + '" não encontrada. Execute setup().');
  return sh;
}

function limpa_(v, max) {
  var s = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // impede fórmula injetada na planilha
  return s;
}

function dataBr_(d) { return Utilities.formatDate(d, 'America/Sao_Paulo', 'dd/MM/yyyy'); }

function soDigitos_(v) { return String(v == null ? '' : v).replace(/\D/g, ''); }

function iso_(d) { return d instanceof Date ? d.toISOString() : (d ? String(d) : ''); }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

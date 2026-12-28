/**
 * BASE COMUM ESCOLAR — PORTAL DE MÓDULOS
 * Backend Apps Script — Passo 4 (base v0.3) — inclui os passos 1 a 3
 * Passo 4: importador da semente 2026 para uso em 2027
 * (backup da escola + sistema acadêmico estadual (2º semestre), com prévia e checkboxes).
 *
 * Cole este arquivo inteiro no arquivo de script (Code.gs) do projeto
 * Apps Script VINCULADO à planilha "Base Comum Escolar — Portal de Módulos".
 * O HTML vai em um arquivo HTML chamado exatamente: Portal
 *
 * Segurança deste passo:
 * - Login próprio do portal, senha guardada só como hash com salt.
 * - Nenhuma ação de dados funciona sem token de sessão válido.
 * - A camada restrita de Apoio_Estudante (atipia, laudo, CIDs) NUNCA é
 *   enviada ao navegador neste passo. O portal só conta atendimentos
 *   operacionais (sala especial, individualizado, adaptações).
 */

var PORTAL_VERSAO = 'passo4-ajuste2-v0.3';
var ABAS = [
  'Instrucoes', 'Configuracao', 'Anos_Letivos', 'Periodos_Letivos',
  'Calendario_Letivo', 'Turnos_Horarios', 'Pessoas', 'Papeis', 'Turmas',
  'Disciplinas', 'Matriculas', 'Salas_Ambientes', 'Oferta_Curricular',
  'Habilitacoes_Docentes', 'Matriz_Alocacao', 'Horario_Aulas',
  'Apoio_Estudante', 'Usuarios_Acesso', 'Listas_Validacao',
  'Registro_Alteracoes'
];
var PERFIS_ADMIN = ['GESTAO', 'COORDENACAO'];
var PERFIS_SECRETARIA = ['GESTAO', 'COORDENACAO', 'SECRETARIA'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Portal')
    .setTitle('Base Comum Escolar — Portal de Módulos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------------- utilidades de planilha ---------------- */

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function aba_(nome) {
  var sh = ss_().getSheetByName(nome);
  if (!sh) throw new Error('Aba não encontrada na base: ' + nome);
  return sh;
}

function texto_(v) {
  if (v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(v).trim();
}

function lerObjetos_(nomeAba) {
  var valores = aba_(nomeAba).getDataRange().getValues();
  if (!valores.length) return { cabecalhos: [], linhas: [] };
  var cab = valores[0].map(texto_);
  var linhas = [];
  for (var i = 1; i < valores.length; i++) {
    var obj = { _linha: i + 1 };
    var vazia = true;
    for (var j = 0; j < cab.length; j++) {
      obj[cab[j]] = texto_(valores[i][j]);
      if (obj[cab[j]]) vazia = false;
    }
    if (!vazia) linhas.push(obj);
  }
  return { cabecalhos: cab, linhas: linhas };
}

function acrescentar_(nomeAba, objeto) {
  var sh = aba_(nomeAba);
  var cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(texto_);
  var linha = cab.map(function (c) {
    return objeto.hasOwnProperty(c) ? objeto[c] : '';
  });
  sh.appendRow(linha);
  return sh.getLastRow();
}

function config_() {
  var dados = lerObjetos_('Configuracao').linhas;
  var cfg = {};
  dados.forEach(function (r) { if (r.chave) cfg[r.chave] = r.valor || ''; });
  return cfg;
}

function gravarConfig_(chave, valor) {
  var sh = aba_('Configuracao');
  var valores = sh.getDataRange().getValues();
  for (var i = 1; i < valores.length; i++) {
    if (texto_(valores[i][0]) === chave) {
      sh.getRange(i + 1, 2).setValue(valor);
      return;
    }
  }
  sh.appendRow([chave, valor, '']);
}

function novoId_(prefixo) {
  return prefixo + '_' + Date.now().toString(36).toUpperCase() + '_' +
    Math.floor(Math.random() * 1296).toString(36).toUpperCase();
}

function agora_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(),
    'yyyy-MM-dd HH:mm:ss');
}

function auditar_(usuario, acao, aba, idAfetado, detalhes) {
  try {
    acrescentar_('Registro_Alteracoes', {
      id_registro: novoId_('REG'),
      data_hora: agora_(),
      id_usuario: usuario ? usuario.id_usuario : '',
      acao: acao,
      aba: aba,
      id_registro_afetado: idAfetado || '',
      detalhes: detalhes || ''
    });
  } catch (e) { /* auditoria nunca derruba a ação principal */ }
}

function comTrava_(fn) {
  var trava = LockService.getScriptLock();
  trava.waitLock(20000);
  try { return fn(); } finally { trava.releaseLock(); }
}

function limpar_(v, max) {
  return texto_(v).slice(0, max || 300);
}

/* ---------------- senha e sessão ---------------- */

function hashSenha_(senha, salt) {
  var atual = salt + '::' + senha;
  for (var i = 0; i < 1000; i++) {
    var bytes = Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256, atual, Utilities.Charset.UTF_8);
    atual = bytes.map(function (b) {
      var h = (b < 0 ? b + 256 : b).toString(16);
      return h.length === 1 ? '0' + h : h;
    }).join('');
  }
  return atual;
}

function criarHash_(senha) {
  var salt = Utilities.getUuid().replace(/-/g, '');
  return salt + '$' + hashSenha_(senha, salt);
}

function conferirSenha_(senha, guardado) {
  var partes = String(guardado || '').split('$');
  if (partes.length !== 2) return false;
  return hashSenha_(senha, partes[0]) === partes[1];
}

function abrirSessao_(usuario) {
  var token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('sessao_' + token, JSON.stringify({
    id_usuario: usuario.id_usuario,
    id_pessoa: usuario.id_pessoa || '',
    login: usuario.login,
    perfil_acesso: usuario.perfil_acesso,
    nome: usuario.nome || usuario.login
  }), 21600); // 6 horas
  return token;
}

function exigirUsuario_(token, perfis) {
  if (!token) throw new Error('Sessão expirada. Entre novamente.');
  var bruto = CacheService.getScriptCache().get('sessao_' + token);
  if (!bruto) throw new Error('Sessão expirada. Entre novamente.');
  var usuario = JSON.parse(bruto);
  if (perfis && perfis.indexOf(usuario.perfil_acesso) === -1) {
    throw new Error('Seu perfil (' + usuario.perfil_acesso +
      ') não tem acesso a esta ação.');
  }
  return usuario;
}

/* ---------------- ações públicas mínimas ---------------- */

function portalStatus() {
  var cfg = config_();
  var usuarios = lerObjetos_('Usuarios_Acesso').linhas;
  return {
    ok: true,
    versao: PORTAL_VERSAO,
    versaoBase: cfg.versao_base || '',
    nomeEscola: cfg.nome_escola || '',
    instalacaoConcluida: cfg.instalacao_concluida === 'SIM',
    temUsuarios: usuarios.length > 0
  };
}

function configurarPrimeiroAdmin(dados) {
  dados = dados || {};
  return comTrava_(function () {
    if (lerObjetos_('Usuarios_Acesso').linhas.length > 0) {
      throw new Error('O portal já tem usuário. Use a tela de entrada.');
    }
    var nome = limpar_(dados.nome, 160);
    var login = limpar_(dados.login, 80).toLowerCase();
    var senha = String(dados.senha || '');
    if (!nome) throw new Error('Informe o nome do administrador.');
    if (!/^[a-z0-9._@-]{3,80}$/.test(login)) {
      throw new Error('Login inválido. Use letras, números, ponto, hífen ou e-mail.');
    }
    if (senha.length < 8) throw new Error('A senha precisa ter pelo menos 8 caracteres.');

    var idPessoa = novoId_('PES');
    acrescentar_('Pessoas', {
      id_pessoa: idPessoa, nome_completo: nome, status: 'ATIVA',
      observacoes: 'Administrador inicial do portal',
      criado_em: agora_(), atualizado_em: agora_()
    });
    acrescentar_('Papeis', {
      id_papel: novoId_('PAP'), id_pessoa: idPessoa, papel: 'GESTAO',
      data_inicio: agora_().slice(0, 10), status: 'ATIVO',
      observacoes: 'Administrador inicial do portal'
    });
    var usuario = {
      id_usuario: novoId_('USR'), id_pessoa: idPessoa, login: login,
      perfil_acesso: 'GESTAO', senha_hash: criarHash_(senha),
      status: 'ATIVO', criado_em: agora_(), atualizado_em: agora_()
    };
    acrescentar_('Usuarios_Acesso', usuario);

    gravarConfig_('nome_escola', limpar_(dados.nomeEscola, 200));
    gravarConfig_('subtitulo_escola', limpar_(dados.subtitulo, 200));
    gravarConfig_('municipio', limpar_(dados.municipio, 120));
    gravarConfig_('uf', limpar_(dados.uf, 2).toUpperCase());
    gravarConfig_('ano_letivo_ativo', limpar_(dados.anoLetivo, 4));
    gravarConfig_('instalacao_concluida', 'SIM');
    gravarConfig_('modo_instalacao', 'zero');

    var sessao = { id_usuario: usuario.id_usuario, id_pessoa: idPessoa,
      login: login, perfil_acesso: 'GESTAO', nome: nome };
    auditar_(sessao, 'CONFIGURAR_ADMIN', 'Usuarios_Acesso', usuario.id_usuario,
      'Administrador inicial criado');
    return { ok: true, token: abrirSessao_(sessao), usuario: sessao };
  });
}

function entrar(login, senha) {
  login = limpar_(login, 80).toLowerCase();
  var usuarios = lerObjetos_('Usuarios_Acesso').linhas;
  var achado = null;
  usuarios.forEach(function (u) {
    if (String(u.login).toLowerCase() === login) achado = u;
  });
  if (!achado || !conferirSenha_(String(senha || ''), achado.senha_hash)) {
    throw new Error('Login ou senha não conferem.');
  }
  if (achado.status && achado.status !== 'ATIVO') {
    throw new Error('Usuário inativo. Procure a coordenação.');
  }
  var pessoas = lerObjetos_('Pessoas').linhas;
  var nome = achado.login;
  pessoas.forEach(function (p) {
    if (p.id_pessoa === achado.id_pessoa && p.nome_completo) nome = p.nome_completo;
  });
  var sessao = { id_usuario: achado.id_usuario, id_pessoa: achado.id_pessoa,
    login: achado.login, perfil_acesso: achado.perfil_acesso, nome: nome };
  auditar_(sessao, 'ENTRAR', 'Usuarios_Acesso', achado.id_usuario, 'Entrada no portal');
  return { ok: true, token: abrirSessao_(sessao), usuario: sessao };
}

function sair(token) {
  if (token) CacheService.getScriptCache().remove('sessao_' + token);
  return { ok: true };
}

/* ---------------- painel ---------------- */

function contar_(linhas, filtro) {
  return linhas.filter(filtro || function () { return true; }).length;
}
function ativo_(r) {
  return !r.status || ['ATIVO', 'ATIVA', 'CURSANDO'].indexOf(r.status) !== -1;
}
function sim_(v) { return String(v || '').toUpperCase() === 'SIM'; }

function obterPainel(token) {
  var usuario = exigirUsuario_(token);
  var cfg = config_();
  var pessoas = lerObjetos_('Pessoas').linhas;
  var papeis = lerObjetos_('Papeis').linhas.filter(ativo_);
  var turmas = lerObjetos_('Turmas').linhas.filter(ativo_);
  var disciplinas = lerObjetos_('Disciplinas').linhas.filter(ativo_);
  var matriculas = lerObjetos_('Matriculas').linhas;
  var salas = lerObjetos_('Salas_Ambientes').linhas.filter(ativo_);
  var matriz = lerObjetos_('Matriz_Alocacao').linhas.filter(ativo_);
  var horario = lerObjetos_('Horario_Aulas').linhas.filter(ativo_);
  var apoio = lerObjetos_('Apoio_Estudante').linhas.filter(ativo_);

  var faltando = ABAS.filter(function (nome) {
    return !ss_().getSheetByName(nome);
  });

  return {
    ok: true,
    versao: PORTAL_VERSAO,
    usuario: usuario,
    escola: {
      nome: cfg.nome_escola || '', subtitulo: cfg.subtitulo_escola || '',
      municipio: cfg.municipio || '', uf: cfg.uf || '',
      anoLetivoAtivo: cfg.ano_letivo_ativo || '',
      versaoBase: cfg.versao_base || ''
    },
    contagens: {
      pessoas: pessoas.length,
      estudantes: contar_(papeis, function (p) { return p.papel === 'ESTUDANTE'; }),
      professores: contar_(papeis, function (p) {
        return p.papel === 'PROFESSOR' || p.papel === 'PROFESSOR_ESPECIALISTA_AEE';
      }),
      matriculasAtivas: contar_(matriculas, function (m) { return m.situacao === 'CURSANDO'; }),
      turmas: turmas.length,
      disciplinas: disciplinas.length,
      salas: salas.length,
      salasEducacaoEspecial: contar_(salas, function (s) {
        return sim_(s.uso_educacao_especial) ||
          ['SALA_EDUCACAO_ESPECIAL', 'SALA_RECURSO_AEE',
           'SALA_ATENDIMENTO_INDIVIDUALIZADO'].indexOf(s.tipo_ambiente) !== -1;
      }),
      alocacoesMatriz: matriz.length,
      aulasHorario: horario.length
    },
    // Somente contagens operacionais. Nenhum campo restrito sai daqui.
    apoioOperacional: {
      registrosAtivos: apoio.length,
      salaEducacaoEspecial: contar_(apoio, function (a) {
        return sim_(a.atendimento_sala_educacao_especial);
      }),
      atendimentoIndividualizado: contar_(apoio, function (a) {
        return sim_(a.atendimento_individualizado);
      }),
      comAcompanhante: contar_(apoio, function (a) { return sim_(a.acompanhante); }),
      provaAdaptada: contar_(apoio, function (a) { return sim_(a.prova_adaptada); }),
      tempoExtra: contar_(apoio, function (a) {
        return Number(a.tempo_extra_pct || 0) > 0;
      })
    },
    saudeBase: {
      abasEsperadas: ABAS.length,
      abasFaltando: faltando
    }
  };
}

/* ---------------- cadastros básicos (leitura) ---------------- */

var ENTIDADES = {
  turmas: {
    aba: 'Turmas', perfis: null,
    campos: ['id_turma', 'ano_letivo', 'nome_turma', 'etapa', 'serie_ano',
      'turno', 'tipo_turma', 'status']
  },
  disciplinas: {
    aba: 'Disciplinas', perfis: null,
    campos: ['id_disciplina', 'nome_disciplina', 'sigla', 'area_conhecimento',
      'etapa', 'tipo_disciplina', 'status']
  },
  salas: {
    aba: 'Salas_Ambientes', perfis: null,
    campos: ['id_sala', 'nome_sala', 'tipo_ambiente', 'capacidade',
      'uso_educacao_especial', 'capacidade_atendimento_nee', 'localizacao',
      'status']
  },
  pessoas: {
    aba: 'Pessoas', perfis: PERFIS_SECRETARIA,
    campos: ['id_pessoa', 'nome_completo', 'nome_social',
      'email_institucional', 'status']
  }
};

function listarBase(token, entidade, busca, limite) {
  var def = ENTIDADES[entidade];
  if (!def) throw new Error('Cadastro desconhecido: ' + entidade);
  exigirUsuario_(token, def.perfis);
  var termo = limpar_(busca, 120).toLowerCase();
  var max = Math.min(Math.max(Number(limite || 100), 1), 500);
  var todos = lerObjetos_(def.aba).linhas.map(function (r) {
    var item = {};
    def.campos.forEach(function (c) { item[c] = r[c] || ''; });
    return item;
  });
  var filtrados = termo ? todos.filter(function (item) {
    return def.campos.some(function (c) {
      return String(item[c]).toLowerCase().indexOf(termo) !== -1;
    });
  }) : todos;
  return {
    ok: true, entidade: entidade, total: filtrados.length,
    mostrando: Math.min(filtrados.length, max),
    itens: filtrados.slice(0, max)
  };
}

/* ---------------- cadastros básicos (escrita) ---------------- */

function criarCadastro(token, entidade, dados) {
  var usuario = exigirUsuario_(token, PERFIS_SECRETARIA);
  dados = dados || {};
  return comTrava_(function () {
    var cfg = config_();
    var objeto, aba, id, chaveDuplicada;

    if (entidade === 'turmas') {
      var nomeTurma = limpar_(dados.nome_turma, 80);
      if (!nomeTurma) throw new Error('Informe o nome da turma.');
      id = novoId_('TUR');
      objeto = {
        id_turma: id,
        ano_letivo: limpar_(dados.ano_letivo, 4) || cfg.ano_letivo_ativo || '',
        nome_turma: nomeTurma,
        etapa: limpar_(dados.etapa, 30), serie_ano: limpar_(dados.serie_ano, 30),
        turno: limpar_(dados.turno, 30),
        tipo_turma: limpar_(dados.tipo_turma, 30) || 'REGULAR',
        status: 'ATIVA'
      };
      aba = 'Turmas';
      chaveDuplicada = function (r) {
        return r.nome_turma.toLowerCase() === nomeTurma.toLowerCase() &&
          r.ano_letivo === objeto.ano_letivo && ativo_(r);
      };
    } else if (entidade === 'disciplinas') {
      var nomeDisc = limpar_(dados.nome_disciplina, 120);
      if (!nomeDisc) throw new Error('Informe o nome da disciplina.');
      id = novoId_('DIS');
      objeto = {
        id_disciplina: id, nome_disciplina: nomeDisc,
        sigla: limpar_(dados.sigla, 20).toUpperCase(),
        area_conhecimento: limpar_(dados.area_conhecimento, 40),
        etapa: limpar_(dados.etapa, 30),
        tipo_disciplina: limpar_(dados.tipo_disciplina, 30) || 'REGULAR',
        status: 'ATIVA'
      };
      aba = 'Disciplinas';
      chaveDuplicada = function (r) {
        return r.nome_disciplina.toLowerCase() === nomeDisc.toLowerCase() && ativo_(r);
      };
    } else if (entidade === 'salas') {
      var nomeSala = limpar_(dados.nome_sala, 120);
      if (!nomeSala) throw new Error('Informe o nome da sala/ambiente.');
      id = novoId_('SAL');
      objeto = {
        id_sala: id, nome_sala: nomeSala,
        tipo_ambiente: limpar_(dados.tipo_ambiente, 50) || 'SALA_AULA',
        capacidade: limpar_(dados.capacidade, 10),
        acessivel: sim_(dados.acessivel) ? 'SIM' : 'NAO',
        localizacao: limpar_(dados.localizacao, 160),
        uso_educacao_especial: sim_(dados.uso_educacao_especial) ? 'SIM' : 'NAO',
        capacidade_atendimento_nee: limpar_(dados.capacidade_atendimento_nee, 10),
        status: 'ATIVA', observacoes: limpar_(dados.observacoes, 300)
      };
      aba = 'Salas_Ambientes';
      chaveDuplicada = function (r) {
        return r.nome_sala.toLowerCase() === nomeSala.toLowerCase() && ativo_(r);
      };
    } else {
      throw new Error('Neste passo só é possível cadastrar turmas, disciplinas e salas.');
    }

    if (lerObjetos_(aba).linhas.some(chaveDuplicada)) {
      throw new Error('Já existe um registro ativo com esse nome. Confira a lista antes de repetir.');
    }
    acrescentar_(aba, objeto);
    auditar_(usuario, 'CRIAR', aba, id, 'Cadastro criado pelo portal');
    return { ok: true, id: id };
  });
}

function salvarConfiguracao(token, dados) {
  var usuario = exigirUsuario_(token, PERFIS_ADMIN);
  dados = dados || {};
  return comTrava_(function () {
    gravarConfig_('nome_escola', limpar_(dados.nomeEscola, 200));
    gravarConfig_('subtitulo_escola', limpar_(dados.subtitulo, 200));
    gravarConfig_('municipio', limpar_(dados.municipio, 120));
    gravarConfig_('uf', limpar_(dados.uf, 2).toUpperCase());
    gravarConfig_('ano_letivo_ativo', limpar_(dados.anoLetivo, 4));
    gravarConfig_('endereco', limpar_(dados.endereco, 300));
    auditar_(usuario, 'CONFIGURAR', 'Configuracao', '',
      'Configuração da escola atualizada');
    return { ok: true };
  });
}

/* =====================================================================
 * PASSO 2 — inserção em massa colando lista, com prévia e checkboxes,
 * edição/exclusão e ações em massa. Menos digitação, mais cliques.
 * Entidades: estudantes, professores, turmas, disciplinas, salas.
 * Excluir aqui significa encerrar/inativar preservando histórico —
 * nada é apagado da base, para correção poder ser desfeita depois.
 * ===================================================================== */

function normalizar_(v) {
  return texto_(v).toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, ' ').trim();
}

function atualizarPorId_(nomeAba, campoId, id, mudancas) {
  var sh = aba_(nomeAba);
  var valores = sh.getDataRange().getValues();
  var cab = valores[0].map(texto_);
  var colId = cab.indexOf(campoId);
  if (colId === -1) throw new Error('Coluna ' + campoId + ' não existe em ' + nomeAba);
  for (var i = 1; i < valores.length; i++) {
    if (texto_(valores[i][colId]) === String(id)) {
      Object.keys(mudancas).forEach(function (campo) {
        var col = cab.indexOf(campo);
        if (col !== -1) sh.getRange(i + 1, col + 1).setValue(mudancas[campo]);
      });
      return true;
    }
  }
  return false;
}

function mapaPorId_(linhas, campo) {
  var m = {};
  linhas.forEach(function (r) { if (r[campo]) m[r[campo]] = r; });
  return m;
}

/* ---------- listas unificadas (com id para checkbox/edição) ---------- */

function listarCadastro(token, entidade, busca, limite) {
  exigirUsuario_(token, PERFIS_SECRETARIA);
  var termo = normalizar_(busca);
  var max = Math.min(Math.max(Number(limite || 300), 1), 1000);
  var itens = [];

  if (entidade === 'estudantes') {
    var pessoas = mapaPorId_(lerObjetos_('Pessoas').linhas, 'id_pessoa');
    var turmas = mapaPorId_(lerObjetos_('Turmas').linhas, 'id_turma');
    var apoioPorPessoa = {};
    lerObjetos_('Apoio_Estudante').linhas.forEach(function (a) {
      if (a.id_pessoa && sim_(a.estudante_nee) && a.status !== 'INATIVO') {
        apoioPorPessoa[a.id_pessoa] = true;
      }
    });
    itens = lerObjetos_('Matriculas').linhas.map(function (m) {
      var p = pessoas[m.id_pessoa] || {};
      var t = turmas[m.id_turma] || {};
      return { id: m.id_matricula, id_pessoa: m.id_pessoa,
        numero_matricula: m.numero_matricula, nome_completo: p.nome_completo || '',
        nome_social: p.nome_social || '', turma: t.nome_turma || m.id_turma,
        id_turma: m.id_turma, ano_letivo: m.ano_letivo, situacao: m.situacao,
        nee: apoioPorPessoa[m.id_pessoa] ? 'SIM' : 'NAO' };
    });
  } else if (entidade === 'professores') {
    var pessoas2 = mapaPorId_(lerObjetos_('Pessoas').linhas, 'id_pessoa');
    itens = lerObjetos_('Papeis').linhas.filter(function (p) {
      return p.papel === 'PROFESSOR' || p.papel === 'PROFESSOR_ESPECIALISTA_AEE';
    }).map(function (p) {
      var pes = pessoas2[p.id_pessoa] || {};
      return { id: p.id_papel, id_pessoa: p.id_pessoa,
        nome_completo: pes.nome_completo || '',
        matricula_funcional: p.matricula_funcional || '',
        papel: p.papel, email_institucional: pes.email_institucional || '',
        ano_letivo: p.ano_letivo || '', status: p.status };
    });
  } else if (entidade === 'turmas') {
    itens = lerObjetos_('Turmas').linhas.map(function (t) {
      return { id: t.id_turma, nome_turma: t.nome_turma, ano_letivo: t.ano_letivo,
        etapa: t.etapa, serie_ano: t.serie_ano, turno: t.turno,
        tipo_turma: t.tipo_turma, status: t.status };
    });
  } else if (entidade === 'disciplinas') {
    itens = lerObjetos_('Disciplinas').linhas.map(function (d) {
      return { id: d.id_disciplina, nome_disciplina: d.nome_disciplina,
        sigla: d.sigla, area_conhecimento: d.area_conhecimento,
        etapa: d.etapa, tipo_disciplina: d.tipo_disciplina, status: d.status };
    });
  } else if (entidade === 'salas') {
    itens = lerObjetos_('Salas_Ambientes').linhas.map(function (s) {
      return { id: s.id_sala, nome_sala: s.nome_sala, tipo_ambiente: s.tipo_ambiente,
        capacidade: s.capacidade, acessivel: s.acessivel || '',
        uso_educacao_especial: s.uso_educacao_especial,
        capacidade_atendimento_nee: s.capacidade_atendimento_nee,
        localizacao: s.localizacao, status: s.status };
    });
  } else {
    throw new Error('Cadastro desconhecido: ' + entidade);
  }

  if (entidade === 'estudantes') {
    itens.sort(function (a, b) {
      var pa = a.situacao === 'CURSANDO' ? 0 : 1;
      var pb = b.situacao === 'CURSANDO' ? 0 : 1;
      return pa - pb || String(a.nome_completo).localeCompare(String(b.nome_completo));
    });
  }
  var filtrados = termo ? itens.filter(function (item) {
    return Object.keys(item).some(function (k) {
      return normalizar_(item[k]).indexOf(termo) !== -1;
    });
  }) : itens;
  return { ok: true, entidade: entidade, total: filtrados.length,
    mostrando: Math.min(filtrados.length, max), itens: filtrados.slice(0, max) };
}

/* ---------- leitura da lista colada ---------- */

var COLUNAS_IMPORTACAO = {
  estudantes: ['numero_matricula', 'nome_completo'],
  professores: ['matricula_funcional', 'nome_completo', 'email_institucional', 'papel'],
  turmas: ['nome_turma', 'etapa', 'serie_ano', 'turno', 'tipo_turma', 'ano_letivo'],
  disciplinas: ['nome_disciplina', 'sigla', 'area_conhecimento', 'etapa', 'tipo_disciplina'],
  salas: ['nome_sala', 'tipo_ambiente', 'capacidade', 'uso_educacao_especial',
    'capacidade_atendimento_nee', 'localizacao']
};
var SINONIMOS = {
  numero_matricula: ['matricula', 'numero matricula', 'ra', 'codigo', 'id'],
  matricula_funcional: ['matricula', 'matricula funcional', 'codigo', 'id'],
  nome_completo: ['nome', 'nome completo', 'aluno', 'estudante', 'professor'],
  email_institucional: ['email', 'e mail', 'email institucional'],
  papel: ['papel', 'funcao', 'tipo'],
  nome_turma: ['turma', 'nome', 'nome turma'],
  nome_disciplina: ['disciplina', 'nome', 'nome disciplina'],
  nome_sala: ['sala', 'ambiente', 'nome', 'nome sala'],
  etapa: ['etapa', 'nivel'], serie_ano: ['serie', 'ano', 'serie ano'],
  turno: ['turno'], tipo_turma: ['tipo', 'tipo turma'],
  tipo_disciplina: ['tipo', 'tipo disciplina'], ano_letivo: ['ano letivo', 'ano'],
  sigla: ['sigla'], area_conhecimento: ['area', 'area conhecimento'],
  tipo_ambiente: ['tipo', 'tipo ambiente'], capacidade: ['capacidade', 'vagas'],
  uso_educacao_especial: ['educacao especial', 'uso educacao especial', 'nee', 'sala especial'],
  capacidade_atendimento_nee: ['capacidade nee', 'capacidade atendimento nee'],
  localizacao: ['localizacao', 'local', 'bloco']
};

function analisarLista_(entidade, textoColado) {
  var colunas = COLUNAS_IMPORTACAO[entidade];
  if (!colunas) throw new Error('Importação não disponível para: ' + entidade);
  var linhasBrutas = String(textoColado || '').split(/\r?\n/)
    .filter(function (l) { return l.trim(); });
  if (!linhasBrutas.length) throw new Error('Cole a lista antes de gerar a prévia.');
  if (linhasBrutas.length > 2000) throw new Error('Lista muito grande: máximo de 2.000 linhas por vez.');

  var separadores = ['\t', ';', ','];
  var sep = '\t', melhor = -1;
  separadores.forEach(function (s) {
    var total = linhasBrutas.reduce(function (acc, l) {
      return acc + l.split(s).length - 1;
    }, 0);
    if (total > melhor) { melhor = total; sep = s; }
  });

  var matriz = linhasBrutas.map(function (l) {
    return l.split(sep).map(function (c) { return c.trim().replace(/^"|"$/g, ''); });
  });

  // Cabeçalho? Se a 1ª linha casa com sinônimos conhecidos, usa o mapa dela.
  var mapa = null;
  var primeira = matriz[0].map(normalizar_);
  var acertos = 0;
  var mapaTentativa = {};
  primeira.forEach(function (celula, idx) {
    colunas.forEach(function (col) {
      if ((SINONIMOS[col] || []).indexOf(celula) !== -1 && mapaTentativa[col] === undefined) {
        mapaTentativa[col] = idx; acertos++;
      }
    });
  });
  if (acertos >= 1 && acertos >= Math.min(2, matriz[0].length)) {
    mapa = mapaTentativa;
    matriz = matriz.slice(1);
  }

  return matriz.map(function (celulas, i) {
    var dados = {};
    if (mapa) {
      colunas.forEach(function (col) {
        dados[col] = mapa[col] !== undefined ? (celulas[mapa[col]] || '') : '';
      });
    } else if (entidade === 'estudantes' || entidade === 'professores') {
      // Sem cabeçalho: matrícula é a célula com cara de número/código.
      var a = celulas[0] || '', b = celulas[1] || '';
      var aNumero = /^[\d.\-\/]+$/.test(a), bNumero = /^[\d.\-\/]+$/.test(b);
      if (aNumero || !bNumero) {
        dados[colunas[0]] = a; dados.nome_completo = b;
      } else {
        dados[colunas[0]] = b; dados.nome_completo = a;
      }
      if (entidade === 'professores') {
        dados.email_institucional = celulas[2] || '';
        dados.papel = celulas[3] || '';
      }
    } else {
      colunas.forEach(function (col, idx) { dados[col] = celulas[idx] || ''; });
    }
    Object.keys(dados).forEach(function (k) { dados[k] = limpar_(dados[k], 200); });
    return { linha: i + 1, dados: dados };
  });
}

function chaveImportacao_(entidade, dados, cfg) {
  if (entidade === 'estudantes') return 'mat:' + normalizar_(dados.numero_matricula);
  if (entidade === 'professores') {
    return dados.matricula_funcional
      ? 'mat:' + normalizar_(dados.matricula_funcional)
      : 'nome:' + normalizar_(dados.nome_completo);
  }
  if (entidade === 'turmas') {
    return 'turma:' + normalizar_(dados.nome_turma) + '|' +
      (dados.ano_letivo || cfg.ano_letivo_ativo || '');
  }
  if (entidade === 'disciplinas') return 'disc:' + normalizar_(dados.nome_disciplina);
  if (entidade === 'salas') return 'sala:' + normalizar_(dados.nome_sala);
  return '';
}

function classificarImportacao_(entidade, analisadas, opcoes) {
  var cfg = config_();
  var existentes = {};
  var matriculasPorNumero = {};
  var turmasPorId = mapaPorId_(lerObjetos_('Turmas').linhas, 'id_turma');
  var pessoasPorId = mapaPorId_(lerObjetos_('Pessoas').linhas, 'id_pessoa');

  if (entidade === 'estudantes') {
    lerObjetos_('Matriculas').linhas.forEach(function (m) {
      if (m.numero_matricula) matriculasPorNumero[normalizar_(m.numero_matricula)] = m;
    });
  } else if (entidade === 'professores') {
    lerObjetos_('Papeis').linhas.filter(function (p) {
      return (p.papel === 'PROFESSOR' || p.papel === 'PROFESSOR_ESPECIALISTA_AEE') && ativo_(p);
    }).forEach(function (p) {
      var pes = pessoasPorId[p.id_pessoa] || {};
      var chave = p.matricula_funcional
        ? 'mat:' + normalizar_(p.matricula_funcional)
        : 'nome:' + normalizar_(pes.nome_completo);
      existentes[chave] = p;
    });
  } else if (entidade === 'turmas') {
    lerObjetos_('Turmas').linhas.filter(ativo_).forEach(function (t) {
      existentes[chaveImportacao_('turmas', t, cfg)] = t;
    });
  } else if (entidade === 'disciplinas') {
    lerObjetos_('Disciplinas').linhas.filter(ativo_).forEach(function (d) {
      existentes[chaveImportacao_('disciplinas', d, cfg)] = d;
    });
  } else if (entidade === 'salas') {
    lerObjetos_('Salas_Ambientes').linhas.filter(ativo_).forEach(function (s) {
      existentes[chaveImportacao_('salas', s, cfg)] = s;
    });
  }

  var vistas = {};
  return analisadas.map(function (item) {
    var d = item.dados;
    var resultado = { linha: item.linha, dados: d, situacao: 'novo',
      detalhe: '', selecionavel: true, marcado: true };
    var nomePrincipal = d.nome_completo || d.nome_turma || d.nome_disciplina || d.nome_sala || '';

    if (!nomePrincipal) {
      resultado.situacao = 'problema'; resultado.detalhe = 'Sem nome.';
      resultado.selecionavel = false; resultado.marcado = false;
      return resultado;
    }
    if (entidade === 'estudantes' && !d.numero_matricula) {
      resultado.situacao = 'problema';
      resultado.detalhe = 'Sem número de matrícula (é a chave do estudante).';
      resultado.selecionavel = false; resultado.marcado = false;
      return resultado;
    }
    var chave = chaveImportacao_(entidade, d, cfg);
    if (vistas[chave]) {
      resultado.situacao = 'duplicado_lista';
      resultado.detalhe = 'Repetido na própria lista (linha ' + vistas[chave] + ').';
      resultado.marcado = false;
      return resultado;
    }
    vistas[chave] = item.linha;

    if (entidade === 'estudantes') {
      var m = matriculasPorNumero[normalizar_(d.numero_matricula)];
      if (m) {
        var pes = pessoasPorId[m.id_pessoa] || {};
        var nomeDifere = normalizar_(pes.nome_completo) !== normalizar_(d.nome_completo);
        if (m.id_turma === (opcoes && opcoes.id_turma) && m.situacao === 'CURSANDO') {
          resultado.situacao = 'existente';
          resultado.detalhe = 'Já está nesta turma.' +
            (nomeDifere ? ' Nome na base difere: "' + pes.nome_completo + '" — marcar atualiza o nome.' : '');
          resultado.marcado = nomeDifere;
        } else {
          var turmaAtual = turmasPorId[m.id_turma] || {};
          resultado.situacao = 'conflito';
          resultado.detalhe = 'Já matriculado em ' +
            (turmaAtual.nome_turma || m.id_turma) + ' (' + m.situacao +
            '). Marcar move para a turma de destino.';
          resultado.marcado = false;
        }
      }
    } else if (existentes[chave]) {
      resultado.situacao = 'existente';
      resultado.detalhe = 'Já existe na base — será ignorado.';
      resultado.marcado = false;
    }
    return resultado;
  });
}

function previaImportacao(token, entidade, textoColado, opcoes) {
  exigirUsuario_(token, PERFIS_SECRETARIA);
  var linhas = classificarImportacao_(entidade,
    analisarLista_(entidade, textoColado), opcoes || {});
  var resumo = { total: linhas.length, novos: 0, existentes: 0,
    conflitos: 0, duplicados: 0, problemas: 0 };
  linhas.forEach(function (l) {
    if (l.situacao === 'novo') resumo.novos++;
    else if (l.situacao === 'existente') resumo.existentes++;
    else if (l.situacao === 'conflito') resumo.conflitos++;
    else if (l.situacao === 'duplicado_lista') resumo.duplicados++;
    else resumo.problemas++;
  });
  return { ok: true, entidade: entidade, resumo: resumo, linhas: linhas };
}

/* ---------- confirmação da importação ---------- */

function confirmarImportacao(token, entidade, linhasSelecionadas, opcoes) {
  var usuario = exigirUsuario_(token, PERFIS_SECRETARIA);
  opcoes = opcoes || {};
  linhasSelecionadas = linhasSelecionadas || [];
  return comTrava_(function () {
    var cfg = config_();
    var ano = cfg.ano_letivo_ativo || '';
    // Revalida no servidor: a prévia do navegador não é fonte de verdade.
    var revalidadas = classificarImportacao_(entidade,
      linhasSelecionadas.map(function (l, i) {
        return { linha: i + 1, dados: l.dados || l };
      }), opcoes);
    var inseridos = [], ignorados = 0;

    var idTurmaDestino = opcoes.id_turma || '';
    if (entidade === 'estudantes' && !idTurmaDestino && opcoes.nova_turma) {
      var nt = opcoes.nova_turma;
      if (!limpar_(nt.nome_turma, 80)) throw new Error('Informe a turma de destino.');
      var turmaExistente = lerObjetos_('Turmas').linhas.filter(function (t) {
        return ativo_(t) && normalizar_(t.nome_turma) === normalizar_(nt.nome_turma) &&
          String(t.ano_letivo) === String(nt.ano_letivo || ano);
      })[0];
      if (turmaExistente) {
        idTurmaDestino = turmaExistente.id_turma;
      } else {
        idTurmaDestino = novoId_('TUR');
        acrescentar_('Turmas', { id_turma: idTurmaDestino,
          ano_letivo: limpar_(nt.ano_letivo, 4) || ano,
          nome_turma: limpar_(nt.nome_turma, 80), etapa: limpar_(nt.etapa, 30),
          serie_ano: limpar_(nt.serie_ano, 30), turno: limpar_(nt.turno, 30),
          tipo_turma: 'REGULAR', status: 'ATIVA' });
      }
    }
    if (entidade === 'estudantes' && !idTurmaDestino) {
      throw new Error('Escolha a turma de destino antes de confirmar.');
    }

    revalidadas.forEach(function (item) {
      var d = item.dados;
      if (item.situacao === 'problema' || item.situacao === 'duplicado_lista') {
        ignorados++; return;
      }
      if (entidade === 'estudantes') {
        var matriculas = lerObjetos_('Matriculas').linhas;
        var atual = matriculas.filter(function (m) {
          return normalizar_(m.numero_matricula) === normalizar_(d.numero_matricula);
        })[0];
        if (atual) {
          atualizarPorId_('Pessoas', 'id_pessoa', atual.id_pessoa,
            { nome_completo: d.nome_completo, atualizado_em: agora_() });
          if (atual.id_turma === idTurmaDestino && atual.situacao === 'CURSANDO') {
            inseridos.push(atual.id_matricula); return;
          }
          atualizarPorId_('Matriculas', 'id_matricula', atual.id_matricula,
            { situacao: 'TRANSFERIDO', data_saida: agora_().slice(0, 10) });
          var novaMat = novoId_('MAT');
          acrescentar_('Matriculas', { id_matricula: novaMat,
            id_pessoa: atual.id_pessoa, id_turma: idTurmaDestino,
            ano_letivo: ano, numero_matricula: d.numero_matricula,
            situacao: 'CURSANDO', data_entrada: agora_().slice(0, 10) });
          inseridos.push(novaMat); return;
        }
        var idPessoa = novoId_('PES');
        acrescentar_('Pessoas', { id_pessoa: idPessoa,
          nome_completo: d.nome_completo, status: 'ATIVA',
          criado_em: agora_(), atualizado_em: agora_() });
        acrescentar_('Papeis', { id_papel: novoId_('PAP'), id_pessoa: idPessoa,
          papel: 'ESTUDANTE', ano_letivo: ano, status: 'ATIVO',
          data_inicio: agora_().slice(0, 10) });
        var idMat = novoId_('MAT');
        acrescentar_('Matriculas', { id_matricula: idMat, id_pessoa: idPessoa,
          id_turma: idTurmaDestino, ano_letivo: ano,
          numero_matricula: d.numero_matricula, situacao: 'CURSANDO',
          data_entrada: agora_().slice(0, 10) });
        inseridos.push(idMat);
      } else if (item.situacao === 'existente') {
        ignorados++;
      } else if (entidade === 'professores') {
        var idProf = novoId_('PES');
        acrescentar_('Pessoas', { id_pessoa: idProf,
          nome_completo: d.nome_completo,
          email_institucional: d.email_institucional || '', status: 'ATIVA',
          criado_em: agora_(), atualizado_em: agora_() });
        var idPapel = novoId_('PAP');
        acrescentar_('Papeis', { id_papel: idPapel, id_pessoa: idProf,
          papel: normalizar_(d.papel).indexOf('especial') !== -1
            ? 'PROFESSOR_ESPECIALISTA_AEE' : 'PROFESSOR',
          ano_letivo: ano, matricula_funcional: d.matricula_funcional || '',
          data_inicio: agora_().slice(0, 10), status: 'ATIVO' });
        inseridos.push(idPapel);
      } else if (entidade === 'turmas') {
        var idTurma = novoId_('TUR');
        acrescentar_('Turmas', { id_turma: idTurma,
          ano_letivo: d.ano_letivo || ano, nome_turma: d.nome_turma,
          etapa: d.etapa || '', serie_ano: d.serie_ano || '',
          turno: d.turno || '', tipo_turma: d.tipo_turma || 'REGULAR',
          status: 'ATIVA' });
        inseridos.push(idTurma);
      } else if (entidade === 'disciplinas') {
        var idDisc = novoId_('DIS');
        acrescentar_('Disciplinas', { id_disciplina: idDisc,
          nome_disciplina: d.nome_disciplina, sigla: (d.sigla || '').toUpperCase(),
          area_conhecimento: d.area_conhecimento || '', etapa: d.etapa || '',
          tipo_disciplina: d.tipo_disciplina || 'REGULAR', status: 'ATIVA' });
        inseridos.push(idDisc);
      } else if (entidade === 'salas') {
        var idSala = novoId_('SAL');
        acrescentar_('Salas_Ambientes', { id_sala: idSala, nome_sala: d.nome_sala,
          tipo_ambiente: d.tipo_ambiente || 'SALA_AULA',
          capacidade: d.capacidade || '',
          uso_educacao_especial: sim_(d.uso_educacao_especial) ? 'SIM' : 'NAO',
          capacidade_atendimento_nee: d.capacidade_atendimento_nee || '',
          localizacao: d.localizacao || '', status: 'ATIVA' });
        inseridos.push(idSala);
      }
    });

    auditar_(usuario, 'IMPORTAR', entidade, '',
      inseridos.length + ' registro(s) inserido(s)/atualizado(s); ' +
      ignorados + ' ignorado(s)');
    return { ok: true, inseridos: inseridos, totalInseridos: inseridos.length,
      ignorados: ignorados, id_turma_destino: idTurmaDestino };
  });
}

/* ---------- edição e ações em massa ---------- */

function editarRegistro(token, entidade, id, dados) {
  var usuario = exigirUsuario_(token, PERFIS_SECRETARIA);
  dados = dados || {};
  return comTrava_(function () {
    var ok = false;
    if (entidade === 'estudantes') {
      var m = lerObjetos_('Matriculas').linhas.filter(function (x) {
        return x.id_matricula === id;
      })[0];
      if (!m) throw new Error('Matrícula não encontrada.');
      if (dados.nome_completo) {
        atualizarPorId_('Pessoas', 'id_pessoa', m.id_pessoa,
          { nome_completo: limpar_(dados.nome_completo, 200),
            nome_social: limpar_(dados.nome_social, 200),
            atualizado_em: agora_() });
      }
      ok = atualizarPorId_('Matriculas', 'id_matricula', id, {
        numero_matricula: limpar_(dados.numero_matricula, 40) || m.numero_matricula,
        id_turma: dados.id_turma || m.id_turma,
        situacao: dados.situacao || m.situacao
      });
    } else if (entidade === 'professores') {
      var p = lerObjetos_('Papeis').linhas.filter(function (x) {
        return x.id_papel === id;
      })[0];
      if (!p) throw new Error('Professor não encontrado.');
      atualizarPorId_('Pessoas', 'id_pessoa', p.id_pessoa, {
        nome_completo: limpar_(dados.nome_completo, 200),
        email_institucional: limpar_(dados.email_institucional, 200),
        atualizado_em: agora_() });
      ok = atualizarPorId_('Papeis', 'id_papel', id, {
        matricula_funcional: limpar_(dados.matricula_funcional, 40),
        papel: dados.papel || p.papel, status: dados.status || p.status });
    } else if (entidade === 'turmas') {
      ok = atualizarPorId_('Turmas', 'id_turma', id, {
        nome_turma: limpar_(dados.nome_turma, 80), etapa: dados.etapa || '',
        serie_ano: limpar_(dados.serie_ano, 30), turno: dados.turno || '',
        tipo_turma: dados.tipo_turma || 'REGULAR',
        ano_letivo: limpar_(dados.ano_letivo, 4), status: dados.status || 'ATIVA' });
    } else if (entidade === 'disciplinas') {
      ok = atualizarPorId_('Disciplinas', 'id_disciplina', id, {
        nome_disciplina: limpar_(dados.nome_disciplina, 120),
        sigla: limpar_(dados.sigla, 20).toUpperCase(),
        area_conhecimento: dados.area_conhecimento || '',
        etapa: dados.etapa || '', tipo_disciplina: dados.tipo_disciplina || 'REGULAR',
        status: dados.status || 'ATIVA' });
    } else if (entidade === 'salas') {
      ok = atualizarPorId_('Salas_Ambientes', 'id_sala', id, {
        nome_sala: limpar_(dados.nome_sala, 120),
        tipo_ambiente: dados.tipo_ambiente || 'SALA_AULA',
        capacidade: limpar_(dados.capacidade, 10),
        uso_educacao_especial: sim_(dados.uso_educacao_especial) ? 'SIM' : 'NAO',
        capacidade_atendimento_nee: limpar_(dados.capacidade_atendimento_nee, 10),
        localizacao: limpar_(dados.localizacao, 160),
        status: dados.status || 'ATIVA' });
    } else {
      throw new Error('Edição não disponível para: ' + entidade);
    }
    if (!ok) throw new Error('Registro não encontrado.');
    auditar_(usuario, 'EDITAR', entidade, id, 'Registro editado pelo portal');
    return { ok: true };
  });
}

function acaoEmMassa(token, entidade, ids, acao, opcoes) {
  var usuario = exigirUsuario_(token, PERFIS_SECRETARIA);
  ids = (ids || []).slice(0, 1000);
  opcoes = opcoes || {};
  if (!ids.length) throw new Error('Selecione pelo menos um registro.');
  return comTrava_(function () {
    var feitos = 0;
    ids.forEach(function (id) {
      var ok = false;
      if (acao === 'encerrar' || acao === 'inativar') {
        if (entidade === 'estudantes') {
          ok = atualizarPorId_('Matriculas', 'id_matricula', id,
            { situacao: opcoes.situacao || 'TRANSFERIDO',
              data_saida: agora_().slice(0, 10) });
        } else if (entidade === 'professores') {
          ok = atualizarPorId_('Papeis', 'id_papel', id,
            { status: 'ENCERRADO', data_fim: agora_().slice(0, 10) });
        } else if (entidade === 'turmas') {
          ok = atualizarPorId_('Turmas', 'id_turma', id, { status: 'INATIVA' });
        } else if (entidade === 'disciplinas') {
          ok = atualizarPorId_('Disciplinas', 'id_disciplina', id, { status: 'INATIVA' });
        } else if (entidade === 'salas') {
          ok = atualizarPorId_('Salas_Ambientes', 'id_sala', id, { status: 'INATIVA' });
        }
      } else if (acao === 'mover_turma' && entidade === 'estudantes') {
        if (!opcoes.id_turma) throw new Error('Escolha a turma de destino.');
        ok = atualizarPorId_('Matriculas', 'id_matricula', id,
          { id_turma: opcoes.id_turma, situacao: 'CURSANDO' });
      } else if (acao === 'reativar') {
        if (entidade === 'estudantes') {
          ok = atualizarPorId_('Matriculas', 'id_matricula', id,
            { situacao: 'CURSANDO', data_saida: '' });
        } else if (entidade === 'professores') {
          ok = atualizarPorId_('Papeis', 'id_papel', id,
            { status: 'ATIVO', data_fim: '' });
        } else if (entidade === 'turmas') {
          ok = atualizarPorId_('Turmas', 'id_turma', id, { status: 'ATIVA' });
        } else if (entidade === 'disciplinas') {
          ok = atualizarPorId_('Disciplinas', 'id_disciplina', id, { status: 'ATIVA' });
        } else if (entidade === 'salas') {
          ok = atualizarPorId_('Salas_Ambientes', 'id_sala', id, { status: 'ATIVA' });
        }
      } else {
        throw new Error('Ação em massa desconhecida: ' + acao);
      }
      if (ok) feitos++;
    });
    auditar_(usuario, 'ACAO_EM_MASSA_' + acao.toUpperCase(), entidade, '',
      feitos + ' registro(s) afetado(s)');
    return { ok: true, feitos: feitos };
  });
}


/* =====================================================================
 * PASSO 3 — matriz professor x disciplina x turma + edição em massa
 * pelos checkboxes. Menos digitação, mais cliques.
 * - Marcar NEE em massa só liga/desliga a bandeira operacional
 *   estudante_nee; atipia, laudo e CID continuam restritos e fora
 *   do navegador. Só GESTAO/COORDENACAO marcam NEE.
 * - Matriz grava em Matriz_Alocacao; tirar o professor encerra a
 *   alocação (histórico preservado), nunca apaga.
 * ===================================================================== */

var CAMPOS_MASSA = {
  estudantes: {
    nee: { especial: 'nee', valores: ['SIM', 'NAO'] },
    situacao: { aba: 'Matriculas', id: 'id_matricula',
      valores: ['CURSANDO', 'TRANSFERIDO', 'EVADIDO', 'CONCLUIDO'] }
  },
  professores: {
    papel: { aba: 'Papeis', id: 'id_papel',
      valores: ['PROFESSOR', 'PROFESSOR_ESPECIALISTA_AEE'] },
    status: { aba: 'Papeis', id: 'id_papel', valores: ['ATIVO', 'ENCERRADO'] }
  },
  turmas: {
    turno: { aba: 'Turmas', id: 'id_turma',
      valores: ['MANHA', 'TARDE', 'NOITE', 'INTEGRAL'] },
    etapa: { aba: 'Turmas', id: 'id_turma', valores: ['FUNDAMENTAL', 'MEDIO'] },
    tipo_turma: { aba: 'Turmas', id: 'id_turma',
      valores: ['REGULAR', 'ELETIVA', 'APE', 'PCA', 'GRUPO', 'OUTRA'] },
    ano_letivo: { aba: 'Turmas', id: 'id_turma', valores: null },
    status: { aba: 'Turmas', id: 'id_turma', valores: ['ATIVA', 'INATIVA'] }
  },
  disciplinas: {
    area_conhecimento: { aba: 'Disciplinas', id: 'id_disciplina',
      valores: ['LINGUAGENS', 'MATEMATICA', 'CIENCIAS_NATUREZA',
        'CIENCIAS_HUMANAS', 'SEM_AREA'] },
    etapa: { aba: 'Disciplinas', id: 'id_disciplina',
      valores: ['FUNDAMENTAL', 'MEDIO'] },
    tipo_disciplina: { aba: 'Disciplinas', id: 'id_disciplina',
      valores: ['REGULAR', 'ELETIVA', 'APROFUNDAMENTO', 'PROJETO', 'OUTRA'] },
    status: { aba: 'Disciplinas', id: 'id_disciplina',
      valores: ['ATIVA', 'INATIVA'] }
  },
  salas: {
    acessivel: { aba: 'Salas_Ambientes', id: 'id_sala', valores: ['SIM', 'NAO'] },
    uso_educacao_especial: { aba: 'Salas_Ambientes', id: 'id_sala',
      valores: ['SIM', 'NAO'] },
    tipo_ambiente: { aba: 'Salas_Ambientes', id: 'id_sala',
      valores: ['SALA_AULA', 'SALA_EDUCACAO_ESPECIAL', 'SALA_RECURSO_AEE',
        'SALA_ATENDIMENTO_INDIVIDUALIZADO', 'SALA_APOIO', 'LABORATORIO',
        'BIBLIOTECA', 'AUDITORIO', 'QUADRA', 'OUTRO'] },
    capacidade: { aba: 'Salas_Ambientes', id: 'id_sala', valores: null },
    status: { aba: 'Salas_Ambientes', id: 'id_sala',
      valores: ['ATIVA', 'INATIVA', 'MANUTENCAO'] }
  }
};

function editarEmMassa(token, entidade, ids, campo, valor) {
  var usuario = exigirUsuario_(token, PERFIS_SECRETARIA);
  ids = (ids || []).slice(0, 1000);
  if (!ids.length) throw new Error('Selecione pelo menos um registro nos checkboxes.');
  var def = (CAMPOS_MASSA[entidade] || {})[campo];
  if (!def) throw new Error('Campo não editável em massa: ' + campo);
  valor = limpar_(valor, 60);
  if (def.valores && def.valores.indexOf(valor) === -1) {
    throw new Error('Valor não permitido para ' + campo + ': ' + valor);
  }
  if (def.especial === 'nee') exigirUsuario_(token, PERFIS_ADMIN);
  return comTrava_(function () {
    var feitos = 0;
    if (def.especial === 'nee') {
      var matriculas = mapaPorId_(lerObjetos_('Matriculas').linhas, 'id_matricula');
      var apoio = lerObjetos_('Apoio_Estudante').linhas;
      var porPessoa = {};
      apoio.forEach(function (a) { if (a.id_pessoa) porPessoa[a.id_pessoa] = a; });
      var cfg = config_();
      ids.forEach(function (idMat) {
        var m = matriculas[idMat];
        if (!m) return;
        var existente = porPessoa[m.id_pessoa];
        if (existente) {
          atualizarPorId_('Apoio_Estudante', 'id_apoio', existente.id_apoio, {
            estudante_nee: valor,
            status: valor === 'SIM' ? 'ATIVO' : existente.status,
            atualizado_em: agora_(), atualizado_por: usuario.login || ''
          });
        } else if (valor === 'SIM') {
          var novoApoio = {
            id_apoio: novoId_('APO'), id_pessoa: m.id_pessoa,
            id_ano_letivo: cfg.ano_letivo_ativo || m.ano_letivo || '',
            estudante_nee: 'SIM', nivel_acesso_restrito: 'COORDENACAO_AEE',
            status: 'ATIVO', atualizado_em: agora_(),
            atualizado_por: usuario.login || ''
          };
          acrescentar_('Apoio_Estudante', novoApoio);
          porPessoa[m.id_pessoa] = novoApoio;
        }
        feitos++;
      });
    } else {
      ids.forEach(function (id) {
        var mudanca = {};
        mudanca[campo] = valor;
        if (atualizarPorId_(def.aba, def.id, id, mudanca)) feitos++;
      });
    }
    auditar_(usuario, 'EDITAR_MASSA', entidade, '',
      feitos + ' registro(s): ' + campo + ' = ' + valor);
    return { ok: true, feitos: feitos, campo: campo, valor: valor };
  });
}

/* ---------- matriz professor x disciplina x turma ---------- */

function professoresAtivos_() {
  var pessoas = mapaPorId_(lerObjetos_('Pessoas').linhas, 'id_pessoa');
  return lerObjetos_('Papeis').linhas.filter(function (p) {
    return (p.papel === 'PROFESSOR' || p.papel === 'PROFESSOR_ESPECIALISTA_AEE') &&
      p.status !== 'ENCERRADO';
  }).map(function (p) {
    var pes = pessoas[p.id_pessoa] || {};
    return { id_pessoa: p.id_pessoa, nome: pes.nome_completo || p.id_pessoa,
      papel: p.papel };
  }).sort(function (a, b) { return a.nome.localeCompare(b.nome); });
}

function obterMatriz(token) {
  exigirUsuario_(token, PERFIS_SECRETARIA);
  var turmas = lerObjetos_('Turmas').linhas.filter(function (t) {
    return t.status !== 'INATIVA';
  }).map(function (t) {
    return { id: t.id_turma, nome: t.nome_turma, ano_letivo: t.ano_letivo,
      turno: t.turno, id_diretor_turma: t.id_diretor_turma || '' };
  }).sort(function (a, b) { return a.nome.localeCompare(b.nome); });
  var disciplinas = lerObjetos_('Disciplinas').linhas.filter(function (d) {
    return d.status !== 'INATIVA';
  }).map(function (d) {
    return { id: d.id_disciplina, nome: d.nome_disciplina, sigla: d.sigla || '' };
  }).sort(function (a, b) { return a.nome.localeCompare(b.nome); });
  var alocacoes = lerObjetos_('Matriz_Alocacao').linhas.filter(function (a) {
    return a.status !== 'ENCERRADA' && a.status !== 'INATIVA';
  }).map(function (a) {
    return { id: a.id_alocacao, id_turma: a.id_turma,
      id_disciplina: a.id_disciplina, id_professor: a.id_professor,
      aulas_semanais: a.aulas_semanais || '', funcao_turma: a.funcao_turma || '' };
  });
  return { ok: true, turmas: turmas, disciplinas: disciplinas,
    professores: professoresAtivos_(), alocacoes: alocacoes };
}

function salvarMatriz(token, idTurma, linhas, idDiretor) {
  var usuario = exigirUsuario_(token, PERFIS_SECRETARIA);
  linhas = (linhas || []).slice(0, 200);
  return comTrava_(function () {
    var turma = lerObjetos_('Turmas').linhas.filter(function (t) {
      return t.id_turma === idTurma;
    })[0];
    if (!turma) throw new Error('Turma não encontrada na base.');
    var cfg = config_();
    var atuais = {};
    lerObjetos_('Matriz_Alocacao').linhas.forEach(function (a) {
      if (a.id_turma === idTurma && a.status !== 'ENCERRADA' &&
          a.status !== 'INATIVA') {
        atuais[a.id_disciplina] = a;
      }
    });
    var gravadas = 0, encerradas = 0;
    linhas.forEach(function (l) {
      if (!l || !l.id_disciplina) return;
      var atual = atuais[l.id_disciplina];
      if (!l.id_professor) {
        if (atual) {
          atualizarPorId_('Matriz_Alocacao', 'id_alocacao', atual.id_alocacao, {
            status: 'ENCERRADA', data_fim: agora_().slice(0, 10) });
          encerradas++;
        }
        return;
      }
      var dados = {
        ano_letivo: turma.ano_letivo || cfg.ano_letivo_ativo || '',
        id_professor: limpar_(l.id_professor, 60),
        aulas_semanais: limpar_(l.aulas_semanais, 10),
        funcao_turma: limpar_(l.funcao_turma, 40),
        status: 'ATIVA'
      };
      if (atual) {
        atualizarPorId_('Matriz_Alocacao', 'id_alocacao', atual.id_alocacao, dados);
      } else {
        dados.id_alocacao = novoId_('ALO');
        dados.id_turma = idTurma;
        dados.id_disciplina = l.id_disciplina;
        dados.data_inicio = agora_().slice(0, 10);
        acrescentar_('Matriz_Alocacao', dados);
      }
      gravadas++;
    });
    if (idDiretor !== undefined && idDiretor !== null) {
      atualizarPorId_('Turmas', 'id_turma', idTurma, {
        id_diretor_turma: limpar_(idDiretor, 60) });
    }
    auditar_(usuario, 'MATRIZ', 'Matriz_Alocacao', idTurma,
      turma.nome_turma + ': ' + gravadas + ' alocação(ões) gravada(s), ' +
      encerradas + ' encerrada(s)');
    return { ok: true, gravadas: gravadas, encerradas: encerradas };
  });
}

function copiarMatriz(token, idOrigem, idDestino) {
  var usuario = exigirUsuario_(token, PERFIS_SECRETARIA);
  if (!idOrigem || !idDestino || idOrigem === idDestino) {
    throw new Error('Escolha uma turma de origem diferente da turma atual.');
  }
  return comTrava_(function () {
    var turmas = mapaPorId_(lerObjetos_('Turmas').linhas, 'id_turma');
    if (!turmas[idOrigem] || !turmas[idDestino]) {
      throw new Error('Turma de origem ou destino não encontrada.');
    }
    var cfg = config_();
    var alocacoes = lerObjetos_('Matriz_Alocacao').linhas.filter(function (a) {
      return a.status !== 'ENCERRADA' && a.status !== 'INATIVA';
    });
    var destinoTem = {};
    alocacoes.forEach(function (a) {
      if (a.id_turma === idDestino) destinoTem[a.id_disciplina] = true;
    });
    var copiadas = 0, ignoradas = 0;
    alocacoes.filter(function (a) { return a.id_turma === idOrigem; })
      .forEach(function (a) {
        if (destinoTem[a.id_disciplina]) { ignoradas++; return; }
        acrescentar_('Matriz_Alocacao', {
          id_alocacao: novoId_('ALO'),
          ano_letivo: turmas[idDestino].ano_letivo || cfg.ano_letivo_ativo || '',
          id_turma: idDestino, id_disciplina: a.id_disciplina,
          id_professor: a.id_professor, aulas_semanais: a.aulas_semanais,
          funcao_turma: a.funcao_turma, data_inicio: agora_().slice(0, 10),
          status: 'ATIVA'
        });
        copiadas++;
      });
    auditar_(usuario, 'MATRIZ_COPIAR', 'Matriz_Alocacao', idDestino,
      'De ' + turmas[idOrigem].nome_turma + ' para ' +
      turmas[idDestino].nome_turma + ': ' + copiadas + ' copiada(s), ' +
      ignoradas + ' ignorada(s) por já ter professor');
    return { ok: true, copiadas: copiadas, ignoradas: ignoradas };
  });
}


/* =====================================================================
 * PASSO 4 — IMPORTADOR DA SEMENTE 2026 (uso em 2027)
 * Fontes: backup da escola (JSON) + sistema acadêmico estadual (2º semestre) (CSVs).
 * Prévia com checkboxes na tela; aqui o servidor revalida tudo:
 * casamento por matrícula funcional e nome normalizado, nada é
 * apagado, nada é sobrescrito em silêncio, reimportar não duplica.
 * A matriz manual da 1ª série A só muda se o item vier marcado como
 * conflito aceito (opcoes.incluirConflitos1A) na prévia.
 * ===================================================================== */

function acrescentarLote_(nomeAba, objetos) {
  if (!objetos.length) return;
  var sh = aba_(nomeAba);
  var cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(texto_);
  var linhas = objetos.map(function (objeto) {
    return cab.map(function (c) {
      return objeto.hasOwnProperty(c) ? objeto[c] : '';
    });
  });
  sh.getRange(sh.getLastRow() + 1, 1, linhas.length, cab.length)
    .setValues(linhas);
}

function juntarObs_(atual, trecho) {
  atual = texto_(atual);
  if (!trecho) return atual;
  if (atual.indexOf(trecho) !== -1) return atual;
  return atual ? atual + ' | ' + trecho : trecho;
}

function contadorSemente_() {
  return { inseridos: 0, atualizados: 0, ignorados: 0, conflitos: 0 };
}

function obterEstadoSemente(token) {
  exigirUsuario_(token, PERFIS_ADMIN);
  var pessoas = lerObjetos_('Pessoas').linhas;
  var papeis = lerObjetos_('Papeis').linhas;
  return {
    ok: true,
    nomesPessoas: pessoas.map(function (p) { return normalizar_(p.nome_completo); }),
    matriculas: papeis.map(function (p) { return texto_(p.matricula_funcional); })
      .filter(function (m) { return m; }),
    disciplinas: lerObjetos_('Disciplinas').linhas.map(function (d) {
      return normalizar_(d.nome_disciplina);
    }),
    turmas: lerObjetos_('Turmas').linhas.map(function (t) {
      return normalizar_(t.nome_turma);
    }),
    matrizAtiva: lerObjetos_('Matriz_Alocacao').linhas.filter(function (a) {
      return a.status !== 'ENCERRADA' && a.status !== 'INATIVA';
    }).length,
    habilitacoes: lerObjetos_('Habilitacoes_Docentes').linhas.length,
    grade: lerObjetos_('Horario_Aulas').linhas.length,
    calendario: lerObjetos_('Calendario_Letivo').linhas.length,
    anos: lerObjetos_('Anos_Letivos').linhas.map(function (a) {
      return texto_(a.ano);
    })
  };
}

function importarSemente2026(token, payload) {
  var usuario = exigirUsuario_(token, PERFIS_ADMIN);
  payload = payload || {};
  var grupos = payload.grupos || {};
  var opcoes = payload.opcoes || {};
  return comTrava_(function () {
    var resultado = {
      ok: true,
      pessoas: contadorSemente_(), disciplinas: contadorSemente_(),
      habilitacoes: contadorSemente_(), matriz: contadorSemente_(),
      grade: contadorSemente_(), calendario: contadorSemente_(),
      ano2027: contadorSemente_()
    };
    var etiqueta = 'Semente 2026 (uso em 2027)';

    /* ----- estado atual / mapas de casamento ----- */
    var pessoas = lerObjetos_('Pessoas').linhas;
    var papeis = lerObjetos_('Papeis').linhas;
    var pessoaPorNome = {}, pessoaPorId = {};
    pessoas.forEach(function (p) {
      pessoaPorNome[normalizar_(p.nome_completo)] = p;
      pessoaPorId[p.id_pessoa] = p;
    });
    var pessoaPorMatricula = {};
    papeis.forEach(function (p) {
      if (p.matricula_funcional) {
        pessoaPorMatricula[texto_(p.matricula_funcional)] = p.id_pessoa;
      }
    });
    var disciplinas = lerObjetos_('Disciplinas').linhas;
    var disciplinaPorNome = {};
    disciplinas.forEach(function (d) {
      disciplinaPorNome[normalizar_(d.nome_disciplina)] = d;
    });
    var turmaPorNome = {};
    lerObjetos_('Turmas').linhas.forEach(function (t) {
      turmaPorNome[normalizar_(t.nome_turma)] = t;
    });

    /* ----- ano letivo 2026 (semente) e 2027 planejado ----- */
    var anos = lerObjetos_('Anos_Letivos').linhas;
    var anoPorNumero = {};
    anos.forEach(function (a) { anoPorNumero[texto_(a.ano)] = a; });
    var novosAnos = [];
    function garantirAno_(ano, status, obs) {
      if (anoPorNumero[ano]) return anoPorNumero[ano].id_ano_letivo;
      var registro = {
        id_ano_letivo: novoId_('ANO'), ano: ano, data_inicio: '',
        data_fim: '', status: status, observacoes: obs
      };
      novosAnos.push(registro);
      anoPorNumero[ano] = registro;
      return registro.id_ano_letivo;
    }
    var idAno2026 = garantirAno_('2026', 'ENCERRADO',
      etiqueta + ': ano-semente importado do backup/sistema acadêmico; ' +
      'matriz, grade e calendário de 2026 são modelo para 2027.');
    if (grupos.ano2027) {
      if (anoPorNumero['2027']) {
        resultado.ano2027.ignorados++;
      } else {
        garantirAno_('2027', 'PLANEJADO',
          etiqueta + ': ano de uso planejado; cópia da semente é passo futuro.');
        resultado.ano2027.inseridos++;
      }
    }
    acrescentarLote_('Anos_Letivos', novosAnos);

    /* ----- pessoas + papéis ----- */
    if (grupos.pessoas) {
      var novasPessoas = [], novosPapeis = [];
      var papelChave = {};
      papeis.forEach(function (p) {
        papelChave[p.id_pessoa + '|' + p.papel + '|' + texto_(p.ano_letivo) +
          '|' + texto_(p.matricula_funcional)] = p;
      });
      var listas = lerObjetos_('Listas_Validacao').linhas;
      var temPapelAdmin = listas.some(function (l) {
        return l.tipo === 'papel' && l.codigo === 'ADMINISTRATIVO';
      });
      var usouPapelAdmin = false;
      (payload.pessoas || []).slice(0, 200).forEach(function (item) {
        var nome = limpar_(item.nome, 160);
        var matricula = limpar_(item.matricula, 40);
        if (!nome) { resultado.pessoas.conflitos++; return; }
        var pessoa = null;
        if (matricula && pessoaPorMatricula[matricula]) {
          pessoa = pessoaPorId[pessoaPorMatricula[matricula]];
        }
        if (!pessoa) pessoa = pessoaPorNome[normalizar_(nome)];
        var obsFormacao = item.formacao
          ? 'Formação (sistema acadêmico estadual): ' + limpar_(item.formacao, 300)
          : '';
        if (!pessoa) {
          pessoa = {
            id_pessoa: novoId_('PES'), nome_completo: nome, nome_social: '',
            data_nascimento: '', email_institucional: '', telefone: '',
            status: 'ATIVO',
            observacoes: juntarObs_(etiqueta + ' · fonte: ' +
              limpar_(item.fonte, 60), obsFormacao),
            criado_em: agora_(), atualizado_em: agora_()
          };
          novasPessoas.push(pessoa);
          pessoaPorNome[normalizar_(nome)] = pessoa;
          pessoaPorId[pessoa.id_pessoa] = pessoa;
          resultado.pessoas.inseridos++;
        } else if (opcoes.atualizarExistentes && obsFormacao &&
            texto_(pessoa.observacoes).indexOf(obsFormacao) === -1) {
          pessoa.observacoes = juntarObs_(pessoa.observacoes, obsFormacao);
          atualizarPorId_('Pessoas', 'id_pessoa', pessoa.id_pessoa, {
            observacoes: pessoa.observacoes, atualizado_em: agora_() });
          resultado.pessoas.atualizados++;
        } else {
          resultado.pessoas.ignorados++;
        }
        if (matricula) pessoaPorMatricula[matricula] = pessoa.id_pessoa;
        var papel = limpar_(item.papel, 40) || 'PROFESSOR';
        if (papel === 'ADMINISTRATIVO') usouPapelAdmin = true;
        var obsPapel = etiqueta + ' · fonte: ' + limpar_(item.fonte, 60);
        if (item.funcao) obsPapel += ' · função: ' + limpar_(item.funcao, 120);
        if (item.ch) obsPapel += ' · CH ' + limpar_(item.ch, 10);
        (item.atividades || []).forEach(function (at) {
          obsPapel += ' · ' + limpar_(at.nome, 120) + ' CH ' +
            limpar_(at.ch, 10) + ' (atividade, não disciplina)';
        });
        var chave = pessoa.id_pessoa + '|' + papel + '|2026|' + matricula;
        var papelExistente = papelChave[chave];
        if (!papelExistente) {
          var novoPapel = {
            id_papel: novoId_('PAP'), id_pessoa: pessoa.id_pessoa,
            papel: papel, ano_letivo: '2026',
            matricula_funcional: matricula, data_inicio: '', data_fim: '',
            status: 'ATIVO', observacoes: obsPapel
          };
          novosPapeis.push(novoPapel);
          papelChave[chave] = novoPapel;
          if (novasPessoas.indexOf(pessoa) === -1) {
            resultado.pessoas.inseridos++;
          }
        } else if (opcoes.atualizarExistentes &&
            texto_(papelExistente.observacoes).indexOf(obsPapel) === -1 &&
            papelExistente.id_papel) {
          papelExistente.observacoes =
            juntarObs_(papelExistente.observacoes, obsPapel);
          atualizarPorId_('Papeis', 'id_papel', papelExistente.id_papel, {
            observacoes: papelExistente.observacoes });
          resultado.pessoas.atualizados++;
        } else {
          resultado.pessoas.ignorados++;
        }
      });
      acrescentarLote_('Pessoas', novasPessoas);
      /* Ajuste 1: a validação estrita da coluna papel na planilha real
         não incluía PROFESSOR_ESPECIALISTA_AEE nem ADMINISTRATIVO, e o
         lote de papéis era recusado inteiro. Registrar o código novo e
         ampliar a validação ANTES de gravar os papéis. */
      if (usouPapelAdmin && !temPapelAdmin) {
        acrescentar_('Listas_Validacao', {
          tipo: 'papel', codigo: 'ADMINISTRATIVO',
          rotulo: 'Administrativo', ordem: '8', ativo: 'SIM'
        });
      }
      var codigosPapel = ['ESTUDANTE', 'PROFESSOR', 'DIRETOR_TURMA',
        'COORDENACAO', 'SECRETARIA', 'GESTAO',
        'PROFESSOR_ESPECIALISTA_AEE', 'ADMINISTRATIVO'];
      var abaPapeis = aba_('Papeis');
      var cabPapeis = abaPapeis.getRange(1, 1, 1, abaPapeis.getLastColumn())
        .getValues()[0].map(texto_);
      var colPapel = cabPapeis.indexOf('papel') + 1;
      if (colPapel > 0) {
        var regraPapel = SpreadsheetApp.newDataValidation()
          .requireValueInList(codigosPapel, true)
          .setAllowInvalid(false).build();
        abaPapeis.getRange(2, colPapel, 2000, 1)
          .setDataValidation(regraPapel);
      }
      acrescentarLote_('Papeis', novosPapeis);
    }

    /* ----- disciplinas / componentes com vigência ----- */
    if (grupos.disciplinas) {
      var novasDisciplinas = [];
      (payload.disciplinas || []).slice(0, 200).forEach(function (item) {
        var nome = limpar_(item.nome, 160);
        if (!nome) { resultado.disciplinas.conflitos++; return; }
        if (disciplinaPorNome[normalizar_(nome)]) {
          resultado.disciplinas.ignorados++;
          return;
        }
        var disciplina = {
          id_disciplina: novoId_('DIS'), nome_disciplina: nome,
          area_conhecimento: ['LINGUAGENS', 'MATEMATICA',
            'CIENCIAS_NATUREZA', 'CIENCIAS_HUMANAS', 'SEM_AREA']
            .indexOf(limpar_(item.area, 40)) !== -1
            ? limpar_(item.area, 40) : 'SEM_AREA',
          etapa: 'MEDIO', carga_horaria_semanal_padrao: '',
          status: 'ATIVA',
          observacoes: etiqueta + ' · vigência: ' +
            limpar_(item.vigencia, 200) + ' · fonte: ' +
            limpar_(item.fonte, 80),
          sigla: '', cor_hexadecimal: '',
          tipo_disciplina: limpar_(item.tipo, 30) || 'OUTRA'
        };
        novasDisciplinas.push(disciplina);
        disciplinaPorNome[normalizar_(nome)] = disciplina;
        resultado.disciplinas.inseridos++;
      });
      acrescentarLote_('Disciplinas', novasDisciplinas);
    }

    function pessoaDoItem_(item) {
      var matricula = limpar_(item.matricula, 40);
      if (matricula && pessoaPorMatricula[matricula]) {
        return pessoaPorId[pessoaPorMatricula[matricula]];
      }
      return pessoaPorNome[normalizar_(item.professor || item.nome)];
    }

    /* ----- habilitações (formação + CH nas observações) ----- */
    if (grupos.habilitacoes) {
      var habChave = {};
      lerObjetos_('Habilitacoes_Docentes').linhas.forEach(function (h) {
        habChave[h.id_professor + '|' + h.id_disciplina] = h;
      });
      var novasHab = [];
      (payload.habilitacoes || []).slice(0, 400).forEach(function (item) {
        var pessoa = pessoaDoItem_(item);
        var disciplina = disciplinaPorNome[normalizar_(item.disciplina)];
        if (!pessoa || !disciplina) {
          resultado.habilitacoes.conflitos++;
          return;
        }
        var chave = pessoa.id_pessoa + '|' + disciplina.id_disciplina;
        if (habChave[chave]) {
          resultado.habilitacoes.ignorados++;
          return;
        }
        /* Ajuste 2: disciplina antiga pode ter área fora da validação
           (ex.: TCC com ÁREA TÉCNICA); a habilitação usa SEM_AREA e
           guarda a área original nas observações. */
        var areasValidas = ['LINGUAGENS', 'MATEMATICA',
          'CIENCIAS_NATUREZA', 'CIENCIAS_HUMANAS', 'SEM_AREA'];
        var areaHab = areasValidas.indexOf(disciplina.area_conhecimento) !== -1
          ? disciplina.area_conhecimento : 'SEM_AREA';
        var hab = {
          id_habilitacao: novoId_('HAB'), id_professor: pessoa.id_pessoa,
          id_disciplina: disciplina.id_disciplina,
          area_conhecimento: areaHab,
          tipo_habilitacao: item.formacao ? 'FORMACAO' : 'OUTRA',
          preferencia: '', data_inicio: '', data_fim: '', status: 'ATIVA',
          observacoes: etiqueta + ' · sistema acadêmico estadual · CH ' +
            limpar_(item.ch, 10) + (item.formacao
              ? ' · formação: ' + limpar_(item.formacao, 300) : '') +
            (areaHab !== disciplina.area_conhecimento &&
              disciplina.area_conhecimento
              ? ' · área original da disciplina: ' +
                limpar_(disciplina.area_conhecimento, 60) : '')
        };
        novasHab.push(hab);
        habChave[chave] = hab;
        resultado.habilitacoes.inseridos++;
      });
      acrescentarLote_('Habilitacoes_Docentes', novasHab);
    }

    /* ----- matriz (outras turmas; 1ª A só com conflito aceito) ----- */
    if (grupos.matriz) {
      var matrizAtual = {};
      lerObjetos_('Matriz_Alocacao').linhas.forEach(function (a) {
        if (a.status !== 'ENCERRADA' && a.status !== 'INATIVA') {
          matrizAtual[a.id_turma + '|' + a.id_disciplina] = a;
        }
      });
      var novasAlocacoes = [];
      (payload.matriz || []).slice(0, 600).forEach(function (item) {
        var turma = turmaPorNome[normalizar_(item.turma)];
        var disciplina = disciplinaPorNome[normalizar_(item.disciplina)];
        var pessoa = pessoaDoItem_(item);
        if (!turma || !disciplina || !pessoa) {
          resultado.matriz.conflitos++;
          return;
        }
        var eh1A = normalizar_(item.turma) === normalizar_('1ª SÉRIE A');
        if (eh1A && !opcoes.incluirConflitos1A) {
          resultado.matriz.ignorados++;
          return;
        }
        var chave = turma.id_turma + '|' + disciplina.id_disciplina;
        var atual = matrizAtual[chave];
        var obs = etiqueta + ' · backup da escola (1º semestre)';
        if (!atual) {
          var alocacao = {
            id_alocacao: novoId_('ALO'), ano_letivo: '2026',
            id_turma: turma.id_turma, id_disciplina: disciplina.id_disciplina,
            id_professor: pessoa.id_pessoa,
            aulas_semanais: limpar_(item.aulas, 10),
            funcao_turma: 'PROFESSOR_DISCIPLINA', data_inicio: '',
            data_fim: '', status: 'ATIVA', observacoes: obs
          };
          novasAlocacoes.push(alocacao);
          matrizAtual[chave] = alocacao;
          resultado.matriz.inseridos++;
        } else if (atual.id_professor === pessoa.id_pessoa &&
            texto_(atual.aulas_semanais) === texto_(item.aulas)) {
          resultado.matriz.ignorados++;
        } else if (eh1A && opcoes.incluirConflitos1A) {
          atualizarPorId_('Matriz_Alocacao', 'id_alocacao', atual.id_alocacao, {
            id_professor: pessoa.id_pessoa,
            aulas_semanais: limpar_(item.aulas, 10),
            observacoes: juntarObs_(atual.observacoes,
              obs + ' · conflito da 1ª A aceito na prévia') });
          atual.id_professor = pessoa.id_pessoa;
          atual.aulas_semanais = texto_(item.aulas);
          resultado.matriz.atualizados++;
        } else {
          resultado.matriz.conflitos++;
        }
      });
      acrescentarLote_('Matriz_Alocacao', novasAlocacoes);
    }

    /* ----- grade + tempos 1–9 INTEGRAL (sem relógio inventado) ----- */
    if (grupos.grade) {
      var tempos = lerObjetos_('Turnos_Horarios').linhas;
      var tempoPorOrdem = {};
      tempos.forEach(function (t) {
        if (t.turno === 'INTEGRAL') tempoPorOrdem[texto_(t.ordem)] = t;
      });
      var novosTempos = [];
      for (var ordem = 1; ordem <= 9; ordem++) {
        if (!tempoPorOrdem[String(ordem)]) {
          var tempo = {
            id_tempo: novoId_('TEM'), turno: 'INTEGRAL',
            ordem: String(ordem), rotulo: ordem + 'º horário',
            hora_inicio: '', hora_fim: '', tipo_tempo: 'AULA',
            status: 'ATIVO',
            observacoes: etiqueta + ' · relógio a preencher pela escola'
          };
          novosTempos.push(tempo);
          tempoPorOrdem[String(ordem)] = tempo;
        }
      }
      acrescentarLote_('Turnos_Horarios', novosTempos);
      var diasSemana = ['', 'SEGUNDA', 'TERCA', 'QUARTA', 'QUINTA', 'SEXTA'];
      var gradeChave = {};
      lerObjetos_('Horario_Aulas').linhas.forEach(function (g) {
        gradeChave[g.id_turma + '|' + g.dia_semana + '|' + g.id_tempo] = g;
      });
      var novaGrade = [];
      (payload.grade || []).slice(0, 800).forEach(function (item) {
        var turma = turmaPorNome[normalizar_(item.turma)];
        var disciplina = disciplinaPorNome[normalizar_(item.disciplina)];
        var pessoa = pessoaDoItem_(item);
        var tempo = tempoPorOrdem[texto_(item.ordem)];
        var dia = diasSemana[Number(item.dia)] || '';
        if (!turma || !disciplina || !pessoa || !tempo || !dia) {
          resultado.grade.conflitos++;
          return;
        }
        var chave = turma.id_turma + '|' + dia + '|' + tempo.id_tempo;
        var atual = gradeChave[chave];
        if (!atual) {
          var registro = {
            id_horario_aula: novoId_('HOR'), id_ano_letivo: idAno2026,
            id_turma: turma.id_turma, dia_semana: dia,
            id_tempo: tempo.id_tempo, id_disciplina: disciplina.id_disciplina,
            id_professor: pessoa.id_pessoa, id_sala: '',
            tipo_atividade: 'AULA', origem: 'IMPORTADO',
            vigencia_inicio: '', vigencia_fim: '', status: 'ATIVO',
            observacoes: etiqueta + ' · backup da escola (1º semestre)'
          };
          novaGrade.push(registro);
          gradeChave[chave] = registro;
          resultado.grade.inseridos++;
        } else if (atual.id_disciplina === disciplina.id_disciplina &&
            atual.id_professor === pessoa.id_pessoa) {
          resultado.grade.ignorados++;
        } else {
          resultado.grade.conflitos++;
        }
      });
      acrescentarLote_('Horario_Aulas', novaGrade);
    }

    /* ----- calendário + períodos 2026 ----- */
    if (grupos.calendario && payload.calendario) {
      var cal = payload.calendario;
      var periodos = lerObjetos_('Periodos_Letivos').linhas;
      var periodoPorNome = {};
      periodos.forEach(function (p) {
        periodoPorNome[normalizar_(p.nome_periodo)] = p;
      });
      var novosPeriodos = [];
      (cal.periodos || []).slice(0, 20).forEach(function (item, i) {
        var nome = limpar_(item.nome, 80);
        if (periodoPorNome[normalizar_(nome)]) {
          resultado.calendario.ignorados++;
          return;
        }
        var periodo = {
          id_periodo: novoId_('PER'), id_ano_letivo: idAno2026,
          nome_periodo: nome, tipo_periodo: 'BIMESTRE',
          ordem: String(i + 1), data_inicio: limpar_(item.inicio, 20),
          data_fim: limpar_(item.fim, 20),
          dias_letivos_previstos: limpar_(item.diasLetivos, 10),
          status: 'ENCERRADO',
          observacoes: etiqueta + ' · backup da escola'
        };
        novosPeriodos.push(periodo);
        periodoPorNome[normalizar_(nome)] = periodo;
        resultado.calendario.inseridos++;
      });
      acrescentarLote_('Periodos_Letivos', novosPeriodos);
      var tiposDia = {
        letivo: 'LETIVO', feriado: 'FERIADO', recesso: 'RECESSO',
        sabado_letivo: 'SABADO_LETIVO', planejamento: 'PLANEJAMENTO'
      };
      var nomesDia = ['DOMINGO', 'SEGUNDA', 'TERCA', 'QUARTA', 'QUINTA',
        'SEXTA', 'SABADO'];
      var equivalencias = ['', 'SEGUNDA', 'TERCA', 'QUARTA', 'QUINTA',
        'SEXTA'];
      var diaChave = {};
      lerObjetos_('Calendario_Letivo').linhas.forEach(function (d) {
        diaChave[texto_(d.data)] = d;
      });
      var novosDias = [];
      (cal.dias || []).slice(0, 500).forEach(function (item) {
        var data = limpar_(item.data, 20);
        if (!/^\d{4}-\d{2}-\d{2}$/.test(data)) {
          resultado.calendario.conflitos++;
          return;
        }
        if (diaChave[data]) {
          resultado.calendario.ignorados++;
          return;
        }
        var partes = data.split('-');
        var dataObj = new Date(Date.UTC(Number(partes[0]),
          Number(partes[1]) - 1, Number(partes[2])));
        var idPeriodo = '';
        Object.keys(periodoPorNome).forEach(function (chave) {
          var p = periodoPorNome[chave];
          if (data >= texto_(p.data_inicio) && data <= texto_(p.data_fim)) {
            idPeriodo = p.id_periodo;
          }
        });
        var registro = {
          id_dia: novoId_('DIA'), id_ano_letivo: idAno2026, data: data,
          dia_semana: nomesDia[dataObj.getUTCDay()],
          tipo_dia: tiposDia[item.tipo] || 'OUTRO', id_periodo: idPeriodo,
          equivalencia_dia_semana:
            equivalencias[Number(item.equivalencia)] || '',
          extra_regencia: 'NAO', descricao: etiqueta + ' · backup da escola',
          status: 'ATIVO'
        };
        novosDias.push(registro);
        diaChave[data] = registro;
        resultado.calendario.inseridos++;
      });
      acrescentarLote_('Calendario_Letivo', novosDias);
    }

    Object.keys(resultado).forEach(function (grupo) {
      if (grupo === 'ok') return;
      var c = resultado[grupo];
      auditar_(usuario, 'IMPORTAR_SEMENTE_2026', grupo, '',
        etiqueta + ' · inseridos ' + c.inseridos + ', atualizados ' +
        c.atualizados + ', ignorados ' + c.ignorados + ', conflitos ' +
        c.conflitos);
    });
    return resultado;
  });
}

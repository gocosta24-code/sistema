// ============================================================
// CASA OLIVEIRA - APPS SCRIPT API
//
// COMO ATUALIZAR:
// 1. Abra: docs.google.com/spreadsheets/d/12HfN3lxg-JVC-vT7_4FXC334xAakItc5jjYQt8lyCWk
// 2. Extensoes -> Apps Script
// 3. Apague tudo e cole este codigo
// 4. Salve (Ctrl+S)
// 5. Implantar -> Gerenciar implantacoes -> editar (lapis) ->
//    Versao: "Nova vers\u00e3o" -> Implantar
//    (NAO crie uma implantacao nova: o URL mudaria e o sistema pararia)
//
// As senhas em texto puro que ja estao na planilha sao convertidas para
// hash sozinhas, no primeiro login de cada pessoa. Ninguem precisa
// cadastrar senha de novo.
// ============================================================

const SHEET_ID = '12HfN3lxg-JVC-vT7_4FXC334xAakItc5jjYQt8lyCWk';

// Endereco do sistema publicado - usado no e-mail de convite
const URL_SISTEMA = 'https://gocosta24-code.github.io/sistema/';

// --- VELOCIDADE -----------------------------------------------
// Cada pedido do app e uma execucao nova do Apps Script. Abrir a planilha e
// ler a mesma aba varias vezes no mesmo pedido era o que mais pesava: agora a
// planilha abre uma vez e as abas de consulta (Tokens, Profissionais, Config,
// Feriados) sao lidas uma vez por pedido. A sessao (token) e a Config ficam
// tambem no cache do Google por alguns minutos, entre um pedido e outro.
let _SS = null;
const _MEMO = {};
function getSpreadsheet() {
  if (_SS) return _SS;
  try { _SS = SpreadsheetApp.openById(SHEET_ID); }
  catch(e) { _SS = SpreadsheetApp.getActiveSpreadsheet(); }
  return _SS;
}
// Valores de uma aba de consulta, lidos uma vez por pedido
function valoresAba(nome) {
  if (_MEMO['aba:'+nome]) return _MEMO['aba:'+nome];
  const sh = getSpreadsheet().getSheetByName(nome);
  const v = sh ? sh.getDataRange().getValues() : [];
  _MEMO['aba:'+nome] = v;
  return v;
}
function esquecerAba(nome) { delete _MEMO['aba:'+nome]; }
function cacheScript() { try { return CacheService.getScriptCache(); } catch(e) { return null; } }
function esquecerToken(tk) { const c = cacheScript(); if (c && tk) try { c.remove('tk:'+tk); } catch(e) {} }

const ABAS = {
  pacientes:      'Pacientes',
  profissionais:  'Profissionais',
  pts:            'PTS',
  avaliacoes:     'Avaliacoes',
  reunioes:       'Reunioes',
  alertas:        'Alertas',
  monitoramentos: 'Monitoramentos',
  checklists:     'Checklists',
  evolucoes:      'Evolucoes',
  espera:         'ListaEspera',
  servicos:       'Servicos',
  catalogo:       'Catalogo',
  leads:          'Leads',
  lead_historico: 'LeadHistorico',
  programas:      'Programas',
  myscore:        'MyScore',
  atelie:         'Atelie',
  documentos:     'Documentos',
  mensagens:      'Mensagens',
  orcamentos:     'Orcamentos',
  exercicios:     'Exercicios',
  prescricoes:    'Prescricoes',
  tarefas:        'Tarefas',
  financeiro_pilates:   'FinanceiroPilates',
  financeiro_terapias:  'FinanceiroTerapias',
  financeiro_parceiros: 'FinanceiroParceiros',
  mural:          'Mural',
  financeiro_servicos:  'FinanceiroServicos',
  financeiro_jornadas:  'FinanceiroJornadas',
  aprovacoes:     'Aprovacoes',
  pacotes:        'Pacotes',
};

// Onde os anexos ficam guardados no Drive da clinica. A pasta e criada
// sozinha na primeira vez; cada paciente ganha uma subpasta.
const PASTA_DOCS = 'Casa Oliveira - Documentos';

// Limite por arquivo. O Apps Script aceita ~10 MB de requisicao e o base64
// engorda o arquivo em cerca de um terco, entao 6 MB de PDF ainda cabe com
// folga.
const MAX_ARQUIVO_MB = 6;

// --- ENTRY POINTS --------------------------------------------
function doGet(e)  { return handle(e); }
function doPost(e) { return handle(e); }

function handle(e) {
  try {
    const params = e.parameter || {};
    let body = {};
    // Priority 1: GET ?data= param (main method - no CORS issues)
    if (params.data) {
      try { body = JSON.parse(decodeURIComponent(params.data)); } catch(ex) {}
    }
    // Priority 2: POST body (fallback)
    if (!body.action && e.postData && e.postData.contents) {
      try { body = JSON.parse(e.postData.contents); } catch(ex) {}
    }
    // Priority 3: individual GET params
    const action = body.action || params.action;
    const token  = body.token  || params.token;

    // Recuperacao de senha roda sem sessao - quem esqueceu a senha nao tem token
    // questionario_*: o paciente responde pelo link, sem login; quem autoriza e o codigo do link
    const SEM_LOGIN = ['login','login_paciente','solicitar_reset','redefinir_senha','questionario_info','responder_questionario'];
    if (SEM_LOGIN.indexOf(action) === -1 && !validarToken(token)) {
      return resp({ok:false, erro:'Token inv\u00e1lido ou expirado'});
    }

    // Conta de paciente so alcanca o proprio prontuario. A permissao e
    // decidida aqui pelo que esta gravado no token, nunca pelo que o
    // navegador diz ser - senao bastaria forjar o pedido para ler a ficha
    // de outra pessoa.
    const ACOES_PACIENTE = ['logout','meu_prontuario','minha_posicao','alterar_senha_paciente',
                            'meus_documentos','baixar_documento','minhas_mensagens','enviar_mensagem',
                            'meus_exercicios','meus_resultados'];
    if (SEM_LOGIN.indexOf(action) === -1) {
      const info = getInfoToken(token);
      const ehPaciente = info && info.role === 'paciente';
      if (ehPaciente && ACOES_PACIENTE.indexOf(action) === -1) {
        return resp({ok:false, erro:'Sem permiss\u00e3o'});
      }
      // 'enviar_mensagem' e dos dois lados: e como a equipe responde o
      // paciente na central de mensagens, nao e area exclusiva dele.
      const ACOES_COMPARTILHADAS = ['logout','enviar_mensagem'];
      if (!ehPaciente && ACOES_PACIENTE.indexOf(action) !== -1 && ACOES_COMPARTILHADAS.indexOf(action) === -1) {
        return resp({ok:false, erro:'Esta \u00e1rea \u00e9 do paciente'});
      }
    }

    // O CRUD generico nao confere papel: quem esta logado escreve em qualquer
    // aba. Para o catalogo isso nao serve - e cadastro da clinica, nao
    // registro de atendimento -, entao a escrita e barrada aqui, no servidor,
    // e nao so escondendo o botao na tela.
    if (ACOES_ESCRITA.indexOf(action) !== -1 && ABAS_SO_GESTAO.indexOf(body.tabela) !== -1) {
      const perfil = perfilDaEquipe(token);
      if (!perfil || perfil.role !== 'admin') {
        return resp({ok:false, erro:'S\u00f3 a gest\u00e3o pode alterar o cat\u00e1logo'});
      }
    }

    // Tarefas da Casa: a Gabriela pediu que so gestao e coordenacao tenham
    // acesso, nem leitura para o resto da equipe - por isso entra aqui e nao
    // so no ABAS_SO_GESTAO (que barra so escrita, admin-only).
    if (ACOES_TABELA.indexOf(action) !== -1 && ABAS_GESTAO_COORD.indexOf(body.tabela) !== -1) {
      const perfil = perfilDaEquipe(token);
      if (!perfil || (perfil.role !== 'admin' && perfil.role !== 'coordenador')) {
        return resp({ok:false, erro:'S\u00f3 gest\u00e3o e coordena\u00e7\u00e3o t\u00eam acesso \u00e0s tarefas'});
      }
    }

    // Financeiro (Pilates/Terapias/Parceiros): dinheiro \u00e9 mais sens\u00edvel que
    // as Tarefas - aqui nem a coordena\u00e7\u00e3o entra, s\u00f3 quem \u00e9 admin ou tem a
    // fun\u00e7\u00e3o "Administrativo" (quem preenche isso no dia a dia sem precisar
    // virar admin de tudo, igual Recep\u00e7\u00e3o decide quem alcan\u00e7a Leads).
    if (ACOES_TABELA.indexOf(action) !== -1 && ABAS_SO_ADMIN_TUDO.indexOf(body.tabela) !== -1) {
      const perfil = perfilDaEquipe(token);
      if (!perfil || (perfil.role !== 'admin' && !ehAdministracao(perfil))) {
        return resp({ok:false, erro:'S\u00f3 a gest\u00e3o e o administrativo t\u00eam acesso ao financeiro'});
      }
    }

    // Excluir cobranca e inativar aluno do Pilates: o administrativo pede,
    // so a gestao executa (depois de aprovar o pedido na tela). O historico
    // de aprovacoes nao se apaga nem se altera.
    if (ABAS_SO_ADMIN_TUDO.indexOf(body.tabela) !== -1 &&
        ((action === 'deletar' && (body.tabela === 'financeiro_pilates' || body.tabela === 'financeiro_servicos')) ||
         (action === 'atualizar' && body.tabela === 'financeiro_pilates' && body.dados && String(body.dados.status||'') === 'Inativo') ||
         (body.tabela === 'aprovacoes' && action !== 'listar' && action !== 'salvar'))) {
      const perfil = perfilDaEquipe(token);
      if (!perfil || perfil.role !== 'admin') return resp({ok:false, erro:'Isso precisa da aprova\u00e7\u00e3o da gest\u00e3o'});
    }

    // Cadastro da equipe (inclusive nivel de acesso) e exclusao de paciente:
    // so a gestao. Sem isto, qualquer login conseguiria, pela API, se dar
    // nivel admin ou apagar a ficha de alguem.
    if ((ACOES_ESCRITA.indexOf(action) !== -1 && body.tabela === 'profissionais') ||
        (action === 'deletar' && body.tabela === 'pacientes')) {
      const perfil = perfilDaEquipe(token);
      if (!perfil || perfil.role !== 'admin') return resp({ok:false, erro:'S\u00f3 a gest\u00e3o pode fazer isso'});
    }

    // Escrita no prontuario: so em paciente que a pessoa pode ver. Vale para
    // as abas clinicas e para a propria ficha (atualizar/excluir paciente).
    if (ACOES_ESCRITA.indexOf(action) !== -1 &&
        (TABELAS_CLINICAS.indexOf(body.tabela) !== -1 || (body.tabela === 'pacientes' && action !== 'salvar'))) {
      const perfil = perfilDaEquipe(token);
      if (!perfil) return resp({ok:false, erro:'Sem permiss\u00e3o'});
      if (perfil.role !== 'admin') {
        let pid = '';
        if (body.tabela === 'pacientes') pid = String(body.id||'');
        else if (action === 'salvar') pid = String((body.dados||{}).paciente_id||'');
        else { const reg = linhaPorId(ABAS[body.tabela], body.id); pid = reg ? String(reg.paciente_id||'') : ''; }
        if (pid && !podeVerPaciente(perfil, mapaPacientes()[pid])) {
          return resp({ok:false, erro:'Sem permiss\u00e3o para este paciente'});
        }
      }
    }

    // Mural da equipe: autoria carimbada pelo login; boas-vindas e conquistas
    // sao da gestao e da coordenacao; apagar, so quem escreveu ou a gestao.
    if (body.tabela === 'mural' && ACOES_ESCRITA.indexOf(action) !== -1) {
      const perfil = perfilDaEquipe(token);
      if (!perfil) return resp({ok:false, erro:'Sem permiss\u00e3o'});
      if (action === 'salvar') {
        const d = body.dados || {};
        const tipo = String(d.tipo||'recado');
        if (MURAL_TIPOS.indexOf(tipo) === -1) return resp({ok:false, erro:'Tipo inv\u00e1lido'});
        if (MURAL_SO_GESTAO.indexOf(tipo) !== -1 && perfil.role !== 'admin' && perfil.role !== 'coordenador')
          return resp({ok:false, erro:'S\u00f3 gest\u00e3o e coordena\u00e7\u00e3o publicam esse tipo'});
        if (!String(d.texto||'').trim()) return resp({ok:false, erro:'Escreva a mensagem'});
        body.dados = {tipo: tipo, texto: String(d.texto).slice(0, 600), para: String(d.para||''),
                      autor_email: perfil.email, autor_nome: perfil.nome, apoios: ''};
      } else {
        const reg = linhaPorId('Mural', body.id);
        if (action === 'atualizar') return resp({ok:false, erro:'Publica\u00e7\u00f5es do mural n\u00e3o s\u00e3o editadas'});
        if (reg && perfil.role !== 'admin' && String(reg.autor_email||'').toLowerCase() !== String(perfil.email).toLowerCase())
          return resp({ok:false, erro:'S\u00f3 quem publicou ou a gest\u00e3o pode apagar'});
      }
    }

    // Autoria da evolucao carimbada pelo servidor, a partir do login: assim
    // ninguem assina com o nome ou o registro profissional de outra pessoa
    if (action === 'salvar' && body.tabela === 'evolucoes' && body.dados) {
      const perfil = perfilDaEquipe(token);
      if (perfil) {
        body.dados.autor_email = perfil.email;
        if (perfil.nome) body.dados.autor_nome = perfil.nome;
        body.dados.autor_registro = perfil.registro || '';
      }
    }

    // Evolucao e registro clinico: so quem escreveu ou a gestao altera ou
    // apaga - a tela ja escondia o botao, mas a API aceitava de qualquer um.
    // Os registros internos da Avaliacao infantil (origem 'infantil...') sao
    // compartilhados por quem avalia a crianca e seguem a regra da propria pagina.
    if ((action === 'atualizar' || action === 'deletar') && body.tabela === 'evolucoes') {
      const perfil = perfilDaEquipe(token);
      const reg = linhaPorId('Evolucoes', body.id);
      if (!perfil) return resp({ok:false, erro:'Sem permiss\u00e3o'});
      if (reg && String(reg.origem||'').indexOf('infantil') !== 0 && perfil.role !== 'admin'
          && String(reg.autor_email||'').toLowerCase() !== String(perfil.email||'').toLowerCase()) {
        return resp({ok:false, erro:'S\u00f3 quem escreveu a evolu\u00e7\u00e3o ou a gest\u00e3o pode alterar ou excluir'});
      }
    }

    switch(action) {
      case 'login':           return resp(login(body));
      case 'login_paciente':  return resp(loginPaciente(body));
      case 'logout':          return resp(logout(token));
      case 'solicitar_reset': return resp(solicitarReset(body));
      case 'redefinir_senha': return resp(redefinirSenha(body));
      case 'meu_prontuario':  return resp(meuProntuario(token));
      case 'minha_posicao':   return resp(minhaPosicao(token));
      case 'alterar_senha_paciente': return resp(alterarSenhaPaciente(body, token));
      case 'meus_resultados': return resp(meusResultados(token));
      case 'listar':        return resp(listar(body, token));
      case 'salvar': {
        const r = salvar(body);
        // Paciente novo (nao lead): gestao e coordenacao da linha ficam sabendo
        if (r.ok && body.tabela === 'pacientes' && String(body.dados.status||'').toLowerCase() !== 'lead')
          avisarNovoPaciente(r.dados, perfilDaEquipe(token));
        return resp(r);
      }
      case 'historico_paciente': return resp(historicoPaciente(body, token));
      case 'atualizar':     return resp(atualizar(body));
      case 'deletar':       return resp(deletar(body));
      case 'listar_profs':  return resp(listarProfs(token, body));
      case 'convidar_prof': return resp(convidarProf(body, token));
      case 'alterar_senha': return resp(alterarSenha(body, token));
      case 'dar_acesso_paciente': return resp(darAcessoPaciente(body, token));
      case 'meus_documentos':   return resp(meusDocumentos(token));
      case 'baixar_documento':  return resp(baixarDocumento(body, token));
      case 'enviar_documento':  return resp(enviarDocumento(body, token));
      case 'criar_questionario':     return resp(criarQuestionario(body, token));
      case 'questionario_info':      return resp(questionarioInfo(body));
      case 'responder_questionario': return resp(responderQuestionario(body));
      case 'excluir_documento': return resp(excluirDocumento(body, token));
      case 'minhas_mensagens':  return resp(minhasMensagens(token));
      case 'enviar_mensagem':   return resp(enviarMensagem(body, token));
      case 'mensagens_paciente':return resp(mensagensPaciente(body, token));
      case 'mensagens_abertas': return resp(mensagensAbertas(token));
      case 'listar_catalogo':   return resp(listarCatalogo(token));
      case 'listar_leads':      return resp(listarLeads(token));
      case 'salvar_lead':       return resp(salvarLead(body, token));
      case 'mover_lead':        return resp(moverLead(body, token));
      case 'historico_lead':    return resp(historicoLead(body, token));
      case 'converter_lead':    return resp(converterLead(body, token));
      case 'excluir_lead':      return resp(excluirLead(body, token));
      case 'marcar_mensagem':   return resp(marcarMensagem(body, token));
      case 'obter_config':      return resp(obterConfig(token));
      case 'salvar_config':     return resp(salvarConfigClinica(body, token));
      case 'gerar_orcamento':   return resp(gerarOrcamento(body, token));
      case 'meus_exercicios':   return resp(meusExercicios(token));
      case 'meu_financeiro':    return resp(meuFinanceiro(token));
      case 'resumo_pilates':    return resp(resumoPilates(token));
      case 'salvar_capacidade_pilates': return resp(salvarCapacidadePilates(body, token));
      case 'minha_agenda':      return resp(minhaAgenda(token));
      case 'pilates_semana':    return resp(pilatesSemana(body, token));
      case 'pilates_agendar':   return resp(pilatesAgendar(body, token));
      case 'pilates_desmarcar': return resp(pilatesDesmarcar(body, token));
      case 'responder_presenca':return resp(responderPresenca(body, token));
      case 'listar_agenda':     return resp(listarAgenda(body, token));
      case 'salvar_evento':     return resp(salvarEvento(body, token));
      case 'status_evento':     return resp(statusEvento(body, token));
      case 'listar_pacotes':    return resp(listarPacotes(body, token));
      case 'salvar_pacote':     return resp(salvarPacote(body, token));
      case 'encerrar_pacote':   return resp(encerrarPacote(body, token));
      case 'excluir_pacote':    return resp(excluirPacote(body, token));
      case 'excluir_evento':    return resp(excluirEvento(body, token));
      case 'ultimas_evolucoes': return resp(ultimasEvolucoes(token));
      case 'lead_campanha':     return resp(leadCampanha(body, token));
      case 'listar_campanha':   return resp(listarCampanha(body, token));
      case 'listar_feriados':   return resp(listarFeriados(body, token));
      case 'salvar_feriado':    return resp(salvarFeriado(body, token));
      case 'excluir_feriado':   return resp(excluirFeriado(body, token));
      case 'salvar_reuniao':    return resp(salvarReuniao(body, token));
      case 'excluir_reuniao':   return resp(excluirReuniao(body, token));
      case 'criar_agendas':     return resp(criarAgendas(token));
      case 'equipe_hoje':       return resp(equipeHoje(token));
      case 'apoiar_post':       return resp(apoiarPost(body, token));
      case 'excluir_paciente':  return resp(excluirPacienteTudo(body, token));
      case 'excluir_prof':      return resp(excluirProf(body, token));
      default:              return resp({ok:false, erro:'A\u00e7\u00e3o desconhecida: '+action});
    }
  } catch(err) {
    return resp({ok:false, erro:err.toString()});
  }
}

// --- SENHAS ---------------------------------------------------
// O e-mail entra no hash como salt: duas pessoas com a mesma senha
// geram hashes diferentes.
function hashSenha(email, senha) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(email).toLowerCase().trim() + ':' + String(senha),
    Utilities.Charset.UTF_8
  );
  return bytes.map(function(b){
    return ('0' + (b & 0xFF).toString(16)).slice(-2);
  }).join('');
}

function pareceHash(v) {
  return /^[0-9a-f]{64}$/.test(String(v||''));
}

// Sem caracteres ambiguos (0/O, 1/l/I) - a pessoa digita isto vindo do e-mail
function gerarSenha() {
  const chars = 'abcdefghijkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let s = '';
  for (let i=0;i<10;i++) s += chars.charAt(Math.floor(Math.random()*chars.length));
  return s;
}

// Aceita o hash novo e, durante a transicao, a senha em texto puro que
// ainda estiver gravada. Devolve se bateu e se precisa migrar.
function conferirSenha(email, guardada, informada) {
  if (!guardada) return {ok:true, migrar:true};   // conta sem senha definida
  if (pareceHash(guardada)) {
    return {ok: guardada === hashSenha(email, informada), migrar:false};
  }
  return {ok: String(guardada) === String(informada), migrar:true};
}

// --- AUTH -----------------------------------------------------
function login(body) {
  const email = (body.email||'').toLowerCase().trim();
  const senha = body.senha||'';
  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,'Profissionais');
  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const iEmail = h.indexOf('email');
  const iSenha = h.indexOf('senha_hash');
  const iNome  = h.indexOf('nome');
  const iRole  = h.indexOf('nivel_acesso');
  const iFuncao= h.indexOf('funcao');
  const iId    = h.indexOf('id');
  const iStatus= h.indexOf('status');

  for (let i=1;i<dados.length;i++) {
    const row = dados[i];
    if ((row[iEmail]||'').toLowerCase().trim() === email) {
      if ((row[iStatus]||'').toLowerCase() === 'inativo') return {ok:false,erro:'Conta inativa'};

      const check = conferirSenha(email, row[iSenha], senha);
      if (!check.ok) return {ok:false,erro:'Senha incorreta'};

      // Migra a senha em texto puro para hash no primeiro login
      if (check.migrar && senha) {
        sheet.getRange(i+1, iSenha+1).setValue(hashSenha(email, senha));
      }

      const token = Utilities.base64Encode(email+':'+Date.now()+':'+Math.random());
      salvarToken(token, email, row[iRole]||'profissional');
      return {ok:true, token, usuario:{id:row[iId],nome:row[iNome],email:row[iEmail],
                                      role:row[iRole]||'profissional',
                                      funcao:(iFuncao===-1?'':row[iFuncao])||''}};
    }
  }
  return {ok:false, erro:'E-mail n\u00e3o encontrado'};
}

function logout(token) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('Tokens');
  if (!sheet) return {ok:true};
  const dados = sheet.getDataRange().getValues();
  for (let i=dados.length-1;i>=1;i--) {
    if (dados[i][0]===token) sheet.deleteRow(i+1);
  }
  esquecerToken(token);
  return {ok:true};
}

function salvarToken(token, email, role, refId) {
  esquecerAba('Tokens');
  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,'Tokens');
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1,1,1,5).setValues([['token','email','role','expira','ref_id']]);
  }
  const dados = sheet.getDataRange().getValues();
  // Remover tokens antigos deste email no mesmo papel: a equipe e o paciente
  // podem usar o mesmo e-mail sem derrubar um ao outro
  for (let i=dados.length-1;i>=1;i--) {
    if ((dados[i][1]||'').toLowerCase()===email.toLowerCase() &&
        String(dados[i][2]||'')===String(role)) sheet.deleteRow(i+1);
  }
  const expira = new Date(); expira.setDate(expira.getDate()+7);
  sheet.appendRow([token,email,role,expira.toISOString(), refId||'']);
}

// Sessao: procura no cache (10 min) e, se nao tiver, na aba Tokens
function sessaoDoToken(token) {
  if (!token) return null;
  if (_MEMO['tk:'+token] !== undefined) return _MEMO['tk:'+token];
  const c = cacheScript();
  let s = null;
  try { const x = c && c.get('tk:'+token); if (x) s = JSON.parse(x); } catch(e) {}
  if (!s) {
    try {
      const dados = valoresAba('Tokens');
      for (let i=1;i<dados.length;i++) {
        if (dados[i][0]===token) {
          s = {email:dados[i][1], role:dados[i][2], refId:dados[i][4]||'', expira:new Date(dados[i][3]).toISOString()};
          try { if (c) c.put('tk:'+token, JSON.stringify(s), 600); } catch(e) {}
          break;
        }
      }
    } catch(e) {}
  }
  _MEMO['tk:'+token] = s;
  return s;
}
function validarToken(token) {
  const s = sessaoDoToken(token);
  return !!s && new Date() < new Date(s.expira);
}

function getInfoToken(token) {
  const s = sessaoDoToken(token);
  return s ? {email:s.email, role:s.role, refId:s.refId} : null;
}

function alterarSenha(body, token) {
  const info = getInfoToken(token);
  if (!info) return {ok:false,erro:'Token inv\u00e1lido'};

  const nova = String(body.nova_senha||'');
  if (nova.length < 6) return {ok:false,erro:'A nova senha precisa ter ao menos 6 caracteres'};

  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,'Profissionais');
  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const iEmail = h.indexOf('email');
  const iSenha = h.indexOf('senha_hash');
  for (let i=1;i<dados.length;i++) {
    if ((dados[i][iEmail]||'').toLowerCase()===info.email.toLowerCase()) {
      // Sem esta conferencia, quem alcanca uma sessao aberta troca a senha
      const check = conferirSenha(info.email, dados[i][iSenha], String(body.senha_atual||''));
      if (!check.ok) return {ok:false,erro:'Senha atual incorreta'};

      sheet.getRange(i+1, iSenha+1).setValue(hashSenha(info.email, nova));
      return {ok:true};
    }
  }
  return {ok:false,erro:'Usu\u00e1rio n\u00e3o encontrado'};
}

// --- RECUPERACAO DE SENHA -------------------------------------
// Link de uso unico por e-mail, valido por 1 hora. Enviar uma senha nova
// pronta deixaria ela guardada na caixa de entrada para sempre.
const RESET_VALIDADE_MIN = 60;
const RESET_INTERVALO_MIN = 2;   // espera minima entre dois pedidos

function acharProfissional(email) {
  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,'Profissionais');
  const dados = valoresAba('Profissionais');
  if (!dados.length) return null;
  const h = dados[0];
  const iEmail = h.indexOf('email');
  for (let i=1;i<dados.length;i++) {
    if ((dados[i][iEmail]||'').toLowerCase().trim() === String(email).toLowerCase().trim()) {
      return {linha:i+1, row:dados[i], h:h, sheet:sheet};
    }
  }
  return null;
}

function solicitarReset(body) {
  const email = String(body.email||'').toLowerCase().trim();
  // Resposta sempre igual: dizer "e-mail n\u00e3o encontrado" revelaria quem
  // tem conta para qualquer pessoa que chutasse enderecos.
  const generica = {ok:true};
  if (!email) return generica;

  // A area do paciente usa o mesmo caminho: serve tanto para definir a senha
  // no primeiro acesso quanto para recupera-la depois
  const ehPaciente = String(body.tipo||'') === 'paciente';

  let nomePessoa = '';
  if (ehPaciente) {
    const pac = acharPacientePorEmail(email);
    if (!pac) return generica;
    if (String(pac.obj.acesso||'').toLowerCase() === 'bloqueado') return generica;
    nomePessoa = pac.obj.nome || '';
  } else {
    const prof = acharProfissional(email);
    if (!prof) return generica;
    const iStatus = prof.h.indexOf('status');
    if ((prof.row[iStatus]||'').toLowerCase() === 'inativo') return generica;
    nomePessoa = prof.row[prof.h.indexOf('nome')] || '';
  }

  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,'Resets');
  if (sheet.getLastRow() === 0) sheet.appendRow(['token','email','expira','usado','criado_em','tipo']);

  const dados = sheet.getDataRange().getValues();
  const agora = new Date();

  // Trava simples contra alguem disparar dezenas de e-mails
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][1]||'').toLowerCase() === email && dados[i][4]) {
      const criado = new Date(dados[i][4]);
      if (!isNaN(criado) && (agora - criado) < RESET_INTERVALO_MIN*60*1000) return generica;
    }
  }

  // Invalida pedidos anteriores desta pessoa
  for (let i=dados.length-1;i>=1;i--) {
    if (String(dados[i][1]||'').toLowerCase() === email) sheet.deleteRow(i+1);
  }

  const token = gerarTokenReset();
  const expira = new Date(agora.getTime() + RESET_VALIDADE_MIN*60*1000);
  sheet.appendRow([token, email, expira.toISOString(), '', agora.toISOString(),
                   ehPaciente ? 'paciente' : 'equipe']);

  const link = URL_SISTEMA + '?reset=' + encodeURIComponent(token) +
               (ehPaciente ? '&area=paciente' : '');
  try {
    MailApp.sendEmail({
      to: email,
      subject: 'Sua senha \u2014 Casa Oliveira',
      htmlBody: '<div style="font-family:Arial,sans-serif;max-width:480px">' +
        '<h2 style="color:#1d6b58">Casa Oliveira</h2>' +
        '<p>Ol\u00e1, <strong>' + nomePessoa + '</strong>!</p>' +
        '<p>Use o bot\u00e3o abaixo para criar sua senha de acesso.</p>' +
        '<p style="margin:24px 0"><a href="' + link + '" ' +
        'style="background:#1d6b58;color:#fff;padding:12px 22px;border-radius:8px;' +
        'text-decoration:none;display:inline-block">Criar minha senha</a></p>' +
        '<p style="color:#666;font-size:13px">O link vale por ' + RESET_VALIDADE_MIN +
        ' minutos e s\u00f3 pode ser usado uma vez.</p>' +
        '<p style="color:#666;font-size:13px">Se n\u00e3o foi voc\u00ea que pediu, ignore este ' +
        'e-mail \u2014 sua senha atual continua valendo.</p>' +
        '</div>'
    });
  } catch(e) { /* sem cota de e-mail: o pedido fica registrado mesmo assim */ }

  return generica;
}

function gerarTokenReset() {
  const bytes = Utilities.getUuid().replace(/-/g,'');
  return bytes + Math.floor(Math.random()*1e9).toString(36);
}

function redefinirSenha(body) {
  const token = String(body.token_reset||'');
  const nova  = String(body.nova_senha||'');
  if (!token) return {ok:false, erro:'Link inv\u00e1lido'};
  if (nova.length < 6) return {ok:false, erro:'A nova senha precisa ter ao menos 6 caracteres'};

  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('Resets');
  if (!sheet) return {ok:false, erro:'Link inv\u00e1lido ou expirado'};

  const dados = sheet.getDataRange().getValues();
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][0]) !== token) continue;

    if (dados[i][3]) return {ok:false, erro:'Este link j\u00e1 foi usado. Pe\u00e7a um novo.'};
    if (new Date() >= new Date(dados[i][2])) return {ok:false, erro:'Este link expirou. Pe\u00e7a um novo.'};

    const email = String(dados[i][1]||'');
    const tipo = String(dados[i][5]||'equipe');

    if (tipo === 'paciente') {
      const pac = acharPacientePorEmail(email);
      if (!pac) return {ok:false, erro:'Cadastro n\u00e3o encontrado'};
      let iS = pac.h.indexOf('senha_hash');
      if (iS === -1) {
        pac.h.push('senha_hash');
        iS = pac.h.length - 1;
        pac.sheet.getRange(1, iS+1).setValue('senha_hash');
      }
      pac.sheet.getRange(pac.linha, iS+1).setValue(hashSenha(email, nova));
      let iA = pac.h.indexOf('acesso');
      if (iA === -1) {
        pac.h.push('acesso');
        iA = pac.h.length - 1;
        pac.sheet.getRange(1, iA+1).setValue('acesso');
      }
      pac.sheet.getRange(pac.linha, iA+1).setValue('Liberado');
    } else {
      const prof = acharProfissional(email);
      if (!prof) return {ok:false, erro:'Usu\u00e1rio n\u00e3o encontrado'};
      const iSenha = prof.h.indexOf('senha_hash');
      prof.sheet.getRange(prof.linha, iSenha+1).setValue(hashSenha(email, nova));
    }

    sheet.getRange(i+1, 4).setValue(new Date().toISOString());   // marca como usado

    // Derruba as sessoes abertas: se a conta foi acessada por outra pessoa,
    // trocar a senha sozinho nao a colocaria para fora.
    const st = ss.getSheetByName('Tokens');
    if (st) {
      const td = st.getDataRange().getValues();
      for (let j=td.length-1;j>=1;j--) {
        if (String(td[j][1]||'').toLowerCase() === email.toLowerCase()) { esquecerToken(td[j][0]); st.deleteRow(j+1); }
      }
    }
    return {ok:true};
  }
  return {ok:false, erro:'Link inv\u00e1lido ou expirado'};
}


// --- AREA DO PACIENTE -----------------------------------------
// Regra que sustenta tudo aqui: o paciente e identificado pelo ref_id
// gravado no token no momento do login. Nenhuma funcao desta secao aceita
// id vindo do navegador - e o que impede alguem de pedir a ficha alheia.

function acharPacientePorEmail(email) {
  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,'Pacientes');
  const dados = sheet.getDataRange().getValues();
  if (dados.length < 2) return null;
  const h = dados[0];
  const iEmail = h.indexOf('email');
  if (iEmail === -1) return null;
  const alvo = String(email).toLowerCase().trim();
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][iEmail]||'').toLowerCase().trim() === alvo) {
      const o = {}; h.forEach((k,j)=>o[k]=dados[i][j]);
      return {obj:o, linha:i+1, h:h, sheet:sheet};
    }
  }
  return null;
}

function acharPacientePorId(id) {
  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,'Pacientes');
  const dados = sheet.getDataRange().getValues();
  if (dados.length < 2) return null;
  const h = dados[0];
  const iId = h.indexOf('id');
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][iId]) === String(id)) {
      const o = {}; h.forEach((k,j)=>o[k]=dados[i][j]);
      return {obj:o, linha:i+1, h:h, sheet:sheet};
    }
  }
  return null;
}

// Cria o cadastro minimo de paciente que da acesso ao portal a um lead,
// antes da conversao de verdade. status 'Lead' e o que faz o portal mostrar
// so orcamento e mensagens (ver abrirPortal no index.html) - converterLead()
// e quem troca para 'Ativo' quando o lead vira cliente, sem trocar de
// cadastro nem perder o historico de mensagens que ja rolou.
function criarPacienteLead(dados) {
  const sheet = getOuCria(getSpreadsheet(), 'Pacientes');
  let h = sheet.getLastRow() ? sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0] : [];
  if (!h.length) {
    h = ['id','nome','email','telefone','data_nascimento','linha','status','criado_em','criado_por'];
    sheet.appendRow(h);
  }
  const valores = Object.assign({}, dados, {
    id: 'pac_' + Date.now() + '_' + Math.floor(Math.random()*9999),
    status: 'Lead', acesso: 'Liberado', criado_em: new Date().toISOString()
  });
  const novos = Object.keys(valores).filter(function(k){ return h.indexOf(k) === -1; });
  if (novos.length) {
    h = h.concat(novos);
    sheet.getRange(1,1,1,h.length).setValues([h]);
  }
  sheet.appendRow(h.map(function(k){ return valores[k] === undefined ? '' : valores[k]; }));
  return valores.id;
}

function loginPaciente(body) {
  const email = String(body.email||'').toLowerCase().trim();
  const senha = String(body.senha||'');
  if (!email || !senha) return {ok:false, erro:'Informe e-mail e senha'};

  const achado = acharPacientePorEmail(email);
  // Mesma mensagem para e-mail inexistente e senha errada: dizer qual dos
  // dois falhou revelaria quem e paciente da clinica
  const generico = {ok:false, erro:'E-mail ou senha incorretos'};
  if (!achado) return generico;

  const p = achado.obj;
  if (!p.senha_hash) return {ok:false, erro:'Seu acesso ainda n\u00e3o foi liberado. Fale com a cl\u00ednica.'};
  if (String(p.acesso||'').toLowerCase() === 'bloqueado') return {ok:false, erro:'Acesso bloqueado. Fale com a cl\u00ednica.'};

  const check = conferirSenha(email, p.senha_hash, senha);
  if (!check.ok) return generico;
  if (check.migrar) {
    const iSenha = achado.h.indexOf('senha_hash');
    achado.sheet.getRange(achado.linha, iSenha+1).setValue(hashSenha(email, senha));
  }

  const token = Utilities.base64Encode('pac:'+email+':'+Date.now()+':'+Math.random());
  salvarToken(token, email, 'paciente', p.id);
  return {ok:true, token, usuario:{nome:p.nome, email:p.email, role:'paciente'}};
}

// Devolve so o que a clinica escolheu comunicar. O prontuario tecnico -
// checklists, PTS interno, evolucoes - nao sai daqui.
function meuProntuario(token) {
  const info = getInfoToken(token);
  if (!info || info.role !== 'paciente' || !info.refId) return {ok:false, erro:'Sess\u00e3o inv\u00e1lida'};

  const achado = acharPacientePorId(info.refId);
  if (!achado) return {ok:false, erro:'Cadastro n\u00e3o encontrado'};
  const p = achado.obj;

  // Funcao e registro do terapeuta, para o paciente saber quem o atende e
  // com que credencial - "Dr. Paulo" sozinho diz pouco
  let terapeutaFuncao = '', terapeutaRegistro = '';
  if (p.terapeuta_nome) {
    const ssp = getSpreadsheet();
    const sp = ssp.getSheetByName('Profissionais');
    if (sp && sp.getLastRow() > 1) {
      const dp = sp.getDataRange().getValues();
      const hp = dp[0];
      const iNome = hp.indexOf('nome'), iFun = hp.indexOf('funcao'), iReg = hp.indexOf('registro');
      const alvo = terapeutasDoPaciente(p)[0] || '';
      for (let i=1;i<dp.length;i++) {
        if (String(dp[i][iNome]||'').trim().toLowerCase() === alvo) {
          terapeutaFuncao  = iFun >= 0 ? (dp[i][iFun]||'') : '';
          terapeutaRegistro = iReg >= 0 ? (dp[i][iReg]||'') : '';
          break;
        }
      }
    }
  }

  return {ok:true, dados:{
    nome: p.nome,
    linha: p.linha,
    terapeuta_nome: p.terapeuta_nome,
    terapeuta_funcao: terapeutaFuncao,
    terapeuta_registro: terapeutaRegistro,
    servicos: p.servicos,
    status: p.status,
    plano: p.plano_paciente || '',
    plano_atualizado_em: p.plano_atualizado_em || '',
    orientacoes: p.orientacoes_paciente || '',
    proximo_contato: p.proximo_contato || '',
  }};
}

// Pagamentos do proprio paciente: as mesmas linhas do Financeiro (Pilates e
// Servicos), achadas pelo paciente_id ou, nas linhas antigas, pelo nome.
// So sai o que interessa ao paciente; nada de repasse ou de outros clientes.
function nomeComparavel(s) {
  return String(s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/\s+/g,' ').trim();
}
function meuFinanceiro(token) {
  const info = getInfoToken(token);
  if (!info || info.role !== 'paciente' || !info.refId) return {ok:false, erro:'Sess\u00e3o inv\u00e1lida'};
  const achado = acharPacientePorId(info.refId);
  if (!achado) return {ok:false, erro:'Cadastro n\u00e3o encontrado'};
  const p = achado.obj, alvo = nomeComparavel(p.nome);
  const ss = getSpreadsheet();
  const meu = function(r){ return String(r.paciente_id||'') === String(p.id) || (alvo && nomeComparavel(r.nome||r.paciente) === alvo); };
  const campos = ['id','mes','data','nome','paciente','paciente_id','plano','servico','sessoes','profissional','valor','valor_plano','dia_vencimento','pago','data_pagamento','forma_pagamento'];
  const enxuto = function(r, origem){ const o = {origem_tabela:origem}; campos.forEach(function(k){ if (r[k] !== undefined) o[k] = r[k]; }); return o; };
  const itens = [];
  lerAba(getOuCria(ss, ABAS.financeiro_pilates)).filter(meu).forEach(function(r){ if (String(r.status||'') !== 'Inativo' || String(r.pago||'').toLowerCase()==='sim') itens.push(enxuto(r,'pilates')); });
  lerAba(getOuCria(ss, ABAS.financeiro_servicos)).filter(meu).forEach(function(r){ itens.push(enxuto(r,'servicos')); });
  const cfg = lerConfig();
  return {ok:true, dados:{paciente_id:p.id, nome:p.nome, pix_chave:cfg.pix_chave||'', pix_nome:cfg.pix_nome||'', itens:itens}};
}

// --- AGENDA NA AREA DO PACIENTE --------------------------------
// O paciente ve so as proprias sessoes (tag paciente_id), confirma presenca
// ou avisa que nao vem. O aviso vira mensagem em aberto na central, marca o
// evento (titulo com "[Nao vem]") e manda e-mail para a profissional.
function salaDaDescricao(desc) {
  const m = String(desc||'').match(/^Sala:\s*(.+)$/m);
  return m ? m[1].trim() : '';
}
function sessoesDoPaciente(pacienteId, de, ate) {
  const out = [];
  equipeComAgenda().forEach(function(prof) {
    if (!prof.agenda_id) return;
    const cal = agendaDe(prof);
    if (!cal) return;
    cal.getEvents(de, ate).forEach(function(ev) {
      if (String(ev.getTag('paciente_id')||'') !== String(pacienteId) || ev.isAllDayEvent()) return;
      out.push({ev: ev, prof: prof});
    });
  });
  out.sort(function(a,b){ return a.ev.getStartTime() - b.ev.getStartTime(); });
  return out;
}
function minhaAgenda(token) {
  const info = getInfoToken(token);
  if (!info || info.role !== 'paciente' || !info.refId) return {ok:false, erro:'Sessão inválida'};
  const agora = new Date(), ate = new Date(agora.getTime() + 35*86400000);
  const dados = sessoesDoPaciente(info.refId, agora, ate).map(function(x) {
    const ev = x.ev;
    return {id: ev.getId(), agenda_email: x.prof.email, profissional: x.prof.nome,
      inicio: ev.getStartTime().toISOString(), fim: ev.getEndTime().toISOString(),
      servico: ev.getTag('servico') || '', sala: salaDaDescricao(ev.getDescription()),
      status: ev.getTag('status') || '', aviso: ev.getTag('aviso_paciente') || '',
      confirmado_paciente: ev.getTag('confirmado_paciente') || ''};
  }).filter(function(e){ return e.status !== 'falta' && e.status !== 'justificada'; });
  return {ok:true, dados: dados};
}
// =============================================================
// PILATES NA AREA DO ALUNO
// Grade de aulas (Config > grade_pilates, montada no Mapa de Pilates):
// [{email, dow 1-6, hora 'HH:MM', dur minutos}]. O aluno ve as aulas da
// semana com as vagas livres (nunca o nome de quem esta na turma). Quem tem
// plano flexivel (Pacientes > pilates_flex = aulas por semana) agenda e
// desmarca sozinho, dentro do limite da semana.
// =============================================================
function gradePilates() {
  try { const g = JSON.parse(String(lerConfig().grade_pilates || '[]')); return Array.isArray(g) ? g : []; } catch(e) { return []; }
}
function numCfg(k, padrao) { const v = Number(lerConfig()[k]); return isFinite(v) && v >= 0 && String(lerConfig()[k]||'') !== '' ? v : padrao; }
function alunoPilates(info) {
  if (!info || info.role !== 'paciente' || !info.refId) return null;
  const achado = acharPacientePorId(info.refId);
  if (!achado) return null;
  const p = achado.obj;
  return {id: String(p.id), nome: p.nome, flex: parseInt(p.pilates_flex, 10) || 0,
    vezes: parseInt(p.pilates_vezes, 10) || 0, linhas: String(p.linha||'').toLowerCase()};
}
// ── Reposicoes do horario fixo ──
// Desmarcar com antecedencia (pilates_desmarcar_horas, padrao 12) nao conta
// falta (vira ausencia justificada) e gera um credito de reposicao, ate o
// limite do mes do plano (pilates_repos_mapa: {"1":1,"2":2,...}; padrao =
// aulas por semana). O credito vale pilates_repos_prazo_dias (padrao 30)
// a partir da aula desmarcada. A reposicao e marcada na grade, como no
// plano flexivel, e leva "Reposição: ... [rp:id]" na descricao.
function regrasRepos() {
  let mapa = {}; try { mapa = JSON.parse(String(lerConfig().pilates_repos_mapa || '{}')) || {}; } catch(e) {}
  return {desmarcar_h: numCfg('pilates_desmarcar_horas', 12), prazo_dias: numCfg('pilates_repos_prazo_dias', 30), mapa: mapa};
}
function vezesDoAluno(a, sessoes) {
  if (a.vezes) return a.vezes;
  if (a.flex) return a.flex;
  // Sem cadastro: conta as aulas fixas (nao reposicao) da semana que vem
  const seg = inicioSemana(new Date(Date.now() + 7*86400000)), fim = new Date(seg.getTime() + 7*86400000);
  return sessoes.filter(function(x){ const t = x.ev.getStartTime(); return t >= seg && t < fim && ehAulaPilates(x.ev) && !/\[rp:/.test(x.ev.getDescription()||'') && x.ev.getTag('origem') !== 'aluno_flex'; }).length || 1;
}
function reposDoAluno(a) {
  const R = regrasRepos(), agora = new Date();
  const de = new Date(agora.getTime() - (R.prazo_dias + 40)*86400000), ate = new Date(agora.getTime() + 60*86400000);
  const sess = sessoesDoPaciente(a.id, de, ate).filter(function(x){ return ehAulaPilates(x.ev); });
  const vezes = vezesDoAluno(a, sess);
  const limite = R.mapa[String(vezes)] !== undefined && R.mapa[String(vezes)] !== '' ? Number(R.mapa[String(vezes)]) : vezes;
  const usos = {};
  sess.forEach(function(x){ if (ausente(x.ev)) return; const m = String(x.ev.getDescription()||'').match(/\[rp:([^\]]+)\]/); if (m) usos[m[1]] = x.ev.getStartTime().toISOString(); });
  const tz = Session.getScriptTimeZone(), mesAtual = Utilities.formatDate(agora, tz, 'yyyy-MM');
  const creditos = sess.filter(function(x){ return x.ev.getTag('credito_repos') === '1'; }).map(function(x){
    const t = x.ev.getStartTime(), val = new Date(t.getTime() + R.prazo_dias*86400000);
    return {id: x.ev.getId(), email: x.prof.email, data: t.toISOString(), mes: Utilities.formatDate(t, tz, 'yyyy-MM'),
      validade: val.toISOString(), usado: usos[x.ev.getId()] || '', vencido: !usos[x.ev.getId()] && val < agora};
  });
  return {vezes: vezes, limite: limite, desmarcar_h: R.desmarcar_h, prazo_dias: R.prazo_dias,
    usadas_mes: creditos.filter(function(c){ return c.mes === mesAtual; }).length,
    creditos: creditos.sort(function(x,y){ return x.data < y.data ? -1 : 1; })};
}
function creditosDoMes(rp, quando) {
  const mes = Utilities.formatDate(quando, Session.getScriptTimeZone(), 'yyyy-MM');
  return rp.creditos.filter(function(c){ return c.mes === mes; }).length;
}
function inicioSemana(d) { const x = new Date(d); x.setHours(0,0,0,0); const dw = x.getDay(); x.setDate(x.getDate() - (dw === 0 ? 6 : dw - 1)); return x; }
function ehAulaPilates(ev) { return /pilates/i.test(String(ev.getTag('servico')||'')) && ev.getTag('tipo') !== 'reuniao' && !ev.isAllDayEvent(); }
function ausente(ev) { const st = ev.getTag('status'); return st === 'falta' || st === 'justificada'; }
// Monta as aulas de uma semana: [{email, prof, inicio, fim, vagas, ocupadas, minha...}]
function aulasDaSemana(seg, pid) {
  const grade = gradePilates(); if (!grade.length) return [];
  const fim = new Date(seg.getTime() + 7*86400000);
  const equipe = equipeComAgenda(), out = [], agora = new Date();
  const porEmail = {};
  grade.forEach(function(g){ const em = String(g.email||'').toLowerCase(); (porEmail[em] = porEmail[em] || []).push(g); });
  Object.keys(porEmail).forEach(function(em) {
    const prof = equipe.filter(function(p){ return p.email === em; })[0]; if (!prof) return;
    const cal = agendaDe(prof); if (!cal) return;
    const evs = cal.getEvents(seg, fim).filter(function(ev){ return !ev.isAllDayEvent(); });
    const vagas = capacidadeDaProf(em, 'Pilates');
    for (let k = 0; k < 7; k++) {
      const dia = new Date(seg.getTime() + k*86400000), dow = dia.getDay();
      porEmail[em].filter(function(g){ return Number(g.dow) === dow; }).forEach(function(g) {
        const hm = String(g.hora||'').split(':'); const ini = new Date(dia); ini.setHours(Number(hm[0])||0, Number(hm[1])||0, 0, 0);
        const f = new Date(ini.getTime() + (Number(g.dur)||50)*60000);
        if (feriadoDoDia(ini, em)) return;
        const aqui = evs.filter(function(ev){ return ev.getStartTime() < f && ev.getEndTime() > ini; });
        const bloqueado = aqui.some(function(ev){ return ev.getTag('tipo') === 'reuniao' || !/pilates/i.test(String(ev.getTag('servico')||'')); });
        const turma = aqui.filter(function(ev){ return ehAulaPilates(ev) && !ausente(ev); });
        const minha = pid ? turma.filter(function(ev){ return String(ev.getTag('paciente_id')||'') === String(pid); })[0] : null;
        out.push({email: em, prof: String(prof.nome||'').split(' ')[0], inicio: ini.toISOString(), fim: f.toISOString(),
          vagas: vagas, ocupadas: Math.min(vagas, turma.length), livres: bloqueado ? 0 : Math.max(0, vagas - turma.length),
          bloqueado: bloqueado, passou: ini < agora,
          minha: minha ? {id: minha.getId(), flex: minha.getTag('origem') === 'aluno_flex', aviso: !!minha.getTag('aviso_paciente'),
            repos: /\[rp:/.test(minha.getDescription()||''), repos_aluno: minha.getTag('origem') === 'aluno_repos'} : null});
      });
    }
  });
  return out.sort(function(a,b){ return a.inicio < b.inicio ? -1 : a.inicio > b.inicio ? 1 : (a.prof < b.prof ? -1 : 1); });
}
function minhasAulasNaSemana(pid, seg) {
  const fim = new Date(seg.getTime() + 7*86400000);
  return sessoesDoPaciente(pid, seg, fim).filter(function(x){ return ehAulaPilates(x.ev) && !ausente(x.ev); }).length;
}
function pilatesSemana(body, token) {
  const a = alunoPilates(getInfoToken(token));
  if (!a) return {ok:false, erro:'Sessão inválida'};
  const ref = body.de ? new Date(String(body.de).slice(0,10) + 'T12:00:00') : new Date();
  const seg = inicioSemana(ref);
  const aulas = aulasDaSemana(seg, a.id);
  return {ok:true, dados: {semana: Utilities.formatDate(seg, Session.getScriptTimeZone(), 'yyyy-MM-dd'), aulas: aulas,
    flex: a.flex, usadas: a.flex ? minhasAulasNaSemana(a.id, seg) : 0,
    antecedencia_h: numCfg('pilates_antecedencia_horas', 2), cancelar_h: numCfg('pilates_cancelar_horas', 6),
    tem_grade: gradePilates().length > 0, repos: a.flex ? null : reposDoAluno(a)}};
}
function pilatesAgendar(body, token) {
  const a = alunoPilates(getInfoToken(token));
  if (!a) return {ok:false, erro:'Sessão inválida'};
  const ini = new Date(body.inicio), em = String(body.email||'').toLowerCase();
  let credito = null;
  if (!a.flex) {
    // Horario fixo: so agenda reposicao, com um credito valido
    const rp = reposDoAluno(a);
    const livres = rp.creditos.filter(function(c){ return !c.usado && !c.vencido; });
    credito = (body.repos_de ? livres.filter(function(c){ return c.id === body.repos_de; })[0] : null) || livres[0];
    if (!credito) return {ok:false, erro:'Você não tem reposição disponível. Ela aparece quando você desmarca uma aula com antecedência.'};
    if (ini > new Date(credito.validade)) return {ok:false, erro:'Essa reposição vale até ' + Utilities.formatDate(new Date(credito.validade), Session.getScriptTimeZone(), 'dd/MM') + '. Escolha uma aula até essa data.'};
  }
  if (isNaN(ini)) return {ok:false, erro:'Horário inválido'};
  const antec = numCfg('pilates_antecedencia_horas', 2);
  if (ini.getTime() - Date.now() < antec*3600000) return {ok:false, erro:'Dá para agendar até ' + antec + ' horas antes da aula.'};
  if (ini.getTime() - Date.now() > 35*86400000) return {ok:false, erro:'Dá para agendar com até 5 semanas de antecedência.'};
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const seg = inicioSemana(ini);
    const aula = aulasDaSemana(seg, a.id).filter(function(x){ return x.email === em && x.inicio === ini.toISOString(); })[0];
    if (!aula) return {ok:false, erro:'Essa aula não está na grade.'};
    if (aula.minha) return {ok:false, erro:'Você já está nessa aula.'};
    if (aula.livres <= 0) return {ok:false, lotado:true, erro:'Essa turma acabou de lotar. Escolha outro horário.'};
    if (a.flex) {
      const usadas = minhasAulasNaSemana(a.id, seg);
      if (usadas >= a.flex) return {ok:false, erro:'Você já agendou ' + usadas + ' de ' + a.flex + (a.flex === 1 ? ' aula' : ' aulas') + ' desta semana.'};
    }
    const prof = equipeComAgenda().filter(function(p){ return p.email === em; })[0];
    const cal = prof ? agendaDe(prof) : null;
    if (!cal) return {ok:false, erro:'Agenda da instrutora indisponível. Fale com a recepção.'};
    const tz = Session.getScriptTimeZone();
    const desc = credito ? 'Sala: Pilates\nReposição: sessão de ' + Utilities.formatDate(new Date(credito.data), tz, 'dd/MM') + ' [rp:' + credito.id + ']\nAgendada pelo aluno'
                         : 'Sala: Pilates\nAgendada pelo aluno (plano flexível)';
    const ev = cal.createEvent(tituloEvento(a.nome, 'Pilates'), ini, new Date(aula.fim), {description: desc});
    ev.setTag('origem', credito ? 'aluno_repos' : 'aluno_flex'); ev.setTag('paciente_id', a.id); ev.setTag('servico', 'Pilates');
    ev.setTag('marcado_por', 'aluno'); ev.setTag('status', 'confirmado'); ev.setTag('confirmado_paciente', new Date().toISOString());
    return {ok:true, id: ev.getId()};
  } finally { lock.releaseLock(); }
}
function pilatesDesmarcar(body, token) {
  const a = alunoPilates(getInfoToken(token));
  if (!a) return {ok:false, erro:'Sessão inválida'};
  const prof = equipeComAgenda().filter(function(p){ return p.email === String(body.email||'').toLowerCase(); })[0];
  const cal = prof ? agendaDe(prof) : null;
  const ev = cal ? cal.getEventById(body.evento_id) : null;
  if (!ev || String(ev.getTag('paciente_id')||'') !== a.id) return {ok:false, erro:'Aula não encontrada'};
  const origem = ev.getTag('origem');
  if (origem === 'aluno_flex') {
    const h = numCfg('pilates_cancelar_horas', 6);
    if (ev.getStartTime().getTime() - Date.now() < h*3600000) return {ok:false, erro:'Faltam menos de ' + h + ' horas para a aula. Para desmarcar agora, fale com a recepção.'};
    ev.deleteEvent();
    return {ok:true};
  }
  // Horario fixo (ou reposicao): desmarcar com antecedencia nao conta falta
  const R = regrasRepos();
  if (ev.getStartTime().getTime() - Date.now() < R.desmarcar_h*3600000)
    return {ok:false, tarde:true, erro:'Faltam menos de ' + R.desmarcar_h + ' horas para a aula: desmarcando agora, conta como falta. Se não puder vir, avise a recepção.'};
  if (origem === 'aluno_repos') { ev.deleteEvent(); return {ok:true, devolvido:true}; }   // a reposicao volta a ficar disponivel
  if (ehAulaPilates(ev) && /\[rp:/.test(ev.getDescription()||'')) { ev.deleteEvent(); return {ok:true, devolvido:true}; }
  const rp = reposDoAluno(a);
  const temCredito = creditosDoMes(rp, ev.getStartTime()) < rp.limite;
  ev.setTag('status', 'justificada');
  ev.setTag('desmarcado_aluno', new Date().toISOString());
  ev.setTag('aviso_paciente', new Date().toISOString() + ' | desmarcou pela área do aluno');
  if (temCredito) ev.setTag('credito_repos', '1');
  if (!/^\[Não vem\] /.test(ev.getTitle())) ev.setTitle('[Não vem] ' + ev.getTitle());
  return {ok:true, credito: temCredito ? ev.getId() : '', limite: rp.limite,
    validade: temCredito ? new Date(ev.getStartTime().getTime() + R.prazo_dias*86400000).toISOString() : ''};
}

function responderPresenca(body, token) {
  const info = getInfoToken(token);
  if (!info || info.role !== 'paciente' || !info.refId) return {ok:false, erro:'Sessão inválida'};
  const prof = equipeComAgenda().filter(function(p){ return p.email === String(body.agenda_email||'').toLowerCase(); })[0];
  const cal = prof ? agendaDe(prof) : null;
  const ev = cal ? cal.getEventById(body.evento_id) : null;
  // So mexe em sessao que e do proprio paciente
  if (!ev || String(ev.getTag('paciente_id')||'') !== String(info.refId)) return {ok:false, erro:'Sessão não encontrada'};
  if (ev.getStartTime() < new Date()) return {ok:false, erro:'Esse horário já passou'};
  const agora = new Date().toISOString();
  const tz = Session.getScriptTimeZone();
  const quando = Utilities.formatDate(ev.getStartTime(), tz, "EEE dd/MM 'às' HH:mm");
  const pac = (acharPacientePorId(info.refId) || {}).obj || {};
  if (body.resposta === 'confirmar') {
    ev.setTag('confirmado_paciente', agora);
    ev.setTag('aviso_paciente', '');
    if (!ev.getTag('status')) ev.setTag('status', 'confirmado');
    if (/^\[Não vem\] /.test(ev.getTitle())) ev.setTitle(ev.getTitle().replace(/^\[Não vem\] /, ''));
    return {ok:true};
  }
  if (body.resposta !== 'nao_vou') return {ok:false, erro:'Resposta inválida'};
  const motivo = String(body.motivo||'').trim().slice(0, 500);
  ev.setTag('aviso_paciente', agora + (motivo ? ' | ' + motivo : ''));
  ev.setTag('confirmado_paciente', '');
  if (ev.getTag('status') === 'confirmado') ev.setTag('status', '');
  if (!/^\[Não vem\] /.test(ev.getTitle())) ev.setTitle('[Não vem] ' + ev.getTitle());
  // Vira mensagem em aberto na central, para a recepção remarcar
  const sheet = abaMensagens(), h = cabecalhoMensagens(sheet);
  const texto = 'Aviso: não poderei comparecer na sessão de ' + quando + ' com ' + prof.nome + '.' + (motivo ? '\nMotivo: ' + motivo : '');
  const valores = {id:'msg_' + Date.now() + '_' + Math.floor(Math.random()*9999), paciente_id: info.refId, de:'paciente',
    autor_email: info.email, autor_nome: pac.nome || '', texto: texto, criado_em: agora, status:'aberta'};
  sheet.appendRow(h.map(function(k){ return valores[k] === undefined ? '' : valores[k]; }));
  try {
    MailApp.sendEmail(prof.email, (pac.nome||'Paciente') + ' avisou que não vem (' + quando + ')',
      (pac.nome||'O paciente') + ' avisou pela área do paciente que não poderá comparecer na sessão de ' + quando + '.' +
      (motivo ? '\n\nMotivo: ' + motivo : '') + '\n\nO horário continua na agenda marcado como "[Não vem]". Remarque ou libere a vaga pelo sistema.');
  } catch (e) { /* e-mail e extra; o aviso ja esta na central */ }
  return {ok:true};
}

// --- BACKUP SEMANAL DA PLANILHA ---------------------------------
// A planilha e o banco de dados do sistema: prontuarios, agenda, financeiro.
// Toda segunda de madrugada uma copia inteira vai para a pasta
// "Backups do Sistema Casa Oliveira" no Drive da clinica, e ficam as 12 mais
// recentes (cerca de 3 meses). Rode instalarBackup() uma vez no editor para
// ligar; fazerBackup() pode ser rodada a mao a qualquer momento.
// Atencao: a copia tem tudo, inclusive a parte reservada das evolucoes.
// A pasta deve ficar so com a gestao.
const PASTA_BACKUP = 'Backups do Sistema Casa Oliveira';
const BACKUPS_MANTIDOS = 12;
function instalarBackup() {
  ScriptApp.getProjectTriggers().forEach(function(t){ if (t.getHandlerFunction() === 'fazerBackup') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('fazerBackup').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(3).create();
  const r = fazerBackup();
  return 'Backup ligado: toda segunda por volta das 3h. Primeira copia feita agora: ' + r;
}
function fazerBackup() {
  const achadas = DriveApp.getFoldersByName(PASTA_BACKUP);
  const pasta = achadas.hasNext() ? achadas.next() : DriveApp.createFolder(PASTA_BACKUP);
  const hoje = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd');
  const nome = 'Backup sistema ' + hoje;
  DriveApp.getFileById(getSpreadsheet().getId()).makeCopy(nome, pasta);
  // Mantem so as mais recentes; as antigas vao para a lixeira (30 dias para voltar)
  const copias = [];
  const it = pasta.getFiles();
  while (it.hasNext()) { const f = it.next(); if (/^Backup sistema /.test(f.getName())) copias.push(f); }
  copias.sort(function(a,b){ return b.getDateCreated() - a.getDateCreated(); });
  copias.slice(BACKUPS_MANTIDOS).forEach(function(f){ f.setTrashed(true); });
  return nome;
}

// --- LEMBRETE POR E-MAIL ---------------------------------------
// Roda sozinho todo dia (gatilho criado por instalarLembretes): manda para
// cada paciente com e-mail as sessoes do dia seguinte, com o link para
// confirmar ou avisar que nao vem. Rode instalarLembretes() uma vez no
// editor do Apps Script para ligar.
function instalarLembretes() {
  ScriptApp.getProjectTriggers().forEach(function(t){ if (t.getHandlerFunction() === 'enviarLembretesDeAmanha') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('enviarLembretesDeAmanha').timeBased().everyDays(1).atHour(9).create();
  return 'Lembretes ligados: todo dia por volta das 9h.';
}
function enviarLembretesDeAmanha() {
  const tz = Session.getScriptTimeZone();
  const amanha = new Date(); amanha.setDate(amanha.getDate()+1); amanha.setHours(0,0,0,0);
  const depois = new Date(amanha.getTime() + 86400000);
  const cfg = lerConfig();
  const link = String(cfg.link_portal || 'https://gocosta24-code.github.io/sistema/?area=paciente');
  const porPaciente = {};
  equipeComAgenda().forEach(function(prof) {
    const cal = prof.agenda_id ? agendaDe(prof) : null;
    if (!cal) return;
    cal.getEvents(amanha, depois).forEach(function(ev) {
      const pid = String(ev.getTag('paciente_id')||'');
      if (!pid || ev.isAllDayEvent() || ev.getTag('lembrete_enviado') || ev.getTag('aviso_paciente')) return;
      (porPaciente[pid] = porPaciente[pid] || []).push({ev: ev, prof: prof});
    });
  });
  let enviados = 0;
  Object.keys(porPaciente).forEach(function(pid) {
    const pac = (acharPacientePorId(pid) || {}).obj;
    const email = pac && String(pac.email||'').trim();
    if (!email || email.indexOf('@') === -1) return;
    const linhas = porPaciente[pid].sort(function(a,b){ return a.ev.getStartTime() - b.ev.getStartTime(); }).map(function(x) {
      const sala = salaDaDescricao(x.ev.getDescription());
      return '• ' + Utilities.formatDate(x.ev.getStartTime(), tz, 'HH:mm') + ' — ' + (x.ev.getTag('servico')||'Atendimento') + ' com ' + x.prof.nome + (sala ? ' (' + sala + ')' : '');
    });
    try {
      MailApp.sendEmail(email, 'Lembrete: sua sessão amanhã na ' + (cfg.nome || 'Casa Oliveira'),
        'Olá, ' + String(pac.nome||'').split(' ')[0] + '!\n\nLembrando do seu atendimento amanhã, ' +
        Utilities.formatDate(amanha, tz, 'dd/MM') + ':\n' + linhas.join('\n') +
        '\n\nPara confirmar ou avisar que não poderá vir, entre na sua área do paciente:\n' + link +
        '\n\nAté amanhã!\n' + (cfg.nome || 'Casa Oliveira'));
      porPaciente[pid].forEach(function(x){ x.ev.setTag('lembrete_enviado', new Date().toISOString()); });
      enviados++;
    } catch (e) {}
  });
  return enviados;
}

// --- PILATES: CHECK-INS E VAGAS --------------------------------
// Resumo para o topo do financeiro e da lista de alunos (Linhas > Pilates).
// Coordenacao de Pilates tambem ve, sem acesso ao resto do financeiro.
// Check-ins semanais = soma do plano dos alunos ativos (1x = 1, 2x = 2...).
function podeVerPilates(perfil) {
  if (!perfil) return false;
  if (perfil.role === 'admin' || ehAdministracao(perfil)) return true;
  return perfil.role === 'coordenador' && (!perfil.linhas.length || perfil.linhas.indexOf('todos') !== -1 || perfil.linhas.indexOf('pilates') !== -1);
}
function gravarConfig(chave, valor) {
  const sheet = getOuCria(getSpreadsheet(), 'Config');
  if (sheet.getLastRow() === 0) sheet.appendRow(['chave','valor']);
  const dados = sheet.getDataRange().getValues();
  for (let i=1;i<dados.length;i++) if (String(dados[i][0]) === chave) { sheet.getRange(i+1, 2).setValue(valor); return; }
  sheet.appendRow([chave, valor]);
}
function resumoPilates(token) {
  const perfil = perfilDaEquipe(token);
  if (!podeVerPilates(perfil)) return {ok:false, erro:'Sem permissão'};
  const tz = Session.getScriptTimeZone();
  const mes = Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  const linhas = lerAba(getOuCria(getSpreadsheet(), ABAS.financeiro_pilates)).map(function(r){
    const m = String(r.mes||''); r.mes = /^\d{4}-\d{2}-\d{2}T/.test(m) ? Utilities.formatDate(new Date(m), tz, 'yyyy-MM') : m.slice(0,7); return r; });
  let doMes = linhas.filter(function(r){ return r.mes === mes; });
  let mesUsado = mes;
  if (!doMes.length && linhas.length) {   // mes ainda nao gerado: vale o ultimo lancado
    mesUsado = linhas.map(function(r){ return r.mes; }).sort().pop();
    doMes = linhas.filter(function(r){ return r.mes === mesUsado; });
  }
  const porPlano = {}; let checkins = 0, alunos = 0, semPlano = 0;
  doMes.forEach(function(r) {
    if (String(r.status||'Ativo') === 'Inativo') return;
    alunos++;
    const m = String(r.plano||'').match(/(\d+)\s*x/i);
    if (!m) { semPlano++; return; }
    const n = Number(m[1]); checkins += n; porPlano[n] = (porPlano[n]||0) + 1;
  });
  const cfg = lerConfig();
  const nomes = ['janeiro','fevereiro','março','abril','maio','junho','julho','agosto','setembro','outubro','novembro','dezembro'];
  return {ok:true, dados:{alunos:alunos, checkins:checkins, por_plano:porPlano, sem_plano:semPlano,
    capacidade: cfg.pilates_capacidade === undefined ? '' : cfg.pilates_capacidade,
    vagas_abertas: cfg.pilates_vagas_abertas === undefined ? '' : cfg.pilates_vagas_abertas,
    mes: mesUsado, mes_texto: mesUsado ? (function(t){ return t.charAt(0).toUpperCase()+t.slice(1); })(nomes[Number(mesUsado.slice(5,7))-1]||'') : '',
    pode_editar: true}};
}
function salvarCapacidadePilates(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!podeVerPilates(perfil)) return {ok:false, erro:'Sem permissão'};
  const num = function(v){ const s = String(v==null?'':v).trim(); if (!s) return ''; const n = Number(s); return isFinite(n) && n >= 0 ? Math.round(n) : null; };
  const cap = num(body.capacidade), ab = num(body.vagas_abertas);
  if (cap === null || ab === null) return {ok:false, erro:'Use números inteiros'};
  if (cap !== '' && ab !== '' && ab > cap) return {ok:false, erro:'Vagas abertas não podem passar da capacidade'};
  gravarConfig('pilates_capacidade', cap);
  gravarConfig('pilates_vagas_abertas', ab);
  return {ok:true};
}

// Resultados da avaliacao fisica (avaliacao/) para o painel do paciente.
// So sai o que a profissional publicou: a publicacao e um registro
// type 'publicado' nas evolucoes, e vale tudo o que foi medido ate a data
// dele. Medida feita depois fica de fora ate a proxima publicacao - assim
// ninguem ve um teste antes de a profissional conferir.
function meusResultados(token) {
  const info = getInfoToken(token);
  if (!info || info.role !== 'paciente' || !info.refId) return {ok:false, erro:'Sess\u00e3o inv\u00e1lida'};

  const achado = acharPacientePorId(info.refId);
  if (!achado) return {ok:false, erro:'Cadastro n\u00e3o encontrado'};

  const sheet = getSpreadsheet().getSheetByName('Evolucoes');
  if (!sheet || sheet.getLastRow() < 2) return {ok:true, dados:null};
  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const iPac = h.indexOf('paciente_id'), iOrig = h.indexOf('origem'), iSen = h.indexOf('sensor');
  if (iPac === -1 || iSen === -1) return {ok:true, dados:null};

  const regs = [];
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][iPac]) !== String(info.refId)) continue;
    if (iOrig >= 0 && String(dados[i][iOrig]) !== 'sensor') continue;
    try { const r = JSON.parse(dados[i][iSen]); if (r && r.type && r.date) regs.push(r); } catch(e) {}
  }
  regs.sort(function(a,b){ return String(a.date).localeCompare(String(b.date)); });

  const pubs = regs.filter(function(r){ return r.type === 'publicado'; });
  if (!pubs.length) return {ok:true, dados:null};
  const pub = pubs[pubs.length-1];
  if (pub.retirado) return {ok:true, dados:null};

  const ate = String(pub.date);
  const ate_ = regs.filter(function(r){ return String(r.date) <= ate; });
  const perfis = ate_.filter(function(r){ return r.type === 'perfil'; });
  // autor_email e obs ficam de fora: o painel nao precisa deles
  const medidas = ate_.filter(function(r){ return r.type !== 'perfil' && r.type !== 'publicado'; })
    .map(function(r){ const o = {}; Object.keys(r).forEach(function(k){ if (k !== 'autor_email' && k !== 'obs') o[k] = r[k]; }); return o; });

  const p = achado.obj;
  // A celula pode vir como Date (planilha) ou como texto 'aaaa-mm-dd'
  let nasc = null;
  if (p.data_nascimento) {
    try { nasc = p.data_nascimento instanceof Date
      ? Utilities.formatDate(p.data_nascimento, Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : String(p.data_nascimento).slice(0,10); } catch(e) {}
  }
  return {ok:true, dados:{
    nome: p.nome,
    nasc: nasc,
    perfil: perfis.length ? perfis[perfis.length-1] : null,
    registros: medidas,
    publicado_em: pub.date,
    avaliador: pub.aval || '',
    registro_prof: pub.reg || '',
    mensagem: pub.msg || ''
  }};
}

function minhaPosicao(token) {
  const info = getInfoToken(token);
  if (!info || info.role !== 'paciente') return {ok:false, erro:'Sess\u00e3o inv\u00e1lida'};

  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('ListaEspera');
  if (!sheet || sheet.getLastRow() < 2) return {ok:true, dados:null};

  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const iEmail = h.indexOf('email');
  const iStatus = h.indexOf('status');
  const iEntrada = h.indexOf('data_entrada');
  const iPrior = h.indexOf('prioridade');
  const iLinha = h.indexOf('linha');
  const iId = h.indexOf('id');
  if (iEmail === -1) return {ok:true, dados:null};

  const email = String(info.email||'').toLowerCase().trim();

  const fila = [];
  for (let i=1;i<dados.length;i++) {
    const r = {}; h.forEach((k,j)=>r[k]=dados[i][j]);
    if (!r.id) continue;
    if (String(r.status||'Aguardando').toLowerCase() !== 'aguardando') continue;
    fila.push(r);
  }

  // Mesma ordem que a clinica ve: prioridade primeiro, depois quem chegou antes
  const peso = s => String(s||'').toLowerCase()==='alta' ? 0 : (String(s||'').toLowerCase()==='baixa' ? 2 : 1);
  fila.sort(function(a,b){
    const d = peso(a.prioridade) - peso(b.prioridade);
    if (d !== 0) return d;
    return String(a.data_entrada||'').localeCompare(String(b.data_entrada||''));
  });

  const meuIdx = fila.findIndex(function(r){
    return String(r.email||'').toLowerCase().trim() === email;
  });
  if (meuIdx === -1) return {ok:true, dados:null};

  const meu = fila[meuIdx];

  // A pessoa pode aguardar em mais de uma linha, e a posicao muda em cada
  // uma. Devolvemos todas para o portal nao mostrar so metade da verdade.
  const separar = function(v){
    return String(v||'').split(',').map(function(s){return s.trim();}).filter(Boolean);
  };
  const minhasLinhas = separar(meu.linha);
  const posicoes = minhasLinhas.map(function(l){
    const naLinha = fila.filter(function(r){ return separar(r.linha).indexOf(l) !== -1; });
    return {
      linha: l,
      posicao: naLinha.findIndex(function(r){ return String(r.id)===String(meu.id); }) + 1,
      total: naLinha.length
    };
  }).filter(function(x){ return x.posicao > 0; });

  const principal = posicoes[0] || {linha: meu.linha||'', posicao: meuIdx+1, total: fila.length};

  return {ok:true, dados:{
    posicao: principal.posicao,
    total_na_linha: principal.total,
    linha: principal.linha,
    filas: posicoes,
    programas: meu.programa || '',
    servicos: meu.servicos || '',
    desde: meu.data_entrada || '',
    observacao: meu.aviso_paciente || '',
  }};
}

function alterarSenhaPaciente(body, token) {
  const info = getInfoToken(token);
  if (!info || info.role !== 'paciente' || !info.refId) return {ok:false, erro:'Sess\u00e3o inv\u00e1lida'};
  const nova = String(body.nova_senha||'');
  if (nova.length < 6) return {ok:false, erro:'A nova senha precisa ter ao menos 6 caracteres'};

  const achado = acharPacientePorId(info.refId);
  if (!achado) return {ok:false, erro:'Cadastro n\u00e3o encontrado'};

  const check = conferirSenha(info.email, achado.obj.senha_hash, String(body.senha_atual||''));
  if (!check.ok) return {ok:false, erro:'Senha atual incorreta'};

  const iSenha = achado.h.indexOf('senha_hash');
  achado.sheet.getRange(achado.linha, iSenha+1).setValue(hashSenha(info.email, nova));
  return {ok:true};
}

// A clinica libera o acesso e o paciente recebe a senha por e-mail
function darAcessoPaciente(body, token) {
  const info = getInfoToken(token);
  if (!info || info.role !== 'admin') return {ok:false, erro:'Sem permiss\u00e3o de admin'};

  const email = String(body.email||'').toLowerCase().trim();
  if (!email || email.indexOf('@') === -1) return {ok:false, erro:'E-mail inv\u00e1lido'};
  if (!body.paciente_id) return {ok:false, erro:'Paciente n\u00e3o informado'};

  const achado = acharPacientePorId(body.paciente_id);
  if (!achado) return {ok:false, erro:'Paciente n\u00e3o encontrado'};

  // Um e-mail nao pode servir a dois cadastros: o login ficaria ambiguo e
  // a pessoa errada poderia acabar vendo a ficha errada
  const outro = acharPacientePorEmail(email);
  if (outro && String(outro.obj.id) !== String(body.paciente_id)) {
    return {ok:false, erro:'Este e-mail j\u00e1 est\u00e1 em uso por outro paciente'};
  }

  const setar = (coluna, valor) => {
    let idx = achado.h.indexOf(coluna);
    if (idx === -1) {
      achado.h.push(coluna);
      idx = achado.h.length - 1;
      achado.sheet.getRange(1, idx+1).setValue(coluna);
    }
    achado.sheet.getRange(achado.linha, idx+1).setValue(valor);
  };
  setar('email', email);
  setar('acesso', 'Liberado');

  // Duas formas de entregar o acesso. A senha definida na hora existe para
  // quem nao usa e-mail - pessoa idosa, quem nao tem o habito de abrir link -
  // e nesse caso a clinica entrega em maos.
  const senhaEscolhida = String(body.senha||'').trim();
  if (senhaEscolhida) {
    if (senhaEscolhida.length < 6) return {ok:false, erro:'A senha precisa ter ao menos 6 caracteres'};
    setar('senha_hash', hashSenha(email, senhaEscolhida));
    return {ok:true, modo:'senha_definida'};
  }

  // Caminho normal: link de uso unico, para a senha nao ficar guardada na
  // caixa de entrada para sempre
  const r = solicitarReset({email: email, tipo: 'paciente'});
  return {ok:true, modo:'link_enviado', enviado: !!r.ok};
}


// --- DOCUMENTOS -----------------------------------------------
// Os arquivos ficam no Drive da clinica, nao na planilha. A planilha guarda
// so os dados do anexo; o conteudo so sai daqui depois de conferir de quem
// e o pedido, entao um link vazado nao entrega o arquivo de ninguem.

// A pasta leva o nome do paciente, para a clinica se achar no Drive, mas o
// vinculo e pelo id da pasta, guardado na ficha. Procurar pela pasta pelo
// nome quebraria em dois casos reais: duas pessoas de mesmo nome cairiam na
// mesma pasta, e renomear o paciente (ou a pasta, direto no Drive) faria o
// sistema criar outra e perder de vista a primeira.
function pastaDoPaciente(pacienteId, nomePaciente) {
  const pac = acharPacientePorId(pacienteId);

  // Ja vinculada? usa aquela, mesmo que tenha sido renomeada no Drive
  if (pac && pac.obj.drive_pasta) {
    try {
      const p = DriveApp.getFolderById(pac.obj.drive_pasta);
      if (!p.isTrashed()) return p;
    } catch(e) { /* apagada de vez: cria outra abaixo */ }
  }

  const achadas = DriveApp.getFoldersByName(PASTA_DOCS);
  const raiz = achadas.hasNext() ? achadas.next() : DriveApp.createFolder(PASTA_DOCS);

  // O nome sozinho nao basta para quem abre o Drive: duas pessoas de mesmo
  // nome dariam duas pastas identicas, impossiveis de distinguir. A data de
  // nascimento e como a clinica ja diferencia homonimos; sem ela, entra um
  // codigo curto tirado do id.
  const limpo = String(nomePaciente||'Paciente').replace(/[\\/:*?"<>|]/g,'-').trim() || 'Paciente';
  let marca = '';
  if (pac && pac.obj.data_nascimento) {
    const d = String(pac.obj.data_nascimento).slice(0,10);
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(d);
    marca = m ? (m[3] + '-' + m[2] + '-' + m[1]) : d;
  }
  if (!marca) marca = String(pacienteId).slice(-5);
  const nova = raiz.createFolder(limpo + ' (' + marca + ')');

  // Guarda o id na ficha para nunca mais depender do nome
  if (pac) {
    let iCol = pac.h.indexOf('drive_pasta');
    if (iCol === -1) {
      iCol = pac.h.length;
      pac.sheet.getRange(1, iCol+1).setValue('drive_pasta');
    }
    pac.sheet.getRange(pac.linha, iCol+1).setValue(nova.getId());
  }
  return nova;
}

function enviarDocumento(body, token) {
  const info = getInfoToken(token);
  if (!info || info.role === 'paciente') return {ok:false, erro:'Sem permiss\u00e3o'};
  if (!body.paciente_id) return {ok:false, erro:'Paciente n\u00e3o informado'};
  if (!body.arquivo)     return {ok:false, erro:'Arquivo vazio'};
  if (!body.nome)        return {ok:false, erro:'Nome do arquivo vazio'};

  // base64 ocupa cerca de 4/3 do arquivo original
  const bytesAprox = String(body.arquivo).length * 0.75;
  if (bytesAprox > MAX_ARQUIVO_MB * 1024 * 1024) {
    return {ok:false, erro:'Arquivo maior que ' + MAX_ARQUIVO_MB + ' MB'};
  }

  const pac = acharPacientePorId(body.paciente_id);
  if (!pac) return {ok:false, erro:'Paciente n\u00e3o encontrado'};

  let arquivo;
  try {
    const blob = Utilities.newBlob(
      Utilities.base64Decode(body.arquivo),
      body.tipo || 'application/octet-stream',
      body.nome
    );
    arquivo = pastaDoPaciente(body.paciente_id, pac.obj.nome).createFile(blob);
  } catch(e) {
    return {ok:false, erro:'N\u00e3o foi poss\u00edvel guardar o arquivo: ' + e.toString()};
  }

  const ss = getSpreadsheet();
  const sheet = getOuCria(ss, 'Documentos');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['id','paciente_id','nome','tipo','categoria','drive_id','tamanho',
                     'visivel_paciente','enviado_por','enviado_nome','criado_em']);
  }
  const id = 'doc_' + Date.now() + '_' + Math.floor(Math.random()*9999);
  sheet.appendRow([
    id, body.paciente_id, body.nome, body.tipo||'', body.categoria||'Outro',
    arquivo.getId(), Math.round(bytesAprox),
    body.visivel_paciente === false ? 'Nao' : 'Sim',
    info.email, body.enviado_nome || '', new Date().toISOString()
  ]);

  return {ok:true, id: id};
}

function linhaDocumento(id) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('Documentos');
  if (!sheet || sheet.getLastRow() < 2) return null;
  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const iId = h.indexOf('id');
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][iId]) === String(id)) {
      const o = {}; h.forEach(function(k,j){ o[k]=dados[i][j]; });
      return {obj:o, linha:i+1, h:h, sheet:sheet};
    }
  }
  return null;
}

function baixarDocumento(body, token) {
  const info = getInfoToken(token);
  if (!info) return {ok:false, erro:'Sess\u00e3o inv\u00e1lida'};
  if (!body.id) return {ok:false, erro:'Documento n\u00e3o informado'};

  const doc = linhaDocumento(body.id);
  if (!doc) return {ok:false, erro:'Documento n\u00e3o encontrado'};

  // O paciente so alcanca o proprio arquivo, e so o que a clinica marcou
  // como visivel. A conferencia usa o ref_id do token, nunca o id enviado.
  if (info.role === 'paciente') {
    if (String(doc.obj.paciente_id) !== String(info.refId)) {
      return {ok:false, erro:'Sem permiss\u00e3o'};
    }
    if (String(doc.obj.visivel_paciente||'Sim').toLowerCase().indexOf('n') === 0) {
      return {ok:false, erro:'Sem permiss\u00e3o'};
    }
  }

  try {
    const arquivo = DriveApp.getFileById(doc.obj.drive_id);
    return {ok:true, dados:{
      nome: doc.obj.nome,
      tipo: doc.obj.tipo || arquivo.getMimeType(),
      conteudo: Utilities.base64Encode(arquivo.getBlob().getBytes())
    }};
  } catch(e) {
    return {ok:false, erro:'Arquivo n\u00e3o encontrado no Drive'};
  }
}

function excluirDocumento(body, token) {
  const info = getInfoToken(token);
  if (!info || info.role === 'paciente') return {ok:false, erro:'Sem permiss\u00e3o'};
  const doc = linhaDocumento(body.id);
  if (!doc) return {ok:false, erro:'Documento n\u00e3o encontrado'};

  // Vai para a lixeira do Drive, nao some de vez: anexo de prontuario
  // apagado por engano precisa ter volta.
  try { DriveApp.getFileById(doc.obj.drive_id).setTrashed(true); } catch(e) {}
  doc.sheet.deleteRow(doc.linha);
  return {ok:true};
}

function meusDocumentos(token) {
  const info = getInfoToken(token);
  if (!info || info.role !== 'paciente' || !info.refId) return {ok:false, erro:'Sess\u00e3o inv\u00e1lida'};

  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('Documentos');
  if (!sheet || sheet.getLastRow() < 2) return {ok:true, dados:[]};

  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const saida = [];
  for (let i=1;i<dados.length;i++) {
    const o = {}; h.forEach(function(k,j){ o[k]=dados[i][j]; });
    if (!o.id) continue;
    if (String(o.paciente_id) !== String(info.refId)) continue;
    if (String(o.visivel_paciente||'Sim').toLowerCase().indexOf('n') === 0) continue;
    // drive_id fica de fora: o paciente nao precisa dele e ele identifica o
    // arquivo dentro do Drive da clinica
    saida.push({id:o.id, nome:o.nome, tipo:o.tipo, categoria:o.categoria,
                tamanho:o.tamanho, criado_em:o.criado_em});
  }
  return {ok:true, dados:saida};
}

// --- MENSAGENS ------------------------------------------------
// A conversa e do paciente com a clinica, nao com uma pessoa. E o que
// diferencia isto do WhatsApp: qualquer um da equipe responsavel responde,
// e a gestao enxerga tudo.

// Colunas da aba. As tres ultimas nasceram com a central de mensagens; a
// planilha em producao ja tinha as outras, entao elas sao acrescentadas em
// vez de recriadas.
const MSG_CABECALHO = ['id','paciente_id','de','autor_email','autor_nome','texto',
                       'criado_em','lida_paciente','lida_equipe',
                       'status','fechada_em','fechada_por'];

function abaMensagens() {
  const sheet = getOuCria(getSpreadsheet(), 'Mensagens');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(MSG_CABECALHO);
    return sheet;
  }
  const h = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const faltando = MSG_CABECALHO.filter(function(c){ return h.indexOf(c) === -1; });
  if (faltando.length) sheet.getRange(1, h.length+1, 1, faltando.length).setValues([faltando]);
  return sheet;
}

function cabecalhoMensagens(sheet) {
  return sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
}

// Mensagem que a clinica "manda" sozinha ao converter um lead em cliente -
// mesmo formato do que enviarMensagem() grava para a equipe, mas sem
// depender de alguem digitar.
function enviarMensagemDaClinica(pacienteId, texto, perfil) {
  const sheet = abaMensagens();
  const h = cabecalhoMensagens(sheet);
  const valores = {
    id: 'msg_' + Date.now() + '_' + Math.floor(Math.random()*9999),
    paciente_id: pacienteId, de: 'equipe',
    autor_email: perfil.email, autor_nome: perfil.nome || '',
    texto: texto, criado_em: new Date().toISOString(), status: 'fechada'
  };
  sheet.appendRow(h.map(function(k){ return valores[k] === undefined ? '' : valores[k]; }));
}

function minhasMensagens(token) {
  const info = getInfoToken(token);
  if (!info || info.role !== 'paciente' || !info.refId) return {ok:false, erro:'Sess\u00e3o inv\u00e1lida'};
  return {ok:true, dados: lerMensagens(info.refId), marcadas: marcarLidas(info.refId, 'paciente')};
}

function mensagensPaciente(body, token) {
  const info = getInfoToken(token);
  if (!info || info.role === 'paciente') return {ok:false, erro:'Sem permiss\u00e3o'};
  if (!body.paciente_id) return {ok:false, erro:'Paciente n\u00e3o informado'};
  return {ok:true, dados: lerMensagens(body.paciente_id), marcadas: marcarLidas(body.paciente_id, 'equipe')};
}

function lerMensagens(pacienteId) {
  const sheet = abaMensagens();
  if (sheet.getLastRow() < 2) return [];
  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const saida = [];
  for (let i=1;i<dados.length;i++) {
    const o = {}; h.forEach(function(k,j){ o[k]=dados[i][j]; });
    if (o.id && String(o.paciente_id) === String(pacienteId)) saida.push(o);
  }
  saida.sort(function(a,b){ return String(a.criado_em||'').localeCompare(String(b.criado_em||'')); });
  return saida;
}

// Marca como lido o que veio do outro lado, para o contador de nao lidas
function marcarLidas(pacienteId, quemLe) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('Mensagens');
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const iPac = h.indexOf('paciente_id');
  const iDe  = h.indexOf('de');
  let iLida  = h.indexOf('lida_' + quemLe);
  if (iLida === -1) {
    iLida = h.length;
    sheet.getRange(1, iLida+1).setValue('lida_' + quemLe);
  }
  const outro = quemLe === 'paciente' ? 'equipe' : 'paciente';
  let n = 0;
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][iPac]) !== String(pacienteId)) continue;
    if (String(dados[i][iDe]) !== outro) continue;
    if (dados[i][iLida]) continue;
    sheet.getRange(i+1, iLida+1).setValue(new Date().toISOString());
    n++;
  }
  return n;
}

function enviarMensagem(body, token) {
  const info = getInfoToken(token);
  if (!info) return {ok:false, erro:'Sess\u00e3o inv\u00e1lida'};

  const texto = String(body.texto||'').trim();
  if (!texto) return {ok:false, erro:'Escreva a mensagem'};
  if (texto.length > 4000) return {ok:false, erro:'Mensagem longa demais'};

  const ehPaciente = info.role === 'paciente';
  // Paciente so escreve na propria conversa: o destino vem do token
  const pacienteId = ehPaciente ? info.refId : body.paciente_id;
  if (!pacienteId) return {ok:false, erro:'Paciente n\u00e3o informado'};

  const sheet = abaMensagens();
  const h = cabecalhoMensagens(sheet);
  const id = 'msg_' + Date.now() + '_' + Math.floor(Math.random()*9999);

  // O que o paciente manda entra em aberto e so sai da central quando alguem
  // responde. O registro manual da equipe (conversa que aconteceu por fora)
  // so fica em aberto se quem anotou disser que ainda espera retorno.
  const emAberto = ehPaciente || String(body.status||'').toLowerCase() === 'aberta';
  const valores = {
    id: id, paciente_id: pacienteId, de: ehPaciente ? 'paciente' : 'equipe',
    autor_email: info.email, autor_nome: body.autor_nome || '', texto: texto,
    criado_em: new Date().toISOString(), status: emAberto ? 'aberta' : 'fechada'
  };
  sheet.appendRow(h.map(function(k){ return valores[k] === undefined ? '' : valores[k]; }));

  // Responder pelo prontuario ja baixa a bandeirinha na central: ninguem
  // precisa lembrar de voltar na tela de Mensagens so para marcar de novo.
  if (!ehPaciente && !emAberto) fecharPendencias(sheet, h, pacienteId, body.autor_nome || info.email);

  return {ok:true, id:id};
}


// --- CENTRAL DE MENSAGENS -------------------------------------
// Uma tela unica com tudo que ainda espera a equipe, para ninguem ter de
// abrir prontuario por prontuario atras de pendencia. "Aberta" e a mensagem
// que pede acao: o que o paciente escreveu, ou a conversa que aconteceu por
// fora e foi anotada aqui com retorno combinado.

const MSG_STATUS = ['aberta','respondida','fechada'];

// Linhas gravadas antes da coluna status: o que veio do paciente continua
// pedindo resposta, o que a equipe mandou nao. Ter lido nao e ter respondido.
function statusDaMensagem(o) {
  const s = String(o.status||'').trim().toLowerCase();
  if (s) return s;
  return String(o.de) === 'paciente' ? 'aberta' : 'fechada';
}

// O papel e a area de quem pediu vem da planilha pelo e-mail do token, nunca
// do que o navegador manda - e o que impede um profissional de pedir a fila
// da clinica inteira.
function perfilDaEquipe(token) {
  const info = getInfoToken(token);
  if (!info || info.role === 'paciente') return null;
  const p = acharProfissional(info.email);
  const campo = function(nome) {
    if (!p) return '';
    const i = p.h.indexOf(nome);
    return i === -1 ? '' : String(p.row[i]||'').trim();
  };
  return {
    email: info.email,
    nome: campo('nome'),
    funcao: campo('funcao'),
    registro: campo('registro'),
    role: campo('nivel_acesso') || info.role || 'profissional',
    linhas: campo('linhas').toLowerCase().split(',')
              .map(function(x){ return x.trim(); }).filter(function(x){ return x; })
  };
}

function linhasDoPaciente(pac) {
  return String((pac && pac.linha) || '').toLowerCase().split(',').map(function(x){ return x.trim(); }).filter(Boolean);
}

function podeVerPaciente(perfil, pac) {
  if (!pac) return false;
  if (perfil.role === 'admin') return true;
  if (perfil.role === 'coordenador') {
    // Coordenadora sem area preenchida enxerga tudo, como ja acontece no
    // resto do sistema. E a coluna "linhas" da aba Profissionais que estreita.
    if (!perfil.linhas.length || perfil.linhas.indexOf('todos') !== -1) return true;
    // O paciente pode estar em mais de uma linha ("infantil, mental"): basta uma em comum
    return linhasDoPaciente(pac).some(function(l){ return perfil.linhas.indexOf(l) !== -1; });
  }
  // O paciente pode ter mais de uma terapeuta de referencia ("Ana, Bia")
  const eu = String(perfil.nome||'').trim().toLowerCase();
  return !!eu && terapeutasDoPaciente(pac).indexOf(eu) !== -1;
}

function terapeutasDoPaciente(pac) {
  return String((pac && pac.terapeuta_nome) || '').toLowerCase().split(',').map(function(x){ return x.trim(); }).filter(Boolean);
}

// Nome, linha e terapeuta saem sempre da ficha do paciente. Copiar isso para
// dentro da mensagem daria uma lista desatualizada no dia em que o paciente
// trocasse de terapeuta.
function mapaPacientes() {
  const sheet = getOuCria(getSpreadsheet(), 'Pacientes');
  const dados = sheet.getDataRange().getValues();
  const mapa = {};
  if (dados.length < 2) return mapa;
  const h = dados[0];
  const iId = h.indexOf('id'), iNome = h.indexOf('nome');
  const iLinha = h.indexOf('linha'), iTer = h.indexOf('terapeuta_nome');
  for (let i=1;i<dados.length;i++) {
    const id = String(dados[i][iId]||'');
    if (!id) continue;
    mapa[id] = {
      id: id,
      nome:  iNome  === -1 ? '' : String(dados[i][iNome]||''),
      linha: iLinha === -1 ? '' : String(dados[i][iLinha]||''),
      terapeuta_nome: iTer === -1 ? '' : String(dados[i][iTer]||'')
    };
  }
  return mapa;
}

function textoData(v) {
  return v instanceof Date ? v.toISOString() : String(v||'');
}

function mensagensAbertas(token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permiss\u00e3o'};
  const sheet = abaMensagens();
  if (sheet.getLastRow() < 2) return {ok:true, dados:[]};

  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const pacs = mapaPacientes();
  const saida = [];
  for (let i=1;i<dados.length;i++) {
    const o = {}; h.forEach(function(k,j){ o[k] = dados[i][j]; });
    if (!o.id || statusDaMensagem(o) !== 'aberta') continue;
    const pac = pacs[String(o.paciente_id)];
    if (!podeVerPaciente(perfil, pac)) continue;
    saida.push({
      id: String(o.id),
      paciente_id: String(o.paciente_id),
      paciente_nome: pac.nome,
      linha: pac.linha,
      terapeuta_nome: pac.terapeuta_nome,
      de: String(o.de||''),
      autor_nome: String(o.autor_nome||''),
      texto: String(o.texto||''),
      criado_em: textoData(o.criado_em)
    });
  }
  // Mais antigo primeiro: quem espera ha mais tempo fica no topo, que e o
  // ponto de ter a central - nao deixar ninguem esquecido no fim da lista.
  saida.sort(function(a,b){ return a.criado_em.localeCompare(b.criado_em); });
  return {ok:true, dados: saida};
}

function marcarMensagem(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permiss\u00e3o'};
  const novo = String(body.status||'fechada').trim().toLowerCase();
  if (MSG_STATUS.indexOf(novo) === -1) return {ok:false, erro:'Status inv\u00e1lido'};
  if (!body.id) return {ok:false, erro:'Mensagem n\u00e3o informada'};

  const sheet = abaMensagens();
  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const iId = h.indexOf('id'), iPac = h.indexOf('paciente_id');
  const pacs = mapaPacientes();
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][iId]) !== String(body.id)) continue;
    // Mesma regra da listagem: so mexe no que teria direito de ver.
    if (!podeVerPaciente(perfil, pacs[String(dados[i][iPac])])) return {ok:false, erro:'Sem permiss\u00e3o'};
    gravarStatus(sheet, h, i+1, novo, perfil.nome || perfil.email);
    return {ok:true, id:String(body.id), status:novo};
  }
  return {ok:false, erro:'Mensagem n\u00e3o encontrada'};
}

function gravarStatus(sheet, h, linha, status, quem) {
  const fechada = status !== 'aberta';
  sheet.getRange(linha, h.indexOf('status')+1).setValue(status);
  sheet.getRange(linha, h.indexOf('fechada_em')+1).setValue(fechada ? new Date().toISOString() : '');
  sheet.getRange(linha, h.indexOf('fechada_por')+1).setValue(fechada ? quem : '');
}

function fecharPendencias(sheet, h, pacienteId, quem) {
  const dados = sheet.getDataRange().getValues();
  const iPac = h.indexOf('paciente_id');
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][iPac]) !== String(pacienteId)) continue;
    const o = {}; h.forEach(function(k,j){ o[k] = dados[i][j]; });
    if (statusDaMensagem(o) !== 'aberta') continue;
    gravarStatus(sheet, h, i+1, 'respondida', quem);
  }
}


// --- CATALOGO DE SERVICOS -------------------------------------
// O que a clinica oferece, para a equipe consultar sem perguntar a ninguem.
// Mora na aba Catalogo e nao na aba Servicos: aquela ja guarda o servico
// agendado de cada paciente, que e outra coisa.
//
// Nao se confunde com a aba Programas: programa e etapa do fluxo e alimenta
// as opcoes da lista de espera; catalogo e o que a clinica oferece e tem
// preco. Foi decidido manter os dois separados para nao transformar produto
// em opcao de lista de espera.

const ABAS_SO_GESTAO = ['catalogo'];
const ACOES_ESCRITA  = ['salvar','atualizar','deletar'];

// Tabelas em que nem a leitura e livre - so gestao e coordenacao alcancam,
// diferente do ABAS_SO_GESTAO acima (que barra so escrita, e so para admin).
const ABAS_GESTAO_COORD = ['tarefas'];
// Abas do prontuario ligadas a um paciente pela coluna paciente_id: leitura e
// escrita so para quem pode ver aquele paciente (ver listar e doPost)
const TABELAS_CLINICAS = ['pts','avaliacoes','reunioes','monitoramentos','checklists','evolucoes',
                          'servicos','myscore','atelie','documentos','orcamentos','prescricoes'];

const ABAS_SO_ADMIN_TUDO = ['financeiro_pilates','financeiro_terapias','financeiro_parceiros',
                            'financeiro_servicos','financeiro_jornadas','aprovacoes'];
const ACOES_TABELA = ['listar','salvar','atualizar','deletar'];

const CATALOGO_CABECALHO = ['id','nome','linha','descricao','valor','ativo','criado_em'];

function listarCatalogo(token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permiss\u00e3o'};

  const sheet = getOuCria(getSpreadsheet(), 'Catalogo');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(CATALOGO_CABECALHO);
    return {ok:true, dados:[], pode_editar:false, ve_valor:false};
  }
  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  // Preco e informacao comercial: o profissional ve o que oferecer, a gestao
  // e a coordenacao veem por quanto. O valor nem sai daqui para quem nao ve,
  // porque esconder so na tela nao esconde de quem olha a resposta.
  const veValor = veValorSessao(perfil);
  const saida = [];
  for (let i=1;i<dados.length;i++) {
    const o = {}; h.forEach(function(k,j){ o[k] = dados[i][j]; });
    if (!o.id) continue;
    saida.push({
      id: String(o.id),
      nome: String(o.nome||''),
      linha: String(o.linha||''),
      descricao: String(o.descricao||''),
      valor: veValor ? String(o.valor||'') : '',
      ativo: String(o.ativo||'Sim')
    });
  }
  saida.sort(function(a,b){ return a.nome.localeCompare(b.nome, 'pt-BR'); });
  return {ok:true, dados: saida, pode_editar: perfil.role === 'admin', ve_valor: veValor};
}


// --- LEADS / CAPTACAO -----------------------------------------
// Funil de quem procurou a clinica antes de virar paciente. Duas abas: Leads
// guarda o estado atual de cada pessoa, LeadHistorico guarda cada passo do
// caminho. O estagio nunca e sobrescrito em silencio - toda mudanca vira uma
// linha de log, senao nao da para saber por que alguem parou no meio.

// >>> EDITE AQUI para mudar o funil <<<
// Esta e a unica lista de estagios do sistema: a tela monta as colunas com o
// que vier daqui. Mexer nesta linha muda o funil inteiro. Trocar um nome
// depois de ter lead gravado nao apaga nada, mas o lead fica no estagio
// antigo ate alguem move-lo - por isso renomear pede um passe na planilha.
const ESTAGIOS_LEAD = [
  'Novo Lead',
  'Primeiro Contato Feito',
  'Qualificado',
  'Agendou Avalia\u00e7\u00e3o',
  'Compareceu',
  'Virou Paciente',
  'Perdido'
];
const ESTAGIO_GANHO  = 'Virou Paciente';
const ESTAGIO_PERDIDO = 'Perdido';

const ORIGENS_LEAD = ['Instagram','Meta Ads','Indica\u00e7\u00e3o','Rua/Passante','Google','Campanha presencial','Outro'];
const MOTIVOS_PERDA = ['N\u00e3o respondeu','N\u00e3o tinha or\u00e7amento','Desistiu',
                       'Fora da \u00e1rea de atendimento','Outro'];

const LEAD_CABECALHO = ['id','nome','telefone','email','data_contato','origem','campanha',
                        'indicado_por','linha','responsavel','estagio','motivo_perda',
                        'paciente_id','criado_em','atualizado_em','observacoes',
                        'para_quem','paciente_nome','parentesco','data_nascimento'];
const LEADLOG_CABECALHO = ['id','lead_id','em','de_estagio','para_estagio','obs','por'];

function abaComCabecalho(nome, cabecalho) {
  const sheet = getOuCria(getSpreadsheet(), nome);
  if (sheet.getLastRow() === 0) { sheet.appendRow(cabecalho); return sheet; }
  const h = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  const faltando = cabecalho.filter(function(c){ return h.indexOf(c) === -1; });
  if (faltando.length) sheet.getRange(1, h.length+1, 1, faltando.length).setValues([faltando]);
  return sheet;
}

// Recepcao e funcao, nao nivel de acesso: quem atende o telefone entra no
// sistema como profissional. Por isso o funil olha a coluna funcao, e nao so
// o nivel - foi o jeito de dar o acesso sem inventar um quarto papel.
function ehRecepcao(perfil) {
  return /recep|comercial/i.test(String(perfil.funcao||''));
}
function podeVerLeads(perfil) {
  return perfil.role === 'admin' || perfil.role === 'coordenador' || ehRecepcao(perfil);
}

// Quem preenche o financeiro no dia a dia pode não ter nível admin (que abre
// tudo no sistema) - a função "Administrativo" é o que decide isso, igual
// Recepção decide quem alcança Leads sem virar um quarto nível de acesso.
function ehAdministracao(perfil) {
  return /administra/i.test(String(perfil.funcao||''));
}
// Coordenacao acompanha o funil da area dela, mas quem mexe e a gestao e a
// recepcao, que fazem a triagem.
function podeEditarLeads(perfil) {
  return perfil.role === 'admin' || ehRecepcao(perfil);
}
function podeVerLead(perfil, lead) {
  if (perfil.role === 'admin' || ehRecepcao(perfil)) return true;
  if (perfil.role !== 'coordenador') return false;
  if (!perfil.linhas.length || perfil.linhas.indexOf('todos') !== -1) return true;
  return perfil.linhas.indexOf(String(lead.linha||'').trim().toLowerCase()) !== -1;
}

function lerAba(sheet) {
  const dados = sheet.getDataRange().getValues();
  if (dados.length < 2) return [];
  const h = dados[0];
  const saida = [];
  for (let i=1;i<dados.length;i++) {
    const o = {}; h.forEach(function(k,j){ o[k] = textoData(dados[i][j]); });
    if (o.id) saida.push(o);
  }
  return saida;
}

function listarLeads(token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil || !podeVerLeads(perfil)) return {ok:false, erro:'Sem permiss\u00e3o'};
  const leads = lerAba(abaComCabecalho('Leads', LEAD_CABECALHO))
    .filter(function(l){ return podeVerLead(perfil, l); })
    .sort(function(a,b){ return String(b.data_contato||'').localeCompare(String(a.data_contato||'')); });
  return {
    ok: true, dados: leads,
    estagios: ESTAGIOS_LEAD, origens: ORIGENS_LEAD, motivos: MOTIVOS_PERDA,
    estagio_ganho: ESTAGIO_GANHO, estagio_perdido: ESTAGIO_PERDIDO,
    pode_editar: podeEditarLeads(perfil)
  };
}

function acharLead(sheet, id) {
  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const iId = h.indexOf('id');
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][iId]) === String(id)) {
      const o = {}; h.forEach(function(k,j){ o[k] = textoData(dados[i][j]); });
      return {linha:i+1, h:h, dados:o};
    }
  }
  return null;
}

function gravarLead(sheet, h, linha, valores) {
  h.forEach(function(k, j){
    if (valores[k] !== undefined) sheet.getRange(linha, j+1).setValue(valores[k]);
  });
}

function registrarInteracao(leadId, de, para, obs, quem) {
  const sheet = abaComCabecalho('LeadHistorico', LEADLOG_CABECALHO);
  const h = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  const valores = {
    id: 'lg_' + Date.now() + '_' + Math.floor(Math.random()*9999),
    lead_id: leadId, em: new Date().toISOString(),
    de_estagio: de || '', para_estagio: para || '', obs: obs || '', por: quem || ''
  };
  sheet.appendRow(h.map(function(k){ return valores[k] === undefined ? '' : valores[k]; }));
  return valores.id;
}

function salvarLead(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil || !podeEditarLeads(perfil)) return {ok:false, erro:'Sem permiss\u00e3o'};
  const d = body.dados || {};
  const nome = String(d.nome||'').trim();
  if (!nome) return {ok:false, erro:'Informe o nome do lead'};

  const sheet = abaComCabecalho('Leads', LEAD_CABECALHO);
  const h = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  const agora = new Date().toISOString();

  if (body.id) {
    const achado = acharLead(sheet, body.id);
    if (!achado) return {ok:false, erro:'Lead n\u00e3o encontrado'};
    if (!podeVerLead(perfil, achado.dados)) return {ok:false, erro:'Sem permiss\u00e3o'};
    // Estagio so muda por moverLead, que e quem escreve o historico
    const valores = {};
    LEAD_CABECALHO.forEach(function(k){
      if (['id','estagio','criado_em','paciente_id'].indexOf(k) === -1 && d[k] !== undefined) valores[k] = d[k];
    });
    valores.atualizado_em = agora;
    gravarLead(sheet, achado.h, achado.linha, valores);
    return {ok:true, id: body.id};
  }

  // Cadastro rapido: nome e telefone bastam. Com e-mail, o lead ja nasce com
  // acesso ao portal (orcamento e mensagens direto com a equipe) e ganha o
  // cadastro em Pacientes com status 'Lead' - ver criarPacienteLead(). Sem
  // e-mail fica so no funil, e a conversao aponta depois para um paciente.
  if (!String(d.telefone||'').trim()) return {ok:false, erro:'Informe o telefone'};
  const email = String(d.email||'').trim().toLowerCase();
  if (email && email.indexOf('@') === -1) return {ok:false, erro:'Confira o e-mail, ou deixe em branco'};
  if (email && acharPacientePorEmail(email)) return {ok:false, erro:'Este e-mail já tem cadastro de paciente'};

  const outraPessoa = d.para_quem === 'outra' && String(d.paciente_nome||'').trim();
  const pacId = email ? criarPacienteLead({
    nome: outraPessoa ? String(d.paciente_nome).trim() : nome, email: email, telefone: d.telefone||'',
    responsavel: outraPessoa ? nome + (d.parentesco ? ' (' + String(d.parentesco).toLowerCase() + ')' : '') : '',
    data_nascimento: d.data_nascimento||'', linha: d.linha||'',
    observacoes: d.observacoes||'',
    criado_por: perfil.nome || perfil.email
  }) : '';

  const id = 'ld_' + Date.now() + '_' + Math.floor(Math.random()*9999);
  const estagio = ESTAGIOS_LEAD.indexOf(d.estagio) !== -1 ? d.estagio : ESTAGIOS_LEAD[0];
  const valores = {
    id: id, nome: nome, telefone: d.telefone||'', email: email,
    data_contato: d.data_contato || agora.slice(0,10),
    origem: d.origem||'', campanha: d.campanha||'', indicado_por: d.indicado_por||'',
    linha: d.linha||'', responsavel: d.responsavel || perfil.nome,
    observacoes: d.observacoes||'',
    para_quem: d.para_quem||'', paciente_nome: d.paciente_nome||'', parentesco: d.parentesco||'',
    data_nascimento: d.data_nascimento||'',
    estagio: estagio, motivo_perda: '', paciente_id: pacId,
    criado_em: agora, atualizado_em: agora
  };
  sheet.appendRow(h.map(function(k){ return valores[k] === undefined ? '' : valores[k]; }));
  registrarInteracao(id, '', estagio, d.obs || 'Lead cadastrado', perfil.nome || perfil.email);

  const convite = email ? solicitarReset({email: email, tipo: 'paciente'}) : null;
  return {ok:true, id:id, paciente_id:pacId, convite_enviado: !!(convite && convite.ok)};
}

// Toda mudanca de estagio passa por aqui, e por isso nenhuma passa sem log.
// Serve tambem para so anotar uma conversa: sem estagio novo, vira uma linha
// de historico com a observacao.
function moverLead(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil || !podeEditarLeads(perfil)) return {ok:false, erro:'Sem permiss\u00e3o'};
  const sheet = abaComCabecalho('Leads', LEAD_CABECALHO);
  const achado = acharLead(sheet, body.id);
  if (!achado) return {ok:false, erro:'Lead n\u00e3o encontrado'};

  const atual = String(achado.dados.estagio||'');
  const novo = body.estagio ? String(body.estagio) : atual;
  if (ESTAGIOS_LEAD.indexOf(novo) === -1) return {ok:false, erro:'Est\u00e1gio inv\u00e1lido'};

  const obs = String(body.obs||'').trim();
  // Perder um lead sem dizer por que e o que faz o funil nao ensinar nada
  const motivo = novo === ESTAGIO_PERDIDO ? String(body.motivo_perda||'') : '';
  if (novo === ESTAGIO_PERDIDO && !motivo) return {ok:false, erro:'Informe o motivo da perda'};

  const valores = {estagio: novo, atualizado_em: new Date().toISOString()};
  if (novo === ESTAGIO_PERDIDO) valores.motivo_perda = motivo;
  gravarLead(sheet, achado.h, achado.linha, valores);
  registrarInteracao(body.id, atual, novo,
    obs + (motivo ? (obs ? ' \u2014 ' : '') + 'Motivo: ' + motivo : ''),
    perfil.nome || perfil.email);
  return {ok:true, id:body.id, estagio:novo};
}

function historicoLead(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil || !podeVerLeads(perfil)) return {ok:false, erro:'Sem permiss\u00e3o'};
  const achado = acharLead(abaComCabecalho('Leads', LEAD_CABECALHO), body.id);
  if (!achado) return {ok:false, erro:'Lead n\u00e3o encontrado'};
  if (!podeVerLead(perfil, achado.dados)) return {ok:false, erro:'Sem permiss\u00e3o'};
  const linhas = lerAba(abaComCabecalho('LeadHistorico', LEADLOG_CABECALHO))
    .filter(function(r){ return String(r.lead_id) === String(body.id); })
    .sort(function(a,b){ return String(b.em||'').localeCompare(String(a.em||'')); });
  return {ok:true, dados: linhas};
}

// Converter e apontar o lead para um cadastro que ja existe. Nao cria
// paciente: duplicar cadastro e o que se quer evitar.
function converterLead(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil || !podeEditarLeads(perfil)) return {ok:false, erro:'Sem permiss\u00e3o'};
  const sheet = abaComCabecalho('Leads', LEAD_CABECALHO);
  const achado = acharLead(sheet, body.id);
  if (!achado) return {ok:false, erro:'Lead n\u00e3o encontrado'};

  // Lead cadastrado depois do acesso automatico ja nasce vinculado a um
  // paciente (criarPacienteLead, em salvarLead); leads antigos, de antes
  // disso, ainda dependem de escolher um cadastro existente na tela.
  const pacienteId = achado.dados.paciente_id || body.paciente_id;
  if (!pacienteId) return {ok:false, erro:'Informe o paciente para vincular'};

  const acPac = acharPacientePorId(pacienteId);
  if (!acPac) return {ok:false, erro:'Paciente n\u00e3o encontrado'};
  const pac = acPac.obj;

  const atual = String(achado.dados.estagio||'');

  // So dispara a boas-vindas na primeira vez que sai de 'Lead' - reconverter
  // (ex.: motivo_perda revertido) nao deve mandar a mensagem de novo.
  if (String(pac.status||'').toLowerCase() === 'lead') {
    const iStatus = acPac.h.indexOf('status');
    if (iStatus !== -1) acPac.sheet.getRange(acPac.linha, iStatus+1).setValue('Ativo');
    enviarMensagemDaClinica(pacienteId,
      'Boas-vindas ao seu programa de acompanhamento personalizado na Casa Oliveira! \ud83c\udf89',
      perfil);
    avisarNovoPaciente(pac, perfil);
  }

  gravarLead(sheet, achado.h, achado.linha, {
    paciente_id: pac.id, estagio: ESTAGIO_GANHO, motivo_perda: '',
    linha: achado.dados.linha || pac.linha,
    atualizado_em: new Date().toISOString()
  });
  registrarInteracao(body.id, atual, ESTAGIO_GANHO,
    'Vinculado ao cadastro de ' + pac.nome, perfil.nome || perfil.email);
  return {ok:true, id:body.id, paciente_id:pac.id, paciente_nome:pac.nome};
}


// --- CONFIGURACAO DA CLINICA ----------------------------------
// Cabecalho dos documentos gerados: nome, CNPJ, contato e logo. Fica numa
// aba de chave/valor para a clinica mudar sem mexer no codigo.
const CONFIG_PADRAO = {
  nome: 'CASA OLIVEIRA',
  razao_social: 'Espa\u00e7o de Habilita\u00e7\u00e3o, Preven\u00e7\u00e3o, Reabilita\u00e7\u00e3o e Pr\u00e1ticas Integrativas Oliveira LTDA',
  cnpj: '43.017.332/0001-91',
  endereco: 'Rua Dr. Samuel Porto, 396, Sa\u00fade, S\u00e3o Paulo - SP',
  telefone: '(11) 96579-0254',
  cidade: 'S\u00e3o Paulo',
  assinatura: 'Casa Oliveira Sa\u00fade',
  lema: 'N\u00e3o \u00e9 cl\u00ednica, \u00e9 Casa',
  rodape: 'Metr\u00f4 Sa\u00fade \u2022 Desenvolvimento Infantil \u00b7 Sa\u00fade da Mulher \u00b7 Reabilita\u00e7\u00e3o F\u00edsica \u00b7 Sa\u00fade Mental \u00b7 Gerontologia \u00b7 Bem-Estar',
};

function lerConfig() {
  if (_MEMO.config) return _MEMO.config;
  const c = cacheScript();
  try { const x = c && c.get('config'); if (x) { _MEMO.config = JSON.parse(x); return _MEMO.config; } } catch(e) {}
  const cfg = lerConfigDaPlanilha();
  try { if (c) c.put('config', JSON.stringify(cfg), 300); } catch(e) {}
  _MEMO.config = cfg;
  return cfg;
}
function lerConfigDaPlanilha() {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('Config');
  const cfg = {};
  // Sem nada gravado ainda, vale o timbrado que a clinica ja usava - assim o
  // primeiro documento ja sai certo, sem depender de alguem preencher antes
  if (!sheet || sheet.getLastRow() < 2) {
    Object.keys(CONFIG_PADRAO).forEach(function(k){ cfg[k] = CONFIG_PADRAO[k]; });
    return cfg;
  }
  const dados = sheet.getDataRange().getValues();
  for (let i=1;i<dados.length;i++) {
    if (dados[i][0]) cfg[String(dados[i][0])] = dados[i][1];
  }
  // completa o que ainda nao foi preenchido
  Object.keys(CONFIG_PADRAO).forEach(function(k){
    if (!cfg[k]) cfg[k] = CONFIG_PADRAO[k];
  });
  return cfg;
}

function obterConfig(token) {
  const info = getInfoToken(token);
  if (!info || info.role === 'paciente') return {ok:false, erro:'Sem permissao'};
  return {ok:true, dados: lerConfig()};
}

function salvarConfigClinica(body, token) {
  const info = getInfoToken(token);
  if (!info || info.role !== 'admin') return {ok:false, erro:'Sem permissao de admin'};
  delete _MEMO.config; try { const c = cacheScript(); if (c) c.remove('config'); } catch(e) {}

  const ss = getSpreadsheet();
  const sheet = getOuCria(ss, 'Config');
  if (sheet.getLastRow() === 0) sheet.appendRow(['chave','valor']);

  const dados = sheet.getDataRange().getValues();
  const linhaDe = {};
  for (let i=1;i<dados.length;i++) linhaDe[String(dados[i][0])] = i+1;

  Object.keys(body.dados||{}).forEach(function(k){
    const v = body.dados[k];
    if (linhaDe[k]) sheet.getRange(linhaDe[k], 2).setValue(v);
    else sheet.appendRow([k, v]);
  });
  return {ok:true};
}

// --- ORCAMENTO ------------------------------------------------
// Gera um PDF com o cabecalho da clinica e guarda como documento do
// paciente, entao ele baixa pela propria area e leva ao convenio.
function gerarOrcamento(body, token) {
  const info = getInfoToken(token);
  if (!info || info.role === 'paciente') return {ok:false, erro:'Sem permissao'};
  if (!body.paciente_id) return {ok:false, erro:'Paciente nao informado'};

  const tipo = String(body.tipo||'orcamento');
  if (tipo === 'declaracao' && !String(body.texto||'').trim())
    return {ok:false, erro:'Escreva o texto da declaracao'};
  if (tipo !== 'declaracao' && !(body.investimento||[]).length && !(body.protocolo||[]).length)
    return {ok:false, erro:'Preencha ao menos o protocolo ou o investimento'};

  const pac = acharPacientePorId(body.paciente_id);
  if (!pac) return {ok:false, erro:'Paciente nao encontrado'};

  const cfg = lerConfig();
  const numero = proximoNumeroOrcamento();
  const html = htmlDocumento(cfg, pac.obj, body, info);

  const rotulos = {declaracao:'Declara\u00e7\u00e3o', orcamento:'Or\u00e7amento', proposta:'Proposta'};
  const rotulo = rotulos[tipo] || 'Documento';

  let arquivo;
  try {
    const blob = Utilities.newBlob(html, 'text/html', 'doc.html')
                          .getAs('application/pdf')
                          .setName(rotulo + ' ' + numero.replace('/','-') + ' - ' + (pac.obj.nome||'') + '.pdf');
    arquivo = pastaDoPaciente(body.paciente_id, pac.obj.nome).createFile(blob);
  } catch(e) {
    return {ok:false, erro:'Nao foi possivel gerar o PDF: ' + e.toString()};
  }

  const ss = getSpreadsheet();
  const sheet = getOuCria(ss, 'Documentos');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['id','paciente_id','nome','tipo','categoria','drive_id','tamanho',
                     'visivel_paciente','enviado_por','enviado_nome','criado_em']);
  }
  const id = 'doc_' + Date.now() + '_' + Math.floor(Math.random()*9999);
  sheet.appendRow([
    id, body.paciente_id, arquivo.getName(), 'application/pdf', rotulo,
    arquivo.getId(), arquivo.getSize(),
    body.visivel_paciente === false ? 'Nao' : 'Sim',
    info.email, body.autor_nome || '', new Date().toISOString()
  ]);

  // Guarda o conteudo para reabrir e refazer depois sem redigitar
  const so = getOuCria(ss, 'Orcamentos');
  if (so.getLastRow() === 0) {
    so.appendRow(['id','numero','tipo','paciente_id','conteudo','documento_id','criado_por','criado_em']);
  }
  so.appendRow([
    'orc_' + Date.now(), numero, tipo, body.paciente_id, JSON.stringify(body),
    id, info.email, new Date().toISOString()
  ]);

  return {ok:true, documento_id:id, numero:numero};
}

function proximoNumeroOrcamento() {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('Orcamentos');
  const ano = new Date().getFullYear();
  let maior = 0;
  if (sheet && sheet.getLastRow() > 1) {
    const dados = sheet.getDataRange().getValues();
    const iNum = dados[0].indexOf('numero');
    for (let i=1;i<dados.length;i++) {
      const m = /^(\d+)\/(\d{4})$/.exec(String(dados[i][iNum]||''));
      if (m && Number(m[2]) === ano) maior = Math.max(maior, Number(m[1]));
    }
  }
  return (maior + 1) + '/' + ano;
}

function totalDosItens(itens) {
  let t = 0;
  itens.forEach(function(i){
    t += (Number(i.quantidade)||0) * (Number(i.valor)||0);
  });
  return t;
}

function dinheiro(v) {
  const n = Number(v)||0;
  return 'R$ ' + n.toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function escapeHtml(s) {
  return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;')
    .replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

// O layout segue os documentos que a clinica ja usava em Word: mesmo
// cabecalho institucional, secoes numeradas em verde, tabelas de duas colunas
// e o rodape com o lema. Tres tipos partilham a moldura e mudam o miolo.
function htmlDocumento(cfg, pac, body, info) {
  const tipo = String(body.tipo || 'orcamento');
  const hoje = new Date();
  const meses = ['janeiro','fevereiro','marco','abril','maio','junho','julho',
                 'agosto','setembro','outubro','novembro','dezembro'];
  const dataExtenso = (cfg.cidade || 'Sao Paulo') + ', ' + hoje.getDate() + ' de ' +
                      meses[hoje.getMonth()] + ' de ' + hoje.getFullYear();

  const titulos = {
    declaracao: 'DECLARACAO DE ACOMPANHAMENTO',
    orcamento:  'ORCAMENTO DE CUIDADO',
    proposta:   'PROPOSTA DE CUIDADO'
  };
  const titulo = body.titulo || titulos[tipo] || titulos.orcamento;

  const logo = cfg.logo
    ? '<img src="' + escapeHtml(cfg.logo) + '" class="logo">'
    : '<div class="marca">' + escapeHtml(cfg.nome || 'CASA OLIVEIRA') + '</div>';

  let miolo = '';
  if (tipo === 'declaracao') miolo = mioloDeclaracao(body);
  else miolo = mioloProposta(body, tipo);

  const assinatura = tipo === 'declaracao'
    ? '<div class="assina">' +
        '<div class="assina-nome">' + escapeHtml(body.assina_nome || info.email) + '</div>' +
        (body.assina_funcao ? '<div>' + escapeHtml(body.assina_funcao) + '</div>' : '') +
        (body.assina_registro ? '<div>' + escapeHtml(body.assina_registro) + '</div>' : '') +
      '</div>'
    : '<div class="assina">' +
        '<div class="assina-nome">' + escapeHtml(cfg.assinatura || cfg.nome || '') + '</div>' +
        (body.linha_rotulo ? '<div>Linha ' + escapeHtml(body.linha_rotulo) + '</div>' : '') +
      '</div>';

  return '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>' +
    '@page{margin:34px 42px;}' +
    'html,body{background:#ffffff !important;}' +
    'body{font-family:Arial,Helvetica,sans-serif;color:#1a1714;font-size:11.5pt;line-height:1.55;' +
      '-webkit-print-color-adjust:exact;print-color-adjust:exact;}' +
    '.topo{text-align:center;border-bottom:1.5px solid #4a7c59;padding-bottom:9px;margin-bottom:16px;}' +
    '.marca{font-family:Georgia,"Times New Roman",serif;font-size:22pt;font-weight:bold;color:#2d5a3d;letter-spacing:.5px;}' +
    '.logo{max-height:62px;max-width:230px;}' +
    '.razao{font-style:italic;font-size:8.5pt;color:#3a3a3a;margin-top:2px;}' +
    '.contato{font-size:8pt;color:#3a3a3a;margin-top:2px;}' +
    '.data{text-align:right;font-style:italic;font-size:10.5pt;margin:14px 0 16px;}' +
    'h1{font-family:Georgia,serif;font-size:16pt;color:#2d5a3d;text-align:center;margin:0 0 4px;letter-spacing:.3px;}' +
    '.sub{text-align:center;font-style:italic;font-size:10.5pt;color:#3a3a3a;margin-bottom:18px;}' +
    'h2{font-family:Georgia,serif;font-size:12pt;color:#2d5a3d;margin:18px 0 6px;' +
       'border-bottom:1px solid #cfe0d4;padding-bottom:3px;}' +
    'table{width:100%;border-collapse:collapse;margin:8px 0;}' +
    'td,th{border:1px solid #7f7f7f;padding:6px 9px;font-size:10.5pt;vertical-align:top;' +
      'background:#ffffff;color:#1a1714;}' +
    '.rot{background:#eaf2ec !important;font-weight:bold;color:#2d5a3d;width:34%;}' +
    'th{background:#eaf2ec !important;color:#2d5a3d;text-align:left;}' +
    'ul{margin:6px 0 0;padding-left:20px;} li{margin-bottom:5px;}' +
    'p{margin:0 0 11px;text-align:justify;}' +
    '.nota{font-style:italic;font-size:10pt;color:#3a3a3a;margin-top:10px;}' +
    '.assina{margin-top:30px;padding-top:12px;border-top:1px solid #1a1714;text-align:center;font-size:10.5pt;}' +
    '.assina-nome{font-weight:bold;}' +
    '.rodape{margin-top:34px;padding-top:9px;border-top:1px solid #cfe0d4;text-align:center;' +
       'font-size:8pt;color:#5c5650;}' +
    '.lema{font-style:italic;}' +
    '</style></head><body>' +
    '<div class="topo">' + logo +
      (cfg.razao_social ? '<div class="razao">' + escapeHtml(cfg.razao_social) + '</div>' : '') +
      '<div class="contato">' +
        (cfg.cnpj ? 'CNPJ ' + escapeHtml(cfg.cnpj) + ' &nbsp;&bull;&nbsp; ' : '') +
        (cfg.endereco ? escapeHtml(cfg.endereco) + ' &nbsp;&bull;&nbsp; ' : '') +
        (cfg.telefone ? escapeHtml(cfg.telefone) : '') +
      '</div></div>' +
    '<div class="data">' + escapeHtml(dataExtenso) + '</div>' +
    '<h1>' + escapeHtml(titulo) + '</h1>' +
    (body.subtitulo ? '<div class="sub">' + escapeHtml(body.subtitulo) + '</div>' : '') +
    (tipo !== 'declaracao' ? blocoPaciente(pac, body) : '') +
    miolo +
    '<p style="margin-top:22px"><i>\u00c0 disposi\u00e7\u00e3o.</i></p>' +
    assinatura +
    '<div class="rodape">' +
      (cfg.lema ? '<div class="lema">"' + escapeHtml(cfg.lema) + '"</div>' : '') +
      (cfg.rodape ? '<div>' + escapeHtml(cfg.rodape) + '</div>' : '') +
    '</div></body></html>';
}

function blocoPaciente(pac, body) {
  let t = '<table>';
  t += '<tr><td class="rot">Paciente</td><td>' + escapeHtml(pac.nome||'') + '</td></tr>';
  if (body.cpf) t += '<tr><td class="rot">CPF</td><td>' + escapeHtml(body.cpf) + '</td></tr>';
  return t + '</table>';
}

function mioloDeclaracao(body) {
  const paragrafos = String(body.texto||'').split(/\n\s*\n/).filter(function(p){ return p.trim(); });
  return paragrafos.map(function(p){
    return '<p>' + escapeHtml(p.trim()).replace(/\n/g,'<br>') + '</p>';
  }).join('');
}

function mioloProposta(body, tipo) {
  let h = '';
  let n = 0;

  if ((body.protocolo||[]).length) {
    n++;
    h += '<h2>' + n + '. ' + escapeHtml(body.protocolo_titulo || 'Protocolo Individualizado') + '</h2><ul>' +
      body.protocolo.map(function(i){ return '<li>' + escapeHtml(i) + '</li>'; }).join('') + '</ul>';
  }
  if ((body.objetivos||[]).length) {
    n++;
    h += '<h2>' + n + '. Objetivos Terap\u00eauticos</h2><ul>' +
      body.objetivos.map(function(i){ return '<li>' + escapeHtml(i) + '</li>'; }).join('') + '</ul>';
  }
  // O cronograma e o que distingue a proposta do orcamento
  if (tipo === 'proposta' && (body.cronograma||[]).length) {
    n++;
    h += '<h2>' + n + '. Cronograma</h2>' +
      '<table><tr><th>Sessao</th><th>Dia da semana</th><th>Dia</th><th>Profissional</th></tr>' +
      body.cronograma.map(function(s, i){
        return '<tr><td>' + (i+1) + '</td><td>' + escapeHtml(s.dia_semana||'') +
               '</td><td>' + escapeHtml(s.data||'') + '</td><td>' + escapeHtml(s.profissional||'') + '</td></tr>';
      }).join('') + '</table>';
  }
  if ((body.investimento||[]).length) {
    n++;
    h += '<h2>' + n + '. Investimento</h2><table>' +
      body.investimento.map(function(l){
        return '<tr><td class="rot">' + escapeHtml(l.rotulo||'') + '</td><td>' + escapeHtml(l.valor||'') + '</td></tr>';
      }).join('') + '</table>';
  }
  if (body.observacoes) h += '<div class="nota">' + escapeHtml(body.observacoes) + '</div>';
  return h;
}

// --- EXERCICIOS -----------------------------------------------
// A clinica mantem a biblioteca (aba Exercicios, pelo CRUD comum) e o
// profissional monta a serie de cada paciente em Prescricoes. Aqui so
// entregamos ao paciente a serie que e dele.
function meusExercicios(token) {
  const info = getInfoToken(token);
  if (!info || info.role !== 'paciente' || !info.refId) return {ok:false, erro:'Sessao invalida'};

  const ss = getSpreadsheet();
  const sp = ss.getSheetByName('Prescricoes');
  if (!sp || sp.getLastRow() < 2) return {ok:true, dados:null};

  const dados = sp.getDataRange().getValues();
  const h = dados[0];
  let minha = null;
  for (let i=1;i<dados.length;i++) {
    const o = {}; h.forEach(function(k,j){ o[k]=dados[i][j]; });
    if (!o.id || String(o.paciente_id) !== String(info.refId)) continue;
    if (String(o.ativa||'Sim').toLowerCase().indexOf('n') === 0) continue;
    // vale a mais recente
    if (!minha || String(o.criado_em||'') > String(minha.criado_em||'')) minha = o;
  }
  if (!minha) return {ok:true, dados:null};

  // Traz os dados de cada exercicio da biblioteca, para o paciente ver
  // nome, series e como fazer - nao so um identificador
  const se = ss.getSheetByName('Exercicios');
  const biblioteca = {};
  if (se && se.getLastRow() > 1) {
    const de = se.getDataRange().getValues();
    const he = de[0];
    for (let i=1;i<de.length;i++) {
      const o = {}; he.forEach(function(k,j){ o[k]=de[i][j]; });
      if (o.id) biblioteca[String(o.id)] = o;
    }
  }

  let escolhidos = [];
  try { escolhidos = JSON.parse(minha.exercicios || '[]'); } catch(e) {}

  const lista = escolhidos.map(function(x){
    const b = biblioteca[String(x.id)] || {};
    return {
      nome: b.nome || x.nome || '',
      categoria: b.categoria || '',
      descricao: b.descricao || '',
      video: b.video || '',
      series: x.series || b.series || '',
      repeticoes: x.repeticoes || b.repeticoes || '',
      frequencia: x.frequencia || '',
      observacao: x.observacao || ''
    };
  }).filter(function(x){ return x.nome; });

  return {ok:true, dados:{
    titulo: minha.titulo || 'Exercicios para casa',
    orientacoes: minha.orientacoes || '',
    atualizado_em: minha.criado_em || '',
    exercicios: lista
  }};
}

// --- CRUD -----------------------------------------------------
// O Sheets converte sozinho o texto '2026-10' (mes do Financeiro) em data,
// e o filtro por mes deixava de achar o lancamento - parecia que nao tinha
// gravado. Gravamos com apostrofo, que mantem como texto, e na leitura
// devolvemos 'aaaa-mm' mesmo para as linhas antigas, ja convertidas em data.
function gravarCelula(v) {
  return (typeof v === 'string' && /^\d{4}-\d{2}$/.test(v)) ? "'" + v : v;
}
function lerCelula(k, v) {
  if (k === 'mes' && v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM');
  return v;
}

function listar(body, token) {
  const tabela = ABAS[body.tabela];
  if (!tabela) return {ok:false,erro:'Tabela inv\u00e1lida: '+body.tabela};
  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,tabela);
  const dados = sheet.getDataRange().getValues();
  if (dados.length<2) return {ok:true,dados:[]};
  const h = dados[0];
  let rows = dados.slice(1)
    .map(row => { const o={}; h.forEach((k,i)=>o[k]=lerCelula(k,row[i])); return o; })
    .filter(r => r.id && r.id!=='');

  if (body.filtros) {
    Object.entries(body.filtros).forEach(([k,v]) => {
      rows = rows.filter(r => String(r[k]||'').toLowerCase()===String(v||'').toLowerCase());
    });
  }

  // Quem ve qual paciente e decidido aqui, pelo e-mail do token - nunca pelo
  // role/nome_usuario que a tela manda, que qualquer um poderia trocar.
  // Mesma regra das mensagens: gestao tudo, coordenacao as suas linhas,
  // profissional os pacientes de que e terapeuta de referencia.
  if (body.tabela==='pacientes' || TABELAS_CLINICAS.indexOf(body.tabela) !== -1) {
    const perfil = perfilDaEquipe(token || body.token);
    if (!perfil) return {ok:false, erro:'Sem permiss\u00e3o'};
    if (perfil.role !== 'admin') {
      if (body.tabela==='pacientes') {
        // Recepção e administrativo trabalham com o cadastro de todos (agendar,
        // cobrar, atender o telefone); o prontuário continua restrito abaixo
        const cadastroTodo = /recep|comercial|administra/i.test(String(perfil.funcao||''));
        rows = rows.filter(r => cadastroTodo || podeVerPaciente(perfil, r));
      } else {
        const pacs = mapaPacientes(), vis = {};
        rows = rows.filter(r => {
          const pid = String(r.paciente_id||'');
          if (!pid) return true;
          if (!(pid in vis)) vis[pid] = podeVerPaciente(perfil, pacs[pid]);
          return vis[pid];
        });
      }
    }
  }

  if (body.tabela==='evolucoes') rows = ocultarReservado(rows, token || body.token);

  return {ok:true, dados:rows};
}

// Parte reservada da evolucao (coluna texto_restrito): so sai do servidor
// para a gestao, a coordenacao da linha do paciente, a terapeuta de
// referencia (terapeuta_nome da ficha) e quem escreveu aquela evolucao. Para
// os demais a coluna e removida aqui - esconder so na tela nao adiantaria,
// a resposta da planilha chegaria inteira ao navegador. Quem nao ve recebe
// tem_restrito:true, para a tela avisar que existe uma parte reservada.
// Uma linha da aba como objeto, pelo id (ou null)
function linhaPorId(aba, id) {
  const sheet = getSpreadsheet().getSheetByName(aba);
  if (!sheet || sheet.getLastRow() < 2 || !id) return null;
  const dados = sheet.getDataRange().getValues();
  const h = dados[0], iId = h.indexOf('id');
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][iId]) === String(id)) { const o = {}; h.forEach(function(k,j){ o[k] = dados[i][j]; }); return o; }
  }
  return null;
}

function ocultarReservado(rows, token) {
  // historico_restrito guarda as versoes antigas da parte reservada (retificacao)
  const reservado = function(r){ return String(r.texto_restrito||'').trim() || String(r.historico_restrito||'').trim(); };
  if (!rows.some(reservado)) return rows;
  const perfil = perfilDaEquipe(token);
  const pacs = mapaPacientes();
  const email = perfil ? String(perfil.email||'').toLowerCase() : '';
  const cache = {};
  return rows.map(function(r) {
    if (!reservado(r)) return r;
    const pid = String(r.paciente_id||'');
    if (!(pid in cache)) cache[pid] = !!perfil && podeVerPaciente(perfil, pacs[pid]);
    const autora = !!email && String(r.autor_email||'').toLowerCase() === email;
    if (cache[pid] || autora) return r;
    const o = {}; Object.keys(r).forEach(function(k){ if (k !== 'texto_restrito' && k !== 'historico_restrito') o[k] = r[k]; });
    o.tem_restrito = !!String(r.texto_restrito||'').trim();
    return o;
  });
}

function salvar(body) {
  esquecerAba('Profissionais'); delete _MEMO.equipe;
  const tabela = ABAS[body.tabela];
  if (!tabela) return {ok:false,erro:'Tabela inv\u00e1lida'};
  if (!body.dados) return {ok:false,erro:'Dados vazios'};
  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,tabela);
  let dados = sheet.getDataRange().getValues();
  let h = dados[0];

  // ID unico
  const id = 'co_'+Date.now()+'_'+Math.floor(Math.random()*9999);
  body.dados.id = id;
  body.dados.criado_em = new Date().toISOString();

  // Adicionar headers que faltam
  const novos = Object.keys(body.dados).filter(k=>!h.includes(k));
  if (novos.length>0) {
    h = [...h,...novos];
    sheet.getRange(1,1,1,h.length).setValues([h]);
  }

  const linha = h.map(k => {
    const v = body.dados[k];
    if (v===undefined||v===null) return '';
    if (Array.isArray(v)) return v.join(', ');
    return gravarCelula(v);
  });

  sheet.appendRow(linha);
  return {ok:true, id, dados:body.dados};
}

function atualizar(body) {
  esquecerAba('Profissionais'); delete _MEMO.equipe;
  const tabela = ABAS[body.tabela];
  if (!tabela) return {ok:false,erro:'Tabela inv\u00e1lida'};
  if (!body.id) return {ok:false,erro:'ID n\u00e3o fornecido'};
  if (!body.dados) return {ok:false,erro:'Dados vazios'};
  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,tabela);
  const todos = sheet.getDataRange().getValues();
  let h = todos[0];
  const iId = h.indexOf('id');
  if (iId===-1) return {ok:false,erro:'Coluna id n\u00e3o existe'};

  for (let i=1;i<todos.length;i++) {
    if (String(todos[i][iId])===String(body.id)) {
      body.dados.atualizado_em = new Date().toISOString();
      Object.entries(body.dados).forEach(([k,v]) => {
        let col = h.indexOf(k);
        if (col===-1) {
          h.push(k);
          col = h.length-1;
          sheet.getRange(1,col+1).setValue(k);
        }
        const val = Array.isArray(v)?v.join(', '):(v===null?'':gravarCelula(v));
        sheet.getRange(i+1,col+1).setValue(val);
      });
      return {ok:true, id:body.id};
    }
  }
  return {ok:false, erro:'ID n\u00e3o encontrado: '+body.id};
}

function deletar(body) {
  const tabela = ABAS[body.tabela];
  if (!tabela) return {ok:false,erro:'Tabela inv\u00e1lida'};
  if (!body.id) return {ok:false,erro:'ID n\u00e3o fornecido'};
  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,tabela);
  const todos = sheet.getDataRange().getValues();
  const h = todos[0];
  const iId = h.indexOf('id');
  for (let i=1;i<todos.length;i++) {
    if (String(todos[i][iId])===String(body.id)) {
      sheet.deleteRow(i+1);
      return {ok:true};
    }
  }
  return {ok:false,erro:'N\u00e3o encontrado'};
}

// --- PROFISSIONAIS ---------------------------------------------
// A tela de Equipe (gestão) pede tambem quem esta Inativo, para poder
// reativar ou remover; o resto do sistema so recebe quem esta ativo.
// CPF/CNPJ do profissional so sai para a gestao.
function listarProfs(token, body) {
  const info = getInfoToken(token);
  const ehAdmin = !!info && info.role === 'admin';
  const comInativos = ehAdmin && !!(body && body.incluir_inativos);
  if (!info) return {ok:false,erro:'Token inv\u00e1lido'};
  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,'Profissionais');
  const dados = sheet.getDataRange().getValues();
  if (dados.length<2) return {ok:true,dados:[]};
  const h = dados[0];
  const profs = dados.slice(1)
    .map(row => { const o={}; h.forEach((k,i)=>{ if(k!=='senha_hash' && (ehAdmin || (k!=='documento' && k!=='comissao_tipo' && k!=='comissao_valor'))) o[k]=row[i]; }); return o; })
    .filter(r => r.id && (comInativos || (r.status||'Ativo')!=='Inativo'));
  return {ok:true, dados:profs};
}

function convidarProf(body, token) {
  const info = getInfoToken(token);
  if (!info||info.role!=='admin') return {ok:false,erro:'Sem permiss\u00e3o de admin'};
  if (!body.email||!body.nome) return {ok:false,erro:'Nome e e-mail obrigat\u00f3rios'};

  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,'Profissionais');
  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const iEmail = h.indexOf('email');

  // Verificar duplicata
  for (let i=1;i<dados.length;i++) {
    if ((dados[i][iEmail]||'').toLowerCase()===(body.email||'').toLowerCase()) {
      return {ok:false,erro:'E-mail j\u00e1 cadastrado'};
    }
  }

  const id = 'prof_'+Date.now();
  // Sem senha informada, sorteia uma. Um padrao fixo seria adivinhavel por
  // qualquer pessoa que conheca o e-mail de alguem da equipe.
  const senhaInicial = String(body.senha_inicial||'').trim() || gerarSenha();

  // Garantir header
  if (!h.includes('id')) {
    sheet.getRange(1,1,1,8).setValues([['id','nome','email','funcao','nivel_acesso','senha_hash','linhas','status']]);
  }

  // Guarda ja com hash - a senha em texto puro nao fica na planilha
  sheet.appendRow([id, body.nome, body.email, body.funcao||'', body.nivel||'profissional',
                   hashSenha(body.email, senhaInicial), (body.linhas||[]).join(', '), 'Ativo']);
  // registro profissional (CREFITO, CRP, CRFa) - assina os documentos gerados
  if (body.registro) {
    const hh = sheet.getDataRange().getValues()[0];
    let iReg = hh.indexOf('registro');
    if (iReg === -1) { iReg = hh.length; sheet.getRange(1, iReg+1).setValue('registro'); }
    sheet.getRange(sheet.getLastRow(), iReg+1).setValue(body.registro);
  }

  // Enviar e-mail
  try {
    MailApp.sendEmail({
      to: body.email,
      subject: 'Seu acesso ao Sistema Casa Oliveira',
      htmlBody: '<div style="font-family:Arial,sans-serif;max-width:480px">' +
        '<h2 style="color:#1d6b58">Casa Oliveira</h2>' +
        '<p>Ol\u00e1, <strong>' + body.nome + '</strong>!</p>' +
        '<p>Voc\u00ea foi adicionado(a) ao sistema cl\u00ednico.</p>' +
        '<div style="background:#f5f5f5;padding:16px;border-radius:8px;margin:16px 0">' +
        '<p>\u1f4e7 E-mail: <strong>' + body.email + '</strong></p>' +
        '<p>\u1f511 Senha inicial: <strong>' + senhaInicial + '</strong></p>' +
        '</div>' +
        '<p>Acesse: <a href="' + URL_SISTEMA + '">Sistema Casa Oliveira</a></p>' +
        '<p style="color:#666;font-size:13px">Troque esta senha no primeiro acesso, ' +
        'pelo menu do seu perfil \u2192 Alterar senha.</p>' +
        '</div>'
    });
  } catch(e) { /* e-mail falhou, usuario ainda criado */ }

  return {ok:true, id, mensagem:'Profissional cadastrado e e-mail enviado.'};
}

// --- HELPERS --------------------------------------------------
function getOuCria(ss, nome) {
  const existente = ss.getSheetByName(nome);
  if (existente) return existente;
  try {
    return ss.insertSheet(nome);
  } catch (e) {
    // Duas chamadas simultaneas podem checar "nao existe" ao mesmo tempo e
    // as duas tentarem criar a aba; quem perdeu a corrida so precisa pegar
    // a referencia que a outra ja criou, em vez de quebrar a tela.
    const criada = ss.getSheetByName(nome);
    if (criada) return criada;
    throw e;
  }
}

function resp(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}


// --- AUTORIZACAO DO DRIVE -------------------------------------
// Rode esta funcao UMA VEZ pelo editor (menu Executar) para o Google pedir
// permissao de acesso ao Drive. Num app da web a tela de permissao nao
// aparece sozinha - o script apenas falha - entao ela precisa ser disparada
// aqui, pela dona do script.
function autorizarDrive() {
  const achadas = DriveApp.getFoldersByName(PASTA_DOCS);
  const pasta = achadas.hasNext() ? achadas.next() : DriveApp.createFolder(PASTA_DOCS);
  Logger.log('OK! Acesso ao Drive autorizado.');
  Logger.log('Pasta dos documentos: ' + pasta.getName());
  Logger.log('Link: ' + pasta.getUrl());
  return 'Drive autorizado. Pasta: ' + pasta.getUrl();
}

// --- SETUP (rode uma vez, so numa planilha nova) --------------
// ATENCAO: este repositorio e publico. Defina a senha abaixo na hora de
// rodar e apague o valor antes de salvar o arquivo de volta no Git.
const SENHA_INICIAL_ADMIN = 'TROQUE_AQUI';

function setupAdmin() {
  const ss = getSpreadsheet();
  if(!ss) { Logger.log('ERRO: Planilha n\u00e3o encontrada.'); return; }
  if (SENHA_INICIAL_ADMIN === 'TROQUE_AQUI') {
    Logger.log('ERRO: defina SENHA_INICIAL_ADMIN antes de rodar o setup.');
    return;
  }

  // Profissionais
  const sp = getOuCria(ss,'Profissionais');
  sp.clear();
  sp.getRange(1,1,1,8).setValues([['id','nome','email','funcao','nivel_acesso','senha_hash','linhas','status']]);
  const emailAdmin = 'clinicaoliveira20@gmail.com';
  sp.appendRow(['prof_admin','Dra. Ana Paula',emailAdmin,'Gestora / S\u00f3cia','admin',
                hashSenha(emailAdmin,SENHA_INICIAL_ADMIN),'Todos','Ativo']);

  // Tokens
  const st = getOuCria(ss,'Tokens');
  st.clear();
  st.getRange(1,1,1,4).setValues([['token','email','role','expira']]);

  // Pedidos de redefinicao de senha
  const sr = getOuCria(ss,'Resets');
  sr.clear();
  sr.getRange(1,1,1,5).setValues([['token','email','expira','usado','criado_em']]);

  // Abas de dados
  const abas = ['Pacientes','PTS','Avaliacoes','Reunioes','Alertas','Monitoramentos','Checklists','Evolucoes','ListaEspera','Servicos','MyScore','Atelie','Programas','Documentos','Mensagens','Orcamentos','Exercicios','Prescricoes','Config'];
  abas.forEach(nome => {
    const s = getOuCria(ss,nome);
    if (s.getLastRow()===0) s.appendRow(['id','criado_em']);
  });

  Logger.log('\u2705 Setup conclu\u00eddo! Login: ' + emailAdmin);
  SpreadsheetApp.flush();
}

// --- MIGRACAO (opcional) --------------------------------------
// O login ja converte cada senha sozinho. Rode isto so se quiser
// converter todas de uma vez - depois disso, ninguem consegue ler as
// senhas na planilha, nem quem tem acesso a ela.
function migrarSenhasParaHash() {
  const ss = getSpreadsheet();
  const sheet = getOuCria(ss,'Profissionais');
  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const iEmail = h.indexOf('email');
  const iSenha = h.indexOf('senha_hash');
  let n = 0;
  for (let i=1;i<dados.length;i++) {
    const email = dados[i][iEmail];
    const senha = dados[i][iSenha];
    if (email && senha && !pareceHash(senha)) {
      sheet.getRange(i+1, iSenha+1).setValue(hashSenha(email, senha));
      n++;
    }
  }
  Logger.log('\u2705 ' + n + ' senha(s) convertida(s) para hash.');
  SpreadsheetApp.flush();
}

// --- AGENDA (Google Agenda) -------------------------------------
// Uma agenda do Google por profissional, guardada na coluna agenda_id da aba
// Profissionais. O ideal e a agenda ser da conta da clinica (botao "Criar
// agendas") e compartilhada com a profissional: se ela sai, a agenda fica.
// Quem ve o que e decidido aqui, como no prontuario:
//   gestao e recepcao: todas; coordenacao: as profissionais das linhas dela
//   (coluna linhas vazia = todas); profissional: so a propria.
// O evento guarda paciente_id, servico e status em tags do Google Agenda,
// que nao aparecem para o paciente nem no titulo.

function equipeComAgenda() {
  if (_MEMO.equipe) return _MEMO.equipe;
  getOuCria(getSpreadsheet(), 'Profissionais');
  const dados = valoresAba('Profissionais');
  if (dados.length < 2) return [];
  const h = dados[0];
  const col = function(n){ return h.indexOf(n); };
  const lista = [];
  for (let i=1;i<dados.length;i++) {
    const r = dados[i];
    const email = String(r[col('email')]||'').trim().toLowerCase();
    if (!email) continue;
    if (col('status') !== -1 && String(r[col('status')]||'Ativo').toLowerCase() === 'inativo') continue;
    lista.push({
      email: email,
      nome: String(r[col('nome')]||''),
      funcao: col('funcao') === -1 ? '' : String(r[col('funcao')]||''),
      linhas: col('linhas') === -1 ? [] : String(r[col('linhas')]||'').toLowerCase().split(',').map(function(x){return x.trim();}).filter(Boolean),
      agenda_id: col('agenda_id') === -1 ? '' : String(r[col('agenda_id')]||'').trim(),
      nivel: col('nivel_acesso') === -1 ? '' : String(r[col('nivel_acesso')]||'').trim().toLowerCase(),
      linhaPlanilha: i+1
    });
  }
  // Recepcao e administrativo nao atendem: nao tem agenda de atendimento
  _MEMO.equipe = lista.filter(function(p){ return !ehRecepcao(p) && !ehAdministracao(p); });
  return _MEMO.equipe;
}

function veTodasAgendas(perfil) {
  return perfil.role === 'admin' || ehRecepcao(perfil);
}

// Agenda de quem e da gestao (nivel admin) e privada: so a gestao ve e marca
// nela. Recepcao, coordenacao e profissionais nao enxergam nem conseguem
// colocar atendimento ou reuniao ali.
function equipeQueEnxerga(perfil) {
  const equipe = equipeComAgenda();
  return perfil.role === 'admin' ? equipe : equipe.filter(function(p){ return p.nivel !== 'admin'; });
}
function agendasVisiveis(perfil) {
  const equipe = equipeQueEnxerga(perfil);
  const eu = String(perfil.email||'').toLowerCase();
  if (veTodasAgendas(perfil)) return equipe;
  if (perfil.role === 'coordenador') {
    if (!perfil.linhas.length || perfil.linhas.indexOf('todos') !== -1) return equipe;
    return equipe.filter(function(p) {
      return p.email === eu || p.linhas.some(function(l){ return perfil.linhas.indexOf(l) !== -1; });
    });
  }
  return equipe.filter(function(p){ return p.email === eu; });
}

function agendaDe(prof) {
  if (!prof || !prof.agenda_id) return null;
  try { return CalendarApp.getCalendarById(prof.agenda_id); } catch(e) { return null; }
}

// ── PRIMEIRO ATENDIMENTO NA CASA ──
// Marcado na hora de criar o agendamento: a pessoa nunca teve evolução
// registrada nem sessão antes dessa (falta e ausência justificada não contam).
// Quem já veio fica guardado no cache por 6 h, para séries não pesarem.
function pacientesComEvolucao() {
  if (_MEMO.comEvo) return _MEMO.comEvo;
  const out = {};
  const sh = getSpreadsheet().getSheetByName(ABAS.evolucoes);
  if (sh && sh.getLastRow() > 1) {
    const h = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0], i = h.indexOf('paciente_id');
    if (i !== -1) sh.getRange(2, i+1, sh.getLastRow()-1, 1).getValues().forEach(function(r){ if (r[0]) out[String(r[0])] = true; });
  }
  return (_MEMO.comEvo = out);
}
function ehPrimeiraVez(pid, inicio, idNovo) {
  const c = cacheScript(), k = 'javeio:' + pid;
  const lembrar = function(){ if (c) try { c.put(k, '1', 21600); } catch(e) {} return false; };
  if (c) try { if (c.get(k)) return false; } catch(e) {}
  if (pacientesComEvolucao()[String(pid)]) return lembrar();
  const antes = sessoesDoPaciente(pid, new Date(inicio.getTime() - 730*86400000), inicio).filter(function(x){
    const st = x.ev.getTag('status') || '';
    return x.ev.getId() !== idNovo && x.ev.getTag('tipo') !== 'reuniao' && st !== 'falta' && st !== 'justificada';
  });
  return antes.length ? lembrar() : true;
}

// =============================================================
// PACOTES DE SESSOES
// Uma linha por pacote vendido na aba Pacotes. A venda vira uma ou mais
// linhas em Financeiro > Servicos (parcelas), e e ali que se controla o que
// foi pago. Cada sessao marcada "realizado" na agenda desconta sozinha do
// pacote mais antigo do mesmo servico (e falta / ausencia justificada, se as
// regras da Config mandarem). A sessao descontada nao vira cobranca avulsa.
// =============================================================
const PACOTE_CAB = ['id','criado_em','paciente_id','paciente','servico','sessoes','usadas','valor','data_venda','validade','status','consumo','obs','vendido_por','atualizado_em'];
function semAcento(t) { return String(t||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase().trim(); }
function abaPacotes() {
  const sh = getOuCria(getSpreadsheet(), ABAS.pacotes);
  if (sh.getLastRow() === 0) sh.appendRow(PACOTE_CAB);
  return sh;
}
function lerPacotes() {
  const sh = abaPacotes(), v = sh.getDataRange().getValues(), h = v[0], out = [];
  for (let i=1;i<v.length;i++) {
    const o = {_linha: i+1}; h.forEach(function(k,j){ o[k] = v[i][j] instanceof Date ? Utilities.formatDate(v[i][j], Session.getScriptTimeZone(), 'yyyy-MM-dd') : v[i][j]; });
    if (!o.id) continue;
    try { o.consumo = o.consumo ? JSON.parse(o.consumo) : []; } catch(e) { o.consumo = []; }
    o.sessoes = Number(o.sessoes)||0; o.usadas = o.consumo.length;
    out.push(o);
  }
  return {sh: sh, h: h, lista: out};
}
function gravarPacote(P, o) {
  const campos = {usadas: o.consumo.length, consumo: JSON.stringify(o.consumo), status: o.status, atualizado_em: new Date().toISOString()};
  Object.keys(campos).forEach(function(k){ const c = P.h.indexOf(k); if (c !== -1) P.sh.getRange(o._linha, c+1).setValue(campos[k]); });
}
function podeVenderPacote(perfil) { return veValorSessao(perfil); }
function sessaoConsomePacote(status) {
  if (status === 'realizado') return true;
  const c = lerConfig() || {};
  if (status === 'falta') return String(c.pacote_falta_consome||'') === 'sim';
  if (status === 'justificada') return String(c.pacote_justificada_consome||'') === 'sim';
  return false;
}
// Pacote ativo do paciente para uma sessao: primeiro o do mesmo servico,
// senao o mais antigo que ainda tem saldo (qualquer servico, menos Pilates,
// que funciona por plano). Assim qualquer agendamento de quem tem pacote
// ativo usa o pacote.
function pacoteParaSessao(P, pid, serv, dia, exigeSaldo) {
  if (!pid || /pilates/.test(serv)) return null;
  const cand = P.lista.filter(function(o){
    return String(o.paciente_id) === String(pid) && o.status !== 'encerrado' && !/pilates/.test(semAcento(o.servico))
      && (!exigeSaldo || o.consumo.length < o.sessoes) && (!o.validade || String(o.validade) >= dia);
  }).sort(function(a,b){
    const ma = semAcento(a.servico) === serv ? 0 : 1, mb = semAcento(b.servico) === serv ? 0 : 1;
    return (ma - mb) || String(a.data_venda).localeCompare(String(b.data_venda)) || String(a.criado_em).localeCompare(String(b.criado_em));
  });
  return cand[0] || null;
}
// Na hora de agendar: a sessao ja nasce ligada ao pacote (aparece no painel
// como agendada). So desconta quando vira "realizado" (ou falta, se a regra mandar).
function vincularPacoteAoAgendar(ev, pid, servico, inicio) {
  try {
    const dia = Utilities.formatDate(inicio, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const o = pacoteParaSessao(lerPacotes(), pid, semAcento(servico), dia, false);
    if (o) ev.setTag('pacote_id', o.id);
  } catch (e) {}
}
function consumirPacote(ev, prof, status) {
  const pid = String(ev.getTag('paciente_id')||''), serv = semAcento(ev.getTag('servico'));
  if (!pid) return '';
  const P = lerPacotes(), atual = ev.getTag('pacote_id'), eid = ev.getId();
  const reg = {evento_id: eid, data: ev.getStartTime().toISOString(), profissional: prof.nome, status: status};
  const ja = P.lista.filter(function(o){ return o.consumo.some(function(c){ return c.evento_id === eid; }); })[0];
  if (ja) { ja.consumo.forEach(function(c){ if (c.evento_id === eid) c.status = status; }); gravarPacote(P, ja); return ja.id; }
  let o = atual ? P.lista.filter(function(x){ return x.id === atual && x.status !== 'encerrado' && x.consumo.length < x.sessoes; })[0] : null;
  if (!o) o = pacoteParaSessao(P, pid, serv, Utilities.formatDate(ev.getStartTime(), Session.getScriptTimeZone(), 'yyyy-MM-dd'), true);
  if (!o) return '';
  o.consumo.push(reg);
  o.consumo.sort(function(a,b){ return String(a.data).localeCompare(String(b.data)); });
  gravarPacote(P, o);
  ev.setTag('pacote_id', o.id);
  return o.id;
}
// Tira a sessao do consumo. Ao desmarcar a presenca, continua ligada ao
// pacote (agendada); ao excluir o atendimento, solta de vez.
function devolverPacote(ev, soltar) {
  const id = ev.getTag('pacote_id');
  if (!id) return;
  const P = lerPacotes(), o = P.lista.filter(function(x){ return x.id === id; })[0];
  if (o && o.consumo.some(function(c){ return c.evento_id === ev.getId(); })) {
    o.consumo = o.consumo.filter(function(c){ return c.evento_id !== ev.getId(); }); gravarPacote(P, o);
  }
  if (soltar) ev.deleteTag('pacote_id');
}
function listarPacotes(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permissão'};
  const veValor = veValorSessao(perfil), pacs = mapaPacientes(), vis = {};
  const lista = lerPacotes().lista.filter(function(o){
    if (body.paciente_id && String(o.paciente_id) !== String(body.paciente_id)) return false;
    if (perfil.role === 'admin' || /recep|comercial|administra/i.test(String(perfil.funcao||''))) return true;
    const k = String(o.paciente_id); if (!(k in vis)) vis[k] = podeVerPaciente(perfil, pacs[k]); return vis[k];
  }).map(function(o){ delete o._linha; if (!veValor) delete o.valor; return o; });
  return {ok:true, dados: lista};
}
function salvarPacote(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!podeVenderPacote(perfil)) return {ok:false, erro:'Só gestão, coordenação e recepção registram pacotes'};
  const d = body.dados || {};
  const pac = mapaPacientes()[String(d.paciente_id||'')];
  if (!pac) return {ok:false, erro:'Paciente não encontrado'};
  const n = parseInt(d.sessoes, 10);
  if (!d.servico || !(n > 0)) return {ok:false, erro:'Informe o serviço e o número de sessões'};
  const P = lerPacotes();
  const id = 'pac_' + Date.now() + '_' + Math.floor(Math.random()*999);
  const tz = Session.getScriptTimeZone();
  const venda = String(d.data_venda || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')).slice(0,10);
  const linha = {id: id, criado_em: new Date().toISOString(), paciente_id: String(d.paciente_id), paciente: pac.nome, servico: String(d.servico),
    sessoes: n, usadas: 0, valor: String(d.valor||''), data_venda: venda, validade: String(d.validade||'').slice(0,10),
    status: 'ativo', consumo: '[]', obs: String(d.obs||'').slice(0,500), vendido_por: perfil.email, atualizado_em: ''};
  P.sh.appendRow(P.h.map(function(k){ return k in linha ? linha[k] : ''; }));
  // Parcelas no Financeiro > Servicos (sem profissional e sem contar sessao:
  // as sessoes entram nos repasses quando acontecem)
  const parcelas = (body.parcelas && body.parcelas.length) ? body.parcelas : [{valor: d.valor, vencimento: venda, pago: false}];
  parcelas.forEach(function(pc, i) {
    const venc = String(pc.vencimento || venda).slice(0,10);
    salvar({tabela:'financeiro_servicos', dados:{
      data: venc, mes: venc.slice(0,7), paciente: pac.nome, paciente_id: String(d.paciente_id),
      servico: 'Pacote · ' + d.servico, pacote_id: id, pacote_servico: String(d.servico),
      plano: 'Pacote de ' + n + ' sessões' + (parcelas.length > 1 ? ' · parcela ' + (i+1) + '/' + parcelas.length : ''),
      profissional: '', sessoes: '', valor: String(pc.valor||''),
      pago: pc.pago ? 'Sim' : 'Não', data_pagamento: pc.pago ? (pc.data_pagamento || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')) : '',
      forma_pagamento: pc.forma || '', origem: 'pacote'}});
  });
  return {ok:true, id: id};
}
function encerrarPacote(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!podeVenderPacote(perfil)) return {ok:false, erro:'Sem permissão'};
  const P = lerPacotes(), o = P.lista.filter(function(x){ return x.id === body.id; })[0];
  if (!o) return {ok:false, erro:'Pacote não encontrado'};
  o.status = body.reabrir ? 'ativo' : 'encerrado';
  gravarPacote(P, o);
  return {ok:true};
}
function excluirPacote(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!podeVenderPacote(perfil)) return {ok:false, erro:'Sem permissão'};
  const P = lerPacotes(), o = P.lista.filter(function(x){ return x.id === body.id; })[0];
  if (!o) return {ok:false, erro:'Pacote não encontrado'};
  if (o.consumo.length) return {ok:false, erro:'O pacote já tem sessões usadas. Use "Encerrar".'};
  const fin = getSpreadsheet().getSheetByName(ABAS.financeiro_servicos);
  if (fin && fin.getLastRow() > 1) {
    const v = fin.getDataRange().getValues(), h = v[0], iP = h.indexOf('pacote_id'), iG = h.indexOf('pago');
    if (iP !== -1) for (let i=v.length-1;i>=1;i--) {
      if (String(v[i][iP]) !== o.id) continue;
      if (iG !== -1 && String(v[i][iG]).toLowerCase() === 'sim') return {ok:false, erro:'Já tem parcela paga. Use "Encerrar".'};
    }
    if (iP !== -1) for (let i=v.length-1;i>=1;i--) if (String(v[i][iP]) === o.id) fin.deleteRow(i+1);
  }
  P.sh.deleteRow(o._linha);
  return {ok:true};
}

function eventoParaTela(ev, prof) {
  return {
    id: ev.getId(),
    agenda_email: prof.email,
    profissional: prof.nome,
    titulo: ev.getTitle(),
    inicio: ev.getStartTime().toISOString(),
    fim: ev.getEndTime().toISOString(),
    dia_inteiro: ev.isAllDayEvent(),
    paciente_id: ev.getTag('paciente_id') || '',
    servico: ev.getTag('servico') || '',
    status: ev.getTag('status') || '',
    obs: ev.getDescription() || '',
    do_sistema: ev.getTag('origem') === 'sistema',
    aviso: ev.getTag('aviso_paciente') || '',
    confirmado_paciente: ev.getTag('confirmado_paciente') || '',
    valor: ev.getTag('valor') || '',
    motivo_ausencia: ev.getTag('motivo_ausencia') || '',
    tipo: ev.getTag('tipo') || '',
    reuniao_id: ev.getTag('reuniao_id') || '',
    participantes: ev.getTag('participantes') || '',
    primeira: ev.getTag('primeira') === '1',
    pacote_id: ev.getTag('pacote_id') || ''
  };
}

function listarAgenda(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permissão'};
  const de = new Date(body.de), ate = new Date(body.ate);
  if (isNaN(de) || isNaN(ate) || ate <= de) return {ok:false, erro:'Período inválido'};
  if ((ate - de) > 62*86400000) return {ok:false, erro:'Período longo demais (máximo 2 meses)'};
  const veValor = veValorSessao(perfil);
  const visiveis = agendasVisiveis(perfil);
  const eventos = [], semAcesso = [];
  visiveis.forEach(function(prof) {
    if (!prof.agenda_id) return;
    const cal = agendaDe(prof);
    if (!cal) { semAcesso.push(prof.nome); return; }
    cal.getEvents(de, ate).forEach(function(ev){
      // Reunioes so vem quando a tela pede (a grade da agenda): contas de
      // atendimentos, ocupacao e faturamento ficam sem elas
      if (!body.com_reunioes && ev.getTag('tipo') === 'reuniao') return;
      const o = eventoParaTela(ev, prof); if (!veValor) delete o.valor; eventos.push(o); });
  });
  eventos.sort(function(a,b){ return a.inicio.localeCompare(b.inicio); });
  const visEmails = visiveis.map(function(p){ return p.email; });
  return {ok:true, dados:eventos, sem_acesso:semAcesso,
    profissionais: visiveis.map(function(p){ return {email:p.email, nome:p.nome, linhas:p.linhas, tem_agenda:!!p.agenda_id}; }),
    // Toda a equipe com agenda: reuniao pode juntar quem a pessoa nao ve na agenda
    equipe: equipeQueEnxerga(perfil).filter(function(p){ return p.agenda_id; }).map(function(p){ return {email:p.email, nome:p.nome}; }),
    feriados: feriadosEntre(de, ate).filter(function(f){ return !f.profissionais.length || f.profissionais.some(function(e){ return visEmails.indexOf(e) !== -1; }); }),
    pode_feriados: podeFeriados(perfil),
    pode_criar_agendas: perfil.role === 'admin'};
}

// Titulo discreto no Google: primeiro nome e inicial do sobrenome + servico.
// Diagnostico e dados clinicos ficam no sistema, nao na agenda.
function tituloEvento(nomePaciente, servico) {
  const partes = String(nomePaciente||'').trim().split(/\s+/);
  const nome = partes[0] ? partes[0] + (partes.length > 1 ? ' ' + partes[partes.length-1].charAt(0) + '.' : '') : 'Paciente';
  return servico ? nome + ' · ' + servico : nome;
}

function profVisivel(perfil, email) {
  const alvo = String(email||'').toLowerCase();
  return agendasVisiveis(perfil).filter(function(p){ return p.email === alvo; })[0] || null;
}

const PILATES_VAGAS = 3;
function capacidadeDaProf(email, servico) {
  let cfg = {};
  try { cfg = JSON.parse(String(lerConfig().capacidade_equipe || '{}')) || {}; } catch(e) {}
  const v = Number((cfg[String(email||'').toLowerCase()] || {}).vagas) || 0;
  return v > 0 ? v : (/pilates/i.test(String(servico||'')) ? PILATES_VAGAS : 1);
}
function salvarEvento(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permissão'};
  const prof = profVisivel(perfil, body.agenda_email);
  if (!prof) return {ok:false, erro:'Você não tem acesso à agenda dessa profissional'};
  const cal = agendaDe(prof);
  if (!cal) return {ok:false, erro:'A agenda de ' + prof.nome + ' ainda não foi criada ou compartilhada com a clínica'};
  const inicio = new Date(body.inicio), fim = new Date(body.fim);
  if (isNaN(inicio) || isNaN(fim) || fim <= inicio) return {ok:false, erro:'Horário inválido'};
  const fer = feriadoDoDia(inicio, prof.email);
  if (fer) return {ok:false, feriado:true, erro:'Agenda bloqueada em ' + Utilities.formatDate(inicio, Session.getScriptTimeZone(), 'dd/MM') + ': ' + fer.titulo};

  let nomePac = String(body.paciente_nome||'').trim();
  const pid = String(body.paciente_id||'');
  if (pid) {
    const pac = mapaPacientes()[pid];
    if (!pac) return {ok:false, erro:'Paciente não encontrado'};
    // Quem marca precisa ver o paciente, salvo gestao e recepcao, que marcam para todos
    if (!veTodasAgendas(perfil) && !podeVerPaciente(perfil, pac)) return {ok:false, erro:'Sem permissão para este paciente'};
    nomePac = pac.nome;
  }

  // Pilates e em turma: ate PILATES_VAGAS alunas no mesmo horario com a mesma
  // profissional. A trava vale mesmo com "forcar" (forcar so passa por cima de
  // choque com outro tipo de atendimento).
  const ehPilates = /pilates/i.test(String(body.servico||''));
  const noHorario = cal.getEvents(inicio, fim).filter(function(ev){ return ev.getId() !== body.evento_id && !ev.isAllDayEvent(); });
  // Pacientes por horario da profissional (Salas e capacidade, na gestao).
  // Sem cadastro: PILATES_VAGAS no Pilates e 1 no resto. Com mais de 1 vaga,
  // o horario cheio trava mesmo com "forcar"; com 1, o choque pede confirmacao.
  const cap = capacidadeDaProf(prof.email, body.servico);
  const pacientes = noHorario.filter(function(ev){ return ev.getTag('tipo') !== 'reuniao' && ev.getTag('status') !== 'falta' && ev.getTag('status') !== 'justificada'; });
  if (cap > 1 && pacientes.length >= cap) return {ok:false, lotado:true, erro:(ehPilates ? 'Turma cheia: ' : 'Horário cheio: ') + prof.nome + ' já tem ' + cap + (ehPilates ? ' alunas' : ' pacientes') + ' nesse horário'};
  // Choque de horario na mesma agenda (o proprio evento, ao editar, nao conta)
  if (!body.forcar) {
    const choque = cap > 1 ? noHorario.filter(function(ev){ return ev.getTag('tipo') === 'reuniao'; }) : noHorario;
    if (choque.length) return {ok:false, conflito:true, erro:'Já existe "' + choque[0].getTitle() + '" nesse horário na agenda de ' + prof.nome};
  }

  const titulo = tituloEvento(nomePac, body.servico);
  let ev;
  if (body.evento_id) {
    ev = cal.getEventById(body.evento_id);
    if (!ev) return {ok:false, erro:'Atendimento não encontrado na agenda'};
    ev.setTime(inicio, fim); ev.setTitle(titulo); ev.setDescription(String(body.obs||''));
  } else {
    ev = cal.createEvent(titulo, inicio, fim, {description: String(body.obs||'')});
    ev.setTag('origem', 'sistema');
    if (pid && ehPrimeiraVez(pid, inicio, ev.getId())) ev.setTag('primeira', '1');
    if (pid) vincularPacoteAoAgendar(ev, pid, body.servico, inicio);
  }
  ev.setTag('paciente_id', pid);
  ev.setTag('servico', String(body.servico||''));
  ev.setTag('marcado_por', perfil.email);
  // Valor da sessão fica numa etiqueta do evento, fora da descrição: não
  // aparece no Google Agenda da profissional
  if (body.valor !== undefined && veValorSessao(perfil)) ev.setTag('valor', String(body.valor||''));
  const saida = eventoParaTela(ev, prof); if (!veValorSessao(perfil)) delete saida.valor;
  return {ok:true, dados: saida};
}

function eventoComPermissao(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {erro:'Sem permissão'};
  const prof = profVisivel(perfil, body.agenda_email);
  if (!prof) return {erro:'Você não tem acesso a essa agenda'};
  const cal = agendaDe(prof);
  const ev = cal ? cal.getEventById(body.evento_id) : null;
  if (!ev) return {erro:'Atendimento não encontrado na agenda'};
  return {ev:ev, prof:prof};
}

const STATUS_EVENTO = ['', 'confirmado', 'realizado', 'falta', 'justificada'];
function statusEvento(body, token) {
  if (STATUS_EVENTO.indexOf(String(body.status||'')) === -1) return {ok:false, erro:'Situação inválida'};
  const r = eventoComPermissao(body, token);
  if (r.erro) return {ok:false, erro:r.erro};
  r.ev.setTag('status', String(body.status||''));
  // Falta ou ausência justificada: guarda o motivo (some quando volta a outra situação)
  if (body.status === 'falta' || body.status === 'justificada') {
    if (body.motivo !== undefined) r.ev.setTag('motivo_ausencia', String(body.motivo||'').slice(0, 300));
  } else if (r.ev.getTag('motivo_ausencia')) r.ev.deleteTag('motivo_ausencia');
  let lancamento = '', pacote = '';
  // Sessao de pacote: desconta do pacote e nao vira cobranca avulsa
  if (sessaoConsomePacote(body.status)) pacote = consumirPacote(r.ev, r.prof, body.status);
  else devolverPacote(r.ev, false);
  if (body.status === 'realizado' && !pacote) lancamento = lancarAtendimento(r.ev, r.prof);
  else if (body.status !== 'realizado') lancamento = retirarLancamento(r.ev);
  else lancamento = 'pacote';
  return {ok:true, dados: eventoParaTela(r.ev, r.prof), lancamento: lancamento, pacote: pacote};
}

// Atendimento realizado vira uma linha em Financeiro > Servicos, que alimenta
// o faturamento e os repasses: acaba a digitacao dupla. O id da linha fica
// na tag fin_id do evento, entao marcar "realizado" de novo nao duplica.
// Pilates fica de fora: e mensalidade, lancada na aba propria.
// Quem vê e mexe no valor das sessões: gestão, coordenação, recepção e administrativo
function veValorSessao(perfil) {
  return !!perfil && (perfil.role === 'admin' || perfil.role === 'coordenador' || /recep|comercial|administra/i.test(String(perfil.funcao||'')));
}

function lancarAtendimento(ev, prof) {
  const servico = String(ev.getTag('servico')||'');
  if (/pilates/i.test(servico)) return 'pilates';
  const atual = ev.getTag('fin_id');
  if (atual && linhaPorId('FinanceiroServicos', atual)) return 'ja_lancado';
  const pid = String(ev.getTag('paciente_id')||'');
  const pac = pid ? mapaPacientes()[pid] : null;
  const tz = Session.getScriptTimeZone();
  const res = salvar({tabela:'financeiro_servicos', dados:{
    data: Utilities.formatDate(ev.getStartTime(), tz, 'yyyy-MM-dd'),
    mes: Utilities.formatDate(ev.getStartTime(), tz, 'yyyy-MM'),
    paciente: pac ? pac.nome : ev.getTitle().split(' \u00b7 ')[0],
    paciente_id: pid,
    servico: servico,
    profissional: prof.nome,
    sessoes: 1,
    valor: ev.getTag('valor') || precoDoCatalogo(servico),
    pago: 'N\u00e3o',
    origem: 'agenda',
    evento_id: ev.getId()
  }});
  if (res.ok) ev.setTag('fin_id', res.id);
  return res.ok ? 'lancado' : '';
}

// Desmarcou o "realizado": a linha sai do financeiro, salvo se ja foi paga
function retirarLancamento(ev) {
  const id = ev.getTag('fin_id');
  if (!id) return '';
  const linha = linhaPorId('FinanceiroServicos', id);
  if (linha && String(linha.pago||'').toLowerCase() === 'sim') return 'pago_mantido';
  if (linha) deletar({tabela:'financeiro_servicos', id: id});
  ev.setTag('fin_id', '');
  return 'retirado';
}

// Valor do servico no Catalogo, quando e numero ("180,00"); senao, em branco
function precoDoCatalogo(servico) {
  const sheet = getSpreadsheet().getSheetByName('Catalogo');
  if (!sheet || sheet.getLastRow() < 2 || !servico) return '';
  const dados = sheet.getDataRange().getValues(), h = dados[0];
  const iNome = h.indexOf('nome'), iValor = h.indexOf('valor');
  if (iNome === -1 || iValor === -1) return '';
  const alvo = String(servico).trim().toLowerCase();
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][iNome]||'').trim().toLowerCase() !== alvo) continue;
    const v = dados[i][iValor];
    if (typeof v === 'number') return v;
    const n = Number(String(v||'').replace(/[^\d,.-]/g,'').replace(/\./g,'').replace(',','.'));
    return isFinite(n) && n > 0 ? n : '';
  }
  return '';
}

function excluirEvento(body, token) {
  const r = eventoComPermissao(body, token);
  if (r.erro) return {ok:false, erro:r.erro};
  devolverPacote(r.ev, true);
  r.ev.deleteEvent();
  return {ok:true};
}

// Gestao: cria, na conta da clinica, uma agenda para cada profissional ativa
// que ainda nao tem agenda_id, e grava o id na aba Profissionais. Compartilhar
// com a profissional e feito no Google Agenda (Configuracoes da agenda).
function criarAgendas(token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil || perfil.role !== 'admin') return {ok:false, erro:'Só a gestão cria agendas'};
  const sheet = getOuCria(getSpreadsheet(), 'Profissionais');
  let h = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  let col = h.indexOf('agenda_id');
  if (col === -1) { col = h.length; sheet.getRange(1, col+1).setValue('agenda_id'); }
  const criadas = [];
  equipeComAgenda().forEach(function(p) {
    if (p.agenda_id) return;
    const cal = CalendarApp.createCalendar('Casa Oliveira · ' + p.nome, {timeZone: Session.getScriptTimeZone()});
    sheet.getRange(p.linhaPlanilha, col+1).setValue(cal.getId());
    criadas.push(p.nome);
  });
  return {ok:true, criadas:criadas};
}

// --- NOSSA CASA (mural da equipe) --------------------------------
const MURAL_TIPOS = ['agradecimento','recado','boas_vindas','conquista'];
const MURAL_SO_GESTAO = ['boas_vindas','conquista'];

// Apoiar (ou retirar o apoio) de uma publicacao: guarda os e-mails em 'apoios'
function apoiarPost(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permissão'};
  const sheet = getSpreadsheet().getSheetByName('Mural');
  if (!sheet) return {ok:false, erro:'Publicação não encontrada'};
  const dados = sheet.getDataRange().getValues(), h = dados[0];
  const iId = h.indexOf('id'), iAp = h.indexOf('apoios');
  if (iAp === -1) return {ok:false, erro:'Publicação não encontrada'};
  const eu = String(perfil.email).toLowerCase();
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][iId]) !== String(body.id)) continue;
    let lista = String(dados[i][iAp]||'').split(',').map(function(x){return x.trim();}).filter(Boolean);
    lista = lista.indexOf(eu) === -1 ? lista.concat([eu]) : lista.filter(function(x){ return x !== eu; });
    sheet.getRange(i+1, iAp+1).setValue(lista.join(','));
    return {ok:true, apoios: lista.join(',')};
  }
  return {ok:false, erro:'Publicação não encontrada'};
}

// Quem atende hoje, para o "Na Casa hoje": so nomes, nunca pacientes ou
// horarios - por isso qualquer pessoa da equipe pode ver, mesmo sem acesso
// as agendas das colegas.
function equipeHoje(token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permissão'};
  const ini = new Date(); ini.setHours(0,0,0,0);
  const fim = new Date(ini.getTime() + 86400000);
  const nomes = [];
  equipeComAgenda().forEach(function(p) {
    const cal = agendaDe(p);
    if (cal && cal.getEvents(ini, fim).some(function(ev){ return !ev.isAllDayEvent(); })) nomes.push(p.nome);
  });
  return {ok:true, dados:nomes};
}

// --- EXCLUSOES (so a gestao) ------------------------------------
// Apaga o paciente e tudo o que e dele: abas do prontuario, mensagens e
// documentos (o arquivo vai para a lixeira do Drive, recuperavel por 30 dias).
// Pensado para cadastro duplicado ou feito por engano: para encerrar um
// acompanhamento, o caminho e o status Inativo, que preserva o prontuario.
function apagarLinhasDoPaciente(aba, pacienteId, aoApagar) {
  const sheet = getSpreadsheet().getSheetByName(aba);
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const dados = sheet.getDataRange().getValues(), h = dados[0];
  const iPac = h.indexOf('paciente_id');
  if (iPac === -1) return 0;
  let n = 0;
  for (let i = dados.length-1; i >= 1; i--) {
    if (String(dados[i][iPac]) !== String(pacienteId)) continue;
    if (aoApagar) { const o = {}; h.forEach(function(k,j){ o[k] = dados[i][j]; }); aoApagar(o); }
    sheet.deleteRow(i+1); n++;
  }
  return n;
}

function excluirPacienteTudo(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil || perfil.role !== 'admin') return {ok:false, erro:'Só a gestão exclui pacientes'};
  const achado = acharPacientePorId(String(body.id||''));
  if (!achado) return {ok:false, erro:'Paciente não encontrado'};
  const pid = String(achado.obj.id);
  let total = 0;
  TABELAS_CLINICAS.forEach(function(t) {
    if (t === 'documentos') return;
    total += apagarLinhasDoPaciente(ABAS[t], pid);
  });
  total += apagarLinhasDoPaciente('Mensagens', pid);
  total += apagarLinhasDoPaciente('Documentos', pid, function(doc) {
    try { if (doc.drive_id) DriveApp.getFileById(doc.drive_id).setTrashed(true); } catch(e) {}
  });
  // Sessoes do portal do paciente caem junto
  apagarTokensDe(String(achado.obj.email||''), 'paciente');
  achado.sheet.deleteRow(achado.linha);
  return {ok:true, registros: total};
}

function apagarTokensDe(email, role) {
  if (!email) return;
  const sheet = getSpreadsheet().getSheetByName('Tokens');
  if (!sheet || sheet.getLastRow() < 2) return;
  const dados = sheet.getDataRange().getValues();
  for (let i = dados.length-1; i >= 1; i--) {
    if (String(dados[i][1]||'').toLowerCase() !== email.toLowerCase()) continue;
    if (role && (role === 'paciente') !== (String(dados[i][2]) === 'paciente')) continue;
    esquecerToken(dados[i][0]);
    sheet.deleteRow(i+1);
  }
}

// Tira a pessoa da equipe: some do cadastro e perde o acesso na hora (as
// sessoes abertas sao derrubadas). O que ela escreveu continua no prontuario,
// com o nome gravado em cada registro.
function excluirProf(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil || perfil.role !== 'admin') return {ok:false, erro:'Só a gestão remove membros da equipe'};
  const sheet = getSpreadsheet().getSheetByName('Profissionais');
  if (!sheet) return {ok:false, erro:'Profissional não encontrado'};
  const dados = sheet.getDataRange().getValues(), h = dados[0];
  const iId = h.indexOf('id'), iEmail = h.indexOf('email');
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][iId]) !== String(body.id)) continue;
    const email = String(dados[i][iEmail]||'').toLowerCase();
    if (email === String(perfil.email).toLowerCase()) return {ok:false, erro:'Você não pode remover a si mesma'};
    sheet.deleteRow(i+1);
    apagarTokensDe(email, 'equipe');
    return {ok:true};
  }
  return {ok:false, erro:'Profissional não encontrado'};
}



// --- PACIENTE NOVO E HISTORICO --------------------------------
// Todo paciente novo gera um e-mail para a gestao e para a coordenacao das
// linhas dele (a coordenadora sem linha preenchida ve tudo, entao recebe
// todos). Quem cadastrou nao recebe o proprio aviso.
const ROTULO_LINHAS = {infantil:'Desenvolvimento Infantil', mulher:'Saúde da Mulher', reabilitacao:'Reabilitação Física',
  pilates:'Pilates', geriatria:'Gerontologia', mental:'Saúde Mental', integrativas:'Práticas Integrativas'};
function avisarNovoPaciente(pac, quem) {
  try {
    const sheet = getSpreadsheet().getSheetByName('Profissionais');
    if (!sheet || sheet.getLastRow() < 2) return;
    const linhasPac = linhasDoPaciente(pac);
    const eu = String((quem && quem.email) || '').toLowerCase();
    const dados = sheet.getDataRange().getValues(), h = dados[0];
    const col = function(row, k){ const i = h.indexOf(k); return i === -1 ? '' : String(row[i]||'').trim(); };
    const dest = [];
    for (let i=1;i<dados.length;i++) {
      const email = col(dados[i],'email').toLowerCase();
      if (!email || email === eu || col(dados[i],'status') === 'Inativo') continue;
      const nivel = col(dados[i],'nivel_acesso');
      const linhas = col(dados[i],'linhas').toLowerCase().split(',').map(function(x){ return x.trim(); }).filter(Boolean);
      const coordDaLinha = nivel === 'coordenador' && (!linhas.length || linhas.indexOf('todos') !== -1 ||
        linhasPac.some(function(l){ return linhas.indexOf(l) !== -1; }));
      if (nivel === 'admin' || coordDaLinha) dest.push(email);
    }
    if (!dest.length) return;
    const linhasTxt = linhasPac.map(function(l){ return ROTULO_LINHAS[l] || l; }).join(', ');
    const linha = function(r, v){ return v ? '<tr><td style="color:#6b6560;padding:3px 12px 3px 0">'+r+'</td><td style="padding:3px 0"><b>'+v+'</b></td></tr>' : ''; };
    MailApp.sendEmail({
      to: dest.join(','),
      subject: 'Novo paciente: ' + (pac.nome || '') + (linhasTxt ? ' (' + linhasTxt + ')' : ''),
      htmlBody: '<div style="font-family:Arial,sans-serif;max-width:520px">' +
        '<h2 style="color:#1d6b58;margin-bottom:4px">Novo paciente na Casa</h2>' +
        '<table style="font-size:14px">' +
        linha('Nome', pac.nome) + linha('Linhas de cuidado', linhasTxt) +
        linha('Terapeutas de referência', pac.terapeuta_nome) + linha('Serviços', pac.servicos) +
        linha('Telefone', pac.telefone) + linha('E-mail', pac.email) + linha('Responsável', pac.responsavel) +
        linha('Cadastrado por', (quem && (quem.nome || quem.email)) || '') +
        '</table>' +
        (pac.observacoes ? '<p style="font-size:14px"><b>Observações:</b> ' + String(pac.observacoes) + '</p>' : '') +
        '<p style="margin:22px 0"><a href="' + URL_SISTEMA + '" style="background:#1d6b58;color:#fff;padding:11px 20px;border-radius:8px;text-decoration:none">Abrir o sistema</a></p>' +
        '</div>'
    });
  } catch(e) { /* sem cota de e-mail: o aviso tambem aparece em Alertas */ }
}

// Todos os atendimentos do paciente na agenda, de 18 meses para tras ate 4
// meses para frente, em todas as profissionais - base do perfil do cliente
function historicoPaciente(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permissão'};
  const ac = acharPacientePorId(body.paciente_id);
  if (!ac || !podeVerPaciente(perfil, ac.obj)) return {ok:false, erro:'Sem permissão'};
  const agora = new Date();
  const de = new Date(agora.getTime() - 548*86400000), ate = new Date(agora.getTime() + 120*86400000);
  const dados = sessoesDoPaciente(body.paciente_id, de, ate).map(function(x) {
    const ev = x.ev;
    return {id: ev.getId(), agenda_email: x.prof.email, profissional: x.prof.nome, titulo: ev.getTitle(), primeira: ev.getTag('primeira') === '1',
      inicio: ev.getStartTime().toISOString(), fim: ev.getEndTime().toISOString(),
      servico: ev.getTag('servico') || '', sala: salaDaDescricao(ev.getDescription()),
      status: ev.getTag('status') || '', aviso: ev.getTag('aviso_paciente') || '',
      confirmado_paciente: ev.getTag('confirmado_paciente') || '', pacote_id: ev.getTag('pacote_id') || '',
      reposicao: /^Reposi/m.test(ev.getDescription() || '')};
  });
  return {ok:true, dados: dados};
}


// =============================================================
// FERIADOS E BLOQUEIOS DA AGENDA
// Um dia inteiro bloqueado: para a clinica toda (profissionais vazio) ou so
// para algumas profissionais (ferias, curso). Nenhum atendimento ou reuniao
// pode ser marcado nesse dia - a trava e aqui, no servidor, e nao some com
// "marcar assim mesmo". O que ja estava marcado continua na agenda, com aviso.
// =============================================================
const FERIADO_CAB = ['id','data','titulo','profissionais','criado_por','criado_em'];
function podeFeriados(perfil) {
  return !!perfil && (perfil.role === 'admin' || perfil.role === 'coordenador' || ehRecepcao(perfil));
}
function dataISOdaCelula(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v||'').slice(0,10);
}
function todosFeriados() {
  if (_MEMO.feriados) return _MEMO.feriados;
  const sheet = abaComCabecalho('Feriados', FERIADO_CAB);
  const dados = sheet.getDataRange().getValues();
  const h = dados[0], out = [];
  for (let i=1;i<dados.length;i++) {
    const o = {}; h.forEach(function(k,j){ o[k] = dados[i][j]; });
    if (!o.id) continue;
    o.data = dataISOdaCelula(o.data);
    o.titulo = String(o.titulo||'Feriado');
    o.profissionais = String(o.profissionais||'').toLowerCase().split(',').map(function(x){ return x.trim(); }).filter(Boolean);
    o.linha = i+1;
    out.push(o);
  }
  _MEMO.feriados = out;
  return out;
}
function feriadosEntre(de, ate) {
  const tz = Session.getScriptTimeZone();
  const a = Utilities.formatDate(de, tz, 'yyyy-MM-dd'), b = Utilities.formatDate(ate, tz, 'yyyy-MM-dd');
  return todosFeriados().filter(function(f){ return f.data >= a && f.data <= b; })
    .map(function(f){ return {id:f.id, data:f.data, titulo:f.titulo, profissionais:f.profissionais}; });
}
function feriadoDoDia(quando, email) {
  const dia = Utilities.formatDate(quando, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const alvo = String(email||'').toLowerCase();
  return todosFeriados().filter(function(f){ return f.data === dia && (!f.profissionais.length || f.profissionais.indexOf(alvo) !== -1); })[0] || null;
}
function listarFeriados(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permissão'};
  const hoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const desde = String(body.desde || hoje).slice(0,10);
  return {ok:true, pode:podeFeriados(perfil), dados: todosFeriados().filter(function(f){ return f.data >= desde; })
    .sort(function(a,b){ return a.data.localeCompare(b.data); })
    .map(function(f){ return {id:f.id, data:f.data, titulo:f.titulo, profissionais:f.profissionais}; })};
}
// body: {datas:['2026-12-25',...], titulo, profissionais:[emails] (vazio = clinica toda)}
function salvarFeriado(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!podeFeriados(perfil)) return {ok:false, erro:'Só gestão, coordenação e recepção cadastram feriados'};
  const titulo = String(body.titulo||'').trim().slice(0,80) || 'Feriado';
  const datas = (body.datas||[]).map(function(d){ return String(d).slice(0,10); }).filter(function(d){ return /^\d{4}-\d{2}-\d{2}$/.test(d); });
  if (!datas.length) return {ok:false, erro:'Informe a data'};
  if (datas.length > 400) return {ok:false, erro:'Período longo demais'};
  const equipe = equipeComAgenda();
  const profs = (body.profissionais||[]).map(function(e){ return String(e).toLowerCase().trim(); })
    .filter(function(e){ return equipe.some(function(p){ return p.email === e; }); });
  const existentes = todosFeriados();
  const sheet = abaComCabecalho('Feriados', FERIADO_CAB);
  const h = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  const agora = new Date().toISOString();
  const linhas = [];
  datas.forEach(function(d) {
    // mesmo dia, mesmo alcance: nao duplica
    if (existentes.some(function(f){ return f.data === d && f.profissionais.join(',') === profs.join(','); })) return;
    const v = {id:'fer_' + Date.now().toString(36) + Math.floor(Math.random()*1e6).toString(36), data:"'" + d, titulo:titulo,
               profissionais:profs.join(', '), criado_por:perfil.nome||perfil.email, criado_em:agora};
    linhas.push(h.map(function(k){ return v[k] === undefined ? '' : v[k]; }));
  });
  if (linhas.length) sheet.getRange(sheet.getLastRow()+1, 1, linhas.length, h.length).setValues(linhas);
  delete _MEMO.feriados;
  // Atendimentos que ja estavam marcados nesses dias: a tela avisa para remarcar
  const tz = Session.getScriptTimeZone();
  const marcados = [];
  const alcance = profs.length ? equipe.filter(function(p){ return profs.indexOf(p.email) !== -1; }) : equipe;
  datas.slice(0, 60).forEach(function(d) {
    const ini = new Date(d + 'T00:00:00'), fim = new Date(ini.getTime() + 86400000);
    alcance.forEach(function(p) {
      const cal = p.agenda_id ? agendaDe(p) : null; if (!cal) return;
      cal.getEvents(ini, fim).forEach(function(ev){ if (!ev.isAllDayEvent()) marcados.push({data:d, profissional:p.nome, titulo:ev.getTitle(), hora:Utilities.formatDate(ev.getStartTime(), tz, 'HH:mm')}); });
    });
  });
  return {ok:true, criados:linhas.length, marcados:marcados};
}
function excluirFeriado(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!podeFeriados(perfil)) return {ok:false, erro:'Sem permissão'};
  const f = todosFeriados().filter(function(x){ return String(x.id) === String(body.id); })[0];
  if (!f) return {ok:false, erro:'Feriado não encontrado'};
  abaComCabecalho('Feriados', FERIADO_CAB).deleteRow(f.linha);
  return {ok:true};
}

// =============================================================
// REUNIOES DA EQUIPE
// Uma reuniao vira um evento na agenda de cada participante, todos com a
// mesma etiqueta reuniao_id - e assim que editar e excluir alcancam todos.
// Nao tem paciente nem servico: nao entra em presenca, faturamento nem ocupacao.
// Qualquer pessoa da equipe pode marcar, inclusive com quem ela nao ve na agenda.
// =============================================================
function copiasDaReuniao(rid, dia) {
  const ini = new Date(dia.getTime() - 2*86400000), fim = new Date(dia.getTime() + 3*86400000);
  const out = [];
  equipeComAgenda().forEach(function(p) {
    const cal = p.agenda_id ? agendaDe(p) : null; if (!cal) return;
    cal.getEvents(ini, fim).forEach(function(ev){ if (ev.getTag('reuniao_id') === rid) out.push({ev:ev, prof:p}); });
  });
  return out;
}
function salvarReuniao(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permissão'};
  const titulo = String(body.titulo||'').trim().slice(0,100);
  if (!titulo) return {ok:false, erro:'Informe o assunto da reunião'};
  const inicio = new Date(body.inicio), fim = new Date(body.fim);
  if (isNaN(inicio) || isNaN(fim) || fim <= inicio) return {ok:false, erro:'Horário inválido'};
  const equipe = equipeQueEnxerga(perfil);
  const quer = (body.participantes||[]).map(function(e){ return String(e).toLowerCase().trim(); });
  const part = equipe.filter(function(p){ return quer.indexOf(p.email) !== -1; });
  if (!part.length) return {ok:false, erro:'Escolha ao menos uma profissional'};
  const semAgenda = part.filter(function(p){ return !agendaDe(p); }).map(function(p){ return p.nome; });
  if (semAgenda.length) return {ok:false, erro:'Sem agenda no Google: ' + semAgenda.join(', ')};
  const bloqueadas = part.filter(function(p){ return feriadoDoDia(inicio, p.email); });
  if (bloqueadas.length) return {ok:false, feriado:true, erro:'Agenda bloqueada nesse dia (' + feriadoDoDia(inicio, bloqueadas[0].email).titulo + ') para ' + bloqueadas.map(function(p){ return p.nome; }).join(', ')};
  const rid = String(body.reuniao_id||'') || ('re_' + Date.now().toString(36) + Math.floor(Math.random()*1e6).toString(36));
  const antigas = body.reuniao_id ? copiasDaReuniao(rid, new Date(body.inicio_antigo || body.inicio)) : [];
  if (!body.forcar) {
    const choques = [];
    part.forEach(function(p) {
      agendaDe(p).getEvents(inicio, fim).forEach(function(ev){
        if (ev.isAllDayEvent() || ev.getTag('reuniao_id') === rid) return;
        choques.push(p.nome + ' (' + ev.getTitle() + ')');
      });
    });
    if (choques.length) return {ok:false, conflito:true, erro:'Já existe compromisso nesse horário: ' + choques.join('; ')};
  }
  // Editar = refazer: some de quem saiu, entra em quem chegou, todos com o horario novo
  antigas.forEach(function(x){ x.ev.deleteEvent(); });
  const nomes = part.map(function(p){ return p.nome; }).join(', ');
  const criados = [];
  part.forEach(function(p) {
    const ev = agendaDe(p).createEvent('Reunião · ' + titulo, inicio, fim, {description: String(body.obs||'')});
    ev.setTag('origem', 'sistema');
    ev.setTag('tipo', 'reuniao');
    ev.setTag('reuniao_id', rid);
    ev.setTag('participantes', nomes);
    ev.setTag('marcado_por', perfil.email);
    criados.push(eventoParaTela(ev, p));
  });
  return {ok:true, reuniao_id:rid, dados:criados};
}
function excluirReuniao(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permissão'};
  const rid = String(body.reuniao_id||'');
  if (!rid) return {ok:false, erro:'Reunião não informada'};
  const copias = copiasDaReuniao(rid, new Date(body.inicio));
  copias.forEach(function(x){ x.ev.deleteEvent(); });
  return {ok:true, removidas:copias.length};
}

// =============================================================
// QUESTIONARIO POR LINK (Avaliacao Integrada do Bem-Estar)
// A equipe gera um link unico para o paciente; ele responde no celular, sem
// login, e a resposta entra nas evolucoes como registro da Avaliacao fisica
// (origem 'sensor', tipo 'geri', instrumento 'bemestar'). O link vale uma vez
// e expira em 30 dias. O codigo e longo e aleatorio: e ele que autoriza.
// =============================================================
const QUEST_CAB = ['token','paciente_id','tipo','criado_por','criado_em','expira_em','respondido_em','evolucao_id'];
const QUEST_TIPOS = ['bemestar'];
const BE_DIM = ['energia','humor','imunidade','conforto','aparencia','sono','folego','social','estresse','alimentacao'];

function criarQuestionario(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permissão'};
  const tipo = QUEST_TIPOS.indexOf(body.tipo) !== -1 ? body.tipo : 'bemestar';
  const pac = acharPacientePorId(body.paciente_id);
  if (!pac) return {ok:false, erro:'Paciente não encontrado'};
  if (!podeVerPaciente(perfil, pac.obj) && !ehRecepcao(perfil)) return {ok:false, erro:'Sem permissão para este paciente'};
  const sheet = abaComCabecalho('Questionarios', QUEST_CAB);
  const tk = Utilities.getUuid().replace(/-/g,'') + Utilities.getUuid().replace(/-/g,'').slice(0,8);
  const agora = new Date();
  const expira = new Date(agora.getTime() + 30*24*3600*1000);
  const h = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  const v = {token:tk, paciente_id:String(pac.obj.id), tipo:tipo, criado_por:perfil.nome||perfil.email,
             criado_em:agora.toISOString(), expira_em:expira.toISOString(), respondido_em:'', evolucao_id:''};
  sheet.appendRow(h.map(function(k){ return v[k] === undefined ? '' : v[k]; }));
  return {ok:true, token:tk, expira_em:v.expira_em};
}

function acharQuestionario(tk) {
  tk = String(tk||'').trim();
  if (tk.length < 30) return null;
  const sheet = abaComCabecalho('Questionarios', QUEST_CAB);
  const dados = sheet.getDataRange().getValues();
  const h = dados[0];
  const iT = h.indexOf('token');
  for (let i=1;i<dados.length;i++) {
    if (String(dados[i][iT]) === tk) { const o = {}; h.forEach(function(k,j){ o[k]=dados[i][j]; }); return {obj:o, linha:i+1, h:h, sheet:sheet}; }
  }
  return null;
}

function questionarioInfo(body) {
  const q = acharQuestionario(body.t);
  if (!q) return {ok:false, erro:'Link inválido. Peça um novo link para a equipe da Casa Oliveira.'};
  if (q.obj.respondido_em) return {ok:false, respondido:true, erro:'Este questionário já foi respondido. Obrigada!'};
  if (q.obj.expira_em && new Date(q.obj.expira_em) < new Date()) return {ok:false, erro:'Este link expirou. Peça um novo para a equipe da Casa Oliveira.'};
  const pac = acharPacientePorId(q.obj.paciente_id);
  const p = pac ? pac.obj : {};
  let nasc = '';
  try { nasc = p.data_nascimento instanceof Date ? Utilities.formatDate(p.data_nascimento, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(p.data_nascimento||'').slice(0,10); } catch(e) {}
  // So o que ajuda a pessoa a se reconhecer e a nao redigitar: primeiro nome,
  // sexo e nascimento. Nada de prontuario sai por aqui.
  return {ok:true, tipo:q.obj.tipo, primeiro_nome:String(p.nome||'').split(' ')[0], sexo:String(p.sexo||''), nasc:nasc};
}

function responderQuestionario(body) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch(e) { return {ok:false, erro:'Tente de novo em instantes'}; }
  try {
    const q = acharQuestionario(body.t);
    if (!q) return {ok:false, erro:'Link inválido'};
    if (q.obj.respondido_em) return {ok:false, erro:'Este questionário já foi respondido'};
    if (q.obj.expira_em && new Date(q.obj.expira_em) < new Date()) return {ok:false, erro:'Este link expirou'};
    const r = body.respostas || {};
    const d = {};
    for (let i=0;i<BE_DIM.length;i++) {
      const v = Number(r[BE_DIM[i]]);
      if (!(v >= 0 && v <= 10) || Math.round(v) !== v) return {ok:false, erro:'Responda todas as 10 perguntas'};
      d[BE_DIM[i]] = v;
    }
    const af = ['sed','mod','int'].indexOf(r.af) !== -1 ? r.af : null;
    const num = function(x, lo, hi){ const n = Number(String(x||'').replace(',','.')); return n >= lo && n <= hi ? n : null; };
    const peso = num(r.peso, 20, 300);
    let alt = num(r.alt, 1, 250); if (alt != null && alt < 3) alt = Math.round(alt*100);
    if (alt != null && alt < 90) alt = null;
    const soma = BE_DIM.reduce(function(t,k){ return t + d[k]; }, 0);
    const score = Math.round(soma/BE_DIM.length*10)/10;
    const detail = {d:d, af:af, peso:peso, alt:alt, obs:String(r.obs||'').slice(0,1000), via:'link'};
    if (peso && alt) detail.imc = Math.round(peso/Math.pow(alt/100,2)*10)/10;
    const agora = new Date();
    const pac = acharPacientePorId(q.obj.paciente_id);
    const nome = pac ? String(pac.obj.nome||'') : '';
    const rec = {type:'geri', inst:'bemestar', score:score, detail:detail, date:agora.toISOString(), autor_email:'paciente'};
    const res = salvar({tabela:'evolucoes', dados:{
      paciente_id:String(q.obj.paciente_id), data:Utilities.formatDate(agora, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
      texto:'Avaliação Integrada do Bem-Estar (respondida pelo paciente): média ' + String(score).replace('.',',') + ' de 10',
      autor_email:'paciente', autor_nome:(nome ? nome.split(' ')[0] + ' ' : '') + '(pelo link)', origem:'sensor', sensor:JSON.stringify(rec)}});
    q.sheet.getRange(q.linha, q.h.indexOf('respondido_em')+1).setValue(agora.toISOString());
    q.sheet.getRange(q.linha, q.h.indexOf('evolucao_id')+1).setValue(res.id||'');
    // Sexo e nascimento vao para o cadastro so se la estiverem vazios
    if (pac) {
      const dados = {};
      const sx = String(r.sexo||'').toUpperCase();
      if ((sx === 'F' || sx === 'M') && !String(pac.obj.sexo||'').trim()) dados.sexo = sx;
      if (/^\d{4}-\d{2}-\d{2}$/.test(String(r.nasc||'')) && !String(pac.obj.data_nascimento||'').trim()) dados.data_nascimento = r.nasc;
      if (Object.keys(dados).length) atualizar({tabela:'pacientes', id:pac.obj.id, dados:dados});
    }
    return {ok:true};
  } finally { lock.releaseLock(); }
}


// Excluir lead: some do funil com o historico. Se o lead tinha ganhado um
// cadastro provisorio (status 'Lead', so para o portal), ele sai junto; um
// lead que ja virou paciente nao mexe no paciente - so tira o lead do funil.
function excluirLead(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil || !podeEditarLeads(perfil)) return {ok:false, erro:'Só gestão e recepção excluem leads'};
  const sheet = abaComCabecalho('Leads', LEAD_CABECALHO);
  const achado = acharLead(sheet, body.id);
  if (!achado) return {ok:false, erro:'Lead não encontrado'};
  const pid = String(achado.dados.paciente_id||'');
  sheet.deleteRow(achado.linha);
  const log = abaComCabecalho('LeadHistorico', LEADLOG_CABECALHO);
  const dl = log.getDataRange().getValues(), iL = dl[0].indexOf('lead_id');
  for (let i = dl.length-1; i >= 1; i--) if (String(dl[i][iL]) === String(body.id)) log.deleteRow(i+1);
  let pacienteRemovido = false;
  if (pid) {
    const pac = acharPacientePorId(pid);
    if (pac && String(pac.obj.status||'').toLowerCase() === 'lead') { pac.sheet.deleteRow(pac.linha); pacienteRemovido = true; }
  }
  return {ok:true, paciente_removido:pacienteRemovido};
}


// Data da ultima evolucao de cada paciente que a pessoa ve. Os alertas da
// tela inicial so precisam disso; antes a tela baixava a aba Evolucoes
// inteira a cada entrada, e ela so cresce.
function ultimasEvolucoes(token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permissão'};
  const sh = getSpreadsheet().getSheetByName(ABAS.evolucoes);
  if (!sh || sh.getLastRow() < 2) return {ok:true, dados:{}};
  const h = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  const iP = h.indexOf('paciente_id'), iD = h.indexOf('data'), iO = h.indexOf('origem');
  if (iP === -1 || iD === -1) return {ok:true, dados:{}};
  const n = sh.getLastRow()-1;
  const col = function(i){ return i === -1 ? null : sh.getRange(2, i+1, n, 1).getValues(); };
  const P = col(iP), D = col(iD), O = col(iO);
  const tz = Session.getScriptTimeZone();
  const pacs = perfil.role === 'admin' ? null : mapaPacientes(), vis = {};
  const out = {};
  for (let k=0;k<n;k++) {
    const pid = String(P[k][0]||''); if (!pid) continue;
    if (O && String(O[k][0]||'') === 'infantil') continue;
    if (pacs) { if (!(pid in vis)) vis[pid] = podeVerPaciente(perfil, pacs[pid]); if (!vis[pid]) continue; }
    const v = D[k][0];
    const d = v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v||'').slice(0,10);
    if (d && (!out[pid] || d > out[pid])) out[pid] = d;
  }
  return {ok:true, dados:out};
}


// =============================================================
// CAMPANHA PRESENCIAL: TESTE DE PREENSAO PALMAR
// Na acao (feira, evento, porta da Casa) qualquer pessoa da equipe registra
// nome, telefone, nascimento, sexo e a forca das maos. Cada participante vira
// lead no funil (origem "Campanha presencial") e o resultado fica na aba
// CampanhaPreensao. Telefone que ja esta no funil nao duplica: ganha uma nota.
// =============================================================
const CAMP_CAB = ['id','em','campanha','nome','telefone','data_nascimento','sexo','idade','mao_direita','mao_esquerda',
                  'resultado','aceita_contato','lead_id','registrado_por'];
function soDigitos(t) { return String(t||'').replace(/\D/g,''); }
function leadCampanha(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permissão'};
  const nome = String(body.nome||'').trim().slice(0,120);
  const tel = String(body.telefone||'').trim();
  if (!nome) return {ok:false, erro:'Informe o nome'};
  if (soDigitos(tel).length < 10) return {ok:false, erro:'Confira o telefone com DDD'};
  const camp = String(body.campanha||'Teste de preensão').trim().slice(0,80);
  const res = String(body.resultado||'').slice(0,600);
  const agora = new Date().toISOString();
  const lock = LockService.getScriptLock(); try { lock.waitLock(20000); } catch(e) { return {ok:false, erro:'Tente de novo'}; }
  try {
    // mesmo pedido enviado de novo (fila do celular sem internet): nao repete
    const sc = abaComCabecalho('CampanhaPreensao', CAMP_CAB);
    if (body.id_local) {
      const dc = sc.getDataRange().getValues(), iId = dc[0].indexOf('id');
      for (let i=1;i<dc.length;i++) if (String(dc[i][iId]) === String(body.id_local)) return {ok:true, repetido:true, lead_id:dc[i][dc[0].indexOf('lead_id')]};
    }
    const sheet = abaComCabecalho('Leads', LEAD_CABECALHO);
    const h = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
    const dados = sheet.getDataRange().getValues(), iT = h.indexOf('telefone'), iI = h.indexOf('id');
    let leadId = '';
    for (let i=1;i<dados.length;i++) if (soDigitos(dados[i][iT]) && soDigitos(dados[i][iT]).slice(-9) === soDigitos(tel).slice(-9)) { leadId = String(dados[i][iI]); break; }
    const nota = 'Teste de preensão (' + camp + '): ' + res + (body.aceita_contato ? '' : ' · NÃO autorizou contato');
    if (leadId) registrarInteracao(leadId, '', '', nota, perfil.nome || perfil.email);
    else {
      leadId = 'ld_' + Date.now() + '_' + Math.floor(Math.random()*9999);
      const v = {id:leadId, nome:nome, telefone:tel, email:'', data_contato:agora.slice(0,10), origem:'Campanha presencial', campanha:camp,
        linha:String(body.linha||''), responsavel:perfil.nome||perfil.email, estagio:ESTAGIOS_LEAD[0], observacoes:nota,
        data_nascimento:String(body.nascimento||''), criado_em:agora, atualizado_em:agora};
      sheet.appendRow(h.map(function(k){ return v[k] === undefined ? '' : v[k]; }));
      registrarInteracao(leadId, '', ESTAGIOS_LEAD[0], nota, perfil.nome || perfil.email);
    }
    const hc = sc.getRange(1,1,1,sc.getLastColumn()).getValues()[0];
    const c = {id:body.id_local || ('cp_' + Date.now()), em:agora, campanha:camp, nome:nome, telefone:tel, data_nascimento:String(body.nascimento||''),
      sexo:String(body.sexo||''), idade:body.idade||'', mao_direita:body.d||'', mao_esquerda:body.e||'', resultado:res,
      aceita_contato:body.aceita_contato ? 'Sim' : 'Não', lead_id:leadId, registrado_por:perfil.nome||perfil.email};
    sc.appendRow(hc.map(function(k){ return c[k] === undefined ? '' : c[k]; }));
    return {ok:true, lead_id:leadId};
  } finally { lock.releaseLock(); }
}
function listarCampanha(body, token) {
  const perfil = perfilDaEquipe(token);
  if (!perfil) return {ok:false, erro:'Sem permissão'};
  const linhas = lerAba(abaComCabecalho('CampanhaPreensao', CAMP_CAB));
  const camp = String(body.campanha||'');
  return {ok:true, dados: linhas.filter(function(r){ return !camp || r.campanha === camp; }).reverse().slice(0, 500)};
}
